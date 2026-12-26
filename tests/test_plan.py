import datetime
import os

import pytest

from mediaorg.parse import ParsedName
from mediaorg.plan import (
    NamingScheme, Op, build_episode_file_name, build_movie_file_name,
    build_movie_folder_name, check_collisions, companion_files, episode_code,
    extract_season_episode, find_show_roots, folder_has_episodes_or_seasons,
    plan_loose_movies,
    plan_season_structure, sanitize,
)


def touch(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("x")
    return path


def apply_plan(plan):
    """Minimal in-test applier so planner tests don't depend on execute.py."""
    for op in plan.ops:
        if op.kind == "move":
            op.dst.parent.mkdir(parents=True, exist_ok=True)
            op.src.rename(op.dst)
        elif op.kind == "rmdir":
            if not any(op.dst.iterdir()):
                op.dst.rmdir()
        elif op.kind == "mkdir":
            op.dst.mkdir(parents=True, exist_ok=True)


# --- Regressions from the old (failing) suite -------------------------------

def test_watch_folder_not_treated_as_season(tmp_path):
    """'WATCH - The Office Extended 9x9 - FREE' must produce zero ops."""
    for d in ["WATCH - The Office Extended 9x9 - FREE",
              "WATCH - The Office Extended 9x8 - FREE",
              "Deleted Scenes Season 9",
              "Bloopers Season 8"]:
        (tmp_path / d).mkdir()
    plan = plan_season_structure(tmp_path)
    assert plan.ops == [] and plan.skipped == []


def test_watch_root_not_detected_as_show(tmp_path):
    for d in ["WATCH - The Office Extended 9x9 - FREE",
              "WATCH - Bloopers - Season 8 - FREE",
              "Deleted Scenes Season 9"]:
        (tmp_path / d).mkdir()
    assert folder_has_episodes_or_seasons(tmp_path) is False


def test_show_detection_positive(tmp_path):
    (tmp_path / "Season 1").mkdir()
    assert folder_has_episodes_or_seasons(tmp_path) is True

    show2 = tmp_path / "show2"
    show2.mkdir()
    touch(show2 / "Show.S01E01.mkv")
    assert folder_has_episodes_or_seasons(show2) is True

    show3 = tmp_path / "show3"
    (show3 / "Snowfall S02").mkdir(parents=True)
    assert folder_has_episodes_or_seasons(show3) is True


# --- Season structure -------------------------------------------------------

def test_pure_season_folders_get_normalized(tmp_path):
    (tmp_path / "S01").mkdir()
    (tmp_path / "season 2").mkdir()
    plan = plan_season_structure(tmp_path)
    renames = {(str(o.src.name), str(o.dst.name)) for o in plan.ops if o.kind == "move"}
    assert ("S01", "Season 1") in renames
    assert ("season 2", "Season 2") in renames


def test_show_name_season_folders_get_normalized(tmp_path):
    (tmp_path / "Snowfall S02").mkdir()
    plan = plan_season_structure(tmp_path)
    assert [(o.src.name, o.dst.name) for o in plan.ops] == [("Snowfall S02", "Season 2")]


def test_loose_episode_folders_get_grouped(tmp_path):
    (tmp_path / "Show S01E01 720p").mkdir()
    (tmp_path / "Show S01E02 720p").mkdir()
    (tmp_path / "Show S02E01").mkdir()
    plan = plan_season_structure(tmp_path)
    dsts = {o.dst.relative_to(tmp_path).as_posix() for o in plan.ops}
    assert dsts == {"Season 1/Show S01E01 720p",
                    "Season 1/Show S01E02 720p",
                    "Season 2/Show S02E01"}


def test_loose_episode_files_move_with_companions(tmp_path):
    touch(tmp_path / "Show.S01E01.720p.mkv")
    # Companions match by episode code, not full stem (no quality tag here).
    touch(tmp_path / "Show.S01E01.srt")
    touch(tmp_path / "Show.S01E01.nfo")
    touch(tmp_path / "unrelated.txt")
    plan = plan_season_structure(tmp_path)
    dsts = {o.dst.relative_to(tmp_path).as_posix() for o in plan.ops}
    assert dsts == {"Season 1/Show.S01E01.720p.mkv",
                    "Season 1/Show.S01E01.srt",
                    "Season 1/Show.S01E01.nfo"}


def test_flatten_episode_dirs_inside_season(tmp_path):
    ep_dir = tmp_path / "Season 4" / "Show S04E10 Title"
    touch(ep_dir / "Show.S04E10.mp4")
    touch(ep_dir / "Show.S04E10.srt")
    plan = plan_season_structure(tmp_path)
    moves = {o.dst.relative_to(tmp_path).as_posix() for o in plan.ops if o.kind == "move"}
    assert moves == {"Season 4/Show.S04E10.mp4", "Season 4/Show.S04E10.srt"}
    rmdirs = [o.dst for o in plan.ops if o.kind == "rmdir"]
    assert rmdirs == [ep_dir]


def test_merge_duplicate_season_folders(tmp_path):
    touch(tmp_path / "S02" / "Show.S02E01.mkv")
    touch(tmp_path / "Season 2" / "Show.S02E02.mkv")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert plan.skipped == []
    assert not (tmp_path / "S02").exists()
    season2 = sorted(p.name for p in (tmp_path / "Season 2").iterdir())
    assert season2 == ["Show.S02E01.mkv", "Show.S02E02.mkv"]


def test_season_zero_specials(tmp_path):
    touch(tmp_path / "Show.S00E01.Special.mkv")
    plan = plan_season_structure(tmp_path)
    assert [o.dst.relative_to(tmp_path).as_posix() for o in plan.ops] == \
        ["Season 0/Show.S00E01.Special.mkv"]


def test_idempotent(tmp_path):
    touch(tmp_path / "Show S01E01 720p" / "Show.S01E01.mkv")
    touch(tmp_path / "S02" / "Show.S02E01.mkv")
    touch(tmp_path / "Show.S03E01.mkv")
    plan = plan_season_structure(tmp_path)
    assert plan.ops
    apply_plan(plan)
    replan = plan_season_structure(tmp_path)
    # Note: "Season 1/Show S01E01 720p" gets flattened on the second pass
    # (folder moved into season first, contents flattened next run) — apply
    # until stable, then assert stability.
    while replan.ops:
        apply_plan(replan)
        replan = plan_season_structure(tmp_path)
    assert replan.ops == [] and replan.skipped == []


# --- Collisions -------------------------------------------------------------

def test_two_sources_one_target_both_skipped(tmp_path):
    a = touch(tmp_path / "a" / "same.mkv")
    b = touch(tmp_path / "b" / "same.mkv")
    ops = [Op("move", a, tmp_path / "out" / "same.mkv"),
           Op("move", b, tmp_path / "out" / "same.mkv")]
    plan = check_collisions(ops)
    assert plan.ops == []
    assert len(plan.skipped) == 2


def test_existing_target_skipped(tmp_path):
    src = touch(tmp_path / "src.mkv")
    dst = touch(tmp_path / "dst.mkv")
    plan = check_collisions([Op("move", src, dst)])
    assert plan.ops == []
    assert "already exists" in plan.skipped[0][1]


def test_missing_source_skipped(tmp_path):
    plan = check_collisions([Op("move", tmp_path / "ghost.mkv", tmp_path / "o.mkv")])
    assert plan.ops == []
    assert "source missing" in plan.skipped[0][1]


# --- Loose movies -----------------------------------------------------------

def test_plan_loose_movies(tmp_path):
    touch(tmp_path / "Some.Movie.2020.mkv")
    touch(tmp_path / "Some.Movie.2020.srt")
    touch(tmp_path / "Already Foldered (2019)" / "m.mkv")
    plan = plan_loose_movies(tmp_path)
    dsts = {o.dst.relative_to(tmp_path).as_posix() for o in plan.ops}
    assert dsts == {"Some.Movie.2020",
                    "Some.Movie.2020/Some.Movie.2020.mkv",
                    "Some.Movie.2020/Some.Movie.2020.srt"}
    apply_plan(plan)
    assert plan_loose_movies(tmp_path).ops == []  # idempotent


# --- Helpers / builders -----------------------------------------------------

def test_extract_season_episode():
    assert extract_season_episode("Show.S01E05.mkv") == (1, 5)
    assert extract_season_episode("Show 1x05.mkv") == (1, 5)
    assert extract_season_episode("Show.S00E01.mkv") == (0, 1)  # falsy season!
    assert extract_season_episode("A Movie (2020).mkv") == (None, None)


def test_companion_files(tmp_path):
    v = touch(tmp_path / "Ep.S01E01.mkv")
    s = touch(tmp_path / "Ep.S01E01.en.srt")
    touch(tmp_path / "other.srt")
    assert companion_files(v) == [s]


def test_episode_code():
    assert episode_code(ParsedName(title="X", season=1, episodes=[5])) == "S01E05"
    assert episode_code(ParsedName(title="X", season=1, episodes=[1, 2])) == "S01E01-E02"
    assert episode_code(ParsedName(title="X", season=0, episodes=[1])) == "S00E01"
    assert episode_code(ParsedName(title="X", date=datetime.date(2024, 1, 15))) == "2024-01-15"


def test_builders_and_sanitize():
    scheme = NamingScheme()
    p = ParsedName(title="The Matrix", year=1999, quality="1080p")
    assert build_movie_folder_name(p, None, scheme) == "The Matrix (1999) [1080p]"
    scheme.movie_folder_include_year = False
    scheme.movie_folder_include_quality = False
    assert build_movie_folder_name(p, None, scheme) == "The Matrix"

    ep = ParsedName(title="Show: Redux", season=1, episodes=[1], quality="720p")
    name = build_episode_file_name(ep, ".mkv", None, scheme)
    assert name == "Show Redux S01E01 [720p].mkv"  # ':' sanitized away

    assert sanitize('Bad:Name<>"') == "BadName"
    assert sanitize("Trailing. ") == "Trailing"


def test_year_tagged_season_folder_left_alone(tmp_path):
    # "Season 1 (2024)" is what the rename scheme produces; organize must
    # not strip the year (PR review regression).
    touch(tmp_path / "Season 1 (2024)" / "Show.S01E01.mkv")
    plan = plan_season_structure(tmp_path)
    assert plan.ops == [] and plan.skipped == []


def test_loose_files_join_year_tagged_season(tmp_path):
    touch(tmp_path / "Season 1 (2024)" / "Show.S01E01.mkv")
    touch(tmp_path / "Show.S01E02.mkv")
    plan = plan_season_structure(tmp_path)
    assert [o.dst.relative_to(tmp_path).as_posix() for o in plan.ops] == \
        ["Season 1 (2024)/Show.S01E02.mkv"]


# --- Sanitization hardening --------------------------------------------------

import unicodedata

from mediaorg import plan as pl
from mediaorg.plan import max_path_length, norm, sanitize


def test_windows_reserved_names_are_defused():
    """CON/NUL/COM1 are unusable as filenames on Windows, with or without ext."""
    for name in ("CON", "con", "PRN", "AUX", "NUL", "COM1", "LPT9"):
        assert sanitize(name).rstrip("_").upper() == name.upper()
        assert sanitize(name) != name, f"{name} passed through unchanged"
    # Only the part before the extension counts, and the extension survives.
    assert sanitize("nul.mkv") == "nul_.mkv"
    # A name that merely starts with a reserved word is fine.
    assert sanitize("Contact") == "Contact"
    assert sanitize("Aux Cable Story") == "Aux Cable Story"


def test_sanitize_never_returns_an_empty_name():
    """An empty stem produced a bare '.mkv' — a hidden file with no name."""
    for name in ("", "   ", ".", "..", '?<>:*|', "\x00\x01"):
        assert sanitize(name) == "Untitled"
    assert sanitize("", fallback="S01E01") == "S01E01"


def test_sanitize_strips_leading_dots_and_invisibles():
    assert sanitize("...Movie") == "Movie"
    assert sanitize(".hidden") == "hidden"
    assert sanitize("Movie​‮") == "Movie"


def test_sanitize_clamps_to_255_bytes():
    assert len(sanitize("A" * 300).encode("utf-8")) == pl.MAX_COMPONENT_BYTES
    # A CJK title busts the byte limit long before the character limit.
    cjk = sanitize("漫" * 200)
    assert len(cjk.encode("utf-8")) <= pl.MAX_COMPONENT_BYTES
    assert cjk  # and it is not clamped into nothing


def test_sanitize_is_nfc_normalized():
    nfd = unicodedata.normalize("NFD", "Amélie")
    assert sanitize(nfd) == unicodedata.normalize("NFC", "Amélie")
    assert norm(nfd) == norm("Amélie")


def test_builders_never_emit_a_bare_extension():
    scheme = NamingScheme()
    p = ParsedName(title="???")
    assert build_movie_file_name(p, ".mkv", None, scheme) == "Untitled.mkv"
    ep = ParsedName(title="?", season=1, episodes=[1])
    assert build_episode_file_name(ep, ".mkv", None, scheme) == "S01E01.mkv"


def test_overlong_destination_is_skipped_not_crashed(tmp_path):
    src = touch(tmp_path / "a.mkv")
    long_dst = tmp_path / ("B" * (max_path_length() + 10))
    plan = check_collisions([Op("move", src, long_dst)])
    assert plan.ops == []
    assert "over this system" in plan.skipped[0][1]


# --- Episode/season parsing --------------------------------------------------

def test_three_digit_episodes_are_not_truncated():
    """S01E101 used to come back as episode 10."""
    assert extract_season_episode("Show.S01E101.mkv") == (1, 101)
    assert extract_season_episode("Show.S01E01.mkv") == (1, 1)
    # Multi-episode files still report the first episode from the regex path.
    assert extract_season_episode("Show.S01E01E02.mkv") == (1, 1)


def test_year_style_season_is_recognized():
    assert extract_season_episode("Show.S2024E05.mkv") == (2024, 5)


def test_zero_padded_season_folder_is_not_canonical():
    """'Season 01' was treated as canonical, so it could never be normalized."""
    assert pl._CANONICAL_SEASON.match("Season 1")
    assert pl._CANONICAL_SEASON.match("Season 1 (2024)")
    assert pl._CANONICAL_SEASON.match("Season 0")
    assert not pl._CANONICAL_SEASON.match("Season 01")


def test_editions_and_parts_no_longer_collide():
    """EXTENDED vs theatrical used to build the same name, so BOTH were skipped."""
    scheme = NamingScheme()
    theatrical = ParsedName(title="Movie", year=1999, quality="1080p")
    extended = ParsedName(title="Movie", year=1999, quality="1080p",
                          edition="Extended")
    assert (build_movie_file_name(theatrical, ".mkv", None, scheme)
            != build_movie_file_name(extended, ".mkv", None, scheme))
    part1 = ParsedName(title="Movie", year=1999, part=1)
    part2 = ParsedName(title="Movie", year=1999, part=2)
    assert (build_movie_file_name(part1, ".mkv", None, scheme)
            != build_movie_file_name(part2, ".mkv", None, scheme))


# --- Junk files --------------------------------------------------------------

def test_appledouble_sidecar_is_not_media(tmp_path):
    """'._Show.S01E01.mkv' has a .mkv suffix and used to collide with the real
    episode, causing check_collisions to skip BOTH."""
    touch(tmp_path / "Show.S01E01.mkv")
    touch(tmp_path / "._Show.S01E01.mkv")
    touch(tmp_path / ".DS_Store")
    plan = plan_season_structure(tmp_path)
    dsts = [o.dst.relative_to(tmp_path).as_posix() for o in plan.ops]
    assert dsts == ["Season 1/Show.S01E01.mkv"]
    assert plan.skipped == []


def test_junk_does_not_make_a_folder_look_like_a_show(tmp_path):
    (tmp_path / "notashow").mkdir()
    (tmp_path / "notashow" / "._Show.S01E01.mkv").write_text("junk")
    assert not folder_has_episodes_or_seasons(tmp_path / "notashow")


def test_hardlinked_target_is_not_waved_through(tmp_path):
    a = touch(tmp_path / "a.mkv")
    b = tmp_path / "b.mkv"
    try:
        os.link(a, b)
    except (OSError, AttributeError, NotImplementedError):
        pytest.skip("filesystem does not support hardlinks")
    plan = check_collisions([Op("move", a, b)])
    assert plan.ops == [] and "already exists" in plan.skipped[0][1]


# --- Nested layouts ----------------------------------------------------------
#
# Shows do not reliably sit one level below the library root, and season
# folders do not reliably hold their episodes directly. Every case here was
# either silently a no-op or produced a wrong result before show discovery
# became recursive and flattening became depth-independent.

def test_find_show_roots_at_the_top_level(tmp_path):
    touch(tmp_path / "Show" / "Season 1" / "Show.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Show"]


def test_find_show_roots_through_a_wrapper_folder(tmp_path):
    touch(tmp_path / "Genre" / "Show" / "Season 1" / "Show.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Genre" / "Show"]


def test_find_show_roots_through_two_wrapper_folders(tmp_path):
    """The old two-level descent silently found nothing this deep."""
    touch(tmp_path / "Genre" / "Sub" / "Show" / "Season 1" / "Show.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Genre" / "Sub" / "Show"]


def test_find_show_roots_stops_at_the_show(tmp_path):
    """A season folder also looks episode-bearing; it must not become a show."""
    touch(tmp_path / "Show" / "Season 1" / "Show.S01E01.mkv")
    roots = find_show_roots(tmp_path)
    assert roots == [tmp_path / "Show"]
    assert tmp_path / "Show" / "Season 1" not in roots


def test_find_show_roots_when_the_root_is_itself_the_show(tmp_path):
    touch(tmp_path / "Season 1" / "Show.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path]


def test_a_specials_only_folder_still_counts_as_a_show(tmp_path):
    touch(tmp_path / "Show" / "Specials" / "Christmas.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Show"]


def test_sibling_flat_shows_behind_a_wrapper_stay_separate(tmp_path):
    """Two flat shows under one wrapper are two shows, not one.

    An earlier rule credited the *parent* whenever an episode-bearing folder
    turned up below the top level, to name "Show/Downloads" as "Show". Keyed
    on depth alone it also fired here, resolving to [Genre] — which then
    merged both shows into "Genre/Season 1" and removed both show folders.
    Genre buckets over flat shows are mainstream, so the rule had to go.
    """
    touch(tmp_path / "Genre" / "ShowA" / "ShowA.S01E01.mkv")
    touch(tmp_path / "Genre" / "ShowB" / "ShowB.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Genre" / "ShowA",
                                         tmp_path / "Genre" / "ShowB"]


def test_a_dump_folder_is_named_as_the_show(tmp_path):
    """The documented trade-off of dropping parent-crediting.

    "Show/Downloads/ep.mkv" is the same shape on disk as "Genre/Show/ep.mkv",
    so the inner folder wins. The user corrects it with Folder Fixed.
    """
    touch(tmp_path / "Show" / "Downloads" / "Show.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Show" / "Downloads"]


def test_stray_release_folder_does_not_make_the_library_one_show(tmp_path):
    """A single SxxEyy-named folder in the root used to swallow the library.

    folder_has_episodes_or_seasons(root) was True because of that folder's
    name, so find_show_roots returned [root] and step 3b then planned every
    real show's episodes into "root/Season N" and rmdir'd the show folders.
    """
    touch(tmp_path / "Breaking Bad" / "Season 1" / "BB.S01E01.mkv")
    touch(tmp_path / "The Office" / "Season 1" / "TO.S01E01.mkv")
    touch(tmp_path / "Show.S01E05.1080p.WEB" / "ep.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Breaking Bad",
                                         tmp_path / "The Office"]


def test_stray_extras_folder_does_not_make_the_library_one_show(tmp_path):
    """Same hazard via the specials marker rather than an SxxEyy name."""
    touch(tmp_path / "Breaking Bad" / "Season 1" / "BB.S01E01.mkv")
    touch(tmp_path / "Extras" / "readme.txt")
    assert find_show_roots(tmp_path) == [tmp_path / "Breaking Bad"]


def test_a_show_keeps_a_stray_episode_bearing_subfolder(tmp_path):
    """A show with its own seasons is a show, even next to a dump folder."""
    touch(tmp_path / "Show" / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Show" / "Disc 1" / "Show.S01E02.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Show"]


def test_show_search_depth_is_bounded(tmp_path):
    deep = tmp_path.joinpath(*[f"w{i}" for i in range(8)])
    touch(deep / "Season 1" / "Show.S01E01.mkv")
    assert find_show_roots(tmp_path) == []


def test_flatten_non_episode_subfolder_inside_season(tmp_path):
    """"Season 1/Disc 1/ep.mkv" — only episode-NAMED folders used to flatten."""
    touch(tmp_path / "Season 1" / "Disc 1" / "Show.S01E01.mkv")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert (tmp_path / "Season 1" / "Show.S01E01.mkv").exists()
    assert not (tmp_path / "Season 1" / "Disc 1").exists()


def test_flatten_is_depth_independent(tmp_path):
    """Two levels below the season folder, with a companion alongside."""
    nested = tmp_path / "Season 1" / "Show.S01E01" / "Subs"
    touch(nested / "Show.S01E01.mkv")
    touch(tmp_path / "Season 1" / "Show.S01E01" / "Show.S01E01.en.srt")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert sorted(p.name for p in (tmp_path / "Season 1").iterdir()) == \
        ["Show.S01E01.en.srt", "Show.S01E01.mkv"]


def test_flatten_keeps_a_directory_that_still_has_contents(tmp_path):
    """rmdir is empty-only; planning one for a non-empty dir just fails."""
    ep = tmp_path / "Season 1" / "Show.S01E01"
    touch(ep / "Show.S01E01.mkv")
    touch(ep / "keep-me.exe")
    plan = plan_season_structure(tmp_path)
    assert not any(o.kind == "rmdir" and o.dst == ep for o in plan.ops)
    apply_plan(plan)
    assert (tmp_path / "Season 1" / "Show.S01E01.mkv").exists()
    assert (ep / "keep-me.exe").exists()


def test_loose_episode_folder_is_unpacked_into_the_season(tmp_path):
    """The folder used to be nested inside the season folder intact, leaving
    "Season 1/Show.S01E01.1080p/Show.S01E01.1080p.mkv"."""
    ep = tmp_path / "Show.S01E01.1080p"
    touch(ep / "Show.S01E01.1080p.mkv")
    touch(ep / "Show.S01E01.en.srt")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert sorted(p.name for p in (tmp_path / "Season 1").iterdir()) == \
        ["Show.S01E01.1080p.mkv", "Show.S01E01.en.srt"]
    assert not ep.exists()


def test_dump_folder_episodes_are_routed_per_season(tmp_path):
    """One folder can hold several seasons; each file goes to its own."""
    touch(tmp_path / "Downloads" / "Show.S01E01.mkv")
    touch(tmp_path / "Downloads" / "Show.S02E03.mkv")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert (tmp_path / "Season 1" / "Show.S01E01.mkv").exists()
    assert (tmp_path / "Season 2" / "Show.S02E03.mkv").exists()
    assert not (tmp_path / "Downloads").exists()


def test_unrelated_subfolders_are_left_alone(tmp_path):
    """An "Artwork" folder holds no episodes and must not be touched."""
    touch(tmp_path / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Artwork" / "poster.jpg")
    plan = plan_season_structure(tmp_path)
    assert plan.ops == [] and plan.skipped == []


def test_specials_folder_is_not_flattened_away(tmp_path):
    touch(tmp_path / "Specials" / "Christmas.mkv")
    plan = plan_season_structure(tmp_path)
    assert plan.ops == []


def test_files_without_an_episode_code_are_not_guessed_at(tmp_path):
    """A dump folder's non-episode files stay put rather than landing in S01."""
    touch(tmp_path / "Downloads" / "Show.S01E01.mkv")
    touch(tmp_path / "Downloads" / "some-trailer.mkv")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert (tmp_path / "Season 1" / "Show.S01E01.mkv").exists()
    assert (tmp_path / "Downloads" / "some-trailer.mkv").exists()


# --- Lifting is conservative -------------------------------------------------

def test_local_extras_folders_inside_a_season_are_left_intact(tmp_path):
    """Plex/Jellyfin local-extras folders must not be dissolved into the season.

    Step 2 used to lift every media file out of every season subfolder with no
    name or episode-code check, so these were flattened and rmdir'd and the
    media server then indexed them as episodes.
    """
    touch(tmp_path / "Season 1" / "Show.S01E01.mkv")
    for extras in ("Specials", "Trailers", "Behind The Scenes", "Deleted Scenes"):
        touch(tmp_path / "Season 1" / extras / "clip.mkv")
    plan = plan_season_structure(tmp_path)
    assert plan.ops == [] and plan.skipped == []


def test_cross_season_file_is_routed_to_its_own_season(tmp_path):
    """A stray S02 file inside Season 1 goes to Season 2, not Season 1."""
    touch(tmp_path / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Season 2" / "Show.S02E01.mkv")
    touch(tmp_path / "Season 1" / "Disc 1" / "Show.S02E05.mkv")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert (tmp_path / "Season 2" / "Show.S02E05.mkv").exists()


def test_artwork_is_not_routed_by_an_aspect_ratio(tmp_path):
    """"banner-16x9.jpg" is artwork, not season 16 — no "Season 16" folder."""
    touch(tmp_path / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Artwork" / "banner-16x9.jpg")
    plan = plan_season_structure(tmp_path)
    assert plan.ops == []
    apply_plan(plan)
    assert not (tmp_path / "Season 16").exists()
    assert (tmp_path / "Artwork" / "banner-16x9.jpg").exists()


def test_junk_directory_contents_are_never_lifted(tmp_path):
    """os.walk descends into junk dirs regardless, so pruning must be by path.

    @eaDir thumbnails were being lifted into the library; the same hole let
    .trashes / $recycle.bin content be resurrected.
    """
    touch(tmp_path / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Season 1" / "@eaDir" / "Show.S01E01.mkv" / "SYNOPHOTO_THUMB_L.jpg")
    touch(tmp_path / "Season 1" / ".trashes" / "Show.S09E09.mkv")
    plan = plan_season_structure(tmp_path)
    assert plan.ops == []


def test_colliding_lifts_leave_no_orphan_rmdir(tmp_path):
    """A skipped move must take the rmdir that depended on it with it.

    Otherwise the rmdir fails with "Directory not empty" on this run and every
    run after it, with nothing the user can do about it.
    """
    touch(tmp_path / "Season 1" / "Disc 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Season 1" / "Disc 2" / "Show.S01E01.mkv")
    plan = plan_season_structure(tmp_path)
    assert [o for o in plan.ops if o.kind == "rmdir"] == []
    apply_plan(plan)
    assert (tmp_path / "Season 1" / "Disc 1" / "Show.S01E01.mkv").exists()
    assert (tmp_path / "Season 1" / "Disc 2" / "Show.S01E01.mkv").exists()


def test_duplicate_season_merge_flattens_in_one_pass(tmp_path):
    """Step 1 used to move the subdirectory across, so step 2 — which planned
    against the pre-merge layout — both missed it and ran against a stale
    source."""
    touch(tmp_path / "Season 2" / "Show.S02E02.mkv")
    touch(tmp_path / "S02" / "Disc 1" / "Show.S02E01.mkv")
    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert sorted(p.name for p in (tmp_path / "Season 2").iterdir()) == \
        ["Show.S02E01.mkv", "Show.S02E02.mkv"]
    assert not (tmp_path / "S02").exists()


def test_stray_root_folder_with_shows_two_levels_down(tmp_path):
    """The wrapper test has to search the whole subtree, not just children.

    With shows at "TV/Drama/Breaking Bad", looking only one level down saw no
    show directly under the root, so a single stray SxxEyy-named folder there
    still made the root claim the entire library.
    """
    touch(tmp_path / "Drama" / "Breaking Bad" / "Season 1" / "BB.S01E01.mkv")
    touch(tmp_path / "Drama" / "The Office" / "Season 1" / "TO.S01E01.mkv")
    touch(tmp_path / "Stray.S01E05.WEB" / "ep.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Drama" / "Breaking Bad",
                                         tmp_path / "Drama" / "The Office"]


def test_root_that_is_a_show_still_finds_shows_beside_it(tmp_path):
    """A library root can be a show *and* hold other shows.

    Returning as soon as the root qualified dropped those siblings silently:
    never organized, and no row in the spreadsheet either.
    """
    touch(tmp_path / "Show.S01E01.mkv")
    touch(tmp_path / "Other Show" / "Season 1" / "Other.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path, tmp_path / "Other Show"]


def test_a_show_with_a_dump_folder_is_not_split_in_two(tmp_path):
    """The other side of that rule: only a child with season folders of its
    own is a separate show. A child holding loose episodes is a dump folder."""
    touch(tmp_path / "Show.S01E01.mkv")
    touch(tmp_path / "Downloads" / "Show.S01E02.mkv")
    assert find_show_roots(tmp_path) == [tmp_path]


def test_a_bucket_named_other_does_not_hide_shows(tmp_path):
    """"Other" is an ordinary catch-all bucket name, not a local-extras marker.

    Treating it as one made the show search step over it, so every show
    beneath "TV/Other/" was undiscoverable.
    """
    touch(tmp_path / "Other" / "Show" / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Drama" / "Show2" / "Season 1" / "S2.S01E01.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Drama" / "Show2",
                                         tmp_path / "Other" / "Show"]


def test_a_trailers_folder_is_still_not_a_show(tmp_path):
    """The other names stay: a folder called Trailers holding an episode-coded
    trailer must not be promoted to a show of its own."""
    touch(tmp_path / "Show" / "Season 1" / "Show.S01E01.mkv")
    touch(tmp_path / "Show" / "Trailers" / "Show.S01E01.Trailer.mkv")
    assert find_show_roots(tmp_path) == [tmp_path / "Show"]
    assert plan_season_structure(tmp_path / "Show").ops == []


def test_one_unreadable_dir_does_not_suppress_unrelated_rmdirs(tmp_path, monkeypatch):
    """A shared flag let one unreadable corner block every rmdir in the walk."""
    season = tmp_path / "Season 1"
    touch(season / "Disc 1" / "Show.S01E01.mkv")
    (season / "Locked").mkdir()

    real_scandir = os.scandir

    def flaky_scandir(path=".", *args, **kwargs):
        if os.path.basename(str(path)) == "Locked":
            raise PermissionError(13, "Permission denied", str(path))
        return real_scandir(path, *args, **kwargs)

    monkeypatch.setattr(os, "scandir", flaky_scandir)
    plan = plan_season_structure(tmp_path)

    rmdirs = {o.dst for o in plan.ops if o.kind == "rmdir"}
    # "Disc 1" is emptied by this plan and is nowhere near the unreadable dir.
    assert season / "Disc 1" in rmdirs
    # The unreadable directory itself, and the season folder above it, are not
    # known to be empty and must be left alone.
    assert season / "Locked" not in rmdirs and season not in rmdirs


def test_duplicate_season_rmdir_waits_until_it_is_really_empty(tmp_path):
    """Step 1 emitted its rmdir unconditionally.

    `place` only routes files it can identify, so a subdirectory holding a
    placeable episode plus an unplaceable file survives the merge — and the
    rmdir above it then fails with "Directory not empty", on this run and
    every run after it.
    """
    touch(tmp_path / "Season 2" / "Show.S02E01.mkv")
    touch(tmp_path / "S02" / "keep" / "Show.S02E02.mkv")
    touch(tmp_path / "S02" / "keep" / "notes.txt")

    plan = plan_season_structure(tmp_path)
    assert [o.dst for o in plan.ops if o.kind == "rmdir"] == []
    apply_plan(plan)
    assert (tmp_path / "Season 2" / "Show.S02E02.mkv").exists()
    assert (tmp_path / "S02" / "keep" / "notes.txt").exists()


def test_duplicate_season_rmdir_still_happens_when_it_does_empty(tmp_path):
    """The ordinary case must keep cleaning up after itself."""
    touch(tmp_path / "Season 2" / "Show.S02E01.mkv")
    touch(tmp_path / "S02" / "keep" / "Show.S02E02.mkv")

    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert not (tmp_path / "S02").exists()
    assert (tmp_path / "Season 2" / "Show.S02E02.mkv").exists()


def test_series_and_dotted_season_folders_are_normalized(tmp_path):
    show = tmp_path / "Show"
    touch(show / "Series 1" / "Show.S01E01.mkv")
    touch(show / "Season.02" / "Show.S02E01.mkv")

    assert find_show_roots(tmp_path) == [show]
    plan = plan_season_structure(show)
    apply_plan(plan)
    assert (show / "Season 1" / "Show.S01E01.mkv").exists()
    assert (show / "Season 2" / "Show.S02E01.mkv").exists()


def test_step3_keeps_extras_and_cross_season_routing_and_ancestor_season(tmp_path):
    """Cross-season stray folders route via place(), Extras stay untouched, and
    videos without SxxEyy nested inside Season N inherit Season N."""
    touch(tmp_path / "Season 1" / "Ep01Dir" / "pilot.mkv")
    touch(tmp_path / "Show.S01E01.Dir" / "Show.S02E01.mkv")
    touch(tmp_path / "Extras" / "behind_the_scenes.mkv")

    plan = plan_season_structure(tmp_path)
    apply_plan(plan)
    assert (tmp_path / "Season 1" / "pilot.mkv").exists()
    assert (tmp_path / "Season 2" / "Show.S02E01.mkv").exists()
    assert (tmp_path / "Extras" / "behind_the_scenes.mkv").exists()


def test_check_collisions_flags_duplicate_src_and_broken_symlink(tmp_path):
    from mediaorg.plan import Op, check_collisions

    src = touch(tmp_path / "a.mkv")
    d1 = tmp_path / "d1.mkv"
    d2 = tmp_path / "d2.mkv"
    plan1 = check_collisions([Op("move", src, d1), Op("move", src, d2)])
    assert plan1.ops == []
    assert len(plan1.skipped) == 2

    src2 = touch(tmp_path / "b.mkv")
    broken_dst = tmp_path / "broken.mkv"
    broken_dst.symlink_to(tmp_path / "nonexistent_target.mkv")
    plan2 = check_collisions([Op("move", src2, broken_dst)])
    assert plan2.ops == []
    assert len(plan2.skipped) == 1


def test_plan_loose_movies_handles_dots_nested_wrappers_without_double_wrapping(tmp_path):
    from mediaorg.plan import plan_loose_movies

    touch(tmp_path / "A..B.2020.mkv")
    touch(tmp_path / "Action" / "First.Film.2020.mkv")
    touch(tmp_path / "Action" / "Second.Film.2021.mkv")
    touch(tmp_path / "MultiPart (2022)" / "MultiPart.CD1.mkv")
    touch(tmp_path / "MultiPart (2022)" / "MultiPart.CD2.mkv")

    plan = plan_loose_movies(tmp_path)
    apply_plan(plan)

    assert (tmp_path / "A..B.2020" / "A..B.2020.mkv").exists()
    assert (tmp_path / "Action" / "First.Film.2020" / "First.Film.2020.mkv").exists()
    assert (tmp_path / "Action" / "Second.Film.2021" / "Second.Film.2021.mkv").exists()
    # Single-title multi-part movie folder must NOT be double-wrapped.
    assert (tmp_path / "MultiPart (2022)" / "MultiPart.CD1.mkv").exists()
    assert (tmp_path / "MultiPart (2022)" / "MultiPart.CD2.mkv").exists()


def test_extfix_rejects_m4a_heic_ico_and_same_extension_case(tmp_path):
    from mediaorg.extfix import detect_extension, plan_extension_convert

    m4a = tmp_path / "audio"
    m4a.write_bytes(b"\x00\x00\x00\x18ftypM4A \x00\x00\x00\x00")
    assert detect_extension(m4a) is None

    heic = tmp_path / "photo"
    heic.write_bytes(b"\x00\x00\x00\x18ftypheic\x00\x00\x00\x00")
    assert detect_extension(heic) is None

    ico = tmp_path / "favicon"
    ico.write_bytes(b"\x00\x00\x01\x00\x01\x00\x10\x10")
    assert detect_extension(ico) is None

    vid = tmp_path / "Movie.mkv"
    vid.write_bytes(b"\x1a\x45\xdf\xa3" + b"\x00" * 32)
    assert plan_extension_convert(tmp_path, ".mkv", ".mkv").ops == []
    vid_upper = tmp_path / "Upper.MKV"
    vid_upper.write_bytes(b"\x1a\x45\xdf\xa3" + b"\x00" * 32)
    assert [o.dst.name for o in plan_extension_convert(tmp_path, ".mkv", ".mkv").ops] == ["Upper.mkv"]


def test_loose_movies_ignores_artwork_subdirs_and_sample_clips(tmp_path):
    from mediaorg.plan import plan_loose_movies

    movie_dir = tmp_path / "Movie (2020)"
    touch(movie_dir / "Movie.2020.mkv")
    touch(movie_dir / "sample.mkv")
    touch(movie_dir / "Artwork" / "poster.jpg")
    touch(movie_dir / "CustomThumbs" / "thumb.png")

    plan = plan_loose_movies(tmp_path)
    assert plan.ops == []


def test_companion_files_tolerates_flaky_entry_oserror(tmp_path, monkeypatch):
    from mediaorg.plan import companion_files

    vid = touch(tmp_path / "Film.2020.mkv")
    sub = touch(tmp_path / "Film.2020.en.srt")
    touch(tmp_path / "Film.2020.Extended.mkv")
    touch(tmp_path / "Film.2020.Extended.en.srt")
    real_scandir = os.scandir

    class FlakyEntry:
        def __init__(self, real):
            self._real = real
            self.name = real.name
            self.path = real.path

        def is_file(self, follow_symlinks=False):
            if self.name in ("stale.srt", "Film.2020.Extended.mkv"):
                raise OSError(116, "Stale file handle")
            return self._real.is_file(follow_symlinks=follow_symlinks)

    touch(tmp_path / "stale.srt")

    def flaky_scandir(path=".", *args, **kwargs):
        entries = list(real_scandir(path, *args, **kwargs))
        return [FlakyEntry(e) for e in entries]

    monkeypatch.setattr(os, "scandir", flaky_scandir)
    assert companion_files(vid) == [sub]


def test_loose_movies_wraps_titles_containing_support_words(tmp_path):
    from mediaorg.plan import plan_loose_movies

    bucket = tmp_path / "Comedy"
    touch(bucket / "The.Interview.2014.mkv")
    touch(bucket / "Proof.2005.mkv")
    touch(bucket / "Trailer.Park.Boys.1080p.mkv")

    drama = tmp_path / "Drama"
    touch(drama / "Interview.with.the.Vampire.1994.1080p.mkv")
    touch(drama / "Heat.1995.1080p.mkv")

    alien = tmp_path / "Alien"
    touch(alien / "Alien.1979.mkv")
    touch(alien / "Aliens.1986.mkv")

    # Same year on purpose: only a shared year makes the len(dated_titles)
    # guard decide the outcome, so keep both films at 1995.
    same_year = tmp_path / "Heat"
    touch(same_year / "Heat.1995.mkv")
    touch(same_year / "Collateral.1995.mkv")

    single = tmp_path / "SingleFilm (2020)"
    touch(single / "SingleFilm.2020.mkv")
    touch(single / "Interview with the Cast.mkv")

    plan = plan_loose_movies(tmp_path)
    apply_plan(plan)

    assert (bucket / "The.Interview.2014" / "The.Interview.2014.mkv").exists()
    assert (bucket / "Proof.2005" / "Proof.2005.mkv").exists()
    assert (bucket / "Trailer.Park.Boys.1080p" / "Trailer.Park.Boys.1080p.mkv").exists()
    assert (drama / "Interview.with.the.Vampire.1994.1080p" / "Interview.with.the.Vampire.1994.1080p.mkv").exists()
    assert (drama / "Heat.1995.1080p" / "Heat.1995.1080p.mkv").exists()
    assert (alien / "Alien.1979" / "Alien.1979.mkv").exists()
    assert (alien / "Aliens.1986" / "Aliens.1986.mkv").exists()
    assert (same_year / "Heat.1995" / "Heat.1995.mkv").exists()
    assert (same_year / "Collateral.1995" / "Collateral.1995.mkv").exists()
    assert (single / "SingleFilm.2020.mkv").exists()
    assert (single / "Interview with the Cast.mkv").exists()


def test_is_movie_wrapper_dir_short_circuits_and_dir_has_video_bounds_and_oserror(tmp_path, monkeypatch):
    from mediaorg import plan as plan_mod

    sub = tmp_path / "Sub"
    sub.mkdir()
    monkeypatch.setattr(plan_mod, "_dir_has_video",
                        lambda *a, **kw: (_ for _ in ()).throw(AssertionError("should not walk")))
    assert plan_mod._is_movie_wrapper_dir(tmp_path, [sub], []) is False
    monkeypatch.undo()

    deep = tmp_path / "d0" / "d1" / "d2"
    touch(deep / "film.mkv")
    assert plan_mod._dir_has_video(tmp_path / "d0", max_depth=1) is False
    assert plan_mod._dir_has_video(tmp_path / "d0", max_depth=2) is True

    def broken_walk(directory, onerror=None, **kwargs):
        if onerror is not None:
            onerror(OSError(13, "Permission denied"))
        return iter(())

    monkeypatch.setattr(os, "walk", broken_walk)
    assert plan_mod._dir_has_video(tmp_path / "d0") is False


def test_support_video_name_and_movie_wrapper_support_dirs_and_single_title(tmp_path):
    from mediaorg import plan as plan_mod
    from mediaorg.plan import plan_loose_movies

    # 1 & 2: Support clips with preview/proof/interview, prefix sample/interview with,
    # and chained trailing quality/codec/source tags match _SUPPORT_VIDEO_NAME.
    for clip in (
        "interview",
        "Interview with the Cast",
        "Interview.with.the.Producer",
        "Interview.with.the.Writer",
        "Interview.with.the.Filmmakers",
        "Interview.with.the.Stars",
        "sample-Dune.2021.1080p.BluRay.x264-GRP",
        "Dune.2021.sample.1080p.HDR",
        "Dune.2021.Trailer.1080p.x264",
        "Dune.2021.sample.HDTV.x264",
        "Dune.2021.preview.720p",
        "Dune.2021.proof",
    ):
        assert plan_mod._SUPPORT_VIDEO_NAME.search(clip), clip

    for feature in (
        "The.Interview.2014",
        "Proof.2005",
        "Trailer.Park.Boys.1080p",
    ):
        assert not plan_mod._SUPPORT_VIDEO_NAME.search(feature), feature

    # 3a & 3b: Movie folder with support clips, Bonus Features/Other/Scenes/Commentary
    # subdirs, or even an arbitrary custom subdir when directory.name matches the single
    # movie title, must NOT be treated as a wrapper bucket.
    movie_dir = tmp_path / "Dune (2021)"
    touch(movie_dir / "Dune.2021.1080p.mkv")
    touch(movie_dir / "interview.mkv")
    touch(movie_dir / "Interview with the Cast.mkv")
    touch(movie_dir / "Interview.with.the.Producer.mkv")
    touch(movie_dir / "UnrecognizedExtraClip.mkv")
    touch(movie_dir / "sample-Dune.2021.1080p.BluRay.x264-GRP.mkv")
    touch(movie_dir / "Dune.2021.sample.1080p.HDR.mkv")
    touch(movie_dir / "Bonus Features" / "making_of.mkv")
    touch(movie_dir / "Other" / "clip.mkv")
    touch(movie_dir / "Scenes" / "scene1.mkv")
    touch(movie_dir / "Commentary" / "comm.mkv")
    touch(movie_dir / "UnlistedSubdir" / "extra.mkv")

    # Even a differently-named folder with only Bonus Features/Other/Scenes/Commentary
    # and a single feature movie is not a wrapper bucket because those subdirs are in
    # _MOVIE_SUPPORT_DIRS.
    alt_dir = tmp_path / "ReleaseFolder"
    touch(alt_dir / "Arrival.2016.1080p.mkv")
    touch(alt_dir / "Bonus Features" / "bonus.mkv")
    touch(alt_dir / "Scenes" / "deleted.mkv")

    plan = plan_loose_movies(tmp_path)
    assert plan.ops == []


def test_dir_has_video_continues_past_unreadable_sibling_subdir(tmp_path, monkeypatch):
    from mediaorg import plan as plan_mod

    root = tmp_path / "parent"
    bad = root / "a_unreadable"
    good = root / "b_readable"
    bad.mkdir(parents=True)
    touch(good / "movie.mkv")

    real_scandir = os.scandir

    def partial_scandir(path=".", *args, **kwargs):
        if os.fspath(path) == os.fspath(bad):
            raise PermissionError(13, "Permission denied", str(path))
        return real_scandir(path, *args, **kwargs)

    monkeypatch.setattr(os, "scandir", partial_scandir)
    assert plan_mod._dir_has_video(root) is True


@pytest.mark.parametrize("name,season", [
    ("S07.720p.BluRay", 7), ("Season 5 (AMZN WEB-DL)", 5), ("Season 3 2008 1080p", 3),
    ("Season 1 (2024)", 1), ("S01 Complete", 1), ("Season 2 [x265]", 2),
    ("Season 25 Oprah Behind the Scenes", None), ("Series 7 The Contenders", None),
    ("S07 The Show", None), ("Season 1 Webster", None),
])
def test_season_folder_names(name, season):
    m = pl.SEASON_FOLDER_PATTERN.match(name)
    assert (int(m.group(1)) if m else None) == season
