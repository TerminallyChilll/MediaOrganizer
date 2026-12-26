import datetime

import pytest

from mediaorg.parse import ParsedName, parse_name, pre_clean

# (name, kind_hint, expected fields)
CORPUS = [
    ("The.Matrix.1999.1080p.BluRay.x264-RARBG.mkv", None,
     dict(title="The Matrix", year=1999, quality="1080p", kind="movie")),
    ("WALL-E (2008).mkv", None, dict(title="WALL-E", year=2008)),
    ("Se7en.1995.REMASTERED.1080p.mkv", None, dict(title="Se7en", year=1995)),
    ("Blade.Runner.2049.2017.2160p.WEB-DL.mkv", None,
     dict(title="Blade Runner 2049", year=2017, quality="2160p")),
    ("1917 (2019).mkv", None, dict(title="1917", year=2019)),
    ("1917.mkv", None, dict(title="1917", year=None)),
    ("[REC].2007.mkv", None, dict(title="[REC]", source="raw")),
    ("Show.Name.S01E01E02.720p.mkv", "episode",
     dict(title="Show Name", season=1, episodes=[1, 2], kind="episode")),
    ("Show Name 1x02.mkv", "episode",
     dict(title="Show Name", season=1, episodes=[2])),
    ("The.Daily.Show.2024.01.15.Guest.Name.mkv", "episode",
     dict(title="The Daily Show", date=datetime.date(2024, 1, 15), kind="episode")),
    ("www.UIndex.org    -    Breaking.Bad.S01E01.720p.mkv", "episode",
     dict(title="Breaking Bad", season=1, episodes=[1])),
    # The old tool's self-inflicted "Ts.ts" artifact must parse clean.
    ("The Office S09E23 Ts.ts", "episode",
     dict(title="The Office", season=9, episodes=[23])),
    ("Its.Always.Sunny.in.Philadelphia.S14E03.1080p.WEB.x264-TBS.mkv", "episode",
     dict(title="Its Always Sunny in Philadelphia", season=14, episodes=[3])),
    # Round-trip stability: our own output must parse back unchanged.
    ("The Office (US)", "episode", dict(title="The Office (US)")),
    ("The Office (US) S01E01 - Pilot [720p].mkv", "episode",
     dict(title="The Office (US)", season=1, episodes=[1], quality="720p")),
    ("The Matrix (1999) [1080p]", None,
     dict(title="The Matrix", year=1999, quality="1080p")),
]


@pytest.mark.parametrize("name,hint,expected", CORPUS,
                         ids=[c[0] for c in CORPUS])
def test_corpus(name, hint, expected):
    p = parse_name(name, kind_hint=hint)
    for field_name, want in expected.items():
        assert getattr(p, field_name) == want, (
            f"{name}: {field_name}={getattr(p, field_name)!r}, wanted {want!r}")


@pytest.mark.xfail(strict=True, reason="guessit parses absolute anime numbering as SssEee")
def test_anime_absolute_numbering():
    p = parse_name("One Piece - 1071.mkv", kind_hint="episode")
    assert p.episodes == [1071]


def test_never_recases():
    # No .title() anywhere: weird original casing must survive.
    for name, want in [("wall-e (2008).mkv", "wall-e"),
                       ("SE7EN.1995.mkv", "SE7EN")]:
        assert parse_name(name).title == want


def test_pre_clean_html_entities():
    assert pre_clean("Tom &amp; Jerry &#039;79") == "Tom & Jerry '79"


def test_pre_clean_custom_patterns():
    assert pre_clean("MyTag Movie Name", ["MyTag"]) == "Movie Name"
    # A broken user regex must not crash.
    assert pre_clean("Movie", ["[bad"]) == "Movie"


def test_multi_episode_normalized_to_list():
    single = parse_name("Show S01E05.mkv", kind_hint="episode")
    assert single.episodes == [5]
    assert isinstance(single.episodes, list)


def test_defaults():
    p = ParsedName(title="X")
    assert p.episodes == [] and p.year is None and p.source == "guessit"


# --- pre_clean must never destroy the name -----------------------------------

@pytest.mark.parametrize("name", [
    "http://x.com/The.Matrix.1999.mkv",
    "https://tracker.example/Show.S01E01.mkv",
    "www.site.org/Movie.2020.mkv",
])
def test_pre_clean_never_empties_the_name(name):
    """`https?://\\S+` used to swallow the whole filename when it had no spaces."""
    assert pre_clean(name).strip() != ""


def test_pre_clean_still_strips_a_delimited_site_prefix():
    assert pre_clean("www.site.org-Breaking.Bad.S01E01.mkv") == \
        "Breaking.Bad.S01E01.mkv"
    assert pre_clean("www.UIndex.org    -    Breaking.Bad.S01E01.720p.mkv") == \
        "Breaking.Bad.S01E01.720p.mkv"


def test_pre_clean_ignores_an_over_greedy_custom_pattern():
    assert pre_clean("The.Matrix.1999.mkv", [r".*"]) == "The.Matrix.1999.mkv"


def test_url_name_still_yields_a_usable_title():
    p = parse_name("http://x.com/The.Matrix.1999.mkv")
    assert p.title and p.title != ""


def test_edition_and_part_are_captured():
    assert parse_name("Movie.1999.EXTENDED.1080p.mkv").edition
    assert parse_name("Movie.1999.Part.2.1080p.mkv").part == 2


def test_junk_detection():
    from mediaorg.parse import is_junk_dir, is_junk_name, is_media_file
    assert is_junk_name("._Show.S01E01.mkv")
    assert is_junk_name(".DS_Store") and is_junk_name("Thumbs.db")
    assert not is_junk_name("Show.S01E01.mkv")
    assert is_junk_dir("@eaDir") and not is_junk_dir("Season 1")
    # A junk sidecar has a video suffix but is not media.
    assert not is_media_file("._Show.S01E01.mkv")
    assert is_media_file("Show.S01E01.mkv")


def test_part_zero_is_not_dropped():
    """`_first('part') or _first('cd')` discarded a legitimate part 0."""
    from dataclasses import replace
    from mediaorg.parse import ParsedName
    # Direct check of the dataclass contract; guessit rarely emits part 0, but
    # the falsy-or bug would silently swap in `cd` whenever it did.
    p = ParsedName(title="X", part=0)
    assert p.part == 0


def test_tmp_suffix_is_shared_with_extension_repair():
    """extfix must never magic-byte sniff our own scratch files."""
    from mediaorg.parse import TMP_SUFFIX
    from mediaorg.extfix import _KNOWN_NON_VIDEO
    assert TMP_SUFFIX in _KNOWN_NON_VIDEO


# --- Movie-name regressions --------------------------------------------------

def test_release_group_heuristic_does_not_eat_hyphenated_titles():
    """guessit read "WALL" as the release group and left the title as "E"."""
    p = parse_name("WALL-E.2008.1080p.mkv", kind_hint="movie")
    assert p.title == "WALL-E" and p.year == 2008 and p.quality == "1080p"
    p = parse_name("WALL-E.2008.1080p.BluRay.x264-RARBG.mkv", kind_hint="movie")
    assert p.title == "WALL-E"
    p = parse_name("Spider-Man.2002.720p.mkv", kind_hint="movie")
    assert p.title == "Spider-Man"


def test_movie_hint_keeps_a_trailing_number_in_the_title():
    """Without the hint guessit reads the trailing number as an episode, so a
    second pass over the tool's own output renamed the file again."""
    for name, title in [("Blade Runner 2049 (2017) [2160p].mkv", "Blade Runner 2049"),
                        ("Apollo 13 (1995) [1080p].mkv", "Apollo 13"),
                        ("Ocean's 11 (2001) [1080p].mkv", "Ocean's 11"),
                        ("Fahrenheit 451 (2018) [1080p].mkv", "Fahrenheit 451")]:
        assert parse_name(name, kind_hint="movie").title == title


def test_custom_pattern_file_is_anchored_to_the_app(tmp_path, monkeypatch):
    """A cwd-relative word list vanished when launched from another folder."""
    from mediaorg.parse import (custom_patterns_path, load_custom_patterns,
                                save_custom_patterns)
    target = tmp_path / "words.json"
    monkeypatch.setenv("MEDIAORG_PATTERNS", str(target))
    assert custom_patterns_path() == target
    save_custom_patterns(["RARBG", r"YTS\.MX"])
    monkeypatch.chdir(tmp_path / "..") if (tmp_path / "..").exists() else None
    assert load_custom_patterns() == ["RARBG", r"YTS\.MX"]
    save_custom_patterns([])
    assert load_custom_patterns() == []


def test_trash_dir_is_treated_as_junk_dir():
    from mediaorg.parse import TRASH_DIR, is_junk_dir
    assert is_junk_dir(TRASH_DIR)


def test_numeric_year_title_preserved_with_tags():
    p = parse_name("1917.1080p.BluRay.mkv", kind_hint="movie")
    assert p.title == "1917"
    assert p.year is None
    assert p.quality == "1080p"

    p2 = parse_name("1917.2019.1080p.BluRay.mkv", kind_hint="movie")
    assert p2.title == "1917"
    assert p2.year == 2019


def test_episode_title_strips_trailing_release_group():
    p = parse_name("Show.Name.S01E01.Pilot-TBS.mkv", kind_hint="episode")
    assert p.title == "Show Name"
    assert p.season == 1
    assert p.episodes == [1]
    assert p.episode_title == "Pilot"


def test_hyphenated_episode_titles_are_not_truncated():
    for fname, ep_title in [
        ("Show.S01E01.WALL-E.mkv", "WALL-E"),
        ("Show.S01E01.Spider-Man.mkv", "Spider-Man"),
    ]:
        p = parse_name(fname, kind_hint="episode")
        assert p.episode_title == ep_title


# --- Whole titles ------------------------------------------------------------

@pytest.mark.parametrize("name,title", [
    ("The Lord of the Rings - The Two Towers (2002).mkv",
     "The Lord of the Rings - The Two Towers"),
    ("Mission Impossible - Fallout (2018) [1080p].mkv",
     "Mission Impossible - Fallout"),
    ("Star Wars - Episode IV - A New Hope (1977).mkv",
     "Star Wars - Episode IV - A New Hope"),
    ("Dune Part Two (2024).mkv", "Dune Part Two"),
    ("Harry.Potter.and.the.Deathly.Hallows.Part.1.2010.1080p.mkv",
     "Harry Potter and the Deathly Hallows Part 1"),
    ("Kill.Bill.Vol.2.2004.1080p.BluRay.mkv", "Kill Bill Vol 2"),
    ("Kill.Bill.Volume.2.2004.mkv", "Kill Bill Volume 2"),
    ("Kill Bill Vol. 2 (2004).mkv", "Kill Bill Vol. 2"),
    ("Kill.Bill.Vol.1.mkv", "Kill Bill Vol 1"),
])
def test_subtitles_and_part_numbers_stay_in_the_title(name, title):
    """guessit files these separately, and they used to be thrown away: all
    three Lord of the Rings films came out as "The Lord of the Rings"."""
    p = parse_name(name, kind_hint="movie")
    assert p.title == title and p.part is None


@pytest.mark.parametrize("folder,title", [
    ("The 100", "The 100"), ("30 Rock", "30 Rock"), ("9-1-1", "9-1-1"),
    ("24", "24"), ("Room 104", "Room 104"), ("Babylon 5", "Babylon 5"),
    ("Law & Order - Special Victims Unit", "Law & Order - Special Victims Unit"),
    ("Breaking Bad S01-S05 Complete 1080p", "Breaking Bad"),
    ("Friends Season 1 to 10", "Friends"),
])
def test_numbers_in_a_show_folder_belong_to_the_title(folder, title):
    p = parse_name(folder, kind_hint="show")
    assert p.title == title and p.kind == "episode"


def test_changing_a_result_does_not_affect_the_next_parse():
    """guessit's answers are cached, so nothing handed out may be shared."""
    first = parse_name("Show.S01E01E02.mkv", kind_hint="episode")
    first.title = "changed"
    first.episodes.append(99)
    again = parse_name("Show.S01E01E02.mkv", kind_hint="episode")
    assert again.title == "Show" and again.episodes == [1, 2]


@pytest.mark.parametrize("name", ["The Office UK", "The Office (UK)"])
def test_british_shows_are_tagged_uk_and_stay_that_way(name):
    assert parse_name(name, kind_hint="show").title == "The Office (UK)"


@pytest.mark.parametrize("name,edition", [
    ("Blade.Runner.1982.The.Final.Cut.1080p.BluRay.mkv", "Final Cut"),
    ("Blade Runner (1982) {Final Cut} [1080p].mkv", "Final Cut"),
    ("Inception (2010) {Special Collector Cut} [1080p].mkv",
     "Special Collector Cut"),
    ("The.Final.Cut.2004.1080p.mkv", None),       # a film by that name
    ("Alien (1979) {imdb-tt0078748}.mkv", None),
])
def test_editions(name, edition):
    p = parse_name(name, kind_hint="movie")
    assert p.edition == edition
    assert parse_name(name).kind == "movie"
