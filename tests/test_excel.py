from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from mediaorg import excel, scan
from mediaorg.excel import append_changes, plan_renames, read_library, write_library
from mediaorg.plan import NamingScheme
from mediaorg.scan import scan_movies, scan_tv


def make_movie(root, folder, files):
    d = root / folder
    d.mkdir(parents=True)
    for f in files:
        (d / f).write_text("x")


def test_scan_write_read_roundtrip(tmp_path):
    movies = tmp_path / "Movies"
    make_movie(movies, "The.Matrix.1999.1080p.BluRay.x264-RARBG",
               ["The.Matrix.1999.1080p.BluRay.x264-RARBG.mkv"])
    tv = tmp_path / "TV"
    show = tv / "The.Office.US.S01-S09.COMPLETE"
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "The.Office.S01E01.720p.mkv").write_text("x")

    movie_rows = scan_movies(movies)
    tv_rows = scan_tv(tv)
    assert movie_rows[0]['Title'] == "The Matrix"
    assert movie_rows[0]['Year'] == 1999
    assert tv_rows[0]['Season'] == 1 and tv_rows[0]['Episode'] == 1
    assert tv_rows[0]['Episode File'] == "Season 1/The.Office.S01E01.720p.mkv"

    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, movie_rows, tv_rows, movies, tv)
    df_movies, df_tv, meta = read_library(xlsx)
    assert df_movies is not None and len(df_movies) == 1
    assert df_tv is not None and len(df_tv) == 1
    assert meta['Movies Path'] == str(movies)
    assert 'Last Scan' in meta


def test_scan_is_read_only(tmp_path):
    movies = tmp_path / "Movies"
    movies.mkdir()
    (movies / "Loose.Movie.2020.mkv").write_text("x")  # loose file at root
    before = sorted(str(p) for p in tmp_path.rglob("*"))
    scan_movies(movies)
    assert sorted(str(p) for p in tmp_path.rglob("*")) == before


def test_fixed_column_overrides_flow_into_plan(tmp_path):
    movies = tmp_path / "Movies"
    make_movie(movies, "Teh.Matirx.1999.1080p", ["Teh.Matirx.1999.1080p.mkv"])
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, scan_movies(movies), [], movies, None)

    # User fixes the garbled title in Excel.
    wb = openpyxl.load_workbook(xlsx)
    ws = wb['Movies']
    headers = [c.value for c in ws[1]]
    ws.cell(row=2, column=headers.index('Title Fixed') + 1, value="The Matrix")
    wb.save(xlsx)

    df_movies, df_tv, _ = read_library(xlsx)
    plan = plan_renames(df_movies, movies, df_tv, None, NamingScheme())
    dsts = sorted(o.dst.relative_to(movies).as_posix() for o in plan.ops)
    assert dsts == [
        "Teh.Matirx.1999.1080p/The Matrix (1999) [1080p].mkv",
        "The Matrix (1999) [1080p]",
    ]
    # Children before parents: file rename precedes folder rename.
    assert plan.ops[0].src.name == "Teh.Matirx.1999.1080p.mkv"
    assert plan.ops[-1].src.name == "Teh.Matirx.1999.1080p"


def test_plan_renames_idempotent_when_clean(tmp_path):
    movies = tmp_path / "Movies"
    make_movie(movies, "The Matrix (1999) [1080p]",
               ["The Matrix (1999) [1080p].mkv"])
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, scan_movies(movies), [], movies, None)
    df_movies, _, _ = read_library(xlsx)
    plan = plan_renames(df_movies, movies, None, None, NamingScheme())
    assert plan.ops == []


def test_tv_rename_children_first_and_season_year(tmp_path):
    tv = tmp_path / "TV"
    show = tv / "The.Office.US.1080p.WEB"
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "The.Office.S01E01.Pilot.720p.mkv").write_text("x")
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, [], scan_tv(tv), None, tv)

    _, df_tv, _ = read_library(xlsx)
    scheme = NamingScheme()
    scheme.tv_season_include_year = False
    plan = plan_renames(None, None, df_tv, tv, scheme)
    kinds = [(o.src.name, o.dst.name) for o in plan.ops]
    # Episode renamed in place, then show folder renamed; episode name keeps
    # show title + code + episode title.
    assert kinds[0][1] == "The Office (US) S01E01 - Pilot [720p].mkv"
    assert kinds[-1] == ("The.Office.US.1080p.WEB", "The Office (US)")
    for op in plan.ops:
        assert op.dst.parent == op.src.parent  # pure renames only


def test_companions_renamed_with_their_episode(tmp_path):
    tv = tmp_path / "TV"
    show = tv / "Show"
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "Show.S01E01.720p.mkv").write_text("x")
    (show / "Season 1" / "Show.S01E01.en.srt").write_text("x")  # code match
    (show / "Season 1" / "Show.S01E02.mkv").write_text("x")
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, [], scan_tv(tv), None, tv)
    _, df_tv, _ = read_library(xlsx)
    plan = plan_renames(None, None, df_tv, tv, NamingScheme())
    names = {o.src.name: o.dst.name for o in plan.ops}
    assert names["Show.S01E01.en.srt"] == "Show S01E01 [720p].en.srt"


def test_a_numbered_sibling_is_not_a_companion(tmp_path):
    """"Film10.en" starts with "Film1" but belongs to a different film.

    Movies have no SxxEyy code to fall back on, so the prefix test is the only
    thing standing between Film1's rename and Film10's subtitle.
    """
    root = tmp_path / "Movies"
    root.mkdir()
    for name in ("Film1.mkv", "Film1.en.srt", "Film10.en.srt"):
        (root / name).write_text(name)

    ops = excel._companion_ops(root / "Film1.mkv", "Film1.mkv", "Pilot.mkv")

    assert {o.src.name: o.dst.name for o in ops} == {
        "Film1.en.srt": "Pilot.en.srt"}


def test_a_longer_title_keeps_its_own_sidecar(tmp_path):
    """Two cuts of one film share a folder; the specific one owns the subtitle.

    ".2010.1080p.en" is a valid tail of both "Inception" and
    "Inception.2010.1080p", so without longest-match the plain film claims a
    subtitle belonging to the other cut.
    """
    root = tmp_path / "Movies"
    root.mkdir()
    for name in ("Inception.mkv", "Inception.2010.1080p.mkv",
                 "Inception.2010.1080p.en.srt"):
        (root / name).write_text(name)

    plain = excel._companion_ops(root / "Inception.mkv", "Inception.mkv",
                                 "Inception (2010).mkv")
    specific = excel._companion_ops(root / "Inception.2010.1080p.mkv",
                                    "Inception.2010.1080p.mkv",
                                    "Inception (2010) [1080p].mkv")

    assert plain == []          # not this film's subtitle
    assert {o.src.name: o.dst.name for o in specific} == {
        "Inception.2010.1080p.en.srt": "Inception (2010) [1080p].en.srt"}


def test_a_repack_sidecar_stays_with_the_repack(tmp_path):
    """The episode-code fallback must not re-claim what longest-match rejected."""
    root = tmp_path / "TV"
    root.mkdir()
    for name in ("Show.S01E01.mkv", "Show.S01E01.REPACK.mkv",
                 "Show.S01E01.REPACK.en.srt"):
        (root / name).write_text(name)

    ops = excel._companion_ops(root / "Show.S01E01.mkv", "Show.S01E01.mkv",
                               "Show S01E01.mkv")

    assert ops == []


def test_show_root_scan_does_not_rename_season_folders_as_shows(tmp_path):
    # Scanner pointed at a single show's root: "Show Folder" == "Season 1".
    root = tmp_path / "The Office"
    (root / "Season 1").mkdir(parents=True)
    (root / "Season 1" / "The.Office.S01E01.mkv").write_text("x")
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, [], scan_tv(root), None, root)
    _, df_tv, _ = read_library(xlsx)
    plan = plan_renames(None, None, df_tv, root, NamingScheme())
    # No op may rename the "Season 1" folder into a show-style name.
    for op in plan.ops:
        assert op.src.name != "Season 1"


def test_append_mode_dedupes(tmp_path):
    movies = tmp_path / "Movies"
    make_movie(movies, "Movie.A.2020", ["Movie.A.2020.mkv"])
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, scan_movies(movies), [], movies, None)
    make_movie(movies, "Movie.B.2021", ["Movie.B.2021.mkv"])
    write_library(xlsx, scan_movies(movies), [], movies, None, append=True)
    df_movies, _, _ = read_library(xlsx)
    assert sorted(df_movies['Folder Name']) == ["Movie.A.2020", "Movie.B.2021"]
    assert len(df_movies) == 2


def test_append_changes_sheet(tmp_path):
    xlsx = tmp_path / "lib.xlsx"
    write_library(xlsx, [{'Folder Name': 'X', 'Title': 'X'}], [], None, None)
    entries = [{'op': 'move', 'src': '/a/old.mkv', 'dst': '/a/new.mkv', 'ts': 1700000000.0}]
    append_changes(xlsx, entries)
    append_changes(xlsx, entries)
    df = pd.read_excel(xlsx, sheet_name='Changes')
    assert len(df) == 2
    assert df.iloc[0]['From'] == '/a/old.mkv'
    # Other sheets survived the append.
    assert read_library(xlsx)[0] is not None


def test_root_show_rows_use_selected_folder_name(tmp_path):
    # Recursive TV scans record root-level episodes with Show Folder '.'
    # — the rename planner must use the selected folder's name as the
    # title and never rename the root itself (PR review regression).
    import pandas as pd
    root = tmp_path / "The Office"
    root.mkdir()
    (root / "The.Office.S01E01.720p.mkv").write_text("x")
    df_tv = pd.DataFrame([{
        'Show Folder': '.', 'Folder Fixed': '',
        'Title': 'The Office', 'Title Fixed': '',
        'Season': 1, 'Season Year': '', 'Episode': 1,
        'Episode File': 'The.Office.S01E01.720p.mkv', 'File Fixed': '',
        'Quality': '720p', 'Quality Fixed': '', 'Size (GB)': 0.0,
    }])
    plan = plan_renames(None, None, df_tv, root, NamingScheme())
    names = {o.src.name: o.dst.name for o in plan.ops}
    assert names["The.Office.S01E01.720p.mkv"] == "The Office S01E01 [720p].mkv"
    # The selected root folder itself is never a rename target.
    assert all(o.src != root for o in plan.ops)


# --- Routing / naming regressions -------------------------------------------

import unicodedata


def test_unclassifiable_files_are_not_renamed_to_s00e00(tmp_path):
    """Extras and misplaced movies used to become 'Show S00E00.mkv'."""
    show = tmp_path / "Show"
    (show / "Extras").mkdir(parents=True)
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "Show.S01E01.mkv").write_text("x")
    (show / "Extras" / "Behind The Scenes.mkv").write_text("x")

    rows = scan.scan_recursive_tv(tmp_path)
    unclassified = [r for r in rows if r['Season'] == '']
    assert unclassified, "expected the extra to be recorded as unclassified"

    df_tv = pd.DataFrame(rows)
    plan = excel.plan_renames(None, None, df_tv, tmp_path, NamingScheme())
    touched = {str(o.src) for o in plan.ops}
    assert not any("Behind The Scenes" in t for t in touched)


def test_appledouble_does_not_block_the_real_rename(tmp_path):
    """The sidecar collided with its episode and both got skipped."""
    season = tmp_path / "Show" / "Season 1"
    season.mkdir(parents=True)
    (season / "Show.S01E01.1080p.mkv").write_text("real")
    (season / "._Show.S01E01.1080p.mkv").write_text("junk")

    rows = scan.scan_tv(tmp_path)
    assert len(rows) == 1, rows
    df_tv = pd.DataFrame(rows)
    plan = excel.plan_renames(None, None, df_tv, tmp_path, NamingScheme())
    assert any(o.dst.name == "Show S01E01 [1080p].mkv" for o in plan.ops)
    assert plan.skipped == []


def test_zero_padded_season_folder_gets_normalized(tmp_path):
    show = tmp_path / "Show"
    (show / "Season 01").mkdir(parents=True)
    (show / "Season 01" / "Show.S01E01.mkv").write_text("x")

    rows = scan.scan_tv(tmp_path)
    df_tv = pd.DataFrame(rows)
    scheme = NamingScheme()
    scheme.tv_season_include_year = False
    plan = excel.plan_renames(None, None, df_tv, tmp_path, scheme)
    assert any(o.src.name == "Season 01" and o.dst.name == "Season 1"
               for o in plan.ops), [str(o.dst) for o in plan.ops]


def test_seasoning_show_is_not_a_season_folder(tmp_path):
    """_SEASONISH_DIR was an unanchored substring search."""
    show = tmp_path / "Seasoning Show"
    show.mkdir()
    (show / "Seasoning.Show.S01E01.mkv").write_text("x")
    rows = scan.scan_tv(tmp_path)
    assert [r['Show Folder'] for r in rows] == ["Seasoning Show"]
    assert rows[0]['Season'] == 1


def test_accented_titles_converge_after_one_pass(tmp_path):
    """NFD from the filesystem vs NFC from the builders re-renamed forever."""
    folder = tmp_path / unicodedata.normalize("NFD", "Amélie (2001) [1080p]")
    folder.mkdir()
    (folder / unicodedata.normalize("NFD", "Amélie (2001) [1080p].mkv")).write_text("x")

    rows = scan.scan_movies(tmp_path)
    df = pd.DataFrame(rows)
    plan = excel.plan_renames(df, tmp_path, None, None, NamingScheme())
    assert plan.ops == [], [f"{o.src} -> {o.dst}" for o in plan.ops]


def test_spreadsheet_overrides_are_sanitized(tmp_path):
    """'Folder Fixed' was taken verbatim, so a raw ':' reached the destination."""
    folder = tmp_path / "Movie.2020"
    folder.mkdir()
    (folder / "Movie.2020.mkv").write_text("x")
    rows = scan.scan_movies(tmp_path)
    df = pd.DataFrame(rows)
    df.loc[0, 'Folder Fixed'] = 'Movie: Part 2'
    plan = excel.plan_renames(df, tmp_path, None, None, NamingScheme())
    folder_ops = [o for o in plan.ops if o.src == folder]
    assert folder_ops and ':' not in folder_ops[0].dst.name
    assert folder_ops[0].dst.name == "Movie Part 2"


def test_date_based_show_is_visible_to_the_structured_scan(tmp_path):
    """These were dropped entirely, then resurfaced as S00E00."""
    show = tmp_path / "The Daily Show"
    (show / "Season 2024").mkdir(parents=True)
    (show / "Season 2024" / "The.Daily.Show.2024.01.15.Guest.mkv").write_text("x")
    rows = scan.scan_tv(tmp_path)
    assert rows and rows[0]['Episode File'], rows
    assert rows[0]['Season'] == 2024


def test_specials_folder_is_scanned_as_season_zero(tmp_path):
    show = tmp_path / "Show"
    (show / "Specials").mkdir(parents=True)
    (show / "Specials" / "Christmas Special.mkv").write_text("x")
    rows = scan.scan_tv(tmp_path)
    assert [r['Season'] for r in rows] == [0]


def test_sheet_relative_paths_use_forward_slashes(tmp_path):
    show = tmp_path / "Show"
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "Show.S01E01.mkv").write_text("x")
    rows = scan.scan_tv(tmp_path)
    assert rows[0]['Episode File'] == "Season 1/Show.S01E01.mkv"
    assert "\\" not in rows[0]['Episode File']


def test_specials_are_not_given_an_invented_name(tmp_path):
    """A file with no episode number would become 'Show S00.mkv' — and two of
    them would collide and both be skipped."""
    show = tmp_path / "Show"
    (show / "Specials").mkdir(parents=True)
    (show / "Specials" / "Christmas Special.mkv").write_text("x")
    (show / "Specials" / "Behind The Scenes.mkv").write_text("x")

    rows = scan.scan_tv(tmp_path)
    assert len(rows) == 2 and all(r['Season'] == 0 for r in rows)
    plan = excel.plan_renames(None, None, pd.DataFrame(rows), tmp_path,
                              NamingScheme())
    assert plan.ops == [] and plan.skipped == []


def test_file_fixed_keeps_a_dotted_title(tmp_path):
    """Path.suffix on "Show S01E01 - Mr. Robot" is ". Robot", so a blanket
    suffix strip truncated the override to "Show S01E01 - Mr.mkv"."""
    show = tmp_path / "Show"
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "Show.S01E01.mkv").write_text("x")

    rows = scan.scan_tv(tmp_path)
    df_tv = pd.DataFrame(rows)
    df_tv.loc[0, 'File Fixed'] = 'Show S01E01 - Mr. Robot'
    plan = excel.plan_renames(None, None, df_tv, tmp_path, NamingScheme())
    assert [o.dst.name for o in plan.ops] == ['Show S01E01 - Mr. Robot.mkv']


def test_file_fixed_still_strips_a_real_media_extension(tmp_path):
    show = tmp_path / "Show"
    (show / "Season 1").mkdir(parents=True)
    (show / "Season 1" / "Show.S01E01.mkv").write_text("x")

    rows = scan.scan_tv(tmp_path)
    df_tv = pd.DataFrame(rows)
    df_tv.loc[0, 'File Fixed'] = 'Renamed Episode.mkv'
    plan = excel.plan_renames(None, None, df_tv, tmp_path, NamingScheme())
    assert [o.dst.name for o in plan.ops] == ['Renamed Episode.mkv']


# --- Nested show layouts -----------------------------------------------------

def test_scan_tv_finds_a_show_behind_a_wrapper_folder(tmp_path):
    """Scanning only the top level recorded the *genre* as the show, with no
    episodes and the genre's name as the title."""
    tv = tmp_path / "TV"
    (tv / "Genre" / "Show" / "Season 1").mkdir(parents=True)
    (tv / "Genre" / "Show" / "Season 1" / "Show.S01E01.mkv").write_text("x")

    rows = scan_tv(tv)
    assert len(rows) == 1
    assert rows[0]["Show Folder"] == "Genre/Show"
    assert rows[0]["Title"] == "Show"
    assert rows[0]["Season"] == 1
    assert rows[0]["Episode File"] == "Season 1/Show.S01E01.mkv"


def test_nested_show_title_comes_from_the_show_not_the_path(tmp_path):
    """plan_renames parsed the whole relative path, so the wrapper folders
    leading to a show could end up supplying its title."""
    tv = tmp_path / "TV"
    season = tv / "Genre" / "Sub" / "Show" / "Season 1"
    season.mkdir(parents=True)
    (season / "Show.S01E01.1080p.mkv").write_text("x")

    rows = scan_tv(tv)
    plan = plan_renames(None, None, pd.DataFrame(rows), str(tv), NamingScheme())
    dsts = [op.dst.name for op in plan.ops]
    assert "Show S01E01 [1080p].mkv" in dsts


def test_nested_show_rename_stays_in_place(tmp_path):
    """A renamed nested show must keep its parent directories."""
    tv = tmp_path / "TV"
    season = tv / "Genre" / "Show.Name.2019" / "Season 1"
    season.mkdir(parents=True)
    (season / "Show.Name.S01E01.mkv").write_text("x")

    rows = scan_tv(tv)
    plan = plan_renames(None, None, pd.DataFrame(rows), str(tv), NamingScheme())
    show_ops = [op for op in plan.ops if op.src == tv / "Genre" / "Show.Name.2019"]
    assert len(show_ops) == 1
    assert show_ops[0].dst.parent == tv / "Genre"


def test_scan_tv_still_reports_folders_with_no_episodes(tmp_path):
    """Placeholder rows are what trigger the recursive fallback in run_scan."""
    tv = tmp_path / "TV"
    (tv / "Empty Show").mkdir(parents=True)
    (tv / "Real Show" / "Season 1").mkdir(parents=True)
    (tv / "Real Show" / "Season 1" / "Real.S01E01.mkv").write_text("x")

    rows = scan_tv(tv)
    by_folder = {r["Show Folder"]: r for r in rows}
    assert by_folder["Empty Show"]["Episode File"] == ""
    assert by_folder["Real Show"]["Episode File"] == "Season 1/Real.S01E01.mkv"


def test_unexplained_subtree_under_a_wrapper_still_gets_a_row(tmp_path):
    """Coverage is per subtree, not per top-level branch.

    Marking the whole of "Genre" covered as soon as one show was found there
    left any other unrecognised subtree under it with no row and no recursive
    fallback — silently invisible in the spreadsheet.
    """
    tv = tmp_path / "TV"
    (tv / "Genre" / "Real Show" / "Season 1").mkdir(parents=True)
    (tv / "Genre" / "Real Show" / "Season 1" / "RS.S01E01.mkv").write_text("x")
    (tv / "Genre" / "Odd Layout" / "disc").mkdir(parents=True)
    (tv / "Genre" / "Odd Layout" / "disc" / "whatever.mkv").write_text("x")

    rows = scan_tv(tv)
    by_folder = {r["Show Folder"]: r for r in rows}
    assert by_folder["Genre/Real Show"]["Episode File"] == "Season 1/RS.S01E01.mkv"
    assert by_folder["Genre/Odd Layout"]["Episode File"] == ""


def test_wrapper_dirs_on_the_way_to_a_show_are_not_reported_as_gaps(tmp_path):
    """"Genre" itself leads to a show, so it is explained and needs no row."""
    tv = tmp_path / "TV"
    (tv / "Genre" / "Show" / "Season 1").mkdir(parents=True)
    (tv / "Genre" / "Show" / "Season 1" / "S.S01E01.mkv").write_text("x")

    rows = scan_tv(tv)
    assert [r["Show Folder"] for r in rows] == ["Genre/Show"]


def test_scan_sees_episodes_in_a_dump_subfolder(tmp_path):
    """The scanner and the organizer must agree about what a show contains.

    scan_tv only walked top-level files and season-ish folders, so an episode
    in "Disc 1" was invisible — while the organizer would happily move it. A
    scan-then-rename run (menu [1] or [5], no organize step) skipped it, and
    the recursive fallback never fired because the show had other episodes.
    """
    tv = tmp_path / "TV"
    (tv / "Show" / "Season 1").mkdir(parents=True)
    (tv / "Show" / "Season 1" / "Show.S01E01.mkv").write_text("x")
    (tv / "Show" / "Disc 1").mkdir(parents=True)
    (tv / "Show" / "Disc 1" / "Show.S01E02.mkv").write_text("x")

    files = {r["Episode File"] for r in scan_tv(tv)}
    assert files == {"Season 1/Show.S01E01.mkv", "Disc 1/Show.S01E02.mkv"}


def test_a_nested_show_is_not_absorbed_into_its_parent(tmp_path):
    """A subfolder with season folders of its own is a show, not a dump."""
    tv = tmp_path / "TV"
    (tv / "Show").mkdir(parents=True)
    (tv / "Show" / "Show.S01E01.mkv").write_text("x")
    (tv / "Show" / "Other Show" / "Season 1").mkdir(parents=True)
    (tv / "Show" / "Other Show" / "Season 1" / "Other.S01E01.mkv").write_text("x")

    rows = {r["Show Folder"]: r["Episode File"] for r in scan_tv(tv)}
    assert rows == {"Show": "Show.S01E01.mkv",
                    "Show/Other Show": "Season 1/Other.S01E01.mkv"}


# --- Movie rename regressions ------------------------------------------------

def test_movie_renames_converge_on_a_second_pass(tmp_path):
    """Titles ending in a number were degraded by every run after the first:
    "Blade Runner 2049" lost its number, "300" grew a "() [1080p]" each time."""
    movies = tmp_path / "Movies"
    for folder, f in [("Blade.Runner.2049.2017.2160p", "Blade.Runner.2049.2017.2160p.mkv"),
                      ("300.2006.1080p", "300.2006.1080p.mkv"),
                      ("Apollo.13.1995.1080p", "Apollo.13.1995.1080p.mkv")]:
        make_movie(movies, folder, [f])

    for _ in range(2):
        rows = scan_movies(movies)
        plan = plan_renames(pd.DataFrame(rows), str(movies), None, None,
                            NamingScheme())
        for op in plan.ops:
            op.dst.parent.mkdir(parents=True, exist_ok=True)
            op.src.rename(op.dst)

    names = sorted(p.name for p in movies.rglob("*.mkv"))
    assert names == ["300 (2006) [1080p].mkv",
                     "Apollo 13 (1995) [1080p].mkv",
                     "Blade Runner 2049 (2017) [2160p].mkv"]
    # A third pass must plan nothing at all.
    rows = scan_movies(movies)
    assert plan_renames(pd.DataFrame(rows), str(movies), None, None,
                        NamingScheme()).ops == []


def test_a_comma_in_a_lone_filename_is_not_a_separator(tmp_path):
    """Splitting on the comma made two phantom sources, both skipped as
    missing, so the file was silently never renamed."""
    movies = tmp_path / "Movies"
    make_movie(movies, "Crouching Tiger Hidden Dragon (2000)",
               ["Crouching Tiger, Hidden Dragon.mkv"])
    rows = scan_movies(movies)
    plan = plan_renames(pd.DataFrame(rows), str(movies), None, None,
                        NamingScheme())
    assert plan.skipped == []
    assert any(op.dst.name == "Crouching Tiger, Hidden Dragon (2000).mkv"
               for op in plan.ops)


def test_legacy_comma_joined_list_still_splits(tmp_path):
    assert excel._video_files({'Video Files': 'A.2001.mkv, B.2002.mkv'}) == \
        ['A.2001.mkv', 'B.2002.mkv']
    assert excel._video_files({'Video Files': 'Crouching Tiger, Hidden Dragon.mkv'}) == \
        ['Crouching Tiger, Hidden Dragon.mkv']
    assert excel._video_files({'Video Files': 'A.mkv | B.mkv'}) == ['A.mkv', 'B.mkv']
    assert excel._video_files({'Video Files': ''}) == []


def test_root_level_files_do_not_plan_a_rename_of_the_library_root(tmp_path):
    """A recursive scan records root-level files under '.', which was then
    treated as a folder to rename — a move of the root into itself."""
    from mediaorg.scan import scan_recursive
    movies = tmp_path / "Movies"
    movies.mkdir()
    (movies / "Inception.2010.1080p.mkv").write_text("x")

    rows = scan_recursive(movies)
    plan = plan_renames(pd.DataFrame(rows), str(movies), None, None,
                        NamingScheme())
    assert all(op.src != movies for op in plan.ops if op.src)
    assert [op.dst.name for op in plan.ops] == ["Inception (2010) [1080p].mkv"]


def test_llm_quality_is_applied(tmp_path):
    """The prompt asks for quality and the parser returns it, but it used to
    be dropped, so an LLM-resolved name came out with no [1080p]."""
    movies = tmp_path / "Movies"
    make_movie(movies, "hopeless.name.xyz", ["hopeless.name.xyz.mkv"])
    llm_results = {
        "hopeless.name.xyz": {"title": "Hopeless Name", "year": "2011",
                              "quality": "1080p"},
        "hopeless.name.xyz.mkv": {"title": "Hopeless Name", "year": "2011",
                                  "quality": "1080p"},
    }
    rows = scan_movies(movies)
    plan = plan_renames(pd.DataFrame(rows), str(movies), None, None,
                        NamingScheme(), llm_results)
    assert sorted(op.dst.name for op in plan.ops) == \
        ["Hopeless Name (2011) [1080p]", "Hopeless Name (2011) [1080p].mkv"]


def test_plan_renames_deepest_first_nested_shows_and_collections(tmp_path):
    from mediaorg.scan import scan_recursive, scan_recursive_tv

    movies = tmp_path / "Movies"
    make_movie(movies, "Collection.2020", ["Collection.2020.mkv"])
    make_movie(movies / "Collection.2020", "Inner.Film.2021",
               ["Inner.Film.2021.mkv"])
    m_rows = scan_recursive(movies)
    m_plan = plan_renames(pd.DataFrame(m_rows), str(movies), None, None,
                          NamingScheme())
    for op in m_plan.ops:
        op.dst.parent.mkdir(parents=True, exist_ok=True)
        op.src.rename(op.dst)
    assert (movies / "Collection (2020)" / "Inner Film (2021)" / "Inner Film (2021).mkv").exists()

    tv = tmp_path / "TV"
    (tv / "Parent.Show" / "Season 1").mkdir(parents=True)
    (tv / "Parent.Show" / "Season 1" / "Parent.Show.S01E01.mkv").write_text("v")
    (tv / "Parent.Show" / "Spinoff.Show" / "Season 1").mkdir(parents=True)
    (tv / "Parent.Show" / "Spinoff.Show" / "Season 1" / "Spinoff.Show.S01E01.mkv").write_text("v")
    t_rows = scan_recursive_tv(tv)
    t_plan = plan_renames(None, None, pd.DataFrame(t_rows), str(tv),
                          NamingScheme())
    for op in t_plan.ops:
        op.dst.parent.mkdir(parents=True, exist_ok=True)
        op.src.rename(op.dst)
    assert (tv / "Parent Show" / "Spinoff Show" / "Season 1" / "Spinoff Show S01E01.mkv").exists()


def test_tv_overrides_on_non_first_row_still_apply(tmp_path):
    tv = tmp_path / "TV"
    show = tv / "raw.show" / "Season 1"
    show.mkdir(parents=True)
    (show / "raw.show.S01E01.mkv").write_text("v")
    (show / "raw.show.S01E02.mkv").write_text("v")

    rows = scan_tv(tv)
    df_tv = pd.DataFrame(rows)
    # Put overrides only on the second row
    df_tv.loc[1, 'Title Fixed'] = 'Custom Show'
    df_tv.loc[1, 'Folder Fixed'] = 'Custom Show Folder'
    df_tv.loc[1, 'Season Year'] = '2022'

    plan = plan_renames(None, None, df_tv, str(tv), NamingScheme())
    dsts = [str(op.dst) for op in plan.ops]
    assert any(d.endswith("Custom Show Folder") for d in dsts)
    assert any(d.endswith("Season 1 (2022)") for d in dsts)
    assert any(d.endswith("Custom Show S01E01.mkv") for d in dsts)


def test_write_library_append_deduplicates_mixed_season_episode_types(tmp_path):
    tv = tmp_path / "TV"
    s = tv / "Show" / "Season 1"
    s.mkdir(parents=True)
    (s / "Show.S01E01.mkv").write_text("v")
    xlsx = tmp_path / "lib.xlsx"

    rows = scan_tv(tv)
    excel.write_library(xlsx, [], rows, None, str(tv), append=False)
    df_m, df_t, _ = excel.read_library(xlsx)
    assert len(df_t) == 1
    excel.write_library(xlsx, [], rows, None, str(tv), append=True)
    _, df_t2, _ = excel.read_library(xlsx)
    assert len(df_t2) == 1


def test_movies_files_fixed_and_multi_quality_preserved(tmp_path):
    movies = tmp_path / "Movies"
    make_movie(movies, "Dune (2021)",
               ["Dune.2021.1080p.mkv", "Dune.2021.2160p.mkv"])
    rows = scan_movies(movies)
    df_m = pd.DataFrame(rows)
    # Row should keep blank Quality when files differ, preserving each file's quality
    plan = plan_renames(df_m, str(movies), None, None, NamingScheme())
    dst_names = sorted(op.dst.name for op in plan.ops)
    assert "Dune (2021) [1080p].mkv" in dst_names
    assert "Dune (2021) [2160p].mkv" in dst_names

    # Explicit 1-to-1 Files Fixed overrides take precedence
    df_m.loc[0, 'Files Fixed'] = "Dune Custom 1080 | Dune Custom 2160"
    plan2 = plan_renames(df_m, str(movies), None, None, NamingScheme())
    dst_names2 = sorted(op.dst.name for op in plan2.ops)
    assert "Dune Custom 1080.mkv" in dst_names2
    assert "Dune Custom 2160.mkv" in dst_names2


def test_companion_ops_multi_episode_tail_and_boundary_and_zero_size(tmp_path):
    d = tmp_path / "Show" / "Season 1"
    d.mkdir(parents=True)
    vid = d / "Show.S01E01-E02.mkv"
    sub = d / "Show.S01E01-E02.en.srt"
    vid.write_text("v")
    sub.write_text("s")
    ops = excel._companion_ops(vid, vid.name, "Show - S01E01-E02.mkv")
    assert [op.dst.name for op in ops] == ["Show - S01E01-E02.en.srt"]

    # Prefix boundary check: Up.2009 must not steal Uptown.Girls.2003.srt
    m = tmp_path / "Movies" / "Up (2009)"
    m.mkdir(parents=True)
    up = m / "Up.2009.mkv"
    other = m / "Uptown.Girls.2003.srt"
    up.write_text("v")
    other.write_text("s")
    assert excel._companion_ops(up, up.name, "Up (2009).mkv") == []

    # 0.0 size must be omitted when movie_file_include_size=True
    m2 = tmp_path / "Movies2"
    make_movie(m2, "ZeroFilm (2020)", ["ZeroFilm (2020).mkv"])
    (m2 / "ZeroFilm (2020)" / "ZeroFilm (2020).mkv").write_bytes(b"")
    rows = scan_movies(m2)
    scheme = NamingScheme()
    scheme.movie_file_include_size = True
    p = plan_renames(pd.DataFrame(rows), str(m2), None, None, scheme)
    assert p.ops == []


def test_companion_ops_multi_ep_mismatch_and_preserve_fixed_on_append(tmp_path, monkeypatch):
    # Prefix fails (video has 1080p), episode code fallback must strip full S01E01-E02
    # and contiguous S01E01E02 alike.
    d = tmp_path / "Show" / "Season 1"
    d.mkdir(parents=True)
    vid = d / "Show.S01E01-E02.1080p.mkv"
    sub = d / "Show.S01E01-E02.en.srt"
    vid.write_text("v")
    sub.write_text("s")
    ops = excel._companion_ops(vid, vid.name, "Show S01E01-E02 [1080p].mkv")
    assert [op.dst.name for op in ops] == ["Show S01E01-E02 [1080p].en.srt"]

    d_contig = tmp_path / "Show" / "Season 2"
    d_contig.mkdir(parents=True)
    vid_c = d_contig / "Show.S01E01E02.1080p.mkv"
    sub_c = d_contig / "Show.S01E01E02.en.srt"
    vid_c.write_text("v")
    sub_c.write_text("s")
    ops_c = excel._companion_ops(vid_c, vid_c.name, "Show S01E01-E02 [1080p].mkv")
    assert [op.dst.name for op in ops_c] == ["Show S01E01-E02 [1080p].en.srt"]

    # _companion_ops tolerates OSError on e.is_file() and still sees flaky longer video stems
    import os
    m_flaky = tmp_path / "FlakyMovie"
    m_flaky.mkdir(parents=True)
    short_vid = m_flaky / "Film.2020.mkv"
    long_vid = m_flaky / "Film.2020.Extended.mkv"
    short_sub = m_flaky / "Film.2020.en.srt"
    long_sub = m_flaky / "Film.2020.Extended.en.srt"
    stale_sub = m_flaky / "stale.srt"
    for p in (short_vid, long_vid, short_sub, long_sub, stale_sub):
        p.write_text("x")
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

    monkeypatch.setattr(
        os, "scandir",
        lambda path=".", *a, **kw: [FlakyEntry(e) for e in real_scandir(path, *a, **kw)]
    )
    flaky_ops = excel._companion_ops(short_vid, short_vid.name, "Film (2020).mkv")
    assert [op.dst.name for op in flaky_ops] == ["Film (2020).en.srt"]
    monkeypatch.setattr(os, "scandir", real_scandir)

    # Files Fixed comma support, partial pipe override, & mismatched count skipped reason
    movies = tmp_path / "Movies"
    make_movie(movies, "Dune (2021)", ["Dune.1080p.mkv", "Dune.2160p.mkv"])
    rows = scan_movies(movies)
    df_m = pd.DataFrame(rows)
    df_m.loc[0, 'Files Fixed'] = "Dune One, Dune Two"
    plan_comma = plan_renames(df_m, str(movies), None, None, NamingScheme())
    assert {"Dune One.mkv", "Dune Two.mkv"}.issubset(
        {op.dst.name for op in plan_comma.ops}
    )

    movies3 = tmp_path / "Movies3"
    make_movie(movies3, "Trilogy (2021)",
               ["FilmA.2021.1080p.mkv", "FilmB.2021.1080p.mkv", "FilmC.2021.1080p.mkv"])
    rows3 = scan_movies(movies3)
    df_m3 = pd.DataFrame(rows3)
    df_m3.loc[0, 'Files Fixed'] = "New One | | New Three"
    plan_partial = plan_renames(df_m3, str(movies3), None, None, NamingScheme())
    partial_dsts = {op.dst.name for op in plan_partial.ops}
    assert {"New One.mkv", "FilmB (2021) [1080p].mkv", "New Three.mkv"}.issubset(partial_dsts)

    df_m.loc[0, 'Files Fixed'] = "Only One Override"
    plan_bad = plan_renames(df_m, str(movies), None, None, NamingScheme())
    assert any("Files Fixed" in reason for _, reason in plan_bad.skipped)

    # write_library(..., append=True) preserves hand-edited '... Fixed' columns
    xlsx = tmp_path / "lib.xlsx"
    excel.write_library(xlsx, rows, [], str(movies), None, append=False)
    df_saved, _, _ = excel.read_library(xlsx)
    df_saved['Title Fixed'] = 'Hand Edited Dune'
    with pd.ExcelWriter(xlsx, engine='openpyxl', mode='a', if_sheet_exists='replace') as w:
        df_saved.to_excel(w, sheet_name='Movies', index=False)
    excel.write_library(xlsx, rows, [], str(movies), None, append=True)
    df_after, _, _ = excel.read_library(xlsx)
    assert df_after.loc[0, 'Title Fixed'] == 'Hand Edited Dune'


def test_season_folders_do_not_inherit_the_shows_first_year(tmp_path, touch):
    """Every season of "Breaking Bad (2008)" used to be labelled (2008)."""
    from mediaorg.execute import execute
    from mediaorg.scan import scan_tv

    show = tmp_path / "Breaking Bad (2008)"
    touch(show / "Season 1" / "Breaking.Bad.S01E01.mkv")
    touch(show / "Season 2" / "Breaking.Bad.S02E01.2009.mkv")   # its own year
    touch(show / "Season 3" / "Breaking.Bad.2008.S03E01.mkv")   # the show's
    touch(show / "Season 5 (2008)" / "Breaking.Bad.S05E01.mkv")  # named by us

    def plan():
        return plan_renames(None, None, pd.DataFrame(scan_tv(tmp_path)),
                            tmp_path, NamingScheme())

    assert not execute(plan(), tmp_path / "j.jsonl").failed
    assert sorted(p.name for p in show.iterdir()) == [
        "Season 1 (2008)", "Season 2 (2009)", "Season 3", "Season 5"]
    assert plan().ops == []     # and it stays that way


@pytest.mark.parametrize("folder,name,expected", [
    ("The Office (US)", "S08E16 The Office Ts.ts", "The Office (US) S08E16.ts"),
    ("Snowfall", "S01E02 - Snowfall.mkv", "Snowfall S01E02.mkv"),
    ("Mork & Mindy", "S04E11 - Mork and Mindy.avi", "Mork & Mindy S04E11.avi"),
    ("Sh\u014dgun (2024)", "S01E06 - Shogun.mp4", "Sh\u014dgun S01E06.mp4"),
    ("Avatar The Last Airbender", "S01E01 Avatar The Last Air Bender.mkv",
     "Avatar The Last Airbender S01E01.mkv"),
    ("Archer", "S07E02- The Handoff.mkv", "Archer S07E02 - The Handoff.mkv"),
    # The show and then a title of its own is still a title.
    ("Snowfall", "S01E03 - Snowfall Begins.mkv", "Snowfall S01E03 - Snowfall Begins.mkv"),
])
def test_show_name_after_the_code_is_not_an_episode_title(tmp_path, folder, name, expected):
    from mediaorg import scan
    season = tmp_path / folder / "Season 1"
    season.mkdir(parents=True)
    (season / name).write_bytes(b"x")
    plan = plan_renames(None, None, pd.DataFrame(scan.scan_tv(tmp_path)), tmp_path,
                        NamingScheme())
    assert expected in [op.dst.name for op in plan.ops]
