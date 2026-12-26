"""Tests for the offline Movie & TV Show catalog (mediaorg.catalog)."""

import gzip
import hashlib
from pathlib import Path

import pandas as pd
import pytest

from mediaorg import catalog, doctor, excel, scan, wizard
from mediaorg.execute import execute
from mediaorg.parse import parse_name
from mediaorg.plan import NamingScheme

SAMPLE_RATINGS = """\
tconst\taverageRating\tnumVotes
tt0133093\t8.7\t2050000
tt1375666\t8.8\t2500000
tt8579674\t8.2\t680000
tt1038988\t7.4\t195000
tt0910970\t8.4\t1200000
tt0114369\t8.6\t1800000
tt1396484\t7.3\t600000
tt0903747\t9.5\t2100000
tt0472954\t8.8\t250000
tt0386676\t9.0\t700000
tt0211915\t8.3\t790000
tt0084787\t8.2\t460000
tt0905372\t6.2\t145000
tt9990001\t5.0\t10
tt9990002\t6.5\t5000
tt9990003\t7.0\t5000
tt0133094\t6.0\t500
tt0378194\t8.0\t800000
tt0083658\t8.1\t800000
tt0145487\t7.4\t900000
tt0066026\t7.4\t80000
tt0079817\t7.3\t240000
tt15239678\t8.5\t600000
tt4912910\t7.7\t390000
tt0119094\t7.3\t400000
tt2661044\t7.6\t280000
"""

SAMPLE_BASICS = """\
tconst\ttitleType\tprimaryTitle\toriginalTitle\tisAdult\tstartYear\tendYear\truntimeMinutes\tgenres
tt0133093\tmovie\tThe Matrix\tThe Matrix\t0\t1999\t\\N\t136\tAction,Sci-Fi
tt0133094\tmovie\tThe Matrix\tThe Matrix\t0\t1999\t\\N\t90\tDocumentary
tt1375666\tmovie\tInception\tInception\t0\t2010\t\\N\t148\tAction,Sci-Fi
tt8579674\tmovie\t1917\t1917\t0\t2019\t\\N\t119\tDrama,War
tt1038988\tmovie\tREC\t[REC]\t0\t2007\t\\N\t78\tHorror
tt0910970\tmovie\tWALL·E\tWALL·E\t0\t2008\t\\N\t98\tAnimation
tt0114369\tmovie\tSe7en\tSe7en\t0\t1995\t\\N\t127\tCrime,Drama
tt1396484\tmovie\tIt\tIt\t0\t2017\t\\N\t135\tHorror
tt0903747\ttvSeries\tBreaking Bad\tBreaking Bad\t0\t2008\t2013\t49\tCrime,Drama
tt0472954\ttvSeries\tIt's Always Sunny in Philadelphia\tIt's Always Sunny in Philadelphia\t0\t2005\t\\N\t22\tComedy
tt0386676\ttvSeries\tThe Office\tThe Office\t0\t2005\t2013\t22\tComedy
tt0211915\tmovie\tAmélie\tLe Fabuleux Destin d'Amélie Poulain\t0\t2001\t\\N\t122\tComedy,Romance
tt0084787\tmovie\tThe Thing\tThe Thing\t0\t1982\t\\N\t109\tHorror,Sci-Fi
tt0905372\tmovie\tThe Thing\tThe Thing\t0\t2011\t\\N\t103\tHorror,Sci-Fi
tt0145487\tmovie\tSpider-Man\tSpider-Man\t0\t2002\t\\N\t121\tAction
tt0066026\tmovie\tM*A*S*H\tMASH\t0\t1970\t\\N\t116\tComedy
tt0079817\tmovie\tRocky II\tRocky II\t0\t1979\t\\N\t119\tDrama
tt15239678\tmovie\tDune: Part Two\tDune: Part Two\t0\t2024\t\\N\t166\tAction
tt4912910\tmovie\tMission: Impossible - Fallout\tMission: Impossible - Fallout\t0\t2018\t\\N\t147\tAction
tt0119094\tmovie\tFace/Off\tFace/Off\t0\t1997\t\\N\t138\tAction
tt2661044\ttvSeries\tThe 100\tThe 100\t0\t2014\t2020\t43\tDrama
tt0378194\tmovie\tKill Bill: Vol. 2\tKill Bill: Vol. 2\t0\t2004\t\\N\t137\tAction
tt0083658\tmovie\tBlade Runner\tBlade Runner\t0\t1982\t\\N\t117\tSci-Fi
tt9990001\tmovie\tToo Few Votes\tToo Few Votes\t0\t2020\t\\N\t90\tDrama
tt9990002\tmovie\tAdult Film\tAdult Film\t1\t2020\t\\N\t90\tAdult
tt9990003\tshort\tSome Short\tSome Short\t0\t2020\t\\N\t15\tShort
"""


@pytest.fixture
def sample_catalog(tmp_path, monkeypatch) -> Path:
    """Build a sample SQLite catalog from gzipped TSV fixtures."""
    ratings_gz = tmp_path / "title.ratings.tsv.gz"
    basics_gz = tmp_path / "title.basics.tsv.gz"
    with gzip.open(ratings_gz, "wt", encoding="utf-8") as fh:
        fh.write(SAMPLE_RATINGS)
    with gzip.open(basics_gz, "wt", encoding="utf-8") as fh:
        fh.write(SAMPLE_BASICS)

    db_path = tmp_path / ".media_catalog.db"
    monkeypatch.setenv("MEDIAORG_CATALOG", str(db_path))
    catalog.build_catalog(
        db_path,
        basics_source=basics_gz,
        ratings_source=ratings_gz,
        min_movie_votes=100,
        min_tv_votes=50,
    )
    return db_path


def test_normalize_title_handles_punctuation_accents_and_apostrophes():
    assert catalog.normalize_title("WALL·E") == "wall e"
    assert catalog.normalize_title("WALL-E") == "wall e"
    assert catalog.normalize_title("[REC]") == "rec"
    assert catalog.normalize_title("It's Always Sunny in Philadelphia") == (
        "its always sunny in philadelphia"
    )
    assert catalog.normalize_title("Its Always Sunny in Philadelphia") == (
        "its always sunny in philadelphia"
    )
    assert catalog.normalize_title("Amélie") == "amelie"
    assert catalog.normalize_title("Tom & Jerry") == "tom and jerry"
    assert catalog.normalize_title("Æon Flux") == "aeon flux"
    assert catalog.normalize_title("千と千尋の神隠し") == "千と千尋の神隠し"


def test_build_catalog_filters_and_deduplicates(sample_catalog):
    stats = catalog.catalog_stats(sample_catalog)
    assert stats is not None
    # 18 distinct movies, plus an original-title alias for Amélie and M*A*S*H.
    assert stats["movie_count"] == 20
    assert stats["tv_count"] == 4
    assert stats["total"] == 24

    # Doctor count matches catalog_stats()['total'] exactly.
    doc_status, doc_msg = doctor.check_catalog()
    assert doc_status == "OK" and "24 title entries" in doc_msg

    # Low votes, adult titles, and shorts must be excluded.
    assert catalog.lookup_title("Too Few Votes") is None
    assert catalog.lookup_title("Adult Film") is None
    assert catalog.lookup_title("Some Short") is None

    # Duplicate (norm_title, kind, year) keeps the entry with higher votes.
    m = catalog.lookup_title("The Matrix", 1999, kind_hint="movie")
    assert m is not None
    assert m.votes == 2050000
    assert m.match_type == "exact"


def test_build_catalog_refuses_empty_build_and_verifies_sha256(sample_catalog, tmp_path):
    empty_ratings = tmp_path / "empty_ratings.tsv"
    empty_basics = tmp_path / "empty_basics.tsv"
    empty_ratings.write_text("tconst\taverageRating\tnumVotes\n", encoding="utf-8")
    empty_basics.write_text(
        "tconst\ttitleType\tprimaryTitle\toriginalTitle\tisAdult\tstartYear\n",
        encoding="utf-8",
    )

    # An empty dataset must raise and leave the existing sample_catalog intact.
    with pytest.raises(RuntimeError, match="0 qualifying catalog entries"):
        catalog.build_catalog(
            sample_catalog,
            basics_source=empty_basics,
            ratings_source=empty_ratings,
        )
    assert catalog.lookup_title("Inception", 2010, db_path=sample_catalog) is not None

    # SHA-256 verification succeeds with matching digest and fails on mismatch.
    r_Plain = tmp_path / "ratings.tsv"
    b_Plain = tmp_path / "basics.tsv"
    r_Plain.write_text(SAMPLE_RATINGS, encoding="utf-8")
    b_Plain.write_text(SAMPLE_BASICS, encoding="utf-8")
    r_sha = hashlib.sha256(r_Plain.read_bytes()).hexdigest()
    b_sha = hashlib.sha256(b_Plain.read_bytes()).hexdigest()

    out_db = tmp_path / "verified.db"
    catalog.build_catalog(
        out_db,
        basics_source=b_Plain,
        ratings_source=r_Plain,
        basics_sha256=b_sha,
        ratings_sha256=r_sha,
    )
    assert out_db.exists()

    with pytest.raises(ValueError, match="SHA-256 mismatch"):
        catalog.build_catalog(
            out_db,
            basics_source=b_Plain,
            ratings_source=r_Plain,
            basics_sha256="0" * 64,
            ratings_sha256=r_sha,
        )


def test_original_title_alias_and_fuzzy_year(sample_catalog):
    # Matched via the French originalTitle, which is kept: only its spelling
    # is corrected, never swapped for the primaryTitle "Amélie".
    m = catalog.lookup_title("Le Fabuleux Destin d'Amelie Poulain", 2001)
    assert m is not None
    assert m.title == "Le Fabuleux Destin d'Amélie Poulain"
    assert m.year == 2001

    # +-1 year festival vs wide release tolerance.
    m_fuzzy = catalog.lookup_title("Amelie", 2002, kind_hint="movie")
    assert m_fuzzy is not None
    assert m_fuzzy.title == "Amélie"
    assert m_fuzzy.year == 2001
    assert m_fuzzy.match_type == "year_fuzzy"


def test_prefix_lookup_strips_junk_but_never_truncates_real_titles(sample_catalog):
    # Trailing release/edition words are stripped via word-boundary prefix match.
    m = catalog.lookup_title("Inception Special Collector Cut", 2010, kind_hint="movie")
    assert m is not None
    assert m.title == "Inception"
    assert m.match_type == "prefix"

    # A real title ("It Comes at Night") whose first word matches another 2017
    # movie ("It") must NOT be truncated, even when parsed as source="raw".
    assert catalog.lookup_title("It Comes at Night", 2017, kind_hint="movie") is None
    p_raw = parse_name("[It Comes at Night].2017.1080p.mkv", kind_hint="movie")
    assert p_raw.title != "It"

    # Sequel numbers and markers must never be stripped to match the original.
    assert catalog.lookup_title("Inception 2", 2010, kind_hint="movie") is None
    assert catalog.lookup_title("Inception Part II", 2010, kind_hint="movie") is None
    assert catalog.lookup_title("It Chapter 2", 2017, kind_hint="movie") is None


def test_ambiguous_same_name_movies_do_not_guess_year(sample_catalog):
    # "The Thing" exists in both 1982 and 2011; without a year, lookup returns
    # match_type="ambiguous" and year=None so an undated file is not stamped 1982.
    m_no_year = catalog.lookup_title("The Thing", kind_hint="movie")
    assert m_no_year is not None
    assert m_no_year.title == "The Thing"
    assert m_no_year.year is None
    assert m_no_year.match_type == "ambiguous"

    # With an explicit year, exact match resolves the right release.
    m_2011 = catalog.lookup_title("The Thing", 2011, kind_hint="movie")
    assert m_2011 is not None and m_2011.year == 2011 and m_2011.match_type == "exact"


def test_parse_name_uses_catalog_as_backup(sample_catalog):
    # 1. Rescues source="raw" ("[REC].2007.1080p.mkv")
    p_rec = parse_name("[REC].2007.1080p.mkv", kind_hint="movie")
    assert p_rec.title == "REC"
    assert p_rec.year == 2007
    assert p_rec.source == "catalog"

    # 2. Strips trailing edition/release junk left by guessit
    p_inc = parse_name("Inception.Special.Collector.Cut.2010.1080p.mkv", kind_hint="movie")
    assert p_inc.title == "Inception"
    assert p_inc.year == 2010
    assert p_inc.source == "catalog"

    # 3. Fills in missing release year for bare numeric movie titles
    p_1917 = parse_name("1917.1080p.BluRay.mkv", kind_hint="movie")
    assert p_1917.title == "1917"
    assert p_1917.year == 2019
    assert p_1917.source == "catalog"

    # 4. Preserves guessit's original casing when guessit parsed cleanly
    assert parse_name("wall-e (2008).mkv").title == "wall-e"
    assert parse_name("SE7EN.1995.mkv").title == "SE7EN"

    # 5. Preserves country disambiguation ("The Office (US)")
    assert parse_name("The Office (US)", kind_hint="episode").title == "The Office (US)"


def _fix(name, year=None, **kw):
    """What match_library makes of one movie file (None: left alone)."""
    found = catalog.match_library([(".", [name], None)] if year is None
                                  else [("Folder", [name], year)], [], **kw)
    folder = "." if year is None else "Folder"
    return found.fixes.get(("movie", folder, name))


@pytest.mark.parametrize("name,title", [
    ("spiderman.2002.1080p.mkv", "Spider-Man"),
    ("Spider Man (2002).mkv", "Spider-Man"),
    ("MASH.1970.mkv", "MASH"),
    ("Matrix, The (1999).mkv", "The Matrix"),
    ("matrix.1999.mkv", "The Matrix"),
    ("Rocky.2.1979.mkv", "Rocky II"),
    ("Dune.Part.2.2024.mkv", "Dune: Part Two"),
    ("Dune Part Two (2024).mkv", "Dune: Part Two"),
    ("Mission Impossible - Fallout (2018).mkv", "Mission: Impossible - Fallout"),
    ("Mission.Impossible.Fallout.2018.mkv", "Mission: Impossible - Fallout"),
    ("face.off.1997.mkv", "Face-Off"),        # "/" cannot be in a file name
    ("01 - Inception (2010).mkv", "Inception"),
    ("grp-mission.impossible.fallout.2018.mkv", "Mission: Impossible - Fallout"),
    ("wall-e.2008.mkv", "WALL-E"),
    ("Kill.Bill.Vol.2.2004.1080p.mkv", "Kill Bill: Vol. 2"),
    ("Kill.Bill.Volume.2.2004.mkv", "Kill Bill: Vol. 2"),
    ("dune pt2 2024.mkv", "Dune: Part Two"),
    ("Inception The Final Cut (2010).mkv", "Inception"),
])
def test_untidy_names_find_the_real_title(sample_catalog, name, title):
    assert _fix(name)["title"] == title


@pytest.mark.parametrize("name", [
    "It.Comes.at.Night.2017.1080p.mkv",      # not "It" (2017)
    "Rocky.3.1979.mkv",                      # not "Rocky II"
    "Spiderman.1967.mkv",                    # some other Spiderman
    "Le Fabuleux Destin d'Amelie Poulain 1950.mkv",   # alias, wrong decade
    "Holiday.Video.Beach.mkv",
])
def test_uncertain_names_are_left_alone(sample_catalog, name):
    assert _fix(name) is None


def test_part_number_is_not_repeated_after_the_title(sample_catalog):
    # Without a year guessit reports "Dune", part 2.
    fix = _fix("Dune.Part.Two.mkv", year=2024)
    assert fix["title"] == "Dune: Part Two" and fix["part"] is None


def test_file_borrows_the_year_of_its_folder(sample_catalog):
    assert _fix("the.thing.mkv", year=2011)["year"] == "2011"
    assert _fix("the.thing.mkv")["year"] == ""


def test_own_title_beats_a_more_popular_films_original_title(tmp_path):
    ratings, basics = tmp_path / "r.tsv", tmp_path / "b.tsv"
    ratings.write_text("tconst\tr\tnumVotes\ntt1\t5\t200\ntt2\t9\t900000\n",
                       encoding="utf-8")
    basics.write_text(
        "tconst\ttitleType\tprimaryTitle\toriginalTitle\tisAdult\tstartYear\n"
        "tt1\tmovie\tHaven\tHaven\t0\t2010\n"
        "tt2\tmovie\tShelter\tHaven\t0\t2010\n", encoding="utf-8")
    db = tmp_path / "c.db"
    catalog.build_catalog(db, basics_source=basics, ratings_source=ratings)
    assert catalog.lookup_title("Haven", 2010, "movie", db).title == "Haven"


def test_movies_and_shows_do_not_cross_match(sample_catalog):
    found = catalog.match_library(
        [("breaking bad", [], None)],
        [("breaking bad", "breaking bad", []), ("inception", "inception", [])])
    assert found.fixes == {("tv", "breaking bad"):
                           {"title": "Breaking Bad", "year": "2008"}}


def test_misspellings_are_suggested_not_applied(sample_catalog):
    found = catalog.match_library(
        [("Incpetion (2010)", ["Incpetion.2010.mkv"], None)],
        [("Braking Bad", "Braking Bad", [])])
    assert found.fixes == {}
    assert [m.title for _k, _n, m in found.suggestions] == ["Inception",
                                                            "Breaking Bad"]
    found.accept(0)
    # One yes covers the folder and the file in it.
    assert found.fixes[("movie", "Incpetion (2010)")]["title"] == "Inception"
    assert found.fixes[("movie", "Incpetion (2010)",
                        "Incpetion.2010.mkv")]["title"] == "Inception"
    assert ("tv", "Braking Bad") not in found.fixes


def test_suggestions_stay_quiet_when_unsure(sample_catalog):
    assert catalog.suggest_title("Incpetion", None, "movie") is None   # no year
    assert catalog.suggest_title("Incpetion", 1990, "movie") is None
    assert catalog.suggest_title("Se8en", 1995, "movie") is None       # digits
    assert catalog.suggest_title("Io", 2017, "movie") is None          # too short


@pytest.mark.parametrize("a,b,limit,want", [
    ("inception", "inception", 2, 0), ("incpetion", "inception", 2, 1),
    ("incption", "inception", 2, 1), ("abc", "xyz", 2, 3),
    ("abc", "abcdef", 2, 3), ("kitten", "sitting", 3, 3),
])
def test_edit_distance(a, b, limit, want):
    assert catalog._edit_distance(a, b, limit) == want


def test_catalog_from_another_version_is_ignored_not_misread(sample_catalog):
    import sqlite3
    catalog._close_cached()
    conn = sqlite3.connect(sample_catalog)
    conn.execute("PRAGMA user_version = 1")
    conn.commit()
    conn.close()
    assert catalog.catalog_stats() is None
    assert catalog.lookup_title("Inception", 2010) is None
    status, msg = doctor.check_catalog()
    assert status == "WARN" and "--update-catalog" in msg


def test_download_limit_does_not_apply_to_local_files(tmp_path):
    big = tmp_path / "title.basics.tsv"
    big.write_text("x" * 5000, encoding="utf-8")
    assert "".join(catalog._open_tsv_lines(big, max_bytes=100)) == "x" * 5000


def test_undated_name_with_junk_gets_its_year(sample_catalog):
    p = parse_name("Inception Special Collector Cut.mkv", kind_hint="movie")
    assert (p.title, p.year) == ("Inception", 2010)


def test_cached_conn_closed_when_catalog_missing(sample_catalog, tmp_path):
    assert catalog.lookup_title("Inception", 2010) is not None
    assert catalog._cached_conn is not None
    assert catalog.lookup_title("Inception", 2010, db_path=tmp_path / "missing.db") is None
    assert catalog._cached_conn is None


def _answers(monkeypatch, *replies):
    queue = iter(replies)
    monkeypatch.setattr("builtins.input", lambda *a: next(queue))


def test_catalog_engine_is_the_default_once_installed(sample_catalog, monkeypatch):
    df_m = pd.DataFrame([{"Folder Name": "[REC].2007",
                          "Video Files": "[REC].2007.1080p.mkv"},
                         {"Folder Name": "Incpetion (2010)", "Video Files": ""}])
    df_t = pd.DataFrame([{"Show Folder": "Its Always Sunny in Philadelphia",
                          "Episode File": "Season 1/Its.Always.Sunny.S01E01.mkv"}])
    _answers(monkeypatch, "", "")          # default engine, no spelling fixes
    res = wizard._ask_llm_results(df_m, df_t, [])
    assert res[("movie", "[REC].2007")]["title"] == "REC"
    assert res[("tv", "Its Always Sunny in Philadelphia")]["title"] == (
        "It's Always Sunny in Philadelphia")
    assert ("movie", "Incpetion (2010)") not in res

    _answers(monkeypatch, "", "9", "1")    # out of range is asked again
    res = wizard._ask_llm_results(df_m, df_t, [])
    assert res[("movie", "Incpetion (2010)")]["title"] == "Inception"


def test_without_a_catalog_the_default_engine_is_unchanged(monkeypatch):
    _answers(monkeypatch, "")
    assert wizard._ask_llm_results(None, None, []) == {}


def test_catalog_renames_settle_after_one_pass(sample_catalog, tmp_path, monkeypatch, touch):
    """Rename, scan again, plan again: the second plan has to be empty."""
    monkeypatch.setenv("MEDIAORG_JOURNAL", str(tmp_path / "j.jsonl"))
    movies, tv = tmp_path / "Movies", tmp_path / "TV"
    for name in ["spiderman.2002.1080p", "MASH.1970.1080p", "face.off.1997.1080p",
                 "Mission Impossible - Fallout (2018) [1080p]", "rocky.2.1979.1080p",
                 "Dune.Part.Two.2024.1080p", "wall-e.2008.1080p",
                 "Matrix, The (1999) [1080p]", "[REC].2007.1080p",
                 "Kill.Bill.Vol.2.2004.1080p", "Blade.Runner.1982.1080p",
                 "Blade.Runner.The.Final.Cut.1982.1080p",
                 "Inception.Special.Collector.Cut.2010.1080p"]:
        touch(movies / name / f"{name}.mkv")
    touch(movies / "The Thing (2011)" / "thing.mkv")
    touch(tv / "breaking bad" / "Season 1" / "breaking.bad.s01e01.720p.mkv")
    touch(tv / "the 100" / "Season 1" / "the.100.s01e01.720p.mkv")

    def plan():
        m, t = scan.scan_movies(movies), scan.scan_tv(tv)
        df_m, df_t = pd.DataFrame(m), pd.DataFrame(t)
        fixes = wizard._catalog_results(df_m, df_t, tv, [], interactive=False)
        return excel.plan_renames(df_m, movies, df_t, tv, NamingScheme(), fixes)

    first = plan()
    assert not first.skipped
    assert not execute(first, tmp_path / "j.jsonl").failed
    assert sorted(p.name for p in movies.iterdir()) == sorted([
        "Spider-Man (2002) [1080p]", "MASH (1970) [1080p]", "Face-Off (1997) [1080p]",
        "Mission Impossible - Fallout (2018) [1080p]", "Rocky II (1979) [1080p]",
        "Dune Part Two (2024) [1080p]", "WALL-E (2008) [1080p]",
        "Kill Bill Vol. 2 (2004) [1080p]", "Blade Runner (1982) [1080p]",
        "Blade Runner (1982) {Final Cut} [1080p]",
        "Inception (2010) {Collector} [1080p]",
        "The Matrix (1999) [1080p]", "REC (2007) [1080p]", "The Thing (2011)"])
    assert sorted(p.name for p in tv.iterdir()) == ["Breaking Bad (2008)",
                                                    "The 100 (2014)"]
    assert [str(o.src) for o in plan().ops] == []


def test_doctor_validates_and_repairs_corrupted_catalog(tmp_path, monkeypatch):
    db_path = tmp_path / ".media_catalog.db"
    monkeypatch.setenv("MEDIAORG_CATALOG", str(db_path))

    # Absent catalog is OK (optional).
    status, msg = doctor.check_catalog()
    assert status == "OK" and "optional" in msg

    # Corrupted catalog is FAIL, and fix_catalog backs it up.
    db_path.write_text("not a sqlite database", encoding="utf-8")
    status, _ = doctor.check_catalog()
    assert status == "FAIL"

    fix_status, _ = doctor.fix_catalog()
    assert fix_status == "OK"
    assert not db_path.exists()
    assert db_path.with_suffix(".db.bak").exists()


def test_a_name_not_in_the_list_does_not_read_the_whole_list(sample_catalog):
    conn = catalog._get_conn()
    plans = []
    conn.set_trace_callback(plans.append)
    catalog.lookup_title("Nothing Like This Exists", 2001, "movie")
    conn.set_trace_callback(None)
    assert plans
    for sql in plans:
        steps = [r[3] for r in conn.execute("EXPLAIN QUERY PLAN " + sql)]
        assert "titles_kind_year" not in " ".join(steps), steps
