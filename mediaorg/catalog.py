"""Offline Movie & TV Show catalog (IMDb non-commercial datasets).

Builds and queries a compact local SQLite database (``.media_catalog.db``)
so filename parsing and title cleaning have an offline reference list when
``guessit`` falls back to a raw stem, leaves release/edition tokens attached
to a title, or encounters a bare numeric movie title like ``1917``.

Network access is strictly opt-in: nothing downloads datasets unless the user
explicitly runs ``python run.py --update-catalog`` or selects ``[C]`` in the
wizard menu (and ``build_catalog`` can also build from local ``.tsv`` /
``.tsv.gz`` files via ``MEDIAORG_BASICS_SOURCE`` / ``MEDIAORG_RATINGS_SOURCE``).
IMDb dataset files are provided for personal and non-commercial use under
IMDb's Non-Commercial Licensing terms (https://developer.imdb.com/non-commercial-datasets/).

Uses only Python's standard library (``sqlite3``, ``gzip``, ``urllib``, ``hashlib``).
ASCII markers only ([OK], [!], ->): no emoji, no cp1252 crashes.
"""

from __future__ import annotations

import gzip
import hashlib
import io
import os
import re
import sqlite3
import ssl
import time
import unicodedata
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

CATALOG_FILE = ".media_catalog.db"
RATINGS_URL = "https://datasets.imdbws.com/title.ratings.tsv.gz"
BASICS_URL = "https://datasets.imdbws.com/title.basics.tsv.gz"

DEFAULT_MIN_MOVIE_VOTES = 100
DEFAULT_MIN_TV_VOTES = 50
DEFAULT_MIN_EXTRA_VOTES = 500
SUGGEST_MIN_VOTES = 1000   # never propose an obscure title as a spelling fix
SCHEMA_VERSION = 3         # stored in PRAGMA user_version; bump on any change
DOWNLOAD_TIMEOUT = 120
MAX_DOWNLOAD_BYTES = 512 * 1024 * 1024  # ceiling for downloads, not local files

_GZIP_MAGIC = b"\x1f\x8b"
_MOVIE_TYPES = frozenset({"movie", "tvMovie"})
# Direct-to-video films ("The Animatrix", most animated Batman films) and
# one-off specials. IMDb also files music videos and clips here, hence the
# higher bar.
_EXTRA_MOVIE_TYPES = frozenset({"video", "tvSpecial"})
_TV_TYPES = frozenset({"tvSeries", "tvMiniSeries"})

_LATIN_FOLD = str.maketrans({
    "ß": "ss",
    "æ": "ae",
    "œ": "oe",
    "ø": "o",
    "ł": "l",
    "đ": "d",
    "ð": "d",
    "þ": "th",
})
_APOSTROPHE_RE = re.compile(r"['\u2018\u2019\u02bc`]")
_NON_WORD_RE = re.compile(r"[^\w]+|_+", re.UNICODE)
_COUNTRY_SUFFIX_RE = re.compile(r"\s*\(([A-Za-z]{2,3})\)\s*$")
_RESOLUTION_OR_CODEC_RE = re.compile(
    r"^(?:\d{3,4}[pi]|[248]k|[xh]26[45]|av1|hevc|divx|xvid|10bit|8bit|"
    r"hdr(?:10(?:\+|plus)?)?|dv|dolby|atmos|aac\d*|ac3|eac3|dts(?:-?hd)?|"
    r"truehd|flac|ddp?\d+|\d\.\d)$",
    re.IGNORECASE,
)

# Spellings of the same thing that loose_key() treats as equal.
_PART_WORDS = {"pt": "part", "part": "part", "vol": "volume",
               "volume": "volume", "chapter": "chapter", "ch": "chapter"}
_JOINED_PART_RE = re.compile(r"\b(pt|part|vol|volume|ch|chapter)(\d+)\b")
_ROMAN = {"ii": "2", "iii": "3", "iv": "4", "v": "5", "vi": "6", "vii": "7",
          "viii": "8", "ix": "9", "x": "10"}
_COUNTING = {"i": "1", "one": "1", "two": "2", "three": "3", "four": "4",
             "five": "5", "six": "6", "seven": "7", "eight": "8",
             "nine": "9", "ten": "10"}

# Release, edition, technical, and ripper tokens that guessit occasionally
# leaves attached to a title when they appear in non-standard positions.
_JUNK_TAIL_WORDS = frozenset({
    "extended", "unrated", "uncut", "director", "directors", "cut",
    "collector", "collectors", "special", "edition", "ed", "theatrical",
    "remastered", "restored", "imax", "criterion", "anniversary",
    "ultimate", "final", "redux", "complete", "series", "collection",
    "pack", "anthology", "trilogy", "proper", "repack", "rerip",
    "internal", "limited", "festival", "retail", "custom", "dubbed",
    "subbed", "dual", "audio", "multi", "multisub", "open", "matte",
    "3d", "hsbs", "sbs", "hou", "uhd", "sdr", "hdr", "bluray", "bdrip",
    "brrip", "webrip", "webdl", "web", "dvdrip", "hdrip", "hdtv",
    "remux", "rarbg", "yts", "yify", "psa", "qxr", "tigole", "bokutox",
    "lama", "etrg", "evo", "fgt", "ntb", "flux", "galaxyrg", "amzn",
    "nf", "dsnp", "atvp", "hmax", "pcok",
})


@dataclass(frozen=True)
class CatalogMatch:
    title: str
    year: int | None
    kind: str           # "movie" | "tv"
    votes: int
    match_type: str     # "exact" | "year_fuzzy" | "unambiguous" | "ambiguous"
                        # | "loose" | "prefix" | "suffix" | "typo"
    edition: str | None = None   # "Final Cut", when that was cut off the title


def catalog_path(folder: Path | str | None = None) -> Path:
    """Where the offline catalog SQLite DB lives, independent of the cwd.

    Order: explicit folder -> ``$MEDIAORG_CATALOG`` -> next to the app ->
    adopt a pre-existing file in the cwd.
    """
    if folder is not None:
        return Path(folder) / CATALOG_FILE
    env = os.environ.get("MEDIAORG_CATALOG")
    if env:
        return Path(env).expanduser()
    app = Path(__file__).resolve().parent.parent / CATALOG_FILE
    if not app.exists():
        legacy = Path.cwd() / CATALOG_FILE
        if legacy.exists() and legacy != app:
            return legacy
    return app


def normalize_title(text: str) -> str:
    """Normalize a title for catalog indexing and lookup.

    Strips accents and apostrophes, maps '&' to 'and', and collapses
    punctuation/whitespace so 'WALL-E', 'WALL·E', and 'wall e' all normalize
    to 'wall e', and "It's Always Sunny" matches 'Its Always Sunny'.
    """
    if not text:
        return ""
    s = unicodedata.normalize("NFKD", str(text))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = s.lower().translate(_LATIN_FOLD)
    s = s.replace("&", " and ")
    s = _APOSTROPHE_RE.sub("", s)
    s = _NON_WORD_RE.sub(" ", s)
    return s.strip()


def loose_key(norm: str) -> str:
    """The letters of an already normalized title, for near-identical names.

    Ignores where the spaces and a leading article are, and writes numbers one
    way: "Spiderman" / "Spider-Man", "MASH" / "M*A*S*H", "Matrix, The",
    "Rocky 2" / "Rocky II", "Dune Part 2" / "Dune: Part Two".
    """
    # "pt2" and "vol2" are two words written as one.
    words = _JOINED_PART_RE.sub(r"\1 \2", norm).split()
    if len(words) > 1 and words[-1] in ("the", "a", "an"):
        words = words[:-1]
    elif len(words) > 1 and words[0] in ("the", "a", "an"):
        words = words[1:]
    out: list[str] = []
    for i, word in enumerate(words):
        if i and words[i - 1] in _PART_WORDS:
            word = _COUNTING.get(word, _ROMAN.get(word, word))
        elif i:
            word = _ROMAN.get(word, word)
        out.append(_PART_WORDS.get(word, word) if i else word)
    key = "".join(out)
    # "A.I." is not an article followed by "I".
    return key if len(key) >= 3 else norm.replace(" ", "")


def _is_junk_tail_word(word: str) -> bool:
    w = word.lower()
    return w in _JUNK_TAIL_WORDS or bool(_RESOLUTION_OR_CODEC_RE.match(w))


def _map_kind_hint(kind_hint: str | None) -> str | None:
    if not kind_hint:
        return None
    k = kind_hint.lower()
    if k in ("movie", "tvmovie"):
        return "movie"
    if k in ("episode", "show", "tv", "tvseries", "tvminiseries"):
        return "tv"
    return None


# --- Connection caching ------------------------------------------------------

_cached_conn: sqlite3.Connection | None = None
_cached_sig: tuple[str, int, int] | None = None


def _close_cached() -> None:
    global _cached_conn, _cached_sig
    if _cached_conn is not None:
        try:
            _cached_conn.close()
        except sqlite3.Error:
            pass
    _cached_conn = None
    _cached_sig = None


def _get_conn(db_path: Path | None = None) -> sqlite3.Connection | None:
    """Return a read-only SQLite connection to the catalog, or None if absent."""
    global _cached_conn, _cached_sig
    path = Path(db_path) if db_path is not None else catalog_path()
    try:
        st = path.stat()
    except OSError:
        _close_cached()
        return None
    if st.st_size == 0:
        _close_cached()
        return None
    sig = (str(path.resolve()), st.st_mtime_ns, st.st_size)
    if _cached_conn is not None and _cached_sig == sig:
        return _cached_conn
    _close_cached()
    try:
        uri = f"{path.resolve().as_uri()}?mode=ro"
        conn = sqlite3.connect(uri, uri=True, check_same_thread=False)
        if conn.execute("PRAGMA user_version").fetchone()[0] != SCHEMA_VERSION:
            conn.close()     # built by another version; needs a rebuild
            return None
        _cached_conn = conn
        _cached_sig = sig
        return conn
    except (sqlite3.Error, ValueError):
        return None


def catalog_stats(db_path: Path | None = None) -> dict | None:
    """Return summary metadata for an existing catalog, or None if missing/corrupt."""
    path = Path(db_path) if db_path is not None else catalog_path()
    conn = _get_conn(path)
    if conn is None:
        return None
    try:
        meta = dict(conn.execute("SELECT key, value FROM meta").fetchall())
        counts = dict(
            conn.execute("SELECT kind, COUNT(*) FROM titles GROUP BY kind").fetchall()
        )
        movie_count = int(counts.get("movie", 0))
        tv_count = int(counts.get("tv", 0))
        total = movie_count + tv_count
        return {
            "path": path,
            "movie_count": movie_count,
            "tv_count": tv_count,
            "total": total,
            "built_at": float(meta.get("built_at", 0.0)),
            "size_mb": round(path.stat().st_size / (1024 * 1024), 2),
        }
    except (sqlite3.Error, ValueError, OSError):
        return None


# --- Lookup ------------------------------------------------------------------
#
# Tried in order, each one looser than the last. A looser tier must agree on
# more of the other evidence (the year, or being the only candidate) before it
# is believed, because a wrong title is much worse than an untidy one:
#
#   1. same words                    "its always sunny in philadelphia"
#   2. same letters                  "Spiderman", "Rocky 2", "Matrix, The"
#   3. country tag set aside         "The Office (US)"
#   4. release junk cut off the end  "Inception Special Collector Cut"
#   5. text before a dash cut off    "01 - Iron Man" (same year only)
#
# Misspellings are not in that list. They go through suggest_title(), and
# nothing it returns is used until the user has said yes to it.

_COLUMNS = "title, year, kind, votes, alias, norm_title"


def _rows(conn: sqlite3.Connection, column: str, key: str,
          kind: str | None) -> list[tuple]:
    sql = f"SELECT {_COLUMNS} FROM titles WHERE {column} = ?"
    args: list = [key]
    if kind:
        # The plus keeps SQLite off the index on kind. It would pick that one
        # and read every movie, 0.2 seconds for each name not in the list.
        sql += " AND +kind = ?"
        args.append(kind)
    return conn.execute(sql + " ORDER BY alias, votes DESC", args).fetchall()


def _near(rows: list[tuple], year: int, slack: int = 1) -> list[tuple]:
    """Rows released within `slack` years of `year`, closest first.

    One year of slack covers festival versus general release dates. The sort
    is stable, so a film's own title still beats another film's alias.
    """
    return sorted((r for r in rows if r[1] and abs(r[1] - year) <= slack),
                  key=lambda r: abs(r[1] - year))


def _as_match(row: tuple, match_type: str, *, keep_year: bool = True) -> CatalogMatch:
    return CatalogMatch(row[0], (row[1] or None) if keep_year else None,
                        row[2], row[3], match_type)


def _pick_same_words(rows: list[tuple], year: int | None) -> CatalogMatch | None:
    if not rows:
        return None
    if year is not None:
        near = _near(rows, year)
        if near:
            return _as_match(near[0],
                             "exact" if near[0][1] == year else "year_fuzzy")
        # Nothing by that name from around that year. The spelling of a title
        # of its own is still safe to borrow, since the words are identical.
        # An alias is not: "Ringu" from the wrong decade is some other film,
        # and following the alias would rename it to a different title.
        own = [r for r in rows if not r[4]]
        # A show's files often carry the year the *episode* aired.
        if not own and len(rows) == 1 and rows[0][2] == "tv" and year > rows[0][1]:
            own = rows
        return _as_match(own[0], "ambiguous", keep_year=False) if own else None
    if len(rows) == 1:
        return _as_match(rows[0], "unambiguous")
    # Several releases share the name ("The Thing", 1982 and 2011). Which one
    # this is cannot be known, so never supply a year.
    own = [r for r in rows if not r[4]]
    return _as_match(own[0], "ambiguous", keep_year=False) if own else None


def _pick_same_letters(rows: list[tuple], year: int | None) -> CatalogMatch | None:
    """As above, but the candidates have to agree on what the title is."""
    if year is not None:
        rows = _near(rows, year)
        rows = [r for r in rows if abs(r[1] - year) == abs(rows[0][1] - year)]
    own = [r for r in rows if not r[4]] or rows
    if not own or len({normalize_title(r[0]) for r in own}) != 1:
        return None
    return _as_match(own[0], "loose", keep_year=year is not None or len(own) == 1)


def _find(conn: sqlite3.Connection, title: str, year: int | None,
          kind: str | None) -> CatalogMatch | None:
    """Tiers 1 and 2."""
    norm = normalize_title(title)
    if not norm:
        return None
    match = _pick_same_words(_rows(conn, "norm_title", norm, kind), year)
    if match is None:
        match = _pick_same_letters(
            _rows(conn, "loose", loose_key(norm), kind), year)
    return match


def _find_without_junk_tail(conn: sqlite3.Connection, title: str,
                            year: int | None,
                            kind: str | None) -> CatalogMatch | None:
    """Tier 4: drop trailing release words, longest remaining title first.

    Everything dropped must be a known release word. That is what stops "It
    Comes at Night" (2017) being cut down to "It" (2017).
    """
    from .parse import edition_in

    words = normalize_title(title).split()
    every_word = list(words)
    dropped = False
    # "the" goes too once something after it has: "Blade Runner The Final Cut".
    while len(words) > 1 and (_is_junk_tail_word(words[-1])
                              or (dropped and words[-1] == "the")):
        words.pop()
        dropped = True
        match = _pick_same_words(
            _rows(conn, "norm_title", " ".join(words), kind), year)
        if match is not None and match.match_type != "ambiguous":
            return CatalogMatch(match.title, match.year, match.kind,
                                match.votes, "prefix",
                                edition_in(every_word[len(words):]))
    return None


def _find_after_dash(conn: sqlite3.Connection, title: str, year: int | None,
                     kind: str | None) -> CatalogMatch | None:
    """Tier 5: "01 - Iron Man", "Quentin Tarantino - Pulp Fiction"."""
    if year is None:
        return None
    parts = re.split(r"\s+[-\u2013\u2014]\s+", title)
    if len(parts) < 2:
        # Scene releases put the group first, in lower case and without
        # spaces: "blow-how.to.be.single". At least two words must be left, so
        # an unlisted "half-light" is not mistaken for "Light".
        tagged = re.match(r"[a-z0-9]{2,10}-(\S+\s.+)$", title)
        if not tagged:
            return None
        parts = [tagged.group(1)]
    match = _pick_same_words(
        _rows(conn, "norm_title", normalize_title(parts[-1]), kind), year)
    if match is None or match.match_type != "exact":
        return None
    return CatalogMatch(match.title, match.year, match.kind, match.votes, "suffix")


def lookup_title(title: str, year: int | None = None,
                 kind_hint: str | None = None,
                 db_path: Path | None = None) -> CatalogMatch | None:
    """Look up `(title, year, kind_hint)` in the local SQLite catalog.

    Returns a :class:`CatalogMatch`, or ``None`` if the catalog is not
    installed or nothing matches confidently. ``match.year`` is only ever set
    when the release is known, so callers may use it to fill in a missing one.
    """
    if not title:
        return None
    conn = _get_conn(db_path)
    if conn is None:
        return None
    kind = _map_kind_hint(kind_hint)
    try:
        match = _find(conn, title, year, kind)
        if match is not None:
            return match
        country = _COUNTRY_SUFFIX_RE.search(title)
        if country:
            base = _find(conn, title[:country.start()], year, kind)
            if base is None:
                return None
            return CatalogMatch(f"{base.title} ({country.group(1)})",
                                # The year of whichever country's version is
                                # listed says nothing about this one.
                                year,
                                base.kind, base.votes, base.match_type)
        return (_find_without_junk_tail(conn, title, year, kind)
                or _find_after_dash(conn, title, year, kind))
    except sqlite3.Error:
        return None


# --- Misspellings ------------------------------------------------------------

def _edit_distance(a: str, b: str, limit: int) -> int:
    """Typing mistakes between `a` and `b`; `limit` + 1 means "too many".

    Counts a swapped pair of letters ("Incpetion") as one mistake, not two.
    """
    if abs(len(a) - len(b)) > limit:
        return limit + 1
    before: list[int] = []
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cost = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
            if i > 1 and j > 1 and ca == b[j - 2] and a[i - 2] == cb:
                cost = min(cost, before[j - 2] + 1)
            cur.append(cost)
        if min(cur) > limit:
            return limit + 1
        before, prev = prev, cur
    return prev[-1]


def suggest_title(title: str, year: int | None = None,
                  kind_hint: str | None = None,
                  db_path: Path | None = None) -> CatalogMatch | None:
    """The one well-known title `title` is probably a misspelling of, or None.

    A guess, to be shown to the user and never applied by itself: "The Bay" and
    "The Boy" are one letter apart and both real. Films need a year, short
    titles are not attempted, and any number in the title has to match exactly
    (or "Rocky 4" would be offered for "Rocky 3").
    """
    kind = _map_kind_hint(kind_hint)
    key = loose_key(normalize_title(title))
    if kind is None or (kind == "movie" and year is None) or len(key) < 6:
        return None
    conn = _get_conn(db_path)
    if conn is None:
        return None
    limit = 2 if len(key) >= 12 else 1
    sql = (f"SELECT {_COLUMNS}, loose FROM titles WHERE kind = ? "
           "AND votes >= ? AND length(loose) BETWEEN ? AND ?")
    args: list = [kind, SUGGEST_MIN_VOTES, len(key) - limit, len(key) + limit]
    if kind == "movie":
        sql += " AND year BETWEEN ? AND ?"
        args += [year - 1, year + 1]
    try:
        rows = conn.execute(sql, args).fetchall()
    except sqlite3.Error:
        return None

    # One mistake can spoil at most two neighbouring pieces, so of 2n + 1
    # pieces at least one survives intact. Checking for that first skips the
    # slow comparison for nearly every row.
    count = 2 * limit + 1
    cuts = [len(key) * i // count for i in range(count + 1)]
    pieces = [key[a:b] for a, b in zip(cuts, cuts[1:])]
    digits = re.findall(r"\d+", key)

    best: dict[str, tuple] = {}
    best_distance = limit + 1
    for row in rows:
        other = row[6]
        if (not any(p in other for p in pieces)
                or re.findall(r"\d+", other) != digits):
            continue
        distance = _edit_distance(key, other, limit)
        if distance < best_distance:
            best, best_distance = {}, distance
        if distance == best_distance <= limit:
            best.setdefault(normalize_title(row[0]), row)
    if len(best) != 1:
        return None
    return _as_match(next(iter(best.values())), "typo")


# --- Using the catalog -------------------------------------------------------

def file_title(title: str) -> str:
    """A catalog title in the form it should take in a file name.

    The planner strips characters file systems refuse, which is fine for a
    colon but glues words together at a slash: "Face/Off" became "FaceOff".
    """
    return re.sub(r"\s*[/\\]\s*|\u00b7", "-", title)


def refine_parsed(parsed, kind_hint: str | None = None,
                  db_path: Path | None = None):
    """Use the local catalog as a non-destructive backup for a `ParsedName`.

    Preserves `guessit`'s original title casing when `guessit` already parsed
    the title cleanly (`test_never_recases`), and steps in only when:
    - `parsed.source == "raw"` (guessit failed to extract a title),
    - `guessit` left trailing release/edition junk tokens attached to the
      title (`match_type == "prefix"`), or
    - a bare numeric movie title (`1917.1080p.BluRay.mkv`) is missing its
      release year.
    """
    if not parsed.title:
        return parsed
    # Preserve country-disambiguated titles ("The Office (US)") untouched.
    if parsed.source != "raw" and _COUNTRY_SUFFIX_RE.search(parsed.title):
        return parsed

    hint = kind_hint or ("episode" if parsed.kind == "episode" else None)
    match = lookup_title(parsed.title, parsed.year, kind_hint=hint,
                         db_path=db_path)
    if match is None:
        return parsed

    if parsed.source == "raw" or match.match_type == "prefix":
        parsed.title = file_title(match.title)
        parsed.year = parsed.year or match.year
        parsed.edition = parsed.edition or match.edition
        parsed.source = "catalog"
    elif (parsed.year is None
          and match.year is not None
          and parsed.title.strip().isdigit()
          and _map_kind_hint(hint) != "tv"
          and parsed.season is None
          and not parsed.episodes):
        parsed.year = match.year
        parsed.source = "catalog"

    return parsed


@dataclass
class LibraryFixes:
    """What the catalog has to say about a scanned library.

    `fixes` goes straight to the rename planner. `suggestions` are probable
    misspellings, as ``(planner keys, name on disk, match)``, for the user to
    accept or not.
    """
    fixes: dict[tuple, dict]
    suggestions: list[tuple[list[tuple], str, CatalogMatch]]
    checked: int = 0
    unknown: int = 0

    def accept(self, index: int) -> None:
        keys, _name, match = self.suggestions[index]
        for key in keys:
            self.fixes[key] = _fix(match)


def _fix(match: CatalogMatch, *, uses_part: bool = False) -> dict:
    fix = {"title": file_title(match.title),
           "year": str(match.year) if match.year else ""}
    if uses_part:
        fix["part"] = None
    if match.edition:
        fix["edition"] = match.edition
    return fix


def match_library(movies: Iterable[tuple[str, list[str], int | None]],
                  shows: Iterable[tuple[str, str, list[str]]],
                  custom_patterns: list[str] = (),
                  db_path: Path | None = None) -> LibraryFixes:
    """Match everything a scan found against the catalog.

    `movies` is ``(folder, video files, year or None)`` and `shows` is
    ``(folder, name to parse, episode files that carry their own title)``.
    """
    from .parse import parse_name

    out = LibraryFixes({}, [])
    typos: dict[tuple, int] = {}      # what was misread -> index in suggestions

    def consider(key: tuple, name: str, hint: str, year: int | None = None) -> None:
        out.checked += 1
        parsed = parse_name(name, kind_hint=hint, custom_patterns=custom_patterns,
                            use_catalog=False)
        year = parsed.year or year
        kind = "movie" if hint == "movie" else "tv"
        match, uses_part = None, False
        if parsed.part:
            # "Dune.Part.Two.mkv": part of the title, or disc two of a film?
            match = lookup_title(f"{parsed.title} part {parsed.part}", year,
                                 kind_hint=kind, db_path=db_path)
            uses_part = match is not None
        if match is None:
            match = lookup_title(parsed.title, year, kind_hint=kind,
                                 db_path=db_path)
        if match is not None:
            fix = _fix(match, uses_part=uses_part)
            if parsed.year:
                fix["year"] = ""     # the name already says; leave it alone
            out.fixes[key] = fix
            return
        misread = (normalize_title(parsed.title), year, kind)
        if misread in typos:
            out.suggestions[typos[misread]][0].append(key)
            return
        guess = suggest_title(parsed.title, year, kind_hint=kind, db_path=db_path)
        if guess is None:
            out.unknown += 1
            return
        if parsed.year:
            guess = CatalogMatch(guess.title, None, guess.kind, guess.votes,
                                 guess.match_type)
        typos[misread] = len(out.suggestions)
        out.suggestions.append(([key], name, guess))

    for folder, files, year in movies:
        if folder != ".":
            consider(("movie", folder), re.split(r"[/\\]", folder)[-1],
                     "movie", year)
        for name in files:
            consider(("movie", folder, name), name, "movie",
                     year if folder != "." else None)
    for folder, name, episodes in shows:
        if not episodes:
            consider(("tv", folder), name, "show")
        for episode in episodes:
            consider(("tv", folder, episode), episode, "episode")
    return out


# --- Catalog Builder / Updater -----------------------------------------------

class _BoundedHashStream(io.RawIOBase):
    """Wraps a byte stream to enforce a size limit and compute SHA-256."""

    def __init__(self, raw, max_bytes: int | None = MAX_DOWNLOAD_BYTES):
        self._raw = raw
        self._max_bytes = max_bytes
        self.total_bytes = 0
        self.hasher = hashlib.sha256()

    def readable(self) -> bool:
        return True

    def readinto(self, b) -> int:
        data = self._raw.read(len(b))
        if not data:
            return 0
        self.total_bytes += len(data)
        if self._max_bytes is not None and self.total_bytes > self._max_bytes:
            raise ValueError(
                f"Dataset stream exceeded safety limit ({self._max_bytes} bytes)"
            )
        self.hasher.update(data)
        n = len(data)
        b[:n] = data
        return n


def _open_tsv_lines(
    source: str | Path,
    timeout: int = DOWNLOAD_TIMEOUT,
    expected_sha256: str | None = None,
    max_bytes: int | None = MAX_DOWNLOAD_BYTES,
):
    """Yield UTF-8 text lines from a local `.tsv`/`.tsv.gz` path or a URL.

    Auto-detects gzip compression from the two-byte magic header (`1f 8b`)
    rather than assuming URLs are always compressed or local files always have
    accurate suffixes, and verifies `expected_sha256` when supplied.
    """
    src_str = str(source)
    raw_fh = None
    try:
        if src_str.startswith(("http://", "https://")):
            ctx = ssl.create_default_context()
            req = urllib.request.Request(
                src_str,
                headers={"User-Agent": "MediaOrganizer/1.0 (+offline-catalog)"},
            )
            raw_fh = urllib.request.urlopen(req, timeout=timeout, context=ctx)
        else:
            raw_fh = open(Path(source), "rb")
            # The user's own file, and unpacked it is about 1 GB.
            max_bytes = None

        bounded = _BoundedHashStream(raw_fh, max_bytes=max_bytes)
        buf = io.BufferedReader(bounded)
        magic = buf.peek(2)[:2]
        if magic == _GZIP_MAGIC:
            with gzip.GzipFile(fileobj=buf) as gz:
                for raw in gz:
                    yield raw.decode("utf-8", errors="replace")
        else:
            for raw in buf:
                yield raw.decode("utf-8", errors="replace")

        if expected_sha256:
            # Drain any trailing EOF bytes (e.g. gzip footer) so the hash
            # covers the entire file/response stream.
            while buf.read(65536):
                pass
            actual = bounded.hasher.hexdigest().lower()
            want = expected_sha256.strip().lower()
            if actual != want:
                raise ValueError(
                    f"SHA-256 mismatch for {source}: expected {want}, got {actual}"
                )
    finally:
        if raw_fh is not None:
            try:
                raw_fh.close()
            except Exception:
                pass


def build_catalog(
    db_path: Path | str | None = None,
    *,
    basics_source: str | Path | None = None,
    ratings_source: str | Path | None = None,
    basics_sha256: str | None = None,
    ratings_sha256: str | None = None,
    min_movie_votes: int = DEFAULT_MIN_MOVIE_VOTES,
    min_tv_votes: int = DEFAULT_MIN_TV_VOTES,
    timeout: int = DOWNLOAD_TIMEOUT,
    progress_cb: Callable[[str], None] | None = None,
) -> dict:
    """Download/read IMDb datasets and build the local SQLite catalog atomically.

    Strictly opt-in: only runs when explicitly invoked by the user. Sources and
    optional SHA-256 digests can also be supplied via ``MEDIAORG_BASICS_SOURCE``,
    ``MEDIAORG_RATINGS_SOURCE``, ``MEDIAORG_BASICS_SHA256``, and
    ``MEDIAORG_RATINGS_SHA256``.

    Returns a stats dict ``{'path', 'movie_count', 'tv_count', 'total', 'size_mb'}``.
    """
    basics_src = basics_source or os.environ.get("MEDIAORG_BASICS_SOURCE") or BASICS_URL
    ratings_src = ratings_source or os.environ.get("MEDIAORG_RATINGS_SOURCE") or RATINGS_URL
    b_sha = basics_sha256 or os.environ.get("MEDIAORG_BASICS_SHA256") or None
    r_sha = ratings_sha256 or os.environ.get("MEDIAORG_RATINGS_SHA256") or None

    target = Path(db_path) if db_path is not None else catalog_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_prefix = target.name if target.name.startswith(".") else f".{target.name}"
    tmp_path = target.parent / f"{tmp_prefix}.{os.getpid()}.tmp"

    def _log(msg: str) -> None:
        if progress_cb is not None:
            progress_cb(msg)

    floor = min(min_movie_votes, min_tv_votes)
    _log(f"Reading title ratings (min votes: movies={min_movie_votes}, TV={min_tv_votes})...")
    votes_by_id: dict[str, int] = {}
    first = True
    for line in _open_tsv_lines(ratings_src, timeout=timeout, expected_sha256=r_sha):
        if first:
            first = False
            continue
        parts = line.rstrip("\r\n").split("\t")
        if len(parts) < 3:
            continue
        try:
            v = int(parts[2])
        except ValueError:
            continue
        if v >= floor:
            votes_by_id[parts[0]] = v

    _log(f"Loaded {len(votes_by_id):,} rated titles. Building SQLite index...")
    if tmp_path.exists():
        try:
            tmp_path.unlink()
        except OSError:
            pass

    conn = sqlite3.connect(str(tmp_path))
    try:
        conn.execute("PRAGMA journal_mode = OFF")
        conn.execute("PRAGMA synchronous = OFF")
        conn.execute(
            "CREATE TABLE titles ("
            "  norm_title TEXT NOT NULL,"
            "  kind TEXT NOT NULL,"
            "  year INTEGER NOT NULL DEFAULT 0,"
            "  title TEXT NOT NULL,"
            "  votes INTEGER NOT NULL DEFAULT 0,"
            "  alias INTEGER NOT NULL DEFAULT 0,"   # 1: found by original title
            "  loose TEXT NOT NULL DEFAULT '',"
            "  PRIMARY KEY (norm_title, kind, year)"
            ") WITHOUT ROWID"
        )
        conn.execute(
            "CREATE TABLE meta ("
            "  key TEXT PRIMARY KEY,"
            "  value TEXT NOT NULL"
            ")"
        )

        upsert_sql = (
            "INSERT INTO titles "
            "(norm_title, kind, year, title, votes, alias, loose) "
            "VALUES (?, ?, ?, ?, ?, ?, ?) "
            "ON CONFLICT(norm_title, kind, year) DO UPDATE SET "
            "  title = excluded.title, "
            "  votes = excluded.votes, "
            "  alias = excluded.alias "
            # A film's own title outranks a more popular film's original one.
            "WHERE excluded.alias < titles.alias OR "
            "(excluded.alias = titles.alias AND excluded.votes > titles.votes)"
        )

        batch: list[tuple] = []
        first = True

        for line in _open_tsv_lines(basics_src, timeout=timeout, expected_sha256=b_sha):
            if first:
                first = False
                continue
            parts = line.rstrip("\r\n").split("\t")
            if len(parts) < 6:
                continue
            tconst, title_type, primary_title, original_title, is_adult, start_year = (
                parts[0], parts[1], parts[2], parts[3], parts[4], parts[5]
            )
            if is_adult != "0":
                continue
            if title_type in _MOVIE_TYPES:
                kind = "movie"
                min_votes = min_movie_votes
            elif title_type in _EXTRA_MOVIE_TYPES:
                kind = "movie"
                min_votes = max(min_movie_votes, DEFAULT_MIN_EXTRA_VOTES)
            elif title_type in _TV_TYPES:
                kind = "tv"
                min_votes = min_tv_votes
            else:
                continue

            num_votes = votes_by_id.get(tconst, 0)
            if num_votes < min_votes:
                continue

            year_val = int(start_year) if start_year.isdigit() else 0
            norm_primary = normalize_title(primary_title)
            if not norm_primary:
                continue

            batch.append((norm_primary, kind, year_val, primary_title,
                          num_votes, 0, loose_key(norm_primary)))
            if original_title and original_title != r"\N":
                norm_orig = normalize_title(original_title)
                if norm_orig and norm_orig != norm_primary:
                    # Under its own spelling, not IMDb's main title: a file
                    # named "Robinson Crusoe (2016)" must not turn into "The
                    # Wild Life", which its owner may not recognise.
                    batch.append((norm_orig, kind, year_val, original_title,
                                  num_votes, 1, loose_key(norm_orig)))

            if len(batch) >= 10000:
                conn.executemany(upsert_sql, batch)
                batch.clear()

        if batch:
            conn.executemany(upsert_sql, batch)
            batch.clear()

        conn.execute("CREATE INDEX titles_loose ON titles (loose)")
        conn.execute("CREATE INDEX titles_kind_year ON titles (kind, year)")
        conn.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")

        counts = dict(
            conn.execute("SELECT kind, COUNT(*) FROM titles GROUP BY kind").fetchall()
        )
        movie_count = int(counts.get("movie", 0))
        tv_count = int(counts.get("tv", 0))
        if movie_count + tv_count == 0:
            raise RuntimeError(
                "IMDb datasets produced 0 qualifying catalog entries; "
                "keeping existing catalog"
            )

        built_at = time.time()
        conn.executemany(
            "INSERT INTO meta (key, value) VALUES (?, ?)",
            [
                ("built_at", str(built_at)),
                ("movie_count", str(movie_count)),
                ("tv_count", str(tv_count)),
                ("min_movie_votes", str(min_movie_votes)),
                ("min_tv_votes", str(min_tv_votes)),
            ],
        )
        conn.commit()
        conn.close()
        conn = None

        _close_cached()
        os.replace(tmp_path, target)
    finally:
        if conn is not None:
            try:
                conn.close()
            except sqlite3.Error:
                pass
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    size_mb = round(target.stat().st_size / (1024 * 1024), 2)
    _log(f"Catalog ready: {movie_count:,} movies, {tv_count:,} TV series ({size_mb} MB).")
    return {
        "path": target,
        "movie_count": movie_count,
        "tv_count": tv_count,
        "total": movie_count + tv_count,
        "built_at": built_at,
        "size_mb": size_mb,
    }
