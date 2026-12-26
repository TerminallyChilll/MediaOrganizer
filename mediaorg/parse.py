"""Filename parsing: guessit wrapper with a small pre-clean and fallback chain.

Rule: this module never transforms letter case. guessit preserves the
original casing of the title substring (WALL-E, Se7en stay intact).
"""

import datetime
import functools
import json
import os
import re
from dataclasses import dataclass, field
from pathlib import Path

from babelfish import Country
from guessit import guessit

VIDEO_EXTS = {'.mp4', '.mkv', '.avi', '.ts', '.m4v', '.wmv', '.mov', '.flv',
              '.webm', '.mpg', '.mpeg', '.m2ts'}
COMPANION_EXTS = {'.srt', '.sub', '.idx', '.ass', '.ssa', '.nfo', '.jpg',
                  '.jpeg', '.png', '.txt', '.vtt'}

# OS-generated metadata that carries no user data. These must never be treated
# as media: macOS AppleDouble sidecars ("._Show.S01E01.mkv") otherwise pass
# every video filter, collide with the real episode, and get BOTH skipped.
# They also block rmdir, which is what breaks undo on any volume Finder or
# Explorer has browsed.
JUNK_NAMES = {'.ds_store', 'thumbs.db', 'desktop.ini', '.localized',
              '.apdisk', '.spotlight-v100', '.trashes', '.fseventsd'}
JUNK_PREFIXES = ('._',)
TRASH_DIR = ".mediaorg_trash"
JUNK_DIRS = {TRASH_DIR, '@eadir', '.@__thumb', '.spotlight-v100', '.trashes',
             '.fseventsd', '$recycle.bin', 'system volume information'}


def is_junk_name(name: str) -> bool:
    """Is this an OS metadata file rather than media?"""
    lowered = name.lower()
    return lowered in JUNK_NAMES or lowered.startswith(JUNK_PREFIXES)


def is_junk_dir(name: str) -> bool:
    """Is this an OS/NAS bookkeeping directory that should never be scanned?"""
    return name.lower() in JUNK_DIRS


def is_media_file(name: str, exts=None) -> bool:
    """Does `name` look like a media file we should act on?

    Single gate used by every scanner and planner so junk filtering can never
    drift between them.
    """
    if is_junk_name(name):
        return False
    suffix = Path(name).suffix.lower()
    return suffix in (VIDEO_EXTS if exts is None else exts)


def companion_tail(companion_stem: str, video_stem: str) -> str | None:
    """The tail that makes `companion_stem` a sidecar of `video_stem`, else None.

    Sidecars are matched on a prefix rather than an exact stem so that language
    tags survive: "Episode1.en" against "Episode1" is ".en", and renaming the
    video has to carry that tail or the subtitle is orphaned.

    The boundary check is the whole point. A bare `startswith` also matches
    "Episode10.en" against "Episode1", so renaming Episode1 captures Episode
    *10*'s subtitle and renames it on top of a name it has no business touching.
    A prefix only counts when what follows it is not alphanumeric.

    Shared by the rename planner (`excel._companion_ops`) and the review screen
    (`wizard._edit_destination`), which must agree: the planner emits the
    destinations the review screen then has to recognise.

    Explicitly *not* handled here: a sidecar can match two different videos,
    since "Inception.2010.1080p.en" is a valid tail of both "Inception" and
    "Inception.2010.1080p". Two bare strings cannot say which film owns it —
    that needs to know what else is in the folder, so both callers decide it
    themselves by letting the longest matching video stem win.
    """
    if not companion_stem.startswith(video_stem):
        return None
    tail = companion_stem[len(video_stem):]
    if tail and tail[0].isalnum():
        return None
    return tail    # '' for an exact match: the plain "Episode1.srt" case


CUSTOM_PATTERNS_FILE = "custom_strip_patterns.json"

# Suffix of the scratch file a case-only rename passes through. Defined here,
# with the other file-classification constants, so both the executor (which
# creates it) and extfix (which must never treat it as media) share one source
# of truth — and so planners never have to import the executor.
TMP_SUFFIX = ".mediaorg_tmp"

# Only what guessit can't know: site prefixes, HTML entities, user patterns.
# A trailing delimiter is REQUIRED. The old pattern ended in `\S+` with an
# optional dash, so with no whitespace in the name it swallowed the whole
# thing: 'http://x.com/The.Matrix.1999.mkv' became ''.
_WEBSITE_PREFIX = re.compile(
    r'^\s*(?:www\.|https?://)[^\s/\\]+(?:/[^\s]*?)?\s*[-–—_]\s*', re.IGNORECASE)
_HTML_ENTITY = re.compile(r'&#?\w+;')
_EXT_RE = re.compile(r'\.(' + '|'.join(e.lstrip('.') for e in VIDEO_EXTS) + r')$', re.IGNORECASE)


@dataclass
class ParsedName:
    title: str
    year: int | None = None
    season: int | None = None
    episodes: list[int] = field(default_factory=list)
    quality: str | None = None
    date: datetime.date | None = None
    episode_title: str | None = None
    kind: str = "unknown"      # "movie" | "episode" | "unknown"
    source: str = "guessit"    # "guessit" | "catalog" | "llm" | "raw"
    # guessit parses these and they used to be discarded, which guaranteed a
    # collision between e.g. "Movie.1999.EXTENDED.mkv" and "Movie.1999.mkv":
    # both built the same target name, so check_collisions skipped BOTH and
    # neither ever got renamed.
    edition: str | None = None
    part: int | None = None


def custom_patterns_path(folder: Path | str | None = None) -> Path:
    """Where the custom word list lives, independent of the current directory.

    Same reasoning as the undo journal: a cwd-relative file meant that
    double-clicking the launcher, or running from anywhere else, silently
    started an empty list and the words the user had added stopped being
    stripped. Order: explicit folder -> ``$MEDIAORG_PATTERNS`` -> next to the
    app -> adopt a pre-existing file in the cwd, so upgrading users keep the
    list they already have.
    """
    if folder is not None:
        return Path(folder) / CUSTOM_PATTERNS_FILE
    env = os.environ.get("MEDIAORG_PATTERNS")
    if env:
        return Path(env).expanduser()
    app = Path(__file__).resolve().parent.parent / CUSTOM_PATTERNS_FILE
    if not app.exists():
        legacy = Path.cwd() / CUSTOM_PATTERNS_FILE
        if legacy.exists() and legacy != app:
            return legacy
    return app


def load_custom_patterns(folder: Path | str | None = None) -> list[str]:
    path = custom_patterns_path(folder)
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            return [p for p in data if isinstance(p, str)]
        except (json.JSONDecodeError, OSError):
            return []
    return []


def save_custom_patterns(patterns: list[str],
                         folder: Path | str | None = None) -> None:
    """Write the word list. Raises OSError if the location is not writable.

    Callers are expected to handle that: the app directory can legitimately
    be read-only (a system-wide install, a read-only container mount), and a
    crash there would take the whole wizard down.
    """
    path = custom_patterns_path(folder)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(patterns, indent=2), encoding="utf-8")


def _strip_keeping_content(pattern, s: str, flags: int = 0) -> str:
    """Apply a substitution, but never let it empty the name.

    Belt and braces for over-greedy strip patterns (ours or a user's): a
    pattern that consumes everything leaves nothing for guessit to parse, and
    an empty title used to propagate all the way to a bare ".mkv" filename.
    """
    try:
        out = (pattern.sub('', s) if hasattr(pattern, 'sub')
               else re.sub(pattern, '', s, flags=flags))
    except re.error:
        return s
    return out if out.strip() else s


# Bytes of a file name that are not valid UTF-8, as Python hands them over.
_STRAY_BYTE = re.compile('[\udc80-\udcff]')
_SURROGATE = re.compile('[\ud800-\udfff]')


def repair_text(name: str) -> str:
    """`name` as proper text, for building new names from.

    Files from old Windows machines can carry names in its single-byte
    encoding: "S\\xed Se Puede" is "S\u00ed Se Puede". Such a name still opens
    the file, but cannot be printed, saved or measured as UTF-8.
    """
    if name.isascii():
        return name
    name = _STRAY_BYTE.sub(
        lambda m: bytes([ord(m.group()) - 0xDC00]).decode('cp1252', 'ignore'),
        name)
    return _SURROGATE.sub('', name)


def pre_clean(name: str, custom_patterns: list[str] = ()) -> str:
    """Strip things guessit can't be expected to understand."""
    s = _strip_keeping_content(_WEBSITE_PREFIX, repair_text(name))
    s = s.replace('&amp;', '&').replace('&quot;', '"').replace('&#039;', "'")
    s = s.replace('&#8217;', "'").replace('&rsquo;', "'").replace('&apos;', "'")
    s = _strip_keeping_content(_HTML_ENTITY, s)
    for pat in custom_patterns:
        s = _strip_keeping_content(pat, s, re.IGNORECASE)
    return re.sub(r'\s{2,}', ' ', s).strip()


def _strip_video_ext(name: str) -> str:
    return _EXT_RE.sub('', name)


@functools.lru_cache(maxsize=65536)
def _guess(cleaned: str, kind_hint: str | None, with_group: bool):
    """guessit, remembered.

    One scan-and-rename asks about the same name four or five times (scan,
    misfiled report, candidate list, plan), at several milliseconds each.
    Callers must treat the result as read-only.
    """
    options = {'type': kind_hint} if kind_hint else {}
    # Release group is never used by any name we build, and guessit's
    # heuristic for it eats real titles: in "WALL-E.2008.1080p.mkv" it reads
    # "WALL" as the group and leaves the title as "E". Turning the rule off
    # costs nothing and fixes every hyphenated title in that shape.
    if not with_group:
        options['excludes'] = ['release_group']
    return guessit(cleaned, options)


_SEASON_WORD = re.compile(
    r'(?<![A-Za-z0-9])(?:s\d{1,4}(?!\d)|(?:seasons?|series|saison|staffel)[\s._-]*\d)',
    re.IGNORECASE)
_DASH_GAP = re.compile(r'^[\s._]*[-\u2013\u2014][\s._]*$')


def _guess_show_folder(cleaned: str):
    """guessit for the name of a show's own folder.

    Such a folder is never an episode, but guessit reads any trailing number
    as one: "The 100" became "The", "30 Rock" became "Rock", and every file
    in the show was renamed to match. Unless the name really does mention a
    season, an "episode" found in it is part of the title. When it does, only
    what comes before the season is the title: "The 100 Season 2".
    """
    g = _guess(cleaned, None, False)
    if g.get('episode') is None:
        return g
    season = _SEASON_WORD.search(cleaned)
    if not season:
        return _guess(cleaned, 'movie', False)
    before = cleaned[:season.start()].rstrip(' ._-([')
    if before and not re.match(r's\d+[\s._-]*e\d', cleaned[season.start():],
                               re.IGNORECASE):
        return _guess_show_folder(before)
    return g


_EDITION_WORDS = frozenset(
    "extended unrated uncut directors director's director cut collectors "
    "collector's collector special edition theatrical remastered restored imax "
    "criterion anniversary ultimate final redux limited "
    "festival definitive deluxe alternative uncensored fan".split())
_BRACED = re.compile(r'\{([^{}]+)\}')
_FINAL_CUT = re.compile(r'(?<![^\W_])final[\s._-]+cut(?![^\W_])', re.IGNORECASE)


def edition_in(words: list[str]) -> str | None:
    """The edition named by `words`, ignoring any that do not describe one."""
    kept = [w for w in words if w.lower() in _EDITION_WORDS]
    return " ".join(w.capitalize() for w in kept) or None


def _edition(g, cleaned: str) -> str | None:
    """The edition, including two guessit misses.

    Our own "{Special Collector Cut}" tag has to be read back exactly as
    written or the next run renames the file again, and guessit takes "Final
    Cut" for an episode called "Final".
    """
    for tag in _BRACED.findall(cleaned):
        if all(w.lower() in _EDITION_WORDS for w in tag.split()):
            return tag
    found = g.get('edition')
    # The end of a site's address, "[y2flix.cc]", is not "Criterion Collection".
    sites = [re.fullmatch(r'[\W_]*cc[\W_]*', cleaned[a:b], re.IGNORECASE)
             and re.match(r'[^\s\])]*[\])]', cleaned[a:])
             or re.fullmatch(r'[\W_]*cc[\W_]*', cleaned[a:b])
             for a, b in _span(g, 'edition')]
    if found and not (sites and all(sites)):
        return str(found[0] if isinstance(found, list) else found)
    years = _span(g, 'year')
    if years and _FINAL_CUT.search(cleaned, years[-1][1]):
        return "Final Cut"
    return None


# Names in the form this app writes. guessit can read such a name differently
# from the one it was built from ("The Darjeeling Limited (2007)" as a limited
# release of "The Darjeeling"), and then every run renames the file again. The
# form says exactly where the title is, so take it from there.
_OWN_TAIL = (r'(?: \{(?P<edition>[^{}]+)\})?(?: pt(?P<part>\d+))?%s'
             r'(?: \[(?:\d{3,4}[pi]|[48]k)\])?(?: \[[\d.]+ ?GB\])?$')
_OWN_TITLE = re.compile(
    r'^(?P<title>.+?) \((?:18|19|20)\d\d\)' + _OWN_TAIL % '', re.IGNORECASE)
_OWN_EPISODE = re.compile(
    r'^.+? (?:S\d{2,4}E\d{2,3}(?:-E\d{2,3})*|\d{4}-\d\d-\d\d)'
    r'(?: - (?P<episode_title>.+?))?' + _OWN_TAIL % r'(?: \(\d{4}\))?',
    re.IGNORECASE)
_RELEASE_KEYS = ('source', 'video_codec', 'audio_codec', 'streaming_service',
                 'website', 'cd')


def _own_form(g, cleaned: str, kind_hint: str | None):
    """The parts of a name already in our own form, or None."""
    pattern = {'movie': _OWN_TITLE, 'show': _OWN_TITLE,
               'episode': _OWN_EPISODE}.get(kind_hint)
    # Release details mean it was never through here, except for the few that
    # are also ordinary words: "The Girl in the Spiders Web (2019)".
    if pattern is None or any(
            cleaned[start:end].strip(' ._-').lower() not in ('web', 'cam', 'ts')
            or cleaned[end:end + 1].isalnum()       # the "WEB" of "WEBRip"
            for key in _RELEASE_KEYS for start, end in _span(g, key)):
        return None
    m = pattern.match(_strip_video_ext(cleaned))
    if not m:
        return None
    if re.search(r'(?<!\d)\d{3,4}p', m['title'] if pattern is _OWN_TITLE
                 else m['episode_title'] or '', re.IGNORECASE):
        return None
    if pattern is _OWN_TITLE:
        title = m['title']
        if (re.search(r'[/\\_]', title)
                or ('.' in title and ' ' not in title)):
            return None
    return m


# Codes of countries that a release name uses to mean something else.
_NOT_COUNTRIES = frozenset({'TV', 'CC', 'SD'})


def _dropped_country(g, cleaned: str) -> str | None:
    """The country in "The Traitors (IN)", where guessit does not know it.

    It reads only a handful, and without the tag two different shows get the
    same name.
    """
    title = _span(g, 'title')
    tag = title and re.match(r'[\s._]*\(([A-Z]{2})\)', cleaned[title[0][1]:])
    if not tag or tag[1] in _NOT_COUNTRIES:
        return None
    try:
        return Country(tag[1]).alpha2
    except ValueError:
        return None


def _limited_in_title(g, cleaned: str) -> str:
    """" Limited" when guessit took that word of a title for an edition.

    A limited release says so after the year ("Lord.of.War.2005.LIMITED").
    """
    title, edition, year = (_span(g, k) for k in ('title', 'edition', 'year'))
    if not edition or not title or not year:
        return ''
    start, end = edition[0]
    word = cleaned[start:end].strip(' ._-')
    if (word.lower() == 'limited' and end <= year[-1][0]
            and not re.search(r'\w', cleaned[title[0][1]:start])):
        return f' {word}'
    return ''


def _span(g, key):
    """(start, end) of each match guessit made for `key`, in name order."""
    matches = getattr(g, 'matches', None) or {}
    return sorted((m.start, m.end) for m in (matches.get(key) or []))


def _full_title(g, cleaned: str, title: str) -> tuple[str, bool]:
    """Put back the parts of a title that guessit files under other keys.

    "The Lord of the Rings - The Two Towers (2002)" is reported as title "The
    Lord of the Rings" plus an "alternative_title", and "Dune Part Two (2024)"
    as "Dune" plus part 2. Using `title` alone renamed the first to "The Lord
    of the Rings (2002)", losing which film it is.

    Returns (title, part_is_in_title). Only text that directly follows the
    title and comes before the year or season is taken, so "Movie.1999.Part.2"
    (disc two of a film) still reports a part.
    """
    spans = _span(g, 'title')
    if not spans:
        return title, False
    end = spans[0][1]
    stops = [start for key in ('year', 'season', 'episode', 'date')
             for start, _ in _span(g, key) if start >= end]
    stop = min(stops, default=None)

    alternatives = g.get('alternative_title')
    if isinstance(alternatives, str):
        alternatives = [alternatives]
    alt_spans = _span(g, 'alternative_title')
    if alternatives and len(alternatives) == len(alt_spans):
        for text, (start, alt_end) in zip(alternatives, alt_spans):
            # The match itself may include the separator, so measure the gap
            # from the end of the title to where the words begin.
            first_word = re.search(r'\w', cleaned[start:alt_end])
            words_at = start + (first_word.start() if first_word else 0)
            # guessit's own span can also swallow the separator at its end.
            tail = re.search(r'[^\w)\]!?\'"]*$', cleaned[:end])
            if (not _DASH_GAP.match(cleaned[tail.start():words_at])
                    or (stop is not None and start >= stop)):
                break
            title = f"{title} - {text}"
            end = alt_end

    # A volume is always part of the title: nothing else in a built name would
    # carry it, and "Kill Bill Vol. 1" and "Vol. 2" both became "Kill Bill".
    volume_spans = _span(g, 'volume')
    if len(volume_spans) == 1 and (stop is None or volume_spans[0][0] < stop):
        words = re.sub(r'[\s._]+', ' ', cleaned[end:volume_spans[0][1]]).strip(' -([')
        if re.fullmatch(r'vol(?:ume)?\.? ?\w+', words, re.IGNORECASE):
            return f"{title} {words}", False

    part_spans = _span(g, 'part')
    if len(part_spans) == 1 and stop is not None and part_spans[0][0] < stop:
        # guessit's span covers the number only; the word before it is what
        # sits between the title and the number.
        between = cleaned[end:part_spans[0][1]]
        words = re.sub(r'[\s._]+', ' ', between).strip(' -([')
        if re.fullmatch(r'(?:part|pt)\.? ?\w+', words, re.IGNORECASE):
            return f"{title} {words}", True
    return title, False


def parse_name(name: str, kind_hint: str | None = None,
               custom_patterns: list[str] = (),
               catalog_db: Path | None = None, *,
               use_catalog: bool = True) -> ParsedName:
    """Parse a file or folder name into its media parts.

    Fallback chain: guessit -> bare-number title ("1917.mkv") -> raw stem
    with separators mapped to spaces ("[REC]"), tagged source="raw" so the
    wizard can offer LLM cleaning for those.

    `kind_hint` is "movie", "episode", or "show" for a show's own folder.
    """
    cleaned = pre_clean(name, custom_patterns)
    is_show_folder = kind_hint == "show"
    g = (_guess_show_folder(cleaned) if is_show_folder
         else _guess(cleaned, kind_hint, False))

    def _first(key):
        val = g.get(key)
        return val[0] if isinstance(val, list) and val else val

    eps = g.get('episode')
    episodes = [] if eps is None else (list(eps) if isinstance(eps, list) else [int(eps)])

    title = _first('title')
    year = _first('year')
    source = "guessit"
    part_in_title = False
    if title:
        title, part_in_title = _full_title(g, cleaned, str(title))
    is_tv = is_show_folder or kind_hint == "episode"
    if (title and year is not None and str(title) == str(year)
            and (is_tv or cleaned.count(str(year)) == 1)):
        # One number cannot be both. For the show "1923" even "1923 (1923)" is
        # an earlier run's mistake, though a film can be "1984 (1984)".
        year = None
    limited = _limited_in_title(g, cleaned) if title else ''
    if limited:
        title = f"{title}{limited}"

    # Fold the country back into the title ("The Office (US)") — otherwise
    # re-parsing our own output would strip it and renames never settle.
    if title and 'country' in g:
        country = _first('country')
        if country is not None:
            code = getattr(country, 'alpha2', str(country))
            # The ISO code is GB, but everyone, media servers included, writes
            # "The Office (UK)".
            code = 'UK' if code == 'GB' else code
            if code and not str(title).endswith(f" ({code})"):
                title = f"{title} ({code})"

    elif title and is_tv:
        code = _dropped_country(g, cleaned)
        if code and not str(title).endswith(f"({code})"):
            title = f"{title} ({code})"

    if not title:
        stem = _strip_video_ext(cleaned).strip()
        if year is not None and (
            stem == str(year)
            or re.match(rf'^{re.escape(str(year))}(?:[.\s_\-(]|$)', stem)
        ):
            # "1917.mkv" or "1917.1080p.BluRay.mkv": the leading year IS the title.
            title, year = str(year), None
        else:
            raw = stem
            if year is not None:
                raw = raw.replace(str(year), '')
            raw = re.sub(r'[._\-]+', ' ', raw)
            title = re.sub(r'\s{2,}', ' ', raw).strip()
            source = "raw"
        if not title:
            title = _strip_video_ext(cleaned).strip()
            source = "raw"

    edition = (None if limited and len(_span(g, 'edition')) == 1
               else _edition(g, cleaned))
    # Explicit None check: `part or cd` would discard a legitimate part 0.
    part = _first('part')
    if part is None:
        part = _first('cd')
    try:
        part = int(part) if part is not None else None
    except (TypeError, ValueError):
        part = None
    if part_in_title:
        part = None

    episode_title = _first('episode_title')
    if isinstance(episode_title, str) and '-' in episode_title:
        # Excluding release_group prevents hyphenated titles like WALL-E from
        # breaking, but can leave a trailing "-GROUP" attached to episode_title.
        # Validate that the stripped release group actually matches the suffix
        # so genuinely hyphenated episode titles cannot be altered.
        g_with_rg = _guess(cleaned, None if is_show_folder else kind_hint, True)
        rg = g_with_rg.get('release_group')
        rg_str = rg[0] if isinstance(rg, list) and rg else (rg if isinstance(rg, str) else '')
        rg_ep = g_with_rg.get('episode_title')
        rg_ep_str = rg_ep[0] if isinstance(rg_ep, list) and rg_ep else (rg_ep if isinstance(rg_ep, str) else '')
        if (rg_str and rg_ep_str
                and episode_title.casefold().endswith(f"-{rg_str.casefold()}")
                and rg_ep_str.strip() == episode_title[:-len(rg_str) - 1].strip()):
            episode_title = rg_ep_str
    if episode_title is not None:
        # guessit leaves the dash on "S11E13 - T-R-A-S-H", and the name builder
        # adds its own, so the title gained one with every run.
        episode_title = str(episode_title).strip(' -_\u2013\u2014') or None

    own = _own_form(g, cleaned, kind_hint)
    if own:
        parts = own.groupdict()
        if parts.get('title'):
            title, source = parts['title'], "guessit"
        if 'episode_title' in parts:
            episode_title = (parts['episode_title'] or '').strip(' -') or None
        edition = edition if parts['edition'] else None
        part = int(parts['part']) if parts['part'] else None

    kind = "episode" if is_show_folder else g.get('type', 'unknown')
    if (kind == "episode" and kind_hint is None and year is not None
            and g.get('season') is None and not episodes and not g.get('date')):
        kind = "movie"    # called an episode over a word like "Final"

    screen_size = _first('screen_size')
    date_val = _first('date')
    if _first('season') is not None and episodes:
        date_val = None     # "S02E21 - 18-5-4" is a title, not May 18, 2004

    parsed = ParsedName(
        title=str(title),
        year=year,
        season=_first('season'),
        episodes=episodes,
        quality=str(screen_size) if screen_size is not None else None,
        date=date_val,
        episode_title=str(episode_title) if episode_title is not None else None,
        kind=kind,
        source=source,
        edition=edition,
        part=part,
    )
    if not use_catalog:
        return parsed
    from .catalog import refine_parsed
    effective_hint = kind_hint or ("episode" if parsed.kind == "episode" else None)
    return refine_parsed(parsed, kind_hint=effective_hint, db_path=catalog_db)
