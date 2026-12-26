"""Pure planning: inspect disk (read-only), emit operations.

Nothing in this module writes to disk. Every mutation the tool ever makes
is an Op produced here (or in extfix) and executed by mediaorg.execute.
"""

import functools
import os
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from .catalog import normalize_title
from .parse import (COMPANION_EXTS, VIDEO_EXTS, ParsedName, is_junk_dir,
                    is_junk_name, is_media_file, parse_name, repair_text)


# --- Unicode / filesystem helpers -------------------------------------------

def norm(name: str) -> str:
    """Unicode-normalise a name for comparison.

    macOS returns decomposed (NFD) names from ``scandir`` while guessit emits
    composed (NFC) titles, so raw string equality reports "needs renaming" on
    every single run for any accented title and renames never converge. Every
    idempotency comparison must run both sides through this.
    """
    return unicodedata.normalize('NFC', name or '')


@functools.lru_cache(maxsize=256)
def _dir_is_case_sensitive(directory: str) -> bool:
    """Probe (read-only) whether `directory`'s filesystem is case-sensitive.

    ``os.path.normcase`` is the identity function on POSIX, so it cannot tell
    us this: on macOS/APFS and on Linux with an NTFS/exFAT drive — the most
    common media-library setups — case collisions went completely undetected.
    """
    d = Path(directory)
    try:
        for entry in os.scandir(d):
            swapped = entry.name.swapcase()
            if swapped == entry.name:
                continue
            return not os.path.lexists(d / swapped)
    except OSError:
        pass
    # Nothing to probe with: fall back to the platform default.
    return os.name != 'nt' and sys.platform != 'darwin'


def _nearest_existing(path: Path) -> Path:
    p = Path(os.path.abspath(path))
    while not p.exists():
        parent = p.parent
        if parent == p:
            return p
        p = parent
    return p


def _collision_key(p: Path) -> str:
    """Key under which two destinations count as "the same target"."""
    key = norm(str(p))
    if not _dir_is_case_sensitive(str(_nearest_existing(p.parent))):
        key = key.casefold()
    return os.path.normcase(key)


@functools.lru_cache(maxsize=1)
def _windows_long_paths_enabled() -> bool:
    if os.name != 'nt':
        return True
    try:
        import winreg
        key = r"SYSTEM\CurrentControlSet\Control\FileSystem"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key) as handle:
            return bool(winreg.QueryValueEx(handle, "LongPathsEnabled")[0])
    except Exception:
        return False


def max_path_length() -> int:
    """Longest full path the current platform will accept."""
    if os.name == 'nt' and not _windows_long_paths_enabled():
        return 259  # MAX_PATH (260) minus the terminating NUL
    return 4095

# --- Op model ---------------------------------------------------------------

@dataclass(frozen=True)
class Op:
    kind: str          # "move" | "mkdir" | "rmdir" (rmdir = only-if-empty)
    src: Path | None   # None for mkdir/rmdir
    dst: Path


@dataclass
class Plan:
    ops: list[Op] = field(default_factory=list)
    skipped: list[tuple[Op, str]] = field(default_factory=list)

    def merge(self, other: "Plan") -> None:
        self.ops.extend(other.ops)
        self.skipped.extend(other.skipped)


# --- Episode/season detection (name-level, regex — tuned patterns ported) ---

# Season allows 4 digits for date-style seasons ("S2024E05"); the episode's
# trailing (?!\d) is load-bearing — with a bare \d{1,2} the pattern truncated
# "S01E101" to episode 10, silently misfiling every 3-digit episode.
_SE_CORE = r'[Ss](\d{1,4})[Ee](\d{1,3})(?!\d)'

# SxxEyy (group 1=season) or bare NxN like "1x2"/"9x9" (groups 2, 3).
EPISODE_PATTERN = re.compile(
    r'(?:[Ss](\d{1,4})[Ee]\d{1,3}(?!\d)|(?<!\d)(\d{1,2})[xX](\d{1,2})(?!\d))')
# Pure season folders: "Season 1", "Season.01", "Series 1", "S01", "Season 1 (2024)".
# Release details may follow: "S07.720p.BluRay", "Season 5 (AMZN WEB-DL)".
# Unrecognised, such a folder was taken for a show and its episodes were
# renamed to "S07 720p BluRay S07E19".
SEASON_FOLDER_PATTERN = re.compile(
    r'^(?:(?:season|series|saison|staffel)[\s._-]*|s)(\d{1,4})'
    r'(?:\s*\(\d{4}\)'
    r'|[\s._-]*(?:[(\[][^)\]]*?)?(?<![a-z0-9])'
    r'(?:(?:19|20)\d\d|\d{3,4}[pi]|[48]k|uhd|hdr\w*|web(?:[ ._-]?(?:dl|rip))?'
    r'|blu-?ray|b[dr]rip|hdtv|dvd\w*|remux|[xh][ .]?26[45]|hevc|xvid|complete'
    r'|amzn|nf|dsnp|hmax|proper|repack)(?![a-z0-9]).*)?$',
    re.IGNORECASE,
)
# Already-normalized names the organizer must leave untouched (incl. the
# year-tagged form the rename scheme produces). Zero-padding is deliberately
# NOT canonical: accepting "Season 01" here left organize skipping it while
# the renamer looked for the literal "Season 1", so it could never be fixed.
_CANONICAL_SEASON = re.compile(r'^Season (0|[1-9]\d{0,3})( \(\d{4}\))?$')
# Abbreviated "ShowTitle S02" form only — no dashes/pipes/dots, optional year.
SEASON_LIKE_PATTERN = re.compile(r'^([^\-\|.]+?)\s+[Ss](\d{1,4})(?:\s*\(?\d{4}\)?)?\s*$')
# Specials live outside the numbered seasons but still mark their parent as a
# show: a show whose only content is a "Specials" folder is still a show, and
# without this the show search walks straight past it. Defined here, with the
# other name-classification patterns, so the scanner and the organizer cannot
# disagree about what counts as a show.
SPECIALS_FOLDER_PATTERN = re.compile(
    r'^(?:specials?|extras?|featurettes?|bonus|trailers?|interviews?'
    r'|deleted[ ._-]?scenes|behind[ ._-]?the[ ._-]?scenes)$',
    re.IGNORECASE)
# Note: "Other" is deliberately NOT in that list, despite being one of the
# names media servers use for local extras. This pattern also decides what the
# show search treats as a show's own content and steps over, so a catch-all
# bucket named "TV/Other/" made every show beneath it undiscoverable. The rest
# of the names are safe because a folder called "Trailers" or "Specials" is
# almost never a show, whereas "Other" is an ordinary bucket name.

_SXXEYY = re.compile(_SE_CORE)
_NXN = re.compile(r'(?<!\d)(\d{1,2})[xX](\d{1,2})(?!\d)')


def extract_season_episode(name: str) -> tuple[int | None, int | None]:
    m = _SXXEYY.search(name) or _NXN.search(name)
    if m:
        return int(m.group(1)), int(m.group(2))
    return None, None


# Worth asking guessit about: 2024.01.15, 15-01-2024 or 20240115.
_MAYBE_DATE = re.compile(r'\d{1,4}[\W_]\d{1,2}[\W_]\d{1,4}|\d{6}')


def is_episode_name(name: str, custom_patterns=()) -> bool:
    """Does this name carry a season and episode number, or an air date?

    Not guessit's verdict alone: it takes the number in "Fahrenheit 451" for
    an episode, and "The Final Cut" for a finale.
    """
    if extract_season_episode(name)[0] is not None:
        return True
    return bool(_MAYBE_DATE.search(name)) and parse_name(
        name, kind_hint="episode", custom_patterns=custom_patterns
    ).date is not None


_NAME_GROUP = re.compile(r'[(\[{]([^)\]}]*)[)\]}]')
_NOT_A_TITLE = re.compile(r'(?:19|20)\d\d|\d{3,4}[pi]|[48]k|[\d.]+ ?gb', re.IGNORECASE)


def has_title(name: str) -> bool:
    """False for "(2009) [720p].mkv": a name that says nothing about what it is.

    A tag that opens the name can be the title itself, as in "[REC] (2007)".
    """
    stem = Path(name).stem if is_media_file(name) else name
    if re.search(r'[^\W_]', _NAME_GROUP.sub('', stem)):
        return True
    first = _NAME_GROUP.match(stem.strip())
    return bool(first and first.group(1).strip()
                and not _NOT_A_TITLE.fullmatch(first.group(1).strip()))


def _season_of(name: str) -> int | None:
    """Season number a file or folder name declares, or None.

    The loose NxN form is only trusted for video files. Aspect-ratio artwork
    names are standard in Plex/Kodi libraries, and "banner-16x9.jpg" is not
    season 16 episode 9 — reading it as one invented a "Season 16" folder and
    moved the artwork into it. This is the same caution ``_is_show_marker_dir``
    already applies to folder names, applied to file names too.
    """
    if Path(name).suffix.lower() in VIDEO_EXTS:
        snum, _ep = extract_season_episode(name)
        return snum
    m = _SXXEYY.search(name)
    return int(m.group(1)) if m else None


def _is_show_marker_dir(name: str) -> bool:
    """Does a subdirectory with this name mark its parent as a show folder?

    Folder names only count with a strict SxxEyy marker — bare NxN like
    "9x9" appears in junk names ("WATCH - Show 9x9 - FREE") and must not
    classify. NxN still counts for files and inside season folders.
    """
    return bool(_SXXEYY.search(name)
                or SEASON_FOLDER_PATTERN.match(name.strip())
                or SPECIALS_FOLDER_PATTERN.match(name.strip())
                or SEASON_LIKE_PATTERN.match(name))


def has_season_structure(path: Path) -> bool:
    """Does this folder hold season/specials/episode *subfolders*?

    The distinction from :func:`folder_has_episodes_or_seasons` matters when
    deciding how deep a show lives: a folder with real season folders is a
    show, whereas one holding only loose episode files might instead be a dump
    folder sitting inside the show.
    """
    try:
        return any(e.is_dir(follow_symlinks=False) and _is_show_marker_dir(e.name)
                   for e in os.scandir(path))
    except OSError:
        return False


def folder_has_episodes_or_seasons(path: Path) -> bool:
    """Is this folder a TV-show root (contains episodes/seasons)?"""
    try:
        items = list(os.scandir(path))
    except OSError:
        return False
    for entry in items:
        name = entry.name
        if entry.is_dir(follow_symlinks=False):
            if _is_show_marker_dir(name):
                return True
        elif entry.is_file(follow_symlinks=False):
            if is_media_file(name) and EPISODE_PATTERN.search(name):
                return True
    return False


# How far below the library root the show search will descend. Wrapper
# layouts in the wild go about as deep as "Genre/SubGenre/Show"; four levels
# covers those without walking an entire NAS looking for TV that isn't there.
SHOW_SEARCH_MAX_DEPTH = 4

SUBTITLE_EXTS = {'.srt', '.sub', '.idx', '.ass', '.ssa', '.vtt'}
# One folder of subtitles per episode makes this look like a show of its own.
_SUBTITLE_DIR = re.compile(r'^(?:subs|subtitles?)$', re.IGNORECASE)


def _child_dirs(directory: Path) -> list[Path]:
    try:
        return sorted(
            (Path(e.path) for e in os.scandir(directory)
             if e.is_dir(follow_symlinks=False) and not is_junk_dir(e.name)),
            key=lambda p: p.name)
    except OSError:
        return []


def _has_own_season_content(directory: Path) -> bool:
    """Does this directory hold numbered seasons or loose episodes *itself*?

    Deliberately narrower than :func:`folder_has_episodes_or_seasons`: a
    subfolder whose *name* carries SxxEyy, and a specials folder, do not
    count. Both are things a wrapper can contain by accident — one stray
    release folder or a stray "Extras" directory in the library root would
    otherwise make the entire library qualify as a single show.
    """
    try:
        items = list(os.scandir(directory))
    except OSError:
        return False
    for entry in items:
        if entry.is_dir(follow_symlinks=False):
            name = entry.name.strip()
            if (SEASON_FOLDER_PATTERN.match(name)
                    or SEASON_LIKE_PATTERN.match(entry.name)):
                return True
        elif entry.is_file(follow_symlinks=False):
            if is_media_file(entry.name) and EPISODE_PATTERN.search(entry.name):
                return True
    return False


def find_show_roots(library_root: Path,
                    max_depth: int = SHOW_SEARCH_MAX_DEPTH) -> list[Path]:
    """Every show folder under `library_root`, however deeply it is nested.

    Two rules, applied in this order to each directory:

    1. If it holds numbered season folders or loose SxxEyy episode files of
       its own, it is the show. A stray episode-bearing subfolder next to
       those ("Show/Season 1" plus "Show/Disc 1") is a dump folder to tidy up,
       not a rival show.
    2. Otherwise, look below it first. If anything down there is a show, this
       directory is a wrapper — a genre or alphabet bucket — and is left
       alone, however show-like its own contents made it look. Only when
       nothing below qualifies does a directory get to claim itself.

    Rule 2 has to search the whole subtree, not just the immediate children:
    with shows two levels down ("TV/Drama/Breaking Bad"), a single stray
    release folder in the library root was enough to make the root itself
    qualify, and every show in the library was then lifted into "TV/Season N".

    There is deliberately no heuristic for deciding that a qualifying folder
    is "really" a dump folder belonging to its parent.
    "Show/Downloads/Show.S01E01.mkv" and "Genre/Show/Show.S01E01.mkv" are the
    same shape on disk, and an earlier attempt to tell them apart by depth
    merged sibling flat shows — "Genre/ShowA" and "Genre/ShowB" both collapsed
    into "Genre/Season 1", with both show folders removed. A wrapper holding
    flat shows is a mainstream layout; guessing wrong there is far worse than
    naming a dump folder as the show, which the Folder Fixed column corrects.
    """
    library_root = Path(library_root)

    def collect(directory: Path, depth: int) -> list[Path]:
        own = _has_own_season_content(directory)
        below: list[Path] = []
        if depth <= max_depth:
            for child in _child_dirs(directory):
                # Season/specials/episode folders are this directory's own
                # content, so never treat them as candidate shows.
                if (_is_show_marker_dir(child.name)
                        or _SUBTITLE_DIR.match(child.name.strip())):
                    continue
                found = collect(child, depth + 1)
                if own:
                    # This directory is already a show, so most of what is
                    # inside it belongs to it. Only a child with season
                    # folders of its own is unambiguously a separate show; one
                    # holding just loose episodes is a dump folder to tidy up.
                    found = [p for p in found if has_season_structure(p)]
                below.extend(found)
        if own:
            # A library root can be a show *and* hold other shows beside it.
            # Returning early here dropped those siblings silently — they were
            # never organized and never even appeared in the spreadsheet.
            return [directory] + below
        if below:
            return below
        return [directory] if folder_has_episodes_or_seasons(directory) else []

    return collect(library_root, 1)


def _companion_matches_stem(comp_stem: str, video_stem: str) -> bool:
    """True when `comp_stem` equals `video_stem` or extends it at a boundary."""
    if not comp_stem.startswith(video_stem):
        return False
    if len(comp_stem) == len(video_stem):
        return True
    return comp_stem[len(video_stem)] in ('.', '-', '_', ' ', '[', '(')


def companion_files(video: Path) -> list[Path]:
    """Non-video files next to `video` sharing its stem (subs, nfo, art)."""
    out = []
    norm_video_stem = norm(video.stem)
    try:
        entries = list(os.scandir(video.parent))
    except OSError:
        return out

    file_entries = []
    for entry in entries:
        try:
            if entry.is_file(follow_symlinks=False):
                file_entries.append(entry)
        except OSError:
            continue

    # Sibling video stems so e.g. "Movie.2020.mkv" does not steal
    # "Movie.2020.Extended.srt" from "Movie.2020.Extended.mkv". Built from
    # `entries` by name so a transient stat failure on a sibling video does
    # not hide it from the longest-stem specificity check.
    other_video_stems = [
        norm(Path(e.name).stem) for e in entries
        if Path(e.path) != video and is_media_file(e.name)
    ]

    for entry in file_entries:
        p = Path(entry.path)
        if p == video:
            continue
        if (p.suffix.lower() in COMPANION_EXTS
                and not is_junk_name(p.name)):
            norm_comp_stem = norm(p.stem)
            if not _companion_matches_stem(norm_comp_stem, norm_video_stem):
                continue
            if any(len(s) > len(norm_video_stem)
                   and _companion_matches_stem(norm_comp_stem, s)
                   for s in other_video_stems):
                continue
            out.append(p)
    return sorted(out)


# --- Collision checking -----------------------------------------------------

def _same_file(a: Path, b: Path) -> bool:
    try:
        return a.samefile(b)
    except OSError:
        return False


def _is_case_only_rename(src: Path, dst: Path) -> bool:
    return (src.parent == dst.parent
            and src.name != dst.name
            and src.name.casefold() == dst.name.casefold())


def check_collisions(ops: list[Op], *,
                     dropped: tuple[Op, ...] | list[Op] = ()) -> Plan:
    """Split ops into safe vs skipped. Never overwrite, never auto-suffix.

    `dropped` is for re-validating a plan the *user* has trimmed: ops removed
    by hand are gone from `ops`, so nothing below would know their directories
    are no longer going to be emptied. Passing them here keeps the rmdir rule
    at the bottom of this function the single place that decides that.
    """
    plan = Plan()
    limit = max_path_length()
    by_dst: dict[str, list[Op]] = {}
    by_src: dict[str, list[Op]] = {}
    for op in ops:
        by_dst.setdefault(_collision_key(op.dst), []).append(op)
        if op.kind == "move" and op.src:
            by_src.setdefault(_collision_key(op.src), []).append(op)

    for op in ops:
        if op.kind == "move":
            if op.src and len(by_src[_collision_key(op.src)]) > 1:
                plan.skipped.append((op, "conflict: multiple targets for same source"))
                continue
            group = by_dst[_collision_key(op.dst)]
            if sum(1 for o in group if o.kind == "move") > 1:
                plan.skipped.append((op, "conflict: multiple sources map to same target"))
                continue
            if len(str(op.dst)) > limit:
                plan.skipped.append((
                    op, f"destination path is {len(str(op.dst))} characters, "
                        f"over this system's {limit} limit"))
                continue
            if os.path.lexists(op.dst):
                # samefile() is also true for hardlinks, so it must not be
                # used on its own to wave a move through: doing so sent a
                # hardlink pair down the two-step rename path and destroyed
                # one of the two directory entries, unjournaled.
                if not (op.src and _is_case_only_rename(op.src, op.dst)
                        and _same_file(op.src, op.dst)):
                    plan.skipped.append((op, f"conflict: target already exists: {op.dst}"))
                    continue
            if op.src and not os.path.lexists(op.src):
                plan.skipped.append((op, f"source missing: {op.src}"))
                continue
        plan.ops.append(op)

    # A planner emits rmdir for a directory it expects its own moves to have
    # emptied. Dropping one of those moves above leaves the directory
    # occupied, so the rmdir is now guaranteed to fail — and to keep failing
    # identically on every future run, since nothing about the state changes.
    # Drop those too, rather than reporting a failure the user cannot act on.
    blocked = {op.src.parent for op, _ in plan.skipped
               if op.kind == "move" and op.src}
    blocked |= {op.src.parent for op in dropped
                if op.kind == "move" and op.src}
    if blocked:
        surviving = []
        for op in plan.ops:
            if op.kind == "rmdir" and any(op.dst == b or op.dst in b.parents
                                          for b in blocked):
                plan.skipped.append(
                    (op, "directory will not be empty: a move out of it "
                         "was skipped"))
                continue
            surviving.append(op)
        plan.ops = surviving

    # The mirror image, and only ever reachable from a hand-trimmed plan: a
    # planner emits mkdir for a directory it is about to move files into, so
    # excluding those moves leaves a mkdir that would create an empty folder
    # nobody asked for. Restricted to directories a *dropped* move was headed
    # for, so a planner's own output is never second-guessed — and note the
    # converse needs no handling, since excluding a mkdir while keeping a move
    # into it changes nothing: _do_move creates missing parents itself.
    orphaned = {op.dst.parent for op in dropped if op.kind == "move"}
    # Same union as the rmdir rule above: a move this call skipped (source
    # missing, path too long, duplicate target) is just as gone as one the user
    # excluded, and leaving its mkdir behind creates the empty folder anyway.
    orphaned |= {op.dst.parent for op, _ in plan.skipped if op.kind == "move"}
    if orphaned:
        wanted = {op.dst.parent for op in plan.ops if op.kind == "move"}
        surviving = []
        for op in plan.ops:
            if (op.kind == "mkdir" and op.dst in orphaned
                    and not any(w == op.dst or op.dst in w.parents
                                for w in wanted)):
                plan.skipped.append(
                    (op, "folder no longer needed: every move into it "
                         "was excluded"))
                continue
            surviving.append(op)
        plan.ops = surviving
    return plan


# --- TV season structure planner --------------------------------------------

def _lift_media(source_dir: Path, dest_for, *, include_root: bool,
                name_for=None) -> list[Op]:
    """Move media files nested below `source_dir` to where `dest_for` says.

    ``dest_for(filename, containing_dir)`` returns the directory a file
    belongs in, or None to leave it alone — so a dump folder holding two
    seasons routes each file to its own season folder in a single pass, and a
    file nobody can place stays exactly where the user put it.

    Walked bottom-up, so a directory is only removed after the files inside it
    have been planned out of it, and an emptied child counts as gone when its
    parent is considered. `include_root` also empties (and removes)
    `source_dir` itself rather than only what is nested below it.

    A directory is only rmdir'd when nothing will be left in it: ``rmdir`` is
    empty-only, so emitting one for a directory that still holds, say, a stray
    .exe would just produce a failed op and a confusing report. OS junk
    (.DS_Store, Thumbs.db) does not count as a leftover — the executor
    quarantines that on its own.

    ``name_for(filename, containing_dir)`` gives the name to use there, for a
    file whose own name only made sense in the folder it came from.
    """
    ops: list[Op] = []
    media_exts = VIDEO_EXTS | COMPANION_EXTS
    emptied: set[Path] = set()
    # os.walk swallows every scandir failure when onerror is None, so an
    # unreadable directory would silently look empty — and an empty directory
    # is exactly what makes the parent look rmdir-able.
    # Which directories could not be read, so their parents can be excluded
    # from rmdir individually. A single shared flag would let one unreadable
    # corner of the tree suppress every rmdir in the walk, leaving unrelated
    # emptied directories behind.
    unreadable: set[Path] = set()
    unreadable_unknown = False

    def note_unreadable(err: OSError) -> None:
        nonlocal unreadable_unknown
        if getattr(err, "filename", None):
            unreadable.add(Path(err.filename))
        else:
            unreadable_unknown = True   # can't localise it: stay cautious

    # Walked top-down so junk directories can be pruned from `dirnames` before
    # they are descended into, then reversed for bottom-up processing. Walking
    # bottom-up directly gives no chance to prune: os.walk would traverse the
    # whole of a Synology @eaDir tree (one subdirectory per media file) and
    # then lift its thumbnails into the library, and for .trashes /
    # $recycle.bin it would resurrect deleted files.
    walked = []
    for dirpath, dirnames, filenames in os.walk(source_dir,
                                                onerror=note_unreadable):
        dirnames[:] = [d for d in dirnames if not is_junk_dir(d)]
        walked.append((dirpath, list(dirnames), filenames))
    walked.reverse()

    for dirpath, dirnames, filenames in walked:
        current = Path(dirpath)
        if current == source_dir and not include_root:
            continue

        staying = []
        for name in sorted(filenames):
            dest = (dest_for(name, current)
                    if is_media_file(name, media_exts) else None)
            if dest is not None and dest != current:
                new_name = name_for(name, current) if name_for else name
                ops.append(Op("move", current / name, dest / new_name))
            elif not is_junk_name(name):
                staying.append(name)

        leftover_dirs = [d for d in dirnames
                         if not is_junk_dir(d) and current / d not in emptied]
        # An unreadable directory is not known to be empty, so never plan a
        # rmdir for it or for anything above it — but leave the rest of the
        # tree alone.
        blocked = unreadable_unknown or any(
            path == current or current in path.parents for path in unreadable)
        if not staying and not leftover_dirs and not blocked:
            ops.append(Op("rmdir", None, current))
            emptied.add(current)
    return ops


def plan_season_structure(show_path: Path) -> Plan:
    """Plan grouping loose SxxEyy items into Season N folders, flattening
    episode subfolders, normalizing season folder names, and merging
    duplicate season folders (e.g. both "S02" and "Season 2" exist).

    Op ordering never depends on a prior rename: content settles into the
    season folder under its EXISTING name; the name-normalizing rename
    happens last.
    """
    show_path = Path(show_path)
    ops: list[Op] = []
    try:
        items = sorted(os.scandir(show_path), key=lambda e: e.name)
    except OSError:
        return Plan()

    folders = [e.name for e in items if e.is_dir(follow_symlinks=False)
               and not is_junk_dir(e.name)]
    files = [e.name for e in items if e.is_file(follow_symlinks=False)]

    season_dirs: dict[int, list[str]] = {}   # snum -> existing folder names
    loose_ep_folders: dict[int, list[str]] = {}

    for folder in folders:
        m = SEASON_FOLDER_PATTERN.match(folder.strip())
        if m:
            season_dirs.setdefault(int(m.group(1)), []).append(folder)
            continue
        # Strict SxxEyy only for loose-folder classification: bare NxN
        # matches junk like "WATCH - Show 9x9 - FREE" (old failing test).
        ep = _SXXEYY.search(folder)
        if ep:
            loose_ep_folders.setdefault(int(ep.group(1)), []).append(folder)
            continue
        sl = SEASON_LIKE_PATTERN.match(folder)
        if sl:
            season_dirs.setdefault(int(sl.group(2)), []).append(folder)

    loose_ep_files: dict[int, list[str]] = {}
    for f in files:
        # Companions (subs/nfo) carry the same SxxEyy code but often not the
        # full video stem (no quality tag), so match by episode code.
        if is_media_file(f, VIDEO_EXTS | COMPANION_EXTS):
            s, e = extract_season_episode(f)
            if s is not None:
                loose_ep_files.setdefault(s, []).append(f)

    def canonical(snum: int) -> str:
        """Existing folder that season content should land in (pre-rename).

        A year-tagged "Season N (YYYY)" is a deliberate rename-scheme output
        and counts as already canonical — organize must not strip the year.
        """
        existing = season_dirs.get(snum, [])
        target = f"Season {snum}"
        if target in existing:
            return target
        for name in existing:
            if _CANONICAL_SEASON.match(name):
                return name
        return existing[0] if existing else target

    def place(filename: str, containing: Path):
        """Season folder `filename` belongs in, or None to leave it alone.

        The single routing rule for every lift. A file is only ever moved when
        something actually says where it goes — its own episode code, or the
        code in the name of the folder holding it. Nothing is placed by
        position alone, so artwork and unrecognised extras stay put.

        Local-extras folders (Specials, Extras, Trailers, Behind The Scenes)
        are a media-server convention and are left intact even when the files
        inside them do carry episode codes.
        """
        try:
            parts = containing.relative_to(show_path).parts
        except ValueError:
            parts = ()
        if any(SPECIALS_FOLDER_PATTERN.match(p.strip()) for p in parts):
            return None
        snum = _season_of(filename)
        if snum is None:
            # Walk up ancestor folders inside the show (e.g.
            # Season 1/Show.S01E01/Subs/eng.srt -> Show.S01E01 declares S01).
            cur = containing
            is_video = Path(filename).suffix.lower() in VIDEO_EXTS
            while cur != show_path:
                snum = _season_of(cur.name)
                if snum is None and is_video:
                    sm = SEASON_FOLDER_PATTERN.match(cur.name.strip())
                    if sm:
                        snum = int(sm.group(1))
                if snum is not None:
                    break
                if show_path not in cur.parents:
                    break
                cur = cur.parent
        return None if snum is None else show_path / canonical(snum)

    videos_by_code: dict[tuple, set[str]] = {}

    def episode_name(filename: str, containing: Path) -> str:
        """Name a subtitle after its episode when only its folder did.

        "Subs/Show.S01E07/10_Greek.srt" would arrive in the season folder as
        "10_Greek.srt", like the Greek subtitle of every other episode.
        """
        if (Path(filename).suffix.lower() not in SUBTITLE_EXTS
                or _season_of(filename) is not None):
            return filename
        while containing != show_path and not _SXXEYY.search(containing.name):
            containing = containing.parent
        if containing == show_path:
            return filename
        if not videos_by_code:
            for _dir, dirnames, names in os.walk(show_path):
                dirnames[:] = [d for d in dirnames if not is_junk_dir(d)]
                for name in names:
                    if is_media_file(name):
                        videos_by_code.setdefault(
                            extract_season_episode(name), set()).add(Path(name).stem)
        # The video's exact name, so the rename step pairs the two up.
        stems = videos_by_code.get(extract_season_episode(containing.name), set())
        owner = next(iter(stems)) if len(stems) == 1 else containing.name
        new_name = f"{owner}.{filename}"
        return (new_name if len(os.fsencode(new_name)) <= MAX_COMPONENT_BYTES
                else filename)

    def lift(source: Path, *, include_root: bool) -> list[Op]:
        return _lift_media(source, place, include_root=include_root,
                           name_for=episode_name)

    # 1. Merge duplicate season folders into the canonical one FIRST — so
    #    that the flatten step below sees the merged content. Subdirectories
    #    are merged by lifting their media rather than by moving the directory
    #    across: a directory moved here would arrive after step 2 had already
    #    planned against the old layout, so its contents were never flattened
    #    and step 2's ops ran against a source that no longer existed.
    for snum, names in sorted(season_dirs.items()):
        canon = canonical(snum)
        for extra in names:
            if extra == canon:
                continue
            extra_path = show_path / extra
            emptied_completely = True
            for child in _child_dirs(extra_path):
                lifted = lift(child, include_root=True)
                if any(o.kind == "move" for o in lifted):
                    ops.extend(lifted)
                    # `place` only routes what it can identify, so a child
                    # holding a placeable episode *and* an unplaceable file
                    # keeps the latter and survives. Only a lift that plans
                    # the child's own rmdir has actually cleared it out.
                    if not any(o.kind == "rmdir" and o.dst == child
                               for o in lifted):
                        emptied_completely = False
                else:
                    ops.append(Op("move", child, show_path / canon / child.name))
            try:
                files_in_extra = sorted(
                    e.name for e in os.scandir(extra_path)
                    if e.is_file(follow_symlinks=False))
            except OSError:
                continue
            for name in files_in_extra:
                ops.append(Op("move", extra_path / name,
                              show_path / canon / name))
            # rmdir is empty-only: planning one for a directory that still has
            # content just fails, and goes on failing identically every run.
            if emptied_completely:
                ops.append(Op("rmdir", None, extra_path))

    # 2. Flatten everything nested inside season folders, at any depth. A
    #    season folder should hold episodes, not a directory tree: per-episode
    #    folders, "Disc 1", and a "Subs" folder inside one of those all get
    #    lifted out. Previously only episode-named folders exactly one level
    #    down were flattened, so "Season 1/Disc 1/ep.mkv" stayed buried.
    #    Only the canonical season folder is walked: step 1 has already
    #    planned the duplicates away, so walking those too produced moves
    #    whose source no longer exists by the time they run.
    for snum in sorted(season_dirs):
        ops.extend(lift(show_path / canonical(snum), include_root=False))

    # 3. Deal with loose episode folders. When one actually holds the episode,
    #    put the FILES into the season folder rather than nesting the folder
    #    inside it — otherwise the episode ends up at
    #    "Season 1/Show.S01E01.1080p/Show.S01E01.1080p.mkv", which step 2
    #    cannot fix because it planned against the pre-move layout.
    #    A folder with nothing recognisable inside is moved wholesale instead,
    #    so we never discard something we did not understand.
    for snum, ep_folders in sorted(loose_ep_folders.items()):
        target = show_path / canonical(snum)
        for ep_folder in sorted(ep_folders):
            ep_path = show_path / ep_folder
            lifted = lift(ep_path, include_root=True)
            if any(o.kind == "move" for o in lifted):
                ops.extend(lifted)
            else:
                ops.append(Op("move", ep_path, target / ep_folder))

    # 3b. Any other subfolder that turns out to hold episodes — a "Downloads"
    #     dump, a disc rip — gets its episodes routed into the right season
    #     folder, per file, since one folder can hold several seasons. Nothing
    #     else sees these: they are not inside a season folder (so step 2
    #     misses them) and their name carries no SxxEyy (so step 3 misses
    #     them). Files with no episode code are left exactly where they are.
    handled = {name for names in season_dirs.values() for name in names}
    handled |= {name for names in loose_ep_folders.values() for name in names}

    for folder in folders:
        child = show_path / folder
        # Never reach into a folder with season folders of its own — that is a
        # nested show, not a dump folder. Without this, one mis-detected show
        # root dismantled every real show below it.
        if (folder in handled
                or SPECIALS_FOLDER_PATTERN.match(folder.strip())
                or (has_season_structure(child)
                    and not _SUBTITLE_DIR.match(folder.strip()))):
            continue
        lifted = lift(child, include_root=True)
        # Only act when there is an episode to lift. Otherwise this is a
        # folder we have no business touching, and the trailing rmdirs would
        # be us tidying away empty directories nobody asked us to remove.
        if any(o.kind == "move" for o in lifted):
            ops.extend(lifted)

    # 4. Move loose episode files (videos + same-code companions) into the
    #    season folder.
    for snum, filenames in sorted(loose_ep_files.items()):
        target = show_path / canonical(snum)
        for filename in sorted(filenames):
            ops.append(Op("move", show_path / filename, target / filename))

    # 5. Rename season folders to "Season N" — last, so nothing above
    #    depends on the new name. "Season N (YYYY)" is left as-is.
    for snum, names in sorted(season_dirs.items()):
        canon = canonical(snum)
        if not _CANONICAL_SEASON.match(canon):
            ops.append(Op("move", show_path / canon,
                          show_path / f"Season {snum}"))

    return check_collisions(ops)


# --- Loose movie files planner ----------------------------------------------

_MOVIE_SUPPORT_DIRS = re.compile(
    r'^(?:subs?|subtitles|samples?|artwork|screens?|proof|extrafanart'
    r'|extrathumbs|fanart|posters?|making[ ._-]?of'
    r'|bonus[ ._-]?features?|bonus[ ._-]?materials?|other|scenes?|shorts?'
    r'|commentar(?:y|ies)|bloopers?|outtakes?|promos?|teasers?|previews?'
    r'|bdmv|video_ts|audio_ts)$',
    re.IGNORECASE,
)
_SUPPORT_VIDEO_NAME = re.compile(
    r'^(?:sample[.\s_-]+|interview[.\s_-]+with[.\s_-]+(?:the[.\s_-]+)?(?:cast|crew|director|producer|writer|filmmaker|composer|editor|creator|author|star)s?\b)'
    # A site's own advert, also after an earlier run called it a movie.
    r'|^(?:www\.)?[\w-]+\.(?:com|org|net|to|mx|cc|ag)$'
    r'|^(?:www[ .])?(?:rarbg|yts|yify|ettv|eztv)[ ._-](?:com|org|to|mx|ag|re)\b.*$'
    r'|(?:^|[.\s_-])(?:samples?|trailers?|teasers?|featurettes?'
    r'|bonus(?:[ ._-]?(?:discs?|features?|materials?))?'
    r'|previews?|proof|interviews?'
    r'|deleted[ ._-]?scenes?|behind[ ._-]?the[ ._-]?scenes?)'
    r'(?:[.\s_-]?\d{1,2})?'
    r'(?:[.\s_-]+(?:\d{1,2}|(?:480|576|720|1080|2160)[pi]|4k|uhd|hd|sdr'
    r'|hdr(?:10\+?)?|dv|bluray|bdrip|brrip|web(?:[ ._-]?dl|rip)?|hdtv|dvdrip'
    r'|remux|[xh]26[45]|hevc|avc|av1|xvid|aac|ac3|eac3|dts|truehd|atmos'
    r'|10bit|proper|repack))*$',
    re.IGNORECASE,
)


def _dir_has_video(directory: Path,
                   max_depth: int = SHOW_SEARCH_MAX_DEPTH) -> bool:
    walk_errors: list[OSError] = []
    for dirpath, dirnames, filenames in os.walk(
            directory, onerror=walk_errors.append):
        if any(is_media_file(f) for f in filenames):
            return True
        rel_parts = Path(dirpath).relative_to(directory).parts
        if len(rel_parts) >= max_depth:
            dirnames[:] = []
        else:
            dirnames[:] = [d for d in dirnames if not is_junk_dir(d)]
    return False


def _is_movie_wrapper_dir(directory: Path, child_dirs: list[Path],
                          loose_videos: list[Path]) -> bool:
    """True when `directory` is a genre/collection bucket rather than one movie's folder.

    A single loose video inside a subfolder looks identical on disk to
    ``Movies/Movie Name/file.mkv``, so a subfolder only qualifies as a wrapper
    when it contains non-extras child directories that hold media or 2+
    distinct feature movie titles (excluding sample/trailer clips).
    """
    if not loose_videos:
        return False
    feature_videos = [
        v for v in loose_videos if not _SUPPORT_VIDEO_NAME.search(v.stem)
    ]
    parsed = [parse_name(v.name, kind_hint="movie") for v in feature_videos]
    # "The Martian (2015)" with The.Martian.2015.mkv in it is that film's own
    # folder, whatever else is lying around. Splitting it up put the film and
    # its artwork in a second folder of the same name inside the first.
    # The catalog would read "Madagascar Trilogy" as the first of the three.
    own = parse_name(directory.name, kind_hint="movie", use_catalog=False)
    if own.year and any(p.year == own.year and normalize_title(p.title)
                        == normalize_title(own.title) for p in parsed):
        return False
    titles = {normalize_title(p.title) for p in parsed}
    titles.discard('')
    years = {p.year for p in parsed if p.year}
    dated_titles = {normalize_title(p.title) for p in parsed if p.year}
    dated_titles.discard('')
    dir_title = normalize_title(parse_name(directory.name, kind_hint="movie").title)
    if dir_title and dir_title in titles and len(years) <= 1 and len(dated_titles) <= 1:
        return False
    if len(titles) >= 2:
        return True
    real_subdirs = [
        d for d in child_dirs
        if not SPECIALS_FOLDER_PATTERN.match(d.name.strip())
        and not _MOVIE_SUPPORT_DIRS.match(d.name.strip())
        and _dir_has_video(d)
    ]
    return bool(real_subdirs)


def plan_loose_movies(movies_root: Path) -> Plan:
    """Plan moving loose video files in `movies_root` (and wrapper subfolders) into own folders."""
    movies_root = Path(movies_root)
    ops: list[Op] = []
    pre_skipped: list[tuple[Op, str]] = []
    claimed_companions: set[Path] = set()

    def scan_dir(directory: Path, depth: int) -> None:
        try:
            entries = sorted(os.scandir(directory), key=lambda e: e.name)
        except OSError:
            return

        child_dirs: list[Path] = []
        loose_videos: list[Path] = []
        for e in entries:
            try:
                if e.is_dir(follow_symlinks=False):
                    if not is_junk_dir(e.name):
                        child_dirs.append(Path(e.path))
                elif e.is_file(follow_symlinks=False) and is_media_file(e.name):
                    loose_videos.append(Path(e.path))
            except OSError:
                continue

        should_wrap = (
            depth == 0
            or _is_movie_wrapper_dir(directory, child_dirs, loose_videos)
        )
        if should_wrap:
            for p in loose_videos:
                if not p.stem or p.stem in ('.', '..') or '/' in p.stem or '\\' in p.stem:
                    continue  # reject empty or path-traversal stems
                folder = directory / p.stem
                if os.path.lexists(folder) and not folder.is_dir():
                    pre_skipped.append(
                        (Op("move", p, folder / p.name),
                         f"conflict: destination parent is an existing file: {folder}")
                    )
                    continue
                if not folder.exists():
                    ops.append(Op("mkdir", None, folder))
                ops.append(Op("move", p, folder / p.name))
                for comp in companion_files(p):
                    if comp not in claimed_companions:
                        claimed_companions.add(comp)
                        ops.append(Op("move", comp, folder / comp.name))

        if depth < SHOW_SEARCH_MAX_DEPTH:
            for sub in child_dirs:
                if (SPECIALS_FOLDER_PATTERN.match(sub.name.strip())
                        or _MOVIE_SUPPORT_DIRS.match(sub.name.strip())):
                    continue
                scan_dir(sub, depth + 1)

    scan_dir(movies_root, 0)
    plan = check_collisions(ops)
    if pre_skipped:
        plan.skipped = pre_skipped + plan.skipped
    return plan


# --- Naming scheme & name builders ------------------------------------------

class NamingScheme:
    def __init__(self):
        self.movie_folder_include_year = True
        self.movie_folder_include_quality = True
        self.movie_folder_include_size = False
        self.movie_file_include_year = True
        self.movie_file_include_quality = True
        self.movie_file_include_size = False
        # On by default: without them, two cuts or two discs of the same film
        # build identical names and both get skipped as a conflict.
        self.include_edition = True
        self.include_part = True
        self.tv_parent_include_year = True
        self.tv_parent_include_quality = False
        self.tv_season_include_year = True
        self.tv_episode_include_year = False
        self.tv_episode_include_quality = True
        self.tv_episode_include_size = False

    def to_dict(self):
        return dict(self.__dict__)

    @classmethod
    def from_dict(cls, data):
        scheme = cls()
        for k, v in (data or {}).items():
            if hasattr(scheme, k):
                setattr(scheme, k, v)
        return scheme


_FS_UNSAFE = re.compile(r'[:<>"/\\|?*\x00-\x1f\x7f]')
# Zero-width and bidi-override characters: invisible, and they make two names
# that look identical compare unequal.
_INVISIBLE = re.compile(r'[​-‏‪-‮⁠﻿]')
# Windows refuses these as filenames with or without an extension.
_WIN_RESERVED = re.compile(r'^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$', re.IGNORECASE)
# ext4/APFS cap a path component at 255 *bytes*, so a CJK title can bust the
# limit while Python still sees only 200 characters.
MAX_COMPONENT_BYTES = 255
FALLBACK_NAME = "Untitled"


def _clamp_bytes(name: str, limit: int = MAX_COMPONENT_BYTES) -> str:
    if len(name.encode('utf-8')) <= limit:
        return name
    # Trim whole characters so a multi-byte codepoint is never split.
    while name and len(name.encode('utf-8')) > limit:
        name = name[:-1]
    return name.rstrip(' .')


def sanitize(name: str, *, fallback: str = FALLBACK_NAME) -> str:
    """Make a name safe on all target filesystems (Windows is strictest).

    Applied on every platform so a library organised on Linux stays portable.
    Never returns an empty string: doing so turned a movie file into a bare
    ".mkv" (a hidden file with no stem) whenever the title was stripped away.
    """
    s = _INVISIBLE.sub('', _FS_UNSAFE.sub('', norm(repair_text(name))))
    # Leading dots hide the file on Unix; trailing dots/spaces are illegal on
    # Windows and get silently dropped by the API otherwise.
    s = s.strip().strip('.').strip()
    head, sep, tail = s.partition('.')
    if _WIN_RESERVED.match(head):
        s = f"{head}_{sep}{tail}"
    s = _clamp_bytes(s)
    return s or fallback


def episode_code(p: ParsedName) -> str:
    """"S01E05", "S01E01-E02", or "2024-01-15" for date-based episodes."""
    if p.date:
        return p.date.isoformat()
    season = p.season if p.season is not None else 1
    if not p.episodes:
        return f"S{season:02d}"
    code = f"S{season:02d}E{p.episodes[0]:02d}"
    for before, e in zip(p.episodes, p.episodes[1:]):
        # "E05-E09" would be read back as everything from 5 to 9.
        code += f"-E{e:02d}" if e == before + 1 else f"E{e:02d}"
    return code


def _distinguishers(p: ParsedName, scheme: NamingScheme) -> list[str]:
    """Bits that keep two cuts/discs of the same title from colliding."""
    parts = []
    if scheme.include_edition and p.edition:
        parts.append(f"{{{p.edition}}}")
    if scheme.include_part and p.part:
        parts.append(f"pt{p.part}")
    return parts


def build_movie_folder_name(p: ParsedName, size_gb, scheme: NamingScheme) -> str:
    parts = [p.title]
    if scheme.movie_folder_include_year and p.year:
        parts.append(f"({p.year})")
    parts += _distinguishers(p, scheme)
    if scheme.movie_folder_include_quality and p.quality:
        parts.append(f"[{p.quality}]")
    if scheme.movie_folder_include_size and size_gb:
        parts.append(f"[{size_gb}GB]")
    return sanitize(" ".join(parts))


def build_movie_file_name(p: ParsedName, ext: str, size_gb, scheme: NamingScheme) -> str:
    parts = [p.title]
    if scheme.movie_file_include_year and p.year:
        parts.append(f"({p.year})")
    parts += _distinguishers(p, scheme)
    if scheme.movie_file_include_quality and p.quality:
        parts.append(f"[{p.quality}]")
    if scheme.movie_file_include_size and size_gb:
        parts.append(f"[{size_gb}GB]")
    return sanitize(" ".join(parts)) + ext


def build_tv_show_folder_name(p: ParsedName, scheme: NamingScheme) -> str:
    parts = [p.title]
    if scheme.tv_parent_include_year and p.year:
        parts.append(f"({p.year})")
    if scheme.tv_parent_include_quality and p.quality:
        parts.append(f"[{p.quality}]")
    return sanitize(" ".join(parts))


def build_season_folder_name(season_num: int, season_year, scheme: NamingScheme) -> str:
    name = f"Season {season_num}"
    if scheme.tv_season_include_year and season_year:
        name += f" ({season_year})"
    return sanitize(name, fallback=f"Season {season_num}")


def build_episode_file_name(p: ParsedName, ext: str, size_gb, scheme: NamingScheme) -> str:
    base = f"{p.title} {episode_code(p)}"
    if p.episode_title:
        base += f" - {p.episode_title}"
    parts = [base]
    parts += _distinguishers(p, scheme)
    if scheme.tv_episode_include_year and p.year:
        parts.append(f"({p.year})")
    if scheme.tv_episode_include_quality and p.quality:
        parts.append(f"[{p.quality}]")
    if scheme.tv_episode_include_size and size_gb:
        parts.append(f"[{size_gb}GB]")
    # A fallback of just the episode code keeps a title-less parse from
    # producing a bare extension, and stays unique per episode.
    return sanitize(" ".join(parts), fallback=episode_code(p)) + ext
