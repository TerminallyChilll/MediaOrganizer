"""xlsx journal: write scans, read back with human-edited Fixed overrides,
plan renames from the sheet, log executed changes.

Sheet/column schema is unchanged from v1 so existing spreadsheets keep
working: Movies, TV Shows, Metadata, Changes; "… Fixed" override columns.
"""

import os
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd

from .catalog import loose_key, normalize_title
from .parse import (COMPANION_EXTS, VIDEO_EXTS, ParsedName, companion_tail,
                    is_junk_name, is_media_file, parse_name, repair_text)
from .plan import (_MOVIE_SUPPORT_DIRS, _SUPPORT_VIDEO_NAME, EPISODE_PATTERN,
                   SEASON_FOLDER_PATTERN, SPECIALS_FOLDER_PATTERN,
                   NamingScheme, Op, Plan, build_episode_file_name,
                   build_movie_file_name, build_movie_folder_name,
                   build_season_folder_name, build_tv_show_folder_name,
                   check_collisions, extract_season_episode,
                   has_title, is_episode_name, norm, sanitize)

SOURCE_MISSING = "source missing"

_MULTI_EP_PATTERN = re.compile(
    r'(?:[Ss]\d{1,4}[Ee]\d{1,3}(?:[-_.]?[Ee]\d{1,3})*|\d{1,2}[xX]\d{1,2})'
)


def _differs(new: str, old: str) -> bool:
    """Does `new` actually differ from `old`?

    Unicode-normalising both sides is what makes renames converge: macOS hands
    back NFD from the filesystem while our builders emit NFC, so a raw compare
    flagged every accented title as needing a rename on every single run.
    """
    return norm(new) != norm(old)


def _existing_season_dir(show_path: Path, season_num: int) -> str | None:
    """The season folder on disk for this season, whatever it is called.

    Looking for the literal "Season 1" meant a zero-padded "Season 01" could
    never be normalised — organize skipped it and the renamer never found it.
    """
    target = f"Season {season_num}"
    try:
        names = sorted(e.name for e in os.scandir(show_path)
                       if e.is_dir(follow_symlinks=False))
    except OSError:
        return None
    if target in names:
        return target
    for name in names:
        m = SEASON_FOLDER_PATTERN.match(name.strip())
        if m and int(m.group(1)) == season_num:
            return name
    return None


def _season_folder_year(season_num: int, season_year: str, show_year: int | None,
                        existing: str | None, scheme: NamingScheme,
                        show_title: str = '') -> str:
    """The year to put on a season folder, or '' for none.

    The scan fills in the show's own year when a season's files have none, and
    files often carry it too ("Breaking Bad (2008) S05E01"). That year is only
    right for season 1: "Season 5 (2008)" is simply wrong.
    """
    show = str(show_year or '')
    if season_num == 1:
        if not season_year and scheme.tv_parent_include_year:
            # The show folder is about to gain this year and the next scan
            # will read it back, so use it now rather than on a second run.
            return show
        return season_year
    if season_year and season_year != show:
        return season_year
    # Renamed files no longer carry a season's real year, so once the folder
    # has one, it is the only record of it.
    m = re.search(r'\((\d{4})\)\s*$', existing or '')
    return m.group(1) if m and m.group(1) not in (show, show_title) else ''


def _clean(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
        return ''
    s = str(val).strip()
    return s[:-2] if s.endswith('.0') else s


def get_val(row, fixed_col: str, auto_col: str) -> str:
    fixed = _clean(row.get(fixed_col))
    return fixed if fixed else _clean(row.get(auto_col))


# What a spreadsheet cannot hold but a file name can: control characters, and
# bytes that are not valid UTF-8. Stored as private-use characters, which
# survive the trip, because the name must come back exact to find the file.
_UNSAVEABLE = re.compile('[\x00-\x08\x0b-\x1f\udc80-\udcff]')
_SAVED = re.compile('[\uef00-\uef1f\uef80-\uefff]')


def _map_text(df: pd.DataFrame, pattern, change) -> pd.DataFrame:
    def fix(value):
        return pattern.sub(change, value) if isinstance(value, str) else value
    return df.apply(lambda col: col.astype(object).map(fix)
                    if col.map(lambda v: isinstance(v, str)
                               and bool(pattern.search(v))).any() else col)


def saveable(df: pd.DataFrame) -> pd.DataFrame:
    return _map_text(df, _UNSAVEABLE,
                     lambda m: chr(0xEF00 + (ord(m.group()) & 0xFF)))


def _restored(df: pd.DataFrame) -> pd.DataFrame:
    def back(m):
        byte = ord(m.group()) & 0xFF
        return chr(byte if byte < 0x80 else 0xDC00 + byte)
    return _map_text(df, _SAVED, back)


def read_library(path: Path):
    """Returns (df_movies | None, df_tv | None, metadata dict)."""
    excel = pd.ExcelFile(path)
    df_movies = pd.read_excel(path, sheet_name='Movies') if 'Movies' in excel.sheet_names else None
    df_tv = pd.read_excel(path, sheet_name='TV Shows') if 'TV Shows' in excel.sheet_names else None
    meta = {}
    if 'Metadata' in excel.sheet_names:
        df_meta = pd.read_excel(path, sheet_name='Metadata')
        meta = dict(zip(df_meta['Key'].astype(str), df_meta['Value'].astype(str)))
    return (None if df_movies is None else _restored(df_movies),
            None if df_tv is None else _restored(df_tv), meta)


def _preserve_fixed_columns(new_df: pd.DataFrame, old_df: pd.DataFrame,
                            key_cols: list[str]) -> pd.DataFrame:
    """Carry hand-edited '... Fixed' cells from `old_df` into matching `new_df` rows."""
    fixed_cols = [c for c in old_df.columns if str(c).endswith(' Fixed')]
    if not fixed_cols or new_df.empty or old_df.empty:
        return new_df
    old_map: dict[tuple[str, ...], dict[str, str]] = {}
    for _, row in old_df.iterrows():
        k = tuple(_clean(row.get(c)) for c in key_cols)
        vals = {fc: _clean(row.get(fc)) for fc in fixed_cols if _clean(row.get(fc))}
        if vals:
            old_map[k] = vals
    if not old_map:
        return new_df
    out = new_df.copy()
    for fc in fixed_cols:
        if fc not in out.columns:
            out[fc] = ''
        else:
            out[fc] = out[fc].astype(object)
    for idx, row in out.iterrows():
        k = tuple(_clean(row.get(c)) for c in key_cols)
        saved = old_map.get(k)
        if not saved:
            continue
        for fc, val in saved.items():
            if not _clean(out.at[idx, fc]):
                out.at[idx, fc] = val
    return out


def write_library(path: Path, movies_rows: list[dict], tv_rows: list[dict],
                  movies_path=None, tv_path=None, append: bool = False) -> None:
    path = Path(path)
    movies_df = pd.DataFrame(movies_rows)
    tv_df = pd.DataFrame(tv_rows)
    meta = {}

    if append and path.exists():
        old_movies, old_tv, meta = read_library(path)
        if old_movies is not None and not movies_df.empty:
            movies_df = _preserve_fixed_columns(
                movies_df, old_movies, ['Folder Name']
            )
            movies_df = pd.concat([old_movies, movies_df]).drop_duplicates(
                subset=['Folder Name'], keep='last')
        elif old_movies is not None:
            movies_df = old_movies
        if old_tv is not None and not tv_df.empty:
            old_tv = old_tv.copy()
            tv_df = tv_df.copy()
            old_tv['_s_key'] = old_tv['Season'].map(_clean)
            old_tv['_e_key'] = old_tv['Episode'].map(_clean)
            tv_df['_s_key'] = tv_df['Season'].map(_clean)
            tv_df['_e_key'] = tv_df['Episode'].map(_clean)
            tv_df = _preserve_fixed_columns(
                tv_df, old_tv, ['Show Folder', '_s_key', '_e_key']
            )
            tv_df = pd.concat([old_tv, tv_df], ignore_index=True).drop_duplicates(
                subset=['Show Folder', '_s_key', '_e_key'], keep='last'
            ).drop(columns=['_s_key', '_e_key'])
        elif old_tv is not None:
            tv_df = old_tv

    if movies_path:
        meta['Movies Path'] = str(movies_path)
    if tv_path:
        meta['TV Shows Path'] = str(tv_path)
    meta['Last Scan'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    meta_df = pd.DataFrame(list(meta.items()), columns=['Key', 'Value'])

    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        if not movies_df.empty:
            saveable(movies_df).to_excel(writer, sheet_name='Movies', index=False)
        if not tv_df.empty:
            saveable(tv_df).to_excel(writer, sheet_name='TV Shows', index=False)
        saveable(meta_df).to_excel(writer, sheet_name='Metadata', index=False)
        _autosize_columns(writer)


def _autosize_columns(writer) -> None:
    for sheetname in writer.sheets:
        worksheet = writer.sheets[sheetname]
        for col in worksheet.columns:
            width = max((len(str(c.value)) for c in col if c.value is not None),
                        default=0)
            worksheet.column_dimensions[col[0].column_letter].width = min(width + 2, 60)


def append_changes(path: Path, entries: list[dict]) -> None:
    """Log executed journal entries to the Changes sheet (actual paths)."""
    if not entries:
        return
    df_new = pd.DataFrame([{
        'Timestamp': datetime.fromtimestamp(e['ts']).strftime("%Y-%m-%d %H:%M:%S"),
        'Operation': e['op'],
        'From': e.get('src') or '',
        'To': e['dst'],
    } for e in entries])
    try:
        old = pd.read_excel(path, sheet_name='Changes')
        df_new = pd.concat([old, df_new])
    except (FileNotFoundError, ValueError):
        pass
    with pd.ExcelWriter(path, engine='openpyxl', mode='a',
                        if_sheet_exists='replace') as writer:
        saveable(df_new).to_excel(writer, sheet_name='Changes', index=False)


_ARTWORK = frozenset("thumb poster fanart banner landscape logo clearlogo "
                     "clearart discart backdrop keyart screen".split())
_LANGUAGES = frozenset(
    "en eng es spa fr fre fra de ger deu it ita pt por nl dut nld sv swe no nor "
    "da dan fi fin is ice pl pol cs cze ces sk hu hun ro rum ron el gre ell tr "
    "tur ru rus uk ukr bg bul hr hrv sr srp sl slv he heb ar ara fa per hi hin "
    "th tha vi vie id ind ms may ja jpn ko kor zh chi zho".split())


def _companion_tail_after_code(rest: str, *stems: str) -> str:
    """What a sidecar's name adds to its video's, given what follows the code.

    In "- The Rule WEBDL-1080p-thumb" only "-thumb" is about the sidecar. The
    rest describes the episode, and keeping it repeated the title and quality
    in the new name, once more with every run.
    """
    known = {w.lower() for stem in stems for w in re.findall(r'\w+', stem)}
    words = re.findall(r'(\W*)(\w+)', rest)
    tail = ''
    for i, (gap, word) in enumerate(words):
        low = word.lower()
        is_language = (i == len(words) - 1 and gap == '.' and low in _LANGUAGES)
        if not is_language and (low in known or _RELEASE_WORD.fullmatch(low)):
            continue
        tail += ('-' if low in _ARTWORK else '.') + word
    return tail


_RELEASE_WORD = re.compile(
    r'\d{3,4}[pi]|[48]k|uhd|hdr\w*|web|dl|rip|webdl|webrip|blu|ray|bluray|b[dr]rip'
    r'|hdtv|dvd\w*|remux|[xh]|26[45]|[xh]26[45]|hevc|avc|xvid|10bit|proper|repack'
    r'|amzn|nf|dsnp|hmax|aac\w*|ac3|e?ac3|ddp?\w*|dts')


def _companion_ops(video_path: Path, old_base: str, new_base: str, *,
                   claimed: set[Path] | None = None) -> list[Op]:
    """Rename subs/nfo alongside their video so players keep matching them.

    A companion belongs to the video when its stem starts with the video's
    old stem, or (for episodes) it carries the same SxxEyy code. Extra stem
    tail like a ".en" language tag is preserved.

    The prefix test is `parse.companion_tail`, shared with the review screen
    that has to recognise these destinations later. Its boundary check matters
    here too: a bare `startswith` matches "Episode10.en" against "Episode1", so
    renaming Episode1 would rename Episode 10's subtitle on top of it.

    Which video owns a sidecar is decided here rather than in the helper, since
    only the folder knows what else is in it. See `video_stems` below.
    """
    old_stem, new_stem = Path(old_base).stem, Path(new_base).stem
    code = extract_season_episode(old_base)
    ops: list[Op] = []
    try:
        entries = list(os.scandir(video_path.parent))
    except OSError:
        return ops
    # A sidecar can prefix-match more than one video: "Inception.2010.1080p.en"
    # matches "Inception" and "Inception.2010.1080p" alike, and a repack's
    # ".REPACK.en" matches the plain episode. companion_tail compares two bare
    # strings and cannot know the other video is there, so the most specific
    # video in the folder wins and shorter titles leave the sidecar alone.
    #
    # Not cosmetic: when both films are being renamed, each emits an op for the
    # same src, and check_collisions groups by *destination*, so both survive
    # planning. The first executes and the second fails at execute time with the
    # subtitle already sitting under the wrong film's name.
    video_stems = [norm(Path(e.name).stem) for e in entries
                   if is_media_file(e.name)]
    for e in sorted(entries, key=lambda x: x.name):
        try:
            is_regular = e.is_file(follow_symlinks=False)
        except OSError:
            continue
        if not is_regular or is_junk_name(e.name):
            continue
        p = Path(e.path)
        if claimed is not None and p in claimed:
            continue
        if p.suffix.lower() not in COMPANION_EXTS:
            continue
        # Normalise before the prefix test, or a subtitle stored NFD next to an
        # NFC video is orphaned instead of being renamed alongside it.
        normed_stem, normed_old = norm(p.stem), norm(old_stem)
        prefix_tail = companion_tail(normed_stem, normed_old)
        if prefix_tail is not None:
            if any(len(v) > len(normed_old)
                   and companion_tail(normed_stem, v) is not None
                   for v in video_stems):
                continue    # a more specific video in this folder owns it
            tail = prefix_tail
        elif code != (None, None) and extract_season_episode(p.name) == code:
            # Keep whatever follows the episode code (e.g. ".en" language tag).
            m = _MULTI_EP_PATTERN.search(p.stem) or EPISODE_PATTERN.search(p.stem)
            tail = _companion_tail_after_code(p.stem[m.end():], old_stem,
                                              new_stem) if m else ''
        else:
            continue
        new_name = new_stem + repair_text(tail) + p.suffix
        if _differs(new_name, p.name):
            if claimed is not None:
                claimed.add(p)
            ops.append(Op("move", p, p.with_name(new_name)))
    return ops


# --- Rename planning from the sheet -----------------------------------------

def _safe_int_year(val) -> int | None:
    """Convert a year value to int, returning None on failure."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    try:
        return int(float(str(val).strip()))
    except (ValueError, TypeError):
        return None


def _fix_for(results: dict, *key: str) -> dict | None:
    """The title correction for one row, or None.

    The catalog knows which library, and for a file which folder, a name came
    from, and keys its answers that way: "movie.mkv" in two folders is two
    different films. The LLM only ever sees bare names, so fall back to that.
    """
    return results.get(key) or results.get(key[-1])


def _parsed_from_llm(llm_r: dict, fallback: ParsedName) -> ParsedName:
    p = ParsedName(**{**fallback.__dict__})
    p.title = llm_r.get('title') or p.title
    if llm_r.get('year'):
        p.year = _safe_int_year(llm_r['year'])
    if 'part' in llm_r:
        # The catalog title already says "Part 2"; do not add "pt2" after it.
        p.part = llm_r['part']
    # Keeps two cuts of one film from being given the same name.
    p.edition = p.edition or llm_r.get('edition')
    # The prompt asks for quality and _parse_llm_response returns it, but it
    # used to be dropped here — so on a name guessit could not read at all,
    # the LLM's resolution was thrown away and the new name had no [1080p].
    if llm_r.get('quality'):
        p.quality = str(llm_r['quality'])
    p.source = "llm"
    return p


def _video_files(row) -> list[str]:
    """The names listed in one row's "Video Files" cell.

    The scanner joins with " | ". The legacy scanner used a comma, which is
    still accepted — but only when every part looks like a media filename.
    Splitting unconditionally on a comma tore a lone
    "Crouching Tiger, Hidden Dragon.mkv" into two phantom sources; both were
    then skipped as missing and the file was never renamed at all.
    """
    raw = str(row.get('Video Files') or '').strip()
    if not raw:
        return []
    if '|' in raw:
        return [v.strip() for v in raw.split('|') if v.strip()]
    parts = [v.strip() for v in raw.split(',') if v.strip()]
    if len(parts) > 1 and all(Path(p).suffix.lower() in VIDEO_EXTS
                              for p in parts):
        return parts
    return [raw]


def _clean_size(val) -> str:
    """Cleaned size string for naming, omitting zero/empty values."""
    s = _clean(val)
    if not s:
        return ''
    try:
        return s if float(s) > 0 else ''
    except ValueError:
        return ''


def _first_non_empty(df_slice, col: str) -> str:
    """First non-empty cleaned value for `col` across all rows in `df_slice`."""
    if col not in df_slice.columns:
        return ''
    for val in df_slice[col]:
        cleaned = _clean(val)
        if cleaned:
            return cleaned
    return ''


def _season_group_key(val) -> int | None:
    """Normalize Season cell values (1, 1.0, '1', '') for grouping."""
    s = _clean(val)
    if not s:
        return None
    try:
        return int(float(s))
    except (TypeError, ValueError):
        return None


def _fixed_video_files(row, count: int) -> tuple[list[str], str | None]:
    """1-to-1 'Files Fixed' overrides matching `Video Files`, or ([], reason)."""
    raw = _clean(row.get('Files Fixed'))
    if not raw or count <= 0:
        return [], None
    if '|' in raw:
        parts = [v.strip() for v in raw.split('|')]
    elif count > 1 and ',' in raw:
        parts = [v.strip() for v in raw.split(',') if v.strip()]
    else:
        parts = [raw]
    if len(parts) != count:
        return [], (f"'Files Fixed' has {len(parts)} entry(ies) for "
                    f"{count} video file(s) - override skipped")
    return parts, None


@dataclass(frozen=True)
class _SidecarOp(Op):
    """A rename that only makes sense if the one of its video goes through."""
    video: Path | None = None


def _show_key(title: str) -> str:
    """A show's name without what people write differently: "The Office (US)",
    "the office", "Mork and Mindy"."""
    title = re.sub(r'(?:\s*\((?:[A-Za-z]{2,3}|\d{4})\))+\s*$', '', title)
    return loose_key(normalize_title(title))


def _add_video_rename(ops: list[Op], video: Path, new_name: str,
                      claimed: set[Path] | None) -> None:
    for op in _companion_ops(video, video.name, new_name, claimed=claimed):
        ops.append(_SidecarOp(op.kind, op.src, op.dst, video=video))
    ops.append(Op("move", video, video.with_name(new_name)))


def is_tv_in_movies(folder: str, video_files: list[str],
                    custom_patterns=()) -> bool:
    """Is this Movies row really a TV episode, or a folder of them?

    A movie name has nowhere to put an episode number, so renaming one threw
    it away: "Lost.S01E02" and "Lost.S01E03" both became "Lost".
    """
    if is_episode_name(Path(folder).name, custom_patterns):
        return True
    return bool(video_files) and all(
        is_episode_name(vf, custom_patterns) for vf in video_files)


def is_extras_folder(folder: str) -> bool:
    """"Movie/Featurettes" or "Movie/BDMV/STREAM": part of a movie, not one."""
    inside = Path(folder).parts[1:]
    return bool(inside) and (
        bool(_MOVIE_SUPPORT_DIRS.match(inside[-1].strip()))
        or any(SPECIALS_FOLDER_PATTERN.match(part.strip())
               or part.strip().upper() in ("BDMV", "VIDEO_TS")
               for part in inside))


def _is_extra(folder: str, video: str, custom_patterns=()) -> bool:
    """A sample or trailer, unless the movie itself is called something like it:
    "The Interview (2014)/The.Interview.mkv" is the movie."""
    if not _SUPPORT_VIDEO_NAME.search(Path(video).stem):
        return False
    movie = parse_name(Path(folder).name, kind_hint="movie",
                       custom_patterns=custom_patterns).title
    return not _SUPPORT_VIDEO_NAME.search(movie)


def keeps_folder_name(folder: str, video_files: list[str],
                      custom_patterns=()) -> bool:
    """Is this Movies row something a movie name would only make worse?"""
    return (not has_title(Path(folder).name) or is_extras_folder(folder)
            or is_tv_in_movies(folder, video_files, custom_patterns))


def keeps_file_name(folder: str, video: str, custom_patterns=()) -> bool:
    return (not has_title(video) or is_extras_folder(folder)
            or is_episode_name(video, custom_patterns)
            or _is_extra(folder, video, custom_patterns))


def _plan_movie_files(row, folder_path: Path, scheme: NamingScheme,
                      llm_results: dict, custom_patterns, ops: list[Op],
                      folder_parse: ParsedName | None = None,
                      claimed_companions: set[Path] | None = None,
                      pre_skipped: list[tuple[Op, str]] | None = None) -> None:
    """Plan the renames for the video files listed on one Movies row."""
    video_files = _video_files(row)
    fixed_files, fix_err = _fixed_video_files(row, len(video_files))
    if fix_err and pre_skipped is not None and video_files:
        p0 = folder_path / video_files[0]
        pre_skipped.append((Op("move", p0, p0), fix_err))
    size_str = _clean_size(row.get('Size (GB)')) if scheme.movie_file_include_size else None

    for idx, vf in enumerate(video_files):
        ext = Path(vf).suffix
        override = fixed_files[idx] if fixed_files else ''
        if override:
            suffix = Path(override).suffix.lower()
            known_ext = suffix in VIDEO_EXTS or suffix in COMPANION_EXTS
            stem = Path(override).stem if known_ext else override
            new_file = sanitize(stem)
            if not new_file.lower().endswith(ext.lower()):
                new_file += ext
        elif keeps_file_name(_clean(row.get('Folder Name')), vf, custom_patterns) \
                and (has_title(vf) or not get_val(row, 'Title Fixed', '')):
            continue
        else:
            pf = parse_name(vf, kind_hint="movie", custom_patterns=custom_patterns)
            fix = _fix_for(llm_results, "movie",
                           _clean(row.get('Folder Name')), vf)
            if fix:
                pf = _parsed_from_llm(fix, pf)
            if get_val(row, 'Title Fixed', ''):
                pf.title = get_val(row, 'Title Fixed', '')
            # Honor Fixed-column overrides on file-level parses too, so Year
            # Fixed / Quality Fixed apply uniformly to folder and file renames.
            if get_val(row, 'Year Fixed', ''):
                pf.year = _safe_int_year(get_val(row, 'Year Fixed', ''))
            quality_fixed = get_val(row, 'Quality Fixed', '')
            if quality_fixed:
                pf.quality = quality_fixed
            elif not pf.quality:
                pf.quality = _clean(row.get('Quality')) or (
                    folder_parse.quality if folder_parse else None)
            if folder_parse is not None:
                pf.year = pf.year or folder_parse.year
            new_file = build_movie_file_name(pf, ext, size_str, scheme)
        # Guard against a stem-less name (".mkv"): sanitize now always
        # returns a fallback, but the check keeps the invariant local.
        if Path(new_file).stem and _differs(new_file, vf):
            _add_video_rename(ops, folder_path / vf, new_file, claimed_companions)


def plan_renames(df_movies, movies_path, df_tv, tv_path, scheme: NamingScheme,
                 llm_results: dict | None = None,
                 custom_patterns: list[str] = ()) -> Plan:
    """Build rename ops from the spreadsheet (with Fixed-column overrides).

    Emits pure renames only (dst.parent == src.parent), children before
    parents and deepest folders before shallowest, so no op ever depends on
    an earlier rename. Cross-directory moves are the organizer's job.
    """
    llm_results = llm_results or {}
    ops: list[Op] = []
    pre_skipped: list[tuple[Op, str]] = []
    claimed_companions: set[Path] = set()

    if df_movies is not None and movies_path:
        movies_path = Path(movies_path)
        movie_rows = [
            (_clean(row.get('Folder Name')), row)
            for _, row in df_movies.iterrows()
        ]
        movie_rows = [(f, r) for f, r in movie_rows if f]
        # Deepest folders first so nested renames never move a parent out from
        # under a descendant row.
        movie_rows.sort(key=lambda item: (-len(Path(item[0]).parts), item[0]))

        for old_folder, row in movie_rows:
            if old_folder == '.':
                # A recursive scan records files sitting directly in the
                # movies root under '.'. Their own renames are handled from
                # the Video Files column below, but treating '.' as a folder
                # to rename means planning a move of the library root into a
                # subdirectory of itself — it fails with EINVAL, and until it
                # does it sits in the confirmation preview looking terrifying.
                _plan_movie_files(row, movies_path, scheme, llm_results,
                                  custom_patterns, ops,
                                  claimed_companions=claimed_companions,
                                  pre_skipped=pre_skipped)
                continue
            folder_path = movies_path / old_folder

            # These rows are known to be movies, so say so. Left to guess,
            # guessit reads the trailing number of a title like "Blade Runner
            # 2049 (2017)" — which is our own output — as an episode number,
            # and the second run renames the file to "Blade Runner (2017)".
            # "300 (2006) [1080p].mkv" grew a new "() [1080p]" every run.
            p = parse_name(Path(old_folder).name, kind_hint="movie",
                           custom_patterns=custom_patterns)
            fix = _fix_for(llm_results, "movie", old_folder)
            if fix:
                p = _parsed_from_llm(fix, p)
            if get_val(row, 'Title Fixed', ''):
                p.title = get_val(row, 'Title Fixed', '')
            if get_val(row, 'Year Fixed', ''):
                p.year = _safe_int_year(get_val(row, 'Year Fixed', ''))
            elif not p.year and _clean(row.get('Year')):
                p.year = _safe_int_year(_clean(row.get('Year')))
            quality = get_val(row, 'Quality Fixed', 'Quality')
            if quality:
                p.quality = quality

            # Files first (children before parent).
            _plan_movie_files(row, folder_path, scheme, llm_results,
                              custom_patterns, ops, folder_parse=p,
                              claimed_companions=claimed_companions,
                              pre_skipped=pre_skipped)

            folder_fixed = _clean(row.get('Folder Fixed'))
            # Spreadsheet overrides were previously taken verbatim, so a user
            # typing "Movie: Part 2" produced a destination with a raw colon.
            if (not folder_fixed
                    and keeps_folder_name(old_folder, _video_files(row),
                                          custom_patterns)
                    and (has_title(Path(old_folder).name)
                         or not get_val(row, 'Title Fixed', ''))):
                continue
            folder_size = (_clean_size(row.get('Size (GB)'))
                           if scheme.movie_folder_include_size else None)
            new_folder = sanitize(folder_fixed) if folder_fixed else \
                build_movie_folder_name(p, folder_size, scheme)
            if new_folder and _differs(new_folder, Path(old_folder).name):
                # Preserve the parent directory when Folder Name contains a
                # nested path (e.g. "Collection/Movie.2020" from a recursive
                # scan) so the rename stays in-place.
                parent_dir = Path(old_folder).parent
                if parent_dir != Path('.') and parent_dir != Path(''):
                    dest = movies_path / parent_dir / new_folder
                else:
                    dest = movies_path / new_folder
                ops.append(Op("move", folder_path, dest))

    if df_tv is not None and tv_path:
        tv_path = Path(tv_path)
        tv_groups = [
            (str(sf), grp) for sf, grp in df_tv.groupby('Show Folder')
            if _clean(sf)
        ]
        # Deepest show folders first so renaming a parent show never strands a
        # nested sub-show beneath it.
        tv_groups.sort(key=lambda item: (-len(Path(item[0]).parts), item[0]))

        for show_folder, show_eps in tv_groups:
            # A nested show is recorded as a relative path ("Genre/Show"), so
            # every name-level decision below has to look at the last
            # component. Matching against the whole path meant a nested show
            # was never recognised as a season-only scan, and its title was
            # parsed out of the wrapper directories leading to it.
            show_name = Path(show_folder).name
            # Scanner run on a single show root: "show folders" are seasons.
            show_is_season = bool(SEASON_FOLDER_PATTERN.match(show_name.strip()))
            # Recursive scans record root-level episodes as '.': the show is
            # the selected tv_path itself.
            show_is_root = show_folder == '.'
            show_path = tv_path if show_is_root else tv_path / show_folder

            p_show = parse_name(Path(tv_path).name if show_is_root else show_name,
                                kind_hint="show", custom_patterns=custom_patterns)
            folder_title = p_show.title     # before the catalog respells it
            fix = _fix_for(llm_results, "tv", show_folder)
            if fix:
                p_show = _parsed_from_llm(fix, p_show)
            title_fixed = _first_non_empty(show_eps, 'Title Fixed')
            if title_fixed:
                p_show.title = title_fixed
            if not p_show.title:
                continue
            # Show year: season 1's year, like v1.
            s1_mask = show_eps['Season'].map(_season_group_key) == 1
            s1 = show_eps[s1_mask]
            s1_year = _first_non_empty(s1, 'Season Year') if len(s1) else ''
            if s1_year:
                p_show.year = _safe_int_year(s1_year)

            show_keys = {_show_key(p_show.title), _show_key(folder_title),
                         _show_key(Path(tv_path).name)}
            season_ops: list[Op] = []
            show_eps = show_eps.copy()
            show_eps['_season_key'] = show_eps['Season'].map(_season_group_key)
            for season_num, season_eps in show_eps.groupby('_season_key', dropna=False):
                if season_num is None or (isinstance(season_num, float) and pd.isna(season_num)):
                    # No detectable season: an extra, a trailer, or a movie
                    # filed under TV. Leave it alone rather than inventing a
                    # name for it.
                    continue
                season_num = int(season_num)
                season_year = _first_non_empty(season_eps, 'Season Year')
                for _, episode in season_eps.iterrows():
                    rel = _clean(episode.get('Episode File'))
                    if not rel:
                        continue
                    old_path = show_path / rel
                    base = Path(rel).name
                    ext = Path(base).suffix

                    pe = parse_name(base, kind_hint="episode",
                                    custom_patterns=custom_patterns)
                    if (EPISODE_PATTERN.match(base) and pe.source == "guessit"
                            and not pe.episode_title):
                        # "S01E03 Truffle.mkv" leaves the show to its folder,
                        # so what guessit calls the title is the episode's.
                        # Unless it is the show after all: "S01E02 - Snowfall".
                        if _show_key(pe.title) not in show_keys:
                            pe.episode_title, pe.title = pe.title, ''
                    fix = _fix_for(llm_results, "tv", show_folder, base)
                    if fix:
                        pe = _parsed_from_llm(fix, pe)
                    pe.title = p_show.title if not show_is_season else (pe.title or Path(tv_path).name)
                    s, e = extract_season_episode(base)
                    if s is None and season_num == 0 and pe.date is None:
                        # In an extras folder. "Season 5 Episode 11 Special"
                        # there is not episode 11 of season 0.
                        continue
                    pe.season = s if s is not None else season_num
                    if not pe.episodes and e is not None:
                        pe.episodes = [e]
                    if not pe.episodes and pe.date is None:
                        # No episode number and no air date (a special, an
                        # extra). Naming it "Show S00" would be invented, and
                        # two such files would collide and both be skipped —
                        # leave it as the user has it.
                        continue
                    if get_val(episode, 'Quality Fixed', ''):
                        pe.quality = get_val(episode, 'Quality Fixed', '')
                    pe.year = _safe_int_year(season_year) if season_year else pe.year

                    file_fixed = _clean(episode.get('File Fixed'))
                    if file_fixed:
                        # Route the override through sanitize too. Only strip a
                        # RECOGNISED media extension: Path.suffix on
                        # "Show S01E01 - Mr. Robot" is ". Robot", so a blanket
                        # strip truncated dotted titles to "Show S01E01 - Mr".
                        suffix = Path(file_fixed).suffix.lower()
                        known_ext = suffix in VIDEO_EXTS or suffix in COMPANION_EXTS
                        stem = Path(file_fixed).stem if known_ext else file_fixed
                        new_base = sanitize(stem)
                    else:
                        ep_size = (_clean_size(episode.get('Size (GB)'))
                                   if scheme.tv_episode_include_size else None)
                        new_base = build_episode_file_name(pe, ext, ep_size, scheme)
                    if not new_base.lower().endswith(ext.lower()):
                        new_base += ext
                    if Path(new_base).stem and _differs(new_base, base):
                        _add_video_rename(ops, old_path, new_base,
                                          claimed_companions)

                if not show_is_season:
                    old_season = _existing_season_dir(show_path, season_num)
                    new_season = build_season_folder_name(
                        season_num,
                        _season_folder_year(season_num, season_year, p_show.year,
                                            old_season, scheme, p_show.title),
                        scheme)
                    if old_season and _differs(new_season, old_season):
                        season_ops.append(Op("move", show_path / old_season,
                                             show_path / new_season))

            ops.extend(season_ops)

            if not show_is_season and not show_is_root:
                show_fixed = _first_non_empty(show_eps, 'Folder Fixed')
                new_show = sanitize(show_fixed) if show_fixed else \
                    build_tv_show_folder_name(p_show, scheme)
                if new_show and _differs(new_show, Path(show_folder).name):
                    # Preserve parent dir for nested show folders from
                    # recursive TV scans (e.g. "Parent/ShowName").
                    show_parent = Path(show_folder).parent
                    if show_parent != Path('.') and show_parent != Path(''):
                        dest = tv_path / show_parent / new_show
                    else:
                        dest = tv_path / new_show
                    ops.append(Op("move", show_path, dest))

    # An appended spreadsheet still lists the names from before the last
    # rename. Left in, such a row could claim the name a real file needs and
    # get both skipped. Every op here starts from a path that exists now, so
    # nothing planned is lost.
    present = []
    for op in ops:
        if os.path.lexists(op.src):
            present.append(op)
        else:
            pre_skipped.append((op, f"{SOURCE_MISSING}: {op.src}"))
    plan = check_collisions(present)
    # A video that has to keep its name keeps its subtitles and artwork too.
    # Renaming those alone took them further from it with every run.
    stuck = {op.src for op, _reason in plan.skipped}
    if any(getattr(op, 'video', None) in stuck for op in plan.ops):
        plan = check_collisions(
            [op for op in present if getattr(op, 'video', None) not in stuck])
    # Children before parents, whatever order the rows came in: a folder
    # renamed first takes the files still waiting inside it to a new path.
    renamed: set[Path] = set()
    for op in plan.ops:
        if not renamed.isdisjoint(op.src.parents):
            plan.ops.sort(key=lambda o: -len(o.src.parts))
            break
        renamed.add(op.src)
    if pre_skipped:
        plan.skipped = pre_skipped + plan.skipped
    return plan
