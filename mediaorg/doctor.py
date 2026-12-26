"""Doctor: diagnose and self-heal common Media Organizer failures.

Run with ``python run.py --doctor`` or ``python -m mediaorg.doctor``.
Every check returns a (status, message) tuple; ``fix()`` attempts repair.
"""

import json
import os
import subprocess
import sys
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:                       # no runtime import: the doctor has to
    from .update import UpdateStatus    # work even when the install is broken

# ── helpers ──────────────────────────────────────────────────────────────

def _ok(msg: str) -> tuple[str, str]:   return "OK", msg
def _warn(msg: str) -> tuple[str, str]: return "WARN", msg
def _err(msg: str) -> tuple[str, str]:  return "FAIL", msg


def _pkg_dir() -> Path:
    """Absolute path to the mediaorg package root (where run.py lives)."""
    return Path(__file__).resolve().parent.parent


# ── checks ───────────────────────────────────────────────────────────────

def check_python() -> tuple[str, str]:
    """Python >= 3.11?"""
    vi = sys.version_info
    if vi < (3, 11):
        return _err(
            f"Python {vi.major}.{vi.minor}.{vi.micro} — need 3.11+.\n"
            f"  Download from https://www.python.org/downloads/"
        )
    return _ok(f"Python {vi.major}.{vi.minor}.{vi.micro}")


def check_pip() -> tuple[str, str]:
    """Is pip importable?"""
    try:
        import pip  # noqa: F401
        return _ok("pip is available")
    except ImportError:
        return _err("pip module not found — Python was installed without pip")


def check_deps() -> tuple[str, str]:
    """Are the four runtime deps importable?"""
    missing = []
    for pkg in ("pandas", "openpyxl", "tqdm", "guessit"):
        try:
            __import__(pkg)
        except ImportError:
            missing.append(pkg)
    if missing:
        return _err(f"Missing packages: {', '.join(missing)}")
    return _ok("All 4 runtime dependencies present")


def check_package_structure() -> tuple[str, str]:
    """Does the mediaorg/ package look intact?"""
    root = _pkg_dir()
    required = [
        root / "run.py",
        root / "requirements.txt",
        root / "mediaorg" / "__init__.py",
        root / "mediaorg" / "wizard.py",
        root / "mediaorg" / "plan.py",
        root / "mediaorg" / "execute.py",
        root / "mediaorg" / "scan.py",
        root / "mediaorg" / "excel.py",
        root / "mediaorg" / "parse.py",
        root / "mediaorg" / "catalog.py",
        root / "mediaorg" / "llm.py",
        root / "mediaorg" / "extfix.py",
        root / "mediaorg" / "update.py",
    ]
    missing = [str(p.relative_to(root)) for p in required if not p.exists()]
    if missing:
        return _err(f"Missing files: {', '.join(missing)}")
    return _ok("Package structure intact")


def _validate_json(path: Path) -> tuple[str, Path, str]:
    """Return (status, path, detail).

    The full path, not just the name: these files are resolved relative to
    the app rather than the current directory, so the repair step has to be
    pointed at the file that was actually checked.
    """
    name = path.name
    if not path.exists():
        return ("WARN", path, f"{name} not present (will be created on first use)")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(data, (dict, list)):
            return ("FAIL", path, f"{name} is not a JSON object/array")
        return ("OK", path, f"{path} — valid JSON")
    except json.JSONDecodeError as e:
        return ("FAIL", path, f"{path} is corrupted: {e}")


def _config_path() -> Path:
    """Resolve .media_renamer_config.json using stdlib only (no wizard import)."""
    env = os.environ.get("MEDIAORG_CONFIG")
    if env:
        return Path(env).expanduser()
    app = _pkg_dir() / ".media_renamer_config.json"
    if not app.exists():
        legacy = Path.cwd() / ".media_renamer_config.json"
        if legacy.exists() and legacy != app:
            return legacy
    return app


def check_configs() -> list[tuple[str, str, str]]:
    """Validate every JSON state file in the working directory.

    Returns a list of (status, filename, detail) triples.

    .. note::

       ``mediaorg_journal.jsonl`` is intentionally NOT validated here — it
       is a JSONL journal (one JSON object per line), not a single JSON
       document, so :func:`json.loads` would fail on a healthy journal.
       Use :func:`check_journal` for journal integrity instead.
    """
    from .llm import llm_config_path
    from .parse import custom_patterns_path
    # All config files are resolved the same way the journal is (app directory,
    # or an adopted legacy file), so check where they will actually be read.
    results = []
    for path in (_config_path(),
                 Path(llm_config_path()),
                 custom_patterns_path()):
        results.append(_validate_json(path))
    return results


def _journal() -> Path:
    """The journal, via the shared resolver (never cwd-relative)."""
    from .execute import journal_path
    return journal_path()


def check_journal() -> tuple[str, str]:
    """Does the journal have torn (unfinished) runs?"""
    jp = _journal()
    if not jp.exists():
        return _ok(f"No journal file at {jp} — nothing to check")
    entries = []
    with open(jp, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                entries.append(json.loads(line))
            except json.JSONDecodeError:
                return _warn("Journal has unparseable lines (torn writes)")
    depth = 0
    for e in entries:
        if e.get("op") == "begin_run":
            depth += 1
        elif e.get("op") == "end_run":
            depth -= 1
        elif e.get("op") == "undone_run":
            pass  # legitimate
    if depth > 0:
        return _warn(f"Journal has {depth} unfinished run(s) — may hide older undo-able runs")
    elif depth < 0:
        return _warn("Journal has unmatched end_run(s) — may be harmless")
    return _ok(f"Journal runs are balanced (no torn runs) — {jp}")


def check_interrupted() -> tuple[str, str]:
    """Are there mutations that started but never completed?

    These are the crash scars intent-journaling exists to expose: a partial
    cross-device copy, or a stranded ``.mediaorg_tmp`` from a case-only rename.
    """
    from .execute import recover
    jp = _journal()
    if not jp.exists():
        return _ok("No journal file")
    try:
        notes = recover(jp, dry_run=True)
    except OSError as e:
        return _warn(f"Could not inspect the journal: {e}")
    if not notes:
        return _ok("No interrupted changes")
    return _warn(f"{len(notes)} interrupted change(s):\n  "
                 + "\n  ".join(notes))


def fix_interrupted() -> tuple[str, str]:
    """Clean up partial copies and stranded temp files."""
    from .execute import recover
    jp = _journal()
    if not jp.exists():
        return _ok("No journal file")
    try:
        notes = recover(jp)
    except OSError as e:
        return _err(f"Recovery failed: {e}")
    if not notes:
        return _ok("Nothing to recover")
    return _ok(f"Recovered {len(notes)} interrupted change(s)")


def check_catalog() -> tuple[str, str]:
    """Validate the optional offline SQLite catalog if present on disk."""
    import sqlite3
    try:
        from .catalog import SCHEMA_VERSION, catalog_path
    except ImportError as exc:
        return _err(f"catalog module unavailable: {exc}")
    cp = catalog_path()
    if not cp.exists():
        return _ok("Not downloaded (optional — build with: python run.py --update-catalog)")
    try:
        uri = f"{cp.resolve().as_uri()}?mode=ro"
        conn = sqlite3.connect(uri, uri=True)
        try:
            res = conn.execute("PRAGMA quick_check").fetchone()
            if not res or res[0] != "ok":
                return _err(f"{cp} failed integrity check: {res}")
            if conn.execute("PRAGMA user_version").fetchone()[0] != SCHEMA_VERSION:
                return _warn(f"{cp} was made by another version and is not "
                             f"being used (rebuild with: python run.py "
                             f"--update-catalog)")
            count = conn.execute("SELECT COUNT(*) FROM titles").fetchone()[0]
        finally:
            conn.close()
        return _ok(f"{cp} — {count:,} title entries")
    except (sqlite3.Error, OSError, ValueError) as e:
        return _err(f"{cp} is corrupted or unreadable: {e}")


def fix_catalog() -> tuple[str, str]:
    """Back up a corrupted offline catalog DB so it stops failing lookups."""
    try:
        from .catalog import _close_cached, catalog_path
    except ImportError as exc:
        return _err(f"catalog module unavailable: {exc}")
    _close_cached()
    return fix_corrupted_config(catalog_path())


def check_version() -> tuple[str, str]:
    """Is this copy up to date with the branch it tracks?

    Never a FAIL: an old-but-working install is not broken, and a laptop
    with no network is not broken either.
    """
    from . import update
    # MEDIAORG_NO_UPDATE_CHECK is a promise that this app does not reach the
    # network on its own. The doctor is not an exception to it — a diagnostic
    # that quietly breaks the guarantee it is reporting on is worse than one
    # that says less. It still runs the check, just without the fetch: a
    # missing git, a damaged clone or a diverged branch are all visible
    # locally, and they are exactly what someone runs the doctor to find.
    offline = update.checks_disabled()
    st = update.check(fetch=False) if offline else update.check_and_cache(fetch=True)
    status, message = _version_verdict(st, offline=offline)
    if offline:
        message = ("Update checks are off (MEDIAORG_NO_UPDATE_CHECK=1) — "
                   "not contacting github.com.\n  " + message)
    return status, message


def _version_verdict(st: "UpdateStatus", *, offline: bool) -> tuple[str, str]:
    """Turn an update status into a doctor line.

    Shared by both paths so that turning the network check off changes what
    is *measured*, never which problems get reported.
    """
    from . import update
    # Offline, "up to date" only means "matches the last fetch", which may be
    # weeks old. Say that rather than implying a fresh comparison.
    against = "what was last fetched from" if offline else "the latest"
    if st.state == update.UNKNOWN:
        return _warn(f"Could not check for updates: {st.reason}"
                     + (f"\n  {st.hint}" if st.hint else ""))
    if st.state == update.BEHIND:
        plural = "" if st.behind == 1 else "s"
        return _warn(f"{st.behind} commit{plural} behind {against} "
                     f"{st.upstream}.\n"
                     f"  Update with:  python run.py --update")
    if st.state == update.DIVERGED:
        return _warn(f"Diverged from {st.upstream} "
                     f"({st.ahead} local, {st.behind} remote commits) — "
                     f"cannot fast-forward.")
    if st.state == update.AHEAD:
        return _ok(f"Level with {against} {st.upstream}, "
                   f"plus {st.ahead} local commit(s)")
    if st.state == update.CURRENT:
        at = f" ({st.local})" if st.local else ""
        return _ok(f"Level with {against} {st.upstream}{at}")
    # Not a state this function knows. A diagnostic that defaults to "healthy"
    # for an unrecognised value is failing in the wrong direction.
    return _warn(f"Unrecognised update state {st.state!r} — "
                 f"treating as 'could not check'.")


def check_stdout() -> tuple[str, str]:
    """Can we output UTF-8?"""
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    try:
        print("\u2705", end="", flush=True)
        print("\r", end="", flush=True)
        return _ok("Unicode output works")
    except UnicodeEncodeError:
        return _warn("Terminal does not support Unicode — UI markers may look garbled")


# ── fixers ────────────────────────────────────────────────────────────────

def fix_pip() -> tuple[str, str]:
    """Bootstrap pip via ensurepip."""
    try:
        subprocess.check_call(
            [sys.executable, "-m", "ensurepip", "--upgrade"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        return _ok("pip bootstrapped via ensurepip")
    except subprocess.CalledProcessError as e:
        return _err(f"ensurepip failed (exit {e.returncode}).\n"
                     f"  Reinstall Python from https://www.python.org/downloads/\n"
                     f"  and make sure 'pip' is checked in the installer.")


def fix_deps() -> tuple[str, str]:
    """pip install -r requirements.txt."""
    req = _pkg_dir() / "requirements.txt"
    if not req.exists():
        return _err("requirements.txt missing — cannot install")
    try:
        subprocess.check_call(
            [sys.executable, "-m", "pip", "install", "-r", str(req), "--quiet"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        return _ok("Dependencies installed")
    except subprocess.CalledProcessError:
        try:
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", "--user", "-r", str(req), "--quiet"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            return _ok("Dependencies installed (--user)")
        except subprocess.CalledProcessError as e:
            return _err(f"pip install failed (exit {e.returncode}).\n"
                         f"  Run manually: pip install -r requirements.txt")


def fix_corrupted_config(path: Path) -> tuple[str, str]:
    """Back up and remove a corrupted JSON file so it can be recreated."""
    backup = path.with_suffix(path.suffix + ".bak")
    try:
        path.rename(backup)
        return _ok(f"{path.name} backed up to {backup.name} — will be recreated on next use")
    except OSError as e:
        return _err(f"Could not back up {path.name}: {e}")


def fix_journal_torn() -> tuple[str, str]:
    """Close any open begin_run with a synthetic end_run so older runs are
    reachable via Undo."""
    jp = _journal()
    if not jp.exists():
        return _ok("No journal file")
    entries = []
    with open(jp, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                entries.append(json.loads(line))
            except json.JSONDecodeError:
                continue
    depth = 0
    for e in entries:
        if e.get("op") == "begin_run":
            depth += 1
        elif e.get("op") == "end_run":
            depth -= 1
    if depth <= 0:
        return _ok("Journal already balanced")
    import time as _time
    with open(jp, "a", encoding="utf-8") as jf:
        for _ in range(depth):
            jf.write(json.dumps({"op": "end_run", "id": "doctor-fix",
                                 "ts": _time.time()}) + "\n")
    return _ok(f"Closed {depth} torn run(s) with synthetic end_run markers")


# ── runner ────────────────────────────────────────────────────────────────

def run_doctor(*, auto_fix: bool = False) -> int:
    """Run all checks, optionally auto-fixing failures. Returns exit code."""
    print("=" * 60)
    print("Media Organizer — Doctor")
    print("=" * 60)

    issues = 0
    warnings = 0
    fixed = 0

    def report(status: str, label: str, detail: str) -> None:
        nonlocal issues, warnings
        icon = {"OK": "✅", "WARN": "⚠️", "FAIL": "❌"}.get(status, "?")
        print(f"\n{icon} {label}")
        for line in detail.split("\n"):
            print(f"   {line}")
        if status == "FAIL":
            issues += 1
        elif status == "WARN":
            warnings += 1

    # 1. Python version
    s, msg = check_python()
    report(s, "Python version", msg)
    if s == "FAIL":
        print("\n❌ Doctor cannot continue — upgrade Python first.")
        return 1

    # 2. Pip
    s, msg = check_pip()
    report(s, "pip", msg)
    if s == "FAIL" and auto_fix:
        s2, m2 = fix_pip()
        report(s2, "pip (fix)", m2)
        if s2 == "OK":
            fixed += 1
            issues -= 1

    # 3. Dependencies (skip if pip still broken)
    s2, _ = check_pip()
    if s2 == "OK":
        s, msg = check_deps()
        report(s, "Dependencies", msg)
        if s == "FAIL" and auto_fix:
            s3, m3 = fix_deps()
            report(s3, "Dependencies (fix)", m3)
            if s3 == "OK":
                # re-check
                s, msg = check_deps()
                if s == "OK":
                    fixed += 1
                    issues -= 1

    # 4. Package structure
    s, msg = check_package_structure()
    report(s, "Package files", msg)

    # 5. Config files
    print("\n── Config files ──")
    for s, path, msg in check_configs():
        report(s, path.name, msg)
        if s == "FAIL" and auto_fix:
            sf, mf = fix_corrupted_config(path)
            report(sf, f"{path.name} (fix)", mf)
            if sf == "OK":
                fixed += 1
                issues -= 1

    # 6. Journal integrity
    s, msg = check_journal()
    report(s, "Journal", msg)
    if s == "WARN" and auto_fix and "unfinished" in msg:
        sf, mf = fix_journal_torn()
        report(sf, "Journal (fix)", mf)
        if sf == "OK":
            fixed += 1

    # 7. Interrupted changes (partial copies, stranded temp files)
    s, msg = check_interrupted()
    report(s, "Interrupted changes", msg)
    if s == "WARN" and auto_fix:
        sf, mf = fix_interrupted()
        report(sf, "Interrupted changes (fix)", mf)
        if sf == "OK":
            fixed += 1

    # 8. Offline catalog (optional; validated when present on disk)
    s, msg = check_catalog()
    report(s, "Offline catalog", msg)
    if s == "FAIL" and auto_fix:
        sf, mf = fix_catalog()
        report(sf, "Offline catalog (fix)", mf)
        if sf == "OK":
            fixed += 1
            issues -= 1

    # 9. Unicode output
    s, msg = check_stdout()
    report(s, "Terminal Unicode", msg)

    # 10. Version / updates
    from . import __version__
    s, msg = check_version()
    report(s, f"Version (v{__version__})", msg)

    # Summary
    print("\n" + "=" * 60)
    if issues == 0:
        if warnings:
            print(f"✅ All checks passed ({warnings} minor warning(s)).")
        else:
            print("✅ All checks passed — ready to run.")
        return 0
    else:
        print(f"❌ {issues} issue(s) found, {fixed} fixed, {warnings} warning(s).")
        if not auto_fix:
            print("   Re-run with --doctor --fix to attempt automatic repair.")
        return 1


# ── CLI ───────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    auto = "--fix" in sys.argv
    sys.exit(run_doctor(auto_fix=auto))
