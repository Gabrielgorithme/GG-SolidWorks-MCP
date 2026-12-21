"""
Call log: one JSON line per completed tool operation, written by the server, so the
interface can measure itself (see tools/fluency_report.py).

  SWMCP_CALL_LOG=0          turn it off
  SWMCP_LOG_DIR=<folder>    default: <SWMCP_DATA_DIR or %LOCALAPPDATA%\\GG-SolidWorks-MCP>\\logs
  SWMCP_LOG_MAX_MB=20       size cap of one daily file; past it the file rotates (.1 .. .5)
  SWMCP_SESSION_TAG=<tag>   copied into each line (set by the orchestrator: one tag per task)

A line holds: time, tool, duration, ok, error kind, whether a hint was attached, the
helper names and the SolidWorks API member names the script used, a short hash and the line count of the script, the
active document TITLE (never a path), the read-only flag, and how many calls returned
"still running" before the result. Failed calls also keep the failing line and the
error text, capped, with file paths reduced to their last part.
record() never raises.
"""

import datetime as _dt
import hashlib
import json
import os
import re
import threading

_LOCK = threading.Lock()
KEEP_ROTATED = 5
_PATH_RE = re.compile(r"(?:[A-Za-z]:[\\/]|\\\\|/(?:Users|home|mnt)/)[^\s'\"<>|]*")


def enabled():
    return os.environ.get("SWMCP_CALL_LOG", "1").strip().lower() not in ("0", "false", "no", "off")


def log_dir():
    d = os.environ.get("SWMCP_LOG_DIR")
    if d:
        return d
    base = os.environ.get("SWMCP_DATA_DIR") or os.path.join(
        os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "GG-SolidWorks-MCP")
    return os.path.join(base, "logs")


def max_bytes():
    try:
        return int(float(os.environ.get("SWMCP_LOG_MAX_MB", "20")) * 1024 * 1024)
    except ValueError:
        return 20 * 1024 * 1024


def scrub(text, limit=300):
    """Cap a text and reduce every file path in it to its last part."""
    if text is None:
        return None
    text = _PATH_RE.sub(lambda m: "<path>/" + re.split(r"[\\/]", m.group(0).rstrip("\\/"))[-1], str(text))
    return text if len(text) <= limit else text[:limit] + "..."


def title_only(name):
    if not name:
        return None
    return re.split(r"[\\/]", str(name))[-1][:120]


def script_hash(code):
    """Hash of the script with blank lines and trailing spaces ignored (12 hex)."""
    norm = "\n".join(ln.rstrip() for ln in (code or "").splitlines() if ln.strip())
    return hashlib.sha1(norm.encode("utf-8", "replace")).hexdigest()[:12]


def line_hashes(code, limit=300):
    """6-hex hashes of the non-blank, non-comment lines (for near-copy retry detection
    without keeping the script text)."""
    out = []
    for ln in (code or "").splitlines():
        t = ln.strip()
        if t and not t.startswith("#"):
            out.append(hashlib.sha1(t.encode("utf-8", "replace")).hexdigest()[:6])
    return sorted(set(out))[:limit]


def helpers_used(code, names):
    """Helper names the script calls, as `name(` or `h.name(`."""
    if not code:
        return []
    called = set(re.findall(r"(?<![\w.])(?:h\.)?([A-Za-z_]\w*)\s*\(", code))
    return sorted(called & set(names))


def api_members(code, limit=40):
    """SolidWorks API members the script calls directly (`.GetBodies2(`, `.Extension`): only
    names starting with a capital, which are API names, never user data."""
    if not code:
        return []
    names = set(re.findall(r"\.([A-Z][A-Za-z0-9_]{2,})\b", code))
    return sorted(n for n in names if not n.isupper())[:limit]  # SLDPRT, STEP... are file extensions


def entry(tool, env, elapsed_s, code=None, helper_names=(), waits=0, readonly=False):
    """Build the log line from a result envelope (pure)."""
    env = env or {}
    err = env.get("error") or {}
    ok = bool(env.get("ok", not err))
    sw = env.get("sw") or {}
    e = {
        "t": _dt.datetime.now().astimezone().isoformat(timespec="seconds"),
        "tool": tool,
        "dur_s": round(float(elapsed_s or 0), 3),
        "ok": ok,
        "kind": err.get("kind") if not ok else None,
        "hint": bool(err.get("hint")) if not ok else None,
        "helpers": list(helper_names) if code else [],
        "hash": script_hash(code) if code else None,
        "api": api_members(code) if code else [],
        "lh": line_hashes(code) if code else [],
        "lines": len(code.splitlines()) if code else 0,
        "doc": title_only(sw.get("active_doc")),
        "readonly": bool(readonly),
        "waits": int(waits),
        "truncated": bool(env.get("truncated")),
        "session": os.environ.get("SWMCP_SESSION_TAG") or None,
    }
    if not ok:
        e["line"] = scrub(err.get("code"), 200)
        e["error"] = scrub(f"{err.get('type') or ''}: {err.get('message') or ''}".strip(": "), 300)
    return e


def _rotate(path):
    for i in range(KEEP_ROTATED - 1, 0, -1):
        a, b = f"{path[:-6]}.{i}.jsonl", f"{path[:-6]}.{i + 1}.jsonl"
        if os.path.exists(a):
            os.replace(a, b)
    os.replace(path, f"{path[:-6]}.1.jsonl")


def write(e):
    """Append one line (rotating past the size cap). Never raises; returns the file or None."""
    try:
        if not enabled():
            return None
        d = log_dir()
        os.makedirs(d, exist_ok=True)
        path = os.path.join(d, "calls_" + _dt.date.today().strftime("%Y%m%d") + ".jsonl")
        line = json.dumps(e, ensure_ascii=False, default=str) + "\n"
        with _LOCK:
            if os.path.exists(path) and os.path.getsize(path) + len(line) > max_bytes():
                _rotate(path)
            with open(path, "a", encoding="utf-8") as fh:
                fh.write(line)
        return path
    except Exception:  # noqa: BLE001 - logging must never break a tool call
        return None


def record(tool, env, elapsed_s, code=None, helper_names=(), waits=0, readonly=False):
    try:
        return write(entry(tool, env, elapsed_s, code, helper_names, waits, readonly))
    except Exception:  # noqa: BLE001
        return None
