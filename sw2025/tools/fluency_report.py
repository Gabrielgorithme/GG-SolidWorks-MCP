"""
Fluency report: how well agents use the SolidWorks MCP, from the server's call log
(sw_calllog.py). Standard library only.

    python tools/fluency_report.py                     # every log in the default folder
    python tools/fluency_report.py --since 2026-12-21 --json
    python tools/fluency_report.py --dir <log folder> --retry-window 3
    python tools/fluency_report.py --legacy <calls.jsonl>   # an older transcript extract
                                                          # (tool, code, res, is_error, dur_s, file):
                                                          # the error classifier is replayed on it

Plain text: a person reads it in a minute. --json: the run's own metrics.
The three numbers to follow run over run: failure rate of scripts, calls per session
(SWMCP_SESSION_TAG = one CAD task), share of scripts using at least one helper.
"""

import argparse
import collections
import glob
import json
import os
import re
import statistics
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

GENERIC_KINDS = {None, "", "script_error", "com_exception", "server_error"}


def default_dir():
    import sw_calllog  # pure module, no COM
    return sw_calllog.log_dir()


def load(log_dir, since=None):
    rows = []
    files = sorted(glob.glob(os.path.join(log_dir, "calls_*.jsonl")))
    for f in files:
        m = re.search(r"calls_(\d{8})", os.path.basename(f))
        if since and m and m.group(1) < since.replace("-", ""):
            continue
        with open(f, encoding="utf-8", errors="replace") as fh:
            for ln in fh:
                try:
                    r = json.loads(ln)
                except ValueError:
                    continue
                if since and str(r.get("t", ""))[:10] < since:
                    continue
                rows.append(r)
    rows.sort(key=lambda r: str(r.get("t", "")))
    return rows


def helper_names():
    """Public function names of the helper modules, read from their source (no import)."""
    names = set()
    for mod in ("sw_helpers.py", "cad_tools.py"):
        try:
            with open(os.path.join(os.path.dirname(HERE), mod), encoding="utf-8") as fh:
                names |= set(re.findall(r"^def ([a-z]\w*)\(", fh.read(), re.M))
        except OSError:
            pass
    return names


def load_legacy(path, since=None):
    """An extract of tool calls from agent transcripts -> log rows, classifier replayed."""
    import sw_calllog
    import swmcp_core as core
    rows = []
    known = helper_names()
    with open(path, encoding="utf-8") as fh:
        for ln in fh:
            r = json.loads(ln)
            tool = r.get("tool")
            t = r.get("t_use") or ""
            if since and t[:10] < since:
                continue
            code = r.get("code") or ""
            if tool == "sw_run_script" and code.startswith("{"):
                try:
                    code = json.loads(code).get("code", code)
                except ValueError:
                    pass
            if tool != "sw_run_script":
                code = ""
            text = ((r.get("res") or "") + "\n" + (r.get("res_tail") or "")).replace("\\n", "\n").replace('\\"', '"')
            failed = str(r.get("is_error")) == "True" or "--- ERREUR ---" in text or "Traceback (most recent" in text
            kind, line, msg, hint = None, None, None, None
            if failed:
                m = None
                for tl in reversed(text.splitlines()):
                    m = re.match(r"^\s*([\w.]+(?:Error|Exception|com_error|error)): ?(.*)$", tl.strip())
                    if m:
                        break
                if m:
                    e = core.classify(m.group(1).split(".")[-1], m.group(2), text, code)
                    kind, line, msg, hint = e["kind"], e.get("code"), m.group(2), e.get("hint")
                    if kind == "script_error" and "A helper does this" not in (hint or ""):
                        hint = None
                else:
                    kind = "no_exception"
            try:
                dur = float(r.get("dur_s") or 0)
            except ValueError:
                dur = 0.0
            rows.append({"t": t, "tool": tool, "dur_s": dur, "ok": not failed, "kind": kind,
                         "hint": bool(hint) if failed else None,
                         "hash": sw_calllog.script_hash(code) if code else None,
                         "lines": len(code.splitlines()), "api": sw_calllog.api_members(code),
                         "helpers": sw_calllog.helpers_used(code, known), "lh": sw_calllog.line_hashes(code), "line": sw_calllog.scrub(line, 200),
                         "error": sw_calllog.scrub(msg, 300), "session": r.get("file"), "waits": 0})
    rows.sort(key=lambda r: str(r.get("t", "")))
    return rows


def is_retry(fail, nxt, share=0.5):
    """The next script keeps at least `share` of the failed script's lines (same measure as
    the 12-03..12-21 audit), or is the same script."""
    if fail.get("hash") and fail.get("hash") == nxt.get("hash"):
        return True
    a, b = set(fail.get("lh") or ()), set(nxt.get("lh") or ())
    return bool(a) and len(a & b) / len(a) >= share


def pct(a, b):
    return round(100.0 * a / b, 1) if b else 0.0


def analyse(rows, window=1):
    scripts = [r for r in rows if r.get("tool") == "sw_run_script"]
    failed = [r for r in scripts if not r.get("ok")]
    by_kind = collections.Counter(r.get("kind") or "unclassified" for r in failed)

    # near-copy retries: a failed script followed, in the same session, within `window` scripts
    by_session = collections.defaultdict(list)
    for r in scripts:
        by_session[r.get("session")].append(r)
    retries = 0
    for seq in by_session.values():
        for i, r in enumerate(seq):
            if not r.get("ok") and any(is_retry(r, n) for n in seq[i + 1:i + 1 + window]):
                retries += 1

    untyped = [r for r in failed if r.get("kind") in GENERIC_KINDS or (r.get("kind") and not r.get("hint"))]
    untyped_lines = collections.Counter((r.get("line") or "").strip() for r in untyped if r.get("line"))

    # raw API use outside helpers: members per script, over scripts that use no helper
    no_helper = [r for r in scripts if not r.get("helpers")]
    api_raw = collections.Counter(m for r in no_helper for m in set(r.get("api") or ()))
    with_helper = sum(1 for r in scripts if r.get("helpers"))
    helper_use = collections.Counter(h for r in scripts for h in r.get("helpers") or ())

    durs = sorted(float(r.get("dur_s") or 0) for r in rows)

    def q(p):
        return round(durs[min(len(durs) - 1, int(p * (len(durs) - 1) + 0.5))], 2) if durs else 0.0
    sessions = collections.Counter(r.get("session") for r in rows if r.get("session"))
    calls_per = sorted(sessions.values())
    return {
        "calls": len(rows),
        "by_tool": dict(collections.Counter(r.get("tool") for r in rows).most_common()),
        "scripts": len(scripts),
        "script_failures": len(failed),
        "failure_rate_pct": pct(len(failed), len(scripts)),
        "failures_by_kind": dict(by_kind.most_common()),
        "failures_with_hint_pct": pct(sum(1 for r in failed if r.get("hint")), len(failed)),
        "near_copy_retry_pct": pct(retries, len(failed)),
        "untyped_failures": len(untyped),
        "untyped_top_lines": untyped_lines.most_common(10),
        "helper_share_pct": pct(with_helper, len(scripts)),
        "helpers_used": dict(helper_use.most_common(15)),
        "raw_api_top": api_raw.most_common(15),
        "duration_median_s": q(0.5),
        "duration_p90_s": q(0.9),
        "still_running_returns": sum(int(r.get("waits") or 0) for r in rows),
        "sessions": len(sessions),
        "calls_per_session_median": statistics.median(calls_per) if calls_per else None,
        "first": next((r.get("t") for r in rows if r.get("t")), None),
        "last": rows[-1].get("t") if rows else None,
    }


def render(m):
    out = [f"SolidWorks MCP fluency, {str(m['first'])[:10]} .. {str(m['last'])[:10]}",
           f"  calls {m['calls']}  ({', '.join(f'{k} {v}' for k, v in m['by_tool'].items())})",
           f"  scripts {m['scripts']}, failed {m['script_failures']} = {m['failure_rate_pct']} %"
           f"   (with a specific hint {m['failures_with_hint_pct']} %, near-copy retried {m['near_copy_retry_pct']} %)",
           f"  helper share {m['helper_share_pct']} % of scripts"
           f"   calls per session median {m['calls_per_session_median']} over {m['sessions']} sessions",
           f"  duration median {m['duration_median_s']} s, p90 {m['duration_p90_s']} s;"
           f" 'still running' returns {m['still_running_returns']}",
           "", "Failures by kind:"]
    out += [f"  {v:5}  {k}" for k, v in m["failures_by_kind"].items()]
    out += ["", f"Failures without a specific hint ({m['untyped_failures']}): candidates for a new hint"]
    out += [f"  {n:4}  {ln[:110]}" for ln, n in m["untyped_top_lines"]]
    out += ["", "API members most used in scripts that call no helper: candidates for a helper"]
    out += ["  " + ", ".join(f"{k} {v}" for k, v in m["raw_api_top"])]
    if m["helpers_used"]:
        out += ["", "Helpers used: " + ", ".join(f"{k} {v}" for k, v in m["helpers_used"].items())]
    return "\n".join(out)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--dir", help="log folder (default: SWMCP_LOG_DIR or the server's default)")
    ap.add_argument("--since", help="YYYY-MM-DD")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--legacy", help="older transcript extract (JSONL) instead of the call log")
    ap.add_argument("--retry-window", type=int, default=1, help="scripts after a failure to look at (1 = next)")
    a = ap.parse_args(argv)
    rows = load_legacy(a.legacy, a.since) if a.legacy else load(a.dir or default_dir(), a.since)
    m = analyse(rows, a.retry_window)
    print(json.dumps(m, indent=1, ensure_ascii=False) if a.json else render(m))
    return m


if __name__ == "__main__":
    main()
