"""After an internal fault of SolidWorks, stop: a damaged process is not used again (SolidWorks 2025+).

"The server threw an exception" (-2147417851, RPC_E_SERVERFAULT) means that SolidWorks itself crashed inside the
call and caught it. Of six processes that went on after such a fault, five crashed later (38 s to 29 h).

watch(sw) ... stop() around a script: the fault raises InternalFault at once, also under an `except Exception` in the
script or a helper (it is a BaseException), and from then on no document can be saved. The server answers
`restart_needed`, and restart_needed.json in the data folder says so to every other server process and to the watchdog,
until SolidWorks runs under another process id. Only close_own() is still run.

Off switch: SWMCP_FAULT_STOP=0.
"""
import json
import os
import sys
import time

import swmcp_core as core

FAULT = -2147417851
_TOOL = 4                 # a sys.monitoring slot nobody else uses here (0-3 and 5 are reserved names)
_state = {"pid": None, "fault": None, "file": None, "line": None}


class InternalFault(BaseException):
    """SolidWorks had an internal fault: nothing more is run, nothing is saved."""


def enabled():
    return os.environ.get("SWMCP_FAULT_STOP", "1").strip() != "0"


def is_fault(exc):
    """com_error(hresult, text, excepinfo, argerr) with the fault as its code or its inner code."""
    if type(exc).__name__ != "com_error":
        return False
    a = getattr(exc, "args", ()) or ()
    inner = a[2] if len(a) > 2 and isinstance(a[2], (tuple, list)) else ()
    return FAULT in a[:1] or FAULT in inner[-1:]


def path():
    return os.path.join(core.data_dir(), "restart_needed.json")


def read():
    try:
        with open(path(), encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return None


def current(pid):
    """The recorded fault of the SolidWorks process `pid`, or None. A record of an earlier process no longer counts."""
    f = read()
    return f if f and enabled() and pid is not None and f.get("sw_pid") == pid else None


def record(pid, reason, **more):
    row = {"t": time.time(), "at": time.strftime("%Y-%m-%d %H:%M:%S"), "sw_pid": pid, "server_pid": os.getpid(),
           "reason": reason, **more}
    p = path()
    with open(p + ".tmp", "w", encoding="utf-8", newline="\n") as fh:
        json.dump(row, fh)
    os.replace(p + ".tmp", p)
    return row


def refuse_if_faulted(what):
    if _state["fault"]:
        raise InternalFault(f"{what} refused: SolidWorks had an internal fault ({_state['fault']}). Nothing is saved.")


def _on_raise(_code, _offset, exc):
    if _state["pid"] is not None and is_fault(exc):
        if not _state["fault"]:
            f = sys._getframe(1)
            while f is not None and f.f_code.co_filename != _state["file"]:
                f = f.f_back                      # the script's own line, under the helpers
            _state.update(fault=str(exc)[:200], line=f.f_lineno if f is not None else None)
        raise InternalFault(str(exc)[:200])


def watch(pid, filename=None):
    """Start watching for faults (one script at a time). Returns stop() -> (the fault's text, the script's line) or None."""
    _state.update(pid=pid, fault=None, file=filename, line=None)
    mon = getattr(sys, "monitoring", None)            # Python 3.12+; before, only an uncaught fault is seen
    if enabled() and mon is not None and mon.get_tool(_TOOL) is None:
        mon.use_tool_id(_TOOL, "sw_fault")
        mon.register_callback(_TOOL, mon.events.RAISE, _on_raise)
        mon.set_events(_TOOL, mon.events.RAISE)

    def stop():
        if mon is not None and mon.get_tool(_TOOL) == "sw_fault":
            mon.set_events(_TOOL, 0)
            mon.register_callback(_TOOL, mon.events.RAISE, None)
            mon.free_tool_id(_TOOL)
        f = (_state["fault"], _state["line"]) if _state["fault"] else None
        _state.update(pid=None, fault=None, file=None, line=None)
        return f
    return stop
