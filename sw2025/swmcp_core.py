"""
Pure logic of the MCP server for SolidWorks 2025 and later: result envelope, error classes with a
next step, output cap, dialog filter, tree summary. No COM import here, so all of it
is unit-tested without SolidWorks (tests/test_core.py).

Built from 5,457 agent calls to this server over two weeks (4,590 scripts, 10.8 %
failed). The error table below is ranked by how often each cause happened; every hint
says what to do next, so the agent does not retry a near-copy of the failing script.
"""

import ast
import difflib
import json
import math
import os
import re
import tempfile
import time

# ---------------------------------------------------------------- settings
def env_float(name, default):
    try:
        return float(os.environ.get(name, default))
    except (TypeError, ValueError):
        return float(default)


def default_wait_s():
    """How long a tool call waits before handing back a job id. 50 s suits Claude
    Desktop's bridge; Claude Code sessions can wait longer (set SWMCP_DEFAULT_WAIT_S,
    e.g. 290 with MCP_TOOL_TIMEOUT=300000): every hand-back costs the agent a turn."""
    return env_float("SWMCP_DEFAULT_WAIT_S", 50)


def max_output_chars():
    return int(env_float("SWMCP_MAX_OUTPUT", 20000))


def data_dir():
    """Where the server writes its logs, spilled outputs and jobs.json."""
    base = os.environ.get("SWMCP_DATA_DIR") or os.path.join(
        os.environ.get("LOCALAPPDATA", tempfile.gettempdir()), "GG-SolidWorks-MCP")
    os.makedirs(base, exist_ok=True)
    return base


# ---------------------------------------------------------------- scripts
_LATE_BOUND = re.compile(r"\.(Get[A-Z]\w*|Is[A-Z]\w*)\b(?!\s*\()(?!\s*=[^=])")


def late_bound_style(code):
    """True when a script reads a no-argument method without parentheses
    (`f.GetTypeName2 == "MateGroup"`), the way an uncast (late-bound) object answers.
    Such scripts run with auto-cast off, so they keep working exactly as before."""
    return bool(_LATE_BOUND.search(code or ""))


def read_script(path):
    """(code, filename) of a script file run by path. Tracebacks then name the file."""
    p = os.path.abspath(os.path.expanduser(path))
    if not os.path.isfile(p):
        raise FileNotFoundError(f"script not found: {p}")
    with open(p, encoding="utf-8-sig") as fh:
        return fh.read(), p


# ---------------------------------------------------------------- output
def cap_text(text, limit=None, head=2000):
    """(text, truncated). Keeps the first `head` and the last part up to `limit` chars:
    the start says what ran, the end holds the result or the error."""
    limit = max_output_chars() if limit is None else int(limit)
    if text is None or len(text) <= limit:
        return text or "", False
    head = min(head, limit // 3)
    tail = limit - head
    cut = len(text) - head - tail
    return text[:head] + f"\n...[{cut} chars cut: full output in output_file]...\n" + text[-tail:], True


def spill(text, label="out"):
    """Write a long output to a file and return its path (agents read it only if needed)."""
    d = os.path.join(data_dir(), "outputs")
    os.makedirs(d, exist_ok=True)
    p = os.path.join(d, f"{time.strftime('%Y%m%d_%H%M%S')}_{label}.txt")
    with open(p, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)
    return p


def jsonable(x, digits=6, _depth=0):
    """A JSON-safe copy: floats rounded to `digits` significant decimals, COM objects
    and other non-serialisable values as short strings, depth-capped."""
    if _depth > 12:
        return "..."
    if isinstance(x, float):
        if math.isnan(x) or math.isinf(x):
            return str(x)
        return round(x, digits)
    if x is None or isinstance(x, (bool, int, str)):
        return x
    if isinstance(x, dict):
        return {str(k): jsonable(v, digits, _depth + 1) for k, v in x.items()}
    if isinstance(x, (list, tuple, set)):
        return [jsonable(v, digits, _depth + 1) for v in x]
    s = repr(x)
    m = re.search(r"Type Library\.(I\w+) instance", s)
    return f"<{m.group(1)}>" if m else s[:120]


def dumps(obj):
    return json.dumps(jsonable(obj), ensure_ascii=False, separators=(",", ":"))


# ---------------------------------------------------------------- errors
SW_GONE_CODES = ("-2147417848", "-2147023174", "-2147417856", "-2147023170", "-2147220995")
CRASH_CALLS = ("Operations", "Operations2")  # IBody2 booleans on body copies, in a loop: SolidWorks died (30 December 2026)


def crash_risk(code):
    """The error for a script that calls a method known to kill SolidWorks, or None. Read from the syntax tree, so a name in
    a comment or a text does not count. Checked before anything runs; the toolbox's own calls are not concerned."""
    try:
        calls = [n for n in ast.walk(ast.parse(code)) if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
                 and (n.func.attr in CRASH_CALLS or (n.func.attr == "GetDependencies" and len(n.args) + len(n.keywords) == 5))]
    except (SyntaxError, ValueError):
        return None                                      # compile() reports it, with its line
    if not calls:
        return None
    n = min(calls, key=lambda c: c.lineno)
    if n.func.attr == "GetDependencies":                 # the one of IModelDocExtension; IModelDoc2's takes 2 arguments
        return {"kind": "crash_risk", "type": "CrashRisk", "line": n.lineno, "code": code_line(code, n.lineno) or None, "signature": None,
                "message": "IModelDocExtension.GetDependencies is refused in scripts: SolidWorks 2027 had an internal fault in it.",
                "hint": "Nothing ran. Use swApp.GetDocumentDependencies2(path, True, True, False) -> (name, path, name, path, ...), "
                        "read from the saved file."}
    return {"kind": "crash_risk", "type": "CrashRisk", "line": n.lineno, "code": code_line(code, n.lineno) or None, "signature": None,
            "message": f"IBody2.{n.func.attr} is refused in scripts: combining body copies has crashed SolidWorks.",
            "hint": "Nothing ran. Measure a gap by distance: clearance(asm, a, b) or clearances(asm, a). For the volume of an overlap "
                    "use interference(asm, a, others)."}


CLOSED_CODES = ("-2147417848", "-2147220995")  # also what a closed document's objects answer
CLOSED_TEXT = "disconnected from its clients"
SW_GONE_TEXT = ("disconnected from its clients", "rpc server is unavailable", "system call failed",
                "table des objets com actifs", "running object table", "introuvable dans la table")

# Wrong names agents used, with the right one. (count in the 12-03..12-21 log)
NAME_FIXES = {
    "FeatureByName": "FeatureByName exists on IPartDoc / IAssemblyDoc, not IModelDoc2: use feature(doc, name) (35x)",
    "InterferenceDetectionManager": "it is a property of IAssemblyDoc: use interference(asm, a, b) or cast(doc, 'IAssemblyDoc').InterferenceDetectionManager",
    "GetBodies2": "IAssemblyDoc has no bodies: use bodies(component) (component bodies, assembly coordinates via component transform)",
    "CreateMeasureTool": "the name is IModelDocExtension.CreateMeasure(); for a minimum distance use clearance(asm, a, b)",
    "GetRayIntersectionsPoints": "it lives on IModelDoc2 after RayIntersections(); cast(doc.Extension...) is the wrong object",
    "MateAlignment": "on IMate2 the property is Alignment; MateAlignment is on the *MateFeatureData objects (GetDefinition)",
    "Direction": "ISketchArc has no Direction: use GetRotationDir() (1 = counter-clockwise)",
    "GetFilletItemsCount": "ISimpleFilletFeatureData2: use GetEdgeCount() / Edges after AccessSelections, or fillet_record(doc)",
    "ReloadOrReplace": "use reload(doc) (close without saving and reopen)",
    "ISelectionManager": "the interface is ISelectionMgr",
    "GetSketchSegmentCount": "ISketch has no count method: len(sketch.GetSketchSegments() or ())",
    "IsRolledBack": "use feature.IsRolledBack() on IFeature (cast first) or features(doc) and check ftype",
    "ViewZoomOut": "take pictures with the sw_screenshot tool, not view calls in a script (hang risk)",
}

# Helpers that replace a hand-written idiom; named in hints when the failing line uses it.
IDIOM_HELPERS = [
    (r"FeatureByName|FirstFeature|GetNextFeature", "feature(doc, name) / features(doc)"),
    (r"GetBodies[23]?\(", "bodies(doc_or_component)"),
    (r"GetMassProperties|CreateMassProperty", "mass(doc_or_component)"),
    (r"\.Parameter\(|SetSystemValue3|GetSystemValue3", "dim(doc, 'D1@Sketch1') / set_dim(doc, name, value_mm=...)"),
    (r"Name2\s*==|\.Name2\b.*endswith|GetComponentByName", "comp(asm, name)"),
    (r"IMate2|MateGroup|GetSpecificFeature2", "mates(asm)"),
    (r"Interference", "interference(asm, a, others)"),
    (r"ClosestDistance|IMeasure|CreateMeasure", "clearance(asm, a, b)"),
    (r"ReloadOrReplace", "reload(doc)"),
    (r"Transform2\s*=|SetSystemValue3", "sweep(...) (restores the pose or value even on error)"),
    (r"ActivateDoc3", "activate(title)"),
    (r"OpenDoc6|OpenDoc7", "open_doc(path) / with opened(path) as d"),
    (r"\.Name\s*=", "rename(doc, feature_or_name, new_name)"),
]


def helper_for_line(line):
    for pat, helper in IDIOM_HELPERS:
        if re.search(pat, line or ""):
            return helper
    return None


_SCRIPT_FRAME = re.compile(r'File "([^"]+)", line (\d+), in (\S+)')


def script_line(tb_text, filename="<sw_script>"):
    """Line number of the last frame in the user's script (None if absent)."""
    lines = [int(m.group(2)) for m in _SCRIPT_FRAME.finditer(tb_text or "")
             if m.group(1) == filename or m.group(1) == "<sw_script>"]
    return lines[-1] if lines else None


_OWN_MODULES = {"server.py", "swmcp_core.py", "sw_helpers.py", "cad_tools.py", "sketch_intent.py", "sw_calllog.py",
                "sw_fault.py", "sw_guard.py", "sw_hidden.py", "sw_nodraw.py", "sw_types.py", "sw_version.py"}
_LIBRARY = re.compile(r"[\\/](site-packages|gen_py|win32com|lib)[\\/]|^<frozen", re.I)


def _agent_file(f, filename):
    """True for a file the script itself runs or imports: not the script, the server, the toolbox or a library."""
    return f not in (filename, "<sw_script>") and os.path.basename(f) not in _OWN_MODULES and not _LIBRARY.search(f)


def inner_line(tb_text, filename="<sw_script>"):
    """(file, line, text) of the last frame inside a file the script ran with exec() or imported, else None.
    text is "" when Python could not know the file: exec(open(p).read()) gives '<string>'."""
    lines, hit, inside = (tb_text or "").splitlines(), None, False
    for i, ln in enumerate(lines):
        m = _SCRIPT_FRAME.search(ln)
        if m and _agent_file(m.group(1), filename):
            nxt = lines[i + 1] if i + 1 < len(lines) else ""
            text = nxt.strip() if nxt.startswith("    ") and not _SCRIPT_FRAME.search(nxt) else ""
            hit = (m.group(1), int(m.group(2)), text)
        elif m and m.group(1) in (filename, "<sw_script>"):
            hit, inside = None, True  # a function of the script itself, called from the file: that line is the one
        elif m and _LIBRARY.search(m.group(1)) and inside:
            break  # inside pywin32 or Python: nothing below is the agent's
    return hit


def short_traceback(tb_text, filename="<sw_script>", keep_helpers=("sw_helpers.py", "cad_tools.py", "sketch_intent.py")):
    """The traceback without server, pywin32 and gen_py frames: the script's frames,
    those of files it runs, the toolbox frames and the exception line."""
    out = []
    lines = (tb_text or "").splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i]
        m = _SCRIPT_FRAME.search(ln)
        if m:
            f = m.group(1)
            keep = f in (filename, "<sw_script>") or os.path.basename(f) in keep_helpers or _agent_file(f, filename)
            if keep:
                out.append(f"{os.path.basename(f) if f not in ('<sw_script>',) else f}:{m.group(2)} in {m.group(3)}")
                if i + 1 < len(lines) and not _SCRIPT_FRAME.search(lines[i + 1]) and lines[i + 1].startswith("    "):
                    out.append("    " + lines[i + 1].strip())
                    i += 1
        elif ln and not ln.startswith(" ") and not ln.startswith("Traceback"):
            out.append(ln)
        i += 1
    return "\n".join(out[-12:])


def code_line(code, lineno):
    if not code or not lineno:
        return ""
    ls = code.splitlines()
    return ls[lineno - 1].strip() if 0 < lineno <= len(ls) else ""


def _called_methods(line):
    """Method names called on the failing line, last first (`a.B(...).C(` -> [C, B])."""
    return list(reversed(re.findall(r"\.([A-Z]\w*)\s*\(", line or "")))


def classify(exc_type, message, tb_text="", code="", filename="<sw_script>",
             signatures=None, members=None, alive=None):
    """The envelope's error (see _classify); for a script that ran a file with exec(open(p).read()),
    whose lines Python cannot quote, the hint also says how to see the failing line."""
    err = _classify(exc_type, message, tb_text, code, filename, signatures, members, alive)
    inner = inner_line(tb_text, filename)
    if inner and inner[0] == "<string>" and not inner[2] and err["kind"] != "sw_gone":
        err["hint"] = (err["hint"] or "") + (
            f" It failed at line {inner[1]} of the text run by exec(). To have that line quoted: sw_run_script(path=...), or "
            "exec(compile(open(p, encoding='utf-8').read(), p, 'exec'), globals()).")
    return err


def _classify(exc_type, message, tb_text="", code="", filename="<sw_script>",
              signatures=None, members=None, alive=None):
    """Turn an exception into {kind, type, line, code, message, hint, signature, helper}.

    signatures(method_name) -> str | None : signature(s) of that member in the type library
    members(interface) -> [names]          : members of an interface, for 'did you mean'
    alive() -> bool                        : the same SolidWorks still answers (asked only when an object is disconnected)
    All are optional callbacks given by the server; kept out so this stays pure.
    """
    msg = str(message or "")
    tb = tb_text or ""
    full = f"{exc_type}: {msg}\n{tb}"
    low = full.lower()
    line = script_line(tb, filename)
    src = code_line(code, line)
    inner = inner_line(tb, filename)
    if inner and inner[2]:
        src = inner[2]  # the real line, not the exec() that ran its file
    err = {"kind": "script_error", "type": exc_type, "line": line, "code": src or None,
           "message": msg[:500], "hint": None, "signature": None}
    if inner:
        err["at"] = f"{os.path.basename(inner[0])}:{inner[1]}"

    def sig_for(names):
        if not signatures:
            return None
        for n in names:
            try:
                s = signatures(n)
            except Exception:  # noqa: BLE001 - a hint must never break the envelope
                s = None
            if s:
                return s
        return None

    # 0. one object gone, SolidWorks alive: the script kept something of a closed document
    if alive and (any(c in msg for c in CLOSED_CODES) or CLOSED_TEXT in msg.lower()) and alive():
        err.update(kind="object_closed", hint="SolidWorks is running; the document or feature this line uses was closed (or deleted). "
                   "Get it again: d = active_doc(), or open_doc(path) if it is no longer open, then its features from the new d. Objects "
                   "of a closed document stay dead, also those kept in state[...].")
        return err
    # 1. SolidWorks gone: nothing else matters
    if any(c in full for c in SW_GONE_CODES) or any(t in low for t in SW_GONE_TEXT):
        err.update(kind="sw_gone", hint="SolidWorks crashed, hung or is not running. Do not retry the "
                   "script. Call sw_ping; if it says sw_not_running, stop and report (the orchestrator or "
                   "a person restarts SolidWorks; never start a second copy). When it is back, do not repeat the call "
                   "that crashed: see 'Known to crash it' in the solidworks-2025-mcp skill for another way, and "
                   "report the call and the document so that the list gets its line.")
        return err
    # 2. write guard (sw_guard): read-only server or denied path
    if exc_type == "ReadOnlyError" or "is read-only (SWMCP_READONLY)" in msg:
        err.update(kind="read_only_server", hint="This server is read-only: no save, save-as, export or model "
                   "edit. Measure and read back only; do the edit on the main PC.")
        return err
    if exc_type == "DeniedPathError" or "SWMCP_DENY_PATHS" in msg:
        err.update(kind="denied_path", hint="Writing there is not allowed from this server (SWMCP_DENY_PATHS). "
                   "Write to a scratch folder instead.")
        return err
    if exc_type == "UpgradeRefused":
        err.update(kind="old_format", hint="The file was made in an older SolidWorks; saving it here means that version can never "
                   "open it again. Do not save: read it, or work on a copy (copy_to_scratch). Only if the user said the files may be "
                   "upgraded: save_verified(d, upgrade=True), or `with allow_upgrade():` around a direct save.")
        return err
    # 2b. dialog refusal from quiet()
    if "refusing to continue" in low or "open dialog" in low:
        err.update(kind="dialog_open", hint="A modal SolidWorks dialog is open (title in the message). "
                   "Report it; do not click blindly. Notification balloons are no longer counted.")
        return err
    # 3. not found by a helper (LookupError carries the closest names already)
    if exc_type in ("LookupError", "KeyError") and ("closest" in low or "not found" in low):
        err.update(kind="not_found", hint=msg[:400])
        return err
    # 3b. two files with one title cannot be open together
    if "swFileWithSameTitleAlreadyOpen" in msg or "error 65536" in msg:
        err.update(kind="same_title_open", hint="SolidWorks holds one document per file name, whatever the folder, "
                   "also one an open assembly loaded. docs() lists them. Close it if a script opened it "
                   "(close_own(), or the assembly that loaded it), never the user's; or open a copy under another "
                   "file name.")
        return err
    # 4. wrong API name
    m = re.search(r"'(?:<win32com\.gen_py\.[^']*?\.)?(\w+)(?: instance at 0x[0-9a-f]+>)?' object has no attribute '(\w+)'", msg)
    if exc_type == "AttributeError" and m:
        owner, name = m.group(1), m.group(2)
        if owner == "NoneType":
            err.update(kind="none_result", hint=f"The object before .{name} is None: an API call returned "
                       "nothing (name, selection, configuration or document not found, or the component is "
                       "suppressed / lightweight), or a create call was refused. Print it before use. "
                       "feature(d, name) returns None when the name is not in the tree (also when it went with "
                       "a deleted parent): test it, names are in [f.Name for f in features(d, sub=True)]. "
                       "comp() and dim() raise with the closest names.")
        elif owner == "tuple":
            err.update(kind="tuple_result", hint="This call returned a tuple (value, then out-parameters), not "
                       "an object: unpack it, r = ...; obj = r[0]. GetBodies3 -> bodies(comp); ActivateDoc3 -> "
                       "activate(title); OpenDoc6 -> open_doc(path); ClosestDistance -> clearance().")
        elif owner == "dict":
            err.update(kind="script_error", hint=f"A dict has no .{name}: helpers return plain dicts, not API "
                       "objects. dim(d, name) gives r['value_mm'] or r['value_deg'] (mm and degrees, not SI) and "
                       "changes with set_dim(d, name, value_mm=...); for another helper print the dict's keys.")
        elif owner in ("str", "bool", "int", "float", "list"):
            err.update(kind="script_error", hint=f"A {owner} has no .{name}: the previous call already "
                       "returned a plain value.")
        else:
            fix = NAME_FIXES.get(name)
            near = []
            if members:
                try:
                    near = difflib.get_close_matches(name, members(owner) or [], n=4, cutoff=0.6)
                except Exception:  # noqa: BLE001
                    near = []
            hint = f"{owner} has no member '{name}'."
            if fix:
                hint += " " + fix + "."
            if near:
                hint += " Closest names on " + owner + ": " + ", ".join(near) + "."
            if not fix and not near:
                hint += f" Check the name with sw_api_lookup('', '{name}') (searches every interface)."
            err.update(kind="wrong_api_name", hint=hint, signature=sig_for([name]) if not fix else None)
        return err
    if exc_type == "AttributeError" and "Interface inconnue" in msg:
        name = re.search(r":\s*(\w+)", msg)
        fix = NAME_FIXES.get(name.group(1)) if name else None
        err.update(kind="wrong_api_name", hint=(fix or "Unknown interface name") +
                   "; list names with sw_api_lookup('', 'part_of_name').")
        return err
    # 5. cast failures
    if "ne supporte pas" in msg or "does not support" in low and "interface" in low:
        iface = re.search(r"(I\w+)", msg.split("supporte pas")[-1]) if "supporte pas" in msg else None
        iface = iface.group(1) if iface else "that interface"
        hint = f"The object is not a {iface}."
        if iface == "IMate2":
            hint += (" Mate groups also hold folders and InPlace mates; mates(asm) now skips folders and "
                     "lists InPlace mates with type 'inplace'.")
        elif iface == "IEntity":
            hint += " Only faces, edges, vertices (and sketch entities) are entities; a feature selects with Select2."
        else:
            hint += " Check what it is first: print(type(x)) or for a feature ftype(f)."
        err.update(kind="cast_failed", hint=hint)
        return err
    # 6. late-bound object: a method read as a value
    if exc_type == "TypeError" and re.search(r"'(str|bool|int|float|tuple)' object is not callable", msg):
        err.update(kind="late_bound", hint="The object was not cast, so a no-argument method was read as a "
                   "value. Cast it first (cast(x, 'IFeature')) or use the helpers (features, ftype, comp). "
                   "Most returns are now cast automatically; this one came from an API without a fixed type "
                   "(e.g. GetSpecificFeature2, GetDefinition, GetSelectedObject6).")
        return err
    if "member not found" in low or "-2147352573" in full:
        if "dynamic.py" in tb:
            err.update(kind="late_bound", hint="The object was not cast (late-bound): cast(x, 'IFeature') "
                       "or the right interface first, then call the method.")
        else:
            err.update(kind="member_not_found", hint="Member not found: the object has a different interface "
                       "than the call expects (cast it), or the member is a property (no parentheses).")
        return err
    # 7. COM argument errors: attach the signature
    if "type mismatch" in low or "-2147352571" in full or "parameter not optional" in low \
            or "-2147352561" in full or "invalid number of parameters" in low or "-2147352562" in full:
        if "__setattr__" in tb and re.search(r"\.Name\s*=", src or ""):
            err.update(kind="type_mismatch", hint="Setting .Name failed. On a mate or feature object returned by "
                       "a create call this fails; take the feature from the tree and use rename(doc, "
                       "feature_or_name, new_name), which also checks the name is free.")
            return err
        names = _called_methods(src)
        sig = sig_for(names)
        hint = ("Arguments do not match the installed signature. ByRef rule: 'out' params are not passed, "
                "'inout' params must be passed (e.g. 0); both come back in a tuple.")
        if names:
            hint += f" Method on the failing line: {names[0]}."
        if sig:
            hint += " Signature attached."
        err.update(kind="type_mismatch", hint=hint, signature=sig)
        return err
    # 7b. wrong argument count on a generated wrapper method (early binding checks it in Python)
    m = re.search(r"\b(I[A-Z]\w*)\.(\w+)\(\) (?:takes|missing) ", msg)
    if exc_type == "TypeError" and m:
        sig = sig_for([m.group(2)])
        err.update(kind="wrong_arguments", signature=sig,
                   hint=f"{m.group(1)}.{m.group(2)} got the wrong number of arguments. 'out' params are not "
                        "passed (they come back in a tuple); 'inout' params are passed."
                        + (" Signature attached." if sig else
                           f" sw_api_lookup('{m.group(1)}', '{m.group(2)}') gives the signature."))
        return err
    if "read-only property" in low:
        err.update(kind="read_only", hint="That property is read-only: look for a Set... method "
                   "(sw_api_lookup(interface, 'Set')).")
        return err
    if "-2147417851" in full or "server threw an exception" in low or "-2147352567" in full \
            or "exception occurred" in low:
        names = _called_methods(src)
        err.update(kind="com_exception", hint="SolidWorks refused the call: invalid geometry or selection, a "
                   "dimension/feature dialog, or wrong argument values. Check sw.dialogs in this result and "
                   "the argument units (metres, radians).", signature=sig_for(names))
        return err
    # 8. None used as a value
    if exc_type == "TypeError" and re.search(r"'NoneType' object is not (iterable|subscriptable)", msg):
        err.update(kind="none_result", hint="An API call returned None where a list or tuple was expected "
                   "(nothing found, nothing selected, suppressed component). Print it and handle None: "
                   "for x in (r or ()).")
        return err
    if exc_type == "TypeError" and "does not support enumeration" in msg:
        err.update(kind="script_error", hint="A single COM object is not a list: the call returned one object "
                   "(or needs a cast); wrap it, or use the helper that returns a list.")
        return err
    # 9. environment
    if exc_type in ("ModuleNotFoundError", "ImportError"):
        mod = re.search(r"No module named '([\w.]+)'", msg)
        mod = mod.group(1) if mod else "?"
        err.update(kind="module_missing", hint=f"'{mod}' is not installed in the server's venv. Use math and "
                   "lists, or install it in sw2025/.venv (install.bat installs numpy).")
        return err
    if exc_type == "NameError":
        nm = re.search(r"name '(\w+)' is not defined", msg)
        nm = nm.group(1) if nm else "?"
        hint = f"'{nm}' is not defined. Each sw_run_script call starts with a fresh namespace: keep objects " \
               f"in state (state['{nm}'] = ...) between calls, or fetch them again."
        if nm in ("np", "numpy"):
            hint = "numpy is not imported (import numpy as np) and may not be installed."
        err.update(kind="name_error", hint=hint)
        return err
    if exc_type in ("SyntaxError", "IndentationError"):
        err.update(kind="syntax_error", hint="Fix the syntax at the given line; nothing ran.")
        return err
    if exc_type == "FileNotFoundError":
        err.update(kind="file_not_found", hint="Check the path (raw string r'...', exact case of the folder).")
        return err
    # 10. plain script bugs
    helper = helper_for_line(src)
    err["hint"] = "Script bug at the given line." + (f" A helper does this: {helper}." if helper else "")
    return err


# ---------------------------------------------------------------- envelope
def envelope(ok, stdout="", error=None, state="done", job_id=None, elapsed_s=None, data=None,
             sw=None, notes=None, output_file=None, truncated=False):
    """The one result shape of sw_run_script / sw_job_result / sw_tree.
    ok: the script ran to the end without an exception.
    state: done | running (call sw_job_result(job_id)) | queued | unknown_job."""
    r = {"ok": bool(ok), "state": state}
    if job_id is not None:
        r["job_id"] = job_id
    if elapsed_s is not None:
        r["elapsed_s"] = round(float(elapsed_s), 1)
    r["stdout"] = stdout or ""
    if truncated:
        r["truncated"] = True
    if output_file:
        r["output_file"] = output_file
    if data is not None:
        r["data"] = data
    if error:
        r["error"] = error
    if sw:
        r["sw"] = sw
    if notes:
        r["notes"] = notes
    return r


def render_text(env):
    """Plain-text form (raw=True), close to the old output, for older callers."""
    parts = []
    if env.get("state") == "running":
        parts.append(f"[job {env.get('job_id')}] still running after {env.get('elapsed_s')} s: "
                     f"call sw_job_result({env.get('job_id')}).")
    if env.get("stdout"):
        parts.append(env["stdout"].rstrip("\n"))
    if env.get("data") is not None:
        parts.append(json.dumps(env["data"], ensure_ascii=False, default=str))
    e = env.get("error")
    if e:
        parts.append("--- ERREUR ---")
        parts.append(f"{e.get('type')}: {e.get('message')}" + (f" (line {e['line']})" if e.get("line") else ""))
        if e.get("hint"):
            parts.append("hint: " + e["hint"])
        if e.get("signature"):
            parts.append("signature:\n" + e["signature"])
        if e.get("traceback"):
            parts.append(e["traceback"])
    if env.get("output_file"):
        parts.append(f"(full output: {env['output_file']})")
    return "\n".join(parts) or "(script terminé, aucune sortie)"


# ---------------------------------------------------------------- dialogs
IGNORED_WINDOW_CLASSES = {
    "Internet Explorer_Hidden", "IME", "MSCTFIME UI", "tooltips_class32",
    "swBalloonTip", "swWelcomeScreen", "SysShadow", "#32774",  # notification balloons, welcome screen, shadows
}


def classify_windows(windows, main_hwnd, main_enabled):
    """windows: [{hwnd, cls, title, owner}] = visible top-level windows of the
    SolidWorks process. Returns the dialogs: [{hwnd, class, title, modal}].
    A window counts when it is a standard dialog (#32770) or owned by the main frame,
    and is not a known notification class. `modal` = the main frame is disabled, i.e.
    SolidWorks waits for a click and the next API call may hang."""
    out = []
    for w in windows:
        if w["hwnd"] == main_hwnd or w.get("cls") in IGNORED_WINDOW_CLASSES:
            continue
        if w.get("cls") == "#32770" or w.get("owner") == main_hwnd:
            out.append({"hwnd": w["hwnd"], "class": w.get("cls"), "title": w.get("title") or "",
                        "modal": not main_enabled})
    return out


# ---------------------------------------------------------------- tree summary
def tree_summary(tree, list_limit=40):
    """Short form of the sw_tree dict: counts, and only what needs attention
    (errors, suppressed / under- or over-defined components, mates in error)."""
    s = {"document": tree.get("document"), "erreurs": tree.get("erreurs", [])[:list_limit]}
    refs = tree.get("references_externes")
    if isinstance(refs, list):
        s["references_externes"] = len(refs)
        broken = [r for r in refs if r.get("statut") in (0, 5)]
        if broken:
            s["references_cassees"] = broken[:list_limit]
    comps = tree.get("composants")
    if comps is not None:
        s["nb_composants"] = tree.get("nb_composants", len(comps))
        by_state, by_cons = {}, {}
        for c in comps:
            by_state[c.get("etat")] = by_state.get(c.get("etat"), 0) + 1
            by_cons[c.get("contrainte")] = by_cons.get(c.get("contrainte"), 0) + 1
        s["etats"] = by_state
        s["contraintes_composants"] = by_cons
        s["a_voir"] = [{k: c.get(k) for k in ("nom", "etat", "contrainte", "fixe", "flexible")}
                       for c in comps if c.get("contrainte") not in ("totalement contraint",)
                       and not c.get("fixe")][:list_limit]
    mates = tree.get("contraintes")
    if mates is not None:
        s["nb_contraintes"] = len(mates)
        s["contraintes_en_erreur"] = [m for m in mates if m.get("erreur")][:list_limit]
        s["contraintes_supprimees"] = sum(1 for m in mates if m.get("supprimee"))
    feats = tree.get("fonctions")
    if feats is not None:
        s["nb_fonctions"] = len(feats)
        s["fonctions_en_erreur"] = [f for f in feats if f.get("erreur")][:list_limit]
        s["fonctions_supprimees"] = sum(1 for f in feats if f.get("supprimee"))
    if "feuilles" in tree:
        s["feuilles"] = [{"feuille": f.get("feuille"), "vues": len(f.get("vues", []))} for f in tree["feuilles"]]
    return s


# ---------------------------------------------------------------- ping
def ping_next(running, busy=None, dialogs=None, error_kind=None):
    """The single next step a ping result recommends."""
    if busy:
        return "busy_wait", f"call sw_job_result({busy['job_id']}) (job '{busy['label']}', {busy['age_s']} s)"
    if error_kind == "sw_gone" or not running:
        return "sw_not_running", ("SolidWorks is not answering COM. Stop and report; the orchestrator or a person "
                                  "restarts it. Never start a second copy while SLDWORKS.exe exists.")
    if dialogs and any(d.get("modal") for d in dialogs):
        return "dialog_open", "a modal dialog waits for a click: report its title, do not click blindly"
    return "ok", "ready"
