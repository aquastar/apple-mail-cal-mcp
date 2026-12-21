#!/usr/bin/env python3
"""
Apple Mail MCP server: stdio protocol shell.

All mail logic lives in mailtools.py next to this file. When mailtools.py
changes on disk, it is reloaded before the next request, so updates take
effect without restarting Claude. Zero dependencies, Python 3.7+.
"""
import importlib
import json
import os
import sys
import traceback

sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import mailtools  # noqa: E402

TOOLS_PATH = os.path.join(HERE, "mailtools.py")
_state = {"mtime": os.path.getmtime(TOOLS_PATH), "reload_error": None}


def log(*a):
    print("[apple-mail]", *a, file=sys.stderr, flush=True)


def send(obj):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def tool_names():
    return json.dumps([{k: v for k, v in t.items() if k != "fn"} for t in mailtools.TOOLS], sort_keys=True)


def maybe_reload():
    global mailtools
    try:
        m = os.path.getmtime(TOOLS_PATH)
    except OSError:
        return
    if m == _state["mtime"]:
        return
    _state["mtime"] = m
    before = tool_names()
    old_db = getattr(mailtools, "_db", None)
    try:
        mailtools = importlib.reload(mailtools)
        _state["reload_error"] = None
        log("reloaded mailtools.py, version", getattr(mailtools, "SERVER_VERSION", "?"))
        if old_db is not None and old_db is not getattr(mailtools, "_db", None):
            try:
                old_db.close()
            except Exception:
                pass
    except Exception:
        _state["reload_error"] = traceback.format_exc(limit=3)
        log("reload failed, keeping previous code:\n" + _state["reload_error"])
        return
    if tool_names() != before:
        send({"jsonrpc": "2.0", "method": "notifications/tools/list_changed"})


def handle(req):
    method = req.get("method")
    rid = req.get("id")
    if method == "initialize":
        pv = (req.get("params") or {}).get("protocolVersion") or "2024-11-05"
        return {"protocolVersion": pv, "capabilities": {"tools": {"listChanged": True}},
                "serverInfo": {"name": mailtools.SERVER_NAME, "version": mailtools.SERVER_VERSION},
                "instructions": ("Apple Mail on the user's Mac. Search first (mail_search returns "
                                 "compact lines), then mail_read only the ids you need. "
                                 "mail_draft never sends; the user presses Send.")}
    if method == "ping":
        return {}
    maybe_reload()
    if method == "tools/list":
        return {"tools": [{k: v for k, v in t.items() if k != "fn"} for t in mailtools.TOOLS]}
    if method == "tools/call":
        p = req.get("params") or {}
        t = {x["name"]: x for x in mailtools.TOOLS}.get(p.get("name"))
        if not t:
            return {"content": [{"type": "text", "text": "Unknown tool %s" % p.get("name")}], "isError": True}
        try:
            text = t["fn"](p.get("arguments") or {})
            if _state["reload_error"]:
                text += "\n\n[note: latest mailtools.py failed to load, ran previous version]\n" + _state["reload_error"]
            return {"content": [{"type": "text", "text": text}], "isError": False}
        except Exception as e:
            log(traceback.format_exc())
            return {"content": [{"type": "text", "text": "Error: %s" % e}], "isError": True}
    if rid is None:
        return None
    raise LookupError(method)


def main():
    log("started; tools v%s" % mailtools.SERVER_VERSION)
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except ValueError:
            send({"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "Parse error"}})
            continue
        rid = req.get("id")
        try:
            result = handle(req)
            if rid is not None and result is not None:
                send({"jsonrpc": "2.0", "id": rid, "result": result})
        except LookupError:
            send({"jsonrpc": "2.0", "id": rid, "error": {"code": -32601, "message": "Method not found"}})
        except Exception as e:
            log(traceback.format_exc())
            if rid is not None:
                send({"jsonrpc": "2.0", "id": rid, "error": {"code": -32603, "message": str(e)}})


if __name__ == "__main__":
    main()
