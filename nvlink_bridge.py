#!/usr/bin/env python
"""JV-Link / NV-Link COM Bridge - TCP socket mode.

A lightweight TCP proxy that allows 64-bit Python applications to access
32-bit JRA-VAN (JV-Link) and NAR (NV-Link) COM APIs.

Runs as a 32-bit Python process, exposing COM operations over TCP/stdin
for 64-bit Python clients.

Usage:
    nvlink_bridge.exe --tcp 8901        # TCP mode (recommended)
    nvlink_bridge.exe                   # stdin/stdout mode

Protocol:
    JSON-over-newline. Each request/response is a single JSON line.

Commands:
    init    - Initialize COM: {"cmd":"init","type":"jra"|"nar"}
    open    - Open data stream: {"cmd":"open","spec":"RACE","date_from":"20260101000000","option":2}
    read    - Read one record: {"cmd":"read"}
    gets    - Read one record (NVGets): {"cmd":"gets"}
    status  - Get status: {"cmd":"status"}
    skip    - Skip current file: {"cmd":"skip"}
    close   - Close stream: {"cmd":"close"}
    quit    - Disconnect: {"cmd":"quit"}

Copyright (c) 2026 Mitsuo Yamamoto
License: MIT
"""

__version__ = "1.1.0"

import json
import socket
import sys
import os
import base64
import time
import traceback
import ctypes
import threading

# COM backend: prefer pywin32 (matches JRA-VAN/NAR official behavior), fallback to comtypes
COM_BACKEND = None

try:
    import win32com.client
    import pythoncom
    COM_BACKEND = "pywin32"
except ImportError:
    pass

if COM_BACKEND is None:
    try:
        import comtypes
        import comtypes.client
        COM_BACKEND = "comtypes"
    except ImportError:
        pass

if COM_BACKEND is None:
    print("ERROR: pywin32 or comtypes required", file=sys.stderr)
    sys.exit(1)

DEBUG_LOG = os.path.join(os.path.expanduser("~"), "nvlink_bridge_debug.txt")
_debug_enabled = False


def debug_log(msg):
    if not _debug_enabled:
        return
    try:
        with open(DEBUG_LOG, "a", encoding="utf-8") as f:
            f.write(f"{time.strftime('%H:%M:%S')}.{int(time.time()*1000)%1000:03d} {msg}\n")
    except Exception:
        pass


class LinkBridge:
    """Bridge between TCP/stdin clients and JV-Link/NV-Link COM objects."""

    # JRA ProgIDs (tried in order)
    JRA_PROGIDS = ["JVDTLab.JVLink"]
    # NAR ProgIDs (tried in order)
    NAR_PROGIDS = ["NVDTLabLib.NVLink", "NVDTLab.NVLink"]

    def __init__(self):
        self.link = None
        self.link_type = ""
        self.initialized = False

    def _create_com(self, progids):
        """Create COM object trying multiple ProgIDs."""
        last_err = None
        for progid in progids:
            try:
                if COM_BACKEND == "pywin32":
                    return win32com.client.Dispatch(progid)
                else:
                    return comtypes.client.CreateObject(progid)
            except Exception as e:
                last_err = e
                continue
        raise last_err or Exception("No COM object created")

    def cmd_init(self, params):
        if self.initialized and self.link:
            try:
                if self.link_type == "jra":
                    self.link.JVClose()
                else:
                    self.link.NVClose()
            except Exception:
                pass
            self.link = None
            self.initialized = False

        self.link_type = params.get("type", "nar")
        sid = params.get("sid", "UNKNOWN")
        progids = self.JRA_PROGIDS if self.link_type == "jra" else self.NAR_PROGIDS

        debug_log(f"Creating {self.link_type} COM ({COM_BACKEND})...")
        t0 = time.time()
        try:
            self.link = self._create_com(progids)
        except Exception as e:
            return {"status": "error", "error": f"CreateObject: {e}"}
        debug_log(f"Created in {time.time()-t0:.3f}s")

        # Set ParentHWnd (required for shell notification icon)
        hwnd = ctypes.windll.user32.GetDesktopWindow()
        try:
            self.link.ParentHWnd = hwnd
        except Exception:
            pass

        # Init
        debug_log(f"Calling {self.link_type}Init(sid={sid})...")
        result = -999
        warning = None
        try:
            result = int(self.link.JVInit(sid) if self.link_type == "jra"
                         else self.link.NVInit(sid))
        except Exception as e:
            warning = str(e)
            # Retry (clears stale shell notification)
            try:
                result = int(self.link.JVInit(sid) if self.link_type == "jra"
                             else self.link.NVInit(sid))
                warning = None
            except Exception:
                pass
        debug_log(f"Init={result}")

        self.initialized = True
        resp = {"status": "ok", "initResult": result, "hwnd": hwnd, "backend": COM_BACKEND}
        if warning:
            resp["warning"] = warning
        if result != 0 and warning is None:
            return {"status": "error", "code": result}
        return resp

    def cmd_open(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}

        spec = params.get("spec", "") or params.get("dataspec", "")
        df = params.get("date_from", "") or params.get("fromtime", "")
        opt = params.get("option", 2)

        debug_log(f"Open spec={spec} df={df} opt={opt}")
        try:
            if COM_BACKEND == "pywin32":
                if self.link_type == "jra":
                    result = self.link.JVOpen(spec, str(df), opt, 0, 0, "")
                else:
                    result = self.link.NVOpen(spec, int(df), opt, 0, 0, "")
            else:
                if self.link_type == "jra":
                    result = self.link.JVOpen(spec, str(df), opt, 0, 0)
                else:
                    result = self.link.NVOpen(spec, str(df), opt, 0, 0)
        except Exception as e:
            return {"status": "error", "error": str(e), "code": -999}

        debug_log(f"Open raw: {result}")
        if isinstance(result, (tuple, list)):
            if len(result) == 4:
                if COM_BACKEND == "pywin32":
                    code, rc, dc, ts = result
                else:
                    rc, dc, ts, code = result
            elif len(result) == 3:
                rc, dc, code = result
                ts = ""
            else:
                code = result[0] if result else -999
                rc, dc, ts = 0, 0, ""
        else:
            code, rc, dc, ts = int(result), 0, 0, ""

        code = int(code)
        debug_log(f"Open={code} rc={rc} dc={dc}")
        return {
            "status": "ok" if code >= -1 else "error",
            "code": code,
            "readcount": int(rc),
            "downloadcount": int(dc),
            "lastfiletimestamp": ts or ""
        }

    def cmd_read(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}

        BUFFER_SIZE = params.get("size", 110000)
        try:
            if COM_BACKEND == "pywin32":
                if self.link_type == "jra":
                    result = self.link.JVRead("", BUFFER_SIZE, "")
                else:
                    result = self.link.NVRead("", BUFFER_SIZE, "")
            else:
                if self.link_type == "jra":
                    result = self.link.JVRead()
                else:
                    result = self.link.NVRead()
            debug_log(f"Read raw len={len(result) if isinstance(result,(tuple,list)) else 'N/A'}")
        except Exception as e:
            debug_log(f"Read exception: {e}")
            return {"status": "error", "error": str(e), "code": -999}

        if isinstance(result, (tuple, list)):
            if len(result) == 4:
                if COM_BACKEND == "pywin32":
                    code, buf, actual_size, fn = result
                else:
                    buf, actual_size, fn, code = result
            elif len(result) == 3:
                buf, fn, code = result
                actual_size = 0
            else:
                return {"status": "error", "error": f"Unexpected Read tuple len={len(result)}"}

            code = int(code) if code is not None else 0

            if code > 0 and buf is not None:
                if isinstance(buf, str):
                    # JV-Link stores Shift_JIS bytes in BSTR; use latin-1 to extract raw bytes
                    try:
                        raw = buf.encode("latin-1")
                    except UnicodeEncodeError:
                        raw = buf.encode("cp932", errors="replace")
                elif isinstance(buf, (bytes, bytearray)):
                    raw = bytes(buf)
                else:
                    raw = str(buf).encode("cp932", errors="replace")
                return {
                    "status": "ok", "code": code,
                    "data": base64.b64encode(raw[:code]).decode(),
                    "filename": fn or "", "size": code
                }

            return {"status": "ok" if code >= -1 else "error", "code": code,
                    "data": None, "filename": fn or "", "size": 0}
        elif isinstance(result, int):
            return {"status": "ok" if result >= -1 else "error", "code": result,
                    "data": None, "filename": "", "size": 0}
        else:
            return {"status": "error", "error": f"Unexpected Read return: {type(result)}"}

    def cmd_gets(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}
        if self.link_type == "jra":
            return self.cmd_read(params)

        sz = params.get("size", 110000)
        try:
            if COM_BACKEND == "pywin32":
                buf = bytearray(sz)
                result = self.link.NVGets(buf, sz, "")
            else:
                result = self.link.NVGets()
        except Exception as e:
            return {"status": "error", "error": str(e), "code": -999}

        if isinstance(result, (tuple, list)):
            code = int(result[-1]) if result else 0
            raw_buf = result[0] if len(result) > 1 else None
            fn = result[-2] if len(result) > 2 else ""
            if isinstance(raw_buf, (bytes, bytearray)) and code > 0:
                return {"status": "ok", "code": code,
                        "data": base64.b64encode(bytes(raw_buf)[:code]).decode(),
                        "filename": fn or "", "size": code}
        elif isinstance(result, int):
            code = result
        else:
            code = 0

        return {"status": "ok" if code >= -1 else "error", "code": code,
                "data": None, "filename": "", "size": 0}

    def cmd_status(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}
        try:
            code = int(self.link.JVStatus() if self.link_type == "jra"
                       else self.link.NVStatus())
            return {"status": "ok", "code": code}
        except Exception as e:
            return {"status": "error", "error": str(e)}

    def cmd_skip(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}
        try:
            if self.link_type == "jra":
                self.link.JVSkip()
            else:
                self.link.NVSkip()
            return {"status": "ok"}
        except Exception as e:
            return {"status": "error", "error": str(e)}

    def cmd_close(self, params):
        if not self.initialized or not self.link:
            return {"status": "ok"}
        try:
            if self.link_type == "jra":
                self.link.JVClose()
            else:
                self.link.NVClose()
        except Exception:
            pass
        return {"status": "ok"}

    def cmd_filedelete(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}
        fn = params.get("filename", "")
        try:
            code = int(self.link.JVFiledelete(fn) if self.link_type == "jra"
                       else self.link.NVFiledelete(fn))
            return {"status": "ok", "code": code}
        except Exception as e:
            return {"status": "error", "error": str(e)}

    def cmd_rtopen(self, params):
        if not self.initialized or not self.link:
            return {"status": "error", "error": "Not initialized"}
        ds = params.get("dataspec", "")
        key = params.get("key", "")
        try:
            code = int(self.link.JVRTOpen(ds, key) if self.link_type == "jra"
                       else self.link.NVRTOpen(ds, key))
            return {"status": "ok" if code >= -1 else "error", "code": code}
        except Exception as e:
            return {"status": "error", "error": str(e), "code": -999}

    def cmd_quit(self, params):
        if self.initialized and self.link:
            try:
                if self.link_type == "jra":
                    self.link.JVClose()
                else:
                    self.link.NVClose()
            except Exception:
                pass
        self.link = None
        self.initialized = False
        return {"status": "ok", "message": "bye"}

    def process_command(self, line):
        try:
            params = json.loads(line)
            cmd = params.get("cmd", "")

            handler = {
                "init": self.cmd_init,
                "open": self.cmd_open,
                "read": self.cmd_read,
                "gets": self.cmd_gets,
                "status": self.cmd_status,
                "skip": self.cmd_skip,
                "close": self.cmd_close,
                "filedelete": self.cmd_filedelete,
                "rtopen": self.cmd_rtopen,
                "quit": self.cmd_quit,
            }.get(cmd)

            if handler is None:
                return json.dumps({"status": "error", "error": f"Unknown command: {cmd}"})

            result = handler(params)
            return json.dumps(result, ensure_ascii=False)
        except Exception as e:
            debug_log(f"Error: {traceback.format_exc()}")
            return json.dumps({"status": "error", "error": str(e)})


def pump_messages():
    """Pump Windows messages to allow COM background operations (e.g., downloads)."""
    if pythoncom is not None:
        pythoncom.PumpWaitingMessages()
    elif win32com is not None:
        try:
            import pythoncom as _pc
            _pc.PumpWaitingMessages()
        except ImportError:
            pass


def run_tcp(port):
    bridge = LinkBridge()
    server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    server.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    server.bind(("127.0.0.1", port))
    server.listen(1)
    debug_log(f"TCP on 127.0.0.1:{port}")

    ready_msg = json.dumps({"status": "ready", "version": __version__, "backend": COM_BACKEND})

    while True:
        # Pump messages while waiting for connections
        server.settimeout(0.5)
        try:
            client, addr = server.accept()
        except socket.timeout:
            pump_messages()
            continue
        except Exception:
            break
        server.settimeout(None)

        debug_log(f"Client: {addr}")
        client.settimeout(0.2)  # Non-blocking for message pump
        rfile = client.makefile("r", encoding="utf-8")
        wfile = client.makefile("w", encoding="utf-8")

        wfile.write(ready_msg + "\n")
        wfile.flush()

        buf = ""
        try:
            while True:
                # Pump Windows messages regularly for COM background ops
                pump_messages()
                try:
                    chunk = client.recv(4096).decode("utf-8")
                    if not chunk:
                        break  # Client disconnected
                    buf += chunk
                    while "\n" in buf:
                        line, buf = buf.split("\n", 1)
                        line = line.strip()
                        if not line:
                            continue
                        resp = bridge.process_command(line)
                        wfile.write(resp + "\n")
                        wfile.flush()
                        if '"quit"' in line:
                            raise StopIteration
                except socket.timeout:
                    continue  # No data yet, pump messages and retry
                except StopIteration:
                    break
        except Exception as e:
            debug_log(f"Client error: {e}")

        try:
            client.close()
        except Exception:
            pass

        if bridge.initialized:
            bridge.cmd_close({})
            bridge.link = None
            bridge.initialized = False


def run_stdin():
    bridge = LinkBridge()
    print(json.dumps({"status": "ready", "version": __version__, "backend": COM_BACKEND}),
          flush=True)

    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        resp = bridge.process_command(line)
        print(resp, flush=True)
        if '"quit"' in line:
            break


def main():
    import argparse
    parser = argparse.ArgumentParser(
        description="JV-Link / NV-Link COM Bridge",
        epilog="Provides TCP/stdin proxy for 64-bit Python to access 32-bit COM APIs."
    )
    parser.add_argument("--tcp", type=int, metavar="PORT",
                        help="Run in TCP mode on specified port (default: stdin/stdout)")
    parser.add_argument("--bind", default="127.0.0.1",
                        help="Bind address for TCP mode (default: 127.0.0.1)")
    parser.add_argument("--debug", action="store_true",
                        help="Enable debug logging to ~/nvlink_bridge_debug.txt")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    args = parser.parse_args()

    global _debug_enabled
    _debug_enabled = args.debug

    if _debug_enabled:
        with open(DEBUG_LOG, "w", encoding="utf-8") as f:
            f.write(f"=== NVLink Bridge v{__version__} started {time.strftime('%Y/%m/%d %H:%M:%S')} ===\n")
        debug_log(f"Python {sys.version} ({8*ctypes.sizeof(ctypes.c_void_p)}-bit)")
        debug_log(f"COM backend: {COM_BACKEND}")

    if args.tcp:
        run_tcp(args.tcp)
    else:
        run_stdin()


if __name__ == "__main__":
    main()
