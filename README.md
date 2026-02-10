# NVLink Bridge

JV-Link / NV-Link COM Bridge — TCP proxy for 64-bit Python to access 32-bit JRA-VAN & NAR COM APIs.

## What is this?

JRA-VAN DataLab (JV-Link) and NAR DataLab (NV-Link) provide horse racing data through 32-bit COM APIs. This bridge allows 64-bit Python applications to access these APIs over TCP.

```
64-bit Python app  ──TCP──▶  nvlink_bridge.exe (32-bit)  ──COM──▶  JV-Link / NV-Link
```

## Quick Start

### Download

Download `nvlink_bridge.exe` from [Releases](https://github.com/miyamamoto/nvlink-bridge/releases).

### Prerequisites

- Windows 10/11
- [JRA-VAN DataLab](https://jra-van.jp/dlb/) installed (for JRA data)
- [地方競馬DATA](https://www.keiba-data.net/) / UmaConn installed (for NAR data)
- Service keys configured in the respective applications

### Run

```bash
# Start bridge on TCP port 8901
nvlink_bridge.exe --tcp 8901
```

### Connect from Python (64-bit)

```python
import socket
import json

s = socket.socket()
s.connect(('127.0.0.1', 8901))
f = s.makefile('rw')

# Read ready message
ready = json.loads(f.readline())
print(ready)  # {"status": "ready", "version": "1.0.0", ...}

# Initialize JRA
f.write(json.dumps({"cmd": "init", "type": "jra"}) + "\n")
f.flush()
print(json.loads(f.readline()))  # {"status": "ok", "initResult": 0, ...}

# Open data stream
f.write(json.dumps({
    "cmd": "open",
    "spec": "RACE",
    "date_from": "20260101000000",
    "option": 2
}) + "\n")
f.flush()
print(json.loads(f.readline()))  # {"status": "ok", "code": 0, "readcount": 12, ...}

# Read records
import base64
while True:
    f.write(json.dumps({"cmd": "read"}) + "\n")
    f.flush()
    resp = json.loads(f.readline())
    if resp["code"] <= 0:
        break
    data = base64.b64decode(resp["data"])
    print(data[:80])  # Shift_JIS encoded record

# Cleanup
f.write(json.dumps({"cmd": "quit"}) + "\n")
f.flush()
s.close()
```

## Protocol

JSON-over-newline. Each request and response is a single JSON line.

### Commands

| Command | Description | Key Parameters |
|---------|-------------|---------------|
| `init` | Initialize COM | `type` ("jra" or "nar"), `sid` (optional, default "UNKNOWN") |
| `open` | Open data stream | `spec`, `date_from`, `option` |
| `read` | Read one record | - |
| `gets` | Read one record (NVGets) | - |
| `status` | Get download status | - |
| `skip` | Skip current file | - |
| `close` | Close data stream | - |
| `filedelete` | Delete processed file | `filename` |
| `rtopen` | Open realtime stream | `dataspec`, `key` |
| `quit` | Disconnect | - |

### Response Codes

| Code | Meaning |
|------|---------|
| > 0 | Success (bytes read) |
| 0 | Complete (no more data) |
| -1 | File switch / no data |
| -3 | Downloading |
| -301 | Authentication error |
| -302 | License key expired |
| -303 | License key not set |

## Command Line Options

```
nvlink_bridge.exe --tcp PORT    # TCP mode on specified port
nvlink_bridge.exe               # stdin/stdout mode
nvlink_bridge.exe --debug       # Enable debug logging
nvlink_bridge.exe --version     # Show version
```

## Building from Source

Requires 32-bit Python 3.12+ on Windows:

```bash
pip install pyinstaller pywin32 comtypes
pyinstaller --onefile --name nvlink_bridge --console nvlink_bridge.py
```

Or just push a tag to trigger GitHub Actions build:

```bash
git tag v1.0.0
git push origin v1.0.0
```

## License

MIT
