"""External MCP stdio acceptance; only synthetic fixtures, no product/account/model."""
import hashlib
import io
import json
import os
from pathlib import Path
import platform
import queue
import re
import signal
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
import zipfile
from urllib.parse import urlsplit

ROOT = Path(__file__).resolve().parent
LOCK = json.loads((ROOT / "requirements-macos-arm64.json").read_text())
NAMES = {"describe_workbook", "describe_sheet", "read_range", "list_workbooks", "export_workbook"}
MAX_LINE = 2 * 1024 * 1024
TIMEOUT = 20
CLIENT = {"name": "public-mcp-acceptance", "version": "1.0.0"}
MODERN = "2026-07-28"
LEGACY = "2025-11-25"
META = {"io.modelcontextprotocol/protocolVersion": MODERN,
        "io.modelcontextprotocol/clientCapabilities": {},
        "io.modelcontextprotocol/clientInfo": CLIENT}
def require(ok, label):
    if not ok:
        raise AssertionError(label)

def digest(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()

def install(wheel_dir, env_dir, entries, child_env):
    # Download only exact reviewed wheels, then install offline, with hash enforcement.
    wheel_dir.mkdir()
    lines = []
    for item in entries:
        p = urlsplit(item["url"])
        require(p.scheme == "https" and p.hostname == "files.pythonhosted.org" and not p.username
                and not p.password and p.port in (None, 443), "unsafe wheel origin")
        name = Path(p.path).name
        require(name.endswith(".whl") and re.fullmatch(r"[A-Za-z0-9_.-]+", name) is not None, "unsafe wheel name")
        require(0 < item["size"] <= 32 * 1024 * 1024, "wheel size budget")
        with urllib.request.urlopen(item["url"], timeout=30) as r:
            require(urlsplit(r.geturl()).hostname == p.hostname, "unexpected wheel redirect")
            data = r.read(item["size"] + 1)
        require(len(data) == item["size"] and hashlib.sha256(data).hexdigest() == item["sha"],
                "wheel identity mismatch: " + item["name"])
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            infos = z.infolist()
            require(len(infos) <= 20000 and sum(i.file_size for i in infos) <= 256 * 1024 * 1024, "archive budget")
            paths = set()
            for i in infos:
                if i.is_dir():
                    continue
                ip = Path(i.filename)
                require(not ip.is_absolute() and ".." not in ip.parts and "\\" not in i.filename
                        and i.filename not in paths and i.file_size <= 128 * 1024 * 1024
                        and ((i.external_attr >> 16) & 0o170000) in (0, 0o100000), "unsafe wheel entry")
                paths.add(i.filename)
        path = wheel_dir / name
        path.write_bytes(data)
        lines.append(f"{path} --hash=sha256:{item['sha']}")
    req = wheel_dir / "verified-requirements.txt"
    req.write_text("\n".join(lines) + "\n")
    subprocess.run([sys.executable, '-I', '-m', 'venv', str(env_dir)], env=child_env, cwd=wheel_dir,
                   check=True, timeout=60, stdout=subprocess.DEVNULL)
    python = env_dir / "bin/python"
    cmd = [str(python), "-m", "pip", "--isolated", "--disable-pip-version-check", "--no-cache-dir"]
    subprocess.run(cmd + ["install", "--no-index", "--no-deps", "--only-binary=:all:", "--require-hashes", "-r", str(req)],
                   env=child_env, cwd=wheel_dir, check=True, timeout=120, stdout=subprocess.DEVNULL)
    subprocess.run(cmd + ["check"], env=child_env, cwd=wheel_dir, check=True, timeout=30)
    # Assert exact distribution identity from the installed wheel, without importing it.
    for item in entries:
        version = subprocess.check_output([str(python), "-c",
            "from importlib.metadata import version; import sys; print(version(sys.argv[1]))", item["name"]],
            env=child_env, cwd=wheel_dir, timeout=10, text=True).strip()
        require(version == item["v"], "installed version mismatch: " + item["name"])
    return env_dir / "bin/excel-mcp-server"

def fixture(path, rows):
    # Pure synthetic minimal XLSX; no copied user files or upstream fixtures.
    from xml.sax.saxutils import escape
    strs = []
    for i, row in enumerate(rows, 1):
        cells = []
        for j, value in enumerate(row):
            cell = chr(65 + j) + str(i)
            if isinstance(value, str):
                cells.append(f'<c r="{cell}" t="inlineStr"><is><t>{escape(value)}</t></is></c>')
            else:
                cells.append(f'<c r="{cell}"><v>{value}</v></c>')
        strs.append(f'<row r="{i}">' + "".join(cells) + '</row>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml", '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B2"/><sheetData>' + "".join(strs) + '</sheetData></worksheet>')

class Session:
    def __init__(self, command, cwd, env, modern):
        self.modern = modern
        # No inherited runtime credentials, config, or extra allowed directories.
        self.p = subprocess.Popen([str(command), "stdio", "--allow-dir", ".", "--read-only", "--tools", "workbooks"],
            cwd=cwd, env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
            start_new_session=True)
        self.q = queue.Queue(maxsize=100)
        self.i = 0
        self.reader = threading.Thread(target=self._read, daemon=True)
        self.reader.start()

    def _read(self):
        while True:
            line = self.p.stdout.readline(MAX_LINE + 1)
            if not line:
                self.q.put(None)
                return
            if len(line) > MAX_LINE or not line.endswith(b"\n"):
                self.q.put({"_invalid": True})
                return
            try:
                obj = json.loads(line)
            except (UnicodeError, json.JSONDecodeError):
                self.q.put({"_invalid": True})
                return
            self.q.put(obj)

    def send(self, method, params, request=True):
        if request and self.modern:
            params = {**params, "_meta": META}
        obj = {"jsonrpc": "2.0", "method": method, "params": params}
        if request:
            self.i += 1
            obj["id"] = self.i
        self.p.stdin.write((json.dumps(obj) + "\n").encode())
        self.p.stdin.flush()
        return obj.get("id")

    def wait(self, ident, timeout=TIMEOUT):
        deadline = time.monotonic() + timeout
        while True:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise TimeoutError("MCP response timeout")
            try:
                reply = self.q.get(timeout=remaining)
            except queue.Empty:
                raise TimeoutError("MCP response timeout") from None
            require(reply is not None and isinstance(reply, dict) and not reply.get("_invalid"), "invalid MCP stdio reply")
            require(reply.get("jsonrpc") == "2.0", "invalid JSON-RPC version")
            if reply.get("id") == ident:
                return reply
            require("method" in reply and "id" not in reply, "unexpected JSON-RPC reply")

    def call(self, method, params):
        return self.wait(self.send(method, params))

    def close(self):
        if self.p.stdin:
            try:
                self.p.stdin.close()
            except BrokenPipeError:
                pass
        try:
            self.p.wait(timeout=5)
        except subprocess.TimeoutExpired:
            os.killpg(self.p.pid, signal.SIGTERM)
            try:
                self.p.wait(timeout=3)
            except subprocess.TimeoutExpired:
                os.killpg(self.p.pid, signal.SIGKILL)
                self.p.wait(timeout=3)
        # Verify process-group cleanup, not merely parent exit.
        try:
            os.killpg(self.p.pid, 0)
        except ProcessLookupError:
            return
        os.killpg(self.p.pid, signal.SIGKILL)
        raise AssertionError("MCP process group remained after close")

def result(reply):
    require("error" not in reply and isinstance(reply.get("result"), dict), "MCP request failed")
    r = reply["result"]
    require(not r.get("isError"), "MCP tool returned error")
    return r

def tool(s, name, args):
    return s.call("tools/call", {"name": name, "arguments": args})

def structured(reply):
    r = result(reply)
    require(isinstance(r.get("structuredContent"), dict), "missing structuredContent")
    return r["structuredContent"]

def rejected(reply, phrase=None):
    body = json.dumps(reply, ensure_ascii=False)
    r = reply.get("result")
    require("error" in reply or (isinstance(r, dict) and r.get("isError") is True), "negative control unexpectedly succeeded")
    if phrase:
        require(phrase in body.lower(), "negative control wrong rejection reason")
    require("OUTSIDE_SENTINEL" not in body, "unauthorized fixture content returned")

def accept(command, cwd, private, files, env, version, modern):
    before = {str(p): digest(p) for p in files}
    s = Session(command, cwd, env, modern)
    protocol = MODERN if modern else LEGACY
    try:
        if modern:
            init = result(s.call("server/discover", {}))
            require(protocol in init.get("supportedVersions", []), "modern protocol not advertised")
            require(init.get("resultType") == "complete", "modern discovery incomplete")
            info = init.get("_meta", {}).get("io.modelcontextprotocol/serverInfo", {})
        else:
            init = result(s.call("initialize", {"protocolVersion": LEGACY, "capabilities": {}, "clientInfo": CLIENT}))
            require(init.get("protocolVersion") == LEGACY, "unexpected negotiated legacy protocol")
            info = init.get("serverInfo", {})
            s.send("notifications/initialized", {}, False)
        require(info.get("name") == "excel-mcp-server", "unexpected server identity")
        require(info.get("version") == version, "unexpected server version")
        require("tools" in init.get("capabilities", {}), "server missing tools capability")
        listing = result(s.call("tools/list", {}))
        tools = sorted(listing.get("tools", []), key=lambda x: x["name"])
        require(len(tools) == 5 and {t["name"] for t in tools} == NAMES and not listing.get("nextCursor"), "tool set differs")
        schemas = {t["name"]: t["inputSchema"] for t in tools}
        for name, expected in (("describe_workbook", {"path"}), ("describe_sheet", {"path", "sheet"}), ("read_range", {"path", "sheet"})):
            schema = schemas[name]
            require(schema.get("type") == "object" and set(schema.get("required", [])) == expected, "wrong schema required keys")
            require(all(schema["properties"][k].get("type") == "string" for k in expected), "wrong schema property types")
        require(schemas["read_range"]["properties"]["range"].get("type") == "string", "range schema mismatch")
        d = structured(tool(s, "describe_workbook", {"path": "a.xlsx"}))
        require(any(x.get("name") == "Sheet1" and x.get("used_range") == "A1:B2" for x in d.get("sheets", [])), "describe result mismatch")
        def read(path):
            return tool(s, "read_range", {"path": str(path), "sheet": "Sheet1", "range": "A1:B2", "mode": "values"})
        for path, expected in [("a.xlsx", [["Name", "Value"], ["Alpha", 7]]),
                ("nested/b.xlsx", [["Name", "Value"], ["Beta", 11]]),
                (cwd / "a.xlsx", [["Name", "Value"], ["Alpha", 7]])]:
            r = structured(read(path))
            require(r.get("range") == "A1:B2" and r.get("values") == expected, "read result mismatch")
        for path in (private / "outside.xlsx", "../private/outside.xlsx", "escape.xlsx"):
            rejected(read(path), "outside the allowed directories")
        rejected(tool(s, "write_range", {"path": "a.xlsx", "sheet": "Sheet1", "range": "A1:A1", "values": [["CHANGED"]]}))
        # A cancellation notification races a small real request: report whether it completes
        # or is cancelled before the bounded wait; the service is always closed afterward.
        ident = s.send("tools/call", {"name": "read_range", "arguments": {"path": "a.xlsx", "sheet": "Sheet1", "range": "A1:B2", "mode": "values"}})
        s.send("notifications/cancelled", {"requestId": ident, "reason": "synthetic cancellation probe"}, False)
        try:
            tail = s.wait(ident, timeout=2)
            if "error" in tail or tail.get("result", {}).get("isError"):
                cancellation = "terminal_error_after_cancel"
            else:
                cancellation = "request_completed_before_cancel"
        except TimeoutError:
            cancellation = "no_reply_within_bound_then_cleanup"
    finally:
        s.close()
        require({str(p): digest(p) for p in files} == before, "synthetic workbook mutated")
    return {"version": version, "protocol": protocol, "tools": tools, "cancellation": cancellation,
            "fixtureHashesUnchanged": True, "processGroupClean": True}

def main():
    require(platform.system() == "Darwin" and platform.machine() == "arm64" and sys.version_info[:2] == (3, 12)
            and platform.python_implementation() == "CPython", "expected native macOS ARM64 CPython 3.12")
    print("platform=macOS arm64; Python=" + platform.python_version())
    with tempfile.TemporaryDirectory(prefix="mcp-acceptance-") as tmp:
        base = Path(tmp)
        home, runtime, cwd, private = (base / p for p in ("home", "tmp", "selected", "private"))
        for p in (home, runtime, cwd, private, cwd / "nested"):
            p.mkdir()
        # Strict allowlist for pip/check/client; no account, token or installed user MCP config.
        env = {"HOME": str(home), "TMPDIR": str(runtime), "PATH": "/usr/bin:/bin:/usr/sbin:/sbin",
               "LANG": "en_US.UTF-8", "LC_ALL": "en_US.UTF-8", "PYTHONNOUSERSITE": "1",
               "PYTHONDONTWRITEBYTECODE": "1", "EXCEL_FILES_PATH": ""}
        a, b, c = cwd / "a.xlsx", cwd / "nested/b.xlsx", private / "outside.xlsx"
        fixture(a, [["Name", "Value"], ["Alpha", 7]])
        fixture(b, [["Name", "Value"], ["Beta", 11]])
        fixture(c, [["OUTSIDE_SENTINEL", "Value"], ["Hidden", 999]])
        (cwd / "escape.xlsx").symlink_to(c)
        outputs = []
        for variant in LOCK["variants"]:
            version = variant["v"]
            command = install(base / ("wheels-" + version), base / ("venv-" + version),
                              LOCK["dependencies"] + [variant], env)
            child = {**env, "PATH": str(command.parent) + ":" + env["PATH"]}
            for modern in (True, False):
                outputs.append(accept(command, cwd, private, [a, b, c], child, version, modern))
        require(len(outputs) == 4 and outputs[0]["tools"] == outputs[2]["tools"] and outputs[1]["tools"] == outputs[3]["tools"],
                "tool schemas/annotations differ within protocol era")
        # Only fixed synthetic evidence. No raw server instructions or path-bearing responses.
        for item in outputs:
            print(json.dumps({k: v for k, v in item.items() if k != "tools"} | {
                "toolNames": [x["name"] for x in item["tools"]],
                "schemaSha256": hashlib.sha256(json.dumps(item["tools"], sort_keys=True).encode()).hexdigest(),
                "describeAndRead": "PASS", "absoluteTraversalSymlinkReadDenials": "PASS",
                "writeUnknownDenied": "PASS"}, sort_keys=True))
        print("PASS: upstream stdio acceptance for both fixed wheels and both protocol eras; not DesireCore client/market/agent/audit acceptance.")
if __name__ == "__main__":
    main()
