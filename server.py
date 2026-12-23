"""
Local web server for the PFD / PFMEA / Control Plan generator.

    python server.py            -> http://localhost:8090
    python server.py 8100       -> another port

Serves the website and turns an uploaded, edited workbook into a customer PDF
with Excel on this PC (export_pdf.ps1). Needs Windows with Microsoft Excel.
Other PCs on the network can use http://<this-PC's-IP>:8090.
Uses standard Python; pymupdf (already installed here) joins the per-sheet PDFs.

Running under IIS: the PDF is made by desktop Excel on the PC that runs this file, so
  - Microsoft Excel (desktop, activated) must be installed on that PC;
  - the account that runs this file must be able to start Excel. Best: run "python server.py" as a
    normal Windows user who has opened Excel once (e.g. a scheduled task "At log on" of that user),
    and let IIS forward the site to it (URL Rewrite + Application Request Routing, rewrite to
    http://127.0.0.1:8090/{R:1}). If IIS starts Python itself (HttpPlatformHandler / FastCGI), set the
    application pool's Identity to that user and "Load User Profile" to True.

Saved projects (the "Project file" tab) are kept as JSON files in the "projects" folder next to
this file, so everyone using the site sees the same list:
    GET    /api/projects        -> [{"id", "name", "savedAt", "customer", "partName", ...}]
    GET    /api/projects/<id>   -> {"id", "name", "savedAt", "doc"}
    POST   /api/projects        -> body {"name", "doc"} (+ "id" and "baseSavedAt" to save over one);
                                   409 when someone else saved it after baseSavedAt (unless "force")
    DELETE /api/projects/<id>
Back up the "projects" folder to keep them safe.

POST /api/pdf with the workbook as the body (header X-File-Name) returns the PDF. With the
header "X-Split: 1" it returns JSON instead: {"name", "pdf"} for the whole document plus
"parts": one PDF each for the PFD, the PFMEA and the Control Plan (all its sheets), as
{"name", "pdf"} with the PDF in base64.
"""
import base64
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import uuid
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote, unquote, urlparse

HERE = Path(__file__).resolve().parent
EXPORT_SCRIPT = HERE / "export_pdf.ps1"


def _powershell():
    """The 64-bit PowerShell when Windows is 64-bit, also when this Python (or the IIS application pool
    running it) is 32-bit: a 32-bit PowerShell does not find a 64-bit Excel ("Class not registered")."""
    windir = os.environ.get("SystemRoot") or os.environ.get("windir") or r"C:\Windows"
    for sub in ("Sysnative", "System32"):  # Sysnative = the real System32, seen from a 32-bit process
        exe = os.path.join(windir, sub, "WindowsPowerShell", "v1.0", "powershell.exe")
        if os.path.exists(exe):
            return exe
    return "powershell"


POWERSHELL = _powershell()
PUBLIC = {"/": "index.html", "/index.html": "index.html", "/app.js": "app.js", "/template-data.js": "template-data.js"}
MAX_UPLOAD = 50 * 1024 * 1024
TIMEOUT = 180  # seconds for one export
GROUPS = [("pfd", "PFD"), ("pfmea", "PFMEA"), ("cp", "Control Plan")]
excel_lock = threading.Lock()  # one Excel export at a time
PROJECTS = HERE / "projects"
MAX_PROJECT = 20 * 1024 * 1024
project_lock = threading.Lock()
PROJECT_ID = re.compile(r"^[a-z0-9]{6,32}$")

try:  # joins the per-sheet PDFs; without it Excel exports the workbook in one go
    import pymupdf
except ImportError:
    try:
        import fitz as pymupdf
    except ImportError:
        pymupdf = None


class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=str(HERE), **kw)

    def log_message(self, fmt, *args):
        sys.stderr.write("%s  %s\n" % (self.address_string(), fmt % args))

    # Only the website files are served; the format file and scripts are not.
    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/api/projects" or path.startswith("/api/projects/"):
            return self.projects("GET", path)
        if path not in PUBLIC:
            self.send_error(404)
            return
        self.path = "/" + PUBLIC[path]
        super().do_GET()

    def do_HEAD(self):
        self.do_GET()

    def end_headers(self):
        self.send_header("Cache-Control", "no-store")
        super().end_headers()

    def do_DELETE(self):
        path = urlparse(self.path).path
        if path.startswith("/api/projects/"):
            return self.projects("DELETE", path)
        self.send_error(404)

    def do_POST(self):
        if urlparse(self.path).path == "/api/projects":
            return self.projects("POST", "/api/projects")
        if urlparse(self.path).path != "/api/pdf":
            self.send_error(404)
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        if length <= 0 or length > MAX_UPLOAD:
            return self.fail(400, "Upload an Excel file of up to 50 MB.")
        name = unquote(self.headers.get("X-File-Name", "workbook.xlsx"))
        ext = os.path.splitext(name)[1].lower()
        if ext not in (".xlsx", ".xlsm"):
            return self.fail(400, "Only .xlsx and .xlsm files can be converted.")
        data = self.rfile.read(length)
        if not data.startswith(b"PK"):
            return self.fail(400, "That file is not an Excel workbook.")

        work = Path(tempfile.mkdtemp(prefix="pfd_pdf_"))
        try:
            src = work / ("upload" + ext)
            out = work / "out.pdf"
            pid_file = work / "excel.pid"
            src.write_bytes(data)
            ok, msg = self.export(src, out, pid_file)
            if not ok:
                return self.fail(500, msg)
            pdf = out.read_bytes()
            base = re.sub(r'[\\/:*?"<>|\r\n]+', "-", os.path.splitext(os.path.basename(name))[0]) or "document"
            if self.headers.get("X-Split") == "1":
                b64 = lambda b: base64.b64encode(b).decode("ascii")
                parts = [{"name": f"{base} - {label}.pdf", "pdf": b64(data)} for label, data in self.split(work / "parts", base)]
                body = json.dumps({"name": base + ".pdf", "pdf": b64(pdf), "parts": parts}).encode("utf-8")
                self.send_response(200)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Length", str(len(pdf)))
            self.send_header("X-File-Name", quote(base + ".pdf"))
            self.end_headers()
            self.wfile.write(pdf)
        finally:
            shutil.rmtree(work, ignore_errors=True)

    def export(self, src, out, pid_file):
        if not excel_lock.acquire(timeout=TIMEOUT):
            return False, "Excel is busy with another PDF. Try again in a minute."
        try:
            parts = src.parent / "parts"
            cmd = [POWERSHELL, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(EXPORT_SCRIPT),
                   "-InFile", str(src), "-OutFile", str(out), "-PidFile", str(pid_file)]
            if pymupdf:
                parts.mkdir()
                cmd += ["-PartsDir", str(parts)]
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, timeout=TIMEOUT,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            except subprocess.TimeoutExpired:
                self.stop_excel(pid_file)
                return False, ("Excel did not finish. On the server PC, open Excel and close any message it shows "
                               "(for example the Office privacy notice), then try again.")
            if pymupdf and r.returncode == 0:
                files = sorted(parts.glob("*.pdf"))
                if files:
                    merged = pymupdf.open()
                    for f in files:
                        with pymupdf.open(f) as doc:
                            merged.insert_pdf(doc)
                    merged.save(out, garbage=3, deflate=True)
                    merged.close()
            if r.returncode != 0 or not out.exists():
                self.stop_excel(pid_file)
                err = (r.stderr or r.stdout or "").strip().splitlines()
                return False, "Excel could not convert the file. " + (err[0] if err else "")
            return True, ""
        finally:
            excel_lock.release()

    @staticmethod
    def split(parts_dir, base):
        """The per-sheet PDFs joined per document: [(label, pdf bytes)] for the PFD, PFMEA,
        Control Plan, then any other sheet on its own."""
        lst = parts_dir / "parts.txt"
        if not pymupdf or not lst.exists():
            return []
        docs = {}  # label -> [files], in order
        for line in lst.read_text(encoding="utf-8-sig").splitlines():
            bits = line.strip().split("|", 2)
            if len(bits) < 2:
                continue
            file, group = bits[0], bits[1]
            label = dict(GROUPS).get(group) or re.sub(r'[\\/:*?"<>|]+', "-", bits[2] if len(bits) > 2 else file)
            docs.setdefault(label, []).append(parts_dir / file)
        order = [label for _, label in GROUPS if label in docs] + [l for l in docs if l not in dict(GROUPS).values()]
        out = []
        for label in order:
            merged = pymupdf.open()
            for f in docs[label]:
                with pymupdf.open(f) as d:
                    merged.insert_pdf(d)
            out.append((label, merged.tobytes(garbage=3, deflate=True)))
            merged.close()
        return out

    # ------------------------------------------------------------ saved projects
    def projects(self, method, path):
        pid = path[len("/api/projects/"):] if path.startswith("/api/projects/") else ""
        if pid and not PROJECT_ID.match(pid):
            return self.send_json(404, {"error": "No such project."})
        try:
            if method == "GET" and not pid:
                return self.send_json(200, self.project_list())
            if method == "GET":
                f = PROJECTS / (pid + ".json")
                if not f.exists():
                    return self.send_json(404, {"error": "This project is no longer on the server."})
                return self.send_json(200, json.loads(f.read_text(encoding="utf-8")))
            if method == "DELETE":
                with project_lock:
                    (PROJECTS / (pid + ".json")).unlink(missing_ok=True)
                return self.send_json(200, {"ok": True})
            # POST: save
            try:
                length = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                length = 0
            if length <= 0 or length > MAX_PROJECT:
                return self.send_json(400, {"error": "The project is empty or larger than 20 MB."})
            body = json.loads(self.rfile.read(length).decode("utf-8"))
            doc = body.get("doc")
            if not isinstance(doc, dict) or not isinstance(doc.get("steps"), list):
                return self.send_json(400, {"error": "That is not a project from this website."})
            name = re.sub(r"[\r\n\t]+", " ", str(body.get("name") or "")).strip()[:120] or "Untitled"
            pid = str(body.get("id") or "")
            with project_lock:
                PROJECTS.mkdir(exist_ok=True)
                if pid:
                    if not PROJECT_ID.match(pid):
                        return self.send_json(400, {"error": "Bad project id."})
                    f = PROJECTS / (pid + ".json")
                    if f.exists() and not body.get("force"):
                        old = json.loads(f.read_text(encoding="utf-8"))
                        if body.get("baseSavedAt") and old.get("savedAt") != body.get("baseSavedAt"):
                            return self.send_json(409, {"error": "Someone else saved this project after you opened it.",
                                                        "savedAt": old.get("savedAt"), "name": old.get("name")})
                else:
                    pid = uuid.uuid4().hex[:12]
                    f = PROJECTS / (pid + ".json")
                saved_at = time.strftime("%Y-%m-%dT%H:%M:%S", time.localtime()) + ".%03d" % (int(time.time() * 1000) % 1000)
                data = {"app": "pfd-pfmea-cp", "version": 1, "id": pid, "name": name, "savedAt": saved_at, "doc": doc}
                tmp = f.with_suffix(".tmp")
                tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
                os.replace(tmp, f)
            return self.send_json(200, {"id": pid, "name": name, "savedAt": saved_at})
        except (ValueError, OSError) as e:
            return self.send_json(500, {"error": "Could not use the projects folder: " + str(e)})

    @staticmethod
    def project_list():
        out = []
        if not PROJECTS.exists():
            return out
        for f in PROJECTS.glob("*.json"):
            try:
                d = json.loads(f.read_text(encoding="utf-8"))
            except (ValueError, OSError):
                continue
            h = (d.get("doc") or {}).get("header") or {}
            out.append({"id": d.get("id") or f.stem, "name": d.get("name") or f.stem, "savedAt": d.get("savedAt") or "",
                        "customer": h.get("customer") or "", "partName": h.get("partName") or "",
                        "partNo": h.get("microtechPartNo") or h.get("cusPartNo") or ""})
        out.sort(key=lambda x: x["savedAt"], reverse=True)
        return out

    def send_json(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    @staticmethod
    def stop_excel(pid_file):
        # Stops only the hidden Excel that this export started.
        try:
            pid = int(pid_file.read_text().strip())
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
        except Exception:
            pass

    def fail(self, code, msg):
        body = msg.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def main():
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8090
    try:
        httpd = ThreadingHTTPServer(("0.0.0.0", port), Handler)
    except OSError:
        sys.exit(f"Port {port} is already in use. Close the other program or run: python server.py <another port>")
    try:
        ip = socket.gethostbyname(socket.gethostname())
    except OSError:
        ip = "this-PC's-IP"
    if not pymupdf:
        print("Note: pymupdf is not installed (pip install pymupdf). PDFs are still made, but the Control Plan's\n"
              "first page will also show the printed 'Page 1 of N' header next to its own page box.")
    print(f"PFD generator running:\n  on this PC:      http://localhost:{port}\n  on the network:  http://{ip}:{port}\nPress Ctrl+C to stop.")
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
