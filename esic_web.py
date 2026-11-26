# ============================================================
# ESIC e-Pehchan Card Downloader - WEB UI
#
# Runs a small LOCAL web server (127.0.0.1 only) and opens
# esic_downloader.html in your browser. The page is the control
# panel; the real work is still done by your original script
# (esic_epachan_downloader.py) driving Chrome/Edge via Playwright.
#
# Keep these 3 files in the SAME folder:
#     esic_epachan_downloader.py     (your original script, unchanged)
#     esic_web.py                    (this file)
#     esic_downloader.html           (the control panel)
#
# Setup (once):   pip install playwright pandas openpyxl pillow pymupdf
# Run:            python esic_web.py
# ============================================================

import io
import json
import os
import queue
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from contextlib import redirect_stdout
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import pandas as pd
from playwright.sync_api import sync_playwright
try:
    import pymupdf as fitz          # PyMuPDF (new name)
except ImportError:
    import fitz                     # PyMuPDF (old name)

import esic_epachan_downloader as esic   # your original script: all portal logic is reused

HOST, START_PORT = "127.0.0.1", 8765
HTML_FILE = esic.BASE_DIR / "esic_downloader.html"
UPDATED_XLSX = esic.BASE_DIR / "ESIC_Employees_updated.xlsx"
MAX_UPLOAD = 50 * 1024 * 1024
SIG_FILE = esic.BASE_DIR / "employer_signature.png"   # saved signature/stamp (kept between runs)
SIGN_LOCK = threading.Lock()

LOCK = threading.RLock()
STOP = threading.Event()      # finish current employee, then stop
PAUSED = threading.Event()    # hold before the next employee
CMDS = queue.Queue()          # commands for the worker: start / rerun / close

LOG, LOG_OFFSET = [], 0
DF = None
COLS = {}
WORKER = None
SAVE_WARNED = False

DEFAULT_SETTINGS = {"retries": 2, "pause": 1.5, "timeout": 30, "out_dir": "", "force": False,
                    "sign": True, "sig_scale": 100, "sig_dx": 0, "sig_dy": 0}

S = {
    "phase": "idle",          # idle | loaded | launching | waiting_login | running | need_login | finished | stopped
    "message": "", "notice": None, "paused": False, "stopping": False,
    "home_detected": False, "file_name": "", "columns": {}, "items": [],
    "current": None, "ver": 0, "settings": dict(DEFAULT_SETTINGS),
    "out_dir": esic.OUTPUT_FOLDER,
}


class ApiError(Exception):
    def __init__(self, msg, code=400):
        super().__init__(msg)
        self.code = code


# ------------------------------------------------------------
# helpers
# ------------------------------------------------------------
def log(msg, level="info"):
    global LOG, LOG_OFFSET
    with LOCK:
        LOG.append({"t": time.strftime("%H:%M:%S"), "m": str(msg), "l": level})
        if len(LOG) > 5000:
            LOG = LOG[1000:]
            LOG_OFFSET += 1000


def clear_log():
    global LOG, LOG_OFFSET
    with LOCK:
        LOG_OFFSET += len(LOG)
        LOG = []


class LogWriter:
    """Turns print() output of the original script into UI log lines."""
    def __init__(self):
        self.buf = ""

    def write(self, s):
        self.buf += s
        while "\n" in self.buf:
            line, self.buf = self.buf.split("\n", 1)
            if line.strip():
                log(line.strip(), "dim")
        return len(s)

    def flush(self):
        if self.buf.strip():
            log(self.buf.strip(), "dim")
        self.buf = ""


def status_key(status):
    s = (status or "").lower()
    if s.startswith("downloaded"):
        return "downloaded"
    if s.startswith("not found"):
        return "notfound"
    if s.startswith("ip number missing"):
        return "missing"
    if s.startswith("error"):
        return "error"
    return "pending"


def pdf_name(it):
    return (f"{esic.clean_filename(it['emp'])}_{esic.clean_filename(it['name'])}_"
            f"{esic.clean_filename(it['ip'])}.pdf")


def resolve_out_dir(settings):
    d = (settings.get("out_dir") or "").strip()
    return Path(os.path.expanduser(d)) if d else Path(esic.OUTPUT_FOLDER)


def refresh_pdf_flags(out_dir):
    with LOCK:
        for it in S["items"]:
            it["has_pdf"] = key_is_dl(it) and (out_dir / pdf_name(it)).exists()
        S["ver"] += 1


def key_is_dl(it):
    return status_key(it["status"]) == "downloaded"


def busy():
    return S["phase"] in ("launching", "waiting_login", "running", "need_login", "finished", "stopped")


def clean_settings(d):
    def num(key, lo, hi, default):
        try:
            v = float(d.get(key, default))
        except (TypeError, ValueError):
            v = default
        return min(hi, max(lo, v))
    return {
        "retries": int(num("retries", 1, 5, 2)),
        "pause": num("pause", 0.5, 30, 1.5),
        "timeout": int(num("timeout", 10, 180, 30)),
        "out_dir": str(d.get("out_dir") or "").strip(),
        "force": bool(d.get("force")),
        "sign": bool(d.get("sign", True)),
        "sig_scale": int(num("sig_scale", 20, 200, 100)),
        "sig_dx": int(num("sig_dx", -300, 300, 0)),
        "sig_dy": int(num("sig_dy", -300, 300, 0)),
    }


# ------------------------------------------------------------
# employer signature / stamp  ->  page 2 of the e-Pehchan card
# ------------------------------------------------------------
def sig_info():
    if SIG_FILE.exists():
        return {"loaded": True, "ts": int(SIG_FILE.stat().st_mtime)}
    return {"loaded": False, "ts": 0}


def save_signature(data):
    """Validate the uploaded image and store it as a PNG (transparency kept)."""
    try:
        pix = fitz.Pixmap(data)
        if pix.colorspace is not None and pix.colorspace.n > 3:      # CMYK -> RGB
            pix = fitz.Pixmap(fitz.csRGB, pix)
        png = pix.tobytes("png")
    except Exception:
        raise ApiError("Could not read that image. Please upload a PNG or JPG.")
    SIG_FILE.write_bytes(png)


def stamp_doc(doc, sig_bytes, s):
    """Place the signature in the 'Signature / Stamp of ESIC Officer / Employer' box."""
    page, anchor = None, None
    for pg in reversed(list(doc)):
        hits = pg.search_for("Signature / Stamp of ESIC Officer")
        if hits:
            page, anchor = pg, hits[0]
            break
    if page is None:
        page = doc[-1]                      # layout text not found: use the known position
    W, H = page.rect.width, page.rect.height
    if anchor is not None:
        lti = page.search_for("Signature / LTI")
        top = (lti[0].y1 if lti else anchor.y0 - 0.10 * H) + 0.004 * H
        bottom = anchor.y0 - 0.008 * H      # sit just on the signature line
        x0 = anchor.x0 - 0.01 * W
    else:
        top, bottom, x0 = 0.358 * H, 0.443 * H, 0.605 * W
    if bottom - top < 20:
        top = bottom - 0.09 * H
    x1 = x0 + 0.36 * W

    pix = fitz.Pixmap(sig_bytes)
    k = min((x1 - x0) / pix.width, (bottom - top) / pix.height) * s.get("sig_scale", 100) / 100.0
    w, h = pix.width * k, pix.height * k
    left = (x0 + x1) / 2 - w / 2 + s.get("sig_dx", 0)
    dy = s.get("sig_dy", 0)
    page.insert_image(fitz.Rect(left, bottom - h + dy, left + w, bottom + dy),
                      stream=sig_bytes, keep_proportion=True, overlay=True)


def sign_pdf(path, sig_bytes, s):
    with SIGN_LOCK:
        doc = fitz.open(str(path))
        try:
            stamp_doc(doc, sig_bytes, s)
            tmp = str(path) + ".signed.tmp"
            doc.save(tmp, garbage=3, deflate=True)
        finally:
            if not doc.is_closed:
                doc.close()
        os.replace(tmp, str(path))


def sign_bytes(pdf_bytes, sig_bytes, s):
    with SIGN_LOCK:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        try:
            stamp_doc(doc, sig_bytes, s)
            return doc.tobytes(garbage=3, deflate=True)
        finally:
            doc.close()


def save_copy():
    """Autosave progress next to the program after every employee."""
    global SAVE_WARNED
    with LOCK:
        if DF is None:
            return
        try:
            DF.to_excel(UPDATED_XLSX, index=False)
            SAVE_WARNED = False
        except PermissionError:
            if not SAVE_WARNED:
                log(f"Close {UPDATED_XLSX.name} in Excel so progress can be saved.", "warn")
                SAVE_WARNED = True
        except Exception as e:
            if not SAVE_WARNED:
                log(f"Could not autosave Excel: {e}", "warn")
                SAVE_WARNED = True


def update_item(it, status, remark, has_pdf=None):
    with LOCK:
        it["status"], it["remark"] = status, remark
        if has_pdf is not None:
            it["has_pdf"] = has_pdf
        if DF is not None:
            DF.at[it["i"], COLS["status"]] = status
            DF.at[it["i"], "Remarks"] = remark
        S["ver"] += 1
    save_copy()


def set_phase(phase, message=""):
    with LOCK:
        S["phase"], S["message"], S["home_detected"] = phase, message, False


# ------------------------------------------------------------
# loading the employee file
# ------------------------------------------------------------
def load_file(data, filename):
    global DF, COLS
    bio = io.BytesIO(data)
    low = filename.lower()
    if low.endswith(".csv"):
        df = pd.read_csv(bio, dtype=str)
    elif low.endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(bio)
    else:
        raise ApiError("Please upload an .xlsx, .xls or .csv file.")
    df = df.reset_index(drop=True)

    sno_col = esic.find_column(df, ["S.No", "S No", "Sl No", "Serial No"])
    emp_col = esic.find_column(df, ["Employee ID", "Employee Code", "Emp ID", "EMP ID", "Emp Code"]) or sno_col
    name_col = esic.find_column(df, ["Name", "Employee Name", "Employee's Name"])
    ip_col = esic.find_column(df, ["ESIC IP No", "ESIC IP No.", "ESIC IP Number", "IP No", "IP No.", "ESIC IP"])
    status_col = esic.find_column(df, ["Status", "Download Status", "ESIC Status"])
    if name_col is None or ip_col is None:
        raise ApiError("Columns 'Name' and 'ESIC IP No.' are required. Found: "
                       + ", ".join(str(c) for c in df.columns))
    if status_col is None:
        status_col = "Status"
        df[status_col] = ""
    df[status_col] = df[status_col].astype(object)
    if "Remarks" not in df.columns:
        df["Remarks"] = ""
    df["Remarks"] = df["Remarks"].astype(object)

    items = []
    for i, row in df.iterrows():
        items.append({
            "i": int(i),
            "emp": esic.safe_value(row[emp_col]) if emp_col else str(i + 1),
            "name": esic.safe_value(row[name_col]),
            "ip": esic.safe_value(row[ip_col]),
            "status": esic.safe_value(row[status_col]),
            "remark": esic.safe_value(row["Remarks"]),
            "has_pdf": False,
        })

    with LOCK:
        DF = df
        COLS = {"sno": sno_col, "emp": emp_col, "name": name_col, "ip": ip_col, "status": status_col}
        S["items"] = items
        S["file_name"] = filename
        S["columns"] = {"name": str(name_col), "ip": str(ip_col),
                        "emp": str(emp_col) if emp_col else "", "status": str(status_col)}
        S["phase"], S["message"], S["notice"], S["current"] = "loaded", "", None, None
        S["ver"] += 1
    clear_log()
    refresh_pdf_flags(resolve_out_dir(S["settings"]))
    log(f"Loaded {filename}: {len(items)} employees.", "ok")


# ------------------------------------------------------------
# worker thread: drives the browser (all Playwright calls live here)
# ------------------------------------------------------------
def wait_cmd(ctx, accept, poll_home=True):
    """Block until a UI command arrives. Returns the command, or 'close'."""
    last = 0.0
    while True:
        try:
            cmd = CMDS.get(timeout=1.0)
            if cmd == "close" or cmd in accept:
                return cmd
        except queue.Empty:
            pass
        try:
            alive = bool(ctx.pages)
        except Exception:
            alive = False
        if not alive:
            log("The browser window was closed.", "warn")
            return "close"
        if poll_home and time.time() - last > 2:
            last = time.time()
            try:
                found = esic.find_home_page(ctx) is not None
            except Exception:
                found = False
            with LOCK:
                S["home_detected"] = found


def ensure_home(ctx, phase, message):
    """Wait until the user confirms they are on the Employer Home page."""
    while True:
        set_phase(phase, message)
        if wait_cmd(ctx, {"start"}) == "close":
            return None
        page = esic.find_home_page(ctx)
        if page is not None:
            return page
        log("Could not see the 'e-Pehchan Card' link on any open tab. Open the Employer HOME "
            "page (the one with the menu), then click the button again.", "warn")


def process_all(ctx, ref, out, settings):
    """Download every pending employee. Returns 'finished' | 'stopped' | 'closed'."""
    retries, force = settings["retries"], settings["force"]
    items = S["items"]
    total = len(items)
    done = failed = 0

    for pos, it in enumerate(items, start=1):
        while PAUSED.is_set() and not STOP.is_set():
            time.sleep(0.4)
        if STOP.is_set():
            log("Stopped.", "warn")
            return "stopped"

        if not force and key_is_dl(it):
            continue
        label = f"[{pos}/{total}] {it['emp']}  {it['name']}  IP {it['ip']}"
        if not it["ip"]:
            update_item(it, "IP Number Missing", "")
            log(f"{label}  -> IP missing", "warn")
            continue

        with LOCK:
            S["current"] = it["i"]
            S["ver"] += 1
        log(f"{label}  ...", "info")

        pdf_path = out / pdf_name(it)
        result, remark = "Error", ""
        attempt = 0
        while attempt < retries:
            attempt += 1
            try:
                info = esic.download_one(ctx, ref["page"], it["ip"], pdf_path)
                result, remark = "Downloaded", info
                if settings.get("sign") and SIG_FILE.exists():
                    try:
                        sign_pdf(pdf_path, SIG_FILE.read_bytes(), settings)
                        remark += ", signed"
                    except Exception as se:
                        remark += f", NOT signed ({str(se)[:60]})"
                        log(f"   signing failed: {se}", "warn")
                break
            except Exception as e:
                msg = str(e).split("\n")[0][:120]
                for pp in ctx.pages:
                    if pp is not ref["page"]:
                        try:
                            pp.screenshot(path=str(out / f"error_{it['i'] + 1}_popup.png"))
                        except Exception:
                            pass
                        break
                esic.close_extra_windows(ctx, ref["page"])

                if msg == "NOT_FOUND":
                    result, remark = "Not Found", "No record for this IP number"
                    break
                if msg in ("SESSION_EXPIRED", "HOME_NOT_FOUND"):
                    log(f"! {msg} - log in again in the browser, then click Resume.", "err")
                    page = ensure_home(ctx, "need_login",
                                       "Session expired or Home page not found. Log in again in the "
                                       "browser, open the Employer Home page, then click Resume.")
                    if page is None:
                        return "closed"
                    ref["page"] = page
                    set_phase("running")
                    result, remark = "Error", msg
                    attempt -= 1          # re-login does not use up a retry
                    continue
                result, remark = "Error", msg
                try:
                    ref["page"].screenshot(path=str(out / f"error_{it['i'] + 1}.png"))
                except Exception:
                    pass
                log(f"   attempt {attempt}/{retries} failed: {msg}", "warn")
                time.sleep(esic.PAUSE)

        esic.close_extra_windows(ctx, ref["page"])
        update_item(it, result, remark, has_pdf=(result == "Downloaded"))
        if result == "Downloaded":
            done += 1
            log(f"{label}  -> OK ({remark})", "ok")
        else:
            failed += 1
            log(f"{label}  -> {result}: {remark}", "err" if result == "Error" else "warn")

        try:
            ref["page"].title()
        except Exception:
            log("Main browser window was closed. Stopping.", "err")
            return "closed"
        time.sleep(esic.PAUSE)

    with LOCK:
        S["current"] = None
        S["ver"] += 1
    log(f"DONE.  Downloaded: {done}   Failed: {failed}", "ok")
    return "finished"


def run_job():
    settings = S["settings"]
    esic.PAUSE = settings["pause"]
    esic.STEP_TIMEOUT_MS = settings["timeout"] * 1000
    out = resolve_out_dir(settings)
    out.mkdir(parents=True, exist_ok=True)
    with LOCK:
        S["out_dir"] = str(out)
    refresh_pdf_flags(out)
    log(f"PDF folder: {out.resolve()}")
    if settings.get("sign"):
        if SIG_FILE.exists():
            log("Auto-sign is ON: the employer signature will be placed on page 2 of every PDF.", "ok")
        else:
            log("Auto-sign is ON but no signature image is uploaded - PDFs will NOT be signed.", "warn")

    set_phase("launching", "Opening the browser...")
    with sync_playwright() as pw:
        opts = dict(headless=False, accept_downloads=True, viewport={"width": 1400, "height": 900})
        try:   # prefer the Google Chrome installed on the PC
            ctx = pw.chromium.launch_persistent_context(esic.BROWSER_PROFILE, channel="chrome", **opts)
        except Exception as e:
            log(f"Google Chrome not usable ({str(e)[:80]}), trying Microsoft Edge...", "warn")
            ctx = pw.chromium.launch_persistent_context(esic.BROWSER_PROFILE, channel="msedge", **opts)
        try:
            ctx.on("page", lambda p: p.on("dialog", lambda d: d.accept()))
            for p in ctx.pages:
                p.on("dialog", lambda d: d.accept())

            page0 = ctx.pages[0] if ctx.pages else ctx.new_page()
            try:
                page0.goto(esic.ESIC_URL, wait_until="domcontentloaded", timeout=60000)
            except Exception as e:
                log(f"Could not open the login page automatically: {e}", "warn")

            log("Log in MANUALLY in the browser (user, password, OTP/captcha) and stay on the "
                "Employer HOME page.")
            page = ensure_home(ctx, "waiting_login",
                               "Log in manually in the browser window, stay on the Employer Home page, "
                               "then click Start.")
            if page is None:
                return
            ref = {"page": page}
            log("Home page detected. Do NOT log out or use that tab while running.", "ok")

            while True:
                set_phase("running")
                outcome = process_all(ctx, ref, out, S["settings"])
                if outcome == "closed":
                    return
                with LOCK:
                    S["stopping"] = False
                set_phase("stopped" if outcome == "stopped" else "finished")
                if wait_cmd(ctx, {"rerun"}, poll_home=False) == "close":
                    return
                STOP.clear()
                esic.PAUSE = S["settings"]["pause"]
                esic.STEP_TIMEOUT_MS = S["settings"]["timeout"] * 1000
                page = esic.find_home_page(ctx)
                if page is None:
                    page = ensure_home(ctx, "need_login",
                                       "Home page not found. Open the Employer Home page, then click Resume.")
                    if page is None:
                        return
                ref["page"] = page
        finally:
            try:
                ctx.close()
            except Exception:
                pass


def worker():
    global WORKER
    lw = LogWriter()
    try:
        with redirect_stdout(lw):
            run_job()
        with LOCK:
            S["notice"] = {"kind": "info", "text": "Browser closed. You can load another file or start again."}
    except Exception as e:
        log(traceback.format_exc(), "err")
        with LOCK:
            S["notice"] = {"kind": "error", "text": f"{type(e).__name__}: {str(e).splitlines()[0][:200] if str(e) else ''}"}
    finally:
        lw.flush()
        with LOCK:
            S["phase"], S["message"], S["current"] = "loaded", "", None
            S["stopping"], S["paused"], S["home_detected"] = False, False, False
            S["ver"] += 1
            WORKER = None


# ------------------------------------------------------------
# API actions
# ------------------------------------------------------------
def snapshot(since, ver):
    with LOCK:
        counts = {"downloaded": 0, "notfound": 0, "error": 0, "missing": 0, "pending": 0}
        for it in S["items"]:
            counts[status_key(it["status"])] += 1
        start = max(0, since - LOG_OFFSET)
        d = {
            "phase": S["phase"], "message": S["message"], "notice": S["notice"],
            "paused": S["paused"], "stopping": S["stopping"], "home_detected": S["home_detected"],
            "file_name": S["file_name"], "columns": S["columns"], "total": len(S["items"]),
            "counts": counts, "current": S["current"], "ver": S["ver"],
            "settings": S["settings"], "out_dir": S["out_dir"],
            "excel_autosave": str(UPDATED_XLSX), "signature": sig_info(),
            "log": LOG[start:], "log_total": LOG_OFFSET + len(LOG),
            "items": S["items"] if ver != S["ver"] else None,
        }
        return json.dumps(d)


def api_start(body):
    global WORKER
    with LOCK:
        if DF is None:
            raise ApiError("Load an employee file first.", 409)
        if S["phase"] != "loaded" or WORKER is not None:
            raise ApiError("A run is already in progress.", 409)
        S["settings"] = clean_settings(body)
        S["notice"], S["phase"], S["message"] = None, "launching", "Opening the browser..."
        STOP.clear()
        PAUSED.clear()
        S["paused"] = S["stopping"] = False
        while not CMDS.empty():
            try:
                CMDS.get_nowait()
            except queue.Empty:
                break
        WORKER = threading.Thread(target=worker, daemon=True)
        WORKER.start()


def api_command(cmd, allowed_phases, body=None):
    with LOCK:
        if S["phase"] not in allowed_phases:
            raise ApiError(f"Not possible right now (state: {S['phase']}).", 409)
        if cmd == "rerun":
            S["settings"] = clean_settings(body or {})
            S["current"] = None
        CMDS.put(cmd)


def api_pause(body):
    with LOCK:
        if S["phase"] != "running":
            raise ApiError("Not running.", 409)
        if body.get("paused"):
            PAUSED.set()
            S["paused"] = True
            log("Paused - will hold before the next employee.", "warn")
        else:
            PAUSED.clear()
            S["paused"] = False
            log("Resumed.", "ok")


def api_stop():
    with LOCK:
        if S["phase"] != "running":
            raise ApiError("Not running.", 409)
        STOP.set()
        S["stopping"] = True
        log("Stop requested - finishing the current employee first...", "warn")


def api_close():
    with LOCK:
        if S["phase"] not in ("waiting_login", "need_login", "finished", "stopped", "running"):
            raise ApiError("No browser is open.", 409)
        STOP.set()
        CMDS.put("close")


def api_reset():
    global DF, COLS
    with LOCK:
        if busy():
            raise ApiError("Close the browser first.", 409)
        DF, COLS = None, {}
        S.update({"phase": "idle", "items": [], "file_name": "", "columns": {}, "notice": None,
                  "current": None, "message": ""})
        S["ver"] += 1
    clear_log()


def open_folder(path):
    path.mkdir(parents=True, exist_ok=True)
    if sys.platform.startswith("win"):
        os.startfile(str(path))                         # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def export_xlsx():
    with LOCK:
        if DF is None:
            raise ApiError("No file loaded.", 409)
        bio = io.BytesIO()
        DF.to_excel(bio, index=False)
        return bio.getvalue()


def sample_xlsx():
    df = pd.DataFrame({
        "S.No": [1, 2], "Employee ID": ["EMP001", "EMP002"],
        "Name": ["Sample Employee One", "Sample Employee Two"],
        "ESIC IP No.": ["1234567890", "2345678901"], "Status": ["", ""],
    })
    bio = io.BytesIO()
    df.to_excel(bio, index=False)
    return bio.getvalue()


# ------------------------------------------------------------
# HTTP layer
# ------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = "ESICWeb/1.0"

    def log_message(self, *a):
        pass

    # ---- plumbing
    def _send(self, code, body, ctype, extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, obj if isinstance(obj, str) else json.dumps(obj), "application/json")

    def _guard(self):
        """Only accept requests addressed to / coming from localhost (blocks other websites)."""
        host = (self.headers.get("Host") or "").split(":")[0]
        if host not in ("127.0.0.1", "localhost"):
            raise ApiError("Forbidden host", 403)
        origin = self.headers.get("Origin")
        if origin and urlparse(origin).hostname not in ("127.0.0.1", "localhost"):
            raise ApiError("Forbidden origin", 403)

    def _body_json(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n <= 0:
            return {}
        try:
            return json.loads(self.rfile.read(n).decode("utf-8") or "{}")
        except ValueError:
            raise ApiError("Bad JSON")

    # ---- routes
    def do_GET(self):
        try:
            self._guard()
            u = urlparse(self.path)
            q = parse_qs(u.query)
            if u.path in ("/", "/index.html"):
                if not HTML_FILE.exists():
                    raise ApiError(f"{HTML_FILE.name} not found next to esic_web.py", 404)
                self._send(200, HTML_FILE.read_bytes(), "text/html; charset=utf-8")
            elif u.path == "/api/state":
                since = int(q.get("since", ["0"])[0] or 0)
                ver = int(q.get("v", ["-1"])[0] or -1)
                self._json(snapshot(since, ver))
            elif u.path == "/api/export":
                self._send(200, export_xlsx(),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           {"Content-Disposition": 'attachment; filename="ESIC_Employees_updated.xlsx"'})
            elif u.path == "/api/sample":
                self._send(200, sample_xlsx(),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           {"Content-Disposition": 'attachment; filename="ESIC_Employees_sample.xlsx"'})
            elif u.path == "/api/signature":
                if not SIG_FILE.exists():
                    raise ApiError("No signature uploaded", 404)
                self._send(200, SIG_FILE.read_bytes(), "image/png")
            elif u.path == "/api/pdf":
                i = int(q.get("i", ["-1"])[0])
                with LOCK:
                    it = S["items"][i] if 0 <= i < len(S["items"]) else None
                    out = Path(S["out_dir"])
                if it is None:
                    raise ApiError("Unknown employee", 404)
                p = out / pdf_name(it)
                if not p.exists():
                    raise ApiError("PDF not found", 404)
                self._send(200, p.read_bytes(), "application/pdf",
                           {"Content-Disposition": f'inline; filename="{p.name}"'})
            else:
                raise ApiError("Not found", 404)
        except ApiError as e:
            self._json({"error": str(e)}, e.code)
        except Exception as e:
            self._json({"error": f"{type(e).__name__}: {e}"}, 500)

    def do_POST(self):
        try:
            self._guard()
            u = urlparse(self.path)
            q = parse_qs(u.query)
            p = u.path
            if p == "/api/upload":
                if busy():
                    raise ApiError("Close the browser before loading another file.", 409)
                n = int(self.headers.get("Content-Length") or 0)
                if n <= 0 or n > MAX_UPLOAD:
                    raise ApiError("Empty or too large file.")
                data = self.rfile.read(n)
                try:
                    load_file(data, q.get("name", ["upload.xlsx"])[0])
                except ApiError:
                    raise
                except Exception as e:
                    raise ApiError(f"Could not read the file: {e}")
            elif p == "/api/signature":
                if busy() and S["phase"] == "running":
                    raise ApiError("Wait until the run is paused or finished.", 409)
                n = int(self.headers.get("Content-Length") or 0)
                if n <= 0 or n > 15 * 1024 * 1024:
                    raise ApiError("Empty or too large image (max 15 MB).")
                save_signature(self.rfile.read(n))
            elif p == "/api/signature-delete":
                if SIG_FILE.exists():
                    SIG_FILE.unlink()
            elif p == "/api/sign-test":
                if not SIG_FILE.exists():
                    raise ApiError("Upload a signature image first.", 409)
                n = int(self.headers.get("Content-Length") or 0)
                if n <= 0 or n > MAX_UPLOAD:
                    raise ApiError("Empty or too large PDF.")
                pdf = self.rfile.read(n)
                ss = clean_settings({"sig_scale": q.get("scale", ["100"])[0],
                                     "sig_dx": q.get("dx", ["0"])[0], "sig_dy": q.get("dy", ["0"])[0]})
                try:
                    out_pdf = sign_bytes(pdf, SIG_FILE.read_bytes(), ss)
                except Exception as e:
                    raise ApiError(f"Could not sign that PDF: {e}")
                self._send(200, out_pdf, "application/pdf")
                return
            elif p == "/api/start":
                api_start(self._body_json())
            elif p == "/api/begin":
                api_command("start", ("waiting_login", "need_login"))
            elif p == "/api/rerun":
                api_command("rerun", ("finished", "stopped"), self._body_json())
            elif p == "/api/pause":
                api_pause(self._body_json())
            elif p == "/api/stop":
                api_stop()
            elif p == "/api/close":
                api_close()
            elif p == "/api/reset":
                api_reset()
            elif p == "/api/openfolder":
                open_folder(Path(S["out_dir"]))
            else:
                raise ApiError("Not found", 404)
            self._json({"ok": True})
        except ApiError as e:
            self._json({"error": str(e)}, e.code)
        except Exception as e:
            self._json({"error": f"{type(e).__name__}: {e}"}, 500)


def main():
    port = START_PORT
    while True:
        try:
            httpd = ThreadingHTTPServer((HOST, port), Handler)
            break
        except OSError:
            port += 1
            if port > START_PORT + 20:
                print("No free port found.")
                input("Press ENTER...")
                return
    url = f"http://{HOST}:{port}/"
    print("=" * 62)
    print("  ESIC e-Pehchan Card Downloader - Web UI")
    print(f"  Open: {url}   (Ctrl+C here to quit)")
    print("=" * 62)
    if os.environ.get("ESIC_NO_BROWSER") != "1":
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nBye.")
    finally:
        httpd.server_close()


if __name__ == "__main__":
    main()
