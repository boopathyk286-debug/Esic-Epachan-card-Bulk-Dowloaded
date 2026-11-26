# ============================================================
# ESIC e-Pehchan Card Downloader  (v2 - session-safe)
#
# Flow (matches the real portal):
#   Employer Home (main window, NEVER navigated / never logged out)
#     -> click "e-Pehchan Card"         => opens a SEARCH POPUP window
#     -> type IP number, click View     => result row appears
#     -> click "View Counter Foil"      => opens the CARD window
#     -> save card as PDF, close both popups
#     -> back to the untouched main window, next employee
#
# Setup (once):
#   pip install playwright pandas openpyxl pillow
#   playwright install chromium
# ============================================================

import base64
import os
import re
import sys
import time
import traceback
from pathlib import Path

import pandas as pd
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout


# ============================================================
# CONFIGURATION
# ============================================================
# works both as .py and as a PyInstaller .exe: everything lives next to the program
BASE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
os.chdir(BASE_DIR)

EXCEL_FILE      = str(BASE_DIR / "ESIC_Employees.xlsx")
OUTPUT_FOLDER   = str(BASE_DIR / "EPehchan_Cards")
BROWSER_PROFILE = str(BASE_DIR / "esic_browser_profile")
ESIC_URL        = "https://portal.esic.gov.in/EmployerPortal/ESICInsurancePortal/Portal_Loginnew.aspx"

MAX_RETRIES     = 2      # attempts per employee
PAUSE           = 1.5    # small pause between steps (seconds)
STEP_TIMEOUT_MS = 30000  # max wait for a portal page/result


# ============================================================
# SMALL HELPERS
# ============================================================
def clean_filename(value):
    value = str(value).strip()
    value = re.sub(r'[<>:"/\\|?*]', "", value)
    value = re.sub(r"\s+", "_", value)
    return value[:80] if value else "unknown"


def safe_value(value):
    if pd.isna(value):
        return ""
    v = str(value).strip()
    if re.fullmatch(r"\d+\.0", v):
        v = v[:-2]
    return v


def find_column(df, names):
    for column in df.columns:
        c = str(column).strip().lower()
        if any(c == n.lower() for n in names):
            return column
    return None


def save_excel(df):
    for attempt in range(5):
        try:
            df.to_excel(EXCEL_FILE, index=False)
            return True
        except PermissionError:
            print(f"  Excel is open - close it ({attempt + 1}/5)...")
            time.sleep(5)
        except Exception as e:
            print(f"  Excel save error: {e}")
            return False
    return False


def verify_pdf(path):
    if not path.exists():
        return False, "file not created"
    size = path.stat().st_size
    if size < 3000:
        return False, f"file too small ({size} bytes)"
    with open(path, "rb") as f:
        if f.read(5) != b"%PDF-":
            return False, "not a valid PDF"
    return True, f"{size:,} bytes"


def first_visible(page, makers):
    """Search every frame of `page`; return the first visible element found
    by any of the locator-makers (each is a function frame -> locator)."""
    for frame in page.frames:
        for make in makers:
            try:
                loc = make(frame)
                for i in range(loc.count()):
                    item = loc.nth(i)
                    if item.is_visible():
                        return item
            except Exception:
                continue
    return None


def wait_for(page, makers, timeout_s=20):
    end = time.time() + timeout_s
    while time.time() < end:
        item = first_visible(page, makers)
        if item is not None:
            return item
        time.sleep(0.5)
    return None


def body_text(page):
    try:
        return page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


def is_login_page(page):
    try:
        pw = page.locator("input[type='password']")
        return pw.count() > 0 and pw.first.is_visible()
    except Exception:
        return False


# ---- locator makers ------------------------------------------------
EP_LINK = [
    lambda f: f.get_by_role("link", name=re.compile(r"e[\s\-]?Pehchan", re.I)),
    lambda f: f.locator("a", has_text=re.compile(r"e[\s\-]?Pehchan", re.I)),
]

IP_BOX = [
    lambda f: f.locator(
        "xpath=//td[contains(normalize-space(.),'Insurance No') "
        "and string-length(normalize-space(.))<40]"
        "/following-sibling::td[1]//input[not(@type='hidden') and not(@disabled)]"
    ),
    lambda f: f.locator("input[id*='nsurance' i], input[name*='nsurance' i]"),
    lambda f: f.get_by_label(re.compile(r"insurance\s*no", re.I)),
    lambda f: f.locator("input[type='text']:not([readonly]):not([disabled])"),  # last resort
]

VIEW_BTN = [
    lambda f: f.get_by_role("button", name=re.compile(r"^\s*View\s*$", re.I)),
    lambda f: f.locator("input[value='View']"),
]

COUNTERFOIL = [
    lambda f: f.get_by_role("link", name=re.compile(r"counter\s*foil", re.I)),
    lambda f: f.locator("a", has_text=re.compile(r"counter\s*foil", re.I)),
]


# ============================================================
# PDF SAVING
# ============================================================
def save_card_pdf(page, pdf_path):
    """Save the card page as ONE-page PDF sized to the content.
    1st try: vector PDF via Chrome DevTools. 2nd: full-page screenshot -> PDF."""
    # hide Download/Print + Close buttons so they don't appear in the PDF
    try:
        page.evaluate(
            "() => document.querySelectorAll("
            "\"input[type='button'],input[type='submit'],button\")"
            ".forEach(b => b.style.display='none')"
        )
    except Exception:
        pass

    try:
        dims = page.evaluate(
            "() => ({w: Math.max(document.documentElement.scrollWidth, document.body.scrollWidth),"
            "        h: Math.max(document.documentElement.scrollHeight, document.body.scrollHeight)})"
        )
        w_in = max(dims["w"], 800) / 96.0
        h_in = (dims["h"] + 20) / 96.0
        cdp = page.context.new_cdp_session(page)
        try:
            res = cdp.send("Page.printToPDF", {
                "printBackground": True,
                "paperWidth": w_in, "paperHeight": h_in,
                "marginTop": 0, "marginBottom": 0, "marginLeft": 0, "marginRight": 0,
                "pageRanges": "1",
            })
            pdf_path.write_bytes(base64.b64decode(res["data"]))
        finally:
            try:
                cdp.detach()
            except Exception:
                pass
        ok, _ = verify_pdf(pdf_path)
        if ok:
            return "vector"
    except Exception as e:
        print(f"  (vector PDF not available: {str(e)[:80]} - using screenshot)")

    # fallback: screenshot -> PDF
    from PIL import Image
    png = pdf_path.with_suffix(".png")
    page.screenshot(path=str(png), full_page=True)
    Image.open(png).convert("RGB").save(str(pdf_path), "PDF", resolution=110)
    png.unlink(missing_ok=True)
    return "screenshot"


DOWNLOAD_BTN = [
    lambda f: f.get_by_role("button", name=re.compile(r"download\s*/?\s*print", re.I)),
    lambda f: f.locator("input[value*='Download' i]"),
    lambda f: f.locator("a, button", has_text=re.compile(r"Download\s*/?\s*Print", re.I)),
]


def portal_download(ctx, card, pdf_path):
    """Click the portal's own 'Download/Print' button (bottom of the card page)
    and capture the file it produces. Returns a method string, or None."""
    btn = first_visible(card, DOWNLOAD_BTN)
    if btn is None:
        print("  (Download/Print button not found)")
        return None

    downloads, new_pages = [], []
    card.on("download", lambda d: downloads.append(d))

    def _on_page(p):
        new_pages.append(p)
        p.on("download", lambda d: downloads.append(d))
    ctx.on("page", _on_page)

    # stop window.print() from opening Chrome's print preview (it would block us)
    try:
        card.evaluate("() => { window.__printed = false; window.print = () => { window.__printed = true; }; }")
    except Exception:
        pass

    try:
        btn.scroll_into_view_if_needed()
    except Exception:
        pass
    btn.click()

    end = time.time() + 25
    while time.time() < end:
        # case 1: real file download
        if downloads:
            try:
                downloads[0].save_as(str(pdf_path))
                if verify_pdf(pdf_path)[0]:
                    return "portal Download/Print"
            except Exception:
                pass
            break
        # case 2: PDF opened in a new tab / same tab -> fetch it with the session cookies
        for p in [card] + new_pages:
            try:
                url = p.url
                if url.startswith("http") and ("pdf" in url.lower() or p is not card):
                    resp = ctx.request.get(url)
                    body = resp.body()
                    if body[:5] == b"%PDF-":
                        pdf_path.write_bytes(body)
                        return "portal Download/Print (tab)"
            except Exception:
                pass
        # case 3: portal only called window.print() -> use our own PDF
        try:
            if card.evaluate("() => window.__printed === true"):
                break
        except Exception:
            pass
        time.sleep(0.7)
    return None


def type_ip(search, ip_no):
    """Type the IP number and CONFIRM it stays in the box.
    (Sub-unit pages auto-postback after loading and can wipe the box.)"""
    try:
        search.wait_for_load_state("load", timeout=15000)
    except Exception:
        pass
    time.sleep(2.5)                      # let the page finish its own postback
    for attempt in range(6):
        box = wait_for(search, IP_BOX, 15)
        if box is None:
            raise RuntimeError("IP number textbox not found in search window")
        try:
            box.click()
            box.fill("")
            box.fill(ip_no)
            box.dispatch_event("change")
            time.sleep(1.5)              # a postback would clear it by now
            if box.input_value().strip() == ip_no:
                return box
        except Exception:
            pass
        print(f"  (IP not retained, retry {attempt + 1}/6)", end="")
        time.sleep(1.5)
    raise RuntimeError("could not type IP number into the textbox")


def counterfoil_for(search, ip_no):
    """The 'View Counter Foil' link in the table ROW whose I.P No. equals ip_no."""
    makers = [
        lambda f: f.locator(
            f"xpath=//tr[td[normalize-space(.)='{ip_no}']]"
            "//a[contains(translate(.,'FOIL','foil'),'foil')]"
        ),
    ]
    return first_visible(search, makers)


# ============================================================
# ONE EMPLOYEE
# ============================================================
def download_one(ctx, main_page, ip_no, pdf_path):
    # 1. open the SEARCH popup from the (untouched) home page
    main_page.bring_to_front()
    link = first_visible(main_page, EP_LINK)
    if link is None:
        raise RuntimeError("HOME_NOT_FOUND")

    try:
        with ctx.expect_page(timeout=20000) as info:
            link.click()
    except PWTimeout:
        raise RuntimeError("e-Pehchan search window did not open")
    search = info.value
    search.wait_for_load_state("domcontentloaded", timeout=STEP_TIMEOUT_MS)
    time.sleep(PAUSE)

    if is_login_page(search):
        raise RuntimeError("SESSION_EXPIRED")

    # 2. type IP number (verified) and click View
    type_ip(search, ip_no)
    btn = wait_for(search, VIEW_BTN, 10)
    if btn is None:
        raise RuntimeError("View button not found")
    btn.click()

    # 3. wait for the row of THIS ip number -> its "View Counter Foil" link
    cf = None
    end = time.time() + 25
    while time.time() < end:
        cf = counterfoil_for(search, ip_no)
        if cf is not None:
            break
        if re.search(r"Records\s*:\s*0\b", body_text(search)):
            raise RuntimeError("NOT_FOUND")
        time.sleep(0.5)
    if cf is None:
        raise RuntimeError("row for this IP number not found in the result list")

    # 4. open the CARD (new window, or same window if portal reuses it)
    try:
        with ctx.expect_page(timeout=8000) as info:
            cf.click()
        card = info.value
    except PWTimeout:
        card = search
    card.wait_for_load_state("domcontentloaded", timeout=STEP_TIMEOUT_MS)

    # 5. wait until the card really shows this IP number
    end = time.time() + STEP_TIMEOUT_MS / 1000
    while time.time() < end:
        t = body_text(card)
        if ip_no in t and re.search(r"Pehchan|Insured Person", t, re.I):
            break
        time.sleep(0.7)
    else:
        raise RuntimeError("card page did not show this IP number")
    time.sleep(1)  # let images/logo finish

    # 6. click the portal's Download/Print button; if it gives no file, fall back to own PDF
    method = None
    try:
        method = portal_download(ctx, card, pdf_path)
    except Exception as e:
        print(f"  (portal download failed: {str(e)[:80]})")
    if method is None or not verify_pdf(pdf_path)[0]:
        pdf_path.unlink(missing_ok=True)
        method = "own-PDF fallback / " + save_card_pdf(card, pdf_path)
    ok, msg = verify_pdf(pdf_path)
    if not ok:
        raise RuntimeError(f"PDF check failed: {msg}")
    return f"{msg}, {method}"


def close_extra_windows(ctx, main_page):
    for p in list(ctx.pages):
        if p is not main_page:
            try:
                p.close()
            except Exception:
                pass


def find_home_page(ctx):
    for p in ctx.pages:
        try:
            if first_visible(p, EP_LINK) is not None:
                return p
        except Exception:
            pass
    return None


def wait_for_home(ctx, msg):
    while True:
        input(msg)
        page = find_home_page(ctx)
        if page is not None:
            return page
        print("  Could not see the 'e-Pehchan Card' link on any open tab.")
        print("  Make sure the Employer HOME page (with the menu) is open.")


# ============================================================
# MAIN
# ============================================================
def main():
    print("=" * 66)
    print("   ESIC e-Pehchan Card Downloader  (v2)")
    print("=" * 66)

    if not os.path.exists(EXCEL_FILE):
        print(f"ERROR: {EXCEL_FILE} not found")
        input("Press ENTER...")
        return

    df = pd.read_excel(EXCEL_FILE)
    sno_col = find_column(df, ["S.No", "S No", "Sl No", "Serial No"])
    emp_col = find_column(df, ["Employee ID", "Employee Code", "Emp ID", "EMP ID", "Emp Code"]) or sno_col
    name_col = find_column(df, ["Name", "Employee Name", "Employee's Name"])
    ip_col = find_column(df, ["ESIC IP No", "ESIC IP No.", "ESIC IP Number", "IP No", "IP No.", "ESIC IP"])
    status_col = find_column(df, ["Status", "Download Status", "ESIC Status"])
    if name_col is None or ip_col is None:
        print("ERROR: 'Name' / 'ESIC IP No.' column missing")
        input("Press ENTER...")
        return
    if status_col is None:
        status_col = "Status"
        df[status_col] = ""
    df[status_col] = df[status_col].astype(object)
    if "Remarks" not in df.columns:
        df["Remarks"] = ""
    df["Remarks"] = df["Remarks"].astype(object)

    out = Path(OUTPUT_FOLDER)
    out.mkdir(parents=True, exist_ok=True)
    print(f"PDF folder: {out.resolve()}\n")

    with sync_playwright() as pw:
        opts = dict(headless=False, accept_downloads=True, viewport={"width": 1400, "height": 900})
        try:   # use the Google Chrome already installed on the PC (no Chromium download needed)
            ctx = pw.chromium.launch_persistent_context(BROWSER_PROFILE, channel="chrome", **opts)
        except Exception as e:
            print(f"Google Chrome not usable ({str(e)[:80]}), trying Microsoft Edge...")
            ctx = pw.chromium.launch_persistent_context(BROWSER_PROFILE, channel="msedge", **opts)
        # auto-accept any alert/confirm on every window
        ctx.on("page", lambda p: p.on("dialog", lambda d: d.accept()))
        for p in ctx.pages:
            p.on("dialog", lambda d: d.accept())

        page0 = ctx.pages[0] if ctx.pages else ctx.new_page()
        try:
            page0.goto(ESIC_URL, wait_until="domcontentloaded", timeout=60000)
        except Exception as e:
            print(f"Could not open login page automatically: {e}")

        print("\nLOG IN MANUALLY in the browser (user, password, OTP/captcha).")
        print("Stay on the Employer HOME page (the one with the Employee menu).")
        main_page = wait_for_home(ctx, "\nWhen you are on the Employer Home page, press ENTER... ")
        print("Home page detected. Do NOT log out or use this tab while running.\n")

        total = len(df)
        done = failed = 0

        for index, row in df.iterrows():
            name = safe_value(row[name_col])
            ip_no = safe_value(row[ip_col])
            emp_id = safe_value(row[emp_col]) if emp_col else str(index + 1)
            status = safe_value(row[status_col])

            print(f"[{index + 1}/{total}] {emp_id}  {name}  IP {ip_no}", end="  ")
            if status.lower().startswith("downloaded"):
                print("-> already done, skipped")
                continue
            if not ip_no:
                print("-> IP missing")
                df.at[index, status_col] = "IP Number Missing"
                save_excel(df)
                continue

            pdf_path = out / f"{clean_filename(emp_id)}_{clean_filename(name)}_{clean_filename(ip_no)}.pdf"
            result, remark = "Error", ""

            for attempt in range(1, MAX_RETRIES + 1):
                try:
                    info = download_one(ctx, main_page, ip_no, pdf_path)
                    result, remark = "Downloaded", info
                    break
                except Exception as e:
                    msg = str(e).split("\n")[0][:120]
                    for pp in ctx.pages:
                        if pp is not main_page:
                            try:
                                pp.screenshot(path=str(out / f"error_{index + 1}_popup.png"))
                            except Exception:
                                pass
                            break
                    close_extra_windows(ctx, main_page)

                    if msg == "NOT_FOUND":
                        result, remark = "Not Found", "No record for this IP number"
                        break
                    if msg in ("SESSION_EXPIRED", "HOME_NOT_FOUND"):
                        print(f"\n  ! {msg}")
                        main_page = wait_for_home(
                            ctx, "  Log in again / open Employer Home, then press ENTER... ")
                        result, remark = "Error", msg
                        continue  # retry same employee
                    result, remark = "Error", msg
                    try:
                        main_page.screenshot(path=str(out / f"error_{index + 1}.png"))
                    except Exception:
                        pass
                    time.sleep(PAUSE)

            close_extra_windows(ctx, main_page)
            df.at[index, status_col] = result
            df.at[index, "Remarks"] = remark
            save_excel(df)

            if result == "Downloaded":
                done += 1
                print(f"-> OK ({remark})")
            else:
                failed += 1
                print(f"-> {result}: {remark}")

            try:
                main_page.title()
            except Exception:
                print("Main browser window was closed. Stopping.")
                break
            time.sleep(PAUSE)

        print("\n" + "=" * 66)
        print(f"DONE.  Downloaded: {done}   Failed: {failed}")
        print(f"PDFs : {out.resolve()}")
        print(f"Excel: {Path(EXCEL_FILE).resolve()}")
        input("\nPress ENTER to close the browser (this will end the session)... ")
        try:
            ctx.close()
        except Exception:
            pass


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nInterrupted.")
    except Exception:
        traceback.print_exc()
        print("\nERROR - copy the message above.")
        input("Press ENTER to close...")
