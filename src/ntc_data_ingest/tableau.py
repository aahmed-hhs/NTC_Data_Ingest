"""Step 2: paste the A-numbers into the Tableau dashboard and download the table."""
from __future__ import annotations

import json
import math
import os
import re
import shutil
import sys
import time
from pathlib import Path
from typing import Callable, Optional

from playwright.sync_api import Frame, Locator, Page, TimeoutError as PWTimeout, sync_playwright

from .downloads import DownloadCatcher
from .paths import debug_dir, downloads_dir


# ----------------------------------------------------------------------------- helpers
def _all_frames(page: Page) -> list[Frame]:
    return [f for f in page.frames if not f.is_detached()]


def _first_visible(page: Page, build: Callable[[Frame], Locator]) -> Optional[Locator]:
    """Run `build(frame)` in every frame and return the first visible match."""
    for frame in _all_frames(page):
        try:
            loc = build(frame)
            n = loc.count()
        except Exception:
            continue
        for i in range(min(n, 10)):
            cand = loc.nth(i)
            try:
                if cand.is_visible():
                    return cand
            except Exception:
                pass
    return None


def _wait_for(page: Page, build: Callable[[Frame], Locator], timeout: float,
              poll: float = 1.0, on_tick: Callable[[float], None] | None = None) -> Locator:
    start = time.time()
    while True:
        loc = _first_visible(page, build)
        if loc is not None:
            return loc
        waited = time.time() - start
        if waited > timeout:
            raise PWTimeout(f"Timed out after {int(timeout)}s waiting for element")
        if on_tick:
            on_tick(waited)
        time.sleep(poll)


def _by_text(text: str, exact: bool = False) -> Callable[[Frame], Locator]:
    return lambda f: f.get_by_text(text, exact=exact)


def _center(box) -> tuple[float, float]:
    return box["x"] + box["width"] / 2, box["y"] + box["height"] / 2


# ----------------------------------------------------------------------------- page prep
def _get_page(context, url: str, expected_host: str, log) -> Page:
    for p in context.pages:
        if expected_host in (p.url or ""):
            log(f"Reusing open Tableau tab: {p.url}")
            page = p
            break
    else:
        page = context.pages[0] if context.pages else context.new_page()
    page.bring_to_front()
    log(f"Opening {url}")
    # A same-URL goto() is only a fragment navigation for Tableau's #/site/... URLs, which would
    # keep a stale (possibly disconnected) viz session alive. Go through about:blank to force a
    # full reload and a fresh Tableau session.
    try:
        page.goto("about:blank", wait_until="commit", timeout=15_000)
    except Exception:
        pass
    page.goto(url, wait_until="domcontentloaded", timeout=120_000)
    return page


def _wait_for_dashboard(page: Page, cfg, log) -> Locator:
    label = cfg.tableau.paste_box_label
    last_hint = [0.0]

    def tick(waited: float):
        if waited - last_hint[0] >= 20:
            last_hint[0] = waited
            log(f"  still waiting for the dashboard ({int(waited)}s)... "
                "if Edge is showing a sign-in page, sign in now.")

    log("Waiting for the dashboard to load...")
    return _wait_for(page, _by_text(label), float(cfg.tableau.login_timeout), on_tick=tick)


def _find_paste_box(page: Page, label_loc: Locator, cfg, log) -> Locator:
    override = getattr(cfg.tableau, "paste_box_selector", None)
    # Pick the visible text box closest to the "Copy and Paste" label.
    label_box = label_loc.bounding_box()
    best, best_d = None, math.inf
    for fr in _all_frames(page):
        try:
            loc = fr.locator(override) if override else fr.locator(
                "textarea, input[type='text'], input:not([type]), [contenteditable='true']")
            n = loc.count()
        except Exception:
            continue
        for i in range(min(n, 40)):
            cand = loc.nth(i)
            try:
                if not cand.is_visible():
                    continue
                bb = cand.bounding_box()
            except Exception:
                continue
            if not bb or not label_box:
                d = i
            else:
                lx, ly = _center(label_box)
                cx, cy = _center(bb)
                d = math.hypot(cx - lx, cy - ly)
            if d < best_d:
                best, best_d = cand, d
    if best is None:
        raise RuntimeError("Could not find the paste box (set tableau.paste_box_selector in config.yaml)")
    log(f"Paste box located ({best_d:.0f}px from label)")
    return best


# ----------------------------------------------------------------------------- paste
def _prepare_dashboard(page: Page, cfg, log) -> None:
    """Close a leftover download dialog and clear the previous run's list."""
    t = cfg.tableau
    close = _first_visible(page, lambda f: f.get_by_role("button", name="Close dialog"))
    if close is not None:
        log("Closing a leftover dialog...")
        try:
            close.click(timeout=3000)
            time.sleep(1)
        except Exception:
            pass
    clear_text = getattr(t, "clear_list_button_text", "Clear List")
    if clear_text:
        clear = _first_visible(page, lambda f: f.get_by_role("button", name=clear_text, exact=True)) \
            or _first_visible(page, lambda f: f.get_by_text(clear_text, exact=True))
        if clear is not None:
            log(f"Clicking '{clear_text}' to remove previous numbers...")
            try:
                clear.click(timeout=3000)
                time.sleep(float(getattr(t, "after_clear_seconds", 3)))
            except Exception as exc:
                log(f"  could not click it ({exc}); continuing")
        else:
            log(f"  ('{clear_text}' button not found; continuing)")


def _list_has(page: Page, number: str) -> bool:
    """True if `number` is shown somewhere in the page as text (the widget's list or the
    table) - i.e. NOT merely sitting inside the textarea/input."""
    for fr in _all_frames(page):
        try:
            if fr.locator(f':not(textarea):not(input):text-is("{number}")').count() > 0:
                return True
        except Exception:
            continue
    return False


def _committed(page: Page, box: Locator, number: str) -> bool:
    """The widget took the number into its list: it is shown on the page AND the paste box is
    empty again. If the number is still sitting in the box, the widget treated it as a search
    (the number is then listed with an unticked checkbox and the table stays empty) - this is
    what happens with a single A-number."""
    return _list_has(page, number) and not _box_has(box, number)


def _wait_list(page: Page, box: Locator, anumbers: list[str], seconds: float) -> bool:
    deadline = time.time() + seconds
    probe = anumbers[-1]  # last one: present only once the whole list was processed
    while time.time() < deadline:
        if _committed(page, box, probe):
            return True
        time.sleep(0.5)
    return False


def _cdp_paste(page: Page, box: Locator) -> None:
    """Real paste from the OS clipboard via CDP: a key event carrying the 'Paste' editor
    command (this is how Playwright pastes on macOS; works on Windows Chromium too)."""
    box.click()
    session = page.context.new_cdp_session(page)
    try:
        common = {"key": "v", "code": "KeyV", "windowsVirtualKeyCode": 86,
                  "nativeVirtualKeyCode": 86, "modifiers": 2}
        session.send("Input.dispatchKeyEvent", {"type": "keyDown", "commands": ["Paste"], **common})
        session.send("Input.dispatchKeyEvent", {"type": "keyUp", **common})
    finally:
        try:
            session.detach()
        except Exception:
            pass


_SYNTHETIC_PASTE_JS = """
(el, text) => {
  el.focus();
  const dt = new DataTransfer();
  dt.setData('text/plain', text);
  const ev = new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true});
  const handled = !el.dispatchEvent(ev);   // false => nobody called preventDefault
  if (!handled) {                            // emulate the default action
    const s = el.selectionStart ?? el.value.length, e = el.selectionEnd ?? el.value.length;
    el.value = el.value.slice(0, s) + text + el.value.slice(e);
    el.dispatchEvent(new InputEvent('input', {bubbles: true, inputType: 'insertFromPaste', data: text}));
    el.dispatchEvent(new Event('change', {bubbles: true}));
  }
  return handled;
}
"""


def _paste_numbers(page: Page, box: Locator, anumbers: list[str], cfg, log) -> None:
    t = cfg.tableau
    # Tableau handles a pasted LIST reliably (every multi-A# run), but a lone number is often
    # taken as a search instead. Pasting it twice sends it down the list path; the widget
    # keeps each value once, so the table still shows just this A-number.
    values = anumbers * 2 if len(anumbers) == 1 else anumbers
    if len(anumbers) == 1:
        log("  single A-number: pasting it twice so Tableau treats it as a list")
    text = t.paste_delimiter.replace("\\n", "\n").join(values)
    verify = float(getattr(t, "paste_verify_seconds", 15))
    order = list(getattr(t, "paste_methods", None) or ["event", "clipboard", "type"])

    def clear_box():
        box.click()
        page.keyboard.press("Control+a")
        page.keyboard.press("Delete")

    for method in order:
        clear_box()
        try:
            if method == "clipboard":
                import pyperclip
                pyperclip.copy(text)
                time.sleep(0.3)
                if pyperclip.paste().strip() != text.strip():
                    log("  clipboard did not accept the text; skipping clipboard paste")
                    continue
                _cdp_paste(page, box)
            elif method == "event":
                handled = box.evaluate(_SYNTHETIC_PASTE_JS, text)
                log(f"  synthetic paste event dispatched (handled by page: {handled})")
            elif method == "type":
                page.keyboard.insert_text(text)
                if getattr(t, "press_enter_after_paste", True):
                    page.keyboard.press("Enter")
            else:
                log(f"  unknown paste method {method!r}; skipping")
                continue
        except Exception as exc:
            log(f"  paste method '{method}' failed: {exc}")
            continue

        if _wait_list(page, box, anumbers, verify):
            log(f"Numbers accepted by the widget (method: {method}).")
            return
        log(f"  method '{method}' did not populate the list; trying next")

    raise RuntimeError("Could not get the A-numbers into the dashboard list. "
                       "See 02_after_paste.png/.txt in the output folder.")


def _box_has(box: Locator, needle: str) -> bool:
    try:
        v = box.input_value(timeout=2000)
    except Exception:
        try:
            v = box.inner_text(timeout=2000)
        except Exception:
            return False
    return needle in (v or "")


# ----------------------------------------------------------------------------- download
def _table_name(cfg) -> str:
    return getattr(cfg.output, "table_name", None) or getattr(cfg.output, "csv_name", None) or "vetting_table.xlsx"


def _find_dialog(page: Page, title: str) -> Optional[Locator]:
    """Tableau's crosstab dialog: div[role=dialog][aria-label='Download Crosstab']."""
    return _first_visible(page, lambda f: f.locator(f'[role="dialog"][aria-label="{title}"]')) \
        or _first_visible(page, lambda f: f.get_by_role("dialog", name=title))


def _work_dialog(page: Page, cfg, out_dir: Path, log) -> None:
    """Wait for the Download Crosstab dialog, pick the sheet/format, click its Download button."""
    t = cfg.tableau
    title = getattr(t, "dialog_title", "Download Crosstab")
    fmt = str(getattr(t, "dialog_format", "csv")).lower()
    sheet = getattr(t, "dialog_sheet", None)
    diag = getattr(t, "diagnostics", True)

    log(f"Waiting for the '{title}' dialog...")
    deadline = time.time() + float(getattr(t, "dialog_timeout", 60))
    dialog = None
    while time.time() < deadline:
        dialog = _find_dialog(page, title)
        if dialog is not None:
            break
        time.sleep(1)
    if dialog is None:
        if diag:
            _dump(page, out_dir, "03_no_dialog", log, cfg)
        raise RuntimeError(f"The '{title}' dialog did not appear after clicking "
                           f"'{t.download_button_text}'.")
    time.sleep(1.5)  # dialog contents load (sheet thumbnails)
    if diag:
        _dump(page, out_dir, "03_dialog_open", log, cfg)

    # Sheet: the Download button stays disabled until a sheet is ticked.
    btn = dialog.get_by_role("button", name=re.compile(r"^\s*Download\s*$", re.I)).first
    btn.wait_for(state="visible", timeout=15000)
    options = dialog.get_by_role("option")
    if sheet:
        opt = dialog.get_by_role("option", name=re.compile(re.escape(sheet), re.I))
        if opt.count() == 0:
            log(f"  sheet '{sheet}' not listed; using the first sheet")
            opt = options
    else:
        opt = options
    if not btn.is_enabled() and opt.count():
        opt.first.click(timeout=3000)
        log(f"  selected sheet: {opt.first.inner_text(timeout=2000).strip() or '(first)'}")
        time.sleep(0.8)

    # Format radio (value='csv' / 'excel'); clicking an already-checked radio is harmless
    radio = dialog.locator(f'input[type="radio"][value="{fmt}"]')
    try:
        if radio.count():
            radio.first.check(timeout=3000, force=True)
        else:
            dialog.get_by_text(fmt.upper() if fmt == "csv" else fmt.capitalize(), exact=True).first.click(timeout=3000)
        log(f"  format: {fmt}")
    except Exception as exc:
        log(f"  could not set format ({exc}); using the dialog default")

    # The dialog's own Download button (scoped to the dialog, so the toolbar one is ignored)
    for _ in range(30):
        if btn.is_enabled():
            break
        time.sleep(0.5)
    if not btn.is_enabled():
        if diag:
            _dump(page, out_dir, "03_download_disabled", log, cfg)
        raise RuntimeError("The dialog's Download button stayed disabled (no sheet selected?).")
    btn.click(timeout=5000)
    log("  clicked the dialog's Download button")
    time.sleep(3)
    if diag:
        _dump(page, out_dir, "04_after_download_click", log, cfg)


def _download(page: Page, cfg, out_dir: Path, log) -> Path:
    t = cfg.tableau
    override = getattr(t, "download_button_selector", None)
    if override:
        btn = _wait_for(page, lambda f: f.locator(override), 30)
    else:
        # Tableau renders it as div[role=button][aria-label="Download Crosstab"] with text "Download Table"
        btn = _first_visible(page, lambda f: f.locator('[role="button"][aria-label="Download Crosstab"]')) \
            or _wait_for(page, lambda f: f.get_by_text(t.download_button_text, exact=True), 30)

    diag = getattr(t, "diagnostics", True)
    catcher = DownloadCatcher(page, cfg, downloads_dir(cfg, out_dir), log)
    catcher.arm()

    log(f"Clicking '{t.download_button_text}'...")
    btn.click()
    _work_dialog(page, cfg, out_dir, log)

    def rename(suggested: str) -> str:
        ext = Path(suggested).suffix.lower()
        if ext not in (".csv", ".xlsx", ".xls", ".txt", ".tsv"):
            ext = Path(_table_name(cfg)).suffix or ".xlsx"
        return Path(_table_name(cfg)).stem + ext

    log("Waiting for the file...")
    try:
        return catcher.wait(float(t.download_timeout), rename=rename)
    except TimeoutError as exc:
        if diag:
            _dump(page, out_dir, "05_timeout", log, cfg)
        raise RuntimeError(f"The dialog's Download was clicked but the {exc}. "
                           "Send me the console output and the .png/.txt files in the output folder.")
    finally:
        catcher.close()


# ----------------------------------------------------------------------------- diagnostics
_DUMP_JS = r"""
() => {
  const sel = 'button,a,input,textarea,select,label,[role=button],[role=link],[role=radio],' +
              '[role=menuitem],[role=dialog],[role=checkbox],[role=option],[role=tab]';
  const rows = [];
  for (const el of document.querySelectorAll(sel)) {
    const r = el.getBoundingClientRect();
    if (r.width < 2 || r.height < 2) continue;
    const cs = getComputedStyle(el);
    if (cs.visibility === 'hidden' || cs.display === 'none') continue;
    const txt = (el.innerText || el.value || el.getAttribute('title') || '').trim()
                  .replace(/\s+/g, ' ').slice(0, 80);
    const cls = (typeof el.className === 'string') ? el.className.slice(0, 80) : '';
    rows.push([el.tagName.toLowerCase(), el.getAttribute('role') || '', el.getAttribute('type') || '',
               el.getAttribute('aria-label') || '', txt, el.id || '', cls,
               Math.round(r.x), Math.round(r.y), Math.round(r.width), Math.round(r.height)]);
  }
  const hits = (document.body.innerText || '').split('\n')
                 .map(s => s.trim()).filter(s => /download|csv|crosstab|excel/i.test(s)).slice(0, 40);
  return {rows, hits};
}
"""


def _dump(page: Page, out_dir: Path, tag: str, log, cfg=None) -> None:
    """Screenshot + text listing of visible interactive elements in every frame,
    written to <run folder>/debug/."""
    if cfg is not None:
        out_dir = debug_dir(cfg, out_dir)
    try:
        page.screenshot(path=str(out_dir / f"{tag}.png"), full_page=False)
    except Exception:
        pass
    lines = [f"URL: {page.url}", ""]
    for i, fr in enumerate(_all_frames(page)):
        try:
            res = fr.evaluate(_DUMP_JS)
        except Exception as exc:
            lines.append(f"## frame {i} {fr.url}  (not readable: {exc})")
            continue
        lines.append(f"## frame {i} {fr.url}")
        if res.get("hits"):
            lines.append("   text mentioning download/csv: " + " | ".join(res["hits"]))
        lines.append("   tag | role | type | aria-label | text | id | class | x y w h")
        for r in res.get("rows", []):
            lines.append("   " + " | ".join(str(c) for c in r))
        lines.append("")
    try:
        (out_dir / f"{tag}.txt").write_text("\n".join(lines), encoding="utf-8")
        log(f"  debug saved: {out_dir.name}/{tag}.png + .txt")
    except Exception:
        pass


# ----------------------------------------------------------------------------- connection loss
class TableauDisconnected(RuntimeError):
    pass


_ALERT_RX = re.compile(r"lost connection|connection (was )?lost|session (has )?(expired|ended)|"
                       r"unable to connect|could not connect|unexpected error", re.I)


def _connection_alert(page: Page):
    """Tableau's alert banner (text + a 'Reconnect' link) if it is showing, else None."""
    loc = _first_visible(page, lambda f: f.get_by_role("link", name=re.compile(r"^\s*Reconnect\s*$", re.I))) \
        or _first_visible(page, lambda f: f.get_by_text(_ALERT_RX))
    return loc


def _ensure_connected(page: Page, cfg, log, where: str) -> None:
    """Raise TableauDisconnected if the viz shows the lost-connection alert (after trying 'Reconnect')."""
    alert = _connection_alert(page)
    if alert is None:
        return
    log(f"  Tableau reports a lost connection ({where}); trying 'Reconnect'...")
    link = _first_visible(page, lambda f: f.get_by_role("link", name=re.compile(r"^\s*Reconnect\s*$", re.I)))
    if link is not None:
        try:
            link.click(timeout=3000)
        except Exception:
            pass
        time.sleep(float(getattr(cfg.tableau, "reconnect_wait", 8)))
        if _connection_alert(page) is None:
            log("  reconnected.")
            return
    raise TableauDisconnected(f"Tableau lost its connection ({where})")


def _tableau_sequence(page: Page, cfg, anumbers: list[str], out_dir: Path, log) -> Path:
    """One full attempt: wait for dashboard -> clear -> paste -> wait table -> download."""
    t = cfg.tableau
    diag = getattr(t, "diagnostics", True)

    label = _wait_for_dashboard(page, cfg, log)
    time.sleep(2)  # let the viz finish rendering controls
    if diag:
        _dump(page, out_dir, "01_dashboard", log, cfg)
    _ensure_connected(page, cfg, log, "after load")
    _prepare_dashboard(page, cfg, log)
    box = _find_paste_box(page, label, cfg, log)

    log(f"Pasting {len(anumbers)} A-numbers...")
    try:
        _paste_numbers(page, box, anumbers, cfg, log)
    except Exception:
        if diag:
            _dump(page, out_dir, "02_paste_failed", log, cfg)
        _ensure_connected(page, cfg, log, "during paste")   # converts to a retryable error
        raise

    log("Waiting for the table to populate...")
    deadline = time.time() + float(t.table_timeout)
    shown = False
    while time.time() < deadline:
        if _first_visible(page, lambda f: f.get_by_text(anumbers[0], exact=True)) is not None:
            shown = True
            break
        _ensure_connected(page, cfg, log, "while waiting for the table")
        time.sleep(2)
    log("Table shows data." if shown else "WARNING: did not see an A-number in the table; continuing anyway.")
    time.sleep(float(getattr(t, "settle_seconds", 5)))

    if diag:
        _dump(page, out_dir, "02_after_paste", log, cfg)
    _ensure_connected(page, cfg, log, "before download")
    try:
        return _download(page, cfg, out_dir, log)
    except RuntimeError:
        _ensure_connected(page, cfg, log, "during download")  # retryable if the banner is up
        raise


# ----------------------------------------------------------------------------- entry point
def fetch_vetting_table(cfg, anumbers: list[str], out_dir: Path, cdp_url: str, log=print) -> Path:
    t = cfg.tableau
    attempts = int(getattr(t, "attempts", 3))
    with sync_playwright() as pw:
        browser = pw.chromium.connect_over_cdp(cdp_url)
        context = browser.contexts[0] if browser.contexts else browser.new_context()
        page = _get_page(context, t.url, t.expected_host, log)
        try:
            for attempt in range(1, attempts + 1):
                try:
                    return _tableau_sequence(page, cfg, anumbers, out_dir, log)
                except TableauDisconnected as exc:
                    if attempt >= attempts:
                        raise RuntimeError(f"{exc} - gave up after {attempts} attempts.")
                    log(f"  {exc}. Reloading the dashboard and retrying ({attempt + 1}/{attempts})...")
                    page = _get_page(context, t.url, t.expected_host, log)
        finally:
            browser.close()  # detaches from Edge; does not close the window


def dump_page(cfg, url: str, out_dir: Path, tag: str, cdp_url: str, wait: float = 8, log=print) -> None:
    """Open `url` in the attached Edge and write <tag>.png/.txt (visible interactive elements)."""
    with sync_playwright() as pw:
        browser = pw.chromium.connect_over_cdp(cdp_url)
        context = browser.contexts[0] if browser.contexts else browser.new_context()
        host = url.split("//", 1)[-1].split("/", 1)[0]
        page = _get_page(context, url, host, log)
        log(f"Waiting {wait:.0f}s for the page (sign in now if it asks)...")
        time.sleep(wait)
        _dump(page, out_dir, tag, log, cfg)
        browser.close()
