"""Step 10: download a copy of a SharePoint workbook through the signed-in debug Edge.

Instead of clicking through Excel Online (File > Create a Copy > Download), we navigate to
SharePoint's direct download endpoint for the file's unique id:

    https://<tenant>/sites/<site>/_layouts/15/download.aspx?UniqueId=<guid>

Both the site and the guid are taken from the normal sharing / "open in app" link.
"""
from __future__ import annotations

import re
import time
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

from playwright.sync_api import sync_playwright

from .downloads import DownloadCatcher

_GUID = re.compile(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}")


def build_download_url(doc_url: str) -> tuple[str, str | None]:
    """(download.aspx URL, file name from the link if present)."""
    u = urlparse(doc_url)
    q = parse_qs(u.query)
    src = unquote(q.get("sourcedoc", [""])[0])
    m = _GUID.search(src) or _GUID.search(unquote(u.query)) or _GUID.search(unquote(u.path))
    if not m:
        raise ValueError("Could not find the document id (sourcedoc={GUID}) in sharepoint.url")
    guid = m.group(0).lower()
    site = re.search(r"(/(?:sites|teams)/[^/]+)", u.path)
    site_path = site.group(1) if site else ""
    dl = f"{u.scheme}://{u.netloc}{site_path}/_layouts/15/download.aspx?UniqueId={guid}"
    fname = unquote(q.get("file", [""])[0]) or None
    return dl, fname


def _looks_like_login(url: str) -> bool:
    u = url.lower()
    return any(k in u for k in ("login.microsoftonline", "login.live", "/_forms/default.aspx",
                                "adfs", "sts.", "/signin", "authorize"))


def download_sharepoint_copy(cfg, out_dir: Path, cdp_url: str, log=print) -> Path:
    sp = cfg.sharepoint
    dl_url = getattr(sp, "download_url", None) or build_download_url(sp.url)[0]
    link_name = build_download_url(sp.url)[1] if getattr(sp, "url", None) else None
    save_as = getattr(sp, "save_as", None)
    timeout = float(getattr(sp, "download_timeout", 120))
    login_timeout = float(getattr(sp, "login_timeout", 300))

    log(f"SharePoint file: {link_name or '(name from server)'}")
    log(f"Download URL   : {dl_url}")

    with sync_playwright() as pw:
        browser = pw.chromium.connect_over_cdp(cdp_url)
        context = browser.contexts[0] if browser.contexts else browser.new_context()
        page = context.new_page()
        page.bring_to_front()

        catcher = DownloadCatcher(page, cfg, out_dir, log,
                                  on_existing=getattr(sp, "on_existing", "overwrite"))
        catcher.arm()

        def rename(suggested: str) -> str:
            if save_as:
                return save_as.format(date=time.strftime(cfg.output.date_format))
            return suggested or link_name or "sharepoint_copy.xlsx"

        deadline = time.time() + login_timeout
        attempt = 0
        try:
            while True:
                attempt += 1
                try:
                    # a URL that answers with a file makes goto() raise (navigation aborted); fine.
                    page.goto(dl_url, wait_until="commit", timeout=60_000)
                except Exception as exc:
                    if "Download is starting" not in str(exc) and "ERR_ABORTED" not in str(exc):
                        log(f"  navigation note: {str(exc).splitlines()[0]}")
                try:
                    return catcher.wait(min(timeout, 45) if attempt == 1 else timeout, rename=rename)
                except TimeoutError:
                    pass
                if time.time() > deadline:
                    raise RuntimeError("SharePoint download did not start. If Edge shows a sign-in "
                                       "or error page, sign in and run again; otherwise set "
                                       "sharepoint.download_url in config.yaml.")
                if _looks_like_login(page.url):
                    log("  Edge is on a sign-in page - sign in in the Edge window; retrying...")
                    while _looks_like_login(page.url) and time.time() < deadline:
                        time.sleep(5)
                else:
                    log(f"  no file yet (page is at {page.url[:80]}); retrying...")
                    time.sleep(5)
        finally:
            catcher.close()
            try:
                page.close()
            except Exception:
                pass
            browser.close()
