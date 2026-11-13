"""Shared download capture for the attached Edge.

Edge is managed to "ask where to save" every download. The DevTools download handler
takes precedence over that prompt, so we tell Edge (over CDP) to save silently into a
staging folder and watch the Browser.download* events for completion.
"""
from __future__ import annotations

import json
import os
import shutil
import sys
import time
from pathlib import Path
from typing import Callable, Optional

from playwright.sync_api import Page


def candidate_download_dirs(cfg, log=print) -> list[Path]:
    """Folders Edge might drop a file into if silent mode did not apply: config value, the
    debug profile's own download setting, Windows' (possibly OneDrive-redirected) Downloads."""
    found: list[Path] = []

    def add(p):
        if not p:
            return
        try:
            pp = Path(os.path.expandvars(str(p)))
            if pp.is_dir() and pp not in found:
                found.append(pp)
        except Exception:
            pass

    add(getattr(cfg.edge, "downloads_dir", None))
    prefs = Path(cfg.edge.user_data_dir) / "Default" / "Preferences"
    if prefs.is_file():
        try:
            j = json.loads(prefs.read_text(encoding="utf-8"))
            add(j.get("download", {}).get("default_directory"))
            add(j.get("savefile", {}).get("default_directory"))
        except Exception:
            pass
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as k:
                add(winreg.QueryValueEx(k, "{374DE290-123F-4565-9164-39C4925E467B}")[0])
        except Exception:
            pass
    add(Path.home() / "Downloads")
    return found


_TEMP_SUFFIXES = (".crdownload", ".tmp", ".partial")
_KNOWN_EXTS = (".csv", ".xlsx", ".xls", ".xlsm", ".tsv", ".txt", ".pdf", ".docx", ".pptx", ".zip")


def newest_file_since(folder: Path, since: float, exts=_KNOWN_EXTS) -> Optional[Path]:
    """Newest finished file in `folder` modified after `since`. exts=None accepts any extension
    (used for our own staging folder, where every finished file is the one we asked for)."""
    try:
        cands = [p for p in folder.glob("*") if p.is_file()
                 and p.stat().st_mtime >= since
                 and not p.name.lower().endswith(_TEMP_SUFFIXES)
                 and (exts is None or p.suffix.lower() in exts)]
    except Exception:
        return None
    return max(cands, key=lambda p: p.stat().st_mtime) if cands else None


def unique_target(out_dir: Path, name: str, on_existing: str) -> Path:
    target = out_dir / name
    if target.exists():
        if on_existing == "overwrite":
            return target
        stem, ext = target.stem, target.suffix
        n = 2
        while (out_dir / f"{stem}_{n}{ext}").exists():
            n += 1
        target = out_dir / f"{stem}_{n}{ext}"
    return target


class DownloadCatcher:
    """Usage:
        catcher = DownloadCatcher(page, cfg, out_dir, log)
        catcher.arm()
        ... click / navigate ...
        path = catcher.wait(timeout, rename=lambda suggested: "vetting_table.xlsx")
    """

    def __init__(self, page: Page, cfg, out_dir: Path, log=print, on_existing: str | None = None):
        self.page = page
        self.cfg = cfg
        self.out_dir = out_dir
        self.log = log
        self.on_existing = on_existing
        self.staging = out_dir / ".download"
        self.begin: list[dict] = []
        self.progress: list[dict] = []
        self.pw_downloads: list = []
        self.started = time.time()
        self._session = None

    def arm(self) -> None:
        self.staging.mkdir(parents=True, exist_ok=True)
        self.started = time.time()
        try:
            self._session = self.page.context.browser.new_browser_cdp_session()
            self._session.on("Browser.downloadWillBegin", lambda e: self.begin.append(e))
            self._session.on("Browser.downloadProgress", lambda e: self.progress.append(e))
            self._session.send("Browser.setDownloadBehavior",
                               {"behavior": "allow", "downloadPath": str(self.staging),
                                "eventsEnabled": True})
            self.log(f"Edge told to save downloads silently to {self.staging}")
        except Exception as exc:
            self.log(f"  (could not set silent download mode: {exc}; falling back to folder watch)")
        ctx = self.page.context
        for p in ctx.pages:
            p.on("download", lambda d: self.pw_downloads.append(d))
        ctx.on("page", lambda p: p.on("download", lambda d: self.pw_downloads.append(d)))

    # ------------------------------------------------------------------ state helpers
    @property
    def suggested_name(self) -> Optional[str]:
        return self.begin[0].get("suggestedFilename") if self.begin else None

    @property
    def completed(self) -> bool:
        return any(e.get("state") == "completed" for e in self.progress)

    @property
    def canceled(self) -> bool:
        return any(e.get("state") == "canceled" for e in self.progress) and not self.completed

    def _pause(self, seconds: float) -> None:
        """Sleep while letting Playwright deliver pending browser events (a plain time.sleep starves
        them, so the 'download completed' notification could arrive too late or never)."""
        try:
            self.page.wait_for_timeout(seconds * 1000)
        except Exception:
            time.sleep(seconds)

    def wait(self, timeout: float, rename: Callable[[str], str] | None = None,
             on_tick: Callable[[float], None] | None = None) -> Path:
        """Block until a file arrives; move it into out_dir and return the final path."""
        on_existing = self.on_existing or getattr(self.cfg.output, "on_existing", "suffix")
        fallback_dirs = candidate_download_dirs(self.cfg, self.log)
        deadline = time.time() + timeout
        announced = False
        last_sig, stable_since = None, 0.0
        while time.time() < deadline:
            if self.begin and not announced:
                announced = True
                self.log(f"  Edge started downloading: {self.suggested_name}")
            if self.canceled:
                break
            if self.completed:
                found = newest_file_since(self.staging, self.started - 1, exts=None)
                if found:
                    return self._finish(found, rename, on_existing)
            else:
                # no completion event (yet): a finished file in our own staging folder that has
                # stopped changing is the download
                found = newest_file_since(self.staging, self.started - 1, exts=None)
                if found is not None and not list(self.staging.glob("*.crdownload")):
                    sig = (found.name, found.stat().st_size)
                    if sig != last_sig:
                        last_sig, stable_since = sig, time.time()
                    elif time.time() - stable_since >= 1.5:
                        return self._finish(found, rename, on_existing)
            for d in fallback_dirs:
                found = newest_file_since(d, self.started - 1)
                if found:
                    self.log(f"  picked up from {d}")
                    return self._finish(found, rename, on_existing)
            if self.pw_downloads and not self.begin:
                d = self.pw_downloads[0]
                name = rename(d.suggested_filename) if rename else d.suggested_filename
                target = unique_target(self.out_dir, name, on_existing)
                d.save_as(str(target))
                return target
            if on_tick:
                on_tick(time.time() - self.started)
            self._pause(1)
        state = ("was canceled by Edge" if self.canceled
                 else "started but did not finish in time" if self.begin else "never started")
        raise TimeoutError(f"download {state}")

    def _finish(self, found: Path, rename, on_existing) -> Path:
        name = rename(found.name) if rename else found.name
        target = unique_target(self.out_dir, name, on_existing)
        shutil.move(str(found), str(target))
        try:
            self.staging.rmdir()
        except Exception:
            pass
        self.log(f"Download saved: {target.name}")
        return target

    def close(self) -> None:
        if self._session is not None:
            try:
                self._session.detach()
            except Exception:
                pass
