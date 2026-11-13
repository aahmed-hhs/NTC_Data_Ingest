"""Make sure a debug-profile Edge is listening on the CDP port, launching it if needed."""
from __future__ import annotations

import json
import subprocess
import sys
import time
import urllib.request
from pathlib import Path


def cdp_alive(cdp_url: str, timeout: float = 2.0) -> bool:
    try:
        with urllib.request.urlopen(f"{cdp_url.rstrip('/')}/json/version", timeout=timeout) as r:
            json.loads(r.read().decode("utf-8"))
        return True
    except Exception:
        return False


def kill_edge() -> None:
    subprocess.run(["taskkill", "/F", "/IM", "msedge.exe"], capture_output=True)
    time.sleep(2)


def launch_edge(exe: str, user_data_dir: str, port: int, url: str | None = None) -> None:
    exe_path = Path(exe)
    if not exe_path.is_file():
        alt = Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe")
        if alt.is_file():
            exe_path = alt
        else:
            raise FileNotFoundError(f"msedge.exe not found at {exe} (edit edge.exe in config.yaml)")
    Path(user_data_dir).mkdir(parents=True, exist_ok=True)
    args = [
        str(exe_path),
        f"--remote-debugging-port={port}",
        f"--user-data-dir={user_data_dir}",
        "--no-first-run",
        "--no-default-browser-check",
        # keep session cookies (e.g. Tableau Server's login) across restarts of the debug profile
        "--restore-last-session",
    ]
    if url:
        args.append(url)
    flags = 0
    if sys.platform == "win32":
        flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    subprocess.Popen(args, creationflags=flags, close_fds=True,
                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def ensure_edge(cfg, url: str | None = None, log=print) -> str:
    """Return the CDP URL once something answers on it."""
    cdp_url = cfg.edge.cdp_url
    port = int(cdp_url.rsplit(":", 1)[-1].split("/")[0])
    if cdp_alive(cdp_url) and not getattr(cfg.edge, "relaunch_if_running", False):
        log(f"Edge debug session already running at {cdp_url}")
        return cdp_url

    log("Closing any running Edge and launching the debug profile...")
    kill_edge()
    launch_edge(cfg.edge.exe, cfg.edge.user_data_dir, port, url)

    deadline = time.time() + float(getattr(cfg.edge, "startup_timeout", 45))
    while time.time() < deadline:
        if cdp_alive(cdp_url):
            log(f"Edge is listening at {cdp_url}")
            return cdp_url
        time.sleep(1)

    raise RuntimeError(
        "Edge did not start listening on the debug port.\n"
        "Start it yourself with Win+R and run:\n"
        f'  msedge --remote-debugging-port={port} --user-data-dir="{cfg.edge.user_data_dir}"\n'
        "then run the workflow again (it will reuse that window)."
    )
