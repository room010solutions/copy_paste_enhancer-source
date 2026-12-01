"""
updater.py — GitHub-Releases-based auto-updater for ClipboardManagerPro.

Flow:
    1. Read the running app's version from version.py.
    2. Ask the GitHub REST API for the latest published release.
    3. If it's newer than the running version, prompt the user, download the
       matching installer asset, launch it, and exit so the installer can
       overwrite the running exe.

Network work runs on background threads. Tkinter calls are marshaled back to
the main thread with window.after(), since Tkinter isn't thread-safe.

Silent checks (startup) show a dialog only when an update is found. Manual
checks always show a result, including the reason a check failed.
"""

import os
import re
import subprocess
import tempfile
import threading
from tkinter import messagebox

import requests

from version import __version__ as CURRENT_VERSION

REPO = "room010solutions/copy_paste_enhancer-source"
# The REST API returns JSON. The github.com/.../releases/latest page is HTML.
API_URL = f"https://api.github.com/repos/{REPO}/releases/latest"
RELEASES_PAGE = f"https://github.com/{REPO}/releases"
REQUEST_TIMEOUT = 6
USER_AGENT = "ClipboardManagerPro-updater"


def _parse_version(v):
    """'v2.2.010' or '2.2.010' -> (2, 2, 10) for tuple comparison."""
    v = v.strip().lstrip("vV")
    parts = re.findall(r"\d+", v)
    return tuple(int(p) for p in parts) if parts else (0,)


def _is_64bit_os():
    """True on 64-bit Windows, including a 32-bit process running on it."""
    arch = os.environ.get("PROCESSOR_ARCHITEW6432") or os.environ.get("PROCESSOR_ARCHITECTURE", "")
    return arch.upper() in ("AMD64", "ARM64")


def _fetch_latest_release():
    """Returns (release_json, error_text). error_text is None on success."""
    try:
        resp = requests.get(
            API_URL, timeout=REQUEST_TIMEOUT,
            headers={
                "Accept": "application/vnd.github+json",
                "User-Agent": USER_AGENT,
            },
        )
    except requests.RequestException as e:
        return None, f"network error: {e}"

    if resp.status_code == 403:
        return None, "GitHub rate limit reached, try again in about an hour"
    if resp.status_code != 200:
        return None, f"GitHub answered HTTP {resp.status_code}"

    try:
        data = resp.json()
    except ValueError:
        return None, "GitHub returned an unexpected response"

    # /releases/latest already skips drafts and prereleases, but guard anyway
    if data.get("draft") or data.get("prerelease"):
        return None, "no stable release is published"
    return data, None


def _find_installer_asset(release_json):
    """Pick the installer that matches this machine's Windows architecture."""
    candidates = [
        a for a in release_json.get("assets", [])
        if "setup" in a.get("name", "").lower() and a.get("name", "").lower().endswith(".exe")
    ]
    if not candidates:
        return None

    want_x86 = not _is_64bit_os()
    for asset in candidates:
        is_x86 = asset["name"].lower().endswith("-x86.exe")
        if is_x86 == want_x86:
            return asset
    # Fall back to whatever installer exists rather than offering nothing
    return candidates[0]


def _download_asset(asset):
    url = asset["browser_download_url"]
    dest = os.path.join(tempfile.gettempdir(), asset["name"])
    with requests.get(url, stream=True, timeout=30, headers={"User-Agent": USER_AGENT}) as resp:
        resp.raise_for_status()
        with open(dest, "wb") as f:
            for chunk in resp.iter_content(chunk_size=262144):
                if chunk:
                    f.write(chunk)
    return dest


def check_for_updates_async(window, silent=True):
    """Run the version check in the background. Call once at startup with
    silent=True, or from a manual 'Check for Updates' button with silent=False."""
    def worker():
        release, error = _fetch_latest_release()
        window.after(0, lambda: _on_release_fetched(window, release, error, silent))

    threading.Thread(target=worker, daemon=True).start()


def _on_release_fetched(window, release, error, silent):
    if release is None:
        if not silent:
            messagebox.showinfo(
                "Check for Updates",
                f"Couldn't check for updates.\n\nReason: {error}\n\n"
                f"You can check manually at:\n{RELEASES_PAGE}"
            )
        return

    latest_tag = release.get("tag_name", "")
    if _parse_version(latest_tag) <= _parse_version(CURRENT_VERSION):
        if not silent:
            messagebox.showinfo("Check for Updates", f"You're up to date (v{CURRENT_VERSION}).")
        return

    asset = _find_installer_asset(release)
    if asset is None:
        if not silent:
            messagebox.showwarning(
                "Check for Updates",
                f"A new version ({latest_tag}) is available, but no installer\n"
                f"was found on the release. Download it manually from:\n{RELEASES_PAGE}"
            )
        return

    notes = (release.get("body") or "").strip()
    notes_preview = (notes[:400] + "…") if len(notes) > 400 else notes
    prompt = (
        f"A new version is available: {latest_tag} (you have v{CURRENT_VERSION}).\n\n"
        f"{notes_preview}\n\n"
        "Download and install it now? The app will close during installation."
    )
    if not messagebox.askyesno("Update Available", prompt):
        return

    _download_and_install(window, asset)


def _download_and_install(window, asset):
    def worker():
        try:
            installer_path = _download_asset(asset)
        except Exception as e:
            window.after(0, lambda: messagebox.showerror(
                "Update Failed",
                f"Couldn't download the update:\n{e}\n\n"
                f"You can download it manually from:\n{RELEASES_PAGE}"
            ))
            return
        window.after(0, lambda: _launch_installer(installer_path))

    threading.Thread(target=worker, daemon=True).start()


def _launch_installer(installer_path):
    try:
        subprocess.Popen([installer_path], close_fds=True)
    except Exception as e:
        messagebox.showerror("Update Failed", f"Couldn't launch the installer:\n{e}")
        return
    os._exit(0)  # hard exit so the running exe isn't locked when the installer overwrites it


if __name__ == "__main__":
    # Manual smoke test: python updater.py — always shows a result dialog
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    check_for_updates_async(root, silent=False)
    root.mainloop()