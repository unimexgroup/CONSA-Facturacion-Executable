"""
GitHub-Releases self-updater for the frozen (PyInstaller) exe.
=================================================================
Standard-library only -- no new runtime dependency. This module is only
meaningful when running as a packaged .exe; the caller guards on ``sys.frozen``
and imports it lazily so a dev run never touches it.

Design principles (same as unimexgroup/UnimexFTZ):
  * Never raises to the caller. Offline / DNS / GitHub errors fall through to a
    one-line note and ``return False`` so real work is never blocked.
  * Only called after a run that had PROBLEMS (skipped / failed files).
    Clean runs never check the network.
  * Releases are tagged ``consa-vX.Y.Z``; we pick the highest semver.
  * The running .exe is locked on Windows, so we download a sidecar and hand the
    swap to a detached .cmd that waits, replaces, and relaunches.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import urllib.request
from pathlib import Path

OWNER = "unimexgroup"
REPO = "CONSA-Facturacion-Executable"
RELEASES_URL = f"https://api.github.com/repos/{OWNER}/{REPO}/releases"

HTTP_TIMEOUT = 8  # API / metadata
DOWNLOAD_TIMEOUT = 180  # exe download can be larger
UA = f"{REPO}-updater"


def _parse(ver: str) -> tuple[int, int, int]:
    """Turn '1.2.3' (or 'v1.2', 'consa-v1.2.3') into a comparable (1, 2, 3)."""
    ver = ver.strip()
    if "-v" in ver:
        ver = ver.split("-v", 1)[1]
    ver = ver.lstrip("vV")
    nums: list[int] = []
    for part in ver.split(".")[:3]:
        digits = "".join(ch for ch in part if ch.isdigit())
        nums.append(int(digits) if digits else 0)
    while len(nums) < 3:
        nums.append(0)
    return nums[0], nums[1], nums[2]


def _fetch_json(url: str):
    req = urllib.request.Request(
        url,
        headers={"User-Agent": UA, "Accept": "application/vnd.github+json"},
    )
    with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _latest_release_for(prefix: str):
    """Return (version_str, release_dict) for the highest published release whose
    tag starts with '<prefix>-v', or (None, None)."""
    releases = _fetch_json(RELEASES_URL)
    tag_pre = f"{prefix}-v"
    best_ver: tuple[int, int, int] | None = None
    best_rel = None
    for rel in releases:
        if rel.get("draft") or rel.get("prerelease"):
            continue
        tag = rel.get("tag_name", "")
        if not tag.startswith(tag_pre):
            continue
        pv = _parse(tag[len(tag_pre) :])
        if best_ver is None or pv > best_ver:
            best_ver, best_rel = pv, rel
    if best_rel is None:
        return None, None
    return best_rel["tag_name"][len(tag_pre) :], best_rel


def _find_asset(rel, asset_name: str):
    for a in rel.get("assets", []):
        if a.get("name") == asset_name:
            return a
    return None


def _download(url: str, dest: Path, expected_size: int) -> bool:
    req = urllib.request.Request(
        url, headers={"User-Agent": UA, "Accept": "application/octet-stream"}
    )
    with urllib.request.urlopen(req, timeout=DOWNLOAD_TIMEOUT) as resp, open(dest, "wb") as f:
        while True:
            chunk = resp.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
    if expected_size and dest.stat().st_size != expected_size:
        try:
            dest.unlink()
        except Exception:
            pass
        return False
    return True


def _spawn_swap_helper(exe: Path, new_file: Path) -> None:
    """Detached .cmd: retry-move until the locked exe is free, then relaunch."""
    helper = Path(tempfile.gettempdir()) / f"_update_{exe.stem}_{os.getpid()}.cmd"
    ping = r"%SystemRoot%\System32\ping.exe"
    script = f"""@echo off
setlocal
set "OLD={exe}"
set "NEW={new_file}"

set /a tries=0
:swap
move /Y "%NEW%" "%OLD%" >NUL 2>&1
if not errorlevel 1 goto relaunch
set /a tries+=1
if %tries% geq 60 goto done
{ping} -n 2 127.0.0.1 >NUL
goto swap

:relaunch
start "" "%OLD%"

:done
(goto) 2>nul & del "%~f0"
"""
    helper.write_text(script, encoding="ascii")

    DETACHED_PROCESS = 0x00000008
    CREATE_NEW_PROCESS_GROUP = 0x00000200
    CREATE_NO_WINDOW = 0x08000000
    subprocess.Popen(
        ["cmd", "/c", str(helper)],
        creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW,
        close_fds=True,
    )


def check_and_update(tool_prefix: str, asset_name: str, current_version: str) -> bool:
    """Check GitHub Releases for a newer build and schedule swap + relaunch.

    Returns True only when an update was installed and a relaunch is scheduled
    -- caller must exit without pausing. Returns False otherwise.
    """
    if not getattr(sys, "frozen", False):
        return False

    exe = Path(sys.executable)
    try:
        latest, rel = _latest_release_for(tool_prefix)
        if not latest:
            return False
        if _parse(latest) <= _parse(current_version):
            print(f"[update] Ya tienes la ultima version (v{current_version}).")
            return False

        asset = _find_asset(rel, asset_name)
        if not asset:
            print(
                f"[update] v{latest} existe pero no tiene {asset_name}; "
                f"se mantiene la version actual."
            )
            return False

        print(
            f"[update] Nueva version v{latest} disponible "
            f"(tienes v{current_version}). Descargando..."
        )
        new_file = exe.with_suffix(exe.suffix + ".new")
        if not _download(asset["browser_download_url"], new_file, asset.get("size", 0)):
            print("[update] Descarga incompleta; se mantiene la version actual.")
            return False

        print(f"[update] Instalando v{latest} y reiniciando...")
        _spawn_swap_helper(exe, new_file)
        return True
    except Exception as e:
        print(
            f"[update] Revision omitida ({type(e).__name__}). "
            f"Continuando con la version actual."
        )
        return False
