"""Security primitives: user-only NTFS ACLs, Windows DPAPI encryption, and safe sync task setup."""

from __future__ import annotations

import ctypes
import os
import subprocess
import sys
from ctypes import wintypes
from pathlib import Path

_ACL_MARKER = ".acl-locked"


def ensure_private_dir(directory: Path) -> Path:
    """Create directory and lock NTFS permissions to the current Windows user only (idempotent)."""
    directory.mkdir(parents=True, exist_ok=True)
    if sys.platform != "win32":
        try:
            os.chmod(directory, 0o700)
        except OSError:
            pass
        return directory

    marker = directory / _ACL_MARKER
    if marker.exists():
        return directory

    user = os.environ.get("USERNAME")
    if user:
        domain = os.environ.get("USERDOMAIN")
        principal = f"{domain}\\{user}" if domain else user
        try:
            res = subprocess.run(
                [
                    "icacls",
                    str(directory),
                    "/inheritance:r",
                    "/grant:r",
                    f"{principal}:(OI)(CI)F",
                ],
                capture_output=True,
                text=True,
                check=False,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            if res.returncode == 0:
                try:
                    marker.write_text("locked\n", encoding="utf-8")
                except OSError:
                    pass
        except OSError:
            pass
    return directory


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def dpapi_available() -> bool:
    return sys.platform == "win32"


def dpapi_encrypt(plaintext: str) -> bytes:
    """Encrypt UTF-8 text with Windows DPAPI (CurrentUser scope, no password required)."""
    raw = plaintext.encode("utf-8")
    if sys.platform != "win32":
        raise RuntimeError("DPAPI encryption is only available on Windows.")
    if not raw:
        return b""

    crypt32 = ctypes.windll.crypt32  # type: ignore[attr-defined]
    kernel32 = ctypes.windll.kernel32  # type: ignore[attr-defined]

    buf = ctypes.create_string_buffer(raw, len(raw))
    in_blob = _DATA_BLOB(len(raw), buf)
    out_blob = _DATA_BLOB()
    # CRYPTPROTECT_UI_FORBIDDEN = 0x01
    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        "SpeedlookoorBodyCache",
        None,
        None,
        None,
        0x01,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise OSError(ctypes.get_last_error(), "CryptProtectData failed")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def dpapi_decrypt(ciphertext: bytes) -> str:
    """Decrypt Windows DPAPI bytes back to UTF-8 text."""
    if not ciphertext:
        return ""
    if sys.platform != "win32":
        raise RuntimeError("DPAPI decryption is only available on Windows.")

    crypt32 = ctypes.windll.crypt32  # type: ignore[attr-defined]
    kernel32 = ctypes.windll.kernel32  # type: ignore[attr-defined]

    buf = ctypes.create_string_buffer(ciphertext, len(ciphertext))
    in_blob = _DATA_BLOB(len(ciphertext), buf)
    out_blob = _DATA_BLOB()
    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        None,
        None,
        None,
        None,
        0x01,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise OSError(ctypes.get_last_error(), "CryptUnprotectData failed")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData).decode("utf-8", errors="replace")
    finally:
        kernel32.LocalFree(out_blob.pbData)


def find_pythonw() -> str:
    """Resolve absolute path to pythonw.exe (avoids console window flash and PATH hijacking)."""
    exe = Path(sys.executable).resolve()
    pythonw = exe.with_name("pythonw.exe")
    return str(pythonw if pythonw.exists() else exe)


TASK_NAME = "SpeedlookoorSync"


def install_sync_task(
    *,
    interval_minutes: int = 5,
    mailboxes: list[str] | None = None,
    all_mailboxes: bool = False,
    folders: list[str] | None = None,
    cache_bodies: bool = False,
    reconcile_minutes: int = 30,
    working_dir: Path | None = None,
) -> tuple[str, str]:
    """Register a least-privilege current-user Windows Scheduled Task for silent delta sync.

    Only runs when Outlook is already open (`--if-running`), never launches Outlook,
    and runs via absolute `pythonw.exe` with zero console window.
    """
    if sys.platform != "win32":
        raise RuntimeError("Scheduled Task installation is Windows-only.")
    if interval_minutes < 1 or interval_minutes > 1439:
        raise ValueError("interval_minutes must be between 1 and 1439.")

    pyw = find_pythonw()
    arg_parts = ["-m", "speedlookoor", "sync", "--if-running", "--reconcile-every", str(reconcile_minutes)]
    if all_mailboxes:
        arg_parts.append("--all-mailboxes")
    elif mailboxes:
        for mb in mailboxes:
            arg_parts.extend(["-m", mb])
    if folders:
        for f in folders:
            arg_parts.extend(["-f", f])
    if cache_bodies:
        arg_parts.append("--cache-bodies")

    def _ps_quote(s: str) -> str:
        return "'" + s.replace("'", "''") + "'"

    # Join args safely for ScheduledTaskAction -Argument
    def _arg_quote(a: str) -> str:
        if any(c in a for c in ' \t"'):
            return '"' + a.replace('"', '\\"') + '"'
        return a

    arg_str = " ".join(_arg_quote(a) for a in arg_parts)
    cwd_str = str((working_dir or Path.cwd()).resolve())

    ps_script = (
        f"$action = New-ScheduledTaskAction -Execute {_ps_quote(pyw)} "
        f"-Argument {_ps_quote(arg_str)} -WorkingDirectory {_ps_quote(cwd_str)}; "
        f"$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) "
        f"-RepetitionInterval (New-TimeSpan -Minutes {int(interval_minutes)}); "
        f"$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries "
        f"-DontStopIfGoingOnBatteries -MultipleInstances IgnoreNew "
        f"-ExecutionTimeLimit (New-TimeSpan -Minutes 2) -Hidden; "
        f"Register-ScheduledTask -TaskName {_ps_quote(TASK_NAME)} -Action $action "
        f"-Trigger $trigger -Settings $settings -Force | Out-Null"
    )
    res = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        capture_output=True,
        text=True,
        check=False,
    )
    if res.returncode != 0:
        raise RuntimeError(f"Failed to register task '{TASK_NAME}': {res.stderr.strip() or res.stdout.strip()}")
    return TASK_NAME, f"{pyw} {arg_str}"


def uninstall_sync_task() -> bool:
    """Remove the SpeedlookoorSync Windows Scheduled Task if present."""
    if sys.platform != "win32":
        raise RuntimeError("Scheduled Task removal is Windows-only.")
    ps_script = (
        f"$t = Get-ScheduledTask -TaskName '{TASK_NAME}' -ErrorAction SilentlyContinue; "
        f"if ($t) {{ Unregister-ScheduledTask -TaskName '{TASK_NAME}' -Confirm:$false; 'REMOVED' }} "
        f"else {{ 'NOT_FOUND' }}"
    )
    res = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        capture_output=True,
        text=True,
        check=False,
    )
    if res.returncode != 0:
        raise RuntimeError(f"Failed to remove task '{TASK_NAME}': {res.stderr.strip()}")
    return "REMOVED" in res.stdout
