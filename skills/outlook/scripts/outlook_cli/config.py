"""Paths, configuration, timezone detection, and encrypted cross-platform credential store."""

from __future__ import annotations

import ctypes
import ctypes.wintypes as wintypes
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

KEYCHAIN_SERVICE = "antigravity-outlook-plugin"
KEYCHAIN_ACCOUNT = "accounts"

_WINDOWS_TZ_MAP: dict[str, str] = {
    "China Standard Time": "Asia/Shanghai",
    "Taipei Standard Time": "Asia/Taipei",
    "Singapore Standard Time": "Asia/Singapore",
    "Tokyo Standard Time": "Asia/Tokyo",
    "Korea Standard Time": "Asia/Seoul",
    "India Standard Time": "Asia/Kolkata",
    "GMT Standard Time": "Europe/London",
    "W. Europe Standard Time": "Europe/Berlin",
    "Romance Standard Time": "Europe/Paris",
    "Central European Standard Time": "Europe/Warsaw",
    "Eastern Standard Time": "America/New_York",
    "Central Standard Time": "America/Chicago",
    "Mountain Standard Time": "America/Denver",
    "Pacific Standard Time": "America/Los_Angeles",
    "AUS Eastern Standard Time": "Australia/Sydney",
    "UTC": "UTC",
}


def ensure_utf8_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def die(msg: str, code: int = 1) -> None:
    print(f"error: {msg}", file=sys.stderr)
    sys.exit(code)


def data_dir() -> Path:
    app_data = os.environ.get("ANTIGRAVITY_APP_DATA_DIR")
    base = Path(app_data) if app_data else (Path.home() / ".gemini" / "antigravity")
    d = base / "plugin_data" / "outlook"
    d.mkdir(parents=True, exist_ok=True)
    return d


def config_path() -> Path:
    return data_dir() / "config.json"


def store_path() -> Path:
    return data_dir() / ("accounts.dpapi" if os.name == "nt" else "accounts.json")


def plugin_root() -> Path:
    # Lives at <plugin_root>/skills/outlook/scripts/outlook_cli/config.py
    return Path(__file__).resolve().parents[4]


def auth_manifest_path() -> Path:
    return plugin_root() / "auth.json"


# --- Windows DPAPI encryption ---


class _DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def _dpapi_protect(plaintext: bytes) -> bytes:
    if os.name != "nt":
        return plaintext
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    buf = ctypes.create_string_buffer(plaintext, len(plaintext))
    in_blob = _DATA_BLOB(len(plaintext), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = _DATA_BLOB()
    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob), "AntigravityOutlookAccounts", None, None, None, 0x1, ctypes.byref(out_blob)
    )
    if not ok:
        raise OSError("Windows DPAPI CryptProtectData failed")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


def _dpapi_unprotect(ciphertext: bytes) -> bytes:
    if os.name != "nt":
        return ciphertext
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        ctypes.POINTER(wintypes.LPWSTR),
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    buf = ctypes.create_string_buffer(ciphertext, len(ciphertext))
    in_blob = _DATA_BLOB(len(ciphertext), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out_blob = _DATA_BLOB()
    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob), None, None, None, None, 0x1, ctypes.byref(out_blob)
    )
    if not ok:
        raise OSError("Windows DPAPI CryptUnprotectData failed (re-run `outlook auth login`)")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(out_blob.pbData)


# --- macOS Keychain & Linux Secret Service helpers (best-effort, zero third-party deps) ---


def _use_os_keyring() -> bool:
    if os.environ.get("OUTLOOK_CLI_DISABLE_KEYRING", "").strip().lower() in ("1", "true", "yes"):
        return False
    # When tests or users override ANTIGRAVITY_APP_DATA_DIR, keep state isolated to that folder.
    if os.environ.get("ANTIGRAVITY_APP_DATA_DIR"):
        return False
    return sys.platform == "darwin" or (
        sys.platform.startswith("linux")
        and bool(os.environ.get("DBUS_SESSION_BUS_ADDRESS"))
        and bool(shutil.which("secret-tool"))
    )


def _keyring_read() -> bytes | None:
    if not _use_os_keyring():
        return None
    try:
        if sys.platform == "darwin" and shutil.which("security"):
            proc = subprocess.run(
                ["security", "find-generic-password", "-s", KEYCHAIN_SERVICE, "-a", KEYCHAIN_ACCOUNT, "-w"],
                capture_output=True,
                text=True,
                timeout=5,
            )
            if proc.returncode == 0 and proc.stdout.strip():
                return bytes.fromhex(proc.stdout.strip())
        elif sys.platform.startswith("linux") and shutil.which("secret-tool"):
            proc = subprocess.run(
                ["secret-tool", "lookup", "service", KEYCHAIN_SERVICE, "account", KEYCHAIN_ACCOUNT],
                capture_output=True,
                text=True,
                timeout=5,
            )
            if proc.returncode == 0 and proc.stdout.strip():
                return proc.stdout.strip().encode("utf-8")
    except Exception:
        pass
    return None


def _keyring_write(payload: bytes) -> bool:
    if not _use_os_keyring():
        return False
    try:
        if sys.platform == "darwin" and shutil.which("security"):
            proc = subprocess.run(
                [
                    "security",
                    "add-generic-password",
                    "-U",
                    "-s",
                    KEYCHAIN_SERVICE,
                    "-a",
                    KEYCHAIN_ACCOUNT,
                    "-w",
                    payload.hex(),
                ],
                capture_output=True,
                text=True,
                timeout=5,
            )
            return proc.returncode == 0
        if sys.platform.startswith("linux") and shutil.which("secret-tool"):
            proc = subprocess.run(
                [
                    "secret-tool",
                    "store",
                    "--label=Antigravity Outlook Accounts",
                    "service",
                    KEYCHAIN_SERVICE,
                    "account",
                    KEYCHAIN_ACCOUNT,
                ],
                input=payload.decode("utf-8"),
                capture_output=True,
                text=True,
                timeout=5,
            )
            return proc.returncode == 0
    except Exception:
        pass
    return False


def _keyring_delete() -> bool:
    if not _use_os_keyring():
        return False
    try:
        if sys.platform == "darwin" and shutil.which("security"):
            proc = subprocess.run(
                ["security", "delete-generic-password", "-s", KEYCHAIN_SERVICE, "-a", KEYCHAIN_ACCOUNT],
                capture_output=True,
                text=True,
                timeout=5,
            )
            return proc.returncode == 0
        if sys.platform.startswith("linux") and shutil.which("secret-tool"):
            proc = subprocess.run(
                ["secret-tool", "clear", "service", KEYCHAIN_SERVICE, "account", KEYCHAIN_ACCOUNT],
                capture_output=True,
                text=True,
                timeout=5,
            )
            return proc.returncode == 0
    except Exception:
        pass
    return False


# --- Timezone detection ---


def detect_system_timezone() -> str:
    env_tz = (os.environ.get("TZ") or "").strip()
    if env_tz and "/" in env_tz:
        return env_tz
    if os.name == "nt":
        try:
            import winreg  # type: ignore[import-not-found]

            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SYSTEM\CurrentControlSet\Control\TimeZoneInformation",
            ) as k:
                win_tz = str(winreg.QueryValueEx(k, "TimeZoneKeyName")[0] or "").strip()
                if win_tz:
                    return _WINDOWS_TZ_MAP.get(win_tz, win_tz)
        except Exception:
            pass
    else:
        try:
            real = os.path.realpath("/etc/localtime")
            if "zoneinfo/" in real:
                cand = real.split("zoneinfo/", 1)[1].strip("/")
                if cand:
                    return cand
        except Exception:
            pass
        try:
            etc_tz = Path("/etc/timezone")
            if etc_tz.is_file():
                cand = etc_tz.read_text(encoding="utf-8").strip()
                if cand:
                    return cand
        except Exception:
            pass
    return "UTC"


def effective_timezone(cfg: dict[str, Any], explicit: str | None = None) -> str:
    if explicit and explicit.strip():
        return explicit.strip()
    configured = (cfg.get("timezone") or "").strip()
    if not configured or configured.lower() == "auto":
        return detect_system_timezone()
    return configured


# --- Config & Multi-Account Store ---


def load_config() -> dict[str, Any]:
    p = config_path()
    cfg: dict[str, Any] = {}
    if p.exists():
        try:
            cfg = json.loads(p.read_text(encoding="utf-8"))
        except Exception as e:
            die(f"Corrupted config file {p}: {e}")
    cfg.setdefault("client_id", "")
    cfg.setdefault("tenant", "consumers")
    cfg.setdefault("cloud", "global")
    cfg.setdefault("readonly", False)
    cfg.setdefault("timezone", "auto")
    cfg.setdefault("auth_mode", "single_user_fallback")
    if os.environ.get("OUTLOOK_CLI_CLIENT_ID"):
        cfg["client_id"] = os.environ["OUTLOOK_CLI_CLIENT_ID"].strip()
    if os.environ.get("OUTLOOK_CLI_TENANT_ID"):
        cfg["tenant"] = os.environ["OUTLOOK_CLI_TENANT_ID"].strip()
    return cfg


def save_config(cfg: dict[str, Any]) -> None:
    config_path().write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load_store() -> dict[str, Any]:
    if os.name != "nt":
        raw_kr = _keyring_read()
        if raw_kr is not None:
            data = json.loads(raw_kr.decode("utf-8"))
            data.setdefault("active", "")
            data.setdefault("accounts", {})
            return data
    p = store_path()
    if not p.exists():
        return {"active": "", "accounts": {}}
    plaintext = _dpapi_unprotect(p.read_bytes())
    data = json.loads(plaintext.decode("utf-8"))
    data.setdefault("active", "")
    data.setdefault("accounts", {})
    return data


def save_store(store: dict[str, Any]) -> None:
    payload = json.dumps(store, ensure_ascii=False).encode("utf-8")
    p = store_path()
    if os.name != "nt" and _keyring_write(payload):
        if p.exists():
            p.unlink()
        return
    p.write_bytes(_dpapi_protect(payload))
    if os.name != "nt":
        os.chmod(p, 0o600)


def clear_store() -> bool:
    removed = _keyring_delete()
    p = store_path()
    if p.exists():
        p.unlink()
        removed = True
    return removed


def _selected_account_key(store: dict[str, Any], explicit: str | None = None) -> str:
    env_acc = os.environ.get("OUTLOOK_ACCOUNT") or os.environ.get("AGY_ACCOUNT")
    target = (explicit or env_acc or store.get("active") or "").strip().lower()
    accounts: dict[str, Any] = store.get("accounts") or {}
    if not accounts:
        die("Not signed in to Outlook. Run `outlook auth login` first.")
    if target and target in accounts:
        return target
    if target:
        for k in accounts:
            if k.lower() == target:
                return k
        die(f"Account '{target}' not found. Signed-in accounts: {', '.join(accounts.keys())}")
    return next(iter(accounts.keys()))
