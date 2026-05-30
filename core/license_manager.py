"""
EfficientToolKit — License & Configuration Manager
Handles encrypted license storage, activation validation, and user config.

Storage layout  (%APPDATA%\\EfficientToolKit\\):
    session.bin   – Fernet encryption key  (looks like a binary session file)
    license.json  – Fernet-encrypted JSON  (all sensitive data)
    config.json   – Plain JSON             (non-sensitive user preferences)
"""

from __future__ import annotations
import json
import hashlib
import datetime
import os
from pathlib import Path

# ── Fernet encryption ─────────────────────────────────────────────────────────
try:
    from cryptography.fernet import Fernet, InvalidToken
    FERNET_OK = True
except ImportError:
    FERNET_OK = False
    Fernet       = None        # type: ignore
    InvalidToken = Exception   # type: ignore

# ── App data paths ─────────────────────────────────────────────────────────────
APPDATA_DIR  = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming")) / "EfficientToolKit"
KEY_FILE     = APPDATA_DIR / "session.bin"
LICENSE_FILE = APPDATA_DIR / "license.json"
CONFIG_FILE  = APPDATA_DIR / "config.json"

# ── Constants ─────────────────────────────────────────────────────────────────
DUMMY_OTP              = "12345"
DUMMY_ACTIVATION_CODE  = "ABCDE12345Z"
DEFAULT_TRIAL_CODE     = "ADMIN-ACTIVATE"
TRIAL_DAYS             = 30
PROFESSIONAL_MONTHS    = 12

# Developer / Grievance Officer details
DEV_NAME    = "CA Pranav P Tulshyan"
DEV_FIRM    = "PP Tulshyan & Co"
DEV_EMAIL   = "PPtulshyan@gmail.com"
DEV_PHONE   = "+91-7464098001"
DEV_WEBSITE = "efficientcorporates.in"


# ─────────────────────────────────────────────────────────────────────────────
# Internal helpers
# ─────────────────────────────────────────────────────────────────────────────

def _ensure_appdata() -> None:
    APPDATA_DIR.mkdir(parents=True, exist_ok=True)


def _get_or_create_key() -> bytes:
    _ensure_appdata()
    if KEY_FILE.exists():
        return KEY_FILE.read_bytes()
    if not FERNET_OK:
        raise RuntimeError("cryptography package not installed.")
    key = Fernet.generate_key()
    KEY_FILE.write_bytes(key)
    return key


def _encrypt(data: dict) -> bytes:
    if not FERNET_OK:
        raise RuntimeError("cryptography package not installed.")
    key = _get_or_create_key()
    return Fernet(key).encrypt(json.dumps(data, ensure_ascii=False).encode("utf-8"))


def _decrypt(raw: bytes) -> dict:
    if not FERNET_OK:
        raise RuntimeError("cryptography package not installed.")
    key = _get_or_create_key()
    return json.loads(Fernet(key).decrypt(raw).decode("utf-8"))


# ─────────────────────────────────────────────────────────────────────────────
# Password utilities
# ─────────────────────────────────────────────────────────────────────────────

def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def verify_password(password: str, stored_hash: str) -> bool:
    return hash_password(password) == stored_hash


# ─────────────────────────────────────────────────────────────────────────────
# License (sensitive — stored encrypted)
# ─────────────────────────────────────────────────────────────────────────────

def license_exists() -> bool:
    return LICENSE_FILE.exists() and KEY_FILE.exists()


def load_license() -> dict | None:
    if not license_exists():
        return None
    try:
        return _decrypt(LICENSE_FILE.read_bytes())
    except Exception:
        return None


def save_license(data: dict) -> None:
    _ensure_appdata()
    LICENSE_FILE.write_bytes(_encrypt(data))


def delete_license() -> None:
    for f in (LICENSE_FILE, KEY_FILE):
        try:
            if f.exists():
                f.unlink()
        except Exception:
            pass


# ─────────────────────────────────────────────────────────────────────────────
# Config (non-sensitive — stored as plain JSON)
# ─────────────────────────────────────────────────────────────────────────────

_DEFAULT_CONFIG: dict = {
    "logged_in":             True,
    "default_output_folder": "",
    "credentials":           {},
    "api_config":            {},
}


def load_config() -> dict:
    if not CONFIG_FILE.exists():
        return dict(_DEFAULT_CONFIG)
    try:
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return dict(_DEFAULT_CONFIG)


def save_config(data: dict) -> None:
    _ensure_appdata()
    CONFIG_FILE.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def delete_config() -> None:
    try:
        if CONFIG_FILE.exists():
            CONFIG_FILE.unlink()
    except Exception:
        pass


# ─────────────────────────────────────────────────────────────────────────────
# Subscription helpers
# ─────────────────────────────────────────────────────────────────────────────

def is_subscription_active(lic: dict) -> bool:
    try:
        end = datetime.date.fromisoformat(lic["subscription_end"])
        return datetime.date.today() <= end
    except Exception:
        return False


def days_remaining(lic: dict) -> int:
    try:
        end   = datetime.date.fromisoformat(lic["subscription_end"])
        delta = end - datetime.date.today()
        return max(0, delta.days)
    except Exception:
        return 0


def _add_months(d: datetime.date, months: int) -> datetime.date:
    month = d.month - 1 + months
    year  = d.year + month // 12
    month = month % 12 + 1
    day   = min(d.day, [31,28+int((year%4==0 and year%100!=0)or year%400==0),
                         31,30,31,30,31,31,30,31,30,31][month-1])
    return datetime.date(year, month, day)


# ─────────────────────────────────────────────────────────────────────────────
# OTP & activation validation  (dummy — swap for real API later)
# ─────────────────────────────────────────────────────────────────────────────

def validate_otp(entered: str) -> bool:
    return entered.strip() == DUMMY_OTP


def validate_activation_code(code: str) -> bool:
    return code.strip().upper() == DUMMY_ACTIVATION_CODE.upper()


# ─────────────────────────────────────────────────────────────────────────────
# License creation / upgrade
# ─────────────────────────────────────────────────────────────────────────────

def create_trial_license(
    email: str,
    phone: str,
    password: str,
    consent_timestamp: str,
) -> dict:
    today = datetime.date.today()
    return {
        "email":              email.strip().lower(),
        "phone":              phone.strip(),
        "password_hash":      hash_password(password),
        "activation_code":    DEFAULT_TRIAL_CODE,
        "plan":               "Trial",
        "licensed_to":        "",
        "subscription_start": str(today),
        "subscription_end":   str(today + datetime.timedelta(days=TRIAL_DAYS)),
        "otp_verified":       True,
        "consent_given":      True,
        "consent_timestamp":  consent_timestamp,
    }


def upgrade_to_professional(lic: dict, code: str) -> dict:
    today = datetime.date.today()
    lic["activation_code"]    = code.strip().upper()
    lic["plan"]               = "Professional"
    lic["subscription_start"] = str(today)
    lic["subscription_end"]   = str(_add_months(today, PROFESSIONAL_MONTHS))
    return lic


# ─────────────────────────────────────────────────────────────────────────────
# App state check  (called on every launch)
# ─────────────────────────────────────────────────────────────────────────────

def check_app_state() -> dict:
    """
    Returns a dict:
        state   : "fresh" | "logged_out" | "active" | "expired"
        license : dict | None
        config  : dict
    """
    cfg = load_config()

    if not license_exists():
        return {"state": "fresh", "license": None, "config": cfg}

    lic = load_license()
    if lic is None:
        return {"state": "fresh", "license": None, "config": cfg}

    if not cfg.get("logged_in", True):
        return {"state": "logged_out", "license": lic, "config": cfg}

    if is_subscription_active(lic):
        return {"state": "active", "license": lic, "config": cfg}

    return {"state": "expired", "license": lic, "config": cfg}
