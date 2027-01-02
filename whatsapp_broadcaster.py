# WhatsApp Smart Broadcaster V3.1 — Hardened Human-Behavior Edition
#
# Patches in V3.1:
#   • Scoped New Chat drawer lookup (eliminates accidental #pane-side inbox clicks)
#   • 3-tier Active Chat Verification before every send (blocks wrong-customer sends)
#   • Fitts's-law + minimum-jerk ease-in/ease-out mouse trajectories with subtle overshoot
#
# Requirements:
#   pip install pandas openpyxl playwright pillow gspread pywinauto

import csv
import math
import os
import re
import sys
import json
import time
import queue
import random
import shutil
import socket
import sqlite3
import tempfile
import threading
from datetime import datetime
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, simpledialog, ttk
from playwright.sync_api import (
    sync_playwright,
    Error as PlaywrightError,
    TimeoutError as PlaywrightTimeoutError,
)

try:
    import gspread
except ImportError:
    gspread = None

try:
    from PIL import Image
except ImportError:
    Image = None

try:
    from pywinauto import Desktop as WinDesktop, mouse as win_mouse, keyboard as win_keyboard
    PYWINAUTO_AVAILABLE = sys.platform == "win32"
except ImportError:
    WinDesktop = None
    win_mouse = None
    win_keyboard = None
    PYWINAUTO_AVAILABLE = False

# Ensures script or PyInstaller .exe reads/writes state files in its own folder
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "campaign_config.json")
PRESETS_FILE = os.path.join(BASE_DIR, "message_presets.json")
DB_FILE = os.path.join(BASE_DIR, "broadcaster_history.db")
SERVICE_ACCOUNT_FILE = os.path.join(BASE_DIR, "service_account.json")
LOG_DIR = os.path.join(BASE_DIR, "logs")
EXPORT_DIR = os.path.join(BASE_DIR, "exports")

OPT_OUT_KEYWORDS = {
    "stop", "please stop", "stop it", "stop messages", "stop updates",
    "unsubscribe", "opt out", "opt-out", "optout", "cancel", "remove",
    "remove me", "no more", "dont send", "don't send", "do not send",
    "band karo", "band kro", "mat bhejo", "na bhejo", "msg mat karo",
}

SUPPORTED_EXTS = {".xlsx", ".xls", ".csv", ".tsv", ".txt", ".ods", ".json", ".vcf"}

COLUMN_ALIASES = {
    "Name": ["name", "customer name", "full name", "contact name", "client name",
             "display name", "customer", "client"],
    "Phone": ["phone", "phone number", "phone no", "mobile", "mobile number", "mobile no",
              "mobile phone", "cell", "cell phone", "whatsapp", "whatsapp number",
              "whatsapp no", "contact number", "contact no", "telephone", "tel",
              "number", "phone 1 value"],
    "Subscribed": ["subscribed", "subscribe", "subscription", "opt in", "optin", "consent"],
    "Tags": ["tags", "tag", "category", "segment", "group", "type", "label", "labels"],
}
SUBSCRIBED_VALUES = {"yes", "y", "true", "1"}

OPT_OUT_FOOTER = (
    "_{Don't want|Tired of|To stop} these {updates|alerts|messages}? "
    "Reply *STOP* to {opt out|unsubscribe}._"
)

ENGINE_MODES = [
    "Auto (Desktop -> Browser)",
    "Desktop Only (Windows)",
    "Browser Only (Playwright SPA)",
]

QWERTY_NEIGHBORS = {
    "a": "qwsz", "b": "vghn", "c": "xdfv", "d": "serfcx", "e": "wsdr",
    "f": "drtgvc", "g": "ftyhbv", "h": "gyujnb", "i": "ujko", "j": "huikmn",
    "k": "jiolm", "l": "kop", "m": "njk", "n": "bhjm", "o": "iklp",
    "p": "ol", "q": "wa", "r": "edft", "s": "awedxz", "t": "rfgy",
    "u": "yhji", "v": "cfgb", "w": "qase", "x": "zsdc", "y": "tghu", "z": "asx",
}

STATIC_NEW_CHAT_ITEMS = {
    "new group", "new contact", "new community", "new broadcast",
    "back", "cancel", "clear", "search",
}

DEFAULT_PRESETS = {
    "Media Only (No Caption)": "",
    "Back-in-Stock Alert": (
        "{Hi|Hello|Namaste} {Name}! 👋\n\n"
        "Jo *{Pending_Item}* aapne pucha tha, woh ab Karol Bagh stock mein ready aa gaya hai.\n"
        "Price ya order ke liye reply karein — same-day dispatch available hai!"
    ),
    "Clearance / Bundle Deal": (
        "{Hi|Hello} {Name}! ⚡\n\n"
        "Iss hafte hamare Karol Bagh warehouse par *{Product}* par special clearance offer hai.\n"
        "Latest rate aur GST bill details ke liye reply karein."
    ),
    "Day-7 Post-Purchase Check-in": (
        "{Hi|Hello|Namaste} {Name} bhai,\n\n"
        "Umeed hai aapka order safely pahunch gaya hoga aur badhiya kaam kar raha hai. "
        "Koi setup help ya consumables (flux, paste, wire, stencils) chahiye ho toh seedha message karein!"
    ),
}

DEFAULT_CONFIG = {
    "data_source": os.path.join(BASE_DIR, "customers.xlsx"),
    "campaign_id": "Campaign_2027_01",
    "tag_filter": "",
    "engine_mode": ENGINE_MODES[0],
    "message_template": "",
    "selected_preset": "Media Only (No Caption)",
    "image_path": "",
    "daily_limit": 80,
    "country_code": "91",
    "optout_footer": False,
    "image_jitter": True,
    "skip_active_chats": True,
    "cooldown_24h": True,
    "daily_cap_jitter": True,
    "business_hours_enabled": True,
    "business_start": "10:00",
    "business_end": "20:30",
    "test_phone": "",
    "session_dir": "",
    "browser": "auto",
}

COLORS = {
    "bg": "#F0F2F5", "card": "#FFFFFF", "border": "#DCE0E4",
    "header": "#075E54", "header_sub": "#CDE9E4",
    "primary": "#128C7E", "primary_dark": "#0B6F63", "accent": "#25D366",
    "warn": "#D97706", "warn_dark": "#B45309",
    "danger": "#E5484D", "danger_dark": "#C93C41",
    "secondary": "#E9EDEF", "secondary_dark": "#D9DEE1",
    "text": "#111B21", "muted": "#667781", "ok": "#1B8A4B", "err": "#D64545",
    "log_bg": "#0B141A", "log_fg": "#E9EDEF", "log_ts": "#667781", "log_muted": "#8696A0",
    "log_ok": "#25D366", "log_warn": "#FFC857", "log_err": "#FF6B6B",
}
FONT = ("Segoe UI", 10)
FONT_BOLD = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)
FONT_TITLE = ("Segoe UI", 10, "bold")


class DesktopUnavailableError(RuntimeError):
    """Raised when WhatsApp Desktop cannot be attached or controlled via UIA."""


# ---------------------------------------------------------------------------
# Atomic JSON Config & Presets
# ---------------------------------------------------------------------------
def _atomic_write_json(path: str, payload: dict):
    parent = os.path.dirname(os.path.abspath(path)) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".tmp_", suffix=".json", dir=parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=4, ensure_ascii=False)
        os.replace(tmp_path, path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def load_config() -> dict:
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return {**DEFAULT_CONFIG, **json.load(f)}
        except (json.JSONDecodeError, OSError):
            pass
    return DEFAULT_CONFIG.copy()


def save_config(cfg: dict):
    _atomic_write_json(CONFIG_FILE, cfg)


def load_presets() -> dict:
    if os.path.exists(PRESETS_FILE):
        try:
            with open(PRESETS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and data:
                return data
        except (json.JSONDecodeError, OSError):
            pass
    _atomic_write_json(PRESETS_FILE, DEFAULT_PRESETS)
    return DEFAULT_PRESETS.copy()


def save_presets(presets: dict):
    _atomic_write_json(PRESETS_FILE, presets)


# ---------------------------------------------------------------------------
# Fitts's-Law + Minimum-Jerk Human Mouse Kinematics
# ---------------------------------------------------------------------------
def generate_fitts_trajectory(sx: float, sy: float, tx: float, ty: float, target_w: float, target_h: float):
    """
    Returns a list of (x, y, dt_seconds) waypoints following:
      - Fitts's Law total duration: MT = a + b * log2(D / W + 1)
      - Minimum-jerk ease-in / ease-out velocity profile: s(u) = 10u^3 - 15u^4 + 6u^5
      - Curved quadratic Bezier arc + damped mid-flight micro-tremor
      - Occasional subtle 4–8px overshoot + corrective pull-in on longer moves
    """
    dist = math.hypot(tx - sx, ty - sy)
    if dist < 2.0:
        return [(tx, ty, random.uniform(0.03, 0.06))]

    eff_w = max(8.0, min(float(target_w), float(target_h)))
    index_of_difficulty = math.log2(dist / eff_w + 1.0)
    total_mt = (0.14 + 0.085 * index_of_difficulty) * random.uniform(0.88, 1.18)
    total_mt = max(0.16, min(0.62, total_mt))

    # Optional natural overshoot on longer glides (> 260px)
    overshoot = dist > 260.0 and random.random() < 0.25
    if overshoot:
        ux, uy = (tx - sx) / dist, (ty - sy) / dist
        over_dist = random.uniform(4.0, 8.5)
        main_tx = tx + ux * over_dist + random.uniform(-2.0, 2.0)
        main_ty = ty + uy * over_dist + random.uniform(-2.0, 2.0)
        main_mt = total_mt * 0.84
        corr_mt = total_mt * 0.16
    else:
        main_tx, main_ty = tx, ty
        main_mt, corr_mt = total_mt, 0.0

    # Perpendicular arc bow scaled to distance
    ux, uy = (main_tx - sx) / max(1.0, dist), (main_ty - sy) / max(1.0, dist)
    px, py = -uy, ux
    bow = random.uniform(-1.0, 1.0) * min(55.0, max(10.0, dist * 0.14))
    cx = (sx + main_tx) / 2.0 + px * bow
    cy = (sy + main_ty) / 2.0 + py * bow

    steps = max(12, min(34, int(dist / 22.0) + random.randint(5, 9)))
    base_dt = main_mt / steps
    points = []

    for i in range(1, steps + 1):
        u = i / steps
        # Minimum-jerk polynomial: velocity = 0 at u=0 and u=1, peak at u=0.5
        s = (10.0 * (u ** 3)) - (15.0 * (u ** 4)) + (6.0 * (u ** 5))
        bx = ((1.0 - s) ** 2) * sx + 2.0 * (1.0 - s) * s * cx + (s ** 2) * main_tx
        by = ((1.0 - s) ** 2) * sy + 2.0 * (1.0 - s) * s * cy + (s ** 2) * main_ty

        # Attenuated hand tremor in mid-flight (zero at start and end)
        tremor = math.sin(math.pi * u) * 1.4
        bx += random.uniform(-tremor, tremor)
        by += random.uniform(-tremor, tremor)
        dt = base_dt * random.uniform(0.82, 1.18)
        points.append((max(0.0, bx), max(0.0, by), dt))

    if overshoot:
        corr_steps = random.randint(3, 5)
        corr_dt = corr_mt / corr_steps
        for j in range(1, corr_steps + 1):
            u = j / corr_steps
            s = (3.0 * (u ** 2)) - (2.0 * (u ** 3))
            rx = main_tx + (tx - main_tx) * s
            ry = main_ty + (ty - main_ty) * s
            points.append((max(0.0, rx), max(0.0, ry), corr_dt * random.uniform(0.85, 1.15)))

    return points


# ---------------------------------------------------------------------------
# Spintax, Placeholders, Phone & Media Helpers
# ---------------------------------------------------------------------------
def _norm_header(text) -> str:
    return re.sub(r"[\s_\-]+", " ", str(text).strip().lower())


def spin_text(template: str) -> str:
    """Spins only {a|b} blocks containing a pipe, leaving {Name} placeholders untouched."""
    pattern = re.compile(r"\{([^{}]*\|[^{}]*)\}")
    while True:
        match = pattern.search(template)
        if not match:
            break
        options = match.group(1).split("|")
        template = template[:match.start()] + random.choice(options) + template[match.end():]
    return template


def render_message(template: str, row_values: dict, append_optout: bool) -> str:
    body = spin_text(template.strip()) if template and template.strip() else ""
    if body:
        norm_row = {_norm_header(k): str(v).strip() for k, v in row_values.items()}

        def replace_placeholder(match):
            raw_key = match.group(1).strip()
            key = _norm_header(raw_key)
            if key in norm_row:
                val = norm_row[key]
                return "there" if (not val and key == "name") else val
            return match.group(0)

        body = re.sub(r"\{([^{}|]+)\}", replace_placeholder, body).strip()

    if append_optout:
        footer = spin_text(OPT_OUT_FOOTER)
        if body:
            if "stop" not in body.lower():
                body = f"{body}\n\n{footer}"
        else:
            body = footer
    return body


def is_subscribed(value) -> bool:
    return str(value).strip().lower() in SUBSCRIBED_VALUES


def clean_phone(raw, country_code="") -> str:
    """Splits multi-number Indian ERP cells (e.g. '9811012345 / 9811099999') cleanly."""
    text = str(raw).strip()
    if not text:
        return ""
    cleaned_chunks = []
    for chunk in re.split(r"[,;/|\n]+", text):
        p = re.sub(r"\.0+$", "", chunk.strip())
        p = "".join(filter(str.isdigit, p)).lstrip("0")
        if country_code and len(p) == 10:
            p = country_code + p
        if p:
            cleaned_chunks.append(p)
            if 10 <= len(p) <= 15:
                return p
    return cleaned_chunks[0] if cleaned_chunks else ""


def extract_phone_digit_runs(text: str):
    """Finds formatted phone-like digit sequences (>= 8 digits) line by line."""
    runs = []
    for line in (text or "").splitlines():
        for m in re.finditer(r"[\+\d][\d\s\-\(\)\.]{7,20}\d", line):
            digits = "".join(ch for ch in m.group(0) if ch.isdigit())
            if len(digits) >= 8:
                runs.append(digits)
    return runs


def phone_matches_text(target_phone: str, text: str) -> bool:
    tail = target_phone[-10:] if len(target_phone) >= 10 else target_phone
    if not tail:
        return False
    for digits in extract_phone_digit_runs(text):
        if digits.endswith(tail) or tail in digits:
            return True
    return False


def text_has_conflicting_phone(target_phone: str, text: str) -> bool:
    tail = target_phone[-10:] if len(target_phone) >= 10 else target_phone
    runs = [d for d in extract_phone_digit_runs(text) if len(d) >= 10]
    if not runs:
        return False
    return not any(d.endswith(tail) or tail in d for d in runs)


def parse_tags(raw) -> set:
    return {t.strip().lower() for t in re.split(r"[,;|]+", str(raw or "")) if t.strip()}


def row_matches_tags(row_tags_raw, filter_str: str) -> bool:
    required = parse_tags(filter_str)
    if not required:
        return True
    return bool(parse_tags(row_tags_raw) & required)


def parse_hhmm(value: str) -> int:
    m = re.match(r"^\s*(\d{1,2}):(\d{2})\s*$", str(value or ""))
    if not m:
        raise ValueError(f"Invalid time '{value}'. Use 24-hour HH:MM (e.g. 10:00 or 20:30).")
    hour, minute = int(m.group(1)), int(m.group(2))
    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        raise ValueError(f"Time '{value}' out of range (00:00–23:59).")
    return hour * 60 + minute


def is_within_business_hours(start_str: str, end_str: str) -> bool:
    start_m = parse_hhmm(start_str)
    end_m = parse_hhmm(end_str)
    now = datetime.now()
    now_m = now.hour * 60 + now.minute
    if start_m <= end_m:
        return start_m <= now_m <= end_m
    return now_m >= start_m or now_m <= end_m


def compute_effective_limit(target_limit: int, jitter_enabled: bool) -> int:
    if not jitter_enabled or target_limit < 10:
        return target_limit
    low = max(1, int(round(target_limit * 0.90)))
    high = max(low, int(round(target_limit * 1.05)))
    return random.randint(low, high)


def skewed_inter_contact_delay() -> int:
    """Right-skewed human pacing: mostly 55–120s with occasional natural 2.5–4.5m counter gaps."""
    if random.random() < 0.14:
        return int(round(random.triangular(145, 275, 185)))
    return int(round(random.triangular(52, 130, 78)))


def is_opt_out_text(text: str) -> bool:
    for line in (l.strip() for l in (text or "").splitlines() if l.strip()):
        cleaned = re.sub(r"\s+", " ", line.lower().strip(" .!?,\"'"))
        if cleaned in OPT_OUT_KEYWORDS:
            return True
    return False


def is_today_in_pre_plain_text(pre_plain: str) -> bool:
    if not pre_plain:
        return False
    today = datetime.now()
    candidates = {
        today.strftime("%d/%m/%Y"),
        today.strftime("%m/%d/%Y"),
        f"{today.day}/{today.month}/{today.year}",
        f"{today.month}/{today.day}/{today.year}",
        today.strftime("%Y-%m-%d"),
        today.strftime("%d-%m-%Y"),
        today.strftime("%d/%m/%y"),
        today.strftime("%m/%d/%y"),
    }
    return any(c in pre_plain for c in candidates)


def build_contact_media_bundle(image_files, pdf_files, jitter_enabled: bool, log):
    contact_tmp = tempfile.mkdtemp(prefix="wa_send_")
    out_images, out_pdfs = [], []
    warned_pil = False

    for idx, src in enumerate(image_files):
        base = os.path.splitext(os.path.basename(src))[0]
        is_webp = src.lower().endswith(".webp")
        if Image is not None and (jitter_enabled or is_webp):
            try:
                with Image.open(src) as im:
                    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
                        rgba = im.convert("RGBA")
                        bg = Image.new("RGB", rgba.size, (255, 255, 255))
                        bg.paste(rgba, mask=rgba.split()[-1])
                        rgb = bg
                    else:
                        rgb = im.convert("RGB")

                    if jitter_enabled and rgb.width > 80 and rgb.height > 80:
                        left = random.randint(0, 2)
                        top = random.randint(0, 2)
                        right = rgb.width - random.randint(0, 2)
                        bottom = rgb.height - random.randint(0, 2)
                        rgb = rgb.crop((left, top, right, bottom))

                    quality = random.randint(88, 94) if jitter_enabled else 92
                    dst = os.path.join(contact_tmp, f"{base}_{idx}.jpg")
                    rgb.save(dst, "JPEG", quality=quality, optimize=True)
                    out_images.append(dst)
                    continue
            except Exception as e:
                log(f"⚠️ Image processing fallback for {os.path.basename(src)}: {e}")
        elif Image is None and not warned_pil and (jitter_enabled or is_webp):
            log("⚠️ Pillow not installed — skipping image jitter/.webp conversion (pip install pillow).")
            warned_pil = True

        dst = os.path.join(contact_tmp, os.path.basename(src))
        shutil.copy2(src, dst)
        out_images.append(dst)

    for idx, src in enumerate(pdf_files):
        name = os.path.basename(src)
        dst = os.path.join(contact_tmp, name)
        if os.path.exists(dst):
            stem, ext = os.path.splitext(name)
            dst = os.path.join(contact_tmp, f"{stem}_{idx}{ext}")
        shutil.copy2(src, dst)
        out_pdfs.append(dst)

    return out_images, out_pdfs, contact_tmp


NETWORK_ERROR_MARKERS = (
    "ERR_NAME_NOT_RESOLVED", "ERR_INTERNET_DISCONNECTED", "ERR_NETWORK_CHANGED", "ERR_CONNECTION",
    "ERR_TIMED_OUT", "ERR_ADDRESS_UNREACHABLE", "ERR_PROXY", "ERR_TUNNEL", "Page.goto: Timeout",
)


def internet_ok(host="web.whatsapp.com", timeout=5) -> bool:
    try:
        with socket.create_connection((host, 443), timeout=timeout):
            return True
    except OSError:
        return False


def is_network_error(error) -> bool:
    return any(marker in str(error) for marker in NETWORK_ERROR_MARKERS)


def short_error(error) -> str:
    text = str(error).strip()
    return text.splitlines()[0] if text else type(error).__name__


# ---------------------------------------------------------------------------
# Separate SQLite History & Opt-Out Database (Excel stays 100% read-only)
# ---------------------------------------------------------------------------
class HistoryDB:
    def __init__(self, db_path=DB_FILE):
        self.db_path = db_path
        self._lock = threading.Lock()
        self._init_schema()

    def _connect(self):
        return sqlite3.connect(self.db_path, timeout=15)

    def _init_schema(self):
        with self._lock, self._connect() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS contact_status (
                    phone TEXT PRIMARY KEY,
                    name TEXT,
                    status TEXT NOT NULL,
                    reason TEXT,
                    updated_at TEXT NOT NULL
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS campaign_sends (
                    campaign_id TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    name TEXT,
                    status TEXT NOT NULL,
                    sent_at TEXT NOT NULL,
                    PRIMARY KEY (campaign_id, phone)
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS skipped_events (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    campaign_id TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    name TEXT,
                    reason TEXT NOT NULL,
                    logged_at TEXT NOT NULL
                )
            """)
            conn.commit()

    def get_suppressed_phones(self) -> dict:
        with self._lock, self._connect() as conn:
            rows = conn.execute("SELECT phone, status FROM contact_status").fetchall()
        return {phone: status for phone, status in rows}

    def get_sent_phones(self, campaign_id: str) -> set:
        with self._lock, self._connect() as conn:
            rows = conn.execute(
                "SELECT phone FROM campaign_sends WHERE campaign_id = ?",
                (campaign_id,),
            ).fetchall()
        return {r[0] for r in rows}

    def mark_contact_status(self, phone: str, name: str, status: str, reason: str = ""):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock, self._connect() as conn:
            conn.execute(
                """
                INSERT INTO contact_status (phone, name, status, reason, updated_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(phone) DO UPDATE SET
                    name = excluded.name,
                    status = excluded.status,
                    reason = excluded.reason,
                    updated_at = excluded.updated_at
                """,
                (phone, name, status, reason, now),
            )
            conn.commit()

    def record_send(self, campaign_id: str, phone: str, name: str, status: str = "sent"):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock, self._connect() as conn:
            conn.execute(
                """
                INSERT INTO campaign_sends (campaign_id, phone, name, status, sent_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(campaign_id, phone) DO UPDATE SET
                    name = excluded.name,
                    status = excluded.status,
                    sent_at = excluded.sent_at
                """,
                (campaign_id, phone, name, status, now),
            )
            conn.commit()

    def log_skip(self, campaign_id: str, phone: str, name: str, reason: str):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock, self._connect() as conn:
            conn.execute(
                """
                INSERT INTO skipped_events (campaign_id, phone, name, reason, logged_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                (campaign_id, phone, name, reason, now),
            )
            conn.commit()

    def export_csvs(self, out_dir=EXPORT_DIR):
        os.makedirs(out_dir, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        suppressed_path = os.path.join(out_dir, f"optouts_and_invalid_{stamp}.csv")
        history_path = os.path.join(out_dir, f"campaign_sends_{stamp}.csv")
        skipped_path = os.path.join(out_dir, f"skipped_active_chats_{stamp}.csv")

        with self._lock, self._connect() as conn:
            sup_rows = conn.execute(
                "SELECT phone, name, status, reason, updated_at FROM contact_status ORDER BY updated_at DESC"
            ).fetchall()
            hist_rows = conn.execute(
                "SELECT campaign_id, phone, name, status, sent_at FROM campaign_sends ORDER BY sent_at DESC"
            ).fetchall()
            skip_rows = conn.execute(
                "SELECT campaign_id, phone, name, reason, logged_at FROM skipped_events ORDER BY logged_at DESC"
            ).fetchall()

        with open(suppressed_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["Phone", "Name", "Status", "Reason", "Updated_At"])
            w.writerows(sup_rows)

        with open(history_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["Campaign_ID", "Phone", "Name", "Status", "Sent_At"])
            w.writerows(hist_rows)

        with open(skipped_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["Campaign_ID", "Phone", "Name", "Reason", "Logged_At"])
            w.writerows(skip_rows)

        return (suppressed_path, history_path, skipped_path), (len(sup_rows), len(hist_rows), len(skip_rows))


# ---------------------------------------------------------------------------
# Read-Only Customer Loader (Never modifies or locks your Excel file)
# ---------------------------------------------------------------------------
class ReadOnlyCustomerLoader:
    def __init__(self, path: str):
        self.path = path.strip()
        self.is_gsheet = self.path.lower().startswith("gsheet:")
        self.ext = os.path.splitext(self.path)[1].lower()
        self.df = None
        self.notes = []
        self.available_placeholders = []

    def load(self) -> pd.DataFrame:
        self.notes = []
        if self.is_gsheet:
            if gspread is None:
                raise RuntimeError("Run 'pip install gspread' to read Google Sheets.")
            if not os.path.exists(SERVICE_ACCOUNT_FILE):
                raise FileNotFoundError(f"Missing {SERVICE_ACCOUNT_FILE} for Google Sheets.")
            sheet_name = self.path.split(":", 1)[1].strip()
            gc = gspread.service_account(filename=SERVICE_ACCOUNT_FILE)
            ws = gc.open(sheet_name).sheet1
            df = pd.DataFrame(ws.get_all_records()).fillna("").astype(str)
            self.df = self._normalize(df)
            return self.df

        if not os.path.exists(self.path):
            raise FileNotFoundError(f"Customer file not found: {self.path}")
        if self.ext not in SUPPORTED_EXTS:
            raise ValueError(f"Unsupported file type '{self.ext}'. Use: {', '.join(sorted(SUPPORTED_EXTS))}")

        fd, tmp_copy = tempfile.mkstemp(prefix=".wa_read_", suffix=self.ext)
        os.close(fd)
        try:
            shutil.copy2(self.path, tmp_copy)
            if self.ext == ".xlsx":
                df = pd.read_excel(tmp_copy, dtype=str, keep_default_na=False)
            elif self.ext == ".xls":
                df = pd.read_excel(tmp_copy, dtype=str, keep_default_na=False, engine="xlrd")
            elif self.ext == ".ods":
                df = pd.read_excel(tmp_copy, dtype=str, keep_default_na=False, engine="odf")
            elif self.ext in (".csv", ".tsv", ".txt"):
                df = self._read_delimited(tmp_copy)
            elif self.ext == ".json":
                df = self._read_json(tmp_copy)
            else:
                df = self._read_vcf(tmp_copy)
        finally:
            if os.path.exists(tmp_copy):
                try:
                    os.remove(tmp_copy)
                except OSError:
                    pass

        df = df.fillna("").astype(str)
        self.df = self._normalize(df)
        return self.df

    def _read_delimited(self, path):
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with open(path, "r", encoding=enc, newline="") as f:
                    sample = f.read(4096)
                    f.seek(0)
                    if self.ext == ".tsv":
                        sep = "\t"
                    else:
                        try:
                            sep = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
                        except csv.Error:
                            sep = ","
                    return pd.read_csv(f, sep=sep, dtype=str, keep_default_na=False)
            except UnicodeDecodeError:
                continue
        raise ValueError("Couldn't read the file's text encoding.")

    def _read_json(self, path):
        with open(path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        if isinstance(data, dict):
            lists = [v for v in data.values() if isinstance(v, list)]
            data = lists[0] if lists else None
        if not isinstance(data, list) or not data:
            raise ValueError("JSON must be a list of customer objects.")
        return pd.DataFrame(data)

    def _read_vcf(self, path):
        text = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with open(path, "r", encoding=enc) as f:
                    text = f.read()
                break
            except UnicodeDecodeError:
                continue
        text = re.sub(r"\r?\n[ \t]", "", text or "")
        rows = []
        for card in re.split(r"(?i)BEGIN:VCARD", text)[1:]:
            name, phone = "", ""
            for line in card.splitlines():
                key, _, value = line.partition(":")
                field = key.split(";")[0].split(".")[-1].upper()
                if field == "FN":
                    name = value.strip()
                elif field == "N" and not name:
                    parts = (value.split(";") + ["", ""])[:2]
                    name = f"{parts[1]} {parts[0]}".strip()
                elif field == "TEL" and not phone:
                    phone = value.strip()
            if phone:
                rows.append({"Name": name, "Phone": phone})
        if not rows:
            raise ValueError("No contacts with phone numbers found in this .vcf file.")
        return pd.DataFrame(rows)

    def _normalize(self, df: pd.DataFrame) -> pd.DataFrame:
        df.columns = [str(c).strip() for c in df.columns]
        lookup = {_norm_header(c): c for c in df.columns}

        rename = {}
        for canonical, aliases in COLUMN_ALIASES.items():
            if canonical in df.columns:
                continue
            for alias in aliases:
                original = lookup.get(alias)
                if original is not None and original not in rename:
                    rename[original] = canonical
                    break
        df = df.rename(columns=rename)

        if "Name" not in df.columns:
            first, last = lookup.get("first name"), lookup.get("last name")
            if first:
                names = df[first]
                if last:
                    names = names + " " + df[last]
                df["Name"] = names.str.strip()
            else:
                df["Name"] = ""
        if "Phone" not in df.columns:
            raise ValueError(
                "Couldn't find a phone column. Name it 'Phone' or 'Mobile'. "
                f"Columns found: {', '.join(df.columns)}"
            )
        if "Subscribed" not in df.columns:
            df["Subscribed"] = "no"
            self.notes.append(
                "No 'Subscribed' column found — defaulted everyone to 'no'. "
                "Add 'Subscribed' = 'yes' for opted-in contacts in Excel."
            )
        if "Tags" not in df.columns:
            df["Tags"] = ""

        self.available_placeholders = [c for c in df.columns if c not in ("Phone", "Subscribed")]
        return df

    def analyze(self, campaign_id: str, tag_filter: str, country_code: str, db: HistoryDB) -> dict:
        suppressed = db.get_suppressed_phones()
        already_sent = db.get_sent_phones(campaign_id)
        seen_pending = set()

        total = len(self.df)
        subscribed = seg_match = pending = suppressed_hits = 0
        sample_row = None

        for _, row in self.df.iterrows():
            if not is_subscribed(row.get("Subscribed", "")):
                continue
            subscribed += 1
            if not row_matches_tags(row.get("Tags", ""), tag_filter):
                continue
            seg_match += 1
            if sample_row is None:
                sample_row = row.to_dict()

            phone = clean_phone(row.get("Phone", ""), country_code)
            if not 10 <= len(phone) <= 15:
                continue
            if phone in suppressed:
                suppressed_hits += 1
                continue
            if phone in already_sent or phone in seen_pending:
                continue
            seen_pending.add(phone)
            pending += 1

        return {
            "total": total,
            "subscribed": subscribed,
            "seg_match": seg_match,
            "suppressed": suppressed_hits,
            "pending": pending,
            "sample_row": sample_row,
        }


# ---------------------------------------------------------------------------
# Engine 1: WhatsApp Desktop (pywinauto UIA + whatsapp:// protocol)
# ---------------------------------------------------------------------------
class DesktopWhatsAppEngine:
    name = "WhatsApp Desktop (UIA)"

    def __init__(self, log, sleep_fn):
        self.log = log
        self.sleep = sleep_fn
        self.win = None
        self.cursor_pos = (400.0, 400.0)

    def start(self):
        if not PYWINAUTO_AVAILABLE:
            raise DesktopUnavailableError("pywinauto/Windows not available — install pywinauto on Windows.")
        self.log("🖥️ Looking for WhatsApp Desktop window...")
        self.win = self._find_window(timeout=3)
        if self.win is None:
            self.log("🖥️ Launching WhatsApp Desktop via whatsapp:// protocol...")
            try:
                os.startfile("whatsapp:")
            except OSError as e:
                raise DesktopUnavailableError(f"WhatsApp Desktop not installed ({e}).")
            self.win = self._find_window(timeout=18)

        if self.win is None:
            raise DesktopUnavailableError("WhatsApp Desktop window did not appear within 18 seconds.")

        try:
            if self.win.get_show_state() == 2:
                self.win.restore()
            self.win.set_focus()
        except Exception as e:
            raise DesktopUnavailableError(f"Couldn't focus WhatsApp Desktop: {short_error(e)}")

        self.sleep(random.uniform(2.0, 3.5))
        if not self._has_logged_in_controls():
            raise DesktopUnavailableError(
                "WhatsApp Desktop isn't logged in or WebView2 hid its UIA controls."
            )
        self.log("✅ Connected to WhatsApp Desktop!")

    def _find_window(self, timeout=10):
        deadline = time.time() + timeout
        desktop = WinDesktop(backend="uia")
        while time.time() < deadline:
            try:
                for w in desktop.windows():
                    title = (w.window_text() or "").strip()
                    if title.lower() == "whatsapp" or title.lower().startswith("whatsapp "):
                        if w.is_visible():
                            return w
            except Exception:
                pass
            self.sleep(0.5)
        return None

    def _has_logged_in_controls(self) -> bool:
        try:
            for ctrl in self.win.descendants(control_type="Button"):
                name = (ctrl.window_text() or "").lower()
                if any(k in name for k in ("new chat", "attach", "chats", "menu", "search")):
                    return True
        except Exception:
            return False
        return False

    def _human_click_ctrl(self, ctrl):
        rect = ctrl.rectangle()
        w = max(4.0, float(rect.right - rect.left))
        h = max(4.0, float(rect.bottom - rect.top))
        tx = rect.left + w * random.uniform(0.24, 0.76)
        ty = rect.top + h * random.uniform(0.24, 0.76)
        sx, sy = self.cursor_pos

        for x, y, dt in generate_fitts_trajectory(sx, sy, tx, ty, w, h):
            win_mouse.move(coords=(int(round(x)), int(round(y))))
            time.sleep(dt)

        self.cursor_pos = (tx, ty)
        time.sleep(random.uniform(0.11, 0.26))
        win_mouse.click(coords=(int(round(tx)), int(round(ty))))

    def _find_button(self, patterns, timeout=12):
        deadline = time.time() + timeout
        compiled = [re.compile(p, re.I) for p in patterns]
        while time.time() < deadline:
            try:
                for ctype in ("Button", "MenuItem", "ListItem"):
                    for ctrl in self.win.descendants(control_type=ctype):
                        label = (ctrl.window_text() or "").strip()
                        if label and any(r.search(label) for r in compiled):
                            if ctrl.is_visible():
                                return ctrl
            except Exception:
                pass
            self.sleep(0.4)
        return None

    def verify_active_chat(self, phone: str, expected_name: str = "") -> bool:
        """Verifies the open Desktop chat header matches target phone (or confirmed Contact Info)."""
        try:
            wrect = self.win.rectangle()
            win_w = max(1, wrect.right - wrect.left)
            header_bottom = wrect.top + 145
            pane_left = wrect.left + int(win_w * 0.24)

            header_texts = []
            header_ctrl = None
            for ctype in ("Text", "Button"):
                for ctrl in self.win.descendants(control_type=ctype):
                    try:
                        r = ctrl.rectangle()
                        if r.left >= pane_left and r.top <= header_bottom and ctrl.is_visible():
                            t = (ctrl.window_text() or "").strip()
                            if t and t.lower() not in ("search", "menu", "voice call", "video call", "more"):
                                header_texts.append(t)
                                if header_ctrl is None and len(t) >= 3:
                                    header_ctrl = ctrl
                    except Exception:
                        continue

            joined = "\n".join(header_texts)
            if phone_matches_text(phone, joined):
                return True
            if text_has_conflicting_phone(phone, joined):
                return False

            # If saved under a contact name, open Contact Info drawer briefly to verify phone number
            if header_ctrl is not None:
                self._human_click_ctrl(header_ctrl)
                self.sleep(random.uniform(1.0, 1.6))
                info_texts = []
                for ctrl in self.win.descendants(control_type="Text"):
                    try:
                        if ctrl.is_visible():
                            info_texts.append((ctrl.window_text() or "").strip())
                    except Exception:
                        continue
                win_keyboard.send_keys("{ESC}")
                self.sleep(random.uniform(0.4, 0.7))
                if phone_matches_text(phone, "\n".join(info_texts)):
                    return True

            # Last resort on Desktop: match normalized expected name if >= 3 chars and no conflicting phone
            norm_exp = re.sub(r"\s+", " ", (expected_name or "").strip().lower())
            if len(norm_exp) >= 3 and any(norm_exp in t.lower() for t in header_texts):
                return True
        except Exception:
            pass
        return False

    def open_chat(self, phone: str, expected_name: str = "") -> str:
        try:
            self.win.set_focus()
        except Exception:
            pass
        os.startfile(f"whatsapp://send?phone={phone}")
        deadline = time.time() + 20
        while time.time() < deadline:
            try:
                for txt in self.win.descendants(control_type="Text"):
                    val = (txt.window_text() or "").lower()
                    if "isn't on whatsapp" in val or "not on whatsapp" in val or "invalid" in val:
                        ok_btn = self._find_button([r"^ok$", r"^close$"], timeout=2)
                        if ok_btn:
                            self._human_click_ctrl(ok_btn)
                        return "INVALID"
                if self._find_button([r"attach", r"add attachment"], timeout=1):
                    self.sleep(random.uniform(0.8, 1.4))
                    if not self.verify_active_chat(phone, expected_name):
                        return "MISMATCH"
                    return "OK"
            except Exception:
                pass
            self.sleep(0.5)
        return "TIMEOUT"

    def inspect_conversation(self, skip_active: bool, cooldown_24h: bool) -> str:
        try:
            texts = []
            for ctrl in self.win.descendants(control_type="Text"):
                t = (ctrl.window_text() or "").strip()
                if t:
                    texts.append(t)
            recent = texts[-12:]
            for t in recent[-5:]:
                if is_opt_out_text(t):
                    return "OPT_OUT"
            if (skip_active or cooldown_24h) and any(t.upper() == "TODAY" for t in recent):
                return "ACTIVE_TODAY"
        except Exception:
            pass
        return "CLEAR"

    def _drip_type_desktop(self, text: str):
        lines = text.splitlines()
        for idx, line in enumerate(lines):
            for ch in line:
                if ch in QWERTY_NEIGHBORS and random.random() < 0.022:
                    wrong = random.choice(QWERTY_NEIGHBORS[ch])
                    win_keyboard.send_keys(wrong, pause=0)
                    time.sleep(random.uniform(0.14, 0.30))
                    win_keyboard.send_keys("{BACKSPACE}", pause=0)
                    time.sleep(random.uniform(0.08, 0.18))

                escaped = ch
                if ch in "+^%~(){}[]":
                    escaped = "{" + ch + "}"
                elif ch == " ":
                    escaped = "{SPACE}"
                win_keyboard.send_keys(escaped, with_spaces=True, pause=0)

                if ch == " ":
                    time.sleep(random.uniform(0.08, 0.22))
                elif ch in ",.!?;:":
                    time.sleep(random.uniform(0.22, 0.50))
                else:
                    time.sleep(random.triangular(0.045, 0.145, 0.080))

            if idx < len(lines) - 1:
                win_keyboard.send_keys("+{ENTER}", pause=0)
                time.sleep(random.uniform(0.35, 0.85))

    def _select_files_in_windows_dialog(self, files):
        folder = os.path.dirname(os.path.abspath(files[0]))
        names_str = " ".join(f'"{os.path.basename(f)}"' for f in files)
        deadline = time.time() + 15
        dlg = None
        desktop = WinDesktop(backend="uia")
        while time.time() < deadline:
            try:
                for w in desktop.windows():
                    if w.class_name() == "#32770" or re.search(r"open|select", w.window_text() or "", re.I):
                        if w.is_visible():
                            dlg = w
                            break
                if dlg:
                    break
            except Exception:
                pass
            self.sleep(0.3)

        if dlg is None:
            raise RuntimeError("Windows File Open dialog did not appear.")

        self.sleep(random.uniform(2.5, 5.5))
        edit = dlg.child_window(title="File name:", control_type="Edit")
        edit.set_edit_text(folder)
        win_keyboard.send_keys("{ENTER}")
        self.sleep(random.uniform(0.8, 1.4))
        edit.set_edit_text(names_str)
        self.sleep(random.uniform(0.5, 1.0))
        win_keyboard.send_keys("{ENTER}")

    def send_text(self, text: str):
        self.win.set_focus()
        composer = None
        try:
            for ctrl in self.win.descendants(control_type="Edit"):
                name = (ctrl.window_text() or "").lower()
                if "message" in name or "type" in name:
                    composer = ctrl
                    break
        except Exception:
            pass
        if composer:
            self._human_click_ctrl(composer)
            time.sleep(random.uniform(0.3, 0.7))
        self._drip_type_desktop(text)
        time.sleep(random.uniform(0.6, 1.4))
        send_btn = self._find_button([r"^send$"], timeout=4)
        if send_btn:
            self._human_click_ctrl(send_btn)
        else:
            win_keyboard.send_keys("{ENTER}")
        self.sleep(random.uniform(2.2, 3.8))

    def send_media(self, files, is_pdf: bool, caption: str):
        self.win.set_focus()
        attach_btn = self._find_button([r"attach", r"add attachment"], timeout=10)
        if not attach_btn:
            raise RuntimeError("Couldn't find Attach button in WhatsApp Desktop.")
        self._human_click_ctrl(attach_btn)
        self.sleep(random.uniform(0.7, 1.4))

        menu_patterns = [r"^document"] if is_pdf else [r"photos?\s*(&|and)\s*videos?", r"photos"]
        menu_item = self._find_button(menu_patterns, timeout=8)
        if not menu_item:
            raise RuntimeError("Couldn't find media attachment menu item in WhatsApp Desktop.")
        self._human_click_ctrl(menu_item)

        self._select_files_in_windows_dialog(files)
        self.sleep(random.uniform(2.5, 5.0))
        if caption:
            self._drip_type_desktop(caption)
            self.sleep(random.uniform(0.7, 1.5))

        send_btn = self._find_button([r"^send$"], timeout=15)
        if send_btn:
            self._human_click_ctrl(send_btn)
        else:
            win_keyboard.send_keys("{ENTER}")
        self.sleep(random.uniform(2.8, 4.5))

    def close(self):
        pass


# ---------------------------------------------------------------------------
# Engine 2: Playwright Browser Engine (Scoped SPA + Header Verification + Fitts)
# ---------------------------------------------------------------------------
class BrowserWhatsAppEngine:
    name = "Browser (Playwright SPA)"

    def __init__(self, cfg: dict, log, sleep_fn, wait_internet_fn, is_running_fn):
        self.cfg = cfg
        self.log = log
        self.sleep = sleep_fn
        self.wait_internet = wait_internet_fn
        self.is_running = is_running_fn
        self.pw = None
        self.context = None
        self.page = None
        self.cursor_pos = (420.0, 360.0)

    def start(self):
        self.pw = sync_playwright().start()
        base_dir = (self.cfg.get("session_dir") or "").strip() or BASE_DIR
        pref = self.cfg.get("browser", "auto")
        args = ["--disable-blink-features=AutomationControlled"]
        options = {
            "chrome": ("chrome", "Google Chrome", os.path.join(base_dir, "wa_session")),
            "edge": ("msedge", "Microsoft Edge", os.path.join(base_dir, "wa_session_edge")),
        }
        order = [pref] if pref in options else ["chrome", "edge"]
        for name in order:
            channel, title, profile = options[name]
            try:
                self.log(f"🧭 Starting {title} (Playwright SPA)...")
                self.context = self.pw.chromium.launch_persistent_context(
                    user_data_dir=profile, channel=channel, headless=False, args=args
                )
                break
            except Exception as e:
                self.log(f"⚠️ Couldn't start {title}: {short_error(e)}")

        if self.context is None:
            self.close()
            raise RuntimeError("No supported browser could be started. Install Chrome or Edge.")

        self.page = self.context.pages[0] if self.context.pages else self.context.new_page()
        self.page.on("dialog", lambda d: d.accept())
        self.log("🌐 Opening WhatsApp Web...")
        if not self._goto_with_retry("https://web.whatsapp.com"):
            raise RuntimeError("Could not load WhatsApp Web.")
        try:
            self.page.wait_for_selector("#pane-side", timeout=120000)
        except PlaywrightTimeoutError:
            raise RuntimeError("WhatsApp Web login timed out. Scan the QR code and try again.")
        self.log("✅ Logged in to WhatsApp Web (SPA session active)!")

    def _goto_with_retry(self, url: str, attempts=3) -> bool:
        for attempt in range(1, attempts + 1):
            try:
                self.page.goto(url, wait_until="domcontentloaded", timeout=60000)
                return True
            except PlaywrightError as e:
                if not self.is_running():
                    return False
                if not is_network_error(e) or attempt == attempts:
                    raise
                self.log(f"📡 Network hiccup ({short_error(e)}). Checking internet...")
                if not self.wait_internet():
                    return False
        return False

    def _human_click(self, locator):
        """Fitts's-law + minimum-jerk ease-in/ease-out mouse glide to an off-center point."""
        locator.wait_for(state="visible", timeout=15000)
        box = locator.bounding_box()
        if not box or box["width"] < 2 or box["height"] < 2:
            locator.click()
            return
        tx = box["x"] + box["width"] * random.uniform(0.24, 0.76)
        ty = box["y"] + box["height"] * random.uniform(0.24, 0.76)
        sx, sy = self.cursor_pos

        for x, y, dt in generate_fitts_trajectory(sx, sy, tx, ty, box["width"], box["height"]):
            self.page.mouse.move(x, y)
            time.sleep(dt)

        self.cursor_pos = (tx, ty)
        time.sleep(random.uniform(0.11, 0.28))
        self.page.mouse.click(tx, ty, delay=random.randint(45, 115))

    def _drip_type(self, text: str):
        """True drip-writer typing: variable cadence, word/sentence pauses, rare typo + backspace."""
        lines = text.splitlines()
        for idx, line in enumerate(lines):
            for ch in line:
                if ch in QWERTY_NEIGHBORS and random.random() < 0.022:
                    wrong = random.choice(QWERTY_NEIGHBORS[ch])
                    self.page.keyboard.type(wrong)
                    time.sleep(random.uniform(0.15, 0.32))
                    self.page.keyboard.press("Backspace")
                    time.sleep(random.uniform(0.09, 0.20))

                if ord(ch) < 128:
                    self.page.keyboard.type(ch)
                else:
                    self.page.keyboard.insert_text(ch)

                if ch == " ":
                    time.sleep(random.uniform(0.08, 0.22))
                elif ch in ",.!?;:":
                    time.sleep(random.uniform(0.24, 0.54))
                else:
                    time.sleep(random.triangular(0.045, 0.145, 0.078))

            if idx < len(lines) - 1:
                self.page.keyboard.press("Shift+Enter")
                time.sleep(random.uniform(0.38, 0.90))

    def _wait_chat_or_invalid(self, timeout=25000) -> str:
        composer = self.page.locator('#main footer div[contenteditable="true"], footer div[contenteditable="true"]')
        invalid_popup = self.page.locator(
            'div[role="dialog"], div[data-animate-modal-popup="true"]'
        ).filter(has_text=re.compile(r"invalid|not on whatsapp|isn't on whatsapp", re.I))

        deadline = time.time() + timeout / 1000
        while time.time() < deadline:
            try:
                if invalid_popup.first.is_visible():
                    ok_btn = invalid_popup.locator("button").first
                    if ok_btn.is_visible():
                        self._human_click(ok_btn)
                    return "INVALID"
                if composer.first.is_visible():
                    return "OK"
            except PlaywrightError:
                pass
            time.sleep(0.4)
        return "TIMEOUT"

    def _get_new_chat_drawer(self):
        """Returns the New Chat drawer container strictly excluding #pane-side and #main."""
        drawer = self.page.locator(
            'xpath=//*[translate(normalize-space(text()), "ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz")="new chat"]'
            '/ancestor::div[.//div[@contenteditable="true"] and not(.//*[@id="pane-side"]) and not(.//*[@id="main"])][1]'
        ).first
        try:
            if drawer.is_visible():
                return drawer
        except PlaywrightError:
            pass
        return None

    def _close_new_chat_drawer(self):
        try:
            drawer = self._get_new_chat_drawer()
            if drawer is not None:
                back_btn = drawer.locator('button[aria-label="Back"], div[aria-label="Back"], span[data-icon="back"]').first
                if back_btn.is_visible():
                    self._human_click(back_btn)
                    time.sleep(0.3)
                    return
            self.page.keyboard.press("Escape")
            time.sleep(0.3)
        except PlaywrightError:
            pass

    def _open_chat_via_spa_new_chat(self, phone: str) -> str:
        """
        Opens any saved or unsaved WhatsApp number via the scoped New Chat drawer
        (strictly isolated from #pane-side so it can never click your top inbox chat).
        """
        new_chat_btn = self.page.locator(
            'button[aria-label="New chat"], div[title="New chat"], '
            'span[data-icon="new-chat-outline"], span[data-icon="chat"]'
        ).first
        if not new_chat_btn.is_visible():
            return "FALLBACK"

        self._human_click(new_chat_btn)
        drawer = None
        for _ in range(10):
            drawer = self._get_new_chat_drawer()
            if drawer is not None:
                break
            time.sleep(0.3)
        if drawer is None:
            self.page.keyboard.press("Escape")
            return "FALLBACK"

        search_box = drawer.locator('div[contenteditable="true"]').first
        if not search_box.is_visible():
            self._close_new_chat_drawer()
            return "FALLBACK"

        self._human_click(search_box)
        self.page.keyboard.press("Control+A")
        self.page.keyboard.press("Backspace")
        time.sleep(random.uniform(0.2, 0.45))

        lookup_num = f"+{phone}" if not phone.startswith("+") else phone
        for ch in lookup_num:
            self.page.keyboard.type(ch)
            time.sleep(random.uniform(0.04, 0.11))

        # Give WhatsApp SPA a moment to clear static items ("New group", "New contact") and fetch results
        time.sleep(random.uniform(1.0, 1.5))

        tail8 = phone[-8:] if len(phone) >= 8 else phone
        not_found_re = re.compile(r"no results found|not on whatsapp|isn't on whatsapp", re.I)
        section_re = re.compile(r"not in your contacts|contacts on whatsapp|chats", re.I)
        deadline = time.time() + 7.5

        while time.time() < deadline:
            try:
                drawer_text = drawer.inner_text()
                if not_found_re.search(drawer_text):
                    self._close_new_chat_drawer()
                    return "INVALID"

                # 1. Explicit "Chat" action button inside the drawer (unsaved number lookup)
                chat_btn = drawer.locator('button:has-text("Chat")').first
                if chat_btn.count() > 0 and chat_btn.is_visible():
                    self._human_click(chat_btn)
                    return self._wait_chat_or_invalid(timeout=15000)

                # 2. Scoped result rows strictly inside drawer (and never inside #pane-side or #main)
                rows = drawer.locator('div[role="listitem"], div[data-testid="cell-frame-container"]')
                row_count = rows.count()
                has_result_section = bool(section_re.search(drawer_text))

                for i in range(min(row_count, 8)):
                    cand = rows.nth(i)
                    if not cand.is_visible():
                        continue
                    in_forbidden = cand.evaluate("el => !!(el.closest('#pane-side') || el.closest('#main'))")
                    if in_forbidden:
                        continue

                    row_txt = (cand.inner_text() or "").strip()
                    first_line = row_txt.splitlines()[0].strip().lower() if row_txt else ""
                    if not first_line or first_line in STATIC_NEW_CHAT_ITEMS:
                        continue

                    row_digits = "".join(ch for ch in row_txt if ch.isdigit())
                    # Click if digits match OR drawer explicitly rendered a contact-results section
                    if (tail8 and tail8 in row_digits) or has_result_section:
                        self._human_click(cand)
                        return self._wait_chat_or_invalid(timeout=15000)
            except PlaywrightError:
                pass
            time.sleep(0.4)

        self._close_new_chat_drawer()
        return "FALLBACK"

    def verify_active_chat(self, phone: str, expected_name: str = "") -> bool:
        """
        Fail-closed 3-tier verification that the open chat matches `phone`:
          Tier 1: Check #main header phone digits (instant for unsaved contacts)
          Tier 2: Check #main message data-id attributes for @c.us JID match/mismatch
          Tier 3: Open Contact Info drawer, confirm phone digits, and close it cleanly
        """
        tail = phone[-10:] if len(phone) >= 10 else phone
        if not tail:
            return False

        # Tier 1: #main header digits
        try:
            header = self.page.locator("#main header").first
            if not header.is_visible():
                return False
            header_text = header.inner_text() or ""
            if phone_matches_text(phone, header_text):
                return True
            if text_has_conflicting_phone(phone, header_text):
                self.log(f"🛑 Header shows a different phone number than {phone}!")
                return False
        except PlaywrightError:
            return False

        # Tier 2: #main message data-id JIDs (works even when saved under a nickname)
        try:
            c_us_phones = self.page.evaluate(r"""() => {
                const main = document.querySelector('#main');
                if (!main) return [];
                const found = new Set();
                for (const el of main.querySelectorAll('[data-id]')) {
                    const id = el.getAttribute('data-id') || '';
                    const m = id.match(/_(\d{8,15})@c\.us_/);
                    if (m) found.add(m[1]);
                }
                return Array.from(found);
            }""")
            if c_us_phones:
                if any(p.endswith(tail) or tail in p for p in c_us_phones):
                    return True
                self.log(f"🛑 Chat JIDs ({', '.join(c_us_phones[:2])}) do not match target {phone}!")
                return False
        except PlaywrightError:
            pass

        # Tier 3: Open Contact Info drawer to verify saved contact's actual phone number
        try:
            header_title = self.page.locator(
                '#main header span[dir="auto"], #main header div[role="button"]'
            ).first
            if not header_title.is_visible():
                return False
            self._human_click(header_title)

            info_panel = self.page.locator(
                'xpath=//*[contains(translate(normalize-space(text()), "ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz"), "contact info") '
                'or contains(translate(normalize-space(text()), "ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz"), "business info")]'
                '/ancestor::div[not(.//*[@id="main"]) and not(.//*[@id="pane-side"])][last()]'
            ).first

            matched = False
            deadline = time.time() + 4.5
            while time.time() < deadline:
                try:
                    if info_panel.is_visible():
                        panel_text = info_panel.inner_text() or ""
                        if phone_matches_text(phone, panel_text):
                            matched = True
                            break
                        if text_has_conflicting_phone(phone, panel_text):
                            matched = False
                            break
                except PlaywrightError:
                    pass
                time.sleep(0.3)

            # Close Contact Info drawer cleanly
            try:
                close_btn = info_panel.locator(
                    'button[aria-label="Close"], div[aria-label="Close"], span[data-icon="x"]'
                ).first
                if close_btn.count() > 0 and close_btn.is_visible():
                    self._human_click(close_btn)
                else:
                    self.page.keyboard.press("Escape")
            except PlaywrightError:
                self.page.keyboard.press("Escape")
            time.sleep(random.uniform(0.4, 0.7))

            return matched
        except PlaywrightError:
            return False

    def open_chat(self, phone: str, expected_name: str = "") -> str:
        # Tier 1: Scoped In-App SPA New Chat lookup (zero React reload)
        try:
            spa_status = self._open_chat_via_spa_new_chat(phone)
            if spa_status == "INVALID":
                return "INVALID"
            if spa_status == "OK":
                time.sleep(random.uniform(0.6, 1.1))
                if self.verify_active_chat(phone, expected_name):
                    return "OK"
                self.log(f"⚠️ SPA opened a mismatched chat for {phone} — recovering via direct URL...")
        except PlaywrightError:
            pass

        # Tier 2: Resilient URL fallback + mandatory verification
        if not self._goto_with_retry(f"https://web.whatsapp.com/send?phone={phone}"):
            return "TIMEOUT"
        status = self._wait_chat_or_invalid(timeout=30000)
        if status != "OK":
            return status

        time.sleep(random.uniform(0.8, 1.3))
        if not self.verify_active_chat(phone, expected_name):
            return "MISMATCH"
        return "OK"

    def inspect_conversation(self, skip_active: bool, cooldown_24h: bool) -> str:
        incoming = self.page.locator("#main div.message-in")
        in_count = incoming.count()
        for i in range(max(0, in_count - 3), in_count):
            try:
                if is_opt_out_text(incoming.nth(i).inner_text()):
                    return "OPT_OUT"
            except PlaywrightError:
                continue

        if not skip_active and not cooldown_24h:
            return "CLEAR"

        all_msgs = self.page.locator("#main div.message-in, #main div.message-out")
        total_msgs = all_msgs.count()
        if total_msgs == 0:
            return "CLEAR"

        last_msg = all_msgs.nth(total_msgs - 1)
        try:
            cls = last_msg.get_attribute("class") or ""
            is_in = "message-in" in cls
            is_out = "message-out" in cls

            pre_plain = ""
            copyable = last_msg.locator("div.copyable-text[data-pre-plain-text]").first
            if copyable.count() > 0:
                pre_plain = copyable.get_attribute("data-pre-plain-text") or ""

            is_today = is_today_in_pre_plain_text(pre_plain)
            if not is_today:
                is_today = bool(self.page.evaluate(r"""() => {
                    const main = document.querySelector('#main');
                    if (!main) return false;
                    const pills = Array.from(main.querySelectorAll('span')).map(s => (s.textContent || '').trim().toUpperCase());
                    const dateWords = pills.filter(t => t === 'TODAY' || t === 'YESTERDAY' || /^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(t));
                    return dateWords.length > 0 && dateWords[dateWords.length - 1] === 'TODAY';
                }"""))

            if is_today:
                if is_in and skip_active:
                    return "ACTIVE_INQUIRY"
                if is_out and cooldown_24h:
                    return "COOLDOWN_24H"
        except PlaywrightError:
            pass

        return "CLEAR"

    def send_text(self, text: str):
        composer = self.page.locator('#main footer div[contenteditable="true"], footer div[contenteditable="true"]').last
        self._human_click(composer)
        time.sleep(random.uniform(0.35, 0.75))
        self._drip_type(text)
        time.sleep(random.uniform(0.7, 1.5))

        send_btn = self.page.locator(
            '#main footer button[aria-label="Send"], '
            '#main footer span[data-icon="send"], '
            '#main footer span[data-icon="wds-ic-send-filled"]'
        ).last
        try:
            if send_btn.is_visible():
                self._human_click(send_btn)
            else:
                self.page.keyboard.press("Enter")
        except PlaywrightError:
            self.page.keyboard.press("Enter")
        self.sleep(random.uniform(2.0, 3.5))

    def send_media(self, files, is_pdf: bool, caption: str):
        attach_selector = (
            'div[title="Attach"], button[aria-label="Attach"], '
            'span[data-icon="plus"], span[data-icon="plus-rounded"]'
        )
        attach_btn = self.page.locator("#main footer").locator(attach_selector).first
        self._human_click(attach_btn)
        self.sleep(random.uniform(0.8, 1.6))

        menu_pattern = re.compile(r"^\s*document", re.I) if is_pdf else re.compile(r"photos?\s*(&|and)\s*videos?", re.I)
        with self.page.expect_file_chooser(timeout=15000) as fc_info:
            self._human_click(self.page.get_by_text(menu_pattern).first)
        self.sleep(random.uniform(2.5, 5.5))
        fc_info.value.set_files(files)

        send_btn = self.page.locator(
            'div[role="button"][aria-label="Send"], '
            'button[aria-label="Send"], '
            'span[data-icon="send"], '
            'span[data-icon="wds-ic-send-filled"]'
        ).last
        send_btn.wait_for(state="visible", timeout=25000)
        self.sleep(random.uniform(2.0, 4.8))

        if caption:
            caption_box = self.page.locator(
                'div[contenteditable="true"][aria-label*="caption" i], '
                'div[contenteditable="true"][data-placeholder*="caption" i], '
                'div[role="textbox"][contenteditable="true"]'
            )
            typed = False
            for i in range(caption_box.count()):
                candidate = caption_box.nth(i)
                try:
                    if candidate.is_visible() and not candidate.evaluate("el => !!el.closest('#main footer')"):
                        self._human_click(candidate)
                        time.sleep(random.uniform(0.3, 0.7))
                        self._drip_type(caption)
                        time.sleep(random.uniform(0.6, 1.4))
                        typed = True
                        break
                except PlaywrightError:
                    continue
            if not typed:
                self.log("⚠️ Couldn't locate media caption box — sending media without caption.")

        self._human_click(send_btn)
        try:
            send_btn.wait_for(state="hidden", timeout=25000)
        except PlaywrightTimeoutError:
            self.log("⚠️ Media preview took unusually long to close — waiting briefly.")
        self.sleep(random.uniform(2.5, 4.5))

    def close(self):
        try:
            if self.context:
                self.context.close()
        except Exception:
            pass
        try:
            if self.pw:
                self.pw.stop()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# V3.1 Unified GUI Application
# ---------------------------------------------------------------------------
class BroadcastApp:
    def __init__(self, root, auto_start=False):
        self.root = root
        self.root.title("WhatsApp Smart Broadcaster V3.1 — Hardened Edition")
        self.root.geometry("1160x810")
        self.root.minsize(1000, 700)
        self.root.configure(bg=COLORS["bg"])

        self.is_running = False
        self.is_paused = False
        self.pause_event = threading.Event()
        self.pause_event.set()
        self.manual_action = None

        self.auto_start = auto_start
        self.config = load_config()
        self.presets = load_presets()
        self.db = HistoryDB(DB_FILE)
        self.ui_queue = queue.Queue()
        self._log_lock = threading.Lock()
        self._last_sample_row = {
            "Name": "Rahul", "Product": "Sunshine M9T", "Price": "₹18,500", "Pending_Item": "Mechanic UV-559"
        }
        os.makedirs(LOG_DIR, exist_ok=True)

        self._setup_styles()
        self._build_ui()
        self._on_hours_toggle()
        self.refresh_summary()
        self.refresh_media_summary()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._process_queue)

        if self.auto_start:
            self.log("🤖 Launched via Auto-Scheduler! Starting in 3 seconds...")
            self.root.after(3000, lambda: self.start_thread(skip_confirm=True))

    def _setup_styles(self):
        c = COLORS
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("Card.TLabel", background=c["card"], foreground=c["text"], font=FONT)
        style.configure("Muted.TLabel", background=c["card"], foreground=c["muted"], font=FONT_SMALL)
        style.configure("TEntry", fieldbackground="white", foreground=c["text"], bordercolor=c["border"],
                        lightcolor=c["border"], darkcolor=c["border"], padding=5, font=FONT)
        style.map("TEntry", fieldbackground=[("disabled", c["bg"])], foreground=[("disabled", c["muted"])],
                  bordercolor=[("focus", c["primary"])])
        style.configure("TCombobox", fieldbackground="white", foreground=c["text"], padding=4, font=FONT)

        def button(name, bg, bg_active, fg, pad=(12, 7)):
            style.configure(name, background=bg, foreground=fg, font=FONT_BOLD, padding=pad,
                            borderwidth=1, bordercolor=bg, lightcolor=bg, darkcolor=bg,
                            focuscolor=bg, relief="flat")
            style.map(name, background=[("disabled", "#C9D1D4"), ("active", bg_active)],
                      foreground=[("disabled", "#F4F6F7")],
                      bordercolor=[("disabled", "#C9D1D4"), ("active", bg_active)],
                      lightcolor=[("disabled", "#C9D1D4"), ("active", bg_active)],
                      darkcolor=[("disabled", "#C9D1D4"), ("active", bg_active)])

        button("Primary.TButton", c["primary"], c["primary_dark"], "white", (12, 9))
        button("Warn.TButton", c["warn"], c["warn_dark"], "white", (12, 9))
        button("Danger.TButton", c["danger"], c["danger_dark"], "white", (12, 9))
        button("Secondary.TButton", c["secondary"], c["secondary_dark"], c["text"], (10, 6))
        button("Small.TButton", c["secondary"], c["secondary_dark"], c["text"], (8, 4))

        style.configure("Link.TButton", background=c["card"], foreground=c["muted"], font=FONT_SMALL,
                        padding=(8, 2), borderwidth=0, focuscolor=c["card"])
        style.map("Link.TButton", foreground=[("active", c["primary"])], background=[("active", c["card"])])

        style.configure("Card.TCheckbutton", background=c["card"], foreground=c["text"], font=FONT,
                        focuscolor=c["card"])
        style.map("Card.TCheckbutton", background=[("active", c["card"])],
                  foreground=[("disabled", c["muted"])],
                  indicatorcolor=[("selected", c["primary"]), ("!selected", "white")])

        style.configure("Green.Horizontal.TProgressbar", troughcolor="#E1E5E8", background=c["accent"],
                        bordercolor="#E1E5E8", lightcolor=c["accent"], darkcolor=c["accent"], thickness=10)

    def _card(self, parent, title):
        c = COLORS
        outer = tk.Frame(parent, bg=c["card"], highlightbackground=c["border"],
                         highlightcolor=c["border"], highlightthickness=1)
        outer.pack(fill="x", pady=(0, 10))
        tk.Label(outer, text=title, bg=c["card"], fg=c["text"], font=FONT_TITLE).pack(anchor="w", padx=12, pady=(8, 4))
        inner = tk.Frame(outer, bg=c["card"])
        inner.pack(fill="x", padx=12, pady=(0, 10))
        return inner

    def _build_ui(self):
        c = COLORS

        header = tk.Frame(self.root, bg=c["header"])
        header.pack(fill="x")
        tk.Label(header, text="💬  WhatsApp Smart Broadcaster V3.1", bg=c["header"], fg="white",
                 font=("Segoe UI", 15, "bold")).pack(anchor="w", padx=20, pady=(12, 0))
        tk.Label(
            header,
            text="Desktop-First + Scoped SPA · Verified Chat Guard · Fitts Mouse Curves · Pause/Takeover · Read-Only Excel",
            bg=c["header"], fg=c["header_sub"], font=FONT_SMALL
        ).pack(anchor="w", padx=20, pady=(0, 12))

        body = tk.Frame(self.root, bg=c["bg"])
        body.pack(fill="both", expand=True, padx=16, pady=12)
        body.columnconfigure(0, weight=0, minsize=540)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        left_wrap = tk.Frame(body, bg=c["bg"])
        left_wrap.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        left_wrap.rowconfigure(0, weight=1)
        left_wrap.columnconfigure(0, weight=1)

        self.left_canvas = tk.Canvas(left_wrap, bg=c["bg"], highlightthickness=0, borderwidth=0)
        left_scroll = ttk.Scrollbar(left_wrap, orient="vertical", command=self.left_canvas.yview)
        self.left_inner = tk.Frame(self.left_canvas, bg=c["bg"])
        self.left_inner.bind(
            "<Configure>",
            lambda e: self.left_canvas.configure(scrollregion=self.left_canvas.bbox("all")),
        )
        self._canvas_win = self.left_canvas.create_window((0, 0), window=self.left_inner, anchor="nw")
        self.left_canvas.bind(
            "<Configure>",
            lambda e: self.left_canvas.itemconfigure(self._canvas_win, width=e.width),
        )
        self.left_canvas.configure(yscrollcommand=left_scroll.set)
        self.left_canvas.grid(row=0, column=0, sticky="nsew")
        left_scroll.grid(row=0, column=1, sticky="ns")

        def _on_wheel(event):
            if event.widget == self.txt_message:
                return
            self.left_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        self.left_canvas.bind("<Enter>", lambda e: self.left_canvas.bind_all("<MouseWheel>", _on_wheel))
        self.left_canvas.bind("<Leave>", lambda e: self.left_canvas.unbind_all("<MouseWheel>"))

        left = self.left_inner
        right = tk.Frame(body, bg=c["bg"])
        right.grid(row=0, column=1, sticky="nsew")

        # ---- 1. Customer list (Read-Only) + Tag Filter
        inner = self._card(left, "📇  Customer list (Read-Only Excel / CSV)")
        inner.columnconfigure(0, weight=1)
        self.ent_data = ttk.Entry(inner)
        self.ent_data.insert(0, self.config["data_source"])
        self.ent_data.grid(row=0, column=0, sticky="we")
        self.ent_data.bind("<FocusOut>", lambda e: self.refresh_summary())
        ttk.Button(inner, text="Browse…", style="Small.TButton", command=self.browse_data).grid(row=0, column=1, padx=(6, 0))

        tag_row = tk.Frame(inner, bg=c["card"])
        tag_row.grid(row=1, column=0, columnspan=2, sticky="we", pady=(8, 0))
        tag_row.columnconfigure(1, weight=1)
        ttk.Label(tag_row, text="Tag filter:", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.ent_tags = ttk.Entry(tag_row)
        self.ent_tags.insert(0, self.config["tag_filter"])
        self.ent_tags.grid(row=0, column=1, sticky="we")
        self.ent_tags.bind("<FocusOut>", lambda e: self.refresh_summary())
        ttk.Button(tag_row, text="Refresh", style="Small.TButton", command=self.refresh_summary).grid(row=0, column=2, padx=(6, 0))
        ttk.Button(tag_row, text="Export DB", style="Small.TButton", command=self.export_db).grid(row=0, column=3, padx=(6, 0))

        self.lbl_data = ttk.Label(inner, text="", style="Muted.TLabel", wraplength=485, justify="left")
        self.lbl_data.grid(row=2, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self.lbl_placeholders = ttk.Label(inner, text="", style="Muted.TLabel", wraplength=485, justify="left")
        self.lbl_placeholders.grid(row=3, column=0, columnspan=2, sticky="w", pady=(2, 0))

        # ---- 2. Photos & PDFs
        inner = self._card(left, "🖼  Photos & PDF catalogs (Primary media)")
        inner.columnconfigure(0, weight=1)
        self.ent_image = ttk.Entry(inner)
        self.ent_image.insert(0, self.config["image_path"])
        self.ent_image.grid(row=0, column=0, sticky="we")
        self.ent_image.bind("<FocusOut>", lambda e: self.refresh_media_summary())
        ttk.Button(inner, text="Browse…", style="Small.TButton", command=self.browse_image).grid(row=0, column=1, padx=(6, 0))
        ttk.Button(inner, text="Clear", style="Small.TButton", command=self.clear_media).grid(row=0, column=2, padx=(4, 0))
        self.lbl_media = ttk.Label(inner, text="", style="Muted.TLabel", wraplength=485, justify="left")
        self.lbl_media.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 4))

        self.var_img_jitter = tk.BooleanVar(value=bool(self.config["image_jitter"]))
        ttk.Checkbutton(
            inner,
            text="Per-send image hash jitter (1–2px trim + JPEG quality variance + strip EXIF)",
            variable=self.var_img_jitter,
            style="Card.TCheckbutton",
        ).grid(row=2, column=0, columnspan=3, sticky="w")

        # ---- 3. Optional Custom Message (Drip-Writer) & Presets
        inner = self._card(left, "✍️  Optional message / caption (Drip-Writer — leave blank for media-only)")
        inner.columnconfigure(0, weight=1)

        preset_row = tk.Frame(inner, bg=c["card"])
        preset_row.grid(row=0, column=0, sticky="we", pady=(0, 6))
        preset_row.columnconfigure(0, weight=1)
        self.cmb_preset = ttk.Combobox(preset_row, state="readonly", values=list(self.presets.keys()))
        if self.config.get("selected_preset") in self.presets:
            self.cmb_preset.set(self.config["selected_preset"])
        elif self.presets:
            self.cmb_preset.current(0)
        self.cmb_preset.grid(row=0, column=0, sticky="we")
        self.cmb_preset.bind("<<ComboboxSelected>>", self._on_preset_selected)
        ttk.Button(preset_row, text="Save Preset", style="Small.TButton", command=self.save_preset_dialog).grid(row=0, column=1, padx=(6, 0))
        ttk.Button(preset_row, text="Delete", style="Small.TButton", command=self.delete_preset).grid(row=0, column=2, padx=(4, 0))

        msg_frame = tk.Frame(inner, bg=c["border"], padx=1, pady=1)
        msg_frame.grid(row=1, column=0, sticky="we")
        msg_frame.columnconfigure(0, weight=1)
        self.txt_message = tk.Text(
            msg_frame, height=4, font=FONT, bg="white", fg=c["text"],
            relief="flat", wrap="word", padx=6, pady=5,
        )
        self.txt_message.insert("1.0", self.config.get("message_template", ""))
        msg_scroll = ttk.Scrollbar(msg_frame, orient="vertical", command=self.txt_message.yview)
        self.txt_message.configure(yscrollcommand=msg_scroll.set)
        self.txt_message.grid(row=0, column=0, sticky="we")
        msg_scroll.grid(row=0, column=1, sticky="ns")

        self.var_optout = tk.BooleanVar(value=bool(self.config["optout_footer"]))
        ttk.Checkbutton(
            inner,
            text="Append “Reply STOP to opt out” footer automatically",
            variable=self.var_optout,
            style="Card.TCheckbutton",
        ).grid(row=2, column=0, sticky="w", pady=(5, 0))

        # ---- 4. Engine, Human Guards & Business Hours
        inner = self._card(left, "🧠  Engine, human guards & schedule")
        inner.columnconfigure(0, weight=1)
        inner.columnconfigure(1, weight=0)
        inner.columnconfigure(2, weight=0)

        eng_row = tk.Frame(inner, bg=c["card"])
        eng_row.grid(row=0, column=0, columnspan=3, sticky="we", pady=(0, 8))
        eng_row.columnconfigure(1, weight=1)
        ttk.Label(eng_row, text="Engine:", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.cmb_engine = ttk.Combobox(eng_row, state="readonly", values=ENGINE_MODES)
        self.cmb_engine.set(self.config.get("engine_mode", ENGINE_MODES[0]))
        self.cmb_engine.grid(row=0, column=1, sticky="we")

        ttk.Label(inner, text="Campaign ID", style="Card.TLabel").grid(row=1, column=0, sticky="w")
        ttk.Label(inner, text="Target cap", style="Card.TLabel").grid(row=1, column=1, sticky="w", padx=(8, 0))
        ttk.Label(inner, text="Country code", style="Card.TLabel").grid(row=1, column=2, sticky="w", padx=(8, 0))
        self.ent_campaign = ttk.Entry(inner)
        self.ent_campaign.insert(0, self.config["campaign_id"])
        self.ent_campaign.grid(row=2, column=0, sticky="we", pady=(2, 8))
        self.ent_campaign.bind("<FocusOut>", lambda e: self.refresh_summary())
        self.ent_limit = ttk.Entry(inner, width=8)
        self.ent_limit.insert(0, str(self.config["daily_limit"]))
        self.ent_limit.grid(row=2, column=1, sticky="w", padx=(8, 0), pady=(2, 8))
        self.ent_cc = ttk.Entry(inner, width=8)
        self.ent_cc.insert(0, str(self.config["country_code"]))
        self.ent_cc.grid(row=2, column=2, sticky="w", padx=(8, 0), pady=(2, 8))

        self.var_skip_active = tk.BooleanVar(value=bool(self.config["skip_active_chats"]))
        ttk.Checkbutton(
            inner, text="Skip buyers with unanswered incoming message today (Active-Chat Guard)",
            variable=self.var_skip_active, style="Card.TCheckbutton"
        ).grid(row=3, column=0, columnspan=3, sticky="w")

        self.var_cooldown_24h = tk.BooleanVar(value=bool(self.config["cooldown_24h"]))
        ttk.Checkbutton(
            inner, text="24h Mobile-Reply Cooldown (skip if you already replied/voice-noted today)",
            variable=self.var_cooldown_24h, style="Card.TCheckbutton"
        ).grid(row=4, column=0, columnspan=3, sticky="w", pady=(2, 0))

        self.var_cap_jitter = tk.BooleanVar(value=bool(self.config["daily_cap_jitter"]))
        ttk.Checkbutton(
            inner, text="Jitter daily limit & break intervals naturally (right-skewed pacing)",
            variable=self.var_cap_jitter, style="Card.TCheckbutton"
        ).grid(row=5, column=0, columnspan=3, sticky="w", pady=(2, 6))

        hrs_row = tk.Frame(inner, bg=c["card"])
        hrs_row.grid(row=6, column=0, columnspan=3, sticky="we", pady=(0, 8))
        self.var_hours = tk.BooleanVar(value=bool(self.config["business_hours_enabled"]))
        ttk.Checkbutton(
            hrs_row, text="Business hours (24h):", variable=self.var_hours,
            style="Card.TCheckbutton", command=self._on_hours_toggle
        ).pack(side="left")
        self.ent_start_hr = ttk.Entry(hrs_row, width=7)
        self.ent_start_hr.insert(0, self.config["business_start"])
        self.ent_start_hr.pack(side="left", padx=(6, 4))
        ttk.Label(hrs_row, text="to", style="Card.TLabel").pack(side="left")
        self.ent_end_hr = ttk.Entry(hrs_row, width=7)
        self.ent_end_hr.insert(0, self.config["business_end"])
        self.ent_end_hr.pack(side="left", padx=(4, 0))

        test_row = tk.Frame(inner, bg=c["card"])
        test_row.grid(row=7, column=0, columnspan=3, sticky="we")
        test_row.columnconfigure(1, weight=1)
        ttk.Label(test_row, text="Test number:", style="Card.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        self.ent_test_phone = ttk.Entry(test_row)
        self.ent_test_phone.insert(0, self.config["test_phone"])
        self.ent_test_phone.grid(row=0, column=1, sticky="we")
        self.btn_test = ttk.Button(test_row, text="🧪 Send Test", style="Secondary.TButton", command=self.start_test_send)
        self.btn_test.grid(row=0, column=2, padx=(6, 0))

        # ---- Primary Action Buttons
        btn_frame = tk.Frame(left, bg=c["bg"])
        btn_frame.pack(fill="x", pady=(0, 6))
        btn_frame.columnconfigure(0, weight=3)
        btn_frame.columnconfigure(1, weight=2)
        btn_frame.columnconfigure(2, weight=2)
        self.btn_start = ttk.Button(btn_frame, text="▶  Save & Start", style="Primary.TButton", command=self.start_thread)
        self.btn_start.grid(row=0, column=0, sticky="we", padx=(0, 6))
        self.btn_save = ttk.Button(btn_frame, text="💾  Save", style="Secondary.TButton", command=self.save_only)
        self.btn_save.grid(row=0, column=1, sticky="we", padx=(0, 6))
        self.btn_stop = ttk.Button(btn_frame, text="⏹  Stop", style="Danger.TButton", command=self.stop_broadcast, state="disabled")
        self.btn_stop.grid(row=0, column=2, sticky="we")

        # ---- Right Panel: Manual Takeover + Activity Log
        takeover_card = tk.Frame(right, bg=c["card"], highlightbackground=c["border"],
                                 highlightcolor=c["border"], highlightthickness=1)
        takeover_card.pack(fill="x", pady=(0, 10))
        tk.Label(takeover_card, text="✋  Manual Takeover Controls (Pause anytime to reply or send files yourself)",
                 bg=c["card"], fg=c["text"], font=FONT_TITLE).pack(anchor="w", padx=14, pady=(10, 6))
        ctrl_row = tk.Frame(takeover_card, bg=c["card"])
        ctrl_row.pack(fill="x", padx=14, pady=(0, 10))
        ctrl_row.columnconfigure(0, weight=2)
        ctrl_row.columnconfigure(1, weight=1)
        ctrl_row.columnconfigure(2, weight=1)

        self.btn_pause = ttk.Button(ctrl_row, text="⏸  Pause", style="Warn.TButton", command=self.toggle_pause, state="disabled")
        self.btn_pause.grid(row=0, column=0, sticky="we", padx=(0, 6))
        self.btn_retry = ttk.Button(ctrl_row, text="🔁 Retry Current", style="Secondary.TButton", command=self.retry_current, state="disabled")
        self.btn_retry.grid(row=0, column=1, sticky="we", padx=(0, 6))
        self.btn_skip = ttk.Button(ctrl_row, text="⏭ Skip Current", style="Secondary.TButton", command=self.skip_current, state="disabled")
        self.btn_skip.grid(row=0, column=2, sticky="we")

        card = tk.Frame(right, bg=c["card"], highlightbackground=c["border"],
                        highlightcolor=c["border"], highlightthickness=1)
        card.pack(fill="both", expand=True)

        top = tk.Frame(card, bg=c["card"])
        top.pack(fill="x", padx=14, pady=(10, 2))
        tk.Label(top, text="📡  Live activity", bg=c["card"], fg=c["text"], font=FONT_TITLE).pack(side="left")
        ttk.Button(top, text="Clear", style="Link.TButton", command=self.clear_log).pack(side="right")

        status_row = tk.Frame(card, bg=c["card"])
        status_row.pack(fill="x", padx=14)
        self.lbl_status = ttk.Label(status_row, text="Ready", style="Card.TLabel")
        self.lbl_status.pack(side="left")
        self.lbl_count = ttk.Label(status_row, text=f"0 / {self.config['daily_limit']}", style="Muted.TLabel")
        self.lbl_count.pack(side="right")
        self.progress = ttk.Progressbar(card, style="Green.Horizontal.TProgressbar", mode="determinate",
                                        maximum=max(1, int(self.config["daily_limit"])), value=0)
        self.progress.pack(fill="x", padx=14, pady=(4, 10))

        self.log_box = scrolledtext.ScrolledText(
            card, state="disabled", bg=c["log_bg"], fg=c["log_fg"],
            font=("Consolas", 10), relief="flat", wrap="word",
            padx=10, pady=8, borderwidth=0, highlightthickness=0,
        )
        self.log_box.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self.log_box.tag_configure("ts", foreground=c["log_ts"])
        self.log_box.tag_configure("info", foreground=c["log_fg"])
        self.log_box.tag_configure("muted", foreground=c["log_muted"])
        self.log_box.tag_configure("ok", foreground=c["log_ok"])
        self.log_box.tag_configure("warn", foreground=c["log_warn"])
        self.log_box.tag_configure("err", foreground=c["log_err"])

    # --- Logging & UI Queue ---------------------------------------------------
    def _write_log_file(self, message: str):
        log_path = os.path.join(LOG_DIR, f"broadcast_{time.strftime('%Y-%m-%d')}.log")
        line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {message}\n"
        try:
            with self._log_lock:
                with open(log_path, "a", encoding="utf-8") as f:
                    f.write(line)
        except OSError:
            pass

    def log(self, message: str):
        self._write_log_file(message)
        self.ui_queue.put(("log", message))

    def _progress(self, sent: int, limit: int):
        self.ui_queue.put(("progress", (sent, limit)))

    def _process_queue(self):
        try:
            while True:
                kind, payload = self.ui_queue.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "progress":
                    self._update_progress(*payload)
                elif kind == "status":
                    self.lbl_status.configure(text=payload)
                elif kind == "pause_ui":
                    self._update_pause_buttons(payload)
                elif kind == "finished":
                    self._on_finished(payload)
        except queue.Empty:
            pass
        self.root.after(100, self._process_queue)

    @staticmethod
    def _tag_for(message: str) -> str:
        if message.startswith(("✅", "🎯", "🏁", "📊", "🚀", "📎", "📄", "🧪", "🖥️")):
            return "ok"
        if message.startswith("❌"):
            return "err"
        if message.startswith(("⚠", "🚫", "🛑", "⏹", "🕒", "⏸", "💬")):
            return "warn"
        if message.startswith(("⏳", "☕", "ℹ", "♻", "⏭", "🔁")):
            return "muted"
        return "info"

    def _append_log(self, message: str):
        self.log_box.config(state="normal")
        self.log_box.insert(tk.END, time.strftime("%H:%M:%S  "), "ts")
        self.log_box.insert(tk.END, message + "\n", self._tag_for(message))
        self.log_box.see(tk.END)
        self.log_box.config(state="disabled")

    def clear_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", tk.END)
        self.log_box.config(state="disabled")

    def _update_progress(self, sent: int, limit: int):
        self.progress.configure(maximum=max(1, limit), value=sent)
        self.lbl_count.configure(text=f"{sent} / {limit}")

    def _update_pause_buttons(self, paused: bool):
        if not self.is_running:
            self.btn_pause.config(state="disabled", text="⏸  Pause")
            self.btn_retry.config(state="disabled")
            self.btn_skip.config(state="disabled")
            return
        if paused:
            self.btn_pause.config(state="normal", text="▶  Resume")
            self.btn_retry.config(state="normal")
            self.btn_skip.config(state="normal")
            self.lbl_status.configure(text="⏸ Paused — WhatsApp is yours")
        else:
            self.btn_pause.config(state="normal", text="⏸  Pause")
            self.btn_retry.config(state="disabled")
            self.btn_skip.config(state="disabled")

    def _set_running_ui(self, running: bool, status_text: str, allow_pause=True):
        self.is_running = running
        self.is_paused = False
        self.manual_action = None
        self.pause_event.set()
        state_idle = "disabled" if running else "normal"
        self.btn_start.config(state=state_idle)
        self.btn_save.config(state=state_idle)
        self.btn_test.config(state=state_idle)
        self.btn_stop.config(state="normal" if running else "disabled")
        self.btn_pause.config(state=("normal" if (running and allow_pause) else "disabled"), text="⏸  Pause")
        self.btn_retry.config(state="disabled")
        self.btn_skip.config(state="disabled")
        self.lbl_status.configure(text=status_text)

    def _on_finished(self, was_test=False):
        self._set_running_ui(False, "Finished — ready for the next run")
        self.refresh_summary()
        if self.auto_start and not was_test:
            self.root.after(5000, self.root.destroy)

    def _on_close(self):
        if self.is_running and not messagebox.askyesno(
            "Broadcast running", "A task is still running. Stop it and close the app?"
        ):
            return
        self.is_running = False
        self.pause_event.set()
        self.root.destroy()

    # --- Manual Takeover Callbacks --------------------------------------------
    def toggle_pause(self):
        if not self.is_running:
            return
        if not self.is_paused:
            self.is_paused = True
            self.pause_event.clear()
            self.log("⏸ Pause requested — finishing current step and releasing WhatsApp...")
            self._update_pause_buttons(True)
        else:
            self.is_paused = False
            self.manual_action = None
            self.log("▶ Resuming broadcast (4s settle buffer — hands off mouse)...")
            self._update_pause_buttons(False)
            self.pause_event.set()

    def skip_current(self):
        if not self.is_running or not self.is_paused:
            return
        self.manual_action = "skip"
        self.is_paused = False
        self.log("⏭ Skipping current contact and resuming...")
        self._update_pause_buttons(False)
        self.pause_event.set()

    def retry_current(self):
        if not self.is_running or not self.is_paused:
            return
        self.manual_action = "retry"
        self.is_paused = False
        self.log("🔁 Re-opening and retrying current contact...")
        self._update_pause_buttons(False)
        self.pause_event.set()

    def check_pause_point(self, stage_label: str) -> str:
        if not self.is_running:
            return "stop"
        if self.pause_event.is_set():
            return "continue"

        self.log(f"⏸ Paused before {stage_label} — WhatsApp is yours. Click Resume, Retry, or Skip when ready.")
        self.ui_queue.put(("pause_ui", True))

        while self.is_running and not self.pause_event.is_set():
            time.sleep(0.2)

        if not self.is_running:
            return "stop"

        action = self.manual_action
        self.manual_action = None
        if action in ("skip", "retry"):
            return action

        for sec in (4, 3, 2, 1):
            if not self.is_running:
                return "stop"
            self.ui_queue.put(("status", f"Resuming in {sec}s…"))
            time.sleep(1.0)
        self.ui_queue.put(("status", "Broadcast running…"))
        return "resume_reopen"

    # --- Presets & UI Callbacks -----------------------------------------------
    def _on_preset_selected(self, _event=None):
        name = self.cmb_preset.get()
        if name in self.presets:
            self.txt_message.delete("1.0", tk.END)
            self.txt_message.insert("1.0", self.presets[name])

    def save_preset_dialog(self):
        text = self.txt_message.get("1.0", tk.END).strip()
        default_name = self.cmb_preset.get() or "New Preset"
        name = simpledialog.askstring("Save Message Preset", "Preset name:", initialvalue=default_name, parent=self.root)
        if not name or not name.strip():
            return
        name = name.strip()
        self.presets[name] = text
        save_presets(self.presets)
        self.cmb_preset.configure(values=list(self.presets.keys()))
        self.cmb_preset.set(name)
        self.log(f"✅ Saved preset '{name}'.")

    def delete_preset(self):
        name = self.cmb_preset.get()
        if not name or name not in self.presets:
            return
        if not messagebox.askyesno("Delete Preset", f"Delete preset '{name}'?"):
            return
        del self.presets[name]
        save_presets(self.presets)
        names = list(self.presets.keys())
        self.cmb_preset.configure(values=names)
        self.cmb_preset.set(names[0] if names else "")
        self.log(f"ℹ️ Deleted preset '{name}'.")

    def _on_hours_toggle(self):
        state = "normal" if self.var_hours.get() else "disabled"
        self.ent_start_hr.configure(state=state)
        self.ent_end_hr.configure(state=state)

    def _set_label(self, label, text, kind="muted"):
        colour = {"ok": COLORS["ok"], "err": COLORS["err"], "muted": COLORS["muted"]}[kind]
        label.configure(text=text, foreground=colour)

    def refresh_summary(self):
        if self.is_running:
            return
        path = self.ent_data.get().strip()
        if not path:
            self._set_label(self.lbl_data, "No customer file selected.")
            self._set_label(self.lbl_placeholders, "")
            return
        if path.lower().startswith("gsheet:"):
            self._set_label(self.lbl_data, f"☁️  Live Google Sheet (Read-Only): {path.split(':', 1)[1].strip()}", "ok")
            self._set_label(self.lbl_placeholders, "Placeholders load when the campaign starts.")
            return
        try:
            loader = ReadOnlyCustomerLoader(path)
            loader.load()
            cc = "".join(ch for ch in self.ent_cc.get() if ch.isdigit())
            info = loader.analyze(self.ent_campaign.get().strip(), self.ent_tags.get().strip(), cc, self.db)
            if info["sample_row"]:
                self._last_sample_row = info["sample_row"]
            text = (
                f"📊  {info['total']} rows · {info['subscribed']} subscribed · "
                f"{info['seg_match']} in tag filter · {info['suppressed']} opted-out/invalid in DB · "
                f"{info['pending']} ready to send"
            )
            for note in loader.notes:
                text += f"\n⚠  {note}"
            self._set_label(self.lbl_data, text, "ok" if not loader.notes else "err")
            cols = ", ".join(f"{{{c}}}" for c in loader.available_placeholders[:8])
            self._set_label(self.lbl_placeholders, f"Available placeholders: {cols}" if cols else "")
        except Exception as e:
            self._set_label(self.lbl_data, f"❌  {e}", "err")
            self._set_label(self.lbl_placeholders, "")

    def refresh_media_summary(self):
        paths = [p.strip() for p in self.ent_image.get().split(";") if p.strip()]
        if not paths:
            self._set_label(self.lbl_media, "No photos/PDFs selected — text-only mode.")
            return
        pdfs = [p for p in paths if p.lower().endswith(".pdf")]
        missing = [os.path.basename(p) for p in paths if not os.path.exists(p)]
        text = f"🖼  {len(paths) - len(pdfs)} photo(s)    📄  {len(pdfs)} PDF(s)"
        if missing:
            self._set_label(self.lbl_media, text + f"\n❌  Not found: {', '.join(missing)}", "err")
        else:
            self._set_label(self.lbl_media, text, "ok")

    def browse_data(self):
        path = filedialog.askopenfilename(
            title="Select your customer list (Read-Only)",
            filetypes=[
                ("Customer lists", "*.xlsx *.xls *.csv *.tsv *.txt *.ods *.json *.vcf"),
                ("All Files", "*.*"),
            ],
        )
        if path:
            self.ent_data.delete(0, tk.END)
            self.ent_data.insert(0, os.path.normpath(path))
            self.refresh_summary()

    def browse_image(self):
        paths = filedialog.askopenfilenames(
            title="Select One or More Photos or PDF Catalogs",
            filetypes=[("Photos & PDFs", "*.jpg *.jpeg *.png *.webp *.pdf"), ("All Files", "*.*")],
        )
        if paths:
            self.ent_image.delete(0, tk.END)
            self.ent_image.insert(0, ";".join(os.path.normpath(p) for p in paths))
            self.refresh_media_summary()

    def clear_media(self):
        self.ent_image.delete(0, tk.END)
        self.refresh_media_summary()

    def export_db(self):
        try:
            (sup_p, hist_p, skip_p), (n_sup, n_hist, n_skip) = self.db.export_csvs(EXPORT_DIR)
            self.log(f"✅ Exported DB reports to '{EXPORT_DIR}'.")
            messagebox.showinfo(
                "Export Complete",
                f"Exported to:\n{EXPORT_DIR}\n\n"
                f"• {os.path.basename(sup_p)} ({n_sup} opt-out/invalid)\n"
                f"• {os.path.basename(hist_p)} ({n_hist} sent)\n"
                f"• {os.path.basename(skip_p)} ({n_skip} skipped/blocked)",
            )
        except Exception as e:
            messagebox.showerror("Export Error", str(e))

    def collect_and_save_config(self):
        campaign_id = self.ent_campaign.get().strip()
        if not campaign_id:
            raise ValueError("Campaign ID can't be empty.")
        try:
            limit = int(self.ent_limit.get().strip() or 80)
        except ValueError:
            raise ValueError("Target cap must be a whole number.")
        if limit < 1:
            raise ValueError("Target cap must be at least 1.")

        start_hr = self.ent_start_hr.get().strip()
        end_hr = self.ent_end_hr.get().strip()
        if self.var_hours.get():
            parse_hhmm(start_hr)
            parse_hhmm(end_hr)

        msg = self.txt_message.get("1.0", tk.END).strip()
        raw_media = [p.strip() for p in self.ent_image.get().split(";") if p.strip()]
        if not msg and not raw_media:
            raise ValueError("Select at least one Photo/PDF OR write a custom message.")
        for p in raw_media:
            if not os.path.exists(p):
                raise ValueError(f"File not found:\n{p}")

        self.config["data_source"] = self.ent_data.get().strip()
        self.config["campaign_id"] = campaign_id
        self.config["tag_filter"] = self.ent_tags.get().strip()
        self.config["engine_mode"] = self.cmb_engine.get().strip() or ENGINE_MODES[0]
        self.config["message_template"] = msg
        self.config["selected_preset"] = self.cmb_preset.get().strip()
        self.config["image_path"] = ";".join(raw_media)
        self.config["daily_limit"] = limit
        self.config["country_code"] = "".join(ch for ch in self.ent_cc.get() if ch.isdigit())
        self.config["optout_footer"] = bool(self.var_optout.get())
        self.config["image_jitter"] = bool(self.var_img_jitter.get())
        self.config["skip_active_chats"] = bool(self.var_skip_active.get())
        self.config["cooldown_24h"] = bool(self.var_cooldown_24h.get())
        self.config["daily_cap_jitter"] = bool(self.var_cap_jitter.get())
        self.config["business_hours_enabled"] = bool(self.var_hours.get())
        self.config["business_start"] = start_hr
        self.config["business_end"] = end_hr
        self.config["test_phone"] = self.ent_test_phone.get().strip()
        save_config(self.config)

    def save_only(self):
        try:
            self.collect_and_save_config()
        except ValueError as e:
            messagebox.showerror("Error", str(e))
            return
        self.log("✅ Settings saved to campaign_config.json!")

    def stop_broadcast(self):
        self.is_running = False
        self.is_paused = False
        self.pause_event.set()
        self.log("🛑 Stopping after current action completes...")

    # --- Sleep, Network, Business Hours & Engine Factory ----------------------
    def interruptible_sleep(self, seconds: float):
        remaining = float(seconds)
        while self.is_running and remaining > 0:
            if not self.pause_event.is_set():
                time.sleep(0.2)
                continue
            step = min(0.2, remaining)
            time.sleep(step)
            remaining -= step

    def wait_for_internet(self, max_seconds=900) -> bool:
        waited, announced = 0, False
        while self.is_running:
            if internet_ok():
                if announced:
                    self.log("✅ Connection is back — continuing.")
                return True
            if not announced:
                self.log("📡 No internet connection — pausing until it's back...")
                announced = True
            if waited >= max_seconds:
                self.log(f"❌ Still no internet after {max_seconds // 60} minutes — stopping.")
                return False
            self.interruptible_sleep(10)
            waited += 10
        return False

    def wait_for_business_hours(self, cfg: dict) -> bool:
        if not cfg.get("business_hours_enabled"):
            return True
        start_s, end_s = cfg["business_start"], cfg["business_end"]
        announced = False
        while self.is_running:
            if is_within_business_hours(start_s, end_s):
                if announced:
                    self.log(f"✅ Inside business hours ({start_s}–{end_s}) — resuming.")
                    self.ui_queue.put(("status", "Broadcast running…"))
                return True
            if not announced:
                self.log(f"🕒 Outside business hours ({start_s}–{end_s}). Waiting until window opens...")
                self.ui_queue.put(("status", f"Paused until {start_s}…"))
                announced = True
            self.interruptible_sleep(30)
        return False

    def _create_and_start_engine(self, cfg: dict):
        mode = cfg.get("engine_mode", ENGINE_MODES[0])
        if mode != ENGINE_MODES[2]:
            desktop_engine = DesktopWhatsAppEngine(self.log, self.interruptible_sleep)
            try:
                desktop_engine.start()
                return desktop_engine
            except DesktopUnavailableError as e:
                if mode == ENGINE_MODES[1]:
                    raise RuntimeError(f"Desktop Only mode failed: {e}")
                self.log(f"⚠️ Desktop engine unavailable ({e}). Falling back to Browser (Playwright SPA)...")

        browser_engine = BrowserWhatsAppEngine(
            cfg, self.log, self.interruptible_sleep, self.wait_for_internet, lambda: self.is_running
        )
        browser_engine.start()
        return browser_engine

    # --- Send Test Preview ----------------------------------------------------
    def start_test_send(self):
        if self.is_running:
            return
        try:
            self.collect_and_save_config()
        except ValueError as e:
            messagebox.showerror("Error", str(e))
            return

        test_phone = clean_phone(self.config["test_phone"], self.config["country_code"])
        if not 10 <= len(test_phone) <= 15:
            messagebox.showerror("Test Number Needed", "Enter your own valid WhatsApp number in 'Test number' first.")
            return

        self._set_running_ui(True, "Sending test preview…", allow_pause=False)
        self._update_progress(0, 1)
        threading.Thread(target=self._run_test_wrapper, args=(test_phone,), daemon=True).start()

    def _run_test_wrapper(self, test_phone: str):
        try:
            self._run_test_send(test_phone)
        except Exception as e:
            self.log(f"❌ Test send error: {e}")
        finally:
            self.is_running = False
            self.ui_queue.put(("finished", True))

    def _run_test_send(self, test_phone: str):
        cfg = dict(self.config)
        all_files = [p.strip() for p in cfg["image_path"].split(";") if p.strip()]
        image_files = [f for f in all_files if not f.lower().endswith(".pdf")]
        pdf_files = [f for f in all_files if f.lower().endswith(".pdf")]
        rendered = render_message(cfg["message_template"], self._last_sample_row, cfg["optout_footer"])

        self.log(f"🧪 Sending test preview to {test_phone} (will NOT be recorded in SQLite)...")
        engine = self._create_and_start_engine(cfg)
        contact_tmp = None
        try:
            status = engine.open_chat(test_phone)
            if status != "OK":
                self.log(f"❌ Could not verify/open chat for {test_phone} ({status}).")
                return
            self.interruptible_sleep(random.uniform(1.8, 3.0))

            if not image_files and not pdf_files:
                engine.send_text(rendered)
            else:
                staged_imgs, staged_pdfs, contact_tmp = build_contact_media_bundle(
                    image_files, pdf_files, cfg["image_jitter"], self.log
                )
                if staged_imgs:
                    engine.send_media(staged_imgs, is_pdf=False, caption=rendered)
                if staged_pdfs:
                    engine.send_media(staged_pdfs, is_pdf=True, caption="" if staged_imgs else rendered)

            self._progress(1, 1)
            self.log(f"✅ Verified test preview delivered via {engine.name} to {test_phone}!")
        finally:
            if contact_tmp and os.path.exists(contact_tmp):
                shutil.rmtree(contact_tmp, ignore_errors=True)
            engine.close()

    # --- Full Campaign Broadcast ----------------------------------------------
    def start_thread(self, skip_confirm=False):
        if self.is_running:
            return
        try:
            self.collect_and_save_config()
        except ValueError as e:
            messagebox.showerror("Error", str(e))
            return

        data_path = self.config["data_source"]
        if not data_path.lower().startswith("gsheet:"):
            if not data_path or not os.path.exists(data_path):
                messagebox.showerror("Error", "Please select your customer list file.")
                return

        if not skip_confirm and not data_path.lower().startswith("gsheet:"):
            try:
                loader = ReadOnlyCustomerLoader(data_path)
                loader.load()
                info = loader.analyze(
                    self.config["campaign_id"], self.config["tag_filter"],
                    self.config["country_code"], self.db,
                )
            except Exception as e:
                messagebox.showerror("Data Load Error", str(e))
                return

            if info["pending"] == 0:
                messagebox.showinfo(
                    "Nothing to Send",
                    "0 subscribed pending contacts match your campaign & tag filter.\n"
                    "(Check that 'Subscribed' is set to 'yes' in Excel.)",
                )
                return

            seg = self.config["tag_filter"] or "All tags"
            hrs = (
                f"{self.config['business_start']}–{self.config['business_end']}"
                if self.config["business_hours_enabled"] else "Disabled"
            )
            media_cnt = len([p for p in self.config["image_path"].split(";") if p.strip()])
            msg_note = "drip-typed caption" if self.config["message_template"] else "media-only (no caption)"
            mode_txt = "Text-only (drip-typed)" if media_cnt == 0 else f"{media_cnt} file(s) + {msg_note}"

            ok = messagebox.askyesno(
                "Confirm Broadcast",
                f"Engine: {self.config['engine_mode']}\n"
                f"Campaign: {self.config['campaign_id']}\n"
                f"Segment: {seg}\n"
                f"Payload: {mode_txt}\n"
                f"Business hours: {hrs}\n\n"
                f"Pending eligible contacts: {info['pending']} (target cap: {self.config['daily_limit']})\n"
                f"Every chat is verified against the target phone before sending.\n"
                f"Your Excel file remains 100% read-only. You can hit ⏸ Pause anytime.\n\nProceed?",
            )
            if not ok:
                return

        self._set_running_ui(True, "Starting engine…", allow_pause=True)
        self._update_progress(0, self.config["daily_limit"])
        threading.Thread(target=self.run_broadcast, daemon=True).start()

    def run_broadcast(self):
        try:
            self._run_broadcast()
        except Exception as e:
            self.log(f"❌ Error: {e}")
        finally:
            self.is_running = False
            self.is_paused = False
            self.pause_event.set()
            self.log("🏁 Session finished!")
            self.ui_queue.put(("finished", False))

    def _run_broadcast(self):
        cfg = dict(self.config)
        self.log(f"📂 Reading customer list (read-only) from '{cfg['data_source']}'...")
        try:
            loader = ReadOnlyCustomerLoader(cfg["data_source"])
            df = loader.load()
        except Exception as e:
            self.log(f"❌ Data Load Error: {e}")
            return

        for note in loader.notes:
            self.log(f"⚠️ {note}")

        all_files = [p.strip() for p in cfg["image_path"].split(";") if p.strip()]
        image_files = [f for f in all_files if not f.lower().endswith(".pdf")]
        pdf_files = [f for f in all_files if f.lower().endswith(".pdf")]

        effective_limit = compute_effective_limit(cfg["daily_limit"], cfg["daily_cap_jitter"])
        self._progress(0, effective_limit)
        if effective_limit != cfg["daily_limit"]:
            self.log(f"🎲 Natural daily cap for this session: {effective_limit} (target {cfg['daily_limit']}).")

        campaign_id = cfg["campaign_id"]
        country_code = cfg["country_code"]
        tag_filter = cfg["tag_filter"]

        suppressed = self.db.get_suppressed_phones()
        done_phones = self.db.get_sent_phones(campaign_id)
        sent_today = invalid = optouts = active_skipped = mismatch_skipped = dupes = partial = skipped_suppressed = 0
        sent_since_break = 0
        next_break_at = random.randint(6, 13) if cfg["daily_cap_jitter"] else 10

        if not self.wait_for_business_hours(cfg):
            return

        engine = self._create_and_start_engine(cfg)
        try:
            self.ui_queue.put(("status", f"Running on {engine.name}…"))
            warmup = random.uniform(4.5, 9.5)
            self.log(f"⏳ Natural session warm-up ({warmup:.1f}s)...")
            self.interruptible_sleep(warmup)

            rows_list = [row.to_dict() for _, row in df.iterrows()]
            row_idx = 0

            while row_idx < len(rows_list):
                if not self.is_running:
                    self.log("⏹ Broadcast stopped by user.")
                    break
                if sent_today >= effective_limit:
                    self.log(f"🎯 Reached session cap ({effective_limit}). Will resume next session!")
                    break
                if not self.wait_for_business_hours(cfg):
                    break

                cp = self.check_pause_point("opening next chat")
                if cp == "stop":
                    break
                if cp == "skip":
                    row_idx += 1
                    continue

                row = rows_list[row_idx]
                if not is_subscribed(row.get("Subscribed", "")):
                    row_idx += 1
                    continue
                if not row_matches_tags(row.get("Tags", ""), tag_filter):
                    row_idx += 1
                    continue

                name = str(row["Name"]).strip()
                raw_phone = str(row["Phone"]).strip()
                phone = clean_phone(raw_phone, country_code)

                if not 10 <= len(phone) <= 15:
                    self.log(f"🚫 {name or 'Row'} ({raw_phone}) invalid phone — suppressed in SQLite.")
                    if phone:
                        self.db.mark_contact_status(phone, name, "invalid", "Invalid phone format")
                        suppressed[phone] = "invalid"
                    invalid += 1
                    row_idx += 1
                    continue

                if phone in suppressed:
                    skipped_suppressed += 1
                    row_idx += 1
                    continue

                if phone in done_phones:
                    dupes += 1
                    row_idx += 1
                    continue

                message_text = render_message(cfg["message_template"], row, cfg["optout_footer"])
                if not message_text and not image_files and not pdf_files:
                    row_idx += 1
                    continue

                label = name or phone
                self.log(f"[{sent_today + 1}/{effective_limit}] Opening & verifying chat for {label} ({phone})...")

                step_sent = False
                contact_tmp = None
                try:
                    status = engine.open_chat(phone, expected_name=name)

                    if status == "INVALID":
                        self.log(f"🚫 {label} ({phone}) is NOT on WhatsApp — suppressed in SQLite.")
                        self.db.mark_contact_status(phone, name, "invalid", "Not on WhatsApp")
                        suppressed[phone] = "invalid"
                        invalid += 1
                        row_idx += 1
                        self.interruptible_sleep(random.uniform(2.0, 4.0))
                        continue
                    elif status == "MISMATCH":
                        self.log(
                            f"🛑 Safety block: couldn't confirm open chat belongs to {label} ({phone}) — "
                            f"skipped to prevent messaging the wrong customer!"
                        )
                        self.db.log_skip(campaign_id, phone, name, "Chat verification mismatch")
                        mismatch_skipped += 1
                        row_idx += 1
                        continue
                    elif status == "TIMEOUT":
                        self.log(f"⚠️ Slow load for {label} — skipping for now (will retry next run).")
                        row_idx += 1
                        continue

                    self.interruptible_sleep(random.uniform(1.8, 4.0))

                    cp = self.check_pause_point(f"sending to {label}")
                    if cp == "stop":
                        break
                    if cp == "skip":
                        self.db.log_skip(campaign_id, phone, name, "Manual skip during pause")
                        row_idx += 1
                        continue
                    if cp in ("retry", "resume_reopen"):
                        # Re-open and re-verify target chat cleanly
                        continue

                    conv_state = engine.inspect_conversation(cfg["skip_active_chats"], cfg["cooldown_24h"])
                    if conv_state == "OPT_OUT":
                        self.log(f"🛑 {label} replied STOP! Permanently opted out in SQLite.")
                        self.db.mark_contact_status(phone, name, "opted_out", "Replied STOP")
                        suppressed[phone] = "opted_out"
                        optouts += 1
                        row_idx += 1
                        continue
                    elif conv_state == "ACTIVE_INQUIRY":
                        self.log(f"💬 Skipped {label} — unanswered inquiry today! Reply manually from phone/desktop.")
                        self.db.log_skip(campaign_id, phone, name, "Active unanswered inquiry today")
                        active_skipped += 1
                        row_idx += 1
                        continue
                    elif conv_state == "COOLDOWN_24H":
                        self.log(f"💬 Skipped {label} — you already messaged/voice-noted them today (24h cooldown).")
                        self.db.log_skip(campaign_id, phone, name, "24h mobile-reply cooldown")
                        active_skipped += 1
                        row_idx += 1
                        continue
                    elif conv_state == "ACTIVE_TODAY":
                        self.log(f"💬 Skipped {label} — active chat today detected on Desktop.")
                        self.db.log_skip(campaign_id, phone, name, "Active chat today (Desktop)")
                        active_skipped += 1
                        row_idx += 1
                        continue

                    if not image_files and not pdf_files:
                        self.log(f"✍️ Drip-typing message to {label}...")
                        engine.send_text(message_text)
                        step_sent = True
                    else:
                        staged_imgs, staged_pdfs, contact_tmp = build_contact_media_bundle(
                            image_files, pdf_files, cfg["image_jitter"], self.log
                        )
                        if staged_imgs:
                            self.log(f"📎 Sending {len(staged_imgs)} photo(s) to {label}...")
                            engine.send_media(staged_imgs, is_pdf=False, caption=message_text)
                            step_sent = True

                        if staged_pdfs:
                            cp_pdf = self.check_pause_point(f"sending PDF to {label}")
                            if cp_pdf == "stop":
                                raise RuntimeError("Stopped before PDF step")
                            if cp_pdf == "resume_reopen":
                                reopen_status = engine.open_chat(phone, expected_name=name)
                                if reopen_status != "OK":
                                    raise RuntimeError(f"Chat re-verification failed before PDF ({reopen_status})")
                                self.interruptible_sleep(1.5)
                            self.log(f"📄 Sending {len(staged_pdfs)} PDF(s) to {label}...")
                            engine.send_media(staged_pdfs, is_pdf=True, caption="" if staged_imgs else message_text)
                            step_sent = True

                    sent_today += 1
                    sent_since_break += 1
                    done_phones.add(phone)
                    self.db.record_send(campaign_id, phone, name, status="sent")
                    self._progress(sent_today, effective_limit)
                    self.log(f"✅ Verified & delivered to {label}! ({sent_today}/{effective_limit})")
                    row_idx += 1

                    if sent_today < effective_limit and self.is_running:
                        if sent_since_break >= next_break_at:
                            coffee_break = random.randint(300, 540)
                            self.log(
                                f"☕ Sent {sent_since_break} in this burst. Taking a {coffee_break // 60}m "
                                f"{coffee_break % 60}s human break..."
                            )
                            self.interruptible_sleep(coffee_break)
                            sent_since_break = 0
                            next_break_at = random.randint(6, 13) if cfg["daily_cap_jitter"] else 10
                        else:
                            delay = skewed_inter_contact_delay()
                            self.log(f"⏳ Human pacing wait: {delay}s...")
                            self.interruptible_sleep(delay)

                except Exception as e:
                    if step_sent:
                        partial += 1
                        done_phones.add(phone)
                        self.db.record_send(campaign_id, phone, name, status="partial")
                        self.log(
                            f"⚠️ Partial send for {label} ({short_error(e)}). Logged [partial] to prevent duplicate blast."
                        )
                    else:
                        self.log(f"❌ Error with {label}: {short_error(e)}")
                    row_idx += 1
                finally:
                    if contact_tmp and os.path.exists(contact_tmp):
                        shutil.rmtree(contact_tmp, ignore_errors=True)

            if self.is_running and sent_today > 0:
                self.interruptible_sleep(random.uniform(4.0, 7.5))

            self.log(
                f"📊 Summary ({engine.name}) — sent: {sent_today} · partial: {partial} · "
                f"active/24h skipped: {active_skipped} · mismatch blocked: {mismatch_skipped} · "
                f"invalid: {invalid} · opted out: {optouts} · suppressed: {skipped_suppressed} · already sent: {dupes}"
            )
        finally:
            engine.close()


if __name__ == "__main__":
    auto_flag = "--auto" in sys.argv
    root = tk.Tk()
    app = BroadcastApp(root, auto_start=auto_flag)
    root.mainloop()
