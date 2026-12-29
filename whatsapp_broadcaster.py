# WhatsApp Smart Broadcaster (Hardened Edition)
#
# Requirements:  pip install pandas openpyxl playwright pillow gspread
# Needs Google Chrome or Microsoft Edge installed.

import csv
import os
import re
import sys
import json
import time
import queue
import random
import shutil
import socket
import tempfile
import threading
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from playwright.sync_api import (
    sync_playwright,
    Error as PlaywrightError,
    TimeoutError as PlaywrightTimeoutError,
)

try:
    import gspread
except ImportError:
    gspread = None

# Ensures the .exe always reads/writes files in its own folder
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_FILE = os.path.join(BASE_DIR, "campaign_config.json")
SERVICE_ACCOUNT_FILE = os.path.join(BASE_DIR, "service_account.json")
LOG_DIR = os.path.join(BASE_DIR, "logs")

# Exact full-line opt-out phrases (English + Hinglish) to avoid false positives
OPT_OUT_KEYWORDS = {
    "stop", "please stop", "stop it", "stop messages", "stop updates",
    "unsubscribe", "opt out", "opt-out", "optout", "cancel", "remove",
    "remove me", "no more", "dont send", "don't send", "do not send",
    "band karo", "band kro", "mat bhejo", "na bhejo", "msg mat karo",
}

WRITABLE_EXTS = {".xlsx", ".csv", ".tsv", ".txt", ".ods", ".json"}
READ_ONLY_EXTS = {".xls", ".vcf"}
SUPPORTED_EXTS = WRITABLE_EXTS | READ_ONLY_EXTS

COLUMN_ALIASES = {
    "Name": ["name", "customer name", "full name", "contact name", "client name",
             "display name", "customer", "client"],
    "Phone": ["phone", "phone number", "phone no", "mobile", "mobile number", "mobile no",
              "mobile phone", "cell", "cell phone", "whatsapp", "whatsapp number",
              "whatsapp no", "contact number", "contact no", "telephone", "tel",
              "number", "phone 1 value"],
    "Subscribed": ["subscribed", "subscribe", "subscription", "opt in", "optin", "consent"],
    "Last_Campaign": ["last campaign", "lastcampaign"],
}
SUBSCRIBED_VALUES = {"yes", "y", "true", "1"}

OPT_OUT_FOOTER = (
    "_{Don't want|Tired of|To stop} these {updates|alerts|messages}? "
    "Reply *STOP* to {opt out|unsubscribe}._"
)

DEFAULT_CONFIG = {
    "data_source": os.path.join(BASE_DIR, "customers.xlsx"),
    "campaign_id": "Festive_Offer_2026",
    "product_name": "",
    "new_price": "",
    "image_path": os.path.join(BASE_DIR, "product.jpg"),
    "daily_limit": 80,
    "country_code": "91",
    "pictures_only": True,
    "optout_footer": True,
    "session_dir": "",
    "browser": "auto",
}

# --- UI theme -----------------------------------------------------------------
COLORS = {
    "bg": "#F0F2F5", "card": "#FFFFFF", "border": "#DCE0E4",
    "header": "#075E54", "header_sub": "#CDE9E4",
    "primary": "#128C7E", "primary_dark": "#0B6F63", "accent": "#25D366",
    "danger": "#E5484D", "danger_dark": "#C93C41",
    "secondary": "#E9EDEF", "secondary_dark": "#D9DEE1",
    "text": "#111B21", "muted": "#667781", "ok": "#1B8A4B", "err": "#D64545",
    "log_bg": "#0B141A", "log_fg": "#E9EDEF", "log_ts": "#667781", "log_muted": "#8696A0",
    "log_ok": "#25D366", "log_warn": "#FFC857", "log_err": "#FF6B6B",
}
FONT = ("Segoe UI", 10)
FONT_BOLD = ("Segoe UI", 10, "bold")
FONT_SMALL = ("Segoe UI", 9)
FONT_TITLE = ("Segoe UI", 11, "bold")


# ---------------------------------------------------------------------------
# Config & Spintax helpers
# ---------------------------------------------------------------------------
def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return {**DEFAULT_CONFIG, **json.load(f)}
        except (json.JSONDecodeError, OSError):
            pass
    return DEFAULT_CONFIG.copy()


def save_config(cfg):
    parent = os.path.dirname(os.path.abspath(CONFIG_FILE)) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".cfg_", suffix=".json", dir=parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=4, ensure_ascii=False)
        os.replace(tmp_path, CONFIG_FILE)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass
        raise


def spin_text(template: str) -> str:
    pattern = re.compile(r"\{([^{}]*)\}")
    while True:
        match = pattern.search(template)
        if not match:
            break
        options = match.group(1).split("|")
        template = template[:match.start()] + random.choice(options) + template[match.end():]
    return template


def build_unique_caption(name: str, product_name: str, new_price: str) -> str:
    product_name = product_name.strip()
    new_price = new_price.strip()

    if not product_name and not new_price:
        return ""

    if product_name and new_price:
        body = (
            "{Check out|Take a look at|Here is|Sharing} our {updated|latest|new} "
            "*@@PRODUCT@@* — now {available at|priced at|going for} just *@@PRICE@@*! {🔥|🏷️|⚡}"
        )
    elif product_name:
        body = "{Check out|Take a look at|Here is|Sharing} our {updated|latest|new} *@@PRODUCT@@*! {🔥|✨|⚡}"
    else:
        body = "{Check out|Take a look at|Sharing} our {updated|latest|new} price update: *@@PRICE@@*! {🔥|🏷️|⚡}"

    spintax_template = (
        "{Hey|Hi|Hello|Greetings} @@NAME@@! {👋|😊|✨|🙌}\n\n"
        + body + "\n\n"
        "{Let us know|Reply here|Drop a message|Ping us} if you'd like to {grab one|order|book yours}.\n"
        "---\n"
        + OPT_OUT_FOOTER
    )
    caption = spin_text(spintax_template)
    return (
        caption.replace("@@NAME@@", name)
        .replace("@@PRODUCT@@", product_name)
        .replace("@@PRICE@@", new_price)
    )


def build_caption(name: str, cfg: dict) -> str:
    if cfg.get("pictures_only", True):
        return spin_text(OPT_OUT_FOOTER) if cfg.get("optout_footer") else ""
    return build_unique_caption(name, cfg.get("product_name", ""), cfg.get("new_price", ""))


def is_subscribed(value) -> bool:
    return str(value).strip().lower() in SUBSCRIBED_VALUES


def is_campaign_done(value, campaign_id: str) -> bool:
    v = str(value).strip()
    return v == campaign_id or v.startswith(f"{campaign_id} [")


def clean_phone(raw, country_code="") -> str:
    """Handles multi-number ERP cells (e.g. '9811012345 / 9811099999') safely."""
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


def _norm_header(text) -> str:
    return re.sub(r"[\s_\-]+", " ", str(text).strip().lower())


# ---------------------------------------------------------------------------
# WhatsApp Web & Network helpers
# ---------------------------------------------------------------------------
def has_customer_opted_out(page) -> bool:
    incoming_bubbles = page.locator("div.message-in")
    count = incoming_bubbles.count()
    for i in range(max(0, count - 3), count):
        text = incoming_bubbles.nth(i).inner_text().strip().lower()
        for line in (l.strip() for l in text.splitlines() if l.strip()):
            cleaned = re.sub(r"\s+", " ", line.strip(" .!?,\"'"))
            if cleaned in OPT_OUT_KEYWORDS:
                return True
    return False


def wait_for_chat_or_invalid(page, timeout=30000) -> str:
    composer = page.locator('#main footer div[contenteditable="true"], footer div[contenteditable="true"]')
    invalid_popup = page.locator(
        'div[role="dialog"], div[data-animate-modal-popup="true"]'
    ).filter(has_text=re.compile(r"invalid|not on whatsapp|isn't on whatsapp", re.I))

    deadline = time.time() + timeout / 1000
    while time.time() < deadline:
        try:
            if invalid_popup.first.is_visible():
                return "INVALID"
            if composer.first.is_visible():
                return "OK"
        except PlaywrightError:
            pass
        time.sleep(0.5)
    return "TIMEOUT"


def type_multiline_text(page, text: str):
    """Types multiline text using Shift+Enter so newlines don't prematurely submit."""
    lines = text.splitlines()
    for idx, line in enumerate(lines):
        if line:
            page.keyboard.insert_text(line)
        if idx < len(lines) - 1:
            page.keyboard.press("Shift+Enter")


def send_attached_media(page, attach_selector: str, menu_pattern, files, caption: str, log):
    """Attaches files, optionally types caption inside preview modal, clicks Send, and waits for closure."""
    page.locator('#main footer').locator(attach_selector).first.click()
    time.sleep(0.8)

    with page.expect_file_chooser(timeout=15000) as fc_info:
        page.get_by_text(menu_pattern).first.click()
    fc_info.value.set_files(files)

    # Since the main composer is empty (no &text= in URL), the only Send button is inside the media modal
    send_btn = page.locator(
        'div[role="button"][aria-label="Send"], '
        'button[aria-label="Send"], '
        'span[data-icon="send"], '
        'span[data-icon="wds-ic-send-filled"]'
    ).last
    send_btn.wait_for(state="visible", timeout=25000)
    time.sleep(random.uniform(1.0, 1.8))

    if caption:
        caption_box = page.locator(
            'div[contenteditable="true"][aria-label*="caption" i], '
            'div[contenteditable="true"][data-placeholder*="caption" i], '
            'div[role="textbox"][contenteditable="true"]'
        )
        typed = False
        # Pick the first visible caption box that isn't inside #main footer
        for i in range(caption_box.count()):
            candidate = caption_box.nth(i)
            try:
                if candidate.is_visible() and not candidate.evaluate("el => !!el.closest('#main footer')"):
                    candidate.click()
                    time.sleep(0.3)
                    type_multiline_text(page, caption)
                    time.sleep(0.5)
                    typed = True
                    break
            except PlaywrightError:
                continue
        if not typed:
            log("⚠️ Couldn't find the media caption box — sending media without caption.")

    send_btn.click()
    try:
        send_btn.wait_for(state="hidden", timeout=25000)
    except PlaywrightTimeoutError:
        log("⚠️ Media preview took unusually long to close — verifying upload before continuing.")
    time.sleep(random.uniform(2.5, 4.0))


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


def prepare_images(files, log):
    """Converts .webp files to .jpg in a temp folder (returned so caller cleans it up)."""
    out, warned, tmp_dir = [], False, None
    for f in files:
        if f.lower().endswith(".webp"):
            try:
                from PIL import Image
                tmp_dir = tmp_dir or tempfile.mkdtemp(prefix="wa_media_")
                dst = os.path.join(tmp_dir, os.path.splitext(os.path.basename(f))[0] + ".jpg")
                Image.open(f).convert("RGB").save(dst, "JPEG", quality=92)
                log(f"🖼 Converted {os.path.basename(f)} to JPEG so it isn't sent as a sticker.")
                out.append(dst)
                continue
            except ImportError:
                if not warned:
                    log("⚠️ .webp pictures may be sent as stickers. Run 'pip install pillow' or use JPG/PNG.")
                    warned = True
            except Exception as e:
                log(f"⚠️ Couldn't convert {os.path.basename(f)}: {e}")
        out.append(f)
    return out, tmp_dir


# ---------------------------------------------------------------------------
# Customer Data Store (Excel / CSV / VCF / JSON / Live Google Sheets)
# ---------------------------------------------------------------------------
class CustomerDataStore:
    def __init__(self, path, log=print, on_converted=None):
        self.path = path.strip()
        self.is_gsheet = self.path.lower().startswith("gsheet:")
        self.ext = os.path.splitext(self.path)[1].lower()
        self.log = log
        self.on_converted = on_converted
        self.df = None
        self.ws = None
        self.col_map = {}
        self.dirty = False
        self.sep = "\t" if self.ext == ".tsv" else ","
        self.reverse = {}
        self.notes = []

    def load(self):
        self.notes = []
        if self.is_gsheet:
            if gspread is None:
                raise RuntimeError("Run 'pip install gspread' to use Google Sheets.")
            if not os.path.exists(SERVICE_ACCOUNT_FILE):
                raise FileNotFoundError(f"Missing {SERVICE_ACCOUNT_FILE} for Google Sheets.")
            sheet_name = self.path.split(":", 1)[1].strip()
            gc = gspread.service_account(filename=SERVICE_ACCOUNT_FILE)
            sh = gc.open(sheet_name)
            self.ws = sh.sheet1
            records = self.ws.get_all_records()
            df = pd.DataFrame(records).fillna("").astype(str)
            headers = self.ws.row_values(1)
            if "Last_Campaign" not in headers:
                self.ws.update_cell(1, len(headers) + 1, "Last_Campaign")
                headers.append("Last_Campaign")
                df["Last_Campaign"] = ""
            self.col_map = {name: idx + 1 for idx, name in enumerate(headers)}
            self.df = self._normalize_columns(df)
            return self.df

        if not os.path.exists(self.path):
            raise FileNotFoundError(f"Customer file not found: {self.path}")
        if self.ext not in SUPPORTED_EXTS:
            raise ValueError(
                f"Unsupported file type '{self.ext}'. Use: "
                + ", ".join(sorted(SUPPORTED_EXTS))
            )

        if self.ext == ".xlsx":
            df = pd.read_excel(self.path, dtype=str, keep_default_na=False)
        elif self.ext == ".xls":
            df = pd.read_excel(self.path, dtype=str, keep_default_na=False, engine="xlrd")
        elif self.ext == ".ods":
            df = pd.read_excel(self.path, dtype=str, keep_default_na=False, engine="odf")
        elif self.ext in (".csv", ".tsv", ".txt"):
            df = self._read_delimited()
        elif self.ext == ".json":
            df = self._read_json()
        else:
            df = self._read_vcf()

        df = df.fillna("").astype(str)
        self.df = self._normalize_columns(df)
        return self.df

    def _read_delimited(self):
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with open(self.path, "r", encoding=enc, newline="") as f:
                    sample = f.read(4096)
                    f.seek(0)
                    if self.ext == ".tsv":
                        self.sep = "\t"
                    else:
                        try:
                            self.sep = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
                        except csv.Error:
                            self.sep = ","
                    return pd.read_csv(f, sep=self.sep, dtype=str, keep_default_na=False)
            except UnicodeDecodeError:
                continue
        raise ValueError("Couldn't read the file's text encoding.")

    def _read_json(self):
        with open(self.path, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        if isinstance(data, dict):
            lists = [v for v in data.values() if isinstance(v, list)]
            data = lists[0] if lists else None
        if not isinstance(data, list) or not data:
            raise ValueError("JSON must be a list of customer objects.")
        return pd.DataFrame(data)

    def _read_vcf(self):
        text = None
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with open(self.path, "r", encoding=enc) as f:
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

    def _normalize_columns(self, df):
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
        self.reverse = {new: old for old, new in rename.items()}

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
        # Safe opt-in default: never auto-subscribe unconsented lists
        if "Subscribed" not in df.columns:
            df["Subscribed"] = "no"
            self.notes.append(
                "No 'Subscribed' column found — defaulted everyone to 'no'. "
                "Add 'Subscribed' = 'yes' for opted-in contacts before sending."
            )
        if "Last_Campaign" not in df.columns:
            df["Last_Campaign"] = ""
        return df

    def summary(self, campaign_id):
        sub = self.df["Subscribed"].map(is_subscribed)
        done = self.df["Last_Campaign"].map(lambda v: is_campaign_done(v, campaign_id))
        pending = sub & (~done)
        return {"total": len(self.df), "subscribed": int(sub.sum()), "pending": int(pending.sum())}

    def _find_gsheet_row(self, raw_phone: str, country_code: str = ""):
        """Dynamically finds the current row in Google Sheets to avoid row-shift overwrites."""
        phone_orig = self.reverse.get("Phone", "Phone")
        phone_col = self.col_map.get(phone_orig) or self.col_map.get("Phone")
        if not phone_col:
            return None
        target_clean = clean_phone(raw_phone, country_code)
        target_raw = str(raw_phone).strip()
        col_vals = self.ws.col_values(phone_col)
        for row_num, cell_val in enumerate(col_vals[1:], start=2):
            if target_clean and clean_phone(cell_val, country_code) == target_clean:
                return row_num
            if not target_clean and str(cell_val).strip() == target_raw:
                return row_num
        return None

    def update_row(self, index, updates: dict, raw_phone: str = "", country_code: str = ""):
        for col, val in updates.items():
            self.df.at[index, col] = val

        if self.is_gsheet:
            row_num = self._find_gsheet_row(raw_phone, country_code) if raw_phone else (index + 2)
            if row_num is None:
                self.log(f"⚠️ Contact ({raw_phone}) moved or deleted in Google Sheet — skipped remote update.")
                return
            for col, val in updates.items():
                orig_col = self.reverse.get(col, col)
                sheet_col = self.col_map.get(orig_col) or self.col_map.get(col)
                if sheet_col:
                    self.ws.update_cell(row_num, sheet_col, val)
            return

        self.dirty = True
        self.save()

    def update_cell(self, index, column, value, raw_phone: str = "", country_code: str = ""):
        self.update_row(index, {column: value}, raw_phone=raw_phone, country_code=country_code)

    def _converted_path(self):
        base = os.path.splitext(self.path)[0]
        candidate, n = base + ".xlsx", 0
        while os.path.exists(candidate):
            n += 1
            candidate = f"{base}_converted{'' if n == 1 else n}.xlsx"
        return candidate

    def _write(self):
        """Atomic write via temp file + os.replace so crashes never corrupt the master file."""
        out = self.df.rename(columns=self.reverse)
        parent_dir = os.path.dirname(os.path.abspath(self.path)) or "."
        fd, tmp_path = tempfile.mkstemp(prefix=".wa_tmp_", suffix=self.ext, dir=parent_dir)
        os.close(fd)
        try:
            if self.ext == ".xlsx":
                out.to_excel(tmp_path, index=False)
            elif self.ext == ".ods":
                out.to_excel(tmp_path, index=False, engine="odf")
            elif self.ext == ".json":
                out.to_json(tmp_path, orient="records", force_ascii=False, indent=2)
            else:
                out.to_csv(tmp_path, index=False, sep=self.sep, encoding="utf-8-sig")
            os.replace(tmp_path, self.path)
        except Exception:
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
            raise

    def save(self):
        if self.is_gsheet:
            return True
        try:
            if self.ext in READ_ONLY_EXTS:
                new_path = self._converted_path()
                self.log(f"ℹ️ Saving progress to '{os.path.basename(new_path)}'.")
                self.path, self.ext = new_path, ".xlsx"
                if self.on_converted:
                    self.on_converted(new_path)
            self._write()
            self.dirty = False
            return True
        except PermissionError:
            self.log("⚠️ Can't save customer file — close it in Excel! Will retry on next contact.")
        except Exception as e:
            self.log(f"⚠️ Couldn't save customer file: {e}")
        return False


# ---------------------------------------------------------------------------
# Modern Two-Column GUI Application
# ---------------------------------------------------------------------------
class BroadcastApp:
    def __init__(self, root, auto_start=False):
        self.root = root
        self.root.title("WhatsApp Smart Broadcaster")
        self.root.geometry("1020x700")
        self.root.minsize(940, 660)
        self.root.configure(bg=COLORS["bg"])
        self.is_running = False
        self.auto_start = auto_start
        self.config = load_config()
        self.ui_queue = queue.Queue()
        self._log_lock = threading.Lock()
        os.makedirs(LOG_DIR, exist_ok=True)

        self._setup_styles()
        self._build_ui()
        self._on_mode_change()
        self.refresh_summary()
        self.refresh_media_summary()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._process_queue)

        if self.auto_start:
            self.log("🤖 Launched via Auto-Scheduler! Starting in 3 seconds...")
            self.root.after(3000, self.start_thread)

    def _setup_styles(self):
        c = COLORS
        style = ttk.Style()
        style.theme_use("clam")

        style.configure("Card.TLabel", background=c["card"], foreground=c["text"], font=FONT)
        style.configure("Muted.TLabel", background=c["card"], foreground=c["muted"], font=FONT_SMALL)
        style.configure("TEntry", fieldbackground="white", foreground=c["text"], bordercolor=c["border"],
                        lightcolor=c["border"], darkcolor=c["border"], padding=6, font=FONT)
        style.map("TEntry", fieldbackground=[("disabled", c["bg"])], foreground=[("disabled", c["muted"])],
                  bordercolor=[("focus", c["primary"])])

        def button(name, bg, bg_active, fg):
            style.configure(name, background=bg, foreground=fg, font=FONT_BOLD, padding=(14, 9),
                            borderwidth=1, bordercolor=bg, lightcolor=bg, darkcolor=bg,
                            focuscolor=bg, relief="flat")
            style.map(name, background=[("disabled", "#C9D1D4"), ("active", bg_active)],
                      foreground=[("disabled", "#F4F6F7")],
                      bordercolor=[("disabled", "#C9D1D4"), ("active", bg_active)],
                      lightcolor=[("disabled", "#C9D1D4"), ("active", bg_active)],
                      darkcolor=[("disabled", "#C9D1D4"), ("active", bg_active)])

        button("Primary.TButton", c["primary"], c["primary_dark"], "white")
        button("Danger.TButton", c["danger"], c["danger_dark"], "white")
        button("Secondary.TButton", c["secondary"], c["secondary_dark"], c["text"])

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
        outer.pack(fill="x", pady=(0, 12))
        tk.Label(outer, text=title, bg=c["card"], fg=c["text"], font=FONT_TITLE).pack(anchor="w", padx=14, pady=(10, 6))
        inner = tk.Frame(outer, bg=c["card"])
        inner.pack(fill="x", padx=14, pady=(0, 12))
        return inner

    def _build_ui(self):
        c = COLORS

        header = tk.Frame(self.root, bg=c["header"])
        header.pack(fill="x")
        tk.Label(header, text="💬  WhatsApp Smart Broadcaster", bg=c["header"], fg="white",
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=22, pady=(14, 0))
        tk.Label(header, text="Share pictures & catalogs with your subscribed customers — safely paced.",
                 bg=c["header"], fg=c["header_sub"], font=FONT_SMALL).pack(anchor="w", padx=22, pady=(0, 14))

        body = tk.Frame(self.root, bg=c["bg"])
        body.pack(fill="both", expand=True, padx=18, pady=16)
        body.columnconfigure(0, weight=0, minsize=450)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        left = tk.Frame(body, bg=c["bg"])
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        right = tk.Frame(body, bg=c["bg"])
        right.grid(row=0, column=1, sticky="nsew")

        # ---- Customer list card
        inner = self._card(left, "📇  Customer list")
        inner.columnconfigure(0, weight=1)
        self.ent_data = ttk.Entry(inner)
        self.ent_data.insert(0, self.config["data_source"])
        self.ent_data.grid(row=0, column=0, sticky="we")
        self.ent_data.bind("<FocusOut>", lambda e: self.refresh_summary())
        ttk.Button(inner, text="Browse…", style="Secondary.TButton", command=self.browse_data).grid(row=0, column=1, padx=(8, 0))
        self.lbl_data = ttk.Label(inner, text="", style="Muted.TLabel", wraplength=400, justify="left")
        self.lbl_data.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(inner, text="Accepts .xlsx  .xls  .csv  .vcf  or  gsheet:Your Sheet Name",
                  style="Muted.TLabel").grid(row=2, column=0, columnspan=2, sticky="w", pady=(2, 0))

        # ---- Pictures card
        inner = self._card(left, "🖼  Pictures & catalogs")
        inner.columnconfigure(0, weight=1)
        self.ent_image = ttk.Entry(inner)
        self.ent_image.insert(0, self.config["image_path"])
        self.ent_image.grid(row=0, column=0, sticky="we")
        self.ent_image.bind("<FocusOut>", lambda e: self.refresh_media_summary())
        ttk.Button(inner, text="Browse…", style="Secondary.TButton", command=self.browse_image).grid(row=0, column=1, padx=(8, 0))
        self.lbl_media = ttk.Label(inner, text="", style="Muted.TLabel", wraplength=400, justify="left")
        self.lbl_media.grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))

        # ---- Campaign card
        inner = self._card(left, "🎯  Campaign")
        inner.columnconfigure(0, weight=1)
        inner.columnconfigure(1, weight=0)
        inner.columnconfigure(2, weight=0)

        ttk.Label(inner, text="Campaign ID", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(inner, text="Daily limit", style="Card.TLabel").grid(row=0, column=1, sticky="w", padx=(10, 0))
        ttk.Label(inner, text="Country code", style="Card.TLabel").grid(row=0, column=2, sticky="w", padx=(10, 0))
        self.ent_campaign = ttk.Entry(inner)
        self.ent_campaign.insert(0, self.config["campaign_id"])
        self.ent_campaign.grid(row=1, column=0, sticky="we", pady=(2, 10))
        self.ent_campaign.bind("<FocusOut>", lambda e: self.refresh_summary())
        self.ent_limit = ttk.Entry(inner, width=8)
        self.ent_limit.insert(0, str(self.config["daily_limit"]))
        self.ent_limit.grid(row=1, column=1, sticky="w", padx=(10, 0), pady=(2, 10))
        self.ent_cc = ttk.Entry(inner, width=8)
        self.ent_cc.insert(0, str(self.config["country_code"]))
        self.ent_cc.grid(row=1, column=2, sticky="w", padx=(10, 0), pady=(2, 10))

        self.var_pictures_only = tk.BooleanVar(value=bool(self.config["pictures_only"]))
        ttk.Checkbutton(inner, text="📷  Send pictures only — no message, no price",
                        variable=self.var_pictures_only, style="Card.TCheckbutton",
                        command=self._on_mode_change).grid(row=2, column=0, columnspan=3, sticky="w", pady=(0, 8))

        self.lbl_product = ttk.Label(inner, text="Product name", style="Card.TLabel")
        self.lbl_product.grid(row=3, column=0, sticky="w")
        self.lbl_price = ttk.Label(inner, text="Price", style="Card.TLabel")
        self.lbl_price.grid(row=3, column=1, columnspan=2, sticky="w", padx=(10, 0))
        self.ent_product = ttk.Entry(inner)
        self.ent_product.insert(0, self.config["product_name"])
        self.ent_product.grid(row=4, column=0, sticky="we", pady=(2, 8))
        self.ent_price = ttk.Entry(inner, width=16)
        self.ent_price.insert(0, self.config["new_price"])
        self.ent_price.grid(row=4, column=1, columnspan=2, sticky="we", padx=(10, 0), pady=(2, 8))

        self.var_optout = tk.BooleanVar(value=bool(self.config["optout_footer"]))
        self.chk_optout = ttk.Checkbutton(inner, text="Add a tiny “Reply STOP to opt out” line to the pictures",
                                          variable=self.var_optout, style="Card.TCheckbutton")
        self.chk_optout.grid(row=5, column=0, columnspan=3, sticky="w")

        # ---- Buttons
        btn_frame = tk.Frame(left, bg=c["bg"])
        btn_frame.pack(fill="x")
        btn_frame.columnconfigure(0, weight=3)
        btn_frame.columnconfigure(1, weight=3)
        btn_frame.columnconfigure(2, weight=2)
        self.btn_start = ttk.Button(btn_frame, text="▶  Save & Start", style="Primary.TButton", command=self.start_thread)
        self.btn_start.grid(row=0, column=0, sticky="we", padx=(0, 6))
        self.btn_save = ttk.Button(btn_frame, text="💾  Save for Scheduler", style="Secondary.TButton", command=self.save_only)
        self.btn_save.grid(row=0, column=1, sticky="we", padx=(0, 6))
        self.btn_stop = ttk.Button(btn_frame, text="⏹  Stop", style="Danger.TButton", command=self.stop_broadcast, state="disabled")
        self.btn_stop.grid(row=0, column=2, sticky="we")

        # ---- Right side: live activity
        card = tk.Frame(right, bg=c["card"], highlightbackground=c["border"], highlightcolor=c["border"], highlightthickness=1)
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

        self.log_box = scrolledtext.ScrolledText(card, state="disabled", bg=c["log_bg"], fg=c["log_fg"],
                                                 font=("Consolas", 10), relief="flat", wrap="word",
                                                 padx=10, pady=8, borderwidth=0, highlightthickness=0)
        self.log_box.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self.log_box.tag_configure("ts", foreground=c["log_ts"])
        self.log_box.tag_configure("info", foreground=c["log_fg"])
        self.log_box.tag_configure("muted", foreground=c["log_muted"])
        self.log_box.tag_configure("ok", foreground=c["log_ok"])
        self.log_box.tag_configure("warn", foreground=c["log_warn"])
        self.log_box.tag_configure("err", foreground=c["log_err"])

    def _write_log_file(self, message: str):
        log_path = os.path.join(LOG_DIR, f"broadcast_{time.strftime('%Y-%m-%d')}.log")
        line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {message}\n"
        try:
            with self._log_lock:
                with open(log_path, "a", encoding="utf-8") as f:
                    f.write(line)
        except OSError:
            pass

    def log(self, message):
        self._write_log_file(message)
        self.ui_queue.put(("log", message))

    def _progress(self, sent, limit):
        self.ui_queue.put(("progress", (sent, limit)))

    def _process_queue(self):
        try:
            while True:
                kind, payload = self.ui_queue.get_nowait()
                if kind == "log":
                    self._append_log(payload)
                elif kind == "progress":
                    self._update_progress(*payload)
                elif kind == "set_data_source":
                    self.ent_data.delete(0, tk.END)
                    self.ent_data.insert(0, payload)
                elif kind == "finished":
                    self._on_finished()
        except queue.Empty:
            pass
        self.root.after(100, self._process_queue)

    @staticmethod
    def _tag_for(message):
        if message.startswith(("✅", "🎯", "🏁", "📊", "🚀", "📎", "📄")):
            return "ok"
        if message.startswith("❌"):
            return "err"
        if message.startswith(("⚠", "🚫", "🛑", "⏹")):
            return "warn"
        if message.startswith(("⏳", "☕", "ℹ", "♻")):
            return "muted"
        return "info"

    def _append_log(self, message):
        self.log_box.config(state="normal")
        self.log_box.insert(tk.END, time.strftime("%H:%M:%S  "), "ts")
        self.log_box.insert(tk.END, message + "\n", self._tag_for(message))
        self.log_box.see(tk.END)
        self.log_box.config(state="disabled")

    def clear_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", tk.END)
        self.log_box.config(state="disabled")

    def _update_progress(self, sent, limit):
        self.progress.configure(maximum=max(1, limit), value=sent)
        self.lbl_count.configure(text=f"{sent} / {limit}")

    def _on_finished(self):
        self.btn_start.config(state="normal")
        self.btn_save.config(state="normal")
        self.btn_stop.config(state="disabled")
        self.lbl_status.configure(text="Finished — ready for the next run")
        self.refresh_summary()
        if self.auto_start:
            self.root.after(5000, self.root.destroy)

    def _on_close(self):
        if self.is_running and not messagebox.askyesno(
                "Broadcast running", "A broadcast is still running. Stop it and close the app?"):
            return
        self.is_running = False
        self.root.destroy()

    def wait(self, seconds):
        end = time.time() + seconds
        while self.is_running and time.time() < end:
            time.sleep(0.25)

    def wait_for_internet(self, max_seconds=900):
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
            self.wait(10)
            waited += 10
        return False

    def goto_with_retry(self, page, url, attempts=3):
        for attempt in range(1, attempts + 1):
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=60000)
                return True
            except PlaywrightError as e:
                if not self.is_running:
                    return False
                if not is_network_error(e) or attempt == attempts:
                    raise
                self.log(f"📡 Couldn't load WhatsApp ({short_error(e)}). Checking connection...")
                if not self.wait_for_internet():
                    return False
        return False

    def _set_label(self, label, text, kind="muted"):
        colour = {"ok": COLORS["ok"], "err": COLORS["err"], "muted": COLORS["muted"]}[kind]
        label.configure(text=text, foreground=colour)

    def refresh_summary(self):
        if self.is_running:
            return
        path = self.ent_data.get().strip()
        if not path:
            self._set_label(self.lbl_data, "No customer file selected.")
            return
        if path.lower().startswith("gsheet:"):
            self._set_label(self.lbl_data, f"☁️  Live Google Sheet: {path.split(':', 1)[1].strip()}", "ok")
            return
        try:
            store = CustomerDataStore(path, log=lambda m: None)
            store.load()
            info = store.summary(self.ent_campaign.get().strip())
            text = (f"📊  {info['total']} contacts  ·  {info['subscribed']} subscribed  ·  "
                    f"{info['pending']} still to receive this campaign")
            for note in store.notes:
                text += f"\n⚠  {note}"
            self._set_label(self.lbl_data, text, "ok" if not store.notes else "err")
        except Exception as e:
            self._set_label(self.lbl_data, f"❌  {e}", "err")

    def refresh_media_summary(self):
        paths = [p.strip() for p in self.ent_image.get().split(";") if p.strip()]
        if not paths:
            self._set_label(self.lbl_media, "No pictures or PDFs selected.")
            return
        pdfs = [p for p in paths if p.lower().endswith(".pdf")]
        missing = [os.path.basename(p) for p in paths if not os.path.exists(p)]
        text = f"🖼  {len(paths) - len(pdfs)} picture(s)    📄  {len(pdfs)} PDF(s)"
        if missing:
            self._set_label(self.lbl_media, text + f"\n❌  Not found: {', '.join(missing)}", "err")
        else:
            self._set_label(self.lbl_media, text, "ok")

    def _on_mode_change(self):
        pictures_only = self.var_pictures_only.get()
        text_state = "disabled" if pictures_only else "normal"
        self.ent_product.configure(state=text_state)
        self.ent_price.configure(state=text_state)
        muted = COLORS["muted"] if pictures_only else COLORS["text"]
        self.lbl_product.configure(foreground=muted)
        self.lbl_price.configure(foreground=muted)
        self.chk_optout.configure(state="normal" if pictures_only else "disabled")

    def browse_data(self):
        path = filedialog.askopenfilename(
            title="Select your customer list",
            filetypes=[
                ("Customer lists", "*.xlsx *.xls *.csv *.tsv *.txt *.ods *.json *.vcf"),
                ("All Files", "*.*"),
            ]
        )
        if path:
            self.ent_data.delete(0, tk.END)
            self.ent_data.insert(0, os.path.normpath(path))
            self.refresh_summary()

    def browse_image(self):
        paths = filedialog.askopenfilenames(
            title="Select One or More Images or PDF Catalogs",
            filetypes=[("Images & PDFs", "*.jpg *.jpeg *.png *.webp *.pdf"), ("All Files", "*.*")]
        )
        if paths:
            self.ent_image.delete(0, tk.END)
            self.ent_image.insert(0, ";".join(os.path.normpath(p) for p in paths))
            self.refresh_media_summary()

    def collect_and_save_config(self):
        campaign_id = self.ent_campaign.get().strip()
        if not campaign_id:
            raise ValueError("Campaign ID can't be empty.")
        try:
            limit = int(self.ent_limit.get().strip() or 80)
        except ValueError:
            raise ValueError("Daily limit must be a whole number.")
        if limit < 1:
            raise ValueError("Daily limit must be at least 1.")

        self.config["data_source"] = self.ent_data.get().strip()
        self.config["campaign_id"] = campaign_id
        self.config["product_name"] = self.ent_product.get().strip()
        self.config["new_price"] = self.ent_price.get().strip()
        self.config["image_path"] = self.ent_image.get().strip()
        self.config["daily_limit"] = limit
        self.config["country_code"] = "".join(ch for ch in self.ent_cc.get() if ch.isdigit())
        self.config["pictures_only"] = bool(self.var_pictures_only.get())
        self.config["optout_footer"] = bool(self.var_optout.get())
        save_config(self.config)

    def save_only(self):
        try:
            self.collect_and_save_config()
        except ValueError as e:
            messagebox.showerror("Error", str(e))
            return
        self.log("✅ Settings saved to campaign_config.json for daily scheduling!")

    def stop_broadcast(self):
        self.is_running = False
        self.log("🛑 Stopping after current action completes...")

    def start_thread(self):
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

        raw_paths = [p.strip() for p in self.config["image_path"].split(";") if p.strip()]
        if not raw_paths:
            messagebox.showerror("Error", "Please select at least one Image or PDF file.")
            return
        for p in raw_paths:
            if not os.path.exists(p):
                messagebox.showerror("Error", f"File not found:\n{p}")
                return

        self.is_running = True
        self.btn_start.config(state="disabled")
        self.btn_save.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.lbl_status.configure(text="Broadcast running…")
        self._update_progress(0, self.config["daily_limit"])
        threading.Thread(target=self.run_broadcast, daemon=True).start()

    def run_broadcast(self):
        try:
            self._run_broadcast()
        except Exception as e:
            self.log(f"❌ Error: {e}")
        finally:
            self.is_running = False
            self.log("🏁 Session finished!")
            self.ui_queue.put(("finished", None))

    def _on_data_converted(self, new_path):
        self.config["data_source"] = new_path
        save_config(self.config)
        self.ui_queue.put(("set_data_source", new_path))

    def _launch_browser(self, p, preference="auto", base_dir=BASE_DIR):
        args = ["--disable-blink-features=AutomationControlled"]
        options = {
            "chrome": ("chrome", "Google Chrome", os.path.join(base_dir, "wa_session")),
            "edge": ("msedge", "Microsoft Edge", os.path.join(base_dir, "wa_session_edge")),
        }
        order = [preference] if preference in options else ["chrome", "edge"]
        for name in order:
            channel, title, profile = options[name]
            try:
                self.log(f"🧭 Starting {title}...")
                return p.chromium.launch_persistent_context(
                    user_data_dir=profile, channel=channel, headless=False, args=args
                )
            except Exception as e:
                self.log(f"⚠️ Couldn't start {title}: {short_error(e)}")
        raise RuntimeError("No supported browser could be started. Install Chrome or Edge.")

    def _run_broadcast(self):
        cfg = dict(self.config)
        self.log(f"📂 Loading customer data from '{cfg['data_source']}'...")
        try:
            store = CustomerDataStore(cfg["data_source"], log=self.log, on_converted=self._on_data_converted)
            df = store.load()
        except Exception as e:
            self.log(f"❌ Data Load Error: {e}")
            return

        for note in store.notes:
            self.log(f"⚠️ {note}")

        info = store.summary(cfg["campaign_id"])
        if info["pending"] == 0:
            self.log("ℹ️ No subscribed pending contacts found for this campaign — nothing to send.")
            return

        all_files = [p.strip() for p in cfg["image_path"].split(";") if p.strip()]
        image_files = [f for f in all_files if not f.lower().endswith(".pdf")]
        pdf_files = [f for f in all_files if f.lower().endswith(".pdf")]
        image_files, tmp_media_dir = prepare_images(image_files, self.log)

        sent_today = invalid = optouts = dupes = partial = 0
        limit = cfg["daily_limit"]
        campaign_id = cfg["campaign_id"]
        country_code = cfg["country_code"]

        done_phones = {
            clean_phone(r["Phone"], country_code)
            for _, r in df.iterrows()
            if is_campaign_done(r.get("Last_Campaign", ""), campaign_id)
        }

        try:
            with sync_playwright() as p:
                context = self._launch_browser(
                    p, cfg.get("browser", "auto"),
                    (cfg.get("session_dir") or "").strip() or BASE_DIR
                )
                try:
                    page = context.pages[0] if context.pages else context.new_page()
                    page.on("dialog", lambda dialog: dialog.accept())
                    self.log("🌐 Opening WhatsApp Web...")
                    if not self.goto_with_retry(page, "https://web.whatsapp.com"):
                        return
                    try:
                        page.wait_for_selector("#pane-side", timeout=120000)
                    except PlaywrightTimeoutError:
                        self.log("❌ Login timed out. Scan the QR code and try again.")
                        return

                    self.log(f"✅ Logged in! Campaign: {campaign_id}")

                    attach_selector = (
                        'div[title="Attach"], button[aria-label="Attach"], '
                        'span[data-icon="plus"], span[data-icon="plus-rounded"]'
                    )
                    photos_menu_re = re.compile(r"photos?\s*(&|and)\s*videos?", re.I)
                    doc_menu_re = re.compile(r"^\s*document", re.I)

                    for index, row in df.iterrows():
                        if not self.is_running:
                            self.log("⏹ Broadcast stopped by user.")
                            break
                        if sent_today >= limit:
                            self.log(f"🎯 Reached daily limit ({limit}). Will resume tomorrow!")
                            break

                        if not is_subscribed(row.get("Subscribed", "")):
                            continue
                        if is_campaign_done(row.get("Last_Campaign", ""), campaign_id):
                            continue

                        name = str(row["Name"]).strip()
                        raw_phone = str(row["Phone"]).strip()
                        phone = clean_phone(raw_phone, country_code)

                        if not 10 <= len(phone) <= 15:
                            self.log(f"🚫 {name or 'Row'} ({raw_phone}) has an invalid length! Flagging as Invalid.")
                            store.update_row(
                                index,
                                {"Subscribed": "Invalid", "Last_Campaign": "Invalid Phone Format"},
                                raw_phone=raw_phone,
                                country_code=country_code,
                            )
                            invalid += 1
                            continue

                        if phone in done_phones:
                            self.log(f"♻️ {name or phone} ({phone}) already messaged — skipping duplicate.")
                            store.update_row(
                                index,
                                {"Last_Campaign": campaign_id},
                                raw_phone=raw_phone,
                                country_code=country_code,
                            )
                            dupes += 1
                            continue

                        caption = build_caption(name or "there", cfg)
                        target_url = f"https://web.whatsapp.com/send?phone={phone}"

                        label = name or phone
                        self.log(f"[{sent_today + 1}/{limit}] Checking {label} ({phone})...")
                        if not self.goto_with_retry(page, target_url):
                            break

                        media_sent = False
                        try:
                            status = wait_for_chat_or_invalid(page, timeout=30000)

                            if status == "INVALID":
                                self.log(f"🚫 {label} ({phone}) is NOT on WhatsApp! Marked 'Invalid' in sheet.")
                                store.update_row(
                                    index,
                                    {"Subscribed": "Invalid", "Last_Campaign": "Not on WhatsApp"},
                                    raw_phone=raw_phone,
                                    country_code=country_code,
                                )
                                invalid += 1
                                time.sleep(2)
                                continue
                            elif status == "TIMEOUT":
                                self.log(f"⚠️ Slow connection loading {label} — will retry next run.")
                                continue

                            time.sleep(random.uniform(2.0, 3.0))

                            if has_customer_opted_out(page):
                                self.log(f"🛑 {label} replied STOP! Marked 'No' in sheet.")
                                store.update_row(
                                    index,
                                    {"Subscribed": "No"},
                                    raw_phone=raw_phone,
                                    country_code=country_code,
                                )
                                optouts += 1
                                continue

                            # 1. Send images (with caption inside the modal if present)
                            if image_files:
                                self.log(f"📎 Sending {len(image_files)} photo(s)...")
                                send_attached_media(
                                    page, attach_selector, photos_menu_re,
                                    image_files, caption, self.log
                                )
                                media_sent = True

                            # 2. Send PDFs (attach caption only if no images already carried it)
                            if pdf_files:
                                self.log(f"📄 Sending {len(pdf_files)} PDF(s)...")
                                pdf_caption = "" if image_files else caption
                                send_attached_media(
                                    page, attach_selector, doc_menu_re,
                                    pdf_files, pdf_caption, self.log
                                )
                                media_sent = True

                            sent_today += 1
                            done_phones.add(phone)
                            store.update_row(
                                index,
                                {"Last_Campaign": campaign_id},
                                raw_phone=raw_phone,
                                country_code=country_code,
                            )
                            self._progress(sent_today, limit)
                            self.log(f"✅ Sent media ({len(all_files)} file[s]) to {label}! ({sent_today}/{limit})")

                            if sent_today < limit and self.is_running:
                                if sent_today % 10 == 0:
                                    coffee_break = random.randint(300, 480)
                                    self.log(f"☕ Sent {sent_today} messages. Taking a {coffee_break // 60}m break...")
                                    self.wait(coffee_break)
                                else:
                                    delay = random.randint(60, 120)
                                    self.log(f"⏳ Safe anti-spam wait: {delay}s...")
                                    self.wait(delay)

                        except Exception as e:
                            if media_sent:
                                partial += 1
                                done_phones.add(phone)
                                store.update_row(
                                    index,
                                    {"Last_Campaign": f"{campaign_id} [partial]"},
                                    raw_phone=raw_phone,
                                    country_code=country_code,
                                )
                                self.log(f"⚠️ Partial send for {label} (images sent, later step failed: {short_error(e)}). Marked [partial] to avoid duplicate blast.")
                            else:
                                self.log(f"❌ Error with {label}: {e}")

                    if store.dirty:
                        store.save()
                    self.log(
                        f"📊 Summary — sent: {sent_today} · partial: {partial} · invalid: {invalid} · "
                        f"opted out: {optouts} · duplicates skipped: {dupes}"
                    )
                finally:
                    context.close()
        finally:
            if tmp_media_dir and os.path.exists(tmp_media_dir):
                shutil.rmtree(tmp_media_dir, ignore_errors=True)


if __name__ == "__main__":
    auto_flag = "--auto" in sys.argv
    root = tk.Tk()
    app = BroadcastApp(root, auto_start=auto_flag)
    root.mainloop()
