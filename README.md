# 💬 WhatsApp Smart Broadcaster

A local, human-paced WhatsApp Web desktop broadcaster built with **Python**, **Playwright**, and **Tkinter**. Designed for small businesses to share product photo albums, PDF catalogs, and price updates with subscribed customers without paying per-message API fees.

---

## ✨ Key Features

* **🖼 Multi-Image Album & PDF Catalog Support:** Sends multiple product photos together via WhatsApp's native *Photos & videos* chooser (never converting photos into stickers) alongside PDF brochures.
* **📷 Pictures-Only or Spintax Caption Mode:** Send pure visual broadcasts with zero text, or enable randomized **Spintax** (`{Hey|Hi|Hello}`) so every customer receives a uniquely phrased message.
* **🛑 Automatic Opt-Out (`STOP`) Detection:** Reads the last 3 incoming messages in a customer's chat before sending. If the customer previously replied `STOP` or `UNSUBSCRIBE`, the app automatically updates their spreadsheet status to `No` and skips them.
* **🚫 Instant Invalid Number Filtering:** Detects non-WhatsApp phone numbers within seconds and marks them as `Invalid` in your spreadsheet so future runs never waste time retrying dead numbers.
* **📊 Multi-Format & Live Google Sheets CRM:** Supports local `.xlsx`, `.csv`, `.ods`, `.json`, and `.vcf` contact files, or connects to a live **Google Sheet** (`gsheet:Sheet Name`) so multiple sales team members can add contacts concurrently.
* **🛡️ Anti-Spam Human Pacing:** Uses randomized delays (60–120s between messages), automatic 5–8 minute coffee breaks every 10 sends, and configurable daily send limits with auto-resume (`Last_Campaign` tracking).

---

## 🚀 Quick Start

### 1. Install Dependencies
Make sure you have **Python 3.9+** and **Google Chrome** (or Microsoft Edge) installed, then run:

```bash
pip install -r requirements.txt
```

### 2. Prepare Your Customer List
Create an Excel file (`customers.xlsx`) or CSV (`customers.csv`) with the following columns:

| Name | Phone | Subscribed | Last_Campaign |
| :--- | :--- | :--- | :--- |
| Rahul | 919876543210 | Yes | |
| Priya | 919876543211 | Yes | |

### 3. Run the Application
```bash
python whatsapp_broadcaster.py
```
* On your first run, a Chrome window will open to **WhatsApp Web**. Scan the QR code once with your phone—your session is saved locally in `./wa_session` for all future runs.

---

## ☁️ Optional: Live Google Sheets Setup (For Sales Teams)

1. Go to the [Google Cloud Console](https://console.cloud.google.com/), create a project, and enable the **Google Sheets API** and **Google Drive API**.
2. Create a **Service Account**, generate a JSON key, and save it in this project folder as `service_account.json`.
3. Share your Google Sheet with the `client_email` address inside `service_account.json` (grant **Editor** permission).
4. In the app's **Customer list** box, enter:
   ```text
   gsheet:Your Google Sheet Name
   ```

---

## 📦 Build a Standalone Windows `.exe`

Package the app into a single clickable executable using **PyInstaller**:

```bash
pip install pyinstaller
pyinstaller --noconsole --onefile --collect-all playwright --name "WhatsAppBroadcaster" whatsapp_broadcaster.py
```
Move `dist/WhatsAppBroadcaster.exe` into your main project folder. To run automatically via **Windows Task Scheduler**, pass the `--auto` flag:
```bash
WhatsAppBroadcaster.exe --auto
```

---

## ⚠️ Disclaimer
This tool is intended strictly for communicating with existing, opted-in customers who have consented to receive updates from your business. Do not use this software for unsolicited bulk messaging (cold spam), as doing so violates WhatsApp's Terms of Service and may result in account suspension.