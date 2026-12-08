"""
Fetch the latest FAST-NUCES LHR timetable .xlsx and the latest exam
datesheet .xlsx attachment from Gmail.

Runs inside GitHub Actions (or locally). Downloads raw files into the
current directory:

    tt_<original-name>.xlsx   - timetable, if found
    ds_<original-name>.xlsx   - datesheet, if found

Exit codes:
    0 - ran fine (individual sources may have been skipped safely)
    1 - Gmail authentication failed (check GMAIL_USER / GMAIL_APP_PW / OAuth)
    2 - GMAIL_USER or GMAIL_APP_PW missing (workflow secret not configured)

Nothing here touches data.js; the workflow runs update_site.py afterwards,
and only if BOTH files were fetched.
"""
import email
import imaplib
import os
import re
import sys
from email.header import decode_header
from pathlib import Path
from urllib.parse import urljoin, urlparse, parse_qs

import requests
from bs4 import BeautifulSoup

ROOT = Path(".")
TT_URL = "https://lhr.nu.edu.pk/fsc/studentForms/"
HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; mythicheatsheet-sync/1.0)"}


def decode_mime_words(s):
    if not s:
        return ""
    out = []
    for chunk, enc in decode_header(s):
        if isinstance(chunk, bytes):
            out.append(chunk.decode(enc or "utf-8", errors="ignore"))
        else:
            out.append(chunk)
    return "".join(out)


def warn(msg):
    print(f"::warning::{msg}", flush=True)


def safe_filename(name, prefix, default_ext=".xlsx"):
    base = re.sub(r"\s+", " ", str(name or "")).strip()
    base = base.rsplit("/", 1)[-1].rsplit("\\", 1)[-1]
    base = re.sub(r"[^A-Za-z0-9._ -]", "_", base).strip(" .")
    if not base:
        base = f"download{default_ext}"
    if not base.lower().endswith(default_ext):
        base += default_ext
    return f"{prefix}_{base}"


def is_real_xlsx(content: bytes) -> bool:
    # .xlsx is a zip archive and always starts with the PK magic bytes.
    return content[:2] == b"PK"


def google_export_url(href: str):
    """Convert Google Sheets / Drive links into direct .xlsx download URLs."""
    m = re.search(r"docs\.google\.com/spreadsheets/d/([A-Za-z0-9_-]+)", href)
    if m:
        return f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=xlsx"
    m = re.search(r"drive\.google\.com/file/d/([A-Za-z0-9_-]+)", href)
    if m:
        return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    m = re.search(r"drive\.google\.com/open\?id=([A-Za-z0-9_-]+)", href)
    if m:
        return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    return None


def download(url: str, out_path: Path) -> bool:
    try:
        dl = requests.get(url, headers=HEADERS, timeout=60)
        dl.raise_for_status()
    except Exception as exc:
        warn(f"Download failed for {url}: {exc}")
        return False
    if not is_real_xlsx(dl.content):
        warn(f"Skipping {url}: not a valid .xlsx (got HTML/other content).")
        return False
    out_path.write_bytes(dl.content)
    print(f"Downloaded {out_path} from {url}", flush=True)
    return True


def fetch_timetable():
    try:
        resp = requests.get(TT_URL, headers=HEADERS, timeout=30)
        resp.raise_for_status()
    except Exception as exc:
        warn(f"Could not load studentForms page: {exc}")
        return None

    soup = BeautifulSoup(resp.text, "html.parser")

    # Pass 1: direct .xlsx links anywhere on the page.
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        label = a.get_text(" ", strip=True)
        if ".xlsx" not in href.lower():
            continue
        file_url = urljoin(TT_URL, href)
        name_hint = Path(urlparse(file_url).path).name or label
        out_path = ROOT / safe_filename(name_hint, "tt")
        if download(file_url, out_path):
            return out_path

    # Pass 2: Google Sheets / Drive links whose labels mention timetable.
    for a in soup.find_all("a", href=True):
        href = a["href"].strip()
        label = a.get_text(" ", strip=True)
        text = f"{label} {href}".lower()
        if "timetable" not in text and "time table" not in text:
            continue
        export_url = google_export_url(href)
        if not export_url:
            if re.search(r"\.(pdf|docx?)(\?|$)", href.lower()):
                warn(f"Timetable link is PDF/Word, not .xlsx - skipping: {href}")
            else:
                warn(f"Timetable link is not a direct .xlsx/Google Sheets export - skipping: {href}")
            continue
        name_hint = label or "timetable"
        out = ROOT / safe_filename(name_hint, "tt")
        if download(export_url, out):
            return out

    warn("No downloadable .xlsx timetable found on the studentForms page.")
    return None


def is_datesheet_candidate(subject: str, filename: str) -> bool:
    combined = f"{subject} {filename}".lower()
    has_exam_word = bool(re.search(r"date\s*sheet|datesheet|mid\s*1|mid\s*2|mid-?term|final", combined))
    return filename.lower().endswith(".xlsx") and has_exam_word


def fetch_latest_datesheet_from_gmail():
    user = os.getenv("GMAIL_USER")
    pw = os.getenv("GMAIL_APP_PW")
    if not user or not pw:
        print("ERROR: GMAIL_USER or GMAIL_APP_PW is not configured in GitHub Secrets.", file=sys.stderr)
        sys.exit(2)

    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com")
        mail.login(user, pw)
    except Exception as exc:
        print(f"ERROR: Gmail IMAP login failed: {exc}", file=sys.stderr)
        print("If your university Google account blocks App Passwords/IMAP, switch to a Gmail API OAuth refresh token (see README).", file=sys.stderr)
        sys.exit(1)

    try:
        mail.select("inbox")
        status, data = mail.search(None, "ALL")
        if status != "OK" or not data or not data[0]:
            warn("Gmail inbox search returned no messages.")
            return None

        msg_ids = data[0].split()
        # Scan the most recent 40 emails so newly sent datesheets are caught quickly.
        for msg_id in reversed(msg_ids[-40:]):
            try:
                # BODY.PEEK[] keeps messages marked as unread.
                _, msg_data = mail.fetch(msg_id, "(BODY.PEEK[])")
                raw_msg = email.message_from_bytes(msg_data[0][1])
            except Exception as exc:
                warn(f"Could not read message {msg_id!r}: {exc}")
                continue
            subject = decode_mime_words(raw_msg.get("Subject"))

            for part in raw_msg.walk():
                raw_fname = part.get_filename()
                if not raw_fname:
                    continue
                fname = decode_mime_words(raw_fname)
                if not is_datesheet_candidate(subject, fname):
                    continue
                payload = part.get_payload(decode=True)
                if payload and is_real_xlsx(payload):
                    out_path = ROOT / safe_filename(fname, "ds")
                    out_path.write_bytes(payload)
                    print(f"Fetched datesheet '{fname}' from subject '{subject}'", flush=True)
                    return out_path
                warn(f"Attachment '{fname}' in '{subject}' is not a valid .xlsx - skipping.")

        warn("No matching datesheet .xlsx attachment found in the 40 most recent emails.")
        return None
    finally:
        try:
            mail.logout()
        except Exception:
            pass


def main():
    fetch_timetable()
    fetch_latest_datesheet_from_gmail()


if __name__ == "__main__":
    main()
