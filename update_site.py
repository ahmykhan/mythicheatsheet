"""
Admin Updater for mythicheatsheet.netlify.app
Usage:
    python update_site.py [timetable.xlsx] [datesheet.xlsx]

Paths can also come from the TT_FILE / DS_FILE environment variables.
Exits with a non-zero code if no valid rows are parsed, so a broken
upload never wipes data.js.
"""
import json, os, re, sys
from datetime import datetime, timezone, timedelta
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent
# Timestamps are shown to visitors in Pakistan (PKT = UTC+5, no DST).
PKT = timezone(timedelta(hours=5))
DEPT_ORDER = ["CS", "SE", "DS", "AI", "CY", "CI"]
SHORT_DAYS = {"mon": "Monday", "tue": "Tuesday", "wed": "Wednesday", "thu": "Thursday", "fri": "Friday", "sat": "Saturday", "sun": "Sunday"}

def clean(val):
    return re.sub(r"\s+", " ", str(val or "")).strip()

def pad_time(val):
    m = re.match(r"^(\d{1,2}):(\d{2})$", val)
    return f"{int(m.group(1)):02d}:{int(m.group(2)):02d}" if m else None

def add_minutes(start, minutes):
    h, m = map(int, start.split(":"))
    total = (h * 60 + m + int(round(minutes))) % (24 * 60)
    return f"{total // 60:02d}:{total % 60:02d}"

def infer_credits(raw_cr, code, title, duration):
    cr_str = clean(raw_cr).upper()
    if cr_str in {"1", "2", "3", "4", "NC", "1+1"}:
        return 0 if cr_str == "NC" else int(cr_str[0])
    is_lab = "lab" in title.lower() or bool(re.match(r"^(CL|EL|SL|AL|DL)\d", code.upper()))
    if is_lab:
        return 1
    if 75 <= duration <= 95:
        return 3
    if duration >= 150:
        return 3
    if 100 <= duration <= 130:
        return 1 if "quran" in title.lower() else 2
    if duration <= 65:
        return 0 if "seerat" in title.lower() or "sirat" in title.lower() else 1
    return 3

def parse_timetable(tt_path):
    wb = openpyxl.load_workbook(tt_path, data_only=True)
    entries = []
    matched_sheets = 0
    for dept in DEPT_ORDER:
        if dept not in wb.sheetnames:
            continue
        matched_sheets += 1
        ws = wb[dept]
        for r in range(3, ws.max_row + 1):
            code = clean(ws.cell(r, 1).value)
            title = clean(ws.cell(r, 2).value)
            section = clean(ws.cell(r, 3).value)
            teacher = clean(ws.cell(r, 4).value)
            raw_cr = ws.cell(r, 5).value
            try:
                duration = float(ws.cell(r, 12).value)
            except (TypeError, ValueError):
                duration = 80.0
            if not code or not title:
                continue
            credits = infer_credits(raw_cr, code, title, duration)
            for idx, (dc, sc, rc) in enumerate([(13, 14, 15), (16, 17, 18)], 1):
                day = SHORT_DAYS.get(clean(ws.cell(r, dc).value).lower()[:3])
                start = pad_time(clean(ws.cell(r, sc).value).replace(".", ":"))
                room = clean(ws.cell(r, rc).value)
                if day and start:
                    entries.append({
                        "id": f"fsc-{dept.lower()}-{r}-{idx}",
                        "day": day,
                        "slot": f"{start} - {add_minutes(start, duration)}",
                        "course": title,
                        "code": code,
                        "dept": dept,
                        "section": section,
                        "room": room,
                        "teacher": teacher,
                        "credits": credits,
                        "duration": int(duration)
                    })
    if matched_sheets == 0:
        print(f"ERROR: No department sheets ({', '.join(DEPT_ORDER)}) found in {tt_path}.", file=sys.stderr)
        sys.exit(2)
    return entries

def detect_exam_type(banner, filename=""):
    """Derive the exam period label from the datesheet banner/filename, e.g.
    'FALL 2026 FINAL EXAMS', 'MIDTERM-I', 'MID TERM 2' -> normalized label.
    Falls back to the raw banner text (or 'EXAMS') when nothing matches."""
    u = clean(f"{banner} {filename}").upper()
    compact = re.sub(r"[^A-Z0-9]", "", u)
    if "FINAL" in compact:
        return "FINAL EXAMS"
    # MIDTERM-II tokens first: "MIDTERMI" is a substring of "MIDTERMII".
    if any(tok in compact for tok in ("MIDTERMII", "MIDTERM2", "MID2", "MIDII")):
        return "MIDTERM-II"
    if any(tok in compact for tok in ("MIDTERMI", "MIDTERM1", "MID1", "MIDI")):
        return "MIDTERM-I"
    # Unknown banner: keep the raw banner text rather than a stale hardcoded label.
    return clean(banner) or "EXAMS"

def extract_ds_version(filename):
    """Pull the datesheet's own version from its filename, e.g.
    'ds_Final Exam Date Sheet-Fall2026-stu-V1.6.xlsx' -> 'stu-V1.6'.
    Loose 'V1.6' fallback for other namings; '' when no token exists (never guessed)."""
    name = Path(filename).name
    m = re.search(r"stu[-_ ]?v\.?(\d+(?:\.\d+)*)", name, re.I)
    if m:
        return f"stu-V{m.group(1)}"
    m = re.search(r"[-_ ]v(\d+(?:\.\d+)*)(?:[-_ .]|$)", name + " ", re.I)
    if m:
        return f"v{m.group(1)}"
    return ""

def parse_datesheet(ds_path):
    wb = openpyxl.load_workbook(ds_path, data_only=True)
    ws = wb.active
    banner = clean(ws.cell(1, 1).value)
    exam_type = detect_exam_type(banner, Path(ds_path).name)
    header_row = 3
    for r in range(1, 8):
        if any(":" in clean(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)):
            header_row = r
            break
    slots = []
    for c in range(3, ws.max_column + 1, 2):
        s_val = clean(ws.cell(header_row, c + 1).value or ws.cell(header_row, c).value)
        if ":" in s_val:
            slots.append((c, c + 1, s_val))
    exams, cur_day, cur_date = [], "", ""
    for r in range(header_row + 1, ws.max_row + 1):
        d, dt = clean(ws.cell(r, 1).value), clean(ws.cell(r, 2).value)
        if d: cur_day = d
        if dt: cur_date = dt
        for c_code, c_name, slot_str in slots:
            code, name = clean(ws.cell(r, c_code).value), clean(ws.cell(r, c_name).value)
            if code and name:
                exams.append({"date": cur_date, "day": cur_day, "slot": slot_str, "code": code, "course": name})
    return exam_type, exams

def resolve_arg(argv_index, env_var, fallback_glob=None):
    if len(sys.argv) > argv_index:
        return Path(sys.argv[argv_index])
    env_val = os.getenv(env_var)
    if env_val:
        return Path(env_val)
    if fallback_glob:
        matches = sorted(ROOT.glob(fallback_glob), key=lambda p: p.stat().st_mtime, reverse=True)
        if matches:
            return matches[0]
    return None

if __name__ == "__main__":
    tt_file = resolve_arg(1, "TT_FILE", "*TT*.xlsx")
    ds_file = resolve_arg(2, "DS_FILE", "*date*sheet*.xlsx")
    if not tt_file or not ds_file:
        print("ERROR: Provide timetable and datesheet paths, e.g. `python update_site.py timetable.xlsx datesheet.xlsx` (or set TT_FILE / DS_FILE).", file=sys.stderr)
        sys.exit(2)
    if not Path(tt_file).is_file():
        print(f"ERROR: Timetable file not found: {tt_file}", file=sys.stderr)
        sys.exit(2)
    if not Path(ds_file).is_file():
        print(f"ERROR: Datesheet file not found: {ds_file}", file=sys.stderr)
        sys.exit(2)

    entries = parse_timetable(tt_file)
    exam_type, exams = parse_datesheet(ds_file)

    # Safety guard: never overwrite data.js with an empty/broken parse.
    if not entries:
        print("ERROR: Parsed 0 timetable entries. The file does not match the expected layout; data.js left untouched.", file=sys.stderr)
        sys.exit(1)
    if not exams:
        print("ERROR: Parsed 0 exam rows from the datesheet. The file does not match the expected layout; data.js left untouched.", file=sys.stderr)
        sys.exit(1)

    now_str = datetime.now(PKT).strftime("%d %B %Y %I:%M %p").upper()
    v_match = re.search(r"v(\d+(?:\.\d+)*)", Path(tt_file).name, re.I)
    meta = {
        "site": "mythicheatsheet.netlify.app",
        "lastUpdated": now_str,
        "version": f"Fall 2026 FSC v{v_match.group(1)}" if v_match else "Fall 2026 FSC",
        "dsVersion": extract_ds_version(ds_file),
        "examType": exam_type,
        "count": len(entries),
        "examCount": len(exams)
    }
    payload = f"window.TIMETABLE_DATA = {json.dumps({'meta': meta, 'entries': entries, 'exams': exams}, indent=2)};\n"
    (ROOT / "data.js").write_text(payload, encoding="utf-8")
    print(f"Updated data.js -> {len(entries)} classes, {len(exams)} exams ({exam_type}) @ {now_str}")
