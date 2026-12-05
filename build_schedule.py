import hashlib
import io
import json
import os
import re
from datetime import datetime, timedelta, date
from typing import Dict, List, Optional
from urllib.request import Request, urlopen
from zoneinfo import ZoneInfo
import openpyxl

DAYS_ORDER = ["ПН", "ВТ", "СР", "ЧТ", "ПТ", "СБ"]
DAYS_FULL = {
    "ПН": "Понедельник",
    "ВТ": "Вторник",
    "СР": "Среда",
    "ЧТ": "Четверг",
    "ПТ": "Пятница",
    "СБ": "Суббота",
    "ВС": "Воскресенье",
}


def normalize_surname(teacher_str: str) -> str:
    if not teacher_str:
        return ""
    clean = re.sub(r"[^а-яА-ЯёЁa-zA-Z\s-]", " ", str(teacher_str)).strip().lower()
    parts = clean.split()
    return parts[0] if parts else ""


def extract_pair_number(text: str) -> Optional[str]:
    if not text:
        return None
    s = str(text).strip().lower()
    m = re.search(r"\b([1-7])\s*(?:пара|п\.)?\b", s)
    if m:
        return m.group(1)
    times = {"09:00": "1", "9:00": "1", "10:40": "2", "12:40": "3", "14:20": "4", "16:00": "5", "17:40": "6"}
    for k, v in times.items():
        if k in s:
            return v
    return None


def is_room_token(val: str) -> bool:
    if not val:
        return False
    s = str(val).strip()
    if len(s) > 35:
        return False
    low = s.lower()
    keywords = ["ауд", "спортзал", "зал", "корп", "лаб", "каб", "дистант", "онлайн", "online"]
    if any(k in low for k in keywords):
        return True
    if re.match(r"^(?:ауд\.?\s*)?\d{1,4}[а-яА-Яa-zA-Z/-]{0,6}$", low):
        return True
    return False


def parse_cell(cell_text: str) -> Optional[dict]:
    if not cell_text:
        return None
    text = str(cell_text).strip()
    if not text or text == "—":
        return None
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    header_line = lines[0]
    teacher_line = lines[1] if len(lines) > 1 else ""

    lesson_type = ""
    subject = header_line
    m_type = re.match(r"^\[([^\]]+)\]\s*(.+)$", header_line)
    if m_type:
        lesson_type = m_type.group(1).strip()
        subject = m_type.group(2).strip()

    teacher = ""
    fixed_place = ""
    if teacher_line:
        clean_t = teacher_line.strip("() ")
        if "•" in clean_t:
            parts = [p.strip() for p in clean_t.split("•", 1)]
            teacher = parts[0]
            fixed_place = parts[1]
        else:
            teacher = clean_t

    return {
        "lesson_type": lesson_type,
        "subject": subject,
        "teacher": teacher,
        "fixed_place": fixed_place,
    }


def load_base_schedule(filepath: str) -> Dict[str, Dict[str, List[dict]]]:
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb["Расписание"]
    schedule: Dict[str, Dict[str, List[dict]]] = {
        "ПОД": {d: [] for d in DAYS_ORDER},
        "НАД": {d: [] for d in DAYS_ORDER},
    }
    current_week: Optional[str] = None
    day_cols: Dict[int, str] = {}

    for row in ws.iter_rows(values_only=True):
        first_cell = str(row[0]).strip() if row[0] is not None else ""
        if "НЕДЕЛЯ ПОД" in first_cell.upper():
            current_week = "ПОД"
            day_cols = {}
            continue
        if "НЕДЕЛЯ" in first_cell.upper() and "НАД" in first_cell.upper():
            current_week = "НАД"
            day_cols = {}
            continue
        if first_cell == "Пара" and current_week:
            day_cols = {}
            for idx, val in enumerate(row):
                if val is not None:
                    d_name = str(val).strip().upper()
                    if d_name in DAYS_ORDER:
                        day_cols[idx] = d_name
            continue
        if current_week and day_cols and "пара" in first_cell.lower():
            pair_num = first_cell
            time_str = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
            for col_idx, day_code in day_cols.items():
                if col_idx < len(row):
                    parsed = parse_cell(row[col_idx])
                    if parsed:
                        schedule[current_week][day_code].append({
                            "week_type": current_week,
                            "day": day_code,
                            "pair_num": pair_num,
                            "time": time_str,
                            "lesson_type": parsed["lesson_type"],
                            "subject": parsed["subject"],
                            "teacher": parsed["teacher"],
                            "fixed_place": parsed["fixed_place"],
                        })
    return schedule


def download_rooms_xlsx(sheet_id: str, cache_path: str, hash_path: str) -> tuple[bool, bytes, str]:
    url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urlopen(req, timeout=25) as resp:
        raw_bytes = resp.read()

    if len(raw_bytes) < 500 or not raw_bytes.startswith(b"PK"):
        if os.path.exists(cache_path):
            with open(cache_path, "rb") as f:
                return False, f.read(), "Получен не-XLSX ответ, используется сохранённая копия."
        raise RuntimeError("Не удалось скачать корректный .xlsx файл по ссылке Google Таблицы.")

    new_hash = hashlib.sha256(raw_bytes).hexdigest()
    old_hash = open(hash_path, "r", encoding="utf-8").read().strip() if os.path.exists(hash_path) else ""
    changed = new_hash != old_hash

    os.makedirs(os.path.dirname(cache_path), exist_ok=True)
    with open(cache_path, "wb") as f:
        f.write(raw_bytes)
    with open(hash_path, "w", encoding="utf-8") as f:
        f.write(new_hash)
    return changed, raw_bytes, "Обновлено" if changed else "Без изменений"


def parse_rooms_entries(raw_bytes: bytes) -> List[dict]:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    entries: List[dict] = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header_pair_col: Optional[int] = None
        header_room_cols: List[int] = []
        header_teacher_cols: List[int] = []

        for r_idx in range(min(10, len(rows))):
            for c_idx, cell in enumerate(rows[r_idx]):
                if cell is None:
                    continue
                txt = str(cell).strip().lower()
                if any(w in txt for w in ["пара", "время", "часы"]):
                    header_pair_col = c_idx
                if any(w in txt for w in ["ауд", "кабинет", "место"]):
                    header_room_cols.append(c_idx)
                if any(w in txt for w in ["преподаватель", "фио", "педагог"]):
                    header_teacher_cols.append(c_idx)

        for row in rows:
            str_row = [str(c).strip() if c is not None else "" for c in row]
            if not any(str_row):
                continue
            row_pair = extract_pair_number(str_row[header_pair_col]) if (header_pair_col is not None and header_pair_col < len(str_row)) else None
            if not row_pair:
                for cell_val in str_row[:3]:
                    p = extract_pair_number(cell_val)
                    if p:
                        row_pair = p
                        break

            row_rooms = [str_row[c] for c in header_room_cols if c < len(str_row) and str_row[c]]
            if not row_rooms:
                for c_idx, val in enumerate(str_row):
                    if c_idx != header_pair_col and is_room_token(val):
                        row_rooms.append(val)

            candidates = header_teacher_cols if header_teacher_cols else list(range(len(str_row)))
            for c_idx in candidates:
                if c_idx >= len(str_row) or not str_row[c_idx]:
                    continue
                val = str_row[c_idx]
                matches = re.findall(r"([А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.?)", val)
                if not matches and c_idx in header_teacher_cols:
                    parts = val.split()
                    if parts and re.match(r"^[А-ЯЁ][а-яё-]+$", parts[0]):
                        matches = [val]
                for m_teacher in matches:
                    surname = normalize_surname(m_teacher)
                    if not surname:
                        continue
                    inline_rooms: List[str] = []
                    m_inline = re.search(r"(?:ауд\.?\s*|\(|•\s*)(\d{1,4}[а-яА-Яa-zA-Z/-]{0,6}|спортзал)", val, re.IGNORECASE)
                    if m_inline:
                        inline_rooms.append(m_inline.group(1).strip())
                    neighbor_rooms: List[str] = []
                    for offset in (1, -1, 2):
                        n_idx = c_idx + offset
                        if 0 <= n_idx < len(str_row) and is_room_token(str_row[n_idx]):
                            neighbor_rooms.append(str_row[n_idx])
                    found_rooms = list(dict.fromkeys(inline_rooms + neighbor_rooms + row_rooms))
                    entries.append({
                        "sheet": sheet_name,
                        "surname": surname,
                        "pair": row_pair,
                        "rooms": found_rooms,
                    })
    return entries


def find_rooms(entries: List[dict], teacher: str, pair_num: str, day_code: str) -> List[str]:
    target_surname = normalize_surname(teacher)
    if not target_surname:
        return []
    target_pair = extract_pair_number(pair_num)
    matches = [e for e in entries if e["surname"] == target_surname and e["rooms"]]
    if not matches:
        return []
    day_lower = day_code.lower()
    exact_day_pair = [e for e in matches if day_lower and day_lower in e["sheet"].lower() and target_pair and e["pair"] == target_pair]
    if exact_day_pair:
        return list(dict.fromkeys(r for e in exact_day_pair for r in e["rooms"]))
    exact_pair = [e for e in matches if target_pair and e["pair"] == target_pair]
    if exact_pair:
        return list(dict.fromkeys(r for e in exact_pair for r in e["rooms"]))
    return list(dict.fromkeys(r for e in matches for r in e["rooms"]))


def get_week_type(d: date) -> str:
    iso_week = d.isocalendar()[1]
    return "ПОД" if iso_week % 2 == 0 else "НАД"


def main():
    tz = ZoneInfo(os.environ.get("TIMEZONE", "Europe/Moscow"))
    now = datetime.now(tz)
    sheet_id = os.environ.get("GOOGLE_SHEET_ID", "1KwfCj-wK-r6KPTRkVNmut335dRyEPHkJ")
    schedule_file = os.environ.get("SCHEDULE_FILE", "Расписание занятий.xlsx")

    base_schedule = load_base_schedule(schedule_file)
    changed, raw_bytes, status_msg = download_rooms_xlsx(
        sheet_id=sheet_id,
        cache_path="docs/latest_rooms.xlsx",
        hash_path="docs/latest_rooms.sha256",
    )
    entries = parse_rooms_entries(raw_bytes)

    payload = {
        "updated_at": now.strftime("%d.%m.%Y %H:%M"),
        "status": status_msg,
        "changed": changed,
        "weeks": {},
    }

    for week_type in ["ПОД", "НАД"]:
        payload["weeks"][week_type] = {}
        for day_code in DAYS_ORDER:
            lessons_out = []
            for item in base_schedule.get(week_type, {}).get(day_code, []):
                rooms = find_rooms(entries, item["teacher"], item["pair_num"], day_code)
                room_label = ", ".join(rooms) if rooms else (item["fixed_place"] if item["fixed_place"] else "не указана")
                lessons_out.append({
                    "pair_num": item["pair_num"],
                    "time": item["time"],
                    "lesson_type": item["lesson_type"],
                    "subject": item["subject"],
                    "teacher": item["teacher"],
                    "room": room_label,
                    "found": bool(rooms or item["fixed_place"]),
                })
            payload["weeks"][week_type][day_code] = lessons_out

    os.makedirs("docs", exist_ok=True)
    with open("docs/schedule_data.json", "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    with open("github_output.env", "w", encoding="utf-8") as f:
        f.write(f"CHANGED={'true' if changed else 'false'}\n")
        f.write(f"UPDATED_AT={payload['updated_at']}\n")


if __name__ == "__main__":
    main()
