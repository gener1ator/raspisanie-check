import os
import re
import html
import json
import time
import hashlib
import requests
import openpyxl
from io import BytesIO
from urllib.parse import quote
from datetime import datetime, date, time as dtime, timedelta, timezone

# ================= КОНФИГУРАЦИЯ =================
REPO_OWNER = "colderuopen-art"
REPO_NAME = "raspisanie"
FILE_PATH = "Расписание.xlsx"
TARGET_GROUP = "183р"
STATE_FILE = "state.json"

TG_BOT_TOKEN = os.getenv("TG_BOT_TOKEN", "").strip()
TG_CHAT_ID = os.getenv("TG_CHAT_ID", "").strip()
GITHUB_TOKEN = os.getenv("GITHUB_TOKEN", "").strip()

# Часовой пояс (по умолчанию UTC+3, Москва). Безопасно обрабатывает пустой секрет.
TIMEZONE_OFFSET = int(os.getenv("TIMEZONE_OFFSET") or "5")

# Сетка звонков
BELL_SCHEDULE = {
    "ПОНЕДЕЛЬНИК": {
        "0 пара": "08:30 – 09:20",
        "1 пара": "09:20 – 10:40",
        "2 пара": "10:50 – 12:50",
        "3 пара": "13:00 – 14:20",
        "4 пара": "14:30 – 15:50",
        "5 пара": "16:00 – 17:20",
    },
    "DEFAULT": {  # Вторник – Пятница
        "1 пара": "08:30 – 09:50",
        "2 пара": "10:00 – 12:00",
        "3 пара": "12:10 – 13:30",
        "4 пара": "13:40 – 15:00",
        "5 пара": "15:10 – 16:30",
        "6 пара": "16:40 – 18:00",
    },
    "СУББОТА": {
        "1 пара": "08:30 – 09:50",
        "2 пара": "10:10 – 11:30",
        "3 пара": "11:50 – 13:10",
        "4 пара": "13:20 – 14:40",
        "5 пара": "14:50 – 16:10",
        "6 пара": "16:20 – 17:40",
    }
}

# Обеды для группы 183Р (литера "Р")
LUNCH_SCHEDULE = {
    "ПОНЕДЕЛЬНИК": "🥪 <i>Обед: 11:30 – 12:10</i>",
    "DEFAULT": "🥪 <i>Обед: 11:20 – 12:00</i>"
}

NUM_EMOJI = {
    "0": "0️⃣", "1": "1️⃣", "2": "2️⃣",
    "3": "3️⃣", "4": "4️⃣", "5": "5️⃣", "6": "6️⃣"
}

VALID_DAYS = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА"]
DAY_NAMES_RU = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА", "ВОСКРЕСЕНЬЕ"]
DAY_ACCUSATIVE = {
    "ПОНЕДЕЛЬНИК": "ПОНЕДЕЛЬНИК",
    "ВТОРНИК": "ВТОРНИК",
    "СРЕДА": "СРЕДУ",
    "ЧЕТВЕРГ": "ЧЕТВЕРГ",
    "ПЯТНИЦА": "ПЯТНИЦУ",
    "СУББОТА": "СУББОТУ",
}

LATIN_TO_CYRILLIC = str.maketrans("abcehkmoptx", "авсенкмортх")


def get_local_now():
    """Текущее локальное время с учетом часового пояса"""
    tz = timezone(timedelta(hours=TIMEZONE_OFFSET))
    return datetime.now(tz)


def get_github_headers():
    """Заголовки для GitHub API (исключают лимит 403 на раннерах)"""
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "raspisanie-tg-bot"
    }
    if GITHUB_TOKEN:
        headers["Authorization"] = f"Bearer {GITHUB_TOKEN}"
    return headers


def get_latest_commit_sha():
    """Проверка последнего коммита файла через GitHub API"""
    url = f"https://api.github.com/repos/{REPO_OWNER}/{REPO_NAME}/commits"
    params = {"path": FILE_PATH, "page": 1, "per_page": 1}
    try:
        res = requests.get(url, headers=get_github_headers(), params=params, timeout=15)
        if res.status_code == 200:
            data = res.json()
            if data:
                return data[0]["sha"]
        else:
            print(f"GitHub API вернул {res.status_code}: {res.text[:200]}")
    except Exception as e:
        print(f"Ошибка проверки коммита: {e}")
    return None


def download_excel(commit_sha=None):
    """Скачивание Excel-файла напрямую по SHA (без устаревшего CDN-кэша)"""
    refs = [commit_sha] if commit_sha else []
    refs.extend(["main", "master"])

    headers = {"User-Agent": "raspisanie-tg-bot"}
    if GITHUB_TOKEN:
        headers["Authorization"] = f"Bearer {GITHUB_TOKEN}"

    last_error = None
    for ref in refs:
        url = f"https://raw.githubusercontent.com/{REPO_OWNER}/{REPO_NAME}/{ref}/{quote(FILE_PATH)}"
        try:
            res = requests.get(url, headers=headers, timeout=30)
            if res.status_code == 200:
                return BytesIO(res.content)
            last_error = f"HTTP {res.status_code} ({ref})"
        except Exception as e:
            last_error = str(e)

    raise RuntimeError(f"Не удалось скачать {FILE_PATH}: {last_error}")


def normalize_date_str(raw_str):
    """Приведение найденной даты к единому формату DD.MM.YYYY"""
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw_str, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return raw_str


def extract_date_from_sheet(sheet):
    """Извлечение даты из первых строк вкладки"""
    for row in sheet.iter_rows(min_row=1, max_row=3, values_only=True):
        for val in row:
            if not val:
                continue
            if isinstance(val, (datetime, date)):
                return val.strftime("%d.%m.%Y")
            val_str = str(val).strip()
            match_dot = re.search(r"\b\d{1,2}\.\d{1,2}\.\d{2,4}\b", val_str)
            if match_dot:
                return normalize_date_str(match_dot.group(0))
            match_iso = re.search(r"\b\d{4}-\d{1,2}-\d{1,2}\b", val_str)
            if match_iso:
                return normalize_date_str(match_iso.group(0))
    return ""


def normalize_group(text):
    """Нормализация названия группы (пробелы, регистр, латиница -> кириллица)"""
    cleaned = re.sub(r"\s+", "", str(text or "").strip().lower())
    return cleaned.translate(LATIN_TO_CYRILLIC)


def normalize_pair_name(text):
    """Приведение заголовка пары к виду '1 пара' для точного совпадения со звонками"""
    val = str(text or "").strip().lower()
    match = re.search(r"(\d+)\s*пара", val)
    if match:
        return f"{match.group(1)} пара"
    return None


def clean_lesson_text(val):
    """Очистка текста пары от лишних пробелов и пустых строк"""
    if val is None:
        return ""
    lines = [" ".join(line.split()) for line in str(val).splitlines() if line.strip()]
    cleaned = "\n".join(lines).strip()
    return "" if cleaned.lower() == "none" else cleaned


def build_merged_map(sheet):
    """Карта объединённых ячеек: (row, col) -> значение верхней левой ячейки"""
    merged_map = {}
    for cell_range in sheet.merged_cells.ranges:
        top_left_val = sheet.cell(row=cell_range.min_row, column=cell_range.min_col).value
        if top_left_val is None:
            continue
        for r in range(cell_range.min_row, cell_range.max_row + 1):
            for c in range(cell_range.min_col, cell_range.max_col + 1):
                merged_map[(r, c)] = top_left_val
    return merged_map


def get_cell_value(sheet, merged_map, row, col):
    """Чтение ячейки с учетом объединения"""
    val = sheet.cell(row=row, column=col).value
    if val is None:
        return merged_map.get((row, col))
    return val


def parse_schedule(file_bytes):
    """Сбор расписания для целевой группы"""
    wb = openpyxl.load_workbook(file_bytes, data_only=True)
    schedule_data = {}
    norm_target = normalize_group(TARGET_GROUP)
    target_pattern = re.compile(rf"^{re.escape(norm_target)}(?:[^а-я0-9]|$)")

    try:
        for sheet_name in wb.sheetnames:
            clean_day = sheet_name.strip().upper()
            if clean_day not in VALID_DAYS:
                continue

            sheet = wb[sheet_name]
            if sheet.max_row < 3:
                continue

            merged_map = build_merged_map(sheet)
            date_str = extract_date_from_sheet(sheet)

            # Ищем столбцы пар во 2-й строке
            pair_columns = {}
            for col_idx in range(1, sheet.max_column + 1):
                raw_header = get_cell_value(sheet, merged_map, 2, col_idx)
                norm_pair = normalize_pair_name(raw_header)
                if norm_pair:
                    pair_columns[col_idx] = norm_pair

            # Ищем строку нужной группы
            group_row_idx = None
            for row_idx in range(3, sheet.max_row + 1):
                raw_group = get_cell_value(sheet, merged_map, row_idx, 1)
                norm_cell = normalize_group(raw_group)
                if norm_cell == norm_target or target_pattern.match(norm_cell):
                    group_row_idx = row_idx
                    break

            if not group_row_idx:
                continue

            day_pairs = {}
            for col_idx, pair_name in pair_columns.items():
                raw_lesson = get_cell_value(sheet, merged_map, group_row_idx, col_idx)
                lesson = clean_lesson_text(raw_lesson)
                if lesson:
                    day_pairs[pair_name] = lesson

            schedule_data[clean_day] = {
                "date": date_str,
                "pairs": day_pairs
            }
    finally:
        wb.close()

    return schedule_data


def pair_sort_key(pair_name):
    """Ключ сортировки пар по номеру"""
    match = re.match(r"(\d+)", str(pair_name))
    return int(match.group(1)) if match else 99


def get_pair_end_time(day_name, pair_name):
    """Получение времени окончания пары в виде объекта datetime.time"""
    if day_name == "ПОНЕДЕЛЬНИК":
        bells = BELL_SCHEDULE["ПОНЕДЕЛЬНИК"]
    elif day_name == "СУББОТА":
        bells = BELL_SCHEDULE["СУББОТА"]
    else:
        bells = BELL_SCHEDULE["DEFAULT"]

    time_range = bells.get(pair_name, "")
    if time_range:
        parts = re.split(r"[–—-]", time_range)
        if len(parts) == 2:
            end_str = parts[1].strip()
            try:
                h, m = map(int, end_str.split(":"))
                return dtime(h, m)
            except Exception:
                pass
    return dtime(15, 0)


def determine_target_day(schedule, now):
    """
    Определяет, на какой день сейчас должен висеть закреп:
    - если сегодня учебный день и пары еще идут -> СЕГОДНЯ
    - если сегодня пары кончились (или выходной) -> СЛЕДУЮЩИЙ УЧЕБНЫЙ ДЕНЬ
    """
    weekday_idx = now.weekday()
    today_name = DAY_NAMES_RU[weekday_idx]
    current_time = now.time()

    today_info = schedule.get(today_name, {})
    today_pairs = today_info.get("pairs", {})

    if today_name in VALID_DAYS and today_pairs:
        end_times = [get_pair_end_time(today_name, p) for p in today_pairs.keys()]
        latest_end_time = max(end_times) if end_times else dtime(15, 0)

        if current_time < latest_end_time:
            return today_name, "СЕГОДНЯ"

    for offset in range(1, 7):
        next_idx = (weekday_idx + offset) % 7
        candidate_day = DAY_NAMES_RU[next_idx]
        candidate_info = schedule.get(candidate_day, {})
        if candidate_day in VALID_DAYS and candidate_info.get("pairs"):
            label = "ЗАВТРА" if offset == 1 else DAY_ACCUSATIVE.get(candidate_day, candidate_day)
            return candidate_day, label

    # Если заполнен только один день (например, только текущий)
    for day_name in VALID_DAYS:
        if schedule.get(day_name, {}).get("pairs"):
            return day_name, DAY_ACCUSATIVE.get(day_name, day_name)

    return None, None


def build_schedule_block(day_name, day_info):
    """Список пар со временем (только существующие пары)"""
    if day_name == "ПОНЕДЕЛЬНИК":
        bells = BELL_SCHEDULE["ПОНЕДЕЛЬНИК"]
        lunch = LUNCH_SCHEDULE["ПОНЕДЕЛЬНИК"]
    elif day_name == "СУББОТА":
        bells = BELL_SCHEDULE["СУББОТА"]
        lunch = None
    else:
        bells = BELL_SCHEDULE["DEFAULT"]
        lunch = LUNCH_SCHEDULE["DEFAULT"]

    pairs = day_info.get("pairs", {})
    if not pairs:
        return "<i>На этот день пар нет</i>"

    sorted_pairs = sorted(pairs.items(), key=lambda item: pair_sort_key(item[0]))

    lines = []
    for pair_name, lesson in sorted_pairs:
        pair_num = pair_name.split()[0]
        emoji = NUM_EMOJI.get(pair_num, "🔹")
        time_range = bells.get(pair_name, "")
        time_part = f"<b>{time_range}</b> | " if time_range else ""
        safe_lesson = html.escape(lesson)

        lines.append(f"{emoji} {time_part}{safe_lesson}")
        if pair_name == "2 пара" and lunch:
            lines.append(f"    ↳ {lunch}")

    return "\n".join(lines)


def compute_pin_content_hash(day_name, day_info, label_text):
    """Хэш значимого содержимого закрепа (без текущего времени)"""
    payload = {
        "day": day_name,
        "label": label_text,
        "date": day_info.get("date", ""),
        "pairs": day_info.get("pairs", {})
    }
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    return hashlib.md5(raw.encode("utf-8")).hexdigest()


def format_pinned_message(day_name, day_info, label_text, now):
    """Текст для закрепленного сообщения"""
    date_str = html.escape(day_info.get("date", ""))
    header_date = f"{day_name}, {date_str}".strip(", ")
    schedule_text = build_schedule_block(day_name, day_info)
    time_str = now.strftime("%H:%M")

    return (
        f"📌 <b>РАСПИСАНИЕ НА {html.escape(label_text.upper())}</b>\n\n"
        f"👥 <b>Группа:</b> {html.escape(TARGET_GROUP.upper())}\n"
        f"📆 <b>{header_date}</b>\n\n"
        f"───────────────────\n"
        f"📋 <b>АКТУАЛЬНЫЕ ПАРЫ:</b>\n"
        f"{schedule_text}\n\n"
        f"<i>(Обновлено автоматически • {time_str})</i>"
    )


def format_replacement_message(day_name, day_info, changes, now):
    """Текст уведомления о замене пар"""
    date_str = html.escape(day_info.get("date", ""))
    header_date = f"{day_name}, {date_str}".strip(", ")

    diff_lines = []
    for pair_name, (old_val, new_val) in sorted(changes.items(), key=lambda item: pair_sort_key(item[0])):
        safe_pair = html.escape(pair_name)
        safe_old = html.escape(old_val) if old_val else ""
        safe_new = html.escape(new_val) if new_val else ""

        if old_val and new_val:
            diff_lines.append(f"• <b>{safe_pair}:</b> <s>{safe_old}</s> ➔ <b>{safe_new}</b>")
        elif not old_val and new_val:
            diff_lines.append(f"• <b>{safe_pair}:</b> <i>добавлена</i> ➔ <b>{safe_new}</b>")
        elif old_val and not new_val:
            diff_lines.append(f"• <b>{safe_pair}:</b> <s>{safe_old}</s> ➔ <i>отменена</i>")

    diff_text = "\n".join(diff_lines)
    schedule_text = build_schedule_block(day_name, day_info)
    now_time = now.strftime("%d.%m.%Y в %H:%M")

    return (
        f"🔔 <b>Внимание! Изменение в расписании</b>\n\n"
        f"👥 <b>Группа:</b> {html.escape(TARGET_GROUP.upper())}\n"
        f"📅 <b>{header_date}</b>\n\n"
        f"⚠️ <b>ЧТО ИЗМЕНИЛОСЬ:</b>\n"
        f"{diff_text}\n\n"
        f"───────────────────\n"
        f"📋 <b>АКТУАЛЬНОЕ РАСПИСАНИЕ НА ДЕНЬ:</b>\n"
        f"{schedule_text}\n\n"
        f"<i>(Обновлено: {now_time})</i>"
    )


def _tg_error_description(res):
    """Безопасное извлечение описания ошибки Telegram без утечки токена"""
    try:
        return res.json().get("description", res.text[:200])
    except Exception:
        return res.text[:200]


def send_telegram_message(text):
    """Отправка сообщения в Telegram с возвратом ID сообщения"""
    if not TG_BOT_TOKEN or not TG_CHAT_ID:
        print("Не заданы TG_BOT_TOKEN или TG_CHAT_ID.")
        return None

    url = f"https://api.telegram.org/bot{TG_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TG_CHAT_ID,
        "text": text,
        "parse_mode": "HTML",
        "disable_web_page_preview": True
    }
    try:
        res = requests.post(url, json=payload, timeout=15)
        if res.ok:
            return res.json().get("result", {}).get("message_id")
        print(f"Ошибка отправки сообщения (HTTP {res.status_code}): {_tg_error_description(res)}")
    except Exception as e:
        print(f"Сетевая ошибка отправки сообщения: {type(e).__name__}")
    return None


def edit_telegram_message(message_id, text):
    """
    Редактирование сообщения.
    Возвращает:
      'ok'        — успешно отредактировано (или текст уже совпадает)
      'not_found' — сообщение удалено или недоступно для редактирования
      'error'     — временная ошибка сети/API (не нужно слать дубль)
    """
    if not TG_BOT_TOKEN or not TG_CHAT_ID or not message_id:
        return "error"

    url = f"https://api.telegram.org/bot{TG_BOT_TOKEN}/editMessageText"
    payload = {
        "chat_id": TG_CHAT_ID,
        "message_id": message_id,
        "text": text,
        "parse_mode": "HTML",
        "disable_web_page_preview": True
    }
    try:
        res = requests.post(url, json=payload, timeout=15)
        if res.ok:
            return "ok"

        desc = _tg_error_description(res).lower()
        if "message is not modified" in desc:
            return "ok"
        if "message to edit not found" in desc or "message can't be edited" in desc:
            print(f"Закреп {message_id} недоступен для редактирования: {desc}")
            return "not_found"

        print(f"Ошибка редактирования {message_id} (HTTP {res.status_code}): {desc}")
        return "error"
    except Exception as e:
        print(f"Сетевая ошибка редактирования {message_id}: {type(e).__name__}")
        return "error"


def pin_telegram_message(message_id):
    """Закрепление сообщения в чате"""
    if not TG_BOT_TOKEN or not TG_CHAT_ID or not message_id:
        return False

    url = f"https://api.telegram.org/bot{TG_BOT_TOKEN}/pinChatMessage"
    payload = {
        "chat_id": TG_CHAT_ID,
        "message_id": message_id,
        "disable_notification": True
    }
    try:
        res = requests.post(url, json=payload, timeout=15)
        if res.ok:
            print(f"Сообщение {message_id} успешно закреплено!")
            return True
        print(f"Ошибка закрепления (HTTP {res.status_code}): {_tg_error_description(res)}")
    except Exception as e:
        print(f"Сетевая ошибка закрепления: {type(e).__name__}")
    return False


def load_state():
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"Не удалось прочитать {STATE_FILE}: {e}")
    return {}


def save_state_if_changed(old_serialized, state):
    new_serialized = json.dumps(state, ensure_ascii=False, indent=2, sort_keys=True)
    if new_serialized != old_serialized:
        with open(STATE_FILE, "w", encoding="utf-8") as f:
            f.write(new_serialized + "\n")
        print("Состояние обновлено и сохранено.")
    else:
        print("Изменений нет, state.json не перезаписывался.")


def main():
    if not TG_BOT_TOKEN or not TG_CHAT_ID:
        print("ВНИМАНИЕ: TG_BOT_TOKEN или TG_CHAT_ID не заданы в переменных окружения!")
        return

    now = get_local_now()

    # 1. Загружаем состояние
    state = load_state()
    old_serialized = json.dumps(state, ensure_ascii=False, indent=2, sort_keys=True) if state else ""

    last_sha = state.get("last_commit_sha")
    old_schedule = state.get("schedule", {})

    # 2. Проверяем коммит и скачиваем Excel при обновлении или первом запуске
    current_sha = get_latest_commit_sha()
    excel_downloaded = False
    new_schedule = old_schedule

    need_download = (current_sha and current_sha != last_sha) or (not old_schedule)
    if need_download:
        print(f"Скачиваем Excel (SHA: {current_sha or 'fallback main/master'})...")
        try:
            excel_bytes = download_excel(current_sha)
            parsed = parse_schedule(excel_bytes)
            if parsed:
                new_schedule = parsed
                excel_downloaded = True
                if current_sha:
                    state["last_commit_sha"] = current_sha
            else:
                print(f"Предупреждение: расписание для группы {TARGET_GROUP} не найдено в файле.")
        except Exception as e:
            print(f"Ошибка скачивания/парсинга Excel: {e}")

    # 3. Уведомления о заменах (только если файл обновился и дата дня та же)
    if excel_downloaded and old_schedule:
        for day, new_info in new_schedule.items():
            old_info = old_schedule.get(day, {"pairs": {}, "date": ""})
            old_pairs = old_info.get("pairs", {})
            new_pairs = new_info.get("pairs", {})

            old_date = old_info.get("date", "").strip()
            new_date = new_info.get("date", "").strip()

            all_pair_names = set(old_pairs.keys()).union(new_pairs.keys())
            day_changes = {}
            for p_name in all_pair_names:
                old_val = old_pairs.get(p_name)
                new_val = new_pairs.get(p_name)
                if old_val != new_val:
                    day_changes[p_name] = (old_val, new_val)

            if day_changes and new_date == old_date:
                print(f"Обнаружена замена на {day} для {TARGET_GROUP.upper()}!")
                msg = format_replacement_message(day, new_info, day_changes, now)
                send_telegram_message(msg)
                time.sleep(1)

    # 4. Логика закрепа
    if new_schedule:
        target_day, label_text = determine_target_day(new_schedule, now)
        target_info = new_schedule.get(target_day) if target_day else None

        if target_info:
            target_date = target_info.get("date", "")
            content_hash = compute_pin_content_hash(target_day, target_info, label_text)

            saved_pinned_day = state.get("pinned_day")
            saved_pinned_date = state.get("pinned_date")
            saved_msg_id = state.get("pinned_message_id")
            saved_hash = state.get("pinned_text_hash")

            day_changed = (
                saved_pinned_day != target_day
                or (saved_pinned_date and target_date and saved_pinned_date != target_date)
                or not saved_msg_id
            )

            # Случай А: Сменился день/неделя или закрепа еще нет
            if day_changed:
                print(f"Переключение закрепа на: {target_day} ({label_text})")
                pinned_text = format_pinned_message(target_day, target_info, label_text, now)
                new_msg_id = send_telegram_message(pinned_text)
                if new_msg_id:
                    pin_telegram_message(new_msg_id)
                    state["pinned_day"] = target_day
                    state["pinned_date"] = target_date
                    state["pinned_message_id"] = new_msg_id
                    state["pinned_text_hash"] = content_hash

            # Случай Б: День тот же, но изменились пары или заголовок (ЗАВТРА -> СЕГОДНЯ)
            elif saved_hash != content_hash:
                print(f"Обновление текста в существующем закрепе {saved_msg_id}")
                pinned_text = format_pinned_message(target_day, target_info, label_text, now)
                status = edit_telegram_message(saved_msg_id, pinned_text)

                if status == "ok":
                    state["pinned_date"] = target_date
                    state["pinned_text_hash"] = content_hash
                elif status == "not_found":
                    new_msg_id = send_telegram_message(pinned_text)
                    if new_msg_id:
                        pin_telegram_message(new_msg_id)
                        state["pinned_date"] = target_date
                        state["pinned_message_id"] = new_msg_id
                        state["pinned_text_hash"] = content_hash

    # 5. Сохраняем состояние только при реальных изменениях
    state["schedule"] = new_schedule
    save_state_if_changed(old_serialized, state)


if __name__ == "__main__":
    main()
