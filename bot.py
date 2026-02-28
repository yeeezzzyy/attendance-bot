import re
import os
import logging
from datetime import datetime, date
import requests
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.utils import get_column_letter
import io
import urllib3
import psycopg2
import psycopg2.extras
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, CallbackQueryHandler,
    ContextTypes
)

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)
logger = logging.getLogger(__name__)

BOT_TOKEN = os.environ.get("BOT_TOKEN", "YOUR_BOT_TOKEN_HERE")
DATABASE_URL = os.environ["DATABASE_URL"]
MY_GROUP = "3-52"
MAX_ABSENCES = 36
SCHEDULE_SITE_URL = "https://economy.bsu.by/studentam/dnevnaya-forma-obucheniya/raspisanie-zanyatiy/"

# ─────────────────────────────────────────────
# База данных (PostgreSQL)
# ─────────────────────────────────────────────

def get_conn():
    return psycopg2.connect(
        DATABASE_URL,
        sslmode="require"
    )

def init_db():
    conn = get_conn()
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS schedule_links (
            week_type TEXT PRIMARY KEY,
            url TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS schedule (
            id SERIAL PRIMARY KEY,
            date TEXT,
            day TEXT,
            time TEXT,
            subject TEXT,
            lesson_type TEXT,
            teacher TEXT,
            room TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS absences (
            id SERIAL PRIMARY KEY,
            user_id BIGINT,
            date TEXT,
            subject TEXT,
            lesson_type TEXT,
            missed INTEGER DEFAULT 1,
            has_flycheck INTEGER DEFAULT 0,
            teacher_marks INTEGER DEFAULT 1
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS teacher_settings (
            id SERIAL PRIMARY KEY,
            user_id BIGINT,
            subject TEXT,
            teacher_marks INTEGER DEFAULT 1,
            UNIQUE(user_id, subject)
        )
    """)
    conn.commit()
    conn.close()

# ─────────────────────────────────────────────
# Парсинг сайта — находим ссылку на Google Sheets
# ─────────────────────────────────────────────

def get_schedule_links_from_site():
    try:
        headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
        response = requests.get(SCHEDULE_SITE_URL, verify=False, timeout=10, headers=headers)
        response.raise_for_status()
        soup = BeautifulSoup(response.text, "html.parser")
        result = {}
        idx = 0
        seen = set()
        for link in soup.find_all("a", href=True):
            text = link.get_text(strip=True).lower()
            href = link["href"]
            if "3 курс" in text and "иностран" not in text and "docs.google.com/spreadsheets" in href:
                if href not in seen:
                    seen.add(href)
                    result[f"week_{idx}"] = href
                    idx += 1
        logger.info(f"Найдено ссылок на расписание 3 курса: {len(result)}")
        return result
    except Exception as e:
        logger.error(f"Ошибка парсинга сайта: {e}")
        return {}

def extract_sheet_id(url):
    match = re.search(r"/d/([a-zA-Z0-9-_]+)", url)
    return match.group(1) if match else None

def extract_gid(url):
    match = re.search(r"gid=([0-9]+)", url)
    return match.group(1) if match else "0"

# ─────────────────────────────────────────────
# Скачивание и парсинг XLSX
# ─────────────────────────────────────────────

def download_xlsx(sheet_id, gid):
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    if gid == "0":
        url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    else:
        url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx&gid={gid}"
    resp = requests.get(url, headers=headers, timeout=30, allow_redirects=True)
    resp.raise_for_status()
    return io.BytesIO(resp.content)

def get_cell_value(ws, row, col, keep_newlines=False):
    """Получить значение с учётом merged cells."""
    cell = ws.cell(row=row, column=col)
    val = cell.value
    if val is not None:
        s = str(val)
        return s if keep_newlines else s.strip()
    for merged in ws.merged_cells.ranges:
        if (merged.min_row <= row <= merged.max_row and
                merged.min_col <= col <= merged.max_col):
            top_left = ws.cell(row=merged.min_row, column=merged.min_col)
            if top_left.value is not None:
                s = str(top_left.value)
                return s if keep_newlines else s.strip()
    return ""

def find_group_column(ws, group=MY_GROUP):
    """Ищем колонку нашей группы по заголовку."""
    for row in range(1, 12):
        for col in range(1, ws.max_column + 1):
            val = get_cell_value(ws, row, col)
            if group in val:
                logger.info(f"Группа {group} найдена в строке {row}, колонке {col}")
                return col, row
    return None, None

def parse_lesson_cell(text):
    """
    Парсим однострочную ячейку: 'ЛК Название предмета Фамилия И.О.'
    Возвращает (lesson_type, subject, teacher, room)
    """
    if not text or text.strip() in ("-", "—"):
        return None, None, None, None

    text = " ".join(text.split())  # убираем двойные пробелы
    lesson_type = "ЛК"
    if re.match(r"^ПЗ[\s\xa0]", text, re.IGNORECASE):
        lesson_type = "ПЗ"
        text = text[2:].strip()
    elif re.match(r"^ЛК[\s\xa0]", text, re.IGNORECASE):
        lesson_type = "ЛК"
        text = text[2:].strip()

    # ФИО: паттерн "Фамилия И.О." в конце строки
    teacher = ""
    subject = text
    m = re.search(r"\s([А-ЯЁ][а-яё]+\s[А-ЯЁ]\.[А-ЯЁ]?\.)\s*$", text)
    if m:
        teacher = m.group(1).strip()
        subject = text[:m.start()].strip().rstrip(",").strip()

    return lesson_type, subject, teacher, ""


def parse_schedule_from_xlsx(xlsx_bytes):
    """
    Разбираем сложную xlsx таблицу с merged cells.
    Возвращает список словарей: date, day, time, subject, lesson_type, teacher, room
    """
    wb = openpyxl.load_workbook(xlsx_bytes, data_only=True)
    ws = wb.active

    group_col, header_row = find_group_column(ws)
    if group_col is None:
        logger.error(f"Колонка группы {MY_GROUP} не найдена!")
        return []

    # Определяем колонки День, Дата, Время — ищем в первых строках
    day_col = date_col = time_col = None
    for row in range(1, header_row + 1):
        for col in range(1, min(8, group_col)):
            val = get_cell_value(ws, row, col).lower()
            if "день" in val and day_col is None:
                day_col = col
            elif "дата" in val and date_col is None:
                date_col = col
            elif "врем" in val and time_col is None:
                time_col = col

    # Дефолт если не нашли
    day_col = day_col or 1
    date_col = date_col or 2
    time_col = time_col or 3

    logger.info(f"Колонки: день={day_col}, дата={date_col}, время={time_col}, группа={group_col}")

    lessons = []
    current_day = ""
    current_date = ""

    for row in range(header_row + 1, ws.max_row + 1):
        day_val = get_cell_value(ws, row, day_col)
        date_val = get_cell_value(ws, row, date_col)
        time_val = get_cell_value(ws, row, time_col)
        cell_val = get_cell_value(ws, row, group_col, keep_newlines=True)
        room_val = ws.cell(row=row, column=group_col + 1).value
        room_val = str(int(room_val)) if room_val and str(room_val).replace(".","").isdigit() else ""

        if day_val and day_val not in ("", "—", "-"):
            current_day = day_val
        if date_val and date_val not in ("", "—", "-"):
            # Excel может вернуть datetime объект — конвертируем в строку
            if "00:00:00" in date_val or date_val.startswith("202"):
                try:
                    from datetime import datetime
                    dt = datetime.strptime(date_val.split(" ")[0], "%Y-%m-%d")
                    current_date = dt.strftime("%d.%m.%Y")
                except:
                    current_date = date_val
            else:
                current_date = date_val

        if not time_val or not cell_val:
            continue

        # Пропускаем строки-заголовки
        lower = cell_val.lower()
        if any(skip in lower for skip in ["кафедра", "специальность", "профилизация", "группа"]):
            continue

        lesson_type, subject, teacher, room = parse_lesson_cell(cell_val)
        if not subject:
            continue

        lessons.append({
            "date": current_date,
            "day": current_day,
            "time": time_val,
            "subject": subject,
            "lesson_type": lesson_type,
            "teacher": teacher,
            "room": room_val
        })

    logger.info(f"Распарсено пар: {len(lessons)}")
    return lessons

def save_schedule_to_db(lessons):
    conn = get_conn()
    c = conn.cursor()
    c.execute("DELETE FROM schedule")
    for l in lessons:
        c.execute("""
            INSERT INTO schedule (date, day, time, subject, lesson_type, teacher, room)
            VALUES (%s, %s, %s, %s, %s, %s, %s)
        """, (l["date"], l["day"], l["time"], l["subject"],
              l["lesson_type"], l["teacher"], l["room"]))
    conn.commit()
    conn.close()

def update_schedule():
    links = get_schedule_links_from_site()
    if not links:
        logger.warning("Ссылки на расписание не найдены!")
        return False

    conn = get_conn()
    c = conn.cursor()
    updated = False

    for week_type, url in links.items():
        c.execute("SELECT url FROM schedule_links WHERE week_type=%s", (week_type,))
        row = c.fetchone()
        if row is None or row[0] != url:
            c.execute("INSERT INTO schedule_links (week_type, url) VALUES (%s,%s) ON CONFLICT (week_type) DO UPDATE SET url=EXCLUDED.url",
                      (week_type, url))
            conn.commit()
            try:
                sheet_id = extract_sheet_id(url)
                gid = extract_gid(url)
                xlsx_bytes = download_xlsx(sheet_id, gid)
                lessons = parse_schedule_from_xlsx(xlsx_bytes)
                if lessons:
                    save_schedule_to_db(lessons)
                    updated = True
                    logger.info(f"Расписание ({week_type}) обновлено: {len(lessons)} пар")
            except Exception as e:
                logger.error(f"Ошибка загрузки расписания ({week_type}): {e}")

    conn.close()
    return updated

# ─────────────────────────────────────────────
# Хелперы
# ─────────────────────────────────────────────

def get_total_absences(user_id):
    """Возвращает (counted, total) - учитываемые и все пропуски"""
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM absences WHERE user_id=%s AND missed=1 AND teacher_marks=1", (user_id,))
    counted = c.fetchone()[0]
    c.execute("SELECT COUNT(*) FROM absences WHERE user_id=%s AND missed=1", (user_id,))
    total = c.fetchone()[0]
    conn.close()
    return counted, total

def get_absences_by_subject(user_id):
    conn = get_conn()
    c = conn.cursor()
    c.execute("""
        SELECT subject, COUNT(*) as cnt
        FROM absences WHERE user_id=%s AND missed=1
        GROUP BY subject ORDER BY cnt DESC
    """, (user_id,))
    rows = c.fetchall()
    conn.close()
    return rows

def get_teacher_marks(user_id, subject):
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT teacher_marks FROM teacher_settings WHERE user_id=%s AND subject=%s",
              (user_id, subject))
    row = c.fetchone()
    conn.close()
    return row[0] if row else 1

def get_schedule_for_today():
    today = date.today()
    search_variants = [
        today.strftime("%d.%m.%Y"),
        today.strftime("%d.%m"),
        f"{today.day}.{today.month:02d}",
    ]
    conn = get_conn()
    c = conn.cursor()
    for v in search_variants:
        c.execute("""
            SELECT date, day, time, subject, lesson_type, teacher, room
            FROM schedule WHERE date LIKE %s ORDER BY time
        """, (f"%{v}%",))
        rows = c.fetchall()
        if rows:
            conn.close()
            return rows
    conn.close()
    return []

def get_all_schedule():
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT date, day, time, subject, lesson_type, teacher, room FROM schedule ORDER BY id")
    rows = c.fetchall()
    conn.close()
    return rows

def get_unique_subjects():
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT DISTINCT subject FROM schedule ORDER BY subject")
    rows = [r[0] for r in c.fetchall()]
    conn.close()
    return rows

def absence_status(user_id):
    counted, total_all = get_total_absences(user_id)
    remaining = MAX_ABSENCES - counted
    if remaining > 10:
        status = "🟢 Всё хорошо"
    elif remaining > 5:
        status = "🟡 Осторожно"
    else:
        status = "🔴 Критично!"
    return counted, total_all, remaining, status

# ─────────────────────────────────────────────
# Команды
# ─────────────────────────────────────────────

async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (
        f"👋 Привет! Я слежу за пропусками группы *{MY_GROUP}*.\n\n"
        f"📌 Лимит: *{MAX_ABSENCES} пар*\n\n"
        "/today — расписание на сегодня\n"
        "/schedule — всё расписание\n"
        "/miss — отметить пропуск\n"
        "/stats — статистика\n"
        "/teachers — кто отмечает посещаемость\n"
        "/update — обновить расписание\n"
    )
    await update.message.reply_text(text, parse_mode="Markdown")

async def cmd_today(update: Update, context: ContextTypes.DEFAULT_TYPE):
    rows = get_schedule_for_today()
    if not rows:
        await update.message.reply_text("📭 Сегодня пар нет или расписание не загружено (/update)")
        return
    text = f"📅 *{date.today().strftime('%d.%m.%Y')}*\n\n"
    for _, day, time, subject, ltype, teacher, room in rows:
        text += f"🕐 *{time}* — {ltype}\n"
        text += f"   📚 {subject}\n"
        if teacher:
            text += f"   👤 {teacher}\n"
        text += "\n"    
        if room:
            text += f"   🚪 ауд. {room}\n"
        text += "\n"
    await update.message.reply_text(text, parse_mode="Markdown")

async def cmd_schedule(update: Update, context: ContextTypes.DEFAULT_TYPE):
    rows = get_all_schedule()
    if not rows:
        await update.message.reply_text("📭 Расписание не загружено. Используй /update")
        return
    by_date = {}
    for d, day, time, subject, ltype, teacher, room in rows:
        by_date.setdefault((d, day), []).append((time, ltype, subject, teacher, room))

    text = f"📆 *Расписание группы {MY_GROUP}:*\n\n"
    for (d, day), lessons in list(by_date.items())[:14]:
        text += f"*{d} {day}*\n"
        for time, ltype, subject, teacher, room in lessons:
            short = subject[:40] + '…' if len(subject) > 40 else subject
            room_str = f" | ауд. {room}" if room else ""
            text += f"  🕐 {time}{room_str} | {ltype} {short}\n"
            if teacher:
                text += f"       👤 {teacher}\n"
        text += "\n"
    if len(by_date) > 14:
        text += f"_(показано 14 из {len(by_date)} дней)_"
    await update.message.reply_text(text, parse_mode="Markdown")

async def cmd_miss(update: Update, context: ContextTypes.DEFAULT_TYPE):
    subjects = get_unique_subjects()
    if not subjects:
        await update.message.reply_text("📭 Расписание не загружено. Используй /update")
        return
    # Сохраняем список предметов в context для доступа по индексу
    context.user_data["subjects"] = subjects
    keyboard = []
    for i, subj in enumerate(subjects):
        short = subj[:40] + "…" if len(subj) > 40 else subj
        keyboard.append([InlineKeyboardButton(short, callback_data=f"ms|{i}")])
    keyboard.append([InlineKeyboardButton("❌ Отмена", callback_data="cancel")])
    await update.message.reply_text(
        "Выбери предмет, который пропустил(а):",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

async def cmd_stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    counted, total_all, remaining, status = absence_status(user_id)
    by_subj = get_absences_by_subject(user_id)

    bars_used = int((counted / MAX_ABSENCES) * 10)
    bar = "█" * bars_used + "░" * (10 - bars_used)

    text = (
        f"📊 *Статистика пропусков*\n\n"
        f"`[{bar}]`\n"
        f"📍 Учитываемых (отмечали): *{counted}* из {MAX_ABSENCES}\n"
        f"📋 Всего пропущено: *{total_all}*\n"
        f"Осталось: *{remaining}* пар\n"
        f"Статус: {status}\n\n"
    )
    if by_subj:
        text += "*Пропуски по предметам:*\n\n"
        conn = get_conn()
        c = conn.cursor()
        for subject, cnt in by_subj:
            short = subject[:38] + "…" if len(subject) > 38 else subject
            text += f"• *{short}*: {cnt}\n"
            # Все пропуски по предмету с типом и флагом
            c.execute("""SELECT date, lesson_type, teacher_marks, has_flycheck FROM absences
                         WHERE user_id=%s AND missed=1 AND subject=%s
                         ORDER BY date""", (user_id, subject))
            dates = c.fetchall()
            for ab_date, ab_ltype, ab_marks, ab_fly in dates:
                counted_icon = "🔴" if ab_marks == 1 else "🟢"
                fly = " ⚠️" if ab_fly == 1 else (" 🤔" if ab_fly == 2 else "")
                text += f"    {counted_icon} {ab_date} ({ab_ltype}){fly}\n"
            text += "\n"
        conn.close()
    else:
        text += "_Пропусков пока нет_ 🎉"
    await update.message.reply_text(text, parse_mode="Markdown")

async def cmd_teachers(update: Update, context: ContextTypes.DEFAULT_TYPE):
    subjects = get_unique_subjects()
    if not subjects:
        await update.message.reply_text("📭 Расписание не загружено.")
        return
    user_id = update.effective_user.id
    context.user_data["subjects"] = subjects
    keyboard = []
    for i, subj in enumerate(subjects):
        marks = get_teacher_marks(user_id, subj)
        icon = "✅" if marks else "❌"
        short = subj[:35] + "…" if len(subj) > 35 else subj
        keyboard.append([InlineKeyboardButton(
            f"{icon} {short}", callback_data=f"tt|{i}"
        )])
    keyboard.append([InlineKeyboardButton("✔️ Готово", callback_data="cancel")])
    await update.message.reply_text(
        "✅ = отмечает посещаемость (считается в лимит)\n"
        "❌ = не отмечает (пропуск не в счёт)\n\n"
        "Нажми для переключения:",
        reply_markup=InlineKeyboardMarkup(keyboard),
        parse_mode="Markdown"
    )

async def cmd_reset_schedule(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Сбросить кэш расписания и загрузить заново."""
    conn = get_conn()
    c = conn.cursor()
    c.execute("DELETE FROM schedule")
    c.execute("DELETE FROM schedule_links")
    conn.commit()
    conn.close()
    await update.message.reply_text("🗑 Кэш сброшен. Загружаю расписание заново...")
    try:
        update_schedule()
        count = len(get_all_schedule())
        await update.message.reply_text(f"✅ Готово! Загружено пар: *{count}*", parse_mode="Markdown")
    except Exception as e:
        await update.message.reply_text(f"❌ Ошибка: {e}")

async def cmd_update(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("🔄 Проверяю обновления расписания...")
    try:
        updated = update_schedule()
        count = len(get_all_schedule())
        if updated:
            await update.message.reply_text(
                f"✅ Расписание обновлено!\nЗагружено пар: *{count}*", parse_mode="Markdown")
        else:
            await update.message.reply_text(
                f"ℹ️ Расписание актуально. Пар в базе: *{count}*", parse_mode="Markdown")
    except Exception as e:
        await update.message.reply_text(f"❌ Ошибка: {e}")

# ─────────────────────────────────────────────
# Callbacks
# ─────────────────────────────────────────────

async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data
    user_id = query.from_user.id

    if data == "cancel":
        await query.edit_message_text("❌ Отменено.")
        return

    if data.startswith("ms|"):
        idx = int(data.split("|", 1)[1])
        subjects = context.user_data.get("subjects", get_unique_subjects())
        subject = subjects[idx] if idx < len(subjects) else "?"
        context.user_data["miss_subject"] = subject
        keyboard = [
            [InlineKeyboardButton("📖 Лекция (ЛК)", callback_data="miss_type|ЛК")],
            [InlineKeyboardButton("💻 Практика (ПЗ)", callback_data="miss_type|ПЗ")],
            [InlineKeyboardButton("❌ Отмена", callback_data="cancel")],
        ]
        short = subject[:50] + "…" if len(subject) > 50 else subject
        await query.edit_message_text(
            f"📌 *{short}*\nВыбери тип занятия:",
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="Markdown"
        )

    elif data.startswith("miss_type|"):
        ltype = data.split("|", 1)[1]
        subject = context.user_data.get("miss_subject", "?")
        context.user_data["miss_type"] = ltype
        teacher_marks = get_teacher_marks(user_id, subject)
        marks_icon = "✅ отмечает" if teacher_marks else "❌ не отмечает"
        short = subject[:40] + "…" if len(subject) > 40 else subject
        if teacher_marks == 1:
            # Преп всегда отмечает — летучки не нужны, просто "в этот раз не отметил"
            keyboard = [
                [InlineKeyboardButton("✅ Пропуск (отметил)", callback_data="miss_flycheck|0")],
                [InlineKeyboardButton("🙈 В этот раз не отметил", callback_data="miss_flycheck|3")],
                [InlineKeyboardButton("❌ Отмена", callback_data="cancel")],
            ]
            q_text = f"📌 *{short}* ({ltype})\n{marks_icon}\n\nПреподаватель отметил присутствие?"
        else:
            # Преп не отмечает — показываем варианты с летучкой
            keyboard = [
                [InlineKeyboardButton("✅ Летучки не было", callback_data="miss_flycheck|0")],
                [InlineKeyboardButton("⚠️ Была летучка", callback_data="miss_flycheck|1")],
                [InlineKeyboardButton("🤔 Не уверен(а)", callback_data="miss_flycheck|2")],
                [InlineKeyboardButton("❌ Отмена", callback_data="cancel")],
            ]
            q_text = f"📌 *{short}* ({ltype})\n{marks_icon}\n\nБыла летучка?"
        await query.edit_message_text(
            q_text,
            reply_markup=InlineKeyboardMarkup(keyboard),
            parse_mode="Markdown"
        )

    elif data.startswith("miss_flycheck|"):
        has_flycheck = int(data.split("|", 1)[1])  # 0=нет, 1=была, 2=не уверен, 3=обычно отмечает но не отметил
        subject = context.user_data.get("miss_subject", "?")
        ltype = context.user_data.get("miss_type", "?")
        teacher_marks = get_teacher_marks(user_id, subject)

        today_str = date.today().strftime("%d.%m.%Y")
        # Логика учёта:
        # has_flycheck=1 (летучка) → всегда считается
        # has_flycheck=3 (обычно отмечает, но не отметил) → не считается
        # has_flycheck=0/2 → зависит от настройки препода
        if has_flycheck == 1:
            effective_marks = 1  # летучка — всегда считается
        elif has_flycheck == 3:
            effective_marks = 0  # в этот раз не отметил — не считается
        else:
            effective_marks = teacher_marks
        conn = get_conn()
        c = conn.cursor()
        c.execute("""
            INSERT INTO absences (user_id, date, subject, lesson_type, missed, has_flycheck, teacher_marks)
            VALUES (%s, %s, %s, %s, 1, %s, %s)
        """, (user_id, today_str, subject, ltype, has_flycheck, effective_marks))
        conn.commit()
        conn.close()

        counted, total_all, remaining, status = absence_status(user_id)
        if has_flycheck == 1:
            flycheck_note = " ⚠️ летучка"
        elif has_flycheck == 2:
            flycheck_note = " 🤔 возможно летучка"
        else:
            flycheck_note = ""
        if effective_marks == 0:
            marks_note = "\n_ℹ️ Пропуск не учитывается_"
        else:
            marks_note = ""
        short = subject[:40] + "…" if len(subject) > 40 else subject

        await query.edit_message_text(
            f"✅ *Пропуск записан!*\n\n"
            f"📌 {short} ({ltype}){flycheck_note}\n"
            f"📅 {today_str}"
            f"{marks_note}\n\n"
            f"{status}\n"
            f"📍 Учитываемых: *{counted}* из {MAX_ABSENCES} | 📋 Всего: *{total_all}*\n"
            f"Осталось: *{remaining}*",
            parse_mode="Markdown"
        )

    elif data.startswith("tt|"):
        idx = int(data.split("|", 1)[1])
        subjects = context.user_data.get("subjects", get_unique_subjects())
        subject = subjects[idx] if idx < len(subjects) else "?"
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT teacher_marks FROM teacher_settings WHERE user_id=%s AND subject=%s",
                  (user_id, subject))
        row = c.fetchone()
        new_val = 0 if (row and row[0] == 1) else 1
        c.execute("""
            INSERT INTO teacher_settings (user_id, subject, teacher_marks)
            VALUES (%s, %s, %s) ON CONFLICT (user_id, subject) DO UPDATE SET teacher_marks=EXCLUDED.teacher_marks
        """, (user_id, subject, new_val))
        conn.commit()
        conn.close()

        subjects = get_unique_subjects()
        context.user_data["subjects"] = subjects
        keyboard = []
        for i, subj in enumerate(subjects):
            marks = get_teacher_marks(user_id, subj)
            icon = "✅" if marks else "❌"
            short = subj[:35] + "…" if len(subj) > 35 else subj
            keyboard.append([InlineKeyboardButton(
                f"{icon} {short}", callback_data=f"tt|{i}"
            )])
        keyboard.append([InlineKeyboardButton("✔️ Готово", callback_data="cancel")])
        try:
            await query.edit_message_reply_markup(reply_markup=InlineKeyboardMarkup(keyboard))
        except Exception:
            pass  # Сообщение не изменилось — игнорируем

# ─────────────────────────────────────────────
# Авто-обновление + запуск
# ─────────────────────────────────────────────

async def auto_update_job(context: ContextTypes.DEFAULT_TYPE):
    try:
        update_schedule()
        logger.info("Авто-обновление расписания выполнено.")
    except Exception as e:
        logger.error(f"Авто-обновление ошибка: {e}")

def main():
    init_db()
    logger.info("Первоначальная загрузка расписания...")
    try:
        update_schedule()
    except Exception as e:
        logger.warning(f"Не удалось загрузить расписание при старте: {e}")

    app = Application.builder().token(BOT_TOKEN).build()

    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_start))
    app.add_handler(CommandHandler("today", cmd_today))
    app.add_handler(CommandHandler("schedule", cmd_schedule))
    app.add_handler(CommandHandler("miss", cmd_miss))
    app.add_handler(CommandHandler("stats", cmd_stats))
    app.add_handler(CommandHandler("teachers", cmd_teachers))
    app.add_handler(CommandHandler("update", cmd_update))
    app.add_handler(CommandHandler("reset_schedule", cmd_reset_schedule))
    app.add_handler(CallbackQueryHandler(handle_callback))

    # Проверяем обновления каждые 6 часов
    app.job_queue.run_repeating(auto_update_job, interval=21600, first=60)

    logger.info("Бот запущен!")
    app.run_polling()

if __name__ == "__main__":
    main()
