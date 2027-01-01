import os
import logging
import random
import sqlite3
import json
import asyncio
import urllib.request
import urllib.error
from io import BytesIO
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
from openpyxl import Workbook

from apscheduler.schedulers.asyncio import AsyncIOScheduler
from telegram import (Update, InlineKeyboardButton, InlineKeyboardMarkup, ReplyKeyboardMarkup, ReplyKeyboardRemove, KeyboardButton, BotCommand, WebAppInfo)
from telegram.ext import (
    Application, CommandHandler, MessageHandler, CallbackQueryHandler,
    ConversationHandler, ContextTypes, filters
)

# -------------------- إعدادات عامة --------------------
BOT_VERSION = "1.6.0"
BOT_OWNER = "سامير مبارك بن جغلولي"
BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMIN_IDS = {
    int(x.strip()) for x in os.getenv("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}
TIMEZONE = ZoneInfo("Asia/Riyadh")  # توقيت مكة
DB_PATH = os.getenv("DB_PATH", "course_organizer.sqlite3")
GOOGLE_SERVICE_ACCOUNT_JSON = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
GOOGLE_BRIDGE_URL = os.getenv("GOOGLE_BRIDGE_URL", "").strip()
BIRTH_YEAR_WEBAPP_URL = os.getenv("BIRTH_YEAR_WEBAPP_URL", "").strip()
GOOGLE_BRIDGE_SECRET = os.getenv("GOOGLE_BRIDGE_SECRET", "").strip()
GOOGLE_STUDENTS_SHEET_ID = os.getenv("GOOGLE_STUDENTS_SHEET_ID", "").strip()
GOOGLE_SUPERVISORS_SHEET_ID = os.getenv("GOOGLE_SUPERVISORS_SHEET_ID", "").strip()
GOOGLE_DRIVE_CERTIFICATES_FOLDER_ID = os.getenv("GOOGLE_DRIVE_CERTIFICATES_FOLDER_ID", "").strip()
WEEK_CHOICES = 13
WAITING_FOR_PROGRAM = 1
WAITING_FOR_ANNOUNCEMENT = 2
WAITING_FOR_COURSE_SECTION = 3
WAITING_FOR_COURSE_CONTENT = 4
WAITING_FOR_TOPIC_CHOICE = 5
WAITING_FOR_TOPIC_MESSAGE = 6
WAITING_FOR_TOPIC_CONFIRM = 7
WAITING_FOR_SCHEDULE_TOPIC = 8
WAITING_FOR_SCHEDULE_BODY = 9
WAITING_FOR_SCHEDULE_DATETIME = 10
WAITING_FOR_SCHEDULE_REPEAT = 11
WAITING_FOR_PDF_WEEK = 12
WAITING_FOR_PDF_DOCUMENT = 13
WAITING_FOR_COURSE_PLAN_PDF = 72
WAITING_FOR_EDIT_BODY = 14
WAITING_FOR_EDIT_DATETIME = 15
WAITING_FOR_EDIT_TOPIC = 16
WAITING_FOR_WEEKLY_PACKAGE_WEEK = 17
WAITING_FOR_WEEKLY_PACKAGE_ITEMS = 18
REG_FIRST_NAME = 30
REG_LAST_NAME = 31
REG_NATIONALITY = 32
REG_RESIDENCE = 33
REG_BIRTHPLACE = 34
REG_AGE = 35
REG_PHONE = 36
REG_STUDY_LEVEL = 37
REG_FARAID_LEVEL = 38
REG_PRIOR_STUDY = 39
REG_PRIOR_COURSES = 40
REG_ACADEMIC_NUMBER = 41
REG_SUPERVISOR_NAME = 42
REG_SUPERVISOR_NAME_TEXT = 43
REG_RESIDENCE_CITY = 44
REG_FATHER_NAME = 45
REG_BIRTH_YEAR = 46
REG_MOTHER_TONGUE = 47
REG_OTHER_LANGUAGES = 48
REG_OCCUPATION = 49
REG_DECLARATION = 63
REG_GENDER = 64
REG_TITLE = 65
REG_EDUCATION_STAGE = 66
REG_REVIEW = 67
REG_CERTIFICATE = 68
SUP_REG_PHONE = 50
SUP_REG_NAME = 51
SUP_REG_NATIONALITY = 54
SUP_REG_RESIDENCE_COUNTRY = 55
SUP_REG_RESIDENCE_CITY = 56
SUP_REG_SPECIALIZATION = 57
SUP_REG_DUTY = 52
SUP_REG_COMMITTEE = 53
SUP_REG_EXPERIENCE = 58
SUP_REG_GENDER = 59
SUP_REG_TITLE = 60
SUP_REG_ACADEMIC = 61
SUP_REG_FARAID = 62
WAITING_WEEKLY_PUBLISH_DAY = 70
WAITING_WEEKLY_PUBLISH_TIME = 71

logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
    level=logging.INFO
)
logger = logging.getLogger("course-organizer")


# -------------------- التعريف بالدورة والقوائم الفرعية --------------------
# نصوص أولية قابلة للتعديل لاحقاً بالمعلومات الحقيقية للدورة.
COURSE_SECTIONS = {
    "general": ("📖 التعريف العام بالدورة", "تُكتب هنا نبذة الدورة وأهدافها ومدتها وشروط المشاركة."),
    "presenter": ("🎙 مقدم الدورة", "يُكتب هنا اسم مقدم الدورة ونبذة مختصرة عنه."),
    "teachers": ("👨‍🏫 هيئة التدريس", "تُكتب هنا أسماء الأساتذة والمواد التي يقدمها كل أستاذ."),
    "admission": ("📋 شروط الالتحاق بالدورة", "تُكتب هنا شروط الالتحاق بالدورة وآلية التسجيل والقبول."),
    "scientific": ("🔬 اللجنة العلمية", "تُكتب هنا أسماء أعضاء اللجنة العلمية ومهامهم."),
    "management": ("🗂 إدارة الدورة", "تُكتب هنا أسماء إدارة الدورة ومهام كل عضو."),
    "supervision": ("👥 هيئة الإشراف", "تُكتب هنا أسماء المشرفين ومهامهم."),
    "exams": ("📝 لجنة الاختبارات", "تُكتب هنا أسماء أعضاء لجنة الاختبارات ومهامهم."),
    "committees": ("🏛 اللجان الأخرى", "تُكتب هنا أسماء اللجان الأخرى ومهام كل لجنة."),
    "general_schedule": ("🗓 جدول الدورة العام", "يُكتب هنا الجدول العام للدورة ومراحلها ومواعيدها الرئيسية."),
}


def course_menu():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📖 التعريف العام", callback_data="course:general"),
         InlineKeyboardButton("🎙 مقدم الدورة", callback_data="course:presenter")],
        [InlineKeyboardButton("👨‍🏫 هيئة التدريس", callback_data="course:teachers"),
         InlineKeyboardButton("📋 شروط الالتحاق بالدورة", callback_data="course:admission")],
        [InlineKeyboardButton("🔬 اللجنة العلمية", callback_data="course:scientific"),
         InlineKeyboardButton("📝 لجنة الاختبارات", callback_data="course:exams")],
        [InlineKeyboardButton("🗂 إدارة الدورة", callback_data="course:management"),
         InlineKeyboardButton("👥 هيئة الإشراف", callback_data="course:supervision")],
        [InlineKeyboardButton("🏛 اللجان الأخرى", callback_data="course:committees")],
        [InlineKeyboardButton("📄 خطة الدورة (PDF)", callback_data="course:plan_pdf")],
        [InlineKeyboardButton("🔙 القائمة الرئيسية", callback_data="course:home")],
    ])


def course_back_menu():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📚 العودة إلى أقسام التعريف", callback_data="course:menu")],
        [InlineKeyboardButton("🏠 القائمة الرئيسية", callback_data="course:home")],
    ])


async def show_course_about(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(
        "ℹ️ اختر القسم الذي تريد الاطلاع عليه:",
        reply_markup=course_menu()
    )


async def course_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    action = query.data

    if action == "course:menu":
        await query.edit_message_text("ℹ️ اختر القسم المطلوب:", reply_markup=course_menu())
    elif action == "course:home":
        await query.edit_message_text("🏠 عدت إلى القائمة الرئيسية. استخدم الأزرار الموجودة أسفل الشاشة.")
    elif action == "course:plan_pdf":
        with db() as con:
            plan = con.execute("SELECT file_id,file_name FROM course_plan_pdf WHERE id=1").fetchone()
        if not plan:
            await query.edit_message_text(
                "📄 خطة الدورة\n\nلم تُرفع خطة الدورة بصيغة PDF بعد. يرجى مراجعة إدارة الدورة.",
                reply_markup=course_back_menu()
            )
        else:
            await query.edit_message_text("📄 خطة الدورة بصيغة PDF، تفضل الملف:", reply_markup=course_back_menu())
            try:
                await context.bot.send_document(
                    chat_id=query.message.chat_id, document=plan["file_id"],
                    filename=plan["file_name"] or "خطة الدورة.pdf", caption="📄 خطة الدورة"
                )
            except Exception:
                logger.exception("تعذر إرسال ملف خطة الدورة")
                await context.bot.send_message(query.message.chat_id, "تعذر إرسال ملف خطة الدورة حالياً. أبلغ الإدارة لإعادة رفع الملف.")
    else:
        key = action.split(":", 1)[1]
        section = COURSE_SECTIONS.get(key)
        if section:
            title, default_content = section
            # استرجاع النص الذي أدخله المدير من قاعدة البيانات؛
            # لا نعرض النص الافتراضي إلا إذا لم تُحفظ معلومات لهذا القسم.
            content = get_setting(f"course_section_{key}", "").strip()
            if not content:
                content = "لم تُضف معلومات هذا القسم بعد."
            with db() as con:
                items = con.execute(
                    "SELECT * FROM course_section_items WHERE section_key=? ORDER BY sequence_no",
                    (key,)
                ).fetchall()
            await query.edit_message_text(
                f"{title}\n\n" + ("المحتوى المرفق أدناه:" if items else content),
                reply_markup=course_back_menu()
            )
            for item in items:
                try:
                    if item["item_type"] == "text":
                        await context.bot.send_message(query.message.chat_id, item["text_content"][:4096])
                    elif item["item_type"] == "photo":
                        await context.bot.send_photo(query.message.chat_id, item["file_id"], caption=item["caption"][:1024] or None)
                    elif item["item_type"] == "document":
                        await context.bot.send_document(query.message.chat_id, item["file_id"], caption=item["caption"][:1024] or None)
                    elif item["item_type"] == "video":
                        await context.bot.send_video(query.message.chat_id, item["file_id"], caption=item["caption"][:1024] or None)
                    elif item["item_type"] == "audio":
                        await context.bot.send_audio(query.message.chat_id, item["file_id"], caption=item["caption"][:1024] or None)
                    elif item["item_type"] == "animation":
                        await context.bot.send_animation(query.message.chat_id, item["file_id"], caption=item["caption"][:1024] or None)
                    elif item["item_type"] == "voice":
                        await context.bot.send_voice(query.message.chat_id, item["file_id"], caption=item["caption"][:1024] or None)
                except Exception:
                    logger.exception("تعذر عرض عنصر من قسم الدورة %s", key)



def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with db() as con:
        con.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS programs (
                week INTEGER PRIMARY KEY,
                content TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS sent_log (
                task_key TEXT PRIMARY KEY,
                sent_at TEXT NOT NULL
            )
        """)
        # جدول مستقل لسجل العمليات؛ لا يمس الجداول والبيانات السابقة.
        con.execute("""
            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                event_type TEXT NOT NULL,
                status TEXT NOT NULL,
                details TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS staff_roles (
                user_id INTEGER NOT NULL,
                role TEXT NOT NULL,
                granted_by INTEGER,
                created_at TEXT NOT NULL,
                PRIMARY KEY(user_id, role)
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS entity_change_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                entity_type TEXT NOT NULL,
                entity_id INTEGER NOT NULL,
                action TEXT NOT NULL,
                actor_id INTEGER,
                details TEXT DEFAULT '',
                created_at TEXT NOT NULL
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS scheduled_messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                topic_key TEXT NOT NULL,
                body TEXT NOT NULL,
                run_at TEXT NOT NULL,
                repeat_type TEXT NOT NULL DEFAULT 'once',
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS weekly_pdfs (
                week INTEGER PRIMARY KEY,
                file_id TEXT NOT NULL,
                file_name TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)
        con.executescript("""
        CREATE TABLE IF NOT EXISTS weekly_packages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            week INTEGER NOT NULL,
            status TEXT NOT NULL DEFAULT 'draft',
            created_by INTEGER NOT NULL,
            created_at TEXT NOT NULL,
            completed_at TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_weekly_packages_week_status ON weekly_packages(week,status,id);
        CREATE TABLE IF NOT EXISTS weekly_package_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            package_id INTEGER NOT NULL,
            sequence_no INTEGER NOT NULL,
            item_type TEXT NOT NULL,
            text_content TEXT DEFAULT '',
            file_id TEXT DEFAULT '',
            file_name TEXT DEFAULT '',
            mime_type TEXT DEFAULT '',
            caption TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS course_section_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            section_key TEXT NOT NULL,
            sequence_no INTEGER NOT NULL,
            item_type TEXT NOT NULL,
            text_content TEXT DEFAULT '',
            file_id TEXT DEFAULT '',
            file_name TEXT DEFAULT '',
            mime_type TEXT DEFAULT '',
            caption TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );
        CREATE INDEX IF NOT EXISTS idx_course_section_items_key_seq ON course_section_items(section_key,sequence_no);
        CREATE TABLE IF NOT EXISTS course_plan_pdf (
            id INTEGER PRIMARY KEY CHECK (id=1),
            file_id TEXT NOT NULL,
            file_name TEXT NOT NULL DEFAULT 'خطة الدورة.pdf',
            mime_type TEXT DEFAULT 'application/pdf',
            updated_at TEXT NOT NULL,
            updated_by INTEGER
        );
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS scheduled_message_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                schedule_id INTEGER NOT NULL,
                status TEXT NOT NULL,
                details TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS scheduled_message_runs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                schedule_id INTEGER NOT NULL,
                occurrence_key TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'sending',
                details TEXT NOT NULL DEFAULT '',
                started_at TEXT NOT NULL,
                finished_at TEXT,
                UNIQUE(schedule_id, occurrence_key)
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS scheduled_message_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                schedule_id INTEGER NOT NULL,
                sequence_no INTEGER NOT NULL,
                item_type TEXT NOT NULL,
                text_content TEXT DEFAULT '',
                file_id TEXT DEFAULT '',
                file_name TEXT DEFAULT '',
                mime_type TEXT DEFAULT '',
                caption TEXT DEFAULT '',
                created_at TEXT NOT NULL
            )
        """)
        con.execute("CREATE INDEX IF NOT EXISTS idx_scheduled_message_items_schedule ON scheduled_message_items(schedule_id,sequence_no)")
        # Migration-safe pause state for existing scheduled messages.
        cols = {r[1] for r in con.execute("PRAGMA table_info(scheduled_messages)").fetchall()}
        if "paused" not in cols:
            con.execute("ALTER TABLE scheduled_messages ADD COLUMN paused INTEGER NOT NULL DEFAULT 0")


        # إضافات الإصدار الشامل: طلاب، مشرفون، حضور، اختبارات وتسليمات.
        con.executescript("""
        CREATE TABLE IF NOT EXISTS students (
            telegram_id INTEGER PRIMARY KEY, full_name TEXT NOT NULL,
            phone TEXT DEFAULT '', username TEXT DEFAULT '', active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS supervisors (
            telegram_id INTEGER PRIMARY KEY, full_name TEXT NOT NULL,
            active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS student_supervisors (
            student_id INTEGER PRIMARY KEY, supervisor_id INTEGER NOT NULL,
            assigned_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS attendance_sessions (
            id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL,
            started_at TEXT NOT NULL, ended_at TEXT, active INTEGER NOT NULL DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS attendance_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT, session_id INTEGER NOT NULL,
            student_id INTEGER NOT NULL, checked_at TEXT NOT NULL,
            UNIQUE(session_id, student_id)
        );
        CREATE TABLE IF NOT EXISTS exams (
            id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL,
            deadline TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS submissions (
            id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER NOT NULL,
            student_id INTEGER NOT NULL, file_id TEXT NOT NULL, file_name TEXT NOT NULL,
            submitted_at TEXT NOT NULL, late INTEGER NOT NULL DEFAULT 0,
            UNIQUE(exam_id, student_id)
        );
        CREATE TABLE IF NOT EXISTS backup_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT, file_name TEXT NOT NULL,
            created_at TEXT NOT NULL, status TEXT NOT NULL
        );
        """)
        # حقول نموذج التسجيل التفصيلي؛ تضاف دون المساس بالسجلات القديمة.
        student_cols = {r[1] for r in con.execute("PRAGMA table_info(students)").fetchall()}
        student_fields = {
            "first_name": "TEXT DEFAULT ''", "father_name": "TEXT DEFAULT ''", "last_name": "TEXT DEFAULT ''",
            "birth_year": "INTEGER", "mother_tongue": "TEXT DEFAULT ''", "other_languages": "TEXT DEFAULT ''",
            "occupation": "TEXT DEFAULT ''", "declaration": "TEXT DEFAULT ''",
            "nationality": "TEXT DEFAULT ''", "residence_country": "TEXT DEFAULT ''",
            "residence_city": "TEXT DEFAULT ''", "birth_place": "TEXT DEFAULT ''", "age": "INTEGER",
            "study_level": "TEXT DEFAULT ''", "education_stage": "TEXT DEFAULT ''",
            "gender": "TEXT DEFAULT ''", "title": "TEXT DEFAULT ''",
            "registration_no": "TEXT DEFAULT ''",
            "sheet_sync_status": "TEXT DEFAULT 'pending'", "sheet_synced_at": "TEXT DEFAULT ''",
            "faraid_level": "TEXT DEFAULT ''",
            "studied_faraid": "TEXT DEFAULT ''", "faraid_courses": "TEXT DEFAULT ''",
            "academic_number": "TEXT DEFAULT ''", "supervisor_name": "TEXT DEFAULT ''",
            "registration_status": "TEXT NOT NULL DEFAULT 'pending'"
        }
        for field, sql_type in student_fields.items():
            if field not in student_cols:
                con.execute(f"ALTER TABLE students ADD COLUMN {field} {sql_type}")
        # Give legacy and new students stable sequential registration numbers.
        existing_numbers = con.execute("SELECT telegram_id FROM students WHERE COALESCE(registration_no,'')='' ORDER BY created_at,telegram_id").fetchall()
        current_max = con.execute("SELECT COALESCE(MAX(CAST(SUBSTR(registration_no,5) AS INTEGER)),0) FROM students WHERE registration_no LIKE 'STU-%'").fetchone()[0]
        for offset, student_row in enumerate(existing_numbers, 1):
            con.execute("UPDATE students SET registration_no=? WHERE telegram_id=?", (f"STU-{current_max + offset:05d}", student_row[0]))
        con.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_students_registration_no ON students(registration_no)")
        # Preserve legacy active students as approved; new applications are inserted inactive/pending.
        con.execute("UPDATE students SET registration_status='approved' WHERE active=1 AND registration_status='pending'")
        attendance_cols = {r[1] for r in con.execute("PRAGMA table_info(attendance_records)").fetchall()}
        if "left_at" not in attendance_cols:
            con.execute("ALTER TABLE attendance_records ADD COLUMN left_at TEXT")
        # بيانات إضافية للمشرفين واحتساب خصومات التأخير؛ إضافات آمنة للنسخ السابقة.
        supervisor_cols = {r[1] for r in con.execute("PRAGMA table_info(supervisors)").fetchall()}
        for name, sql_type in (("duty", "TEXT DEFAULT ''"), ("committee", "TEXT DEFAULT ''"),
                               ("phone", "TEXT DEFAULT ''"), ("username", "TEXT DEFAULT ''"),
                               ("nationality", "TEXT DEFAULT ''"), ("residence_country", "TEXT DEFAULT ''"),
                               ("residence_city", "TEXT DEFAULT ''"), ("specialization", "TEXT DEFAULT ''"),
                               ("experience", "TEXT DEFAULT ''"), ("gender", "TEXT DEFAULT ''"),
                               ("title", "TEXT DEFAULT ''"), ("academic_qualification", "TEXT DEFAULT ''"),
                               ("faraid_qualification", "TEXT DEFAULT ''"),
                               ("sheet_sync_status", "TEXT DEFAULT 'pending'"),
                               ("sheet_synced_at", "TEXT DEFAULT ''")):
            if name not in supervisor_cols:
                con.execute(f"ALTER TABLE supervisors ADD COLUMN {name} {sql_type}")
        supervisor_cols = {r[1] for r in con.execute("PRAGMA table_info(supervisors)").fetchall()}
        if "registration_status" not in supervisor_cols:
            con.execute("ALTER TABLE supervisors ADD COLUMN registration_status TEXT NOT NULL DEFAULT 'approved'")
        # مستندات الطالب ومسودات التسجيل: إضافات آمنة لا تمس السجلات القديمة.
        con.executescript("""
        CREATE TABLE IF NOT EXISTS student_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL,
            document_type TEXT NOT NULL DEFAULT 'faraid_license', file_kind TEXT NOT NULL,
            telegram_file_id TEXT NOT NULL, file_unique_id TEXT DEFAULT '', file_name TEXT DEFAULT '',
            file_size INTEGER DEFAULT 0, drive_file_id TEXT DEFAULT '', drive_web_view_link TEXT DEFAULT '',
            review_status TEXT NOT NULL DEFAULT 'pending', uploaded_at TEXT NOT NULL,
            UNIQUE(student_id, document_type)
        );
        CREATE TABLE IF NOT EXISTS registration_drafts (
            telegram_id INTEGER NOT NULL, form_type TEXT NOT NULL, data_json TEXT NOT NULL,
            current_step TEXT NOT NULL, updated_at TEXT NOT NULL,
            PRIMARY KEY(telegram_id, form_type)
        );
        CREATE INDEX IF NOT EXISTS idx_student_documents_student ON student_documents(student_id);
        """)
        student_cols = {r[1] for r in con.execute("PRAGMA table_info(students)").fetchall()}
        for name, sql_type in (("bahuti_course_no", "TEXT DEFAULT ''"), ("certificate_status", "TEXT DEFAULT 'not_provided'")):
            if name not in student_cols:
                con.execute(f"ALTER TABLE students ADD COLUMN {name} {sql_type}")
        exam_cols = {r[1] for r in con.execute("PRAGMA table_info(exams)").fetchall()}
        if "max_score" not in exam_cols:
            con.execute("ALTER TABLE exams ADD COLUMN max_score REAL NOT NULL DEFAULT 100")
        submission_cols = {r[1] for r in con.execute("PRAGMA table_info(submissions)").fetchall()}
        for name, sql_type in (("late_minutes", "INTEGER NOT NULL DEFAULT 0"),
                               ("late_hours", "INTEGER NOT NULL DEFAULT 0"),
                               ("penalty_points", "REAL NOT NULL DEFAULT 0"),
                               ("base_score", "REAL NOT NULL DEFAULT 100"),
                               ("final_score", "REAL NOT NULL DEFAULT 100")):
            if name not in submission_cols:
                con.execute(f"ALTER TABLE submissions ADD COLUMN {name} {sql_type}")
        # مجموعات الطلاب ومراجع الحلول: ترحيل آمن لا يمس البيانات السابقة.
        con.executescript("""
        CREATE TABLE IF NOT EXISTS student_groups (
            student_id INTEGER PRIMARY KEY, group_no TEXT NOT NULL,
            assigned_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS course_groups (
            group_no TEXT PRIMARY KEY, supervisor_id INTEGER,
            reviewer_id INTEGER, updated_at TEXT NOT NULL
        );
        """)
        submission_cols = {r[1] for r in con.execute("PRAGMA table_info(submissions)").fetchall()}
        for name, sql_type in (("review_score", "REAL"), ("review_notes", "TEXT DEFAULT ''"),
                               ("reviewed_by", "INTEGER"), ("reviewed_at", "TEXT")):
            if name not in submission_cols:
                con.execute(f"ALTER TABLE submissions ADD COLUMN {name} {sql_type}")
        # بوابة الطالب وطلبات الاعتذار والتظلم وسجل الإنجاز العلمي.
        con.executescript("""
        CREATE TABLE IF NOT EXISTS student_requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL,
            request_type TEXT NOT NULL, subject TEXT NOT NULL, details TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'pending', decision TEXT DEFAULT '',
            decided_by INTEGER, created_at TEXT NOT NULL, decided_at TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_student_requests_status ON student_requests(status,created_at);
        CREATE TABLE IF NOT EXISTS student_progress (
            id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL,
            week_no INTEGER NOT NULL, subject TEXT NOT NULL, note TEXT NOT NULL,
            recorded_by INTEGER NOT NULL, created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS lecture_schedule (
            id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, lecturer TEXT DEFAULT '',
            starts_at TEXT NOT NULL, zoom_url TEXT DEFAULT '', notes TEXT DEFAULT '',
            created_by INTEGER NOT NULL, created_at TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS question_bank (
            id INTEGER PRIMARY KEY AUTOINCREMENT, topic TEXT NOT NULL, difficulty TEXT DEFAULT 'متوسط',
            question TEXT NOT NULL, answer TEXT DEFAULT '', created_by INTEGER NOT NULL,
            created_at TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1
        );
        CREATE TABLE IF NOT EXISTS certificates (
            id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL,
            serial TEXT NOT NULL UNIQUE, certificate_type TEXT NOT NULL, issued_at TEXT NOT NULL,
            issued_by INTEGER NOT NULL, notes TEXT DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS bot_health_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT, event TEXT NOT NULL, details TEXT DEFAULT '',
            created_at TEXT NOT NULL
        );
        """)
        # المرحلة الثالثة: سجل الإجازات العلمية وحالة صلاحية الشهادات.
        con.execute("""CREATE TABLE IF NOT EXISTS scientific_licenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT, student_id INTEGER NOT NULL,
            grantor TEXT NOT NULL, license_type TEXT NOT NULL, issued_at TEXT NOT NULL,
            details TEXT DEFAULT '', recorded_by INTEGER NOT NULL, created_at TEXT NOT NULL
        )""")
        # ترحيل آمن لقواعد البيانات القديمة؛ لا يحذف أو يستبدل أي بيانات.
        certificate_columns = {r[1] for r in con.execute("PRAGMA table_info(certificates)").fetchall()}
        if "revoked_at" not in certificate_columns:
            con.execute("ALTER TABLE certificates ADD COLUMN revoked_at TEXT DEFAULT NULL")
        if "revoked_by" not in certificate_columns:
            con.execute("ALTER TABLE certificates ADD COLUMN revoked_by INTEGER DEFAULT NULL")
        if "revocation_reason" not in certificate_columns:
            con.execute("ALTER TABLE certificates ADD COLUMN revocation_reason TEXT DEFAULT ''")

        # ترحيل التسليمات القديمة: لا نعيد خصمها تلقائياً دون إعادة حساب مدة التأخير.


def log_event(event_type, status, details):
    try:
        with db() as con:
            con.execute(
                "INSERT INTO audit_log(event_type,status,details,created_at) VALUES(?,?,?,?)",
                (event_type, status, str(details)[:1500], datetime.now(TIMEZONE).isoformat())
            )
    except Exception:
        logger.exception("تعذر حفظ سجل العملية")


def log_entity_change(entity_type, entity_id, action, actor_id=None, details=""):
    with db() as con:
        con.execute("INSERT INTO entity_change_log(entity_type,entity_id,action,actor_id,details,created_at) VALUES(?,?,?,?,?,?)",
                    (entity_type,int(entity_id),action,actor_id,str(details),datetime.now(TIMEZONE).isoformat()))


def get_setting(key, default=None):
    with db() as con:
        row = con.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return row["value"] if row else default


def set_setting(key, value):
    with db() as con:
        con.execute(
            "INSERT INTO settings(key,value) VALUES(?,?) "
            "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (key, str(value))
        )


def is_admin(user_id):
    return user_id in ADMIN_IDS


def course_week(today=None):
    """رقم الأسبوع بحسب تاريخ البداية المحفوظ، من 1 إلى 13."""
    start_text = get_setting("course_start_date")
    if not start_text:
        return None
    try:
        start = date.fromisoformat(start_text)
    except ValueError:
        return None
    today = today or datetime.now(TIMEZONE).date()
    week = ((today - start).days // 7) + 1
    return week if 1 <= week <= WEEK_CHOICES else None


def task_already_sent(task_key):
    with db() as con:
        return con.execute(
            "SELECT 1 FROM sent_log WHERE task_key=?", (task_key,)
        ).fetchone() is not None


def mark_task_sent(task_key):
    with db() as con:
        con.execute(
            "INSERT OR IGNORE INTO sent_log(task_key,sent_at) VALUES(?,?)",
            (task_key, datetime.now(TIMEZONE).isoformat())
        )


# مفاتيح المواضيع في مجموعة تيليجرام. ينفذ المدير /settopic KEY داخل كل موضوع مرة واحدة.
TOPIC_LABELS = {
    "solutions": "📥 تسليم الاختبارات",
    "exams": "✅ الاختبارات وحلولها",
    "weekly": "📅 البرنامج الأسبوعي",
    "general": "العامة",
    "motivation": "🗣️ كلمات تحفيزية",
    "lectures": "🎙️ الدروس المباشرة والتسجيل",
    "archive": "📚 أرشيف التسجيلات والمراجع",
    "guidance": "📝 منبر التوجيهات والتعميمات",
    "discussions": "⁉️ الاستفسارات والنقاشات",
    "announcements": "📢 الإعلانات والتنبيهات",
    "interaction": "🧠 العصف الذهني والتفاعل",
    "certificates": "✍️ الشهادات والإجازات",
}
TOPIC_ALIASES = {
    "announcements": "announcements", "announcement": "announcements", "ads": "announcements",
    "weekly": "weekly", "program": "weekly", "schedule": "weekly",
    "exams": "exams", "exam": "exams",
    "solutions": "solutions", "solution": "solutions", "answers": "solutions",
    "lectures": "lectures", "lecture": "lectures", "lessons": "lectures",
    "motivation": "motivation", "course_info": "general", "info": "general",
    "discussions": "discussions", "discussion": "discussions", "questions": "discussions",
    "general": "general", "archive": "archive", "guidance": "guidance",
    "interaction": "interaction", "certificates": "certificates",
}


def current_group_id():
    value = get_setting("group_id")
    return int(value) if value else None


def current_topic_id(topic_key):
    value = get_setting(f"topic_{topic_key}")
    return int(value) if value else None


async def send_group(context: ContextTypes.DEFAULT_TYPE, text: str,
                     event_type="إعلان", details=None, topic_key="announcements"):
    chat_id = current_group_id()
    description = details or (text[:180].replace("\n", " "))
    if not chat_id:
        logger.warning("لم يتم تحديد مجموعة الدورة بعد.")
        log_event(event_type, "فشل", "لم يتم ربط مجموعة الدورة")
        return False
    thread_id = current_topic_id(topic_key) if topic_key else None
    if topic_key and not thread_id:
        label = TOPIC_LABELS.get(topic_key, topic_key)
        logger.warning("لم يتم ربط موضوع: %s", label)
        log_event(event_type, "فشل", f"لم يتم ربط موضوع {label}; استخدم /settopic {topic_key} داخله")
        return False
    saved_topic_group = get_setting(f"topic_group_{topic_key}") if topic_key else None
    if topic_key and saved_topic_group and int(saved_topic_group) != chat_id:
        log_event(event_type, "فشل", f"موضوع {TOPIC_LABELS.get(topic_key, topic_key)} مربوط بمجموعة أخرى")
        return False
    try:
        kwargs = {"chat_id": chat_id, "text": text, "disable_web_page_preview": True}
        if thread_id:
            kwargs["message_thread_id"] = thread_id
        await context.bot.send_message(**kwargs)
        log_event(event_type, "نجاح", f"{TOPIC_LABELS.get(topic_key, 'المجموعة')}: {description}")
        return True
    except Exception as exc:
        logger.exception("تعذر إرسال %s", event_type)
        log_event(event_type, "خطأ", f"{description} | {type(exc).__name__}: {exc}")
        raise


async def send_group_content_items(context, items, event_type="محتوى", details="محتوى متعدد الوسائط", topic_key="announcements"):
    """Send an ordered sequence of text, images and files to one configured topic."""
    chat_id = current_group_id()
    thread_id = current_topic_id(topic_key) if topic_key else None
    if not chat_id:
        log_event(event_type, "فشل", "لم يتم ربط مجموعة الدورة")
        return False
    if topic_key and not thread_id:
        log_event(event_type, "فشل", f"لم يتم ربط موضوع {TOPIC_LABELS.get(topic_key, topic_key)}")
        return False
    sent_count = 0
    for item in items:
        kind = item.get("item_type")
        if kind == "text":
            await send_group(context, item.get("text_content", ""), event_type, details, topic_key)
            sent_count += 1
            continue
        kwargs = {"chat_id": chat_id}
        if thread_id:
            kwargs["message_thread_id"] = thread_id
        file_id = item.get("file_id")
        caption = (item.get("caption") or "")[:1024] or None
        if kind == "photo":
            await context.bot.send_photo(photo=file_id, caption=caption, **kwargs)
        elif kind == "document":
            await context.bot.send_document(document=file_id, caption=caption, **kwargs)
        elif kind == "video":
            await context.bot.send_video(video=file_id, caption=caption, **kwargs)
        elif kind == "audio":
            await context.bot.send_audio(audio=file_id, caption=caption, **kwargs)
        elif kind == "animation":
            await context.bot.send_animation(animation=file_id, caption=caption, **kwargs)
        elif kind == "voice":
            await context.bot.send_voice(voice=file_id, caption=caption, **kwargs)
        else:
            continue
        sent_count += 1
    log_event(event_type, "نجاح", f"{TOPIC_LABELS.get(topic_key, topic_key)} | {sent_count} عنصر | {details}")
    return sent_count > 0


def _collect_admin_content_item(msg):
    if msg.text:
        return {"item_type": "text", "text_content": msg.text}
    if msg.photo:
        return {"item_type": "photo", "file_id": msg.photo[-1].file_id, "caption": msg.caption or ""}
    if msg.document:
        return {"item_type": "document", "file_id": msg.document.file_id,
                "file_name": msg.document.file_name or "ملف", "mime_type": msg.document.mime_type or "",
                "caption": msg.caption or ""}
    if msg.video:
        return {"item_type": "video", "file_id": msg.video.file_id, "caption": msg.caption or ""}
    if msg.audio:
        return {"item_type": "audio", "file_id": msg.audio.file_id, "caption": msg.caption or ""}
    if msg.animation:
        return {"item_type": "animation", "file_id": msg.animation.file_id, "caption": msg.caption or ""}
    if msg.voice:
        return {"item_type": "voice", "file_id": msg.voice.file_id, "caption": msg.caption or ""}
    return None


async def settopic(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user, chat, message = update.effective_user, update.effective_chat, update.effective_message
    if not user or not is_admin(user.id):
        await message.reply_text("هذا الأمر متاح لمدير البوت فقط.")
        return
    if not chat or chat.type not in ("group", "supergroup"):
        await message.reply_text("أرسل الأمر من داخل موضوع المجموعة المراد ربطه.")
        return
    if not context.args:
        keys = "\n".join(f"• {key} — {label}" for key, label in TOPIC_LABELS.items())
        await message.reply_text("استخدم /settopic KEY داخل الموضوع نفسه. المفاتيح المتاحة:\n" + keys)
        return
    key = TOPIC_ALIASES.get(context.args[0].lower())
    if not key:
        await message.reply_text("المفتاح غير معروف. استخدم /settopic لعرض المفاتيح المتاحة.")
        return
    if not message.message_thread_id:
        await message.reply_text("لم أتعرف على رقم موضوع. أرسل الأمر داخل موضوع فرعي (Topic)، وليس في General.")
        return
    linked_group = current_group_id()
    if linked_group and linked_group != chat.id:
        await message.reply_text("هذه ليست مجموعة الدورة المرتبطة. نفّذ /setgroup أولاً في مجموعة الدورة.")
        return
    if not linked_group:
        set_setting("group_id", chat.id)
    set_setting(f"topic_{key}", message.message_thread_id)
    set_setting(f"topic_group_{key}", chat.id)
    log_event("ربط موضوع", "نجاح", f"{TOPIC_LABELS[key]} = {message.message_thread_id}")
    await message.reply_text(f"✅ تم ربط موضوع «{TOPIC_LABELS[key]}» بنجاح.\nسيُرسل البوت الرسائل الخاصة بهذا القسم هنا.")


async def topics_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return
    lines = ["🧵 حالة ربط مواضيع مجموعة الدورة:"]
    for key, label in TOPIC_LABELS.items():
        thread_id = current_topic_id(key)
        lines.append(f"{'✅' if thread_id else '❌'} {label}: {thread_id or 'غير مربوط'}")
    await update.effective_message.reply_text("\n".join(lines))


def make_topic_sender(topic_key, label):
    async def topic_sender(update: Update, context: ContextTypes.DEFAULT_TYPE):
        if not is_admin(update.effective_user.id):
            return
        body = " ".join(context.args).strip()
        if not body:
            await update.effective_message.reply_text(f"استخدم الأمر ثم اكتب الرسالة. مثال: /{update.effective_message.text.split()[0][1:]} نص الرسالة")
            return
        try:
            ok = await send_group(context, body, label, f"إرسال يدوي إلى {label}", topic_key)
        except Exception:
            await update.effective_message.reply_text("تعذر الإرسال. تحقق من صلاحيات البوت وربط الموضوع.")
            return
        await update.effective_message.reply_text("✅ تم الإرسال إلى الموضوع المحدد." if ok else f"لم يُربط موضوع {label}. أرسل /settopic {topic_key} داخله.")
    return topic_sender


async def send_once(context, task_key, text):
    if task_already_sent(task_key):
        return
    if task_key.startswith("weekly_program"):
        event_type = "برنامج أسبوعي"
    elif task_key.startswith("motivation"):
        event_type = "رسالة تحفيزية"
    else:
        event_type = "تنبيه مجدول"
    topic_key = ("weekly" if task_key.startswith("weekly_program") else
                 "motivation" if task_key.startswith("motivation") else
                 "lectures" if task_key.startswith("zoom") else
                 "exams" if task_key.startswith(("exam_", "exam1_", "exam2_", "exam3_")) else "solutions")
    sent = await send_group(context, text, event_type, task_key, topic_key)
    if sent:
        mark_task_sent(task_key)


MOTIVATIONAL_MESSAGES = [
    "🌱 لا تستصغر خطوة تخطوها في طلب العلم؛ فالمواظبة تصنع الإنجاز. واصل، فثمرة الصبر عظيمة.",
    "📚 العلم يحتاج إلى صبر ومراجعة، ومن لازم الباب فُتح له. اجعل لك اليوم نصيباً ثابتاً من التعلم.",
    "✨ أخلص نيتك، ونظّم وقتك، ولا تؤجل عمل اليوم إلى الغد. خطوات صغيرة متتابعة تصنع فرقاً كبيراً.",
    "🌿 من بركة العلم العمل به وتعليمه. اجعل تعلمك اليوم لبنة في بناء نافع لك ولغيرك.",
    "💡 لا تقارن بدايتك بنهاية الآخرين؛ قارن تقدمك اليوم بما كنت عليه بالأمس.",
    "🤲 سل الله الفهم والتوفيق، ثم خذ بالأسباب، واثبت على المراجعة؛ فالتوفيق يجتمع مع الاجتهاد.",
    "🏆 النجاح ليس في كثرة البداية، بل في صدق الاستمرار. أكمل طريقك ولا تنقطع.",
    "📖 خصص وقتاً للمراجعة، فالعلم صيد والكتابة قيده، والتكرار يعين على تثبيته.",
    "🌟 كل مسألة تفهمها اليوم تقربك خطوة من الإتقان. لا تستعجل الثمرة.",
    "🕊️ اجعل طلب العلم عبادة، واستحضر نفعه، تجد في الطريق عوناً وبركة بإذن الله.",
    "📝 دوّن الفوائد، واسأل عما أشكل، وراجع ما تعلمت؛ فهذه مفاتيح الرسوخ.",
    "🌼 ربما كان درس اليوم صعباً، لكنه سيكون غداً أساساً لفهم مسائل أعظم. اصبر وتدرج.",
    "⏳ الوقت رأس مال الطالب؛ أحسن توزيعه، وابدأ بالأهم، ولا تترك التراكم يثقل عليك.",
    "📚 اقرأ بفهم، وراجع بتأنٍّ، وطبّق ما تعلمت؛ فالمعرفة تقوى بالممارسة.",
    "💪 لا تجعل التعثر سبباً للتوقف؛ صحح خطأك، واستفد منه، ثم تابع المسير.",
    "🌱 القليل الدائم خير من الكثير المنقطع. حافظ على وردك العلمي ولو كان يسيراً.",
    "🔎 إذا أشكلت مسألة فابحث عنها واسأل، فالسؤال مفتاح التعلم وليس نقصاً فيه.",
    "🤍 جدّد نيتك، واستعن بالله، واجعل همتك أعلى من العوائق.",
    "📌 رتّب مهامك لهذا اليوم، وأنجز أول خطوة الآن؛ فالبدايات العملية تزيل التردد.",
    "🌟 العلم يرفع صاحبه إذا صاحبه إخلاص وأدب وعمل. زادكم الله علماً وعملاً.",
    "🧠 الفهم يحتاج إلى هدوء وتركيز؛ أبعد المشتتات، وأعط المسألة حقها من النظر.",
    "🌿 لا تؤخر مراجعة الدرس حتى يطول العهد به؛ راجع اليوم ولو دقائق.",
    "📖 احرص على إتقان الأصول، فإن البناء المتين يبدأ من أساس صحيح.",
    "🤝 تعاونوا على الفهم والتذكير، فالمذاكرة مع الرفاق تعين على تثبيت العلم.",
    "🏅 اجعل لكل أسبوع هدفاً واضحاً، واحتفل بإنجازه، ثم انتقل إلى الهدف التالي.",
    "☀️ يوم جديد وفرصة جديدة للتعلم. ابدأ باسم الله، وابذل وسعك، واترك النتائج على الله.",
    "🧭 وضوح الهدف يعين على الثبات؛ تذكر لماذا بدأت، وجدّد عزيمتك.",
    "✍️ اكتب خلاصة ما تعلمته بأسلوبك؛ فالتلخيص يكشف مواضع الفهم ويثبت المعلومات.",
    "🌸 أحسن الظن بالله، ولا تيأس من صعوبة الطريق؛ مع الصبر والتدرج تتيسر الأمور.",
    "🎓 أنتم في رحلة علمية مباركة؛ نسأل الله أن يفتح عليكم، وينفع بكم، ويجعل هذا العلم حجة لكم."
]


def active_week_or_none():
    return course_week(datetime.now(TIMEZONE).date())


# -------------------- أوامر الطلاب والمدير --------------------
def main_menu_markup(user_id=None):
    keyboard = [
        [KeyboardButton("📚 المقرر الأسبوعي الحالي"), KeyboardButton("📅 جدول الدورة")],
        [KeyboardButton("ℹ️ التعريف بالدورة"), KeyboardButton("💬 الاستفسارات والنقاشات")],
        [KeyboardButton("📝 التسجيل في الدورة"), KeyboardButton("👥 تسجيل المشرف")],
        [KeyboardButton("📝 تسليم الحل"), KeyboardButton("✅ تسجيل الحضور")],
        [KeyboardButton("🗂 ملفي الدراسي"), KeyboardButton("📨 طلب اعتذار/تظلم")],
        [KeyboardButton("❓ المساعدة")],
    ]
    keyboard = [list(reversed(row)) for row in keyboard]
    if user_id and is_admin(user_id):
        keyboard.append([KeyboardButton("⚙️ لوحة المدير")])
    return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, is_persistent=True)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    markup = main_menu_markup(user.id if user else None)
    msg = (
        "مرحباً بك في بوت تنظيم الدورة 📚\n\n"
        f"صاحب المشروع: {BOT_OWNER}\n"
        f"رقم النسخة: {BOT_VERSION}\n\n"
        "إذا كنت مشرفاً معتمداً، يمكنك فتح لوحة المشرف من المحادثة الخاصة مع البوت.\n"
        "استخدم الأزرار أسفل الشاشة للوصول إلى الخدمات."
    )
    await update.effective_message.reply_text(msg, reply_markup=markup)

async def show_supervisor_portal(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    with db() as con:
        supervisor = con.execute("SELECT * FROM supervisors WHERE telegram_id=? AND active=1", (user.id,)).fetchone()
        if supervisor and user.username:
            con.execute("UPDATE supervisors SET username=? WHERE telegram_id=?", (user.username, user.id))
            supervisor = con.execute("SELECT * FROM supervisors WHERE telegram_id=? AND active=1", (user.id,)).fetchone()
        if not supervisor:
            await update.effective_message.reply_text(
                "⚠️ لم يتم اعتماد حسابك مشرفاً في قاعدة بيانات الدورة.\n"
                "يرجى التواصل مع إدارة الدورة لتسجيل حسابك أولاً."
            )
            return
        students = con.execute("""SELECT s.telegram_id,s.full_name,s.username,s.phone,
            (SELECT COUNT(*) FROM submissions x WHERE x.student_id=s.telegram_id) AS submitted,
            (SELECT COUNT(*) FROM submissions x WHERE x.student_id=s.telegram_id AND x.late=1) AS late,
            (SELECT COALESCE(SUM(x.penalty_points),0) FROM submissions x WHERE x.student_id=s.telegram_id) AS penalties
            FROM students s JOIN student_supervisors m ON m.student_id=s.telegram_id
            WHERE m.supervisor_id=? AND s.active=1 ORDER BY s.full_name""", (user.id,)).fetchall()
    duty = (supervisor["duty"] or "لم تُحدد بعد").strip()
    committee = (supervisor["committee"] or "لم تُحدد").strip()
    username = "@" + supervisor["username"] if supervisor["username"] else "غير متاح"
    lines = [
        f"👋 أهلاً بالمشرف: {supervisor['full_name']}",
        "━━━━━━━━━━━━━━━━━━",
        f"🪪 الصفة: مشرف الدورة",
        f"🎯 المهمة: {duty}",
        f"🏛 اللجنة: {committee}",
        f"📱 حساب تيليجرام: {username}",
        f"🆔 معرّف الحساب: {user.id}",
        f"📞 الهاتف: {(supervisor['phone'] or 'غير مسجل')}",
        f"🌍 الجنسية: {(supervisor['nationality'] or 'غير مسجلة')}",
        f"📍 الإقامة: {(supervisor['residence_country'] or 'غير محددة')} - {(supervisor['residence_city'] or 'غير محددة')}",
        f"🎓 التخصص: {(supervisor['specialization'] or 'غير محدد')}",
        f"👨‍🎓 عدد الطلاب تحت إشرافك: {len(students)}",
        "━━━━━━━━━━━━━━━━━━",
        "👥 قائمة الطلاب:",
    ]
    if not students:
        lines.append("لا يوجد طلاب مرتبطون بحسابك حالياً.")
    else:
        for i, st in enumerate(students, 1):
            lines.append(f"{i}. {st['full_name']} | حلول: {st['submitted']} | متأخرة: {st['late']} | خصومات: {st['penalties']:g}")
    lines.extend(["", "📋 لعرض تقرير طلابك المفصل أرسل /supervisor_report."])
    await update.effective_message.reply_text("\n".join(lines)[:3900])


ROLE_LABELS = {"registration":"إدارة التسجيل", "exams":"إدارة الاختبارات", "review":"المراجعة والتصحيح", "attendance":"إدارة الحضور", "supervision":"الإشراف والمتابعة"}

def has_role(user_id, role):
    if is_admin(user_id): return True
    with db() as con:
        return bool(con.execute("SELECT 1 FROM staff_roles WHERE user_id=? AND role=?",(int(user_id),role)).fetchone())

async def staff_panel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uid=update.effective_user.id
    if is_admin(uid): return await menu_admin_panel(update,context)
    with db() as con: roles=[r[0] for r in con.execute("SELECT role FROM staff_roles WHERE user_id=?",(uid,)).fetchall()]
    if not roles: return await update.effective_message.reply_text("لا توجد صلاحيات إدارية مرتبطة بحسابك.")
    lines=["🧭 لوحة المهام الممنوحة لك:"]+[f"• {ROLE_LABELS.get(r,r)}" for r in roles]
    buttons=[]
    if "registration" in roles: buttons.append([InlineKeyboardButton("👥 إدارة الطلاب والمشرفين",callback_data="admin_students_help")])
    if "exams" in roles: lines.append("إنشاء اختبار: /newexam اسم الاختبار | YYYY-MM-DD HH:MM")
    if "review" in roles: lines.append("تصحيح تسليم: /grade رقم_التسليم الدرجة | الملاحظات")
    if "attendance" in roles: lines.append("إدارة الحضور: /attendance_start عنوان المحاضرة ثم /attendance_end")
    if "supervision" in roles: lines.append("التقرير العام للمتابعة: /supervisor_report؛ تصلك نتائج المراجعة الخاصة بالمجموعات.")
    await update.effective_message.reply_text("\n".join(lines),reply_markup=InlineKeyboardMarkup(buttons) if buttons else None)

async def grant_role(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id): return
    if len(context.args)!=2 or not context.args[0].isdigit() or context.args[1] not in ROLE_LABELS:
        return await update.effective_message.reply_text("الصيغة: /grantrole TELEGRAM_ID registration|exams|review|attendance|supervision")
    uid=int(context.args[0]); role=context.args[1]
    with db() as con:
        con.execute("INSERT OR IGNORE INTO staff_roles(user_id,role,granted_by,created_at) VALUES(?,?,?,?)",(uid,role,update.effective_user.id,_now().isoformat()))
    log_event("منح صلاحية", "نجاح", f"user={uid}; role={role}")
    await update.effective_message.reply_text(f"تم منح الحساب {uid} صلاحية: {ROLE_LABELS[role]}.")

async def revoke_role(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id): return
    if len(context.args)!=2 or not context.args[0].isdigit() or context.args[1] not in ROLE_LABELS:
        return await update.effective_message.reply_text("الصيغة: /revokerole TELEGRAM_ID registration|exams|review|attendance|supervision")
    uid=int(context.args[0]); role=context.args[1]
    with db() as con: con.execute("DELETE FROM staff_roles WHERE user_id=? AND role=?",(uid,role))
    log_event("سحب صلاحية", "نجاح", f"user={uid}; role={role}")
    await update.effective_message.reply_text(f"تم سحب صلاحية {ROLE_LABELS[role]} من الحساب {uid}.")

async def setgroup(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    chat = update.effective_chat
    if not user or not is_admin(user.id):
        await update.effective_message.reply_text("هذا الأمر متاح لمدير البوت فقط.")
        return
    if chat.type not in ("group", "supergroup"):
        await update.effective_message.reply_text("أرسل الأمر /setgroup من داخل مجموعة الدورة.")
        return
    set_setting("group_id", chat.id)
    await update.effective_message.reply_text(
        "✅ تم ربط مجموعة الدورة بنجاح.\nالخطوة التالية: ادخل إلى كل موضوع فرعي وأرسل أمر الربط المناسب /settopic KEY."
    )


async def setstart(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("هذا الأمر متاح للمدير فقط.")
        return
    if not context.args:
        await update.effective_message.reply_text(
            "استخدم الأمر هكذا:\n/setstart 2027-01-02\n\n"
            "أدخل تاريخ بداية الأسبوع الأول بصيغة YYYY-MM-DD. "
            "يفضل أن يكون يوم السبت."
        )
        return
    try:
        d = date.fromisoformat(context.args[0])
    except ValueError:
        await update.effective_message.reply_text("صيغة التاريخ غير صحيحة. مثال: /setstart 2027-01-02")
        return
    set_setting("course_start_date", d.isoformat())
    await update.effective_message.reply_text(
        f"✅ تم حفظ بداية الدورة: {d.isoformat()}\n"
        "سيحسب البوت الأسابيع الثلاثة عشر انطلاقاً من هذا التاريخ."
    )


async def program_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.callback_query:
        await update.callback_query.answer()
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("هذه الخاصية متاحة للمدير فقط.")
        return ConversationHandler.END
    keyboard = []
    for row_start in (1, 5, 9, 13):
        keyboard.append([
            InlineKeyboardButton(f"الأسبوع {n}", callback_data=f"week_{n}")
            for n in range(row_start, min(row_start + 4, 14))
        ])
    keyboard.append([InlineKeyboardButton("إلغاء", callback_data="program_cancel")])
    await update.effective_message.reply_text(
        "اختر الأسبوع الذي تريد إدخال برنامجه أو تعديله:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )
    return WAITING_FOR_PROGRAM


async def choose_week(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if query.data == "program_cancel":
        await query.edit_message_text("تم إلغاء العملية.")
        return ConversationHandler.END
    week = int(query.data.split("_")[1])
    context.user_data["program_week"] = week
    with db() as con:
        row = con.execute("SELECT content FROM programs WHERE week=?", (week,)).fetchone()
    old = row["content"] if row else None
    prompt = f"أرسل الآن نص برنامج الأسبوع {week} كاملاً."
    if old:
        prompt += "\n\nالبرنامج المحفوظ حالياً:\n" + old
        prompt += "\n\nأرسل النص الجديد لاستبداله."
    await query.edit_message_text(prompt)
    return WAITING_FOR_PROGRAM


async def save_program(update: Update, context: ContextTypes.DEFAULT_TYPE):
    week = context.user_data.get("program_week")
    if not week:
        await update.effective_message.reply_text("انتهت العملية. ابدأ من جديد بالأمر /program.")
        return ConversationHandler.END
    content = update.effective_message.text.strip()
    if len(content) < 3:
        await update.effective_message.reply_text("النص قصير جداً. أرسل البرنامج كاملاً.")
        return WAITING_FOR_PROGRAM
    with db() as con:
        con.execute(
            "INSERT INTO programs(week,content,updated_at) VALUES(?,?,?) "
            "ON CONFLICT(week) DO UPDATE SET content=excluded.content, updated_at=excluded.updated_at",
            (week, content, datetime.now(TIMEZONE).isoformat())
        )
    context.user_data.pop("program_week", None)
    log_event("حفظ برنامج", "نجاح", f"تم حفظ/تحديث برنامج الأسبوع {week}")
    await update.effective_message.reply_text(
        f"✅ تم حفظ برنامج الأسبوع {week} بنجاح.\n"
        "سيُرسل تلقائياً يوم السبت الساعة 8:00 مساءً بتوقيت مكة، "
        "إذا كان هذا هو أسبوع الدورة المحدد."
    )
    return ConversationHandler.END


async def cancel_program(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("program_week", None)
    await update.effective_message.reply_text("تم إلغاء إدخال البرنامج.")
    return ConversationHandler.END


async def showprogram(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return
    if not context.args or not context.args[0].isdigit():
        await update.effective_message.reply_text("استخدم: /showprogram رقم_الأسبوع")
        return
    week = int(context.args[0])
    with db() as con:
        row = con.execute("SELECT content FROM programs WHERE week=?", (week,)).fetchone()
    if not row:
        await update.effective_message.reply_text(f"لا يوجد برنامج محفوظ للأسبوع {week}.")
    else:
        await update.effective_message.reply_text(f"📚 المقرر الأسبوعي — الأسبوع {week}\n\n{row['content']}")


async def begin_weekly_package(update, context):
    q = update.callback_query
    user_id = update.effective_user.id
    if q:
        await q.answer()
    if not is_admin(user_id):
        if q:
            await q.edit_message_text("هذه الخاصية للمدير فقط.")
        else:
            await update.effective_message.reply_text("هذه الخاصية للمدير فقط.")
        return ConversationHandler.END
    rows = []
    for first in (1, 5, 9, 13):
        rows.append([InlineKeyboardButton(f"الأسبوع {n}", callback_data=f"package_week:{n}")
                     for n in range(first, min(first + 4, WEEK_CHOICES + 1))])
    rows.append([InlineKeyboardButton("❌ إلغاء", callback_data="package_cancel")])
    prompt = "اختر الأسبوع الذي تريد إعداد المقرر الأسبوعي ومرفقاته:"
    if q:
        try:
            await q.edit_message_text(prompt, reply_markup=InlineKeyboardMarkup(rows))
        except Exception:
            logger.warning("تعذر تعديل لوحة اختيار أسبوع البرنامج؛ سيتم إرسال قائمة جديدة", exc_info=True)
            if q.message:
                await q.message.reply_text(prompt, reply_markup=InlineKeyboardMarkup(rows))
            else:
                raise
    else:
        await update.effective_message.reply_text(prompt, reply_markup=InlineKeyboardMarkup(rows))
    return WAITING_FOR_WEEKLY_PACKAGE_WEEK


async def choose_weekly_package(update, context):
    """اختيار أسبوع الحزمة؛ يقبل أيضاً أزرار week_N القديمة من الرسائل السابقة."""
    q = update.callback_query
    await q.answer()
    if not is_admin(q.from_user.id):
        await q.edit_message_text("هذه الخاصية متاحة للمدير فقط.")
        return ConversationHandler.END
    data = (q.data or "").strip()
    package_id = None
    if data in ("package_cancel", "program_cancel"):
        await q.edit_message_text("أُلغيت العملية.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    try:
        if data.startswith("package_week:"):
            week = int(data.split(":", 1)[1])
        elif data.startswith("week_"):
            # توافق مع أزرار الأسابيع التي أُنشئت في الإصدارات السابقة.
            week = int(data.split("_", 1)[1])
        else:
            raise ValueError("unknown week callback")
        if not 1 <= week <= WEEK_CHOICES:
            raise ValueError("week out of range")
        with db() as con:
            cur = con.execute(
                "INSERT INTO weekly_packages(week,status,created_by,created_at) VALUES(?,'draft',?,?)",
                (week, q.from_user.id, _now().isoformat())
            )
            package_id = cur.lastrowid
        context.user_data["weekly_package_id"] = package_id
        context.user_data["weekly_package_week"] = week
        prompt = (
            f"📅 تم اختيار الأسبوع {week}. بدأ إعداد محتواه.\n\n"
            "أرسل الآن محتوى هذا الأسبوع بأي ترتيب: نص مكتوب، صورة أو أكثر، وملف PDF أو مستند.\n"
            "يمكنك إرسال عدة رسائل وملفات متتابعة.\n\n"
            "بعد الانتهاء اكتب كلمة: تم\n"
            "سيحفظ البوت جميع العناصر بالترتيب الذي أرسلتها به.\n"
            "للإلغاء أرسل /cancel."
        )
        try:
            await q.edit_message_text(prompt)
        except Exception:
            logger.warning("تعذر تعديل رسالة اختيار الأسبوع؛ سيتم إرسال رسالة جديدة", exc_info=True)
            await q.message.reply_text(prompt)
        logger.info("weekly package selection: user=%s week=%s package=%s", q.from_user.id, week, package_id)
        return WAITING_FOR_WEEKLY_PACKAGE_ITEMS
    except Exception as exc:
        logger.exception("تعذر بدء إعداد حزمة الأسبوع، callback=%r", data)
        if package_id:
            try:
                with db() as con:
                    con.execute("DELETE FROM weekly_package_items WHERE package_id=?", (package_id,))
                    con.execute("DELETE FROM weekly_packages WHERE id=? AND status='draft'", (package_id,))
            except Exception:
                logger.exception("تعذر تنظيف مسودة الأسبوع %s", package_id)
        error_text = (
            "تعذر فتح إعداد هذا الأسبوع بسبب خطأ داخلي. أعد المحاولة من لوحة المدير، "
            "وإذا تكرر الأمر أرسل /program."
        )
        try:
            await q.edit_message_text(error_text, reply_markup=admin_inline_keyboard())
        except Exception:
            if q.message:
                await q.message.reply_text(error_text, reply_markup=admin_inline_keyboard())
        return ConversationHandler.END


async def receive_weekly_package_item(update, context):
    msg = update.effective_message
    package_id = context.user_data.get("weekly_package_id")
    week = context.user_data.get("weekly_package_week")
    if not package_id or not week:
        await msg.reply_text("انتهت جلسة إعداد البرنامج. ابدأ من لوحة المدير مجدداً.")
        return ConversationHandler.END
    if msg.text and msg.text.strip() == "تم":
        try:
            with db() as con:
                draft = con.execute("SELECT status FROM weekly_packages WHERE id=? AND created_by=?", (package_id, update.effective_user.id)).fetchone()
                if not draft or draft["status"] != "draft":
                    context.user_data.pop("weekly_package_id", None)
                    context.user_data.pop("weekly_package_week", None)
                    await msg.reply_text("انتهت صلاحية مسودة البرنامج. افتح إعداد البرنامج الأسبوعي من جديد.", reply_markup=admin_inline_keyboard())
                    return ConversationHandler.END
                count = con.execute("SELECT COUNT(*) FROM weekly_package_items WHERE package_id=?", (package_id,)).fetchone()[0]
                if not count:
                    await msg.reply_text("لم تستقبل أي محتوى بعد. أرسل النص أو الصورة أو الملف أولاً، ثم اكتب تم.")
                    return WAITING_FOR_WEEKLY_PACKAGE_ITEMS
                texts = con.execute("SELECT text_content FROM weekly_package_items WHERE package_id=? AND item_type='text' ORDER BY sequence_no", (package_id,)).fetchall()
                combined = "\n\n".join(r[0] for r in texts if r[0])
                if combined:
                    con.execute("INSERT INTO programs(week,content,updated_at) VALUES(?,?,?) ON CONFLICT(week) DO UPDATE SET content=excluded.content,updated_at=excluded.updated_at",
                                (week, combined, _now().isoformat()))
                con.execute("UPDATE weekly_packages SET status='complete',completed_at=? WHERE id=?",
                            (_now().isoformat(), package_id))
        except Exception as exc:
            logger.exception("تعذر اعتماد حزمة الأسبوع %s", week)
            await msg.reply_text(f"تعذر إكمال الحفظ ({type(exc).__name__}). بقيت المسودة مفتوحة؛ أعد كتابة «تم» بعد المحاولة أو أرسل /cancel.")
            return WAITING_FOR_WEEKLY_PACKAGE_ITEMS
        context.user_data.pop("weekly_package_id", None)
        context.user_data.pop("weekly_package_week", None)
        log_event("حفظ حزمة البرنامج الأسبوعي", "نجاح", f"الأسبوع {week} | {count} عنصر")
        # أرسل معاينة خاصة للمدير بنفس ترتيب العناصر قبل موعد النشر العام.
        try:
            with db() as con:
                preview_items = con.execute("SELECT * FROM weekly_package_items WHERE package_id=? ORDER BY sequence_no", (package_id,)).fetchall()
            await context.bot.send_message(chat_id=update.effective_chat.id, text=f"👁 معاينة المقرر الأسبوعي — الأسبوع {week}\nهذه معاينة خاصة لا تُنشر في المجموعة الآن.")
            for item in preview_items:
                if item["item_type"] == "text":
                    await context.bot.send_message(chat_id=update.effective_chat.id, text=item["text_content"])
                elif item["item_type"] == "photo":
                    await context.bot.send_photo(chat_id=update.effective_chat.id, photo=item["file_id"], caption=item["caption"] or None)
                elif item["item_type"] == "document":
                    await context.bot.send_document(chat_id=update.effective_chat.id, document=item["file_id"], caption=item["caption"] or None)
                elif item["item_type"] == "video":
                    await context.bot.send_video(chat_id=update.effective_chat.id, video=item["file_id"], caption=item["caption"] or None)
                elif item["item_type"] == "audio":
                    await context.bot.send_audio(chat_id=update.effective_chat.id, audio=item["file_id"], caption=item["caption"] or None)
                elif item["item_type"] == "animation":
                    await context.bot.send_animation(chat_id=update.effective_chat.id, animation=item["file_id"], caption=item["caption"] or None)
                elif item["item_type"] == "voice":
                    await context.bot.send_voice(chat_id=update.effective_chat.id, voice=item["file_id"], caption=item["caption"] or None)
        except Exception:
            logger.exception("تعذر إرسال المعاينة الخاصة لحزمة الأسبوع %s", week)
        await msg.reply_text(f"✅ اكتمل حفظ محتوى الأسبوع {week}.\nعدد العناصر المحفوظة: {count}.\nأُرسلت لك معاينة خاصة، وسيُنشر المحتوى بالترتيب نفسه عند موعد المقرر الأسبوعي.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    item = _collect_admin_content_item(msg)
    if not item:
        await msg.reply_text("أرسل نصاً أو صورة أو ملفاً أو مقطعاً صوتياً/مرئياً، ثم اكتب تم عند الانتهاء.")
        return WAITING_FOR_WEEKLY_PACKAGE_ITEMS
    item_type = item["item_type"]
    text_content = item.get("text_content", "")
    file_id = item.get("file_id", "")
    file_name = item.get("file_name", "")
    mime_type = item.get("mime_type", "")
    caption = item.get("caption", "")
    try:
        with db() as con:
            draft = con.execute("SELECT status FROM weekly_packages WHERE id=? AND created_by=?", (package_id, update.effective_user.id)).fetchone()
            if not draft or draft["status"] != "draft":
                context.user_data.pop("weekly_package_id", None)
                context.user_data.pop("weekly_package_week", None)
                await msg.reply_text("انتهت صلاحية مسودة البرنامج. افتح إعداد البرنامج الأسبوعي من جديد.", reply_markup=admin_inline_keyboard())
                return ConversationHandler.END
            seq = con.execute("SELECT COALESCE(MAX(sequence_no),0)+1 FROM weekly_package_items WHERE package_id=?", (package_id,)).fetchone()[0]
            con.execute("""INSERT INTO weekly_package_items(package_id,sequence_no,item_type,text_content,file_id,file_name,mime_type,caption,created_at)
                VALUES(?,?,?,?,?,?,?,?,?)""",
                (package_id, seq, item_type, text_content, file_id, file_name, mime_type, caption, _now().isoformat()))
    except Exception as exc:
        logger.exception("تعذر حفظ عنصر في حزمة الأسبوع %s", week)
        await msg.reply_text(f"تعذر حفظ هذا العنصر ({type(exc).__name__}). لم تُنهَ الجلسة؛ أعد إرسال العنصر أو اكتب /cancel.")
        return WAITING_FOR_WEEKLY_PACKAGE_ITEMS
    labels = {"text":"النص","photo":"الصورة","document":"الملف","video":"الفيديو","audio":"الملف الصوتي","animation":"الصورة المتحركة","voice":"الرسالة الصوتية"}
    await msg.reply_text(f"✅ تم استلام {labels[item_type]} رقم {seq}. أرسل العنصر التالي، أو اكتب تم لإنهاء الحفظ.")
    return WAITING_FOR_WEEKLY_PACKAGE_ITEMS


async def cancel_weekly_package(update, context):
    package_id = context.user_data.pop("weekly_package_id", None)
    context.user_data.pop("weekly_package_week", None)
    if package_id:
        with db() as con:
            con.execute("DELETE FROM weekly_package_items WHERE package_id=?", (package_id,))
            con.execute("DELETE FROM weekly_packages WHERE id=? AND status='draft'", (package_id,))
    await update.effective_message.reply_text("أُلغيت عملية إعداد البرنامج الأسبوعي ولم يُعتمد المحتوى.", reply_markup=admin_inline_keyboard())
    return ConversationHandler.END


async def send_weekly_package(application_or_context, week, details="نشر المقرر الأسبوعي", package_id=None):
    with db() as con:
        if package_id is not None:
            package = con.execute("SELECT id FROM weekly_packages WHERE id=? AND week=? AND status='complete'", (package_id, week)).fetchone()
        else:
            package = con.execute("SELECT id FROM weekly_packages WHERE week=? AND status='complete' ORDER BY id DESC LIMIT 1", (week,)).fetchone()
        if not package:
            return False
        items = con.execute("SELECT * FROM weekly_package_items WHERE package_id=? ORDER BY sequence_no", (package["id"],)).fetchall()
    chat_id, thread_id = current_group_id(), current_topic_id("weekly")
    if not chat_id or not thread_id:
        log_event("إرسال حزمة المقرر الأسبوعي", "فشل", "لم يتم ربط المجموعة أو موضوع weekly")
        return False
    bot = application_or_context.bot
    try:
        for item in items:
            common = {"chat_id": chat_id, "message_thread_id": thread_id}
            if item["item_type"] == "text":
                await bot.send_message(**common, text=item["text_content"])
            elif item["item_type"] == "photo":
                await bot.send_photo(**common, photo=item["file_id"], caption=item["caption"] or None)
            elif item["item_type"] == "document":
                await bot.send_document(**common, document=item["file_id"], filename=item["file_name"] or None, caption=item["caption"] or None)
            elif item["item_type"] == "video":
                await bot.send_video(**common, video=item["file_id"], caption=item["caption"] or None)
            elif item["item_type"] == "audio":
                await bot.send_audio(**common, audio=item["file_id"], caption=item["caption"] or None)
            elif item["item_type"] == "animation":
                await bot.send_animation(**common, animation=item["file_id"], caption=item["caption"] or None)
            elif item["item_type"] == "voice":
                await bot.send_voice(**common, voice=item["file_id"], caption=item["caption"] or None)
        log_event("إرسال حزمة المقرر الأسبوعي", "نجاح", f"الأسبوع {week} | {details} | {len(items)} عنصر")
        return True
    except Exception as exc:
        logger.exception("تعذر إرسال حزمة الأسبوع %s", week)
        log_event("إرسال حزمة المقرر الأسبوعي", "خطأ", f"الأسبوع {week} | {type(exc).__name__}")
        return False


async def send_weekly_pdf(application_or_context, week, details="نشر مرفقات الأسبوع"):
    with db() as con:
        row = con.execute("SELECT file_id,file_name FROM weekly_pdfs WHERE week=?", (week,)).fetchone()
    if not row:
        return False
    chat_id = current_group_id()
    thread_id = current_topic_id("weekly")
    if not chat_id or not thread_id:
        log_event("إرسال مرفق PDF", "فشل", "لم يتم ربط المجموعة أو موضوع البرنامج الأسبوعي")
        return False
    bot = application_or_context.bot
    try:
        await bot.send_document(
            chat_id=chat_id, document=row["file_id"],
            filename=row["file_name"] or f"مرفقات-الأسبوع-{week}.pdf",
            caption=f"📎 مرفق الأسبوع {week}", message_thread_id=thread_id
        )
        log_event("إرسال مرفق PDF", "نجاح", f"الأسبوع {week} | {details}")
        return True
    except Exception as exc:
        logger.exception("تعذر إرسال مقرر PDF للأسبوع %s", week)
        log_event("إرسال مرفق PDF", "خطأ", f"الأسبوع {week} | {type(exc).__name__}: {exc}")
        return False


async def manual_pdf_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_admin(query.from_user.id):
        await query.edit_message_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return
    if query.data == "admin_send_pdf":
        rows = []
        for first in (1, 5, 9, 13):
            rows.append([InlineKeyboardButton(f"الأسبوع {n}", callback_data=f"manual_pdf_week:{n}")
                         for n in range(first, min(first + 4, WEEK_CHOICES + 1))])
        rows.append([InlineKeyboardButton("🔙 لوحة المدير", callback_data="manual_pdf_cancel")])
        await query.edit_message_text("📤 اختر الأسبوع الذي تريد إرسال مرفق PDF الخاص به الآن:", reply_markup=InlineKeyboardMarkup(rows))
        return
    if query.data == "manual_pdf_cancel":
        await query.edit_message_text("أُلغيت العملية.", reply_markup=admin_inline_keyboard())
        return
    try:
        week = int(query.data.split(":", 1)[1])
    except (ValueError, IndexError):
        await query.edit_message_text("رقم الأسبوع غير صحيح.", reply_markup=admin_inline_keyboard())
        return
    if not 1 <= week <= WEEK_CHOICES:
        await query.edit_message_text("الأسبوع يجب أن يكون بين 1 و13.", reply_markup=admin_inline_keyboard())
        return
    ok = await send_weekly_pdf(context, week, "إرسال يدوي من لوحة المدير")
    message = (f"✅ تم إرسال مرفق PDF للأسبوع {week} إلى موضوع المقرر الأسبوعي.") if ok else (
        f"تعذر إرسال مرفق الأسبوع {week}. تأكد من رفع ملف PDF وربط موضوع weekly بالأمر /settopic weekly."
    )
    await query.edit_message_text(message, reply_markup=admin_inline_keyboard())


async def sendprogram(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return
    if not context.args or not context.args[0].isdigit():
        await update.effective_message.reply_text("استخدم: /sendprogram رقم_الأسبوع")
        return
    week = int(context.args[0])
    with db() as con:
        row = con.execute("SELECT content FROM programs WHERE week=?", (week,)).fetchone()
        package = con.execute("SELECT id FROM weekly_packages WHERE week=? AND status='complete' ORDER BY id DESC LIMIT 1", (week,)).fetchone()
        pdf = con.execute("SELECT file_id FROM weekly_pdfs WHERE week=?", (week,)).fetchone()
    if not row and not package and not pdf:
        await update.effective_message.reply_text("لا يوجد برنامج أو مقرر PDF محفوظ لهذا الأسبوع.")
        return
    package_ok = await send_weekly_package(context, week, "إرسال يدوي")
    if package_ok:
        program_ok = True
        reply = f"✅ تم إرسال جميع عناصر حزمة الأسبوع {week} بالترتيب المحفوظ."
    elif row:
        program_ok = await send_group(
            context, f"📚 المقرر الأسبوعي – الأسبوع {week}\n\n{row['content']}",
            "برنامج أسبوعي", f"إرسال يدوي لبرنامج الأسبوع {week}", "weekly"
        )
        reply = "✅ تم إرسال البرنامج إلى موضوع البرنامج الأسبوعي." if program_ok else "تعذر إرسال البرنامج. تحقق من ربط المجموعة وموضوع weekly بالأمر /settopic weekly."
    else:
        program_ok = False
        reply = "لا يوجد برنامج نصي أو حزمة متعددة الوسائط محفوظة لهذا الأسبوع."
    pdf_ok = await send_weekly_pdf(context, week, "إرسال يدوي")
    if pdf_ok:
        reply += "\n📄 وتم إرسال ملف مقرر الأسبوع PDF."
    else:
        reply += "\nℹ️ لا يوجد ملف PDF منفصل محفوظ لهذا الأسبوع، أو تعذر إرساله."
    await update.effective_message.reply_text(reply)


async def sendnow(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return
    text = " ".join(context.args).strip()
    if not text:
        await update.effective_message.reply_text("استخدم: /sendnow ثم اكتب نص الإعلان.")
        return
    try:
        ok = await send_group(context, text, "إعلان", "إعلان فوري عبر الأمر /sendnow", "announcements")
    except Exception:
        await update.effective_message.reply_text("تعذر الإرسال. سُجل الخطأ في سجل العمليات.")
        return
    await update.effective_message.reply_text("✅ تم الإرسال." if ok else "لم تُربط مجموعة الدورة بعد.")


async def status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return
    group = current_group_id()
    start_date = get_setting("course_start_date", "لم يحدد")
    week = course_week()
    with db() as con:
        count = con.execute("SELECT COUNT(*) AS n FROM programs").fetchone()["n"]
    await update.effective_message.reply_text(
        "📊 حالة منظم الدورة\n\n"
        f"المجموعة: {group if group else 'غير مربوطة'}\n"
        f"بداية الدورة: {start_date}\n"
        f"الأسبوع الحالي: {week if week else 'خارج الأسابيع الـ13 أو لم يحدد تاريخ البداية'}\n"
        f"البرامج المحفوظة: {count}/13\n"
        "التوقيت المعتمد: مكة المكرمة (Asia/Riyadh)\n"
        f"المقرر الأسبوعي: {WEEKDAY_NAMES.get(get_setting('weekly_publish_day','sat'),'السبت')} {get_setting('weekly_publish_time','20:00')}\n"
        "الاختبارات: الأحد والثلاثاء والخميس 12:00 ظهراً\n"
        "دروس الزوم: الأحد والثلاثاء 22:00 (غير إلزامية)\n"
        "آخر مواعيد التسليم: مساء الاثنين والأربعاء والجمعة\n"
        "التحفيز اليومي: 09:00"
    )


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(
        "استخدم أزرار القائمة أسفل الشاشة للوصول السريع.\n\nأوامر المدير:\n"
        "/setgroup — ربط مجموعة الدورة (من داخل المجموعة)\n"
        "/settopic KEY — ربط الموضوع الحالي (داخل Topic)\n"
        "/topics — عرض حالة ربط المواضيع\n"
        "/setstart YYYY-MM-DD — تحديد بداية الدورة\n"
        "/program — إعداد حزمة البرنامج الأسبوعي بالنصوص والصور وملفات PDF\n"
        "من لوحة المدير: برنامج أسبوع متعدد الوسائط لإرسال النصوص والصور وملفات PDF حتى كلمة تم.\n"
        "/showprogram 1 — عرض برنامج أسبوع\n"
        "/sendprogram 1 — إرسال برنامج أسبوع فوراً\n"
        "من لوحة المدير: رفع مرفقات الأسبوع أو إرسالها يدوياً، وبرمجة يوم ووقت نشر المقرر الأسبوعي.\n"
        "/sendnow نص الرسالة — إرسال إعلان فوري\n"
        "/status — عرض حالة البوت\n"
        "/panel — لوحة إدارة الدورة\n"
        "/staffpanel — لوحة الصلاحيات الممنوحة للموظفين\n"
        "/grantrole ID role — منح صلاحية إدارية (للمدير)\n"
        "/importexcel ثم أرسل ملف XLSX؛ /importconfirm لاعتماد الاستيراد بعد المعاينة\n"
        "/exceltemplate — تنزيل نموذج Excel\n"
        "/register — بدء تسجيل الطالب، أو استخدم زر «التسجيل في الدورة»\n"
        "/registersupervisor — طلب تسجيل مشرف، أو استخدم زر «تسجيل المشرف»\n"
        "/present — تسجيل الحضور في الجلسة الحالية\n"
        "/leave — تسجيل الانصراف وحساب المدة\n"
        "/submit — إرسال حل الاختبار PDF\n"
        "أوامر المدير: /addsupervisor /assign /attendance_start /attendance_end /newexam /report /backup\n"
        "/help — المساعدة\n\n"
        "كل المواعيد بتوقيت مكة المكرمة.\n\nالطالب: /register أو زر التسجيل في الدورة، ثم /present أو /submit.\nالمشرف: /registersupervisor أو زر تسجيل المشرف (بانتظار اعتماد الإدارة).\nالمدير: /addsupervisor ID الاسم لاعتماد المشرف، /assign STUDENT_ID SUPERVISOR_ID، /attendance_start عنوان، /attendance_end، /newexam العنوان | YYYY-MM-DD HH:MM، /students، /report، /backup."
    )




# -------------------- القوائم والأزرار --------------------
def admin_inline_keyboard():
    # تصميم مدمج للهاتف: زران في الصف، وثلاثة للأوامر القصيرة.
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📨 رسائل المواضيع", callback_data="admin_topics_send"),
         InlineKeyboardButton("⏰ الرسائل المجدولة", callback_data="admin_schedules")],
        [InlineKeyboardButton("📚 المقرر الأسبوعي", callback_data="admin_program")],
        [InlineKeyboardButton("⏰ برمجة المقرر الأسبوعي", callback_data="admin_weekly_schedule"),
         InlineKeyboardButton("📤 إرسال المقرر الأسبوعي", callback_data="admin_weekly_send")],
        [InlineKeyboardButton("🗂 أرشيف المقررات الأسبوعية", callback_data="admin_weekly_archive")],
        [InlineKeyboardButton("📎 رفع مرفقات الأسبوع", callback_data="admin_weekly_pdf"),
         InlineKeyboardButton("📤 إرسال مرفقات الأسبوع", callback_data="admin_send_pdf")],
        [InlineKeyboardButton("📢 إعلان للمجموعة", callback_data="admin_announce")],
        [InlineKeyboardButton("📊 حالة البوت", callback_data="admin_status"),
         InlineKeyboardButton("🧾 سجل العمليات", callback_data="admin_audit")],
        [InlineKeyboardButton("📝 معلومات الدورة", callback_data="admin_course_info"),
         InlineKeyboardButton("👥 الطلاب والمشرفون", callback_data="admin_students_help")],
        [InlineKeyboardButton("🧪 الاختبارات والحضور", callback_data="admin_exam_attendance_help"),
         InlineKeyboardButton("🛡 النسخ والتقارير", callback_data="admin_backup_help")],
        [InlineKeyboardButton("📈 إحصائيات الدورة", callback_data="admin_dashboard"),
         InlineKeyboardButton("📝 إحصائيات التسجيل", callback_data="admin_registration_dashboard")],
        [InlineKeyboardButton("🔗 ربط المجموعة", callback_data="admin_group_help"),
         InlineKeyboardButton("🗓 بداية الدورة", callback_data="admin_start_help"),
         InlineKeyboardButton("❌ إغلاق", callback_data="admin_close")],
    ])


def build_admin_dashboard():
    """لوحة متابعة تعتمد حصراً على السجلات الفعلية في قاعدة البيانات."""
    with db() as con:
        students = con.execute("SELECT COUNT(*) FROM students WHERE active=1").fetchone()[0]
        pending_students = con.execute("SELECT COUNT(*) FROM students WHERE registration_status='pending'").fetchone()[0]
        pending_supervisors = con.execute("SELECT COUNT(*) FROM supervisors WHERE registration_status='pending'").fetchone()[0]
        supervisors = con.execute("SELECT COUNT(*) FROM supervisors WHERE active=1").fetchone()[0]
        unassigned = con.execute("SELECT COUNT(*) FROM students s LEFT JOIN student_supervisors m ON m.student_id=s.telegram_id WHERE s.active=1 AND m.student_id IS NULL").fetchone()[0]
        sessions = con.execute("SELECT COUNT(*) FROM attendance_sessions").fetchone()[0]
        attendance_count = con.execute("SELECT COUNT(*) FROM attendance_records a JOIN attendance_sessions t ON t.id=a.session_id WHERE t.active=0").fetchone()[0]
        attendance_possible = con.execute("SELECT COUNT(*) FROM attendance_sessions WHERE active=0").fetchone()[0] * students
        attendance_rate = (attendance_count / attendance_possible * 100) if attendance_possible else 0
        active_session = con.execute("SELECT title FROM attendance_sessions WHERE active=1 ORDER BY id DESC LIMIT 1").fetchone()
        exams = con.execute("SELECT COUNT(*) FROM exams").fetchone()[0]
        submissions = con.execute("SELECT COUNT(*) FROM submissions").fetchone()[0]
        late = con.execute("SELECT COUNT(*) FROM submissions WHERE late=1").fetchone()[0]
        on_time = submissions - late
        missing = con.execute("SELECT COUNT(*) FROM exams e CROSS JOIN students s WHERE e.active=1 AND s.active=1 AND NOT EXISTS (SELECT 1 FROM submissions x WHERE x.exam_id=e.id AND x.student_id=s.telegram_id)").fetchone()[0]
        late_minutes, penalties = con.execute("SELECT COALESCE(SUM(late_minutes),0),COALESCE(SUM(penalty_points),0) FROM submissions WHERE late=1").fetchone()
        programs = con.execute("SELECT COUNT(*) FROM programs").fetchone()[0]
        schedules = con.execute("SELECT COUNT(*) FROM scheduled_messages WHERE paused=0").fetchone()[0]
        pending_requests = con.execute("SELECT COUNT(*) FROM student_requests WHERE status='pending'").fetchone()[0]
        upcoming_lectures = con.execute("SELECT COUNT(*) FROM lecture_schedule WHERE active=1 AND starts_at>=?", (_now().isoformat(),)).fetchone()[0]
        failed_sends = con.execute("SELECT COUNT(*) FROM scheduled_message_log WHERE status='failed' AND created_at>=?", ((_now()-timedelta(days=7)).isoformat(),)).fetchone()[0]
        by_exam = con.execute("""SELECT e.id,e.title,e.deadline,e.max_score,
            COUNT(x.student_id) AS received,
            SUM(CASE WHEN x.late=0 THEN 1 ELSE 0 END) AS ontime,
            SUM(CASE WHEN x.late=1 THEN 1 ELSE 0 END) AS late_count,
            COALESCE(SUM(x.penalty_points),0) AS penalty_total,
            COALESCE(SUM(x.late_minutes),0) AS late_minutes
            FROM exams e LEFT JOIN submissions x ON x.exam_id=e.id
            GROUP BY e.id ORDER BY e.id DESC LIMIT 8""").fetchall()
        by_supervisor = con.execute("""SELECT v.full_name,COUNT(s.telegram_id) AS students_count
            FROM supervisors v LEFT JOIN student_supervisors m ON m.supervisor_id=v.telegram_id
            LEFT JOIN students s ON s.telegram_id=m.student_id AND s.active=1
            WHERE v.active=1 GROUP BY v.telegram_id ORDER BY v.full_name""").fetchall()
    week = course_week()
    lines = [
        "📈 لوحة متابعة الدورة الذكية", "",
        f"👨‍🎓 الطلاب المعتمدون النشطون: {students}", f"👥 المشرفون المعتمدون النشطون: {supervisors}",
        f"🕓 طلبات الطلاب المنتظرة: {pending_students}", f"🕓 طلبات المشرفين المنتظرة: {pending_supervisors}",
        f"⚠️ طلاب دون مشرف: {unassigned}", "",
        f"📝 إجمالي الاختبارات: {exams}", f"📥 إجمالي الحلول المستلمة: {submissions}",
        f"✅ حلول في الموعد: {on_time}", f"⏰ حلول متأخرة: {late}",
        f"📭 حالات عدم التسليم في الاختبار المفتوح: {missing}",
        f"⌛ مجموع دقائق التأخير: {late_minutes}", f"➖ مجموع الخصومات: {penalties:g} درجة", "",
        "📚 تفصيل آخر الاختبارات:"
    ]
    if by_exam:
        for e in by_exam:
            lines.append(f"• {e['title']}: مستلم {e['received']} | في الموعد {e['ontime'] or 0} | متأخر {e['late_count'] or 0} | دقائق التأخير {e['late_minutes']} | الخصم {e['penalty_total']:g}")
    else:
        lines.append("لا توجد اختبارات مسجلة بعد.")
    lines.append("")
    lines.append("👥 توزيع الطلاب على المشرفين:")
    lines.extend([f"• {v['full_name']}: {v['students_count']} طالب" for v in by_supervisor] or ["لا توجد بيانات مشرفين."])
    lines.extend(["", f"✅ جلسات الحضور: {sessions}", f"📊 نسبة الحضور المسجلة للجلسات المغلقة: {attendance_rate:.1f}%",
                  f"📍 جلسة مفتوحة: {active_session['title'] if active_session else 'لا توجد'}",
                  f"📚 البرامج المحفوظة: {programs}/13", f"⏰ الرسائل المجدولة النشطة: {schedules}",
                  f"🗓 الأسبوع الحالي: {week if week else 'غير محدد'}",
                  f"📨 طلبات الاعتذار/التظلم المعلقة: {pending_requests}",
                  f"🎙 المحاضرات القادمة المجدولة: {upcoming_lectures}",
                  f"⚠️ إخفاقات الإرسال خلال 7 أيام: {failed_sends}", "",
                  "📊 التقرير التفصيلي: استخدم /report لتصدير Excel.",
                  "🪪 تقرير طالب محدد: /student_report TELEGRAM_ID"])
    return "\n".join(lines)[:3900]


def topic_choice_keyboard():
    rows = []
    items = list(TOPIC_LABELS.items())
    for i in range(0, len(items), 2):
        rows.append([
            InlineKeyboardButton(TOPIC_LABELS[key], callback_data=f"admin_topic:{key}")
            for key, _ in items[i:i + 2]
        ])
    rows.append([InlineKeyboardButton("❌ إلغاء", callback_data="admin_topic_cancel")])
    return InlineKeyboardMarkup(rows)


async def begin_topic_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_admin(query.from_user.id):
        await query.message.reply_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    await query.edit_message_text(
        "📨 اختر الموضوع الذي تريد إرسال رسالة إليه:",
        reply_markup=topic_choice_keyboard()
    )
    return WAITING_FOR_TOPIC_CHOICE


async def choose_send_topic(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if query.data == "admin_topic_cancel":
        context.user_data.pop("admin_topic_key", None)
        await query.edit_message_text("تم إلغاء الإرسال.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    key = query.data.split(":", 1)[1]
    if key not in TOPIC_LABELS:
        await query.edit_message_text("الموضوع غير معروف. أعد فتح لوحة المدير.")
        return ConversationHandler.END
    context.user_data["admin_topic_key"] = key
    context.user_data["admin_topic_items"] = []
    await query.edit_message_text(
        f"✍️ الموضوع المختار: {TOPIC_LABELS[key]}\n\n"
        "أرسل النصوص والصور والملفات بالترتيب. عند الانتهاء اكتب «تم»، ثم ستظهر معاينة قبل الإرسال. للإلغاء أرسل /cancel."
    )
    return WAITING_FOR_TOPIC_MESSAGE


async def preview_topic_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    msg = update.effective_message
    items = context.user_data.setdefault("admin_topic_items", [])
    if msg.text and msg.text.strip() == "تم":
        if not items:
            await msg.reply_text("لم يصل أي محتوى. أرسل نصاً أو صورة أو ملفاً أولاً.")
            return WAITING_FOR_TOPIC_MESSAGE
        key = context.user_data.get("admin_topic_key")
        if key not in TOPIC_LABELS:
            await msg.reply_text("انتهت العملية. افتح لوحة المدير وابدأ من جديد.")
            return ConversationHandler.END
        context.user_data["admin_topic_body"] = "\n".join(x.get("text_content", "") for x in items if x["item_type"] == "text")
        types = {"text":"نص", "photo":"صورة", "document":"ملف", "video":"فيديو", "audio":"صوت", "animation":"متحركة", "voice":"رسالة صوتية"}
        details = "، ".join(f"{types.get(x['item_type'],x['item_type'])} {i+1}" for i,x in enumerate(items))
        keyboard = InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ تأكيد الإرسال", callback_data="admin_topic_confirm")],
            [InlineKeyboardButton("✏️ إعادة الإدخال", callback_data="admin_topic_rewrite")],
            [InlineKeyboardButton("❌ إلغاء", callback_data="admin_topic_cancel")],
        ])
        await msg.reply_text(f"👀 معاينة الإرسال\nالموضوع: {TOPIC_LABELS[key]}\nعدد العناصر: {len(items)}\nالترتيب: {details}\n\nالنصوص:\n{context.user_data['admin_topic_body'][:2500] or 'لا توجد نصوص؛ توجد مرفقات.'}", reply_markup=keyboard)
        return WAITING_FOR_TOPIC_CONFIRM
    item = _collect_admin_content_item(msg)
    if not item:
        await msg.reply_text("أرسل نصاً أو صورة أو ملفاً، ثم اكتب «تم» عند الانتهاء.")
        return WAITING_FOR_TOPIC_MESSAGE
    items.append(item)
    await msg.reply_text(f"تم استلام العنصر رقم {len(items)}. أرسل التالي أو اكتب «تم» لمعاينة الإرسال.")
    return WAITING_FOR_TOPIC_MESSAGE


async def confirm_topic_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_admin(query.from_user.id):
        await query.edit_message_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    if query.data == "admin_topic_cancel":
        context.user_data.pop("admin_topic_key", None)
        context.user_data.pop("admin_topic_body", None)
        context.user_data.pop("admin_topic_items", None)
        await query.edit_message_text("تم إلغاء الإرسال.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    if query.data == "admin_topic_rewrite":
        context.user_data["admin_topic_items"] = []
        context.user_data.pop("admin_topic_body", None)
        await query.edit_message_text("أعد إرسال النصوص والصور والملفات، ثم اكتب «تم» لمعاينة الحزمة الجديدة.")
        return WAITING_FOR_TOPIC_MESSAGE
    key = context.user_data.get("admin_topic_key")
    items = context.user_data.get("admin_topic_items") or []
    if key not in TOPIC_LABELS or not items:
        await query.edit_message_text("انتهت بيانات الإرسال. افتح لوحة المدير وابدأ من جديد.")
        return ConversationHandler.END
    try:
        sent = await send_group_content_items(
            context, items, "إرسال من لوحة المدير",
            f"إرسال يدوي إلى {TOPIC_LABELS[key]}", key
        )
    except Exception:
        logger.exception("تعذر الإرسال من لوحة المواضيع")
        await query.edit_message_text(
            "❌ تعذر الإرسال. تحقق من صلاحيات البوت وربط المجموعة والموضوع.",
            reply_markup=admin_inline_keyboard()
        )
        return ConversationHandler.END
    context.user_data.pop("admin_topic_key", None)
    context.user_data.pop("admin_topic_body", None)
    context.user_data.pop("admin_topic_items", None)
    if sent:
        await query.edit_message_text(
            f"✅ تم إرسال الرسالة بنجاح إلى موضوع: {TOPIC_LABELS[key]}.",
            reply_markup=admin_inline_keyboard()
        )
    else:
        await query.edit_message_text(
            f"لم يُربط موضوع «{TOPIC_LABELS[key]}» بعد.\n"
            f"اربطه بإرسال /settopic {key} داخل الموضوع نفسه.",
            reply_markup=admin_inline_keyboard()
        )
    return ConversationHandler.END


async def cancel_topic_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("admin_topic_key", None)
    context.user_data.pop("admin_topic_body", None)
    context.user_data.pop("admin_topic_items", None)
    await update.effective_message.reply_text("تم إلغاء عملية الإرسال.", reply_markup=admin_inline_keyboard())
    return ConversationHandler.END


async def menu_program(update: Update, context: ContextTypes.DEFAULT_TYPE):
    week = course_week()
    if week is None:
        await update.effective_message.reply_text(
            "لم تُحدد بداية الدورة، أو أن التاريخ الحالي خارج الأسابيع الثلاثة عشر.\n"
            "يمكن للمدير تحديد البداية بالأمر /setstart YYYY-MM-DD."
        )
        return
    with db() as con:
        row = con.execute("SELECT content FROM programs WHERE week=?", (week,)).fetchone()
        package = con.execute("SELECT id FROM weekly_packages WHERE week=? AND status='complete' ORDER BY id DESC LIMIT 1", (week,)).fetchone()
        items = con.execute("SELECT * FROM weekly_package_items WHERE package_id=? ORDER BY sequence_no", (package["id"],)).fetchall() if package else []
        pdf = con.execute("SELECT file_id,file_name FROM weekly_pdfs WHERE week=?", (week,)).fetchone()
    await update.effective_message.reply_text(f"📚 المقرر الأسبوعي — الأسبوع {week}")
    if items:
        for item in items:
            if item["item_type"] == "text":
                await update.effective_message.reply_text(item["text_content"][:4096])
            elif item["item_type"] == "photo":
                await update.effective_message.reply_photo(item["file_id"], caption=item["caption"][:1024] or None)
            elif item["item_type"] == "document":
                await update.effective_message.reply_document(item["file_id"], caption=item["caption"][:1024] or None)
            elif item["item_type"] == "video":
                await update.effective_message.reply_video(item["file_id"], caption=item["caption"][:1024] or None)
            elif item["item_type"] == "audio":
                await update.effective_message.reply_audio(item["file_id"], caption=item["caption"][:1024] or None)
            elif item["item_type"] == "animation":
                await update.effective_message.reply_animation(item["file_id"], caption=item["caption"][:1024] or None)
            elif item["item_type"] == "voice":
                await update.effective_message.reply_voice(item["file_id"], caption=item["caption"][:1024] or None)
    elif row and row["content"]:
        await update.effective_message.reply_text(row["content"])
    else:
        await update.effective_message.reply_text(f"لم يُحفظ المقرر الأسبوعي للأسبوع {week} حتى الآن.")
    if pdf:
        await update.effective_message.reply_document(pdf["file_id"], filename=pdf["file_name"] or f"مرفقات-الأسبوع-{week}.pdf", caption=f"📎 مرفق PDF للأسبوع {week}")


def schedule_menu_keyboard():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📅 جدول الدورة الأسبوعي", callback_data="schedule:weekly")],
        [InlineKeyboardButton("🗓 جدول الدورة العام", callback_data="schedule:general")],
        [InlineKeyboardButton("🏠 القائمة الرئيسية", callback_data="schedule:home")],
    ])


async def menu_schedule(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text(
        "📅 اختر نوع الجدول الذي تريد الاطلاع عليه:",
        reply_markup=schedule_menu_keyboard()
    )


async def schedule_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    action = query.data.split(":", 1)[1]
    if action == "weekly":
        await query.edit_message_text(
            "📅 جدول الدورة الأسبوعي المعتمد\n\n"
            "السبت — سماع مقاطع الفيديو الخاصة بالمقرر الأسبوعي من قوائم التشغيل على يوتيوب.\n"
            f"موعد نشر المقرر الأسبوعي الذي يحدده المدير: {WEEKDAY_NAMES.get(get_setting('weekly_publish_day','sat'),'السبت')} {get_setting('weekly_publish_time','20:00')} بتوقيت مكة.\n"
            "الأحد 12:00 ظهراً — نزول الاختبار الأول.\n"
            "الأحد 22:00 — درس الزوم الأول.\n"
            "الاثنين 12:00 مساءً — آخر موعد لتسليم الاختبار الأول.\n"
            "الثلاثاء 12:00 ظهراً — نزول الاختبار الثاني.\n"
            "الثلاثاء 22:00 — درس الزوم الثاني.\n"
            "الأربعاء 12:00 مساءً — آخر موعد لتسليم الاختبار الثاني.\n"
            "الخميس 12:00 ظهراً — نزول الاختبار الثالث.\n"
            "الجمعة 12:00 مساءً — آخر موعد لتسليم الاختبار الثالث، مع الأنشطة الأسبوعية.\n"
            "يومياً 09:00 — رسالة تحفيزية.\n\n"
            "ملاحظة: حضور مجالس الزوم غير إلزامي، ويمكن سماعها مسجلة. جميع الأوقات بتوقيت مكة المكرمة.",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 جداول الدورة", callback_data="schedule:menu")]])
        )
    elif action == "general":
        # الجدول العام يُحفظ في course_section_items، بينما النسخ السابقة
        # كانت تقرأ settings فقط؛ لذلك قد يظهر القسم فارغاً رغم نجاح الحفظ.
        with db() as con:
            items = con.execute(
                "SELECT * FROM course_section_items WHERE section_key=? ORDER BY sequence_no, id",
                ("general_schedule",)
            ).fetchall()
        content = (get_setting("course_section_general_schedule", "") or "").strip()
        if items:
            await query.edit_message_text(
                "🗓 جدول الدورة العام\n\nالمعلومات والمرفقات المحفوظة بالترتيب:",
                reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 جداول الدورة", callback_data="schedule:menu")]])
            )
            for item in items:
                try:
                    kind = item["item_type"]
                    file_id = item["file_id"]
                    caption = (item["caption"] or "")[:1024] or None
                    if kind == "text":
                        text_value = (item["text_content"] or "").strip()
                        if text_value:
                            # إرسال النص على أجزاء لا تتجاوز حد Telegram.
                            for offset in range(0, len(text_value), 4000):
                                await context.bot.send_message(query.message.chat_id, text_value[offset:offset + 4000])
                    elif kind == "photo":
                        await context.bot.send_photo(query.message.chat_id, file_id, caption=caption)
                    elif kind == "document":
                        await context.bot.send_document(query.message.chat_id, file_id, caption=caption)
                    elif kind == "video":
                        await context.bot.send_video(query.message.chat_id, file_id, caption=caption)
                    elif kind == "audio":
                        await context.bot.send_audio(query.message.chat_id, file_id, caption=caption)
                    elif kind == "animation":
                        await context.bot.send_animation(query.message.chat_id, file_id, caption=caption)
                    elif kind == "voice":
                        await context.bot.send_voice(query.message.chat_id, file_id, caption=caption)
                except Exception:
                    logger.exception("تعذر عرض عنصر من جدول الدورة العام")
                    await context.bot.send_message(query.message.chat_id, "تعذر عرض أحد مرفقات الجدول العام؛ راجع سجل أخطاء البوت.")
        else:
            if not content:
                content = "لم تُضف معلومات الجدول العام بعد. أضفها من لوحة المدير ← إدارة معلومات الدورة ← جدول الدورة العام."
            await query.edit_message_text(
                f"🗓 جدول الدورة العام\n\n{content[:3900]}",
                reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 جداول الدورة", callback_data="schedule:menu")]])
            )
            # النصوص القديمة التي حُفظت قبل اعتماد جدول العناصر.
            for offset in range(3900, len(content), 4000):
                await context.bot.send_message(query.message.chat_id, content[offset:offset + 4000])
    else:
        await query.edit_message_text("📅 اختر نوع الجدول:", reply_markup=schedule_menu_keyboard())


async def menu_admin_panel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("هذه القائمة خاصة بمدير البوت.")
        return
    await update.effective_message.reply_text(
        "⚙️ لوحة إدارة الدورة\nاختر العملية المطلوبة:",
        reply_markup=admin_inline_keyboard()
    )


def build_audit_report(application):
    with db() as con:
        announcement = con.execute(
            "SELECT created_at,details,status FROM audit_log "
            "WHERE event_type='إعلان' ORDER BY id DESC LIMIT 1"
        ).fetchone()
        program = con.execute(
            "SELECT created_at,details,status FROM audit_log "
            "WHERE event_type='برنامج أسبوعي' ORDER BY id DESC LIMIT 1"
        ).fetchone()
        errors = con.execute(
            "SELECT created_at,event_type,details FROM audit_log "
            "WHERE status IN ('خطأ','فشل') ORDER BY id DESC LIMIT 5"
        ).fetchall()
    def fmt(row):
        if not row:
            return "لا توجد عمليات مسجلة بعد."
        stamp = row["created_at"].replace("T", " ")[:16]
        return f"{stamp} | {row['status']}\n{row['details']}"
    lines = ["🧾 سجل عمليات منظم الدورة", "", "📢 آخر إعلان:", fmt(announcement),
             "", "📚 آخر برنامج أسبوعي منشور:", fmt(program), "",
             "⏰ المواعيد القادمة (توقيت مكة):"]
    scheduler = application.bot_data.get("scheduler")
    jobs = scheduler.get_jobs() if scheduler else []
    upcoming = []
    for job in jobs:
        next_run = job.next_run_time
        if next_run:
            upcoming.append((next_run, job.id))
    for next_run, job_id in sorted(upcoming, key=lambda x: x[0])[:6]:
        labels = {
            "weekly_program": "المقرر الأسبوعي", "exam_sunday": "الاختبار الأول الأحد 12:00",
            "zoom_sunday": "درس الزوم الأول الأحد 22:00", "deadline_monday": "نهاية الاختبار الأول الاثنين 00:00",
            "exam_tuesday": "الاختبار الثاني الثلاثاء 12:00", "zoom_tuesday": "درس الزوم الثاني الثلاثاء 22:00",
            "deadline_wednesday": "نهاية الاختبار الثاني الأربعاء 00:00", "exam_thursday": "الاختبار الثالث الخميس 12:00",
            "deadline_friday": "نهاية الاختبار الثالث الجمعة 00:00", "reminder_exam1": "تذكير الاختبار الأول",
            "reminder_exam2": "تذكير الاختبار الثاني", "reminder_exam3": "تذكير الاختبار الثالث", "daily_motivation": "الرسالة التحفيزية"
        }
        lines.append(f"• {labels.get(job_id, job_id)}: {next_run.astimezone(TIMEZONE).strftime('%Y-%m-%d %H:%M')}")
    if not upcoming:
        lines.append("لا توجد مواعيد مجدولة متاحة حالياً.")
    lines.extend(["", "⚠️ آخر الأخطاء:"])
    if errors:
        for row in errors:
            stamp = row["created_at"].replace("T", " ")[:16]
            lines.append(f"• {stamp} | {row['event_type']}: {row['details'][:220]}")
    else:
        lines.append("لا توجد أخطاء مسجلة.")
    return "\n".join(lines)[:3900]


async def admin_management_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    action = q.data
    if action in ("admin_manage_students", "admin_manage_supervisors", "admin_manage_back") or action.startswith(("approve_student:", "approve_supervisor:", "student_card:", "supervisor_card:")):
        allowed = has_role(q.from_user.id, "registration")
    else:
        allowed = is_admin(q.from_user.id)
    if not allowed:
        return await q.edit_message_text("ليست لديك الصلاحية اللازمة لهذه الوظيفة.")
    if action == "admin_excel_import":
        return await begin_excel_import(update,context)
    if action == "admin_manage_back":
        if is_admin(q.from_user.id):
            return await q.edit_message_text("⚙️ لوحة إدارة الدورة", reply_markup=admin_inline_keyboard())
        return await q.edit_message_text("👥 الطلاب والمشرفون",reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🎓 إدارة الطلاب",callback_data="admin_manage_students")],[InlineKeyboardButton("👨‍🏫 إدارة المشرفين",callback_data="admin_manage_supervisors")]]))
    if action == "admin_manage_students":
        with db() as con:
            rows = con.execute("SELECT telegram_id,full_name,registration_status,academic_number FROM students ORDER BY created_at DESC LIMIT 20").fetchall()
        buttons=[]; lines=["🎓 إدارة الطلاب — أحدث 20 طلباً/سجلاً:"]
        for r in rows:
            lines.append(f"• {r['full_name']} | {r['registration_status']} | ID {r['telegram_id']}")
            buttons.append([InlineKeyboardButton(f"بطاقة {r['full_name'][:22]}", callback_data=f"student_card:{r['telegram_id']}")])
            if r['registration_status'] != 'approved':
                buttons.append([InlineKeyboardButton(f"اعتماد {r['full_name'][:22]}", callback_data=f"approve_student:{r['telegram_id']}")])
            else:
                buttons.append([InlineKeyboardButton(f"إيقاف {r['full_name'][:22]}", callback_data=f"deactivate_student:{r['telegram_id']}")])
        buttons += [[InlineKeyboardButton("📊 توزيع الطلاب", callback_data="admin_manage_distribution")], [InlineKeyboardButton("🔙 رجوع", callback_data="admin_students_help")]]
        return await q.edit_message_text("\n".join(lines)[:3900] if rows else "لا توجد طلبات أو سجلات طلاب.", reply_markup=InlineKeyboardMarkup(buttons))
    if action == "admin_manage_supervisors":
        with db() as con:
            rows = con.execute("SELECT telegram_id,full_name,registration_status,active,gender,title FROM supervisors ORDER BY created_at DESC LIMIT 20").fetchall()
        buttons=[]; lines=["👨‍🏫 إدارة المشرفين والمشرفات — أحدث 20 سجلاً:"]
        for r in rows:
            lines.append(f"• {r['full_name']} | {r['registration_status']} | {'نشط' if r['active'] else 'غير نشط'} | ID {r['telegram_id']}")
            buttons.append([InlineKeyboardButton(f"بطاقة {r['full_name'][:22]}", callback_data=f"supervisor_card:{r['telegram_id']}")])
            if not r['active']:
                buttons.append([InlineKeyboardButton(f"اعتماد {r['full_name'][:22]}", callback_data=f"approve_supervisor:{r['telegram_id']}")])
            else:
                buttons.append([InlineKeyboardButton(f"إيقاف {r['full_name'][:22]}", callback_data=f"deactivate_supervisor:{r['telegram_id']}")])
        buttons += [[InlineKeyboardButton("🔙 رجوع", callback_data="admin_students_help")]]
        return await q.edit_message_text("\n".join(lines)[:3900] if rows else "لا توجد طلبات أو سجلات مشرفين.", reply_markup=InlineKeyboardMarkup(buttons))
    if action == "admin_manage_distribution":
        with db() as con:
            groups = con.execute("SELECT group_no,supervisor_id,reviewer_id FROM course_groups ORDER BY group_no").fetchall()
            unassigned = con.execute("SELECT COUNT(*) FROM students s LEFT JOIN student_groups g ON g.student_id=s.telegram_id WHERE s.active=1 AND g.student_id IS NULL").fetchone()[0]
        lines=["📊 توزيع الطلاب على المشرفين والمراجعين", f"الطلاب الذين لم يُلحقوا بمجموعة: {unassigned}", "", "المجموعات:"]
        for g in groups:
            lines.append(f"• المجموعة {g['group_no']} — المشرف: {g['supervisor_id'] or 'غير معين'} — المراجع: {g['reviewer_id'] or 'غير معين'}")
        lines += ["", "أوامر التوزيع:", "/addgroup رقم_المجموعة", "/groupstaff رقم_المجموعة معرّف_المشرف معرّف_المراجع", "/assigngroup معرّف_الطالب رقم_المجموعة", "/report لتصدير Excel."]
        return await q.edit_message_text("\n".join(lines)[:3900], reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 رجوع", callback_data="admin_students_help")]]))
    if action.startswith("student_card:"):
        tid=int(action.split(":",1)[1])
        with db() as con:
            r=con.execute("SELECT * FROM students WHERE telegram_id=?",(tid,)).fetchone()
            history=con.execute("SELECT action,details,created_at FROM entity_change_log WHERE entity_type='student' AND entity_id=? ORDER BY id DESC LIMIT 5",(tid,)).fetchall()
        if not r: return await q.edit_message_text("الطالب غير موجود.")
        with db() as con:
            doc = con.execute("SELECT file_name,telegram_file_id,drive_web_view_link,review_status FROM student_documents WHERE student_id=? AND document_type='faraid_license'", (tid,)).fetchone()
        hist="\n".join(f"• {h['created_at'][:16]} — {h['action']} {h['details']}" for h in history) or "لا توجد تغييرات مسجلة."
        text=(f"🪪 بطاقة الطالب\nرقم التسجيل: {r['registration_no']}\nالاسم الثلاثي: {r['full_name']}\nرقم واتساب: {r['phone']}\nالجنسية: {r['nationality']}\nالإقامة الحالية: {r['residence_country']} - {r['residence_city']}\nمحل الميلاد: {r['birth_place']}\nعام الميلاد: {r['birth_year']}\nاللغة الأم: {r['mother_tongue']}\nاللغات الأخرى: {r['other_languages']}\nالعمل/الوظيفة: {r['occupation']}\nالجنس: {r['gender']}\nاللقب: {r['title']}\nمزامنة Google Sheets: {_sync_status_ar(r['sheet_sync_status'])}\nالمؤهل الدراسي: {r['study_level']}\nالمستوى الدراسي الحالي: {r['education_stage']}\nمستوى الفرائض: {r['faraid_level']}\nالدراسة السابقة: {r['studied_faraid']}\nالدورات: {r['faraid_courses']}\nالرقم الأكاديمي: {r['academic_number']}\nالمشرف المذكور: {r['supervisor_name']}\nالإقرار: {r['declaration']}\nالحالة: {r['registration_status']}\nTelegram ID: {tid}\n\nسجل التغييرات:\n{hist}")
        return await q.edit_message_text(text[:3900],reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إدارة الطلاب",callback_data="admin_manage_students")]]))
    if action.startswith("supervisor_card:"):
        tid=int(action.split(":",1)[1])
        with db() as con:
            r=con.execute("SELECT * FROM supervisors WHERE telegram_id=?",(tid,)).fetchone()
            count=con.execute("SELECT COUNT(*) FROM student_supervisors WHERE supervisor_id=?",(tid,)).fetchone()[0]
            history=con.execute("SELECT action,details,created_at FROM entity_change_log WHERE entity_type='supervisor' AND entity_id=? ORDER BY id DESC LIMIT 5",(tid,)).fetchall()
        if not r: return await q.edit_message_text("المشرف غير موجود.")
        hist="\n".join(f"• {h['created_at'][:16]} — {h['action']} {h['details']}" for h in history) or "لا توجد تغييرات مسجلة."
        text=(f"🪪 بطاقة المشرف/المشرفة\nالاسم: {r['full_name']}\nالجنس: {r['gender']}\nاللقب: {r['title']}\nالهاتف: {r['phone']}\nالجنسية: {r['nationality']}\nالإقامة: {r['residence_country']} - {r['residence_city']}\nالتخصص: {r['specialization']}\nالمؤهل الأكاديمي: {r['academic_qualification']}\nالتأهيل في الفرائض: {r['faraid_qualification']}\nالمهمة: {r['duty']}\nاللجنة: {r['committee']}\nالخبرة: {r['experience']}\nمزامنة Google Sheets: {_sync_status_ar(r['sheet_sync_status'])}\nالطلاب المسندون: {count}\nالحالة: {r['registration_status']}\nTelegram ID: {tid}\n\nسجل التغييرات:\n{hist}")
        return await q.edit_message_text(text[:3900],reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 إدارة المشرفين",callback_data="admin_manage_supervisors")]]))
    if action.startswith("approve_student:"):
        tid=int(action.split(":",1)[1])
        with db() as con: con.execute("UPDATE students SET registration_status='approved',active=1 WHERE telegram_id=?",(tid,))
        log_event("اعتماد طالب","نجاح",f"student_id={tid}")
        log_entity_change("student",tid,"اعتماد",q.from_user.id)
        try: await context.bot.send_message(tid,"✅ تم اعتماد تسجيلك في الدورة.")
        except Exception: pass
        return await q.edit_message_text("تم اعتماد الطالب.", reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🎓 إدارة الطلاب",callback_data="admin_manage_students")]]))
    if action.startswith("approve_supervisor:"):
        tid=int(action.split(":",1)[1])
        with db() as con: con.execute("UPDATE supervisors SET registration_status='approved',active=1 WHERE telegram_id=?",(tid,))
        log_event("اعتماد مشرف","نجاح",f"supervisor_id={tid}")
        log_entity_change("supervisor",tid,"اعتماد",q.from_user.id)
        try: await context.bot.send_message(tid,"✅ تم اعتماد حسابك مشرفاً/مشرفةً في الدورة.")
        except Exception: pass
        return await q.edit_message_text("تم اعتماد المشرف/المشرفة.", reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("👨‍🏫 إدارة المشرفين",callback_data="admin_manage_supervisors")]]))
    if action.startswith("deactivate_student:"):
        tid=int(action.split(":",1)[1])
        with db() as con: con.execute("UPDATE students SET active=0 WHERE telegram_id=?",(tid,))
        log_entity_change("student",tid,"إيقاف",q.from_user.id)
        return await q.edit_message_text("تم إيقاف الطالب.", reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🎓 إدارة الطلاب",callback_data="admin_manage_students")]]))
    if action.startswith("deactivate_supervisor:"):
        tid=int(action.split(":",1)[1])
        with db() as con: con.execute("UPDATE supervisors SET active=0 WHERE telegram_id=?",(tid,))
        log_entity_change("supervisor",tid,"إيقاف",q.from_user.id)
        return await q.edit_message_text("تم إيقاف المشرف/المشرفة.", reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("👨‍🏫 إدارة المشرفين",callback_data="admin_manage_supervisors")]]))


async def admin_panel_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    action = query.data
    if not is_admin(query.from_user.id) and not (action == "admin_students_help" and has_role(query.from_user.id, "registration")):
        await query.edit_message_text("هذه القائمة خاصة بمدير البوت أو صاحب صلاحية التسجيل.")
        return
    if action == "admin_dashboard":
        await query.edit_message_text(build_admin_dashboard(), reply_markup=admin_inline_keyboard())
    elif action == "admin_registration_dashboard":
        await query.edit_message_text(build_registration_dashboard(), reply_markup=admin_inline_keyboard())
    elif action == "admin_audit":
        report = build_audit_report(context.application)
        await query.edit_message_text(report, reply_markup=admin_inline_keyboard())
    elif action == "admin_status":
        group = current_group_id()
        start_date = get_setting("course_start_date", "لم يحدد")
        week = course_week()
        with db() as con:
            count = con.execute("SELECT COUNT(*) AS n FROM programs").fetchone()["n"]
        text = (
            "📊 حالة منظم الدورة\n\n"
            f"المجموعة: {group if group else 'غير مربوطة'}\n"
            f"بداية الدورة: {start_date}\n"
            f"الأسبوع الحالي: {week if week else 'غير محدد أو خارج الأسابيع الـ13'}\n"
            f"البرامج المحفوظة: {count}/13\n"
            "التوقيت: مكة المكرمة\n"
            f"المقرر الأسبوعي: {WEEKDAY_NAMES.get(get_setting('weekly_publish_day','sat'),'السبت')} {get_setting('weekly_publish_time','20:00')}\n"
            "الاختبارات: الأحد/الثلاثاء/الخميس 12:00\n"
            "دروس الزوم: الأحد والثلاثاء 22:00\n"
            "مواعيد التسليم: منتصف ليل الاثنين/الأربعاء/الجمعة (00:00 في اليوم التالي)\n"
            "التحفيز اليومي: 09:00"
        )
        await query.edit_message_text(text, reply_markup=admin_inline_keyboard())
    elif action == "admin_group_help":
        await query.edit_message_text(
            "🔗 لربط مجموعة الدورة:\n1. أضف البوت إلى المجموعة واجعله مشرفاً.\n"
            "2. أرسل /setgroup داخل المجموعة من حساب المدير.\n"
            "3. أنشئ موضوعات الدورة المعتمدة، ثم ادخل كل موضوع وأرسل /settopic KEY.\n"
            "المفاتيح: announcements, weekly, exams, solutions, lectures, motivation, course_info, discussions، وبقية مفاتيح الموضوعات المعتمدة في README.\n"
            "لعرض حالة الربط أرسل /topics.",
            reply_markup=admin_inline_keyboard()
        )
    elif action == "admin_students_help":
        await query.edit_message_text(
            "👥 الطلاب والمشرفون\nاختر القسم الذي تريد إدارته:",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("🎓 إدارة الطلاب", callback_data="admin_manage_students")],
                [InlineKeyboardButton("👨‍🏫 إدارة المشرفين", callback_data="admin_manage_supervisors")],
                [InlineKeyboardButton("📊 توزيع الطلاب على المشرفين والمراجعين", callback_data="admin_manage_distribution")],
                [InlineKeyboardButton("📥 استيراد الطلاب والمجموعات من Excel", callback_data="admin_excel_import")],
                [InlineKeyboardButton("🔙 لوحة المدير", callback_data="admin_manage_back")]
            ])
        )
    elif action == "admin_exam_attendance_help":
        await query.edit_message_text(
            "🧪 الاختبارات والحضور\n"
            "• بدء حضور: /attendance_start عنوان المحاضرة\n"
            "• ينقر الطالب زر تسجيل الحضور أو يرسل /present.\n"
            "• يسجل الطالب الانصراف بالأمر /leave لحساب مدة الحضور.\n"
            "• إغلاق الحضور: /attendance_end\n"
            "• إنشاء اختبار: /newexam اسم الاختبار | YYYY-MM-DD HH:MM\n"
            "• الطالب يرسل /submit ثم يرفق ملف PDF.\n"
            "يسجل النظام وقت التسليم ويحدد المتأخر، ويحوّل الحل للمشرف المرتبط إن كان قد بدأ محادثة مع البوت.",
            reply_markup=admin_inline_keyboard()
        )
    elif action == "admin_backup_help":
        await query.edit_message_text(
            "🛡 النسخ الاحتياطي والتقارير\n"
            "• تقرير Excel: /report\n"
            "• نسخة احتياطية فورية: /backup\n"
            "• استعادة نسخة كاملة (استبدال): /restore ثم أرسل ملف ZIP الاحتياطي (قاعدة البيانات والمرفقات)\n"
            "• يمكن أيضاً استعادة ملف SQLite قديم، لكنه لا يحتوي المرفقات\n"
            "• دمج نسخة قديمة مع البيانات الحالية دون استبدالها: /merge ثم أرسل ملف SQLite، راجع الملخص، ثم /mergeconfirm\n"
            "• إلغاء أي عملية: /cancel\n"
            "• تُرسل نسخة ZIP يومية كاملة إلى حسابات المدير عند الساعة 03:15 بتوقيت مكة، وتشمل قاعدة البيانات والمرفقات التي يتيح Telegram تنزيلها.\n"
            "• تُفحص سلامة ZIP وقاعدة البيانات قبل الإرسال؛ إذا تعذر تنزيل أي مرفق تُلغى النسخة ويُرسل تنبيه، ولا تُرسل نسخة ناقصة.\n"
            "• /restore يستعيد قاعدة البيانات ويستخرج المرفقات إلى مجلد restored_attachments (أو BACKUP_ATTACHMENTS_DIR).\n"
            "تنبيه: هذه النسخة تحفظ ملفات المرفقات فعلياً، لكن معرّفات Telegram تبقى كما هي؛ يجب الاحتفاظ بالنسخة خارج الاستضافة.",
            reply_markup=admin_inline_keyboard()
        )
    elif action == "admin_start_help":
        await query.edit_message_text(
            "🗓 لتحديد بداية الدورة أرسل في المحادثة الخاصة مع البوت:\n"
            "/setstart 2027-01-02\nاستبدل التاريخ بتاريخ بداية الأسبوع الأول.",
            reply_markup=admin_inline_keyboard()
        )
    elif action == "admin_close":
        await query.edit_message_text("أُغلقت لوحة الإدارة.")


def course_edit_keyboard():
    rows = []
    items = list(COURSE_SECTIONS.items())
    for i in range(0, len(items), 2):
        rows.append([
            InlineKeyboardButton(COURSE_SECTIONS[key][0], callback_data=f"course_edit:{key}")
            for key, _ in items[i:i + 2]
        ])
    rows.append([InlineKeyboardButton("📄 رفع / استبدال خطة الدورة PDF", callback_data="course_plan_pdf_upload")])
    rows.append([InlineKeyboardButton("إلغاء", callback_data="course_edit_cancel")])
    return InlineKeyboardMarkup(rows)


async def begin_course_plan_pdf_upload(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_admin(query.from_user.id):
        await query.message.reply_text("رفع خطة الدورة متاح لمدير البوت فقط.")
        return ConversationHandler.END
    with db() as con:
        old = con.execute("SELECT file_name FROM course_plan_pdf WHERE id=1").fetchone()
    prompt = "📄 أرسل الآن ملف خطة الدورة بصيغة PDF كمستند. سيظهر للطلاب من زر «خطة الدورة (PDF)» ضمن التعريف بالدورة."
    if old:
        prompt += f"\n\nالملف الحالي: {old['file_name']}، وسيُستبدل بعد استلام الملف الجديد بنجاح."
    prompt += "\nللإلغاء أرسل /cancel."
    await query.message.reply_text(prompt)
    return WAITING_FOR_COURSE_PLAN_PDF


async def receive_course_plan_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("رفع خطة الدورة متاح لمدير البوت فقط.")
        return ConversationHandler.END
    msg = update.effective_message
    doc = msg.document
    if not doc or (doc.mime_type != "application/pdf" and not (doc.file_name or "").lower().endswith(".pdf")):
        await msg.reply_text("الملف غير مقبول. أرسل خطة الدورة كمستند PDF، وليس كصورة.")
        return WAITING_FOR_COURSE_PLAN_PDF
    if doc.file_size and doc.file_size > 20 * 1024 * 1024:
        await msg.reply_text("حجم الملف يتجاوز 20 ميغابايت. أرسل ملف PDF أصغر.")
        return WAITING_FOR_COURSE_PLAN_PDF
    file_name = doc.file_name or "خطة الدورة.pdf"
    try:
        with db() as con:
            con.execute(
                "INSERT INTO course_plan_pdf(id,file_id,file_name,mime_type,updated_at,updated_by) VALUES(1,?,?,?,?,?) "
                "ON CONFLICT(id) DO UPDATE SET file_id=excluded.file_id,file_name=excluded.file_name, "
                "mime_type=excluded.mime_type,updated_at=excluded.updated_at,updated_by=excluded.updated_by",
                (doc.file_id, file_name, doc.mime_type or "application/pdf", _now().isoformat(), update.effective_user.id)
            )
        with db() as con:
            saved = con.execute("SELECT file_id,file_name FROM course_plan_pdf WHERE id=1").fetchone()
        if not saved or saved["file_id"] != doc.file_id:
            raise RuntimeError("تعذر التحقق من حفظ ملف خطة الدورة")
        log_event("تحديث خطة الدورة PDF", "نجاح", file_name)
        await msg.reply_text("✅ تم حفظ خطة الدورة والتحقق منها. سيظهر للطلاب زر «📄 خطة الدورة (PDF)» ضمن «التعريف بالدورة».")
        return ConversationHandler.END
    except Exception:
        logger.exception("تعذر حفظ ملف خطة الدورة PDF")
        await msg.reply_text("تعذر حفظ ملف الخطة. لم يتم تأكيد الاستبدال؛ أعد إرسال الملف للمحاولة.")
        return WAITING_FOR_COURSE_PLAN_PDF


async def cancel_course_plan_pdf_upload(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.effective_message.reply_text("تم إلغاء رفع خطة الدورة، ولم يتغير الملف المحفوظ.")
    return ConversationHandler.END


async def begin_course_info_edit(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_admin(query.from_user.id):
        await query.message.reply_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    await query.message.reply_text(
        "📝 إدارة معلومات الدورة\n\nاختر القسم الذي تريد إضافة معلوماته أو تعديلها:",
        reply_markup=course_edit_keyboard()
    )
    return WAITING_FOR_COURSE_SECTION


async def choose_course_section(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if query.data == "course_edit_cancel":
        await query.edit_message_text("تم إلغاء تعديل معلومات الدورة.")
        return ConversationHandler.END
    key = query.data.split(":", 1)[1]
    if key not in COURSE_SECTIONS:
        await query.edit_message_text("القسم غير معروف. أعد المحاولة من لوحة المدير.")
        return ConversationHandler.END
    context.user_data["course_section_key"] = key
    title, default_content = COURSE_SECTIONS[key]
    current = get_setting(f"course_section_{key}", "")
    context.user_data["course_section_items"] = []
    message = f"أرسل محتوى قسم: {title}. يمكنك إرسال نصوص وصور وملفات متتابعة بأي ترتيب. عند الانتهاء اكتب «تم» ليُحفظ المحتوى."
    if current:
        message += f"\n\nيوجد نص سابق محفوظ. عند اعتماد المحتوى الجديد سيُستبدل محتوى هذا القسم فقط، دون التأثير على بقية الأقسام."
    else:
        message += f"\n\nلا توجد معلومات مخصصة محفوظة بعد.\nالوصف الافتراضي: {default_content}"
    message += "\n\nللإلغاء أرسل /cancel."
    await query.edit_message_text(message)
    return WAITING_FOR_COURSE_CONTENT


async def save_course_section(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    msg = update.effective_message
    key = context.user_data.get("course_section_key")
    if not key or key not in COURSE_SECTIONS:
        await msg.reply_text("انتهت العملية. افتح إدارة معلومات الدورة من لوحة المدير.")
        return ConversationHandler.END
    items = context.user_data.setdefault("course_section_items", [])
    if msg.text and msg.text.strip() == "تم":
        if not items:
            await msg.reply_text("لم يصل أي محتوى بعد. أرسل نصاً أو صورة أو ملفاً أولاً، ثم اكتب «تم».")
            return WAITING_FOR_COURSE_CONTENT
        try:
            with db() as con:
                con.execute("DELETE FROM course_section_items WHERE section_key=?", (key,))
                for index, item in enumerate(items, 1):
                    con.execute("""INSERT INTO course_section_items
                        (section_key,sequence_no,item_type,text_content,file_id,file_name,mime_type,caption,created_at)
                        VALUES(?,?,?,?,?,?,?,?,?)""",
                        (key,index,item["item_type"],item.get("text_content",""),item.get("file_id",""),
                         item.get("file_name",""),item.get("mime_type",""),item.get("caption",""),_now().isoformat()))
                text_content = "\n\n".join(x.get("text_content","") for x in items if x["item_type"] == "text")
                con.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                            (f"course_section_{key}",text_content))
            # تحقق مستقل بعد إتمام المعاملة حتى لا نعلن نجاحاً دون ثبوت الحفظ.
            with db() as verify_con:
                saved_count = verify_con.execute(
                    "SELECT COUNT(*) FROM course_section_items WHERE section_key=?", (key,)
                ).fetchone()[0]
                saved_text = verify_con.execute(
                    "SELECT value FROM settings WHERE key=?", (f"course_section_{key}",)
                ).fetchone()
            if saved_count != len(items) or saved_text is None:
                raise RuntimeError(f"تحقق الحفظ غير مكتمل: {saved_count}/{len(items)}")
        except Exception:
            logger.exception("تعذر حفظ وسائط قسم الدورة %s", key)
            await msg.reply_text("تعذر حفظ المحتوى. بقيت العناصر في الجلسة؛ أعد كتابة «تم» للمحاولة.")
            return WAITING_FOR_COURSE_CONTENT
        title = COURSE_SECTIONS[key][0]
        count = len(items)
        context.user_data.pop("course_section_key", None)
        context.user_data.pop("course_section_items", None)
        log_event("تحديث معلومات الدورة", "نجاح", f"{title} | {count} عنصر")
        await msg.reply_text(f"✅ تم حفظ محتوى قسم {title} والتحقق من وجوده في قاعدة البيانات.\nعدد العناصر المحفوظة: {count}.\nيمكنك استعراضه من زر «جدول الدورة العام» أو تعديل هذا القسم لاحقاً.")
        return ConversationHandler.END

    item = _collect_admin_content_item(msg)
    if not item:
        await msg.reply_text("أرسل نصاً أو صورة أو ملفاً أو مقطعاً صوتياً/مرئياً، ثم اكتب «تم» عند الانتهاء.")
        return WAITING_FOR_COURSE_CONTENT
    items.append(item)
    context.user_data["course_section_items"] = items
    await msg.reply_text(f"تم استلام العنصر رقم {len(items)}. أرسل عنصراً آخر أو اكتب «تم» للحفظ.")
    return WAITING_FOR_COURSE_CONTENT


async def cancel_course_edit(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("course_section_key", None)
    context.user_data.pop("course_section_items", None)
    await update.effective_message.reply_text("تم إلغاء تعديل معلومات الدورة.")
    return ConversationHandler.END


async def begin_announcement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    if not is_admin(query.from_user.id):
        await query.message.reply_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    context.user_data["announcement_items"] = []
    await query.message.reply_text(
        "📢 أرسل محتوى الإعلان: نصوصاً وصوراً وملفات بالترتيب الذي تريده.\n"
        "عند الانتهاء اكتب «تم» لنشر الإعلان في موضوع الإعلانات.\nللإلغاء أرسل /cancel."
    )
    return WAITING_FOR_ANNOUNCEMENT


async def save_announcement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        await update.effective_message.reply_text("هذه الخاصية متاحة لمدير البوت فقط.")
        return ConversationHandler.END
    msg = update.effective_message
    items = context.user_data.setdefault("announcement_items", [])
    if msg.text and msg.text.strip() == "تم":
        if not items:
            await msg.reply_text("لم يصل أي محتوى بعد. أرسل نصاً أو صورة أو ملفاً ثم اكتب «تم».")
            return WAITING_FOR_ANNOUNCEMENT
        try:
            sent = await send_group_content_items(context, items, "إعلان", "إعلان من لوحة المدير", "announcements")
        except Exception:
            logger.exception("تعذر إرسال الإعلان متعدد الوسائط")
            await msg.reply_text("تعذر إرسال الإعلان كاملاً. راجع سجل الأخطاء؛ لا تعاود الإرسال قبل التحقق من العناصر التي وصلت.")
            return WAITING_FOR_ANNOUNCEMENT
        context.user_data.pop("announcement_items", None)
        await msg.reply_text("✅ تم إرسال الإعلان." if sent else "لم يُربط موضوع الإعلانات. أرسل /settopic announcements داخل موضوع الإعلانات.")
        return ConversationHandler.END
    item = _collect_admin_content_item(msg)
    if not item:
        await msg.reply_text("أرسل نصاً أو صورة أو ملفاً، ثم اكتب «تم» عند الانتهاء.")
        return WAITING_FOR_ANNOUNCEMENT
    items.append(item)
    await msg.reply_text(f"تم استلام العنصر رقم {len(items)}. أرسل التالي أو اكتب «تم» للنشر.")
    return WAITING_FOR_ANNOUNCEMENT


async def menu_text_router(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (update.effective_message.text or "").strip()
    if text == "مشرف 1" and update.effective_chat and update.effective_chat.type == "private":
        await show_supervisor_portal(update, context)
    elif text == "🗂 ملفي الدراسي":
        await student_portal(update, context)
    elif text == "📨 طلب اعتذار/تظلم":
        await update.effective_message.reply_text("للاعتذار استخدم /excuse، وللتظلم استخدم /appeal في الخاص.")
    elif text == "📚 المقرر الأسبوعي الحالي":
        await menu_program(update, context)
    elif text == "📅 جدول الدورة":
        await menu_schedule(update, context)
    elif text == "❓ المساعدة":
        await help_command(update, context)
    elif text == "ℹ️ التعريف بالدورة":
        await show_course_about(update, context)
    elif text == "📝 تسليم الحل":
        await submit_command(update, context)
    elif text == "✅ تسجيل الحضور":
        await attendance_present(update, context)
    elif text == "💬 الاستفسارات والنقاشات":
        await update.effective_message.reply_text(
            "💬 للاستفسارات والمناقشات العلمية، يرجى الدخول إلى مجموعة الدورة واستخدام موضوع «الاستفسارات والنقاشات».\n"
            "يمكنك إرسال سؤالك هناك ليطلع عليه المشرفون وأعضاء هيئة التدريس."
        )
    elif text == "⚙️ لوحة المدير":
        await menu_admin_panel(update, context)


# -------------------- بوابة الطالب والاعتذارات والتظلمات --------------------
REQUEST_DETAILS = 81

async def student_portal(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    with db() as con:
        student = con.execute("SELECT * FROM students WHERE telegram_id=?", (user.id,)).fetchone()
        if not student:
            return await update.effective_message.reply_text("لا يوجد طلب تسجيل مرتبط بحسابك. ابدأ من زر التسجيل في الدورة.")
        attendance = con.execute("""SELECT COUNT(*) total,
            SUM(CASE WHEN left_at IS NOT NULL THEN 1 ELSE 0 END) left_count
            FROM attendance_records WHERE student_id=?""", (user.id,)).fetchone()
        exams = con.execute("SELECT COUNT(*) FROM exams WHERE active=1").fetchone()[0]
        submitted = con.execute("SELECT COUNT(*) FROM submissions WHERE student_id=?", (user.id,)).fetchone()[0]
        late = con.execute("SELECT COUNT(*) FROM submissions WHERE student_id=? AND late=1", (user.id,)).fetchone()[0]
        pending = con.execute("SELECT COUNT(*) FROM student_requests WHERE student_id=? AND status='pending'", (user.id,)).fetchone()[0]
        requests = con.execute("SELECT request_type,subject,status,decision FROM student_requests WHERE student_id=? ORDER BY id DESC LIMIT 5", (user.id,)).fetchall()
        group = con.execute("SELECT group_no FROM student_groups WHERE student_id=?", (user.id,)).fetchone()
        supervisor = con.execute("SELECT v.full_name FROM student_supervisors m JOIN supervisors v ON v.telegram_id=m.supervisor_id WHERE m.student_id=?", (user.id,)).fetchone()
    status = student['registration_status'] or ('approved' if student['active'] else 'pending')
    status_ar = {'approved':'معتمد','pending':'بانتظار الاعتماد','rejected':'مرفوض'}.get(status,status)
    lines = [f"🗂 ملفي الدراسي", f"الاسم: {student['full_name']}", f"حالة التسجيل: {status_ar}",
             f"المجموعة: {group['group_no'] if group else 'لم تحدد بعد'}",
             f"المشرف: {supervisor['full_name'] if supervisor else 'لم يحدد بعد'}",
             f"الحضور المسجل: {attendance['total'] or 0}",
             f"الاختبارات النشطة: {exams}", f"التسليمات: {submitted} (المتأخرة: {late})",
             f"الطلبات المعلقة: {pending}"]
    if requests:
        lines.append("\nآخر الطلبات:")
        for r in requests:
            lines.append(f"• {r['request_type']}: {r['subject']} — {r['status']}")
            if r['decision']:
                lines.append(f"  رد الإدارة: {r['decision']}")
    lines.append("\nملاحظة: لا يعرض هذا الملف درجات التصحيح أو ملاحظات المراجع؛ فهي مخصصة للمشرف ومسؤولي المراجعة فقط.")
    await update.effective_message.reply_text("\n".join(lines))

async def request_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not update.effective_user:
        return ConversationHandler.END
    if not update.effective_chat or update.effective_chat.type != 'private':
        await update.effective_message.reply_text("أرسل الطلب في المحادثة الخاصة مع البوت حفاظاً على خصوصيتك.")
        return ConversationHandler.END
    if context.args:
        kind = context.args[0].strip().lower()
    else:
        command = (update.effective_message.text or "").split()[0].split("@")[0].lstrip("/").lower()
        kind = "excuse" if command == "excuse" else "appeal" if command == "appeal" else ""
    if not kind:
        await update.effective_message.reply_text("حدد نوع الطلب باستخدام /excuse أو /appeal")
        return ConversationHandler.END
    if kind not in ('اعتذار','تظلم','excuse','appeal'):
        await update.effective_message.reply_text("النوع غير معروف. استخدم /excuse أو /appeal")
        return ConversationHandler.END
    context.user_data['student_request_type'] = 'اعتذار' if kind in ('اعتذار','excuse') else 'تظلم'
    await update.effective_message.reply_text("اكتب عنوان الطلب ثم علامة | ثم التفاصيل. مثال: غياب محاضرة | أرجو قبول اعتذاري بسبب ظرف طارئ.\nأرسل /cancel للإلغاء.")
    return REQUEST_DETAILS

async def request_collect(update: Update, context: ContextTypes.DEFAULT_TYPE):
    raw = (update.effective_message.text or '').strip()
    if '|' not in raw:
        await update.effective_message.reply_text("يرجى كتابة العنوان والتفاصيل وبينهما علامة |.")
        return REQUEST_DETAILS
    subject, details = [x.strip() for x in raw.split('|',1)]
    if not subject or not details:
        await update.effective_message.reply_text("العنوان والتفاصيل مطلوبان. أعد الإرسال بالصيغة: العنوان | التفاصيل")
        return REQUEST_DETAILS
    user = update.effective_user
    request_type = context.user_data.pop('student_request_type','طلب')
    with db() as con:
        exists = con.execute("SELECT 1 FROM students WHERE telegram_id=?",(user.id,)).fetchone()
        if not exists:
            await update.effective_message.reply_text("لا يوجد تسجيل طالب مرتبط بحسابك. أكمل التسجيل أولاً.")
            return ConversationHandler.END
        cur = con.execute("INSERT INTO student_requests(student_id,request_type,subject,details,created_at) VALUES(?,?,?,?,?)",
                          (user.id,request_type,subject,details,_now().isoformat()))
        request_id = cur.lastrowid
    log_event("طلب طالب", "بانتظار المراجعة", f"request_id={request_id}; student={user.id}")
    await update.effective_message.reply_text(f"✅ استُلم طلبك رقم {request_id} وأُحيل إلى الإدارة للمراجعة. لا يعني الاستلام قبول الطلب.")
    for admin_id in ADMIN_IDS:
        try:
            await context.bot.send_message(admin_id, f"📨 طلب جديد رقم {request_id}\nالنوع: {request_type}\nالطالب: {user.id}\nالعنوان: {subject}\nالتفاصيل: {details}\nللمراجعة استخدم /requests")
        except Exception:
            logger.exception("تعذر تنبيه المدير بطلب الطالب")
    return ConversationHandler.END

async def cancel_student_request(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop('student_request_type',None)
    await update.effective_message.reply_text("تم إلغاء الطلب.")
    return ConversationHandler.END

async def requests_admin(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id,'supervision') and not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للإدارة المخولة فقط.")
    with db() as con:
        rows=con.execute("SELECT r.*,s.full_name FROM student_requests r LEFT JOIN students s ON s.telegram_id=r.student_id WHERE r.status='pending' ORDER BY r.id").fetchall()
    if not rows:
        return await update.effective_message.reply_text("لا توجد طلبات معلقة حالياً.")
    lines=["📨 الطلبات المعلقة:"]
    for r in rows:
        lines.append(f"#{r['id']} | {r['request_type']} | {r['full_name'] or r['student_id']} | {r['subject']}\n{r['details']}\nاعتماد: /deciderequest {r['id']} approve سبب القرار\nرفض: /deciderequest {r['id']} reject سبب القرار")
    await update.effective_message.reply_text("\n\n".join(lines)[:4000])

async def decide_request(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id,'supervision') and not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للإدارة المخولة فقط.")
    if len(context.args)<2 or context.args[1] not in ('approve','reject'):
        return await update.effective_message.reply_text("الصيغة: /deciderequest رقم approve|reject سبب القرار")
    try: rid=int(context.args[0])
    except ValueError: return await update.effective_message.reply_text("رقم الطلب غير صحيح.")
    decision='مقبول' if context.args[1]=='approve' else 'مرفوض'
    reason=' '.join(context.args[2:]).strip() or 'لا توجد ملاحظات إضافية.'
    with db() as con:
        row=con.execute("SELECT student_id,request_type,subject,status FROM student_requests WHERE id=?",(rid,)).fetchone()
        if not row: return await update.effective_message.reply_text("الطلب غير موجود.")
        if row['status']!='pending': return await update.effective_message.reply_text("سبق اتخاذ قرار في هذا الطلب.")
        con.execute("UPDATE student_requests SET status=?,decision=?,decided_by=?,decided_at=? WHERE id=?",
                    (decision,reason,update.effective_user.id,_now().isoformat(),rid))
    try:
        await context.bot.send_message(row['student_id'],f"📨 تحديث طلبك رقم {rid} ({row['request_type']}: {row['subject']})\nالقرار: {decision}\nملاحظة الإدارة: {reason}")
    except Exception:
        await update.effective_message.reply_text("حُفظ القرار، لكن تعذر إرسال الإشعار للطالب. عليه فتح البوت أولاً.")
        return
    await update.effective_message.reply_text(f"✅ تم تسجيل قرار الطلب رقم {rid}: {decision}.")

async def add_progress(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id,'supervision') and not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للإدارة المخولة فقط.")
    raw=' '.join(context.args)
    parts=raw.split('|',2)
    if len(parts)!=3:
        return await update.effective_message.reply_text("الصيغة: /progress معرّف_الطالب | رقم_الأسبوع | ملاحظة التطور العلمي")
    try: sid=int(parts[0].strip()); week=int(parts[1].strip())
    except ValueError: return await update.effective_message.reply_text("معرّف الطالب ورقم الأسبوع يجب أن يكونا رقميين.")
    with db() as con:
        if not con.execute("SELECT 1 FROM students WHERE telegram_id=?",(sid,)).fetchone():
            return await update.effective_message.reply_text("الطالب غير موجود.")
        con.execute("INSERT INTO student_progress(student_id,week_no,subject,note,recorded_by,created_at) VALUES(?,?,?,?,?,?)",
                    (sid,week,'متابعة أسبوعية',parts[2].strip(),update.effective_user.id,_now().isoformat()))
    await update.effective_message.reply_text("✅ تم حفظ متابعة المستوى العلمي.")

# -------------------- المهام المجدولة --------------------
WEEKDAY_NAMES = {"sat":"السبت", "sun":"الأحد", "mon":"الاثنين", "tue":"الثلاثاء", "wed":"الأربعاء", "thu":"الخميس", "fri":"الجمعة"}
WEEKDAY_AR_TO_EN = {v:k for k,v in WEEKDAY_NAMES.items()}

def weekly_publish_keyboard():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("السبت",callback_data="weekly_publish_day:sat"), InlineKeyboardButton("الأحد",callback_data="weekly_publish_day:sun")],
        [InlineKeyboardButton("الاثنين",callback_data="weekly_publish_day:mon"), InlineKeyboardButton("الثلاثاء",callback_data="weekly_publish_day:tue")],
        [InlineKeyboardButton("الأربعاء",callback_data="weekly_publish_day:wed"), InlineKeyboardButton("الخميس",callback_data="weekly_publish_day:thu")],
        [InlineKeyboardButton("الجمعة",callback_data="weekly_publish_day:fri"), InlineKeyboardButton("إلغاء",callback_data="weekly_publish_cancel")]
    ])

async def begin_weekly_publish_schedule(update, context):
    q=update.callback_query
    await q.answer()
    if not is_admin(q.from_user.id): return await q.edit_message_text("هذه الخاصية للمدير فقط.")
    await q.edit_message_text("⏰ اختر اليوم الذي تريد نشر المقرر الأسبوعي فيه تلقائياً:", reply_markup=weekly_publish_keyboard())
    return WAITING_WEEKLY_PUBLISH_DAY

async def choose_weekly_publish_day(update, context):
    q=update.callback_query; await q.answer()
    if not is_admin(q.from_user.id): return ConversationHandler.END
    if q.data == "weekly_publish_cancel":
        await q.edit_message_text("أُلغيت البرمجة.", reply_markup=admin_inline_keyboard()); return ConversationHandler.END
    day=q.data.split(":",1)[1]
    if day not in WEEKDAY_NAMES: return WAITING_WEEKLY_PUBLISH_DAY
    context.user_data["weekly_publish_day_pending"]=day
    await q.edit_message_text(f"اخترت يوم {WEEKDAY_NAMES[day]}.\nأرسل وقت النشر بصيغة 24 ساعة، مثل 20:00 أو 19:30.\nالتوقيت المعتمد: مكة المكرمة (Asia/Riyadh).")
    return WAITING_WEEKLY_PUBLISH_TIME

async def cancel_weekly_publish_schedule(update, context):
    context.user_data.pop("weekly_publish_day_pending",None)
    await update.effective_message.reply_text("أُلغيت برمجة المقرر الأسبوعي.",reply_markup=admin_inline_keyboard())
    return ConversationHandler.END


async def save_weekly_publish_time(update, context):
    if not is_admin(update.effective_user.id): return ConversationHandler.END
    raw=_normalise_digits((update.effective_message.text or "").strip())
    try:
        hh,mm=raw.split(":",1); hour=int(hh); minute=int(mm)
        if not (0<=hour<=23 and 0<=minute<=59): raise ValueError
    except Exception:
        await update.effective_message.reply_text("صيغة الوقت غير صحيحة. أرسل الوقت هكذا: 20:00")
        return WAITING_WEEKLY_PUBLISH_TIME
    day=context.user_data.pop("weekly_publish_day_pending", "sat")
    set_setting("weekly_publish_day",day); set_setting("weekly_publish_time",f"{hour:02d}:{minute:02d}")
    scheduler=context.application.bot_data.get("scheduler")
    if scheduler:
        job=scheduler.get_job("weekly_program")
        if job: scheduler.remove_job("weekly_program")
        scheduler.add_job(scheduled_weekly_program,"cron",day_of_week=day,hour=hour,minute=minute,args=[context.application],id="weekly_program",replace_existing=True,misfire_grace_time=3600)
    log_event("برمجة المقرر الأسبوعي","نجاح",f"{WEEKDAY_NAMES[day]} {hour:02d}:{minute:02d} مكة")
    await update.effective_message.reply_text(f"✅ تمت برمجة نشر المقرر الأسبوعي تلقائياً كل يوم {WEEKDAY_NAMES[day]} الساعة {hour:02d}:{minute:02d} بتوقيت مكة.",reply_markup=admin_inline_keyboard())
    return ConversationHandler.END

async def weekly_archive_callback(update, context):
    q=update.callback_query; await q.answer()
    if not is_admin(q.from_user.id): return await q.edit_message_text("هذه الخاصية للمدير فقط.")
    data=q.data
    if data == "admin_weekly_archive":
        with db() as con:
            rows=con.execute("SELECT week,COUNT(*) AS versions,MAX(completed_at) AS latest FROM weekly_packages WHERE status='complete' GROUP BY week ORDER BY week").fetchall()
        buttons=[]; lines=["🗂 أرشيف المقررات الأسبوعية:"]
        for r in rows:
            lines.append(f"• الأسبوع {r['week']}: {r['versions']} نسخة/نسخ")
            buttons.append([InlineKeyboardButton(f"عرض نسخ الأسبوع {r['week']}",callback_data=f"weekly_archive_week:{r['week']}")])
        buttons.append([InlineKeyboardButton("🔙 لوحة المدير",callback_data="weekly_archive_back")])
        return await q.edit_message_text("\n".join(lines) if rows else "لا توجد نسخ محفوظة في الأرشيف بعد.",reply_markup=InlineKeyboardMarkup(buttons))
    if data == "weekly_archive_back":
        return await q.edit_message_text("⚙️ لوحة إدارة الدورة",reply_markup=admin_inline_keyboard())
    if data.startswith("weekly_archive_week:"):
        week=int(data.split(":",1)[1])
        with db() as con:
            rows=con.execute("SELECT id,created_at,completed_at FROM weekly_packages WHERE week=? AND status='complete' ORDER BY id DESC LIMIT 10",(week,)).fetchall()
        buttons=[]; lines=[f"🗂 نسخ المقرر للأسبوع {week}:"]
        for r in rows:
            stamp=(r['completed_at'] or r['created_at'] or '')[:16]
            lines.append(f"• النسخة #{r['id']} — {stamp}")
            buttons.append([InlineKeyboardButton(f"إعادة إرسال النسخة #{r['id']}",callback_data=f"weekly_archive_send:{week}:{r['id']}")])
        buttons.append([InlineKeyboardButton("🔙 الأرشيف",callback_data="admin_weekly_archive")])
        return await q.edit_message_text("\n".join(lines) if rows else "لا توجد نسخ لهذا الأسبوع.",reply_markup=InlineKeyboardMarkup(buttons))
    if data.startswith("weekly_archive_send:"):
        _,week_s,pid_s=data.split(":",2); week=int(week_s); pid=int(pid_s)
        ok=await send_weekly_package(context,week,"إعادة إرسال نسخة من الأرشيف",package_id=pid)
        return await q.edit_message_text((f"✅ أُعيد إرسال النسخة #{pid} من الأسبوع {week}." if ok else "تعذر إرسال النسخة؛ راجع ربط موضوع weekly وسجل العمليات."),reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("🔙 نسخ الأسبوع",callback_data=f"weekly_archive_week:{week}")]]))


async def begin_manual_weekly_send(update, context):
    q=update.callback_query; await q.answer()
    if not is_admin(q.from_user.id): return await q.edit_message_text("هذه الخاصية للمدير فقط.")
    rows=[]
    for first in (1,5,9,13): rows.append([InlineKeyboardButton(f"الأسبوع {n}",callback_data=f"weekly_send_week:{n}") for n in range(first,min(first+4,WEEK_CHOICES+1))])
    rows.append([InlineKeyboardButton("🔙 لوحة المدير",callback_data="weekly_send_cancel")])
    await q.edit_message_text("📤 اختر الأسبوع لإرسال المقرر ومرفقاته الآن:",reply_markup=InlineKeyboardMarkup(rows))

async def manual_weekly_send_callback(update, context):
    q=update.callback_query; await q.answer()
    if not is_admin(q.from_user.id): return await q.edit_message_text("هذه الخاصية للمدير فقط.")
    if q.data=="weekly_send_cancel": return await q.edit_message_text("أُلغيت العملية.",reply_markup=admin_inline_keyboard())
    week=int(q.data.split(":",1)[1])
    ok=[]
    with db() as con:
        package_exists=con.execute("SELECT 1 FROM weekly_packages WHERE week=? AND status='complete' LIMIT 1",(week,)).fetchone() is not None
        textrow=con.execute("SELECT content FROM programs WHERE week=?",(week,)).fetchone()
        pdfrow=con.execute("SELECT file_id FROM weekly_pdfs WHERE week=?",(week,)).fetchone()
    package_ok=await send_weekly_package(context,week,"إرسال يدوي من زر المقرر الأسبوعي")
    if package_exists and not package_ok: ok.append(False)
    if not package_ok and textrow:
        try: ok.append(await send_group(context,f"📚 المقرر الأسبوعي — الأسبوع {week}\n\n{textrow['content']}","المقرر الأسبوعي",f"إرسال يدوي للأسبوع {week}","weekly"))
        except Exception: ok.append(False)
    elif package_ok: ok.append(True)
    if pdfrow: ok.append(await send_weekly_pdf(context,week,"إرسال يدوي من زر المقرر الأسبوعي"))
    if not ok: result=f"لا توجد مواد محفوظة للأسبوع {week}."
    elif all(ok): result=f"✅ أُرسل المقرر ومرفقاته المحفوظة للأسبوع {week} بنجاح."
    else: result=f"⚠️ أُرسلت بعض المواد وتعذر إرسال بعضها للأسبوع {week}. راجع سجل العمليات."
    log_event("إرسال يدوي للمقرر الأسبوعي", "نجاح" if all(ok) else "فشل",f"الأسبوع {week}")
    await q.edit_message_text(result,reply_markup=admin_inline_keyboard())


async def scheduled_weekly_program(context: ContextTypes.DEFAULT_TYPE):
    now = datetime.now(TIMEZONE)
    week = course_week(now.date())
    if week is None:
        return
    with db() as con:
        row = con.execute("SELECT content FROM programs WHERE week=?", (week,)).fetchone()
        package = con.execute("SELECT id FROM weekly_packages WHERE week=? AND status='complete' ORDER BY id DESC LIMIT 1", (week,)).fetchone()
    if not row and not package:
        logger.warning("لا يوجد نص أو حزمة للبرنامج الأسبوعي %s؛ سيُفحص ملف المقرر المستقل", week)
    else:
        key = f"weekly_program_{now.date().isoformat()}_week_{week}"
        if not task_already_sent(key):
            if package:
                if await send_weekly_package(context, week, "الإرسال الأسبوعي المجدول"):
                    mark_task_sent(key)
            elif row:
                await send_once(context, key, f"📚 المقرر الأسبوعي – الأسبوع {week}\n\n{row['content']}")
    # ملف مقرر الأسبوع مستقل عن الحزمة متعددة الوسائط، ويُرسل إن كان محفوظاً.
    pdf_key = f"weekly_pdf_{now.date().isoformat()}_week_{week}"
    if not task_already_sent(pdf_key):
        if await send_weekly_pdf(context, week, "الإرسال الأسبوعي المجدول"):
            mark_task_sent(pdf_key)


async def scheduled_exam_sunday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"exam1_sunday_{now.date().isoformat()}","📝 نزل الاختبار الأول لهذا الأسبوع. آخر موعد لتسليم الحل: منتصف ليل الاثنين (00:00) بتوقيت مكة. وفقكم الله.")

async def scheduled_zoom_sunday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"zoom1_sunday_{now.date().isoformat()}","🎙 تذكير: درس الزوم الأول الليلة الساعة 22:00 بتوقيت مكة. الحضور غير إلزامي، ويمكن الاستماع إلى التسجيل لاحقاً.")

async def scheduled_deadline_tuesday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()-timedelta(days=1)): return
    await send_once(context,f"deadline1_monday_{now.date().isoformat()}","⏰ انتهى موعد تسليم الاختبار الأول عند منتصف ليل الاثنين (مع بداية الثلاثاء 00:00) بتوقيت مكة. يُحتسب التأخير وفق ضوابط الدورة.")

async def scheduled_exam_wednesday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"exam2_tuesday_{now.date().isoformat()}","📝 نزل الاختبار الثاني لهذا الأسبوع. آخر موعد لتسليم الحل: منتصف ليل الأربعاء (00:00) بتوقيت مكة.")

async def scheduled_zoom_tuesday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"zoom2_tuesday_{now.date().isoformat()}","🎙 تذكير: درس الزوم الثاني الليلة الساعة 22:00 بتوقيت مكة. الحضور غير إلزامي، ويمكن الاستماع إلى التسجيل لاحقاً.")

async def scheduled_deadline_friday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()-timedelta(days=1)): return
    await send_once(context,f"deadline2_wednesday_{now.date().isoformat()}","⏰ انتهى موعد تسليم الاختبار الثاني عند منتصف ليل الأربعاء (مع بداية الخميس 00:00) بتوقيت مكة. بادروا بالتسليم وفق ضوابط الدورة.")

async def scheduled_exam_thursday(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"exam3_thursday_{now.date().isoformat()}","📝 نزل الاختبار الثالث لهذا الأسبوع. آخر موعد لتسليم الحل: منتصف ليل الجمعة (00:00) بتوقيت مكة.")

async def scheduled_deadline_friday_final(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()-timedelta(days=1)): return
    await send_once(context,f"deadline3_friday_{now.date().isoformat()}","⏰ انتهى موعد تسليم الاختبار الثالث عند منتصف ليل الجمعة (مع بداية السبت 00:00) بتوقيت مكة. كما نذكّركم بالأنشطة الأسبوعية.")


async def scheduled_reminder_exam1(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"reminder_exam1_{now.date().isoformat()}","🔔 تذكير قبل انتهاء مهلة الاختبار الأول: بقيت أربع ساعات على الموعد النهائي عند منتصف الليل بتوقيت مكة. تأكد من إرسال ملف PDF.")

async def scheduled_reminder_exam2(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"reminder_exam2_{now.date().isoformat()}","🔔 تذكير قبل انتهاء مهلة الاختبار الثاني: بقيت أربع ساعات على الموعد النهائي عند منتصف الليل بتوقيت مكة. تأكد من إرسال ملف PDF.")

async def scheduled_reminder_exam3(context: ContextTypes.DEFAULT_TYPE):
    now=datetime.now(TIMEZONE)
    if not course_week(now.date()): return
    await send_once(context,f"reminder_exam3_{now.date().isoformat()}","🔔 تذكير قبل انتهاء مهلة الاختبار الثالث: بقيت أربع ساعات على الموعد النهائي عند منتصف الليل بتوقيت مكة. تأكد من إرسال ملف PDF.")


async def scheduled_motivation(context: ContextTypes.DEFAULT_TYPE):
    now = datetime.now(TIMEZONE)
    if not course_week(now.date()):
        return
    day_number = (now.date() - date.fromisoformat(get_setting("course_start_date"))).days
    message = MOTIVATIONAL_MESSAGES[day_number % len(MOTIVATIONAL_MESSAGES)]
    key = f"motivation_{now.date().isoformat()}"
    await send_once(context, key, "🌞 رسالة تحفيزية يومية\n\n" + message)


# -------------------- إدارة الرسائل المجدولة --------------------
def schedule_repeat_label(value):
    return {"once": "مرة واحدة", "daily": "يومياً", "weekly": "أسبوعياً"}.get(value, value)


def scheduled_occurrence_key(row, now=None):
    """Stable key for the intended once/daily/weekly occurrence, even after a restart."""
    now = now or _now()
    run_at = datetime.fromisoformat(row["run_at"])
    if run_at.tzinfo is None:
        run_at = run_at.replace(tzinfo=TIMEZONE)
    if row["repeat_type"] == "daily":
        elapsed = max(0, int((now - run_at).total_seconds() // 86400))
        intended = run_at + timedelta(days=elapsed)
    elif row["repeat_type"] == "weekly":
        elapsed = max(0, int((now - run_at).total_seconds() // (7 * 86400)))
        intended = run_at + timedelta(weeks=elapsed)
    else:
        intended = run_at
    return intended.astimezone(TIMEZONE).isoformat(timespec="minutes")


async def scheduled_custom_message(application, schedule_id):
    with db() as con:
        row = con.execute("SELECT * FROM scheduled_messages WHERE id=? AND active=1", (schedule_id,)).fetchone()
    if not row:
        return
    occurrence = scheduled_occurrence_key(row)
    now_text = _now().isoformat()
    # Claim this occurrence before contacting Telegram. A second scheduler callback
    # (or a restart/re-registration) cannot send the same occurrence twice.
    with db() as con:
        existing = con.execute(
            "SELECT id,status,started_at FROM scheduled_message_runs WHERE schedule_id=? AND occurrence_key=?",
            (schedule_id, occurrence)
        ).fetchone()
        if existing:
            stale = False
            try:
                started = datetime.fromisoformat(existing["started_at"])
                if started.tzinfo is None:
                    started = started.replace(tzinfo=TIMEZONE)
                stale = existing["status"] == "sending" and (_now() - started).total_seconds() > 900
            except Exception:
                stale = existing["status"] == "sending"
            if existing["status"] == "success" or (existing["status"] == "sending" and not stale):
                logger.info("تجاوز إرسال مكرر للرسالة المجدولة %s في %s", schedule_id, occurrence)
                return
            con.execute(
                "UPDATE scheduled_message_runs SET status='sending',details='',started_at=?,finished_at=NULL WHERE id=?",
                (now_text, existing["id"])
            )
            run_id = existing["id"]
        else:
            cur = con.execute(
                "INSERT INTO scheduled_message_runs(schedule_id,occurrence_key,status,details,started_at) VALUES(?,?,'sending','',?)",
                (schedule_id, occurrence, now_text)
            )
            run_id = cur.lastrowid
    try:
        with db() as con:
            items = con.execute("SELECT * FROM scheduled_message_items WHERE schedule_id=? ORDER BY sequence_no", (schedule_id,)).fetchall()
        if items:
            payload = [{"item_type":x["item_type"],"text_content":x["text_content"],"file_id":x["file_id"],
                        "file_name":x["file_name"],"mime_type":x["mime_type"],"caption":x["caption"]} for x in items]
            sent = await send_group_content_items(application, payload, "رسالة مجدولة", f"رسالة مجدولة رقم {schedule_id}", row["topic_key"])
        else:
            sent = await send_group(application, row["body"], "رسالة مجدولة", f"رسالة مجدولة رقم {schedule_id}", row["topic_key"])
        status = "success" if sent else "failed"
        details = "اكتمل الإرسال" if sent else "لم يؤكد مسار الإرسال نجاح النشر"
        with db() as con:
            con.execute("UPDATE scheduled_message_runs SET status=?,details=?,finished_at=? WHERE id=?",
                        (status, details, _now().isoformat(), run_id))
            con.execute("INSERT INTO scheduled_message_log(schedule_id,status,details,created_at) VALUES(?,?,?,?)",
                        (schedule_id, "نجاح" if sent else "فشل", details, _now().isoformat()))
            if sent and row["repeat_type"] == "once":
                con.execute("UPDATE scheduled_messages SET active=0 WHERE id=?", (schedule_id,))
        if not sent:
            logger.error("لم يكتمل إرسال الرسالة المجدولة رقم %s", schedule_id)
    except Exception as exc:
        logger.exception("فشل إرسال الرسالة المجدولة رقم %s", schedule_id)
        with db() as con:
            con.execute("UPDATE scheduled_message_runs SET status='failed',details=?,finished_at=? WHERE id=?",
                        (f"{type(exc).__name__}: {exc}"[:500], _now().isoformat(), run_id))
            con.execute("INSERT INTO scheduled_message_log(schedule_id,status,details,created_at) VALUES(?,?,?,?)",
                        (schedule_id, "خطأ", f"{type(exc).__name__}: {exc}"[:500], _now().isoformat()))


def register_scheduled_message(application, row):
    scheduler = application.bot_data.get("scheduler")
    if not scheduler or not row or not row["active"] or ("paused" in row.keys() and row["paused"]):
        return
    job_id = f"custom_message_{row['id']}"
    if scheduler.get_job(job_id):
        scheduler.remove_job(job_id)
    run_at = datetime.fromisoformat(row["run_at"])
    repeat = row["repeat_type"]
    if repeat == "daily":
        scheduler.add_job(scheduled_custom_message, "interval", days=1, start_date=run_at,
                          args=[application, row["id"]], id=job_id, replace_existing=True,
                          misfire_grace_time=3600)
    elif repeat == "weekly":
        scheduler.add_job(scheduled_custom_message, "interval", weeks=1, start_date=run_at,
                          args=[application, row["id"]], id=job_id, replace_existing=True,
                          misfire_grace_time=3600)
    else:
        scheduler.add_job(scheduled_custom_message, "date", run_date=run_at,
                          args=[application, row["id"]], id=job_id, replace_existing=True,
                          misfire_grace_time=3600)


async def schedules_callback(update, context):
    q = update.callback_query
    await q.answer()
    if not is_admin(q.from_user.id):
        return
    action = q.data
    if action == "admin_schedules":
        with db() as con:
            rows = con.execute("SELECT * FROM scheduled_messages ORDER BY active DESC, run_at DESC LIMIT 30").fetchall()
            logs = con.execute("SELECT schedule_id,status,details,created_at FROM scheduled_message_log ORDER BY id DESC LIMIT 5").fetchall()
        lines = ["⏰ إدارة الرسائل المجدولة:"]
        buttons = []
        for row in rows:
            when = datetime.fromisoformat(row["run_at"]).strftime("%Y-%m-%d %H:%M")
            state = "⏸ متوقفة مؤقتاً" if row["paused"] else ("🟢 نشطة" if row["active"] else "⚪ منتهية/ملغاة")
            lines.append(f"\n#{row['id']} — {TOPIC_LABELS.get(row['topic_key'], row['topic_key'])}\n{when} — {schedule_repeat_label(row['repeat_type'])} — {state}\n{row['body'][:70]}")
            if row["active"]:
                buttons.append([InlineKeyboardButton(f"✏️ تعديل #{row['id']}", callback_data=f"schedule_edit:{row['id']}"),
                                InlineKeyboardButton(("▶️ تفعيل" if row["paused"] else "⏸ إيقاف")+f" #{row['id']}", callback_data=f"schedule_toggle:{row['id']}")])
                buttons.append([InlineKeyboardButton(f"🗑 إلغاء #{row['id']}", callback_data=f"schedule_delete:{row['id']}")])
        lines.append("\n📋 آخر محاولات الإرسال:")
        for item in logs:
            lines.append(f"#{item['schedule_id']} — {item['status']} — {item['created_at'][:16]}")
        if not rows:
            lines.append("\nلا توجد رسائل مجدولة.")
        buttons += [[InlineKeyboardButton("➕ جدولة رسالة جديدة", callback_data="admin_schedule_add")],
                    [InlineKeyboardButton("🔙 لوحة المدير", callback_data="admin_schedule_back")]]
        await q.edit_message_text("\n".join(lines)[:3900], reply_markup=InlineKeyboardMarkup(buttons))
    elif action.startswith("schedule_toggle:"):
        sid = int(action.split(":",1)[1])
        with db() as con:
            row = con.execute("SELECT * FROM scheduled_messages WHERE id=?", (sid,)).fetchone()
            if not row:
                await q.edit_message_text("لم أجد هذه الرسالة.", reply_markup=admin_inline_keyboard()); return
            paused = 0 if row["paused"] else 1
            con.execute("UPDATE scheduled_messages SET paused=? WHERE id=?", (paused, sid))
            updated = con.execute("SELECT * FROM scheduled_messages WHERE id=?", (sid,)).fetchone()
        scheduler = context.application.bot_data.get("scheduler")
        job_id=f"custom_message_{sid}"
        if scheduler and scheduler.get_job(job_id):
            scheduler.remove_job(job_id)
        if not paused:
            run_at=datetime.fromisoformat(updated["run_at"])
            if run_at <= datetime.now(TIMEZONE):
                run_at=datetime.now(TIMEZONE)+timedelta(minutes=1)
                with db() as con: con.execute("UPDATE scheduled_messages SET run_at=? WHERE id=?",(run_at.isoformat(),sid))
                updated= dict(updated); updated["run_at"]=run_at.isoformat()
            register_scheduled_message(context.application, updated)
        log_event("تغيير حالة رسالة مجدولة", "نجاح", f"#{sid} | {'إيقاف مؤقت' if paused else 'إعادة تفعيل'}")
        await q.edit_message_text("تم تحديث حالة الرسالة.", reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("⏰ قائمة الرسائل",callback_data="admin_schedules")]]))
    elif action.startswith("schedule_delete:"):
        sid = int(action.split(":",1)[1])
        with db() as con:
            con.execute("UPDATE scheduled_messages SET active=0 WHERE id=?", (sid,))
        scheduler = context.application.bot_data.get("scheduler")
        if scheduler and scheduler.get_job(f"custom_message_{sid}"):
            scheduler.remove_job(f"custom_message_{sid}")
        log_event("إلغاء رسالة مجدولة", "نجاح", f"رقم {sid}")
        await q.edit_message_text(f"✅ أُلغيت الرسالة المجدولة رقم {sid}.", reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("⏰ العودة إلى الرسائل المجدولة", callback_data="admin_schedules")]]))
    elif action.startswith("schedule_edit:"):
        sid=int(action.split(":",1)[1])
        with db() as con: row=con.execute("SELECT * FROM scheduled_messages WHERE id=? AND active=1",(sid,)).fetchone()
        if not row:
            await q.edit_message_text("الرسالة غير موجودة أو غير نشطة.",reply_markup=admin_inline_keyboard()); return
        context.user_data["edit_schedule_id"]=sid
        context.user_data["edit_schedule_items"] = []
        await q.edit_message_text(f"أرسل المحتوى الجديد للرسالة رقم {sid}، نصوصاً وصوراً وملفات بالترتيب، ثم اكتب «تم» للمتابعة.\n\nالمحتوى السابق: {row['body']}")
        return WAITING_FOR_EDIT_BODY
    elif action == "admin_schedule_back":
        await q.edit_message_text("⚙️ لوحة إدارة الدورة", reply_markup=admin_inline_keyboard())


async def begin_weekly_pdf(update, context):
    q=update.callback_query; await q.answer()
    if not is_admin(q.from_user.id): return ConversationHandler.END
    rows=[]
    for start in (1,5,9,13):
        rows.append([InlineKeyboardButton(f"الأسبوع {n}",callback_data=f"pdf_week:{n}") for n in range(start,min(start+4,14))])
    rows.append([InlineKeyboardButton("❌ إلغاء",callback_data="pdf_cancel")])
    await q.edit_message_text("اختر الأسبوع الذي تريد رفع مرفق PDF الخاص به:",reply_markup=InlineKeyboardMarkup(rows))
    return WAITING_FOR_PDF_WEEK

async def choose_pdf_week(update, context):
    q=update.callback_query; await q.answer()
    if q.data=="pdf_cancel":
        await q.edit_message_text("أُلغيت العملية.",reply_markup=admin_inline_keyboard()); return ConversationHandler.END
    try:
        week = int(q.data.split(":", 1)[1])
    except (ValueError, IndexError):
        await q.edit_message_text("رقم الأسبوع غير صحيح. أعد فتح رفع مرفقات الأسبوع.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    if not 1 <= week <= WEEK_CHOICES:
        await q.edit_message_text("الأسبوع يجب أن يكون بين 1 و13.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    context.user_data["weekly_pdf_week"] = week
    with db() as con: old=con.execute("SELECT file_name FROM weekly_pdfs WHERE week=?",(week,)).fetchone()
    msg=f"أرسل الآن ملف PDF ضمن مرفقات الأسبوع {week}."
    if old: msg+=f"\nالملف الحالي: {old['file_name']} وسيُستبدل بالملف الجديد."
    await q.edit_message_text(msg+"\nيجب إرسال الملف كمستند PDF، وليس صورة.")
    return WAITING_FOR_PDF_DOCUMENT

async def receive_weekly_pdf(update, context):
    msg = update.effective_message
    doc = msg.document if msg else None
    if not doc or (doc.mime_type != "application/pdf" and not (doc.file_name or "").lower().endswith(".pdf")):
        await update.effective_message.reply_text("الملف غير مقبول. أرسل ملفاً بصيغة PDF.")
        return WAITING_FOR_PDF_DOCUMENT
    week=context.user_data.get("weekly_pdf_week")
    if not week:
        await update.effective_message.reply_text("انتهت العملية. افتح لوحة المدير وابدأ من جديد."); return ConversationHandler.END
    with db() as con:
        con.execute("INSERT INTO weekly_pdfs(week,file_id,file_name,updated_at) VALUES(?,?,?,?) ON CONFLICT(week) DO UPDATE SET file_id=excluded.file_id,file_name=excluded.file_name,updated_at=excluded.updated_at",
                    (week,doc.file_id,doc.file_name or f"week-{week}.pdf",datetime.now(TIMEZONE).isoformat()))
    context.user_data.pop("weekly_pdf_week",None)
    log_event("حفظ مرفق أسبوع PDF","نجاح",f"الأسبوع {week} | {doc.file_name}")
    day=get_setting("weekly_publish_day","sat"); tm=get_setting("weekly_publish_time","20:00")
    await update.effective_message.reply_text(f"✅ تم حفظ مرفق PDF للأسبوع {week}.\nسيُنشر مع المقرر الأسبوعي في موعده المبرمج: {WEEKDAY_NAMES.get(day,'السبت')} الساعة {tm} بتوقيت مكة، وفي موضوع البرنامج الأسبوعي نفسه.",reply_markup=admin_inline_keyboard())
    return ConversationHandler.END

async def cancel_weekly_pdf(update, context):
    context.user_data.pop("weekly_pdf_week",None)
    await update.effective_message.reply_text("أُلغيت العملية.",reply_markup=admin_inline_keyboard())
    return ConversationHandler.END

async def receive_edit_schedule_body(update, context):
    msg = update.effective_message
    items = context.user_data.setdefault("edit_schedule_items", [])
    if msg.text and msg.text.strip() == "تم":
        if not items:
            await msg.reply_text("لم يصل محتوى جديد. أرسل نصاً أو صورة أو ملفاً أولاً.")
            return WAITING_FOR_EDIT_BODY
        context.user_data["edit_schedule_body"] = "\n\n".join(x.get("text_content", "") for x in items if x["item_type"] == "text") or "محتوى متعدد الوسائط"
        await msg.reply_text("أرسل الموعد الجديد بتوقيت مكة: YYYY-MM-DD HH:MM")
        return WAITING_FOR_EDIT_DATETIME
    item = _collect_admin_content_item(msg)
    if not item:
        await msg.reply_text("أرسل نصاً أو صورة أو ملفاً، ثم اكتب «تم» عند الانتهاء.")
        return WAITING_FOR_EDIT_BODY
    items.append(item)
    await msg.reply_text(f"تم استلام العنصر رقم {len(items)}. أرسل التالي أو اكتب «تم» للمتابعة.")
    return WAITING_FOR_EDIT_BODY


async def receive_edit_schedule_datetime(update, context):
    try: run_at=datetime.strptime((update.effective_message.text or "").strip(),"%Y-%m-%d %H:%M").replace(tzinfo=TIMEZONE)
    except ValueError:
        await update.effective_message.reply_text("صيغة غير صحيحة. مثال: 2027-01-05 20:30"); return WAITING_FOR_EDIT_DATETIME
    if run_at<=datetime.now(TIMEZONE):
        await update.effective_message.reply_text("يجب أن يكون الموعد في المستقبل."); return WAITING_FOR_EDIT_DATETIME
    context.user_data["edit_schedule_run_at"]=run_at.isoformat()
    rows=[]; items=list(TOPIC_LABELS.items())
    for i in range(0,len(items),2): rows.append([InlineKeyboardButton(label,callback_data=f"edit_topic:{key}") for key,label in items[i:i+2]])
    await update.effective_message.reply_text("اختر موضوع النشر الجديد:",reply_markup=InlineKeyboardMarkup(rows))
    return WAITING_FOR_EDIT_TOPIC

async def receive_edit_schedule_topic(update, context):
    q=update.callback_query; await q.answer()
    key=q.data.split(":",1)[1]
    sid=context.user_data.get("edit_schedule_id")
    if key not in TOPIC_LABELS or not sid:
        await q.edit_message_text("انتهت العملية؛ أعد المحاولة.",reply_markup=admin_inline_keyboard()); return ConversationHandler.END
    with db() as con:
        con.execute("UPDATE scheduled_messages SET body=?,run_at=?,topic_key=?,paused=0 WHERE id=?",
                    (context.user_data["edit_schedule_body"],context.user_data["edit_schedule_run_at"],key,sid))
        con.execute("DELETE FROM scheduled_message_items WHERE schedule_id=?", (sid,))
        for index,item in enumerate(context.user_data.get("edit_schedule_items", []),1):
            con.execute("""INSERT INTO scheduled_message_items
                (schedule_id,sequence_no,item_type,text_content,file_id,file_name,mime_type,caption,created_at)
                VALUES(?,?,?,?,?,?,?,?,?)""",
                (sid,index,item["item_type"],item.get("text_content",""),item.get("file_id",""),
                 item.get("file_name",""),item.get("mime_type",""),item.get("caption",""),datetime.now(TIMEZONE).isoformat()))
        row=con.execute("SELECT * FROM scheduled_messages WHERE id=?",(sid,)).fetchone()
    scheduler=context.application.bot_data.get("scheduler")
    if scheduler and scheduler.get_job(f"custom_message_{sid}"): scheduler.remove_job(f"custom_message_{sid}")
    register_scheduled_message(context.application,row)
    for k in ("edit_schedule_id","edit_schedule_body","edit_schedule_run_at","edit_schedule_items"): context.user_data.pop(k,None)
    log_event("تعديل رسالة مجدولة","نجاح",f"#{sid} | {TOPIC_LABELS[key]} | {row['run_at']}")
    await q.edit_message_text(f"✅ تم تعديل الرسالة رقم {sid} وجدولتها من جديد.",reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("⏰ قائمة الرسائل",callback_data="admin_schedules")]]))
    return ConversationHandler.END

async def begin_schedule_message(update, context):
    q = update.callback_query
    await q.answer()
    if not is_admin(q.from_user.id):
        return ConversationHandler.END
    rows=[]
    items=list(TOPIC_LABELS.items())
    for i in range(0,len(items),2):
        rows.append([InlineKeyboardButton(label, callback_data=f"schedule_topic:{key}") for key,label in items[i:i+2]])
    rows.append([InlineKeyboardButton("❌ إلغاء", callback_data="schedule_cancel")])
    await q.edit_message_text("اختر موضوع المجموعة الذي ستُنشر فيه الرسالة:", reply_markup=InlineKeyboardMarkup(rows))
    return WAITING_FOR_SCHEDULE_TOPIC


async def choose_schedule_topic(update, context):
    q=update.callback_query
    await q.answer()
    if q.data == "schedule_cancel":
        await q.edit_message_text("أُلغيت الجدولة.", reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    key=q.data.split(":",1)[1]
    if key not in TOPIC_LABELS:
        return ConversationHandler.END
    context.user_data["schedule_topic"]=key
    context.user_data["schedule_items"] = []
    await q.edit_message_text(f"الموضوع: {TOPIC_LABELS[key]}\n\nأرسل النصوص والصور والملفات بالترتيب، ثم اكتب «تم» للانتقال إلى تحديد الموعد:")
    return WAITING_FOR_SCHEDULE_BODY


async def receive_schedule_body(update, context):
    msg = update.effective_message
    items = context.user_data.setdefault("schedule_items", [])
    if msg.text and msg.text.strip() == "تم":
        if not items:
            await msg.reply_text("لم يصل أي محتوى بعد. أرسل نصاً أو صورة أو ملفاً أولاً.")
            return WAITING_FOR_SCHEDULE_BODY
        context.user_data["schedule_body"] = "\n\n".join(x.get("text_content", "") for x in items if x["item_type"] == "text") or "محتوى متعدد الوسائط"
        await msg.reply_text("✅ اكتمل إدخال المحتوى. أرسل تاريخ ووقت النشر بتوقيت مكة بهذا الشكل:\n2027-01-05 20:30\n\nأو أرسل /cancel للإلغاء.")
        return WAITING_FOR_SCHEDULE_DATETIME
    item = _collect_admin_content_item(msg)
    if not item:
        await msg.reply_text("أرسل نصاً أو صورة أو ملفاً أو مقطعاً صوتياً/مرئياً، ثم اكتب «تم» عند الانتهاء.")
        return WAITING_FOR_SCHEDULE_BODY
    items.append(item)
    await msg.reply_text(f"تم استلام العنصر رقم {len(items)}. أرسل التالي أو اكتب «تم» لتحديد الموعد.")
    return WAITING_FOR_SCHEDULE_BODY


async def receive_schedule_datetime(update, context):
    raw=(update.effective_message.text or "").strip()
    try:
        run_at=datetime.strptime(raw,"%Y-%m-%d %H:%M").replace(tzinfo=TIMEZONE)
    except ValueError:
        await update.effective_message.reply_text("صيغة غير صحيحة. استخدم YYYY-MM-DD HH:MM مثل: 2027-01-05 20:30")
        return WAITING_FOR_SCHEDULE_DATETIME
    if run_at <= datetime.now(TIMEZONE):
        await update.effective_message.reply_text("يجب أن يكون الموعد في المستقبل. أرسل موعداً آخر.")
        return WAITING_FOR_SCHEDULE_DATETIME
    context.user_data["schedule_run_at"]=run_at.isoformat()
    kb=InlineKeyboardMarkup([
        [InlineKeyboardButton("مرة واحدة",callback_data="schedule_repeat:once")],
        [InlineKeyboardButton("يومياً",callback_data="schedule_repeat:daily")],
        [InlineKeyboardButton("أسبوعياً",callback_data="schedule_repeat:weekly")],
        [InlineKeyboardButton("❌ إلغاء",callback_data="schedule_cancel")]])
    await update.effective_message.reply_text("اختر طريقة التكرار:",reply_markup=kb)
    return WAITING_FOR_SCHEDULE_REPEAT


async def choose_schedule_repeat(update, context):
    q=update.callback_query
    await q.answer()
    if q.data=="schedule_cancel":
        for k in ("schedule_topic","schedule_body","schedule_run_at","schedule_items"):
            context.user_data.pop(k,None)
        await q.edit_message_text("أُلغيت الجدولة.",reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    repeat=q.data.split(":",1)[1]
    if repeat not in ("once","daily","weekly"):
        return ConversationHandler.END
    key=context.user_data.get("schedule_topic")
    body=context.user_data.get("schedule_body")
    run_at=context.user_data.get("schedule_run_at")
    if key not in TOPIC_LABELS or not body or not run_at:
        await q.edit_message_text("انتهت بيانات العملية. افتح لوحة المدير وابدأ من جديد.",reply_markup=admin_inline_keyboard())
        return ConversationHandler.END
    with db() as con:
        cur=con.execute("INSERT INTO scheduled_messages(topic_key,body,run_at,repeat_type,active,created_at) VALUES(?,?,?,?,1,?)",
                        (key,body,run_at,repeat,datetime.now(TIMEZONE).isoformat()))
        sid=cur.lastrowid
        for index,item in enumerate(context.user_data.get("schedule_items", []),1):
            con.execute("""INSERT INTO scheduled_message_items
                (schedule_id,sequence_no,item_type,text_content,file_id,file_name,mime_type,caption,created_at)
                VALUES(?,?,?,?,?,?,?,?,?)""",
                (sid,index,item["item_type"],item.get("text_content",""),item.get("file_id",""),
                 item.get("file_name",""),item.get("mime_type",""),item.get("caption",""),datetime.now(TIMEZONE).isoformat()))
        row=con.execute("SELECT * FROM scheduled_messages WHERE id=?",(sid,)).fetchone()
    register_scheduled_message(context.application,row)
    log_event("جدولة رسالة","نجاح",f"رقم {sid} | {TOPIC_LABELS[key]} | {run_at} | {repeat}")
    for k in ("schedule_topic","schedule_body","schedule_run_at","schedule_items"):
        context.user_data.pop(k,None)
    await q.edit_message_text(f"✅ حُفظت الرسالة وجدولتها بنجاح.\nرقمها: {sid}\nالموضوع: {TOPIC_LABELS[key]}\nالموعد: {datetime.fromisoformat(run_at).strftime('%Y-%m-%d %H:%M')} بتوقيت مكة\nالتكرار: {schedule_repeat_label(repeat)}",
                             reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("⏰ الرسائل المجدولة",callback_data="admin_schedules")],[InlineKeyboardButton("🔙 لوحة المدير",callback_data="admin_schedule_back")]]))
    return ConversationHandler.END


async def cancel_schedule(update, context):
    for k in ("schedule_topic","schedule_body","schedule_run_at"):
        context.user_data.pop(k,None)
    await update.effective_message.reply_text("أُلغيت عملية الجدولة.",reply_markup=admin_inline_keyboard())
    return ConversationHandler.END


# -------------------- المرحلة الرابعة: المحاضرات وبنك الأسئلة والشهادات --------------------
def _parse_local_datetime(value):
    """قراءة موعد محلي بصيغة YYYY-MM-DD HH:MM أو ISO محفوظ في القاعدة."""
    value = value.strip()
    try:
        parsed = datetime.fromisoformat(value)
        return parsed.replace(tzinfo=TIMEZONE) if parsed.tzinfo is None else parsed.astimezone(TIMEZONE)
    except ValueError:
        return datetime.strptime(value, "%Y-%m-%d %H:%M").replace(tzinfo=TIMEZONE)


async def lecture_reminder_job(application, lecture_id):
    with db() as con:
        row = con.execute("SELECT * FROM lecture_schedule WHERE id=? AND active=1", (lecture_id,)).fetchone()
    if not row:
        return
    text = (f"⏰ تذكير بمحاضرة بعد 30 دقيقة\n📚 {row['title']}\n"
            f"🎙 المحاضر: {row['lecturer'] or 'غير محدد'}\n"
            f"🕒 الموعد: {row['starts_at']} بتوقيت مكة\n")
    if row['zoom_url']:
        text += f"🔗 رابط الدخول: {row['zoom_url']}\n"
    if row['notes']:
        text += f"📝 {row['notes']}"
    chat_id=current_group_id(); thread_id=current_topic_id('lectures')
    if not chat_id or not thread_id:
        log_event("تذكير محاضرة", "فشل", f"لم تُربط المجموعة أو موضوع الدروس؛ lecture={lecture_id}")
        return
    try:
        await application.bot.send_message(chat_id=chat_id, message_thread_id=thread_id, text=text[:4000], disable_web_page_preview=True)
        log_event("تذكير محاضرة", "نجاح", f"lecture={lecture_id}")
    except Exception as exc:
        logger.exception("فشل تذكير المحاضرة")
        log_event("تذكير محاضرة", "خطأ", f"lecture={lecture_id}: {exc}")


def schedule_lecture_reminder(application, row):
    scheduler=application.bot_data.get("scheduler")
    if not scheduler: return
    starts=_parse_local_datetime(row['starts_at'])
    run_at=starts-timedelta(minutes=30)
    job_id=f"lecture_reminder_{row['id']}"
    old=scheduler.get_job(job_id)
    if old: scheduler.remove_job(job_id)
    if run_at > _now():
        scheduler.add_job(lecture_reminder_job, "date", run_date=run_at,
                          args=[application, row['id']], id=job_id, replace_existing=True,
                          misfire_grace_time=900)


async def lecture_add(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id, "attendance"):
        return await update.effective_message.reply_text("هذا الأمر متاح لمدير الدورة أو مسؤول الحضور.")
    raw=" ".join(context.args)
    parts=[x.strip() for x in raw.split("|")]
    if len(parts)<4:
        return await update.effective_message.reply_text(
            "إضافة محاضرة:\n/lecture_add 2027-01-05 18:00 | عنوان المحاضرة | اسم المحاضر | رابط Zoom | ملاحظات\n"
            "يمكن ترك الملاحظات فارغة. التوقيت بتوقيت مكة.")
    try: starts=_parse_local_datetime(parts[0])
    except ValueError:
        return await update.effective_message.reply_text("صيغة الموعد غير صحيحة. استخدم YYYY-MM-DD HH:MM.")
    if starts <= _now():
        return await update.effective_message.reply_text("موعد المحاضرة يجب أن يكون في المستقبل.")
    title=parts[1]; lecturer=parts[2]; zoom=parts[3]; notes=parts[4] if len(parts)>4 else ""
    if not title: return await update.effective_message.reply_text("عنوان المحاضرة مطلوب.")
    with db() as con:
        cur=con.execute("INSERT INTO lecture_schedule(title,lecturer,starts_at,zoom_url,notes,created_by,created_at,active) VALUES(?,?,?,?,?,?,?,1)",
                        (title,lecturer,starts.isoformat(),zoom,notes,update.effective_user.id,_now().isoformat()))
        lid=cur.lastrowid
        row=con.execute("SELECT * FROM lecture_schedule WHERE id=?",(lid,)).fetchone()
    schedule_lecture_reminder(context.application,row)
    log_event("إضافة محاضرة","نجاح",f"id={lid}; {title}")
    await update.effective_message.reply_text(f"✅ حُفظت المحاضرة رقم {lid}.\nسيُرسل تذكير قبلها بـ30 دقيقة إلى موضوع الدروس المباشرة والتسجيل.\nالموعد: {starts:%Y-%m-%d %H:%M} بتوقيت مكة.")


async def lectures_list(update: Update, context: ContextTypes.DEFAULT_TYPE):
    with db() as con:
        rows=con.execute("SELECT * FROM lecture_schedule WHERE active=1 ORDER BY starts_at LIMIT 30").fetchall()
    if not rows: return await update.effective_message.reply_text("لا توجد محاضرات مجدولة حالياً.")
    lines=["📚 المحاضرات المجدولة:"]
    for r in rows:
        lines.append(f"\n#{r['id']} | {r['starts_at']} مكة\n{r['title']} — {r['lecturer'] or 'المحاضر غير محدد'}")
        if r['zoom_url']: lines.append(f"الرابط: {r['zoom_url']}")
    await update.effective_message.reply_text("\n".join(lines)[:4000], disable_web_page_preview=True)


async def lecture_delete(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id,"attendance"):
        return await update.effective_message.reply_text("هذا الأمر متاح لمدير الدورة أو مسؤول الحضور.")
    if len(context.args)!=1 or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /lecture_delete رقم_المحاضرة")
    lid=int(context.args[0])
    with db() as con:
        cur=con.execute("UPDATE lecture_schedule SET active=0 WHERE id=? AND active=1",(lid,))
    scheduler=context.application.bot_data.get('scheduler')
    job=scheduler.get_job(f"lecture_reminder_{lid}") if scheduler else None
    if job: scheduler.remove_job(job.id)
    if cur.rowcount: log_event("حذف محاضرة","نجاح",f"id={lid}")
    await update.effective_message.reply_text("تم إلغاء المحاضرة." if cur.rowcount else "لم أجد محاضرة نشطة بهذا الرقم.")


async def question_add(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id,"exams"):
        return await update.effective_message.reply_text("هذا الأمر متاح لمدير الدورة أو مسؤول الاختبارات.")
    parts=" ".join(context.args).split("|")
    if len(parts)<3:
        return await update.effective_message.reply_text("الصيغة: /question_add الموضوع | الصعوبة | نص السؤال | الإجابة (اختيارية)")
    topic,difficulty,question= [x.strip() for x in parts[:3]]
    answer=parts[3].strip() if len(parts)>3 else ""
    if not topic or not question: return await update.effective_message.reply_text("الموضوع ونص السؤال مطلوبان.")
    with db() as con:
        cur=con.execute("INSERT INTO question_bank(topic,difficulty,question,answer,created_by,created_at,active) VALUES(?,?,?,?,?,?,1)",
                        (topic,difficulty or 'متوسط',question,answer,update.effective_user.id,_now().isoformat()))
    log_event("إضافة سؤال للبنك","نجاح",f"id={cur.lastrowid}; topic={topic}")
    await update.effective_message.reply_text(f"✅ أضيف السؤال إلى بنك الأسئلة برقم {cur.lastrowid}.")


async def question_list(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id,"exams"):
        return await update.effective_message.reply_text("هذا الأمر متاح لمسؤول الاختبارات.")
    topic=" ".join(context.args).strip()
    with db() as con:
        if topic: rows=con.execute("SELECT id,topic,difficulty,question FROM question_bank WHERE active=1 AND topic LIKE ? ORDER BY id DESC LIMIT 20",(f"%{topic}%",)).fetchall()
        else: rows=con.execute("SELECT id,topic,difficulty,question FROM question_bank WHERE active=1 ORDER BY id DESC LIMIT 20").fetchall()
    if not rows: return await update.effective_message.reply_text("لا توجد أسئلة مطابقة.")
    text="\n\n".join(f"#{r['id']} | {r['topic']} | {r['difficulty']}\n{r['question']}" for r in rows)
    await update.effective_message.reply_text(("📚 بنك الأسئلة\n\n"+text)[:4000])


async def certificate_issue(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("إصدار الشهادات متاح للمدير العام فقط في هذه المرحلة.")
    args=" ".join(context.args).split("|",2)
    if len(args)<2 or not args[0].strip().isdigit() or not args[1].strip():
        return await update.effective_message.reply_text("الصيغة: /certificate_issue TELEGRAM_ID | نوع الشهادة | ملاحظات اختيارية")
    sid=int(args[0].strip()); ctype=args[1].strip(); notes=args[2].strip() if len(args)>2 else ""
    with db() as con:
        student=con.execute("SELECT full_name,active,registration_status FROM students WHERE telegram_id=?",(sid,)).fetchone()
        if not student: return await update.effective_message.reply_text("لم أجد طالباً بهذا المعرّف.")
        serial=f"CRS-{_now():%Y%m%d}-{sid}-{_now():%H%M%S%f}"
        con.execute("INSERT INTO certificates(student_id,serial,certificate_type,issued_at,issued_by,notes) VALUES(?,?,?,?,?,?)",
                    (sid,serial,ctype,_now().isoformat(),update.effective_user.id,notes))
    log_event("إصدار شهادة","نجاح",f"student={sid}; serial={serial}")
    await update.effective_message.reply_text(f"✅ سُجل إصدار الشهادة.\nالطالب: {student['full_name']}\nالنوع: {ctype}\nالرقم التسلسلي: {serial}\nالتحقق: /certificate_verify {serial}")


def _shape_arabic(text):
    """تهيئة العربية للعرض الصحيح في PDF؛ تعتمد على arabic-reshaper وpython-bidi."""
    import arabic_reshaper
    from bidi.algorithm import get_display
    return get_display(arabic_reshaper.reshape(str(text)))


def build_certificate_pdf(student_name, certificate_type, serial, issued_at):
    """إنشاء شهادة PDF عربية مع QR يحمل الرقم للتحقق داخل البوت."""
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib import colors
    import qrcode

    bundled_font = os.path.join(os.path.dirname(__file__), "assets", "Arabic-Regular.ttf")
    font_candidates = [
        bundled_font,
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansCondensed.ttf",
    ]
    font_path = next((p for p in font_candidates if os.path.exists(p)), None)
    if not font_path:
        raise RuntimeError("لم يُعثر على خط عربي مناسب لإنشاء الشهادة")
    try:
        pdfmetrics.getFont("ArabicCertificate")
    except KeyError:
        pdfmetrics.registerFont(TTFont("ArabicCertificate", font_path))

    qr = qrcode.QRCode(box_size=5, border=2)
    qr.add_data(f"COURSE-CERTIFICATE:{serial}")
    qr.make(fit=True)
    qr_image = qr.make_image(fill_color="black", back_color="white")
    qr_buffer = BytesIO()
    qr_image.save(qr_buffer, format="PNG")
    qr_buffer.seek(0)

    output = BytesIO()
    page = landscape(A4)
    c = canvas.Canvas(output, pagesize=page)
    width, height = page
    c.setStrokeColor(colors.HexColor("#9A7B35"))
    c.setLineWidth(4)
    c.rect(24, 24, width-48, height-48)
    c.setLineWidth(1)
    c.rect(34, 34, width-68, height-68)
    c.setFillColor(colors.HexColor("#263B35"))
    c.setFont("ArabicCertificate", 25)
    c.drawCentredString(width/2, height-105, _shape_arabic("شهادة إتمام / إنجاز"))
    c.setFillColor(colors.black)
    c.setFont("ArabicCertificate", 17)
    c.drawCentredString(width/2, height-165, _shape_arabic("تشهد إدارة الدورة بأن"))
    c.setFont("ArabicCertificate", 24)
    c.setFillColor(colors.HexColor("#805D1B"))
    c.drawCentredString(width/2, height-215, _shape_arabic(student_name))
    c.setFillColor(colors.black)
    c.setFont("ArabicCertificate", 16)
    c.drawCentredString(width/2, height-260, _shape_arabic(f"قد مُنحت هذه الشهادة: {certificate_type}"))
    c.setFont("ArabicCertificate", 11)
    c.drawCentredString(width/2, height-295, _shape_arabic(f"تاريخ الإصدار: {issued_at}"))
    c.setFont("Helvetica", 9)
    c.drawCentredString(width/2, 58, f"Serial: {serial}")
    from reportlab.lib.utils import ImageReader
    c.drawImage(ImageReader(qr_buffer), width-135, 48, width=78, height=78, preserveAspectRatio=True, mask='auto')
    c.setFont("ArabicCertificate", 9)
    c.drawRightString(width-145, 80, _shape_arabic("امسح الرمز ثم تحقق بالأمر /certificate_verify"))
    c.save()
    output.seek(0)
    return output


async def certificate_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    serial = " ".join(context.args).strip()
    if not serial:
        return await update.effective_message.reply_text("الصيغة: /certificate_pdf الرقم_التسلسلي")
    with db() as con:
        row = con.execute(
            "SELECT c.student_id,c.serial,c.certificate_type,c.issued_at,s.full_name "
            "FROM certificates c JOIN students s ON s.telegram_id=c.student_id WHERE c.serial=?",
            (serial,)
        ).fetchone()
    if not row:
        return await update.effective_message.reply_text("لم أجد شهادة بهذا الرقم.")
    if not is_admin(update.effective_user.id) and update.effective_user.id != int(row["student_id"]):
        return await update.effective_message.reply_text("يمكن للمدير العام أو صاحب الشهادة طلب ملفها فقط.")
    try:
        pdf = build_certificate_pdf(row["full_name"], row["certificate_type"], row["serial"], row["issued_at"][:10])
    except Exception as exc:
        logger.exception("تعذر إنشاء ملف الشهادة")
        return await update.effective_message.reply_text(f"تعذر إنشاء الشهادة: {exc}")
    filename = f"certificate_{serial}.pdf"
    await update.effective_message.reply_document(document=pdf, filename=filename,
        caption=f"شهادة {row['full_name']} — {row['certificate_type']}\nللتحقق: /certificate_verify {serial}")


def certificate_eligibility(student_id):
    """Return eligibility details using closed attendance sessions and reviewed exam scores."""
    min_attendance = float(get_setting("certificate_min_attendance", "75"))
    min_average = float(get_setting("certificate_min_average", "50"))
    require_all = get_setting("certificate_require_all_exams", "yes").lower() in ("yes", "نعم", "true", "1")
    with db() as con:
        student = con.execute("SELECT full_name,active,registration_status FROM students WHERE telegram_id=?", (student_id,)).fetchone()
        if not student or not student["active"] or student["registration_status"] != "approved":
            return False, "الطالب غير معتمد أو غير نشط.", {}
        sessions = con.execute("SELECT COUNT(*) FROM attendance_sessions WHERE active=0").fetchone()[0]
        attended = con.execute("""SELECT COUNT(DISTINCT a.session_id) FROM attendance_records a
            JOIN attendance_sessions t ON t.id=a.session_id
            WHERE a.student_id=? AND t.active=0""", (student_id,)).fetchone()[0]
        attendance_rate = (attended / sessions * 100) if sessions else 0.0
        score_row = con.execute("SELECT AVG(review_score),COUNT(review_score) FROM submissions WHERE student_id=?", (student_id,)).fetchone()
        average = float(score_row[0]) if score_row[0] is not None else None
        active_exams = con.execute("SELECT COUNT(*) FROM exams WHERE active=1").fetchone()[0]
        submitted = con.execute("""SELECT COUNT(*) FROM submissions u JOIN exams e ON e.id=u.exam_id
            WHERE u.student_id=? AND e.active=1""", (student_id,)).fetchone()[0]
        reviewed = con.execute("""SELECT COUNT(*) FROM submissions u JOIN exams e ON e.id=u.exam_id
            WHERE u.student_id=? AND e.active=1 AND u.review_score IS NOT NULL""", (student_id,)).fetchone()[0]
    problems=[]
    if attendance_rate < min_attendance:
        problems.append(f"نسبة الحضور {attendance_rate:.1f}% والمطلوب {min_attendance:.1f}%")
    if average is None or average < min_average:
        problems.append(f"متوسط الدرجات {average if average is not None else 'غير متاح'} والمطلوب {min_average:.1f}")
    if require_all and (submitted < active_exams or reviewed < active_exams):
        problems.append(f"الاختبارات المكتملة والمصححة {reviewed}/{active_exams}")
    details={"attendance":attendance_rate,"average":average,"submitted":submitted,"reviewed":reviewed,"active_exams":active_exams,
             "min_attendance":min_attendance,"min_average":min_average,"require_all":require_all}
    return not problems, ("مستوفٍ للشروط." if not problems else "لم يستوف الشروط: " + "؛ ".join(problems)), details


async def certificate_rules(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("تعديل شروط الشهادات للمدير العام فقط.")
    raw=" ".join(context.args)
    if not raw:
        return await update.effective_message.reply_text(
            "الشروط الحالية:\n"
            f"الحضور الأدنى: {get_setting('certificate_min_attendance','75')}%\n"
            f"متوسط الدرجات الأدنى: {get_setting('certificate_min_average','50')}\n"
            f"اشتراط تسليم وتصحيح جميع الاختبارات: {get_setting('certificate_require_all_exams','yes')}\n\n"
            "لتعديلها: /certificate_rules نسبة_الحضور | متوسط_الدرجات | نعم/لا\n"
            "مثال: /certificate_rules 80 | 60 | نعم")
    parts=[x.strip() for x in raw.split("|")]
    if len(parts)!=3:
        return await update.effective_message.reply_text("الصيغة: /certificate_rules نسبة_الحضور | متوسط_الدرجات | نعم/لا")
    try: attendance=float(parts[0]); average=float(parts[1])
    except ValueError: return await update.effective_message.reply_text("النسب والدرجات يجب أن تكون أرقاماً.")
    if not 0<=attendance<=100 or not 0<=average<=100 or parts[2] not in ("نعم","لا","yes","no"):
        return await update.effective_message.reply_text("تحقق من القيم: النسب بين 0 و100، والخيار الأخير نعم أو لا.")
    set_setting("certificate_min_attendance",attendance)
    set_setting("certificate_min_average",average)
    set_setting("certificate_require_all_exams","yes" if parts[2] in ("نعم","yes") else "no")
    log_event("تعديل شروط الشهادات","نجاح",raw)
    await update.effective_message.reply_text("تم حفظ شروط الاستحقاق.")


async def certificate_check_eligibility(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not (is_admin(update.effective_user.id) or has_role(update.effective_user.id,"registration") or has_role(update.effective_user.id,"review")):
        return await update.effective_message.reply_text("فحص استحقاق الشهادة متاح للإدارة المخولة فقط.")
    if not context.args or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /certificate_eligible TELEGRAM_ID")
    sid=int(context.args[0]); ok, message, d=certificate_eligibility(sid)
    if d:
        message += f"\nالحضور: {d['attendance']:.1f}% | متوسط الدرجات: {d['average'] if d['average'] is not None else 'غير متاح'}\nالتسليمات: {d['submitted']}/{d['active_exams']} | المصحح: {d['reviewed']}/{d['active_exams']}"
    await update.effective_message.reply_text(("✅ " if ok else "⚠️ ")+message)


async def certificate_auto_issue(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("إصدار الشهادات الآلي للمدير العام فقط.")
    raw=" ".join(context.args).split("|",1)
    if len(raw)!=2 or not raw[0].strip().isdigit() or not raw[1].strip():
        return await update.effective_message.reply_text("الصيغة: /certificate_auto_issue TELEGRAM_ID | نوع الشهادة")
    sid=int(raw[0].strip()); ctype=raw[1].strip()
    ok, reason, _=certificate_eligibility(sid)
    if not ok: return await update.effective_message.reply_text("لم تصدر الشهادة. "+reason)
    with db() as con:
        student=con.execute("SELECT full_name FROM students WHERE telegram_id=?",(sid,)).fetchone()
        if not student: return await update.effective_message.reply_text("الطالب غير موجود.")
        now=_now(); serial=f"CRS-{now:%Y%m%d}-{sid}-{now:%H%M%S%f}"
        con.execute("INSERT INTO certificates(student_id,serial,certificate_type,issued_at,issued_by,notes) VALUES(?,?,?,?,?,?)",
                    (sid,serial,ctype,now.isoformat(),update.effective_user.id,"صدرت آلياً بعد اجتياز شروط الاستحقاق"))
    try:
        pdf=build_certificate_pdf(student["full_name"],ctype,serial,now.strftime("%Y-%m-%d"))
        await context.bot.send_document(chat_id=sid,document=pdf,filename=f"certificate_{serial}.pdf",caption=f"مبارك! صدرت شهادتك: {ctype}\nرقم التحقق: {serial}")
        delivered="وتم إرسال ملف PDF إلى الطالب."
    except Exception as exc:
        logger.exception("تعذر إرسال الشهادة الآلية")
        delivered=f"لكن تعذر إرسال الملف إلى الطالب؛ يمكن إرساله يدوياً بالأمر /certificate_pdf {serial}. السبب: {exc}"
    log_event("إصدار شهادة آلي","نجاح",f"student={sid}; serial={serial}")
    await update.effective_message.reply_text(f"تم إصدار الشهادة للطالب {student['full_name']}\nالرقم: {serial}\n{delivered}")


async def question_quiz(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not (is_admin(update.effective_user.id) or has_role(update.effective_user.id,"exams")):
        return await update.effective_message.reply_text("إنشاء نموذج الأسئلة متاح لمسؤول الاختبارات أو المدير.")
    raw=" ".join(context.args)
    if "|" not in raw:
        return await update.effective_message.reply_text("الصيغة: /question_quiz الموضوع | العدد (من 1 إلى 20)")
    topic,count_text=[x.strip() for x in raw.split("|",1)]
    try: count=int(count_text)
    except ValueError: return await update.effective_message.reply_text("العدد يجب أن يكون رقماً.")
    if not 1<=count<=20: return await update.effective_message.reply_text("اختر عدداً بين 1 و20.")
    with db() as con:
        rows=con.execute("SELECT topic,difficulty,question FROM question_bank WHERE active=1 AND topic LIKE ? ORDER BY RANDOM() LIMIT ?",(f"%{topic}%",count)).fetchall()
    if not rows: return await update.effective_message.reply_text("لا توجد أسئلة مطابقة لهذا الموضوع.")
    body=[f"📝 نموذج أسئلة: {topic}",f"عدد الأسئلة: {len(rows)}"," "]
    for i,r in enumerate(rows,1): body.append(f"{i}. [{r['difficulty']}] {r['question']}")
    await update.effective_message.reply_text("\n".join(body)[:3900])


async def question_delete(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not (is_admin(update.effective_user.id) or has_role(update.effective_user.id,"exams")):
        return await update.effective_message.reply_text("حذف أسئلة البنك لمسؤول الاختبارات أو المدير.")
    if not context.args or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /question_delete رقم_السؤال")
    qid=int(context.args[0])
    with db() as con: cur=con.execute("UPDATE question_bank SET active=0 WHERE id=? AND active=1",(qid,))
    await update.effective_message.reply_text("تم إخفاء السؤال من البنك." if cur.rowcount else "لم أعثر على سؤال نشط بهذا الرقم.")


async def certificate_revoke(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("إلغاء شهادة متاح للمدير العام فقط.")
    raw=" ".join(context.args).split("|",1)
    if len(raw)!=2 or not raw[0].strip() or not raw[1].strip():
        return await update.effective_message.reply_text("الصيغة: /certificate_revoke الرقم_التسلسلي | سبب الإلغاء")
    serial, reason=raw[0].strip(),raw[1].strip()
    with db() as con:
        cur=con.execute("UPDATE certificates SET revoked_at=?,revoked_by=?,revocation_reason=? WHERE serial=? AND revoked_at IS NULL",(_now().isoformat(),update.effective_user.id,reason,serial))
    if not cur.rowcount:
        return await update.effective_message.reply_text("لم تُلغَ الشهادة: الرقم غير موجود أو أن الشهادة ملغاة سابقاً.")
    log_event("إلغاء شهادة","نجاح",f"serial={serial}; reason={reason}")
    await update.effective_message.reply_text("تم إلغاء الشهادة وتحديث حالة التحقق منها.")


async def license_add(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id) and not has_role(update.effective_user.id,"supervision"):
        return await update.effective_message.reply_text("إضافة الإجازات العلمية متاحة للمدير أو مسؤول الإشراف.")
    raw=" ".join(context.args).split("|",4)
    if len(raw)<4 or not raw[0].strip().isdigit() or not all(x.strip() for x in raw[1:4]):
        return await update.effective_message.reply_text("الصيغة: /license_add TELEGRAM_ID | اسم المجيز | نوع الإجازة | تاريخها | تفاصيل اختيارية")
    sid=int(raw[0].strip()); grantor,kind,issued= [x.strip() for x in raw[1:4]]; details=raw[4].strip() if len(raw)>4 else ""
    with db() as con:
        student=con.execute("SELECT full_name FROM students WHERE telegram_id=?",(sid,)).fetchone()
        if not student: return await update.effective_message.reply_text("الطالب غير موجود.")
        cur=con.execute("INSERT INTO scientific_licenses(student_id,grantor,license_type,issued_at,details,recorded_by,created_at) VALUES(?,?,?,?,?,?,?)",(sid,grantor,kind,issued,details,update.effective_user.id,_now().isoformat()))
    log_event("إضافة إجازة علمية","نجاح",f"student={sid}; license={cur.lastrowid}")
    await update.effective_message.reply_text(f"تم تسجيل الإجازة العلمية للطالب {student['full_name']} برقم {cur.lastrowid}.")


async def licenses_list(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not (is_admin(update.effective_user.id) or has_role(update.effective_user.id,"supervision")):
        return await update.effective_message.reply_text("عرض سجل الإجازات متاح للإدارة المخولة فقط.")
    if not context.args or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /licenses TELEGRAM_ID")
    sid=int(context.args[0])
    with db() as con:
        rows=con.execute("SELECT id,grantor,license_type,issued_at,details FROM scientific_licenses WHERE student_id=? ORDER BY id DESC LIMIT 30",(sid,)).fetchall()
        student=con.execute("SELECT full_name FROM students WHERE telegram_id=?",(sid,)).fetchone()
    if not student: return await update.effective_message.reply_text("الطالب غير موجود.")
    if not rows: return await update.effective_message.reply_text(f"لا توجد إجازات مسجلة للطالب {student['full_name']}.")
    body=[f"📜 سجل الإجازات العلمية: {student['full_name']}"]
    body.extend(f"#{r['id']} | {r['license_type']}\nالمجيز: {r['grantor']} | التاريخ: {r['issued_at']}"+(f"\nالتفاصيل: {r['details']}" if r['details'] else "") for r in rows)
    await update.effective_message.reply_text("\n\n".join(body)[:3900])


async def certificate_verify(update: Update, context: ContextTypes.DEFAULT_TYPE):
    serial=" ".join(context.args).strip()
    if not serial: return await update.effective_message.reply_text("الصيغة: /certificate_verify الرقم_التسلسلي")
    with db() as con:
        row=con.execute("SELECT c.serial,c.certificate_type,c.issued_at,c.revoked_at,c.revocation_reason,s.full_name FROM certificates c JOIN students s ON s.telegram_id=c.student_id WHERE c.serial=?",(serial,)).fetchone()
    if not row: return await update.effective_message.reply_text("❌ لم يُعثر على شهادة بهذا الرقم.")
    if row["revoked_at"]:
        return await update.effective_message.reply_text(f"⛔ هذه الشهادة ملغاة وليست صالحة.\nالاسم: {row['full_name']}\nالرقم: {row['serial']}\nسبب الإلغاء: {row['revocation_reason'] or 'غير محدد'}")
    await update.effective_message.reply_text(f"✅ شهادة سارية ومسجلة في قاعدة بيانات الدورة.\nالاسم: {row['full_name']}\nالنوع: {row['certificate_type']}\nتاريخ الإصدار: {row['issued_at']}\nالرقم: {row['serial']}")


async def post_init(application: Application):
    await application.bot.set_my_commands([
        BotCommand("start", "عرض القائمة الرئيسية"),
        BotCommand("about", "التعريف بالدورة"),
        BotCommand("panel", "لوحة إدارة الدورة"),
        BotCommand("program", "إعداد المقرر الأسبوعي نصوصاً وصوراً وملفات"),
        BotCommand("status", "حالة البوت"),
        BotCommand("help", "المساعدة"),
        BotCommand("setgroup", "ربط مجموعة الدورة"),
        BotCommand("settopic", "ربط موضوع تيليجرام الحالي"),
        BotCommand("topics", "حالة ربط المواضيع"),
        BotCommand("setstart", "تحديد بداية الدورة"),
        BotCommand("sendannouncement", "إرسال إعلان إلى موضوع الإعلانات"),
        BotCommand("sendlecture", "إرسال رسالة إلى موضوع المحاضرات"),
        BotCommand("sendexam", "إرسال رسالة إلى موضوع الاختبارات"),
        BotCommand("sendsolution", "إرسال رسالة إلى موضوع الحلول"),
        BotCommand("sendmotivation", "إرسال رسالة تحفيزية"),
        BotCommand("sendinfo", "إرسال معلومات الدورة والأساتذة"),
        BotCommand("senddiscussion", "إرسال رسالة إلى النقاشات"),
        BotCommand("cancel", "إلغاء العملية الحالية"),
        BotCommand("register", "تسجيل الطالب"),
        BotCommand("registersupervisor", "تسجيل المشرف أو المشرفة"),
        BotCommand("staffpanel", "لوحة الصلاحيات الممنوحة"),
        BotCommand("grantrole", "منح صلاحية لموظف (للمدير)"),
        BotCommand("revokerole", "سحب صلاحية موظف (للمدير)"),
        BotCommand("importexcel", "استيراد بيانات Excel (للمدير)"),
        BotCommand("importconfirm", "اعتماد استيراد Excel بعد المعاينة"),
        BotCommand("exceltemplate", "تنزيل نموذج Excel"),
        BotCommand("present", "تسجيل الحضور"),
        BotCommand("leave", "تسجيل الانصراف من المحاضرة"),
        BotCommand("submit", "تسليم حل الاختبار PDF"),
        BotCommand("report", "تقرير الطلاب والحضور والتسليمات"),
        BotCommand("backup", "إنشاء نسخة احتياطية"),
        BotCommand("restore", "استعادة نسخة احتياطية (المدير)"),
        BotCommand("supervisor_report", "تقرير المشرف عن طلابه"),
        BotCommand("setsupervisorinfo", "تحديث مهمة وبيانات المشرف (للمدير)"),
        BotCommand("lecture_add", "جدولة محاضرة وتذكير قبلها"),
        BotCommand("lectures", "عرض المحاضرات المجدولة"),
        BotCommand("lecture_delete", "إلغاء محاضرة مجدولة"),
        BotCommand("question_add", "إضافة سؤال إلى بنك الأسئلة"),
        BotCommand("question_list", "عرض أسئلة بنك الأسئلة"),
        BotCommand("question_quiz", "إنشاء نموذج عشوائي من بنك الأسئلة"),
        BotCommand("question_delete", "إخفاء سؤال من البنك"),
        BotCommand("certificate_issue", "تسجيل إصدار شهادة"),
        BotCommand("certificate_verify", "التحقق من شهادة"),
        BotCommand("certificate_revoke", "إلغاء شهادة مع تسجيل السبب"),
        BotCommand("license_add", "تسجيل إجازة علمية"),
        BotCommand("licenses", "عرض سجل الإجازات العلمية"),
        BotCommand("certificate_rules", "ضبط شروط استحقاق الشهادات"),
        BotCommand("certificate_eligible", "فحص استحقاق طالب للشهادة"),
        BotCommand("certificate_auto_issue", "إصدار شهادة بعد تحقق الشروط"),
        BotCommand("certificate_pdf", "إرسال ملف الشهادة PDF"),
    ])
    scheduler = AsyncIOScheduler(timezone=TIMEZONE)
    weekly_day = get_setting("weekly_publish_day", "sat")
    weekly_time = get_setting("weekly_publish_time", "20:00")
    try:
        weekly_hour, weekly_minute = [int(x) for x in weekly_time.split(":", 1)]
        if weekly_day not in WEEKDAY_NAMES or not (0 <= weekly_hour <= 23 and 0 <= weekly_minute <= 59):
            raise ValueError
    except Exception:
        weekly_day, weekly_hour, weekly_minute = "sat", 20, 0
    scheduler.add_job(
        scheduled_weekly_program, "cron", day_of_week=weekly_day, hour=weekly_hour, minute=weekly_minute,
        args=[application], id="weekly_program", replace_existing=True,
        misfire_grace_time=3600
    )
    scheduler.add_job(scheduled_exam_sunday, "cron", day_of_week="sun", hour=12, minute=0, args=[application], id="exam_sunday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_zoom_sunday, "cron", day_of_week="sun", hour=22, minute=0, args=[application], id="zoom_sunday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_deadline_tuesday, "cron", day_of_week="tue", hour=0, minute=0, args=[application], id="deadline_monday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_exam_wednesday, "cron", day_of_week="tue", hour=12, minute=0, args=[application], id="exam_tuesday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_zoom_tuesday, "cron", day_of_week="tue", hour=22, minute=0, args=[application], id="zoom_tuesday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_deadline_friday, "cron", day_of_week="thu", hour=0, minute=0, args=[application], id="deadline_wednesday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_exam_thursday, "cron", day_of_week="thu", hour=12, minute=0, args=[application], id="exam_thursday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_deadline_friday_final, "cron", day_of_week="sat", hour=0, minute=0, args=[application], id="deadline_friday", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_reminder_exam1, "cron", day_of_week="mon", hour=20, minute=0, args=[application], id="reminder_exam1", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_reminder_exam2, "cron", day_of_week="wed", hour=20, minute=0, args=[application], id="reminder_exam2", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(scheduled_reminder_exam3, "cron", day_of_week="fri", hour=20, minute=0, args=[application], id="reminder_exam3", replace_existing=True, misfire_grace_time=3600)
    scheduler.add_job(
        scheduled_motivation, "cron", hour=9, minute=0,
        args=[application], id="daily_motivation", replace_existing=True,
        misfire_grace_time=3600
    )
    scheduler.add_job(
        daily_backup_job, "cron", hour=3, minute=15, timezone=TIMEZONE,
        args=[application], id="daily_database_backup", replace_existing=True,
        misfire_grace_time=3600
    )
    scheduler.start()
    application.bot_data["scheduler"] = scheduler
    with db() as con:
        future_lectures = con.execute("SELECT * FROM lecture_schedule WHERE active=1").fetchall()
    for lecture in future_lectures:
        try: schedule_lecture_reminder(application, lecture)
        except Exception: logger.exception("تعذر جدولة تذكير المحاضرة %s", lecture["id"])
    with db() as con:
        saved_schedules = con.execute("SELECT * FROM scheduled_messages WHERE active=1").fetchall()
    for saved in saved_schedules:
        try:
            register_scheduled_message(application, saved)
        except Exception:
            logger.exception("تعذر استعادة الرسالة المجدولة %s", saved["id"])
    logger.info("تم تشغيل جدول المواعيد والرسائل المخصصة بتوقيت مكة.")


async def post_shutdown(application: Application):
    scheduler = application.bot_data.get("scheduler")
    if scheduler:
        scheduler.shutdown(wait=False)



# -------------------- إدارة الطلاب والحضور والاختبارات والتقارير --------------------
REGISTRATION_FIELD_LABELS = {
    "telegram_id": "معرّف تيليجرام", "registration_no": "رقم التسجيل", "full_name": "الاسم الثلاثي", "first_name": "الاسم",
    "father_name": "اسم الأب", "last_name": "اللقب", "phone": "رقم واتساب",
    "username": "اسم مستخدم تيليجرام", "active": "الحساب نشط", "created_at": "تاريخ التسجيل",
    "nationality": "الجنسية", "residence_country": "الإقامة الحالية", "residence_city": "المدينة/الولاية",
    "birth_place": "محل الميلاد", "age": "العمر (سجل قديم)", "birth_year": "عام الميلاد",
    "mother_tongue": "اللغة الأم", "other_languages": "اللغات الأخرى", "occupation": "العمل/الوظيفة",
    "study_level": "المؤهل الدراسي (أعلى شهادة)", "education_stage": "المستوى الدراسي الحالي",
    "gender": "الجنس", "title": "اللقب", "sheet_sync_status": "حالة مزامنة Google Sheets",
    "sheet_synced_at": "تاريخ آخر مزامنة", "faraid_level": "مستوى علم الفرائض", "studied_faraid": "دراسة الفرائض سابقاً",
    "faraid_courses": "الدورات والمتون السابقة", "bahuti_course_no": "رقم دورة الإمام البهوتي", "certificate_status": "حالة الإجازة", "academic_number": "الرقم الأكاديمي",
    "supervisor_name": "اسم المشرف", "declaration": "الإقرار", "registration_status": "حالة التسجيل",
    "duty": "المهمة", "committee": "اللجنة", "specialization": "التخصص", "experience": "الخبرة",
    "gender": "الجنس", "title": "اللقب", "academic_qualification": "المؤهل الأكاديمي",
    "faraid_qualification": "التأهيل في علم الفرائض"
}


def _sync_status_ar(value):
    return {"synced": "تمت المزامنة", "error": "تعذرت المزامنة", "not_configured": "Google Sheets غير مهيأ", "pending": "لم تُجر المزامنة بعد"}.get(value or "pending", value or "غير معروف")


def _registration_rows(table):
    if table not in ("students", "supervisors"):
        raise ValueError("جدول غير مسموح")
    with db() as con:
        rows = con.execute(f"SELECT * FROM {table} ORDER BY created_at DESC").fetchall()
        cols = [r[1] for r in con.execute(f"PRAGMA table_info({table})").fetchall()]
    return cols, [dict(r) for r in rows]


def _sync_registration_google_sheet(table, record):
    """Send a registration upsert to the secured Google Apps Script bridge."""
    if table not in ("students", "supervisors"):
        return "error"
    if not (GOOGLE_BRIDGE_URL and GOOGLE_BRIDGE_SECRET):
        return "not_configured"
    try:
        spreadsheet_id = (GOOGLE_STUDENTS_SHEET_ID if table == "students"
                          else GOOGLE_SUPERVISORS_SHEET_ID)
        if not spreadsheet_id:
            logger.error("Google Sheet ID is missing for %s", table)
            return "not_configured"
        payload = {
            "secret": GOOGLE_BRIDGE_SECRET,
            "type": table,
            "action": "upsert",
            "spreadsheet_id": spreadsheet_id,
            "sheet_id": spreadsheet_id,
            "sheet_name": ("الطلاب" if table == "students" else "المشرفون"),
            "key_field": "telegram_id",
            "data": dict(record),
        }
        request = urllib.request.Request(
            GOOGLE_BRIDGE_URL,
            data=json.dumps(payload, ensure_ascii=False, default=str).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(request, timeout=40) as response:
            result = json.loads(response.read().decode("utf-8"))
        if result.get("success") is True:
            return "synced"
        logger.error("Google Bridge rejected %s sync: %s", table, result.get("error", result))
        return "error"
    except urllib.error.HTTPError as exc:
        try:
            detail = exc.read().decode("utf-8", errors="replace")[:1000]
        except Exception:
            detail = "تعذر قراءة تفاصيل الخطأ"
        logger.error("Google Bridge HTTP %s for %s: %s", exc.code, table, detail)
        return "error"
    except Exception:
        logger.exception("فشل إرسال تسجيل %s إلى Google Bridge", table)
        return "error"


async def sync_registration_google_sheet(table, telegram_id):
    try:
        with db() as con:
            row = con.execute(f"SELECT * FROM {table} WHERE telegram_id=?", (telegram_id,)).fetchone()
        if not row:
            return "missing"
        status = await asyncio.to_thread(_sync_registration_google_sheet, table, dict(row))
        with db() as con:
            con.execute(f"UPDATE {table} SET sheet_sync_status=?, sheet_synced_at=? WHERE telegram_id=?",
                        (status, _now().isoformat() if status == "synced" else "", telegram_id))
        return status
    except Exception:
        logger.exception("تعذر تجهيز مزامنة Google Sheets")
        return "error"


async def sync_all_registrations(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    results = []
    for table, label in (("students", "الطلاب"), ("supervisors", "المشرفون")):
        _, rows = _registration_rows(table)
        ok = 0
        failed = 0
        for row in rows:
            status = await asyncio.to_thread(_sync_registration_google_sheet, table, row)
            with db() as con:
                con.execute(f"UPDATE {table} SET sheet_sync_status=?, sheet_synced_at=? WHERE telegram_id=?",
                            (status, _now().isoformat() if status == "synced" else "", row.get("telegram_id")))
            if status == "synced": ok += 1
            else: failed += 1
        results.append(f"{label}: نجح {ok} | تعذر {failed} | الإجمالي {len(rows)}")
    await update.effective_message.reply_text(
        "نتيجة المزامنة إلى Google Sheets:\n" + "\n".join(results) +
        "\n\nإذا تعذرت المزامنة، راجع سجل التشغيل في EthioDeploy. التسجيلات تبقى محفوظة في قاعدة بيانات البوت.")


async def google_services_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Check the public Apps Script bridge endpoint without exposing its secret."""
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if not (GOOGLE_BRIDGE_URL and GOOGLE_BRIDGE_SECRET):
        return await update.effective_message.reply_text(
            "وسيط Google غير مهيأ. تحقق من GOOGLE_BRIDGE_URL وGOOGLE_BRIDGE_SECRET في EthioDeploy.")
    try:
        request = urllib.request.Request(GOOGLE_BRIDGE_URL, method="GET")
        with urllib.request.urlopen(request, timeout=25) as response:
            result = json.loads(response.read().decode("utf-8"))
        if result.get("success") and result.get("status") == "ready":
            await update.effective_message.reply_text(
                "وسيط Google: متصل ويستجيب.\n"
                "جدول الطلاب: معرّفه مضبوط.\n"
                "جدول المشرفين: معرّفه مضبوط.\n"
                "ملاحظة: هذا فحص لاستجابة الوسيط فقط، وليس اختبار كتابة حيّاً في الجدولين.")
        else:
            await update.effective_message.reply_text("استجابة غير متوقعة من وسيط Google؛ راجع نشر Apps Script.")
    except Exception:
        logger.exception("فشل فحص Google Bridge")
        await update.effective_message.reply_text(
            "تعذر الاتصال بوسيط Google. تحقق من رابط النشر وإعداد الوصول Anyone.")


def build_registration_dashboard():
    with db() as con:
        students = con.execute("SELECT COUNT(*) FROM students").fetchone()[0]
        supervisors = con.execute("SELECT COUNT(*) FROM supervisors").fetchone()[0]
        pending = con.execute("SELECT COUNT(*) FROM students WHERE registration_status='pending'").fetchone()[0]
        approved = con.execute("SELECT COUNT(*) FROM students WHERE registration_status='approved'").fetchone()[0]
        certs = con.execute("SELECT COUNT(*) FROM student_documents").fetchone()[0]
        cert_pending = con.execute("SELECT COUNT(*) FROM student_documents WHERE review_status='pending'").fetchone()[0]
        no_cert = con.execute("SELECT COUNT(*) FROM students WHERE COALESCE(certificate_status,'not_provided')='not_provided'").fetchone()[0]
        unsynced = con.execute("SELECT COUNT(*) FROM students WHERE COALESCE(sheet_sync_status,'pending')!='synced'").fetchone()[0]
    return ("📊 لوحة التسجيل\n\n" + f"الطلاب: {students}\nالمشرفون: {supervisors}\nطلبات الطلاب المعلقة: {pending}\nالطلاب المعتمدون: {approved}\n" +
        f"الإجازات المرفقة: {certs}\nالإجازات التي تنتظر المراجعة: {cert_pending}\nطلاب بلا إجازة مرفقة: {no_cert}\nطلاب لم تكتمل مزامنتهم: {unsynced}\n\n" +
        "البحث عن طالب: /findstudent الاسم أو رقم التسجيل أو Telegram ID\nتصدير الطلاب: /exportstudents\nتصدير المشرفين: /exportsupervisors\nفحص اتصال Google: /googlestatus")

async def registration_dashboard(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    await update.effective_message.reply_text(build_registration_dashboard())

async def find_student(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    query = " ".join(context.args).strip()
    if not query:
        return await update.effective_message.reply_text("الصيغة: /findstudent الاسم أو رقم التسجيل أو Telegram ID")
    with db() as con:
        if query.isdigit():
            rows = con.execute("SELECT telegram_id,registration_no,full_name,registration_status FROM students WHERE telegram_id=? OR registration_no LIKE ? LIMIT 10", (int(query), f"%{query}%")).fetchall()
        else:
            rows = con.execute("SELECT telegram_id,registration_no,full_name,registration_status FROM students WHERE full_name LIKE ? OR registration_no LIKE ? ORDER BY created_at DESC LIMIT 10", (f"%{query}%",f"%{query}%")).fetchall()
    if not rows:
        return await update.effective_message.reply_text("لم أعثر على طالب بهذه البيانات.")
    buttons = [[InlineKeyboardButton(f"{r['registration_no'] or 'بلا رقم'} — {r['full_name'][:35]}", callback_data=f"student_card:{r['telegram_id']}")] for r in rows]
    await update.effective_message.reply_text("نتائج البحث:", reply_markup=InlineKeyboardMarkup(buttons))

async def retry_certificate_drive_uploads(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if not (GOOGLE_SERVICE_ACCOUNT_JSON and GOOGLE_DRIVE_CERTIFICATES_FOLDER_ID):
        return await update.effective_message.reply_text("لم تُضبط بيانات Google Drive بعد. أضف GOOGLE_DRIVE_CERTIFICATES_FOLDER_ID وبيانات حساب الخدمة.")
    with db() as con:
        rows = con.execute("SELECT * FROM student_documents WHERE document_type='faraid_license' AND COALESCE(drive_file_id,'')='' ORDER BY uploaded_at").fetchall()
    ok = 0
    for row in rows:
        try:
            tg_file = await context.bot.get_file(row["telegram_file_id"])
            buf = BytesIO(); await tg_file.download_to_memory(out=buf)
            if len(buf.getvalue()) > 20 * 1024 * 1024: continue
            mime = "application/pdf" if row["file_kind"] == "pdf" else "image/jpeg"
            drive_id, link = await asyncio.to_thread(_upload_certificate_to_drive, buf.getvalue(), row["file_name"], mime, row["student_id"])
            if drive_id:
                with db() as con:
                    student = con.execute("SELECT registration_no,full_name FROM students WHERE telegram_id=?", (row["student_id"],)).fetchone()
                    con.execute("UPDATE student_documents SET drive_file_id=?,drive_web_view_link=? WHERE id=?", (drive_id,link,row["id"]))
                if student:
                    await asyncio.to_thread(_rename_drive_certificate, drive_id, student["registration_no"] or f"STU-{row['student_id']}", student["full_name"], row["file_name"])
                ok += 1
        except Exception:
            logger.exception("فشل إعادة رفع مستند الطالب %s", row["student_id"])
    await update.effective_message.reply_text(f"اكتملت إعادة المحاولة: نجح رفع {ok} من {len(rows)} ملفاً.")

async def get_student_certificate(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if not context.args or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /getcertificate TELEGRAM_ID")
    sid = int(context.args[0])
    with db() as con:
        doc = con.execute("SELECT telegram_file_id,file_name,drive_web_view_link FROM student_documents WHERE student_id=? AND document_type='faraid_license'", (sid,)).fetchone()
    if not doc:
        return await update.effective_message.reply_text("لا توجد إجازة مرفقة لهذا الطالب.")
    await update.effective_message.reply_text("ملف الإجازة: " + (doc["drive_web_view_link"] or "لم ينجح رفعه إلى Drive؛ أرسل الملف المحفوظ في تيليجرام."))
    if doc["telegram_file_id"]:
        if doc["file_name"].lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
            await context.bot.send_photo(update.effective_chat.id, doc["telegram_file_id"], caption=f"إجازة الطالب {sid} — {doc['file_name']}")
        else:
            await context.bot.send_document(update.effective_chat.id, doc["telegram_file_id"], caption=f"إجازة الطالب {sid} — {doc['file_name']}")

async def certificate_review_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if len(context.args) < 2 or not context.args[0].isdigit() or context.args[1] not in ("مقبولة", "تحتاج_استكمال", "مرفوضة"):
        return await update.effective_message.reply_text("الصيغة: /certificatestatus TELEGRAM_ID مقبولة|تحتاج_استكمال|مرفوضة")
    sid, status = int(context.args[0]), context.args[1]
    with db() as con:
        cur = con.execute("UPDATE student_documents SET review_status=? WHERE student_id=? AND document_type='faraid_license'", (status,sid))
        con.execute("UPDATE students SET certificate_status=? WHERE telegram_id=?", (status,sid))
    if not cur.rowcount:
        return await update.effective_message.reply_text("لا توجد إجازة مرفقة لهذا الطالب.")
    log_entity_change("student",sid,"تحديث حالة الإجازة",update.effective_user.id,status)
    await update.effective_message.reply_text("تم تحديث حالة الإجازة.")
    try:
        await context.bot.send_message(sid, f"تم تحديث حالة الإجازة إلى: {status.replace('_',' ')}")
    except Exception: pass

async def _send_registration_excel(update: Update, kind: str):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    kind = kind.strip().lower()
    mapping = {"students": ("students", "بيانات_الطلاب.xlsx", "بيانات الطلاب"),
               "supervisors": ("supervisors", "بيانات_المشرفين.xlsx", "بيانات المشرفين")}
    if kind not in mapping:
        return await update.effective_message.reply_text("اختر نوع التصدير:\n/exportstudents\n/exportsupervisors")
    table, filename, sheet_title = mapping[kind]
    cols, rows = _registration_rows(table)
    document_map = {}
    if table == "students":
        with db() as con:
            docs = con.execute("SELECT student_id,file_name,drive_web_view_link,review_status FROM student_documents WHERE document_type='faraid_license'").fetchall()
        document_map = {int(d["student_id"]): dict(d) for d in docs}
        cols = list(cols) + ["certificate_file_name", "certificate_drive_link", "certificate_review_status"]
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    headers = [REGISTRATION_FIELD_LABELS.get(str(c), str(c)) for c in cols]
    headers = ["اسم ملف الإجازة" if c == "certificate_file_name" else "رابط الإجازة في Drive" if c == "certificate_drive_link" else "حالة مراجعة الإجازة" if c == "certificate_review_status" else c for c in headers]
    ws.append(headers)
    for row in rows:
        values = [row.get(c) if row.get(c) is not None else "" for c in cols if c not in ("certificate_file_name", "certificate_drive_link", "certificate_review_status")]
        if table == "students":
            doc = document_map.get(int(row.get("telegram_id") or 0), {})
            values.extend([doc.get("file_name", ""), doc.get("drive_web_view_link", ""), doc.get("review_status", "لا توجد")])
        ws.append(values)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for column in ws.columns:
        letter = column[0].column_letter
        max_len = max((len(str(cell.value or "")) for cell in column), default=10)
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 40)
    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    await update.effective_message.reply_document(document=buffer, filename=filename,
        caption=f"{sheet_title} — عدد السجلات: {len(rows)}")


async def export_students_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    return await _send_registration_excel(update, "students")


async def export_supervisors_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    return await _send_registration_excel(update, "supervisors")


def _now():
    return datetime.now(TIMEZONE)

REGISTRATION_COUNTRIES = [
    "الجزائر", "تونس", "ليبيا", "المغرب", "مصر", "السعودية", "اليمن", "السودان", "سوريا", "لبنان",
    "موريتانيا", "فلسطين", "الأردن", "العراق", "الكويت", "قطر", "البحرين", "الإمارات", "عُمان",
    "تركيا", "باكستان", "إندونيسيا", "ماليزيا", "بنغلاديش", "أفغانستان", "نيجيريا", "إيران", "أذربيجان",
    "فرنسا", "ألمانيا", "بريطانيا", "إسبانيا", "إيطاليا", "كندا", "الولايات المتحدة", "أخرى"
]
REGISTRATION_MOTHER_TONGUES = ["العربية", "الأمازيغية", "الفرنسية", "الإنجليزية", "الأوردية", "التركية", "الإندونيسية", "البنغالية", "أخرى"]
REGISTRATION_OCCUPATIONS = ["طالب", "معلم", "أستاذ جامعي", "موظف", "إمام أو خطيب", "متفرغ لطلب العلم", "أعمال حرة", "متقاعد", "أخرى"]


def registration_choice_keyboard(options, columns=2, include_other=False):
    values = list(options)
    if include_other and "أخرى" not in values:
        values.append("أخرى")
    rows = [values[i:i + columns] for i in range(0, len(values), columns)]
    rows = [list(reversed(row)) for row in rows]  # ملاءمة ترتيب الأزرار للواجهة العربية
    return ReplyKeyboardMarkup([[KeyboardButton(x) for x in row] for row in rows],
                               resize_keyboard=True, one_time_keyboard=True)


def registration_country_keyboard():
    return registration_choice_keyboard(REGISTRATION_COUNTRIES, columns=2, include_other=True)


def registration_study_level_keyboard():
    return registration_choice_keyboard([
        "متوسط", "ثانوي", "جامعي", "ليسانس", "ماستر", "دكتوراه", "دراسات عليا", "أخرى"
    ], columns=2)


def registration_faraid_level_keyboard():
    return registration_choice_keyboard([
        "مبتدئ", "متوسط", "متقدم"
    ], columns=2)


def faraid_courses_keyboard():
    courses = ["الرابطة", "الزليباتي", "الشيباني", "الحيالية", "بلاد الشام", "زيد", "دورة الإمام البهوتي"]
    rows = [list(reversed(courses[i:i+2])) for i in range(0, len(courses), 2)]
    rows = [[KeyboardButton(x) for x in row] for row in rows]
    rows.extend([[KeyboardButton("لا توجد"), KeyboardButton("أخرى")], [KeyboardButton("تم الاختيار")]])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True, one_time_keyboard=False)


def phone_request_keyboard():
    return ReplyKeyboardMarkup([[KeyboardButton("📱 إرسال رقم الهاتف", request_contact=True)]],
                               resize_keyboard=True, one_time_keyboard=True)


def _normalise_digits(value):
    return str(value).translate(str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789"))


def _save_registration_draft(user_id, form_type, data, step):
    try:
        with db() as con:
            con.execute("""INSERT INTO registration_drafts(telegram_id,form_type,data_json,current_step,updated_at)
                VALUES(?,?,?,?,?) ON CONFLICT(telegram_id,form_type) DO UPDATE SET
                data_json=excluded.data_json,current_step=excluded.current_step,updated_at=excluded.updated_at""",
                (int(user_id), form_type, json.dumps(data, ensure_ascii=False), str(step), _now().isoformat()))
    except Exception:
        logger.exception("تعذر حفظ مسودة التسجيل %s", form_type)

def _delete_registration_draft(user_id, form_type):
    with db() as con:
        con.execute("DELETE FROM registration_drafts WHERE telegram_id=? AND form_type=?", (int(user_id), form_type))

async def registration_collect_with_draft(update, context):
    result = await registration_collect(update, context)
    uid = update.effective_user.id
    data = context.user_data.get("student_registration")
    step = context.user_data.get("registration_step")
    if data and result != ConversationHandler.END:
        _save_registration_draft(uid, "student", data, step or "")
    else:
        _delete_registration_draft(uid, "student")
    return result

async def supervisor_registration_collect_with_draft(update, context):
    result = await supervisor_registration_collect(update, context)
    uid = update.effective_user.id
    data = context.user_data.get("supervisor_registration")
    step = context.user_data.get("supervisor_registration_step")
    if data and result != ConversationHandler.END:
        _save_registration_draft(uid, "supervisor", data, step or "")
    else:
        _delete_registration_draft(uid, "supervisor")
    return result

def _rename_drive_certificate(drive_file_id, registration_no, full_name, original_name):
    if not (drive_file_id and GOOGLE_SERVICE_ACCOUNT_JSON):
        return
    try:
        from google.oauth2.service_account import Credentials
        from googleapiclient.discovery import build
        creds = Credentials.from_service_account_info(json.loads(GOOGLE_SERVICE_ACCOUNT_JSON), scopes=["https://www.googleapis.com/auth/drive.file"])
        service = build("drive", "v3", credentials=creds, cache_discovery=False)
        clean_name = "_".join((full_name or "طالب").split())[:70]
        extension = ".pdf" if (original_name or "").lower().endswith(".pdf") else ".jpg"
        service.files().update(fileId=drive_file_id, body={"name": f"{registration_no}_{clean_name}_الإجازة{extension}"}).execute()
    except Exception:
        logger.exception("تعذر إعادة تسمية ملف الإجازة في Google Drive")

def _upload_certificate_to_drive(file_bytes, file_name, mime_type, student_id):
    if not (GOOGLE_SERVICE_ACCOUNT_JSON and GOOGLE_DRIVE_CERTIFICATES_FOLDER_ID):
        return "", ""
    try:
        from google.oauth2.service_account import Credentials
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseUpload
        creds_info = json.loads(GOOGLE_SERVICE_ACCOUNT_JSON)
        creds = Credentials.from_service_account_info(creds_info, scopes=["https://www.googleapis.com/auth/drive.file"])
        service = build("drive", "v3", credentials=creds, cache_discovery=False)
        safe_name = f"STU-{int(student_id)}_{file_name}"[:180]
        media = MediaIoBaseUpload(BytesIO(file_bytes), mimetype=mime_type or "application/octet-stream", resumable=True)
        result = service.files().create(body={"name": safe_name, "parents": [GOOGLE_DRIVE_CERTIFICATES_FOLDER_ID]},
            media_body=media, fields="id,webViewLink").execute()
        return result.get("id", ""), result.get("webViewLink", "")
    except Exception:
        logger.exception("فشل رفع إجازة الطالب إلى Google Drive")
        return "", ""

async def receive_student_certificate(update, context):
    msg = update.effective_message
    data = context.user_data.setdefault("student_registration", {})
    photo = msg.photo[-1] if msg.photo else None
    document = msg.document
    if not photo and not document:
        await msg.reply_text("أرسل الإجازة صورة أو ملف PDF فقط، وبحجم لا يتجاوز 20 ميغابايت.")
        return REG_CERTIFICATE
    if document:
        mime = (document.mime_type or "").lower()
        filename = document.file_name or "certificate.pdf"
        if mime != "application/pdf" and not filename.lower().endswith(".pdf"):
            await msg.reply_text("المسموح ملف PDF أو صورة فقط. أعد إرسال الإجازة بصيغة صحيحة.")
            return REG_CERTIFICATE
        file_obj = document
        file_kind = "pdf"
        file_size = document.file_size or 0
    else:
        file_obj = photo
        file_kind = "photo"
        filename = f"ijaza_{update.effective_user.id}.jpg"
        file_size = photo.file_size or 0
        mime = "image/jpeg"
    if file_size > 20 * 1024 * 1024:
        await msg.reply_text("حجم الملف أكبر من 20 ميغابايت. أرسل نسخة أصغر.")
        return REG_CERTIFICATE
    tg_file = await context.bot.get_file(file_obj.file_id)
    buffer = BytesIO()
    await tg_file.download_to_memory(out=buffer)
    content = buffer.getvalue()
    if len(content) > 20 * 1024 * 1024:
        await msg.reply_text("حجم الملف أكبر من 20 ميغابايت. أرسل نسخة أصغر.")
        return REG_CERTIFICATE
    data["certificate_file_id"] = file_obj.file_id
    data["certificate_file_unique_id"] = getattr(file_obj, "file_unique_id", "")
    data["certificate_file_name"] = filename
    data["certificate_file_size"] = len(content)
    data["certificate_file_kind"] = file_kind
    drive_id, drive_link = await asyncio.to_thread(_upload_certificate_to_drive, content, filename, mime, update.effective_user.id)
    data["certificate_drive_file_id"] = drive_id
    data["certificate_drive_link"] = drive_link
    data["certificate_status"] = "uploaded"
    context.user_data["registration_step"] = "declaration"
    _save_registration_draft(update.effective_user.id, "student", data, "declaration")
    drive_text = "ورُفعت إلى Google Drive." if drive_id else "وسيُعاد رفعها إلى Google Drive عند إعداد صلاحياته أو توافر الاتصال."
    await msg.reply_text("تم استلام الإجازة وحفظ معرّفها في تيليجرام " + drive_text)
    await _send_student_declaration(msg)
    return REG_DECLARATION


def birth_year_webapp_keyboard():
    """Return the real scrolling year picker button when its HTTPS URL is configured."""
    if not BIRTH_YEAR_WEBAPP_URL.startswith("https://"):
        return ReplyKeyboardRemove()
    return InlineKeyboardMarkup([[InlineKeyboardButton(
        "🗓️ اختر سنة الميلاد بالعجلة", web_app=WebAppInfo(url=BIRTH_YEAR_WEBAPP_URL)
    )]])


async def registration_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat = getattr(update, "effective_chat", None)
    if chat and chat.type != "private":
        await update.effective_message.reply_text("حفاظاً على خصوصية بياناتك، افتح المحادثة الخاصة مع البوت ثم ابدأ التسجيل هناك.")
        return ConversationHandler.END
    with db() as con:
        existing = con.execute("SELECT * FROM students WHERE telegram_id=?", (update.effective_user.id,)).fetchone()
    if existing and existing["active"] and existing["registration_status"] == "approved":
        saved = {"first_name":existing["first_name"],"father_name":existing["father_name"],"last_name":existing["last_name"],
            "gender":existing["gender"],"title":existing["title"],"phone":existing["phone"],"nationality":existing["nationality"],
            "residence":existing["residence_country"],"residence_city":existing["residence_city"],"birth_place":existing["birth_place"],
            "birth_year":existing["birth_year"],"mother_tongue":existing["mother_tongue"],"other_languages":existing["other_languages"],
            "occupation":existing["occupation"],"study_level":existing["study_level"],"education_stage":existing["education_stage"],
            "faraid_level":existing["faraid_level"],"studied_faraid":existing["studied_faraid"],"faraid_courses":existing["faraid_courses"],
            "bahuti_course_no":existing["bahuti_course_no"],"academic_number":existing["academic_number"],
            "supervisor_name":existing["supervisor_name"],"declaration":existing["declaration"]}
        await update.effective_message.reply_text("حسابك مسجل ومعتمد بالفعل، وهذه بياناتك المحفوظة:\n\n" + _student_registration_summary(saved) +
            "\n\nرقم التسجيل: " + str(existing["registration_no"]) + "\nإذا احتجت إلى تعديلها فتواصل مع الإدارة؛ لن يُنشأ تسجيل مكرر.", reply_markup=main_menu_markup(update.effective_user.id))
        return ConversationHandler.END
    with db() as con:
        draft = con.execute("SELECT data_json,current_step FROM registration_drafts WHERE telegram_id=? AND form_type='student'", (update.effective_user.id,)).fetchone()
    if draft:
        try:
            context.user_data["student_registration"] = json.loads(draft["data_json"] or "{}")
            context.user_data["registration_step"] = draft["current_step"] or "full_name"
            step = context.user_data["registration_step"]
            prompt_map = {"full_name":"الاسم الثلاثي: اكتب اسمك ثم اسم أبيك ثم اللقب.", "phone":"شارك رقم هاتفك من الزر.", "gender":"ما جنس الطالب؟", "title":"اختر اللقب المناسب.", "first_name":"أدخل اسمك الأول.", "father_name":"أدخل اسم الأب.", "last_name":"أدخل اللقب.", "nationality":"ما جنسيتك؟", "birth_place":"ما محل الميلاد؟", "residence":"ما دولة إقامتك الحالية؟", "residence_city":"ما المدينة أو الولاية؟", "birth_year":"ما عام الميلاد؟", "mother_tongue":"ما اللغة الأم؟", "other_languages":"هل تجيد لغات أخرى؟", "occupation":"ما العمل أو الوظيفة؟", "study_level":"ما المؤهل الدراسي؟", "education_stage":"ما مستواك الدراسي الحالي؟", "studied_faraid":"هل سبق لك دراسة علم الفرائض؟", "faraid_level":"ما مستواك في علم الفرائض؟", "faraid_courses":"اختر الدورات السابقة.", "bahuti_course_no":"أي دورة من دورات الإمام البهوتي التحقت بها؟", "certificate_choice":"هل لديك إجازة في علم الفرائض؟", "certificate":"أرسل صورة الإجازة أو PDF.", "academic_number":"ما رقمك الأكاديمي؟", "supervisor_choice":"من هو المشرف المسؤول عنك؟", "supervisor_name_text":"اكتب اسم المشرف.", "declaration":"يرجى مراجعة الإقرار.", "review":"راجع بياناتك وأكدها أو عدلها."}
            keyboard = ReplyKeyboardRemove()
            if step == "phone": keyboard = phone_request_keyboard()
            elif step == "gender": keyboard = registration_choice_keyboard(["ذكر", "أنثى"])
            elif step == "title": keyboard = registration_choice_keyboard(["الشيخ", "الأستاذ", "المهندس", "الدكتور"] if context.user_data["student_registration"].get("gender")=="ذكر" else ["أستاذة", "مهندسة", "دكتورة"])
            elif step in ("nationality", "residence"): keyboard = registration_country_keyboard()
            elif step == "mother_tongue": keyboard = registration_choice_keyboard(REGISTRATION_MOTHER_TONGUES, columns=2)
            elif step == "occupation": keyboard = registration_choice_keyboard(REGISTRATION_OCCUPATIONS, columns=2)
            elif step == "study_level": keyboard = registration_choice_keyboard(["ثانوي", "ليسانس", "ماستر", "دكتوراه", "دراسات عليا", "أخرى"], columns=2)
            elif step == "education_stage": keyboard = registration_choice_keyboard(["طالب ثانوي", "طالب جامعي", "متخرج", "دراسات عليا", "لا أدرس حالياً", "أخرى"], columns=2)
            elif step in ("studied_faraid", "certificate_choice"): keyboard = registration_choice_keyboard(["نعم", "لا"])
            elif step == "faraid_level": keyboard = registration_choice_keyboard(["مبتدئ", "متوسط", "متقدم"])
            elif step == "faraid_courses": keyboard = faraid_courses_keyboard()
            elif step == "bahuti_course_no": keyboard = registration_choice_keyboard([str(i) for i in range(1,11)], columns=5)
            elif step == "declaration": keyboard = registration_choice_keyboard(["فهمت وموافق وأقر", "أعتذر لن أتمكن من الالتزام"], columns=1)
            elif step == "review": keyboard = registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1)
            await update.effective_message.reply_text("استعدنا مسودة تسجيلك السابقة. يمكنك متابعة التسجيل من حيث توقفت.\n\n" + prompt_map.get(step, "تابع إدخال البيانات."), reply_markup=keyboard)
            return _registration_state(step)
        except Exception:
            logger.exception("تعذر استعادة مسودة تسجيل الطالب")
    if existing and existing["registration_status"] == "pending":
        await update.effective_message.reply_text("لديك طلب تسجيل سابق محفوظ وينتظر مراجعة الإدارة، ولن ننشئ طلباً مكرراً. إذا أردت تعديل البيانات، تواصل مع الإدارة.", reply_markup=main_menu_markup(update.effective_user.id))
        return ConversationHandler.END
    context.user_data["student_registration"] = {}
    context.user_data.pop("registration_custom_field", None)
    context.user_data["registration_step"] = "full_name"
    context.user_data.pop("registration_last_update", None)
    await update.effective_message.reply_text(
        "📝 التسجيل في الدورة\n\nالاسم الثلاثي:\nيرجى كتابة اسمك الثلاثي.\n\nملاحظة: إذا كنت من المغرب العربي، فاكتب اسمك ثم اسم أبيك ثم اللقب. أما أصحاب المشرق العربي فيكتبون الاسم الثلاثي المعتاد لديهم.",
        reply_markup=ReplyKeyboardRemove())
    return REG_FIRST_NAME


async def _finish_student_registration(update, context):
    msg, user = update.effective_message, update.effective_user
    data = context.user_data.get("student_registration", {})
    full_name = " ".join(x for x in (data.get("first_name", ""), data.get("father_name", ""), data.get("last_name", "")) if x).strip()
    with db() as con:
        existing_registration = con.execute("SELECT registration_no FROM students WHERE telegram_id=?", (user.id,)).fetchone()
        registration_no = (existing_registration["registration_no"] if existing_registration and existing_registration["registration_no"]
                           else f"STU-{(con.execute("SELECT COALESCE(MAX(CAST(SUBSTR(registration_no,5) AS INTEGER)),0) FROM students WHERE registration_no LIKE 'STU-%'").fetchone()[0] + 1):05d}")
        con.execute("""INSERT INTO students(
            telegram_id,full_name,phone,username,active,created_at,first_name,father_name,last_name,
            nationality,residence_country,residence_city,birth_place,age,birth_year,mother_tongue,other_languages,occupation,
            study_level,education_stage,gender,title,faraid_level,studied_faraid,faraid_courses,academic_number,supervisor_name,declaration,registration_no,registration_status,bahuti_course_no,certificate_status
        ) VALUES(?,?,?,?,0,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,'pending',?,?)
        ON CONFLICT(telegram_id) DO UPDATE SET
            full_name=excluded.full_name,phone=excluded.phone,username=excluded.username,
            active=0,first_name=excluded.first_name,father_name=excluded.father_name,last_name=excluded.last_name,
            nationality=excluded.nationality,residence_country=excluded.residence_country,
            residence_city=excluded.residence_city,birth_place=excluded.birth_place,age=NULL,birth_year=excluded.birth_year,
            mother_tongue=excluded.mother_tongue,other_languages=excluded.other_languages,occupation=excluded.occupation,
            study_level=excluded.study_level,education_stage=excluded.education_stage,gender=excluded.gender,title=excluded.title,
            faraid_level=excluded.faraid_level,studied_faraid=excluded.studied_faraid,
            faraid_courses=excluded.faraid_courses,academic_number=excluded.academic_number,
            supervisor_name=excluded.supervisor_name,declaration=excluded.declaration,registration_status='pending',
            bahuti_course_no=excluded.bahuti_course_no,certificate_status=excluded.certificate_status,
            registration_no=CASE WHEN COALESCE(students.registration_no,'')='' THEN excluded.registration_no ELSE students.registration_no END""",
            (user.id,full_name,data.get("phone",""),user.username or "",_now().isoformat(),
             data.get("first_name",""),data.get("father_name",""),data.get("last_name",""),data.get("nationality",""),
             data.get("residence",""),data.get("residence_city",""),data.get("birth_place",""),None,data.get("birth_year"),
             data.get("mother_tongue",""),data.get("other_languages",""),data.get("occupation",""),
             data.get("study_level",""),data.get("education_stage",""),data.get("gender",""),data.get("title",""),
             data.get("faraid_level",""),data.get("studied_faraid",""),
             data.get("faraid_courses",""),data.get("academic_number",""),data.get("supervisor_name",""),data.get("declaration",""),registration_no,data.get("bahuti_course_no",""),data.get("certificate_status","not_provided")))
    if data.get("certificate_file_id"):
        with db() as con:
            con.execute("""INSERT INTO student_documents(student_id,document_type,file_kind,telegram_file_id,file_unique_id,file_name,file_size,drive_file_id,drive_web_view_link,review_status,uploaded_at)
                VALUES(?,'faraid_license',?,?,?,?,?,?,?,'pending',?)
                ON CONFLICT(student_id,document_type) DO UPDATE SET file_kind=excluded.file_kind,telegram_file_id=excluded.telegram_file_id,
                file_unique_id=excluded.file_unique_id,file_name=excluded.file_name,file_size=excluded.file_size,
                drive_file_id=excluded.drive_file_id,drive_web_view_link=excluded.drive_web_view_link,review_status='pending',uploaded_at=excluded.uploaded_at""",
                (user.id,data.get("certificate_file_kind","pdf"),data["certificate_file_id"],data.get("certificate_file_unique_id",""),
                 data.get("certificate_file_name",""),data.get("certificate_file_size",0),data.get("certificate_drive_file_id",""),
                 data.get("certificate_drive_link",""),_now().isoformat()))
        if data.get("certificate_drive_file_id"):
            await asyncio.to_thread(_rename_drive_certificate, data.get("certificate_drive_file_id"), registration_no, full_name, data.get("certificate_file_name", ""))
    sync_status = await sync_registration_google_sheet("students", user.id)
    if sync_status != "synced":
        logger.warning("بيانات الطالب %s محفوظة محلياً لكن حالة مزامنتها إلى Sheets هي %s", user.id, sync_status)
    log_event("تسجيل طالب تفصيلي", "بانتظار الاعتماد", f"student_id={user.id}; sheets={sync_status}")
    summary = (f"رقم التسجيل: {registration_no}\nالاسم الثلاثي: {full_name}\nالجنسية: {data.get('nationality')}\nالإقامة الحالية: {data.get('residence')} - {data.get('residence_city')}\n"
               f"مكان الميلاد: {data.get('birth_place')}\nعام الميلاد: {data.get('birth_year')}\nرقم واتساب: {data.get('phone')}\n"
               f"اللغة الأم: {data.get('mother_tongue')}\nاللغات الأخرى: {data.get('other_languages')}\nالعمل/الوظيفة: {data.get('occupation')}\n"
               f"الجنس: {data.get('gender')}\nاللقب: {data.get('title')}\n"
               f"المؤهل الدراسي: {data.get('study_level')}\nالمستوى الدراسي الحالي: {data.get('education_stage')}\nمستوى الفرائض: {data.get('faraid_level')}\n"
               f"الدراسة السابقة: {data.get('studied_faraid')}\nالدورات: {data.get('faraid_courses')}\n"
               f"دورة الإمام البهوتي: {data.get('bahuti_course_no') or '—'}\nالإجازة: {'مرفقة' if data.get('certificate_file_id') else 'لا توجد'}\n"
               f"الرقم الأكاديمي: {data.get('academic_number')}\nالمشرف: {data.get('supervisor_name')}\n"
               f"الإقرار: {data.get('declaration')}\nمعرف Telegram: {user.id}")
    sync_notice = ("\nمزامنة Google Sheets: تمت بنجاح." if sync_status == "synced"
                   else "\nمزامنة Google Sheets: لم تتم بعد؛ بياناتك محفوظة في قاعدة البوت وستعيد الإدارة المحاولة.")
    await msg.reply_text("✅ استُلم طلب تسجيلك وحُفظت بياناتك.\nحالة الطلب: بانتظار المراجعة والاعتماد.\n\n"+summary+sync_notice,
                         reply_markup=main_menu_markup(user.id))
    for admin_id in ADMIN_IDS:
        try:
            await context.bot.send_message(admin_id,"📥 طلب تسجيل طالب جديد ينتظر الاعتماد\n\n"+summary+f"\nللمراجعة افتح لوحة المدير ← الطلاب والمشرفون ← إدارة الطلاب.")
            if data.get("certificate_file_id"):
                if data.get("certificate_file_kind") == "photo":
                    await context.bot.send_photo(admin_id, data["certificate_file_id"], caption=f"إجازة الطالب {registration_no} — {full_name}")
                else:
                    await context.bot.send_document(admin_id, data["certificate_file_id"], caption=f"إجازة الطالب {registration_no} — {full_name}")
        except Exception:
            logger.exception("تعذر إشعار المدير بطلب تسجيل الطالب")
    context.user_data.pop("student_registration", None)
    context.user_data.pop("registration_step", None)
    context.user_data.pop("registration_last_update", None)
    context.user_data.pop("registration_custom_field", None)
    _delete_registration_draft(user.id, "student")
    return ConversationHandler.END


async def registration_collect(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = update.effective_message
    if not msg:
        return _registration_state(context.user_data.get("registration_step", "phone"))
    last_update = context.user_data.get("registration_last_update")
    if last_update == update.update_id:
        return _registration_state(context.user_data.get("registration_step", "phone"))
    context.user_data["registration_last_update"] = update.update_id
    data = context.user_data.setdefault("student_registration", {})
    step = context.user_data.get("registration_step", "phone")
    value = (msg.text or "").strip()
    if step == "birth_year" and getattr(msg, "web_app_data", None):
        try:
            payload = json.loads(msg.web_app_data.data or "{}")
            year = int(payload.get("birth_year", 0))
        except (ValueError, TypeError, json.JSONDecodeError):
            year = 0
        if not 1900 <= year <= _now().year:
            await msg.reply_text("تعذر اعتماد السنة المختارة. افتح عجلة السنوات واختر سنة صحيحة.", reply_markup=birth_year_webapp_keyboard())
            return REG_BIRTH_YEAR
        value = str(year)

    if step == "certificate":
        if msg.photo or msg.document:
            return await receive_student_certificate(update, context)
        await msg.reply_text("أرسل الإجازة صورة أو ملف PDF، ولا يتجاوز 20 ميغابايت.")
        return REG_CERTIFICATE

    if step == "full_name":
        parts = value.split()
        if len(parts) < 3:
            await msg.reply_text("يرجى كتابة الاسم الثلاثي كاملاً. لأبناء المغرب العربي: الاسم ثم اسم الأب ثم اللقب.")
            return REG_FIRST_NAME
        data["first_name"], data["father_name"] = parts[0], parts[1]
        data["last_name"] = " ".join(parts[2:])
        context.user_data["registration_step"] = "academic_number"
        await msg.reply_text("ما رقمك الأكاديمي؟ اكتب «لا يوجد» إذا لم يكن لديك رقم.", reply_markup=ReplyKeyboardRemove())
        return REG_ACADEMIC_NUMBER

    if step == "phone":
        # Phone numbers are collected only through Telegram's native contact-sharing button.
        # This avoids typos and prevents accepting an arbitrary typed number as a verified contact.
        if not msg.contact:
            await msg.reply_text(
                "يرجى استخدام زر «📱 إرسال رقم الهاتف» لمشاركة رقمك عبر تيليجرام.\n"
                "وتأكد أن الرقم الذي تشاركه هو نفسه المستخدم في واتساب.",
                reply_markup=phone_request_keyboard())
            return REG_PHONE
        if msg.contact.user_id and msg.contact.user_id != update.effective_user.id:
            await msg.reply_text("يرجى مشاركة رقم هاتفك أنت، وليس رقم شخص آخر.", reply_markup=phone_request_keyboard())
            return REG_PHONE
        phone = msg.contact.phone_number or ""
        digits = "".join(ch for ch in _normalise_digits(phone) if ch.isdigit())
        if digits.startswith("00"):
            digits = digits[2:]
        if len(digits) < 7 or digits.startswith("0"):
            await msg.reply_text("أدخل رقم واتساب مع مفتاح الدولة، من دون الصفر في البداية ومن دون علامة +، مثل: 966555555555، أو شارك رقمك من الزر.", reply_markup=phone_request_keyboard())
            return REG_PHONE
        data["phone"] = digits
        context.user_data["registration_step"] = "gender"
        await msg.reply_text("ما جنس الطالب؟", reply_markup=registration_choice_keyboard(["ذكر", "أنثى"], columns=2))
        return REG_GENDER

    if step == "gender":
        if value not in ("ذكر", "أنثى"):
            await msg.reply_text("اختر ذكر أو أنثى من الأزرار.", reply_markup=registration_choice_keyboard(["ذكر", "أنثى"], columns=2))
            return REG_GENDER
        data["gender"] = value
        titles = ["الشيخ", "الأستاذ", "المهندس", "الدكتور"] if value == "ذكر" else ["أستاذة", "مهندسة", "دكتورة"]
        context.user_data["registration_step"] = "title"
        await msg.reply_text("اختر اللقب المناسب:", reply_markup=registration_choice_keyboard(titles, columns=2))
        return REG_TITLE
    if step == "title":
        titles = ["الشيخ", "الأستاذ", "المهندس", "الدكتور"] if data.get("gender") == "ذكر" else ["أستاذة", "مهندسة", "دكتورة"]
        if value not in titles:
            await msg.reply_text("اختر اللقب من الخيارات المعروضة.", reply_markup=registration_choice_keyboard(titles, columns=2))
            return REG_TITLE
        data["title"] = value
        context.user_data["registration_step"] = "nationality"
        await msg.reply_text("ما جنسيتك؟\nاختر من القائمة أو اختر «أخرى».", reply_markup=registration_country_keyboard())
        return REG_NATIONALITY

    if not value:
        await msg.reply_text("هذه الإجابة مطلوبة. يرجى إدخالها للمتابعة.", reply_markup=ReplyKeyboardRemove())
        return _registration_state(step)
    if value in ("إدخال بلد آخر", "أخرى") and step in ("nationality", "residence", "study_level", "mother_tongue", "occupation"):
        context.user_data["registration_custom_field"] = step
        await msg.reply_text("اكتب الإجابة بالتفصيل:", reply_markup=ReplyKeyboardRemove())
        return _registration_state(step)
    custom_field = context.user_data.get("registration_custom_field")
    if custom_field == step:
        context.user_data.pop("registration_custom_field", None)
    elif step in ("nationality", "residence") and value not in REGISTRATION_COUNTRIES:
        await msg.reply_text("اختر دولة من القائمة، أو اختر «أخرى» لكتابة اسمها.", reply_markup=registration_country_keyboard())
        return _registration_state(step)
    elif step == "study_level" and value not in ("ثانوي", "ليسانس", "ماستر", "دكتوراه", "دراسات عليا"):
        await msg.reply_text("اختر مؤهلاً من القائمة، أو اختر «أخرى» لكتابة مؤهلك.", reply_markup=registration_choice_keyboard(["ثانوي", "ليسانس", "ماستر", "دكتوراه", "دراسات عليا", "أخرى"], columns=2))
        return REG_STUDY_LEVEL
    elif step == "mother_tongue" and value not in REGISTRATION_MOTHER_TONGUES[:-1]:
        await msg.reply_text("اختر اللغة الأم من القائمة أو اختر «أخرى».", reply_markup=registration_choice_keyboard(REGISTRATION_MOTHER_TONGUES, columns=2))
        return REG_MOTHER_TONGUE
    elif step == "occupation" and value not in REGISTRATION_OCCUPATIONS[:-1]:
        await msg.reply_text("اختر الوظيفة من القائمة أو اختر «أخرى».", reply_markup=registration_choice_keyboard(REGISTRATION_OCCUPATIONS, columns=2))
        return REG_OCCUPATION

    if step == "birth_year":
        digits = _normalise_digits(value)
        if not digits.isdigit() or not 1900 <= int(digits) <= _now().year:
            await msg.reply_text(f"أدخل عام الميلاد بالميلادي فقط، مثل 1980، بين 1900 و{_now().year}.")
            return REG_BIRTH_YEAR
        data[step] = int(digits)
    elif step == "residence_city":
        data["residence_city"] = value
    elif step == "education_stage":
        allowed = ["طالب ثانوي", "طالب جامعي", "متخرج", "دراسات عليا", "لا أدرس حالياً", "أخرى"]
        if value not in allowed:
            await msg.reply_text("اختر المرحلة الدراسية من الخيارات.", reply_markup=registration_choice_keyboard(allowed, columns=2))
            return REG_EDUCATION_STAGE
        if value == "أخرى":
            context.user_data["registration_step"] = "education_stage_text"
            await msg.reply_text("اكتب مستواك الدراسي الحالي:", reply_markup=ReplyKeyboardRemove())
            return REG_EDUCATION_STAGE
        data["education_stage"] = value
    elif step == "education_stage_text":
        data["education_stage"] = value
        step = "education_stage"
    elif step == "studied_faraid":
        if value not in ("نعم", "لا"):
            await msg.reply_text("هل سبق لك دراسة علم الفرائض؟ اختر نعم أو لا.", reply_markup=registration_choice_keyboard(["نعم", "لا"]))
            return REG_PRIOR_STUDY
        data[step] = value
        if value == "لا":
            data["faraid_level"] = "لم يسبق له الدراسة"
            data["faraid_courses"] = "لا توجد"
            context.user_data["registration_step"] = "supervisor_choice"
            await msg.reply_text("من هو المشرف المسؤول عنك؟", reply_markup=registration_choice_keyboard(["نعم", "لا يوجد"]))
            return REG_SUPERVISOR_NAME
        context.user_data["registration_step"] = "faraid_level"
        await msg.reply_text("ما مستواك في علم الفرائض؟", reply_markup=registration_choice_keyboard(["مبتدئ", "متوسط", "متقدم"]))
        return REG_FARAID_LEVEL
    elif step == "faraid_level":
        if value not in ("مبتدئ", "متوسط", "متقدم"):
            await msg.reply_text("اختر مستوى الفرائض: مبتدئ أو متوسط أو متقدم.", reply_markup=registration_choice_keyboard(["مبتدئ", "متوسط", "متقدم"]))
            return REG_FARAID_LEVEL
        data[step] = value
    elif step == "review_edit_text":
        parsed = _parse_student_review_text(value)
        if not parsed:
            await msg.reply_text("لم أتعرف على تنسيق الرسالة. أرسل رسالة البيانات كاملة كما عرضها البوت، مع إبقاء أسماء الحقول.")
            return REG_REVIEW
        data.update(parsed)
        context.user_data["registration_step"] = "review"
        await msg.reply_text("هذه البيانات بعد التعديل:\n\n" + _student_registration_summary(data) + "\n\nهل توافق على المعلومات؟", reply_markup=registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1))
        return REG_REVIEW
    elif step == "review":
        if value == "تأكيد المعلومات":
            return await _finish_student_registration(update, context)
        if value == "تعديل المعلومات":
            context.user_data["registration_step"] = "review_edit_text"
            await msg.reply_text("انسخ رسالة البيانات كاملة، وعدّل الإجابات بجانب أسماء الحقول فقط، ثم أرسل الرسالة المعدلة دفعة واحدة. لا تحذف أسماء الحقول.")
            return REG_REVIEW
        if value in ("تأكيد التسجيل", "تأكيد المعلومات"):
            return await _finish_student_registration(update, context)
        if value in ("تعديل البيانات", "تعديل المعلومات"):
            context.user_data["registration_step"] = "review_edit_text"
            await msg.reply_text("انسخ رسالة البيانات كاملة، وعدّل الإجابات بجانب أسماء الحقول فقط، ثم أرسلها في رسالة واحدة.")
            return REG_REVIEW
        await msg.reply_text("اختر تأكيد المعلومات أو تعديل المعلومات.", reply_markup=registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1))
        return REG_REVIEW
    elif step == "declaration":
        if value == "فهمت وموافق وأقر":
            data["declaration"] = value
            context.user_data["registration_step"] = "review"
            await msg.reply_text("راجع جميع معلوماتك:\n\n" + _student_registration_summary(data) + "\n\nهل توافق على المعلومات؟",
                                 reply_markup=registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1))
            return REG_REVIEW
        if value == "أعتذر لن أتمكن من الالتزام":
            await msg.reply_text("نشكرك على صراحتك. لا يمكن إكمال التسجيل دون الموافقة على الإقرار والالتزام.", reply_markup=main_menu_markup(update.effective_user.id))
            context.user_data.pop("student_registration", None)
            context.user_data.pop("registration_step", None)
            return ConversationHandler.END
        await msg.reply_text("يرجى اختيار أحد الخيارين.", reply_markup=registration_choice_keyboard(["فهمت وموافق وأقر", "أعتذر لن أتمكن من الالتزام"], columns=1))
        return REG_DECLARATION
    elif step == "supervisor_choice":
        if value not in ("نعم", "لا يوجد"):
            await msg.reply_text("من هو المشرف المسؤول عنك؟ اختر نعم أو لا يوجد.", reply_markup=registration_choice_keyboard(["نعم", "لا يوجد"]))
            return REG_SUPERVISOR_NAME
        if value == "لا يوجد":
            data["supervisor_name"] = "لا يوجد"
            context.user_data["registration_step"] = "certificate_choice"
            await msg.reply_text("هل لديك إجازة في علم الفرائض؟", reply_markup=registration_choice_keyboard(["نعم", "لا"]))
            return REG_CERTIFICATE
        context.user_data["registration_step"] = "supervisor_name_text"
        await msg.reply_text("اكتب اسم المشرف الذي تتبعه:", reply_markup=ReplyKeyboardRemove())
        return REG_SUPERVISOR_NAME_TEXT
    elif step == "supervisor_name_text":
        data["supervisor_name"] = value
        context.user_data["registration_step"] = "certificate_choice"
        await msg.reply_text("هل لديك إجازة في علم الفرائض؟", reply_markup=registration_choice_keyboard(["نعم", "لا"]))
        return REG_CERTIFICATE
    elif step == "faraid_courses_other":
        data.setdefault("faraid_courses_selected", []).append("أخرى: " + value)
        context.user_data["registration_step"] = "faraid_courses"
        await msg.reply_text("أضيفت الدورة. اختر المزيد أو اضغط «تم الاختيار».", reply_markup=faraid_courses_keyboard())
        return REG_PRIOR_COURSES
    elif step == "bahuti_course_no":
        choices = [str(i) for i in range(1, 11)]
        if value not in choices:
            await msg.reply_text("اختر رقم الدورة من 1 إلى 10.", reply_markup=registration_choice_keyboard(choices, columns=5))
            return REG_PRIOR_COURSES
        data["bahuti_course_no"] = value
        selected = data.setdefault("faraid_courses_selected", [])
        if "دورة الإمام البهوتي" not in selected: selected.append("دورة الإمام البهوتي")
        context.user_data["registration_step"] = "faraid_courses"
        await msg.reply_text("تم تسجيل رقم دورة الإمام البهوتي. يمكنك اختيار دورة أخرى أو الضغط على «تم الاختيار».", reply_markup=faraid_courses_keyboard())
        return REG_PRIOR_COURSES
    elif step == "certificate_choice":
        if value not in ("نعم", "لا"):
            await msg.reply_text("هل لديك إجازة؟ اختر نعم أو لا.", reply_markup=registration_choice_keyboard(["نعم", "لا"]))
            return REG_CERTIFICATE
        if value == "نعم":
            context.user_data["registration_step"] = "certificate"
            await msg.reply_text("أرسل الإجازة الآن صورة أو ملف PDF، على ألا يتجاوز الحجم 20 ميغابايت.", reply_markup=ReplyKeyboardRemove())
            return REG_CERTIFICATE
        data["certificate_status"] = "not_provided"
        context.user_data["registration_step"] = "declaration"
        await _send_student_declaration(msg)
        return REG_DECLARATION
    elif step == "faraid_courses":
        selected = data.setdefault("faraid_courses_selected", [])
        if value == "لا توجد":
            data["faraid_courses"] = "لا توجد"
            context.user_data["registration_step"] = "supervisor_choice"
            await msg.reply_text("من هو المشرف المسؤول عنك؟", reply_markup=registration_choice_keyboard(["نعم", "لا يوجد"]))
            return REG_SUPERVISOR_NAME
        if value == "تم الاختيار":
            if not selected:
                await msg.reply_text("اختر دورة واحدة على الأقل أو اضغط «لا توجد».", reply_markup=faraid_courses_keyboard())
                return REG_PRIOR_COURSES
            data["faraid_courses"] = "، ".join(selected)
            context.user_data["registration_step"] = "supervisor_choice"
            await msg.reply_text("من هو المشرف المسؤول عنك؟", reply_markup=registration_choice_keyboard(["نعم", "لا يوجد"]))
            return REG_SUPERVISOR_NAME
        if value == "أخرى":
            context.user_data["registration_step"] = "faraid_courses_other"
            await msg.reply_text("اكتب اسم الدورة أو المتن الآخر:", reply_markup=ReplyKeyboardRemove())
            return REG_PRIOR_COURSES
        if value in ("الرابطة", "الزليباتي", "الشيباني", "الحيالية", "بلاد الشام", "زيد", "دورة الإمام البهوتي"):
            if value not in selected: selected.append(value)
            if value == "دورة الإمام البهوتي":
                context.user_data["registration_step"] = "bahuti_course_no"
                await msg.reply_text("أي دورة من دورات الإمام البهوتي التحقت بها؟ اختر رقم الدورة:", reply_markup=registration_choice_keyboard([str(i) for i in range(1,11)], columns=5))
                return REG_PRIOR_COURSES
            await msg.reply_text("تمت إضافة: " + value + "\nاختر غيرها أو اضغط «تم الاختيار».", reply_markup=faraid_courses_keyboard())
            return REG_PRIOR_COURSES
        await msg.reply_text("اختر من القائمة.", reply_markup=faraid_courses_keyboard())
        return REG_PRIOR_COURSES
    elif step == "academic_number":
        data[step] = "لا يوجد" if value == "لا يوجد" else value
        context.user_data["registration_step"] = "phone"
        await msg.reply_text("شارك رقم هاتفك من الزر أدناه، أو اكتب رقمك مع مفتاح الدولة.", reply_markup=phone_request_keyboard())
        return REG_PHONE
    else:
        data[step] = value

    if step == "education_stage_text":
        step = "education_stage"
    transitions = {
        "first_name": ("father_name", "أدخل اسم الأب:"),
        "father_name": ("last_name", "أدخل اللقب:"),
        "last_name": ("nationality", "ما جنسيتك؟"),
        "nationality": ("birth_place", "ما محل الميلاد؟ اكتب اسم المحافظة أو المدينة أو القرية التي وُلدت فيها."),
        "birth_place": ("residence", "ما دولة إقامتك الحالية؟"),
        "residence": ("residence_city", "ما المدينة أو الولاية التي تقيم فيها؟"),
        "residence_city": ("birth_year", "ما عام الميلاد؟ اكتب العام الميلادي فقط، مثال: 1980."),
        "birth_year": ("mother_tongue", "ما اللغة الأم؟ نحتاجها لمراعاة ذلك في توزيعك على الإشراف."),
        "mother_tongue": ("other_languages", "هل تجيد لغات أخرى غير لغتك الأم؟ اذكرها، أو اكتب: لا يوجد."),
        "other_languages": ("occupation", "ما العمل أو الوظيفة؟"),
        "occupation": ("study_level", "ما مستواك الدراسي أو مؤهلك العلمي؟ اذكر آخر مؤهل حصلت عليه."),
        "study_level": ("education_stage", "ما مستواك الدراسي الحالي؟"),
        "education_stage": ("studied_faraid", "هل سبق لك دراسة علم الفرائض؟"),
        "studied_faraid": ("faraid_level", "ما مستواك في علم الفرائض؟"),
        "faraid_level": ("faraid_courses", "اذكر الدورات أو المتون التي درستها في علم الفرائض، أو اختر: لا توجد."),
    }
    if step not in transitions:
        await msg.reply_text("حدث خلل في ترتيب النموذج. أعد التسجيل بالأمر /register.")
        return ConversationHandler.END
    next_step, prompt = transitions[step]
    context.user_data["registration_step"] = next_step
    if next_step == "nationality":
        await msg.reply_text(prompt + "\nاختر من القائمة أو اختر «أخرى».", reply_markup=registration_country_keyboard())
    elif next_step == "residence":
        await msg.reply_text(prompt + "\nاختر الدولة من القائمة أو اختر «أخرى» لكتابة الدولة والمدينة.", reply_markup=registration_country_keyboard())
    elif next_step == "birth_year":
        if BIRTH_YEAR_WEBAPP_URL.startswith("https://"):
            await msg.reply_text("اختر سنة ميلادك من عجلة التمرير، ثم اضغط «تأكيد السنة».", reply_markup=birth_year_webapp_keyboard())
        else:
            await msg.reply_text(prompt + "\n(تفعيل العجلة يتطلب وضع رابط HTTPS لواجهة سنة الميلاد في BIRTH_YEAR_WEBAPP_URL).", reply_markup=ReplyKeyboardRemove())
    elif next_step == "mother_tongue":
        await msg.reply_text(prompt + "\nاختر من القائمة أو اختر «أخرى».", reply_markup=registration_choice_keyboard(REGISTRATION_MOTHER_TONGUES, columns=2))
    elif next_step == "occupation":
        await msg.reply_text(prompt + "\nاختر من القائمة أو اختر «أخرى».", reply_markup=registration_choice_keyboard(REGISTRATION_OCCUPATIONS, columns=2))
    elif next_step == "study_level":
        await msg.reply_text(prompt + "\nاختر آخر مؤهل حصلت عليه أو اختر «أخرى».", reply_markup=registration_choice_keyboard(["ثانوي", "ليسانس", "ماستر", "دكتوراه", "دراسات عليا", "أخرى"], columns=2))
    elif next_step == "education_stage":
        await msg.reply_text(prompt, reply_markup=registration_choice_keyboard(["طالب ثانوي", "طالب جامعي", "متخرج", "دراسات عليا", "لا أدرس حالياً", "أخرى"], columns=2))
    elif next_step == "residence_city":
        await msg.reply_text(prompt, reply_markup=ReplyKeyboardRemove())
    elif next_step == "studied_faraid":
        await msg.reply_text(prompt, reply_markup=registration_choice_keyboard(["نعم", "لا"]))
    elif next_step == "faraid_level":
        await msg.reply_text(prompt, reply_markup=registration_choice_keyboard(["مبتدئ", "متوسط", "متقدم"]))
    elif next_step == "faraid_courses":
        if data.get("studied_faraid") == "لا":
            data["faraid_courses"] = "لا توجد"
            context.user_data["registration_step"] = "supervisor_choice"
            await msg.reply_text("من هو المشرف المسؤول عنك؟", reply_markup=registration_choice_keyboard(["نعم", "لا يوجد"]))
            return REG_SUPERVISOR_NAME
        data["faraid_courses_selected"] = []
        await msg.reply_text(prompt + "\nيمكنك اختيار أكثر من خيار، ثم اضغط «تم الاختيار».", reply_markup=faraid_courses_keyboard())
    elif next_step == "supervisor_choice":
        await msg.reply_text(prompt, reply_markup=registration_choice_keyboard(["نعم", "لا يوجد"]))
    else:
        await msg.reply_text(prompt, reply_markup=ReplyKeyboardRemove())
    return _registration_state(next_step)


def _student_registration_summary(data):
    fields = [
        ("الاسم", " ".join(data.get(k, "") for k in ("first_name", "father_name", "last_name")).strip()),
        ("الجنس", data.get("gender")), ("اللقب", data.get("title")), ("دولة الجنسية", data.get("nationality")), ("الإقامة حاليا", data.get("residence")),
        ("المدينة/الولاية", data.get("residence_city")), ("محل الميلاد", data.get("birth_place")),
        ("عام الميلاد", data.get("birth_year")), ("رقم الواتس أب", data.get("phone")),
        ("اللغة الأم", data.get("mother_tongue")), ("اللغات", data.get("other_languages")),
        ("العمل أو الوظيفة", data.get("occupation")),
        ("المؤهل الدراسي", data.get("study_level")), ("المستوى الدراسي الحالي", data.get("education_stage")),
        ("مستوى علم الفرائض", data.get("faraid_level")), ("هل سبق لك دراسة علم الفرائض؟", data.get("studied_faraid")),
        ("الدورات السابقة", data.get("faraid_courses")), ("رقم دورة الإمام البهوتي", data.get("bahuti_course_no")),
        ("هل لديك إجازة؟", "نعم، مرفقة" if data.get("certificate_file_id") else ("لا" if data.get("certificate_status")=="not_provided" else "لم ترفق بعد")),
        ("الرقم الأكاديمي", data.get("academic_number")), ("اسم المشرف", data.get("supervisor_name")),
        ("الإقرار", data.get("declaration"))]
    return "\n".join(f"{label}: {value or '—'}" for label, value in fields)

def _parse_student_review_text(text):
    labels = {"الاسم":"full_name", "الاسم الثلاثي":"full_name", "الجنس":"gender", "اللقب":"title", "رقم الهاتف":"phone",
        "رقم واتساب":"phone", "رقم الواتس أب":"phone", "دولة الجنسية":"nationality", "الجنسية":"nationality", "دولة الإقامة":"residence", "الإقامة":"residence", "الإقامة حاليا":"residence",
        "المدينة/الولاية":"residence_city", "محل الميلاد":"birth_place", "عام الميلاد":"birth_year",
        "اللغة الأم":"mother_tongue", "اللغات الأخرى":"other_languages", "اللغات":"other_languages", "الوظيفة":"occupation", "العمل أو الوظيفة":"occupation",
        "المؤهل الدراسي":"study_level", "المستوى الدراسي الحالي":"education_stage", "مستوى علم الفرائض":"faraid_level",
        "مستوى الفرائض":"faraid_level", "ما هو مستواك في علم الفرائض؟":"faraid_level", "هل سبق لك دراسة علم الفرائض؟":"studied_faraid", "هل درست علم الفرائض من قبل؟":"studied_faraid", "هل درست الفرائض سابقاً؟":"studied_faraid", "الدراسة السابقة":"studied_faraid",
        "الدورات السابقة":"faraid_courses", "الدورات":"faraid_courses", "رقم دورة الإمام البهوتي":"bahuti_course_no",
        "الرقم الأكاديمي":"academic_number", "اسم المشرف":"supervisor_name", "المشرف":"supervisor_name", "الإقرار":"declaration"}
    result = {}
    for line in text.splitlines():
        if ":" not in line: continue
        key, val = line.split(":", 1)
        key, val = key.strip(), val.strip()
        if key in labels:
            if labels[key] == "bahuti_course_no" and val in ("—", "-", "لا يوجد"):
                result[labels[key]] = ""
            elif val:
                result[labels[key]] = val
    required = {"full_name", "gender", "title", "phone", "nationality", "residence", "residence_city", "birth_place", "birth_year", "mother_tongue", "other_languages", "occupation", "study_level", "education_stage", "faraid_level", "studied_faraid", "faraid_courses", "academic_number", "supervisor_name"}
    if not required.issubset(result):
        return {}
    if "full_name" in result:
        parts = result.pop("full_name").split()
        if len(parts) >= 3:
            result["first_name"], result["father_name"] = parts[0], parts[1]
            result["last_name"] = " ".join(parts[2:])
        elif len(parts) == 2:
            result["first_name"], result["last_name"] = parts
    if "birth_year" in result:
        y = _normalise_digits(result["birth_year"])
        if not y.isdigit() or not 1900 <= int(y) <= _now().year:
            return {}
        result["birth_year"] = int(y)
    if result.get("gender") not in (None, "ذكر", "أنثى"): return {}
    if result.get("bahuti_course_no") and result["bahuti_course_no"] not in [str(i) for i in range(1,11)]: return {}
    if "دورة الإمام البهوتي" not in result.get("faraid_courses", ""):
        result["bahuti_course_no"] = ""
    return result


async def _send_student_declaration(msg):
    declaration = ("بإرسالي لهذا النموذج فإني أقر أن لدي الوقت الكافي طوال مدة الدورة وهو شهران، وأني غير مشغول باختبارات أو عمل أو حج أو عمرة أو ما شابه، وأن البيانات التي أسجلها صحيحة ودقيقة، كما أقر أن أتق الله الذي يراني في خلوتي بألا أغش في الاختبارات بأي صورة من الصور، وأن أكون صادقا في طلب العلم بالدورة، وأن أتحلى بأخلاق طالب العلم، وأن أجتهد في اجتياز هذه الدورة وأن ألتزم بتوجيهاتها الإدارية ما استطعت إلى ذلك سبيلا.")
    await msg.reply_text("الإقرار:\n\n" + declaration + "\n\nهل توافق وتقر؟", reply_markup=registration_choice_keyboard(["فهمت وموافق وأقر", "أعتذر لن أتمكن من الالتزام"], columns=1))


def _registration_state(step):
    return {"full_name":REG_FIRST_NAME,"first_name":REG_FIRST_NAME,"father_name":REG_FATHER_NAME,"last_name":REG_LAST_NAME,
            "nationality":REG_NATIONALITY,"residence":REG_RESIDENCE,"residence_city":REG_RESIDENCE_CITY,
            "birth_place":REG_BIRTHPLACE,"birth_year":REG_BIRTH_YEAR,"mother_tongue":REG_MOTHER_TONGUE,
            "other_languages":REG_OTHER_LANGUAGES,"occupation":REG_OCCUPATION,"age":REG_AGE,"phone":REG_PHONE,
            "study_level":REG_STUDY_LEVEL,"faraid_level":REG_FARAID_LEVEL,"studied_faraid":REG_PRIOR_STUDY,
            "faraid_courses":REG_PRIOR_COURSES,"faraid_courses_other":REG_PRIOR_COURSES,"bahuti_course_no":REG_PRIOR_COURSES,"certificate_choice":REG_CERTIFICATE,"certificate":REG_CERTIFICATE,
            "academic_number":REG_ACADEMIC_NUMBER,"supervisor_choice":REG_SUPERVISOR_NAME,
            "supervisor_name_text":REG_SUPERVISOR_NAME_TEXT,"declaration":REG_DECLARATION,
            "gender":REG_GENDER,"title":REG_TITLE,"education_stage":REG_EDUCATION_STAGE,
            "education_stage_text":REG_EDUCATION_STAGE,"review":REG_REVIEW,"review_edit_text":REG_REVIEW}.get(step, REG_PHONE)


async def cancel_registration(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("student_registration", None)
    context.user_data.pop("registration_step", None)
    context.user_data.pop("registration_last_update", None)
    await update.effective_message.reply_text("تم إلغاء التسجيل. يمكنك البدء مجدداً من زر «📝 التسجيل في الدورة».", reply_markup=ReplyKeyboardRemove())
    return ConversationHandler.END


def _supervisor_review_summary(data):
    name = f"{data.get('title','')} {data.get('name','')}".strip()
    rows = [("الاسم واللقب",name),("الجنس",data.get("gender")),("اللقب",data.get("title")),("الهاتف",data.get("phone")),
        ("الجنسية",data.get("nationality")),("بلد الإقامة",data.get("residence_country")),("المدينة/الولاية",data.get("residence_city")),
        ("التخصص",data.get("specialization")),("المؤهل الأكاديمي",data.get("academic_qualification")),
        ("التأهيل في الفرائض والمواريث",data.get("faraid_qualification")),("المهمة",data.get("duty")),
        ("اللجنة",data.get("committee")),("الخبرة",data.get("experience"))]
    return "\n".join(f"{k}: {v or '—'}" for k,v in rows)

async def supervisor_registration_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat = getattr(update, "effective_chat", None)
    if chat and chat.type != "private":
        await update.effective_message.reply_text("حفاظاً على خصوصية بياناتك، افتح المحادثة الخاصة مع البوت ثم ابدأ تسجيل المشرف هناك.")
        return ConversationHandler.END
    with db() as con:
        existing = con.execute("SELECT * FROM supervisors WHERE telegram_id=?", (update.effective_user.id,)).fetchone()
    if existing and existing["active"]:
        await update.effective_message.reply_text("حسابك مسجل ومعتمد بالفعل ضمن المشرفين.", reply_markup=main_menu_markup(update.effective_user.id))
        return ConversationHandler.END
    with db() as con:
        draft = con.execute("SELECT data_json,current_step FROM registration_drafts WHERE telegram_id=? AND form_type='supervisor'", (update.effective_user.id,)).fetchone()
    if draft:
        try:
            context.user_data["supervisor_registration"] = json.loads(draft["data_json"] or "{}")
            context.user_data["supervisor_registration_step"] = draft["current_step"] or "phone"
            step = context.user_data["supervisor_registration_step"]
            state_map = {"phone":SUP_REG_PHONE,"gender":SUP_REG_GENDER,"title":SUP_REG_TITLE,"name":SUP_REG_NAME,"nationality":SUP_REG_NATIONALITY,"residence_country":SUP_REG_RESIDENCE_COUNTRY,"residence_city":SUP_REG_RESIDENCE_CITY,"specialization":SUP_REG_SPECIALIZATION,"academic_qualification":SUP_REG_ACADEMIC,"faraid_qualification":SUP_REG_FARAID,"duty":SUP_REG_DUTY,"committee":SUP_REG_COMMITTEE,"experience":SUP_REG_EXPERIENCE,"review":SUP_REG_EXPERIENCE}
            await update.effective_message.reply_text("استعدنا مسودة تسجيل المشرف. تابع من حيث توقفت.\nالسؤال الحالي: " + step.replace("_", " "), reply_markup=phone_request_keyboard() if step == "phone" else ReplyKeyboardRemove())
            return state_map.get(step, SUP_REG_PHONE)
        except Exception:
            logger.exception("تعذر استعادة مسودة المشرف")
    if existing and existing["registration_status"] == "pending":
        await update.effective_message.reply_text("لديك طلب تسجيل مشرف محفوظ وينتظر مراجعة الإدارة. لن ننشئ طلباً مكرراً؛ تواصل مع الإدارة إذا أردت تعديل بياناتك.", reply_markup=main_menu_markup(update.effective_user.id))
        return ConversationHandler.END
    context.user_data["supervisor_registration"] = {}
    context.user_data.pop("supervisor_review_confirmed", None)
    context.user_data["supervisor_registration_step"] = "phone"
    await update.effective_message.reply_text(
        "👥 استمارة تسجيل المشرفين والمشرفات\n\nابدأ بمشاركة رقم هاتفك من الزر أدناه.\nستُحدد الألقاب المناسبة بعد اختيار الجنس.",
        reply_markup=phone_request_keyboard())
    return SUP_REG_PHONE


async def supervisor_registration_collect(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = update.effective_message
    if not msg:
        return SUP_REG_PHONE
    data = context.user_data.setdefault("supervisor_registration", {})
    step = context.user_data.get("supervisor_registration_step", "phone")
    value = (msg.text or "").strip()
    if step == "review":
        if context.user_data.get("supervisor_review_edit"):
            labels = {"الاسم واللقب":"name", "الجنس":"gender", "اللقب":"title", "الهاتف":"phone", "الجنسية":"nationality", "بلد الإقامة":"residence_country", "المدينة/الولاية":"residence_city", "التخصص":"specialization", "المؤهل الأكاديمي":"academic_qualification", "التأهيل في الفرائض والمواريث":"faraid_qualification", "المهمة":"duty", "اللجنة":"committee", "الخبرة":"experience"}
            parsed = {}
            for line in value.splitlines():
                if ":" in line:
                    k,v = line.split(":",1)
                    if k.strip() in labels and v.strip(): parsed[labels[k.strip()]] = v.strip()
            required = {"name", "gender", "title", "phone", "nationality", "residence_country", "residence_city", "specialization", "academic_qualification", "faraid_qualification", "duty", "committee", "experience"}
            if not required.issubset(parsed):
                await msg.reply_text("يجب إرسال رسالة البيانات كاملة مع جميع الحقول وأسمائها، ثم تعديل الإجابات المطلوبة.")
                return SUP_REG_EXPERIENCE
            if parsed.get("name", "").startswith(parsed.get("title", "") + " "):
                parsed["name"] = parsed["name"][len(parsed["title"]) + 1:]
            data.update(parsed)
            context.user_data.pop("supervisor_review_edit", None)
            context.user_data["supervisor_registration_step"] = "review"
            await msg.reply_text(_supervisor_review_summary(data) + "\n\nهل تؤكد المعلومات؟", reply_markup=registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1))
            return SUP_REG_EXPERIENCE
        if value in ("تأكيد التسجيل", "تأكيد المعلومات"):
            context.user_data["supervisor_review_confirmed"] = True
            step = "experience"
            value = data.get("experience", "")
        elif value in ("تعديل البيانات", "تعديل المعلومات"):
            context.user_data["supervisor_review_edit"] = True
            await msg.reply_text("انسخ رسالة بيانات المشرف كاملة، وعدّل الإجابات فقط، ثم أرسلها في رسالة واحدة.")
            return SUP_REG_EXPERIENCE
        else:
            await msg.reply_text("اختر تأكيد المعلومات أو تعديل المعلومات.", reply_markup=registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1))
            return SUP_REG_EXPERIENCE
    prompts = {
        "gender": ("ما الجنس؟ اختر ذكر أو أنثى:", SUP_REG_GENDER),
        "name": ("أدخل الاسم الكامل:", SUP_REG_NAME),
        "nationality": ("ما جنسيتك؟", SUP_REG_NATIONALITY),
        "residence_country": ("في أي بلد تقيم حالياً؟", SUP_REG_RESIDENCE_COUNTRY),
        "residence_city": ("ما الولاية أو المدينة التي تقيم فيها؟", SUP_REG_RESIDENCE_CITY),
        "specialization": ("ما تخصصك العلمي أو مجال اهتمامك؟", SUP_REG_SPECIALIZATION),
        "academic_qualification": ("ما مؤهلك أو مسارك الدراسي الأكاديمي؟", SUP_REG_ACADEMIC),
        "faraid_qualification": ("ما دراستك أو تأهيلك في علم الفرائض والمواريث؟ اذكر المتون أو الدورات إن وجدت.", SUP_REG_FARAID),
        "duty": ("ما صفتك أو مهمتك في الدورة؟ (مثلاً: مشرف مجموعة، متابعة الواجبات)", SUP_REG_DUTY),
        "committee": ("ما اللجنة أو الجهة التي تتبعها؟ (مثلاً: لجنة الإشراف أو لجنة المراجعة)", SUP_REG_COMMITTEE),
        "experience": ("اذكر نبذة موجزة عن خبرتك أو مجال الإشراف الذي يمكنك القيام به:", SUP_REG_EXPERIENCE),
    }
    if step == "phone":
        if msg.contact:
            if msg.contact.user_id and msg.contact.user_id != update.effective_user.id:
                await msg.reply_text("يرجى مشاركة رقم هاتفك أنت.", reply_markup=phone_request_keyboard())
                return SUP_REG_PHONE
            data["phone"] = msg.contact.phone_number or ""
        else:
            digits = _normalise_digits(value)
            if len(digits) < 7 or not any(c.isdigit() for c in digits):
                await msg.reply_text("اضغط زر مشاركة رقم الهاتف أو اكتب رقماً صحيحاً.", reply_markup=phone_request_keyboard())
                return SUP_REG_PHONE
            data["phone"] = value
        context.user_data["supervisor_registration_step"] = "gender"
        await msg.reply_text(prompts["gender"][0], reply_markup=registration_choice_keyboard(["ذكر", "أنثى"]))
        return SUP_REG_GENDER

    if step == "gender":
        if value not in ("ذكر", "أنثى"):
            await msg.reply_text("اختر الجنس من الزرين: ذكر أو أنثى.", reply_markup=registration_choice_keyboard(["ذكر", "أنثى"]))
            return SUP_REG_GENDER
        data["gender"] = value
        context.user_data["supervisor_registration_step"] = "title"
        titles = ["الشيخ", "الأستاذ", "المهندس", "الدكتور"] if value == "ذكر" else ["أستاذة", "مهندسة", "دكتورة"]
        await msg.reply_text("اختر اللقب المناسب:", reply_markup=registration_choice_keyboard(titles))
        return SUP_REG_TITLE

    if step == "title":
        titles = ["الشيخ", "الأستاذ", "المهندس", "الدكتور"] if data.get("gender") == "ذكر" else ["أستاذة", "مهندسة", "دكتورة"]
        if value not in titles:
            await msg.reply_text("اختر لقباً من الخيارات المعروضة.", reply_markup=registration_choice_keyboard(titles))
            return SUP_REG_TITLE
        data["title"] = value
        context.user_data["supervisor_registration_step"] = "name"
        await msg.reply_text(prompts["name"][0], reply_markup=ReplyKeyboardRemove())
        return SUP_REG_NAME

    if step not in prompts or not value:
        state = prompts.get(step, ("يرجى إدخال إجابة صحيحة.", SUP_REG_NAME))[1]
        await msg.reply_text("يرجى إدخال إجابة صحيحة.", reply_markup=ReplyKeyboardRemove())
        return state
    if value == "أخرى" and step in ("nationality", "residence_country", "academic_qualification"):
        await msg.reply_text("اكتب الإجابة بالتفصيل:", reply_markup=ReplyKeyboardRemove())
        return prompts[step][1]
    data[step] = value
    order = ["name", "nationality", "residence_country", "residence_city", "specialization", "academic_qualification", "faraid_qualification", "duty", "committee", "experience"]
    idx = order.index(step)
    if idx < len(order) - 1:
        next_step = order[idx + 1]
        context.user_data["supervisor_registration_step"] = next_step
        if next_step in ("nationality", "residence_country"):
            await msg.reply_text(prompts[next_step][0] + "\nاختر من القائمة، أو اختر «أخرى» لكتابة الإجابة.", reply_markup=registration_country_keyboard())
        elif next_step == "academic_qualification":
            await msg.reply_text(prompts[next_step][0] + "\nيمكنك اختيار المستوى ثم إضافة التفاصيل في حقل التخصص أو الخبرة لاحقاً.",
                                 reply_markup=registration_choice_keyboard(["ثانوي", "ليسانس", "ماستر", "دكتوراه", "دراسات عليا", "أخرى"], columns=2))
        else:
            await msg.reply_text(prompts[next_step][0], reply_markup=ReplyKeyboardRemove())
        return prompts[next_step][1]

    if step == "experience" and not context.user_data.get("supervisor_review_confirmed"):
        data["experience"] = value
        summary = _supervisor_review_summary(data)
        context.user_data["supervisor_registration_step"] = "review"
        await msg.reply_text("راجع معلوماتك كاملة:\n\n" + summary + "\n\nهل توافق على المعلومات؟",
                             reply_markup=registration_choice_keyboard(["تأكيد المعلومات", "تعديل المعلومات"], columns=1))
        return SUP_REG_EXPERIENCE
    user = update.effective_user
    full_name = f"{data['title']} {data['name']}".strip()
    with db() as con:
        con.execute("""INSERT INTO supervisors
            (telegram_id,full_name,active,created_at,duty,committee,phone,username,registration_status,
             nationality,residence_country,residence_city,specialization,experience,gender,title,academic_qualification,faraid_qualification)
            VALUES(?,?,0,?,?,?,?,?,'pending',?,?,?,?,?,?,?,?,?)
            ON CONFLICT(telegram_id) DO UPDATE SET full_name=excluded.full_name,duty=excluded.duty,
            committee=excluded.committee,phone=excluded.phone,username=excluded.username,
            nationality=excluded.nationality,residence_country=excluded.residence_country,
            residence_city=excluded.residence_city,specialization=excluded.specialization,
            experience=excluded.experience,registration_status='pending',gender=excluded.gender,
            title=excluded.title,academic_qualification=excluded.academic_qualification,
            faraid_qualification=excluded.faraid_qualification""",
            (user.id,full_name,_now().isoformat(),data["duty"],data["committee"],data["phone"],
             user.username or "",data["nationality"],data["residence_country"],data["residence_city"],
             data["specialization"],data["experience"],data["gender"],data["title"],
             data["academic_qualification"],data["faraid_qualification"]))
    sync_status = await sync_registration_google_sheet("supervisors", user.id)
    if sync_status == "error":
        logger.warning("بيانات المشرف %s محفوظة محلياً لكن تعذرت مزامنتها إلى Sheets", user.id)
    log_event("طلب تسجيل مشرف", "بانتظار الاعتماد", f"supervisor_id={user.id}; sheets={sync_status}")
    summary = (
        f"الاسم واللقب: {full_name}\nالجنس: {data['gender']}\nالهاتف: {data['phone']}\nالجنسية: {data['nationality']}\n"
        f"بلد الإقامة: {data['residence_country']}\nالمدينة/الولاية: {data['residence_city']}\n"
        f"التخصص: {data['specialization']}\nالمؤهل الأكاديمي: {data['academic_qualification']}\n"
        f"التأهيل في الفرائض والمواريث: {data['faraid_qualification']}\n"
        f"المهمة: {data['duty']}\nاللجنة: {data['committee']}\nالخبرة: {data['experience']}\nTelegram ID: {user.id}"
    )
    sync_notice = ("\nمزامنة Google Sheets: تمت بنجاح." if sync_status == "synced"
                   else "\nمزامنة Google Sheets: لم تتم بعد؛ التسجيل محفوظ في قاعدة بيانات البوت وستعيد الإدارة المحاولة.")
    await msg.reply_text("✅ تم استلام طلب تسجيلك.\n\n" + summary + "\nحالة الطلب: بانتظار اعتماد الإدارة." + sync_notice,
                         reply_markup=main_menu_markup(user.id))
    for admin_id in ADMIN_IDS:
        try:
            await context.bot.send_message(admin_id,
                "📥 طلب تسجيل مشرف/مشرفة جديد\n\n" + summary +
                f"\nلاعتماده استخدم:\n/addsupervisor {user.id} {full_name}")
        except Exception:
            logger.exception("تعذر إشعار المدير بطلب تسجيل مشرف")
    context.user_data.pop("supervisor_registration", None)
    context.user_data.pop("supervisor_registration_step", None)
    context.user_data.pop("supervisor_review_confirmed", None)
    context.user_data.pop("supervisor_review_edit", None)
    _delete_registration_draft(user.id, "supervisor")
    return ConversationHandler.END


async def cancel_supervisor_registration(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.pop("supervisor_registration", None)
    context.user_data.pop("supervisor_registration_step", None)
    context.user_data.pop("supervisor_review_confirmed", None)
    context.user_data.pop("supervisor_review_edit", None)
    _delete_registration_draft(update.effective_user.id, "supervisor")
    await update.effective_message.reply_text("تم إلغاء طلب تسجيل المشرف.", reply_markup=ReplyKeyboardRemove())
    return ConversationHandler.END


async def add_supervisor(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if len(context.args) < 2 or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /addsupervisor TELEGRAM_ID الاسم الكامل")
    tid=int(context.args[0]); name=" ".join(context.args[1:])
    with db() as con:
        con.execute("INSERT INTO supervisors(telegram_id,full_name,username,created_at,registration_status) VALUES(?,?,?,?,'approved') ON CONFLICT(telegram_id) DO UPDATE SET full_name=excluded.full_name,active=1,username=excluded.username,registration_status='approved' ",(tid,name,"",_now().isoformat()))
    await update.effective_message.reply_text(f"✅ أضيف المشرف {name} ({tid}).")

async def set_supervisor_info(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    raw = " ".join(context.args).strip()
    if "|" not in raw:
        return await update.effective_message.reply_text(
            "الصيغة:\n/setsupervisorinfo معرّف_المشرف | المهمة | اللجنة | الهاتف\n"
            "مثال: /setsupervisorinfo 123456 | متابعة الواجبات | لجنة الإشراف | 05xxxxxxxx"
        )
    parts = [x.strip() for x in raw.split("|")]
    if len(parts) < 4 or not parts[0].isdigit():
        return await update.effective_message.reply_text("أدخل المعرّف والمهمة واللجنة والهاتف مفصولة بعلامة |.")
    tid = int(parts[0])
    with db() as con:
        cur = con.execute("UPDATE supervisors SET duty=?,committee=?,phone=? WHERE telegram_id=? AND active=1",
                          (parts[1], parts[2], parts[3], tid))
    if not cur.rowcount:
        return await update.effective_message.reply_text("لم أجد مشرفاً بهذا المعرّف. أضفه أولاً عبر /addsupervisor.")
    await update.effective_message.reply_text("✅ تم حفظ مهمة المشرف ولجنته ورقم هاتفه.")

async def assign_student(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if len(context.args)!=2 or not all(x.isdigit() for x in context.args):
        return await update.effective_message.reply_text("الصيغة: /assign STUDENT_ID SUPERVISOR_ID")
    sid,vid=map(int,context.args)
    with db() as con:
        if not con.execute("SELECT 1 FROM students WHERE telegram_id=?",(sid,)).fetchone():
            return await update.effective_message.reply_text("لم أجد الطالب. اطلب منه تنفيذ /register الاسم أولاً.")
        if not con.execute("SELECT 1 FROM supervisors WHERE telegram_id=? AND active=1",(vid,)).fetchone():
            return await update.effective_message.reply_text("معرّف المشرف غير مسجل. أضفه أولاً عبر /addsupervisor.")
        con.execute("INSERT INTO student_supervisors(student_id,supervisor_id,assigned_at) VALUES(?,?,?) ON CONFLICT(student_id) DO UPDATE SET supervisor_id=excluded.supervisor_id,assigned_at=excluded.assigned_at",(sid,vid,_now().isoformat()))
    log_entity_change("student",sid,"تعيين مشرف",update.effective_user.id,f"supervisor_id={vid}")
    await update.effective_message.reply_text("✅ تم ربط الطالب بالمشرف.")

async def create_group(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if len(context.args) != 1:
        return await update.effective_message.reply_text("الصيغة: /addgroup رقم_المجموعة")
    group_no = context.args[0].strip()
    with db() as con:
        con.execute("INSERT INTO course_groups(group_no,updated_at) VALUES(?,?) ON CONFLICT(group_no) DO NOTHING", (group_no,_now().isoformat()))
    await update.effective_message.reply_text(f"تم إنشاء/تأكيد المجموعة {group_no}.")

async def set_group_staff(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if len(context.args) != 3 or not context.args[1].isdigit() or not context.args[2].isdigit():
        return await update.effective_message.reply_text("الصيغة: /groupstaff رقم_المجموعة معرّف_المشرف معرّف_المراجع")
    group_no, supervisor_id, reviewer_id = context.args[0], int(context.args[1]), int(context.args[2])
    with db() as con:
        if not con.execute("SELECT 1 FROM supervisors WHERE telegram_id=? AND active=1",(supervisor_id,)).fetchone():
            return await update.effective_message.reply_text("المشرف غير مسجل. أضفه أولاً عبر /addsupervisor.")
        if not con.execute("SELECT 1 FROM supervisors WHERE telegram_id=? AND active=1",(reviewer_id,)).fetchone():
            return await update.effective_message.reply_text("المراجع غير مسجل. أضفه أولاً عبر /addsupervisor.")
        con.execute("INSERT INTO course_groups(group_no,supervisor_id,reviewer_id,updated_at) VALUES(?,?,?,?) ON CONFLICT(group_no) DO UPDATE SET supervisor_id=excluded.supervisor_id,reviewer_id=excluded.reviewer_id,updated_at=excluded.updated_at",(group_no,supervisor_id,reviewer_id,_now().isoformat()))
        members=con.execute("SELECT student_id FROM student_groups WHERE group_no=?",(group_no,)).fetchall()
        for member in members:
            con.execute("INSERT INTO student_supervisors(student_id,supervisor_id,assigned_at) VALUES(?,?,?) ON CONFLICT(student_id) DO UPDATE SET supervisor_id=excluded.supervisor_id,assigned_at=excluded.assigned_at",(member[0],supervisor_id,_now().isoformat()))
    log_event("تحديث طاقم مجموعة", "نجاح", f"group={group_no}; supervisor={supervisor_id}; reviewer={reviewer_id}")
    await update.effective_message.reply_text(f"تم ربط المجموعة {group_no} بالمشرف والمراجع وتحديث إسناد طلابها للمشرف الجديد.")

async def assign_group(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    if len(context.args) != 2 or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /assigngroup معرّف_الطالب رقم_المجموعة")
    student_id, group_no = int(context.args[0]), context.args[1]
    with db() as con:
        if not con.execute("SELECT 1 FROM students WHERE telegram_id=? AND active=1",(student_id,)).fetchone():
            return await update.effective_message.reply_text("الطالب غير مسجل؛ اطلب منه /register الاسم الكامل.")
        if not con.execute("SELECT 1 FROM course_groups WHERE group_no=?",(group_no,)).fetchone():
            return await update.effective_message.reply_text("المجموعة غير موجودة؛ أنشئها أولاً عبر /addgroup.")
        con.execute("INSERT INTO student_groups(student_id,group_no,assigned_at) VALUES(?,?,?) ON CONFLICT(student_id) DO UPDATE SET group_no=excluded.group_no,assigned_at=excluded.assigned_at",(student_id,group_no,_now().isoformat()))
        group=con.execute("SELECT supervisor_id FROM course_groups WHERE group_no=?",(group_no,)).fetchone()
        if group and group[0]:
            con.execute("INSERT INTO student_supervisors(student_id,supervisor_id,assigned_at) VALUES(?,?,?) ON CONFLICT(student_id) DO UPDATE SET supervisor_id=excluded.supervisor_id,assigned_at=excluded.assigned_at",(student_id,group[0],_now().isoformat()))
    log_entity_change("student",student_id,"تعيين مجموعة",update.effective_user.id,f"group_no={group_no}")
    await update.effective_message.reply_text(f"تم إلحاق الطالب بالمجموعة {group_no} وتحديث مشرفه وفق إعدادات المجموعة.")

async def grade_submission(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    raw = " ".join(context.args)
    if "|" not in raw:
        return await update.effective_message.reply_text("الصيغة: /grade رقم_التسليم الدرجة | الملاحظات")
    left, notes = raw.split("|",1)
    parts = left.split()
    if len(parts) != 2 or not all(x.replace('.','',1).isdigit() for x in parts):
        return await update.effective_message.reply_text("تحقق من رقم التسليم والدرجة. مثال: /grade 12 85 | إجابة جيدة")
    submission_id, score = int(parts[0]), float(parts[1])
    with db() as con:
        row = con.execute("""SELECT u.*,e.title,e.max_score,st.full_name,sg.group_no,cg.supervisor_id,cg.reviewer_id
            FROM submissions u JOIN exams e ON e.id=u.exam_id JOIN students st ON st.telegram_id=u.student_id
            LEFT JOIN student_groups sg ON sg.student_id=st.telegram_id
            LEFT JOIN course_groups cg ON cg.group_no=sg.group_no WHERE u.id=?""",(submission_id,)).fetchone()
        if not row:
            return await update.effective_message.reply_text("لم أعثر على تسليم بهذا الرقم.")
        if not has_role(user_id, "review") and user_id != row["reviewer_id"]:
            return await update.effective_message.reply_text("هذه العملية متاحة لمراجع المجموعة أو المدير فقط.")
        if score < 0 or score > float(row["max_score"] or 100):
            return await update.effective_message.reply_text(f"الدرجة يجب أن تكون بين 0 و{float(row['max_score'] or 100):g}.")
        con.execute("UPDATE submissions SET review_score=?,review_notes=?,reviewed_by=?,reviewed_at=? WHERE id=?",(score,notes.strip(),user_id,_now().isoformat(),submission_id))
        supervisor_id = row["supervisor_id"]
        reviewer_id = row["reviewer_id"]
    msg=(f"📝 نتيجة مراجعة حل\nالطالب: {row['full_name']}\nالمجموعة: {row['group_no'] or 'غير محددة'}\n"
         f"الاختبار: {row['title']}\nرقم التسليم: {submission_id}\nالدرجة: {score:g}\nالملاحظات: {notes.strip() or 'لا توجد'}")
    recipients=set(ADMIN_IDS)
    if supervisor_id: recipients.add(int(supervisor_id))
    if reviewer_id: recipients.add(int(reviewer_id))
    with db() as con:
        recipients.update(int(r[0]) for r in con.execute("SELECT user_id FROM staff_roles WHERE role='supervision'").fetchall())
    for recipient in recipients:
        try: await context.bot.send_message(chat_id=recipient,text=msg)
        except Exception: logger.exception("تعذر إرسال نتيجة المراجعة إلى %s",recipient)
    await update.effective_message.reply_text("تم حفظ المراجعة وإرسال الدرجة والملاحظات إلى المشرف ومسؤول الإشراف والمراجعة فقط. لن تُرسل للطالب.")

async def attendance_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id, "attendance"):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    title=" ".join(context.args).strip() or "محاضرة"
    with db() as con:
        con.execute("UPDATE attendance_sessions SET active=0, ended_at=? WHERE active=1",(_now().isoformat(),))
        cur=con.execute("INSERT INTO attendance_sessions(title,started_at) VALUES(?,?)",(title,_now().isoformat()))
        session_id=cur.lastrowid
    await update.effective_message.reply_text(f"✅ فُتحت جلسة الحضور: {title}\nرقم الجلسة: {session_id}\nيمكن للطلاب تسجيل الحضور بالأمر /present")

async def attendance_present(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user=update.effective_user
    with db() as con:
        student=con.execute("SELECT 1 FROM students WHERE telegram_id=? AND active=1",(user.id,)).fetchone()
        session=con.execute("SELECT id,title FROM attendance_sessions WHERE active=1 ORDER BY id DESC LIMIT 1").fetchone()
        if not student:
            return await update.effective_message.reply_text("سجّل بياناتك أولاً عبر /register الاسم الكامل")
        if not session:
            return await update.effective_message.reply_text("لا توجد جلسة حضور مفتوحة حالياً.")
        try:
            con.execute("INSERT INTO attendance_records(session_id,student_id,checked_at) VALUES(?,?,?)",(session['id'],user.id,_now().isoformat()))
        except sqlite3.IntegrityError:
            return await update.effective_message.reply_text("✅ حضورك مسجل مسبقاً لهذه المحاضرة.")
    await update.effective_message.reply_text(f"✅ تم تسجيل حضورك في: {session['title']}")

async def attendance_leave(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user=update.effective_user
    with db() as con:
        row=con.execute("SELECT a.id,t.title,a.checked_at,a.left_at FROM attendance_records a JOIN attendance_sessions t ON t.id=a.session_id WHERE a.student_id=? ORDER BY a.id DESC LIMIT 1",(user.id,)).fetchone()
        if not row:
            return await update.effective_message.reply_text("لم يُسجل حضورك في جلسة بعد.")
        if row["left_at"]:
            return await update.effective_message.reply_text("سبق تسجيل انصرافك من هذه الجلسة.")
        left=_now()
        con.execute("UPDATE attendance_records SET left_at=? WHERE id=?",(left.isoformat(),row["id"]))
    start=datetime.fromisoformat(row["checked_at"])
    minutes=max(0,int((left-start).total_seconds()//60))
    await update.effective_message.reply_text(f"تم تسجيل انصرافك من {row['title']}.\nمدة الحضور المسجلة: {minutes} دقيقة.")

async def attendance_end(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id, "attendance"):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    with db() as con:
        row=con.execute("SELECT id,title FROM attendance_sessions WHERE active=1").fetchone()
        if not row:
            return await update.effective_message.reply_text("لا توجد جلسة مفتوحة.")
        count=con.execute("SELECT COUNT(*) FROM attendance_records WHERE session_id=?",(row['id'],)).fetchone()[0]
        absent=con.execute("SELECT telegram_id,full_name FROM students WHERE active=1 AND registration_status='approved' AND telegram_id NOT IN (SELECT student_id FROM attendance_records WHERE session_id=?)",(row['id'],)).fetchall()
        con.execute("UPDATE attendance_sessions SET active=0,ended_at=? WHERE id=?",(_now().isoformat(),row['id']))
    warned=0
    for student in absent:
        try:
            await context.bot.send_message(student['telegram_id'],f"⚠️ تنبيه غياب: لم يُسجل حضورك في {row['title']}. إذا كان لديك عذر، يمكنك تقديمه عبر /excuse.")
            warned += 1
        except Exception:
            logger.info("تعذر إرسال تنبيه غياب للطالب %s؛ قد لا يكون قد بدأ محادثة البوت",student['telegram_id'])
    log_event("إغلاق جلسة حضور", "تم", f"session={row['id']}; present={count}; absent={len(absent)}; notified={warned}")
    await update.effective_message.reply_text(f"تم إغلاق جلسة {row['title']}\nعدد الحاضرين: {count}\nعدد الغائبين: {len(absent)}\nتنبيهات الغياب المرسلة: {warned}")

async def new_exam(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not has_role(update.effective_user.id, "exams"):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    raw=" ".join(context.args)
    if "|" not in raw:
        return await update.effective_message.reply_text("الصيغة: /newexam اسم الاختبار | YYYY-MM-DD HH:MM\nمثال: /newexam الاختبار الأول | 2026-12-20 23:59")
    title, deadline_text=[x.strip() for x in raw.split("|",1)]
    try:
        deadline=datetime.strptime(deadline_text,"%Y-%m-%d %H:%M").replace(tzinfo=TIMEZONE)
    except ValueError:
        return await update.effective_message.reply_text("صيغة الموعد غير صحيحة. استخدم YYYY-MM-DD HH:MM بتوقيت مكة.")
    with db() as con:
        con.execute("UPDATE exams SET active=0")
        cur=con.execute("INSERT INTO exams(title,deadline,created_at,max_score) VALUES(?,?,?,100)",(title,deadline.isoformat(),_now().isoformat()))
        exam_id=cur.lastrowid
    msg=f"📝 اختبار جديد: {title}\nآخر موعد للتسليم: {deadline.strftime('%Y-%m-%d %H:%M')} بتوقيت مكة\nلتسليم الحل أرسل ملف PDF إلى البوت بالأمر /submit ثم أرفق الملف."
    await update.effective_message.reply_text(f"✅ تم إنشاء الاختبار رقم {exam_id}.\n"+msg)
    try: await send_group(context,msg,topic_key="exams")
    except Exception: logger.exception("تعذر نشر الاختبار")

async def submit_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user=update.effective_user
    with db() as con:
        st=con.execute("SELECT 1 FROM students WHERE telegram_id=? AND active=1",(user.id,)).fetchone()
        ex=con.execute("SELECT * FROM exams WHERE active=1 ORDER BY id DESC LIMIT 1").fetchone()
    if not st:
        return await update.effective_message.reply_text("سجّل أولاً عبر /register الاسم الكامل")
    if not ex:
        return await update.effective_message.reply_text("لا يوجد اختبار مفتوح للتسليم حالياً.")
    context.user_data['awaiting_exam_pdf']=ex['id']
    await update.effective_message.reply_text(f"أرسل الآن ملف PDF الخاص بـ {ex['title']} كملف Document. الموعد النهائي: {ex['deadline']}")

async def receive_exam_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    doc = update.effective_message.document
    if context.user_data.get("awaiting_excel_import"):
        return await receive_excel_import(update, context)
    if context.user_data.get("awaiting_merge"):
        return await receive_merge_backup(update, context)
    if context.user_data.get("awaiting_restore"):
        return await receive_restore_file(update, context)
    exam_id = context.user_data.get('awaiting_exam_pdf')
    if not exam_id:
        return
    if not doc or (doc.mime_type != 'application/pdf' and not (doc.file_name or '').lower().endswith('.pdf')):
        return await update.effective_message.reply_text("❌ المطلوب ملف PDF فقط. أرسل /submit للبدء من جديد.")
    with db() as con:
        exam = con.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone()
        if not exam:
            context.user_data.pop('awaiting_exam_pdf', None)
            return await update.effective_message.reply_text("الاختبار غير موجود.")
        submitted = _now()
        deadline = datetime.fromisoformat(exam['deadline'])
        if deadline.tzinfo is None:
            deadline = deadline.replace(tzinfo=TIMEZONE)
        late_seconds = max(0, int((submitted - deadline).total_seconds()))
        late_minutes = (late_seconds + 59) // 60
        late_hours = (late_seconds + 3599) // 3600
        penalty = late_hours * 5
        base_score = float(exam['max_score'] or 100)
        final_score = max(0.0, base_score - penalty)
        late = int(late_seconds > 0)
        con.execute("""INSERT INTO submissions
            (exam_id,student_id,file_id,file_name,submitted_at,late,late_minutes,late_hours,penalty_points,base_score,final_score)
            VALUES(?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(exam_id,student_id) DO UPDATE SET
            file_id=excluded.file_id,file_name=excluded.file_name,submitted_at=excluded.submitted_at,
            late=excluded.late,late_minutes=excluded.late_minutes,late_hours=excluded.late_hours,
            penalty_points=excluded.penalty_points,base_score=excluded.base_score,final_score=excluded.final_score,
            review_score=NULL,review_notes='',reviewed_by=NULL,reviewed_at=NULL""",
            (exam_id,user.id,doc.file_id,doc.file_name or 'solution.pdf',submitted.isoformat(),late,
             late_minutes,late_hours,penalty,base_score,final_score))
        sup = con.execute("SELECT supervisor_id FROM student_supervisors WHERE student_id=?", (user.id,)).fetchone()
        group = con.execute("""SELECT cg.supervisor_id,cg.reviewer_id,sg.group_no FROM student_groups sg
            JOIN course_groups cg ON cg.group_no=sg.group_no WHERE sg.student_id=?""",(user.id,)).fetchone()
        student = con.execute("SELECT full_name FROM students WHERE telegram_id=?", (user.id,)).fetchone()
        submission_row_id = con.execute("SELECT id FROM submissions WHERE exam_id=? AND student_id=?",(exam_id,user.id)).fetchone()[0]
    context.user_data.pop('awaiting_exam_pdf', None)
    if late:
        duration = f"{late_minutes // 60} ساعة و{late_minutes % 60} دقيقة" if late_minutes >= 60 else f"{late_minutes} دقيقة"
        receipt = (
            "✅ تم استلام الحل وتسجيل وقت التسليم.\n\n"
            "⚠️ إشعار خصم التأخير\n"
            f"الاختبار: {exam['title']}\nمدة التأخير: {duration}\n"
            f"الساعات المحتسبة (كل جزء من الساعة ساعة كاملة): {late_hours}\n"
            f"الخصم: {penalty:g} درجات ({late_hours} × 5)\n"
            f"الدرجة بعد الخصم: {final_score:g} من {base_score:g}\n"
            f"رقم إيصال التسليم: {submission_row_id}\nوقت الاستلام: {submitted.strftime('%Y-%m-%d %H:%M')} بتوقيت مكة"
        )
    else:
        receipt = f"✅ تم استلام الحل في الموعد المحدد لاختبار {exam['title']}.\nلا يوجد خصم تأخير.\nرقم إيصال التسليم: {submission_row_id}\nوقت الاستلام: {submitted.strftime('%Y-%m-%d %H:%M')} بتوقيت مكة"
    await update.effective_message.reply_text(receipt)
    recipients=set()
    if group:
        if group["supervisor_id"]: recipients.add(int(group["supervisor_id"]))
        if group["reviewer_id"]: recipients.add(int(group["reviewer_id"]))
    elif sup:
        recipients.add(int(sup["supervisor_id"]))
    caption = (f"حل الطالب: {student['full_name'] if student else user.full_name or user.id}\n"
               f"الاختبار: {exam['title']}\nوقت التسليم: {submitted.strftime('%Y-%m-%d %H:%M')} بتوقيت مكة\n"
               f"المجموعة: {group['group_no'] if group else 'غير محددة'}\n"
               + (f"متأخر {late_minutes} دقيقة | الخصم {penalty:g} درجة" if late else "تم التسليم في الموعد")
               + f"\nرقم التسليم: {submission_row_id}")
    for recipient in recipients:
        try: await context.bot.send_document(chat_id=recipient, document=doc.file_id, caption=caption)
        except Exception: logger.exception("تعذر إرسال الحل إلى المشرف/المراجع %s",recipient)

async def supervisor_report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    with db() as con:
        supervisor = con.execute("SELECT * FROM supervisors WHERE telegram_id=? AND active=1", (user_id,)).fetchone()
        global_view = is_admin(user_id) or has_role(user_id,"supervision")
        if not supervisor and not global_view:
            return await update.effective_message.reply_text("هذا التقرير مخصص للمشرفين المعتمدين أو أصحاب صلاحية الإشراف.")
        if global_view:
            rows = con.execute("""SELECT s.telegram_id,s.full_name,sg.group_no,
                (SELECT COUNT(*) FROM submissions x WHERE x.student_id=s.telegram_id) AS submitted,
                (SELECT COUNT(*) FROM submissions x WHERE x.student_id=s.telegram_id AND x.late=1) AS late,
                (SELECT COALESCE(SUM(x.penalty_points),0) FROM submissions x WHERE x.student_id=s.telegram_id) AS penalties,
                (SELECT COALESCE(SUM(x.late_minutes),0) FROM submissions x WHERE x.student_id=s.telegram_id) AS late_minutes
                FROM students s LEFT JOIN student_groups sg ON sg.student_id=s.telegram_id
                WHERE s.active=1 ORDER BY sg.group_no,s.full_name""").fetchall()
            report_title="📋 تقرير الإشراف العام على الطلاب"
        else:
            rows = con.execute("""SELECT s.telegram_id,s.full_name,sg.group_no,
                (SELECT COUNT(*) FROM submissions x WHERE x.student_id=s.telegram_id) AS submitted,
                (SELECT COUNT(*) FROM submissions x WHERE x.student_id=s.telegram_id AND x.late=1) AS late,
                (SELECT COALESCE(SUM(x.penalty_points),0) FROM submissions x WHERE x.student_id=s.telegram_id) AS penalties,
                (SELECT COALESCE(SUM(x.late_minutes),0) FROM submissions x WHERE x.student_id=s.telegram_id) AS late_minutes
                FROM students s JOIN student_supervisors m ON m.student_id=s.telegram_id
                LEFT JOIN student_groups sg ON sg.student_id=s.telegram_id
                WHERE m.supervisor_id=? AND s.active=1 ORDER BY s.full_name""", (user_id,)).fetchall()
            report_title=f"📋 تقرير طلاب المشرف: {supervisor['full_name']}"
        exams = con.execute("SELECT COUNT(*) FROM exams").fetchone()[0]
    lines = [report_title, f"عدد الطلاب: {len(rows)} | الاختبارات المنشأة: {exams}", ""]
    for r in rows:
        lines.append(f"• {r['full_name']} | المجموعة: {r['group_no'] or 'غير محددة'} | حلول: {r['submitted']} | متأخر: {r['late']} | دقائق التأخير: {r['late_minutes']} | الخصم: {r['penalties']:g}")
    await update.effective_message.reply_text("\n".join(lines)[:3900])


async def export_report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    wb=Workbook(); ws=wb.active; ws.title="الطلاب"
    ws.append(["معرّف تيليجرام","الاسم الأول","اللقب","الاسم الكامل","الجنسية","بلد الإقامة","مكان الميلاد","العمر","الهاتف","المستوى الدراسي","مستوى الفرائض","درس الفرائض سابقاً؟","الدورات السابقة","الرقم الأكاديمي","اسم المشرف المسجل","حالة التسجيل","اسم المستخدم","المشرف المرتبط","تاريخ التسجيل"])
    with db() as con:
        rows=con.execute("SELECT s.*,v.full_name supervisor FROM students s LEFT JOIN student_supervisors m ON m.student_id=s.telegram_id LEFT JOIN supervisors v ON v.telegram_id=m.supervisor_id ORDER BY s.full_name").fetchall()
        for r in rows:
            ws.append([r['telegram_id'],r['first_name'],r['last_name'],r['full_name'],r['nationality'],
                       r['residence_country'],r['birth_place'],r['age'],r['phone'],r['study_level'],
                       r['faraid_level'],r['studied_faraid'],r['faraid_courses'],r['academic_number'],
                       r['supervisor_name'],r['registration_status'],r['username'],r['supervisor'] or '',r['created_at']])
        wa=wb.create_sheet("الحضور"); wa.append(["الجلسة","الطالب","وقت الدخول","وقت الانصراف","المدة بالدقائق"])
        for r in con.execute("SELECT a.*,t.title,s.full_name FROM attendance_records a JOIN attendance_sessions t ON t.id=a.session_id JOIN students s ON s.telegram_id=a.student_id ORDER BY a.id").fetchall():
            mins=int((datetime.fromisoformat(r['left_at'])-datetime.fromisoformat(r['checked_at'])).total_seconds()//60) if r['left_at'] else None
            wa.append([r['title'],r['full_name'],r['checked_at'],r['left_at'] or '',mins])
        we=wb.create_sheet("التسليمات"); we.append(["الاختبار","الطالب","المشرف","اسم الملف","وقت التسليم","الحالة","مدة التأخير بالدقائق","الساعات المحتسبة","الدرجة قبل الخصم","الخصم","الدرجة بعد الخصم"])
        detailed = con.execute("""SELECT x.title,s.full_name,v.full_name AS supervisor,u.file_name,u.submitted_at,u.late,
            u.late_minutes,u.late_hours,u.base_score,u.penalty_points,u.final_score
            FROM submissions u JOIN exams x ON x.id=u.exam_id JOIN students s ON s.telegram_id=u.student_id
            LEFT JOIN student_supervisors m ON m.student_id=s.telegram_id LEFT JOIN supervisors v ON v.telegram_id=m.supervisor_id
            ORDER BY u.exam_id,u.student_id""").fetchall()
        for r in detailed:
            we.append([r['title'],r['full_name'],r['supervisor'] or '',r['file_name'],r['submitted_at'],"متأخر" if r['late'] else "في الموعد",r['late_minutes'],r['late_hours'],r['base_score'],r['penalty_points'],r['final_score']])
        wx=wb.create_sheet("ملخص الاختبارات"); wx.append(["الاختبار","الموعد النهائي","الدرجة الأصلية","عدد الطلاب النشطين","المستلم","في الموعد","المتأخر","غير المستلم","مجموع دقائق التأخير","مجموع الخصومات"])
        for e in con.execute("""SELECT e.id,e.title,e.deadline,e.max_score,COUNT(DISTINCT st.telegram_id) AS students,
            COUNT(DISTINCT su.student_id) AS received,
            COUNT(DISTINCT CASE WHEN su.late=0 THEN su.student_id END) AS ontime,
            COUNT(DISTINCT CASE WHEN su.late=1 THEN su.student_id END) AS late_count,
            COALESCE(SUM(su.late_minutes),0) AS late_minutes,COALESCE(SUM(su.penalty_points),0) AS penalty
            FROM exams e LEFT JOIN students st ON st.active=1 LEFT JOIN submissions su ON su.exam_id=e.id AND su.student_id=st.telegram_id
            GROUP BY e.id ORDER BY e.id""").fetchall():
            wx.append([e['title'],e['deadline'],e['max_score'],e['students'],e['received'],e['ontime'],e['late_count'],max(0,e['students']-e['received']),e['late_minutes'],e['penalty']])
        wm=wb.create_sheet("غير المستلمين")
        wm.append(["الاختبار","الطالب","معرّف تيليجرام","المشرف","الموعد النهائي"])
        missing_rows = con.execute("""SELECT e.title,st.full_name,st.telegram_id,v.full_name AS supervisor,e.deadline
            FROM exams e JOIN students st ON st.active=1
            LEFT JOIN submissions su ON su.exam_id=e.id AND su.student_id=st.telegram_id
            LEFT JOIN student_supervisors m ON m.student_id=st.telegram_id
            LEFT JOIN supervisors v ON v.telegram_id=m.supervisor_id
            WHERE su.student_id IS NULL ORDER BY e.id,st.full_name""").fetchall()
        for r in missing_rows:
            wm.append([r['title'],r['full_name'],r['telegram_id'],r['supervisor'] or '',r['deadline']])
        ww=wb.create_sheet("ملخص الأسبوع")
        ww.append(["المؤشر","القيمة"])
        since=(_now()-timedelta(days=7)).isoformat()
        weekly_sub=con.execute("SELECT COUNT(*),SUM(CASE WHEN late=1 THEN 1 ELSE 0 END),COALESCE(SUM(penalty_points),0),COALESCE(SUM(late_minutes),0) FROM submissions WHERE submitted_at>=?",(since,)).fetchone()
        ww.append(["الحلول المستلمة خلال آخر 7 أيام",weekly_sub[0] or 0])
        ww.append(["الحلول المتأخرة خلال آخر 7 أيام",weekly_sub[1] or 0])
        ww.append(["دقائق التأخير خلال آخر 7 أيام",weekly_sub[3] or 0])
        ww.append(["مجموع الخصومات خلال آخر 7 أيام",weekly_sub[2] or 0])
        ww.append(["الفترة",f"من {since[:16]} إلى {_now().isoformat()[:16]} بتوقيت مكة"])
        wv=wb.create_sheet("المشرفون"); wv.append(["المشرف","المهمة","اللجنة","عدد الطلاب"])
        for r in con.execute("""SELECT v.full_name,v.duty,v.committee,COUNT(s.telegram_id) AS n FROM supervisors v
            LEFT JOIN student_supervisors m ON m.supervisor_id=v.telegram_id LEFT JOIN students s ON s.telegram_id=m.student_id AND s.active=1
            WHERE v.active=1 GROUP BY v.telegram_id ORDER BY v.full_name""").fetchall():
            wv.append([r['full_name'],r['duty'],r['committee'],r['n']])
    for sh in wb.worksheets:
        sh.freeze_panes="A2"; sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="315B45"); cell.alignment=Alignment(horizontal="center")
        for col in sh.columns:
            width=min(max(max(len(str(c.value or "")) for c in col)+2,12),40)
            sh.column_dimensions[get_column_letter(col[0].column)].width=width
    from pathlib import Path
    path=Path(f"course_report_{_now().strftime('%Y%m%d_%H%M%S')}.xlsx"); wb.save(path)
    with open(path,'rb') as f: await update.effective_message.reply_document(document=f,filename=path.name,caption="📊 تقرير الدورة: الطلاب والحضور والاختبارات والتسليمات والتأخير والخصومات والتقرير الأسبوعي")
    path.unlink(missing_ok=True)

async def begin_excel_import(update, context):
    q=update.callback_query
    if q:
        await q.answer()
        uid=q.from_user.id
        if not is_admin(uid): return await q.edit_message_text("استيراد Excel للمدير فقط.")
        await q.edit_message_text("📥 أرسل ملف Excel بصيغة .xlsx.\nيجب أن يحتوي على أوراق: الطلاب، المجموعات، المسؤولون.\nللحصول على نموذج فارغ استخدم /exceltemplate.\nسيعرض البوت ملخصاً قبل إدخال أي بيانات.")
    else:
        if not is_admin(update.effective_user.id): return
        await update.effective_message.reply_text("أرسل ملف Excel بصيغة .xlsx ويحتوي على أوراق: الطلاب، المجموعات، المسؤولون. للحصول على نموذج استخدم /exceltemplate.")
    context.user_data["awaiting_excel_import"]=True

async def excel_template(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id): return
    from openpyxl import Workbook
    from pathlib import Path
    wb=Workbook(); ws=wb.active; ws.title="الطلاب"
    ws.append(["telegram_id","full_name","phone","username","academic_number","group_no"])
    wg=wb.create_sheet("المجموعات"); wg.append(["group_no","supervisor_id","reviewer_id"])
    wv=wb.create_sheet("المسؤولون")
    wv.append(["telegram_id","full_name","gender","title","phone","duty","committee","nationality","residence_country","residence_city","specialization","academic_qualification","faraid_qualification","experience"])
    path=Path(f"course_import_template_{_now().strftime('%Y%m%d_%H%M%S')}.xlsx"); wb.save(path)
    try:
        with path.open("rb") as f: await update.effective_message.reply_document(f,filename=path.name,caption="نموذج استيراد الطلاب والمجموعات والمسؤولين")
    finally: path.unlink(missing_ok=True)

async def receive_excel_import(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        context.user_data.pop("awaiting_excel_import",None); return
    doc=update.effective_message.document
    if not doc or not (doc.file_name or "").lower().endswith(".xlsx"):
        return await update.effective_message.reply_text("أرسل ملف Excel بامتداد .xlsx.")
    from pathlib import Path
    import tempfile
    from openpyxl import load_workbook
    fd,name=tempfile.mkstemp(prefix="course_import_",suffix=".xlsx"); os.close(fd); path=Path(name)
    try:
        tg=await doc.get_file(); await tg.download_to_drive(custom_path=str(path))
        wb=load_workbook(path,data_only=True,read_only=True)
        required={"الطلاب","المجموعات","المسؤولون"}
        if not required.issubset(set(wb.sheetnames)):
            raise ValueError("الأوراق المطلوبة هي: الطلاب، المجموعات، المسؤولون")
        def read_sheet(sheet_name, required_headers):
            sh=wb[sheet_name]; rows=sh.iter_rows(values_only=True)
            headers=[str(x).strip() if x is not None else "" for x in next(rows,())]
            missing=[h for h in required_headers if h not in headers]
            if missing: raise ValueError(f"في ورقة {sheet_name} أعمدة ناقصة: {', '.join(missing)}")
            out=[]
            for row in rows:
                if not any(v is not None and str(v).strip() for v in row): continue
                item={h:(row[headers.index(h)] if headers.index(h)<len(row) else None) for h in headers if h}
                out.append(item)
            return out
        students=read_sheet("الطلاب",["telegram_id","full_name"])
        groups=read_sheet("المجموعات",["group_no","supervisor_id","reviewer_id"])
        supervisors=read_sheet("المسؤولون",["telegram_id","full_name"])
        def excel_numeric_id(value):
            try:
                number=float(str(value).strip())
                if not number.is_integer() or number <= 0: raise ValueError
                return str(int(number))
            except Exception:
                raise ValueError("معرّفات Telegram يجب أن تكون أرقاماً صحيحة موجبة.")
        for r in students:
            r["telegram_id"]=excel_numeric_id(r.get("telegram_id"))
            if not str(r.get("full_name") or "").strip(): raise ValueError("كل طالب يجب أن يملك full_name.")
            if isinstance(r.get("group_no"),float) and r["group_no"].is_integer(): r["group_no"]=str(int(r["group_no"]))
        for r in supervisors:
            r["telegram_id"]=excel_numeric_id(r.get("telegram_id"))
            if not str(r.get("full_name") or "").strip(): raise ValueError("كل مسؤول يجب أن يملك full_name.")
        for r in groups:
            if not str(r.get("group_no") or "").strip(): raise ValueError("كل مجموعة تحتاج group_no.")
            r["supervisor_id"]=excel_numeric_id(r.get("supervisor_id")); r["reviewer_id"]=excel_numeric_id(r.get("reviewer_id"))
            if isinstance(r.get("group_no"),float) and r["group_no"].is_integer(): r["group_no"]=str(int(r["group_no"]))
        # Keep compact, validated records in the current admin session until explicit confirmation.
        context.user_data["excel_import_preview"]={"students":students,"groups":groups,"supervisors":supervisors,"file_name":doc.file_name}
        context.user_data.pop("awaiting_excel_import",None)
        await update.effective_message.reply_text(
            f"🔎 معاينة ملف الاستيراد: {doc.file_name}\nالطلاب: {len(students)}\nالمجموعات: {len(groups)}\nالمسؤولون: {len(supervisors)}\n\nلم تُضف أي بيانات بعد. إذا راجعت الملف وأردت اعتماد الاستيراد أرسل /importconfirm، أو /cancel للإلغاء.")
    except Exception as exc:
        logger.exception("فشل قراءة ملف استيراد Excel")
        await update.effective_message.reply_text(f"تعذر قراءة الملف: {exc}. لم تُغيّر قاعدة البيانات.")
    finally:
        path.unlink(missing_ok=True)

async def confirm_excel_import(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id): return
    payload=context.user_data.get("excel_import_preview")
    if not payload: return await update.effective_message.reply_text("لا توجد معاينة جاهزة. ابدأ بـ /importexcel.")
    students=payload["students"]; groups=payload["groups"]; supervisors=payload["supervisors"]
    inserted={"students":0,"supervisors":0,"groups":0,"assignments":0}
    try:
        with db() as con:
            for r in supervisors:
                tid=int(r["telegram_id"]); name=str(r["full_name"]).strip()
                con.execute("""INSERT INTO supervisors(telegram_id,full_name,active,created_at,registration_status,gender,title,phone,duty,committee,nationality,residence_country,residence_city,specialization,academic_qualification,faraid_qualification,experience)
                    VALUES(?,?,1,?,'approved',?,?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(telegram_id) DO UPDATE SET
                    full_name=CASE WHEN supervisors.full_name='' THEN excluded.full_name ELSE supervisors.full_name END,
                    active=1,registration_status='approved'""",
                    (tid,name,_now().isoformat(),str(r.get("gender") or ""),str(r.get("title") or ""),str(r.get("phone") or ""),str(r.get("duty") or ""),str(r.get("committee") or ""),str(r.get("nationality") or ""),str(r.get("residence_country") or ""),str(r.get("residence_city") or ""),str(r.get("specialization") or ""),str(r.get("academic_qualification") or ""),str(r.get("faraid_qualification") or ""),str(r.get("experience") or "")))
                inserted["supervisors"]+=1
            for r in students:
                tid=int(r["telegram_id"]); name=str(r["full_name"]).strip()
                con.execute("""INSERT INTO students(telegram_id,full_name,phone,username,active,created_at,academic_number,registration_status)
                    VALUES(?,?,?,?,1,?,?, 'approved') ON CONFLICT(telegram_id) DO UPDATE SET
                    full_name=CASE WHEN students.full_name='' THEN excluded.full_name ELSE students.full_name END,
                    active=1,registration_status='approved'""",
                    (tid,name,str(r.get("phone") or ""),str(r.get("username") or ""),_now().isoformat(),str(r.get("academic_number") or "")))
                inserted["students"]+=1
            for r in groups:
                group_no=str(r["group_no"]).strip(); sup=int(r["supervisor_id"]); rev=int(r["reviewer_id"])
                if not con.execute("SELECT 1 FROM supervisors WHERE telegram_id=? AND active=1",(sup,)).fetchone() or not con.execute("SELECT 1 FROM supervisors WHERE telegram_id=? AND active=1",(rev,)).fetchone():
                    raise ValueError(f"المشرف أو المراجع في المجموعة {group_no} غير موجود في ورقة المسؤولون أو غير معتمد.")
                con.execute("INSERT INTO course_groups(group_no,supervisor_id,reviewer_id,updated_at) VALUES(?,?,?,?) ON CONFLICT(group_no) DO UPDATE SET supervisor_id=excluded.supervisor_id,reviewer_id=excluded.reviewer_id,updated_at=excluded.updated_at",(group_no,sup,rev,_now().isoformat()))
                inserted["groups"]+=1
            for r in students:
                group_no=str(r.get("group_no") or "").strip()
                if group_no:
                    tid=int(r["telegram_id"])
                    if not con.execute("SELECT 1 FROM course_groups WHERE group_no=?",(group_no,)).fetchone(): raise ValueError(f"المجموعة {group_no} غير معرفة في ورقة المجموعات.")
                    con.execute("INSERT INTO student_groups(student_id,group_no,assigned_at) VALUES(?,?,?) ON CONFLICT(student_id) DO UPDATE SET group_no=excluded.group_no,assigned_at=excluded.assigned_at",(tid,group_no,_now().isoformat()))
                    group=con.execute("SELECT supervisor_id FROM course_groups WHERE group_no=?",(group_no,)).fetchone()
                    if group and group[0]:
                        con.execute("INSERT INTO student_supervisors(student_id,supervisor_id,assigned_at) VALUES(?,?,?) ON CONFLICT(student_id) DO UPDATE SET supervisor_id=excluded.supervisor_id,assigned_at=excluded.assigned_at",(tid,group[0],_now().isoformat()))
                    inserted["assignments"]+=1
        log_event("استيراد Excel","نجاح",str(inserted))
        context.user_data.pop("excel_import_preview",None)
        await update.effective_message.reply_text("✅ تم اعتماد الاستيراد.\n"+"\n".join(f"{k}: {v}" for k,v in inserted.items()))
    except Exception as exc:
        logger.exception("فشل اعتماد استيراد Excel")
        await update.effective_message.reply_text(f"❌ لم يكتمل الاستيراد: {exc}. راجع الملف؛ نفذت العملية داخل معاملة قاعدة بيانات واحدة، لذلك لن تُعتمد جزئياً.")

def create_verified_database_backup_file():
    """Create and verify a consistent SQLite snapshot; caller owns the returned path."""
    import tempfile
    from pathlib import Path
    stamp = _now().strftime('%Y%m%d_%H%M%S')
    target = Path(DB_PATH).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(prefix=f"course_db_{stamp}_", suffix=".sqlite3", dir=str(target.parent))
    os.close(fd)
    snapshot = Path(name)
    src = sqlite3.connect(str(target), timeout=30)
    dst = sqlite3.connect(str(snapshot), timeout=30)
    try:
        src.backup(dst)
        check = dst.execute("PRAGMA integrity_check").fetchone()
        if not check or check[0] != "ok":
            raise RuntimeError(f"فشل فحص سلامة قاعدة البيانات: {check[0] if check else 'لا توجد نتيجة'}")
        count = dst.execute("SELECT COUNT(*) FROM sqlite_master WHERE type='table'").fetchone()[0]
        if count < 1 or snapshot.stat().st_size <= 0:
            raise RuntimeError("قاعدة البيانات الاحتياطية فارغة")
    finally:
        dst.close(); src.close()
    return snapshot


def _collect_backup_file_ids(database_path):
    """Find Telegram file_id values in ordinary columns and JSON-encoded payloads."""
    import json
    found = {}
    con = sqlite3.connect(str(database_path), timeout=30)
    con.row_factory = sqlite3.Row
    try:
        tables = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")]
        def walk(value, hint=''):
            if isinstance(value, dict):
                for k, v in value.items():
                    if str(k).lower() in ('file_id', 'telegram_file_id') and isinstance(v, str) and v.strip():
                        found.setdefault(v.strip(), {'file_name': '', 'source': hint})
                    else: walk(v, hint)
            elif isinstance(value, list):
                for v in value: walk(v, hint)
            elif isinstance(value, str) and ('file_id' in value or value[:1] in '[{'):
                try: walk(json.loads(value), hint)
                except Exception: pass
        for table in tables:
            try:
                rows = con.execute(f'SELECT * FROM "{table.replace(chr(34), chr(34)*2)}"').fetchall()
                for row in rows:
                    for key in row.keys():
                        value = row[key]
                        if key.lower() in ('file_id', 'telegram_file_id') and isinstance(value, str) and value.strip():
                            found.setdefault(value.strip(), {'file_name': '', 'source': table})
                        elif isinstance(value, str):
                            walk(value, table)
            except sqlite3.Error:
                continue
    finally:
        con.close()
    return found


async def create_full_backup_archive(bot):
    """Package a consistent DB snapshot plus downloaded Telegram attachments."""
    import hashlib, json, tempfile, zipfile
    from pathlib import Path
    stamp = _now().strftime('%Y%m%d_%H%M%S')
    work = Path(tempfile.mkdtemp(prefix='course_full_backup_'))
    snapshot = None
    archive = Path.cwd() / f"course_full_backup_{stamp}.zip"
    manifest = {'created_at': _now().isoformat(), 'database': 'database/course_organizer.sqlite3',
                'attachments': [], 'errors': [], 'format_version': 1}
    try:
        snapshot = create_verified_database_backup_file()
        file_ids = _collect_backup_file_ids(snapshot)
        attachments_dir = work / 'attachments'; attachments_dir.mkdir()
        for file_id, meta in file_ids.items():
            try:
                tg_file = await bot.get_file(file_id)
                original = Path(tg_file.file_path or '').name or 'telegram_file'
                safe = ''.join(c if c.isalnum() or c in '._-' else '_' for c in original)[:100] or 'telegram_file'
                digest = hashlib.sha256(file_id.encode('utf-8')).hexdigest()[:16]
                dest = attachments_dir / f'{digest}_{safe}'
                await tg_file.download_to_drive(custom_path=str(dest))
                if not dest.exists() or dest.stat().st_size == 0:
                    raise RuntimeError('الملف الذي نُزّل فارغ')
                manifest['attachments'].append({'file_id': file_id, 'archive_path': f'attachments/{dest.name}',
                    'original_name': original, 'size': dest.stat().st_size, 'source_table': meta.get('source', '')})
            except Exception as exc:
                manifest['errors'].append({'file_id': file_id, 'error': type(exc).__name__})
        if manifest['errors']:
            raise RuntimeError(f"تعذر تنزيل {len(manifest['errors'])} من أصل {len(file_ids)} مرفقاً؛ أُلغيت النسخة حتى لا تكون ناقصة")
        manifest['attachment_count'] = len(manifest['attachments'])
        with zipfile.ZipFile(archive, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            zf.write(snapshot, 'database/course_organizer.sqlite3')
            for item in manifest['attachments']:
                zf.write(work / item['archive_path'], item['archive_path'])
            zf.writestr('backup_manifest.json', json.dumps(manifest, ensure_ascii=False, indent=2))
        with zipfile.ZipFile(archive, 'r') as zf:
            bad = zf.testzip()
            if bad: raise RuntimeError(f'فشل فحص ملف ZIP عند: {bad}')
            names = set(zf.namelist())
            if 'database/course_organizer.sqlite3' not in names or 'backup_manifest.json' not in names:
                raise RuntimeError('ملف ZIP لا يحتوي المكونات الأساسية')
        # Verify the database inside the final archive, not only the temporary snapshot.
        verify_db = work / 'verify.sqlite3'
        with zipfile.ZipFile(archive, 'r') as zf, zf.open('database/course_organizer.sqlite3') as src, open(verify_db, 'wb') as dst:
            import shutil
            shutil.copyfileobj(src, dst)
        check = sqlite3.connect(str(verify_db))
        try:
            result = check.execute('PRAGMA integrity_check').fetchone()
            if not result or result[0] != 'ok': raise RuntimeError('قاعدة البيانات داخل ZIP غير سليمة')
        finally: check.close()
        return archive, manifest
    except Exception:
        archive.unlink(missing_ok=True)
        raise
    finally:
        if snapshot: snapshot.unlink(missing_ok=True)
        import shutil
        shutil.rmtree(work, ignore_errors=True)


async def _send_full_backup(bot, chat_id):
    import os
    archive, manifest = await create_full_backup_archive(bot)
    try:
        size = archive.stat().st_size
        # Telegram Bot API sendDocument currently limits uploads to 50 MB.
        if size > 49 * 1024 * 1024:
            raise RuntimeError(f"حجم النسخة {size / (1024*1024):.1f} MB ويتجاوز حد الإرسال الآمن عبر Telegram (49 MB). لم تُرسل نسخة ناقصة.")
        caption = ("🛡 النسخة الاحتياطية اليومية الكاملة\n"
                   f"قاعدة البيانات + {manifest['attachment_count']} مرفقاً\n"
                   f"الحجم: {size / (1024*1024):.2f} MB\n"
                   "اجتازت فحص ZIP وسلامة قاعدة البيانات.")
        with open(archive, 'rb') as f:
            await bot.send_document(chat_id=chat_id, document=f, filename=archive.name, caption=caption)
        return archive.name, manifest['attachment_count'], size
    finally:
        archive.unlink(missing_ok=True)


async def backup_database(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    try:
        name, count, size = await _send_full_backup(context.bot, update.effective_chat.id)
        with db() as con:
            con.execute("INSERT INTO backup_log(file_name,created_at,status) VALUES(?,?,?)",
                        (name, _now().isoformat(), f"full_verified_sent:{count}_attachments"))
        log_event("نسخة احتياطية يدوية كاملة", "نجاح", f"{name}; attachments={count}")
        await update.effective_message.reply_text(f"✅ أُرسلت النسخة الكاملة: {count} مرفقاً، بحجم {size/(1024*1024):.2f} MB.")
    except Exception as exc:
        logger.exception("فشل إنشاء/إرسال النسخة الاحتياطية الكاملة اليدوية")
        with db() as con:
            con.execute("INSERT INTO backup_log(file_name,created_at,status) VALUES(?,?,?)",
                        ("full_backup_failed", _now().isoformat(), f"failed: {type(exc).__name__}"))
        await update.effective_message.reply_text(f"❌ لم تُرسل النسخة الاحتياطية الكاملة؛ السبب: {str(exc)[:500]}\nلم نعتمد نسخة ناقصة.")


async def daily_backup_job(context: ContextTypes.DEFAULT_TYPE):
    if not ADMIN_IDS:
        logger.error("تعذر إرسال النسخة الاحتياطية اليومية: ADMIN_IDS غير مضبوط")
        return
    sent_to, failures = [], []
    for admin_id in ADMIN_IDS:
        try:
            name, count, size = await _send_full_backup(context.bot, admin_id)
            sent_to.append(str(admin_id))
            with db() as con:
                con.execute("INSERT INTO backup_log(file_name,created_at,status) VALUES(?,?,?)",
                            (name, _now().isoformat(), f"full_verified_sent:{count}_attachments"))
        except Exception as exc:
            failures.append(f"{admin_id}: {type(exc).__name__}: {str(exc)[:250]}")
            logger.exception("تعذر إنشاء/إرسال النسخة اليومية الكاملة إلى المدير %s", admin_id)
            try:
                await context.bot.send_message(chat_id=admin_id,
                    text="🚨 فشل النسخ الاحتياطي الكامل (قاعدة البيانات والمرفقات). لم تُرسل نسخة ناقصة. راجع سجلات الاستضافة أو نفّذ /backup بعد معالجة السبب.")
            except Exception: logger.exception("تعذر تنبيه المدير بفشل النسخ")
    log_event("نسخة احتياطية يومية كاملة", "نجاح" if not failures else "partial_failure",
              f"أُرسلت إلى: {', '.join(sent_to)}؛ الإخفاقات: {'; '.join(failures)}")


async def cancel_restore_or_exam(update: Update, context: ContextTypes.DEFAULT_TYPE):
    from pathlib import Path
    context.user_data.pop("awaiting_restore", None)
    context.user_data.pop("awaiting_merge", None)
    pending = context.user_data.pop("merge_source_path", None)
    context.user_data.pop("merge_source_name", None)
    context.user_data.pop("awaiting_exam_pdf", None)
    context.user_data.pop("awaiting_excel_import", None)
    context.user_data.pop("excel_import_preview", None)
    if pending:
        try:
            Path(pending).unlink(missing_ok=True)
        except Exception:
            pass
    await update.effective_message.reply_text("تم إلغاء العملية الحالية.")



async def merge_backup_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Begin a non-destructive merge from an older SQLite backup."""
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    from pathlib import Path
    old_pending = context.user_data.pop("merge_source_path", None)
    if old_pending:
        Path(old_pending).unlink(missing_ok=True)
    context.user_data.pop("merge_source_name", None)
    context.user_data["awaiting_merge"] = True
    await update.effective_message.reply_text(
        "🔀 دمج نسخة احتياطية مع البيانات الحالية\n"
        "أرسل ملف النسخة القديمة بامتداد .sqlite3 أو .db.\n"
        "سأفحصه وأعرض ملخصاً قبل أي تعديل. لن يبدأ الدمج إلا بعد أمرك /mergeconfirm.\n"
        "لإلغاء العملية أرسل /cancel."
    )


def _sqlite_table_names(conn, schema="main"):
    return {r[0] for r in conn.execute(f"SELECT name FROM {schema}.sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'")}


def _merge_sqlite_non_destructive(current_path, source_path):
    """Merge old rows without overwriting current values; remap generated IDs and known child references."""
    import shutil
    from pathlib import Path
    current = Path(current_path).resolve()
    source = Path(source_path).resolve()
    if not current.exists():
        raise ValueError("قاعدة البيانات الحالية غير موجودة؛ لا يمكن تنفيذ دمج آمن.")
    stamp = _now().strftime("%Y%m%d_%H%M%S")
    safety = current.with_name(current.name + ".pre_merge_" + stamp)
    src_check = sqlite3.connect(str(source))
    try:
        if src_check.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
            raise ValueError("النسخة الاحتياطية غير سليمة.")
        source_tables = _sqlite_table_names(src_check)
        if not {"settings", "programs"}.issubset(source_tables):
            raise ValueError("الملف لا يبدو نسخة احتياطية من بوت الدورة.")
    finally:
        src_check.close()

    # Snapshot before touching the live database.
    src_live = sqlite3.connect(str(current))
    dst_safe = sqlite3.connect(str(safety))
    try:
        src_live.backup(dst_safe)
    finally:
        dst_safe.close()
        src_live.close()

    con = sqlite3.connect(str(current))
    con.row_factory = sqlite3.Row
    inserted, skipped, updated, missing = {}, {}, {}, []
    id_maps = {"weekly_packages": {}, "attendance_sessions": {}, "exams": {}, "scheduled_messages": {}}
    order = [
        "settings", "programs", "sent_log", "weekly_pdfs", "course_section_items", "students", "supervisors",
        "course_groups", "student_groups", "student_supervisors", "weekly_packages",
        "weekly_package_items", "scheduled_messages", "scheduled_message_items", "scheduled_message_log",
        "attendance_sessions", "attendance_records", "exams", "submissions",
        "audit_log", "entity_change_log", "staff_roles", "backup_log",
    ]
    try:
        con.execute("ATTACH DATABASE ? AS incoming", (str(source),))
        current_tables = _sqlite_table_names(con, "main")
        source_tables = _sqlite_table_names(con, "incoming")
        con.execute("BEGIN IMMEDIATE")
        for table in order:
            if table not in current_tables or table not in source_tables:
                continue
            src_cols = [r[1] for r in con.execute(f"PRAGMA incoming.table_info('{table}')")]
            dst_info = list(con.execute(f"PRAGMA main.table_info('{table}')"))
            dst_cols = [r[1] for r in dst_info]
            common = [c for c in src_cols if c in dst_cols]
            if not common:
                continue
            pk_cols = [r[1] for r in sorted(dst_info, key=lambda x: x[5]) if r[5]]
            if not pk_cols:
                missing.append(table)
                continue
            inserted[table] = 0
            skipped[table] = 0
            updated[table] = 0
            rows = con.execute(f"SELECT * FROM incoming.{table}").fetchall()
            for row in rows:
                values = {c: row[c] for c in common}
                # Rewrite known child pointers when an imported parent received a fresh local id.
                if table == "weekly_package_items" and values.get("package_id") in id_maps["weekly_packages"]:
                    values["package_id"] = id_maps["weekly_packages"][values["package_id"]]
                elif table in ("scheduled_message_log", "scheduled_message_items") and values.get("schedule_id") in id_maps["scheduled_messages"]:
                    values["schedule_id"] = id_maps["scheduled_messages"][values["schedule_id"]]
                elif table == "attendance_records" and values.get("session_id") in id_maps["attendance_sessions"]:
                    values["session_id"] = id_maps["attendance_sessions"][values["session_id"]]
                elif table == "submissions" and values.get("exam_id") in id_maps["exams"]:
                    values["exam_id"] = id_maps["exams"][values["exam_id"]]

                # Natural-key tables: keep the current row when the same key already exists.
                if pk_cols != ["id"]:
                    where = " AND ".join(f'"{c}" IS ?' for c in pk_cols)
                    keyvals = [values.get(c) for c in pk_cols]
                    exists = con.execute(f'SELECT * FROM main."{table}" WHERE {where} LIMIT 1', keyvals).fetchone()
                    if exists:
                        # Fill an empty setting from the backup, but never overwrite a non-empty current setting.
                        if table == "settings" and not str(exists["value"] or "").strip() and str(values.get("value") or "").strip():
                            con.execute("UPDATE main.settings SET value=? WHERE key=?", (values["value"], values["key"]))
                            updated[table] += 1
                        else:
                            skipped[table] += 1
                        continue
                else:
                    # A fresh local id prevents collisions between independently-created databases.
                    values.pop("id", None)

                cols_sql = ",".join(f'"{c}"' for c in values)
                marks = ",".join("?" for _ in values)
                try:
                    cur = con.execute(f'INSERT INTO main."{table}" ({cols_sql}) VALUES ({marks})', list(values.values()))
                    inserted[table] += 1
                    if pk_cols == ["id"]:
                        old_id = row["id"]
                        id_maps.setdefault(table, {})[old_id] = cur.lastrowid
                except sqlite3.IntegrityError:
                    skipped[table] += 1
            
        con.commit()
        return {"safety": str(safety), "inserted": inserted, "skipped": skipped, "updated": updated, "missing": missing}
    except Exception:
        con.rollback()
        # Keep the safety snapshot even if merge fails, for forensic recovery.
        raise
    finally:
        try:
            con.execute("DETACH DATABASE incoming")
        except Exception:
            pass
        con.close()


async def receive_merge_backup(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        context.user_data.pop("awaiting_merge", None)
        return
    doc = update.effective_message.document
    if not doc or not (doc.file_name or "").lower().endswith((".sqlite3", ".db")):
        return await update.effective_message.reply_text("أرسل ملف SQLite بامتداد .sqlite3 أو .db.")
    import tempfile
    from pathlib import Path
    target = Path(DB_PATH).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, name = tempfile.mkstemp(prefix="course_merge_source_", suffix=".sqlite3", dir=str(target.parent))
    os.close(fd)
    source_path = Path(name)
    try:
        tg_file = await doc.get_file()
        await tg_file.download_to_drive(custom_path=str(source_path))
        check = sqlite3.connect(str(source_path))
        try:
            integrity = check.execute("PRAGMA integrity_check").fetchone()[0]
            tables = _sqlite_table_names(check)
            counts = {t: check.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0]
                      for t in ("settings", "programs", "weekly_pdfs", "weekly_packages", "weekly_package_items", "students", "supervisors", "course_groups") if t in tables}
        finally:
            check.close()
        if integrity != "ok" or not {"settings", "programs"}.issubset(tables):
            source_path.unlink(missing_ok=True)
            return await update.effective_message.reply_text("❌ الملف غير سليم أو ليس نسخة بوت الدورة. لم تتغير البيانات.")
        context.user_data["merge_source_path"] = str(source_path)
        context.user_data["merge_source_name"] = doc.file_name or source_path.name
        context.user_data["awaiting_merge"] = False
        summary = "\n".join(f"• {k}: {v}" for k, v in counts.items()) or "• لم أجد جداول بيانات معروفة."
        await update.effective_message.reply_text(
            "🔎 فحص النسخة اكتمل. هذه أعداد السجلات الموجودة فيها:\n" + summary + "\n\n"
            "سيُحافظ الدمج على السجلات الحالية عند تعارض المفاتيح، ويضيف السجلات القديمة غير الموجودة. "
            "سيُنشئ نسخة أمان من قاعدة البيانات الحالية أولاً.\n"
            "إذا أردت المتابعة أرسل /mergeconfirm، أو /cancel للإلغاء."
        )
    except Exception as exc:
        source_path.unlink(missing_ok=True)
        logger.exception("فشل فحص نسخة الدمج")
        await update.effective_message.reply_text(f"تعذر فحص النسخة: {type(exc).__name__}. لم تتغير البيانات الحالية.")


async def merge_confirm_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    from pathlib import Path
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    source_path = context.user_data.get("merge_source_path")
    if not source_path or not Path(source_path).exists():
        context.user_data.pop("merge_source_path", None)
        return await update.effective_message.reply_text("لا توجد نسخة مفحوصة جاهزة للدمج. ابدأ بالأمر /merge.")
    try:
        result = _merge_sqlite_non_destructive(DB_PATH, source_path)
        lines = [f"• {t}: أضيف {n}، استُكملت قيم فارغة {result['updated'].get(t, 0)}، وتُرك دون استبدال {result['skipped'].get(t, 0)}" for t, n in result["inserted"].items()]
        details = "\n".join(lines) or "لم تُضف سجلات جديدة."
        await update.effective_message.reply_text(
            "✅ اكتمل الدمج غير الاستبدالي.\n" + details +
            "\n\n🛡 حُفظت نسخة أمان من قاعدة البيانات السابقة في ملف: " + Path(result["safety"]).name +
            "\nأعد تشغيل البوت من الاستضافة حتى تُحمّل جميع البيانات."
        )
        log_event("دمج نسخة احتياطية", "نجاح", context.user_data.get("merge_source_name", "SQLite backup"))
    except Exception as exc:
        logger.exception("فشل دمج النسخة الاحتياطية")
        await update.effective_message.reply_text(f"❌ لم يكتمل الدمج: {type(exc).__name__}. قاعدة البيانات الحالية لم تُستبدل، ونسخة الأمان محفوظة إن كان إنشاؤها قد اكتمل.")
    finally:
        Path(source_path).unlink(missing_ok=True)
        context.user_data.pop("merge_source_path", None)
        context.user_data.pop("merge_source_name", None)


async def restore_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        return await update.effective_message.reply_text("هذا الأمر للمدير فقط.")
    context.user_data["awaiting_restore"] = True
    await update.effective_message.reply_text(
        "⚠️ استعادة النسخة الكاملة تستبدل قاعدة البيانات الحالية، وتستخرج معها نسخة المرفقات.\n"
        "أرسل ملف course_full_backup_*.zip (المفضل)، أو ملف SQLite قديم .sqlite3/.db، أو /cancel للإلغاء."
    )

async def receive_restore_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id):
        context.user_data.pop("awaiting_restore", None)
        return
    doc = update.effective_message.document
    filename = (doc.file_name or '').lower() if doc else ''
    if not doc or not filename.endswith(('.zip', '.sqlite3', '.db')):
        return await update.effective_message.reply_text("الملف غير مقبول. أرسل ZIP احتياطياً كاملاً أو SQLite قديم.")
    import tempfile, zipfile, shutil
    from pathlib import Path
    target = Path(DB_PATH).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(prefix="course_restore_", suffix=".sqlite3", dir=str(target.parent))
    os.close(fd); temp_path = Path(temp_name)
    extract_root = Path(tempfile.mkdtemp(prefix='course_restore_files_', dir=str(target.parent)))
    attachments_dest = Path(os.getenv('BACKUP_ATTACHMENTS_DIR', str(target.parent / 'restored_attachments'))).resolve()
    try:
        tg_file = await doc.get_file()
        uploaded = extract_root / (doc.file_name or 'backup.upload')
        await tg_file.download_to_drive(custom_path=str(uploaded))
        restored_attachment_count = 0
        if filename.endswith('.zip'):
            with zipfile.ZipFile(uploaded, 'r') as zf:
                bad = zf.testzip()
                if bad: raise ValueError(f'ملف ZIP تالف عند {bad}')
                names = set(zf.namelist())
                db_member = 'database/course_organizer.sqlite3'
                if db_member not in names or 'backup_manifest.json' not in names:
                    raise ValueError('هذا ليس ملف النسخة الاحتياطية الكاملة المعتمد')
                # Extract only expected attachment paths; reject traversal and unexpected paths.
                zf.extract(db_member, extract_root)
                shutil.copyfile(extract_root / db_member, temp_path)
                for member in names:
                    if member.startswith('attachments/') and not member.endswith('/'):
                        rel = Path(member)
                        if len(rel.parts) != 2 or rel.parts[0] != 'attachments' or '..' in rel.parts:
                            raise ValueError('مسار مرفق غير آمن داخل النسخة')
                        zf.extract(member, extract_root)
                        restored_attachment_count += 1
        else:
            shutil.copyfile(uploaded, temp_path)
        check = sqlite3.connect(str(temp_path))
        try:
            integrity = check.execute("PRAGMA integrity_check").fetchone()[0]
            tables = {r[0] for r in check.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        finally: check.close()
        if integrity != "ok" or not {"settings", "programs"}.issubset(tables):
            return await update.effective_message.reply_text("❌ النسخة غير سليمة أو لا تخص قاعدة بيانات بوت الدورة. لم يتم تغيير البيانات الحالية.")
        # Preserve current DB before replacement.
        if target.exists():
            safety = target.with_name(target.name + ".pre_restore_" + _now().strftime("%Y%m%d_%H%M%S"))
            src = sqlite3.connect(str(target)); dst = sqlite3.connect(str(safety))
            try: src.backup(dst)
            finally: dst.close(); src.close()
        # Keep extracted binary attachments separately, without overwriting an existing folder.
        if restored_attachment_count:
            if attachments_dest.exists():
                attachments_dest = attachments_dest.with_name(attachments_dest.name + '_' + _now().strftime('%Y%m%d_%H%M%S'))
            shutil.copytree(extract_root / 'attachments', attachments_dest, dirs_exist_ok=False)
        os.replace(str(temp_path), str(target))
        context.user_data.pop("awaiting_restore", None)
        log_event("استعادة نسخة احتياطية", "نجاح", f"{doc.file_name}; attachments={restored_attachment_count}")
        await update.effective_message.reply_text(
            "✅ تمت استعادة قاعدة البيانات." +
            (f"\n📎 استُخرج {restored_attachment_count} مرفقاً إلى: {attachments_dest}" if restored_attachment_count else "\nهذه نسخة SQLite قديمة ولا تحتوي ملفات المرفقات.") +
            "\nأعد تشغيل خدمة البوت من منصة الاستضافة. ملاحظة: المرفقات المستخرجة محفوظة كملفات فعلية؛ وتبقى معرّفات Telegram داخل قاعدة البيانات كما كانت."
        )
    except Exception as exc:
        logger.exception("فشلت استعادة النسخة الاحتياطية")
        await update.effective_message.reply_text(f"❌ تعذرت الاستعادة ولم يكتمل تبديل قاعدة البيانات: {type(exc).__name__}: {str(exc)[:350]}")
    finally:
        if temp_path.exists(): temp_path.unlink(missing_ok=True)
        shutil.rmtree(extract_root, ignore_errors=True)
        context.user_data.pop("awaiting_restore", None)

async def student_report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """تقرير متابعة فردي لا يكشف درجات التصحيح أو ملاحظات المراجع."""
    uid = update.effective_user.id
    if not (is_admin(uid) or has_role(uid, "registration") or has_role(uid, "supervision")):
        return await update.effective_message.reply_text("ليست لديك صلاحية عرض تقارير الطلاب.")
    if len(context.args) != 1 or not context.args[0].isdigit():
        return await update.effective_message.reply_text("الصيغة: /student_report TELEGRAM_ID")
    student_id = int(context.args[0])
    with db() as con:
        student = con.execute("SELECT telegram_id,full_name,registration_status,active FROM students WHERE telegram_id=?", (student_id,)).fetchone()
        if not student:
            return await update.effective_message.reply_text("لم يُعثر على هذا الطالب.")
        group = con.execute("SELECT group_no FROM student_groups WHERE student_id=?", (student_id,)).fetchone()
        supervisor = con.execute("SELECT v.full_name FROM student_supervisors m LEFT JOIN supervisors v ON v.telegram_id=m.supervisor_id WHERE m.student_id=?", (student_id,)).fetchone()
        attendance = con.execute("""SELECT COUNT(DISTINCT a.session_id),
            SUM(CASE WHEN a.left_at IS NOT NULL THEN 1 ELSE 0 END)
            FROM attendance_records a WHERE a.student_id=?""", (student_id,)).fetchone()
        submissions = con.execute("SELECT COUNT(*),SUM(CASE WHEN late=1 THEN 1 ELSE 0 END),COALESCE(SUM(late_minutes),0),COALESCE(SUM(penalty_points),0) FROM submissions WHERE student_id=?", (student_id,)).fetchone()
        exams = con.execute("SELECT COUNT(*) FROM exams WHERE active=1").fetchone()[0]
        submitted_exam_ids = {r[0] for r in con.execute("SELECT exam_id FROM submissions WHERE student_id=?", (student_id,)).fetchall()}
        active_exam_rows = con.execute("SELECT id,title,deadline FROM exams WHERE active=1 ORDER BY deadline").fetchall()
    missing = [r['title'] for r in active_exam_rows if r['id'] not in submitted_exam_ids]
    text = ("🪪 تقرير متابعة الطالب\n\n"
        f"الاسم: {student['full_name']}\nالمعرّف: {student_id}\n"
        f"حالة التسجيل: {student['registration_status']}\nالحساب: {'نشط' if student['active'] else 'موقوف'}\n"
        f"المجموعة: {group['group_no'] if group else 'غير موزع'}\n"
        f"المشرف: {supervisor['full_name'] if supervisor and supervisor['full_name'] else 'غير معين'}\n\n"
        f"الحضور المسجل: {attendance[0] or 0} جلسة\n"
        f"إجمالي التسليمات: {submissions[0] or 0}\nالتسليمات المتأخرة: {submissions[1] or 0}\n"
        f"دقائق التأخير: {submissions[2] or 0}\nمجموع خصومات التأخير: {submissions[3] or 0:g}\n"
        f"الاختبارات النشطة التي لم يسلمها: {len(missing)}")
    if missing:
        text += "\n\nالاختبارات غير المسلمة:\n" + "\n".join("• " + title for title in missing[:15])
    text += "\n\nملاحظة: لا يتضمن هذا التقرير درجات التصحيح أو ملاحظات المراجعين حفاظاً على سريتها."
    await update.effective_message.reply_text(text[:3900])


async def list_students(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_admin(update.effective_user.id): return
    with db() as con:
        count=con.execute("SELECT COUNT(*) FROM students WHERE active=1").fetchone()[0]
        sup=con.execute("SELECT COUNT(*) FROM supervisors WHERE active=1").fetchone()[0]
        unassigned=con.execute("SELECT COUNT(*) FROM students s LEFT JOIN student_supervisors m ON m.student_id=s.telegram_id WHERE s.active=1 AND m.student_id IS NULL").fetchone()[0]
    await update.effective_message.reply_text(f"الطلاب المسجلون: {count}\nالمشرفون: {sup}\nطلاب دون مشرف: {unassigned}\nللتقرير المفصل استخدم /report")


def main():
    if not BOT_TOKEN:
        raise RuntimeError("يرجى ضبط متغير البيئة BOT_TOKEN.")
    if not ADMIN_IDS:
        raise RuntimeError("يرجى ضبط ADMIN_IDS بمعرّف حساب المدير الرقمي.")
    init_db()
    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .post_init(post_init)
        .post_shutdown(post_shutdown)
        .build()
    )

    program_conversation = ConversationHandler(
        entry_points=[
            CommandHandler("program", program_start),
            CallbackQueryHandler(program_start, pattern=r"^admin_program$"),
        ],
        states={
            WAITING_FOR_PROGRAM: [
                CallbackQueryHandler(choose_week, pattern=r"^(week_\d+|program_cancel)$"),
                MessageHandler(filters.TEXT & ~filters.COMMAND, save_program),
            ]
        },
        fallbacks=[CommandHandler("cancel", cancel_program)],
        allow_reentry=True,
    )

    announcement_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_announcement, pattern=r"^admin_announce$")],
        states={
            WAITING_FOR_ANNOUNCEMENT: [
                MessageHandler(filters.ALL & ~filters.COMMAND, save_announcement),
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel_program)],
        allow_reentry=True,
    )

    course_info_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_course_info_edit, pattern=r"^admin_course_info$")],
        states={
            WAITING_FOR_COURSE_SECTION: [
                CallbackQueryHandler(choose_course_section, pattern=r"^(course_edit:[a-z_]+|course_edit_cancel)$")
            ],
            WAITING_FOR_COURSE_CONTENT: [
                MessageHandler(filters.ALL & ~filters.COMMAND, save_course_section)
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel_course_edit)],
        allow_reentry=True,
    )

    course_plan_pdf_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_course_plan_pdf_upload, pattern=r"^course_plan_pdf_upload$")],
        states={WAITING_FOR_COURSE_PLAN_PDF: [MessageHandler(filters.ALL & ~filters.COMMAND, receive_course_plan_pdf)]},
        fallbacks=[CommandHandler("cancel", cancel_course_plan_pdf_upload)],
        allow_reentry=True,
    )

    topic_send_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_topic_message, pattern=r"^admin_topics_send$")],
        states={
            WAITING_FOR_TOPIC_CHOICE: [
                CallbackQueryHandler(choose_send_topic, pattern=r"^(admin_topic:[a-z_]+|admin_topic_cancel)$")
            ],
            WAITING_FOR_TOPIC_MESSAGE: [
                MessageHandler(filters.ALL & ~filters.COMMAND, preview_topic_message)
            ],
            WAITING_FOR_TOPIC_CONFIRM: [
                CallbackQueryHandler(confirm_topic_message, pattern=r"^admin_topic_(confirm|rewrite|cancel)$"),
                MessageHandler(filters.ALL & ~filters.COMMAND, preview_topic_message),
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel_topic_message)],
        allow_reentry=True,
    )

    schedule_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_schedule_message, pattern=r"^admin_schedule_add$")],
        states={
            WAITING_FOR_SCHEDULE_TOPIC: [CallbackQueryHandler(choose_schedule_topic, pattern=r"^(schedule_topic:[a-z_]+|schedule_cancel)$")],
            WAITING_FOR_SCHEDULE_BODY: [MessageHandler(filters.ALL & ~filters.COMMAND, receive_schedule_body)],
            WAITING_FOR_SCHEDULE_DATETIME: [MessageHandler(filters.TEXT & ~filters.COMMAND, receive_schedule_datetime)],
            WAITING_FOR_SCHEDULE_REPEAT: [CallbackQueryHandler(choose_schedule_repeat, pattern=r"^schedule_repeat:(once|daily|weekly)$|^schedule_cancel$")],
        },
        fallbacks=[CommandHandler("cancel", cancel_schedule)],
        allow_reentry=True,
    )

    weekly_pdf_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_weekly_pdf, pattern=r"^admin_weekly_pdf$")],
        states={
            WAITING_FOR_PDF_WEEK: [CallbackQueryHandler(choose_pdf_week, pattern=r"^(pdf_week:\d+|pdf_cancel)$")],
            WAITING_FOR_PDF_DOCUMENT: [MessageHandler(filters.ALL & ~filters.COMMAND, receive_weekly_pdf)],
        }, fallbacks=[CommandHandler("cancel", cancel_weekly_pdf)], allow_reentry=True
    )
    weekly_publish_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(begin_weekly_publish_schedule, pattern=r"^admin_weekly_schedule$")],
        states={
            WAITING_WEEKLY_PUBLISH_DAY: [CallbackQueryHandler(choose_weekly_publish_day, pattern=r"^(weekly_publish_day:(sat|sun|mon|tue|wed|thu|fri)|weekly_publish_cancel)$")],
            WAITING_WEEKLY_PUBLISH_TIME: [MessageHandler(filters.TEXT & ~filters.COMMAND, save_weekly_publish_time)],
        }, fallbacks=[CommandHandler("cancel", cancel_weekly_publish_schedule)], allow_reentry=True
    )
    weekly_package_conversation = ConversationHandler(
        entry_points=[
            CommandHandler("program", begin_weekly_package),
            MessageHandler(filters.Regex(r"^📝 البرنامج الأسبوعي \(نصوص وصور وPDF\)$"), begin_weekly_package),
            CallbackQueryHandler(begin_weekly_package, pattern=r"^(admin_program|admin_weekly_package)$"),
            # Accept week buttons from older versions even if their conversation state expired.
            CallbackQueryHandler(choose_weekly_package, pattern=r"^(package_week:\d+|week_\d+|package_cancel|program_cancel)$"),
        ],
        states={
            WAITING_FOR_WEEKLY_PACKAGE_WEEK: [CallbackQueryHandler(choose_weekly_package, pattern=r"^(package_week:\d+|week_\d+|package_cancel|program_cancel)$")],
            WAITING_FOR_WEEKLY_PACKAGE_ITEMS: [MessageHandler(filters.ALL & ~filters.COMMAND, receive_weekly_package_item)],
        },
        fallbacks=[CommandHandler("cancel", cancel_weekly_package)], allow_reentry=True,
    )

    registration_message_handler = MessageHandler(filters.CONTACT | (filters.TEXT & ~filters.COMMAND), registration_collect_with_draft)
    registration_conversation = ConversationHandler(
        entry_points=[CommandHandler("register", registration_start),
                      MessageHandler(filters.Regex(r"^(التسجيل|📝 التسجيل في الدورة)$"), registration_start)],
        states={
            REG_PHONE: [registration_message_handler], REG_FIRST_NAME: [registration_message_handler],
            REG_LAST_NAME: [registration_message_handler], REG_NATIONALITY: [registration_message_handler],
            REG_RESIDENCE: [registration_message_handler], REG_RESIDENCE_CITY: [registration_message_handler], REG_BIRTHPLACE: [registration_message_handler],
            REG_AGE: [registration_message_handler], REG_STUDY_LEVEL: [registration_message_handler],
            REG_FARAID_LEVEL: [registration_message_handler], REG_PRIOR_STUDY: [registration_message_handler],
            REG_PRIOR_COURSES: [registration_message_handler], REG_ACADEMIC_NUMBER: [registration_message_handler],
            REG_SUPERVISOR_NAME: [registration_message_handler], REG_SUPERVISOR_NAME_TEXT: [registration_message_handler],
            REG_FATHER_NAME: [registration_message_handler], REG_BIRTH_YEAR: [MessageHandler(filters.StatusUpdate.WEB_APP_DATA | (filters.TEXT & ~filters.COMMAND), registration_collect_with_draft)],
            REG_MOTHER_TONGUE: [registration_message_handler], REG_OTHER_LANGUAGES: [registration_message_handler],
            REG_OCCUPATION: [registration_message_handler], REG_DECLARATION: [registration_message_handler],
            REG_GENDER: [registration_message_handler], REG_TITLE: [registration_message_handler],
            REG_EDUCATION_STAGE: [registration_message_handler], REG_REVIEW: [registration_message_handler],
            REG_CERTIFICATE: [MessageHandler(filters.PHOTO | filters.Document.ALL | (filters.TEXT & ~filters.COMMAND), registration_collect_with_draft)],
        },
        fallbacks=[CommandHandler("cancel", cancel_registration)], allow_reentry=True,
        name="student_registration", persistent=False,
    )
    supervisor_registration_conversation = ConversationHandler(
        entry_points=[CommandHandler("registersupervisor", supervisor_registration_start),
                      MessageHandler(filters.Regex(r"^👥 تسجيل المشرف$"), supervisor_registration_start)],
        states={
            SUP_REG_PHONE: [MessageHandler(filters.CONTACT | (filters.TEXT & ~filters.COMMAND), supervisor_registration_collect_with_draft)],
            SUP_REG_GENDER: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_TITLE: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_NATIONALITY: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_RESIDENCE_COUNTRY: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_RESIDENCE_CITY: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_SPECIALIZATION: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_ACADEMIC: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_FARAID: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_DUTY: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_COMMITTEE: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
            SUP_REG_EXPERIENCE: [MessageHandler(filters.TEXT & ~filters.COMMAND, supervisor_registration_collect_with_draft)],
        },
        fallbacks=[CommandHandler("cancel", cancel_supervisor_registration)], allow_reentry=True,
        name="supervisor_registration", persistent=False,
    )

    edit_schedule_conversation = ConversationHandler(
        entry_points=[CallbackQueryHandler(schedules_callback, pattern=r"^schedule_edit:\d+$")],
        states={
            WAITING_FOR_EDIT_BODY: [MessageHandler(filters.ALL & ~filters.COMMAND, receive_edit_schedule_body)],
            WAITING_FOR_EDIT_DATETIME: [MessageHandler(filters.TEXT & ~filters.COMMAND, receive_edit_schedule_datetime)],
            WAITING_FOR_EDIT_TOPIC: [CallbackQueryHandler(receive_edit_schedule_topic, pattern=r"^edit_topic:[a-z_]+$")],
        }, fallbacks=[CommandHandler("cancel", cancel_schedule)], allow_reentry=True
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("about", show_course_about))
    app.add_handler(CallbackQueryHandler(course_callback, pattern=r"^course:"))
    app.add_handler(CallbackQueryHandler(schedule_callback, pattern=r"^schedule:"))
    app.add_handler(CallbackQueryHandler(manual_pdf_callback, pattern=r"^(admin_send_pdf|manual_pdf_week:\d+|manual_pdf_cancel)$"))
    app.add_handler(CommandHandler("panel", menu_admin_panel))
    app.add_handler(topic_send_conversation)
    app.add_handler(weekly_publish_conversation)
    app.add_handler(weekly_package_conversation)
    app.add_handler(CallbackQueryHandler(weekly_archive_callback, pattern=r"^(admin_weekly_archive|weekly_archive_back|weekly_archive_week:\d+|weekly_archive_send:\d+:\d+)$"))
    app.add_handler(CallbackQueryHandler(begin_manual_weekly_send, pattern=r"^admin_weekly_send$"))
    app.add_handler(CallbackQueryHandler(manual_weekly_send_callback, pattern=r"^(weekly_send_week:\d+|weekly_send_cancel)$"))
    app.add_handler(registration_conversation)
    app.add_handler(supervisor_registration_conversation)
    student_request_conversation = ConversationHandler(
        entry_points=[CommandHandler("excuse", request_start), CommandHandler("appeal", request_start)],
        states={REQUEST_DETAILS: [MessageHandler(filters.TEXT & ~filters.COMMAND, request_collect)]},
        fallbacks=[CommandHandler("cancel", cancel_student_request)], allow_reentry=True
    )
    app.add_handler(student_request_conversation)
    app.add_handler(CommandHandler("myfile", student_portal))
    app.add_handler(CommandHandler("requests", requests_admin))
    app.add_handler(CommandHandler("deciderequest", decide_request))
    app.add_handler(CommandHandler("progress", add_progress))
    app.add_handler(schedule_conversation)
    app.add_handler(weekly_pdf_conversation)
    app.add_handler(edit_schedule_conversation)
    app.add_handler(CallbackQueryHandler(schedules_callback, pattern=r"^(admin_schedules|schedule_delete:\d+|schedule_toggle:\d+|admin_schedule_back)$"))
    app.add_handler(announcement_conversation)
    app.add_handler(course_info_conversation)
    app.add_handler(course_plan_pdf_conversation)
    app.add_handler(CommandHandler("setgroup", setgroup))
    app.add_handler(CommandHandler("settopic", settopic))
    app.add_handler(CommandHandler("topics", topics_status))
    app.add_handler(CommandHandler("sendlecture", make_topic_sender("lectures", "المحاضرات والدروس")))
    app.add_handler(CommandHandler("sendexam", make_topic_sender("exams", "الاختبارات")))
    app.add_handler(CommandHandler("sendsolution", make_topic_sender("solutions", "تسليم الحلول")))
    app.add_handler(CommandHandler("sendmotivation", make_topic_sender("motivation", "الرسائل التحفيزية")))
    app.add_handler(CommandHandler("sendinfo", make_topic_sender("general", "العامة")))
    app.add_handler(CommandHandler("senddiscussion", make_topic_sender("discussions", "الاستفسارات والنقاشات")))
    app.add_handler(CommandHandler("sendannouncement", make_topic_sender("announcements", "الإعلانات والتنبيهات")))
    app.add_handler(CommandHandler("setstart", setstart))
    app.add_handler(CallbackQueryHandler(
        admin_management_callback,
        pattern=r"^(admin_manage_students|admin_manage_supervisors|admin_manage_distribution|admin_manage_back|admin_excel_import|approve_student:\d+|approve_supervisor:\d+|deactivate_student:\d+|deactivate_supervisor:\d+|student_card:\d+|supervisor_card:\d+)$"
    ))
    app.add_handler(CallbackQueryHandler(
        admin_panel_callback,
        pattern=r"^(admin_status|admin_audit|admin_dashboard|admin_registration_dashboard|admin_group_help|admin_start_help|admin_close|admin_students_help|admin_exam_attendance_help|admin_backup_help|admin_manage_students|admin_manage_supervisors|admin_manage_distribution|admin_manage_back|admin_excel_import|approve_student:\d+|approve_supervisor:\d+|deactivate_student:\d+|deactivate_supervisor:\d+|student_card:\d+|supervisor_card:\d+)$"
    ))
    app.add_handler(CommandHandler("cancel", cancel_restore_or_exam))
    app.add_handler(CommandHandler("staffpanel", staff_panel))
    app.add_handler(CommandHandler("grantrole", grant_role))
    app.add_handler(CommandHandler("revokerole", revoke_role))
    app.add_handler(CommandHandler("addsupervisor", add_supervisor))
    app.add_handler(CommandHandler("setsupervisorinfo", set_supervisor_info))
    app.add_handler(CommandHandler("assign", assign_student))
    app.add_handler(CommandHandler("addgroup", create_group))
    app.add_handler(CommandHandler("groupstaff", set_group_staff))
    app.add_handler(CommandHandler("assigngroup", assign_group))
    app.add_handler(CommandHandler("grade", grade_submission))
    app.add_handler(CommandHandler("lecture_add", lecture_add))
    app.add_handler(CommandHandler("lectures", lectures_list))
    app.add_handler(CommandHandler("lecture_delete", lecture_delete))
    app.add_handler(CommandHandler("question_add", question_add))
    app.add_handler(CommandHandler("question_list", question_list))
    app.add_handler(CommandHandler("question_quiz", question_quiz))
    app.add_handler(CommandHandler("question_delete", question_delete))
    app.add_handler(CommandHandler("certificate_issue", certificate_issue))
    app.add_handler(CommandHandler("certificate_verify", certificate_verify))
    app.add_handler(CommandHandler("certificate_revoke", certificate_revoke))
    app.add_handler(CommandHandler("license_add", license_add))
    app.add_handler(CommandHandler("licenses", licenses_list))
    app.add_handler(CommandHandler("certificate_rules", certificate_rules))
    app.add_handler(CommandHandler("certificate_eligible", certificate_check_eligibility))
    app.add_handler(CommandHandler("certificate_auto_issue", certificate_auto_issue))
    app.add_handler(CommandHandler("certificate_pdf", certificate_pdf))
    app.add_handler(CommandHandler("attendance_start", attendance_start))
    app.add_handler(CommandHandler("attendance_end", attendance_end))
    app.add_handler(CommandHandler("present", attendance_present))
    app.add_handler(CommandHandler("leave", attendance_leave))
    app.add_handler(CommandHandler("newexam", new_exam))
    app.add_handler(CommandHandler("submit", submit_command))
    app.add_handler(MessageHandler(filters.Document.ALL, receive_exam_pdf))
    app.add_handler(CommandHandler("report", export_report))
    app.add_handler(CommandHandler("exportstudents", export_students_excel))
    app.add_handler(CommandHandler("exportsupervisors", export_supervisors_excel))
    app.add_handler(CommandHandler("syncregistrations", sync_all_registrations))
    app.add_handler(CommandHandler("googlestatus", google_services_status))
    app.add_handler(CommandHandler("registrationdashboard", registration_dashboard))
    app.add_handler(CommandHandler("findstudent", find_student))
    app.add_handler(CommandHandler("certificatestatus", certificate_review_status))
    app.add_handler(CommandHandler("getcertificate", get_student_certificate))
    app.add_handler(CommandHandler("retrycertificates", retry_certificate_drive_uploads))
    app.add_handler(CommandHandler("importexcel", begin_excel_import))
    app.add_handler(CommandHandler("importconfirm", confirm_excel_import))
    app.add_handler(CommandHandler("exceltemplate", excel_template))
    app.add_handler(CommandHandler("backup", backup_database))
    app.add_handler(CommandHandler("restore", restore_command))
    app.add_handler(CommandHandler("merge", merge_backup_command))
    app.add_handler(CommandHandler("mergeconfirm", merge_confirm_command))
    app.add_handler(CommandHandler("students", list_students))
    app.add_handler(CommandHandler("student_report", student_report))
    app.add_handler(CommandHandler("supervisor_report", supervisor_report))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, menu_text_router))
    app.add_handler(CommandHandler("showprogram", showprogram))
    app.add_handler(CommandHandler("sendprogram", sendprogram))
    app.add_handler(CommandHandler("sendnow", sendnow))
    app.add_handler(CommandHandler("status", status))
    app.add_handler(CommandHandler("help", help_command))

    logger.info("البوت يعمل الآن.")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
