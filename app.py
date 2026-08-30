# V5.21.11 — QUY ƯỚC HIỂN THỊ PHẦN II CHO HỌC SINH
# - Phần II trên màn hình làm bài: a), b), c), d).
# - option_key trong DB vẫn giữ A/B/C/D để tương thích chấm điểm.
# - Đây chỉ là thay đổi nhãn hiển thị, không thay đáp án hay scoring.
# ============================================================

import os, re, json, uuid, random, sqlite3, zipfile, shutil, subprocess, tempfile, copy
from pathlib import Path
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, jsonify, abort, send_from_directory, send_file
from werkzeug.utils import secure_filename
from werkzeug.middleware.proxy_fix import ProxyFix

# ============================================================
# V5.21.0 — Mammoth chỉ là lớp HTML preview cho DOCX.
# MathType OLE không được Mammoth chuyển trực tiếp thành LaTeX.
# Vì vậy hệ thống vẫn giữ parser Word/PDF cũ để thi online và chấm điểm.
# ============================================================
try:
    import mammoth
    MAMMOTH_AVAILABLE = True
except Exception:
    mammoth = None
    MAMMOTH_AVAILABLE = False

from werkzeug.security import generate_password_hash, check_password_hash
from lxml import etree
from PIL import Image, ImageChops
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE = Path(__file__).resolve().parent

# ============================================================
# V5.23.1 — FREE TEST MODE
# Render Free không có Persistent Disk.
# DATA_DIR để trống, dữ liệu runtime có thể mất sau restart/redeploy.
# Chỉ dùng để kiểm thử Internet, không dùng cho kỳ thi thật.
# ============================================================
# V5.23.0 — STORAGE LOCAL / INTERNET
# ------------------------------------------------------------
# Local: không đặt DATA_DIR -> giữ cấu trúc cũ.
# Render: DATA_DIR=/var/data -> DB và file động nằm trên disk.
# ============================================================
DATA_DIR_ENV = (os.environ.get("DATA_DIR") or "").strip()
PRODUCTION = (os.environ.get("APP_ENV") or "").lower() == "production"

if DATA_DIR_ENV:
    DATA_ROOT = Path(DATA_DIR_ENV).expanduser().resolve()
    INSTANCE_DIR = DATA_ROOT / "instance"
    UPLOAD_DIR = DATA_ROOT / "uploads"
    MEDIA_DIR = DATA_ROOT / "question_media"
    NEWS_MEDIA_DIR = DATA_ROOT / "news_media"
    DOCUMENT_DIR = DATA_ROOT / "documents"
else:
    DATA_ROOT = BASE
    INSTANCE_DIR = BASE / "instance"
    UPLOAD_DIR = BASE / "uploads"
    MEDIA_DIR = BASE / "static" / "question_media"
    NEWS_MEDIA_DIR = BASE / "static" / "news_media"
    DOCUMENT_DIR = BASE / "static" / "documents"

DB = INSTANCE_DIR / "database.db"
ROSTER_PATH = INSTANCE_DIR / "roster.xlsx"
DOCUMENT_PREVIEW_DIR = INSTANCE_DIR / "document_previews"
AI_MATRIX_DIR = INSTANCE_DIR / "ai_matrices"
SHUFFLE_PREVIEW_DIR = INSTANCE_DIR / "shuffle_previews"

for _dir in (
    INSTANCE_DIR,
    UPLOAD_DIR,
    MEDIA_DIR,
    NEWS_MEDIA_DIR,
    DOCUMENT_DIR,
    DOCUMENT_PREVIEW_DIR,
    AI_MATRIX_DIR,
    SHUFFLE_PREVIEW_DIR,
):
    _dir.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)

# Render hoạt động sau reverse proxy HTTPS.
app.wsgi_app = ProxyFix(
    app.wsgi_app,
    x_for=1,
    x_proto=1,
    x_host=1,
    x_port=1
)

_secret = os.environ.get("SECRET_KEY")
if PRODUCTION and not _secret:
    raise RuntimeError(
        "Production yêu cầu SECRET_KEY trong Environment Variables."
    )

app.secret_key = _secret or "local-development-only-change-me"

app.config.update(
    MAX_CONTENT_LENGTH=50 * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=PRODUCTION,
    PREFERRED_URL_SCHEME="https" if PRODUCTION else "http",
)

ALLOWED = {"docx", "pdf"}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
V_NS = "urn:schemas-microsoft-com:vml"
O_NS = "urn:schemas-microsoft-com:office:office"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def db():
    """
    V5.23.0 — SQLite production:
    timeout + WAL + busy_timeout để giảm lỗi database locked.
    """
    c = sqlite3.connect(DB, timeout=30)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    c.execute("PRAGMA busy_timeout=30000")
    try:
        c.execute("PRAGMA journal_mode=WAL")
        c.execute("PRAGMA synchronous=NORMAL")
    except sqlite3.OperationalError:
        pass
    return c


def init_db():
    with db() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('teacher','student')),
            full_name TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS exams(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            source_file TEXT,
            question_count INTEGER DEFAULT 0,
            published INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS questions(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_id INTEGER NOT NULL REFERENCES exams(id) ON DELETE CASCADE,
            original_order INTEGER NOT NULL,
            section_order INTEGER NOT NULL DEFAULT 1,
            blocks_json TEXT NOT NULL DEFAULT '[]',
            image_url TEXT,
            correct_option TEXT,
            UNIQUE(exam_id, original_order)
        );
        CREATE TABLE IF NOT EXISTS options(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            question_id INTEGER NOT NULL REFERENCES questions(id) ON DELETE CASCADE,
            option_key TEXT NOT NULL,
            blocks_json TEXT NOT NULL DEFAULT '[]',
            image_url TEXT,
            UNIQUE(question_id, option_key)
        );
        CREATE TABLE IF NOT EXISTS student_exams(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_id INTEGER NOT NULL REFERENCES exams(id) ON DELETE CASCADE,
            student_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
            question_order_json TEXT NOT NULL,
            option_map_json TEXT NOT NULL,
            started_at TEXT DEFAULT CURRENT_TIMESTAMP,
            submitted_at TEXT,
            score REAL
        );
        CREATE TABLE IF NOT EXISTS student_answers(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_exam_id INTEGER NOT NULL REFERENCES student_exams(id) ON DELETE CASCADE,
            question_id INTEGER NOT NULL REFERENCES questions(id) ON DELETE CASCADE,
            selected_original_key TEXT,
            is_correct INTEGER,
            UNIQUE(student_exam_id, question_id)
        );
        CREATE TABLE IF NOT EXISTS anti_cheat_logs(id INTEGER PRIMARY KEY AUTOINCREMENT, student_exam_id INTEGER NOT NULL, event_type TEXT, details TEXT, created_at TEXT DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS exam_settings(id INTEGER PRIMARY KEY AUTOINCREMENT, exam_id INTEGER UNIQUE NOT NULL, answer_key_json TEXT DEFAULT '{}');
        """)
        # Robust migration for databases created by V1/V2/V3.
        # Older databases may contain NOT NULL stem_json/content_json columns.
        # Newer code uses blocks_json, so we keep both columns synchronized.
        cols = {r[1] for r in c.execute("PRAGMA table_info(questions)").fetchall()}
        if "stem_json" not in cols:
            c.execute("ALTER TABLE questions ADD COLUMN stem_json TEXT NOT NULL DEFAULT '[]'")
            cols.add("stem_json")
        if "blocks_json" not in cols:
            c.execute("ALTER TABLE questions ADD COLUMN blocks_json TEXT NOT NULL DEFAULT '[]'")
            cols.add("blocks_json")
        if "stem_json" in cols and "blocks_json" in cols:
            c.execute("UPDATE questions SET blocks_json=stem_json WHERE (blocks_json IS NULL OR blocks_json='' OR blocks_json='[]') AND stem_json IS NOT NULL AND stem_json!='[]'")
            c.execute("UPDATE questions SET stem_json=blocks_json WHERE (stem_json IS NULL OR stem_json='') AND blocks_json IS NOT NULL")

        ocols = {r[1] for r in c.execute("PRAGMA table_info(options)").fetchall()}
        if "content_json" not in ocols:
            c.execute("ALTER TABLE options ADD COLUMN content_json TEXT NOT NULL DEFAULT '[]'")
            ocols.add("content_json")
        if "blocks_json" not in ocols:
            c.execute("ALTER TABLE options ADD COLUMN blocks_json TEXT NOT NULL DEFAULT '[]'")
            ocols.add("blocks_json")
        if "content_json" in ocols and "blocks_json" in ocols:
            c.execute("UPDATE options SET blocks_json=content_json WHERE (blocks_json IS NULL OR blocks_json='' OR blocks_json='[]') AND content_json IS NOT NULL AND content_json!='[]'")
            c.execute("UPDATE options SET content_json=blocks_json WHERE (content_json IS NULL OR content_json='') AND blocks_json IS NOT NULL")
        # Section-local numbering: every section starts at Câu 1.
        qcols = {r[1] for r in c.execute("PRAGMA table_info(questions)").fetchall()}
        if "section_order" not in qcols:
            c.execute("ALTER TABLE questions ADD COLUMN section_order INTEGER NOT NULL DEFAULT 1")
            # Backfill legacy rows by their old source order within each section.
            for sec in (1,2,3,4):
                rows = c.execute("SELECT id FROM questions WHERE section=? ORDER BY original_order,id", (sec,)).fetchall()
                for idx, row in enumerate(rows, 1):
                    c.execute("UPDATE questions SET section_order=? WHERE id=?", (idx, row[0]))

        for table, col, spec in [
            ('users','student_code','TEXT'),('users','class_name','TEXT'),('users','excel_row','INTEGER'),
            ('exams','part2_scoring_mode','INTEGER DEFAULT 1'),('exams','duration_minutes','INTEGER DEFAULT 90'),('exams','part1_points','REAL DEFAULT 2.5'),('exams','part2_points','REAL DEFAULT 2.5'),('exams','part3_points','REAL DEFAULT 2.5'),('exams','part4_points','REAL DEFAULT 2.5'),('exams','p2_item_a','REAL DEFAULT 0.625'),('exams','p2_item_b','REAL DEFAULT 0.625'),('exams','p2_item_c','REAL DEFAULT 0.625'),('exams','p2_item_d','REAL DEFAULT 0.625'),('exams','anti_cheat','INTEGER DEFAULT 1'),('exams','max_violations','INTEGER DEFAULT 3'),
            ('questions','section','INTEGER DEFAULT 1'),('questions','qtype',"TEXT DEFAULT 'mcq'"),('questions','short_answer','TEXT'),('questions','tf_answers_json',"TEXT DEFAULT '[]'"),('questions','manual_score','REAL'),('questions','points','REAL DEFAULT 0'),
            ('options','correct_tf','INTEGER'),('student_exams','violations','INTEGER DEFAULT 0'),('student_answers','answer_json','TEXT'),('student_answers','score','REAL DEFAULT 0')]:
            cols={r[1] for r in c.execute(f'PRAGMA table_info({table})').fetchall()}
            if col not in cols: c.execute(f'ALTER TABLE {table} ADD COLUMN {col} {spec}')


        # ============================================================

        # ============================================================
        # V5.21.2 — TRẠNG THÁI KIỂM TRA BẢN NHÁP NGÂN HÀNG ĐỀ
        # Lưu trong DB để không phụ thuộc session/cookie.
        # ============================================================
        try:
            c.execute(
                "ALTER TABLE exams ADD COLUMN draft_checked INTEGER DEFAULT 0"
            )
        except sqlite3.OperationalError:
            pass

        # V5.13.0 — KHỐI TÀI KHOẢN ĐĂNG KÝ + QUẢN TRỊ
        # Chỉ BỔ SUNG cột/bảng mới, không thay đổi các chức năng V5.12.6.
        # ============================================================
        user_cols = {r[1] for r in c.execute("PRAGMA table_info(users)").fetchall()}
        for col, spec in [
            ("email", "TEXT"),
            ("phone", "TEXT"),
            ("is_admin", "INTEGER NOT NULL DEFAULT 0")
        ]:
            if col not in user_cols:
                c.execute(f"ALTER TABLE users ADD COLUMN {col} {spec}")
                user_cols.add(col)

        c.execute("""
            CREATE TABLE IF NOT EXISTS registration_requests(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                requested_role TEXT NOT NULL CHECK(requested_role IN ('teacher','student')),
                username TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                full_name TEXT NOT NULL,
                email TEXT,
                phone TEXT,
                student_code TEXT,
                status TEXT NOT NULL DEFAULT 'pending'
                    CHECK(status IN ('pending','approved','rejected')),
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                decided_at TEXT,
                approved_user_id INTEGER
            )
        """)

        # ============================================================
        # V5.14.0 — GIỚI THIỆU WEBSITE + TÀI LIỆU GIÁO VIÊN
        # ============================================================
        c.execute("""
            CREATE TABLE IF NOT EXISTS site_settings(
                setting_key TEXT PRIMARY KEY,
                setting_value TEXT NOT NULL DEFAULT ''
            )
        """)
        # V5.15.1 — SQLite không nối chuỗi bằng cách đặt nhiều
        # literal cạnh nhau như Python. Dùng tham số để tránh syntax error.
        c.execute(
            """
            INSERT OR IGNORE INTO site_settings(setting_key,setting_value)
            VALUES(?,?)
            """,
            (
                "homepage_intro",
                "Chào mừng đến với Hệ thống Thi Trực Tuyến. "
                "Giáo viên có thể quản lý đề thi, tài liệu, kết quả; "
                "học sinh có thể làm bài và xem tài liệu học tập."
            )
        )

        c.execute("""
            CREATE TABLE IF NOT EXISTS documents(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                description TEXT,
                stored_name TEXT NOT NULL,
                original_name TEXT NOT NULL,
                uploaded_by INTEGER,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)


        # ============================================================
        # V5.17.0 — TIN TỨC TRANG CHỦ DO ADMIN QUẢN LÝ
        # ============================================================
        c.execute("""
            CREATE TABLE IF NOT EXISTS news_posts(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                content TEXT NOT NULL,
                image_name TEXT,
                video_name TEXT,
                created_by INTEGER,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # ============================================================
        # V5.17.0 — ĐẢO / TRỘN ĐỀ ĐỘC LẬP
        # Không sử dụng/chỉnh sửa các bảng exams/questions/options cũ.
        # ============================================================
        c.execute("""
            CREATE TABLE IF NOT EXISTS shuffle_sources(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                source_file TEXT NOT NULL,
                uploaded_by INTEGER NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        c.execute("""
            CREATE TABLE IF NOT EXISTS shuffle_questions(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_id INTEGER NOT NULL,
                original_order INTEGER NOT NULL,
                section_order INTEGER NOT NULL,
                section INTEGER NOT NULL,
                qtype TEXT NOT NULL,
                blocks_json TEXT NOT NULL DEFAULT '[]',
                correct_option TEXT,
                short_answer TEXT,
                tf_answers_json TEXT NOT NULL DEFAULT '[]'
            )
        """)

        c.execute("""
            CREATE TABLE IF NOT EXISTS shuffle_options(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                shuffle_question_id INTEGER NOT NULL,
                option_key TEXT NOT NULL,
                blocks_json TEXT NOT NULL DEFAULT '[]',
                correct_tf INTEGER,
                UNIQUE(shuffle_question_id, option_key)
            )
        """)

        c.execute("""
            CREATE TABLE IF NOT EXISTS shuffle_versions(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_id INTEGER NOT NULL,
                version_json TEXT NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # ============================================================
        # V5.15.0 — NGÂN HÀNG ĐỀ/CÂU HỎI
        # Chỉ BỔ SUNG bảng mới; không sửa schema thi của V5.12.6.
        # ============================================================
        c.execute("""
            CREATE TABLE IF NOT EXISTS bank_sources(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                source_file TEXT,
                uploaded_by INTEGER,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        c.execute("""
            CREATE TABLE IF NOT EXISTS bank_questions(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_id INTEGER NOT NULL,
                original_order INTEGER NOT NULL,
                section_order INTEGER NOT NULL,
                section INTEGER NOT NULL,
                qtype TEXT NOT NULL,
                blocks_json TEXT NOT NULL DEFAULT '[]',
                correct_option TEXT,
                short_answer TEXT,
                tf_answers_json TEXT NOT NULL DEFAULT '[]',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        c.execute("""
            CREATE TABLE IF NOT EXISTS bank_options(
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                bank_question_id INTEGER NOT NULL,
                option_key TEXT NOT NULL,
                blocks_json TEXT NOT NULL DEFAULT '[]',
                correct_tf INTEGER,
                UNIQUE(bank_question_id, option_key)
            )
        """)



        # ========================================================
        # V5.23.0 — ADMIN AN TOÀN CHO INTERNET
        # Production bắt buộc dùng ADMIN_PASSWORD từ Environment.
        # ========================================================
        admin = c.execute(
            "SELECT id FROM users WHERE is_admin=1 LIMIT 1"
        ).fetchone()

        if not admin:
            admin_username = (
                os.environ.get("ADMIN_USERNAME") or "admin"
            ).strip()

            admin_password = os.environ.get("ADMIN_PASSWORD")

            if PRODUCTION and not admin_password:
                raise RuntimeError(
                    "Production yêu cầu ADMIN_PASSWORD."
                )

            admin_password = admin_password or "admin123"

            existing = c.execute(
                "SELECT id FROM users WHERE username=?",
                (admin_username,)
            ).fetchone()

            if existing:
                c.execute(
                    """
                    UPDATE users
                    SET is_admin=1, password_hash=?
                    WHERE id=?
                    """,
                    (
                        generate_password_hash(admin_password),
                        existing["id"]
                    )
                )
            else:
                c.execute("""
                    INSERT INTO users(
                        username,password_hash,role,full_name,is_admin
                    ) VALUES(?,?,?,?,1)
                """,(
                    admin_username,
                    generate_password_hash(admin_password),
                    "teacher",
                    "Quản trị viên"
                ))

        # KHỐI MIGRATION V5.11.1 — giữ dữ liệu cũ, mặc định dùng Phương án 1.
        # p2_item_a..d không còn quyết định điểm Phần II; điểm được tính theo
        # phương án của TỪNG CÂU Phần II. Các cột cũ vẫn giữ để tương thích DB.

        # V5.23.0 — production không tạo tài khoản demo công khai.
        create_demo_users = (
            (not PRODUCTION)
            or os.environ.get("CREATE_DEMO_USERS") == "1"
        )

        if create_demo_users:
            for u, p, role, name in [
                ("teacher", "teacher123", "teacher", "Giáo viên Demo"),
                ("student", "student123", "student", "Học sinh Demo")
            ]:
                if not c.execute(
                    "SELECT 1 FROM users WHERE username=?",
                    (u,)
                ).fetchone():
                    c.execute(
                        """
                        INSERT INTO users(
                            username,password_hash,role,full_name
                        ) VALUES(?,?,?,?)
                        """,
                        (u, generate_password_hash(p), role, name)
                    )

        # ============================================================
        # KHỐI HỌC SINH DEMO — tài khoản kiểm thử
        # Mã HS 2305089483 | Họ tên Học sinh Demo
        # Mật khẩu mặc định: chính Mã học sinh.
        # ============================================================
        demo=c.execute("SELECT id FROM users WHERE student_code=?", ("2305089483",)).fetchone()
        if demo:
            c.execute("UPDATE users SET full_name=?,username=?,password_hash=?,role='student' WHERE id=?", ("Học sinh Demo","hs_2305089483",generate_password_hash("2305089483"),demo[0]))
        elif not c.execute("SELECT 1 FROM users WHERE username=?", ("hs_2305089483",)).fetchone():
            c.execute("INSERT INTO users(username,password_hash,role,full_name,student_code) VALUES(?,?,?,?,?)", ("hs_2305089483",generate_password_hash("2305089483"),"student","Học sinh Demo","2305089483"))

        # ========================================================
        # KHỐI HỌC SINH DEMO — tài khoản kiểm thử trực tiếp
        # Mã HS: 2305089483 | Họ tên: Học sinh Demo
        # Có thể đăng nhập bằng:
        #   Tài khoản: 2305089483
        #   Mật khẩu : 2305089483
        # ========================================================
        demo=c.execute("SELECT id FROM users WHERE student_code=?",("2305089483",)).fetchone()
        if demo:
            c.execute("""UPDATE users SET full_name=?,password_hash=?,role='student'
                         WHERE id=?""",
                      ("Học sinh Demo",generate_password_hash("2305089483"),demo[0]))
        else:
            c.execute("""INSERT INTO users(username,password_hash,role,full_name,student_code)
                         VALUES(?,?,?,?,?)""",
                      ("hs_2305089483",generate_password_hash("2305089483"),
                       "student","Học sinh Demo","2305089483"))


def login_required(role=None):
    def deco(fn):
        @wraps(fn)
        def wrapper(*args, **kwargs):
            if "user_id" not in session:
                return redirect(url_for("admin_login", next=request.path))
            if role and session.get("role") != role:
                abort(403)
            return fn(*args, **kwargs)
        return wrapper
    return deco



# ============================================================
# V5.21.0 — DOCX -> HTML BẰNG MAMMOTH (PREVIEW)
# ------------------------------------------------------------
# MỤC ĐÍCH:
# - Giữ cấu trúc đoạn/bảng/ảnh của Word tốt hơn text thuần.
# - Dùng cho giáo viên kiểm tra file Word đã upload.
#
# KHÔNG dùng hàm này để thay thế parser thi:
# - MathType OLE không tự biến thành LaTeX.
# - Hệ thống thi vẫn dùng extract_word_blocks()/build_questions()
#   để tách câu, trộn đề, chấm điểm và gắn nút chọn đáp án.
# ============================================================
def docx_to_mammoth_html(path):
    if not MAMMOTH_AVAILABLE:
        return None, (
            "Máy chưa cài thư viện mammoth. "
            "Chạy: pip install mammoth"
        )

    try:
        with open(path, "rb") as f:
            result = mammoth.convert_to_html(
                f,
                style_map="""
                    p[style-name='Normal'] => p.exam-word-paragraph:fresh
                    table => table.exam-word-table:fresh
                """
            )

        html = result.value or ""
        messages = [str(m.message) for m in result.messages]
        return html, messages
    except Exception as e:
        return None, str(e)


def normalize_text(s):
    return re.sub(r"[ \t\r\n]+", " ", (s or "").replace("\xa0", " ")).strip()


def ext(name):
    return name.rsplit(".", 1)[-1].lower() if "." in name else ""


def jdump(v):
    return json.dumps(v, ensure_ascii=False)


def find_soffice():
    """Find LibreOffice on Windows/Linux/macOS.

    Priority:
    1) SOFFICE_PATH environment variable
    2) PATH (soffice/libreoffice)
    3) common Windows installation folders
    4) Windows registry (if available)
    """
    candidates = []

    env_path = os.environ.get("SOFFICE_PATH", "").strip().strip('"')
    if env_path:
        candidates.append(env_path)

    for cmd in ("soffice", "libreoffice"):
        found = shutil.which(cmd)
        if found:
            candidates.append(found)

    # IMPORTANT: normal Python strings are used here intentionally.
    # The previous V3 used raw strings containing doubled backslashes,
    # which made Windows paths fail Path.exists().
    if os.name == "nt":
        candidates.extend([
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Programs\LibreOffice\program\soffice.exe"),
            os.path.expandvars(r"%ProgramFiles%\LibreOffice\program\soffice.exe"),
            os.path.expandvars(r"%ProgramFiles(x86)%\LibreOffice\program\soffice.exe"),
        ])

        # Registry lookup catches custom installation locations.
        try:
            import winreg
            for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
                for subkey in (
                    r"SOFTWARE\LibreOffice\UNO\InstallPath",
                    r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath",
                ):
                    try:
                        with winreg.OpenKey(hive, subkey) as key:
                            value, _ = winreg.QueryValueEx(key, None)
                            if value:
                                candidates.append(str(Path(value) / "soffice.exe"))
                    except OSError:
                        pass
        except Exception:
            pass

    seen = set()
    for candidate in candidates:
        if not candidate:
            continue
        try:
            candidate = str(Path(candidate).expanduser())
        except Exception:
            continue
        if candidate in seen:
            continue
        seen.add(candidate)
        if Path(candidate).is_file():
            return candidate

    return None


def convert_wmf_to_png(wmf_path, out_dir):
    """LibreOffice renders old WMF previews reliably; then crop white margins."""
    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / (Path(wmf_path).stem + "_render.png")
    if target.exists():
        return target
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError(
            "Chưa tìm thấy LibreOffice/soffice. "
            "Hãy cài LibreOffice hoặc đặt biến môi trường SOFFICE_PATH trỏ tới "
            "soffice.exe (ví dụ C:\\Program Files\\LibreOffice\\program\\soffice.exe)."
        )
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        src = td / Path(wmf_path).name
        shutil.copy2(wmf_path, src)
        cmd = [soffice, "--headless", "--convert-to", "png", "--outdir", str(td), str(src)]
        p = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60, text=True)
        rendered = td / (src.stem + ".png")
        if p.returncode != 0 or not rendered.exists():
            raise RuntimeError("LibreOffice không thể render công thức WMF.")
        im = Image.open(rendered).convert("RGB")
        bg = Image.new("RGB", im.size, "white")
        bbox = ImageChops.difference(im, bg).getbbox()
        if bbox:
            pad = 5
            bbox = (max(0,bbox[0]-pad), max(0,bbox[1]-pad), min(im.width,bbox[2]+pad), min(im.height,bbox[3]+pad))
            im = im.crop(bbox)
        # Keep enough pixels for mobile screens while avoiding huge files.
        if im.width < 120:
            scale = 120 / im.width
            im = im.resize((int(im.width*scale), int(im.height*scale)), Image.Resampling.LANCZOS)
        im.save(target, "PNG", optimize=True)
    return target


def copy_media(src, original_name, kind):
    src = Path(src)
    safe = secure_filename(src.name) or (uuid.uuid4().hex + ".png")
    out_name = f"{uuid.uuid4().hex}_{safe}"
    out = MEDIA_DIR / out_name
    if src.suffix.lower() == ".wmf":
        out = MEDIA_DIR / (Path(out_name).stem + ".png")
        rendered = convert_wmf_to_png(src, MEDIA_DIR / "_wmf_cache")
        shutil.copy2(rendered, out)
    else:
        shutil.copy2(src, out)
    return url_for("question_media_file", filename=out.name)


def _length_to_px(value):
    """KHỐI HÌNH ẢNH — đổi kích thước Word (pt/cm/in/px) sang pixel."""
    if not value: return None
    m=re.search(r'([-+]?\d+(?:\.\d+)?)\s*(pt|px|cm|mm|in)?', str(value).lower())
    if not m: return None
    n=float(m.group(1)); u=m.group(2) or 'px'
    return int(round(n * {'px':1,'pt':96/72,'in':96,'cm':96/2.54,'mm':96/25.4}[u]))

def _node_image_size(node):
    """KHỐI HÌNH ẢNH — lấy kích thước hiển thị trong Word từ VML/DrawingML."""
    # DrawingML: wp:extent cx/cy are EMU.
    p=node
    for _ in range(8):
        if p is None: break
        ext=p.find(f'{{{"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"}}}extent')
        if ext is not None:
            try:
                w=int(ext.get('cx','0'))/914400*96; h=int(ext.get('cy','0'))/914400*96
                if w>0 and h>0: return int(round(w)),int(round(h))
            except Exception: pass
        p=p.getparent()
    # VML: style="width:...;height:...".
    p=node
    for _ in range(8):
        if p is None: break
        style=p.get('style','')
        wm=re.search(r'width\s*:\s*([^;]+)',style,re.I); hm=re.search(r'height\s*:\s*([^;]+)',style,re.I)
        if wm and hm:
            w=_length_to_px(wm.group(1)); h=_length_to_px(hm.group(1))
            if w and h: return w,h
        p=p.getparent()
    return None,None

def _html_image_role(img, src_path):
    """KHỐI 1A — PHÂN LOẠI ẢNH HTML: GIF nhỏ thường là MathType; hình lớn/PNG là hình vẽ."""
    extn=Path(src_path).suffix.lower(); alt=(img.get('alt') or '').lower(); name=(img.get('name') or '').lower()
    try: w=int(float(img.get('width','0') or 0)); h=int(float(img.get('height','0') or 0))
    except Exception: w=h=0
    if extn in ('.png','.jpg','.jpeg','.bmp','.webp'): return 'figure'
    if 'shape' in alt or 'picture' in alt or w>=160 or h>=100: return 'figure'
    return 'formula'


# ============================================================
# KHỐI 1B — CHUẨN HÓA KÍCH THƯỚC CÔNG THỨC MATHTYPE
# Công thức được LibreOffice render thành ảnh. Ảnh thường có
# khoảng trắng dư quanh nét toán học, làm công thức nhìn nhỏ
# hơn chữ dù CSS đã đặt cùng chiều cao.
# Hàm này cắt phần trắng dư, giữ nguyên tỷ lệ, sau đó CSS
# hiển thị ở chiều cao chuẩn tương ứng Times New Roman 13.5pt.
# ============================================================
def normalize_formula_image(src, dst):
    try:
        from PIL import Image, ImageChops
        im = Image.open(src).convert("RGBA")
        alpha = im.getchannel("A")
        bbox = alpha.getbbox()

        # Nếu ảnh có nền trắng nhưng alpha toàn phần, tìm vùng có nét mực.
        if not bbox:
            rgb = im.convert("RGB")
            bg = Image.new("RGB", rgb.size, (255,255,255))
            diff = ImageChops.difference(rgb, bg)
            bbox = diff.point(lambda p: 255 if p > 10 else 0).getbbox()

        if bbox:
            l,t,r,b=bbox
            pad=2
            bbox=(max(0,l-pad), max(0,t-pad), min(im.width,r+pad), min(im.height,b+pad))
            im=im.crop(bbox)

        im.save(dst, format="PNG", optimize=True)
        return True
    except Exception:
        shutil.copy2(src, dst)
        return False


# ============================================================
# KHỐI WORD RIÊNG — V5.12.0
# DOCX được LibreOffice chuyển sang HTML để bảo toàn MathType và
# hình. Kích thước công thức Word dùng kích thước HTML gốc với
# hiệu chỉnh nhẹ 1.05x; KHÔNG dùng scale PDF.
# ============================================================

# ============================================================
# KHỐI WORD RIÊNG — V5.12.3
# ------------------------------------------------------------
# Mục tiêu:
# - Chữ đề: Times New Roman 13.5pt.
# - MathType trong Word đang hơi lớn hơn chữ thường.
# - Vì vậy Word dùng hệ số RIÊNG:
#       WORD_FORMULA_SCALE ≈ 0.98
#       WORD_FORMULA_MIN_PX = 18
# - KHÔNG dùng hệ số PDF cho Word.
# ============================================================
def extract_word_blocks(path):
    """KHỐI 1 — ĐỌC WORD BẰNG LIBREOFFICE HTML.
    Cách này giữ được cả MathType lẫn VML group/đồ thị của Phần II mà XML thuần thường bỏ sót.
    Thứ tự <p> và <img> được giữ nguyên theo Word.
    """
    soffice=find_soffice()
    if not soffice:
        raise RuntimeError('Chưa tìm thấy LibreOffice/soffice. Hãy cài LibreOffice hoặc đặt SOFFICE_PATH.')
    with tempfile.TemporaryDirectory() as td:
        td=Path(td); outdir=td/'html'; outdir.mkdir()
        cmd=[soffice,'--headless','--convert-to','html','--outdir',str(outdir),str(path)]
        proc=subprocess.run(cmd,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,timeout=90)
        htmls=list(outdir.glob('*.html'))
        if proc.returncode!=0 or not htmls:
            raise RuntimeError('LibreOffice không thể chuyển DOCX sang HTML để bảo toàn hình/MathType.')
        html=htmls[0]
        root=etree.HTML(html.read_bytes())
        result=[]
        for p in root.xpath('//p'):
            blocks=[]
            def walk(el):
                if el.text: blocks.append({'type':'text','value':el.text})
                for child in el:
                    if child.tag=='img':
                        src=child.get('src','')
                        m=re.search(r'(_html_[A-Za-z0-9]+\.(?:gif|png|jpg|jpeg|bmp|webp))',src,re.I)
                        if m:
                            candidate=next((x for x in outdir.iterdir() if x.name.lower().endswith(m.group(1).lower())),None)
                            if candidate and candidate.is_file():
                                role=_html_image_role(child,candidate)
                                out=MEDIA_DIR/(uuid.uuid4().hex+('.png' if role=='formula' else candidate.suffix.lower()))
                                if role=='formula':
                                    normalize_formula_image(candidate,out)
                                else:
                                    shutil.copy2(candidate,out)
                                item={'type':'image','url':url_for('question_media_file',filename=out.name),'role':role}
                                try:
                                    w=int(float(child.get('width','0') or 0)); h=int(float(child.get('height','0') or 0))
                                    if w>0 and h>0:
                                        # V5.11.6: với MathType, dùng chiều cao gốc của Word
                                        # nhưng tối thiểu 18px (13.5pt CSS ≈ 18px).
                                        # Phân số/căn được phép cao hơn 18px để chữ/số bên
                                        # trong không bị thu nhỏ hơn chữ thường.
                                        if role=='formula':
                                            h=max(18,min(round(h*0.98),54))
                                        item.update(display_width_px=w,display_height_px=h)
                                except Exception:
                                    if role=='formula':
                                        item.update(display_height_px=18)
                                blocks.append(item)
                    else:
                        walk(child)
                    if child.tail: blocks.append({'type':'text','value':child.tail})
            walk(p)
            clean=[]
            for b in blocks:
                if b['type']=='image' and clean and b==clean[-1]: continue
                if b['type']=='text' and not b['value'].strip() and not any(x['type']=='image' for x in blocks): continue
                clean.append(b)
            if clean: result.append(clean)
        return result



# ============================================================
# KHỐI PDF RIÊNG — V5.12.3
# ------------------------------------------------------------
# Mục tiêu:
# - PDF raster có khoảng trắng/padding nội tại nên glyph thật
#   (chữ, số, dấu + - =, căn, phân số...) nhìn nhỏ hơn chữ đề.
# - Vì vậy PDF dùng hệ số RIÊNG lớn hơn Word:
#       PDF_FORMULA_SCALE ≈ 1.34
#       PDF_FORMULA_MIN_PX = 28
# - Phân số vẫn crop nguyên cụm tử + mẫu, không cắt mẫu số.
# - KHÔNG dùng hệ số Word cho PDF.
# ============================================================
def extract_pdf_blocks(path):
    """
    ============================================================
    KHỐI PDF RIÊNG — V5.12.1
    ============================================================
    Xử lý PDF theo 4 lớp:
      PDF-1: text thường tạo "dòng neo" (visual baseline).
      PDF-2: span toán được gán về dòng neo gần nhất.
      PDF-3: ảnh lớn giữ riêng; ảnh toán nhỏ gán vào dòng gần nhất.
      PDF-4: crop từng cụm toán theo bbox UNION, có padding dọc để
             không cắt tử/mẫu của phân số.

    Cách này xử lý riêng PDF, không dùng thuật toán Word.
    """
    import fitz

    MATH_FONT_RE = re.compile(
        r'(symbol|timesnewroman|cambria|stix|math|mt extra|euclid|cmmi|cmsy)',
        re.I
    )

    def is_math_span(sp):
        font = sp.get("font") or ""
        size = float(sp.get("size") or 0)
        return bool(MATH_FONT_RE.search(font)) or size < 9.2

    def save_clip(page, rect, scale=4.5):
        # Padding dọc đủ lớn để giữ mẫu số / số mũ / dấu căn.
        pad_x, pad_y = 1.5, 3.0
        clip = fitz.Rect(
            max(0, rect.x0-pad_x),
            max(0, rect.y0-pad_y),
            min(page.rect.width, rect.x1+pad_x),
            min(page.rect.height, rect.y1+pad_y)
        )
        pix = page.get_pixmap(
            matrix=fitz.Matrix(scale, scale),
            clip=clip,
            alpha=False
        )
        out = MEDIA_DIR / (uuid.uuid4().hex + ".png")
        pix.save(str(out))
        return url_for(
            "static",
            filename=f"question_media/{out.name}"
        )

    doc = fitz.open(path)
    result = []

    for page in doc:
        d = page.get_text("dict")
        normal_atoms = []
        math_atoms = []
        image_atoms = []

        # --------------------------------------------------------
        # PDF-1 — Tách text thường và text toán.
        # Text thường tạo baseline ổn định của từng dòng.
        # --------------------------------------------------------
        for block in d.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for sp in line.get("spans", []):
                    txt = normalize_text(sp.get("text", ""))
                    if not txt:
                        continue
                    bb = tuple(map(float, sp.get("bbox", (0,0,0,0))))
                    atom = {
                        "kind": "text",
                        "text": txt,
                        "bbox": bb,
                        "x": bb[0],
                        "cy": (bb[1]+bb[3])/2,
                        "math": is_math_span(sp)
                    }
                    if atom["math"]:
                        math_atoms.append(atom)
                    else:
                        normal_atoms.append(atom)

        # --------------------------------------------------------
        # PDF-2 — Ảnh nhúng.
        # Hình thật lớn giữ thành dòng riêng.
        # Bitmap nhỏ coi là công thức/ký hiệu toán.
        # --------------------------------------------------------
        for block in d.get("blocks", []):
            if block.get("type") != 1:
                continue
            x0,y0,x1,y1 = map(float, block.get("bbox",(0,0,0,0)))
            w,h = x1-x0, y1-y0
            if w < 8 or h < 8:
                continue
            role = "figure" if (w >= 50 and h >= 25) else "formula"
            image_atoms.append({
                "kind":"image",
                "role":role,
                "bbox":(x0,y0,x1,y1),
                "x":x0,
                "cy":(y0+y1)/2,
                "url":save_clip(page,fitz.Rect(x0,y0,x1,y1)),
                "display_width_px":max(1,round(w*96/72)),
                "display_height_px":max(1,round(h*96/72))
            })

        # --------------------------------------------------------
        # PDF-3 — Tạo dòng neo từ text thường.
        # Chỉ gom text có tâm-Y gần nhau (3.5pt), tránh hiện tượng
        # V5.12.0 gộp cả nhiều dòng/câu vào một dòng.
        # --------------------------------------------------------
        normal_atoms.sort(key=lambda a:(a["cy"],a["x"]))
        rows = []

        for atom in normal_atoms:
            target = None
            for row in rows:
                if row.get("figure"):
                    continue
                if abs(atom["cy"] - row["cy"]) <= 3.5:
                    target = row
                    break
            if target is None:
                rows.append({
                    "cy": atom["cy"],
                    "atoms": [atom],
                    "figure": False
                })
            else:
                target["atoms"].append(atom)
                normals = [
                    x for x in target["atoms"]
                    if x["kind"]=="text" and not x.get("math")
                ]
                target["cy"] = sum(x["cy"] for x in normals)/len(normals)

        # --------------------------------------------------------
        # PDF-4 — Gán span toán vào dòng neo gần nhất.
        #
        # Với Câu 1 Phần I:
        # phương án C là phân số, tử ở khoảng y~80-93,
        # mẫu ở y~96-110. Cả hai vẫn cách baseline A/B/C/D
        # khoảng <=18pt nên được giữ CÙNG DÒNG C, không nhảy D.
        # --------------------------------------------------------
        for atom in math_atoms:
            if rows:
                target = min(rows,key=lambda r:abs(atom["cy"]-r["cy"]))
                dist = abs(atom["cy"]-target["cy"])
            else:
                target,dist = None,999

            if target is not None and dist <= 18:
                target["atoms"].append(atom)
            else:
                rows.append({
                    "cy":atom["cy"],
                    "atoms":[atom],
                    "figure":False
                })

        # Ảnh lớn là dòng riêng; ảnh nhỏ gắn dòng gần nhất.
        for atom in image_atoms:
            if atom["role"]=="figure":
                rows.append({
                    "cy":atom["cy"],
                    "atoms":[atom],
                    "figure":True
                })
                continue

            if rows:
                candidates=[r for r in rows if not r.get("figure")]
                target=min(candidates,key=lambda r:abs(atom["cy"]-r["cy"])) if candidates else None
            else:
                target=None

            if target is not None and abs(atom["cy"]-target["cy"])<=18:
                target["atoms"].append(atom)
            else:
                rows.append({
                    "cy":atom["cy"],
                    "atoms":[atom],
                    "figure":False
                })

        rows.sort(key=lambda r:r["cy"])

        # --------------------------------------------------------
        # PDF-5 — Xuất từng dòng thành block.
        # Math-run được crop theo UNION bbox của toàn bộ thành phần,
        # do đó phân số C có cả tử + mẫu trong cùng một ảnh formula.
        # --------------------------------------------------------
        for row in rows:
            atoms = sorted(row["atoms"],key=lambda a:a["x"])

            if len(atoms)==1 and atoms[0].get("role")=="figure":
                a = atoms[0]
                result.append([{
                    "type":"image",
                    "url":a["url"],
                    "role":"figure",
                    "display_width_px":a["display_width_px"],
                    "display_height_px":a["display_height_px"]
                }])
                continue

            blocks=[]
            math_run=[]

            def flush_math():
                nonlocal math_run
                if not math_run:
                    return
                rect = fitz.Rect(
                    min(x["bbox"][0] for x in math_run),
                    min(x["bbox"][1] for x in math_run),
                    max(x["bbox"][2] for x in math_run),
                    max(x["bbox"][3] for x in math_run)
                )
                raw = "".join(x.get("text","") for x in math_run)
                # PDF scale riêng, không dùng scale Word.
                formula_h=max(28,min(78,round((rect.height+6)*96/72*1.34)))
                formula_w=max(1,round((rect.width+3)*96/72))
                blocks.append({
                    "type":"image",
                    "url":save_clip(page,rect),
                    "role":"formula",
                    "formula_text":raw,
                    "display_width_px":formula_w,
                    "display_height_px":formula_h
                })
                math_run=[]

            for i,atom in enumerate(atoms):
                if atom["kind"]=="image":
                    flush_math()
                    blocks.append({
                        "type":"image",
                        "url":atom["url"],
                        "role":atom["role"],
                        "display_width_px":atom["display_width_px"],
                        "display_height_px":atom["display_height_px"]
                    })
                elif atom.get("math"):
                    math_run.append(atom)
                else:
                    txt=atom.get("text","")
                    # Dấu câu nằm giữa các span toán được giữ trong crop.
                    punct=bool(re.fullmatch(
                        r'[\s.,;:!?%\)\(\]\[\-_/]*',
                        txt or ""
                    ))
                    if punct and math_run:
                        math_run.append(atom)
                    else:
                        flush_math()
                        blocks.append({
                            "type":"text",
                            "value":txt
                        })

            flush_math()
            if blocks:
                result.append(blocks)

    return result


def extract_pdf_blocks_fallback(path):
    """
    ============================================================
    KHỐI PDF DỰ PHÒNG — V5.12.2
    ============================================================
    Chỉ chạy khi parser PDF chính không tạo được câu hỏi.

    Thuật toán:
    - gom span theo tâm-Y với tolerance nhỏ;
    - giữ hình lớn thành dòng riêng;
    - crop math-run theo bbox union.
    Đây là lớp bảo vệ để không còn lỗi "Không nhận diện được câu hỏi"
    với các PDF có cấu trúc font/baseline khác.
    """
    import fitz

    MATH_FONT_RE=re.compile(
        r'(symbol|timesnewroman|cambria|stix|math|mt extra|euclid|cmmi|cmsy)',
        re.I
    )

    def is_math_span(sp):
        font=sp.get('font') or ''
        size=float(sp.get('size') or 0)
        return bool(MATH_FONT_RE.search(font)) or size<9

    def save_clip(page,rect,scale=4.0):
        clip=fitz.Rect(
            max(0,rect.x0-1),max(0,rect.y0-2.5),
            min(page.rect.width,rect.x1+1),
            min(page.rect.height,rect.y1+2.5)
        )
        pix=page.get_pixmap(
            matrix=fitz.Matrix(scale,scale),
            clip=clip,alpha=False
        )
        out=MEDIA_DIR/(uuid.uuid4().hex+'.png')
        pix.save(str(out))
        return url_for(
            'static',
            filename=f'question_media/{out.name}'
        )

    doc=fitz.open(path)
    result=[]

    for page in doc:
        atoms=[]
        d=page.get_text('dict')

        for b in d.get('blocks',[]):
            if b.get('type')!=0:
                continue
            for line in b.get('lines',[]):
                for sp in line.get('spans',[]):
                    text=normalize_text(sp.get('text',''))
                    if not text:
                        continue
                    bb=tuple(sp.get('bbox',(0,0,0,0)))
                    atoms.append({
                        'kind':'text',
                        'text':text,
                        'math':is_math_span(sp),
                        'bbox':bb,
                        'y':(bb[1]+bb[3])/2,
                        'x':bb[0]
                    })

        for b in d.get('blocks',[]):
            if b.get('type')!=1:
                continue
            x0,y0,x1,y1=map(float,b.get('bbox',(0,0,0,0)))
            w=x1-x0
            h=y1-y0
            if w<8 or h<8:
                continue
            role='figure' if (w>=50 and h>=25) else 'formula'
            atoms.append({
                'kind':'image',
                'role':role,
                'url':save_clip(page,fitz.Rect(x0,y0,x1,y1)),
                'bbox':(x0,y0,x1,y1),
                'display_width_px':max(1,round(w*96/72)),
                'display_height_px':max(1,round(h*96/72)),
                'y':(y0+y1)/2,
                'x':x0
            })

        atoms.sort(key=lambda z:(z['y'],z['x']))
        visual=[]

        for atom in atoms:
            if atom.get('role')=='figure':
                visual.append([atom])
                continue

            target=None
            h=max(1,atom['bbox'][3]-atom['bbox'][1])
            threshold=max(4.5,min(9,h*.7))

            for line in visual:
                if any(x.get('role')=='figure' for x in line):
                    continue
                line_y=sum(x['y'] for x in line)/len(line)
                if abs(atom['y']-line_y)<=threshold:
                    target=line
                    break

            if target is None:
                visual.append([atom])
            else:
                target.append(atom)

        for line in visual:
            if len(line)==1 and line[0].get('role')=='figure':
                x=line[0]
                result.append([{
                    'type':'image',
                    'url':x['url'],
                    'role':'figure',
                    'display_width_px':x['display_width_px'],
                    'display_height_px':x['display_height_px']
                }])
                continue

            line.sort(key=lambda z:z['x'])
            blocks=[]
            math_run=[]

            def flush_math():
                nonlocal math_run
                if not math_run:
                    return
                rect=fitz.Rect(
                    min(x['bbox'][0] for x in math_run),
                    min(x['bbox'][1] for x in math_run),
                    max(x['bbox'][2] for x in math_run),
                    max(x['bbox'][3] for x in math_run)
                )
                raw=''.join(x.get('text','') for x in math_run)
                blocks.append({
                    'type':'image',
                    'url':save_clip(page,rect),
                    'role':'formula',
                    'formula_text':raw,
                    'display_width_px':max(1,round(rect.width*96/72)),
                    'display_height_px':max(
                        22,
                        min(64,round((rect.height+5)*96/72*1.10))
                    )
                })
                math_run=[]

            i=0
            while i<len(line):
                atom=line[i]

                if atom['kind']=='image':
                    flush_math()
                    blocks.append({
                        'type':'image',
                        'url':atom['url'],
                        'role':atom['role'],
                        'display_width_px':atom['display_width_px'],
                        'display_height_px':atom['display_height_px']
                    })
                elif atom.get('math'):
                    math_run.append(atom)
                else:
                    txt=atom.get('text','')
                    punct_only=bool(re.fullmatch(
                        r'[\s.,;:!?%\)\(\]\[\-]*',
                        txt or ''
                    ))
                    if (
                        punct_only and math_run and i+1<len(line)
                        and line[i+1].get('math')
                    ):
                        math_run.append(atom)
                    else:
                        flush_math()
                        blocks.append({
                            'type':'text',
                            'value':txt
                        })
                i+=1

            flush_math()
            if blocks:
                result.append(blocks)

    return result


# ============================================================
# V5.15.0 — KHỐI LATEX CHO TẠO ĐỀ THỦ CÔNG
# ------------------------------------------------------------
# Không dùng cho Word/PDF. Word/PDF vẫn chạy đúng parser V5.12.6+.
#
# Quy ước nhập:
#   Văn bản thường: f(x) là hàm số...
#   Công thức inline: $x^2+1$
#   Công thức riêng dòng: $$\frac{x+1}{x-1}$$
#
# Kết quả lưu dưới dạng block type='latex'.
# Frontend dùng MathJax để hiển thị.
# ============================================================
def manual_latex_blocks(text):
    text = str(text or "")
    if not text:
        return []

    pattern = re.compile(r"(\$\$.*?\$\$|\$.*?\$)", re.S)
    parts = pattern.split(text)
    blocks = []

    for part in parts:
        if not part:
            continue

        if part.startswith("$$") and part.endswith("$$"):
            formula = part[2:-2].strip()
            if formula:
                blocks.append({
                    "type": "latex",
                    "value": formula,
                    "display": "block"
                })
        elif part.startswith("$") and part.endswith("$"):
            formula = part[1:-1].strip()
            if formula:
                blocks.append({
                    "type": "latex",
                    "value": formula,
                    "display": "inline"
                })
        else:
            blocks.append({
                "type": "text",
                "value": part
            })

    return blocks


def parse_tf_key(value):
    """
    Nhận các dạng:
      ĐSĐS
      DSDS
      true,false,true,false
      1,0,1,0
    Trả về list 4 bool.
    """
    raw = normalize_text(str(value or "")).upper()
    raw = raw.replace("TRUE", "Đ").replace("FALSE", "S")
    raw = raw.replace("1", "Đ").replace("0", "S")
    raw = raw.replace(",", "").replace(";", "").replace(" ", "")
    raw = raw.replace("D", "Đ")
    vals = []
    for ch in raw:
        if ch == "Đ":
            vals.append(True)
        elif ch == "S":
            vals.append(False)
    return vals[:4]

def blocks_text(blocks):
    """Text cho parser; formula_text giúp công thức ảnh vẫn được nhận diện."""
    vals=[]
    for b in blocks:
        if b.get('type')=='text': vals.append(b.get('value',''))
        elif b.get('type')=='image' and b.get('formula_text'): vals.append(b.get('formula_text',''))
    return normalize_text(' '.join(vals))

def merge_text(blocks):
    out=[]
    for b in blocks:
        if b["type"]=="text":
            if out and out[-1]["type"]=="text": out[-1]["value"] += b["value"]
            else: out.append(dict(b))
        else: out.append(dict(b))
    for b in out:
        if b["type"]=="text": b["value"]=re.sub(r"\s+"," ",b["value"])
    return out


def split_option_atoms(line):
    """Split one paragraph containing A...B...C...D with formulas/images between labels."""
    # Find option labels in text atoms while preserving image atoms.
    parts=[]; current=None; buffer=[]
    for atom in line:
        if atom["type"]=="text":
            text=atom["value"]
            pos=[]
            for m in re.finditer(r"(?:^|\s|\.|\n)\s*([ABCD])\s*[.)]\s*", text, re.I):
                pos.append(m)
            if pos:
                last=0
                for m in pos:
                    prefix=text[last:m.start()]
                    if prefix: buffer.append({"type":"text","value":prefix})
                    if current is not None:
                        parts.append((current, merge_text(buffer))); buffer=[]
                    current=m.group(1).upper(); last=m.end()
                tail=text[last:]
                if tail: buffer.append({"type":"text","value":tail})
            else:
                buffer.append(atom)
        else:
            buffer.append(atom)
    if current is not None:
        parts.append((current, merge_text(buffer)))
    return parts


def detect_section(text):
    m=re.search(r"Phần\s*(I{1,3}V?|IV)\b", text or "", re.I)
    return {'I':1,'II':2,'III':3,'IV':4}.get(m.group(1).upper()) if m else None

def parse_answer_marker(text):
    """Return a hidden answer marker found at the end of a question."""
    if not text: return None
    patterns=[
        (r"(?:Đáp\s*án|ĐA|Answer)\s*[:：-]\s*([ABCD])\b", "mcq"),
        (r"(?:Đáp\s*án|ĐA|Answer)\s*[:：-]\s*((?:[ĐđSsTt](?:\s*[,;/]\s*)?){4})\s*$", "tf"),
        (r"(?:Đáp\s*án|ĐA|Answer)\s*[:：-]\s*([-0-9,]+)\s*$", "short"),
    ]
    for pat, kind in patterns:
        m=re.search(pat,text,re.I)
        if m: return kind,m.group(1).strip(),m.start()
    return None

def trim_answer_marker(line):
    """Split blocks before the text 'Đáp án: ...' so the answer is never shown to students."""
    out=[]; marker=None
    for b in line:
        if b.get('type')!='text' or marker is not None:
            out.append(b); continue
        val=b.get('value','')
        # marker may be a separate paragraph or after option D.
        m=re.search(r"(?:Đáp\s*án|ĐA|Answer)\s*[:：-]",val,re.I)
        if m:
            before=val[:m.start()]
            if before: out.append({'type':'text','value':before})
            tail=val[m.end():]
            # Capture a compact answer value from the remainder.
            marker_text=tail.strip()
            marker=parse_answer_marker('Đáp án: '+marker_text)
            if marker is None:
                # For markers that continue until line end, infer a raw value.
                marker_text=re.split(r'\s{2,}',marker_text)[0].strip()
                marker=('raw',marker_text,0)
            else:
                marker=(marker[0],marker[1],0)
            continue
        out.append(b)
    return out, marker

def apply_answer(q, marker):
    if not marker: return
    kind,val,_=marker
    if q['qtype']=='mcq' and kind=='mcq': q['correct_option']=val.upper()
    elif q['qtype']=='tf' and kind=='tf':
        q['tf_answers']=[x.lower() in ('đ','d','t') for x in re.findall(r'[ĐđSsTt]', val)]
    elif q['qtype']=='short' and kind in ('short','raw'):
        q['short_answer']=val.strip()

def build_questions(lines):
    qs=[]; current=None; current_opt=None; section=1
    section_counters={1:0,2:0,3:0,4:0}
    global_order=0
    for raw_line in lines:
        line=merge_text(raw_line); s=blocks_text(line)
        if not s and not any(b.get('type')=='image' for b in line): continue
        sec=detect_section(s)
        if sec:
            if current: qs.append(current); current=None; current_opt=None
            section=sec; continue

        # A hidden answer marker may be at the end of a question/option paragraph.
        clean_line, marker = trim_answer_marker(line)
        s_clean=blocks_text(clean_line)
        m=re.match(r"^\s*Câu\s+(\d+)\s*[:.]?\s*(.*)$",s_clean,re.I)
        if m:
            if current: qs.append(current)
            qnum=int(m.group(1)); new=[]; consumed=False
            # The source may restart numbering at Câu 1 for every section.
            # Keep a unique global order for the database and a separate section_order for display.
            section_counters[section] += 1
            global_order += 1
            section_no = section_counters[section]
            for b in clean_line:
                if b.get('type')=='text' and not consumed:
                    mm=re.match(r"^\s*Câu\s+\d+\s*[:.]?\s*",b.get('value',''),re.I)
                    if mm:
                        tail=b['value'][mm.end():]
                        if tail: new.append({'type':'text','value':tail})
                        consumed=True
                    else: new.append(b)
                else: new.append(b)
            qtype={1:'mcq',2:'tf',3:'short',4:'essay'}[section]
            current={'original_order':global_order,'section_order':section_no,'section':section,'qtype':qtype,'stem':[], 'options':[],
                     'correct_option':None,'short_answer':None,'tf_answers':[]}
            # If the question stem and A/B/C/D are in the same Word paragraph,
            # split them immediately instead of treating the options as stem text.
            if qtype in ('mcq','tf'):
                first_label=None
                for bi,b in enumerate(new):
                    if b.get('type')=='text':
                        mm=re.search(r'(?:^|\s)([ABCD])\s*[.)]\s*', b.get('value',''), re.I)
                        if mm:
                            first_label=(bi,mm); break
                if first_label:
                    bi,mm=first_label
                    prefix=new[:bi]
                    if prefix: current['stem'].extend(prefix)
                    val=new[bi].get('value',''); before=val[:mm.start()].strip()
                    if before: current['stem'].append({'type':'text','value':before})
                    suffix=val[mm.start():]
                    rest=[{'type':'text','value':suffix}]+new[bi+1:]
                    parts0=split_option_atoms(rest)
                    for key,content in parts0:
                        current['options'].append({'key':key,'content':content})
                    current_opt=current['options'][-1] if current['options'] else None
                else:
                    current['stem']=merge_text(new); current_opt=None
            else:
                current['stem']=merge_text(new); current_opt=None
            apply_answer(current,marker); continue
        if not current: continue
        parts=split_option_atoms(clean_line) if current['qtype'] in ('mcq','tf') else []
        if parts:
            for key,content in parts:
                current['options'].append({'key':key,'content':content}); current_opt=current['options'][-1]
        elif clean_line:
            (current_opt['content'] if current_opt else current['stem']).extend(clean_line)
        apply_answer(current,marker)
    if current: qs.append(current)
    return qs

def parse_answer_key_text(raw):
    mcq={}; tf={}; short={}
    raw=raw or ''
    for m in re.finditer(r'(?:Câu\s*)?(\d+)\s*[:.\-]\s*([ABCD])\b',raw,re.I): mcq[int(m.group(1))]=m.group(2).upper()
    for m in re.finditer(r'(?:TF|ĐS|DS)\s*(\d+)\s*[:.\-]\s*([ĐđTtSsFf](?:\s*[,;/]\s*[ĐđTtSsFf]){1,3})',raw,re.I):
        vals=[]
        for x in re.split(r'[,;/\s]+',m.group(2).strip()):
            if x: vals.append(x.lower() in ('đ','d','t','true'))
        tf[int(m.group(1))]=vals
    for m in re.finditer(r'(?:TLN|SHORT)\s*(\d+)\s*[:.\-]\s*([^;\n]+)',raw,re.I): short[int(m.group(1))]=m.group(2).strip()
    return {'mcq':mcq,'tf':tf,'short':short}

def first_image(blocks):
    for b in blocks:
        if b.get("type")=="image": return b.get("url")
    return None


def get_exam_questions(exam_id):
    with db() as c:
        qs=c.execute("SELECT * FROM questions WHERE exam_id=? ORDER BY section, section_order, original_order",(exam_id,)).fetchall()
        out=[]
        for q in qs:
            ops=c.execute("SELECT * FROM options WHERE question_id=? ORDER BY option_key",(q["id"],)).fetchall()
            qblocks = q["blocks_json"] or (q["stem_json"] if "stem_json" in q.keys() else "[]") or "[]"
            out.append({"id":q["id"],"original_order":q["original_order"],"section_order":q["section_order"],"section":q["section"],"qtype":q["qtype"],"blocks":json.loads(qblocks),"correct_option":q["correct_option"],"short_answer":q["short_answer"],"tf_answers":json.loads(q["tf_answers_json"] or "[]") if "tf_answers_json" in q.keys() else [],"answer_text":((q["correct_option"] or "") if q["qtype"]=="mcq" else ("".join("Đ" if x else "S" for x in (json.loads(q["tf_answers_json"] or "[]") if q["qtype"]=="tf" else []))) if q["qtype"]=="tf" else (q["short_answer"] or "")),"options":[{"key":o["option_key"],"blocks":json.loads((o["blocks_json"] or (o["content_json"] if "content_json" in o.keys() else "[]") or "[]"))} for o in ops]})
        return out


def create_student_exam(exam_id, student_id):
    with db() as c:
        old=c.execute("SELECT * FROM student_exams WHERE exam_id=? AND student_id=? AND submitted_at IS NULL ORDER BY id DESC LIMIT 1",(exam_id,student_id)).fetchone()
        if old: return old
        exam=c.execute("SELECT * FROM exams WHERE id=? AND published=1",(exam_id,)).fetchone()
        if not exam: return None
        qs=c.execute("SELECT id,section,section_order FROM questions WHERE exam_id=? ORDER BY section,section_order,original_order",(exam_id,)).fetchall()
        # Randomize questions independently inside each part, while keeping Parts I→IV in order.
        by_section={1:[],2:[],3:[],4:[]}
        for r in qs: by_section.setdefault(r[1],[]).append(r[0])
        order=[]
        for sec in (1,2,3,4):
            part=list(by_section.get(sec,[])); random.shuffle(part); order.extend(part)
        option_map={}
        for qid in order:
            qrow=c.execute("SELECT section FROM questions WHERE id=?",(qid,)).fetchone()
            keys=[r[0] for r in c.execute("SELECT option_key FROM options WHERE question_id=? ORDER BY option_key",(qid,)).fetchall()]
            # KHỐI 4 — RANDOM PHƯƠNG ÁN: chỉ Phần I đảo A-D; Phần II tuyệt đối giữ nguyên A-D.
            if qrow and qrow[0]==1: random.shuffle(keys)
            option_map[str(qid)]=keys
        cur=c.execute("INSERT INTO student_exams(exam_id,student_id,question_order_json,option_map_json) VALUES(?,?,?,?)",(exam_id,student_id,jdump(order),jdump(option_map)))
        return c.execute("SELECT * FROM student_exams WHERE id=?",(cur.lastrowid,)).fetchone()



# ============================================================
# V5.13.0 — KHỐI QUYỀN QUẢN TRỊ
# ============================================================
def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("admin_login", next=request.path))
        if not session.get("is_admin"):
            abort(403)
        return fn(*args, **kwargs)
    return wrapper


# ============================================================
# V5.13.0 — ĐĂNG KÝ TÀI KHOẢN GIÁO VIÊN / HỌC SINH
# Tài khoản mới chỉ được dùng sau khi Admin bấm Đồng ý.
# ============================================================
@app.route("/register/<role>", methods=["GET","POST"])
def register_account(role):
    if role not in ("teacher","student"):
        abort(404)

    if request.method == "POST":
        full_name = normalize_text(request.form.get("full_name"))
        username = normalize_text(request.form.get("username"))
        password = request.form.get("password","")
        password2 = request.form.get("password2","")
        email = normalize_text(request.form.get("email"))
        phone = normalize_text(request.form.get("phone"))
        student_code = normalize_text(request.form.get("student_code"))

        if not full_name or not username or not password:
            flash("Vui lòng nhập đầy đủ họ tên, tài khoản và mật khẩu.")
            return redirect(request.url)

        if len(username) < 4:
            flash("Tên đăng nhập cần ít nhất 4 ký tự.")
            return redirect(request.url)

        if len(password) < 6:
            flash("Mật khẩu cần ít nhất 6 ký tự.")
            return redirect(request.url)

        if password != password2:
            flash("Mật khẩu nhập lại chưa khớp.")
            return redirect(request.url)

        if role == "student" and student_code:
            # Nếu mã đã được giáo viên import từ Excel, học sinh không cần
            # chờ đăng ký để làm bài: ưu tiên tài khoản/mật khẩu là mã HS.
            with db() as c:
                excel_student = c.execute(
                    "SELECT id FROM users WHERE student_code=? AND role='student'",
                    (student_code,)
                ).fetchone()
            if excel_student:
                flash(
                    "Mã học sinh đã có trong danh sách lớp. "
                    "Bạn có thể đăng nhập ngay bằng Mã học sinh cho cả "
                    "tài khoản và mật khẩu."
                )
                return redirect(url_for("login", role="student"))

        with db() as c:
            if c.execute(
                "SELECT 1 FROM users WHERE username=?",
                (username,)
            ).fetchone():
                flash("Tên đăng nhập đã được sử dụng.")
                return redirect(request.url)

            if c.execute("""
                SELECT 1 FROM registration_requests
                WHERE username=? AND status='pending'
            """,(username,)).fetchone():
                flash("Tài khoản này đang chờ Admin duyệt.")
                return redirect(request.url)

            if role == "student" and student_code:
                if c.execute("""
                    SELECT 1 FROM registration_requests
                    WHERE student_code=? AND status='pending'
                """,(student_code,)).fetchone():
                    flash("Mã học sinh này đã có yêu cầu đang chờ duyệt.")
                    return redirect(request.url)

            c.execute("""
                INSERT INTO registration_requests(
                    requested_role,username,password_hash,full_name,
                    email,phone,student_code,status
                ) VALUES(?,?,?,?,?,?,?,'pending')
            """,(
                role,username,generate_password_hash(password),full_name,
                email or None,phone or None,student_code or None
            ))

        flash("Đăng ký thành công. Vui lòng chờ Admin phê duyệt.")
        return redirect(url_for("login", role=role))

    return render_template("register.html", role=role)



# ============================================================
# V5.22.0 — ADMIN TÁCH RIÊNG WEBSITE CHÍNH
# ============================================================
@app.route("/admin/login", methods=["GET","POST"])
def admin_login():
    if session.get("user_id") and session.get("is_admin"):
        return redirect(url_for("admin_dashboard"))

    if request.method == "POST":
        username = normalize_text(request.form.get("username"))
        password = request.form.get("password","")
        with db() as c:
            row = c.execute(
                "SELECT * FROM users WHERE username=?",
                (username,)
            ).fetchone()

        if row and int(row["is_admin"] or 0) == 1 and check_password_hash(row["password_hash"], password):
            session.clear()
            session.update(
                user_id=row["id"],
                username=row["username"],
                role=row["role"],
                full_name=row["full_name"],
                is_admin=1
            )
            return redirect(url_for("admin_dashboard"))

        flash("Sai tài khoản Admin hoặc mật khẩu.")

    return render_template("admin_login.html")


@app.get("/admin/logout")
def admin_logout():
    session.clear()
    return redirect(url_for("admin_login"))


# ============================================================
# V5.13.0 — ADMIN DASHBOARD
# ============================================================
@app.get("/admin")
@admin_required
def admin_dashboard():
    with db() as c:
        requests = c.execute("""
            SELECT * FROM registration_requests
            ORDER BY CASE status
                WHEN 'pending' THEN 0
                WHEN 'approved' THEN 1
                ELSE 2 END,
                id DESC
        """).fetchall()

        members = c.execute("""
            SELECT id,username,role,full_name,student_code,email,phone,is_admin
            FROM users
            ORDER BY is_admin DESC, role, full_name
        """).fetchall()

        intro_row = c.execute(
            "SELECT setting_value FROM site_settings WHERE setting_key='homepage_intro'"
        ).fetchone()

        news = c.execute("""
            SELECT * FROM news_posts ORDER BY id DESC
        """).fetchall()

    return render_template(
        "admin_dashboard.html",
        requests=requests,
        members=members,
        homepage_intro=(intro_row["setting_value"] if intro_row else ""),
        news=news
    )


@app.post("/admin/request/<int:req_id>/approve")
@admin_required
def admin_approve_request(req_id):
    with db() as c:
        req = c.execute(
            "SELECT * FROM registration_requests WHERE id=?",
            (req_id,)
        ).fetchone()

        if not req:
            abort(404)

        if req["status"] != "pending":
            flash("Yêu cầu này đã được xử lý.")
            return redirect(url_for("admin_dashboard"))

        role = req["requested_role"]
        approved_user_id = None

        # HỌC SINH: nếu Mã HS đã có từ Excel thì ưu tiên tài khoản đó.
        if role == "student" and req["student_code"]:
            old = c.execute("""
                SELECT * FROM users
                WHERE student_code=? AND role='student'
            """,(req["student_code"],)).fetchone()

            if old:
                approved_user_id = old["id"]
                # Không đổi password ở đây nếu account đến từ Excel:
                # Excel luôn ưu tiên password = mã học sinh.
                c.execute("""
                    UPDATE users
                    SET full_name=?,
                        email=COALESCE(NULLIF(?,''),email),
                        phone=COALESCE(NULLIF(?,''),phone)
                    WHERE id=?
                """,(
                    req["full_name"],req["email"] or "",
                    req["phone"] or "",approved_user_id
                ))

        if approved_user_id is None:
            if c.execute(
                "SELECT 1 FROM users WHERE username=?",
                (req["username"],)
            ).fetchone():
                flash("Không thể duyệt: tên đăng nhập đã tồn tại.")
                return redirect(url_for("admin_dashboard"))

            cur = c.execute("""
                INSERT INTO users(
                    username,password_hash,role,full_name,
                    student_code,email,phone,is_admin
                ) VALUES(?,?,?,?,?,?,?,0)
            """,(
                req["username"],req["password_hash"],role,req["full_name"],
                req["student_code"] or None,req["email"] or None,
                req["phone"] or None
            ))
            approved_user_id = cur.lastrowid

        c.execute("""
            UPDATE registration_requests
            SET status='approved',
                decided_at=CURRENT_TIMESTAMP,
                approved_user_id=?
            WHERE id=?
        """,(approved_user_id,req_id))

    flash("Đã chấp nhận thành viên.")
    return redirect(url_for("admin_dashboard"))


@app.post("/admin/request/<int:req_id>/reject")
@admin_required
def admin_reject_request(req_id):
    with db() as c:
        c.execute("""
            UPDATE registration_requests
            SET status='rejected', decided_at=CURRENT_TIMESTAMP
            WHERE id=? AND status='pending'
        """,(req_id,))
    flash("Đã từ chối yêu cầu đăng ký.")
    return redirect(url_for("admin_dashboard"))


@app.post("/admin/request/<int:req_id>/delete")
@admin_required
def admin_delete_request(req_id):
    with db() as c:
        c.execute(
            "DELETE FROM registration_requests WHERE id=?",
            (req_id,)
        )
    flash("Đã xóa yêu cầu đăng ký.")
    return redirect(url_for("admin_dashboard"))


# ============================================================
# V5.13.0 — ADMIN XÓA THÀNH VIÊN SAU KHI ĐÃ CHẤP NHẬN
# ============================================================
@app.post("/admin/member/<int:user_id>/delete")
@admin_required
def admin_delete_member(user_id):
    if user_id == session.get("user_id"):
        flash("Admin không thể tự xóa tài khoản đang đăng nhập.")
        return redirect(url_for("admin_dashboard"))

    with db() as c:
        member = c.execute(
            "SELECT * FROM users WHERE id=?",
            (user_id,)
        ).fetchone()

        if not member:
            abort(404)

        if int(member["is_admin"] or 0):
            flash("Không xóa tài khoản quản trị bằng chức năng này.")
            return redirect(url_for("admin_dashboard"))

        # student_exams/student_answers có ON DELETE CASCADE theo users.
        c.execute("DELETE FROM users WHERE id=?", (user_id,))

        # Giữ lịch sử yêu cầu nhưng bỏ liên kết user đã bị xóa.
        c.execute("""
            UPDATE registration_requests
            SET approved_user_id=NULL
            WHERE approved_user_id=?
        """,(user_id,))

    flash("Đã xóa thành viên.")
    return redirect(url_for("admin_dashboard"))



# ============================================================
# V5.14.0 — ADMIN VIẾT NỘI DUNG GIỚI THIỆU WEBSITE
# ============================================================
@app.post("/admin/site-intro")
@admin_required
def admin_update_site_intro():
    intro = (request.form.get("homepage_intro") or "").strip()
    with db() as c:
        c.execute("""
            INSERT INTO site_settings(setting_key,setting_value)
            VALUES('homepage_intro',?)
            ON CONFLICT(setting_key) DO UPDATE SET setting_value=excluded.setting_value
        """,(intro,))
    flash("Đã cập nhật phần giới thiệu Trang chủ.")
    return redirect(url_for("admin_dashboard"))


# ============================================================

# ============================================================
# V5.17.0 — ADMIN ĐĂNG TIN TỨC / ẢNH / VIDEO LÊN TRANG CHỦ
# ============================================================
# NEWS_MEDIA_DIR đã cấu hình ở đầu app.py.
NEWS_MEDIA_DIR.mkdir(parents=True, exist_ok=True)
NEWS_IMAGE_EXT = {"jpg","jpeg","png","webp","gif"}
NEWS_VIDEO_EXT = {"mp4","webm","ogg","mov"}

@app.post("/admin/news/create")
@admin_required
def admin_create_news():
    title = normalize_text(request.form.get("title"))
    content = (request.form.get("content") or "").strip()
    image = request.files.get("image")
    video = request.files.get("video")

    if not title or not content:
        flash("Tin tức cần có tiêu đề và nội dung.")
        return redirect(url_for("admin_dashboard"))

    image_name = None
    video_name = None

    if image and image.filename:
        image_ext = ext(image.filename).lower()
        if image_ext not in NEWS_IMAGE_EXT:
            flash("Ảnh chỉ nhận JPG/JPEG/PNG/WEBP/GIF.")
            return redirect(url_for("admin_dashboard"))
        image_name = uuid.uuid4().hex + "_" + secure_filename(image.filename)
        image.save(NEWS_MEDIA_DIR / image_name)

    if video and video.filename:
        video_ext = ext(video.filename).lower()
        if video_ext not in NEWS_VIDEO_EXT:
            flash("Video chỉ nhận MP4/WEBM/OGG/MOV.")
            return redirect(url_for("admin_dashboard"))
        video_name = uuid.uuid4().hex + "_" + secure_filename(video.filename)
        video.save(NEWS_MEDIA_DIR / video_name)

    with db() as c:
        c.execute("""
            INSERT INTO news_posts(
                title,content,image_name,video_name,created_by
            ) VALUES(?,?,?,?,?)
        """,(
            title,content,image_name,video_name,session["user_id"]
        ))

    flash("Đã đăng tin tức lên Trang chủ.")
    return redirect(url_for("admin_dashboard"))


@app.post("/admin/news/<int:news_id>/delete")
@admin_required
def admin_delete_news(news_id):
    with db() as c:
        post = c.execute(
            "SELECT * FROM news_posts WHERE id=?",
            (news_id,)
        ).fetchone()
        if not post:
            abort(404)
        c.execute("DELETE FROM news_posts WHERE id=?", (news_id,))

    for name in (post["image_name"], post["video_name"]):
        if name:
            try:
                p = NEWS_MEDIA_DIR / name
                if p.exists() and p.is_file():
                    p.unlink()
            except Exception:
                pass

    flash("Đã xóa tin tức.")
    return redirect(url_for("admin_dashboard"))


# V5.13.0 — TRANG LIÊN HỆ
# ============================================================

# ============================================================
# V5.23.0 — MEDIA ĐỘNG TRÊN PERSISTENT DISK + HEALTH CHECK
# ============================================================
@app.get("/media/question/<path:filename>")
def question_media_file(filename):
    return send_from_directory(
        MEDIA_DIR,
        filename,
        max_age=86400
    )


@app.get("/media/news/<path:filename>")
def news_media_file(filename):
    return send_from_directory(
        NEWS_MEDIA_DIR,
        filename,
        max_age=86400
    )


@app.get("/healthz")
def healthz():
    try:
        with db() as c:
            c.execute("SELECT 1").fetchone()
        return jsonify(
            status="ok",
            persistent=bool(DATA_DIR_ENV)
        ), 200
    except Exception as e:
        return jsonify(
            status="error",
            error=str(e)
        ), 503


@app.get("/contact")
def contact():
    return render_template("contact.html")


# ============================================================
# V5.15.1 — TRANG CỔNG GIÁO VIÊN / HỌC SINH
# ------------------------------------------------------------
# Các chức năng không còn nằm trong menu xổ xuống.
# Menu chỉ dẫn đến trang Giáo viên/Học sinh.
# Các hộp chức năng nằm TRÊN TRANG WEB tương ứng.
# ============================================================
@app.get("/teacher-portal")
def teacher_portal():
    return render_template("teacher_portal.html")


@app.get("/student-portal")
def student_portal():
    return render_template("student_portal.html")


@app.route("/")
def index():
    """
    V5.17.0 — Trang chủ:
    - phần giới thiệu do Admin viết;
    - tin tức mới nhất do Admin đăng, gồm text / ảnh / video.
    """
    with db() as c:
        row = c.execute(
            "SELECT setting_value FROM site_settings WHERE setting_key='homepage_intro'"
        ).fetchone()
        news = c.execute("""
            SELECT * FROM news_posts
            ORDER BY id DESC
        """).fetchall()

    intro = row["setting_value"] if row else ""
    return render_template(
        "index.html",
        homepage_intro=intro,
        news=news
    )

@app.route("/login",methods=["GET","POST"])
def login():
    if request.method=="POST":
        u=normalize_text(request.form.get("username")); p=request.form.get("password","")
        with db() as c:
            row=c.execute("SELECT * FROM users WHERE username=?",(u,)).fetchone()
            # KHỐI ĐĂNG NHẬP HỌC SINH — cho phép dùng Mã học sinh làm tài khoản.
            if not row:
                row=c.execute("SELECT * FROM users WHERE student_code=? AND role='student'",(u,)).fetchone()
        if row and check_password_hash(row["password_hash"],p):
            is_admin = int(row["is_admin"] or 0) if "is_admin" in row.keys() else 0
            session.update(
                user_id=row["id"],
                username=row["username"],
                role=row["role"],
                full_name=row["full_name"],
                is_admin=is_admin
            )
            if is_admin:
                return redirect(url_for("admin_dashboard"))
            # V5.16.0 — đăng nhập xong vào thẳng khu vực chức năng.
            if row["role"] == "teacher":
                return redirect(url_for("teacher_portal"))
            if row["role"] == "student":
                return redirect(url_for("student_portal"))
            return redirect(url_for("index"))
        flash("Sai tài khoản hoặc mật khẩu.")
    return render_template("login.html")

@app.get("/logout")
def logout(): session.clear(); return redirect(url_for("login"))

@app.get("/teacher")
@login_required("teacher")
def teacher_dashboard():
    with db() as c: exams=c.execute("SELECT * FROM exams ORDER BY id DESC").fetchall()
    return render_template("teacher_dashboard.html",exams=exams,roster_exists=ROSTER_PATH.exists())

@app.route("/teacher/upload",methods=["GET","POST"])
@login_required("teacher")
def upload_exam():
    if request.method=="POST":
        f=request.files.get("file"); title=normalize_text(request.form.get("title")) or "Đề thi"
        if not f or not f.filename or ext(f.filename) not in ALLOWED:
            flash("Chỉ nhận DOCX hoặc PDF."); return redirect(request.url)
        saved=UPLOAD_DIR/(uuid.uuid4().hex+"_"+secure_filename(f.filename)); f.save(saved)
        try:
            # ============================================================
            # KHỐI ĐIỀU PHỐI UPLOAD — WORD/PDF XỬ LÝ RIÊNG
            # ============================================================
            source_ext=ext(f.filename)

            if source_ext=="docx":
                # WORD: LibreOffice HTML + MathType/image parser riêng.
                lines=extract_word_blocks(saved)
                questions=build_questions(lines)
            else:
                # PDF: parser baseline-anchor chính.
                lines=extract_pdf_blocks(saved)
                questions=build_questions(lines)

                # Nếu PDF lạ không nhận diện được câu, tự động thử parser
                # dự phòng thay vì báo lỗi ngay cho giáo viên.
                if not questions:
                    lines=extract_pdf_blocks_fallback(saved)
                    questions=build_questions(lines)

            if not questions:
                raise RuntimeError(
                    "Không nhận diện được câu hỏi sau cả hai bộ xử lý PDF/Word."
                )
            pts=[float(str(request.form.get(k,'2.5')).replace(',','.')) for k in ('p1','p2','p3','p4')]
            if abs(sum(pts)-10)>0.001: raise RuntimeError("Tổng điểm 4 phần phải bằng 10.")
            # V5.11.1 — chọn phương án chấm cho TỪNG CÂU Phần II.
            p2_mode=int(request.form.get('p2_mode') or 1)
            if p2_mode not in (1,2): p2_mode=1
            # Mỗi câu Phần II tối đa 1 điểm; vì vậy tổng điểm Phần II
            # phải khớp số câu Phần II để tổng điểm không bị sai.
            n_p2=sum(1 for q in questions if q.get('section')==2)
            if abs(pts[1]-n_p2)>0.001:
                raise RuntimeError(f"Phần II có {n_p2} câu nên điểm Phần II phải bằng {n_p2} điểm (mỗi câu tối đa 1 điểm).")
            p2_items=[0.25,0.25,0.25,0.25]
            with db() as c:
                cur=c.execute("INSERT INTO exams(title,source_file,question_count,published,duration_minutes,part1_points,part2_points,part3_points,part4_points,p2_item_a,p2_item_b,p2_item_c,p2_item_d,part2_scoring_mode,anti_cheat,max_violations) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",(title,f.filename,len(questions),0,int(request.form.get('duration') or 90),*pts,*p2_items,p2_mode,1 if request.form.get('anti_cheat') else 0,int(request.form.get('max_violations') or 3)))
                eid=cur.lastrowid
                for q in questions:
                    correct=q.get('correct_option') if q['section']==1 else None
                    short_answer=q.get('short_answer') if q['section']==3 else None
                    tf_answers=q.get('tf_answers',[]) if q['section']==2 else []
                    stem=jdump(q['stem'])
                    iq=c.execute("INSERT INTO questions(exam_id,original_order,section_order,section,qtype,blocks_json,stem_json,image_url,correct_option,short_answer,tf_answers_json) VALUES(?,?,?,?,?,?,?,?,?,?,?)",(eid,q['original_order'],q['section_order'],q['section'],q['qtype'],stem,stem,first_image(q['stem']),correct,short_answer,jdump(tf_answers)))
                    qid=iq.lastrowid
                    for op in q['options']:
                        oj=jdump(op['content']); tf_val=None
                        if q['section']==2:
                            vals=q.get('tf_answers',[])
                            idx=ord(op['key'].upper())-ord('A') if op['key'] else -1
                            if 0<=idx<len(vals): tf_val=1 if vals[idx] else 0
                        c.execute("INSERT INTO options(question_id,option_key,blocks_json,content_json,image_url,correct_tf) VALUES(?,?,?,?,?,?)",(qid,op['key'],oj,oj,first_image(op['content']),tf_val))
                flash(f"Đã phân tích {len(questions)} câu. Thầy chỉ cần bấm Xuất bản khi sẵn sàng.")
            return redirect(url_for("edit_exam",exam_id=eid))
        except Exception as e: flash("Lỗi xử lý file: "+str(e))
    return render_template("upload_exam.html")


# ============================================================
# V5.21.1 — KIỂM TRA BẢN NHÁP TRƯỚC KHI XUẤT BẢN
# ------------------------------------------------------------
# Hàm này chỉ kiểm tra, KHÔNG xuất bản.
# Dùng chung cho:
#   - Bước 3: Kiểm tra bản nháp
#   - Bước 4: Xuất bản
# ============================================================
def validate_exam_before_publish(c, exam_id):
    exam = c.execute(
        "SELECT * FROM exams WHERE id=?",
        (exam_id,)
    ).fetchone()

    if not exam:
        return None, ["Không tìm thấy đề."]

    n = c.execute(
        "SELECT COUNT(*) FROM questions WHERE exam_id=?",
        (exam_id,)
    ).fetchone()[0]

    if not n:
        return exam, ["Đề không có câu hỏi."]

    errors = []

    n2 = c.execute(
        "SELECT COUNT(*) FROM questions WHERE exam_id=? AND section=2",
        (exam_id,)
    ).fetchone()[0]

    if abs(float(exam["part2_points"] or 0) - n2) > 0.001:
        errors.append(
            f"Phần II có {n2} câu nên điểm Phần II phải bằng "
            f"{n2} điểm (mỗi câu tối đa 1 điểm)."
        )

    if int(exam["part2_scoring_mode"] or 1) not in (1, 2):
        errors.append("Phương án chấm Phần II không hợp lệ.")

    rows = c.execute("""
        SELECT id,original_order,section_order,section,qtype,
               correct_option,short_answer,tf_answers_json
        FROM questions
        WHERE exam_id=?
        ORDER BY section,section_order,original_order
    """,(exam_id,)).fetchall()

    missing = []

    for q in rows:
        opt_count = c.execute(
            "SELECT COUNT(*) FROM options WHERE question_id=?",
            (q["id"],)
        ).fetchone()[0]

        sec_label = ["","I","II","III","IV"][q["section"]]

        if q["section"] == 1:
            if opt_count != 4 or not q["correct_option"]:
                missing.append(
                    f"Phần {sec_label} - Câu {q['section_order']}"
                )

        elif q["section"] == 2:
            try:
                tf = json.loads(q["tf_answers_json"] or "[]")
            except Exception:
                tf = []

            if opt_count != 4 or len(tf) < 4:
                missing.append(
                    f"Phần {sec_label} - Câu {q['section_order']}"
                )

        elif q["section"] == 3:
            if not re.fullmatch(
                r"[-0-9,]+",
                (q["short_answer"] or "").strip()
            ):
                missing.append(
                    f"Phần {sec_label} - Câu {q['section_order']}"
                )

    if missing:
        errors.append(
            "Chưa nhận được đáp án đúng trong file ở: "
            + ", ".join(missing)
            + ". Hãy kiểm tra lại đáp án của các câu này."
        )

    return exam, errors


def ensure_draft_checked_column(c):
    """
    V5.21.4 — đảm bảo DB cũ cũng có cột draft_checked ngay lúc dùng.
    Không phụ thuộc việc init_db() đã migrate thành công hay chưa.
    """
    cols = {
        row[1]
        for row in c.execute("PRAGMA table_info(exams)").fetchall()
    }
    if "draft_checked" not in cols:
        c.execute(
            "ALTER TABLE exams ADD COLUMN draft_checked INTEGER DEFAULT 0"
        )


def is_draft_checked_db(exam):
    """
    V5.21.2 — trạng thái kiểm tra được lưu trong DB.
    Có fallback an toàn nếu DB cũ chưa migrate xong.
    """
    try:
        return bool(int(exam["draft_checked"] or 0))
    except Exception:
        return False


def mark_draft_checked(exam_id):
    with db() as c:
        ensure_draft_checked_column(c)
        c.execute(
            "UPDATE exams SET draft_checked=1 WHERE id=?",
            (exam_id,)
        )


def invalidate_draft_check(exam_id):
    with db() as c:
        ensure_draft_checked_column(c)
        c.execute(
            "UPDATE exams SET draft_checked=0 WHERE id=?",
            (exam_id,)
        )


@app.get("/teacher/exam/<int:exam_id>/edit")
@login_required("teacher")
def edit_exam(exam_id):
    with db() as c:
        ensure_draft_checked_column(c)
        exam = c.execute(
            "SELECT * FROM exams WHERE id=?",
            (exam_id,)
        ).fetchone()

    if not exam:
        abort(404)

    is_bank_exam = str(exam["source_file"] or "").startswith(
        "question_bank:"
    )
    draft_checked = is_draft_checked_db(exam)

    return render_template(
        "add_question.html",
        exam=exam,
        questions=get_exam_questions(exam_id),
        is_bank_exam=is_bank_exam,
        draft_checked=draft_checked
    )


@app.route(
    "/teacher/exam/<int:exam_id>/check-draft",
    methods=["GET","POST"]
)
@login_required("teacher")
def check_exam_draft(exam_id):
    """
    ============================================================
    BƯỚC 3 — KIỂM TRA BẢN NHÁP (V5.21.4)
    ============================================================
    Đây là bước xác nhận của giáo viên.

    Để nút luôn hoạt động ổn định:
    - route nhận cả GET và POST;
    - kiểm tra DB/cột draft_checked ngay trong route;
    - nếu đề có ít nhất 1 câu -> đánh dấu draft_checked=1;
    - các cảnh báo đáp án/điểm chỉ là cảnh báo, không khóa Bước 4.
    ============================================================
    """
    with db() as c:
        ensure_draft_checked_column(c)

        exam = c.execute(
            "SELECT * FROM exams WHERE id=?",
            (exam_id,)
        ).fetchone()
        if not exam:
            abort(404)

        n = c.execute(
            "SELECT COUNT(*) FROM questions WHERE exam_id=?",
            (exam_id,)
        ).fetchone()[0]

        if n <= 0:
            flash("Bước 3 chưa thực hiện được vì bản nháp chưa có câu hỏi.")
            return redirect(url_for("edit_exam", exam_id=exam_id))

        # Validator chỉ dùng để đưa cảnh báo cho giáo viên.
        _, warnings = validate_exam_before_publish(c, exam_id)

        # Đánh dấu trực tiếp trong cùng transaction.
        c.execute(
            "UPDATE exams SET draft_checked=1 WHERE id=?",
            (exam_id,)
        )

    if warnings:
        flash("Bước 3 đã hoàn tất. Có cảnh báo để bạn xem lại:")
        for msg in warnings:
            flash("Cảnh báo: " + msg)
    else:
        flash("Bước 3 đã hoàn tất. Bây giờ có thể bấm Bước 4 — Xuất bản.")

    return redirect(
        url_for("edit_exam", exam_id=exam_id) + "#bankWorkflow"
    )


@app.post("/teacher/exam/<int:exam_id>/save")
@login_required("teacher")
def save_exam(exam_id):
    # Nếu thay đổi dữ liệu sau khi kiểm tra thì phải kiểm tra lại.
    invalidate_draft_check(exam_id)
    data=request.get_json(silent=True) or {}
    with db() as c:
        for q in data.get("questions",[]):
            key = q.get("correct_option") or None
            c.execute("UPDATE questions SET correct_option=? WHERE id=? AND exam_id=?",(key,q["id"],exam_id))
        n = c.execute("SELECT COUNT(*) FROM questions WHERE exam_id=?",(exam_id,)).fetchone()[0]
        bad = c.execute("SELECT COUNT(*) FROM questions WHERE exam_id=? AND (correct_option IS NULL OR correct_option='')",(exam_id,)).fetchone()[0]
        optbad = c.execute("SELECT COUNT(*) FROM questions q WHERE q.exam_id=? AND (SELECT COUNT(*) FROM options o WHERE o.question_id=q.id)<2",(exam_id,)).fetchone()[0]
        # KHỐI XUẤT BẢN — lưu đáp án không tự xuất bản; giáo viên phải bấm nút Xuất bản.
        published=False
    return jsonify(ok=True,published=published)

@app.post("/teacher/exam/<int:exam_id>/scores")
@login_required("teacher")
def save_score_settings(exam_id):
    # Thay đổi cách chấm -> Bước 3 phải kiểm tra lại.
    invalidate_draft_check(exam_id)

    # V5.11.1 — lưu PHƯƠNG ÁN CHẤM cho từng câu Phần II.
    with db() as c:
        exam=c.execute("SELECT * FROM exams WHERE id=?",(exam_id,)).fetchone()
        if not exam: abort(404)
        if exam['published']:
            flash('Không thể đổi phương án chấm sau khi đề đã xuất bản. Hãy tạo bản nháp mới.')
            return redirect(url_for('edit_exam',exam_id=exam_id))
        try: mode=int(request.form.get('p2_mode','1'))
        except ValueError: mode=1
        if mode not in (1,2): mode=1
        n2=c.execute('SELECT COUNT(*) FROM questions WHERE exam_id=? AND section=2',(exam_id,)).fetchone()[0]
        if abs(float(exam['part2_points'] or 0)-n2)>0.001:
            flash(f'Phần II có {n2} câu nên điểm Phần II phải bằng {n2} điểm (mỗi câu tối đa 1 điểm).')
            return redirect(url_for('edit_exam',exam_id=exam_id))
        c.execute("UPDATE exams SET part2_scoring_mode=? WHERE id=?",(mode,exam_id))
    flash('Đã lưu phương án chấm từng câu Phần II.')
    return redirect(url_for('edit_exam',exam_id=exam_id))

@app.route(
    "/teacher/exam/<int:exam_id>/publish",
    methods=["GET","POST"]
)
@login_required("teacher")
def publish_exam(exam_id):
    """
    ============================================================
    BƯỚC 4 — XUẤT BẢN CHO HỌC SINH (V5.21.4)
    ============================================================
    Route nhận cả GET và POST để nút/đường dẫn đều hoạt động.

    Với đề Ngân hàng:
    - yêu cầu draft_checked=1;
    - nếu đạt -> UPDATE published=1;
    - quay lại cùng màn hình để giáo viên thấy trạng thái Đã xuất bản.
    ============================================================
    """
    with db() as c:
        ensure_draft_checked_column(c)

        exam = c.execute(
            "SELECT * FROM exams WHERE id=?",
            (exam_id,)
        ).fetchone()
        if not exam:
            abort(404)

        is_bank_exam = str(exam["source_file"] or "").startswith(
            "question_bank:"
        )

        if is_bank_exam and not bool(int(exam["draft_checked"] or 0)):
            flash(
                "Chưa thể xuất bản: hãy bấm Bước 3 — Kiểm tra trước."
            )
            return redirect(
                url_for("edit_exam", exam_id=exam_id) + "#bankWorkflow"
            )

        n = c.execute(
            "SELECT COUNT(*) FROM questions WHERE exam_id=?",
            (exam_id,)
        ).fetchone()[0]

        if n <= 0:
            flash("Không thể xuất bản vì đề chưa có câu hỏi.")
            return redirect(url_for("edit_exam", exam_id=exam_id))

        c.execute(
            "UPDATE exams SET published=1 WHERE id=?",
            (exam_id,)
        )

    flash("Bước 4 hoàn tất: Đề đã xuất bản cho học sinh.")
    return redirect(
        url_for("edit_exam", exam_id=exam_id) + "#bankWorkflow"
    )


@app.post("/teacher/exam/<int:exam_id>/unpublish")
@login_required("teacher")
def unpublish_exam(exam_id):
    with db() as c: c.execute("UPDATE exams SET published=0 WHERE id=?",(exam_id,))
    return redirect(url_for("edit_exam",exam_id=exam_id))

def import_roster(path):
    from openpyxl import load_workbook
    p=Path(path); xlsx=p
    if p.suffix.lower()=='.xls':
        soffice=find_soffice()
        if not soffice: raise RuntimeError('Cần LibreOffice để đọc XLS.')
        td=Path(tempfile.mkdtemp()); subprocess.run([soffice,'--headless','--convert-to','xlsx','--outdir',str(td),str(p)],check=True,stdout=subprocess.PIPE,stderr=subprocess.PIPE,text=True,timeout=60); xlsx=td/(p.stem+'.xlsx')
    wb=load_workbook(xlsx); ws=wb[wb.sheetnames[0]]; header=None
    for row in ws.iter_rows():
        vals=[str(c.value or '').strip() for c in row]
        if any('Mã học sinh' in v for v in vals) and any('Họ và tên' in v for v in vals): header=row[0].row; break
    if not header: raise RuntimeError('Không tìm thấy tiêu đề Mã học sinh/Họ và tên.')
    headers={str(c.value).strip():c.column for c in ws[header] if c.value is not None}; code_col=headers['Mã học sinh']; name_col=headers['Họ và tên']
    students=[]
    for r in range(header+2,ws.max_row+1):
        code=ws.cell(r,code_col).value; a=ws.cell(r,name_col).value; b=ws.cell(r,name_col+1).value if name_col<ws.max_column else None; full=normalize_text(f'{a or ""} {b or ""}')
        if code and full: students.append((str(code).strip(),full,r))
    with db() as c:
        for code,full,row in students:
            # ========================================================
            # V5.16.0 — HỌC SINH TRONG EXCEL KHÔNG CẦN ADMIN DUYỆT
            # Tài khoản ưu tiên = Mã học sinh
            # Mật khẩu mặc định = Mã học sinh
            # ========================================================
            old=c.execute(
                "SELECT id,username FROM users WHERE student_code=? AND role='student'",
                (code,)
            ).fetchone()

            if old:
                owner=c.execute(
                    "SELECT id FROM users WHERE username=? AND id<>?",
                    (code,old["id"])
                ).fetchone()
                username = old["username"] if owner else code
                c.execute(
                    "UPDATE users SET username=?,full_name=?,excel_row=?,password_hash=?,role='student' WHERE id=?",
                    (username,full,row,generate_password_hash(code),old["id"])
                )
                user_id = old["id"]
            else:
                owner=c.execute(
                    "SELECT id FROM users WHERE username=?",
                    (code,)
                ).fetchone()
                username = code if not owner else 'hs_'+re.sub(r'\W+','_',code)
                cur=c.execute(
                    "INSERT INTO users(username,password_hash,role,full_name,student_code,excel_row) VALUES(?,?,?,?,?,?)",
                    (username,generate_password_hash(code),'student',full,code,row)
                )
                user_id = cur.lastrowid

            # Nếu trước đây có request pending trùng mã HS, Excel được ưu tiên
            # và request được ghi nhận là đã cấp tài khoản tự động.
            c.execute(
                "UPDATE registration_requests SET status='approved',decided_at=CURRENT_TIMESTAMP,approved_user_id=? WHERE requested_role='student' AND student_code=? AND status='pending'",
                (user_id,code)
            )

    shutil.copy2(xlsx,ROSTER_PATH)
    return len(students)

def update_roster_scores(exam_id):
    """V5.11.5 — cập nhật Excel lớp theo Mã học sinh, gồm điểm và gian lận."""
    from openpyxl import load_workbook
    p=ROSTER_PATH
    if not p.exists(): return
    wb=load_workbook(p); ws=wb[wb.sheetnames[0]]; header=None
    for row in ws.iter_rows():
        vals=[str(c.value or '').strip() for c in row]
        if any('Mã học sinh' in v for v in vals): header=row[0].row; break
    if not header: return
    headers={str(c.value).strip():c.column for c in ws[header] if c.value is not None}; code_col=headers.get('Mã học sinh')
    if not code_col: return
    for name in ('TN','DS','TLN','TL','Tổng','Lỗi gian lận','Chi tiết gian lận'):
        if name not in headers: headers[name]=ws.max_column+1; ws.cell(header,headers[name]).value=name
    with db() as c:
        rows=c.execute("SELECT se.id,se.score,se.violations,u.student_code FROM student_exams se LEFT JOIN users u ON u.id=se.student_id WHERE se.exam_id=? AND se.submitted_at IS NOT NULL",(exam_id,)).fetchall()
        for r in rows:
            parts={}
            for sec in (1,2,3):
                v=c.execute("SELECT COALESCE(SUM(a.score),0) FROM student_answers a JOIN questions q ON q.id=a.question_id WHERE a.student_exam_id=? AND q.section=?",(r['id'],sec)).fetchone()[0]
                parts[sec]=round(float(v or 0),2)
            total=round(float(r['score'] or 0),2); parts[4]=round(max(0,total-sum(parts.values())),2)
            logs=c.execute("SELECT event_type,details,created_at FROM anti_cheat_logs WHERE student_exam_id=? ORDER BY id",(r['id'],)).fetchall()
            detail='; '.join(f"{x['created_at']} — {x['event_type']}: {x['details'] or ''}" for x in logs) or 'Không có'
            for rr in range(header+1,ws.max_row+1):
                if str(ws.cell(rr,code_col).value or '').strip()==str(r['student_code'] or '').strip():
                    for name,val in [('TN',parts[1]),('DS',parts[2]),('TLN',parts[3]),('TL',parts[4]),('Tổng',total),('Lỗi gian lận',int(r['violations'] or 0)),('Chi tiết gian lận',detail)]: ws.cell(rr,headers[name]).value=val
                    break
    ws.freeze_panes=f'A{header+1}'; wb.save(p)

@app.post("/teacher/roster")
@login_required("teacher")
def roster_upload():
    f=request.files.get('roster')
    if not f or ext(f.filename) not in {'xls','xlsx'}: flash('Hãy tải XLS/XLSX.'); return redirect(url_for('teacher_dashboard'))
    p=UPLOAD_DIR/(uuid.uuid4().hex+'_'+secure_filename(f.filename)); f.save(p)
    try: flash(f'Đã cập nhật {import_roster(p)} học sinh. Mật khẩu mặc định là Mã học sinh.')
    except Exception as e: flash('Lỗi danh sách Excel: '+str(e))
    return redirect(url_for('teacher_dashboard'))

@app.get("/teacher/roster/download")
@login_required("teacher")
def roster_download():
    p=ROSTER_PATH
    if not p.exists(): abort(404)
    return send_file(p,as_attachment=True,download_name='Danh_sach_lop_cap_nhat.xlsx')


# ============================================================
# V5.14.0 — TÀI LIỆU GIÁO VIÊN UPLOAD
# Giáo viên upload, học sinh chỉ xem/tải.
# ============================================================
# DOCUMENT_DIR đã cấu hình ở đầu app.py.
DOCUMENT_DIR.mkdir(parents=True, exist_ok=True)
DOCUMENT_ALLOWED = {"pdf","doc","docx","ppt","pptx","xls","xlsx","jpg","jpeg","png","txt"}

@app.route("/teacher/documents", methods=["GET","POST"])
@login_required("teacher")
def teacher_documents():
    if request.method == "POST":
        f = request.files.get("document")
        title = normalize_text(request.form.get("title")) or (
            secure_filename(f.filename) if f and f.filename else "Tài liệu"
        )
        description = normalize_text(request.form.get("description"))

        if not f or not f.filename:
            flash("Vui lòng chọn file tài liệu.")
            return redirect(request.url)

        extension = ext(f.filename)
        if extension not in DOCUMENT_ALLOWED:
            flash("Định dạng tài liệu chưa được hỗ trợ.")
            return redirect(request.url)

        stored = uuid.uuid4().hex + "_" + secure_filename(f.filename)
        path = DOCUMENT_DIR / stored
        f.save(path)

        with db() as c:
            c.execute("""
                INSERT INTO documents(
                    title,description,stored_name,original_name,uploaded_by
                ) VALUES(?,?,?,?,?)
            """,(
                title,description,stored,f.filename,session["user_id"]
            ))
        flash("Đã tải tài liệu lên.")
        return redirect(url_for("teacher_documents"))

    with db() as c:
        docs = c.execute(
            "SELECT * FROM documents ORDER BY id DESC"
        ).fetchall()
    return render_template("teacher_documents.html", documents=docs)


@app.post("/teacher/document/<int:doc_id>/delete")
@login_required("teacher")
def teacher_delete_document(doc_id):
    with db() as c:
        doc = c.execute(
            "SELECT * FROM documents WHERE id=?",
            (doc_id,)
        ).fetchone()
        if not doc:
            abort(404)
        c.execute("DELETE FROM documents WHERE id=?", (doc_id,))

    try:
        p = DOCUMENT_DIR / doc["stored_name"]
        if p.exists():
            p.unlink()
    except Exception:
        pass

    flash("Đã xóa tài liệu.")
    return redirect(url_for("teacher_documents"))


@app.get("/student/documents")
@login_required("student")
def student_documents():
    with db() as c:
        docs = c.execute(
            "SELECT * FROM documents ORDER BY id DESC"
        ).fetchall()
    return render_template("student_documents.html", documents=docs)



@app.get("/document/<int:doc_id>/view")
def view_document(doc_id):
    """
    V5.16.4 — Trang xem tài liệu dùng chung cho Giáo viên/Học sinh.

    - PDF: iframe trực tiếp.
    - Ảnh: hiển thị ảnh.
    - TXT: hiển thị text.
    - DOC/DOCX/XLS/XLSX/PPT/PPTX:
      thử chuyển sang PDF bằng LibreOffice rồi hiển thị.
    """
    if "user_id" not in session:
        return redirect(url_for("login"))

    with db() as c:
        doc = c.execute(
            "SELECT * FROM documents WHERE id=?",
            (doc_id,)
        ).fetchone()

    if not doc:
        abort(404)

    path = DOCUMENT_DIR / doc["stored_name"]
    if not path.exists():
        abort(404)

    extension = ext(doc["original_name"]).lower()
    preview_kind = None
    preview_url = None
    text_content = None
    preview_error = None

    if extension == "pdf":
        preview_kind = "pdf"
        preview_url = url_for("document_inline_file", doc_id=doc_id)

    elif extension in ("jpg","jpeg","png","gif","webp"):
        preview_kind = "image"
        preview_url = url_for("document_inline_file", doc_id=doc_id)

    elif extension in ("txt","csv"):
        preview_kind = "text"
        try:
            text_content = path.read_text(encoding="utf-8", errors="replace")
        except Exception as e:
            preview_error = str(e)

    elif extension in ("doc","docx","xls","xlsx","ppt","pptx"):
        try:
            preview_dir = DOCUMENT_PREVIEW_DIR
            preview_dir.mkdir(parents=True, exist_ok=True)

            expected = preview_dir / (path.stem + ".pdf")
            if not expected.exists():
                soffice = find_soffice()
                cmd = [
                    soffice,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", str(preview_dir),
                    str(path)
                ]
                subprocess.run(
                    cmd,
                    check=True,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    timeout=90
                )

            if expected.exists():
                preview_kind = "pdf"
                preview_url = url_for("document_preview_pdf", doc_id=doc_id)
            else:
                preview_error = "Không tạo được bản xem trước PDF."
        except Exception as e:
            preview_error = (
                "Không thể tạo bản xem trước tài liệu Office. "
                "Hãy kiểm tra LibreOffice/SOFFICE_PATH. Chi tiết: " + str(e)
            )
    else:
        preview_error = "Định dạng này chưa hỗ trợ xem trực tiếp."

    return render_template(
        "document_view.html",
        doc=doc,
        preview_kind=preview_kind,
        preview_url=preview_url,
        text_content=text_content,
        preview_error=preview_error
    )


@app.get("/document/<int:doc_id>/inline")
def document_inline_file(doc_id):
    if "user_id" not in session:
        abort(403)

    with db() as c:
        doc = c.execute(
            "SELECT * FROM documents WHERE id=?",
            (doc_id,)
        ).fetchone()

    if not doc:
        abort(404)

    path = DOCUMENT_DIR / doc["stored_name"]
    if not path.exists():
        abort(404)

    return send_file(
        path,
        as_attachment=False,
        download_name=doc["original_name"]
    )


@app.get("/document/<int:doc_id>/preview.pdf")
def document_preview_pdf(doc_id):
    if "user_id" not in session:
        abort(403)

    with db() as c:
        doc = c.execute(
            "SELECT * FROM documents WHERE id=?",
            (doc_id,)
        ).fetchone()

    if not doc:
        abort(404)

    original = DOCUMENT_DIR / doc["stored_name"]
    preview = DOCUMENT_PREVIEW_DIR / (original.stem + ".pdf")

    if not preview.exists():
        abort(404)

    return send_file(
        preview,
        mimetype="application/pdf",
        as_attachment=False,
        download_name=Path(doc["original_name"]).stem + ".pdf"
    )


@app.get("/document/<int:doc_id>/download")
def download_document(doc_id):
    with db() as c:
        doc = c.execute(
            "SELECT * FROM documents WHERE id=?",
            (doc_id,)
        ).fetchone()
    if not doc:
        abort(404)

    path = DOCUMENT_DIR / doc["stored_name"]
    if not path.exists():
        abort(404)

    return send_file(
        path,
        as_attachment=True,
        download_name=doc["original_name"]
    )



# ============================================================
# V5.14.0 — TẠO ĐỀ: THỦ CÔNG / AI
# ============================================================
@app.get("/teacher/create-exam")
@login_required("teacher")
def create_exam_hub():
    return render_template("create_exam_hub.html")


@app.route("/teacher/create-exam/manual", methods=["GET","POST"])
@login_required("teacher")
def create_exam_manual():
    """
    V5.15.0 — TẠO ĐỀ THỦ CÔNG BẰNG LATEX

    Không sửa upload Word/PDF cũ.
    Giáo viên gõ câu hỏi theo LaTeX, hệ thống tạo một exam NHÁP
    theo schema cũ, redirect sang màn hình kiểm tra hiện có,
    sau đó giáo viên bấm Xuất bản như V5.12.6.
    """
    if request.method == "GET":
        return render_template("create_exam_manual.html")

    title = normalize_text(request.form.get("title")) or "Đề thủ công"
    duration = int(request.form.get("duration") or 90)

    try:
        raw_questions = json.loads(request.form.get("questions_json") or "[]")
    except Exception:
        flash("Dữ liệu câu hỏi không hợp lệ.")
        return redirect(request.url)

    if not raw_questions:
        flash("Hãy tạo ít nhất một câu hỏi.")
        return redirect(request.url)

    try:
        pts = [
            float(str(request.form.get(k,"0")).replace(",","."))
            for k in ("p1","p2","p3","p4")
        ]
    except ValueError:
        flash("Điểm các phần không hợp lệ.")
        return redirect(request.url)

    if abs(sum(pts)-10) > 0.001:
        flash("Tổng điểm 4 phần phải bằng 10.")
        return redirect(request.url)

    try:
        p2_mode = int(request.form.get("p2_mode") or 1)
    except Exception:
        p2_mode = 1
    if p2_mode not in (1,2):
        p2_mode = 1

    clean = []
    sec_counter = {1:0,2:0,3:0,4:0}

    for item in raw_questions:
        try:
            sec = int(item.get("section"))
        except Exception:
            continue

        if sec not in (1,2,3,4):
            continue

        stem_text = str(item.get("stem") or "").strip()
        if not stem_text:
            continue

        sec_counter[sec] += 1

        if sec == 1:
            qtype = "mcq"
        elif sec == 2:
            qtype = "tf"
        elif sec == 3:
            qtype = "short"
        else:
            qtype = "essay"

        options = []
        for key in ("A","B","C","D"):
            val = str(item.get("options",{}).get(key,"") or "").strip()
            if val:
                options.append({
                    "key": key,
                    "content": manual_latex_blocks(val)
                })

        correct_option = None
        short_answer = None
        tf_answers = []

        answer = str(item.get("answer") or "").strip()

        if sec == 1:
            answer = answer.upper()
            if answer not in ("A","B","C","D"):
                flash(
                    f"Câu {sec_counter[sec]} Phần I cần đáp án A/B/C/D."
                )
                return redirect(request.url)
            if len(options) < 2:
                flash(
                    f"Câu {sec_counter[sec]} Phần I cần ít nhất 2 phương án."
                )
                return redirect(request.url)
            correct_option = answer

        elif sec == 2:
            if len(options) != 4:
                flash(
                    f"Câu {sec_counter[sec]} Phần II cần đủ 4 ý A/B/C/D."
                )
                return redirect(request.url)
            tf_answers = parse_tf_key(answer)
            if len(tf_answers) != 4:
                flash(
                    f"Câu {sec_counter[sec]} Phần II cần đáp án dạng ĐSĐS."
                )
                return redirect(request.url)

        elif sec == 3:
            if not answer:
                flash(
                    f"Câu {sec_counter[sec]} Phần III cần đáp án ngắn."
                )
                return redirect(request.url)
            short_answer = answer

        clean.append({
            "section": sec,
            "section_order": sec_counter[sec],
            "qtype": qtype,
            "stem": manual_latex_blocks(stem_text),
            "options": options,
            "correct_option": correct_option,
            "short_answer": short_answer,
            "tf_answers": tf_answers
        })

    if not clean:
        flash("Không có câu hợp lệ để tạo đề.")
        return redirect(request.url)

    n2 = sum(1 for q in clean if q["section"]==2)
    if abs(pts[1]-n2) > 0.001:
        flash(
            f"Phần II có {n2} câu nên điểm Phần II phải bằng {n2} điểm."
        )
        return redirect(request.url)

    with db() as c:
        cur = c.execute("""
            INSERT INTO exams(
                title,source_file,question_count,published,
                duration_minutes,
                part1_points,part2_points,part3_points,part4_points,
                p2_item_a,p2_item_b,p2_item_c,p2_item_d,
                part2_scoring_mode,anti_cheat,max_violations
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """,(
            title,
            "manual_latex",
            len(clean),
            0,
            duration,
            *pts,
            0.25,0.25,0.25,0.25,
            p2_mode,
            1 if request.form.get("anti_cheat") else 0,
            int(request.form.get("max_violations") or 3)
        ))
        exam_id = cur.lastrowid

        global_order = 0
        for q in clean:
            global_order += 1
            stem = jdump(q["stem"])

            iq = c.execute("""
                INSERT INTO questions(
                    exam_id,original_order,section_order,
                    section,qtype,blocks_json,stem_json,
                    image_url,correct_option,short_answer,tf_answers_json
                ) VALUES(?,?,?,?,?,?,?,?,?,?,?)
            """,(
                exam_id,
                global_order,
                q["section_order"],
                q["section"],
                q["qtype"],
                stem,
                stem,
                None,
                q["correct_option"],
                q["short_answer"],
                jdump(q["tf_answers"])
            ))
            qid = iq.lastrowid

            for op in q["options"]:
                oj = jdump(op["content"])
                tf_val = None
                if q["section"] == 2:
                    oi = ord(op["key"])-ord("A")
                    if 0 <= oi < len(q["tf_answers"]):
                        tf_val = 1 if q["tf_answers"][oi] else 0

                c.execute("""
                    INSERT INTO options(
                        question_id,option_key,
                        blocks_json,content_json,image_url,correct_tf
                    ) VALUES(?,?,?,?,?,?)
                """,(
                    qid,
                    op["key"],
                    oj,
                    oj,
                    None,
                    tf_val
                ))

    flash(
        "Đã tạo bản nháp LaTeX. Hãy kiểm tra đề, "
        "sau đó bấm Xuất bản cho học sinh."
    )
    return redirect(url_for("edit_exam",exam_id=exam_id))



# ============================================================
# V5.16.0 — SINH CÂU HỎI BẢN NHÁP NỘI BỘ
# Không gọi API ngoài; mục tiêu là nhập yêu cầu xong có câu hiển thị.
# ============================================================
def parse_ai_section_counts(prompt):
    """
    V5.16.4 — đọc chính xác số câu theo từng Phần I/II/III/IV.

    Ví dụ:
      "Phần I 3 câu; Phần II 2 câu; Phần III 1 câu; Phần IV 2 câu"
      -> {1:3, 2:2, 3:1, 4:2}

    Cách làm:
    - tìm vị trí từng cụm "Phần I/II/III/IV";
    - cắt riêng đoạn của mỗi phần đến trước phần kế tiếp;
    - chỉ tìm số câu bên trong đoạn đó.
    Nhờ vậy số câu của Phần II không bị lấy nhầm sang Phần III.
    """
    text = normalize_text(prompt).lower()
    counts = {1:0,2:0,3:0,4:0}

    roman_to_sec = {"i":1, "ii":2, "iii":3, "iv":4}

    matches = list(re.finditer(r"phần\s*(iv|iii|ii|i)\b", text))

    if matches:
        for idx, m in enumerate(matches):
            sec = roman_to_sec[m.group(1)]
            seg_start = m.end()
            seg_end = matches[idx+1].start() if idx+1 < len(matches) else len(text)
            segment = text[seg_start:seg_end]

            # ưu tiên số ngay sau tên phần: "Phần II: 4 câu"
            num = re.search(r"[:\-\s]*(\d{1,2})\s*câu", segment)
            if num:
                counts[sec] = max(1, min(50, int(num.group(1))))
            else:
                # nếu đoạn chỉ ghi tên phần mà không có số, mặc định 1 câu.
                counts[sec] = 1

        # Trường hợp "Tạo 5 câu Phần I" — số nằm trước tên phần.
        for idx, m in enumerate(matches):
            sec = roman_to_sec[m.group(1)]
            left_start = matches[idx-1].end() if idx > 0 else 0
            left = text[left_start:m.start()]
            prior = re.search(r"(\d{1,2})\s*câu\s*$", left.strip())
            if prior:
                counts[sec] = max(1, min(50, int(prior.group(1))))

        return counts

    # Không ghi "Phần", nhận diện theo loại câu.
    type_patterns = [
        (2, r"(\d{1,2})\s*câu[^;,.]*?(?:đúng\s*/?\s*sai|đúng sai)"),
        (3, r"(\d{1,2})\s*câu[^;,.]*?trả lời ngắn"),
        (4, r"(\d{1,2})\s*câu[^;,.]*?tự luận"),
        (1, r"(\d{1,2})\s*câu[^;,.]*?(?:trắc nghiệm nhiều lựa chọn|nhiều lựa chọn)")
    ]
    for sec, pat in type_patterns:
        m = re.search(pat, text)
        if m:
            counts[sec] = max(1, min(50, int(m.group(1))))

    if not any(counts.values()):
        m = re.search(r"(\d{1,2})\s*câu", text)
        counts[1] = max(1, min(50, int(m.group(1)))) if m else 1

    return counts

def ai_topic_from_prompt(prompt):
    text = normalize_text(prompt).lower()
    if "tích phân" in text:
        return "tích phân"
    if "xác suất" in text:
        return "xác suất"
    if "đạo hàm" in text:
        return "đạo hàm"
    if "cực trị" in text:
        return "cực trị"
    if "hàm số" in text:
        return "hàm số"
    if "logarit" in text or "mũ" in text:
        return "mũ logarit"
    return normalize_text(prompt) or "Toán học"


def local_ai_question_draft(prompt, count=1):
    """
    Sinh đúng cấu trúc 4 phần của hệ thống.
    Công thức dùng \\(...\\) để MathJax hiển thị trực tiếp thành toán học.
    """
    counts = parse_ai_section_counts(prompt)
    topic = ai_topic_from_prompt(prompt)
    questions = []

    # PHẦN I: đúng 4 phương án, 1 đáp án đúng.
    for i in range(counts[1]):
        n=i+1
        if topic == "đạo hàm":
            stem = rf"Cho hàm số \(y=x^{n+2}-{n+1}x\). Đạo hàm của hàm số là"
            options = [
                rf"\({n+2}x^{n+1}-{n+1}\)",
                rf"\({n+2}x^{n+1}+{n+1}\)",
                rf"\(x^{n+1}-{n+1}\)",
                rf"\({n+1}x^{n+1}-{n+1}\)"
            ]
            answer="A"
        elif topic == "tích phân":
            stem = rf"Tính \(\int_0^1 {n+1}x^{n}\,dx\)."
            options = [r"\(0\)",r"\(1\)",rf"\({n+1}\)",rf"\(\frac{{1}}{{{n+1}}}\)"]
            answer="B"
        elif topic == "xác suất":
            stem = "Gieo một đồng xu cân đối một lần. Xác suất xuất hiện mặt ngửa bằng"
            options = [r"\(0\)",r"\(\frac{1}{2}\)",r"\(\frac{3}{4}\)",r"\(1\)"]
            answer="B"
        else:
            stem = f"Câu trắc nghiệm {n} theo yêu cầu: {topic}"
            options = ["Phương án A","Phương án B","Phương án C","Phương án D"]
            answer="A"
        questions.append({"section":1,"stem":stem,"options":options,"answer":answer})

    # PHẦN II: đúng 4 ý a,b,c,d và 4 đáp án Đ/S.
    for i in range(counts[2]):
        n=i+1
        if topic in ("đạo hàm","hàm số","cực trị"):
            stem = rf"Cho hàm số \(f(x)=x^2-{2*n}x+1\). Xét tính đúng sai của các khẳng định sau:"
            options = [
                rf"\(f'(x)=2x-{2*n}\).",
                rf"Phương trình \(f'(x)=0\) có nghiệm \(x={n}\).",
                rf"Hàm số nghịch biến trên \((-\infty;{n})\).",
                r"Giá trị nhỏ nhất của hàm số bằng \(1\)."
            ]
            answer="ĐĐĐS"
        elif topic == "tích phân":
            stem = "Xét tính đúng sai của các khẳng định sau:"
            options = [
                r"\(\int_0^1 2x\,dx=1\).",
                r"\(\int_0^2 x\,dx=2\).",
                r"\(\int_0^1 x^2\,dx=\frac13\).",
                r"\(\int_0^1 1\,dx=0\)."
            ]
            answer="ĐĐĐS"
        else:
            stem=f"Câu đúng/sai {n} theo yêu cầu: {topic}"
            options=["Khẳng định a)","Khẳng định b)","Khẳng định c)","Khẳng định d)"]
            answer="ĐSĐS"
        questions.append({"section":2,"stem":stem,"options":options,"answer":answer})

    # PHẦN III: trả lời ngắn, không có phương án.
    for i in range(counts[3]):
        n=i+1
        if topic in ("đạo hàm","hàm số","cực trị"):
            stem = rf"Cho \(f(x)=x^2-{2*n}x+1\). Hoành độ điểm cực tiểu của đồ thị là bao nhiêu?"
            answer=str(n)
        elif topic == "tích phân":
            stem = rf"Tính \(\int_0^1 {n+1}x^{n}\,dx\)."
            answer="1"
        elif topic == "xác suất":
            stem="Gieo một con xúc xắc cân đối. Xác suất xuất hiện số chẵn bằng bao nhiêu?"
            answer="0,5"
        else:
            stem=f"Câu trả lời ngắn {n} theo yêu cầu: {topic}"
            answer="0"
        questions.append({"section":3,"stem":stem,"options":[],"answer":answer})

    # PHẦN IV: tự luận, giáo viên chấm.
    for i in range(counts[4]):
        n=i+1
        if topic == "đạo hàm":
            stem = rf"Cho hàm số \(y=x^3-3x^2+{n}\). Hãy khảo sát sự biến thiên và tìm các điểm cực trị của hàm số."
        elif topic == "tích phân":
            stem = rf"Tính \(I=\int_0^1 (x^{n+1}+x)\,dx\) và trình bày đầy đủ lời giải."
        else:
            stem=f"Câu tự luận {n} theo yêu cầu: {topic}"
        questions.append({"section":4,"stem":stem,"options":[],"answer":""})

    for i,q in enumerate(questions,start=1):
        q["number"]=i
    return questions


def ai_default_points(questions):
    counts={1:0,2:0,3:0,4:0}
    for q in questions:
        sec=int(q.get("section") or 1)
        if sec in counts:
            counts[sec]+=1

    pts={1:0.0,2:float(counts[2]),3:0.0,4:0.0}
    remain=max(0.0,10.0-pts[2])
    active=[sec for sec in (1,3,4) if counts[sec]>0]

    if active:
        share=remain/len(active)
        for sec in active:
            pts[sec]=round(share,2)
        pts[active[-1]]=round(pts[active[-1]]+(10-sum(pts.values())),2)

    return pts


@app.route("/teacher/create-exam/ai", methods=["GET","POST"])
@login_required("teacher")
def create_exam_ai():
    """
    Giao diện nhập yêu cầu hoặc upload ma trận.
    Hiện tại tạo bản nháp cấu trúc đề từ thông tin giáo viên nhập.
    Phần gọi mô hình AI bên ngoài có thể nối sau mà không ảnh hưởng
    các chức năng cũ của hệ thống.
    """
    draft = None
    matrix_name = None

    if request.method == "POST":
        prompt = normalize_text(request.form.get("prompt"))
        matrix = request.files.get("matrix")

        if matrix and matrix.filename:
            matrix_name = secure_filename(matrix.filename)
            matrix_dir = AI_MATRIX_DIR
            matrix_dir.mkdir(parents=True, exist_ok=True)
            matrix.save(matrix_dir / (uuid.uuid4().hex + "_" + matrix_name))

        if not prompt and not matrix_name:
            flash("Hãy nhập yêu cầu tạo đề hoặc tải ma trận lên.")
            return redirect(request.url)

        request_text = prompt or (
            "Tạo đề theo ma trận: " + matrix_name
            if matrix_name else "Tạo đề kiểm tra"
        )
        draft = {
            "title": "Bản nháp đề kiểm tra",
            "request": request_text,
            "matrix": matrix_name,
            "sections": [
                "Phần I. Trắc nghiệm nhiều lựa chọn",
                "Phần II. Trắc nghiệm đúng/sai",
                "Phần III. Trả lời ngắn",
                "Phần IV. Tự luận"
            ],
            "questions": local_ai_question_draft(request_text)
        }

    default_points = ai_default_points(draft["questions"]) if draft else {1:10,2:0,3:0,4:0}
    return render_template(
        "create_exam_ai.html",
        draft=draft,
        matrix_name=matrix_name,
        default_points=default_points
    )



# ============================================================

# ============================================================

# ============================================================
# V5.17.0 — MENU ĐẢO ĐỀ / TRỘN ĐỀ
# ------------------------------------------------------------
# QUY TẮC:
# - Phần I: đảo câu + đảo A/B/C/D.
# - Phần II: chỉ đảo câu, KHÔNG đảo 4 ý a/b/c/d.
# - Phần III: chỉ đảo câu.
# - Phần IV: đảo câu.
# - Đáp án luôn đi theo câu.
# - Hình/công thức nằm trong blocks_json nên luôn đi cùng câu/đáp án.
# ============================================================
def ensure_shuffle_schema(c):
    c.execute("""
        CREATE TABLE IF NOT EXISTS shuffle_sources(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            source_file TEXT NOT NULL,
            uploaded_by INTEGER NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS shuffle_questions(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_id INTEGER NOT NULL,
            original_order INTEGER NOT NULL,
            section_order INTEGER NOT NULL,
            section INTEGER NOT NULL,
            qtype TEXT NOT NULL,
            blocks_json TEXT NOT NULL DEFAULT '[]',
            correct_option TEXT,
            short_answer TEXT,
            tf_answers_json TEXT NOT NULL DEFAULT '[]'
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS shuffle_options(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            shuffle_question_id INTEGER NOT NULL,
            option_key TEXT NOT NULL,
            blocks_json TEXT NOT NULL DEFAULT '[]',
            correct_tf INTEGER,
            UNIQUE(shuffle_question_id, option_key)
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS shuffle_versions(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_id INTEGER NOT NULL,
            version_json TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # V5.18.0 — thông tin đầu đề + số mã đề.
    for col, ddl in [
        ("department","TEXT DEFAULT ''"),
        ("school","TEXT DEFAULT ''"),
        ("exam_name","TEXT DEFAULT ''"),
        ("subject","TEXT DEFAULT ''"),
        ("school_year","TEXT DEFAULT ''"),
        ("duration_text","TEXT DEFAULT '90 phút'"),
        ("version_count","INTEGER DEFAULT 1"),
        ("start_code","INTEGER DEFAULT 689"),
        ("codes_json","TEXT DEFAULT '[]'"),
        ("stored_name","TEXT DEFAULT ''")
    ]:
        try:
            c.execute(f"ALTER TABLE shuffle_sources ADD COLUMN {col} {ddl}")
        except sqlite3.OperationalError:
            pass


def load_shuffle_questions(c, source_id):
    rows = c.execute("""
        SELECT * FROM shuffle_questions
        WHERE source_id=?
        ORDER BY section,section_order,original_order,id
    """,(source_id,)).fetchall()

    out = []
    for q in rows:
        ops = c.execute("""
            SELECT * FROM shuffle_options
            WHERE shuffle_question_id=?
            ORDER BY option_key
        """,(q["id"],)).fetchall()

        out.append({
            "id": q["id"],
            "section": q["section"],
            "section_order": q["section_order"],
            "original_order": q["original_order"],
            "qtype": q["qtype"],
            "blocks": json.loads(q["blocks_json"] or "[]"),
            "correct_option": q["correct_option"],
            "short_answer": q["short_answer"],
            "tf_answers": json.loads(q["tf_answers_json"] or "[]"),
            "options": [
                {
                    "key": op["option_key"],
                    "blocks": json.loads(op["blocks_json"] or "[]"),
                    "correct_tf": op["correct_tf"]
                }
                for op in ops
            ]
        })

    return out


def make_shuffle_version(questions):
    """
    Sinh một mã trộn và remap đáp án Phần I chính xác.

    JSON chỉ lưu IDs + thứ tự option, không copy nội dung nên:
    hình/công thức/câu hỏi không thể bị tách rời.
    """
    by_section = {1:[],2:[],3:[],4:[]}
    qmap = {q["id"]: q for q in questions}

    for q in questions:
        by_section[q["section"]].append(q["id"])

    for sec in (1,2,3,4):
        random.shuffle(by_section[sec])

    entries = []

    for sec in (1,2,3,4):
        for new_no, qid in enumerate(by_section[sec], start=1):
            q = qmap[qid]
            option_order = [o["key"] for o in q["options"]]
            answer_display = ""

            if sec == 1:
                # Chỉ Phần I đảo phương án.
                random.shuffle(option_order)

                # Đáp án mới = vị trí của key đúng cũ trong thứ tự option mới.
                old_correct = (q["correct_option"] or "").upper()
                if old_correct in option_order:
                    new_idx = option_order.index(old_correct)
                    answer_display = "ABCD"[new_idx]

            elif sec == 2:
                # Giữ nguyên A/B/C/D và chuỗi Đ/S tương ứng.
                vals = q["tf_answers"]
                answer_display = "".join("Đ" if x else "S" for x in vals)

            elif sec == 3:
                answer_display = q["short_answer"] or ""

            else:
                answer_display = "Giáo viên chấm"

            entries.append({
                "section": sec,
                "number": new_no,
                "question_id": qid,
                "option_order": option_order,
                "answer": answer_display
            })

    return entries


@app.route("/teacher/shuffle-exams", methods=["GET","POST"])
@login_required("teacher")
def shuffle_exam_manager():
    if request.method == "POST":
        f = request.files.get("file")
        exam_name = normalize_text(request.form.get("exam_name"))
        subject = normalize_text(request.form.get("subject"))
        title = exam_name or subject or Path(f.filename).stem if f and f.filename else "Đề cần trộn"

        if not f or not f.filename or ext(f.filename) not in ALLOWED:
            flash("Đảo đề chỉ nhận file DOCX hoặc PDF.")
            return redirect(request.url)

        try:
            version_count = max(1, min(100, int(request.form.get("version_count") or 1)))
        except Exception:
            version_count = 1

        raw_codes = (request.form.get("exam_codes") or "").strip()
        exam_codes = [
            x.strip()
            for x in re.split(r"[,;\n\r]+", raw_codes)
            if x.strip()
        ]

        if len(exam_codes) != version_count:
            flash(
                f"Bạn chọn {version_count} đề nên cần nhập đúng {version_count} mã đề. "
                f"Hiện đã nhập {len(exam_codes)} mã."
            )
            return redirect(request.url)

        if len(set(exam_codes)) != len(exam_codes):
            flash("Các mã đề không được trùng nhau.")
            return redirect(request.url)

        if any(not re.fullmatch(r"[0-9]{1,12}", code) for code in exam_codes):
            flash("Mỗi mã đề chỉ gồm chữ số, tối đa 12 chữ số.")
            return redirect(request.url)

        saved = UPLOAD_DIR / (
            uuid.uuid4().hex + "_shuffle_" + secure_filename(f.filename)
        )

        # ============================================================
        # LƯU FILE NGUỒN NHỊ PHÂN NGUYÊN BẢN
        # Không đọc text rồi save lại bằng python-docx.
        # File gốc tải lên được lưu trực tiếp bằng FileStorage.save().
        # ============================================================
        f.save(saved)

        try:
            source_ext = ext(f.filename)

            # Dùng nguyên parser Word/PDF hiện có.
            if source_ext == "docx":
                lines = extract_word_blocks(saved)
                questions = build_questions(lines)
            else:
                lines = extract_pdf_blocks(saved)
                questions = build_questions(lines)
                if not questions:
                    lines = extract_pdf_blocks_fallback(saved)
                    questions = build_questions(lines)

            if not questions:
                raise RuntimeError("Không nhận diện được câu hỏi trong đề.")

            with db() as c:
                ensure_shuffle_schema(c)

                source_id = c.execute("""
                    INSERT INTO shuffle_sources(
                        title,source_file,uploaded_by,
                        department,school,exam_name,subject,school_year,
                        duration_text,version_count,start_code,codes_json,stored_name
                    ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)
                """,(
                    title,f.filename,session["user_id"],
                    (request.form.get("department") or "").strip(),
                    (request.form.get("school") or "").strip(),
                    exam_name,
                    subject,
                    (request.form.get("school_year") or "").strip(),
                    (request.form.get("duration_text") or "90 phút").strip(),
                    version_count,689,jdump(exam_codes),saved.name
                )).lastrowid

                for q in questions:
                    qid = c.execute("""
                        INSERT INTO shuffle_questions(
                            source_id,original_order,section_order,section,qtype,
                            blocks_json,correct_option,short_answer,tf_answers_json
                        ) VALUES(?,?,?,?,?,?,?,?,?)
                    """,(
                        source_id,
                        q["original_order"],
                        q["section_order"],
                        q["section"],
                        q["qtype"],
                        jdump(q["stem"]),
                        q.get("correct_option"),
                        q.get("short_answer"),
                        jdump(q.get("tf_answers",[]))
                    )).lastrowid

                    for op in q.get("options",[]):
                        tf_val = None
                        if q["section"] == 2:
                            vals = q.get("tf_answers",[])
                            oi = ord(op["key"].upper()) - ord("A")
                            if 0 <= oi < len(vals):
                                tf_val = 1 if vals[oi] else 0

                        c.execute("""
                            INSERT INTO shuffle_options(
                                shuffle_question_id,option_key,
                                blocks_json,correct_tf
                            ) VALUES(?,?,?,?)
                        """,(
                            qid,
                            op["key"],
                            jdump(op["content"]),
                            tf_val
                        ))

            flash(
                f"Đã tải {len(questions)} câu. "
                "Bấm Kiểm tra để xem đề hoặc Đảo để tạo mã đề."
            )
            return redirect(url_for("shuffle_exam_manager"))

        except Exception as e:
            flash("Lỗi tải đề để trộn: " + str(e))
            return redirect(request.url)

    with db() as c:
        ensure_shuffle_schema(c)
        sources = c.execute("""
            SELECT s.*,
                   (SELECT COUNT(*) FROM shuffle_questions q
                    WHERE q.source_id=s.id) AS question_count
            FROM shuffle_sources s
            WHERE s.uploaded_by=?
            ORDER BY s.id DESC
        """,(session["user_id"],)).fetchall()

    return render_template(
        "shuffle_exam_manager.html",
        sources=sources
    )




@app.get("/teacher/shuffle-exams/<int:source_id>/word-preview")
@login_required("teacher")
def shuffle_exam_word_preview(source_id):
    """
    V5.21.0 — Xem file DOCX nguồn qua Mammoth HTML.

    Đây là màn hình THAM CHIẾU định dạng Word.
    Luồng thi online/trộn/chấm không thay đổi.
    """
    with db() as c:
        ensure_shuffle_schema(c)
        source = c.execute("""
            SELECT * FROM shuffle_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()

    if not source:
        abort(404)

    if not (source["source_file"] or "").lower().endswith(".docx"):
        flash("Mammoth preview chỉ áp dụng cho file DOCX.")
        return redirect(url_for("shuffle_exam_manager"))

    stored = source["stored_name"] if "stored_name" in source.keys() else ""
    path = UPLOAD_DIR / stored if stored else None
    if not path or not path.exists():
        flash("Không tìm thấy file Word nguồn.")
        return redirect(url_for("shuffle_exam_manager"))

    html_content, mammoth_messages = docx_to_mammoth_html(path)

    return render_template(
        "word_mammoth_preview.html",
        source=source,
        html_content=html_content,
        mammoth_messages=mammoth_messages,
        mammoth_available=MAMMOTH_AVAILABLE
    )


@app.get("/teacher/shuffle-exams/<int:source_id>/source")
@login_required("teacher")
def shuffle_exam_source_download(source_id):
    """
    V5.20.4 — tải lại đúng file Word/PDF giáo viên đã upload.

    Màn hình Kiểm tra đề chưa có version_id nên không được gọi
    shuffle_exam_docx(source_id, version_id).
    """
    with db() as c:
        ensure_shuffle_schema(c)
        source = c.execute("""
            SELECT * FROM shuffle_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()

    if not source:
        abort(404)

    stored = source["stored_name"] if "stored_name" in source.keys() else ""
    if not stored:
        flash(
            "Đề này được tải từ phiên bản cũ nên chưa lưu đường dẫn file nguồn. "
            "Hãy xóa đề và tải lại một lần."
        )
        return redirect(url_for("shuffle_exam_manager"))

    path = UPLOAD_DIR / stored
    if not path.exists():
        flash("Không tìm thấy file nguồn trên máy chủ.")
        return redirect(url_for("shuffle_exam_manager"))

    return send_file(
        path,
        as_attachment=True,
        download_name=source["source_file"] or path.name
    )


@app.get("/teacher/shuffle-exams/<int:source_id>/check")
@login_required("teacher")
def shuffle_exam_check(source_id):
    with db() as c:
        ensure_shuffle_schema(c)
        source = c.execute("""
            SELECT * FROM shuffle_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()

        if not source:
            abort(404)

        questions = load_shuffle_questions(c, source_id)

    # Tạo cấu trúc preview nguyên bản.
    entries = []
    for q in questions:
        if q["section"] == 1:
            answer = q["correct_option"] or ""
        elif q["section"] == 2:
            answer = "".join("Đ" if x else "S" for x in q["tf_answers"])
        elif q["section"] == 3:
            answer = q["short_answer"] or ""
        else:
            answer = "Giáo viên chấm"

        entries.append({
            "section": q["section"],
            "number": q["section_order"],
            "question": q,
            "option_order": [o["key"] for o in q["options"]],
            "answer": answer
        })

    return render_template(
        "shuffle_exam_view.html",
        source=source,
        entries=entries,
        shuffled=False,
        version_id=None
    )


@app.post("/teacher/shuffle-exams/<int:source_id>/mix")
@login_required("teacher")
def shuffle_exam_mix(source_id):
    """
    V5.20.2 — ĐẢO ĐỀ AN TOÀN

    - Validate đủ câu trước khi random.
    - Phần I cần đúng 4 option và đáp án A/B/C/D.
    - Phần II tuyệt đối không đảo option.
    - Không gọi LibreOffice khi bấm Đảo; chỉ tạo dữ liệu trộn và mở
      trang xem HTML, tránh lỗi preview làm người dùng tưởng nút Đảo lỗi.
    - Nếu có lỗi, rollback và báo rõ ngay trên trang Giáo viên.
    """
    try:
        with db() as c:
            ensure_shuffle_schema(c)

            source=c.execute(
                "SELECT * FROM shuffle_sources WHERE id=? AND uploaded_by=?",
                (source_id,session["user_id"])
            ).fetchone()
            if not source:
                abort(404)

            questions=load_shuffle_questions(c,source_id)
            if not questions:
                flash("Đề này chưa có câu hỏi để đảo. Hãy xóa và tải lại file Word/PDF.")
                return redirect(url_for("shuffle_exam_manager"))

            try:
                codes=json.loads(source["codes_json"] or "[]")
            except Exception:
                codes=[]

            count=max(1,min(100,int(source["version_count"] or 1)))

            # Legacy source from older build: show useful message instead of crashing.
            if len(codes)!=count:
                flash(
                    "Đề này được tải ở phiên bản cũ hoặc danh sách mã đề chưa đủ. "
                    "Hãy xóa đề này, tải lại file và nhập đúng số mã đề tương ứng."
                )
                return redirect(url_for("shuffle_exam_manager"))

            # Strict validation before random.
            for q in questions:
                sec=int(q.get("section") or 1)
                ops=q.get("options") or []

                if sec==1:
                    keys=[str(o.get("key","")).upper() for o in ops]
                    if keys!=["A","B","C","D"]:
                        flash(
                            f"Phần I - Câu {q.get('section_order')}: "
                            "không nhận đủ 4 phương án A/B/C/D. "
                            "Hãy bấm Kiểm tra để xem lại file nguồn."
                        )
                        return redirect(url_for("shuffle_exam_manager"))
                    if (q.get("correct_option") or "").upper() not in keys:
                        flash(
                            f"Phần I - Câu {q.get('section_order')}: "
                            "chưa nhận đúng đáp án A/B/C/D."
                        )
                        return redirect(url_for("shuffle_exam_manager"))

                elif sec==2:
                    # Phần II giữ nguyên option order.
                    keys=[str(o.get("key","")).upper() for o in ops]
                    if keys and keys!=["A","B","C","D"]:
                        flash(
                            f"Phần II - Câu {q.get('section_order')}: "
                            "không nhận đủ 4 ý a/b/c/d."
                        )
                        return redirect(url_for("shuffle_exam_manager"))

            # Recreate exactly requested number of versions.
            c.execute("DELETE FROM shuffle_versions WHERE source_id=?",(source_id,))

            for exam_code in codes:
                entries=make_shuffle_version(questions)

                # Guardrail: Part II order can never change.
                for item in entries:
                    if int(item.get("section") or 0)==2:
                        q=next(
                            (x for x in questions if x["id"]==item["question_id"]),
                            None
                        )
                        if q:
                            original=[o["key"] for o in q.get("options",[])]
                            item["option_order"]=original

                payload={
                    "exam_code":str(exam_code),
                    "entries":entries
                }
                c.execute(
                    "INSERT INTO shuffle_versions(source_id,version_json) VALUES(?,?)",
                    (source_id,jdump(payload))
                )

        flash(f"Đã đảo thành công {count} mã đề.")
        return redirect(url_for("shuffle_exam_versions",source_id=source_id))

    except Exception as e:
        # Keep app alive and expose actionable error instead of Flask traceback.
        flash("Lỗi khi đảo đề: "+str(e))
        return redirect(url_for("shuffle_exam_manager"))


@app.get("/teacher/shuffle-exams/<int:source_id>/versions")
@login_required("teacher")
def shuffle_exam_versions(source_id):
    with db() as c:
        ensure_shuffle_schema(c)
        source=c.execute(
            "SELECT * FROM shuffle_sources WHERE id=? AND uploaded_by=?",
            (source_id,session["user_id"])
        ).fetchone()
        if not source:
            abort(404)

        rows=c.execute(
            "SELECT * FROM shuffle_versions WHERE source_id=? ORDER BY id",
            (source_id,)
        ).fetchall()

        questions=load_shuffle_questions(c,source_id)
        qmap={q["id"]:q for q in questions}

        versions=[]
        for r in rows:
            data=json.loads(r["version_json"])
            entries=[]
            for item in data.get("entries",[]):
                q=qmap.get(item["question_id"])
                if not q:
                    continue
                entries.append({
                    "section":item["section"],
                    "number":item["number"],
                    "question":q,
                    "option_order":item["option_order"],
                    "answer":item["answer"]
                })
            versions.append({
                "id":r["id"],
                "exam_code":str(data.get("exam_code","")),
                "entries":entries
            })

    return render_template(
        "shuffle_exam_versions.html",
        source=source,
        versions=versions
    )


@app.get("/teacher/shuffle-exams/<int:source_id>/version/<int:version_id>")
@login_required("teacher")
def shuffle_exam_version(source_id, version_id):
    with db() as c:
        ensure_shuffle_schema(c)

        source = c.execute("""
            SELECT * FROM shuffle_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()

        if not source:
            abort(404)

        row = c.execute("""
            SELECT * FROM shuffle_versions
            WHERE id=? AND source_id=?
        """,(version_id,source_id)).fetchone()

        if not row:
            abort(404)

        payload = json.loads(row["version_json"])
        version = payload.get("entries", payload if isinstance(payload,list) else [])
        exam_code = payload.get("exam_code", int(source["start_code"] or 689))
        questions = load_shuffle_questions(c, source_id)
        qmap = {q["id"]: q for q in questions}

    entries = []
    for item in version:
        q = qmap.get(item["question_id"])
        if not q:
            continue
        entries.append({
            "section": item["section"],
            "number": item["number"],
            "question": q,
            "option_order": item["option_order"],
            "answer": item["answer"]
        })

    return render_template(
        "shuffle_exam_view.html",
        source=source,
        entries=entries,
        shuffled=True,
        version_id=version_id,
        exam_code=exam_code
    )



def _set_tnr(run,size=13.5,bold=False,italic=False):
    run.font.name="Times New Roman"; run.font.size=Pt(size)
    run.bold=bold; run.italic=italic
    rPr=run._element.get_or_add_rPr()
    rFonts=rPr.rFonts
    if rFonts is None:
        rFonts=OxmlElement("w:rFonts"); rPr.insert(0,rFonts)
    for a in ("ascii","hAnsi","eastAsia","cs"):
        rFonts.set(qn("w:"+a),"Times New Roman")

def _addp(doc,text="",bold=False,align=None,size=13.5,italic=False):
    p=doc.add_paragraph()
    if align is not None: p.alignment=align
    p.paragraph_format.space_after=Pt(2)
    r=p.add_run(text); _set_tnr(r,size,bold,italic)
    return p

def _blocks_plain(blocks):
    return " ".join((b.get("value","") for b in blocks or [] if b.get("type") in ("text","latex"))).strip()

def _add_blocks_docx(doc,blocks,prefix=""):
    """
    V5.19.0 — tái sử dụng metadata kích thước công thức do parser V5.12.x tạo.
    Không ép mọi MathType về cùng width; dùng display_height_px cho formula
    và display_width_px cho figure để giữ đúng tỷ lệ/glyph.
    """
    p=doc.add_paragraph()
    p.paragraph_format.space_after=Pt(2)
    p.paragraph_format.line_spacing=1.0

    if prefix:
        _set_tnr(p.add_run(prefix),13.5,True)

    for b in blocks or []:
        btype=b.get("type")

        if btype in ("text","latex"):
            val=b.get("value","")
            if val:
                _set_tnr(p.add_run(val),13.5)

        elif btype=="image" and b.get("url"):
            try:
                rel=b["url"].split("/static/",1)[-1]
                path=BASE/"static"/rel
                if not path.exists():
                    continue

                rr=p.add_run()

                if b.get("role")=="figure":
                    wpx=float(b.get("display_width_px") or 0)
                    if wpx>0:
                        width_cm=min(16.0,max(1.0,wpx*2.54/96.0))
                        rr.add_picture(str(path),width=Cm(width_cm))
                    else:
                        rr.add_picture(str(path),width=Cm(6.5))
                else:
                    # 13.5pt ≈ 18 CSS px. Parser V5.12.x đã hiệu chỉnh riêng
                    # Word/PDF bằng display_height_px để glyph nhìn cùng cỡ.
                    hpx=float(b.get("display_height_px") or 18)
                    height_cm=max(0.42,min(1.45,hpx*2.54/96.0))
                    rr.add_picture(str(path),height=Cm(height_cm))
            except Exception:
                pass


def _apply_table_grid(table):
    """Create table borders even when source DOCX has no 'Table Grid' style."""
    try:
        _apply_table_grid(table)
        return
    except Exception:
        pass

    tblPr = table._tbl.tblPr
    borders = tblPr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)

    for edge in ("top","left","bottom","right","insideH","insideV"):
        tag="w:"+edge
        node=borders.find(qn(tag))
        if node is None:
            node=OxmlElement(tag)
            borders.append(node)
        node.set(qn("w:val"),"single")
        node.set(qn("w:sz"),"8")
        node.set(qn("w:space"),"0")
        node.set(qn("w:color"),"000000")


def _cell(cell,text,bold=False,size=10):
    cell.text=""; p=cell.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    _set_tnr(p.add_run(str(text)),size,bold)
    cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER

def build_shuffle_docx(source,version,questions,path):
    doc=Document(); sec=doc.sections[0]
    sec.top_margin=Cm(1.5); sec.bottom_margin=Cm(1.5); sec.left_margin=Cm(1.6); sec.right_margin=Cm(1.6)
    doc.styles["Normal"].font.name="Times New Roman"; doc.styles["Normal"].font.size=Pt(13.5)
    t=doc.add_table(rows=1,cols=2); t.style="Table Grid"; t.alignment=WD_TABLE_ALIGNMENT.CENTER
    left=((source["department"] or "")+"\n"+(source["school"] or "")).strip()
    right=(source["exam_name"] or source["title"] or "ĐỀ KIỂM TRA")
    if source["school_year"]: right+="\nNĂM HỌC "+source["school_year"]
    if source["subject"]: right+="\nMÔN: "+source["subject"]
    right+="\nThời gian: "+(source["duration_text"] or "90 phút")
    _cell(t.cell(0,0),left,True,11); _cell(t.cell(0,1),right,True,11)
    _addp(doc,f"MÃ ĐỀ: {version['exam_code']}",True,WD_ALIGN_PARAGRAPH.RIGHT,12)

    labels={1:"PHẦN I. TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN.",
            2:"PHẦN II. TRẮC NGHIỆM ĐÚNG SAI.",
            3:"PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN.",
            4:"PHẦN IV. TỰ LUẬN."}
    qmap={q["id"]:q for q in questions}; last=0
    for item in version["entries"]:
        q=qmap[item["question_id"]]
        if item["section"]!=last:
            last=item["section"]; _addp(doc,labels[last],True,size=13.5)
        _add_blocks_docx(doc,q["blocks"],f"Câu {item['number']}: ")
        omap={o["key"]:o for o in q["options"]}
        for oi,key in enumerate(item["option_order"]):
            if key in omap:
                lab=("abcd"[oi] if item["section"]==2 else "ABCD"[oi])+". "
                _add_blocks_docx(doc,omap[key]["blocks"],lab)

    doc.add_page_break()
    _addp(doc,"ĐÁP ÁN",True,WD_ALIGN_PARAGRAPH.CENTER,14)
    _addp(doc,f"ĐỀ {version['exam_code']}.",True,size=12)
    for sn in (1,2,3):
        items=[x for x in version["entries"] if x["section"]==sn]
        if not items: continue
        _addp(doc,labels[sn],True,size=11)
        if sn in (1,3):
            tt=doc.add_table(rows=2,cols=len(items)+1); tt.style="Table Grid"
            _cell(tt.cell(0,0),"CÂU",True); _cell(tt.cell(1,0),"ĐÁP ÁN",True)
            for j,x in enumerate(items,1):
                _cell(tt.cell(0,j),x["number"],True); _cell(tt.cell(1,j),x["answer"])
        else:
            tt=doc.add_table(rows=5,cols=len(items)+1); tt.style="Table Grid"
            _cell(tt.cell(0,0),"CÂU",True)
            for j,x in enumerate(items,1): _cell(tt.cell(0,j),x["number"],True)
            for ri,lab in enumerate("abcd",1):
                _cell(tt.cell(ri,0),lab,True)
                for j,x in enumerate(items,1):
                    ans=x["answer"]; _cell(tt.cell(ri,j),ans[ri-1] if ri-1<len(ans) else "")
    doc.save(path)



# ============================================================
# V5.20.0 — XUẤT WORD GIỮ NGUYÊN MATHTYPE/OLE VÀ VỊ TRÍ HÌNH
# ------------------------------------------------------------
# QUAN TRỌNG:
# - Với nguồn DOCX: KHÔNG chuyển MathType thành ảnh khi xuất Word.
# - Mỗi câu được clone trực tiếp từ document.xml của file Word gốc.
# - w:object / o:OLEObject / w:drawing được giữ nguyên.
# - Vì cả câu được clone như một khối XML, hình vẽ giữ đúng vị trí
#   tương đối trong câu như file giáo viên upload.
# - Phần I vẫn đảo A/B/C/D bằng cách đổi thứ tự các XML segment
#   của chính paragraph phương án, không raster hóa MathType.
# - Với nguồn PDF: PDF vốn không chứa MathType editable, vì vậy
#   chỉ có thể giữ hình thức hiển thị bằng parser PDF cũ.
# ============================================================
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O_NS = "urn:schemas-microsoft-com:office:office"
V_NS = "urn:schemas-microsoft-com:vml"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"

def _xml_para_text(el):
    try:
        return "".join(el.xpath(".//w:t/text()")).strip()
    except Exception:
        return ""

def _word_section_no(text):
    t = normalize_text(text)
    m = re.match(r"^Phần\s*(IV|III|II|I)\b", t, re.I)
    if not m:
        return None
    return {"I":1,"II":2,"III":3,"IV":4}[m.group(1).upper()]

def _is_answer_para(text):
    return bool(re.match(r"^\s*(Đáp\s*án|Đáp\s*số|Trả\s*lời)\s*:", text or "", re.I))

def _split_original_word_questions(doc):
    """
    Trả về:
      headings[section] = XML heading
      chunks[section] = list câu, mỗi câu là list XML element theo đúng thứ tự gốc.
    """
    body = doc._element.body
    children = [copy.deepcopy(x) for x in list(body) if x.tag != qn("w:sectPr")]

    headings = {}
    chunks = {1:[],2:[],3:[],4:[]}
    sec = None
    current = None

    for el in children:
        text = _xml_para_text(el)
        detected = _word_section_no(text)

        if detected:
            if current is not None and sec:
                chunks[sec].append(current)
                current = None
            sec = detected
            headings[sec] = copy.deepcopy(el)
            continue

        if sec is None:
            continue

        if _is_answer_para(text):
            # Đáp án được đưa xuống trang cuối, không chèn trong thân đề.
            continue

        if re.match(r"^\s*Câu\s+\d+\s*[:.]?", text, re.I):
            if current is not None:
                chunks[sec].append(current)
            current = [copy.deepcopy(el)]
        else:
            if current is None:
                # Phần IV trong một số file không ghi "Câu 1":
                # vẫn giữ nội dung thành một khối câu.
                current = [copy.deepcopy(el)]
            else:
                current.append(copy.deepcopy(el))

    if current is not None and sec:
        chunks[sec].append(current)

    # Loại khối rỗng thuần túy.
    for sn in (1,2,3,4):
        chunks[sn] = [
            ch for ch in chunks[sn]
            if any(_xml_para_text(x) or len(x) for x in ch)
        ]

    return headings, chunks

def _paragraph_option_labels(p):
    """
    Tìm vị trí child bắt đầu A/B/C/D trong một paragraph.
    Hỗ trợ dạng Word phổ biến:
      A. <MathType> . B. <MathType> . C. ... D. ...
    """
    if etree.QName(p).localname != "p":
        return []

    labels = []
    for idx, child in enumerate(list(p)):
        if etree.QName(child).localname == "pPr":
            continue
        txt = "".join(child.xpath(".//w:t/text()"))
        m = re.match(r"^\s*([ABCD])\s*[.)]", txt, re.I)
        if m:
            labels.append((idx, m.group(1).upper()))
    return labels

def _replace_first_label(segment, new_label):
    for child in segment:
        ts = child.xpath(".//w:t")
        for t in ts:
            old = t.text or ""
            if re.match(r"^\s*[ABCD]\s*[.)]", old, re.I):
                t.text = re.sub(
                    r"^(\s*)[ABCD](\s*[.)])",
                    lambda m: m.group(1) + new_label + m.group(2),
                    old,
                    count=1,
                    flags=re.I
                )
                return

def _reorder_options_inside_paragraph(p, option_order):
    labels = _paragraph_option_labels(p)
    if len(labels) != 4:
        return False

    children = list(p)
    ppr = children[0] if children and etree.QName(children[0]).localname=="pPr" else None

    prefix_end = labels[0][0]
    prefix = [copy.deepcopy(x) for x in children[:prefix_end] if x is not ppr]

    segs = {}
    for j,(start,key) in enumerate(labels):
        stop = labels[j+1][0] if j+1 < len(labels) else len(children)
        segs[key] = [copy.deepcopy(x) for x in children[start:stop]]

    for child in list(p):
        if child is not ppr:
            p.remove(child)

    for x in prefix:
        p.append(x)

    for display_idx, old_key in enumerate(option_order):
        segment = [copy.deepcopy(x) for x in segs.get(old_key,[])]
        if not segment:
            continue
        _replace_first_label(segment, "ABCD"[display_idx])
        for x in segment:
            p.append(x)

    return True

def _reorder_separate_option_paragraphs(chunk, option_order):
    """
    Nếu A/B/C/D là 4 paragraph riêng, đổi thứ tự 4 paragraph đó.
    """
    found = {}
    idxs = []

    for idx, el in enumerate(chunk):
        text = _xml_para_text(el)
        m = re.match(r"^\s*([ABCD])\s*[.)]", text, re.I)
        if m:
            key = m.group(1).upper()
            if key not in found:
                found[key] = el
                idxs.append(idx)

    if len(found) != 4:
        return chunk

    first = min(idxs)
    last = max(idxs)
    # Chỉ xử lý khi 4 paragraph option nằm trong một vùng liên tiếp/không xa.
    if last-first > 7:
        return chunk

    rebuilt = []
    for idx,el in enumerate(chunk):
        if idx == first:
            for display_idx,old_key in enumerate(option_order):
                cp = copy.deepcopy(found[old_key])
                # đổi label hiển thị
                for t in cp.xpath(".//w:t"):
                    old=t.text or ""
                    if re.match(r"^\s*[ABCD]\s*[.)]",old,re.I):
                        t.text=re.sub(
                            r"^(\s*)[ABCD](\s*[.)])",
                            lambda m:m.group(1)+"ABCD"[display_idx]+m.group(2),
                            old,count=1,flags=re.I
                        )
                        break
                rebuilt.append(cp)
        if idx not in idxs:
            rebuilt.append(copy.deepcopy(el))
    return rebuilt

def _apply_section1_option_shuffle_to_chunk(chunk, option_order):
    chunk = [copy.deepcopy(x) for x in chunk]

    # Trường hợp cả 4 phương án trong cùng paragraph.
    for el in chunk:
        if _reorder_options_inside_paragraph(el, option_order):
            return chunk

    # Trường hợp mỗi phương án là paragraph riêng.
    return _reorder_separate_option_paragraphs(chunk, option_order)



def _preserve_original_mathtype_and_text(elements):
    """
    =================================================================
    KHỐI BẢO TOÀN ĐỊNH DẠNG WORD / MATHTYPE — V5.20.7
    =================================================================

    Dựa trên nguyên tắc:
    - Không đọc text rồi dựng lại câu bằng python-docx.
    - Không ép font/kích thước lại trên các run của câu.
    - Không scale VML shape của MathType.
    - Không raster hóa OLE MathType.
    - Không thay đổi ảnh công thức nhỏ / hình vẽ.

    Các element truyền vào đây là bản clone trực tiếp từ OOXML của file
    Word giáo viên upload. Hàm này CỐ Ý không thay đổi chúng.

    Vì vậy:
    - chữ trong câu giữ đúng font/cỡ như file Word gốc;
    - MathType giữ đúng Define Sizes của file gốc
      (ví dụ Full 12pt, Script 7pt, Symbol 18pt...);
    - hình vẽ giữ đúng kích thước/vị trí tương đối của câu.

    Lưu ý:
    File đã đảo không thể byte-for-byte giống file gốc vì thứ tự câu thay đổi.
    Nhưng nội dung từng câu/OLE/drawing được giữ nguyên, chỉ thay số câu
    và nhãn phương án khi cần.
    =================================================================
    """
    return elements


def _normalize_text_runs_135(elements):
    """
    Chữ thường -> Times New Roman 13.5pt.
    MathType/OLE, ảnh công thức và hình vẽ giữ nguyên đối tượng gốc.
    """
    for el in elements:
        for run in el.xpath(".//w:r"):
            if run.xpath(".//w:object") or run.xpath(".//w:drawing") or run.xpath(".//w:pict"):
                continue

            rPr=run.find(qn("w:rPr"))
            if rPr is None:
                rPr=OxmlElement("w:rPr")
                run.insert(0,rPr)

            rFonts=rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts=OxmlElement("w:rFonts")
                rPr.insert(0,rFonts)
            for a in ("ascii","hAnsi","eastAsia","cs"):
                rFonts.set(qn("w:"+a),"Times New Roman")

            sz=rPr.find(qn("w:sz"))
            if sz is None:
                sz=OxmlElement("w:sz")
                rPr.append(sz)
            sz.set(qn("w:val"),"27")

            szCs=rPr.find(qn("w:szCs"))
            if szCs is None:
                szCs=OxmlElement("w:szCs")
                rPr.append(szCs)
            szCs.set(qn("w:val"),"27")


def _uniquify_drawing_ids(elements, seed):
    """
    Khi clone cùng MathType/hình sang nhiều mã đề, thay các ID hiển thị
    (shape/docPr/ObjectID) để Word không bị trùng ID.
    Relationship rId vẫn giữ nguyên để tiếp tục trỏ đúng OLE/image gốc.
    """
    counter = seed * 10000
    for el in elements:
        for node in el.xpath(".//*[local-name()='docPr']"):
            counter += 1
            node.set("id", str(counter))

        for node in el.xpath(".//*[local-name()='shape']"):
            counter += 1
            node.set("id", f"_x0000_s{counter}")

        for node in el.xpath(".//*[local-name()='OLEObject']"):
            counter += 1
            if node.get("ObjectID") is not None:
                node.set("ObjectID", f"_{counter}")

def _append_xml_before_sectpr(doc, elements):
    body = doc._element.body
    sectPr = body.sectPr
    for el in elements:
        if sectPr is not None:
            sectPr.addprevious(el)
        else:
            body.append(el)

def _clear_doc_body_keep_sectpr(doc):
    body = doc._element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)

def _source_saved_path(source):
    stored = source["stored_name"] if "stored_name" in source.keys() else ""
    if stored:
        p = UPLOAD_DIR / stored
        if p.exists():
            return p
    return None


# =====================================================================
# CHIẾN LƯỢC HIỂN THỊ WEB — V5.21.0
# ---------------------------------------------------------------------
# A. FILE WORD TẢI VỀ:
#    - giữ nguyên OOXML/OLE MathType như V5.20.7;
#    - không chuyển MathType thành ảnh/LaTeX.
#
# B. HIỂN THỊ TRÊN TRÌNH DUYỆT:
#    - block type="latex" -> template bọc \( ... \) hoặc \[ ... \];
#    - MathJax trong base.html render công thức SVG sắc nét;
#    - CSS `mjx-container { font-size:105% }` cân với TNR 13.5pt;
#    - block type="image" (MathType/PDF chưa chuyển được sang LaTeX)
#      vẫn dùng ảnh gốc + display_height_px riêng từng công thức.
#
# C. HÌNH VẼ:
#    - role="figure" luôn tách hàng;
#    - giữ aspect ratio và đi cùng block của câu khi trộn.
#
# LƯU Ý:
# MathJax không thể tự đọc trực tiếp OLE MathType nhúng trong DOCX.
# Vì vậy chỉ dùng MathJax sau khi công thức đã ở dạng LaTeX/MathML.
# =====================================================================

# =====================================================================
# SƠ ĐỒ CÁC KHỐI CODE XỬ LÝ WORD / MATHTYPE — V5.20.7
# ---------------------------------------------------------------------
# 1. f.save(saved)
#    -> lưu file upload nhị phân nguyên bản vào uploads/.
#
# 2. shuffle_exam_source_download()
#    -> tải lại đúng file gốc đã upload, không dựng lại.
#
# 3. _split_original_word_questions()
#    -> chia document.xml thành từng khối câu nhưng KHÔNG dựng lại text.
#
# 4. _apply_section1_option_shuffle_to_chunk()
#    -> chỉ Phần I: đổi thứ tự XML của A/B/C/D.
#    -> MathType/hình trong từng phương án đi nguyên khối.
#
# 5. _preserve_original_mathtype_and_text()
#    -> CỐ Ý không sửa font, cỡ chữ, VML shape, OLE MathType, drawing.
#    -> Define Sizes của MathType trong Word gốc được giữ nguyên.
#
# 6. _uniquify_drawing_ids()
#    -> chỉ đổi ID hiển thị để tránh trùng ID khi clone nhiều mã đề.
#    -> không thay dữ liệu MathType/image.
#
# 7. _append_xml_before_sectpr()
#    -> chèn nguyên khối OOXML của câu sang vị trí mới.
#
# 8. build_all_shuffle_docx_preserve_word()
#    -> tạo các mã đề + gom đáp án ở cuối file.
#    -> thân câu lấy trực tiếp từ OOXML Word gốc.
#
# 9. _set_tnr(), _addp(), _cell()
#    -> chỉ áp dụng Times New Roman 13.5pt cho phần MỚI do hệ thống tạo
#       như tiêu đề, mã đề, header, bảng đáp án.
# =====================================================================

def build_all_shuffle_docx_preserve_word(source, versions, questions, output_path):
    """
    Dùng file DOCX upload làm package nền để giữ nguyên:
      - MathType OLE object,
      - ảnh công thức nhỏ,
      - hình vẽ,
      - relationship media/embeddings.
    """
    original = _source_saved_path(source)
    if not original or original.suffix.lower() != ".docx":
        return False

    doc = Document(str(original))
    headings, chunks = _split_original_word_questions(doc)

    # Nếu không nhận đủ chunk theo parser, không mạo hiểm làm sai:
    # fallback về exporter cũ.
    counts_expected = {1:0,2:0,3:0,4:0}
    for q in questions:
        counts_expected[q["section"]] += 1

    for sec in (1,2,3):
        if counts_expected[sec] and len(chunks.get(sec,[])) < counts_expected[sec]:
            return False

    _clear_doc_body_keep_sectpr(doc)

    sec = doc.sections[0]
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(1.6)
    sec.right_margin = Cm(1.6)

    # KHÔNG đổi style Normal của file nguồn:
    # nếu đổi ở đây, các run kế thừa style có thể bị thay font/cỡ.
    # Header/đáp án mới dùng _set_tnr() riêng.
    qmap = {q["id"]:q for q in questions}

    for vi,version in enumerate(versions):
        if vi > 0:
            doc.add_page_break()

        # Header thông tin đề.
        table = doc.add_table(rows=1, cols=2)
        _apply_table_grid(table)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        left = ((source["department"] or "") + "\n" + (source["school"] or "")).strip()
        right = source["exam_name"] or source["title"] or "ĐỀ KIỂM TRA"
        if source["school_year"]:
            right += "\nNĂM HỌC " + source["school_year"]
        if source["subject"]:
            right += "\nMÔN: " + source["subject"]
        right += "\nThời gian: " + (source["duration_text"] or "90 phút")

        _cell(table.cell(0,0), left, True, 11)
        _cell(table.cell(0,1), right, True, 11)
        _addp(doc, f"MÃ ĐỀ: {version['exam_code']}", True, WD_ALIGN_PARAGRAPH.RIGHT, 12)

        last_sec = 0

        for item in version["entries"]:
            secno = item["section"]
            q = qmap[item["question_id"]]

            if secno != last_sec:
                last_sec = secno
                heading = headings.get(secno)
                if heading is not None:
                    _append_xml_before_sectpr(doc, [copy.deepcopy(heading)])
                else:
                    labels={
                        1:"PHẦN I. TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN.",
                        2:"PHẦN II. TRẮC NGHIỆM ĐÚNG SAI.",
                        3:"PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN.",
                        4:"PHẦN IV. TỰ LUẬN."
                    }
                    _addp(doc, labels[secno], True, size=13.5)

            source_idx = max(0, int(q["section_order"]) - 1)
            sec_chunks = chunks.get(secno,[])
            if source_idx >= len(sec_chunks):
                raise RuntimeError(
                    f"Không ánh xạ được Phần {secno} - Câu {q['section_order']} "
                    "về Word gốc. Hệ thống dừng xuất để tránh làm mất MathType/hình."
                )

            qchunk = [copy.deepcopy(x) for x in sec_chunks[source_idx]]

            # Câu mới phải đánh lại số sau khi đảo.
            for el in qchunk:
                text = _xml_para_text(el)
                if re.match(r"^\s*Câu\s+\d+\s*[:.]?", text, re.I):
                    for t in el.xpath(".//w:t"):
                        if t.text and re.search(r"Câu\s+\d+", t.text, re.I):
                            t.text = re.sub(
                                r"Câu\s+\d+",
                                f"Câu {item['number']}",
                                t.text,
                                count=1,
                                flags=re.I
                            )
                            break
                    break

            if secno == 1:
                qchunk = _apply_section1_option_shuffle_to_chunk(
                    qchunk,
                    item["option_order"]
                )

            # =========================================================
            # GIỮ NGUYÊN FONT + MATHTYPE + HÌNH CỦA CÂU WORD GỐC
            # Không ép 13.5pt vào thân câu, không scale MathType.
            # =========================================================
            _preserve_original_mathtype_and_text(qchunk)

            # Chỉ đổi ID hiển thị để tránh trùng khi clone nhiều mã đề.
            # Relationship tới OLE/image gốc vẫn được giữ.
            _uniquify_drawing_ids(qchunk, (vi+1)*100 + item["number"])
            _append_xml_before_sectpr(doc, qchunk)

    # ĐÁP ÁN CUỐI FILE — gồm tất cả mã đề.
    doc.add_page_break()
    _addp(doc, "ĐÁP ÁN TẤT CẢ MÃ ĐỀ", True, WD_ALIGN_PARAGRAPH.CENTER, 14)
    for vi,version in enumerate(versions):
        if vi > 0:
            doc.add_page_break()
        _write_answer_key_docx(doc, source, version)

    doc.save(str(output_path))
    return True


def _write_exam_body_docx(doc, source, version, questions):
    labels={
        1:"PHẦN I. TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN.",
        2:"PHẦN II. TRẮC NGHIỆM ĐÚNG SAI.",
        3:"PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN.",
        4:"PHẦN IV. TỰ LUẬN."
    }
    qmap={q["id"]:q for q in questions}

    t=doc.add_table(rows=1,cols=2)
    _apply_table_grid(t)
    t.alignment=WD_TABLE_ALIGNMENT.CENTER

    left=((source["department"] or "")+"\\n"+(source["school"] or "")).strip()
    right=(source["exam_name"] or source["title"] or "ĐỀ KIỂM TRA")
    if source["school_year"]:
        right+="\\nNĂM HỌC "+source["school_year"]
    if source["subject"]:
        right+="\\nMÔN: "+source["subject"]
    right+="\\nThời gian: "+(source["duration_text"] or "90 phút")

    _cell(t.cell(0,0),left,True,11)
    _cell(t.cell(0,1),right,True,11)
    _addp(doc,f"MÃ ĐỀ: {version['exam_code']}",True,WD_ALIGN_PARAGRAPH.RIGHT,12)

    last=0
    for item in version["entries"]:
        q=qmap[item["question_id"]]
        if item["section"]!=last:
            last=item["section"]
            _addp(doc,labels[last],True,size=13.5)

        _add_blocks_docx(doc,q["blocks"],f"Câu {item['number']}: ")

        omap={o["key"]:o for o in q["options"]}
        for oi,key in enumerate(item["option_order"]):
            if key in omap:
                lab=("abcd"[oi] if item["section"]==2 else "ABCD"[oi])+". "
                _add_blocks_docx(doc,omap[key]["blocks"],lab)


def _write_answer_key_docx(doc, source, version):
    labels={
        1:"PHẦN I. TRẮC NGHIỆM NHIỀU PHƯƠNG ÁN LỰA CHỌN.",
        2:"PHẦN II. TRẮC NGHIỆM ĐÚNG SAI.",
        3:"PHẦN III. TRẮC NGHIỆM TRẢ LỜI NGẮN."
    }

    _addp(doc,"ĐÁP ÁN",True,WD_ALIGN_PARAGRAPH.CENTER,14)
    _addp(doc,f"ĐỀ {version['exam_code']}.",True,size=12)

    for sn in (1,2,3):
        items=[x for x in version["entries"] if x["section"]==sn]
        if not items:
            continue

        _addp(doc,labels[sn],True,size=11)

        if sn in (1,3):
            tt=doc.add_table(rows=2,cols=len(items)+1)
            _apply_table_grid(tt)
            tt.alignment=WD_TABLE_ALIGNMENT.CENTER
            _cell(tt.cell(0,0),"CÂU",True)
            _cell(tt.cell(1,0),"ĐÁP ÁN",True)
            for j,x in enumerate(items,1):
                _cell(tt.cell(0,j),x["number"],True)
                _cell(tt.cell(1,j),x["answer"])
        else:
            tt=doc.add_table(rows=5,cols=len(items)+1)
            _apply_table_grid(tt)
            tt.alignment=WD_TABLE_ALIGNMENT.CENTER
            _cell(tt.cell(0,0),"CÂU",True)
            for j,x in enumerate(items,1):
                _cell(tt.cell(0,j),x["number"],True)
            for ri,lab in enumerate("abcd",1):
                _cell(tt.cell(ri,0),lab,True)
                for j,x in enumerate(items,1):
                    ans=x["answer"]
                    _cell(tt.cell(ri,j),ans[ri-1] if ri-1<len(ans) else "")



def _load_all_shuffle_export_data(source_id, user_id):
    with db() as c:
        ensure_shuffle_schema(c)
        source=c.execute(
            "SELECT * FROM shuffle_sources WHERE id=? AND uploaded_by=?",
            (source_id,user_id)
        ).fetchone()
        if not source:
            return None,None,None

        rows=c.execute(
            "SELECT * FROM shuffle_versions WHERE source_id=? ORDER BY id",
            (source_id,)
        ).fetchall()
        questions=load_shuffle_questions(c,source_id)

    versions=[]
    for row in rows:
        payload=json.loads(row["version_json"])
        versions.append({
            "exam_code":str(payload.get("exam_code","")),
            "entries":payload.get("entries",[])
        })
    return source,versions,questions

def _build_all_shuffle_docx_file(source, versions, questions):
    export_dir=BASE/"exports"
    export_dir.mkdir(exist_ok=True)
    path=export_dir/f"Tat_ca_ma_de_{source['id']}.docx"

    # Ưu tiên DOCX-preserve để giữ MathType OLE thật và vị trí hình.
    preserved = build_all_shuffle_docx_preserve_word(
        source,versions,questions,path
    )

    if preserved:
        return path, True

    # Fallback cho PDF hoặc DOCX cũ không còn file nguồn.
    doc=Document()
    sec=doc.sections[0]
    sec.top_margin=Cm(1.5)
    sec.bottom_margin=Cm(1.5)
    sec.left_margin=Cm(1.6)
    sec.right_margin=Cm(1.6)

    doc.styles["Normal"].font.name="Times New Roman"
    doc.styles["Normal"].font.size=Pt(13.5)

    for vi,version in enumerate(versions):
        if vi>0:
            doc.add_page_break()
        _write_exam_body_docx(doc,source,version,questions)

    doc.add_page_break()
    _addp(doc, "ĐÁP ÁN TẤT CẢ MÃ ĐỀ", True, WD_ALIGN_PARAGRAPH.CENTER, 14)
    for vi,version in enumerate(versions):
        if vi>0:
            doc.add_page_break()
        _write_answer_key_docx(doc,source,version)

    doc.save(path)
    return path, False

@app.get("/teacher/shuffle-exams/<int:source_id>/all.docx")
@login_required("teacher")
def shuffle_exam_all_docx(source_id):
    source,versions,questions = _load_all_shuffle_export_data(
        source_id,session["user_id"]
    )

    if not source:
        abort(404)
    if not versions:
        flash("Chưa có mã đề đã đảo.")
        return redirect(url_for("shuffle_exam_manager"))

    try:
        path,preserved = _build_all_shuffle_docx_file(
            source,versions,questions
        )
    except Exception as e:
        flash("Lỗi tạo file Word: " + str(e) + " | Hãy thử xóa đề cũ và upload lại nếu đề được tạo từ phiên bản trước.")
        return redirect(url_for("shuffle_exam_versions", source_id=source_id))

    if not path.exists():
        flash("Không tạo được file Word.")
        return redirect(url_for("shuffle_exam_versions", source_id=source_id))

    return send_file(
        path,
        as_attachment=True,
        download_name="Tat_ca_ma_de.docx"
    )

@app.get("/teacher/shuffle-exams/<int:source_id>/all-preview.pdf")
@login_required("teacher")
def shuffle_exam_all_preview_pdf(source_id):
    """
    Xem tất cả mã đề trên một trang bằng PDF được render từ chính Word export.
    Với nguồn DOCX, preview lấy từ file đã giữ OLE MathType/hình đúng vị trí.
    """
    source,versions,questions = _load_all_shuffle_export_data(
        source_id,session["user_id"]
    )
    if not source:
        abort(404)
    if not versions:
        abort(404)

    docx_path,preserved = _build_all_shuffle_docx_file(
        source,versions,questions
    )

    preview_dir=SHUFFLE_PREVIEW_DIR
    preview_dir.mkdir(parents=True,exist_ok=True)

    pdf_path=preview_dir/(docx_path.stem+".pdf")

    try:
        soffice=find_soffice()
        subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to","pdf",
                "--outdir",str(preview_dir),
                str(docx_path)
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=120
        )
    except Exception as e:
        flash("Không tạo được bản xem PDF: "+str(e))
        return redirect(url_for("shuffle_exam_versions",source_id=source_id))

    if not pdf_path.exists():
        abort(404)

    return send_file(
        pdf_path,
        mimetype="application/pdf",
        as_attachment=False,
        download_name=pdf_path.name
    )


@app.get("/teacher/shuffle-exams/<int:source_id>/version/<int:version_id>/docx")
@login_required("teacher")
def shuffle_exam_docx(source_id,version_id):
    with db() as c:
        ensure_shuffle_schema(c)
        source=c.execute("SELECT * FROM shuffle_sources WHERE id=? AND uploaded_by=?",(source_id,session["user_id"])).fetchone()
        row=c.execute("SELECT * FROM shuffle_versions WHERE id=? AND source_id=?",(version_id,source_id)).fetchone()
        if not source or not row: abort(404)
        payload=json.loads(row["version_json"])
        version={"exam_code":payload.get("exam_code",689),"entries":payload.get("entries",[])}
        questions=load_shuffle_questions(c,source_id)
    d=BASE/"exports"; d.mkdir(exist_ok=True)
    path=d/f"De_{version['exam_code']}.docx"
    build_shuffle_docx(source,version,questions,path)
    return send_file(path,as_attachment=True,download_name=path.name)

@app.post("/teacher/shuffle-exams/<int:source_id>/delete")
@login_required("teacher")
def shuffle_exam_delete(source_id):
    with db() as c:
        ensure_shuffle_schema(c)

        source = c.execute("""
            SELECT * FROM shuffle_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()

        if not source:
            abort(404)

        qids = [
            r["id"] for r in c.execute(
                "SELECT id FROM shuffle_questions WHERE source_id=?",
                (source_id,)
            ).fetchall()
        ]

        if qids:
            marks = ",".join("?" for _ in qids)
            c.execute(
                f"DELETE FROM shuffle_options "
                f"WHERE shuffle_question_id IN ({marks})",
                qids
            )

        c.execute("DELETE FROM shuffle_versions WHERE source_id=?",(source_id,))
        c.execute("DELETE FROM shuffle_questions WHERE source_id=?",(source_id,))
        c.execute("DELETE FROM shuffle_sources WHERE id=?",(source_id,))

    flash("Đã xóa đề khỏi mục Đảo đề.")
    return redirect(url_for("shuffle_exam_manager"))


# V5.16.0 — ĐẢM BẢO SCHEMA NGÂN HÀNG ĐỀ
# Chỉ tạo bank_* nếu thiếu; không sửa exams/questions/options cũ.
# ============================================================
def ensure_question_bank_schema(c):
    c.execute("""
        CREATE TABLE IF NOT EXISTS bank_sources(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            source_file TEXT,
            uploaded_by INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS bank_questions(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_id INTEGER NOT NULL,
            original_order INTEGER NOT NULL,
            section_order INTEGER NOT NULL,
            section INTEGER NOT NULL,
            qtype TEXT NOT NULL,
            blocks_json TEXT NOT NULL DEFAULT '[]',
            correct_option TEXT,
            short_answer TEXT,
            tf_answers_json TEXT NOT NULL DEFAULT '[]',
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS bank_options(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            bank_question_id INTEGER NOT NULL,
            option_key TEXT NOT NULL,
            blocks_json TEXT NOT NULL DEFAULT '[]',
            correct_tf INTEGER,
            UNIQUE(bank_question_id, option_key)
        )
    """)


# V5.15.0 — NGÂN HÀNG ĐỀ: UPLOAD WORD/PDF
# Dùng lại extract_word_blocks/extract_pdf_blocks hiện có,
# nhưng lưu câu vào bảng bank_* riêng, KHÔNG tạo exam ngay.
# ============================================================
# ============================================================
# V5.16.2 — TẠO ĐỀ TỪ BẢN NHÁP AI
# Tạo exam nháp theo schema cũ, sau đó chuyển sang màn hình kiểm tra
# hiện tại để giáo viên có thể kiểm tra lần cuối và bấm Xuất bản.
# ============================================================
@app.post("/teacher/create-exam/ai/publish")
@login_required("teacher")
# ============================================================
# V5.21.10 — Giao diện học sinh Phần II hiển thị a), b), c), d).
# DB vẫn giữ option_key A/B/C/D để tương thích logic chấm điểm.
# ============================================================
def publish_ai_draft():
    """
    V5.16.3 — trang AI là bước xem/xóa/thêm câu.
    Khi bấm Xuất bản, đề vào hệ thống cũ với published=1.
    """
    try:
        questions=json.loads(request.form.get("questions_json") or "[]")
    except Exception:
        questions=[]

    if not questions:
        flash("Không có câu hỏi AI để xuất bản.")
        return redirect(url_for("create_exam_ai"))

    title=normalize_text(request.form.get("title")) or "Đề tạo bằng AI"
    duration=int(request.form.get("duration") or 90)

    try:
        pts=[float(str(request.form.get(k,"0")).replace(",",".")) for k in ("p1","p2","p3","p4")]
    except ValueError:
        flash("Điểm các phần không hợp lệ.")
        return redirect(url_for("create_exam_ai"))

    if abs(sum(pts)-10)>0.001:
        flash("Tổng điểm 4 phần phải bằng 10.")
        return redirect(url_for("create_exam_ai"))

    n2=sum(1 for q in questions if int(q.get("section") or 1)==2)
    if abs(pts[1]-n2)>0.001:
        flash(f"Phần II có {n2} câu nên điểm Phần II phải bằng {n2} điểm.")
        return redirect(url_for("create_exam_ai"))

    sec_counter={1:0,2:0,3:0,4:0}

    with db() as c:
        cur=c.execute("""
            INSERT INTO exams(
                title,source_file,question_count,published,duration_minutes,
                part1_points,part2_points,part3_points,part4_points,
                p2_item_a,p2_item_b,p2_item_c,p2_item_d,
                part2_scoring_mode,anti_cheat,max_violations
            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """,(
            title,"ai_generated",len(questions),1,duration,*pts,
            0.25,0.25,0.25,0.25,
            int(request.form.get("p2_mode") or 1),
            1 if request.form.get("anti_cheat") else 0,
            int(request.form.get("max_violations") or 3)
        ))
        exam_id=cur.lastrowid

        for global_order,item in enumerate(questions,start=1):
            sec=int(item.get("section") or 1)
            if sec not in (1,2,3,4):
                sec=1
            sec_counter[sec]+=1

            stem=manual_latex_blocks(item.get("stem") or "")
            options_raw=item.get("options") or []
            answer=str(item.get("answer") or "").strip()

            qtype="mcq" if sec==1 else "tf" if sec==2 else "short" if sec==3 else "essay"
            correct_option=None
            short_answer=None
            tf_answers=[]

            if sec==1:
                if len(options_raw)!=4:
                    flash("Mỗi câu Phần I phải có đúng 4 phương án.")
                    return redirect(url_for("create_exam_ai"))
                correct_option=answer.upper()
                if correct_option not in ("A","B","C","D"):
                    flash("Đáp án Phần I phải là A/B/C/D.")
                    return redirect(url_for("create_exam_ai"))

            elif sec==2:
                if len(options_raw)!=4:
                    flash("Mỗi câu Phần II phải có đúng 4 ý a/b/c/d.")
                    return redirect(url_for("create_exam_ai"))
                tf_answers=parse_tf_key(answer)
                if len(tf_answers)!=4:
                    flash("Đáp án Phần II phải có đúng 4 giá trị Đ/S.")
                    return redirect(url_for("create_exam_ai"))

            elif sec==3:
                if not re.fullmatch(r"-?\d+(?:,\d+)?",answer or ""):
                    flash("Đáp án Phần III chỉ dùng chữ số, dấu - và dấu phẩy.")
                    return redirect(url_for("create_exam_ai"))
                short_answer=answer

            stem_json=jdump(stem)
            qid=c.execute("""
                INSERT INTO questions(
                    exam_id,original_order,section_order,section,qtype,
                    blocks_json,stem_json,image_url,correct_option,
                    short_answer,tf_answers_json
                ) VALUES(?,?,?,?,?,?,?,?,?,?,?)
            """,(
                exam_id,global_order,sec_counter[sec],sec,qtype,
                stem_json,stem_json,None,correct_option,short_answer,jdump(tf_answers)
            )).lastrowid

            for oi,op in enumerate(options_raw[:4]):
                # V5.21.9:
                # DB vẫn lưu option_key A/B/C/D để tương thích toàn hệ thống.
                # Riêng giao diện AI Phần II hiển thị a), b), c), d).
                # Không đổi key DB thành chữ thường để tránh ảnh hưởng chấm điểm.
                key="ABCD"[oi]
                oj=jdump(manual_latex_blocks(op))
                tf_val=None
                if sec==2 and oi<len(tf_answers):
                    tf_val=1 if tf_answers[oi] else 0
                c.execute("""
                    INSERT INTO options(
                        question_id,option_key,blocks_json,content_json,
                        image_url,correct_tf
                    ) VALUES(?,?,?,?,?,?)
                """,(qid,key,oj,oj,None,tf_val))

    flash("Đã xuất bản đề AI. Học sinh có thể vào làm bài.")
    return redirect(url_for("teacher_dashboard"))



@app.route("/teacher/question-bank", methods=["GET","POST"])
@login_required("teacher")
def question_bank():
    if request.method == "POST":
        f = request.files.get("file")
        title = normalize_text(request.form.get("title")) or "Ngân hàng đề"

        if not f or not f.filename or ext(f.filename) not in ALLOWED:
            flash("Ngân hàng đề chỉ nhận DOCX hoặc PDF.")
            return redirect(request.url)

        saved = UPLOAD_DIR / (
            uuid.uuid4().hex + "_bank_" + secure_filename(f.filename)
        )
        f.save(saved)

        try:
            source_ext = ext(f.filename)

            # --------------------------------------------------------
            # WORD/PDF VẪN XỬ LÝ RIÊNG, giữ nguyên code parser cũ.
            # --------------------------------------------------------
            if source_ext == "docx":
                lines = extract_word_blocks(saved)
                questions = build_questions(lines)
            else:
                lines = extract_pdf_blocks(saved)
                questions = build_questions(lines)
                if not questions:
                    lines = extract_pdf_blocks_fallback(saved)
                    questions = build_questions(lines)

            if not questions:
                raise RuntimeError("Không nhận diện được câu hỏi trong file ngân hàng.")

            with db() as c:
                ensure_question_bank_schema(c)
                cur = c.execute("""
                    INSERT INTO bank_sources(
                        title,source_file,uploaded_by
                    ) VALUES(?,?,?)
                """,(title,f.filename,session["user_id"]))
                source_id = cur.lastrowid

                for q in questions:
                    curq = c.execute("""
                        INSERT INTO bank_questions(
                            source_id,original_order,section_order,
                            section,qtype,blocks_json,
                            correct_option,short_answer,tf_answers_json
                        ) VALUES(?,?,?,?,?,?,?,?,?)
                    """,(
                        source_id,
                        q["original_order"],
                        q["section_order"],
                        q["section"],
                        q["qtype"],
                        jdump(q["stem"]),
                        q.get("correct_option"),
                        q.get("short_answer"),
                        jdump(q.get("tf_answers",[]))
                    ))
                    bank_qid = curq.lastrowid

                    for op in q.get("options",[]):
                        tf_val = None
                        if q["section"] == 2:
                            vals = q.get("tf_answers",[])
                            oi = ord(op["key"].upper())-ord("A")
                            if 0 <= oi < len(vals):
                                tf_val = 1 if vals[oi] else 0

                        c.execute("""
                            INSERT INTO bank_options(
                                bank_question_id,option_key,
                                blocks_json,correct_tf
                            ) VALUES(?,?,?,?)
                        """,(
                            bank_qid,
                            op["key"],
                            jdump(op["content"]),
                            tf_val
                        ))

            flash(
                f"Đã đưa {len(questions)} câu vào Ngân hàng đề. "
                "Giáo viên có thể chọn câu để tạo bài kiểm tra."
            )
            return redirect(url_for("question_bank"))

        except Exception as e:
            flash("Lỗi tải Ngân hàng đề: " + str(e))
            return redirect(request.url)

    with db() as c:
        ensure_question_bank_schema(c)
        sources = c.execute("""
            SELECT s.*,
                   (SELECT COUNT(*) FROM bank_questions q
                    WHERE q.source_id=s.id) AS question_count
            FROM bank_sources s
            WHERE s.uploaded_by=?
            ORDER BY s.id DESC
        """,(session["user_id"],)).fetchall()

    return render_template(
        "question_bank.html",
        sources=sources
    )


# ============================================================
# V5.15.0 — XEM ĐẦY ĐỦ CÂU TRONG MỘT NGÂN HÀNG
# ============================================================
@app.get("/teacher/question-bank/<int:source_id>")
@login_required("teacher")
def question_bank_detail(source_id):
    with db() as c:
        ensure_question_bank_schema(c)
        source = c.execute("""
            SELECT * FROM bank_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()

        if not source:
            abort(404)

        rows = c.execute("""
            SELECT * FROM bank_questions
            WHERE source_id=?
            ORDER BY section,section_order,original_order,id
        """,(source_id,)).fetchall()

        questions = []
        for q in rows:
            options = c.execute("""
                SELECT * FROM bank_options
                WHERE bank_question_id=?
                ORDER BY option_key
            """,(q["id"],)).fetchall()

            tf_vals = json.loads(q["tf_answers_json"] or "[]")

            if q["section"] == 1:
                answer_text = q["correct_option"] or ""
            elif q["section"] == 2:
                answer_text = "".join("Đ" if x else "S" for x in tf_vals)
            elif q["section"] == 3:
                answer_text = q["short_answer"] or ""
            else:
                answer_text = "Giáo viên chấm"

            questions.append({
                "id": q["id"],
                "section": q["section"],
                "section_order": q["section_order"],
                "qtype": q["qtype"],
                "blocks": json.loads(q["blocks_json"] or "[]"),
                "options": [
                    {
                        "key": o["option_key"],
                        "blocks": json.loads(o["blocks_json"] or "[]")
                    }
                    for o in options
                ],
                "answer_text": answer_text
            })

    return render_template(
        "question_bank_detail.html",
        source=source,
        questions=questions
    )


# ============================================================

# ============================================================
# V5.21.5 — QUY TRÌNH NGÂN HÀNG ĐỀ RIÊNG BIỆT
# ============================================================
def get_owned_bank_exam(c, exam_id, teacher_id):
    """
    Lấy đề được tạo từ Ngân hàng và xác nhận đúng giáo viên sở hữu.

    Bảng exams cũ không có teacher_id, vì vậy ta:
    1. đọc exams.source_file = "question_bank:<source_id>";
    2. lấy source_id;
    3. đối chiếu bank_sources.uploaded_by với giáo viên đăng nhập.
    """
    exam = c.execute(
        "SELECT * FROM exams WHERE id=?",
        (exam_id,)
    ).fetchone()

    if not exam:
        return None, None

    source_file = str(exam["source_file"] or "")
    m = re.fullmatch(r"question_bank:(\d+)", source_file)
    if not m:
        return None, None

    source_id = int(m.group(1))
    source = c.execute(
        "SELECT * FROM bank_sources WHERE id=? AND uploaded_by=?",
        (source_id, teacher_id)
    ).fetchone()

    if not source:
        return None, None

    return exam, source


def ensure_bank_workflow_column(c):
    """
    Đảm bảo database cũ có cột draft_checked.
    Hàm được gọi ngay trong từng route nên không phụ thuộc migration cũ.
    """
    cols = {
        row[1]
        for row in c.execute("PRAGMA table_info(exams)").fetchall()
    }
    if "draft_checked" not in cols:
        c.execute(
            "ALTER TABLE exams ADD COLUMN draft_checked INTEGER DEFAULT 0"
        )


# V5.21.7 — QUY TRÌNH TẠO ĐỀ TỪ NGÂN HÀNG CHỈ 3 BƯỚC
# ------------------------------------------------------------
# Bước 1: Chọn câu.
# Bước 2: Tạo đề và hiển thị ngay các câu đã chọn.
#         Có nút Hủy để quay lại chọn bộ câu mới.
# Bước 3: Xuất bản cho học sinh.
#
# Không còn bước trung gian khác trong luồng Ngân hàng đề.
# ============================================================

def _safe_float(value, default=0.0):
    """Đọc số thực từ form; hỗ trợ dấu phẩy thập phân."""
    try:
        return float(str(value).strip().replace(",", "."))
    except Exception:
        return float(default)


def _safe_int(value, default=0, minimum=None, maximum=None):
    """Đọc số nguyên an toàn, không để form lỗi làm hỏng Bước 2."""
    try:
        v = int(str(value).strip())
    except Exception:
        v = int(default)

    if minimum is not None:
        v = max(minimum, v)
    if maximum is not None:
        v = min(maximum, v)
    return v


def normalize_bank_exam_points(requested_points, selected_section_counts):
    """
    ============================================================
    CÂN ĐIỂM TỰ ĐỘNG CHO ĐỀ TẠO TỪ NGÂN HÀNG
    ============================================================
    Quy tắc cũ của hệ thống:
    - Phần II: mỗi câu tối đa 1 điểm.
    => tổng điểm Phần II phải bằng số câu Phần II được chọn.

    Để Bước 2 KHÔNG BỊ CHẶN:
    - p2 tự động = số câu Phần II.
    - p1, p3, p4 giữ tỷ lệ giáo viên nhập trong phần điểm còn lại.
    - nếu một phần không có câu thì điểm phần đó = 0.
    - tổng cuối cùng luôn = 10 (trừ trường hợp chọn >10 câu Phần II).

    Hàm trả về:
        [p1,p2,p3,p4], note
    """
    counts = {
        sec: int(selected_section_counts.get(sec, 0) or 0)
        for sec in (1,2,3,4)
    }

    n2 = counts[2]
    if n2 > 10:
        raise ValueError(
            "Phần II có hơn 10 câu được chọn. "
            "Mỗi câu tối đa 1 điểm nên tổng điểm sẽ vượt 10."
        )

    requested = list(requested_points or [2,2,3,3])
    while len(requested) < 4:
        requested.append(0.0)

    # Phần không có câu không nhận điểm.
    for idx,sec in enumerate((1,2,3,4)):
        if counts[sec] <= 0:
            requested[idx] = 0.0

    p2 = float(n2)
    remaining = max(0.0, 10.0 - p2)

    active_other = [
        idx for idx,sec in enumerate((1,3,4))
        if counts[sec] > 0
    ]

    result = [0.0, p2, 0.0, 0.0]

    # Map index trong requested: P1=0, P3=2, P4=3
    idx_map = [0,2,3]
    active_idx = [
        idx_map[i]
        for i,sec in enumerate((1,3,4))
        if counts[sec] > 0
    ]

    if active_idx:
        weights = [
            max(0.0, float(requested[i] or 0))
            for i in active_idx
        ]
        total_weight = sum(weights)

        if total_weight <= 0:
            weights = [1.0] * len(active_idx)
            total_weight = float(len(active_idx))

        allocated = 0.0
        for k,i in enumerate(active_idx):
            if k == len(active_idx)-1:
                value = remaining - allocated
            else:
                value = round(remaining * weights[k] / total_weight, 4)
                allocated += value
            result[i] = max(0.0, value)

    # Nếu chỉ có Phần II thì p2 phải là 10 mới đủ tổng;
    # trường hợp n2<10 vẫn giữ đúng điểm thật, không giả tăng điểm mỗi câu.
    total = sum(result)

    note = None
    original = [
        round(float(x or 0),4)
        for x in requested[:4]
    ]

    if abs(original[1] - p2) > 0.001 or abs(total - 10.0) < 0.001:
        note = (
            f"Điểm đã được cân tự động theo các câu được chọn: "
            f"Phần I={result[0]:g}, Phần II={result[1]:g}, "
            f"Phần III={result[2]:g}, Phần IV={result[3]:g}."
        )

    return result, note


@app.post("/teacher/question-bank/<int:source_id>/build-exam")
@login_required("teacher")
def build_exam_from_bank(source_id):
    """
    ============================================================
    BƯỚC 2 — TẠO ĐỀ TỪ CÁC CÂU ĐÃ CHỌN (V5.21.8)
    ============================================================

    Yêu cầu:
    - chỉ cần chọn ít nhất 1 câu;
    - không còn bước Kiểm tra;
    - không chặn vì điểm Phần II nhập không khớp số câu;
    - tạo xong chuyển thẳng sang trang HIỂN THỊ ĐỀ;
    - tại trang đó: Hủy hoặc Xuất bản.
    ============================================================
    """
    selected = []

    # --------------------------------------------------------
    # KHỐI 1 — đọc danh sách câu được chọn.
    # --------------------------------------------------------
    for value in request.form.getlist("question_ids"):
        try:
            qid = int(value)
            if qid > 0 and qid not in selected:
                selected.append(qid)
        except Exception:
            continue

    if not selected:
        flash(
            "Bước 1 chưa có câu nào được chọn. "
            "Hãy tích ít nhất một câu rồi bấm Bước 2 — Tạo đề."
        )
        return redirect(
            url_for("question_bank_detail", source_id=source_id)
        )

    # --------------------------------------------------------
    # KHỐI 2 — đọc thông tin đề an toàn.
    # Không để dữ liệu form sai kiểu gây lỗi 500.
    # --------------------------------------------------------
    title = normalize_text(request.form.get("title")) or "Đề từ ngân hàng"
    duration = _safe_int(
        request.form.get("duration"),
        default=90,
        minimum=1,
        maximum=600
    )

    requested_pts = [
        _safe_float(request.form.get("p1"), 2),
        _safe_float(request.form.get("p2"), 2),
        _safe_float(request.form.get("p3"), 3),
        _safe_float(request.form.get("p4"), 3),
    ]

    p2_mode = _safe_int(
        request.form.get("p2_mode"),
        default=1,
        minimum=1,
        maximum=2
    )
    if p2_mode not in (1,2):
        p2_mode = 1

    max_violations = _safe_int(
        request.form.get("max_violations"),
        default=3,
        minimum=1,
        maximum=100
    )

    marks = ",".join("?" for _ in selected)

    try:
        with db() as c:
            # ------------------------------------------------
            # KHỐI 3 — đảm bảo bảng Ngân hàng tồn tại.
            # ------------------------------------------------
            ensure_question_bank_schema(c)

            source = c.execute("""
                SELECT * FROM bank_sources
                WHERE id=? AND uploaded_by=?
            """,(source_id,session["user_id"])).fetchone()

            if not source:
                abort(404)

            # ------------------------------------------------
            # KHỐI 4 — chỉ lấy đúng câu thuộc ngân hàng này.
            # ------------------------------------------------
            bank_rows = c.execute(f"""
                SELECT * FROM bank_questions
                WHERE source_id=? AND id IN ({marks})
                ORDER BY section,section_order,original_order,id
            """,(source_id,*selected)).fetchall()

            if not bank_rows:
                flash(
                    "Không tìm thấy các câu đã chọn trong Ngân hàng. "
                    "Hãy tải lại trang và chọn lại."
                )
                return redirect(
                    url_for("question_bank_detail", source_id=source_id)
                )

            if len(bank_rows) != len(selected):
                flash(
                    "Một số câu đã chọn không còn tồn tại. "
                    "Hệ thống chỉ tạo đề khi tất cả câu đều hợp lệ."
                )
                return redirect(
                    url_for("question_bank_detail", source_id=source_id)
                )

            # ------------------------------------------------
            # KHỐI 5 — đếm câu từng phần và tự cân điểm.
            #
            # Đây là điểm sửa quan trọng:
            # KHÔNG redirect về Bước 1 chỉ vì p2 != số câu PII.
            # ------------------------------------------------
            counts = {1:0,2:0,3:0,4:0}
            for row in bank_rows:
                sec = int(row["section"] or 1)
                if sec in counts:
                    counts[sec] += 1

            try:
                pts, point_note = normalize_bank_exam_points(
                    requested_pts,
                    counts
                )
            except ValueError as e:
                flash(str(e))
                return redirect(
                    url_for("question_bank_detail", source_id=source_id)
                )

            # ------------------------------------------------
            # KHỐI 6 — tạo exam ở trạng thái nháp published=0.
            # ------------------------------------------------
            cur = c.execute("""
                INSERT INTO exams(
                    title,source_file,question_count,published,
                    duration_minutes,
                    part1_points,part2_points,part3_points,part4_points,
                    p2_item_a,p2_item_b,p2_item_c,p2_item_d,
                    part2_scoring_mode,anti_cheat,max_violations
                ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,(
                title,
                "question_bank:" + str(source_id),
                len(bank_rows),
                0,
                duration,
                *pts,
                0.25,0.25,0.25,0.25,
                p2_mode,
                1 if request.form.get("anti_cheat") else 0,
                max_violations
            ))
            exam_id = cur.lastrowid

            # ------------------------------------------------
            # KHỐI 7 — clone nguyên câu + đáp án + options
            # từ Ngân hàng sang đề nháp.
            # ------------------------------------------------
            sec_counter = {1:0,2:0,3:0,4:0}
            global_order = 0

            for bq in bank_rows:
                global_order += 1
                sec = int(bq["section"] or 1)
                if sec not in sec_counter:
                    sec = 1
                sec_counter[sec] += 1

                stem = bq["blocks_json"] or "[]"

                # JSON lỗi ở một câu không được làm hỏng cả đề.
                try:
                    stem_blocks = json.loads(stem)
                except Exception:
                    stem_blocks = []
                    stem = "[]"

                qid = c.execute("""
                    INSERT INTO questions(
                        exam_id,original_order,section_order,
                        section,qtype,blocks_json,stem_json,
                        image_url,correct_option,short_answer,tf_answers_json
                    ) VALUES(?,?,?,?,?,?,?,?,?,?,?)
                """,(
                    exam_id,
                    global_order,
                    sec_counter[sec],
                    sec,
                    bq["qtype"],
                    stem,
                    stem,
                    first_image(stem_blocks),
                    bq["correct_option"],
                    bq["short_answer"],
                    bq["tf_answers_json"] or "[]"
                )).lastrowid

                ops = c.execute("""
                    SELECT * FROM bank_options
                    WHERE bank_question_id=?
                    ORDER BY option_key
                """,(bq["id"],)).fetchall()

                for op in ops:
                    oj = op["blocks_json"] or "[]"

                    try:
                        option_blocks = json.loads(oj)
                    except Exception:
                        option_blocks = []
                        oj = "[]"

                    c.execute("""
                        INSERT INTO options(
                            question_id,option_key,
                            blocks_json,content_json,
                            image_url,correct_tf
                        ) VALUES(?,?,?,?,?,?)
                    """,(
                        qid,
                        op["option_key"],
                        oj,
                        oj,
                        first_image(option_blocks),
                        op["correct_tf"]
                    ))

        # ----------------------------------------------------
        # KHỐI 8 — Bước 2 thành công:
        # chuyển THẲNG sang trang hiển thị đề vừa tạo.
        # ----------------------------------------------------
        flash(
            f"Bước 2 hoàn tất: đã tạo đề gồm {len(bank_rows)} câu."
        )
        if point_note:
            flash(point_note)

        return redirect(
            url_for("bank_exam_preview", exam_id=exam_id)
        )

    except Exception as e:
        # Không để lỗi DB/JSON biến thành trang trắng.
        flash(
            "Không tạo được đề từ Ngân hàng: " + str(e)
        )
        return redirect(
            url_for("question_bank_detail", source_id=source_id)
        )



@app.get("/teacher/question-bank/exam/<int:exam_id>/preview")
@login_required("teacher")
def bank_exam_preview(exam_id):
    """
    BƯỚC 2 — HIỂN THỊ ĐỀ ĐÃ TẠO TỪ CÂU ĐƯỢC CHỌN.

    Trang này:
    - hiển thị toàn bộ câu hỏi đã chọn;
    - hiển thị đáp án cho giáo viên kiểm tra;
    - có nút HỦY để xóa đề nháp và quay lại chọn câu;
    - có nút XUẤT BẢN để chuyển published=1.
    """
    with db() as c:
        exam, source = get_owned_bank_exam(
            c,
            exam_id,
            session["user_id"]
        )
        if not exam:
            abort(404)

        question_count = c.execute(
            "SELECT COUNT(*) FROM questions WHERE exam_id=?",
            (exam_id,)
        ).fetchone()[0]

    return render_template(
        "bank_exam_preview.html",
        exam=exam,
        source=source,
        questions=get_exam_questions(exam_id),
        question_count=question_count
    )


@app.post("/teacher/question-bank/exam/<int:exam_id>/cancel")
@login_required("teacher")
def bank_exam_cancel(exam_id):
    """
    HỦY BẢN NHÁP:
    - xóa đề vừa tạo khỏi exams/questions/options;
    - quay lại đúng ngân hàng để giáo viên chọn câu mới.
    """
    with db() as c:
        exam, source = get_owned_bank_exam(
            c,
            exam_id,
            session["user_id"]
        )
        if not exam:
            abort(404)

        source_id = source["id"]

        qids = [
            r["id"] for r in c.execute(
                "SELECT id FROM questions WHERE exam_id=?",
                (exam_id,)
            ).fetchall()
        ]

        if qids:
            marks = ",".join("?" for _ in qids)

            # Xóa options của các câu
            c.execute(
                f"DELETE FROM options WHERE question_id IN ({marks})",
                qids
            )

            # Các bảng phụ có thể không tồn tại ở DB cũ.
            for table, col in [
                ("answers", "question_id"),
                ("student_answers", "question_id"),
            ]:
                try:
                    c.execute(
                        f"DELETE FROM {table} WHERE {col} IN ({marks})",
                        qids
                    )
                except sqlite3.OperationalError:
                    pass

        # Xóa các dữ liệu làm bài nếu có nhưng đề nháp thường chưa có.
        for sql, params in [
            ("DELETE FROM attempts WHERE exam_id=?", (exam_id,)),
            ("DELETE FROM questions WHERE exam_id=?", (exam_id,)),
            ("DELETE FROM exams WHERE id=?", (exam_id,))
        ]:
            try:
                c.execute(sql, params)
            except sqlite3.OperationalError:
                pass

    flash("Đã hủy đề nháp. Bạn có thể chọn lại các câu khác.")
    return redirect(
        url_for("question_bank_detail", source_id=source_id)
    )


@app.route(
    "/teacher/question-bank/exam/<int:exam_id>/publish",
    methods=["GET","POST"]
)
@login_required("teacher")
def bank_exam_publish(exam_id):
    """
    ============================================================
    BƯỚC 3 — XUẤT BẢN (V5.21.8)
    ============================================================
    Không còn draft_checked / bước kiểm tra trung gian.

    Chỉ cần:
    - đề thuộc đúng giáo viên;
    - đề có ít nhất 1 câu.
    Sau đó:
        published = 1
    ============================================================
    """
    try:
        with db() as c:
            exam, source = get_owned_bank_exam(
                c,
                exam_id,
                session["user_id"]
            )

            if not exam:
                abort(404)

            n = c.execute(
                "SELECT COUNT(*) FROM questions WHERE exam_id=?",
                (exam_id,)
            ).fetchone()[0]

            if n <= 0:
                flash("Không thể xuất bản vì đề chưa có câu hỏi.")
                return redirect(
                    url_for("bank_exam_preview", exam_id=exam_id)
                )

            c.execute(
                "UPDATE exams SET published=1 WHERE id=?",
                (exam_id,)
            )

        flash(
            "Bước 3 hoàn tất: đề đã xuất bản. "
            "Học sinh có thể vào mục Làm bài."
        )
        return redirect(
            url_for("bank_exam_preview", exam_id=exam_id)
        )

    except Exception as e:
        flash("Không xuất bản được đề: " + str(e))
        return redirect(
            url_for("bank_exam_preview", exam_id=exam_id)
        )



@app.post("/teacher/question-bank/<int:source_id>/delete")
@login_required("teacher")
def delete_question_bank(source_id):
    with db() as c:
        ensure_question_bank_schema(c)
        source = c.execute("""
            SELECT * FROM bank_sources
            WHERE id=? AND uploaded_by=?
        """,(source_id,session["user_id"])).fetchone()
        if not source:
            abort(404)

        qids = [
            r["id"] for r in c.execute(
                "SELECT id FROM bank_questions WHERE source_id=?",
                (source_id,)
            ).fetchall()
        ]

        if qids:
            marks = ",".join("?" for _ in qids)
            c.execute(
                f"DELETE FROM bank_options "
                f"WHERE bank_question_id IN ({marks})",
                qids
            )

        c.execute("DELETE FROM bank_questions WHERE source_id=?",(source_id,))
        c.execute("DELETE FROM bank_sources WHERE id=?",(source_id,))

    flash("Đã xóa ngân hàng đề.")
    return redirect(url_for("question_bank"))


@app.get("/student")
@login_required("student")
def student_dashboard():
    """
    V5.12.5 — HỌC SINH CHỈ THẤY ĐỀ HỢP LỆ

    Điều kiện hiển thị:
    - đề vẫn còn tồn tại trong bảng exams;
    - giáo viên đã xuất bản: published = 1.

    Khi giáo viên xóa đề, bản ghi exams bị xóa vật lý nên đề tự
    biến mất khỏi danh sách học sinh ngay lần tải trang tiếp theo.
    """
    with db() as c:
        exams=c.execute(
            "SELECT * FROM exams WHERE published=1 ORDER BY id DESC"
        ).fetchall()

    return render_template(
        "student_dashboard.html",
        exams=exams
    )

@app.get("/student/exam/<int:exam_id>")
@login_required("student")
def take_exam(exam_id):
    # KHỐI 5 — HỌC SINH: chỉ mở đề đã xuất bản; phiên làm bài được tạo tự động.
    with db() as c:
        # V5.12.5: kể cả học sinh còn URL cũ, đề đã xóa hoặc
        # chưa xuất bản đều không thể mở.
        pub=c.execute(
            "SELECT id FROM exams WHERE id=? AND published=1",
            (exam_id,)
        ).fetchone()
    if not pub:
        flash("Đề chưa được giáo viên xuất bản hoặc không tồn tại.")
        return redirect(url_for("student_dashboard"))
    se=create_student_exam(exam_id,session["user_id"])
    if not se:
        flash("Không thể tạo phiên làm bài. Hãy báo giáo viên kiểm tra đề đã xuất bản.")
        return redirect(url_for("student_dashboard"))
    order=json.loads(se["question_order_json"]); omap=json.loads(se["option_map_json"])
    with db() as c:
        exam=c.execute("SELECT * FROM exams WHERE id=?",(exam_id,)).fetchone(); data=[]
        display_counters={1:0,2:0,3:0,4:0}
        last_section=None
        for qid in order:
            q=c.execute("SELECT * FROM questions WHERE id=?",(qid,)).fetchone()
            if not q: continue
            opts={o["option_key"]:o for o in c.execute("SELECT * FROM options WHERE question_id=?",(qid,)).fetchall()}
            display=[]
            for key in omap.get(str(qid),[]):
                o=opts[key]; display.append({"key":key,"blocks":json.loads((o["blocks_json"] or (o["content_json"] if "content_json" in o.keys() else "[]") or "[]"))})
            ans=c.execute("SELECT selected_original_key,answer_json FROM student_answers WHERE student_exam_id=? AND question_id=?",(se["id"],qid)).fetchone()
            qblocks = q["blocks_json"] or (q["stem_json"] if "stem_json" in q.keys() else "[]") or "[]"
            selected = None
            if ans:
                if q["qtype"]=="mcq": selected=ans["selected_original_key"]
                elif ans["answer_json"]:
                    try: selected=json.loads(ans["answer_json"])
                    except: selected=None
            display_counters[q["section"]]=display_counters.get(q["section"],0)+1
            data.append({"id":q["id"],"order":q["original_order"],"section_order":display_counters[q["section"]],"section":q["section"],"qtype":q["qtype"],"blocks":json.loads(qblocks),"options":display,"selected":selected})
    return render_template("ai_exam.html",exam=exam,student_exam=se,questions=data)

# ============================================================
# V5.11.1 — CHẤM ĐIỂM TỪNG CÂU PHẦN II
# Hai phương án áp dụng ĐỘC LẬP cho từng câu Phần II.
# Mỗi câu có 4 ý và tối đa 1,00 điểm.
# PA1: 1/2/3/4 ý đúng = 0,25/0,50/0,75/1,00.
# PA2: 1/2/3/4 ý đúng = 0,10/0,25/0,50/1,00.
# Nếu Phần II có nhiều câu, điểm Phần II = tổng điểm của từng câu.
# ============================================================
def score_part2_question(statement_correct, mode=1):
    correct_count = sum(bool(x) for x in list(statement_correct)[:4])
    if mode == 2:
        return {0:0.00,1:0.10,2:0.25,3:0.50,4:1.00}[correct_count]
    return correct_count * 0.25

# ============================================================
# KHỐI ĐIỂM — TÍNH ĐIỂM TỪNG CÂU
# Phần I và III: điểm mỗi câu bằng nhau.
# Phần II: MỖI CÂU tối đa 1 điểm. Chọn một trong 2 phương án
# chấm cho từng câu; không chia 1 điểm của cả Phần II cho toàn bộ câu.
# ============================================================
def question_score(c, exam, q, answer):
    sec=q['section']; qtype=q['qtype']
    if sec==1:
        n=c.execute('SELECT COUNT(*) FROM questions WHERE exam_id=? AND section=1',(exam['id'],)).fetchone()[0]
        correct=int(str(answer)==str(q['correct_option'])) if q['correct_option'] else 0
        return round(float(exam['part1_points'])/n,4) if n and correct else 0
    if sec==3:
        n=c.execute('SELECT COUNT(*) FROM questions WHERE exam_id=? AND section=3',(exam['id'],)).fetchone()[0]
        got=normalize_text(str(answer or '')).strip().lower()
        target=normalize_text(q['short_answer'] or '').strip().lower()
        correct=bool(target) and got==target
        return round(float(exam['part3_points'])/n,4) if n and correct else 0
    if sec==2:
        # V5.11.1 — chấm độc lập TỪNG CÂU theo phương án của đề.
        vals={str(k):bool(v) for k,v in (answer or {}).items()}
        rows=c.execute('SELECT option_key,correct_tf FROM options WHERE question_id=? ORDER BY option_key',(q['id'],)).fetchall()
        statement_correct=[]
        for r in rows[:4]:
            statement_correct.append(bool(r['correct_tf'])==vals.get(r['option_key']))
        return round(score_part2_question(statement_correct, int(exam['part2_scoring_mode'] or 1)),4)
    return 0

@app.post("/student/exam/<int:student_exam_id>/answer")
@login_required("student")
def save_answer(student_exam_id):
    data=request.get_json(silent=True) or {}; qid=int(data.get("question_id")); answer=data.get("answer")
    with db() as c:
        se=c.execute("SELECT * FROM student_exams WHERE id=? AND student_id=? AND submitted_at IS NULL",(student_exam_id,session["user_id"])).fetchone()
        if not se: abort(403)
        q=c.execute("SELECT * FROM questions WHERE id=? AND exam_id=?",(qid,se["exam_id"])).fetchone()
        if not q: return jsonify(ok=False),400
        exam=c.execute("SELECT * FROM exams WHERE id=?",(se["exam_id"],)).fetchone()
        correct=None
        if q["qtype"]=="mcq":
            allowed=json.loads(se["option_map_json"]).get(str(qid),[])
            if str(answer) not in allowed: return jsonify(ok=False,error="Phương án không hợp lệ"),400
            correct=int(str(answer)==str(q["correct_option"])) if q["correct_option"] else None
        elif q["qtype"]=="tf":
            vals={str(k):bool(v) for k,v in (answer or {}).items()}; rows=c.execute("SELECT option_key,correct_tf FROM options WHERE question_id=?",(qid,)).fetchall()
            correct=int(bool(rows) and all(bool(r["correct_tf"])==vals.get(r["option_key"]) for r in rows))
        elif q["qtype"]=="short":
            got=normalize_text(str(answer or "")).strip()
            if not re.fullmatch(r"[-0-9,]+", got):
                return jsonify(ok=False,error="Câu trả lời ngắn chỉ cho phép chữ số, dấu - và dấu ,"),400
            target=normalize_text(q["short_answer"] or "").lower(); correct=int(bool(target) and got.lower()==target)
        score=question_score(c,exam,q,answer)
        c.execute("INSERT INTO student_answers(student_exam_id,question_id,answer_json,is_correct,score,selected_original_key) VALUES(?,?,?,?,?,?) ON CONFLICT(student_exam_id,question_id) DO UPDATE SET answer_json=excluded.answer_json,is_correct=excluded.is_correct,score=excluded.score,selected_original_key=excluded.selected_original_key",(student_exam_id,qid,jdump(answer),correct,score,str(answer) if q["qtype"]=="mcq" else None))
    return jsonify(ok=True,score=score)

@app.post("/student/exam/<int:student_exam_id>/event")
@login_required("student")
def anti_event(student_exam_id):
    """
    V5.11.6 — CHỐNG GIAN LẬN THEO YÊU CẦU MỚI

    Chỉ tính 1 vi phạm khi học sinh đã bắt đầu làm bài, chưa nộp,
    và rời khỏi màn hình/trang làm bài.

    Các event khác không làm tăng violations.
    """
    data=request.get_json(silent=True) or {}
    event=normalize_text(data.get("event"))[:80]
    details=normalize_text(data.get("details"))[:300]

    with db() as c:
        se=c.execute(
            "SELECT * FROM student_exams WHERE id=? AND student_id=? AND submitted_at IS NULL",
            (student_exam_id,session["user_id"])
        ).fetchone()
        if not se:
            # Nếu bài đã nộp thì không ghi thêm vi phạm.
            return jsonify(ok=True,ignored=True)

        exam=c.execute("SELECT * FROM exams WHERE id=?",(se["exam_id"],)).fetchone()

        # Chỉ duy nhất event này được tính là vi phạm.
        if event != "leave_exam_screen":
            return jsonify(ok=True,violations=int(se["violations"] or 0),ignored=True)

        violations=int(se["violations"] or 0)+1
        c.execute(
            "INSERT INTO anti_cheat_logs(student_exam_id,event_type,details) VALUES(?,?,?)",
            (student_exam_id,event,details or "Rời màn hình/trang khi chưa nộp bài")
        )
        c.execute(
            "UPDATE student_exams SET violations=? WHERE id=?",
            (violations,student_exam_id)
        )

        force=bool(
            exam and exam["anti_cheat"] and violations>=int(exam["max_violations"] or 0)
        )

    return jsonify(ok=True,violations=violations,force_submit=force)

@app.post("/student/exam/<int:student_exam_id>/submit")
@login_required("student")
def submit_exam(student_exam_id):
    with db() as c:
        se=c.execute("SELECT * FROM student_exams WHERE id=? AND student_id=? AND submitted_at IS NULL",(student_exam_id,session["user_id"])).fetchone()
        if not se: abort(403)
        e=c.execute("SELECT * FROM exams WHERE id=?",(se["exam_id"],)).fetchone(); total=0
        # Điểm I–III đã được tính và lưu theo từng câu ngay khi học sinh trả lời.
        total=float(c.execute("SELECT COALESCE(SUM(score),0) FROM student_answers WHERE student_exam_id=?",(student_exam_id,)).fetchone()[0])
        # V5.11.6: bấm Nộp bài không tạo thêm event/log vi phạm.
        # Part IV is teacher graded later; current score is automatically scored I-III.
        total=round(total,2)
        c.execute("UPDATE student_exams SET submitted_at=CURRENT_TIMESTAMP,score=? WHERE id=?",(total,student_exam_id))
        update_roster_scores(e["id"])
    return jsonify(ok=True,score=total)

@app.route("/teacher/exam/<int:exam_id>/grade", methods=["GET","POST"])
@login_required("teacher")
def grade_exam(exam_id):
    with db() as c:
        exam=c.execute("SELECT * FROM exams WHERE id=?",(exam_id,)).fetchone()
        if not exam: abort(404)
        if request.method=="POST":
            rows=c.execute("SELECT se.id,se.score FROM student_exams se WHERE se.exam_id=? AND se.submitted_at IS NOT NULL",(exam_id,)).fetchall()
            for r in rows:
                raw=request.form.get(f"part4_{r['id']}","0").replace(',','.')
                try: p4=max(0,min(float(raw),float(exam['part4_points'])))
                except: p4=0
                total=round(float(r['score'] or 0)+p4,2)
                c.execute("UPDATE student_exams SET score=? WHERE id=?",(total,r['id']))
            update_roster_scores(exam_id)
            flash("Đã lưu điểm Phần IV và cập nhật Excel.")
            return redirect(url_for("grade_exam",exam_id=exam_id))
        rows=c.execute("SELECT se.id,se.score,u.full_name,u.student_code FROM student_exams se JOIN users u ON u.id=se.student_id WHERE se.exam_id=? AND se.submitted_at IS NOT NULL ORDER BY u.full_name",(exam_id,)).fetchall()
    return render_template("grade.html",exam=exam,rows=rows)


# ============================================================
# KHỐI 8 — KẾT QUẢ THEO TỪNG ĐỀ + EXCEL
# Giáo viên bấm "Xem kết quả & Excel" để xem điểm từng học sinh,
# số lỗi gian lận, chi tiết lỗi và tải Excel riêng cho đề.
# ============================================================
def _result_rows(exam_id):
    """V5.11.5 — kết quả giáo viên, an toàn với dữ liệu cũ/NULL."""
    with db() as c:
        exam=c.execute("SELECT * FROM exams WHERE id=?",(exam_id,)).fetchone()
        if not exam: return None,[]
        students=c.execute("""SELECT se.id AS student_exam_id,COALESCE(se.score,0) AS score,
            COALESCE(se.violations,0) AS violations,se.submitted_at,
            COALESCE(u.full_name,'Không xác định') AS full_name,COALESCE(u.student_code,'') AS student_code
            FROM student_exams se LEFT JOIN users u ON u.id=se.student_id
            WHERE se.exam_id=? ORDER BY COALESCE(u.full_name,''),se.id""",(exam_id,)).fetchall()
        rows=[]
        for r in students:
            parts={}
            for sec in (1,2,3):
                v=c.execute("""SELECT COALESCE(SUM(COALESCE(a.score,0)),0) FROM student_answers a
                    JOIN questions q ON q.id=a.question_id WHERE a.student_exam_id=? AND q.section=?""",(r['student_exam_id'],sec)).fetchone()[0]
                try: parts[sec]=round(float(v or 0),2)
                except: parts[sec]=0.0
            try: total=round(float(r['score'] or 0),2)
            except: total=0.0
            p4=round(max(0,total-parts[1]-parts[2]-parts[3]),2)
            logs=c.execute("SELECT event_type,details,created_at FROM anti_cheat_logs WHERE student_exam_id=? ORDER BY id",(r['student_exam_id'],)).fetchall()
            detail='; '.join(f"{x['created_at']} — {x['event_type']}: {x['details'] or ''}" for x in logs) if logs else 'Không có'
            rows.append({'student_exam_id':r['student_exam_id'],'full_name':r['full_name'] or '','student_code':r['student_code'] or '',
                         'p1':parts[1],'p2':parts[2],'p3':parts[3],'p4':p4,'score':total,'violations':int(r['violations'] or 0),
                         'anti_detail':detail,'submitted_at':r['submitted_at'] or ''})
        return exam,rows

@app.get('/teacher/exam/<int:exam_id>/results')
@login_required('teacher')
def exam_results(exam_id):
    exam,rows=_result_rows(exam_id)
    if not exam: abort(404)
    return render_template('exam_results.html',exam=exam,rows=rows)

@app.get('/teacher/exam/<int:exam_id>/results.xlsx')
@login_required('teacher')
def exam_results_excel(exam_id):
    """
    V5.11.9 — TẢI EXCEL KẾT QUẢ THEO TOÀN BỘ DANH SÁCH LỚP

    File danh sách thật của hệ thống được import_roster() lưu tại:
        instance/roster.xlsx

    Quy tắc:
    - Giữ toàn bộ học sinh trong danh sách.
    - Không làm bài: mọi điểm = 0, Lỗi = 0,
      Nhận xét = "Không làm bài".
    - Có mở bài nhưng chưa nộp:
      Nhận xét = "Chưa nộp bài".
    - Đã nộp:
      cập nhật điểm, lỗi và Nhận xét = "Đã làm bài".
    """
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font
    from flask import send_file

    with db() as c:
        exam = c.execute("SELECT * FROM exams WHERE id=?", (exam_id,)).fetchone()
        if not exam:
            abort(404)

        # V5.11.9: dùng đúng file roster mà import_roster() đang quản lý.
        roster = ROSTER_PATH
        if not roster.exists():
            flash("Chưa có file danh sách học sinh. Hãy tải danh sách Excel lên trước.")
            return redirect(url_for("exam_results", exam_id=exam_id))

        wb = load_workbook(roster)
        ws = wb[wb.sheetnames[0]]

        # Tìm hàng tiêu đề, không giả định tiêu đề ở dòng 1.
        header_row = None
        for rr in range(1, min(ws.max_row, 20) + 1):
            vals = [normalize_text(str(ws.cell(rr, cc).value or "")) for cc in range(1, ws.max_column + 1)]
            if any(v.lower() in ("mã học sinh", "mã hs") for v in vals):
                header_row = rr
                break

        if not header_row:
            flash("Không tìm thấy cột 'Mã học sinh' trong file danh sách.")
            return redirect(url_for("exam_results", exam_id=exam_id))

        def norm(v):
            return normalize_text(str(v or "")).strip().lower()

        headers = {
            norm(ws.cell(header_row, col).value): col
            for col in range(1, ws.max_column + 1)
            if ws.cell(header_row, col).value is not None
        }

        def find_col(*names):
            for name in names:
                col = headers.get(norm(name))
                if col:
                    return col
            return None

        code_col = find_col("Mã học sinh", "Mã HS")
        name_col = find_col("Họ và tên", "Họ tên", "Tên học sinh")

        if not code_col:
            flash("File danh sách thiếu cột Mã học sinh.")
            return redirect(url_for("exam_results", exam_id=exam_id))

        def ensure_col(title, *aliases):
            col = find_col(title, *aliases)
            if col:
                return col
            col = ws.max_column + 1
            ws.cell(header_row, col).value = title
            ws.cell(header_row, col).font = Font(bold=True)
            headers[norm(title)] = col
            return col

        tn_col = ensure_col("TN", "Phần I")
        ds_col = ensure_col("DS", "ĐS", "Phần II")
        tln_col = ensure_col("TLN", "Phần III")
        tl_col = ensure_col("TL", "Phần IV")
        err_col = ensure_col("Lỗi", "Vi phạm", "Số lỗi", "Lỗi gian lận")
        total_col = ensure_col("Tổng", "Tổng điểm", "Điểm")
        note_col = ensure_col("Nhận xét", "Ghi chú")

        # Khởi tạo toàn bộ danh sách: 0 điểm + Không làm bài.
        row_by_code = {}
        for rr in range(header_row + 1, ws.max_row + 1):
            code = normalize_text(str(ws.cell(rr, code_col).value or "")).strip()
            name = normalize_text(str(ws.cell(rr, name_col).value or "")).strip() if name_col else ""

            if not code and not name:
                continue

            if code:
                row_by_code[code] = rr

            for col in (tn_col, ds_col, tln_col, tl_col, err_col, total_col):
                ws.cell(rr, col).value = 0
            ws.cell(rr, note_col).value = "Không làm bài"

        # Lấy phiên mới nhất của từng học sinh trong đúng đề.
        attempts = c.execute("""
            SELECT se.*, u.student_code
            FROM student_exams se
            LEFT JOIN users u ON u.id=se.student_id
            JOIN (
                SELECT student_id, MAX(id) AS max_id
                FROM student_exams
                WHERE exam_id=?
                GROUP BY student_id
            ) latest ON latest.max_id=se.id
            WHERE se.exam_id=?
        """, (exam_id, exam_id)).fetchall()

        for se in attempts:
            code = normalize_text(str(se["student_code"] or "")).strip()
            rr = row_by_code.get(code)
            if not rr:
                continue

            parts = {}
            for sec in (1, 2, 3):
                val = c.execute("""
                    SELECT COALESCE(SUM(COALESCE(a.score,0)),0)
                    FROM student_answers a
                    JOIN questions q ON q.id=a.question_id
                    WHERE a.student_exam_id=? AND q.section=?
                """, (se["id"], sec)).fetchone()[0]
                parts[sec] = round(float(val or 0), 2)

            total = round(float(se["score"] or 0), 2)
            p4 = round(max(0.0, total - parts[1] - parts[2] - parts[3]), 2)

            ws.cell(rr, tn_col).value = parts[1]
            ws.cell(rr, ds_col).value = parts[2]
            ws.cell(rr, tln_col).value = parts[3]
            ws.cell(rr, tl_col).value = p4
            ws.cell(rr, err_col).value = int(se["violations"] or 0)
            ws.cell(rr, total_col).value = total
            ws.cell(rr, note_col).value = "Đã làm bài" if se["submitted_at"] else "Chưa nộp bài"

        # Định dạng cơ bản.
        ws.freeze_panes = f"A{header_row + 1}"
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="center")

        export_dir = BASE / "exports"
        export_dir.mkdir(exist_ok=True)
        output = export_dir / f"ket_qua_de_{exam_id}.xlsx"
        wb.save(output)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"Ket_qua_de_{exam_id}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )



# ============================================================
# V5.12.4 — XÓA ĐỀ KIỂM TRA
# ============================================================
# Chức năng dành cho giáo viên:
# - Chỉ xóa đề thuộc tài khoản giáo viên đang đăng nhập.
# - Xóa dữ liệu bài làm/đáp án/câu hỏi liên quan trước.
# - Xóa file đề gốc trên ổ đĩa nếu file vẫn tồn tại.
# - Dùng POST để tránh xóa nhầm chỉ vì mở một đường dẫn.
# ============================================================
@app.post("/teacher/exam/<int:exam_id>/delete")
@login_required("teacher")
def delete_exam(exam_id):
    """
    V5.12.6 — XÓA ĐỀ CHỈ DÀNH CHO GIÁO VIÊN

    Sau khi xóa:
    - route được bảo vệ bởi @login_required('teacher');
    - đề biến mất khỏi bảng exams;
    - học sinh không còn thấy đề trên dashboard;
    - URL cũ cũng không mở được vì take_exam yêu cầu đề còn tồn tại
      và published=1;
    - dọn dữ liệu bài làm, log gian lận, đáp án, phương án và câu hỏi.
    """
    with db() as c:
        # V5.12.6:
        # Bảng exams của dự án hiện tại không có cột teacher_id.
        # Route này đã có @login_required("teacher"), vì vậy chỉ
        # tài khoản giáo viên mới có quyền thực hiện thao tác xóa.
        exam = c.execute(
            "SELECT * FROM exams WHERE id=?",
            (exam_id,)
        ).fetchone()

        if not exam:
            abort(404)

        # Ghi nhớ file vật lý của đề trước khi xóa DB.
        physical_files = []
        for key in ("file_path", "source_path", "original_path"):
            if key in exam.keys() and exam[key]:
                try:
                    physical_files.append(Path(exam[key]))
                except Exception:
                    pass

        attempt_ids = [
            r["id"]
            for r in c.execute(
                "SELECT id FROM student_exams WHERE exam_id=?",
                (exam_id,)
            ).fetchall()
        ]

        question_ids = [
            r["id"]
            for r in c.execute(
                "SELECT id FROM questions WHERE exam_id=?",
                (exam_id,)
            ).fetchall()
        ]

        # 1. Log chống gian lận.
        if attempt_ids:
            marks = ",".join("?" for _ in attempt_ids)
            c.execute(
                f"DELETE FROM anti_cheat_logs "
                f"WHERE student_exam_id IN ({marks})",
                attempt_ids
            )

            # 2. Đáp án học sinh.
            c.execute(
                f"DELETE FROM student_answers "
                f"WHERE student_exam_id IN ({marks})",
                attempt_ids
            )

        # 3. Phiên làm bài.
        c.execute(
            "DELETE FROM student_exams WHERE exam_id=?",
            (exam_id,)
        )

        # 4. Phương án câu hỏi — xóa tường minh để hỗ trợ DB cũ.
        if question_ids:
            marks = ",".join("?" for _ in question_ids)
            c.execute(
                f"DELETE FROM options "
                f"WHERE question_id IN ({marks})",
                question_ids
            )

        # 5. Câu hỏi và cấu hình đề.
        c.execute(
            "DELETE FROM questions WHERE exam_id=?",
            (exam_id,)
        )

        table_names = {
            r["name"]
            for r in c.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            ).fetchall()
        }

        if "exam_settings" in table_names:
            c.execute(
                "DELETE FROM exam_settings WHERE exam_id=?",
                (exam_id,)
            )

        # 6. Xóa bản ghi đề cuối cùng.
        c.execute(
            "DELETE FROM exams WHERE id=?",
            (exam_id,)
        )

        c.commit()

    # 7. Xóa file vật lý nếu có.
    for p in physical_files:
        try:
            if p.exists() and p.is_file():
                p.unlink()
        except Exception:
            pass

    flash(
        "Đã xóa đề. Học sinh sẽ không còn nhìn thấy hoặc làm đề này."
    )
    return redirect(url_for("teacher_dashboard"))

@app.get('/teacher/exam/<int:exam_id>/student/<int:student_exam_id>')
@login_required('teacher')
def student_result_detail(exam_id,student_exam_id):
    with db() as c:
        se=c.execute("SELECT se.*,COALESCE(u.full_name,'Không xác định') AS full_name,COALESCE(u.student_code,'') AS student_code FROM student_exams se LEFT JOIN users u ON u.id=se.student_id WHERE se.id=? AND se.exam_id=?",(student_exam_id,exam_id)).fetchone()
        if not se: abort(404)
        exam=c.execute('SELECT * FROM exams WHERE id=?',(exam_id,)).fetchone()
        answers=c.execute('SELECT a.*,q.section,q.section_order,q.qtype,q.blocks_json,q.correct_option,q.short_answer FROM student_answers a JOIN questions q ON q.id=a.question_id WHERE a.student_exam_id=? ORDER BY q.section,q.section_order',(student_exam_id,)).fetchall()
        logs=c.execute('SELECT event_type,details,created_at FROM anti_cheat_logs WHERE student_exam_id=? ORDER BY id',(student_exam_id,)).fetchall()
    return render_template('student_result_detail.html',exam=exam,se=se,answers=answers,logs=logs)

@app.get("/student/result/<int:student_exam_id>")
@login_required("student")
def result(student_exam_id):
    with db() as c: se=c.execute("SELECT * FROM student_exams WHERE id=? AND student_id=?",(student_exam_id,session["user_id"])).fetchone()
    if not se: abort(404)
    return render_template("result.html",se=se)

# V5.23.0 — Gunicorn import app:app nên cần init DB ở đây.
init_db()

if __name__=="__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(
        host="0.0.0.0",
        port=port,
        debug=not PRODUCTION
    )
