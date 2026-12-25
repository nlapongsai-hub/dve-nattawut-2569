from __future__ import annotations

import datetime
import io
import json
import os
import re
import sqlite3
import uuid
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor
from flask import (
    Flask,
    abort,
    flash,
    redirect,
    render_template,
    render_template_string,
    request,
    send_file,
    send_from_directory,
    session,
    url_for,
)
from PIL import Image, ImageOps

ROOT = Path(__file__).resolve().parent
DB_PATH = ROOT / "data" / "system.sqlite3"
UPLOAD_DIR = ROOT / "uploads"
DOCS_DIR = ROOT / "source_docs"
OUT_DIR = ROOT / "generated"

for folder in (UPLOAD_DIR, OUT_DIR, DB_PATH.parent):
    folder.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("DVE_SESSION_SECRET", "dve-nattawut-2569-secret-key")
app.config["MAX_CONTENT_LENGTH"] = 24 * 1024 * 1024

COURSES: dict[str, str] = {
    "31401-2012": "ติดตามและประสานงานซัพพลายเชน",
    "31401-2014": "การจัดการสินค้าห้องเย็น",
    "31401-2016": "โครงงานด้านการจัดการโลจิสติกส์และซัพพลายเชน",
}

ACCESS_PASSWORD = os.environ.get("ACCESS_PASSWORD", "dve2569")
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
USE_PG = bool(DATABASE_URL)

if USE_PG:
    import psycopg2
    from psycopg2.extras import RealDictCursor

LOGIN_PAGE = """<!doctype html>
<html lang="th">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>เข้าสู่ระบบนิเทศ | DVE NATTAWUT</title>
  <style>
    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      display: flex;
      align-items: center;
      justify-content: center;
      background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      padding: 1rem;
    }
    .card {
      width: 100%;
      max-width: 390px;
      background: #ffffff;
      border-radius: 16px;
      padding: 2rem;
      box-shadow: 0 20px 45px rgba(15, 23, 42, 0.35);
    }
    h1 { margin: 0 0 0.35rem; font-size: 1.35rem; color: #0f172a; }
    p { margin: 0 0 1.25rem; color: #475569; font-size: 0.92rem; }
    input {
      width: 100%;
      padding: 0.85rem 0.95rem;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      font-size: 1rem;
      outline: none;
    }
    input:focus { border-color: #2563eb; box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.15); }
    button {
      width: 100%;
      margin-top: 0.9rem;
      padding: 0.85rem;
      border: 0;
      border-radius: 10px;
      background: #1d4ed8;
      color: #fff;
      font-size: 1rem;
      font-weight: 600;
      cursor: pointer;
    }
    button:hover { background: #1e40af; }
    .err {
      margin-top: 0.75rem;
      padding: 0.65rem 0.8rem;
      border-radius: 8px;
      background: #fef2f2;
      color: #b91c1c;
      font-size: 0.88rem;
    }
  </style>
</head>
<body>
  <form class="card" method="post" action="{{ url_for('login') }}">
    <h1>ระบบนิเทศฝึกอาชีพ</h1>
    <p>กรอกรหัสผ่านผู้ใช้งานเพื่อเข้าสู่ระบบ DVE NATTAWUT</p>
    <input type="password" name="password" placeholder="รหัสผ่านเข้าใช้งาน" required autofocus>
    {% if error %}
      <div class="err">{{ error }}</div>
    {% endif %}
    <button type="submit">เข้าสู่ระบบ</button>
  </form>
</body>
</html>
"""


@app.before_request
def enforce_login() -> Any:
    endpoint = request.endpoint or ""
    if endpoint in {"login", "logout", "static"}:
        return None
    if not session.get("auth_ok"):
        return redirect(url_for("login"))
    return None


@app.route("/login", methods=["GET", "POST"])
def login() -> Any:
    error: str | None = None
    if request.method == "POST":
        submitted = (request.form.get("password") or "").strip()
        if submitted == ACCESS_PASSWORD.strip():
            session.clear()
            session["auth_ok"] = True
            session.permanent = True
            return redirect(url_for("home"))
        error = "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง"
    return render_template_string(LOGIN_PAGE, error=error)


@app.route("/logout")
def logout() -> Any:
    session.clear()
    return redirect(url_for("login"))


class DatabaseSession:
    def __init__(self, conn: Any, is_pg: bool) -> None:
        self.conn = conn
        self.is_pg = is_pg

    def _query(self, sql: str) -> str:
        return sql.replace("?", "%s") if self.is_pg else sql

    def execute(self, sql: str, params: tuple[Any, ...] = ()) -> Any:
        q = self._query(sql)
        if self.is_pg:
            cur = self.conn.cursor(cursor_factory=RealDictCursor)
            cur.execute(q, params)
            return cur
        return self.conn.execute(q, params)

    def __enter__(self) -> "DatabaseSession":
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        if exc_type is None:
            self.conn.commit()
        else:
            self.conn.rollback()
        self.conn.close()


def open_db() -> DatabaseSession:
    if USE_PG:
        conn = psycopg2.connect(DATABASE_URL, sslmode="require")
        return DatabaseSession(conn, True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return DatabaseSession(conn, False)


def init_database() -> None:
    with open_db() as db:
        if db.is_pg:
            db.execute(
                """
                CREATE TABLE IF NOT EXISTS students (
                    id TEXT PRIMARY KEY,
                    name TEXT,
                    company TEXT,
                    address TEXT,
                    phone TEXT
                )
                """
            )
            db.execute(
                """
                CREATE TABLE IF NOT EXISTS assessments (
                    id SERIAL PRIMARY KEY,
                    student_id TEXT,
                    course TEXT,
                    visit_date TEXT,
                    week TEXT,
                    start_time TEXT,
                    end_time TEXT,
                    trainer TEXT,
                    supervisor TEXT,
                    problems TEXT,
                    advice TEXT,
                    trainer_sig TEXT,
                    supervisor_sig TEXT,
                    status TEXT DEFAULT 'draft',
                    created_at TEXT
                )
                """
            )
            db.execute(
                """
                CREATE TABLE IF NOT EXISTS tasks (
                    id SERIAL PRIMARY KEY,
                    assessment_id INTEGER,
                    main_code TEXT,
                    sub_codes TEXT,
                    description TEXT,
                    trainer_score INTEGER,
                    supervisor_score INTEGER
                )
                """
            )
            db.execute(
                """
                CREATE TABLE IF NOT EXISTS grades (
                    assessment_id INTEGER,
                    main_code TEXT,
                    trainer_score INTEGER,
                    supervisor_score INTEGER,
                    PRIMARY KEY (assessment_id, main_code)
                )
                """
            )
            db.execute(
                """
                CREATE TABLE IF NOT EXISTS evidence (
                    id SERIAL PRIMARY KEY,
                    kind TEXT,
                    student_id TEXT,
                    assessment_id INTEGER,
                    course TEXT,
                    activity_date TEXT,
                    description TEXT,
                    created_at TEXT
                )
                """
            )
            db.execute(
                """
                CREATE TABLE IF NOT EXISTS photos (
                    id SERIAL PRIMARY KEY,
                    evidence_id INTEGER,
                    filename TEXT,
                    original_name TEXT
                )
                """
            )
            db.execute("ALTER TABLE tasks ADD COLUMN IF NOT EXISTS trainer_score INTEGER")
            db.execute("ALTER TABLE tasks ADD COLUMN IF NOT EXISTS supervisor_score INTEGER")
        else:
            db.conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS students (
                    id TEXT PRIMARY KEY,
                    name TEXT,
                    company TEXT,
                    address TEXT,
                    phone TEXT
                );
                CREATE TABLE IF NOT EXISTS assessments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id TEXT,
                    course TEXT,
                    visit_date TEXT,
                    week TEXT,
                    start_time TEXT,
                    end_time TEXT,
                    trainer TEXT,
                    supervisor TEXT,
                    problems TEXT,
                    advice TEXT,
                    trainer_sig TEXT,
                    supervisor_sig TEXT,
                    status TEXT DEFAULT 'draft',
                    created_at TEXT
                );
                CREATE TABLE IF NOT EXISTS tasks (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    assessment_id INTEGER,
                    main_code TEXT,
                    sub_codes TEXT,
                    description TEXT,
                    trainer_score INTEGER,
                    supervisor_score INTEGER
                );
                CREATE TABLE IF NOT EXISTS grades (
                    assessment_id INTEGER,
                    main_code TEXT,
                    trainer_score INTEGER,
                    supervisor_score INTEGER,
                    PRIMARY KEY (assessment_id, main_code)
                );
                CREATE TABLE IF NOT EXISTS evidence (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kind TEXT,
                    student_id TEXT,
                    assessment_id INTEGER,
                    course TEXT,
                    activity_date TEXT,
                    description TEXT,
                    created_at TEXT
                );
                CREATE TABLE IF NOT EXISTS photos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    evidence_id INTEGER,
                    filename TEXT,
                    original_name TEXT
                );
                """
            )
            columns = {row[1] for row in db.execute("PRAGMA table_info(tasks)").fetchall()}
            if "trainer_score" not in columns:
                db.execute("ALTER TABLE tasks ADD COLUMN trainer_score INTEGER")
            if "supervisor_score" not in columns:
                db.execute("ALTER TABLE tasks ADD COLUMN supervisor_score INTEGER")

        row = db.execute("SELECT COUNT(*) AS cnt FROM students").fetchone()
        count_val = row["cnt"] if db.is_pg else row[0]
        placements_file = DOCS_DIR / "placements.docx"
        if count_val == 0 and placements_file.exists():
            doc = Document(placements_file)
            if len(doc.tables) > 1:
                for table_row in doc.tables[1].rows[1:]:
                    cells = [c.text.strip().replace("\n", " ") for c in table_row.cells]
                    if len(cells) >= 6 and re.search(r"68314010\s*\d{3}", cells[1]):
                        sid = re.sub(r"\s+", "", cells[1])
                        if db.is_pg:
                            db.execute(
                                """
                                INSERT INTO students (id, name, company, address, phone)
                                VALUES (?, ?, ?, ?, ?)
                                ON CONFLICT (id) DO UPDATE SET
                                    name = EXCLUDED.name,
                                    company = EXCLUDED.company,
                                    address = EXCLUDED.address,
                                    phone = EXCLUDED.phone
                                """,
                                (sid, cells[2], cells[3], cells[4], cells[5]),
                            )
                        else:
                            db.execute(
                                "INSERT OR REPLACE INTO students VALUES (?, ?, ?, ?, ?)",
                                (sid, cells[2], cells[3], cells[4], cells[5]),
                            )


def load_duties() -> dict[str, Any]:
    duties_file = ROOT / "data" / "duties_full.json"
    if not duties_file.exists():
        return {}
    return json.loads(duties_file.read_text(encoding="utf-8"))


DUTIES = load_duties()


def list_students() -> list[dict[str, Any]]:
    with open_db() as db:
        return [dict(r) for r in db.execute("SELECT * FROM students ORDER BY id").fetchall()]


def find_student(sid: str | None) -> dict[str, Any] | None:
    if not sid:
        return None
    with open_db() as db:
        row = db.execute("SELECT * FROM students WHERE id = ?", (sid,)).fetchone()
        return dict(row) if row else None


def fetch_assessment(aid: int) -> dict[str, Any] | None:
    with open_db() as db:
        row = db.execute("SELECT * FROM assessments WHERE id = ?", (aid,)).fetchone()
        if not row:
            return None
        data = dict(row)
        data["tasks"] = [
            dict(r)
            for r in db.execute("SELECT * FROM tasks WHERE assessment_id = ? ORDER BY id", (aid,)).fetchall()
        ]
        data["grades"] = {
            r["main_code"]: dict(r)
            for r in db.execute("SELECT * FROM grades WHERE assessment_id = ?", (aid,)).fetchall()
        }
        data["student"] = find_student(data["student_id"])
        return data


def list_assessment_options() -> list[dict[str, Any]]:
    with open_db() as db:
        return [
            dict(r)
            for r in db.execute(
                """
                SELECT a.id, a.visit_date, s.name
                FROM assessments a
                JOIN students s ON s.id = a.student_id
                ORDER BY a.id DESC
                """
            ).fetchall()
        ]


@app.route("/branding/<path:filename>")
def branding(filename: str) -> Any:
    return send_from_directory(ROOT / "assets", filename)


@app.route("/")
def home() -> Any:
    with open_db() as db:
        n_row = db.execute("SELECT COUNT(*) AS cnt FROM assessments").fetchone()
        e_row = db.execute("SELECT COUNT(*) AS cnt FROM evidence").fetchone()
        num = n_row["cnt"] if db.is_pg else n_row[0]
        ev = e_row["cnt"] if db.is_pg else e_row[0]
    return render_template("home.html", students=list_students(), num=num, ev=ev)


@app.route("/assessment/new")
def new_assessment() -> Any:
    return render_template(
        "assessment.html",
        students=list_students(),
        courses=COURSES,
        duties=DUTIES,
        entry=None,
    )


@app.route("/assessment/<int:aid>")
def edit_assessment(aid: int) -> Any:
    entry = fetch_assessment(aid)
    if not entry:
        abort(404)
    return render_template(
        "assessment.html",
        students=list_students(),
        courses=COURSES,
        duties=DUTIES,
        entry=entry,
    )


@app.post("/assessment/save")
def save_assessment() -> Any:
    form = request.form
    sid = form.get("student_id")
    course = form.get("course")
    aid_raw = form.get("id")

    if not find_student(sid) or course not in COURSES:
        abort(400, "นักศึกษาหรือรายวิชาไม่ถูกต้อง")

    tasks = json.loads(form.get("tasks_json") or "[]")
    grades = json.loads(form.get("grades_json") or "{}")
    if not tasks:
        flash("กรุณาเพิ่มงานจริงอย่างน้อยหนึ่งรายการ", "error")
        return redirect(request.referrer or url_for("new_assessment"))

    for task in tasks:
        main = task.get("main_code")
        subs = task.get("sub_codes", [])
        allowed_subs = [x["code"] for x in DUTIES.get(course, {}).get(main, {}).get("subs", [])]
        if not (
            task.get("description", "").strip()
            and main in DUTIES.get(course, {})
            and isinstance(subs, list)
            and subs
            and all(s in allowed_subs for s in subs)
        ):
            abort(400, "รายการงานไม่ครบหรือสมรรถนะไม่ตรงกับรายวิชา")

    def parse_score(val: Any) -> int | None:
        return int(val) if str(val) in {"1", "2", "3", "4", "5"} else None

    now = datetime.datetime.now().isoformat(timespec="seconds")
    payload = (
        sid,
        course,
        form.get("visit_date", ""),
        form.get("week", ""),
        form.get("start_time", ""),
        form.get("end_time", ""),
        form.get("trainer", ""),
        form.get("supervisor", ""),
        form.get("problems", ""),
        form.get("advice", ""),
        form.get("trainer_sig", ""),
        form.get("supervisor_sig", ""),
    )

    with open_db() as db:
        if aid_raw:
            if not db.execute("SELECT id FROM assessments WHERE id = ?", (aid_raw,)).fetchone():
                abort(404)
            db.execute(
                """
                UPDATE assessments
                SET student_id=?, course=?, visit_date=?, week=?, start_time=?, end_time=?,
                    trainer=?, supervisor=?, problems=?, advice=?, trainer_sig=?, supervisor_sig=?
                WHERE id=?
                """,
                payload + (aid_raw,),
            )
            aid = int(aid_raw)
        else:
            if db.is_pg:
                created = db.execute(
                    """
                    INSERT INTO assessments (
                        student_id, course, visit_date, week, start_time, end_time,
                        trainer, supervisor, problems, advice, trainer_sig, supervisor_sig, created_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    RETURNING id
                    """,
                    payload + (now,),
                ).fetchone()
                aid = created["id"]
            else:
                cur = db.execute(
                    """
                    INSERT INTO assessments (
                        student_id, course, visit_date, week, start_time, end_time,
                        trainer, supervisor, problems, advice, trainer_sig, supervisor_sig, created_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    payload + (now,),
                )
                aid = cur.lastrowid

        db.execute("DELETE FROM tasks WHERE assessment_id = ?", (aid,))
        db.execute("DELETE FROM grades WHERE assessment_id = ?", (aid,))

        for task in tasks:
            db.execute(
                """
                INSERT INTO tasks (assessment_id, main_code, sub_codes, description, trainer_score, supervisor_score)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    aid,
                    task["main_code"],
                    json.dumps(task["sub_codes"], ensure_ascii=False),
                    task["description"].strip(),
                    parse_score(task.get("trainer_score")),
                    parse_score(task.get("supervisor_score")),
                ),
            )

        for code in sorted({t["main_code"] for t in tasks}):
            g = grades.get(code, {})
            db.execute(
                "INSERT INTO grades VALUES (?, ?, ?, ?)",
                (aid, code, parse_score(g.get("trainer")), parse_score(g.get("supervisor"))),
            )

    flash(f"บันทึกสำเร็จ: รายการนิเทศเลขที่ {aid}", "ok")
    return redirect(url_for("history", saved=aid))


@app.route("/history")
def history() -> Any:
    with open_db() as db:
        rows = [
            dict(r)
            for r in db.execute(
                """
                SELECT a.*, s.name AS student_name
                FROM assessments a
                JOIN students s ON s.id = a.student_id
                ORDER BY a.id DESC
                """
            ).fetchall()
        ]
    return render_template("history.html", rows=rows, courses=COURSES, saved=request.args.get("saved", type=int))


@app.post("/assessment/<int:aid>/delete")
def delete_assessment(aid: int) -> Any:
    with open_db() as db:
        if not db.execute("SELECT id FROM assessments WHERE id = ?", (aid,)).fetchone():
            abort(404)
        db.execute("UPDATE evidence SET assessment_id = NULL WHERE assessment_id = ?", (aid,))
        db.execute("DELETE FROM tasks WHERE assessment_id = ?", (aid,))
        db.execute("DELETE FROM grades WHERE assessment_id = ?", (aid,))
        db.execute("DELETE FROM assessments WHERE id = ?", (aid,))
    flash("ลบประวัติการนิเทศที่เลือกแล้ว", "ok")
    return redirect(url_for("history"))


@app.route("/evidence")
def evidence_list() -> Any:
    with open_db() as db:
        rows = [
            dict(r)
            for r in db.execute(
                """
                SELECT e.*, s.name AS student_name,
                       (SELECT COUNT(*) FROM photos WHERE evidence_id = e.id) AS photo_count
                FROM evidence e
                LEFT JOIN students s ON e.student_id = s.id
                ORDER BY e.id DESC
                """
            ).fetchall()
        ]
    return render_template(
        "evidence.html",
        rows=rows,
        students=list_students(),
        courses=COURSES,
        assessments=list_assessment_options(),
    )


@app.post("/evidence")
def save_evidence() -> Any:
    form = request.form
    kind = form.get("kind")
    course = form.get("course")
    sid = form.get("student_id") or None
    if kind not in {"visit", "teaching"} or course not in COURSES or (kind == "visit" and not find_student(sid)):
        abort(400)

    uploads = request.files.getlist("photos")
    if not uploads or not any(f.filename for f in uploads):
        flash("กรุณาเลือกรูปอย่างน้อยหนึ่งภาพ", "error")
        return redirect(url_for("evidence_list"))

    processed: list[tuple[str, str]] = []
    for item in uploads:
        if not item.filename:
            continue
        try:
            img = Image.open(item.stream)
            img.verify()
            item.stream.seek(0)
            img = Image.open(item.stream)
            img = ImageOps.exif_transpose(img).convert("RGB")
            img.thumbnail((2200, 2200))
            filename = f"{uuid.uuid4().hex}.jpg"
            img.save(UPLOAD_DIR / filename, "JPEG", quality=88)
            processed.append((filename, item.filename))
        except Exception:
            flash("มีรูปภาพที่อ่านไม่ได้ กรุณาเลือกไฟล์ JPG/PNG ที่รองรับ", "error")
            return redirect(url_for("evidence_list"))

    aid = form.get("assessment_id") or None
    now = datetime.datetime.now().isoformat(timespec="seconds")

    with open_db() as db:
        if db.is_pg:
            created = db.execute(
                """
                INSERT INTO evidence (kind, student_id, assessment_id, course, activity_date, description, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                RETURNING id
                """,
                (kind, sid, aid, course, form.get("activity_date"), form.get("description", ""), now),
            ).fetchone()
            eid = created["id"]
        else:
            cur = db.execute(
                """
                INSERT INTO evidence (kind, student_id, assessment_id, course, activity_date, description, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (kind, sid, aid, course, form.get("activity_date"), form.get("description", ""), now),
            )
            eid = cur.lastrowid

        for fn, orig in processed:
            db.execute("INSERT INTO photos (evidence_id, filename, original_name) VALUES (?, ?, ?)", (eid, fn, orig))

    flash(f"บันทึกภาพหลักฐาน {len(processed)} ภาพแล้ว", "ok")
    return redirect(url_for("evidence_detail", eid=eid))


@app.route("/evidence/<int:eid>")
def evidence_detail(eid: int) -> Any:
    with open_db() as db:
        row = db.execute("SELECT * FROM evidence WHERE id = ?", (eid,)).fetchone()
        if not row:
            abort(404)
        pics = [dict(r) for r in db.execute("SELECT * FROM photos WHERE evidence_id = ?", (eid,)).fetchall()]
    ev = dict(row)
    return render_template(
        "evidence_detail.html",
        e=ev,
        pics=pics,
        student=find_student(ev["student_id"]) if ev["student_id"] else None,
        courses=COURSES,
    )


@app.post("/evidence/<int:eid>/delete")
def delete_evidence(eid: int) -> Any:
    with open_db() as db:
        if not db.execute("SELECT id FROM evidence WHERE id = ?", (eid,)).fetchone():
            abort(404)
        files = [r["filename"] if db.is_pg else r[0] for r in db.execute("SELECT filename FROM photos WHERE evidence_id = ?", (eid,)).fetchall()]
        db.execute("DELETE FROM photos WHERE evidence_id = ?", (eid,))
        db.execute("DELETE FROM evidence WHERE id = ?", (eid,))

    with open_db() as db:
        for fn in files:
            if not db.execute("SELECT 1 FROM photos WHERE filename = ? LIMIT 1", (fn,)).fetchone():
                (UPLOAD_DIR / fn).unlink(missing_ok=True)

    flash("ลบหลักฐานที่เลือกแล้ว", "ok")
    return redirect(url_for("evidence_list"))


@app.route("/media/<string:filename>")
def media(filename: str) -> Any:
    if not re.fullmatch(r"[a-f0-9]{32}\.jpg", filename):
        abort(404)
    return send_from_directory(UPLOAD_DIR, filename)


def style_doc(doc: Document) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = "TH Sarabun New"
    normal.font.size = Pt(16)
    normal.font.color.rgb = RGBColor(0, 0, 0)


def add_title(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(0, 0, 0)


def send_doc(doc: Document, filename: str) -> Any:
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/download/assessment/<int:aid>")
def dl_assessment(aid: int) -> Any:
    entry = fetch_assessment(aid)
    if not entry:
        abort(404)
    from fo05_template import generate

    return send_doc(generate(entry, DUTIES, DOCS_DIR), f"FO05_{aid}.docx")


@app.route("/download/evidence/<int:eid>")
def dl_evidence(eid: int) -> Any:
    with open_db() as db:
        row = db.execute("SELECT * FROM evidence WHERE id = ?", (eid,)).fetchone()
        if not row:
            abort(404)
        pics = [dict(r) for r in db.execute("SELECT * FROM photos WHERE evidence_id = ?", (eid,)).fetchall()]
    ev = dict(row)
    doc = Document()
    style_doc(doc)
    if ev["kind"] == "visit":
        add_title(doc, "เอกสารแนบ (ฝอ-จบ-๐๕)")
        add_title(doc, "รูปภาพการออกนิเทศนักเรียน นักศึกษาออกฝึกประสบการณ์วิชาชีพในสถานประกอบการ")
        add_title(doc, "ประจำภาคเรียนที่ ๒ ปีการศึกษา ๒๕๖๙")
    else:
        add_title(doc, "เอกสารแนบ (ฝอ-จบ-๐๗-๑)")
        add_title(doc, "รูปภาพการสอนเสริม/การสอนออนไลน์")

    dt = datetime.date.fromisoformat(ev["activity_date"])
    months = [
        "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
        "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
    ]
    days = ["จันทร์", "อังคาร", "พุธ", "พฤหัสบดี", "ศุกร์", "เสาร์", "อาทิตย์"]
    doc.add_paragraph(f"วัน {days[dt.weekday()]} ที่ {dt.day} เดือน {months[dt.month - 1]} พ.ศ. {dt.year + 543}")
    doc.add_paragraph(f"รายวิชา{COURSES[ev['course']]} รหัสวิชา {ev['course']}")
    if ev["kind"] == "visit":
        student = find_student(ev["student_id"])
        if student:
            doc.add_paragraph("สถานประกอบการ " + student["company"])
            doc.add_paragraph(student["address"])
    if ev["description"]:
        doc.add_paragraph(ev["description"])
    for pic in pics:
        doc.add_paragraph().add_run().add_picture(str(UPLOAD_DIR / pic["filename"]), width=Cm(14))
    return send_doc(doc, f"PHOTO_{eid}.docx")


@app.route("/documents")
def documents() -> Any:
    with open_db() as db:
        rows = [
            dict(r)
            for r in db.execute(
                """
                SELECT a.id, a.visit_date, a.course, s.name AS student_name
                FROM assessments a
                JOIN students s ON s.id = a.student_id
                ORDER BY a.id DESC
                """
            ).fetchall()
        ]
    return render_template("documents.html", rows=rows, courses=COURSES)


@app.post("/download/memo")
def dl_memo() -> Any:
    raw_date = request.form.get("memo_date", "")
    try:
        dt = datetime.date.fromisoformat(raw_date)
    except Exception:
        abort(400, "วันที่ไม่ถูกต้อง")
    months = [
        "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
        "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
    ]
    thai_date = f"{dt.day} {months[dt.month - 1]} {dt.year + 543}"
    doc = Document(DOCS_DIR / "memo.docx")
    for p in doc.paragraphs:
        if "๒๕ สิงหาคม ๒๕๖๙" in p.text:
            runs = p.runs
            start = next((i for i, r in enumerate(runs) if "[" in r.text), None)
            end = next((i for i, r in enumerate(runs) if "]" in r.text), None)
            if start is not None and end is not None and end >= start:
                runs[start].text = thai_date
                runs[start].font.color.rgb = RGBColor(0, 0, 0)
                for i in range(start + 1, end + 1):
                    runs[i].text = ""
        for r in p.runs:
            if r.font.color.type is not None and r.font.color.rgb is not None and str(r.font.color.rgb).upper() in {"EE0000", "FF0000"}:
                r.font.color.rgb = RGBColor(0, 0, 0)
    return send_doc(doc, "บันทึกข้อความนำส่ง.docx")


@app.context_processor
def inject_globals() -> dict[str, Any]:
    return {"today": datetime.date.today().isoformat()}


init_database()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
