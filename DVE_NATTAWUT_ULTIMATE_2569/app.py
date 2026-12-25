from pathlib import Path
import json, sqlite3, re, io, uuid, datetime, os
from flask import Flask, request, redirect, url_for, render_template, flash, send_file, abort, send_from_directory, session, render_template_string
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image, ImageOps

ROOT = Path(__file__).parent
DB = ROOT / 'data' / 'system.sqlite3'
UP = ROOT / 'uploads'
DOCS = ROOT / 'source_docs'
OUT = ROOT / 'generated'
for d in (UP, OUT, DB.parent):
    d.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get('DVE_SESSION_SECRET', 'development-local-only-CHANGE-ME')
app.config['MAX_CONTENT_LENGTH'] = 24 * 1024 * 1024
COURSES = {
    '31401-2012': 'ติดตามและประสานงานซัพพลายเชน',
    '31401-2014': 'การจัดการสินค้าห้องเย็น',
    '31401-2016': 'โครงงานด้านการจัดการโลจิสติกส์และซัพพลายเชน',
}

ACCESS_PASSWORD = os.environ.get('ACCESS_PASSWORD', 'dve2569')
DATABASE_URL = os.environ.get('DATABASE_URL', '').strip()
USE_PG = bool(DATABASE_URL)

if USE_PG:
    import psycopg2
    from psycopg2.extras import RealDictCursor

LOGIN_HTML = """
<!doctype html>
<html lang="th"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>เข้าสู่ระบบนิเทศ</title>
<style>
  body{font-family:sans-serif;background:#0f172a;display:flex;align-items:center;justify-content:center;height:100vh;margin:0}
  .box{background:#fff;padding:2rem;border-radius:12px;width:90%;max-width:360px;box-shadow:0 10px 25px rgba(0,0,0,.2)}
  input,button{width:100%;padding:.75rem;margin-top:.75rem;border-radius:8px;box-sizing:border-box;font-size:1rem}
  input{border:1px solid #cbd5e1} button{background:#1d4ed8;color:#fff;border:none;cursor:pointer;font-weight:bold}
  .err{color:#dc2626;font-size:.9rem;margin-top:.5rem}
</style></head><body>
<form class="box" method="post">
  <h3>ระบบนิเทศฝึกอาชีพ</h3>
  <p>กรุณากรอกรหัสผ่านสำหรับครูฝึก/ครูนิเทศ</p>
  <input type="password" name="password" placeholder="รหัสผ่านเข้าใช้งาน" required autofocus>
  {% if error %}<div class="err">{{ error }}</div>{% endif %}
  <button type="submit">เข้าสู่ระบบ</button>
</form></body></html>
"""

@app.before_request
def require_login():
    if request.endpoint in ('login', 'logout', 'static'):
        return
    if not session.get('logged_in'):
        return redirect(url_for('login'))

@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        if request.form.get('password') == ACCESS_PASSWORD:
            session['logged_in'] = True
            return redirect(url_for('home'))
        error = 'รหัสผ่านไม่ถูกต้อง'
    return render_template_string(LOGIN_HTML, error=error)

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

class DBConn:
    def __init__(self, conn, is_pg):
        self.conn = conn
        self.is_pg = is_pg

    def _sql(self, sql):
        return sql.replace('?', '%s') if self.is_pg else sql

    def execute(self, sql, params=()):
        q = self._sql(sql)
        if self.is_pg:
            cur = self.conn.cursor(cursor_factory=RealDictCursor)
            cur.execute(q, params)
            return cur
        return self.conn.execute(q, params)

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        if exc_type is None:
            self.conn.commit()
        else:
            self.conn.rollback()
        self.conn.close()

def db():
    if USE_PG:
        conn = psycopg2.connect(DATABASE_URL, sslmode='require')
        return DBConn(conn, True)
    conn = sqlite3.connect(DB)
    conn.row_factory = sqlite3.Row
    return DBConn(conn, False)

def setup():
    with db() as c:
        if c.is_pg:
            c.execute('''CREATE TABLE IF NOT EXISTS students(
                id TEXT PRIMARY KEY, name TEXT, company TEXT, address TEXT, phone TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS assessments(
                id SERIAL PRIMARY KEY, student_id TEXT, course TEXT, visit_date TEXT, week TEXT,
                start_time TEXT, end_time TEXT, trainer TEXT, supervisor TEXT, problems TEXT,
                advice TEXT, trainer_sig TEXT, supervisor_sig TEXT, status TEXT DEFAULT 'draft', created_at TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS tasks(
                id SERIAL PRIMARY KEY, assessment_id INTEGER, main_code TEXT, sub_codes TEXT,
                description TEXT, trainer_score INTEGER, supervisor_score INTEGER)''')
            c.execute('''CREATE TABLE IF NOT EXISTS grades(
                assessment_id INTEGER, main_code TEXT, trainer_score INTEGER, supervisor_score INTEGER,
                PRIMARY KEY(assessment_id, main_code))''')
            c.execute('''CREATE TABLE IF NOT EXISTS evidence(
                id SERIAL PRIMARY KEY, kind TEXT, student_id TEXT, assessment_id INTEGER, course TEXT,
                activity_date TEXT, description TEXT, created_at TEXT)''')
            c.execute('''CREATE TABLE IF NOT EXISTS photos(
                id SERIAL PRIMARY KEY, evidence_id INTEGER, filename TEXT, original_name TEXT)''')
            c.execute("ALTER TABLE tasks ADD COLUMN IF NOT EXISTS trainer_score INTEGER")
            c.execute("ALTER TABLE tasks ADD COLUMN IF NOT EXISTS supervisor_score INTEGER")
        else:
            c.conn.executescript('''CREATE TABLE IF NOT EXISTS students(id TEXT PRIMARY KEY,name TEXT,company TEXT,address TEXT,phone TEXT);
            CREATE TABLE IF NOT EXISTS assessments(id INTEGER PRIMARY KEY AUTOINCREMENT,student_id TEXT,course TEXT,visit_date TEXT,week TEXT,start_time TEXT,end_time TEXT,trainer TEXT,supervisor TEXT,problems TEXT,advice TEXT,trainer_sig TEXT,supervisor_sig TEXT,status TEXT DEFAULT 'draft',created_at TEXT);
            CREATE TABLE IF NOT EXISTS tasks(id INTEGER PRIMARY KEY AUTOINCREMENT,assessment_id INTEGER,main_code TEXT,sub_codes TEXT,description TEXT);
            CREATE TABLE IF NOT EXISTS grades(assessment_id INTEGER,main_code TEXT,trainer_score INTEGER,supervisor_score INTEGER,PRIMARY KEY(assessment_id,main_code));
            CREATE TABLE IF NOT EXISTS evidence(id INTEGER PRIMARY KEY AUTOINCREMENT,kind TEXT,student_id TEXT,assessment_id INTEGER,course TEXT,activity_date TEXT,description TEXT,created_at TEXT);
            CREATE TABLE IF NOT EXISTS photos(id INTEGER PRIMARY KEY AUTOINCREMENT,evidence_id INTEGER,filename TEXT,original_name TEXT);''')
            existing = {r[1] for r in c.execute('PRAGMA table_info(tasks)')}
            if 'trainer_score' not in existing:
                c.execute('ALTER TABLE tasks ADD COLUMN trainer_score INTEGER')
            if 'supervisor_score' not in existing:
                c.execute('ALTER TABLE tasks ADD COLUMN supervisor_score INTEGER')

        cnt = c.execute('select count(*) as cnt from students').fetchone()
        count_val = cnt['cnt'] if c.is_pg else cnt[0]
        if count_val == 0:
            doc = Document(DOCS / 'placements.docx')
            t = doc.tables[1]
            for row in t.rows[1:]:
                cells = [cell.text.strip().replace('\n', ' ') for cell in row.cells]
                if len(cells) >= 6 and re.search(r'68314010\s*\d{3}', cells[1]):
                    sid = re.sub(r'\s', '', cells[1])
                    if c.is_pg:
                        c.execute(
                            '''INSERT INTO students(id,name,company,address,phone) VALUES(?,?,?,?,?)
                               ON CONFLICT (id) DO UPDATE SET name=EXCLUDED.name,company=EXCLUDED.company,address=EXCLUDED.address,phone=EXCLUDED.phone''',
                            (sid, cells[2], cells[3], cells[4], cells[5]),
                        )
                    else:
                        c.execute('insert or replace into students values(?,?,?,?,?)', (sid, cells[2], cells[3], cells[4], cells[5]))

def parse_duties():
    return json.loads((ROOT / 'data' / 'duties_full.json').read_text(encoding='utf-8'))

DUTIES = parse_duties()

def students():
    with db() as c:
        return [dict(x) for x in c.execute('select * from students order by id').fetchall()]

def one_student(sid):
    with db() as c:
        row = c.execute('select * from students where id=?', (sid,)).fetchone()
        return dict(row) if row else None

def get_assessment(aid):
    with db() as c:
        row = c.execute('select * from assessments where id=?', (aid,)).fetchone()
        if not row:
            return None
        a = dict(row)
        a['tasks'] = [dict(x) for x in c.execute('select * from tasks where assessment_id=? order by id', (aid,)).fetchall()]
        a['grades'] = {x['main_code']: dict(x) for x in c.execute('select * from grades where assessment_id=?', (aid,)).fetchall()}
        a['student'] = one_student(a['student_id'])
        return a

@app.route('/branding/<path:filename>')
def branding(filename):
    return send_from_directory(ROOT / 'assets', filename)

@app.route('/')
def home():
    with db() as c:
        n_row = c.execute('select count(*) as cnt from assessments').fetchone()
        e_row = c.execute('select count(*) as cnt from evidence').fetchone()
        num = n_row['cnt'] if c.is_pg else n_row[0]
        ev = e_row['cnt'] if c.is_pg else e_row[0]
    return render_template('home.html', students=students(), num=num, ev=ev)

@app.route('/assessment/new')
def new_assessment():
    return render_template('assessment.html', students=students(), courses=COURSES, duties=DUTIES, entry=None)

@app.route('/assessment/<int:aid>')
def edit_assessment(aid):
    a = get_assessment(aid)
    if not a:
        abort(404)
    return render_template('assessment.html', students=students(), courses=COURSES, duties=DUTIES, entry=a)

@app.post('/assessment/save')
def save_assessment():
    f = request.form
    sid = f.get('student_id')
    course = f.get('course')
    aid = f.get('id')
    if not one_student(sid) or course not in COURSES:
        abort(400, 'นักศึกษาหรือรายวิชาไม่ถูกต้อง')
    tasks = json.loads(f.get('tasks_json') or '[]')
    grades = json.loads(f.get('grades_json') or '{}')
    if not tasks:
        flash('กรุณาเพิ่มงานจริงอย่างน้อยหนึ่งรายการ', 'error')
        return redirect(request.referrer or url_for('new_assessment'))
    for task in tasks:
        main = task.get('main_code')
        subs = task.get('sub_codes', [])
        if not (task.get('description', '').strip() and main in DUTIES[course] and isinstance(subs, list) and subs and all(s in [x['code'] for x in DUTIES[course][main]['subs']] for s in subs)):
            abort(400, 'รายการงานไม่ครบหรือสมรรถนะไม่ตรงกับรายวิชา')
    def score(v):
        return int(v) if str(v) in ('1', '2', '3', '4', '5') else None
    now = datetime.datetime.now().isoformat(timespec='seconds')
    args = (sid, course, f.get('visit_date', ''), f.get('week', ''), f.get('start_time', ''), f.get('end_time', ''), f.get('trainer', ''), f.get('supervisor', ''), f.get('problems', ''), f.get('advice', ''), f.get('trainer_sig', ''), f.get('supervisor_sig', ''))
    with db() as c:
        if aid:
            if not c.execute('select id from assessments where id=?', (aid,)).fetchone():
                abort(404)
            c.execute('update assessments set student_id=?,course=?,visit_date=?,week=?,start_time=?,end_time=?,trainer=?,supervisor=?,problems=?,advice=?,trainer_sig=?,supervisor_sig=? where id=?', args + (aid,))
            aid = int(aid)
        else:
            if c.is_pg:
                r = c.execute(
                    'insert into assessments(student_id,course,visit_date,week,start_time,end_time,trainer,supervisor,problems,advice,trainer_sig,supervisor_sig,created_at) values(?,?,?,?,?,?,?,?,?,?,?,?,?) returning id',
                    args + (now,),
                ).fetchone()
                aid = r['id']
            else:
                cur = c.execute(
                    'insert into assessments(student_id,course,visit_date,week,start_time,end_time,trainer,supervisor,problems,advice,trainer_sig,supervisor_sig,created_at) values(?,?,?,?,?,?,?,?,?,?,?,?,?)',
                    args + (now,),
                )
                aid = cur.lastrowid
        c.execute('delete from tasks where assessment_id=?', (aid,))
        c.execute('delete from grades where assessment_id=?', (aid,))
        for task in tasks:
            c.execute(
                'insert into tasks(assessment_id,main_code,sub_codes,description,trainer_score,supervisor_score) values(?,?,?,?,?,?)',
                (aid, task['main_code'], json.dumps(task['sub_codes'], ensure_ascii=False), task['description'].strip(), score(task.get('trainer_score')), score(task.get('supervisor_score'))),
            )
        for code in sorted({t['main_code'] for t in tasks}):
            v = grades.get(code, {})
            c.execute('insert into grades values(?,?,?,?)', (aid, code, score(v.get('trainer')), score(v.get('supervisor'))))
    flash(f'บันทึกสำเร็จ: รายการนิเทศเลขที่ {aid} — ดาวน์โหลดเอกสาร Word ได้จากแถวรายการด้านล่าง', 'ok')
    return redirect(url_for('history', saved=aid))

@app.route('/history')
def history():
    with db() as c:
        rows = [dict(x) for x in c.execute('select a.*,s.name as student_name from assessments a join students s on s.id=a.student_id order by a.id desc').fetchall()]
    return render_template('history.html', rows=rows, courses=COURSES, saved=request.args.get('saved', type=int))

@app.post('/assessment/<int:aid>/delete')
def delete_assessment(aid):
    with db() as c:
        row = c.execute('SELECT id FROM assessments WHERE id=?', (aid,)).fetchone()
        if not row:
            abort(404)
        c.execute('UPDATE evidence SET assessment_id=NULL WHERE assessment_id=?', (aid,))
        c.execute('DELETE FROM tasks WHERE assessment_id=?', (aid,))
        c.execute('DELETE FROM grades WHERE assessment_id=?', (aid,))
        c.execute('DELETE FROM assessments WHERE id=?', (aid,))
    flash('ลบประวัติการนิเทศที่เลือกแล้ว โดยคงหลักฐานภาพแยกไว้', 'ok')
    return redirect(url_for('history'))

@app.post('/evidence/<int:eid>/delete')
def delete_evidence(eid):
    with db() as c:
        row = c.execute('SELECT id FROM evidence WHERE id=?', (eid,)).fetchone()
        if not row:
            abort(404)
        files = [x['filename'] if c.is_pg else x[0] for x in c.execute('SELECT filename FROM photos WHERE evidence_id=?', (eid,)).fetchall()]
        c.execute('DELETE FROM photos WHERE evidence_id=?', (eid,))
        c.execute('DELETE FROM evidence WHERE id=?', (eid,))
    with db() as c:
        for filename in files:
            if not c.execute('SELECT 1 FROM photos WHERE filename=? LIMIT 1', (filename,)).fetchone():
                try:
                    (UP / filename).unlink(missing_ok=True)
                except OSError:
                    pass
    flash('ลบหลักฐานที่เลือกพร้อมไฟล์ภาพที่ไม่ถูกใช้งานที่อื่นแล้ว', 'ok')
    return redirect(url_for('evidence_list'))

@app.route('/evidence')
def evidence_list():
    with db() as c:
        rows = [dict(x) for x in c.execute('select e.*,s.name as student_name,(select count(*) from photos where evidence_id=e.id) as photo_count from evidence e left join students s on e.student_id=s.id order by e.id desc').fetchall()]
    return render_template('evidence.html', rows=rows, students=students(), courses=COURSES, assessments=history_options())

def history_options():
    with db() as c:
        return [dict(x) for x in c.execute('select a.id,a.visit_date,s.name from assessments a join students s on s.id=a.student_id order by a.id desc').fetchall()]

@app.post('/evidence')
def save_evidence():
    f = request.form
    kind = f.get('kind')
    course = f.get('course')
    sid = f.get('student_id') or None
    if kind not in ('visit', 'teaching') or course not in COURSES or (kind == 'visit' and not one_student(sid)):
        abort(400)
    imgs = request.files.getlist('photos')
    if not imgs or not any(x.filename for x in imgs):
        flash('กรุณาเลือกรูปอย่างน้อยหนึ่งภาพ', 'error')
        return redirect(url_for('evidence_list'))
    processed = []
    for uploaded in imgs:
        if not uploaded.filename:
            continue
        try:
            img = Image.open(uploaded.stream)
            img.verify()
            uploaded.stream.seek(0)
            img = Image.open(uploaded.stream)
            img = ImageOps.exif_transpose(img).convert('RGB')
            img.thumbnail((2200, 2200))
            filename = uuid.uuid4().hex + '.jpg'
            img.save(UP / filename, 'JPEG', quality=88)
            processed.append((filename, uploaded.filename))
        except Exception:
            flash('มีรูปภาพที่อ่านไม่ได้ กรุณาเลือก JPG/PNG/HEIC ที่รองรับ', 'error')
            return redirect(url_for('evidence_list'))
    aid = f.get('assessment_id') or None
    now = datetime.datetime.now().isoformat(timespec='seconds')
    with db() as c:
        if c.is_pg:
            r = c.execute(
                'insert into evidence(kind,student_id,assessment_id,course,activity_date,description,created_at) values(?,?,?,?,?,?,?) returning id',
                (kind, sid, aid, course, f.get('activity_date'), f.get('description', ''), now),
            ).fetchone()
            eid = r['id']
        else:
            cur = c.execute(
                'insert into evidence(kind,student_id,assessment_id,course,activity_date,description,created_at) values(?,?,?,?,?,?,?)',
                (kind, sid, aid, course, f.get('activity_date'), f.get('description', ''), now),
            )
            eid = cur.lastrowid
        for fn, orig in processed:
            c.execute('insert into photos(evidence_id,filename,original_name) values(?,?,?)', (eid, fn, orig))
    flash(f'บันทึกภาพหลักฐาน {len(processed)} ภาพแล้ว', 'ok')
    return redirect(url_for('evidence_detail', eid=eid))

@app.route('/evidence/<int:eid>')
def evidence_detail(eid):
    with db() as c:
        r = c.execute('select * from evidence where id=?', (eid,)).fetchone()
        if not r:
            abort(404)
        pics = [dict(x) for x in c.execute('select * from photos where evidence_id=?', (eid,)).fetchall()]
    return render_template('evidence_detail.html', e=dict(r), pics=pics, student=one_student(r['student_id']) if r['student_id'] else None, courses=COURSES)

@app.route('/media/<string:filename>')
def media(filename):
    if not re.fullmatch(r'[a-f0-9]{32}\.jpg', filename):
        abort(404)
    return send_from_directory(UP, filename)

def style_doc(d):
    normal = d.styles['Normal']
    normal.font.name = 'TH Sarabun New'
    normal.font.size = Pt(16)
    normal.font.color.rgb = RGBColor(0, 0, 0)

def title(d, text):
    p = d.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(0, 0, 0)

def generate_assessment_doc(a):
    from fo05_template import generate
    return generate(a, DUTIES, DOCS)

def generate_photo_doc(e, pics):
    d = Document()
    style_doc(d)
    if e['kind'] == 'visit':
        title(d, 'เอกสารแนบ (ฝอ-จบ-๐๕)')
        title(d, 'รูปภาพการออกนิเทศนักเรียน นักศึกษาออกฝึกประสบการณ์วิชาชีพในสถานประกอบการ')
        title(d, 'ประจำภาคเรียนที่ ๒ ปีการศึกษา ๒๕๖๙')
    else:
        title(d, 'เอกสารแนบ (ฝอ-จบ-๐๗-๑)')
        title(d, 'รูปภาพการสอนเสริม/การสอนออนไลน์')
    dt = datetime.date.fromisoformat(e['activity_date'])
    thai_month = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'][dt.month - 1]
    d.add_paragraph(f"วัน {['จันทร์', 'อังคาร', 'พุธ', 'พฤหัสบดี', 'ศุกร์', 'เสาร์', 'อาทิตย์'][dt.weekday()]} ที่ {dt.day} เดือน {thai_month} พ.ศ. {dt.year + 543}")
    d.add_paragraph(f"รายวิชา{COURSES[e['course']]} รหัสวิชา {e['course']}")
    if e['kind'] == 'visit':
        s = one_student(e['student_id'])
        d.add_paragraph('สถานประกอบการ ' + s['company'])
        d.add_paragraph(s['address'])
    if e['description']:
        d.add_paragraph(e['description'])
    for p in pics:
        d.add_paragraph().add_run().add_picture(str(UP / p['filename']), width=Cm(14))
    return d

def send_doc(d, filename):
    stream = io.BytesIO()
    d.save(stream)
    stream.seek(0)
    return send_file(stream, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

@app.route('/download/assessment/<int:aid>')
def dl_assessment(aid):
    a = get_assessment(aid)
    if not a:
        abort(404)
    return send_doc(generate_assessment_doc(a), f'FO05_{aid}.docx')

@app.route('/download/evidence/<int:eid>')
def dl_evidence(eid):
    with db() as c:
        e = c.execute('select * from evidence where id=?', (eid,)).fetchone()
        if not e:
            abort(404)
        pics = [dict(x) for x in c.execute('select * from photos where evidence_id=?', (eid,)).fetchall()]
    return send_doc(generate_photo_doc(dict(e), pics), f'PHOTO_{eid}.docx')

@app.route('/documents')
def documents():
    with db() as c:
        rows = [dict(x) for x in c.execute('select a.id,a.visit_date,a.course,s.name as student_name from assessments a join students s on s.id=a.student_id order by a.id desc').fetchall()]
    return render_template('documents.html', rows=rows, courses=COURSES)

@app.post('/download/memo')
def dl_memo():
    dt = request.form.get('memo_date', '')
    try:
        date = datetime.date.fromisoformat(dt)
    except Exception:
        abort(400, 'วันที่ไม่ถูกต้อง')
    months = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม']
    thai = f"{date.day} {months[date.month - 1]} {date.year + 543}"
    d = Document(DOCS / 'memo.docx')
    for p in d.paragraphs:
        if '๒๕ สิงหาคม ๒๕๖๙' in p.text:
            runs = p.runs
            start = next((i for i, r in enumerate(runs) if '[' in r.text), None)
            end = next((i for i, r in enumerate(runs) if ']' in r.text), None)
            if start is not None and end is not None and end >= start:
                runs[start].text = thai
                runs[start].font.color.rgb = RGBColor(0, 0, 0)
                for i in range(start + 1, end + 1):
                    runs[i].text = ''
        for r in p.runs:
            if r.font.color.type is not None and r.font.color.rgb is not None and str(r.font.color.rgb).upper() in ('EE0000', 'FF0000'):
                r.font.color.rgb = RGBColor(0, 0, 0)
    return send_doc(d, 'บันทึกข้อความนำส่ง.docx')

@app.context_processor
def inject():
    return {'today': datetime.date.today().isoformat()}

setup()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
