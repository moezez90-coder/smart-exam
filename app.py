import os, re, io, json, math, time, sqlite3, hashlib, secrets, smtplib, urllib.request
from collections import Counter
from email.message import EmailMessage
from fastapi import FastAPI, HTTPException, Header, UploadFile, File, Form, Request
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from typing import Optional, List
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.getenv("DATA_DIR", BASE); os.makedirs(DATA_DIR, exist_ok=True)
DB = os.path.join(DATA_DIR, "data.db")
EXPORTS = os.path.join(DATA_DIR, "exports"); os.makedirs(EXPORTS, exist_ok=True)
app = FastAPI(title="Smart Assessment Platform")

def db():
    # timeout=30 + busy_timeout: writers wait for each other instead of failing after 5s
    c = sqlite3.connect(DB, timeout=30)
    c.row_factory = sqlite3.Row
    try: c.execute("pragma busy_timeout=30000")
    except Exception: pass
    return c

def init():
    c = db()
    try:
        c.execute("pragma journal_mode=WAL")      # readers never block the writer
        c.execute("pragma synchronous=NORMAL")
    except Exception: pass
    c.executescript("""
    create table if not exists users(id integer primary key, username text unique, pw text, role text, name text, sid text, section text, email text);
    create table if not exists sessions(token text primary key, user_id integer);
    create table if not exists courses(id integer primary key, doctor_id integer, name text);
    create table if not exists chunks(id integer primary key, course_id integer, text text);
    create table if not exists exams(id integer primary key, course_id integer, title text, duration_min integer, start_at real, end_at real, created real);
    create table if not exists questions(id integer primary key, exam_id integer, pos integer, type text, text text, points real, model_answer text, rubric text, choices text);
    create table if not exists submissions(id integer primary key, exam_id integer, student_id integer, started real, submitted real, total real, status text, telemetry text);
    create table if not exists answers(id integer primary key, submission_id integer, question_id integer, answer text, score real, reason text, flag text, flag_reason text, final_score real, tele text);
    create table if not exists presence(id integer primary key, exam_id integer, student_id integer, event text, ts real);
    """)
    if not c.execute("select 1 from users").fetchone():
        for u, p, r, n, sid, sec in [("doctor",os.getenv("DOCTOR_PASSWORD","doctor123"),"doctor","دكتور","", "")]:
            c.execute("insert into users(username,pw,role,name,sid,section,email) values(?,?,?,?,?,?,?)",(u,hp(p),r,n,sid,sec,""))
    # migration: remove demo students (student1/student2) that never took an exam; keep any that have data
    for dn in ("student1", "student2"):
        r = c.execute("select id from users where username=? and role='student' and sid in ('20240158','20240201')", (dn,)).fetchone()
        if r and not c.execute("select 1 from submissions where student_id=?", (r["id"],)).fetchone():
            c.execute("delete from sessions where user_id=?", (r["id"],)); c.execute("delete from users where id=?", (r["id"],))
    c.commit(); c.close()

def hp(p): return hashlib.sha256(("salt:"+p).encode()).hexdigest()

def user(tok, role=None):
    if not tok: raise HTTPException(401, "غير مسجل")
    c = db(); r = c.execute("select u.* from sessions s join users u on u.id=s.user_id where s.token=?", (tok,)).fetchone(); c.close()
    if not r: raise HTTPException(401, "جلسة منتهية")
    if role and r["role"] != role: raise HTTPException(403, "غير مصرح")
    return dict(r)

init()

# ---------- text utils ----------
AR_DIAC = re.compile(r"[\u064B-\u0652\u0640]")
def norm(t):
    t = AR_DIAC.sub("", t or "").lower()
    t = re.sub("[إأآ]", "ا", t).replace("ى", "ي").replace("ة", "ه")
    return t
STOP = set("في من على الى عن ان هذا هذه ذلك التي الذي هو هي ما لا مع كل او ثم قد كان يكون the a an of to and is are in on for with that this it as by be or".split())
def toks(t):
    out = []
    for w in re.findall(r"[\w\u0600-\u06FF]+", norm(t)):
        if w in STOP or len(w) < 2: continue
        if w.startswith("ال") and len(w) > 4: w = w[2:]
        out.append(w)
    return out
def cos(a, b):
    ca, cb = Counter(a), Counter(b)
    if not ca or not cb: return 0.0
    d = sum(ca[k]*cb.get(k,0) for k in ca)
    return d / (math.sqrt(sum(v*v for v in ca.values()))*math.sqrt(sum(v*v for v in cb.values())))

def chunk_text(t, size=120):
    words = t.split(); return [" ".join(words[i:i+size]) for i in range(0, len(words), size-20)] if words else []

def retrieve(course_id, query, k=3):
    c = db(); rows = c.execute("select text from chunks where course_id=?", (course_id,)).fetchall(); c.close()
    q = toks(query); sc = sorted(((cos(q, toks(r["text"])), r["text"]) for r in rows), reverse=True)
    return [(s, t) for s, t in sc[:k] if s > 0]

# ---------- grading ----------
def llm_grade(q, ans, ctx):
    key = os.getenv("OPENAI_API_KEY")
    if not key: return None
    prompt = ("أنت مصحح أكاديمي. قارن إجابة الطالب بنموذج الدكتور ومقتطفات الكتاب، وأعط درجة من %s. "
              "أرجع JSON فقط: {\"score\": number, \"reason\": \"سبب مختصر بالعربية\"}.\nالسؤال: %s\nنموذج الإجابة: %s\nعناصر الدرجات: %s\nمن الكتاب: %s\nإجابة الطالب: %s") % (q["points"], q["text"], q["model_answer"], q["rubric"], ctx, ans)
    body = json.dumps({"model": os.getenv("OPENAI_MODEL","gpt-4o-mini"), "messages":[{"role":"user","content":prompt}], "response_format":{"type":"json_object"}}).encode()
    req = urllib.request.Request("https://api.openai.com/v1/chat/completions", body, {"Content-Type":"application/json","Authorization":"Bearer "+key})
    try:
        r = json.loads(urllib.request.urlopen(req, timeout=40).read())
        j = json.loads(r["choices"][0]["message"]["content"])
        return max(0, min(float(j["score"]), q["points"])), "[AI] " + str(j.get("reason",""))
    except Exception:
        return None

def grade(q, ans, course_id):
    pts = q["points"]; ans = (ans or "").strip()
    if not ans: return 0.0, "لم تتم الإجابة."
    if q["type"] in ("mcq", "tf"):
        ok = norm(ans) == norm(q["model_answer"])
        return (pts if ok else 0.0), ("إجابة صحيحة." if ok else "إجابة خاطئة، الصحيح: " + q["model_answer"])
    ctx = retrieve(course_id, q["text"] + " " + q["model_answer"])
    ctx_txt = " | ".join(t for _, t in ctx)
    r = llm_grade(q, ans, ctx_txt)
    if r: return r
    a = toks(ans)
    sim_model = cos(a, toks(q["model_answer"]))
    items = [x.strip() for x in re.split(r"[\n،,;؛]", q["rubric"] or "") if x.strip()]
    hit, miss = [], []
    for it in items:
        t = set(toks(it)); 
        (hit if t and len(t & set(a)) / len(t) >= 0.5 else miss).append(it)
    rub = len(hit)/len(items) if items else sim_model
    sim_book = max([s for s, _ in ctx], default=0)
    frac = min(1.0, 0.45*rub + 0.4*min(1, sim_model*1.6) + 0.15*min(1, sim_book*2)) if items else min(1.0, 0.8*min(1, sim_model*1.6)+0.2*min(1, sim_book*2))
    score = round(frac*pts*2)/2
    reason = "تشابه مع نموذج الدكتور %d%%" % round(sim_model*100)
    if items: reason += "؛ عناصر مغطاة %d/%d" % (len(hit), len(items))
    if miss: reason += "؛ ناقص: " + "، ".join(miss[:3])
    if ctx: reason += "؛ ارتباط بالكتاب %d%%" % round(sim_book*100)
    return min(score, pts), reason

# ---------- integrity ----------
AI_PHRASES = ["في الختام","بشكل عام","من الجدير بالذكر","تجدر الإشارة","يمكن القول","علاوة على ذلك","in conclusion","furthermore","moreover","it is important to note","overall,","delve","plays a crucial role","على سبيل المثال لا الحصر","لا يمكن إغفال"]
def stylometry(ans, book_ctx):
    s = 0; why = []
    low = (ans or "").lower(); n = len(ans.split())
    ph = [p for p in AI_PHRASES if p in low]
    if ph: s += min(0.35, 0.15*len(ph)); why.append("عبارات قالبية (%s)" % "، ".join(ph[:2]))
    bullets = len(re.findall(r"^\s*(?:[-*•]|\d+[.)])\s", ans or "", re.M))
    if bullets >= 4 and n > 60: s += 0.2; why.append("ترتيب نقطي منظم جدًا")
    if n > 40:
        sents = [x for x in re.split(r"[.!؟?\n]", ans) if x.strip()]
        if len(sents) >= 4:
            L = [len(x.split()) for x in sents]; m = sum(L)/len(L); sd = math.sqrt(sum((x-m)**2 for x in L)/len(L))
            if m > 8 and sd/m < 0.2: s += 0.15; why.append("انتظام غير طبيعي في طول الجمل")
    return min(s, 0.7), why

def integrity(ans, tele, qsec_len):
    pastes = tele.get("pastes", 0); pc = tele.get("pasted_chars", 0); sw = tele.get("tab_switches", 0)
    secs = max(tele.get("seconds", 0), 1); chars = len(ans or ""); words = len((ans or "").split())
    score = 0; why = []
    if pastes: score += 0.35 + (0.25 if pc >= 0.5*max(chars, 1) else 0); why.append("رصد لصق نص (%d مرة، %d حرف)" % (pastes, pc))
    if sw >= 3: score += 0.3; why.append("خروج من تبويب الامتحان %d مرات" % sw)
    elif sw: score += 0.1*sw; why.append("خروج من التبويب %d" % sw)
    cps = chars/secs
    if words >= 50 and cps > 12: score += 0.4; why.append("سرعة كتابة غير طبيعية (%d كلمة في %d ثانية)" % (words, secs))
    st, w2 = stylometry(ans or "", None); score += st; why += w2
    score = min(score, 1.0)
    flag = "اشتباه مرتفع" if score >= 0.6 else ("مراجعة" if score >= 0.3 else "سليم")
    return flag, score, "؛ ".join(why)

# ---------- excel ----------
def build_xlsx(exam_id):
    c = db(); ex = c.execute("select * from exams where id=?", (exam_id,)).fetchone()
    qs = c.execute("select * from questions where exam_id=? order by pos", (exam_id,)).fetchall()
    subs = c.execute("select s.*, u.name, u.sid, u.section from submissions s join users u on u.id=s.student_id where exam_id=? and status!='in_progress' order by s.submitted", (exam_id,)).fetchall()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "النتائج"; ws.sheet_view.rightToLeft = True
    lv = {r["student_id"]: r["n"] for r in c.execute("select student_id, count(*) n from presence where exam_id=? and event='leave' group by student_id", (exam_id,))}
    head = ["الاسم", "الرقم الجامعي", "الفرقة", "وقت التسليم", "المدة (دقيقة)", "الدرجة الإجمالية"] + ["س%d (من %g)" % (q["pos"], q["points"]) for q in qs] + ["خروج من الصفحة (مرات)", "حالة النزاهة", "تفاصيل التنبيهات"]
    ws.append(head)
    for cell in ws[1]: cell.font = Font(bold=True, color="FFFFFF"); cell.fill = PatternFill("solid", fgColor="1F3A5F"); cell.alignment = Alignment(horizontal="center", wrap_text=True)
    total_pts = sum(q["points"] for q in qs)
    for s in subs:
        ans = {a["question_id"]: a for a in c.execute("select * from answers where submission_id=?", (s["id"],))}
        row = [s["name"], s["sid"], s["section"], time.strftime("%Y-%m-%d %H:%M", time.localtime(s["submitted"])), round((s["submitted"]-s["started"])/60, 1), "%g / %g" % (s["total"], total_pts)]
        flags = []; det = []
        for q in qs:
            a = ans.get(q["id"]); fs = a["final_score"] if a and a["final_score"] is not None else (a["score"] if a else 0)
            row.append(fs)
            if a and a["flag"] != "سليم": flags.append("%s (س%d)" % (a["flag"], q["pos"])); det.append("س%d: %s" % (q["pos"], a["flag_reason"]))
        row += [lv.get(s["student_id"], 0), "؛ ".join(flags) or "سليم", " | ".join(det)]
        ws.append(row)
        last = ws.max_row
        col = len(head) - 1
        color = "F8D7DA" if any("مرتفع" in f for f in flags) else ("FFF3CD" if flags else "D4EDDA")
        ws.cell(last, col).fill = PatternFill("solid", fgColor=color)
    for i, w in enumerate([24, 14, 12, 18, 12, 16] + [12]*len(qs) + [16, 24, 60], 1): ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    path = os.path.join(EXPORTS, "exam_%d.xlsx" % exam_id); wb.save(path); c.close(); return path

def notify(exam_id, student_name, total):
    path = build_xlsx(exam_id)
    host = os.getenv("SMTP_HOST")
    if not host: return
    c = db(); d = c.execute("select u.email from exams e join courses co on co.id=e.course_id join users u on u.id=co.doctor_id where e.id=?", (exam_id,)).fetchone(); c.close()
    if not d or not d["email"]: return
    try:
        m = EmailMessage(); m["Subject"] = "تسليم جديد: %s (%g)" % (student_name, total); m["From"] = os.getenv("MAIL_FROM", os.getenv("SMTP_USER","")); m["To"] = d["email"]
        m.set_content("سلّم %s الامتحان. الشيت المحدث مرفق." % student_name)
        m.add_attachment(open(path, "rb").read(), maintype="application", subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=os.path.basename(path))
        with smtplib.SMTP(host, int(os.getenv("SMTP_PORT", "587"))) as s:
            s.starttls(); s.login(os.getenv("SMTP_USER"), os.getenv("SMTP_PASS")); s.send_message(m)
    except Exception as e: print("mail failed", e)

def run_grading(sub_id):
    """Grade a submission.

    Phase 1 (read): load submission, exam, questions and answers, then CLOSE the
    connection. No write lock is held while the model is called over the network.
    Phase 2 (score): all scoring/network work happens with no open transaction.
    Phase 3 (write): one short transaction per answer, closed in a finally block.
    """
    c = db()
    try:
        s = c.execute("select * from submissions where id=?", (sub_id,)).fetchone()
        if not s: return
        ex = c.execute("select * from exams where id=?", (s["exam_id"],)).fetchone()
        items = []
        for a in c.execute("select * from answers where submission_id=?", (sub_id,)).fetchall():
            q = c.execute("select * from questions where id=?", (a["question_id"],)).fetchone()
            if q: items.append((a["id"], dict(q), a["answer"], a["tele"]))
        stu = c.execute("select name from users where id=?", (s["student_id"],)).fetchone()
    finally:
        c.close()
    course_id = ex["course_id"]; exam_id = s["exam_id"]
    student_name = stu["name"] if stu else ""

    # ---- scoring phase: no database transaction open here ----
    graded = []
    for aid, q, ans, tele in items:
        flag, fr = "سليم", ""
        try:
            sc, reason = grade(q, ans, course_id)
        except Exception as e:
            print("grading failed for answer", aid, e)
            sc, reason = 0.0, "تعذر التصحيح الآلي، يحتاج مراجعة يدوية."
            if q["type"] == "essay": flag, fr = "مراجعة", "تعذر التصحيح الآلي"
        if q["type"] == "essay":
            try:
                flag, _fscore, fr = integrity(ans, json.loads(tele or "{}"), 0)
            except Exception as e:
                print("integrity check failed for answer", aid, e)
        graded.append((sc, reason, flag, fr, aid))
    total = sum(g[0] for g in graded)

    # ---- write phase: short transactions, one per answer, connection always closed ----
    c = db()
    try:
        for sc, reason, flag, fr, aid in graded:
            c.execute("update answers set score=?, reason=?, flag=?, flag_reason=? where id=?", (sc, reason, flag, fr, aid))
            c.commit()
        c.execute("update submissions set total=?, status='graded' where id=?", (total, sub_id))
        c.commit()
    finally:
        c.close()

    try: notify(exam_id, student_name, total)
    except Exception as e: print("notify failed", e)

# ---------- API ----------
class Login(BaseModel): username: str; password: str
@app.post("/api/login")
def login(b: Login):
    c = db(); u = c.execute("select * from users where username=? and pw=?", (b.username, hp(b.password))).fetchone()
    if not u: raise HTTPException(401, "بيانات الدخول غير صحيحة")
    t = secrets.token_hex(16); c.execute("insert into sessions values(?,?)", (t, u["id"])); c.commit(); c.close()
    return {"token": t, "role": u["role"], "name": u["name"], "sid": u["sid"] or ""}

class NameIn(BaseModel): name: str
@app.post("/api/me/name")
def set_name(b: NameIn, x_token: str = Header(None)):
    u = user(x_token, "doctor"); n = " ".join(b.name.split())
    if not n: raise HTTPException(400, "اكتب الاسم")
    c = db()
    try:
        c.execute("update users set name=? where id=?", (n, u["id"])); c.commit()
    finally: c.close()
    return {"name": n}

class PwIn(BaseModel): current: str; new_password: str
@app.post("/api/me/password")
def change_password(b: PwIn, x_token: str = Header(None)):
    u = user(x_token, "doctor")
    if not b.current or hp(b.current) != u["pw"]: raise HTTPException(400, "كلمة المرور الحالية غير صحيحة")
    if len(b.new_password) < 4: raise HTTPException(400, "كلمة المرور الجديدة قصيرة (4 أحرف على الأقل)")
    if b.new_password == b.current: raise HTTPException(400, "كلمة المرور الجديدة نفس القديمة")
    c = db()
    try:
        c.execute("update users set pw=? where id=?", (hp(b.new_password), u["id"])); c.commit()
    finally: c.close()
    return {"ok": True}

class Reg(BaseModel): username: str; password: str; name: str; sid: str = ""; section: str = ""; role: str = "student"; email: str = ""
@app.post("/api/register")
def register(b: Reg):
    if b.role not in ("student", "doctor") or len(b.password) < 4: raise HTTPException(400, "بيانات غير صالحة")
    b.name = b.name.strip(); b.sid = b.sid.strip(); b.section = b.section.strip(); b.username = b.username.strip()
    if not b.name: raise HTTPException(400, "الاسم الرباعي مطلوب")
    if not b.username: raise HTTPException(400, "اسم المستخدم مطلوب")
    b.name = " ".join(b.name.split())
    if b.role == "student" and not b.sid: raise HTTPException(400, "الرقم الجامعي مطلوب للطالب")
    if b.role == "student" and len(b.name.split()) < 2: raise HTTPException(400, "اكتب اسمك الحقيقي كامل (على الأقل اسمين)")
    c = db()
    if b.role == "student" and c.execute("select 1 from users where role='student' and sid=?", (b.sid,)).fetchone(): c.close(); raise HTTPException(400, "الرقم الجامعي ده مسجل قبل كده")
    try: c.execute("insert into users(username,pw,role,name,sid,section,email) values(?,?,?,?,?,?,?)", (b.username, hp(b.password), b.role, b.name, b.sid, b.section, b.email)); c.commit()
    except sqlite3.IntegrityError: raise HTTPException(400, "اسم المستخدم موجود")
    return {"ok": True}

class Course(BaseModel): name: str
@app.post("/api/courses")
def add_course(b: Course, x_token: str = Header(None)):
    u = user(x_token, "doctor"); c = db()
    cur = c.execute("insert into courses(doctor_id,name) values(?,?)", (u["id"], b.name)); c.commit(); return {"id": cur.lastrowid}

@app.get("/api/courses")
def courses(x_token: str = Header(None)):
    u = user(x_token); c = db()
    rows = c.execute("select co.*, (select count(*) from chunks where course_id=co.id) chunks from courses co " + ("where doctor_id=?" if u["role"]=="doctor" else "where ?=?"), (u["id"],) if u["role"]=="doctor" else (1,1)).fetchall()
    return [dict(r) for r in rows]

@app.post("/api/courses/{cid}/book")
async def upload_book(cid: int, file: UploadFile = File(...), x_token: str = Header(None)):
    u = user(x_token, "doctor"); data = await file.read(); txt = ""
    if file.filename.lower().endswith(".pdf"):
        from pypdf import PdfReader
        txt = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages)
    else: txt = data.decode("utf-8", "ignore")
    ch = chunk_text(txt)
    if not ch: raise HTTPException(400, "لم يتم استخراج نص (قد يكون الكتاب مصورًا ويحتاج OCR)")
    c = db(); c.execute("delete from chunks where course_id=?", (cid,))
    c.executemany("insert into chunks(course_id,text) values(?,?)", [(cid, t) for t in ch]); c.commit()
    return {"chunks": len(ch), "preview": txt[:500]}

class Q(BaseModel): type: str; text: str; points: float; model_answer: str = ""; rubric: str = ""; choices: List[str] = []
class ExamIn(BaseModel): course_id: int; title: str; duration_min: int = 30; start_at: Optional[float] = None; end_at: Optional[float] = None; questions: List[Q]
@app.post("/api/exams")
def add_exam(b: ExamIn, x_token: str = Header(None)):
    user(x_token, "doctor"); c = db()
    cur = c.execute("insert into exams(course_id,title,duration_min,start_at,end_at,created) values(?,?,?,?,?,?)", (b.course_id, b.title, b.duration_min, b.start_at, b.end_at, time.time()))
    for i, q in enumerate(b.questions, 1):
        c.execute("insert into questions(exam_id,pos,type,text,points,model_answer,rubric,choices) values(?,?,?,?,?,?,?,?)", (cur.lastrowid, i, q.type, q.text, q.points, q.model_answer, q.rubric, json.dumps(q.choices, ensure_ascii=False)))
    c.commit(); return {"id": cur.lastrowid}

@app.get("/api/exams")
def exams(x_token: str = Header(None)):
    u = user(x_token); c = db(); out = []
    for e in c.execute("select e.*, co.name course from exams e join courses co on co.id=e.course_id order by e.id desc"):
        d = dict(e); d["questions"] = c.execute("select count(*) n from questions where exam_id=?", (e["id"],)).fetchone()["n"]
        d["submissions"] = c.execute("select count(*) n from submissions where exam_id=? and status!='in_progress'", (e["id"],)).fetchone()["n"]
        if u["role"] == "student":
            s = c.execute("select status,total from submissions where exam_id=? and student_id=?", (e["id"], u["id"])).fetchone(); d["mine"] = dict(s) if s else None
        out.append(d)
    return out

@app.post("/api/exams/{eid}/start")
def start(eid: int, x_token: str = Header(None)):
    u = user(x_token, "student"); c = db(); e = c.execute("select * from exams where id=?", (eid,)).fetchone()
    if not e: raise HTTPException(404)
    now = time.time()
    if e["start_at"] and now < e["start_at"]: raise HTTPException(400, "الامتحان لم يبدأ بعد")
    if e["end_at"] and now > e["end_at"]: raise HTTPException(400, "انتهى وقت الامتحان")
    s = c.execute("select * from submissions where exam_id=? and student_id=?", (eid, u["id"])).fetchone()
    if s and s["status"] != "in_progress": raise HTTPException(400, "سلّمت هذا الامتحان بالفعل")
    if not s:
        cur = c.execute("insert into submissions(exam_id,student_id,started,status) values(?,?,?,'in_progress')", (eid, u["id"], now)); c.commit(); started = now
    else: started = s["started"]
    deadline = started + e["duration_min"]*60
    if e["end_at"]: deadline = min(deadline, e["end_at"])
    qs = [{"id": q["id"], "pos": q["pos"], "type": q["type"], "text": q["text"], "points": q["points"], "choices": json.loads(q["choices"] or "[]")} for q in c.execute("select * from questions where exam_id=? order by pos", (eid,))]
    return {"title": e["title"], "deadline": deadline, "now": now, "questions": qs}

class Ans(BaseModel): question_id: int; answer: str = ""; pastes: int = 0; pasted_chars: int = 0; tab_switches: int = 0; seconds: float = 0
class Sub(BaseModel): answers: List[Ans]
@app.post("/api/exams/{eid}/submit")
def submit(eid: int, b: Sub, x_token: str = Header(None)):
    u = user(x_token, "student"); c = db()
    s = c.execute("select * from submissions where exam_id=? and student_id=?", (eid, u["id"])).fetchone()
    if not s or s["status"] != "in_progress": raise HTTPException(400, "لا توجد جلسة نشطة")
    c.execute("update submissions set submitted=?, status='submitted' where id=?", (time.time(), s["id"]))
    for a in b.answers:
        c.execute("insert into answers(submission_id,question_id,answer,tele) values(?,?,?,?)", (s["id"], a.question_id, a.answer, json.dumps({"pastes": a.pastes, "pasted_chars": a.pasted_chars, "tab_switches": a.tab_switches, "seconds": a.seconds})))
    c.commit(); c.close()
    run_grading(s["id"])
    return {"ok": True}

@app.get("/api/exams/{eid}/results")
def results(eid: int, x_token: str = Header(None)):
    user(x_token, "doctor"); c = db(); out = []
    lv = {r["student_id"]: r["n"] for r in c.execute("select student_id, count(*) n from presence where exam_id=? and event='leave' group by student_id", (eid,))}
    for s in c.execute("select s.*, u.name, u.sid from submissions s join users u on u.id=s.student_id where exam_id=? and status!='in_progress' order by submitted desc", (eid,)):
        ans = []
        for a in c.execute("select a.*, q.pos, q.text qtext, q.points, q.model_answer, q.type from answers a join questions q on q.id=a.question_id where submission_id=? order by q.pos", (s["id"],)):
            d = dict(a); d["final"] = a["final_score"] if a["final_score"] is not None else a["score"]; ans.append(d)
        total = sum(a["final"] or 0 for a in ans)
        out.append({"id": s["id"], "student_id": s["student_id"], "name": s["name"], "sid": s["sid"], "total": total, "answers": ans, "submitted": s["submitted"], "minutes": round((s["submitted"]-s["started"])/60, 1), "leaves": lv.get(s["student_id"], 0)})
    return out

class PresenceIn(BaseModel): event: str
@app.post("/api/exams/{eid}/presence")
def presence_in(eid: int, b: PresenceIn, x_token: str = Header(None)):
    u = user(x_token, "student")
    if b.event not in ("start", "leave", "return"): raise HTTPException(400, "حدث غير معروف")
    c = db()
    s = c.execute("select status from submissions where exam_id=? and student_id=?", (eid, u["id"])).fetchone()
    if not s: c.close(); raise HTTPException(400, "لا توجد جلسة نشطة")
    if s["status"] == "in_progress":
        c.execute("insert into presence(exam_id,student_id,event,ts) values(?,?,?,?)", (eid, u["id"], b.event, time.time())); c.commit()
    c.close(); return {"ok": True}

@app.get("/api/exams/{eid}/presence")
def presence_out(eid: int, x_token: str = Header(None)):
    user(x_token, "doctor"); c = db(); out = {}
    for r in c.execute("select p.*, u.name, u.sid from presence p join users u on u.id=p.student_id where p.exam_id=? order by p.ts", (eid,)):
        o = out.setdefault(r["student_id"], {"student_id": r["student_id"], "name": r["name"], "sid": r["sid"], "leaves": 0, "events": []})
        if r["event"] == "leave": o["leaves"] += 1
        o["events"].append({"event": r["event"], "ts": r["ts"]})
    c.close(); return list(out.values())

@app.get("/api/students")
def students(x_token: str = Header(None)):
    user(x_token, "doctor"); c = db()
    rows = [dict(r) for r in c.execute("select id, username, name, sid, section, email from users where role='student' order by name")]
    c.close(); return rows

class Ovr(BaseModel): score: float
@app.post("/api/answers/{aid}/override")
def override(aid: int, b: Ovr, x_token: str = Header(None)):
    user(x_token, "doctor"); c = db()
    r = c.execute("select q.points, a.submission_id from answers a join questions q on q.id=a.question_id where a.id=?", (aid,)).fetchone()
    if not r: raise HTTPException(404)
    c.execute("update answers set final_score=? where id=?", (max(0, min(b.score, r["points"])), aid)); c.commit(); return {"ok": True}

@app.get("/api/exams/{eid}/excel")
def excel(eid: int, token: str):
    user(token, "doctor"); p = build_xlsx(eid)
    return FileResponse(p, filename="exam_%d_results.xlsx" % eid, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

app.mount("/", StaticFiles(directory=os.path.join(BASE, "static"), html=True), name="static")
