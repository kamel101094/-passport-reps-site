import os, io, sqlite3, secrets
from datetime import datetime, date
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file
from openpyxl import load_workbook, Workbook

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", secrets.token_hex(32))
DB_PATH = os.environ.get("DATABASE_PATH", "passports.db")
APP_PASSWORD = os.environ.get("APP_PASSWORD", "change-this-password")

def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with db() as c:
        c.execute("""CREATE TABLE IF NOT EXISTS trips (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            passport TEXT NOT NULL,
            owner TEXT NOT NULL,
            sub_agent TEXT NOT NULL,
            main_agent TEXT NOT NULL,
            registration_date TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL,
            UNIQUE(passport, registration_date, sub_agent, main_agent)
        )""")
        c.execute("""CREATE TABLE IF NOT EXISTS imports (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            filename TEXT, imported_at TEXT, added_count INTEGER, updated_count INTEGER
        )""")
init_db()

def login_required(fn):
    @wraps(fn)
    def wrapper(*a, **kw):
        if not session.get("logged_in"):
            return redirect(url_for("login"))
        return fn(*a, **kw)
    return wrapper

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        if request.form.get("password") == APP_PASSWORD:
            session["logged_in"] = True
            return redirect(url_for("index"))
        flash("كلمة المرور غير صحيحة")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
@login_required
def index():
    q = request.args.get("q", "").strip()
    rows = []
    if q:
        search = f"%{q}%"
        with db() as c:
            rows = c.execute("""SELECT * FROM trips
                WHERE passport LIKE ?
                OR owner LIKE ?
                OR sub_agent LIKE ?
                OR main_agent LIKE ?
                ORDER BY registration_date DESC, id DESC LIMIT 300""",
                (search, search, search, search)).fetchall()
    return render_template("index.html", q=q, rows=rows)
def norm(v):
    return "" if v is None else str(v).strip()

def parse_date(v):
    if v is None or norm(v) == "":
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    s = norm(v)
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return s[:10]

@app.route("/import", methods=["GET", "POST"])
@login_required
def import_file():
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename.lower().endswith((".xlsx", ".xlsm")):
            flash("يرجى اختيار ملف Excel بصيغة xlsx")
            return redirect(url_for("import_file"))
        try:
            wb = load_workbook(io.BytesIO(f.read()), data_only=True, read_only=True)
            ws = wb.active
            headers = [norm(x).replace(" ", "").lower() for x in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
            aliases = {
                "owner": ["اسمصاحبالجواز", "الاسم", "اسمالمسافر"],
                "passport": ["رقمالجواز", "الجواز", "passport", "passportnumber"],
                "sub": ["المندوبالفرعي", "المندوبالفرعى", "مندوبفرعي"],
                "main": ["المندوبالرئيسي", "مندوبرئيسي"],
                "date": ["تاريختسجيلالجواز", "تاريخالتسجيل", "تاريخالرحلة"]
            }
            idx = {}
            for key, opts in aliases.items():
                for i, h in enumerate(headers):
                    if h in opts:
                        idx[key] = i
                        break
            required = ["owner", "passport", "sub", "main"]
            if any(k not in idx for k in required):
                flash("لم أتعرف على الأعمدة المطلوبة. تأكد من وجود: اسم صاحب الجواز، رقم الجواز، المندوب الفرعي، المندوب الرئيسي.")
                return redirect(url_for("import_file"))
            added = updated = 0
            now = datetime.utcnow().isoformat(timespec="seconds")
            with db() as c:
                for row in ws.iter_rows(min_row=2, values_only=True):
                    def val(k):
                        i = idx.get(k)
                        return norm(row[i]) if i is not None and i < len(row) else ""
                    owner, passport, sub, main = val("owner"), val("passport"), val("sub"), val("main")
                    if not passport:
                        continue
                    regdate = parse_date(row[idx["date"]]) if "date" in idx and idx["date"] < len(row) else ""
                    cur = c.execute("""SELECT id, owner FROM trips WHERE passport=? AND registration_date=? AND sub_agent=? AND main_agent=?""",
                                    (passport, regdate, sub, main)).fetchone()
                    if cur:
                        if cur["owner"] != owner:
                            c.execute("UPDATE trips SET owner=? WHERE id=?", (owner, cur["id"]))
                            updated += 1
                    else:
                        c.execute("""INSERT INTO trips(passport,owner,sub_agent,main_agent,registration_date,created_at)
                                     VALUES(?,?,?,?,?,?)""", (passport, owner, sub, main, regdate, now))
                        added += 1
                c.execute("INSERT INTO imports(filename,imported_at,added_count,updated_count) VALUES(?,?,?,?)",
                          (f.filename, now, added, updated))
            flash(f"اكتمل الاستيراد. رحلات جديدة: {added}، أسماء محدثة: {updated}.")
        except Exception as e:
            flash("تعذر قراءة الملف. تأكد أنه ملف Excel سليم.")
        return redirect(url_for("index"))
    return render_template("import.html")

@app.route("/history")
@login_required
def history():
    with db() as c:
        rows = c.execute("SELECT * FROM imports ORDER BY id DESC LIMIT 100").fetchall()
    return render_template("history.html", rows=rows)

@app.route("/export")
@login_required
def export():
    wb = Workbook()
    ws = wb.active
    ws.title = "الجوازات"
    ws.append(["اسم صاحب الجواز", "رقم الجواز", "المندوب الفرعي", "المندوب الرئيسي", "تاريخ تسجيل الجواز"])
    with db() as c:
        for r in c.execute("SELECT * FROM trips ORDER BY id"):
            ws.append([r["owner"], r["passport"], r["sub_agent"], r["main_agent"], r["registration_date"]])
    out = io.BytesIO()
    wb.save(out); out.seek(0)
    return send_file(out, as_attachment=True, download_name="passport_records.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
