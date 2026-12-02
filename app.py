import os, json, sqlite3
from datetime import datetime
from flask import Flask, render_template, request, redirect, url_for, flash, send_file, jsonify, session
from werkzeug.utils import secure_filename
from werkzeug.security import generate_password_hash, check_password_hash
import openpyxl
from fpdf import FPDF

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "portal-pembelajaran-digital-2026")
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "static", "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024
ALLOWED_EXT = {"xlsx", "xls", "csv", "pdf", "png", "jpg", "jpeg"}
DB_PATH = os.path.join(BASE_DIR, "portal.db")

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    conn.execute("""CREATE TABLE IF NOT EXISTS peserta (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        nama TEXT NOT NULL, nik TEXT, email TEXT,
        kelas TEXT, status TEXT DEFAULT 'Aktif',
        created_at TEXT)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS asesmen (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        peserta_id INTEGER, judul TEXT, nilai REAL,
        status TEXT DEFAULT 'Belum Tes',
        tanggal TEXT)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE, password TEXT, role TEXT DEFAULT 'admin')""")
    conn.commit()
    # user default admin / admin123
    cur = conn.execute("SELECT * FROM users WHERE username='admin'")
    if not cur.fetchone():
        conn.execute("INSERT INTO users (username,password,role) VALUES (?,?,?)",
            ("admin", generate_password_hash("admin123"), "admin"))
        conn.commit()
    conn.close()

init_db()

def allowed_file(fn):
    return "." in fn and fn.rsplit(".", 1)[1].lower() in ALLOWED_EXT

@app.context_processor
def inject_now():
    return {"now": datetime.now(), "app_name": "Portal Pembelajaran Digital"}

@app.route("/")
def index():
    conn = get_db()
    total = conn.execute("SELECT COUNT(*) c FROM peserta").fetchone()["c"]
    aktif = conn.execute("SELECT COUNT(*) c FROM peserta WHERE status='Aktif'").fetchone()["c"]
    total_asesmen = conn.execute("SELECT COUNT(*) c FROM asesmen").fetchone()["c"]
    lulus = conn.execute("SELECT COUNT(*) c FROM asesmen WHERE status='Lulus'").fetchone()["c"]
    peserta = conn.execute("SELECT * FROM peserta ORDER BY id DESC LIMIT 5").fetchall()
    conn.close()
    return render_template("index.html", total=total, aktif=aktif, total_asesmen=total_asesmen, lulus=lulus, peserta=peserta)

@app.route("/peserta")
def peserta_list():
    q = request.args.get("q", "")
    conn = get_db()
    if q:
        rows = conn.execute("SELECT * FROM peserta WHERE nama LIKE ? OR nik LIKE ? OR kelas LIKE ? ORDER BY id DESC", (f"%{q}%", f"%{q}%", f"%{q}%")).fetchall()
    else:
        rows = conn.execute("SELECT * FROM peserta ORDER BY id DESC").fetchall()
    conn.close()
    return render_template("peserta.html", peserta=rows, q=q)

@app.route("/peserta/tambah", methods=["GET", "POST"])
def peserta_tambah():
    if request.method == "POST":
        nama = request.form.get("nama", "").strip()
        if not nama:
            flash("Nama wajib diisi!", "danger")
            return redirect(url_for("peserta_tambah"))
        conn = get_db()
        conn.execute("INSERT INTO peserta (nama,nik,email,kelas,status,created_at) VALUES (?,?,?,?,?,?)",
            (nama, request.form.get("nik"), request.form.get("email"), request.form.get("kelas"), request.form.get("status", "Aktif"), datetime.now().strftime("%Y-%m-%d %H:%M")))
        conn.commit(); conn.close()
        flash("Peserta berhasil ditambah!", "success")
        return redirect(url_for("peserta_list"))
    return render_template("peserta_form.html", data=None)

@app.route("/peserta/hapus/<int:id>")
def peserta_hapus(id):
    conn = get_db()
    conn.execute("DELETE FROM peserta WHERE id=?", (id,))
    conn.execute("DELETE FROM asesmen WHERE peserta_id=?", (id,))
    conn.commit(); conn.close()
    flash("Peserta dihapus!", "success")
    return redirect(url_for("peserta_list"))

@app.route("/asesmen")
def asesmen_list():
    conn = get_db()
    rows = conn.execute("""SELECT a.*, p.nama as nama_peserta FROM asesmen a
        LEFT JOIN peserta p ON p.id=a.peserta_id ORDER BY a.id DESC""").fetchall()
    peserta = conn.execute("SELECT * FROM peserta ORDER BY nama").fetchall()
    conn.close()
    return render_template("asesmen.html", asesmen=rows, peserta=peserta)

@app.route("/asesmen/tambah", methods=["POST"])
def asesmen_tambah():
    peserta_id = request.form.get("peserta_id")
    judul = request.form.get("judul", "Asesmen")
    try: nilai = float(request.form.get("nilai", 0) or 0)
    except: nilai = 0
    status = "Lulus" if nilai >= 70 else "Belum Lulus" if nilai > 0 else "Belum Tes"
    conn = get_db()
    conn.execute("INSERT INTO asesmen (peserta_id,judul,nilai,status,tanggal) VALUES (?,?,?,?,?)",
        (peserta_id, judul, nilai, status, datetime.now().strftime("%Y-%m-%d")))
    conn.commit(); conn.close()
    flash("Nilai asesmen tersimpan!", "success")
    return redirect(url_for("asesmen_list"))

@app.route("/upload", methods=["GET", "POST"])
def upload_excel():
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not allowed_file(f.filename):
            flash("Pilih file Excel yang valid!", "danger")
            return redirect(url_for("upload_excel"))
        fn = secure_filename(f.filename)
        path = os.path.join(app.config["UPLOAD_FOLDER"], fn)
        f.save(path)
        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            count = 0
            conn = get_db()
            for row in list(ws.iter_rows(values_only=True))[1:]:
                if not row or not row[0]: continue
                conn.execute("INSERT INTO peserta (nama,nik,email,kelas,status,created_at) VALUES (?,?,?,?,?,?)",
                    (str(row[0]), str(row[1] or ""), str(row[2] or ""), str(row[3] or ""), str(row[4] or "Aktif"), datetime.now().strftime("%Y-%m-%d %H:%M")))
                count += 1
            conn.commit(); conn.close()
            flash(f"Berhasil import {count} peserta dari Excel!", "success")
        except Exception as e:
            flash(f"Gagal import: {e}", "danger")
        return redirect(url_for("peserta_list"))
    return render_template("upload.html")

@app.route("/export/excel")
def export_excel():
    conn = get_db()
    rows = conn.execute("SELECT * FROM peserta ORDER BY id").fetchall()
    conn.close()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Peserta"
    ws.append(["ID", "Nama", "NIK", "Email", "Kelas", "Status", "Tanggal"])
    for r in rows: ws.append([r["id"], r["nama"], r["nik"], r["email"], r["kelas"], r["status"], r["created_at"]])
    out = os.path.join(app.config["UPLOAD_FOLDER"], "peserta.xlsx")
    wb.save(out)
    return send_file(out, as_attachment=True, download_name="peserta.xlsx")

@app.route("/export/pdf")
def export_pdf():
    conn = get_db()
    rows = conn.execute("SELECT * FROM peserta ORDER BY id").fetchall()
    conn.close()
    pdf = FPDF(); pdf.add_page(); pdf.set_font("Arial", "B", 14)
    pdf.cell(0, 10, "Laporan Peserta - Portal Pembelajaran Digital", ln=True, align="C")
    pdf.set_font("Arial", "", 10)
    for r in rows:
        pdf.cell(0, 8, f"{r['id']}. {r['nama']} - {r['kelas']} - {r['status']}", ln=True)
    out = os.path.join(app.config["UPLOAD_FOLDER"], "peserta.pdf")
    pdf.output(out)
    return send_file(out, as_attachment=True, download_name="peserta.pdf")

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        conn = get_db()
        u = conn.execute("SELECT * FROM users WHERE username=?", (request.form.get("username"),)).fetchone()
        conn.close()
        if u and check_password_hash(u["password"], request.form.get("password", "")):
            session["user"] = u["username"]; return redirect(url_for("index"))
        flash("Username / password salah!", "danger")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear(); return redirect(url_for("index"))

@app.route("/api/status")
def api_status():
    conn = get_db()
    rows = conn.execute("SELECT status, COUNT(*) c FROM peserta GROUP BY status").fetchall()
    conn.close()
    return jsonify({r["status"]: r["c"] for r in rows})

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
