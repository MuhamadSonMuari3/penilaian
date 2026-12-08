import csv
import io
import os
from functools import wraps
from dotenv import load_dotenv
from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for
import mysql.connector
from mysql.connector import Error
from openpyxl import Workbook, load_workbook

load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "dev-secret-key")

DOSEN_USERNAME = os.getenv("DOSEN_USERNAME", "icon")
DOSEN_PASSWORD = os.getenv("DOSEN_PASSWORD", "f4r4d1b4")


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("dosen_logged_in"):
            if request.path.startswith("/api/") or request.method == "POST":
                return jsonify({"error": "Unauthorized. Silakan login terlebih dahulu."}), 401
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def get_db_connection():
    host = os.getenv("MYSQL_HOST", "localhost")
    ssl_env = os.getenv("MYSQL_SSL", "").lower()
    use_ssl = ssl_env == "true" or (ssl_env != "false" and host not in ("localhost", "127.0.0.1"))
    kwargs = {
        "host": host,
        "port": int(os.getenv("MYSQL_PORT", "3306")),
        "user": os.getenv("MYSQL_USER", "root"),
        "password": os.getenv("MYSQL_PASSWORD", ""),
        "database": os.getenv("MYSQL_DATABASE", "db_penilaian"),
    }
    if use_ssl:
        kwargs["ssl_disabled"] = False
    return mysql.connector.connect(**kwargs)


def hitung_nilai(tugas: float, quiz: float, kehadiran: float, uts: float, uas: float):
    nilai_akhir = round(
        tugas * 0.10 + quiz * 0.00 + kehadiran * 0.20 + uts * 0.30 + uas * 0.40,
        2,
    )
    if nilai_akhir >= 85:
        huruf = "A"
    elif nilai_akhir >= 70:
        huruf = "B"
    elif nilai_akhir >= 55:
        huruf = "C"
    elif nilai_akhir >= 40:
        huruf = "D"
    else:
        huruf = "E"
    return nilai_akhir, huruf


def parse_float(val, default=0.0):
    if val is None or str(val).strip() == "":
        return default
    try:
        cleaned = str(val).strip().replace("%", "")
        num = float(cleaned)
        return max(0.0, min(100.0, num))
    except (ValueError, TypeError):
        return default


def parse_int(val, default=0):
    if val is None or str(val).strip() == "":
        return default
    try:
        return max(0, int(float(str(val).strip())))
    except (ValueError, TypeError):
        return default


@app.route("/")
def landing():
    return render_template("landing.html")


@app.route("/api/cek-nilai")
def cek_nilai():
    nim = request.args.get("nim", "").strip()
    if not nim:
        return jsonify({"error": "Masukkan NIM terlebih dahulu."}), 400
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT * FROM nilai_mahasiswa WHERE nim = %s", (nim,))
        row = cursor.fetchone()
        cursor.close()
        conn.close()
        if not row:
            return jsonify({"error": f"Data mahasiswa dengan NIM {nim} tidak ditemukan."}), 404
        return jsonify(row)
    except Error as e:
        return jsonify({"error": str(e)}), 500


@app.route("/login", methods=["GET", "POST"])
def login():
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        if username == DOSEN_USERNAME and password == DOSEN_PASSWORD:
            session["dosen_logged_in"] = True
            return redirect(url_for("index"))
        error = "Username atau password salah."
    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.pop("dosen_logged_in", None)
    return redirect(url_for("landing"))


@app.route("/admin")
@login_required
def index():
    try:
        conn = get_db_connection()
        cursor = conn.cursor(dictionary=True)
        cursor.execute("SELECT * FROM nilai_mahasiswa ORDER BY id ASC")
        rows = cursor.fetchall()
        cursor.close()
        conn.close()
        db_error = None
    except Error as e:
        rows = []
        db_error = str(e)

    total = len(rows)
    rata_rata = round(sum(float(r["nilai_akhir"]) for r in rows) / total, 2) if total else 0.0
    distribusi = {"A": 0, "B": 0, "C": 0, "D": 0, "E": 0}
    for r in rows:
        h = r.get("huruf", "E")
        if h in distribusi:
            distribusi[h] += 1

    return render_template(
        "index.html",
        rows=rows,
        total=total,
        rata_rata=rata_rata,
        distribusi=distribusi,
        db_error=db_error,
    )


@app.route("/api/mahasiswa", methods=["POST"])
@login_required
def tambah_mahasiswa():
    data = request.get_json(silent=True) or request.form
    nim = str(data.get("nim", "")).strip()
    nama = str(data.get("nama", "")).strip()
    if not nim or not nama:
        return jsonify({"error": "NIM dan Nama wajib diisi."}), 400

    tugas = parse_float(data.get("tugas"))
    quiz = parse_float(data.get("quiz"))
    kehadiran = parse_float(data.get("kehadiran"))
    uts = parse_float(data.get("uts"))
    uas = parse_float(data.get("uas"))
    nilai_akhir, huruf = hitung_nilai(tugas, quiz, kehadiran, uts, uas)

    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute(
            """
            INSERT INTO nilai_mahasiswa (nim, nama, tugas, quiz, kehadiran, uts, uas, nilai_akhir, huruf)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            """,
            (nim, nama, tugas, quiz, kehadiran, uts, uas, nilai_akhir, huruf),
        )
        conn.commit()
        new_id = cursor.lastrowid
        cursor.close()
        conn.close()
        return jsonify({"id": new_id, "nilai_akhir": nilai_akhir, "huruf": huruf}), 201
    except Error as e:
        return jsonify({"error": str(e)}), 400


@app.route("/api/mahasiswa/<int:mhs_id>", methods=["PUT"])
@login_required
def update_mahasiswa(mhs_id):
    data = request.get_json(silent=True) or {}
    tugas = parse_float(data.get("tugas"))
    quiz = parse_float(data.get("quiz"))
    kehadiran = parse_float(data.get("kehadiran"))
    uts = parse_float(data.get("uts"))
    uas = parse_float(data.get("uas"))
    nilai_akhir, huruf = hitung_nilai(tugas, quiz, kehadiran, uts, uas)
    syarat_uas = "Memenuhi" if kehadiran >= 75 else "Tidak memenuhi syarat UAS"

    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute(
            """
            UPDATE nilai_mahasiswa
            SET tugas = %s, quiz = %s, kehadiran = %s, uts = %s, uas = %s,
                nilai_akhir = %s, huruf = %s, syarat_uas = %s
            WHERE id = %s
            """,
            (tugas, quiz, kehadiran, uts, uas, nilai_akhir, huruf, syarat_uas, mhs_id),
        )
        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"nilai_akhir": nilai_akhir, "huruf": huruf, "syarat_uas": syarat_uas})
    except Error as e:
        return jsonify({"error": str(e)}), 400


@app.route("/api/mahasiswa/<int:mhs_id>", methods=["DELETE"])
@login_required
def hapus_mahasiswa(mhs_id):
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute("DELETE FROM nilai_mahasiswa WHERE id = %s", (mhs_id,))
        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"deleted": True})
    except Error as e:
        return jsonify({"error": str(e)}), 400


@app.route("/init-db", methods=["POST", "GET"])
@login_required
def init_db():
    try:
        conn = get_db_connection()
        cursor = conn.cursor()
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS nilai_mahasiswa (
              id INT AUTO_INCREMENT PRIMARY KEY,
              nim VARCHAR(20) NOT NULL UNIQUE,
              nama VARCHAR(150) NOT NULL,
              tugas DECIMAL(5,2) NOT NULL DEFAULT 0.00,
              quiz DECIMAL(5,2) NOT NULL DEFAULT 0.00,
              kehadiran DECIMAL(5,2) NOT NULL DEFAULT 0.00,
              hadir INT NOT NULL DEFAULT 0,
              izin INT NOT NULL DEFAULT 0,
              sakit INT NOT NULL DEFAULT 0,
              alpa INT NOT NULL DEFAULT 0,
              syarat_uas VARCHAR(50) NOT NULL DEFAULT 'Tidak memenuhi syarat UAS',
              uts DECIMAL(5,2) NOT NULL DEFAULT 0.00,
              uas DECIMAL(5,2) NOT NULL DEFAULT 0.00,
              nilai_akhir DECIMAL(5,2) NOT NULL DEFAULT 0.00,
              huruf VARCHAR(2) NOT NULL DEFAULT 'E',
              updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
            )
            """
        )
        conn.commit()
        cursor.close()
        conn.close()
        return jsonify({"status": "ok", "message": "Tabel nilai_mahasiswa siap digunakan."})
    except Error as e:
        return jsonify({"error": str(e)}), 500


@app.route("/seed-default", methods=["POST"])
@login_required
def seed_default():
    csv_path = os.path.join(os.path.dirname(__file__), "data_mahasiswa.csv")
    if not os.path.exists(csv_path):
        return jsonify({"error": "File data_mahasiswa.csv tidak ditemukan."}), 404

    with open(csv_path, "r", encoding="utf-8") as f:
        count = _upsert_csv_rows(csv.DictReader(f))

    presensi_path = os.path.join(os.path.dirname(__file__), "rekap_presensi.csv")
    if os.path.exists(presensi_path):
        with open(presensi_path, "r", encoding="utf-8") as f:
            _upsert_presensi_rows(csv.DictReader(f))

    return jsonify({"imported": count})


@app.route("/import-presensi", methods=["POST"])
@login_required
def import_presensi():
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"error": "Pilih file presensi .csv atau .xlsx terlebih dahulu."}), 400

    filename = file.filename.lower()
    if filename.endswith(".csv"):
        stream = io.StringIO(file.stream.read().decode("utf-8-sig"))
        count = _upsert_presensi_rows(csv.DictReader(stream))
        return jsonify({"imported": count})
    elif filename.endswith(".xlsx"):
        wb = load_workbook(file.stream, data_only=True)
        ws = wb.active
        headers = [str(cell.value).strip() if cell.value is not None else "" for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(row):
                rows.append(dict(zip(headers, row)))
        count = _upsert_presensi_rows(rows)
        return jsonify({"imported": count})
    return jsonify({"error": "Format file harus .csv atau .xlsx."}), 400


def _upsert_presensi_rows(rows):
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    count = 0
    for row in rows:
        nim = str(row.get("NIM") or row.get("nim") or "").strip()
        nama = str(row.get("Nama") or row.get("nama") or "").strip()
        if not nim:
            continue
        hadir = parse_int(row.get("Hadir") or row.get("hadir"))
        izin = parse_int(row.get("Izin") or row.get("izin"))
        sakit = parse_int(row.get("Sakit") or row.get("sakit"))
        alpa = parse_int(row.get("Alpa") or row.get("alpa"))
        kehadiran = parse_float(row.get("Kehadiran") or row.get("kehadiran"))
        syarat_uas = str(row.get("Syarat UAS (min 75%)") or row.get("syarat_uas") or ("Memenuhi" if kehadiran >= 75 else "Tidak memenuhi syarat UAS")).strip()

        cursor.execute("SELECT tugas, quiz, uts, uas FROM nilai_mahasiswa WHERE nim = %s", (nim,))
        existing = cursor.fetchone()
        if existing:
            nilai_akhir, huruf = hitung_nilai(
                float(existing["tugas"]),
                float(existing["quiz"]),
                kehadiran,
                float(existing["uts"]),
                float(existing["uas"]),
            )
            cursor.execute(
                """
                UPDATE nilai_mahasiswa
                SET hadir = %s, izin = %s, sakit = %s, alpa = %s,
                    kehadiran = %s, syarat_uas = %s, nilai_akhir = %s, huruf = %s
                WHERE nim = %s
                """,
                (hadir, izin, sakit, alpa, kehadiran, syarat_uas, nilai_akhir, huruf, nim),
            )
        else:
            nilai_akhir, huruf = hitung_nilai(0.0, 0.0, kehadiran, 0.0, 0.0)
            cursor.execute(
                """
                INSERT INTO nilai_mahasiswa (nim, nama, hadir, izin, sakit, alpa, kehadiran, syarat_uas, nilai_akhir, huruf)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (nim, nama, hadir, izin, sakit, alpa, kehadiran, syarat_uas, nilai_akhir, huruf),
            )
        count += 1
    conn.commit()
    cursor.close()
    conn.close()
    return count


@app.route("/import", methods=["POST"])
@login_required
def import_file():
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"error": "Pilih file .csv atau .xlsx terlebih dahulu."}), 400

    filename = file.filename.lower()
    if filename.endswith(".csv"):
        stream = io.StringIO(file.stream.read().decode("utf-8-sig"))
        count = _upsert_csv_rows(csv.DictReader(stream))
        return jsonify({"imported": count})
    elif filename.endswith(".xlsx"):
        wb = load_workbook(file.stream, data_only=True)
        ws = wb.active
        headers = [str(cell.value).strip() if cell.value is not None else "" for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(row):
                rows.append(dict(zip(headers, row)))
        count = _upsert_csv_rows(rows)
        return jsonify({"imported": count})
    return jsonify({"error": "Format file harus .csv atau .xlsx."}), 400


def _upsert_csv_rows(rows):
    conn = get_db_connection()
    cursor = conn.cursor()
    count = 0
    for row in rows:
        nim = str(row.get("NIM") or row.get("nim") or "").strip()
        nama = str(row.get("Nama") or row.get("nama") or "").strip()
        if not nim or not nama:
            continue
        tugas = parse_float(row.get("Tugas (10%)") or row.get("tugas"))
        quiz = parse_float(row.get("Quiz (0%)") or row.get("quiz"))
        kehadiran = parse_float(row.get("Kehadiran (20%)") or row.get("kehadiran"))
        uts = parse_float(row.get("UTS (30%)") or row.get("uts"))
        uas = parse_float(row.get("UAS (40%)") or row.get("uas"))
        nilai_akhir, huruf = hitung_nilai(tugas, quiz, kehadiran, uts, uas)

        cursor.execute(
            """
            INSERT INTO nilai_mahasiswa (nim, nama, tugas, quiz, kehadiran, uts, uas, nilai_akhir, huruf)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE
                nama = VALUES(nama),
                tugas = VALUES(tugas),
                quiz = VALUES(quiz),
                kehadiran = VALUES(kehadiran),
                uts = VALUES(uts),
                uas = VALUES(uas),
                nilai_akhir = VALUES(nilai_akhir),
                huruf = VALUES(huruf)
            """,
            (nim, nama, tugas, quiz, kehadiran, uts, uas, nilai_akhir, huruf),
        )
        count += 1
    conn.commit()
    cursor.close()
    conn.close()
    return count


@app.route("/export")
@login_required
def export_excel():
    conn = get_db_connection()
    cursor = conn.cursor(dictionary=True)
    cursor.execute("SELECT * FROM nilai_mahasiswa ORDER BY id ASC")
    rows = cursor.fetchall()
    cursor.close()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Rekap Nilai"
    ws.append([
        "No", "NIM", "Nama",
        "Tugas (10%)", "Quiz (0%)", "Kehadiran (20%)", "UTS (30%)", "UAS (40%)",
        "Nilai Akhir", "Huruf"
    ])
    for idx, r in enumerate(rows, start=1):
        ws.append([
            idx,
            r["nim"],
            r["nama"],
            float(r["tugas"]),
            float(r["quiz"]),
            float(r["kehadiran"]),
            float(r["uts"]),
            float(r["uas"]),
            float(r["nilai_akhir"]),
            r["huruf"],
        ])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name="rekap_nilai_mahasiswa.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
