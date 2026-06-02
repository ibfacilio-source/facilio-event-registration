import os
from flask import Flask, request, jsonify, send_from_directory, redirect, send_file
from datetime import datetime
import io

app = Flask(__name__, static_folder="static")

DATABASE_URL = os.environ.get("DATABASE_URL")


# ── Database helpers ──────────────────────────────────────────────────────────

def get_conn():
    if DATABASE_URL:
        import psycopg2
        conn = psycopg2.connect(DATABASE_URL, sslmode="require")
    else:
        import sqlite3
        conn = sqlite3.connect("registrations.db")
    return conn


def init_db():
    conn = get_conn()
    cur = conn.cursor()
    if DATABASE_URL:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS registrations (
                id SERIAL PRIMARY KEY,
                name TEXT NOT NULL,
                email TEXT NOT NULL,
                company TEXT,
                title TEXT,
                phone TEXT,
                registered_at TIMESTAMP DEFAULT NOW()
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS registrations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                email TEXT NOT NULL,
                company TEXT,
                title TEXT,
                phone TEXT,
                registered_at TEXT DEFAULT (datetime('now'))
            )
        """)
    conn.commit()
    conn.close()


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return send_from_directory("static", "index.html")


@app.route("/success")
def success():
    return send_from_directory("static", "success.html")


@app.route("/register", methods=["POST"])
def register():
    data = request.get_json(silent=True) or request.form.to_dict()

    name    = (data.get("name")    or "").strip()
    email   = (data.get("email")   or "").strip()
    company = (data.get("company") or "").strip()
    title   = (data.get("title")   or "").strip()
    phone   = (data.get("phone")   or "").strip()

    if not name or not email:
        return jsonify({"success": False, "error": "Name and email are required."}), 400

    conn = get_conn()
    cur  = conn.cursor()
    cur.execute(
        "INSERT INTO registrations (name, email, company, title, phone) VALUES (?, ?, ?, ?, ?)"
        if not DATABASE_URL else
        "INSERT INTO registrations (name, email, company, title, phone) VALUES (%s, %s, %s, %s, %s)",
        (name, email, company, title, phone)
    )
    conn.commit()
    conn.close()

    if request.content_type and "json" in request.content_type:
        return jsonify({"success": True, "message": f"Thanks {name}! You're registered."})
    return redirect("/success")


@app.route("/download")
def download():
    """Download all registrations as a styled Excel file."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment

    conn = get_conn()
    cur  = conn.cursor()
    cur.execute("SELECT id, name, email, company, title, phone, registered_at FROM registrations ORDER BY id")
    rows = cur.fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Registrations"

    headers = ["#", "Name", "Email", "Company", "Job Title", "Phone", "Registered At"]
    ws.append(headers)

    header_fill = PatternFill(start_color="352366", end_color="352366", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 28
    ws.column_dimensions["E"].width = 25
    ws.column_dimensions["F"].width = 18
    ws.column_dimensions["G"].width = 22
    ws.row_dimensions[1].height = 22

    for i, row in enumerate(rows, start=2):
        ws.append(list(row))
        fill_color = "F4F1FA" if i % 2 == 0 else "FFFFFF"
        row_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
        for cell in ws[i]:
            cell.fill = row_fill
            cell.alignment = Alignment(vertical="center")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    filename = f"facilio_registrations_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/registrations")
def view_registrations():
    conn = get_conn()
    cur  = conn.cursor()
    cur.execute("SELECT name, email, company, title, phone, registered_at FROM registrations ORDER BY id")
    rows = cur.fetchall()
    conn.close()
    data = [{"name": r[0], "email": r[1], "company": r[2], "title": r[3],
             "phone": r[4], "registered_at": str(r[5])} for r in rows]
    return jsonify({"count": len(data), "registrations": data})


# ── Boot ──────────────────────────────────────────────────────────────────────

init_db()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5050))
    print(f"\n✅  Server → http://localhost:{port}")
    print(f"📋  Storage → {'PostgreSQL (cloud)' if DATABASE_URL else 'SQLite (local)'}\n")
    app.run(host="0.0.0.0", port=port, debug=False)
