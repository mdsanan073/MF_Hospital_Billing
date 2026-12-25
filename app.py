import os
import sys
import io
import json
import base64
import sqlite3
import threading
import subprocess
import tempfile
import webbrowser
from datetime import datetime, timedelta
from flask import Flask, request, jsonify
import webview
import openpyxl
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageOps


def resource_path(relative_path):
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, relative_path)
    return os.path.join(os.path.abspath("."), relative_path)


if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DB_NAME = os.path.join(BASE_DIR, "hospital.db")
LOGO_FILES = [
    resource_path("logo.png"),
    resource_path("images.jpg"),
    resource_path("hospital latter head.png")
]
HOSPITAL_NAME = "MF MULTISPECIALITY HOSPITAL"
HOSPITAL_SUB = "Reception & Shift Billing Console"

APP_VERSION = "1.0.0"
GITHUB_REPO = "mdsanan073/MF_Hospital_Billing"


def get_db():
    conn = sqlite3.connect(DB_NAME, timeout=15)
    conn.execute("PRAGMA journal_mode=WAL;")
    return conn


def init_db():
    conn = get_db()
    cur = conn.cursor()
    cur.execute('''CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        role TEXT NOT NULL
    )''')
    cur.execute('''CREATE TABLE IF NOT EXISTS doctors (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL
    )''')
    cur.execute('''CREATE TABLE IF NOT EXISTS transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT NOT NULL,
        patient_name TEXT,
        doctor TEXT,
        service TEXT,
        amount REAL,
        receptionist TEXT
    )''')
    cur.execute('''CREATE TABLE IF NOT EXISTS rates (
        service_name TEXT PRIMARY KEY,
        category TEXT,
        price REAL
    )''')

    if cur.execute("SELECT COUNT(*) FROM rates").fetchone()[0] == 0:
        defaults = [
            ("Dr Ikhlas", "DPD", 300), ("Dr Santosh", "DPD", 300),
            ("Dr Nazeer", "DPD", 300), ("Dr Sanket", "DPD", 300),
            ("Sutures", "Casualty", 500), ("Dressing", "Casualty", 200),
            ("ECG", "Casualty", 250), ("GRBS", "Casualty", 100),
            ("Nebulizer", "Casualty", 150), ("IM", "Casualty", 100)
        ]
        cur.executemany("INSERT INTO rates VALUES (?, ?, ?)", defaults)

    if cur.execute("SELECT COUNT(*) FROM doctors").fetchone()[0] == 0:
        docs = [("Dr Ikhlas",), ("Dr Santosh",), ("Dr Nazeer",), ("Dr Sanket",)]
        cur.executemany("INSERT INTO doctors (name) VALUES (?)", docs)

    new_cols = {
        "time": "TEXT DEFAULT '00:00:00'",
        "phone": "TEXT DEFAULT ''",
        "age": "TEXT DEFAULT ''",
        "gender": "TEXT DEFAULT ''",
        "address": "TEXT DEFAULT ''",
        "consultant_charges": "REAL DEFAULT 0",
        "hospital_revenue": "REAL DEFAULT 0",
        "discharge_charges": "REAL DEFAULT 0",
        "admission_bill": "REAL DEFAULT 0",
        "admission_charges": "REAL DEFAULT 0",
        "cash_paid": "REAL DEFAULT 0",
        "qr_paid": "REAL DEFAULT 0",
        "base_fee": "REAL DEFAULT 0",
        "balance_due": "REAL DEFAULT 0",
        "is_backfill": "INTEGER DEFAULT 0",
        "payment_method": "TEXT DEFAULT 'Cash'",
        "is_void": "INTEGER DEFAULT 0",
        "receipt_no": "TEXT DEFAULT ''"
    }
    for col, dtype in new_cols.items():
        try:
            cur.execute(f"ALTER TABLE transactions ADD COLUMN {col} {dtype}")
        except sqlite3.OperationalError:
            pass
    conn.commit()
    conn.close()


def create_exact_logo_pil():
    for path in LOGO_FILES:
        if os.path.exists(path):
            try:
                img = Image.open(path).convert("RGBA")
                bbox = ImageOps.invert(img.convert("RGB")).getbbox()
                if bbox and path.endswith("hospital latter head.png"):
                    img = img.crop(bbox)
                canvas = Image.new("RGBA", (240, 240), (255, 255, 255, 255))
                img.thumbnail((216, 216), Image.Resampling.LANCZOS)
                offset = ((240 - img.width) // 2, (240 - img.height) // 2)
                canvas.paste(img, offset, img)
                mask = Image.new("L", (240, 240), 0)
                ImageDraw.Draw(mask).rounded_rectangle((0, 0, 240, 240), radius=48, fill=255)
                out = Image.new("RGBA", (240, 240), (255, 255, 255, 0))
                out.paste(canvas, (0, 0), mask)
                return out
            except Exception:
                pass

    W = 400
    img = Image.new("RGBA", (W, W), (255, 255, 255, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((8, 8, W - 8, W - 8), radius=76, fill=(255, 255, 255, 255))

    green = (0, 148, 68, 255)
    white = (255, 255, 255, 255)

    d.rounded_rectangle((138, 36, 262, 364), radius=24, fill=green)
    d.rounded_rectangle((36, 138, 364, 262), radius=24, fill=green)
    d.ellipse((172, 66, 232, 126), fill=white)

    left_swoop = [
        (110, 96), (138, 118), (170, 134), (204, 142),
        (240, 138), (272, 118), (298, 84), (314, 30),
        (304, 108), (284, 168), (254, 224), (214, 280),
        (170, 330), (124, 368), (156, 318), (178, 266),
        (184, 216), (174, 174), (150, 140), (124, 116)
    ]
    d.polygon(left_swoop, fill=white)

    right_blade = [
        (312, 24), (322, 82), (312, 148), (292, 206),
        (266, 252), (274, 198), (294, 138), (308, 76)
    ]
    d.polygon(right_blade, fill=green)

    return img.resize((240, 240), Image.Resampling.LANCZOS)


def get_base64_logo():
    try:
        pil_img = create_exact_logo_pil()
        buf = io.BytesIO()
        pil_img.save(buf, format="PNG")
        return base64.b64encode(buf.getvalue()).decode("utf-8")
    except Exception:
        return ""


def _parse_version(v):
    parts = []
    for chunk in (v or "").lstrip("vV").split("."):
        num = "".join(ch for ch in chunk if ch.isdigit())
        parts.append(int(num) if num else 0)
    return tuple(parts)


def check_for_update():
    try:
        import urllib.request
        url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
        req = urllib.request.Request(url, headers={"User-Agent": "MF-Hospital-Updater"})
        with urllib.request.urlopen(req, timeout=4) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        latest_tag = (data.get("tag_name") or "").lstrip("vV")
        if latest_tag and _parse_version(latest_tag) > _parse_version(APP_VERSION):
            for asset in data.get("assets", []):
                if asset.get("name", "").lower().endswith(".exe"):
                    return {
                        "available": True,
                        "current": APP_VERSION,
                        "version": latest_tag,
                        "url": asset.get("browser_download_url", ""),
                        "notes": data.get("body", "") or ""
                    }
    except Exception:
        pass
    return {"available": False, "current": APP_VERSION, "version": APP_VERSION}


def download_and_install_update(download_url):
    if not getattr(sys, "frozen", False):
        return False, "Auto-update only swaps files on the packaged .exe build."

    import urllib.request
    current_exe = sys.executable
    new_exe = os.path.join(BASE_DIR, "MF_Hospital_Billing_new.exe")
    bat_path = os.path.join(BASE_DIR, "_update.bat")

    urllib.request.urlretrieve(download_url, new_exe)

    bat_script = f"""@echo off
timeout /t 2 /nobreak >nul
move /y "{new_exe}" "{current_exe}"
start "" "{current_exe}"
del "%~f0"
"""
    with open(bat_path, "w", encoding="utf-8") as f:
        f.write(bat_script)

    subprocess.Popen(["cmd", "/c", bat_path], creationflags=subprocess.CREATE_NO_WINDOW)
    threading.Timer(0.4, lambda: os._exit(0)).start()
    return True, "Downloading complete. Restarting to apply update..."


def write_excel_report(rows, file_path, title_text, include_date=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ledger"
    end_col = "V" if include_date else "U"
    ws.merge_cells(f"A1:{end_col}1")
    ws["A1"] = title_text
    ws["A1"].font = openpyxl.styles.Font(size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = openpyxl.styles.PatternFill("solid", fgColor="064E3B")
    ws["A1"].alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center")

    headers = [
        "Receipt No", "Date", "Time", "Patient Name", "Age", "Gender", "Address", "Phone",
        "Consultant", "Consultant Charges (₹)", "Services (Cas/Daycare/IPD)", "Hospital Revenue (₹)",
        "Discharge Charges (₹)", "Admission Charges (₹)",
        "Total Bill (₹)", "Cash Paid (₹)", "QR Paid (₹)", "Total Paid (₹)", "Due (₹)", "Mode", "Void?", "Receptionist"
    ] if include_date else [
        "Receipt No", "Time", "Patient Name", "Age", "Gender", "Address", "Phone",
        "Consultant", "Consultant Charges (₹)", "Services (Cas/Daycare/IPD)", "Hospital Revenue (₹)",
        "Discharge Charges (₹)", "Admission Charges (₹)",
        "Total Bill (₹)", "Cash Paid (₹)", "QR Paid (₹)", "Total Paid (₹)", "Due (₹)", "Mode", "Void?", "Receptionist"
    ]
    col_widths = (
        [12, 11, 10, 18, 6, 8, 15, 12, 16, 18, 22, 18, 18, 18, 14, 12, 12, 14, 10, 10, 8, 14]
        if include_date
        else [12, 10, 18, 6, 8, 15, 12, 16, 18, 22, 18, 18, 18, 14, 12, 12, 14, 10, 10, 8, 14]
    )

    ws.append(headers)
    for col in range(1, len(headers) + 1):
        c = ws.cell(row=2, column=col)
        c.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
        c.fill = openpyxl.styles.PatternFill("solid", fgColor="059669")

    for r in rows:
        r_list = list(r)
        r_list[-2] = "VOID" if r_list[-2] == 1 else "ACTIVE"
        ws.append(r_list)

    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    wb.save(file_path)


def export_daily_excel_silent():
    today = datetime.now().strftime("%Y-%m-%d")
    file_name = os.path.join(BASE_DIR, f"MF_Hospital_Ledger_{today}.xlsx")
    conn = get_db()
    rows = conn.execute("""
        SELECT receipt_no, time, patient_name, age, gender, address, phone,
               doctor, consultant_charges, service, hospital_revenue,
               COALESCE(discharge_charges, admission_bill, 0), admission_charges,
               base_fee, cash_paid, qr_paid, amount, balance_due, payment_method, is_void, receptionist
        FROM transactions WHERE date=? ORDER BY id ASC""", (today,)).fetchall()
    conn.close()
    if not rows:
        return None
    write_excel_report(rows, file_name, f"{HOSPITAL_NAME} — DAILY SHIFT LEDGER ({today})", include_date=False)
    return os.path.basename(file_name)


def export_monthly_excel_silent():
    cur_month = datetime.now().strftime("%Y-%m")
    file_name = os.path.join(BASE_DIR, f"MF_Hospital_Monthly_{cur_month}.xlsx")
    conn = get_db()
    rows = conn.execute("""
        SELECT receipt_no, date, time, patient_name, age, gender, address, phone,
               doctor, consultant_charges, service, hospital_revenue,
               COALESCE(discharge_charges, admission_bill, 0), admission_charges,
               base_fee, cash_paid, qr_paid, amount, balance_due, payment_method, is_void, receptionist
        FROM transactions WHERE date LIKE ? ORDER BY date ASC, id ASC""", (f"{cur_month}%",)).fetchall()
    conn.close()
    if not rows:
        return None
    write_excel_report(rows, file_name, f"{HOSPITAL_NAME} — MONTHLY LEDGER ({cur_month})", include_date=True)
    return os.path.basename(file_name)


app = Flask(__name__)


@app.route("/")
def index():
    return HTML_UI.replace("__LOGO_B64__", get_base64_logo()).replace("__APP_VERSION__", APP_VERSION)


@app.route("/api/boot", methods=["GET"])
def api_boot():
    conn = get_db()
    user_count = conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]
    rates = {n: p for n, p in conn.execute("SELECT service_name, price FROM rates").fetchall()}
    doctors = [d[0] for d in conn.execute("SELECT name FROM doctors").fetchall()]
    conn.close()
    return jsonify({
        "first_run": user_count == 0,
        "rates": rates,
        "doctors": doctors,
        "today": datetime.now().strftime("%Y-%m-%d"),
        "month_start": datetime.now().strftime("%Y-%m-01"),
        "version": APP_VERSION
    })


@app.route("/api/check_update", methods=["GET"])
def api_check_update():
    return jsonify(check_for_update())


@app.route("/api/do_update", methods=["POST"])
def api_do_update():
    dl_url = (request.json or {}).get("url", "").strip()
    if not dl_url:
        return jsonify({"ok": False, "msg": "Missing download URL."})
    try:
        ok, msg = download_and_install_update(dl_url)
        return jsonify({"ok": ok, "msg": msg})
    except Exception as exc:
        return jsonify({"ok": False, "msg": f"Update failed: {exc}"})


@app.route("/api/setup", methods=["POST"])
def api_setup():
    data = request.json or {}
    u, p = data.get("username", "").strip(), data.get("password", "").strip()
    if not u or not p:
        return jsonify({"ok": False, "msg": "Enter both username and password."})
    conn = get_db()
    conn.execute("INSERT INTO users (username, password, role) VALUES (?, ?, 'Admin')", (u, p))
    conn.commit()
    conn.close()
    return jsonify({"ok": True, "user": u, "role": "Admin"})


@app.route("/api/login", methods=["POST"])
def api_login():
    data = request.json or {}
    u, p = data.get("username", "").strip(), data.get("password", "").strip()
    conn = get_db()
    res = conn.execute("SELECT role FROM users WHERE username=? AND password=?", (u, p)).fetchone()
    conn.close()
    if res:
        return jsonify({"ok": True, "user": u, "role": res[0]})
    return jsonify({"ok": False, "msg": "Invalid username or password."})


@app.route("/api/register", methods=["POST"])
def api_register():
    data = request.json or {}
    u, p = data.get("username", "").strip(), data.get("password", "").strip()
    if not u or not p:
        return jsonify({"ok": False, "msg": "Username and password are required."})
    try:
        conn = get_db()
        conn.execute("INSERT INTO users (username, password, role) VALUES (?, ?, 'Receptionist')", (u, p))
        conn.commit()
        conn.close()
        return jsonify({"ok": True, "msg": "Staff profile created! Sign in now."})
    except sqlite3.IntegrityError:
        return jsonify({"ok": False, "msg": "Username already exists."})


@app.route("/api/admin/data", methods=["GET"])
def api_admin_data():
    today = datetime.now().strftime("%Y-%m-%d")
    cur_month = datetime.now().strftime("%Y-%m")
    s_date = request.args.get("start", today)
    e_date = request.args.get("end", today)

    conn = get_db()
    f_row = conn.execute("""
        SELECT COUNT(*), COALESCE(SUM(base_fee), 0), COALESCE(SUM(hospital_revenue), 0),
               COALESCE(SUM(consultant_charges), 0), COALESCE(SUM(cash_paid), 0),
               COALESCE(SUM(qr_paid), 0), COALESCE(SUM(balance_due), 0), COALESCE(SUM(amount), 0)
        FROM transactions WHERE date BETWEEN ? AND ? AND is_void=0
    """, (s_date, e_date)).fetchone()

    m_row = conn.execute("""
        SELECT COUNT(*), COALESCE(SUM(base_fee), 0), COALESCE(SUM(hospital_revenue), 0),
               COALESCE(SUM(consultant_charges), 0), COALESCE(SUM(amount), 0)
        FROM transactions WHERE date LIKE ? AND is_void=0
    """, (f"{cur_month}%",)).fetchone()

    docs = [d[0] for d in conn.execute("SELECT name FROM doctors").fetchall()]
    doc_stats = []
    for d in docs:
        dr = conn.execute("SELECT COUNT(*), COALESCE(SUM(consultant_charges), 0) FROM transactions WHERE date BETWEEN ? AND ? AND doctor=? AND is_void=0", (s_date, e_date, d)).fetchone()
        dm = conn.execute("SELECT COUNT(*), COALESCE(SUM(consultant_charges), 0) FROM transactions WHERE date LIKE ? AND doctor=? AND is_void=0", (f"{cur_month}%", d)).fetchone()
        doc_stats.append({"name": d, "range_pts": dr[0], "range_rev": dr[1], "month_pts": dm[0], "month_rev": dm[1]})

    adm_tot = conn.execute("SELECT COALESCE(SUM(admission_charges), 0), COALESCE(SUM(COALESCE(discharge_charges, admission_bill, 0)), 0) FROM transactions WHERE date BETWEEN ? AND ? AND is_void=0", (s_date, e_date)).fetchone()
    cas_tot = max(0, f_row[2] - (adm_tot[0] + adm_tot[1]))

    daily_rows = conn.execute("""
        SELECT date, COALESCE(SUM(amount), 0), COALESCE(SUM(hospital_revenue), 0)
        FROM transactions WHERE is_void=0
        GROUP BY date ORDER BY date DESC LIMIT 7
    """).fetchall()
    daily_rows.reverse()

    range_txs = []
    for r in conn.execute("""
        SELECT id, date, time, receipt_no, patient_name, phone, doctor, service, amount, balance_due, payment_method, is_void, receptionist
        FROM transactions WHERE date BETWEEN ? AND ? ORDER BY date DESC, id DESC LIMIT 100
    """, (s_date, e_date)).fetchall():
        range_txs.append({
            "id": r[0], "date": r[1], "time": r[2][:5], "rec_no": r[3] or f"REC-{r[0]:04d}",
            "patient": r[4], "phone": r[5], "doctor": r[6] or "-", "service": r[7] or "General",
            "paid": f"₹{int(r[8])} ({r[10]})", "due": f"₹{int(r[9])}" if r[9] > 0 else "-",
            "is_void": bool(r[11]), "recp": r[12]
        })

    staff = [{"username": r[0], "password": r[1]} for r in conn.execute("SELECT username, password FROM users WHERE role='Receptionist'").fetchall()]
    rates = [{"service": r[0], "category": r[1], "price": r[2]} for r in conn.execute("SELECT service_name, category, price FROM rates").fetchall()]
    conn.close()

    return jsonify({
        "range": {"pts": f_row[0], "bill": f_row[1], "hosp": f_row[2], "doc": f_row[3], "cash": f_row[4], "qr": f_row[5], "due": f_row[6], "paid": f_row[7]},
        "month": {"pts": m_row[0], "bill": m_row[1], "hosp": m_row[2], "doc": m_row[3], "paid": m_row[4], "label": cur_month},
        "doc_stats": doc_stats,
        "dept": {"casualty": cas_tot, "admission": adm_tot[0], "discharge": adm_tot[1]},
        "daily_trend": [{"date": r[0][5:], "paid": r[1], "hosp": r[2]} for r in daily_rows],
        "range_txs": range_txs,
        "staff": staff,
        "doctors": docs,
        "rates": rates
    })


@app.route("/api/admin/staff", methods=["POST"])
def api_admin_staff():
    data = request.json or {}
    action = data.get("action")
    conn = get_db()
    if action == "add":
        try:
            conn.execute("INSERT INTO users (username, password, role) VALUES (?, ?, 'Receptionist')", (data["username"].strip(), data["password"].strip()))
            conn.commit()
            conn.close()
            return jsonify({"ok": True, "msg": "Receptionist added."})
        except sqlite3.IntegrityError:
            conn.close()
            return jsonify({"ok": False, "msg": "Username already exists."})
    elif action == "delete":
        conn.execute("DELETE FROM users WHERE username=?", (data["username"],))
        conn.commit()
        conn.close()
        return jsonify({"ok": True, "msg": "Receptionist removed."})
    conn.close()
    return jsonify({"ok": False, "msg": "Invalid action."})


@app.route("/api/admin/doctors", methods=["POST"])
def api_admin_doctors():
    data = request.json or {}
    action = data.get("action")
    conn = get_db()
    if action == "add":
        d = data["name"].strip()
        try:
            conn.execute("INSERT INTO doctors (name) VALUES (?)", (d,))
            conn.execute("INSERT OR IGNORE INTO rates (service_name, category, price) VALUES (?, 'DPD', 300)", (d,))
            conn.commit()
            conn.close()
            return jsonify({"ok": True, "msg": f"{d} added."})
        except sqlite3.IntegrityError:
            conn.close()
            return jsonify({"ok": False, "msg": "Doctor already exists."})
    elif action == "delete":
        d = data["name"]
        conn.execute("DELETE FROM doctors WHERE name=?", (d,))
        conn.execute("DELETE FROM rates WHERE service_name=?", (d,))
        conn.commit()
        conn.close()
        return jsonify({"ok": True, "msg": f"{d} removed."})
    conn.close()
    return jsonify({"ok": False, "msg": "Invalid action."})


@app.route("/api/admin/rates", methods=["POST"])
def api_admin_rates():
    updates = (request.json or {}).get("rates", {})
    conn = get_db()
    for svc, price in updates.items():
        try:
            conn.execute("UPDATE rates SET price=? WHERE service_name=?", (float(price), svc))
        except ValueError:
            pass
    conn.commit()
    conn.close()
    return jsonify({"ok": True, "msg": "Global tariffs updated."})


@app.route("/api/patient_lookup", methods=["GET"])
def api_patient_lookup():
    ph = request.args.get("phone", "").strip()
    if len(ph) == 10 and ph.isdigit() and ph != "0000000000":
        conn = get_db()
        res = conn.execute("SELECT patient_name, age, gender, address FROM transactions WHERE phone=? ORDER BY id DESC LIMIT 1", (ph,)).fetchone()
        conn.close()
        if res and res[0]:
            return jsonify({"found": True, "name": res[0], "age": res[1], "gender": res[2] or "Male", "address": res[3]})
    return jsonify({"found": False})


@app.route("/api/ledger", methods=["GET"])
def api_ledger():
    q_str = request.args.get("q", "").strip()
    today = datetime.now().strftime("%Y-%m-%d")
    conn = get_db()
    sql = """SELECT id, time, is_backfill, patient_name, phone, service, amount, payment_method,
                    balance_due, is_void, receipt_no, doctor, receptionist, cash_paid, qr_paid
             FROM transactions WHERE date=?"""
    params = [today]
    if q_str:
        sql += " AND (patient_name LIKE ? OR phone LIKE ? OR receipt_no LIKE ? OR service LIKE ? OR doctor LIKE ?)"
        params.extend([f"%{q_str}%"] * 5)
    sql += " ORDER BY id DESC"

    rows = []
    tot_pts, tot_cash, tot_qr, tot_due = 0, 0.0, 0.0, 0.0
    for r in conn.execute(sql, params).fetchall():
        tid, t_time, is_back, name, phone, svc, amt, pay_meth, due, is_void, rec_no, doc, recp, c_pd, q_pd = r
        if not rec_no:
            rec_no = f"REC-{tid:04d}"
        if not is_void:
            tot_pts += 1
            tot_cash += (c_pd or 0)
            tot_qr += (q_pd or 0)
            tot_due += (due or 0)
        full_svc = f"{doc} + {svc}" if (doc and svc) else (doc or svc or "General")
        rows.append({
            "id": tid,
            "rec_no": rec_no,
            "time": f"[LATE] {t_time[:5]}" if is_back else t_time[:5],
            "patient": f"{name} ({phone})" if (phone and phone != "0000000000") else name,
            "service": full_svc,
            "paid": "VOID" if is_void else f"₹{int(amt)} ({pay_meth})",
            "due": f"₹{int(due)}" if (due > 0 and not is_void) else "-",
            "recp": recp,
            "is_void": bool(is_void)
        })
    conn.close()
    return jsonify({
        "rows": rows,
        "stats": {"pts": tot_pts, "cash": int(tot_cash), "qr": int(tot_qr), "due": int(tot_due)}
    })


@app.route("/api/save_tx", methods=["POST"])
def api_save_tx():
    d = request.json or {}
    name = d.get("name", "").strip()
    if not name:
        return jsonify({"ok": False, "msg": "Patient Full Name is required."})

    total = float(d.get("total", 0))
    doc_charge = float(d.get("doc_charge", 0))
    c_paid = float(d.get("cash_paid", 0))
    q_paid = float(d.get("qr_paid", 0))
    dis_chr = float(d.get("discharge_charge", 0))
    adm_chr = float(d.get("adm_charge", 0))

    mode = d.get("mode", "Cash")
    if d.get("full"):
        if mode == "Cash":
            c_paid, q_paid = total, 0.0
        else:
            q_paid, c_paid = total, 0.0

    tot_paid = c_paid + q_paid
    hosp_rev = total - doc_charge
    due = max(0.0, total - tot_paid)
    final_mode = "Split" if (c_paid > 0 and q_paid > 0) else ("QR" if q_paid > 0 else "Cash")

    today, ctime = datetime.now().strftime("%Y-%m-%d"), datetime.now().strftime("%H:%M:%S")
    conn = get_db()
    next_num = (conn.execute("SELECT COALESCE(MAX(id), 0) FROM transactions").fetchone()[0]) + 1
    rec_no = f"MF-{next_num:04d}"

    conn.execute("""INSERT INTO transactions (
        date, time, patient_name, age, gender, address, phone,
        doctor, consultant_charges, service, hospital_revenue,
        discharge_charges, admission_charges,
        amount, cash_paid, qr_paid, balance_due, base_fee, is_backfill, payment_method, receipt_no, receptionist)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (today, ctime, name, d.get("age", ""), d.get("gender", "Male"), d.get("address", ""), d.get("phone", ""),
         d.get("doctor", ""), doc_charge, d.get("service", ""), hosp_rev, dis_chr, adm_chr, tot_paid, c_paid, q_paid, due, total,
         1 if d.get("is_backfill") else 0, final_mode, rec_no, d.get("receptionist", "Staff")))
    conn.commit()
    conn.close()

    try:
        export_daily_excel_silent()
    except Exception:
        pass

    return jsonify({"ok": True, "msg": f"Saved {rec_no} • {name} • ₹{int(tot_paid)} ({final_mode})"})


@app.route("/api/void_tx", methods=["POST"])
def api_void_tx():
    tid = (request.json or {}).get("id")
    conn = get_db()
    conn.execute("""UPDATE transactions
                    SET is_void=1, amount=0, balance_due=0, consultant_charges=0,
                        hospital_revenue=0, cash_paid=0, qr_paid=0,
                        discharge_charges=0, admission_bill=0, admission_charges=0
                    WHERE id=?""", (tid,))
    conn.commit()
    conn.close()
    try:
        export_daily_excel_silent()
    except Exception:
        pass
    return jsonify({"ok": True, "msg": "Transaction marked as VOID."})


@app.route("/api/bill/<int:tid>", methods=["GET"])
def api_bill_page(tid):
    conn = get_db()
    row = conn.execute("""
        SELECT receipt_no, date, time, patient_name, age, gender, address, phone,
               doctor, consultant_charges, service, hospital_revenue,
               base_fee, amount, balance_due, receptionist,
               COALESCE(discharge_charges, admission_bill, 0), admission_charges
        FROM transactions WHERE id=?""", (tid,)).fetchone()
    conn.close()
    if not row:
        return "Bill not found", 404

    rec_no, t_date, t_time, p_name, age, gender, address, phone, doc, doc_charge, svc, hosp_rev, base_fee, paid, due, recp, dis_chr, adm_chr = row
    phone_txt = phone if phone and phone != "0000000000" else "N/A"
    age_txt = age if age else "N/A"
    gen_txt = gender if gender else "N/A"
    add_txt = address if address else "N/A"
    doc_name = doc if doc else "N/A"

    svc_list = []
    sr_no = 1
    if doc_charge > 0:
        svc_list.append(f"<tr><td>{sr_no}</td><td style='text-align:left;'>Consultation ({doc})</td><td>{int(doc_charge)}</td></tr>")
        sr_no += 1

    proc_rev = max(0, hosp_rev - (dis_chr + adm_chr))
    if proc_rev > 0:
        clean_svc = svc.replace("DPD + ", "").replace("DPD", "").strip(" +") or "Hospital Procedures / Services"
        svc_list.append(f"<tr><td>{sr_no}</td><td style='text-align:left;'>{clean_svc}</td><td>{int(proc_rev)}</td></tr>")
        sr_no += 1

    if adm_chr > 0:
        svc_list.append(f"<tr><td>{sr_no}</td><td style='text-align:left;'>Admission Charges</td><td>{int(adm_chr)}</td></tr>")
        sr_no += 1

    if dis_chr > 0:
        svc_list.append(f"<tr><td>{sr_no}</td><td style='text-align:left;'>Discharge Charges</td><td>{int(dis_chr)}</td></tr>")
        sr_no += 1

    b64_logo = get_base64_logo()
    logo_tag = f'<img class="logo" src="data:image/png;base64,{b64_logo}">' if b64_logo else ""

    return f"""<!DOCTYPE html>
    <html><head><title>OPD Bill - {rec_no}</title>
    <style>
        @page {{ size: A5; margin: 0; }}
        @media print {{ body {{ margin: 10mm; }} }}
        body {{ font-family: Arial, sans-serif; color: #000; font-size: 12px; margin: 10mm; }}
        .header {{ display: flex; align-items: center; border-bottom: 2px solid #065f46; padding-bottom: 10px; margin-bottom: 10px; }}
        .logo {{ width: 72px; height: 72px; object-fit: contain; margin-right: 12px; }}
        .title-block {{ flex: 1; text-align: center; line-height: 1.3; }}
        .hospital-name {{ color: #065f46; font-size: 18px; font-weight: bold; margin: 0; }}
        .sub-title {{ font-size: 10px; margin: 2px 0; }}
        .bill-title {{ text-align: center; font-weight: bold; text-decoration: underline; margin-bottom: 10px; font-size: 14px; }}
        .info-table {{ width: 100%; border-collapse: collapse; margin-bottom: 15px; font-size: 12px; }}
        .info-table td {{ border: 1px solid #000; padding: 5px; }}
        .billing-table {{ width: 100%; border-collapse: collapse; font-size: 12px; text-align: center; margin-bottom: 15px; }}
        .billing-table th, .billing-table td {{ border: 1px solid #000; padding: 6px; }}
        .billing-table th {{ background-color: #f0f0f0; }}
        .footer {{ display: flex; justify-content: space-between; margin-top: 45px; font-size: 12px; }}
    </style></head>
    <body onload="window.print()">
        <div class="header">{logo_tag}
            <div class="title-block">
                <p style="margin:0; font-size:11px; font-weight:bold; color:#065f46;">MADINA FOUNDATION'S</p>
                <h1 class="hospital-name">MF MULTISPECIALITY HOSPITAL</h1>
                <p class="sub-title">Plot No. B, CTS No. 9290A, Ashok Nagar, Belagavi - 590016</p>
                <p class="sub-title">Phone: 0831-2002844 | Mobile: 8722440066 | KPME REG NO: BLG01189ALHL2</p>
            </div>
        </div>
        <div class="bill-title">BILL RECEIPT</div>
        <table class="info-table">
            <tr><td width="44%"><strong>Patient Name:</strong> {p_name}</td><td width="28%"><strong>Gender:</strong> {gen_txt}</td><td width="28%"><strong>Age:</strong> {age_txt}</td></tr>
            <tr><td><strong>Address:</strong> {add_txt}</td><td colspan="2"><strong>Mobile No.:</strong> {phone_txt}</td></tr>
            <tr><td><strong>Bill No.:</strong> {rec_no}</td><td colspan="2"><strong>Date & Time:</strong> {t_date} {t_time}</td></tr>
            <tr><td colspan="3"><strong>Consulting Doctor:</strong> {doc_name}</td></tr>
        </table>
        <table class="billing-table">
            <tr><th width="10%">Sr.No</th><th width="65%" style="text-align: left;">Particulars / Services</th><th width="25%">Amount (Rs)</th></tr>
            {"".join(svc_list)}
            <tr><td colspan="2" style="text-align: right;"><strong>Total Amount</strong></td><td><strong>{int(base_fee)}</strong></td></tr>
            <tr><td colspan="2" style="text-align: right;"><strong>Amount Paid Today</strong></td><td><strong>{int(paid)}</strong></td></tr>
            <tr><td colspan="2" style="text-align: right;"><strong>Balance Due</strong></td><td><strong>{int(due)}</strong></td></tr>
        </table>
        <div class="footer">
            <div>_______________________<br><br>Patient / Relative Sign</div>
            <div style="text-align: right;">_______________________<br><br>Authorized Signatory<br>({recp})</div>
        </div>
    </body></html>"""


@app.route("/api/export", methods=["POST"])
def api_export():
    d = request.json or {}
    kind = d.get("kind", "daily")
    try:
        if kind == "daily":
            fn = export_daily_excel_silent()
            return jsonify({"ok": bool(fn), "msg": f"Exported {fn}" if fn else "No transactions today."})
        elif kind == "monthly":
            fn = export_monthly_excel_silent()
            return jsonify({"ok": bool(fn), "msg": f"Exported {fn}" if fn else "No transactions this month."})
        elif kind == "filtered":
            s_date, e_date = d.get("start"), d.get("end")
            tag = s_date if s_date == e_date else f"{s_date}_to_{e_date}"
            file_name = os.path.join(BASE_DIR, f"MF_Hospital_Ledger_{tag}.xlsx")
            conn = get_db()
            rows = conn.execute("""
                SELECT receipt_no, date, time, patient_name, age, gender, address, phone,
                       doctor, consultant_charges, service, hospital_revenue,
                       COALESCE(discharge_charges, admission_bill, 0), admission_charges,
                       base_fee, cash_paid, qr_paid, amount, balance_due, payment_method, is_void, receptionist
                FROM transactions WHERE date BETWEEN ? AND ? ORDER BY date ASC, id ASC""", (s_date, e_date)).fetchall()
            conn.close()
            write_excel_report(rows, file_name, f"{HOSPITAL_NAME} — LEDGER REPORT ({s_date} to {e_date})", include_date=True)
            return jsonify({"ok": True, "msg": f"Exported {os.path.basename(file_name)}"})
    except PermissionError:
        return jsonify({"ok": False, "msg": "Close the open Excel file first before exporting."})
    return jsonify({"ok": False, "msg": "Unknown export type."})


HTML_UI = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>MF Multispeciality Hospital</title>
<style>
  :root {
    --bg: #eaf5ef;
    --glass: rgba(255, 255, 255, 0.72);
    --glass-border: rgba(16, 185, 129, 0.28);
    --card: #ffffff;
    --card-alt: #f3faf6;
    --text: #0f172a;
    --h1: #064e3b;
    --sub: #475569;
    --border: #d1e3da;
    --inp-bg: #ffffff;
    --sidebar: #042f23;
    --emerald: #059669;
    --emerald-dark: #064e3b;
    --mint: #10b981;
    --shadow: 0 20px 50px rgba(6, 78, 59, 0.12);
    --spring: cubic-bezier(0.22, 1, 0.36, 1);
  }
  body.dark {
    --bg: #080d14;
    --glass: rgba(17, 25, 39, 0.74);
    --glass-border: rgba(52, 211, 153, 0.22);
    --card: #111827;
    --card-alt: #1a2436;
    --text: #f8fafc;
    --h1: #ecfdf5;
    --sub: #94a3b8;
    --border: #1f2d3d;
    --inp-bg: #0b111d;
    --sidebar: #031d16;
    --shadow: 0 24px 60px rgba(0, 0, 0, 0.55);
  }
  * { box-sizing: border-box; margin: 0; padding: 0; font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; }
  body { background: var(--bg); color: var(--text); height: 100vh; overflow: hidden; transition: background 0.45s var(--spring), color 0.35s ease; }

  #toast {
    position: fixed; top: -70px; left: 50%; transform: translateX(-50%);
    background: #064e3b; color: #fff; border: 1px solid #34d399;
    padding: 11px 24px; border-radius: 999px; font-weight: 600; font-size: 13px;
    box-shadow: 0 12px 30px rgba(0,0,0,0.22); z-index: 9999;
    transition: top 0.45s var(--spring), background 0.3s ease;
  }
  #toast.show { top: 20px; }
  #toast.error { background: #991b1b; border-color: #f87171; }
  #toast.warn { background: #9a3412; border-color: #fb923c; }

  #update-banner {
    display: none; position: fixed; bottom: 18px; right: 22px; z-index: 9990;
    background: #064e3b; color: #fff; border: 1px solid #34d399; border-radius: 16px;
    padding: 12px 16px; box-shadow: 0 16px 36px rgba(0,0,0,0.28); align-items: center; gap: 12px;
  }
  #update-banner.show { display: flex; }

  .screen { position: fixed; inset: 0; opacity: 0; pointer-events: none; transform: scale(0.985); transition: opacity 0.45s var(--spring), transform 0.5s var(--spring); }
  .screen.active { opacity: 1; pointer-events: auto; transform: scale(1); }

  #login-screen { display: flex; align-items: center; justify-content: center; overflow: hidden; }
  .orb { position: absolute; border-radius: 50%; filter: blur(45px); animation: floatOrb 9s ease-in-out infinite alternate; pointer-events: none; }
  .orb-1 { width: 320px; height: 320px; background: radial-gradient(circle, rgba(16,185,129,0.52), rgba(5,150,105,0.05)); top: 14%; left: 22%; }
  .orb-2 { width: 380px; height: 380px; background: radial-gradient(circle, rgba(5,150,105,0.45), rgba(6,78,59,0.05)); bottom: 10%; right: 20%; animation-delay: -3s; }
  .orb-3 { width: 130px; height: 130px; background: radial-gradient(circle, rgba(52,211,153,0.6), transparent); top: 20%; right: 28%; animation-delay: -5s; }
  @keyframes floatOrb { 0% { transform: translate(0, 0) scale(1); } 100% { transform: translate(22px, -26px) scale(1.08); } }

  .theme-pill-top {
    position: fixed; top: 20px; right: 24px; z-index: 50;
    background: var(--glass); backdrop-filter: blur(16px); border: 1px solid var(--glass-border);
    padding: 8px 16px; border-radius: 999px; cursor: pointer; font-size: 12px; font-weight: 700; color: var(--h1);
  }
  .glass-card {
    position: relative; width: 420px; max-width: 92vw; min-height: 520px; padding: 38px 34px;
    background: var(--glass); backdrop-filter: blur(26px); -webkit-backdrop-filter: blur(26px);
    border: 1.5px solid var(--glass-border); border-radius: 30px; box-shadow: var(--shadow);
    display: flex; flex-direction: column; align-items: center;
  }
  .logo-badge {
    width: 68px; height: 68px; border-radius: 20px; background: linear-gradient(135deg, #065f46, #10b981);
    display: flex; align-items: center; justify-content: center; box-shadow: 0 12px 24px rgba(5,150,105,0.3);
    margin-bottom: 16px;
  }
  .logo-badge img { width: 48px; height: 48px; border-radius: 12px; object-fit: contain; }
  .login-title { font-size: 26px; font-weight: 800; color: var(--h1); letter-spacing: -0.4px; }
  .login-sub { font-size: 12px; font-weight: 600; color: var(--sub); margin: 4px 0 26px; text-align: center; }

  .float-group { position: relative; width: 100%; margin-bottom: 14px; }
  .float-group input {
    width: 100%; height: 54px; padding: 18px 42px 6px 16px;
    background: var(--inp-bg); border: 1.5px solid var(--border); border-radius: 15px;
    font-size: 14px; font-weight: 600; color: var(--text); outline: none;
    transition: border-color 0.3s ease, box-shadow 0.3s ease;
  }
  .float-group input:focus { border-color: #10b981; box-shadow: 0 0 0 4px rgba(16,185,129,0.16); }
  .float-group label {
    position: absolute; left: 16px; top: 50%; transform: translateY(-50%);
    font-size: 13px; font-weight: 600; color: var(--sub); pointer-events: none;
    transition: all 0.26s var(--spring);
  }
  .float-group input:focus + label,
  .float-group input:not(:placeholder-shown) + label {
    top: 13px; font-size: 10px; font-weight: 700; color: #059669;
  }
  .eye-btn { position: absolute; right: 12px; top: 50%; transform: translateY(-50%); background: none; border: none; cursor: pointer; font-size: 16px; color: var(--sub); }

  .strength-meter { display: flex; gap: 5px; width: 100%; margin: -4px 0 18px; }
  .strength-seg { flex: 1; height: 4px; border-radius: 4px; background: var(--border); transition: background 0.35s var(--spring), transform 0.3s var(--spring); }
  .strength-seg.active { background: #10b981; transform: scaleY(1.25); }

  .btn-primary-pill {
    width: 100%; height: 50px; border: none; border-radius: 25px;
    background: linear-gradient(135deg, #064e3b, #059669); color: #fff;
    font-size: 15px; font-weight: 700; cursor: pointer;
    box-shadow: 0 12px 24px rgba(6,78,59,0.28);
    transition: transform 0.28s var(--spring), filter 0.25s ease;
  }
  .btn-primary-pill:hover { transform: translateY(-2px); filter: brightness(1.06); }
  .login-divider { display: flex; align-items: center; width: 100%; margin: 18px 0 14px; color: var(--sub); font-size: 11px; font-weight: 600; }
  .login-divider::before, .login-divider::after { content: ""; flex: 1; height: 1px; background: var(--border); }
  .login-divider span { padding: 0 10px; }
  .login-footer-pills { display: flex; gap: 10px; width: 100%; }
  .pill-secondary { flex: 1; height: 38px; border-radius: 12px; border: 1px solid var(--border); background: var(--inp-bg); color: var(--h1); font-size: 12px; font-weight: 700; cursor: pointer; }

  #login-success-state { display: none; flex-direction: column; align-items: center; justify-content: center; text-align: center; height: 420px; animation: popIn 0.5s var(--spring) forwards; }
  @keyframes popIn { 0% { opacity: 0; transform: scale(0.8); } 100% { opacity: 1; transform: scale(1); } }
  .check-circle { width: 78px; height: 78px; border-radius: 50%; background: linear-gradient(135deg, #059669, #34d399); color: #fff; font-size: 36px; font-weight: 900; display: flex; align-items: center; justify-content: center; margin-bottom: 18px; }

  #admin-screen { display: flex; }
  .sidebar { width: 245px; background: var(--sidebar); color: #fff; display: flex; flex-direction: column; padding: 22px 14px; flex-shrink: 0; }
  .sb-brand { display: flex; align-items: center; gap: 12px; padding: 4px 10px 22px; border-bottom: 1px solid rgba(255,255,255,0.08); margin-bottom: 16px; }
  .sb-brand img { width: 38px; height: 38px; border-radius: 10px; background: #fff; padding: 2px; }
  .sb-brand h2 { font-size: 14px; font-weight: 800; }
  .sb-brand p { font-size: 11px; color: #6ee7b7; }
  .sb-label { font-size: 10px; font-weight: 800; color: #6ee7b7; letter-spacing: 1px; padding: 6px 12px; }
  .nav-btn { display: flex; align-items: center; gap: 10px; width: 100%; padding: 11px 14px; margin-bottom: 4px; border: none; border-radius: 12px; background: transparent; color: #d1fae5; font-size: 13px; font-weight: 600; cursor: pointer; text-align: left; transition: all 0.28s var(--spring); }
  .nav-btn:hover { background: rgba(16,185,129,0.16); color: #fff; transform: translateX(4px); }
  .nav-btn.active { background: #059669; color: #fff; font-weight: 700; }
  .sb-desk-btn { margin-top: 14px; padding: 12px 14px; border: none; border-radius: 12px; background: linear-gradient(135deg, #10b981, #059669); color: #fff; font-size: 13px; font-weight: 700; cursor: pointer; text-align: left; }
  .sb-bottom { margin-top: auto; display: flex; flex-direction: column; gap: 8px; }
  .sb-util-btn { padding: 10px 14px; border-radius: 10px; border: 1px solid rgba(255,255,255,0.12); background: rgba(255,255,255,0.05); color: #d1fae5; font-size: 12px; font-weight: 700; cursor: pointer; text-align: left; }
  .sb-logout { background: #7f1d1d; border-color: #991b1b; color: #fff; }

  .admin-content { flex: 1; padding: 22px 28px; overflow-y: auto; display: flex; flex-direction: column; gap: 16px; }
  .admin-topbar { display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; }
  .admin-topbar h1 { font-size: 24px; font-weight: 800; color: var(--h1); }
  .admin-topbar span { font-size: 12px; font-weight: 700; color: var(--sub); }

  .filter-strip { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; background: var(--card); border: 1px solid var(--border); border-radius: 16px; padding: 10px 16px; }
  .filter-strip label { font-size: 12px; font-weight: 700; color: var(--h1); }
  .filter-strip input[type="date"] { height: 34px; padding: 0 10px; border-radius: 9px; border: 1px solid var(--border); background: var(--inp-bg); color: var(--text); font-size: 12px; font-weight: 600; }
  .btn-sm { height: 34px; padding: 0 12px; border-radius: 9px; border: 1px solid var(--border); background: var(--card-alt); color: var(--text); font-size: 12px; font-weight: 700; cursor: pointer; }
  .btn-sm.emerald { background: #059669; border-color: #059669; color: #fff; }
  .btn-sm.forest { background: #064e3b; border-color: #064e3b; color: #fff; }

  .bento-top { display: grid; grid-template-columns: 1.55fr 1fr; gap: 16px; }
  .hero-banner { background: linear-gradient(135deg, #064e3b 0%, #047857 100%); border-radius: 22px; padding: 24px 28px; color: #fff; display: flex; align-items: center; justify-content: space-between; box-shadow: 0 16px 36px rgba(6,78,59,0.22); }
  .hero-banner h2 { font-size: 21px; font-weight: 800; line-height: 1.25; margin-bottom: 8px; }
  .hero-banner p { font-size: 12.5px; color: #a7f3d0; margin-bottom: 18px; }
  .hero-actions { display: flex; gap: 10px; }
  .hero-btn-white { padding: 9px 18px; border-radius: 999px; border: none; background: #fff; color: #064e3b; font-size: 12px; font-weight: 800; cursor: pointer; }
  .hero-btn-glass { padding: 9px 18px; border-radius: 999px; border: 1px solid rgba(255,255,255,0.3); background: rgba(255,255,255,0.12); color: #fff; font-size: 12px; font-weight: 700; cursor: pointer; }

  .ring-box { position: relative; width: 122px; height: 122px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
  .ring-box svg { transform: rotate(-90deg); width: 122px; height: 122px; }
  .ring-bg { fill: none; stroke: rgba(255,255,255,0.16); stroke-width: 11; }
  .ring-fg { fill: none; stroke: #34d399; stroke-width: 11; stroke-linecap: round; stroke-dasharray: 314; stroke-dashoffset: 314; transition: stroke-dashoffset 1s var(--spring); }
  .ring-text { position: absolute; text-align: center; }
  .ring-text strong { display: block; font-size: 20px; font-weight: 800; }
  .ring-text span { font-size: 10px; color: #a7f3d0; font-weight: 700; }

  .cal-card { background: var(--card); border: 1px solid var(--border); border-radius: 22px; padding: 18px 20px; }
  .cal-head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
  .cal-head strong { font-size: 22px; color: var(--h1); }
  .cal-head span { font-size: 13px; font-weight: 700; color: var(--sub); }
  .cal-badge { background: #d1fae5; color: #065f46; padding: 3px 10px; border-radius: 999px; font-size: 11px; font-weight: 800; }
  .cal-grid { display: grid; grid-template-columns: repeat(7, 1fr); gap: 3px; text-align: center; font-size: 11px; }
  .cal-day-lbl { font-weight: 800; color: var(--sub); padding-bottom: 4px; }
  .cal-cell { padding: 4px 0; border-radius: 7px; font-weight: 600; color: var(--text); }
  .cal-cell.today { background: #059669; color: #fff; font-weight: 800; }

  .bento-kpis { display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; }
  .kpi-card { background: var(--card); border: 1px solid var(--border); border-radius: 20px; padding: 18px 20px; transition: transform 0.3s var(--spring); }
  .kpi-card:hover { transform: translateY(-4px); }
  .kpi-card.highlight { background: linear-gradient(135deg, #064e3b, #065f46); border: none; color: #fff; }
  .kpi-card .k-title { font-size: 12px; font-weight: 700; color: var(--sub); }
  .kpi-card.highlight .k-title { color: #a7f3d0; }
  .kpi-card .k-val { font-size: 25px; font-weight: 800; color: var(--h1); margin: 6px 0 4px; }
  .kpi-card.highlight .k-val { color: #fff; }
  .kpi-card .k-sub { font-size: 11px; font-weight: 700; color: var(--emerald); }
  .kpi-card.highlight .k-sub { color: #6ee7b7; }

  .bento-split { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
  .panel-card { background: var(--card); border: 1px solid var(--border); border-radius: 20px; padding: 18px 20px; }
  .panel-card h3 { font-size: 15px; font-weight: 800; color: var(--h1); margin-bottom: 12px; }
  .list-row { display: flex; justify-content: space-between; align-items: center; background: var(--card-alt); padding: 11px 14px; border-radius: 12px; margin-bottom: 8px; font-size: 13px; font-weight: 700; }
  .list-row span.val { color: var(--emerald); }

  .bar-chart { display: flex; align-items: flex-end; gap: 14px; height: 210px; padding: 18px 10px 6px; }
  .bar-col { flex: 1; display: flex; flex-direction: column; align-items: center; height: 100%; justify-content: flex-end; }
  .bar-fill { width: 36px; border-radius: 10px 10px 6px 6px; background: linear-gradient(180deg, #10b981, #059669); transition: height 0.8s var(--spring); min-height: 8px; }
  .bar-val { font-size: 11px; font-weight: 800; color: var(--h1); margin-bottom: 6px; }
  .bar-lbl { font-size: 11px; font-weight: 700; color: var(--sub); margin-top: 6px; }

  .donut-wrap { display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 10px; }
  .donut-ring { width: 164px; height: 164px; border-radius: 50%; display: flex; align-items: center; justify-content: center; position: relative; }
  .donut-hole { width: 106px; height: 106px; border-radius: 50%; background: var(--card); display: flex; flex-direction: column; align-items: center; justify-content: center; text-align: center; }

  .subpage { display: none; flex-direction: column; gap: 16px; }
  .subpage.active { display: flex; }

  @media (max-width: 960px) {
    #admin-screen { flex-direction: column; overflow-y: auto; }
    .sidebar { width: 100%; flex-direction: row; flex-wrap: wrap; padding: 10px; gap: 6px; }
    .sb-brand, .sb-label, .sb-bottom { display: none; }
    .nav-btn, .sb-desk-btn { width: auto; margin: 0; padding: 8px 12px; font-size: 12px; }
    .bento-top, .bento-split { grid-template-columns: 1fr; }
    .bento-kpis { grid-template-columns: repeat(2, 1fr); }
  }

  #reception-screen { display: flex; flex-direction: column; }
  .rec-header { height: 64px; background: #064e3b; color: #fff; padding: 0 20px; display: flex; align-items: center; justify-content: space-between; flex-shrink: 0; }
  .rec-brand { display: flex; align-items: center; gap: 12px; }
  .rec-brand img { width: 40px; height: 40px; border-radius: 10px; background: #fff; padding: 2px; }
  .rec-pills { display: flex; align-items: center; gap: 8px; }
  .stat-pill { padding: 6px 12px; border-radius: 9px; font-size: 12px; font-weight: 800; background: #065f46; color: #d1fae5; }
  .stat-pill.qr { background: #1e3a8a; color: #bfdbfe; }
  .stat-pill.due { background: #7c2d12; color: #fed7aa; }

  .rec-workspace { flex: 1; display: grid; grid-template-columns: 560px 1fr; gap: 14px; padding: 14px; overflow: hidden; }
  .rec-left { background: var(--card); border: 1px solid var(--border); border-radius: 16px; display: flex; flex-direction: column; overflow: hidden; }
  .rec-form-scroll { flex: 1; overflow-y: auto; padding: 14px 16px; }
  .sec-hdr { font-size: 12px; font-weight: 800; color: var(--h1); margin: 12px 0 6px; display: flex; justify-content: space-between; align-items: center; }
  .sec-hdr:first-child { margin-top: 0; }
  .row-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; margin-bottom: 8px; }
  .row-3 { display: grid; grid-template-columns: 75px 110px 1fr; gap: 8px; margin-bottom: 8px; }
  .field label { display: block; font-size: 10.5px; font-weight: 700; color: var(--sub); margin-bottom: 3px; }
  .field input, .field select { width: 100%; height: 36px; padding: 0 10px; border-radius: 9px; border: 1px solid var(--border); background: var(--inp-bg); color: var(--text); font-size: 13px; font-weight: 600; outline: none; }
  .field input[readonly] { background: var(--card-alt); font-weight: 800; color: var(--h1); }

  .ipd-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; margin-bottom: 8px; }
  .ipd-btn { height: 38px; border-radius: 9px; border: 1px solid var(--border); background: var(--card-alt); color: var(--text); font-size: 11px; font-weight: 700; cursor: pointer; }
  .ipd-btn.active { background: #059669; border-color: #059669; color: #fff; }

  .rec-footer { padding: 12px 16px; border-top: 1px solid var(--border); background: var(--card-alt); }
  .net-banner { display: flex; justify-content: space-between; align-items: center; background: var(--card); border: 1px solid var(--border); border-radius: 10px; padding: 10px 14px; margin: 8px 0; }
  .save-btns { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; }
  .save-btn { height: 44px; border: none; border-radius: 10px; color: #fff; font-size: 12px; font-weight: 800; cursor: pointer; }

  .rec-right { background: var(--card); border: 1px solid var(--border); border-radius: 16px; display: flex; flex-direction: column; padding: 14px 16px; overflow: hidden; }
  .ratio-track { height: 8px; border-radius: 999px; background: #2563eb; overflow: hidden; margin: 6px 0 12px; }
  .ratio-fill { height: 100%; background: #10b981; width: 100%; transition: width 0.5s var(--spring); }
  .table-wrap { flex: 1; overflow-y: auto; border: 1px solid var(--border); border-radius: 10px; }
  table.ledger { width: 100%; border-collapse: collapse; font-size: 12.5px; }
  table.ledger th { position: sticky; top: 0; background: #ecfdf5; color: #064e3b; text-align: left; padding: 10px 10px; font-size: 11px; font-weight: 800; }
  body.dark table.ledger th { background: #1e293b; color: #34d399; }
  table.ledger td { padding: 9px 10px; border-bottom: 1px solid var(--border); cursor: pointer; }
  table.ledger tr:hover td { background: rgba(16,185,129,0.08); }
  table.ledger tr.selected td { background: #d1fae5; color: #064e3b; font-weight: 700; }
  body.dark table.ledger tr.selected td { background: #065f46; color: #fff; }
  table.ledger tr.void td { background: #fee2e2; color: #991b1b; text-decoration: line-through; }
  .rec-actions { display: flex; justify-content: space-between; align-items: center; padding-top: 12px; }
</style>
</head>
<body>
<div id="toast"></div>

<div id="update-banner">
  <div>
    <strong id="update-title">Update Available</strong>
    <div id="update-sub" style="font-size:11px; color:#a7f3d0;"></div>
  </div>
  <button class="btn-sm emerald" id="btn-install-update" onclick="installUpdate()">Download & Restart</button>
  <button class="btn-sm" onclick="dismissUpdate()">Later</button>
</div>

<div id="login-screen" class="screen active">
  <div class="orb orb-1"></div>
  <div class="orb orb-2"></div>
  <div class="orb orb-3"></div>
  <button class="theme-pill-top" onclick="toggleTheme()">🌙 Toggle Theme</button>

  <div class="glass-card">
    <div id="login-form-box" style="width:100%; display:flex; flex-direction:column; align-items:center;">
      <div class="logo-badge"><img src="data:image/png;base64,__LOGO_B64__" alt="Logo"></div>
      <div class="login-title" id="auth-heading">Welcome back</div>
      <div class="login-sub" id="auth-sub">MF MULTISPECIALITY HOSPITAL • v__APP_VERSION__</div>

      <div class="float-group">
        <input type="text" id="auth-user" placeholder=" " autocomplete="off" onkeydown="if(event.key==='Enter') submitAuth()">
        <label>Username</label>
      </div>

      <div class="float-group">
        <input type="password" id="auth-pwd" placeholder=" " oninput="updateStrength(this.value)" onkeydown="if(event.key==='Enter') submitAuth()">
        <label>Password</label>
        <button type="button" class="eye-btn" onclick="toggleEye()">👁</button>
      </div>

      <div class="strength-meter" id="strength-meter"></div>

      <button class="btn-primary-pill" id="auth-submit-btn" onclick="submitAuth()">Sign in</button>

      <div class="login-divider" id="auth-divider"><span>or quick access</span></div>
      <div class="login-footer-pills" id="auth-footer-pills">
        <button class="pill-secondary" id="mode-switch-btn" onclick="toggleAuthMode()">+ New Staff Profile</button>
        <button class="pill-secondary" onclick="checkUpdate(true)">⟳ Check Update</button>
      </div>
    </div>

    <div id="login-success-state">
      <div class="check-circle">✓</div>
      <div class="login-title" id="welcome-user-lbl">Hi Admin</div>
      <div class="login-sub" id="welcome-role-lbl">Loading your dashboard...</div>
    </div>
  </div>
</div>

<div id="admin-screen" class="screen">
  <aside class="sidebar">
    <div class="sb-brand">
      <img src="data:image/png;base64,__LOGO_B64__" alt="Logo">
      <div><h2>MF HOSPITAL</h2><p>Admin • v__APP_VERSION__</p></div>
    </div>
    <div class="sb-label">MENU</div>
    <button class="nav-btn active" id="nav-overview" onclick="switchAdminTab('overview')">🏠 &nbsp;Overview</button>
    <button class="nav-btn" id="nav-analytics" onclick="switchAdminTab('analytics')">📊 &nbsp;Analytics & Charts</button>
    <button class="nav-btn" id="nav-ledger" onclick="switchAdminTab('ledger')">📋 &nbsp;Live Shift Ledger</button>
    <button class="nav-btn" id="nav-rates" onclick="switchAdminTab('rates')">💰 &nbsp;Service Tariffs</button>
    <button class="nav-btn" id="nav-staff" onclick="switchAdminTab('staff')">👥 &nbsp;Receptionists</button>
    <button class="nav-btn" id="nav-doctors" onclick="switchAdminTab('doctors')">🩺 &nbsp;Consultant Doctors</button>

    <button class="sb-desk-btn" onclick="openReception()">🖥️ &nbsp;Open Reception Desk ➔</button>

    <div class="sb-bottom">
      <button class="sb-util-btn" onclick="checkUpdate(true)">⟳ &nbsp;Check for Updates</button>
      <button class="sb-util-btn" onclick="toggleTheme()">🌙 &nbsp;Switch Dark / Light</button>
      <button class="sb-util-btn sb-logout" onclick="logout()">🚪 &nbsp;Log Out</button>
    </div>
  </aside>

  <main class="admin-content">
    <div class="admin-topbar">
      <h1 id="admin-greeting">Good morning, Admin</h1>
      <span id="admin-date-lbl"></span>
    </div>

    <div class="filter-strip" id="admin-filter-bar">
      <label>📅 From:</label>
      <input type="date" id="adm-start">
      <label>To:</label>
      <input type="date" id="adm-end">
      <button class="btn-sm emerald" onclick="loadAdminData()">Apply Filter</button>
      <button class="btn-sm" onclick="setPreset('today')">Today</button>
      <button class="btn-sm" onclick="setPreset('7days')">Last 7 Days</button>
      <button class="btn-sm" onclick="setPreset('month')">This Month</button>
      <div style="margin-left:auto; display:flex; gap:8px;">
        <button class="btn-sm emerald" onclick="exportExcel('filtered')">📥 Export Filtered Excel</button>
        <button class="btn-sm forest" onclick="exportExcel('monthly')">📥 Export Monthly Excel</button>
      </div>
    </div>

    <div id="tab-overview" class="subpage active">
      <div class="bento-top">
        <div class="hero-banner">
          <div>
            <h2>Strong shift ahead for<br>MF Multispeciality Hospital</h2>
            <p id="hero-sub">Loading shift metrics...</p>
            <div class="hero-actions">
              <button class="hero-btn-white" onclick="switchAdminTab('analytics')">View Analytics ➔</button>
              <button class="hero-btn-glass" onclick="switchAdminTab('ledger')">Inspect Bills</button>
            </div>
          </div>
          <div class="ring-box">
            <svg viewBox="0 0 120 120">
              <circle class="ring-bg" cx="60" cy="60" r="50"></circle>
              <circle class="ring-fg" id="hero-ring-fg" cx="60" cy="60" r="50"></circle>
            </svg>
            <div class="ring-text"><strong id="hero-ring-pct">100%</strong><span>Collected</span></div>
          </div>
        </div>

        <div class="cal-card">
          <div class="cal-head">
            <div><strong id="cal-day">14</strong> <span id="cal-month">December 2026</span></div>
            <span class="cal-badge" id="cal-bills">0 Bills</span>
          </div>
          <div class="cal-grid" id="cal-grid"></div>
        </div>
      </div>

      <div class="bento-kpis">
        <div class="kpi-card">
          <div class="k-title">Active Patients</div>
          <div class="k-val" id="kpi-pts">0</div>
          <div class="k-sub" id="kpi-pts-sub">Selected window</div>
        </div>
        <div class="kpi-card">
          <div class="k-title">Hospital Revenue</div>
          <div class="k-val" id="kpi-hosp">₹0</div>
          <div class="k-sub">Net Clinic Share</div>
        </div>
        <div class="kpi-card highlight">
          <div class="k-title">Total Collected</div>
          <div class="k-val" id="kpi-paid">₹0</div>
          <div class="k-sub" id="kpi-split">Cash ₹0 • QR ₹0</div>
        </div>
        <div class="kpi-card">
          <div class="k-title">Balance Due</div>
          <div class="k-val" id="kpi-due">₹0</div>
          <div class="k-sub" id="kpi-doc">Consultant Fees: ₹0</div>
        </div>
      </div>

      <div class="bento-split">
        <div class="panel-card">
          <h3>🩺 Consultant Doctor Revenue Breakdown</h3>
          <div id="doc-breakdown-list"></div>
        </div>
        <div class="panel-card">
          <h3>🏥 Department & Collection Breakdown</h3>
          <div id="dept-breakdown-list"></div>
        </div>
      </div>
    </div>

    <div id="tab-analytics" class="subpage">
      <div class="bento-split">
        <div class="panel-card">
          <h3>📈 Recent Daily Collections (₹)</h3>
          <div class="bar-chart" id="bar-chart-box"></div>
        </div>
        <div class="panel-card">
          <h3>🍩 Share of Revenue (Hospital vs Consultants)</h3>
          <div class="donut-wrap">
            <div class="donut-ring" id="donut-ring">
              <div class="donut-hole"><strong id="donut-total" style="font-size:18px; color:var(--h1);">₹0</strong><span style="font-size:10px; color:var(--sub);">Total Billed</span></div>
            </div>
            <div style="margin-top:16px; font-size:13px; font-weight:700;">
              <div style="color:#059669; margin-bottom:4px;" id="leg-hosp">● Hospital Revenue: ₹0</div>
              <div style="color:#10b981;" id="leg-doc">● Consultant Fees: ₹0</div>
            </div>
          </div>
        </div>
      </div>
    </div>

    <div id="tab-ledger" class="subpage">
      <div class="panel-card">
        <h3>📋 Patient Transactions in Selected Range</h3>
        <div class="table-wrap" style="max-height:460px;">
          <table class="ledger">
            <thead><tr><th>REC NO</th><th>DATE & TIME</th><th>PATIENT</th><th>DOCTOR</th><th>SERVICES</th><th>PAID</th><th>DUE</th><th>RECP</th><th>ACTION</th></tr></thead>
            <tbody id="admin-ledger-tbody"></tbody>
          </table>
        </div>
      </div>
    </div>

    <div id="tab-rates" class="subpage">
      <div class="panel-card">
        <h3>💰 Standard Consultation & Casualty Tariffs (₹)</h3>
        <div id="rates-editor-list"></div>
        <button class="btn-primary-pill" style="width:240px; margin-top:14px;" onclick="saveRates()">💾 Save Global Tariffs</button>
      </div>
    </div>

    <div id="tab-staff" class="subpage">
      <div class="panel-card">
        <h3>👥 Manage Receptionist Accounts</h3>
        <div style="display:flex; gap:10px; margin-bottom:16px; flex-wrap:wrap;">
          <input type="text" id="new-staff-u" placeholder="Receptionist Username" style="height:38px; padding:0 12px; border-radius:10px; border:1px solid var(--border); background:var(--inp-bg); color:var(--text);">
          <input type="text" id="new-staff-p" placeholder="Password" style="height:38px; padding:0 12px; border-radius:10px; border:1px solid var(--border); background:var(--inp-bg); color:var(--text);">
          <button class="btn-sm emerald" style="height:38px;" onclick="addStaff()">+ Add Receptionist</button>
        </div>
        <div id="staff-list-box"></div>
      </div>
    </div>

    <div id="tab-doctors" class="subpage">
      <div class="panel-card">
        <h3>🩺 Manage Consultant Doctors</h3>
        <div style="display:flex; gap:10px; margin-bottom:16px; flex-wrap:wrap;">
          <input type="text" id="new-doc-name" placeholder="Doctor Name (e.g., Dr Ikhlas)" style="width:260px; height:38px; padding:0 12px; border-radius:10px; border:1px solid var(--border); background:var(--inp-bg); color:var(--text);">
          <button class="btn-sm emerald" style="height:38px;" onclick="addDoctor()">+ Add Consultant Doctor</button>
        </div>
        <div id="doc-list-box"></div>
      </div>
    </div>
  </main>
</div>

<div id="reception-screen" class="screen">
  <header class="rec-header">
    <div class="rec-brand">
      <img src="data:image/png;base64,__LOGO_B64__" alt="Logo">
      <div>
        <div style="font-size:15px; font-weight:800;">MF MULTISPECIALITY HOSPITAL</div>
        <div style="font-size:11px; color:#6ee7b7; font-weight:700;" id="live-clock">● LIVE SHIFT</div>
      </div>
    </div>
    <div class="rec-pills">
      <span style="font-size:12px; font-weight:800; color:#a7f3d0; margin-right:6px;" id="rec-user-badge">👤 STAFF</span>
      <span class="stat-pill" id="pill-pts">Patients: 0</span>
      <span class="stat-pill" id="pill-cash">Cash: ₹0</span>
      <span class="stat-pill qr" id="pill-qr">QR: ₹0</span>
      <span class="stat-pill due" id="pill-due">Due: ₹0</span>
      <button class="btn-sm" style="margin-left:8px;" onclick="toggleTheme()">🌙 Theme</button>
      <button class="btn-sm" style="background:#ef4444; border-color:#ef4444; color:#fff;" onclick="logout()">Log Out</button>
    </div>
  </header>

  <div class="rec-workspace">
    <div class="rec-left">
      <div class="rec-form-scroll">
        <div class="sec-hdr">
          <span>1. PATIENT DETAILS</span>
          <div>
            <label style="font-size:11px; margin-right:8px;"><input type="checkbox" id="chk-backfill"> LATE / BACKFILL</label>
            <button class="btn-sm" style="height:26px; font-size:11px;" onclick="fillEmergency()">⚡ Emergency</button>
          </div>
        </div>
        <div class="row-2">
          <div class="field"><label>Phone (10 Digits) <span id="ret-badge" style="color:#10b981;"></span></label><input type="text" id="inp-phone" placeholder="9876543210" oninput="lookupPhone()"></div>
          <div class="field"><label>Patient Full Name</label><input type="text" id="inp-name" placeholder="Enter patient name"></div>
        </div>
        <div class="row-3">
          <div class="field"><label>Age</label><input type="text" id="inp-age" placeholder="Yrs"></div>
          <div class="field"><label>Gender</label><select id="sel-gender"><option>Male</option><option>Female</option><option>Other</option></select></div>
          <div class="field"><label>Address</label><input type="text" id="inp-address" placeholder="City / Area"></div>
        </div>

        <div class="sec-hdr"><span>2. DOCTOR & SERVICES SELECTION</span></div>
        <div class="row-2">
          <div class="field"><label>Select Consultant Doctor</label><select id="sel-doc" onchange="onDocChange()"></select></div>
          <div class="field"><label>Consultant Charges (₹)</label><input type="number" id="inp-doc-charge" value="0" oninput="recalc()"></div>
        </div>

        <div class="row-2">
          <div class="field">
            <label>Add Casualty Procedure</label>
            <div style="display:flex; gap:4px;">
              <select id="sel-cas"><option>Sutures</option><option>Dressing</option><option>ECG</option><option>GRBS</option><option>Nebulizer</option><option>IM</option></select>
              <button class="btn-sm" onclick="addCasualty()">+Add</button>
              <button class="btn-sm" style="color:#dc2626;" onclick="clearCasualty()">Clear</button>
            </div>
          </div>
          <div class="field"><label>Casualty Amount (₹)</label><input type="number" id="inp-cas-charge" value="0" oninput="recalc()"></div>
        </div>
        <div id="cas-list-lbl" style="font-size:11px; font-weight:700; color:#059669; margin-bottom:8px;">Selected Procedures: None</div>

        <div class="field"><label>IPD Events (Single Select)</label></div>
        <div class="ipd-grid">
          <button class="ipd-btn" id="ipd-Admitted" onclick="toggleIPD('Admitted')">Admitted (Deposit)</button>
          <button class="ipd-btn" id="ipd-Surgeries" onclick="toggleIPD('Surgeries')">Surgeries (Package)</button>
          <button class="ipd-btn" id="ipd-Discharge" onclick="toggleIPD('Discharge')">Discharge (Settlement)</button>
        </div>
        <div class="row-2">
          <div class="field"><label>Discharge Charges (₹)</label><input type="number" id="inp-discharge" value="0" oninput="recalc()"></div>
          <div class="field"><label>Admission Charges (₹)</label><input type="number" id="inp-admission" value="0" oninput="recalc()"></div>
        </div>

        <div class="row-2">
          <div class="field"><label>Manual Daycare / Other Service</label><input type="text" id="inp-daycare" placeholder="e.g. Minor OT"></div>
          <div class="field"><label>Daycare Amount (₹)</label><input type="number" id="inp-daycare-amt" value="0" oninput="recalc()"></div>
        </div>

        <div class="sec-hdr"><span>3. FINANCIALS & BILLING</span></div>
        <div class="row-2">
          <div class="field"><label>Total Bill (₹)</label><input type="text" id="inp-total" value="0" readonly></div>
          <div class="field"><label>Hospital Revenue (₹)</label><input type="text" id="inp-hosp-rev" value="0" readonly></div>
        </div>
      </div>

      <div class="rec-footer">
        <div class="row-2" style="margin-bottom:4px;">
          <div class="field"><label>Cash Amount (₹)</label><input type="number" id="inp-cash" value="0" oninput="recalc()" style="border:2px solid #10b981;"></div>
          <div class="field"><label>QR / UPI Amount (₹)</label><input type="number" id="inp-qr" value="0" oninput="recalc()" style="border:2px solid #3b82f6;"></div>
        </div>
        <div class="net-banner">
          <strong style="font-size:15px; color:var(--h1);" id="lbl-net">TOTAL BILL: ₹0</strong>
          <strong style="font-size:13px; color:#ea580c;" id="lbl-due">Balance Due: ₹0</strong>
        </div>
        <div class="save-btns">
          <button class="save-btn" style="background:#10b981;" onclick="saveTx('Cash', true)">SAVE FULL CASH</button>
          <button class="save-btn" style="background:#2563eb;" onclick="saveTx('QR', true)">SAVE FULL QR</button>
          <button class="save-btn" style="background:#f59e0b;" onclick="saveTx('Split', false)">SAVE SPLIT</button>
        </div>
      </div>
    </div>

    <div class="rec-right">
      <div style="display:flex; justify-content:space-between; align-items:center;">
        <h3 style="font-size:14px; font-weight:800; color:var(--h1);">TODAY'S LIVE SHIFT LEDGER</h3>
        <input type="text" id="inp-search" placeholder="🔍 Filter by patient, phone..." oninput="loadLedger()" style="width:260px; height:34px; padding:0 12px; border-radius:9px; border:1px solid var(--border); background:var(--inp-bg); color:var(--text);">
      </div>
      <div style="font-size:11px; font-weight:700; color:var(--sub); margin-top:8px;" id="lbl-ratio">Collection Split: Total ₹0 | Cash 100% (₹0) | QR 0% (₹0)</div>
      <div class="ratio-track"><div class="ratio-fill" id="ratio-fill"></div></div>

      <div class="table-wrap">
        <table class="ledger">
          <thead><tr><th>REC NO</th><th>TIME</th><th>PATIENT</th><th>SERVICES</th><th>PAID</th><th>DUE</th><th>RECP</th></tr></thead>
          <tbody id="ledger-tbody"></tbody>
        </table>
      </div>

      <div class="rec-actions">
        <div style="display:flex; align-items:center; gap:8px;">
          <strong style="font-size:12px;" id="lbl-selected">Selected: None</strong>
          <button class="btn-sm" onclick="printBillById(STATE.selectedTxId)">🖨️ Print Bill</button>
          <button class="btn-sm" style="color:#dc2626;" onclick="voidTxById(STATE.selectedTxId)">✕ Void Entry</button>
        </div>
        <button class="btn-sm forest" onclick="exportExcel('daily')">📊 Export Excel Ledger</button>
      </div>
    </div>
  </div>
</div>

<script>
let STATE = {
  user: "", role: "", authMode: "login",
  rates: {}, doctors: [], casualties: [], activeIPD: null, selectedTxId: null, updateInfo: null
};

const meterEl = document.getElementById("strength-meter");
for (let i = 0; i < 14; i++) {
  const d = document.createElement("div");
  d.className = "strength-seg";
  meterEl.appendChild(d);
}

function toast(msg, kind="success") {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.className = "show " + (kind !== "success" ? kind : "");
  clearTimeout(window._toastT);
  window._toastT = setTimeout(() => t.className = "", 2600);
}

function toggleTheme() { document.body.classList.toggle("dark"); }

function showScreen(id) {
  document.querySelectorAll(".screen").forEach(s => s.classList.remove("active"));
  document.getElementById(id).classList.add("active");
}

function toggleEye() {
  const inp = document.getElementById("auth-pwd");
  inp.type = inp.type === "password" ? "text" : "password";
}

function updateStrength(val) {
  const segs = document.querySelectorAll(".strength-seg");
  segs.forEach((s, idx) => s.classList.toggle("active", idx < val.length));
}

function toggleAuthMode() {
  if (STATE.authMode === "login") {
    STATE.authMode = "register";
    document.getElementById("auth-heading").textContent = "Create Staff Profile";
    document.getElementById("auth-sub").textContent = "Role assigned: Receptionist Desk Access";
    document.getElementById("auth-submit-btn").textContent = "Create Profile";
    document.getElementById("mode-switch-btn").textContent = "← Back to Sign In";
  } else {
    STATE.authMode = "login";
    document.getElementById("auth-heading").textContent = "Welcome back";
    document.getElementById("auth-sub").textContent = "MF MULTISPECIALITY HOSPITAL • Billing Console";
    document.getElementById("auth-submit-btn").textContent = "Sign in";
    document.getElementById("mode-switch-btn").textContent = "+ New Staff Profile";
  }
}

async function checkUpdate(manual=false) {
  const res = await fetch("/api/check_update").then(r => r.json());
  if (res.available) {
    STATE.updateInfo = res;
    document.getElementById("update-title").textContent = `Update v${res.version} Available`;
    document.getElementById("update-sub").textContent = `Current: v${res.current} • Ready to install`;
    document.getElementById("update-banner").classList.add("show");
  } else if (manual) {
    toast(`You are on the latest version (v${res.current}).`, "info");
  }
}

function dismissUpdate() {
  document.getElementById("update-banner").classList.remove("show");
}

async function installUpdate() {
  if (!STATE.updateInfo || !STATE.updateInfo.url) return;
  const btn = document.getElementById("btn-install-update");
  btn.disabled = true;
  btn.textContent = "Updating...";
  const res = await fetch("/api/do_update", {
    method: "POST", headers: {"Content-Type": "application/json"},
    body: JSON.stringify({url: STATE.updateInfo.url})
  }).then(r => r.json());
  toast(res.msg, res.ok ? "success" : "error");
  if (!res.ok) { btn.disabled = false; btn.textContent = "Download & Restart"; }
}

async function boot() {
  const res = await fetch("/api/boot").then(r => r.json());
  STATE.rates = res.rates;
  STATE.doctors = res.doctors;
  document.getElementById("adm-start").value = res.today;
  document.getElementById("adm-end").value = res.today;

  if (res.first_run) {
    STATE.authMode = "setup";
    document.getElementById("auth-heading").textContent = "Initialize Admin";
    document.getElementById("auth-sub").textContent = "First-time Master Administrator Setup";
    document.getElementById("auth-submit-btn").textContent = "Initialize System ➔";
    document.getElementById("auth-divider").style.display = "none";
    document.getElementById("auth-footer-pills").style.display = "none";
  }
  populateDoctors();
  setTimeout(() => checkUpdate(false), 1200);
}

function populateDoctors() {
  const sel = document.getElementById("sel-doc");
  sel.innerHTML = '<option value="None">None</option>' + STATE.doctors.map(d => `<option value="${d}">${d}</option>`).join("");
}

async function submitAuth() {
  const username = document.getElementById("auth-user").value.trim();
  const password = document.getElementById("auth-pwd").value.trim();
  const url = STATE.authMode === "setup" ? "/api/setup" : (STATE.authMode === "register" ? "/api/register" : "/api/login");

  const res = await fetch(url, {
    method: "POST", headers: {"Content-Type": "application/json"},
    body: JSON.stringify({username, password})
  }).then(r => r.json());

  if (!res.ok) return toast(res.msg, "error");

  if (STATE.authMode === "register") {
    toast(res.msg, "success");
    toggleAuthMode();
    return;
  }

  STATE.user = res.user;
  STATE.role = res.role;

  document.getElementById("login-form-box").style.display = "none";
  document.getElementById("login-success-state").style.display = "flex";
  document.getElementById("welcome-user-lbl").textContent = "Hi " + STATE.user.charAt(0).toUpperCase() + STATE.user.slice(1);
  document.getElementById("welcome-role-lbl").textContent = `Signed in as ${STATE.role} • Preparing workspace...`;

  setTimeout(() => {
    document.getElementById("login-form-box").style.display = "flex";
    document.getElementById("login-success-state").style.display = "none";
    document.getElementById("auth-pwd").value = "";
    updateStrength("");
    if (STATE.role === "Admin") openAdmin();
    else openReception();
  }, 650);
}

function logout() {
  STATE.user = "";
  showScreen("login-screen");
}

function openAdmin() {
  const hr = new Date().getHours();
  const greet = hr < 12 ? "Good morning" : (hr < 17 ? "Good afternoon" : "Good evening");
  const uName = STATE.user.charAt(0).toUpperCase() + STATE.user.slice(1);
  document.getElementById("admin-greeting").textContent = `${greet}, ${uName}`;
  document.getElementById("admin-date-lbl").textContent = new Date().toLocaleDateString("en-IN", {weekday:"long", day:"numeric", month:"long", year:"numeric"});
  renderCalendar();
  showScreen("admin-screen");
  loadAdminData();
}

function switchAdminTab(tab) {
  document.querySelectorAll(".nav-btn").forEach(b => b.classList.remove("active"));
  document.getElementById("nav-" + tab).classList.add("active");
  document.querySelectorAll(".subpage").forEach(p => p.classList.remove("active"));
  document.getElementById("tab-" + tab).classList.add("active");
  document.getElementById("admin-filter-bar").style.display = (tab === "overview" || tab === "analytics" || tab === "ledger") ? "flex" : "none";
}

function renderCalendar() {
  const now = new Date();
  document.getElementById("cal-day").textContent = now.getDate();
  document.getElementById("cal-month").textContent = now.toLocaleDateString("en-US", {month:"long", year:"numeric"});
  const grid = document.getElementById("cal-grid");
  grid.innerHTML = ["M","T","W","T","F","S","S"].map(d => `<div class="cal-day-lbl">${d}</div>`).join("");

  const firstDay = (new Date(now.getFullYear(), now.getMonth(), 1).getDay() + 6) % 7;
  const daysInMonth = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
  for (let i = 0; i < firstDay; i++) grid.innerHTML += `<div></div>`;
  for (let d = 1; d <= daysInMonth; d++) {
    grid.innerHTML += `<div class="cal-cell ${d === now.getDate() ? 'today' : ''}">${d}</div>`;
  }
}

function setPreset(mode) {
  const now = new Date();
  const fmt = d => d.toISOString().slice(0, 10);
  const end = fmt(now);
  let start = end;
  if (mode === "7days") { const d = new Date(now); d.setDate(d.getDate() - 6); start = fmt(d); }
  if (mode === "month") { start = end.slice(0, 8) + "01"; }
  document.getElementById("adm-start").value = start;
  document.getElementById("adm-end").value = end;
  loadAdminData();
}

async function loadAdminData() {
  const s = document.getElementById("adm-start").value;
  const e = document.getElementById("adm-end").value;
  const data = await fetch(`/api/admin/data?start=${s}&end=${e}`).then(r => r.json());
  STATE.doctors = data.doctors;
  populateDoctors();

  const rg = data.range;
  document.getElementById("hero-sub").textContent = `Showing ${rg.pts} active patient bills (${s} → ${e}) • Total Billed: ₹${Math.round(rg.bill).toLocaleString()}`;
  document.getElementById("cal-bills").textContent = `${rg.pts} Bills`;

  const pct = rg.bill > 0 ? Math.min(100, Math.round((rg.paid / rg.bill) * 100)) : 100;
  document.getElementById("hero-ring-pct").textContent = pct + "%";
  document.getElementById("hero-ring-fg").style.strokeDashoffset = 314 - (314 * pct / 100);

  document.getElementById("kpi-pts").textContent = rg.pts;
  document.getElementById("kpi-hosp").textContent = "₹" + Math.round(rg.hosp).toLocaleString();
  document.getElementById("kpi-paid").textContent = "₹" + Math.round(rg.paid).toLocaleString();
  document.getElementById("kpi-split").textContent = `Cash ₹${Math.round(rg.cash).toLocaleString()} • QR ₹${Math.round(rg.qr).toLocaleString()}`;
  document.getElementById("kpi-due").textContent = "₹" + Math.round(rg.due).toLocaleString();
  document.getElementById("kpi-doc").textContent = `Consultant Fees: ₹${Math.round(rg.doc).toLocaleString()}`;

  document.getElementById("doc-breakdown-list").innerHTML = data.doc_stats.map(d =>
    `<div class="list-row"><span>🩺 ${d.name}</span><span class="val">Selected: ₹${Math.round(d.range_rev).toLocaleString()} (${d.range_pts} pts) | Month: ₹${Math.round(d.month_rev).toLocaleString()}</span></div>`
  ).join("");

  const dp = data.dept;
  document.getElementById("dept-breakdown-list").innerHTML = `
    <div class="list-row"><span>OPD Casualty & Daycare Procedures</span><span class="val">₹${Math.round(dp.casualty).toLocaleString()}</span></div>
    <div class="list-row"><span>IPD Admission Charges</span><span class="val">₹${Math.round(dp.admission).toLocaleString()}</span></div>
    <div class="list-row"><span>IPD Discharge Charges</span><span class="val">₹${Math.round(dp.discharge).toLocaleString()}</span></div>
    <div class="list-row"><span>Cash / QR Collection Split</span><span class="val">₹${Math.round(rg.cash).toLocaleString()} / ₹${Math.round(rg.qr).toLocaleString()}</span></div>
  `;

  document.getElementById("admin-ledger-tbody").innerHTML = data.range_txs.map(r => `
    <tr class="${r.is_void ? 'void' : ''}">
      <td>${r.rec_no}</td><td>${r.date} ${r.time}</td><td>${r.patient}</td><td>${r.doctor}</td><td>${r.service}</td><td>${r.paid}</td><td>${r.due}</td><td>${r.recp}</td>
      <td><button class="btn-sm" style="height:26px; font-size:11px;" onclick="printBillById(${r.id})">🖨️ Print</button></td>
    </tr>
  `).join("");

  const barBox = document.getElementById("bar-chart-box");
  if (!data.daily_trend.length) {
    barBox.innerHTML = `<div style="color:var(--sub); margin:auto;">No transactions recorded yet.</div>`;
  } else {
    const maxV = Math.max(...data.daily_trend.map(x => x.paid), 1);
    barBox.innerHTML = data.daily_trend.map(x => {
      const h = Math.max(12, Math.round(145 * (x.paid / maxV)));
      return `<div class="bar-col"><div class="bar-val">₹${Math.round(x.paid)}</div><div class="bar-fill" style="height:${h}px"></div><div class="bar-lbl">${x.date}</div></div>`;
    }).join("");
  }

  const totBilled = rg.hosp + rg.doc;
  const hospDeg = totBilled > 0 ? Math.round(360 * (rg.hosp / totBilled)) : 360;
  document.getElementById("donut-ring").style.background = `conic-gradient(#059669 0deg ${hospDeg}deg, #34d399 ${hospDeg}deg 360deg)`;
  document.getElementById("donut-total").textContent = "₹" + Math.round(totBilled).toLocaleString();
  document.getElementById("leg-hosp").textContent = `● Hospital Revenue: ₹${Math.round(rg.hosp).toLocaleString()}`;
  document.getElementById("leg-doc").textContent = `● Consultant Fees: ₹${Math.round(rg.doc).toLocaleString()}`;

  document.getElementById("rates-editor-list").innerHTML = data.rates.map(r =>
    `<div class="list-row"><span>${r.service} (${r.category})</span><input type="number" class="rate-inp" data-svc="${r.service}" value="${Math.round(r.price)}" style="width:120px; height:32px; padding:0 8px; border-radius:8px; border:1px solid var(--border); background:var(--inp-bg); color:var(--text);"></div>`
  ).join("");

  document.getElementById("staff-list-box").innerHTML = data.staff.map(s =>
    `<div class="list-row"><span>👤 ${s.username} &nbsp;|&nbsp; Password: ${s.password}</span><button class="btn-sm" style="color:#dc2626;" onclick="delStaff('${s.username}')">Remove</button></div>`
  ).join("");

  document.getElementById("doc-list-box").innerHTML = data.doctors.map(d =>
    `<div class="list-row"><span>🩺 ${d}</span><button class="btn-sm" style="color:#dc2626;" onclick="delDoctor('${d}')">Remove</button></div>`
  ).join("");
}

async function saveRates() {
  const rates = {};
  document.querySelectorAll(".rate-inp").forEach(i => rates[i.dataset.svc] = i.value);
  const res = await fetch("/api/admin/rates", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({rates})}).then(r => r.json());
  toast(res.msg);
  const b = await fetch("/api/boot").then(r => r.json());
  STATE.rates = b.rates;
}

async function addStaff() {
  const username = document.getElementById("new-staff-u").value;
  const password = document.getElementById("new-staff-p").value;
  const res = await fetch("/api/admin/staff", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({action:"add", username, password})}).then(r => r.json());
  toast(res.msg, res.ok ? "success" : "error");
  if (res.ok) { document.getElementById("new-staff-u").value = ""; document.getElementById("new-staff-p").value = ""; loadAdminData(); }
}
async function delStaff(username) {
  await fetch("/api/admin/staff", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({action:"delete", username})});
  loadAdminData();
}

async function addDoctor() {
  const name = document.getElementById("new-doc-name").value;
  const res = await fetch("/api/admin/doctors", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({action:"add", name})}).then(r => r.json());
  toast(res.msg, res.ok ? "success" : "error");
  if (res.ok) { document.getElementById("new-doc-name").value = ""; loadAdminData(); }
}
async function delDoctor(name) {
  await fetch("/api/admin/doctors", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({action:"delete", name})});
  loadAdminData();
}

function openReception() {
  document.getElementById("rec-user-badge").textContent = "👤 " + STATE.user.toUpperCase();
  showScreen("reception-screen");
  loadLedger();
}

setInterval(() => {
  const el = document.getElementById("live-clock");
  if (el) el.textContent = "● LIVE SHIFT   |   " + new Date().toLocaleString("en-IN", {day:"2-digit", month:"short", year:"numeric", hour:"2-digit", minute:"2-digit", second:"2-digit"});
}, 1000);

async function lookupPhone() {
  const phone = document.getElementById("inp-phone").value.trim();
  const badge = document.getElementById("ret-badge");
  if (phone.length === 10) {
    const res = await fetch(`/api/patient_lookup?phone=${phone}`).then(r => r.json());
    if (res.found) {
      if (!document.getElementById("inp-name").value) document.getElementById("inp-name").value = res.name;
      if (!document.getElementById("inp-age").value) document.getElementById("inp-age").value = res.age;
      document.getElementById("sel-gender").value = res.gender;
      if (!document.getElementById("inp-address").value) document.getElementById("inp-address").value = res.address;
      badge.textContent = "✓ Returning Patient";
      return;
    }
  }
  badge.textContent = "";
}

function fillEmergency() {
  document.getElementById("inp-phone").value = "0000000000";
  document.getElementById("ret-badge").textContent = "⚡ Emergency";
  document.getElementById("inp-name").focus();
}

function onDocChange() {
  const doc = document.getElementById("sel-doc").value;
  document.getElementById("inp-doc-charge").value = doc !== "None" ? (STATE.rates[doc] || 0) : 0;
  recalc();
}

function addCasualty() {
  const val = document.getElementById("sel-cas").value;
  if (!STATE.casualties.includes(val)) {
    STATE.casualties.push(val);
    document.getElementById("cas-list-lbl").textContent = "Selected Procedures: " + STATE.casualties.join(", ");
    const cur = parseFloat(document.getElementById("inp-cas-charge").value || 0);
    document.getElementById("inp-cas-charge").value = cur + (STATE.rates[val] || 0);
    recalc();
  }
}

function clearCasualty() {
  STATE.casualties = [];
  document.getElementById("cas-list-lbl").textContent = "Selected Procedures: None";
  document.getElementById("inp-cas-charge").value = 0;
  recalc();
}

function toggleIPD(key) {
  document.querySelectorAll(".ipd-btn").forEach(b => b.classList.remove("active"));
  if (STATE.activeIPD === key) {
    STATE.activeIPD = null;
  } else {
    STATE.activeIPD = key;
    document.getElementById("ipd-" + key).classList.add("active");
  }
}

function recalc() {
  const doc = parseFloat(document.getElementById("inp-doc-charge").value || 0);
  const cas = parseFloat(document.getElementById("inp-cas-charge").value || 0);
  const day = parseFloat(document.getElementById("inp-daycare-amt").value || 0);
  const dis = parseFloat(document.getElementById("inp-discharge").value || 0);
  const adm = parseFloat(document.getElementById("inp-admission").value || 0);

  const total = doc + cas + day + dis + adm;
  const hosp = total - doc;
  document.getElementById("inp-total").value = Math.round(total);
  document.getElementById("inp-hosp-rev").value = Math.round(hosp);

  const cPaid = parseFloat(document.getElementById("inp-cash").value || 0);
  const qPaid = parseFloat(document.getElementById("inp-qr").value || 0);
  const due = Math.max(0, total - (cPaid + qPaid));

  document.getElementById("lbl-net").textContent = `TOTAL BILL: ₹${Math.round(total)}`;
  document.getElementById("lbl-due").textContent = `Balance Due: ₹${Math.round(due)}`;
}

async function saveTx(mode, full) {
  const doc = document.getElementById("sel-doc").value;
  const parts = [...STATE.casualties];
  const dc = document.getElementById("inp-daycare").value.trim();
  if (dc) parts.push(dc);
  if (STATE.activeIPD) parts.push("IPD " + STATE.activeIPD);

  const payload = {
    name: document.getElementById("inp-name").value,
    phone: document.getElementById("inp-phone").value,
    age: document.getElementById("inp-age").value,
    gender: document.getElementById("sel-gender").value,
    address: document.getElementById("inp-address").value,
    doctor: doc === "None" ? "" : doc,
    doc_charge: document.getElementById("inp-doc-charge").value,
    service: parts.join(" + "),
    discharge_charge: document.getElementById("inp-discharge").value,
    adm_charge: document.getElementById("inp-admission").value,
    total: document.getElementById("inp-total").value,
    cash_paid: document.getElementById("inp-cash").value,
    qr_paid: document.getElementById("inp-qr").value,
    is_backfill: document.getElementById("chk-backfill").checked,
    receptionist: STATE.user,
    mode, full
  };

  const res = await fetch("/api/save_tx", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(payload)}).then(r => r.json());
  if (!res.ok) return toast(res.msg, "error");
  toast(res.msg, "success");
  resetForm();
  loadLedger();
}

function resetForm() {
  ["inp-phone","inp-name","inp-age","inp-address","inp-daycare"].forEach(id => document.getElementById(id).value = "");
  ["inp-doc-charge","inp-cas-charge","inp-discharge","inp-admission","inp-daycare-amt","inp-cash","inp-qr"].forEach(id => document.getElementById(id).value = 0);
  document.getElementById("sel-doc").value = "None";
  document.getElementById("chk-backfill").checked = false;
  document.getElementById("ret-badge").textContent = "";
  STATE.activeIPD = null;
  document.querySelectorAll(".ipd-btn").forEach(b => b.classList.remove("active"));
  clearCasualty();
}

async function loadLedger() {
  const q = document.getElementById("inp-search").value;
  const data = await fetch(`/api/ledger?q=${encodeURIComponent(q)}`).then(r => r.json());
  const st = data.stats;
  document.getElementById("pill-pts").textContent = `Patients: ${st.pts}`;
  document.getElementById("pill-cash").textContent = `Cash: ₹${st.cash}`;
  document.getElementById("pill-qr").textContent = `QR: ₹${st.qr}`;
  document.getElementById("pill-due").textContent = `Due: ₹${st.due}`;

  const totRev = st.cash + st.qr;
  const cPct = totRev > 0 ? Math.round((st.cash / totRev) * 100) : 100;
  document.getElementById("ratio-fill").style.width = cPct + "%";
  document.getElementById("lbl-ratio").textContent = `Collection Split: Total ₹${totRev}   |   Cash ${cPct}% (₹${st.cash})   |   QR ${100 - cPct}% (₹${st.qr})`;

  STATE.selectedTxId = null;
  document.getElementById("lbl-selected").textContent = "Selected: None";
  document.getElementById("ledger-tbody").innerHTML = data.rows.map(r => `
    <tr class="${r.is_void ? 'void' : ''}" onclick="selectRow(this, ${r.id}, '${r.rec_no}')">
      <td>${r.rec_no}</td><td>${r.time}</td><td>${r.patient}</td><td>${r.service}</td><td>${r.paid}</td><td>${r.due}</td><td>${r.recp}</td>
    </tr>
  `).join("");
}

function selectRow(tr, id, recNo) {
  document.querySelectorAll("#ledger-tbody tr").forEach(row => row.classList.remove("selected"));
  tr.classList.add("selected");
  STATE.selectedTxId = id;
  document.getElementById("lbl-selected").textContent = "Selected: " + recNo;
}

async function voidTxById(tid) {
  if (!tid) return toast("Select a ledger row first.", "warn");
  const res = await fetch("/api/void_tx", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify({id: tid})}).then(r => r.json());
  toast(res.msg, "warn");
  loadLedger();
}

function printBillById(tid) {
  if (!tid) return toast("Select a ledger row to print.", "warn");
  window.open(`/api/bill/${tid}`, "_blank");
}

async function exportExcel(kind) {
  const payload = {
    kind,
    start: document.getElementById("adm-start").value,
    end: document.getElementById("adm-end").value
  };
  const res = await fetch("/api/export", {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(payload)}).then(r => r.json());
  toast(res.msg, res.ok ? "success" : "error");
}

boot();
</script>
</body>
</html>
"""


def on_window_closed():
    try:
        export_daily_excel_silent()
        today = datetime.now()
        if (today + timedelta(days=1)).month != today.month:
            export_monthly_excel_silent()
    except Exception:
        pass


if __name__ == "__main__":
    init_db()
    server = threading.Thread(
        target=lambda: app.run(host="0.0.0.0", port=5892, debug=False, use_reloader=False),
        daemon=True
    )
    server.start()

    window = webview.create_window(
        f"{HOSPITAL_NAME} — {HOSPITAL_SUB}",
        "http://127.0.0.1:5892",
        width=1440,
        height=860,
        min_size=(1200, 750)
    )
    window.events.closed += on_window_closed
    webview.start()
