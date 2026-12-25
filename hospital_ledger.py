import sqlite3
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DB_FILE = "hospital_reception.db"

# Master constants matching clinic specifications
DOCTORS = ["Dr Ikhlas", "Dr Santosh", "Dr Nazeer", "Dr Sanket"]
CASUALTY_SERVICES = ["Sutures", "Dressing", "ECG", "GRBS", "Neb", "IM"]
IPD_EVENTS = ["Admitted", "Discharge", "Surgeries"]


# ==============================================================================
# 1. DATABASE INITIALIZATION & FAILSAFE OPERATIONS
# ==============================================================================

def get_connection():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_connection()
    cur = conn.cursor()

    # 1. Referrer Master Table (Prevents duplicate/misspelled referrer names)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS Referrer_Master (
            ReferrerID TEXT PRIMARY KEY,
            ReferrerName TEXT UNIQUE NOT NULL,
            Category TEXT CHECK(Category IN ('Internal_Dr', 'External_GP', 'Lab', 'PRO')) NOT NULL,
            Phone TEXT,
            IsActive INTEGER DEFAULT 1
        )
    """)

    # 2. Core Transactions Ledger (Includes Referral & Forgetfulness Failsafe fields)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS Transactions (
            TransactionID INTEGER PRIMARY KEY AUTOINCREMENT,
            ReceiptNo TEXT UNIQUE NOT NULL,
            VisitDate TEXT NOT NULL,          -- YYYY-MM-DD
            VisitTime TEXT NOT NULL,          -- HH:MM (Actual or Backfilled time)
            SystemTimestamp TEXT NOT NULL,    -- Exact audit timestamp when typed
            PatientName TEXT NOT NULL,
            PatientPhone TEXT NOT NULL,       -- Defaults to 0000000000 if forgotten
            ReferralType TEXT CHECK(ReferralType IN ('Self', 'Internal', 'External')) NOT NULL,
            ReferrerID TEXT,
            ReferrerName TEXT NOT NULL,
            Category TEXT CHECK(Category IN ('DPD', 'Casualty', 'IPD')) NOT NULL,
            SubCategory TEXT NOT NULL,
            PaymentMethod TEXT CHECK(PaymentMethod IN ('Cash', 'QR')) NOT NULL,
            BaseAmount REAL NOT NULL,
            Discount REAL DEFAULT 0.0,
            NetTotal REAL NOT NULL,
            AmountPaid REAL NOT NULL,
            BalanceDue REAL DEFAULT 0.0,
            IsBackfilled INTEGER DEFAULT 0,   -- 1 if logged late after a rush
            IsVoid INTEGER DEFAULT 0,         -- 1 if voided (never hard-deleted)
            Notes TEXT,
            LastModifiedNote TEXT,
            ReceptionistID TEXT NOT NULL,
            FOREIGN KEY (ReferrerID) REFERENCES Referrer_Master(ReferrerID)
        )
    """)

    # Seed Internal Doctors into Referrer_Master
    for idx, doc in enumerate(DOCTORS, start=1):
        cur.execute("""
            INSERT OR IGNORE INTO Referrer_Master (ReferrerID, ReferrerName, Category, Phone)
            VALUES (?, ?, 'Internal_Dr', ?)
        """, (f"INT-00{idx}", doc, f"900000000{idx}"))

    # Seed Sample External Referrers (Outside GPs / PROs)
    external_referrers = [
        ("EXT-001", "Dr. Patil Clinic", "External_GP", "9876501234"),
        ("EXT-002", "City Care Ambulance PRO", "PRO", "9876505678"),
        ("EXT-003", "Dr. Deshmukh Nursing Home", "External_GP", "9876509999"),
    ]
    cur.executemany("""
        INSERT OR IGNORE INTO Referrer_Master (ReferrerID, ReferrerName, Category, Phone)
        VALUES (?, ?, ?, ?)
    """, external_referrers)

    conn.commit()
    conn.close()


def log_transaction(
    patient_name,
    patient_phone,
    category,
    sub_category,
    payment_method,
    base_amount,
    discount=0.0,
    amount_paid=None,
    referral_type="Self",
    referrer_id=None,
    is_backfilled=False,
    custom_visit_time=None,
    notes="",
    receptionist_id="REC-AMINA",
    visit_date=None
):
    """Inserts a new transaction with automatic failsafe calculations."""
    conn = get_connection()
    cur = conn.cursor()

    now = datetime.now()
    v_date = visit_date if visit_date else now.strftime("%Y-%m-%d")
    v_time = custom_visit_time if (is_backfilled and custom_visit_time) else now.strftime("%H:%M")
    sys_ts = now.strftime("%Y-%m-%d %H:%M:%S")

    # Emergency/Unlisted Phone Failsafe
    clean_phone = patient_phone.strip() if patient_phone and patient_phone.strip() else "0000000000"

    # Resolve Referrer Name from Master Table
    referrer_name = "Self / Walk-in"
    if referral_type in ("Internal", "External") and referrer_id:
        cur.execute("SELECT ReferrerName FROM Referrer_Master WHERE ReferrerID = ?", (referrer_id,))
        row = cur.fetchone()
        if row:
            referrer_name = row["ReferrerName"]
    else:
        referral_type = "Self"
        referrer_id = None

    net_total = max(0.0, float(base_amount) - float(discount))
    actual_paid = net_total if amount_paid is None else float(amount_paid)
    balance_due = max(0.0, net_total - actual_paid)

    # Generate sequential Receipt Number
    cur.execute("SELECT COUNT(*) AS cnt FROM Transactions")
    next_num = cur.fetchone()["cnt"] + 1001
    receipt_no = f"REC-{next_num}"

    cur.execute("""
        INSERT INTO Transactions (
            ReceiptNo, VisitDate, VisitTime, SystemTimestamp,
            PatientName, PatientPhone, ReferralType, ReferrerID, ReferrerName,
            Category, SubCategory, PaymentMethod,
            BaseAmount, Discount, NetTotal, AmountPaid, BalanceDue,
            IsBackfilled, Notes, ReceptionistID
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        receipt_no, v_date, v_time, sys_ts,
        patient_name, clean_phone, referral_type, referrer_id, referrer_name,
        category, sub_category, payment_method,
        base_amount, discount, net_total, actual_paid, balance_due,
        1 if is_backfilled else 0, notes, receptionist_id
    ))

    conn.commit()
    conn.close()
    return receipt_no


def swap_payment_method(receipt_no, receptionist_id="REC-AMINA"):
    """Failsafe for when a patient says Cash but pays via QR (or vice versa)."""
    conn = get_connection()
    cur = conn.cursor()
    cur.execute("SELECT PaymentMethod, LastModifiedNote FROM Transactions WHERE ReceiptNo = ?", (receipt_no,))
    row = cur.fetchone()
    if not row:
        conn.close()
        return False

    old_mode = row["PaymentMethod"]
    new_mode = "QR" if old_mode == "Cash" else "Cash"
    stamp = datetime.now().strftime("%H:%M")
    audit_note = f"Swapped {old_mode} to {new_mode} at {stamp} by {receptionist_id}"
    if row["LastModifiedNote"]:
        audit_note = f"{row['LastModifiedNote']} | {audit_note}"

    cur.execute("""
        UPDATE Transactions
        SET PaymentMethod = ?, LastModifiedNote = ?
        WHERE ReceiptNo = ?
    """, (new_mode, audit_note, receipt_no))
    conn.commit()
    conn.close()
    return True


def void_transaction(receipt_no, reason, receptionist_id="REC-AMINA"):
    """Failsafe: Never delete rows. Marks original void and logs audit reason."""
    conn = get_connection()
    cur = conn.cursor()
    stamp = datetime.now().strftime("%H:%M")
    audit_note = f"VOIDED at {stamp} by {receptionist_id}: {reason}"

    cur.execute("""
        UPDATE Transactions
        SET IsVoid = 1, AmountPaid = 0.0, BalanceDue = 0.0, LastModifiedNote = ?
        WHERE ReceiptNo = ?
    """, (audit_note, receipt_no))
    conn.commit()
    conn.close()


# ==============================================================================
# 2. EXCEL STYLING HELPERS
# ==============================================================================

ST_HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
ST_SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
ST_TOTAL_FILL = PatternFill("solid", fgColor="EDEDED")
ST_VOID_FILL = PatternFill("solid", fgColor="FCE4D6")

ST_WHITE_BOLD = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
ST_BOLD = Font(bold=True, name="Calibri", size=11)
ST_TITLE = Font(bold=True, name="Calibri", size=14, color="1F4E78")
ST_REGULAR = Font(name="Calibri", size=11)

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)

CURRENCY_FMT = "₹#,##0.00"


def auto_fit_columns(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)


# ==============================================================================
# 3. BIFURCATED DAILY EXCEL EXPORT (3 BLOCKS ON 1 SHEET)
# ==============================================================================

def export_daily_excel(target_date, output_filename=None):
    if not output_filename:
        output_filename = f"Daily_Ledger_{target_date}.xlsx"

    conn = get_connection()
    cur = conn.cursor()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Daily_{target_date}"

    # Title Banner
    ws["A1"] = f"HOSPITAL DAILY RECEPTION LEDGER & BIFURCATION — {target_date}"
    ws["A1"].font = ST_TITLE

    # --------------------------------------------------------------------------
    # BLOCK A: DEPARTMENT & PAYMENT MODE BIFURCATION SUMMARY
    # --------------------------------------------------------------------------
    ws["A3"] = "BLOCK A: DEPARTMENT FINANCIAL BIFURCATION (ACTIVE ENTRIES)"
    ws["A3"].font = ST_BOLD

    headers_a = ["Department", "Patient Count", "Cash Collected", "QR Collected", "Total Collected", "Pending Dues"]
    ws.append(headers_a)
    for col_idx in range(1, len(headers_a) + 1):
        c = ws.cell(row=4, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    grand_cnt = grand_cash = grand_qr = grand_tot = grand_due = 0

    for dept in ["DPD", "Casualty", "IPD"]:
        cur.execute("""
            SELECT
                COUNT(*) AS cnt,
                SUM(CASE WHEN PaymentMethod = 'Cash' THEN AmountPaid ELSE 0 END) AS cash_sum,
                SUM(CASE WHEN PaymentMethod = 'QR' THEN AmountPaid ELSE 0 END) AS qr_sum,
                SUM(AmountPaid) AS tot_paid,
                SUM(BalanceDue) AS tot_due
            FROM Transactions
            WHERE VisitDate = ? AND Category = ? AND IsVoid = 0
        """, (target_date, dept))
        r = cur.fetchone()
        cnt = r["cnt"] or 0
        cash_val = r["cash_sum"] or 0.0
        qr_val = r["qr_sum"] or 0.0
        tot_val = r["tot_paid"] or 0.0
        due_val = r["tot_due"] or 0.0

        grand_cnt += cnt
        grand_cash += cash_val
        grand_qr += qr_val
        grand_tot += tot_val
        grand_due += due_val

        ws.append([dept, cnt, cash_val, qr_val, tot_val, due_val])
        curr_row = ws.max_row
        for col_i in range(3, 7):
            ws.cell(row=curr_row, column=col_i).number_format = CURRENCY_FMT

    # Block A Total Row
    ws.append(["TOTAL SHIFT COLLECTION", grand_cnt, grand_cash, grand_qr, grand_tot, grand_due])
    tot_row_a = ws.max_row
    for col_i in range(1, 7):
        cell = ws.cell(row=tot_row_a, column=col_i)
        cell.font = ST_BOLD
        cell.fill = ST_TOTAL_FILL
        if col_i >= 3:
            cell.number_format = CURRENCY_FMT

    # --------------------------------------------------------------------------
    # BLOCK B: DOCTOR-WISE DPD & INTERNAL REFERRAL BIFURCATION
    # --------------------------------------------------------------------------
    start_b = ws.max_row + 2
    ws.cell(row=start_b, column=1, value="BLOCK B: DOCTOR-WISE DPD & INTERNAL CROSS-REFERRAL SPLIT").font = ST_BOLD

    headers_b = [
        "Doctor Name", "DPD Consult Count", "DPD Cash", "DPD QR",
        "Internal Referrals (Casualty/IPD)", "Referred Service Revenue"
    ]
    ws.append(headers_b)
    hdr_b_row = ws.max_row
    for col_idx in range(1, len(headers_b) + 1):
        c = ws.cell(row=hdr_b_row, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    for doc in DOCTORS:
        # Direct DPD stats
        cur.execute("""
            SELECT
                COUNT(*) AS dpd_cnt,
                SUM(CASE WHEN PaymentMethod = 'Cash' THEN AmountPaid ELSE 0 END) AS dpd_cash,
                SUM(CASE WHEN PaymentMethod = 'QR' THEN AmountPaid ELSE 0 END) AS dpd_qr
            FROM Transactions
            WHERE VisitDate = ? AND Category = 'DPD' AND SubCategory = ? AND IsVoid = 0
        """, (target_date, doc))
        dpd_r = cur.fetchone()

        # Internal referrals from this doctor to Casualty or IPD
        cur.execute("""
            SELECT
                COUNT(*) AS ref_cnt,
                SUM(AmountPaid) AS ref_rev
            FROM Transactions
            WHERE VisitDate = ? AND ReferralType = 'Internal' AND ReferrerName = ?
              AND Category IN ('Casualty', 'IPD') AND IsVoid = 0
        """, (target_date, doc))
        ref_r = cur.fetchone()

        ws.append([
            doc,
            dpd_r["dpd_cnt"] or 0,
            dpd_r["dpd_cash"] or 0.0,
            dpd_r["dpd_qr"] or 0.0,
            ref_r["ref_cnt"] or 0,
            ref_r["ref_rev"] or 0.0
        ])
        r_idx = ws.max_row
        ws.cell(row=r_idx, column=3).number_format = CURRENCY_FMT
        ws.cell(row=r_idx, column=4).number_format = CURRENCY_FMT
        ws.cell(row=r_idx, column=6).number_format = CURRENCY_FMT

    # --------------------------------------------------------------------------
    # BLOCK C: CHRONOLOGICAL TRANSACTION LEDGER
    # --------------------------------------------------------------------------
    start_c = ws.max_row + 2
    ws.cell(row=start_c, column=1, value="BLOCK C: CHRONOLOGICAL SHIFT LEDGER (INCLUDES VOIDS & BACKFILLS)").font = ST_BOLD

    headers_c = [
        "Rec No", "Visit Time", "Late/Backfill?", "Patient Name", "Phone",
        "Referral Type", "Referred By", "Category", "Service / Doctor",
        "Cash Paid", "QR Paid", "Discount", "Balance Due", "Status / Audit Notes"
    ]
    ws.append(headers_c)
    hdr_c_row = ws.max_row
    for col_idx in range(1, len(headers_c) + 1):
        c = ws.cell(row=hdr_c_row, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    cur.execute("""
        SELECT * FROM Transactions
        WHERE VisitDate = ?
        ORDER BY TransactionID ASC
    """, (target_date,))
    rows = cur.fetchall()

    for r in rows:
        is_void = bool(r["IsVoid"])
        cash_paid = r["AmountPaid"] if (r["PaymentMethod"] == "Cash" and not is_void) else 0.0
        qr_paid = r["AmountPaid"] if (r["PaymentMethod"] == "QR" and not is_void) else 0.0
        status_note = " | ".join(filter(None, [
            "VOIDED" if is_void else "",
            r["Notes"],
            r["LastModifiedNote"]
        ]))

        ws.append([
            r["ReceiptNo"],
            r["VisitTime"],
            "YES" if r["IsBackfilled"] else "No",
            r["PatientName"],
            r["PatientPhone"],
            r["ReferralType"],
            r["ReferrerName"],
            r["Category"],
            r["SubCategory"],
            cash_paid,
            qr_paid,
            r["Discount"],
            r["BalanceDue"],
            status_note
        ])
        c_row = ws.max_row
        for money_col in (10, 11, 12, 13):
            ws.cell(row=c_row, column=money_col).number_format = CURRENCY_FMT
        if is_void:
            for col_i in range(1, len(headers_c) + 1):
                ws.cell(row=c_row, column=col_i).fill = ST_VOID_FILL

    auto_fit_columns(ws)
    wb.save(output_filename)
    conn.close()
    return output_filename


# ==============================================================================
# 4. BIFURCATED MONTHLY EXCEL EXPORT (4 DEDICATED WORKSHEETS)
# ==============================================================================

def export_monthly_excel(year_month, output_filename=None):
    """year_month format: 'YYYY-MM' (e.g., '2026-11')"""
    if not output_filename:
        output_filename = f"Monthly_Bifurcated_Report_{year_month}.xlsx"

    conn = get_connection()
    cur = conn.cursor()
    wb = openpyxl.Workbook()

    # --------------------------------------------------------------------------
    # SHEET 1: COMPLETE MONTHLY LEDGER (RAW LINE-BY-LINE)
    # --------------------------------------------------------------------------
    ws1 = wb.active
    ws1.title = "1_Complete_Ledger"
    s1_headers = [
        "Rec No", "Date", "Time", "Backfilled", "Patient Name", "Phone",
        "Referral Type", "Referrer ID", "Referred By", "Category", "SubCategory",
        "Payment Mode", "Base Fee", "Discount", "Net Total", "Amount Paid",
        "Balance Due", "Voided?", "Receptionist", "Notes / Audit Trail"
    ]
    ws1.append(s1_headers)
    for col_idx in range(1, len(s1_headers) + 1):
        c = ws1.cell(row=1, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    cur.execute("""
        SELECT * FROM Transactions
        WHERE VisitDate LIKE ?
        ORDER BY VisitDate ASC, TransactionID ASC
    """, (f"{year_month}%",))
    for r in cur.fetchall():
        audit_combined = " | ".join(filter(None, [r["Notes"], r["LastModifiedNote"]]))
        ws1.append([
            r["ReceiptNo"], r["VisitDate"], r["VisitTime"],
            "Yes" if r["IsBackfilled"] else "No",
            r["PatientName"], r["PatientPhone"],
            r["ReferralType"], r["ReferrerID"] or "-", r["ReferrerName"],
            r["Category"], r["SubCategory"], r["PaymentMethod"],
            r["BaseAmount"], r["Discount"], r["NetTotal"],
            r["AmountPaid"], r["BalanceDue"],
            "VOID" if r["IsVoid"] else "Active",
            r["ReceptionistID"], audit_combined
        ])
        row_id = ws1.max_row
        for m_col in range(13, 18):
            ws1.cell(row=row_id, column=m_col).number_format = CURRENCY_FMT

    ws1.freeze_panes = "A2"
    auto_fit_columns(ws1)

    # --------------------------------------------------------------------------
    # SHEET 2: DOCTOR & DEPARTMENT BIFURCATION
    # --------------------------------------------------------------------------
    ws2 = wb.create_sheet(title="2_Doctor_Bifurcation")
    s2_headers = [
        "Doctor Name", "Direct DPD Count", "DPD Cash", "DPD QR", "Total DPD Revenue",
        "Referred Casualty Count", "Referred IPD (Admit/Surg)", "Total Internal Referral Revenue"
    ]
    ws2.append(s2_headers)
    for col_idx in range(1, len(s2_headers) + 1):
        c = ws2.cell(row=1, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    for doc in DOCTORS:
        cur.execute("""
            SELECT
                COUNT(*) AS cnt,
                SUM(CASE WHEN PaymentMethod='Cash' THEN AmountPaid ELSE 0 END) AS c_paid,
                SUM(CASE WHEN PaymentMethod='QR' THEN AmountPaid ELSE 0 END) AS q_paid,
                SUM(AmountPaid) AS tot_paid
            FROM Transactions
            WHERE VisitDate LIKE ? AND Category='DPD' AND SubCategory=? AND IsVoid=0
        """, (f"{year_month}%", doc))
        d_row = cur.fetchone()

        cur.execute("""
            SELECT
                SUM(CASE WHEN Category='Casualty' THEN 1 ELSE 0 END) AS cas_cnt,
                SUM(CASE WHEN Category='IPD' THEN 1 ELSE 0 END) AS ipd_cnt,
                SUM(AmountPaid) AS ref_rev
            FROM Transactions
            WHERE VisitDate LIKE ? AND ReferralType='Internal' AND ReferrerName=?
              AND Category IN ('Casualty', 'IPD') AND IsVoid=0
        """, (f"{year_month}%", doc))
        r_row = cur.fetchone()

        ws2.append([
            doc,
            d_row["cnt"] or 0,
            d_row["c_paid"] or 0.0,
            d_row["q_paid"] or 0.0,
            d_row["tot_paid"] or 0.0,
            r_row["cas_cnt"] or 0,
            r_row["ipd_cnt"] or 0,
            r_row["ref_rev"] or 0.0
        ])
        curr = ws2.max_row
        for m_col in (3, 4, 5, 8):
            ws2.cell(row=curr, column=m_col).number_format = CURRENCY_FMT

    auto_fit_columns(ws2)

    # --------------------------------------------------------------------------
    # SHEET 3: EXTERNAL REFERRAL & PRO TRACKER
    # --------------------------------------------------------------------------
    ws3 = wb.create_sheet(title="3_External_Referrals")
    s3_headers = [
        "Referrer ID", "External Referrer / PRO Name", "Category", "Contact Phone",
        "Total Patients Referred", "DPD Visits", "Casualty Cases", "IPD Admissions/Surgeries",
        "Total Revenue Generated"
    ]
    ws3.append(s3_headers)
    for col_idx in range(1, len(s3_headers) + 1):
        c = ws3.cell(row=1, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    cur.execute("""
        SELECT
            rm.ReferrerID, rm.ReferrerName, rm.Category, rm.Phone,
            COUNT(t.TransactionID) AS total_pts,
            SUM(CASE WHEN t.Category='DPD' THEN 1 ELSE 0 END) AS dpd_cnt,
            SUM(CASE WHEN t.Category='Casualty' THEN 1 ELSE 0 END) AS cas_cnt,
            SUM(CASE WHEN t.Category='IPD' THEN 1 ELSE 0 END) AS ipd_cnt,
            SUM(COALESCE(t.AmountPaid, 0)) AS total_rev
        FROM Referrer_Master rm
        LEFT JOIN Transactions t
          ON rm.ReferrerID = t.ReferrerID
         AND t.VisitDate LIKE ?
         AND t.IsVoid = 0
        WHERE rm.Category != 'Internal_Dr'
        GROUP BY rm.ReferrerID
        ORDER BY total_rev DESC
    """, (f"{year_month}%",))

    for r in cur.fetchall():
        ws3.append([
            r["ReferrerID"], r["ReferrerName"], r["Category"], r["Phone"],
            r["total_pts"] or 0, r["dpd_cnt"] or 0, r["cas_cnt"] or 0,
            r["ipd_cnt"] or 0, r["total_rev"] or 0.0
        ])
        ws3.cell(row=ws3.max_row, column=9).number_format = CURRENCY_FMT

    auto_fit_columns(ws3)

    # --------------------------------------------------------------------------
    # SHEET 4: CASUALTY & IPD SERVICE BREAKDOWN
    # --------------------------------------------------------------------------
    ws4 = wb.create_sheet(title="4_Casualty_IPD_Split")
    s4_headers = [
        "Department", "Service / Event Name", "Total Volume",
        "Cash Collected", "QR Collected", "Total Discounts Given",
        "Net Collected", "Pending Balance Due"
    ]
    ws4.append(s4_headers)
    for col_idx in range(1, len(s4_headers) + 1):
        c = ws4.cell(row=1, column=col_idx)
        c.fill = ST_HEADER_FILL
        c.font = ST_WHITE_BOLD

    service_matrix = [("Casualty", s) for s in CASUALTY_SERVICES] + [("IPD", e) for e in IPD_EVENTS]
    for dept, svc in service_matrix:
        cur.execute("""
            SELECT
                COUNT(*) AS vol,
                SUM(CASE WHEN PaymentMethod='Cash' THEN AmountPaid ELSE 0 END) AS cash_p,
                SUM(CASE WHEN PaymentMethod='QR' THEN AmountPaid ELSE 0 END) AS qr_p,
                SUM(Discount) AS disc,
                SUM(AmountPaid) AS net_p,
                SUM(BalanceDue) AS due
            FROM Transactions
            WHERE VisitDate LIKE ? AND Category=? AND SubCategory=? AND IsVoid=0
        """, (f"{year_month}%", dept, svc))
        r = cur.fetchone()
        ws4.append([
            dept, svc, r["vol"] or 0,
            r["cash_p"] or 0.0, r["qr_p"] or 0.0, r["disc"] or 0.0,
            r["net_p"] or 0.0, r["due"] or 0.0
        ])
        curr = ws4.max_row
        for m_col in range(4, 9):
            ws4.cell(row=curr, column=m_col).number_format = CURRENCY_FMT

    auto_fit_columns(ws4)
    wb.save(output_filename)
    conn.close()
    return output_filename


# ==============================================================================
# 5. DEMO EXECUTION WITH SAMPLE CLINICAL DATA
# ==============================================================================

if __name__ == "__main__":
    init_db()
    today_str = datetime.now().strftime("%Y-%m-%d")
    month_str = datetime.now().strftime("%Y-%m")

    # 1. Standard Walk-in DPD Consultations
    log_transaction("Rahul Sharma", "9876543210", "DPD", "Dr Ikhlas", "Cash", 300)
    log_transaction("Fatima Khan", "9876543211", "DPD", "Dr Santosh", "QR", 300)

    # 2. Internal Referral: Dr Ikhlas sends Rahul Sharma to Casualty for ECG
    log_transaction(
        "Rahul Sharma", "9876543210", "Casualty", "ECG", "QR", 250,
        referral_type="Internal", referrer_id="INT-001"
    )

    # 3. Urgent Casualty Arrival (Patient forgot phone -> auto-fills 0000000000, partial payment due)
    log_transaction(
        "Vikram Patil", "", "Casualty", "Sutures", "Cash", 600,
        amount_paid=400, notes="Wallet forgotten; ₹200 promised tomorrow"
    )

    # 4. External Referral: Outside GP sends patient for IPD Surgery
    log_transaction(
        "Abdul Momin", "9888877777", "IPD", "Surgeries", "QR", 25000,
        discount=1000, referral_type="External", referrer_id="EXT-001",
        notes="₹1000 concession approved by Dr Nazeer"
    )

    # 5. Late/Backfilled Entry (Receptionist forgot during morning rush)
    rec_swap = log_transaction(
        "Sonia Dsouza", "9765432109", "Casualty", "Neb", "Cash", 150,
        is_backfilled=True, custom_visit_time="09:15", notes="Backfilled after morning rush"
    )

    # 6. Failsafe Swap: Sonia actually paid via QR, not Cash
    swap_payment_method(rec_swap)

    # 7. Mistaken Entry followed by Non-Destructive Void
    rec_void = log_transaction("Duplicate Test", "9111122222", "DPD", "Dr Sanket", "Cash", 300)
    void_transaction(rec_void, "Accidental double entry by receptionist")

    # Export both Daily and Monthly Excel files
    daily_file = export_daily_excel(today_str)
    monthly_file = export_monthly_excel(month_str)
    print(f"Generated Daily Export:   {daily_file}")
    print(f"Generated Monthly Export: {monthly_file}")