"""
Bank Statement Analyzer - Flask backend.

Endpoints:
  GET  /                         -> serves the frontend
  POST /api/analyze              -> upload a PDF, get back bank name,
                                     month-wise summary JSON, and a
                                     download link for the Excel file
  GET  /api/download/<filename>  -> download a generated Excel file

Run:
  cd backend
  pip install -r requirements.txt
  python app.py
Then open http://localhost:5000 in a browser.
"""

import os
import time
import uuid

from flask import Flask, jsonify, request, send_from_directory

from excel.exporter import export_to_excel, summarize, summarize_combined
from parser.parser_manager import UnsupportedBankError, parse_statement, parse_text_statement, PARSERS, extract_account_holder_name

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
FRONTEND_DIR = os.path.join(os.path.dirname(BASE_DIR), "frontend")

os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__, static_folder=FRONTEND_DIR, static_url_path="")

ALLOWED_EXTENSIONS = {".pdf"}
MAX_UPLOAD_MB = 50
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024


# ---- CORS headers (needed for tunnel/public URL access from phones) ----

@app.after_request
def add_cors_and_security_headers(response):
    """Add CORS headers so the API works when accessed via public tunnel,
    different Wi-Fi, or from a phone browser pointing at a public URL."""
    origin = request.headers.get("Origin", "*")
    response.headers["Access-Control-Allow-Origin"] = origin
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type, Authorization"
    response.headers["Access-Control-Max-Age"] = "3600"
    response.headers["X-Content-Type-Options"] = "nosniff"
    return response


@app.errorhandler(413)
def request_entity_too_large(error):
    return jsonify({
        "error": f"File is too large. Maximum allowed size is {MAX_UPLOAD_MB} MB. Please upload a smaller file."
    }), 413


@app.errorhandler(500)
def handle_500_error(error):
    """Ensure all internal server errors return a clean JSON response instead of HTML."""
    msg = str(error.original_exception) if hasattr(error, 'original_exception') else str(error)
    return jsonify({
        "error": f"Server processing error: {msg}"
    }), 500


# ---- Handle CORS preflight requests ----

@app.route("/api/analyze", methods=["OPTIONS"])
@app.route("/api/download/<path:filename>", methods=["OPTIONS"])
def cors_preflight(*args, **kwargs):
    response = jsonify({"status": "ok"})
    return response, 200


def cleanup_old_uploads(max_age_seconds=3600):
    """Delete uploaded/generated files older than max_age_seconds."""
    try:
        now = time.time()
        for fname in os.listdir(UPLOAD_DIR):
            fpath = os.path.join(UPLOAD_DIR, fname)
            if os.path.isfile(fpath):
                if now - os.path.getmtime(fpath) > max_age_seconds:
                    try:
                        os.remove(fpath)
                    except OSError:
                        pass
    except Exception:
        pass


def classify_transactions(transactions, inter_company_keywords=None, skip_keyword_intercompany=False):
    """
    Classify and flag transactions. Does NOT remove any transaction.

    - Adds 'type' field: Credit | Debit | Credit Interest | Debit Interest |
                         Credit Charge | Debit Charge
    - Adds 'inter_company' float (amount if matched, else 0.0)
    - Adds 'is_inter_company' bool
    - Adds 'classification' string label
    - Charge transactions (CHG/fee/gst etc.) are tagged but NOT removed —
      they remain in the full list so the user can see them.
    """
    import re

    clean_ic_keywords = []
    if inter_company_keywords:
        if isinstance(inter_company_keywords, str):
            clean_ic_keywords = [k.strip().lower() for k in inter_company_keywords.split(",") if k.strip()]
        elif isinstance(inter_company_keywords, list):
            clean_ic_keywords = [str(k).strip().lower() for k in inter_company_keywords if str(k).strip()]

    INTEREST_RE = re.compile(r"\bINT\b|INTEREST", re.IGNORECASE)
    CHARGE_RE   = re.compile(r"\bCHG\b|CHARGE|\bFEE\b|\bTAX\b|\bGST\b|COMMISSION|FOLIO AMT|\bSC\b", re.IGNORECASE)

    for t in transactions:
        narration = t.get("narration") or ""
        debit  = t.get("debit")  or 0.0
        credit = t.get("credit") or 0.0

        # ---- Determine type ----
        side = "Credit" if credit > 0 else ("Debit" if debit > 0 else "Other")
        if INTEREST_RE.search(narration):
            t["type"] = f"{side} Interest" if side != "Other" else "Other"
        elif CHARGE_RE.search(narration):
            t["type"] = f"{side} Charge" if side != "Other" else "Other"
        else:
            t["type"] = side

        narration_lower = narration.lower()

        # ---- Inter-company flag ----
        is_ic = False
        if not skip_keyword_intercompany and clean_ic_keywords:
            is_ic = any(k in narration_lower for k in clean_ic_keywords)
        
        t["is_inter_company"] = is_ic
        t["inter_company"] = (debit or credit) if is_ic else 0.0

        # ---- Classification label ----
        if is_ic:
            t["classification"] = "Inter-Company"
        elif "Charge" in t["type"]:
            t["classification"] = "Bank Charge"
        elif "Interest" in t["type"]:
            t["classification"] = "Interest"
        else:
            t["classification"] = "Regular"

    return transactions


def filter_charges(transactions):
    """Return transactions excluding Charge-type rows (for summary display)."""
    return [t for t in transactions if "Charge" not in t.get("type", "")]


def extract_printed_totals_from_pdf(pdf_path):
    """
    Search for printed totals in the statement PDF text (e.g. Canara Bank style).
    """
    import pdfplumber
    import re
    
    totals = {"debit": None, "credit": None}
    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = ""
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"
                    
        # 1. Look for Statement Summary pattern in Canara Bank style
        if "statement summary" in full_text.lower():
            lines = full_text.splitlines()
            for idx, line in enumerate(lines):
                if "statement summary" in line.lower():
                    # The values are typically 2 or 3 lines below
                    for offset in range(1, 6):
                        if idx + offset >= len(lines):
                            break
                        cand_line = lines[idx + offset].strip()
                        parts = cand_line.split()
                        amounts = []
                        for p in parts:
                            p_clean = p.replace(",", "").strip()
                            if re.match(r"^\d+\.\d{2}$", p_clean):
                                amounts.append(float(p_clean))
                        if len(amounts) >= 3:
                            totals["debit"] = amounts[1]
                            totals["credit"] = amounts[2]
                            return totals
                            
        # 2. General search
        deb_match = re.search(r"total\s+debits?\s*(?:amount)?\s*:?\s*([\d,]+\.\d{2})", full_text, re.IGNORECASE)
        if deb_match:
            totals["debit"] = float(deb_match.group(1).replace(",", ""))
            
        cred_match = re.search(r"total\s+credits?\s*(?:amount)?\s*:?\s*([\d,]+\.\d{2})", full_text, re.IGNORECASE)
        if cred_match:
            totals["credit"] = float(cred_match.group(1).replace(",", ""))
            
    except Exception:
        pass
    return totals


def reconcile_transactions(transactions):
    """
    Determine Debit/Credit based on running balance differences.
    Also checks for opening and closing balances correctness.
    """
    if not transactions:
        return [], "pass", [], ""

    txns = sorted(transactions, key=lambda x: x["date"])

    first_txn = txns[0]
    opening_balance = 0.0
    opening_known = False  # True only if we have an explicit B/F / opening balance row

    narr_lower = (first_txn.get("narration") or "").lower()
    is_bf = any(k in narr_lower for k in ["b/f", "brought forward", "opening balance", "balance b/d", "bal b/f"])

    if is_bf and first_txn.get("balance") is not None:
        opening_balance = first_txn["balance"]
        opening_known = True
        first_txn["debit"] = 0.0
        first_txn["credit"] = 0.0
        start_idx = 1
    else:
        curr_bal = first_txn.get("balance")
        deb = first_txn.get("debit") or 0.0
        cred = first_txn.get("credit") or 0.0
        if curr_bal is not None:
            # Derive opening from first txn — not guaranteed to be the real opening
            opening_balance = round(curr_bal + deb - cred, 2)
        start_idx = 0

    running_balance = opening_balance
    unreconciled_logs = []
    status = "pass"

    for idx in range(start_idx, len(txns)):
        t = txns[idx]
        curr_bal = t.get("balance")
        deb = t.get("debit") or 0.0
        cred = t.get("credit") or 0.0
        amount = deb or cred

        # If it's a balance row (e.g. closing balance row), skip
        t_narr_lower = (t.get("narration") or "").lower()
        if any(k in t_narr_lower for k in ["closing balance", "balance c/f", "balance c/d"]):
            t["debit"] = 0.0
            t["credit"] = 0.0
            if curr_bal is not None:
                running_balance = curr_bal
            continue

        if curr_bal is not None:
            expected_credit_bal = round(running_balance + amount, 2)
            expected_debit_bal = round(running_balance - amount, 2)
            actual_bal = round(curr_bal, 2)

            # Check Credit
            if amount > 0 and abs(expected_credit_bal - actual_bal) <= 0.02:
                t["credit"] = amount
                t["debit"] = 0.0
                running_balance = curr_bal
            # Check Debit
            elif amount > 0 and abs(expected_debit_bal - actual_bal) <= 0.02:
                t["debit"] = amount
                t["credit"] = 0.0
                running_balance = curr_bal
            # Derive amount from balance change if parsed amount was 0.0
            elif amount == 0.0 and abs(running_balance - actual_bal) > 0.02:
                diff = round(actual_bal - running_balance, 2)
                if diff > 0:
                    t["credit"] = diff
                    t["debit"] = 0.0
                else:
                    t["debit"] = abs(diff)
                    t["credit"] = 0.0
                running_balance = curr_bal
            # Check 0-amount rows with no balance change
            elif amount == 0.0 and abs(running_balance - actual_bal) <= 0.02:
                t["debit"] = 0.0
                t["credit"] = 0.0
                running_balance = curr_bal
            else:
                # Could be a gap in statement (weekends, missing pages)
                # Only flag as fail if opening was explicitly known
                if opening_known:
                    status = "fail"
                unreconciled_logs.append(
                    f"UNRECONCILED: [{t['date'].strftime('%d-%m-%Y')}, {t['narration'][:40]}, Amount: {amount:.2f}]"
                )
                # Reset running balance to the stated balance to continue the chain
                running_balance = curr_bal
        else:
            unreconciled_logs.append(
                f"UNRECONCILED: [{t['date'].strftime('%d-%m-%Y')}, {t['narration'][:40]}, No Balance]"
            )

    closing_balance = running_balance
    total_credits = sum(t.get("credit") or 0.0 for t in txns[start_idx:])
    total_debits = sum(t.get("debit") or 0.0 for t in txns[start_idx:])
    expected_closing = round(opening_balance + total_credits - total_debits, 2)

    verification_warning = ""
    # Only do the summary math check when we have a known opening balance (B/F row)
    if opening_known and abs(expected_closing - closing_balance) > 0.02:
        status = "fail"
        verification_warning = (
            f"Math verification failed: Opening ({opening_balance:.2f}) + "
            f"Credits ({total_credits:.2f}) - Debits ({total_debits:.2f}) = "
            f"{expected_closing:.2f}, but Closing Balance is {closing_balance:.2f}"
        )
    elif not opening_known and unreconciled_logs:
        # Warn but don't fail — likely statement gaps, not parsing errors
        verification_warning = (
            f"Note: {len(unreconciled_logs)} row(s) could not be matched by balance chain "
            f"(may be due to missing pages or statement gaps). "
            f"Chain integrity: Opening (derived {opening_balance:.2f}) → Closing {closing_balance:.2f}"
        )

    return txns, status, unreconciled_logs, verification_warning


def find_inter_company_transactions(txns_A, txns_B):
    """
    Matches inter-company transfers between Statement A and Statement B.
    """
    matched_pairs = []
    
    # Initialize fields
    for t in txns_A:
        t["inter_company"] = 0.0
        t["inter_company_ref"] = None
    for t in txns_B:
        t["inter_company"] = 0.0
        t["inter_company_ref"] = None
        
    matched_B_indices = set()
    
    for i, t_A in enumerate(txns_A):
        deb_A = t_A.get("debit") or 0.0
        cred_A = t_A.get("credit") or 0.0
        
        if deb_A == 0.0 and cred_A == 0.0:
            continue
            
        for j, t_B in enumerate(txns_B):
            if j in matched_B_indices:
                continue
                
            deb_B = t_B.get("debit") or 0.0
            cred_B = t_B.get("credit") or 0.0
            
            # Check opposite directions and matching amount
            if (deb_A > 0 and cred_B == deb_A) or (cred_A > 0 and deb_B == cred_A):
                # Date window +/- 2 days
                days_diff = abs((t_A["date"] - t_B["date"]).days)
                if days_diff <= 2:
                    matched_B_indices.add(j)
                    
                    amount = deb_A if deb_A > 0 else cred_A
                    t_A["inter_company"] = amount
                    t_B["inter_company"] = amount
                    
                    ref_A = f"StmtA_{t_A['date'].strftime('%d%b')}_{amount:.0f}"
                    ref_B = f"StmtB_{t_B['date'].strftime('%d%b')}_{amount:.0f}"
                    
                    t_A["inter_company_ref"] = ref_B
                    t_B["inter_company_ref"] = ref_A
                    
                    desc_A = t_A['narration'][:25].replace('\n', ' ')
                    desc_B = t_B['narration'][:25].replace('\n', ' ')
                    
                    matched_pairs.append(
                        f"Pair: [{t_A['date'].strftime('%d-%m-%Y')} StmtA ({desc_A}) ↔ {t_B['date'].strftime('%d-%m-%Y')} StmtB ({desc_B}) Amount: {amount:.2f}]"
                    )
                    break
                    
    return txns_A, txns_B, matched_pairs


def summarize_combined(txns_A, txns_B=None):
    """
    Generate a combined summary table. Month-wise external credits and debits exclude inter-company transactions.
    """
    import pandas as pd
    from excel.exporter import to_dataframe
    
    df_A = to_dataframe(txns_A)
    if txns_B:
        df_B = to_dataframe(txns_B)
        combined_df = pd.concat([df_A, df_B], ignore_index=True)
    else:
        combined_df = df_A
        
    if combined_df.empty:
        return []
        
    month_labels = (
        combined_df[["Year", "Month", "MonthLabel"]]
        .drop_duplicates()
        .sort_values(["Year", "Month"])["MonthLabel"]
        .tolist()
    )
    
    summary_rows = []
    for label in month_labels:
        month_df = combined_df[combined_df["MonthLabel"] == label]
        
        def sum_type(t, col):
            val = month_df.loc[month_df["Type"] == t, col].sum()
            return round(float(val), 2)
            
        raw_credit = sum_type("Credit", "Credit")
        raw_debit = sum_type("Debit", "Debit")
        
        # Inter-company logic
        ic_credit_sum = 0.0
        ic_debit_sum = 0.0
        if "inter_company" in month_df.columns:
            ic_credit_sum = round(float(month_df.loc[month_df["Type"] == "Credit", "inter_company"].sum()), 2)
            ic_debit_sum = round(float(month_df.loc[month_df["Type"] == "Debit", "inter_company"].sum()), 2)
            
        ic_total = round(ic_credit_sum + ic_debit_sum, 2)

        ext_credit = max(0.0, round(raw_credit - ic_credit_sum, 2))
        ext_debit = max(0.0, round(raw_debit - ic_debit_sum, 2))
        
        summary_rows.append({
            "Month": label,
            "Credit": ext_credit,
            "Debit": ext_debit,
            "Credit Charge": sum_type("Credit Charge", "Credit"),
            "Debit Charge": sum_type("Debit Charge", "Debit"),
            "Credit Interest": sum_type("Credit Interest", "Credit"),
            "Debit Interest": sum_type("Debit Interest", "Debit"),
            "Inter-Company Transactions": ic_total,
            "Transaction Count": len(month_df),
        })
        
    totals = {"Month": "TOTAL (FY)"}
    for key in ["Credit", "Debit", "Credit Charge", "Debit Charge", "Credit Interest", "Debit Interest", "Inter-Company Transactions"]:
        totals[key] = round(sum(r[key] for r in summary_rows), 2)
    totals["Transaction Count"] = sum(r["Transaction Count"] for r in summary_rows)
    summary_rows.append(totals)
    
    return summary_rows


@app.route("/")
def index():
    return app.send_static_file("index.html")


# Serve manifest.json explicitly
@app.route("/manifest.json")
def manifest():
    return app.send_static_file("manifest.json")


@app.route("/api/analyze", methods=["POST"])
def analyze():
    cleanup_old_uploads()

    forced_bank = request.form.get("bank")
    if forced_bank == "auto":
        forced_bank = None
    if forced_bank and forced_bank not in PARSERS:
        return jsonify({"error": f"Unsupported bank '{forced_bank}'."}), 400

    inter_company_keywords = (request.form.get("inter_company_keywords") or "").strip()
    job_id = uuid.uuid4().hex[:10]

    # We will collect statements to process
    statements_data = [] # List of tuples: (bank_key, bank_display_name, raw_txns, printed_totals)
    unreconciled_logs_all = []
    reconciliation_status = "pass"
    verification_warnings = []

    files = request.files.getlist("statement")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "Please select a bank statement PDF file."}), 400

    files = [f for f in files if f.filename != ""]
    if len(files) > 2:
        return jsonify({"error": "You can upload a maximum of 2 statement PDF files for inter-company matching."}), 400

    password = request.form.get("password") or None

    for file in files:
        ext = os.path.splitext(file.filename)[1].lower()
        if ext != ".pdf":
            return jsonify({"error": f"File '{file.filename}' is not a PDF. Only PDF statements (.pdf) are supported."}), 400

        file_path = os.path.join(UPLOAD_DIR, f"{job_id}_{file.filename}")
        file.save(file_path)

        try:
            bank_key, bank_display_name, txns = parse_statement(file_path, forced_bank=forced_bank, password=password)
            printed_totals = extract_printed_totals_from_pdf(file_path)

            if not txns:
                return jsonify({"error": f"File '{file.filename}': Could not extract transactions."}), 422

            # Verify balance chain and auto-correct amounts
            status, unreconciled_logs, verified_totals, v_warn = reconcile_transactions(txns)
            if status == "fail":
                reconciliation_status = "fail"
            if unreconciled_logs:
                unreconciled_logs_all.extend([f"[{file.filename}] {log}" for log in unreconciled_logs])
            if v_warn:
                verification_warnings.append(f"File '{file.filename}': {v_warn}")

            # Compare printed totals
            raw_credit_sum = sum(t.get("credit") or 0.0 for t in txns)
            raw_debit_sum = sum(t.get("debit") or 0.0 for t in txns)
            if printed_totals.get("credit") is not None:
                if abs(raw_credit_sum - printed_totals["credit"]) > 0.02:
                    verification_warnings.append(
                        f"File '{file.filename}': Printed Total Credits ({printed_totals['credit']:.2f}) does not match parsed credits sum ({raw_credit_sum:.2f})"
                    )
            if printed_totals.get("debit") is not None:
                if abs(raw_debit_sum - printed_totals["debit"]) > 0.02:
                    verification_warnings.append(
                        f"File '{file.filename}': Printed Total Debits ({printed_totals['debit']:.2f}) does not match parsed debits sum ({raw_debit_sum:.2f})"
                    )
            
            statements_data.append((bank_key, bank_display_name, txns, printed_totals))
        except Exception as e:
            return jsonify({"error": f"Failed to parse '{file.filename}': {str(e)}"}), 500
        finally:
            if os.path.exists(file_path):
                os.remove(file_path)

    if not statements_data:
        return jsonify({"error": "No statement was parsed successfully."}), 400

    # Match inter-company transactions if there are 2 statements
    matched_pairs = []
    if len(statements_data) == 2:
        txns_A = statements_data[0][2]
        txns_B = statements_data[1][2]
        txns_A, txns_B, matched_pairs = find_inter_company_transactions(txns_A, txns_B)

        # Classify (flag types & inter-company — do NOT remove any transactions)
        classify_transactions(txns_A, skip_keyword_intercompany=True)
        classify_transactions(txns_B, skip_keyword_intercompany=True)

        if not txns_A and not txns_B:
            return jsonify({"error": "No transactions found in either statement."}), 422

        combined_summary = summarize_combined(txns_A, txns_B)

        xlsx_name = f"{job_id}_consolidated.xlsx"
        xlsx_path = os.path.join(UPLOAD_DIR, xlsx_name)
        bank_name_str = f"Consolidated ({statements_data[0][1]} & {statements_data[1][1]})"
        export_to_excel(txns_A, xlsx_path, transactions_B=txns_B,
                        matched_pairs=matched_pairs,
                        unreconciled_logs=unreconciled_logs_all,
                        bank_name=bank_name_str)

        bank_name = bank_name_str
        all_txns_flat = txns_A + txns_B
        total_txns_count = len(all_txns_flat)
    else:
        # Single statement
        bank_key, bank_display_name, txns, _ = statements_data[0]

        # Classify (flag types & inter-company — do NOT remove any transactions)
        classify_transactions(txns, inter_company_keywords=inter_company_keywords, skip_keyword_intercompany=False)

        if not txns:
            return jsonify({"error": "No transactions were parsed from the statement."}), 422

        combined_summary = summarize_combined(txns)

        xlsx_name = f"{job_id}_monthwise.xlsx"
        xlsx_path = os.path.join(UPLOAD_DIR, xlsx_name)
        export_to_excel(txns, xlsx_path, matched_pairs=[],
                        unreconciled_logs=unreconciled_logs_all,
                        bank_name=bank_display_name)

        bank_name = bank_display_name
        all_txns_flat = txns
        total_txns_count = len(txns)

    # ---- Opening / Closing balance ----
    def _opening_balance(txn_list):
        for t in txn_list:
            if t.get("balance") is not None:
                return t["balance"]
        return None

    def _closing_balance(txn_list):
        for t in reversed(txn_list):
            if t.get("balance") is not None:
                return t["balance"]
        return None

    opening_bal = _opening_balance(all_txns_flat)
    closing_bal = _closing_balance(all_txns_flat)

    # ---- Serialize transactions for frontend ----
    def serialize_txns(txns):
        result = []
        for idx, t in enumerate(txns, start=1):
            result.append({
                "s_no": idx,
                "date": t["date"].strftime("%d-%m-%Y") if hasattr(t.get("date"), "strftime") else str(t.get("date", "")),
                "narration": t.get("narration") or "",
                "type": t.get("type") or "Other",
                "debit": t.get("debit") or 0.0,
                "credit": t.get("credit") or 0.0,
                "balance": t.get("balance"),
                "classification": t.get("classification") or ("Inter-Company" if t.get("is_inter_company") else "Regular"),
                "is_inter_company": t.get("is_inter_company", False),
                "inter_company": t.get("inter_company", 0.0),
            })
        return result

    all_txns_serialized = serialize_txns(all_txns_flat)

    # ---- Inter-company summary ----
    ic_txns = [t for t in all_txns_serialized if t["is_inter_company"]]
    ic_summary = {
        "count": len(ic_txns),
        "total_debit": round(sum(t["debit"] for t in ic_txns), 2),
        "total_credit": round(sum(t["credit"] for t in ic_txns), 2),
    }

    return jsonify({
        "bank": bank_name,
        "transaction_count": total_txns_count,
        "download_url": f"/api/download/{xlsx_name}",
        "summary": combined_summary,
        "transactions": all_txns_serialized,
        "inter_company_transactions": ic_txns,
        "inter_company_summary": ic_summary,
        "opening_balance": opening_bal,
        "closing_balance": closing_bal,
        "reconciliation_status": reconciliation_status,
        "unreconciled_transactions": unreconciled_logs_all,
        "inter_company_matches": matched_pairs,
        "verification_warnings": verification_warnings
    })


@app.route("/api/download/<path:filename>")
def download(filename):
    if not filename.endswith(".xlsx") or "/" in filename or "\\" in filename:
        return jsonify({"error": "Invalid filename."}), 400
    response = send_from_directory(UPLOAD_DIR, filename, as_attachment=True,
                                    download_name="Bank_Statement_Analysis.xlsx")
    response.headers["Content-Disposition"] = 'attachment; filename="Bank_Statement_Analysis.xlsx"'
    response.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return response


if __name__ == "__main__":
    app.run(host="0.0.0.0", debug=True, port=5000)
