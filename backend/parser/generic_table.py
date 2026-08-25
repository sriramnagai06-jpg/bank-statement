"""
Generic grid-table statement parser.

Used as the base for banks whose PDFs export as real PDF tables
(rows/columns pdfplumber can detect directly), unlike Canara's
text-based layout. This covers most other major Indian banks, but
each bank's exact header wording differs, so `column_aliases` can be
extended per-bank when a real sample statement is available to test
against.

IMPORTANT: this generic parser has NOT been verified against a real
SBI / HDFC / ICICI / Axis statement (no sample was available at build
time). If it returns zero transactions or misclassifies debit/credit,
send a real sample statement so the column aliases and layout
assumptions can be corrected.
"""

import re
from datetime import datetime

import pdfplumber

DEFAULT_COLUMN_ALIASES = {
    "date": [
        "date", "txn date", "txn. date", "tran date", "tran. date", "transaction date",
        "value date", "value dt", "posting date", "date & time", "post date", "trans date",
    ],
    "narration": [
        "narration", "description", "particulars", "details", "remarks",
        "transaction remarks", "transaction details", "narration/description",
        "narration / description", "transaction description", "tran details", "txndetails",
    ],
    "amount": [
        "amount", "txn amount", "tran amount", "transaction amount", "amt", "amount(inr)", "amount (inr)",
        "amount(rs)", "amount (rs.)", "amount (rs)", "amount(rs.)", "transaction amt", "tran amt",
    ],
    "type": [
        "dr/cr", "cr/dr", "type", "d/c", "dr / cr", "cr / dr", "txn type", "indicator", "cr/dr indicator", "dr/cr indicator",
    ],
    "debit": [
        "debit", "withdrawal", "withdrawals", "withdrawal amt", "withdrawal amount", "withdrawal amt.",
        "dr", "dr.", "debit amount", "withdrawal amount (inr )", "withdrawal amount (inr)",
        "debit (inr)", "debit(inr)", "withdrawal(dr)", "withdrawal (dr)", "withdrawal(dr.)", "withdrawal (dr.)",
        "debit (rs.)", "debit (rs)", "debit amt", "withdrawal(inr)", "withdrawal amt(inr)", "withdrawal(rs.)",
    ],
    "credit": [
        "credit", "deposit", "deposits", "deposit amt", "deposit amount", "deposit amt.",
        "cr", "cr.", "credit amount", "deposit amount (inr )", "deposit amount (inr)",
        "credit (inr)", "credit(inr)", "deposit(cr)", "deposit (cr)", "deposit(cr.)", "deposit (cr.)",
        "credit (rs.)", "credit (rs)", "credit amt", "deposit(inr)", "deposit amt(inr)", "deposit(rs.)",
    ],
    "balance": [
        "balance", "closing balance", "available balance", "balance amt", "balance amount",
        "balance (inr )", "balance (inr)", "balance(inr)", "balance (rs.)", "balance (rs)", "closing bal",
        "balance(dr./cr.)", "balance (dr./cr.)", "balance(dr/cr)", "balance (dr/cr)", "balance(inr.)",
    ],
}

DATE_FORMATS = [
    "%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y",
    "%d %b %Y", "%d-%b-%Y", "%d/%b/%Y", "%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y",
    "%d %b %y", "%d-%b-%y", "%d/%b/%y",
    "%d/%m/%Y %H:%M:%S", "%d-%m-%Y %H:%M:%S", "%d/%m/%Y %I:%M:%S %p",
]


def _normalize_header(cell):
    if cell is None:
        return ""
    return re.sub(r"\s+", " ", str(cell)).strip().lower()


def _map_columns(header_row, column_aliases):
    mapping = {}
    for idx, cell in enumerate(header_row):
        norm = _normalize_header(cell)
        if not norm:
            continue
        for std_name, aliases in column_aliases.items():
            if std_name in mapping:
                continue
            if norm in aliases or any(a in norm for a in aliases):
                mapping[std_name] = idx
                break
    return mapping


def _parse_amount(value):
    if value is None:
        return 0.0
    s = str(value).strip()
    if not s or s in ("", "-", "--", "None", "nan"):
        return 0.0

    s = s.replace(",", "").replace("\u20b9", "").replace("Rs.", "").replace("Rs", "").replace("INR", "").strip()
    match = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    if match:
        try:
            return abs(float(match.group(0)))
        except ValueError:
            return 0.0
    return 0.0


def _parse_date(value):
    if value is None:
        return None
    s = str(value).strip()
    # Strip any extra noise / trailing times
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    # Try first word if multi-word date
    parts = s.split()
    if len(parts) > 1:
        for fmt in DATE_FORMATS:
            try:
                return datetime.strptime(parts[0], fmt)
            except ValueError:
                pass
    return None


def _extract_from_tables(pdf, aliases, table_settings=None):
    results = []
    col_map = None

    for page in pdf.pages:
        tables = page.extract_tables(table_settings) if table_settings else page.extract_tables()
        if not tables:
            continue

        for table in tables:
            if not table:
                continue

            start_row = 0
            # Scan rows to locate header row
            for r_idx in range(min(10, len(table))):
                header_map = _map_columns(table[r_idx], aliases)
                if "date" in header_map and ("debit" in header_map or "credit" in header_map or "balance" in header_map or "amount" in header_map):
                    col_map = header_map
                    start_row = r_idx + 1
                    break

            if col_map is None:
                continue

            max_idx = max(col_map.values())
            for row in table[start_row:]:
                if not row or len(row) <= max_idx:
                    continue

                dt = _parse_date(row[col_map.get("date")]) if "date" in col_map else None
                narration = str(row[col_map["narration"]]) if "narration" in col_map and row[col_map["narration"]] is not None else ""
                
                debit_raw = str(row[col_map["debit"]]) if "debit" in col_map and row[col_map["debit"]] is not None else ""
                credit_raw = str(row[col_map["credit"]]) if "credit" in col_map and row[col_map["credit"]] is not None else ""
                debit = _parse_amount(debit_raw)
                credit = _parse_amount(credit_raw)
                balance = _parse_amount(row[col_map["balance"]]) if "balance" in col_map else None

                # If single amount column exists
                if debit == 0.0 and credit == 0.0 and "amount" in col_map:
                    amt_raw = str(row[col_map["amount"]] or "")
                    amt_val = _parse_amount(amt_raw)
                    type_str = str(row[col_map["type"]] or "").lower() if "type" in col_map else ""
                    
                    if "cr" in type_str or "credit" in type_str or " cr" in amt_raw.lower() or "(cr)" in amt_raw.lower():
                        credit = amt_val
                    elif "dr" in type_str or "debit" in type_str or " dr" in amt_raw.lower() or "(dr)" in amt_raw.lower():
                        debit = amt_val
                    elif any(w in narration.lower() for w in ["credit", "deposit", "interest", "salary", "rec"]):
                        credit = amt_val
                    else:
                        debit = amt_val

                if dt is None:
                    # Multi-line narration row continuation
                    if results and narration.strip():
                        results[-1]["narration"] += " " + narration.strip().replace("\n", " ")
                    continue

                results.append({
                    "date": dt,
                    "narration": (narration or "").strip().replace("\n", " "),
                    "debit": debit,
                    "credit": credit,
                    "balance": balance,
                })

    return results


def parse_generic(pdf_path, column_aliases=None, password=None):
    """Return a list of standardized transaction dicts using pdfplumber's
    table detection with multiple fallback strategies."""
    aliases = {**DEFAULT_COLUMN_ALIASES}
    if column_aliases:
        for k, v in column_aliases.items():
            aliases[k] = list(set(aliases.get(k, []) + v))

    try:
        with pdfplumber.open(pdf_path, password=password) as pdf:
            # Strategy 1: Standard line-based table extraction
            results = _extract_from_tables(pdf, aliases, table_settings=None)
            if results:
                return results

            # Strategy 2: Text-based table extraction (for borderless tables like BOB)
            results = _extract_from_tables(pdf, aliases, table_settings={"vertical_strategy": "text", "horizontal_strategy": "text"})
            if results:
                return results

            # Strategy 3: Lines + text hybrid
            results = _extract_from_tables(pdf, aliases, table_settings={"vertical_strategy": "lines", "horizontal_strategy": "text"})
            if results:
                return results
    except Exception:
        pass

    return []
