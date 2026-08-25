"""
Detects which bank issued a statement PDF by scanning the first couple
of pages for identifying text (bank name, IFSC prefix, etc).
"""

import re

import pdfplumber

# Order matters only in that first match wins; keywords are chosen to
# avoid collisions with each other.
BANK_SIGNATURES = [
    ("canara", [r"canara\s+bank", r"\bcnrb\b"]),
    ("sbi", [r"state\s+bank\s+of\s+india", r"\bsbin\b", r"\bsbi\b"]),
    ("hdfc", [r"hdfc\s+bank", r"\bhdfc\d", r"\bhdfc0\b"]),
    ("icici", [r"icici\s+bank", r"\bicic\b"]),
    ("axis", [r"axis\s+bank", r"\butib\b"]),
    ("pnb", [r"punjab\s+national\s+bank", r"\bpunb\b"]),
    ("bob", [r"bank\s+of\s+baroda", r"\bbarb\b"]),
    ("kotak", [r"kotak\s+mahindra", r"\bkkbk\b"]),
    ("indusind", [r"indusind\s+bank", r"\bindb\b"]),
    ("union", [r"union\s+bank\s+of\s+india", r"\bubin\b"]),
    ("idfc", [r"idfc\s+first\s+bank", r"\bidfb\b"]),
    ("yes", [r"yes\s+bank", r"\byesb\b"]),
    ("boi", [r"bank\s+of\s+india", r"\bbkid\b"]),
    ("cbi", [r"central\s+bank\s+of\s+india", r"\bcbin\b"]),
    ("iob", [r"indian\s+overseas\s+bank", r"\bioba\b"]),
    ("uco", [r"uco\s+bank", r"\bucba\b"]),
    ("federal", [r"federal\s+bank", r"\bfdrl\b"]),
    ("southindian", [r"south\s+indian\s+bank", r"\bsibl\b"]),
    ("indian", [r"indian\s+bank", r"\bidib\b"]),
]


def detect_bank(file_path, password=None):
    """Detect which bank issued a statement PDF or Excel by scanning file/text.
    Return one of the registered banks (like 'kvb') or 'unknown'.
    """
    file_path_lower = file_path.lower()
    if file_path_lower.endswith(".xlsx") or file_path_lower.endswith(".xls"):
        if "kvb" in file_path_lower or "karur" in file_path_lower:
            return "kvb"
        try:
            import pandas as pd
            import io
            with open(file_path, "rb") as f:
                excel_data = f.read()
            xl = pd.ExcelFile(io.BytesIO(excel_data))
            for sheet in xl.sheet_names[:2]:
                df = pd.read_excel(io.BytesIO(excel_data), sheet_name=sheet)
                for col in df.columns:
                    if "kvb" in str(col).lower() or "karur" in str(col).lower():
                        xl.close()
                        return "kvb"
                    for val in df[col].head(10).values:
                        if "kvb" in str(val).lower() or "karur" in str(val).lower():
                            xl.close()
                            return "kvb"
            xl.close()
        except Exception:
            pass
        return "kvb"

    text = ""
    with pdfplumber.open(file_path, password=password) as pdf:
        for page in pdf.pages[:2]:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"

    text_lower = text.lower()

    for bank_name, patterns in BANK_SIGNATURES:
        for pattern in patterns:
            if re.search(pattern, text_lower):
                return bank_name

    return "unknown"


def detect_bank_from_text(text):
    """Detect bank from raw text content."""
    if not text:
        return "unknown"
    text_lower = text.lower()
    for bank_name, patterns in BANK_SIGNATURES:
        for pattern in patterns:
            if re.search(pattern, text_lower):
                return bank_name
    return "unknown"


def extract_account_holder_name(file_path=None, text_content=None, password=None):
    """
    Extract the customer / account holder name from statement text, PDF header, or Excel.
    Returns cleaned name string or None if not found.
    """
    raw_text = ""
    if text_content:
        raw_text = text_content[:5000]
    elif file_path:
        file_path_lower = file_path.lower()
        if file_path_lower.endswith(".xlsx") or file_path_lower.endswith(".xls"):
            try:
                import pandas as pd
                import io
                with open(file_path, "rb") as f:
                    excel_data = f.read()
                xl = pd.ExcelFile(io.BytesIO(excel_data))
                for sheet in xl.sheet_names[:1]:
                    df = pd.read_excel(io.BytesIO(excel_data), sheet_name=sheet, nrows=15, header=None)
                    for _, row in df.iterrows():
                        row_str = " ".join([str(v) for v in row.values if pd.notna(v)])
                        raw_text += row_str + "\n"
                xl.close()
            except Exception:
                pass
        else:
            try:
                with pdfplumber.open(file_path, password=password) as pdf:
                    for page in pdf.pages[:2]:
                        page_text = page.extract_text()
                        if page_text:
                            raw_text += page_text + "\n"
            except Exception:
                pass

    if not raw_text:
        return None

    # Blacklist of words that shouldn't be considered names
    BLACKLIST = {
        "statement", "account", "bank", "canara", "sbi", "hdfc", "icici", "axis", "kvb",
        "savings", "current", "balance", "summary", "particulars", "branch", "ifsc", "address",
        "period", "from", "to", "date", "page", "debit", "credit", "transaction", "nomination",
        "registered", "email", "mobile", "phone", "pan", "cif", "micr", "currency", "inr"
    }

    NAME_PATTERNS = [
        # Pattern 1: Customer Name: / Account Holder Name: / Name:
        re.compile(r"(?:customer\s*name|account\s*holder(?:\s*name)?|acc\s*holder(?:\s*name)?|a/c\s*holder(?:\s*name)?|a/c\s*name|account\s*name|account\s*title|name\s*of\s*(?:the\s*)?account\s*holder|account\s*of)\s*[:\-]?\s*([A-Za-z\.\,\'\s\&\-\/]+)", re.IGNORECASE),
        # Pattern 2: Name : Mr./Mrs./Ms./M/s. John Doe
        re.compile(r"(?:^|\n)\s*name\s*[:\-]?\s*(?:mr\.?|mrs\.?|ms\.?|dr\.?|m/s\.?|shri\.?|smt\.?)\s*([A-Za-z\.\,\'\s\&\-\/]+)", re.IGNORECASE),
        # Pattern 3: Line starting with Salutation Mr. / Mrs. / M/s.
        re.compile(r"(?:^|\n)\s*(?:mr\.?|mrs\.?|ms\.?|dr\.?|m/s\.?|shri\.?|smt\.?)\s+([A-Za-z\.\,\'\s\&\-\/]{3,50})", re.IGNORECASE),
        # Pattern 4: Simple Name : John Doe (at beginning of a line)
        re.compile(r"(?:^|\n)\s*name\s*[:\-]\s*([A-Za-z\.\,\'\s\&\-\/]{3,50})", re.IGNORECASE),
    ]

    for pat in NAME_PATTERNS:
        match = pat.search(raw_text)
        if match:
            candidate = match.group(1).strip()
            # Split candidate if multi-line or contains delimiters like tabs or multiple spaces
            candidate = candidate.split("\n")[0].split("\t")[0].strip()
            # Remove trailing numbers, account details, colons, or noise
            candidate = re.split(r"\b(?:a/c|acc|no|num|number|address|branch|ifsc|cif|pan|mobile|ph|dt|date|from|to|page)\b", candidate, flags=re.IGNORECASE)[0].strip()
            candidate = re.sub(r"[0-9#\*\:\;]+", "", candidate).strip(" ,.-/")
            # Strip salutations (Mr., Mrs., M/s., etc.)
            candidate = re.sub(r"^(?:mr\.?|mrs\.?|ms\.?|dr\.?|m/s\.?|shri\.?|smt\.?)\s+", "", candidate, flags=re.IGNORECASE).strip(" ,.-/")
            
            # Validation
            words = [w for w in candidate.split() if w.strip()]
            if 1 <= len(words) <= 6 and 2 <= len(candidate) <= 60:
                # Check blacklist
                first_word_lower = words[0].lower()
                if first_word_lower not in BLACKLIST and candidate.lower() not in BLACKLIST:
                    return candidate.title()

    return None

