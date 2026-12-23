import io
import math
import re
from datetime import date, datetime, timedelta

import pandas as pd
import streamlit as st
from openpyxl import Workbook

st.set_page_config(page_title="XDAYS SL Export Direct", layout="wide")
st.title("DRR Export Direct")
st.markdown(
    "Upload one raw Export file, confirm the date order in **Step 2**, "
    "then download the standardized 51-header DRR. Dropped columns are "
    "always listed — never silent."
)
# Legibility pass (2026-09-16): larger step headers, high-contrast
# uploader + download button, readable status text on the light theme.
st.markdown(
    """
    <style>
    .stSubheader { font-size: 1.25rem; font-weight: 700; }
    section[data-testid="stFileUploader"] {
        border: 2px dashed #166b44;
        border-radius: 0.75rem;
        padding: 1rem;
        background: #f4f1e6;
    }
    .stButton > button[kind="primary"], .stDownloadButton > button {
        font-size: 1rem;
        font-weight: 700;
        padding: 0.6rem 1.5rem;
    }
    [data-testid="stStatusWidget"], .stAlert { font-size: 0.95rem; }
    </style>
    """,
    unsafe_allow_html=True,
)
st.markdown("---")

# ── Canonical standardized DRR headers (51, exact order) ─────────────────────
EXPECTED_HEADERS = [
    "S.No", "Date", "Time", "Debtor", "Account No.", "Card No.", "Service No.",
    "DPD", "Call Status", "Status", "Remark", "Remark By", "Remark Type",
    "Field Visit Date", "Collector", "Client", "Product Description", "Product Type",
    "Batch No", "Account Type", "Relation", "PTP Amount", "PTP Date", "Next Call",
    "Claim Paid Amount", "Claim Paid Date", "Dialed Number", "Days Past Write Off",
    "Balance", "Contact Type", "Cycle", "Old IC", "I.C Issue Date", "Bank Code",
    "Over Limit Amount", "Min Payment", "Due Date", "Monthly Installment",
    "30 Days", "MIA", "Area", "Call Duration", "Talk Time Duration", "Debtor ID",
    "Black Case No.", "Red Case No.", "Court Name", "Lawyer", "Legal Stage",
    "Legal Status", "Next Legal Follow up"
]

# ── Date-typed standard headers (closed list per spec) ───────────────────────
DATE_COLUMNS = [
    "Date",
    "Field Visit Date",
    "PTP Date",
    "Next Call",
    "Claim Paid Date",
    "I.C Issue Date",
    "Due Date",
]
DATE_SET = set(DATE_COLUMNS)

# ── Amount/balance columns where comma-grouped text becomes numbers ──────────
AMOUNT_COLUMNS = [
    "PTP Amount",
    "Claim Paid Amount",
    "Balance",
    "Over Limit Amount",
    "Min Payment",
    "Monthly Installment",
]
AMOUNT_SET = set(AMOUNT_COLUMNS)

# ── PL XDAYS filter rules (optional, case-insensitive) ──────────────────────
# Remark rows are dropped when the text *contains* a CONTAINS phrase or
# *starts with* a STARTS phrase. Status rows are dropped on an exact match
# (after strip + lowercase) against the list below, plus any blank status.
PL_XDAYS_REMARK_CONTAINS = [
    "new assignment",
]
PL_XDAYS_REMARK_STARTS = [
    "new contact details",
    "system auto update remarks",
]
PL_XDAYS_STATUS_TO_REMOVE = [
    "new",
    "abort",
    "locked",
    "reactive",
    "sms failed",
    "sms replied",
    "sms reply",
    "sms sent",
    "unlocked",
    "payment - cured",
    "ptp - self cured",
]

# ── VISMIN filter rules (optional, case-insensitive) ────────────────────────
# Remark rows are dropped when the text *contains* a listed phrase. Remark By
# rows are dropped on an exact whole-cell match. Blank Status rows are dropped
# for every Remark Type (stage runs only when the input actually mapped a
# Status column). The NEG VIA CALL Status rule is scoped to Predictive Remark
# Type rows only: NEG VIA CALL statuses other than the 3 kept values are
# dropped; non-Predictive rows pass that stage untouched. (Emoji are stripped
# from the Remark column on every run — see convert_export_direct — not only
# under VISMIN.)
VISMIN_REMARK_PHRASES_TO_REMOVE = [
    "sub special status change",
    "updates when case reassign to another collector",
    "system auto update remarks for pd",
]
VISMIN_REMARK_BY_TO_REMOVE = {
    "fcburi",
    "genefel",
    "sheena",
    "rradaya",
    "nvbenitez",
    "cnocon",
    "rcarela",
    "system",
    "jngallardo",
    "rmmaynigo",
    "zmontano",
}
VISMIN_STATUS_RULE_REMARK_TYPE = "predictive"
VISMIN_NEG_KEEP_CONTAINS = [
    "neg via call - moved out (mo)",
    "neg via call - no longer connected (nlc)",
    "neg via call - no such person (nsp)",
]
# CC rows are identified solely by Account No. length (15 or 16 digits,
# measured after clean_account_no normalization). When VISMIN is on, a
# 15-digit CC account is padded to 16 digits and CC rows whose Status
# exactly matches a listed value (strip + lowercase) are dropped.
VISMIN_CC_ACCOUNT_LENGTHS = {15, 16}
VISMIN_CC_STATUS_TO_REMOVE = {
    "locked",
    "confirmed",
    "unlocked",
    "abort",
    "reactive",
    "bp",
}

EXCEL_EPOCH = date(1899, 12, 30)


# ── Header auto-match ────────────────────────────────────────────────────────
def normalize_header(header):
    """Lowercase + drop separators so variants map to one standard header."""
    return re.sub(r"[.\s_\-/()#]+", "", str(header if header is not None else "").strip().lower())


def build_header_map(input_columns):
    """Map any input headers to the 51 canonical headers.

    Returns (standard_to_input, dropped, mapped):
    - standard_to_input: canonical header -> first matching input column (or missing).
    - dropped: input columns with no canonical match.
    - mapped: canonical headers matched, in canonical order.
    """
    by_normalized = {}
    for std in EXPECTED_HEADERS:
        by_normalized.setdefault(normalize_header(std), std)

    standard_to_input = {}
    dropped = []
    for col in input_columns:
        name = "" if col is None else str(col)
        if name.strip() == "":
            continue
        std = by_normalized.get(normalize_header(name))
        if std is None:
            if name not in dropped:
                dropped.append(name)
        elif std not in standard_to_input:
            standard_to_input[std] = name
        elif standard_to_input[std] != name and name not in dropped:
            dropped.append(name)

    mapped = [h for h in EXPECTED_HEADERS if h in standard_to_input]
    return standard_to_input, dropped, mapped


# ── Formula defuse ───────────────────────────────────────────────────────────
def defuse_cell_value(raw):
    """Turn formula-looking cells into static values. Never returns a formula.

    Returns (value, was_formula).
    """
    if raw is None:
        return None, False
    try:
        if pd.isna(raw):
            return None, False
    except (TypeError, ValueError):
        pass
    if isinstance(raw, bool):
        return raw, False
    if isinstance(raw, (datetime, date)):
        return raw, False
    if type(raw).__name__ == "Timestamp":
        try:
            return raw.date(), False
        except (ValueError, TypeError, AttributeError):
            return None, False
    if isinstance(raw, (int, float)):
        return raw, False

    text = str(raw).strip()
    if text == "":
        return "", False
    double_quoted = re.match(r'^="([\s\S]*)"$', text)
    if double_quoted:
        return double_quoted.group(1).replace('""', '"'), True
    single_quoted = re.match(r"^='([\s\S]*)'$", text)
    if single_quoted:
        return single_quoted.group(1).replace('""', '"'), True
    if text.startswith("=") and len(text) > 1:
        inner = text[1:].strip()
        if (
            len(inner) >= 2
            and ((inner.startswith('"') and inner.endswith('"'))
                 or (inner.startswith("'") and inner.endswith("'")))
        ):
            inner = inner[1:-1].replace('""', '"')
        return inner, True
    return text, False


# ── Mojibake repair (UTF-8 bytes mis-decoded as cp1252/latin-1) ─────────────
# e.g. "CHâ€™s" -> "CH’s", "cafÃ©" -> "café". Two layers:
#  A) explicit map for common punctuation + full Ã-family accented letters
#     (incl. double-encoded "Ã¢â‚¬â„¢" class per Wikipedia/ftfy references);
#  B) generic encode(cp1252/latin-1)->decode(utf-8) with strict-improvement
#     gate so clean text is never mangled. Idempotent by design.
MOJIBAKE_MAP = [
    # Double-encoded (fix first, longest keys first).
    ("Ã¢â‚¬â„¢", "’"), ("Ã¢â‚¬Å“", "“"), ("Ã¢â‚¬�", "”"),
    ("Ã¢â‚¬â€œ", "–"), ("Ã¢â‚¬â€”", "—"), ("Ã¢â‚¬Â¦", "…"),
    ("ÃƒÂ¢Ã¢â€šÂ¬Ã¢â€žÂ¢", "’"),
    ("Ãƒ©", "é"), ("Ãƒ¨", "è"), ("Ãƒ±", "ñ"),
    # Single-level punctuation / symbols (longest keys first — generic
    # "â€" last so it never splits "â€œ"/"â€“"/"â€”" etc.).
    ("â€™", "’"), ("â€˜", "‘"), ("â€œ", "“"),
    ("â€¹", "‹"), ("â€º", "›"), ("â€“", "–"), ("â€”", "—"),
    ("â€¦", "…"), ("â€¢", "•"), ("â‚¬", "€"), ("âœ”", "✔"),
    ("â€", "”"),
    ("â†’", "→"), ("â†‘", "↑"), ("â†“", "↓"),
    ("Å“", "œ"), ("Å’", "’"),
    ("Â©", "©"), ("Â®", "®"), ("Â°", "°"), ("Â·", "·"),
    # Full Ã-family accented letters (lower + upper).
    ("Ã©", "é"), ("Ã¨", "è"), ("Ãª", "ê"), ("Ã«", "ë"),
    ("Ã¡", "á"), ("Ã ", "à"), ("Ã¢", "â"), ("Ã£", "ã"),
    ("Ã¤", "ä"), ("Ã¥", "å"), ("Ã§", "ç"),
    ("Ã±", "ñ"), ("Ã³", "ó"), ("Ã²", "ò"), ("Ã´", "ô"),
    ("Ãµ", "õ"), ("Ã¶", "ö"), ("Ãº", "ú"), ("Ã¹", "ù"),
    ("Ã»", "û"), ("Ã¼", "ü"), ("Ã½", "ý"), ("Ã¿", "ÿ"),
    ("Ã‰", "É"), ("Ãˆ", "È"), ("Ã‘", "Ñ"), ("Ã“", "Ó"),
    ("Ã’", "Ò"), ("Ã”", "Ô"), ("Ã–", "Ö"), ("Ãš", "Ú"),
    ("Ã™", "Ù"), ("Ãœ", "Ü"), ("Ã€", "À"),
    ("ÃŽ", "Î"),
    # Stray nbsp remnant — applied last so real content is rescued first.
    ("Â", ""),
]

_MOJIBAKE_MARKERS = ("â", "Ã", "Â", "Å")


def _mojibake_score(text):
    return sum(text.count(m) for m in _MOJIBAKE_MARKERS)


def fix_mojibake(text):
    """Repair mojibake in a text cell. Returns fixed string (idempotent)."""
    if not isinstance(text, str) or text == "":
        return text
    if not any(m in text for m in _MOJIBAKE_MARKERS):
        return text
    fixed = text
    for _ in range(5):
        prev = fixed
        for bad, good in MOJIBAKE_MAP:
            if bad and bad in fixed:
                fixed = fixed.replace(bad, good)
        # Generic repair for any remaining markers (long-tail coverage).
        if any(m in fixed for m in _MOJIBAKE_MARKERS):
            for enc in ("cp1252", "latin-1"):
                try:
                    cand = fixed.encode(enc).decode("utf-8")
                except (UnicodeError, ValueError):
                    continue
                if _mojibake_score(cand) < _mojibake_score(fixed):
                    fixed = cand
                    break
        if fixed == prev:
            break
    return fixed


# Short reference rows for the UI expander (before -> after).
MOJIBAKE_REFERENCE = [
    {"before": "CHâ€™s", "after": "CH’s"},
    {"before": "â€˜hiâ€™", "after": "‘hi’"},
    {"before": "â€œABCâ€", "after": "“ABC”"},
    {"before": "aâ€“b", "after": "a–b"},
    {"before": "aâ€”b", "after": "a—b"},
    {"before": "cafÃ©", "after": "café"},
    {"before": "seÃ±or", "after": "señor"},
    {"before": "l’humanitÃ©", "after": "l’humanité"},
    {"before": "â€¦", "after": "…"},
    {"before": "â€¢ item", "after": "• item"},
    {"before": "â‚¬100", "after": "€100"},
    {"before": "Ã¢â‚¬â„¢", "after": "’"},
]


# ── Account No. cleaning ─────────────────────────────────────────────────────
def clean_account_no(raw):
    """Digits-only exact-8 rule: 12345678 -> 00000012345678 (text).

    All other lengths pass through untouched (never double-pads).
    Returns (text, padded).
    """
    value, _ = defuse_cell_value(raw)
    if value is None:
        return "", False
    text = str(value).strip()
    if text == "":
        return "", False
    text = re.sub(r"[\s-]+", "", text)
    dot_zero = re.match(r"^(\d+)\.0+$", text)
    if dot_zero:
        text = dot_zero.group(1)
    if re.fullmatch(r"\d{8}", text):
        return "000000" + text, True
    return text, False


# ── Comma amounts ────────────────────────────────────────────────────────────
def parse_comma_amount(text):
    """Parse proper thousands-grouped text ("21,482.51", "-1,000") to float.

    Returns None when the text is not grouped-amount shaped, so IDs and
    free text are never coerced.
    """
    t = str(text).strip()
    if not re.fullmatch(r"-?\d{1,3}(,\d{3})+(\.\d+)?", t):
        return None
    try:
        number = float(t.replace(",", ""))
    except ValueError:
        return None
    return number if math.isfinite(number) else None


# ── Explicit-order date parsing ──────────────────────────────────────────────
def _to_date_or_none(year, month, day):
    try:
        if not (1900 <= year <= 2100 and 1 <= month <= 12 and 1 <= day <= 31):
            return None
        return date(year, month, day)
    except ValueError:
        return None


def parse_date_with_order(raw, order="dmy"):
    """Parse a date explicitly per order — never month-first by accident.

    `10/9/2026` with order="dmy" -> Sep 10; with "mdy" -> Oct 9.
    Excel serials and real dates are order-independent. `0000-00-00…`
    maps to blank. Time suffixes are dropped (date-only output).

    Returns (date|None, ambiguous: bool, blank: bool).
    """
    if raw is None:
        return None, False, True
    try:
        if pd.isna(raw):
            return None, False, True
    except (TypeError, ValueError):
        pass
    if isinstance(raw, bool):
        return None, False, False
    if isinstance(raw, datetime):
        try:
            return raw.date(), False, False
        except (ValueError, TypeError, AttributeError):
            return None, False, False
    if isinstance(raw, date):
        return raw, False, False
    if type(raw).__name__ == "Timestamp":
        try:
            return raw.date(), False, False
        except (ValueError, TypeError, AttributeError):
            return None, False, False
    if isinstance(raw, (int, float)):
        if isinstance(raw, float):
            if math.isnan(raw) or math.isinf(raw):
                return None, False, True
            if not raw.is_integer():
                return None, False, False
            serial = int(raw)
        else:
            serial = raw
        if serial < 1 or serial > 2958465:
            return None, False, False
        return EXCEL_EPOCH + timedelta(days=serial), False, False

    text = str(raw).strip()
    if text == "" or text.lower() in ("nan", "nat", "none"):
        return None, False, True
    if re.match(r"^0{4}-0{2}-0{2}", text):
        return None, False, True

    iso = re.match(r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:[T ].*)?$", text)
    if iso:
        parsed = _to_date_or_none(int(iso.group(1)), int(iso.group(2)), int(iso.group(3)))
        return parsed, False, False

    mdy = re.match(
        r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})"
        r"(?:[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)?$",
        text,
        re.IGNORECASE,
    )
    if not mdy:
        return None, False, False
    first, second = int(mdy.group(1)), int(mdy.group(2))
    year = int(mdy.group(3))
    if len(mdy.group(3)) == 2:
        year += 2000
    ambiguous = 1 <= first <= 12 and 1 <= second <= 12
    month, day = (second, first) if order == "dmy" else (first, second)
    return _to_date_or_none(year, month, day), ambiguous, False


def format_mmddyyyy(value):
    if isinstance(value, datetime):
        value = value.date()
    if not isinstance(value, date):
        return ""
    return f"{value.month:02d}/{value.day:02d}/{value.year:04d}"


# ── File loader (raw text preserved — no month-first coercion) ───────────────
def load_file(uploaded_file):
    file_name = uploaded_file.name.lower()

    if file_name.endswith(".csv"):
        try:
            df = pd.read_csv(
                uploaded_file, dtype=str, keep_default_na=False, na_filter=False,
                encoding="utf-8",
            )
        except UnicodeDecodeError:
            uploaded_file.seek(0)
            df = pd.read_csv(
                uploaded_file, dtype=str, keep_default_na=False, na_filter=False,
                encoding="latin-1",
            )
    elif file_name.endswith(".xlsx"):
        df = pd.read_excel(uploaded_file, engine="openpyxl", dtype=str, na_filter=False)
    elif file_name.endswith(".xls"):
        df = pd.read_excel(uploaded_file, engine="xlrd", dtype=str, na_filter=False)
    else:
        return None

    # Drop blank-named columns; keep the first of any duplicated headers.
    df = df.loc[:, [str(c).strip() != "" for c in df.columns]]
    df = df.loc[:, ~pd.Index([str(c) for c in df.columns]).duplicated(keep="first")]
    return df


# ── PL XDAYS filter matching ─────────────────────────────────────────────────
def _norm_text(val):
    """Strip a cell to a lowercase string; None/NaN become ""."""
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    return str(val).strip().lower()


def pl_xdays_remark_should_remove(val):
    """Drop a row when its Remark matches a PL XDAYS phrase."""
    text = _norm_text(val)
    if text == "":
        return False
    if any(phrase in text for phrase in PL_XDAYS_REMARK_CONTAINS):
        return True
    return any(text.startswith(phrase) for phrase in PL_XDAYS_REMARK_STARTS)


def pl_xdays_status_should_remove(val):
    """Drop a row when its Status is blank or an exact listed value."""
    text = _norm_text(val)
    if text in ("", "(blanks)"):
        return True
    return text in PL_XDAYS_STATUS_TO_REMOVE


# ── VISMIN helpers (emoji + filter matching) ─────────────────────────────────
_EMOJI_RE = re.compile(
    "["
    "\U0001F000-\U0001FAFF"  # pictographs, emoticons, transport, supplemental
    "\u2600-\u26FF"          # misc symbols (sun, star, phone, ...)
    "\u2700-\u27BF"          # dingbats (check marks, crosses, ...)
    "\u2300-\u23FF"          # misc technical (hourglass, watch, ...)
    "\u2B00-\u2BFF"          # arrows/stars supplement
    "\uFE00-\uFE0F"          # variation selectors
    "\u200D"                 # zero-width joiner
    "]+"
)


def strip_emojis(text):
    """Remove emoji/pictograph characters from a string.

    Leftover double spaces left by removal are collapsed and the result
    trimmed; text without emoji is returned unchanged. Non-strings pass
    through untouched.
    """
    if not isinstance(text, str) or text == "":
        return text
    cleaned = _EMOJI_RE.sub("", text)
    if cleaned == text:
        return text
    return re.sub(r"\s+", " ", cleaned).strip()


def vismin_remark_phrase_should_remove(val):
    """Drop a row when its Remark contains a VISMIN phrase."""
    text = _norm_text(val)
    if text == "":
        return False
    return any(phrase in text for phrase in VISMIN_REMARK_PHRASES_TO_REMOVE)


def vismin_remark_by_should_remove(val):
    """Drop a row when its Remark By exactly matches a VISMIN entry."""
    return _norm_text(val) in VISMIN_REMARK_BY_TO_REMOVE


def vismin_blank_status_should_remove(status_val):
    """Drop a row when its Status is blank, for any Remark Type.

    Blank means "" after strip/lowercase (None/NaN and whitespace-only
    included) or the literal "(blanks)" label; applied only when the input
    mapped a Status column (see convert_export_direct).
    """
    return _norm_text(status_val) in ("", "(blanks)")


def vismin_status_should_remove(remark_type_val, status_val):
    """Drop a Predictive row with blank or non-kept NEG VIA CALL Status.

    Applies only when Remark Type contains "predictive" (case-insensitive);
    non-Predictive rows are always kept by this stage. In
    convert_export_direct, blank Predictive rows are already removed by the
    earlier all-Remark-Types blank stage, so this stage effectively handles
    the non-kept NEG VIA CALL values.
    """
    if VISMIN_STATUS_RULE_REMARK_TYPE not in _norm_text(remark_type_val):
        return False
    text = _norm_text(status_val)
    if text in ("", "(blanks)"):
        return True
    if "neg via call" in text:
        return not any(keep in text for keep in VISMIN_NEG_KEEP_CONTAINS)
    return False


def is_vismin_cc_account(val):
    """True when a cleaned Account No. is all digits, 15 or 16 long."""
    if val is None:
        return False
    text = str(val).strip()
    return bool(re.fullmatch(r"\d+", text)) and len(text) in VISMIN_CC_ACCOUNT_LENGTHS


def vismin_cc_status_should_remove(account_val, status_val):
    """Drop a CC row when its Status exactly matches a CC-listed value."""
    return is_vismin_cc_account(account_val) and (
        _norm_text(status_val) in VISMIN_CC_STATUS_TO_REMOVE
    )


# ── Core conversion ──────────────────────────────────────────────────────────
def convert_export_direct(
    df_raw, date_order="dmy", apply_pl_xdays_filter=False, apply_vismin_filter=False
):
    """Standardize any-header input into the 51-header DRR.

    Emoji are always stripped from the Remark column (after mojibake
    repair, before any filter stage). When `apply_pl_xdays_filter` is True,
    rows matching the PL XDAYS Remark or Status rules are dropped. When
    `apply_vismin_filter` is True, rows matching the VISMIN Remark phrase /
    Remark By / blank-Status (all Remark Types) / scoped-Status rules are
    dropped, 15-digit CC accounts (Account No. 15/16 digits) are padded to
    16 digits, and CC rows with a listed Status are dropped. Both filters
    can combine; each returns a per-reason breakdown in the report.
    Mojibake repair always runs. Otherwise the output is standardize-only.

    Returns (df_out, report) where report holds mapped/dropped lists,
    padded/ambiguous counts, samples and the filter removal breakdowns.
    """
    standard_to_input, dropped, mapped = build_header_map(list(df_raw.columns))

    out_rows = []
    padded_count = 0
    padded_samples = []
    vismin_cc_padded_count = 0
    vismin_cc_padded_samples = []
    ambiguous_count = 0
    ambiguous_samples = []
    mojibake_count = 0
    mojibake_samples = []

    for i, (_, row) in enumerate(df_raw.iterrows()):
        row_num = i + 2
        out = {}
        for std in EXPECTED_HEADERS:
            input_col = standard_to_input.get(std)
            raw = row[input_col] if input_col is not None else None

            if std == "Account No.":
                before = "" if raw is None else str(raw).strip()
                cleaned, was_padded = clean_account_no(raw)
                # VISMIN CC pad: 15-digit accounts -> 16 (prepend 0). Runs
                # only under VISMIN; counted separately from the global
                # 8-digit pad above (the two are mutually exclusive).
                if apply_vismin_filter and re.fullmatch(r"\d{15}", cleaned):
                    vismin_cc_padded_count += 1
                    if len(vismin_cc_padded_samples) < 5:
                        vismin_cc_padded_samples.append(
                            {"row": row_num, "before": cleaned,
                             "after": "0" + cleaned}
                        )
                    cleaned = "0" + cleaned
                out[std] = cleaned
                if was_padded:
                    padded_count += 1
                    if len(padded_samples) < 5:
                        padded_samples.append(
                            {"row": row_num, "before": before, "after": cleaned}
                        )
                continue

            if std in DATE_SET:
                value, _ = defuse_cell_value(raw)
                parsed, ambiguous, _ = parse_date_with_order(value, date_order)
                out[std] = parsed
                if ambiguous and parsed is not None:
                    ambiguous_count += 1
                    if len(ambiguous_samples) < 20:
                        ambiguous_samples.append({
                            "row": row_num,
                            "column": std,
                            "raw": "" if value is None else str(value).strip(),
                            "interpreted": format_mmddyyyy(parsed),
                        })
                continue

            value, _ = defuse_cell_value(raw)
            if value is None:
                out[std] = ""
            elif isinstance(value, bool):
                out[std] = str(value)
            elif isinstance(value, (int, float)):
                out[std] = value
            elif isinstance(value, (datetime, date)):
                out[std] = value
            else:
                text = str(value)
                if std in AMOUNT_SET:
                    number = parse_comma_amount(text)
                    if number is not None:
                        out[std] = number
                    elif re.fullmatch(r"-?\d+(\.\d+)?", text.strip()):
                        out[std] = float(text.strip())
                    else:
                        fixed = fix_mojibake(text)
                        out[std] = fixed
                        if fixed != text:
                            mojibake_count += 1
                            if len(mojibake_samples) < 100:
                                mojibake_samples.append({
                                    "row": row_num,
                                    "column": std,
                                    "before": text,
                                    "after": fixed,
                                })
                else:
                    fixed = fix_mojibake(text)
                    out[std] = fixed
                    if fixed != text:
                        mojibake_count += 1
                        if len(mojibake_samples) < 100:
                            mojibake_samples.append({
                                "row": row_num,
                                "column": std,
                                "before": text,
                                "after": fixed,
                            })
        out_rows.append(out)

    df_out = pd.DataFrame(out_rows, columns=EXPECTED_HEADERS)

    # Emoji cleaning (default on every run): Remark column only, after
    # mojibake repair, before any filter stage.
    emoji_cleaned_count = 0
    emoji_cleaned_samples = []
    if len(df_out) > 0 and "Remark" in df_out.columns:
        remark_col = EXPECTED_HEADERS.index("Remark")
        for pos, before in enumerate(df_out["Remark"].tolist()):
            if not isinstance(before, str):
                continue
            after = strip_emojis(before)
            if after != before:
                df_out.iat[pos, remark_col] = after
                emoji_cleaned_count += 1
                if len(emoji_cleaned_samples) < 100:
                    emoji_cleaned_samples.append(
                        {"row": pos + 2, "column": "Remark",
                         "before": before, "after": after}
                    )

    remark_removed = 0
    status_removed = 0
    status_breakdown = {}
    if apply_pl_xdays_filter and len(df_out) > 0:
        if "Remark" in df_out.columns:
            remark_mask = df_out["Remark"].apply(pl_xdays_remark_should_remove)
            remark_removed = int(remark_mask.sum())
            df_out = df_out[~remark_mask].copy()

        if "Status" in df_out.columns:
            status_keys = df_out["Status"].apply(_norm_text)
            status_mask = df_out["Status"].apply(pl_xdays_status_should_remove)
            for key in status_keys[status_mask]:
                label = key if key != "" else "(blanks)"
                status_breakdown[label] = status_breakdown.get(label, 0) + 1
            status_removed = int(status_mask.sum())
            df_out = df_out[~status_mask].copy()

    vismin_remark_removed = 0
    vismin_remark_by_removed = 0
    vismin_blank_status_removed = 0
    vismin_status_removed = 0
    vismin_status_breakdown = {}
    vismin_cc_status_removed = 0
    vismin_cc_status_breakdown = {}
    if apply_vismin_filter and len(df_out) > 0:
        if "Remark" in df_out.columns:
            mask = df_out["Remark"].apply(vismin_remark_phrase_should_remove)
            vismin_remark_removed = int(mask.sum())
            df_out = df_out[~mask].copy()

        if "Remark By" in df_out.columns:
            mask = df_out["Remark By"].apply(vismin_remark_by_should_remove)
            vismin_remark_by_removed = int(mask.sum())
            df_out = df_out[~mask].copy()

        # Blank Status, all Remark Types. Runs before the Predictive Status
        # stage so blanks are counted here, not in its breakdown. Skipped when
        # the input mapped no Status column (every value would be "").
        if "Status" in mapped and "Status" in df_out.columns:
            mask = df_out["Status"].apply(vismin_blank_status_should_remove)
            vismin_blank_status_removed = int(mask.sum())
            df_out = df_out[~mask].copy()

        if (
            "Status" in mapped
            and "Remark Type" in df_out.columns
            and "Status" in df_out.columns
        ):
            mask = df_out.apply(
                lambda r: vismin_status_should_remove(r["Remark Type"], r["Status"]),
                axis=1,
            )
            status_keys = df_out["Status"].apply(_norm_text)
            for key in status_keys[mask]:
                label = key if key != "" else "(blanks)"
                vismin_status_breakdown[label] = (
                    vismin_status_breakdown.get(label, 0) + 1
                )
            vismin_status_removed = int(mask.sum())
            df_out = df_out[~mask].copy()

        # CC Status, last VISMIN stage so earlier-stage counts keep their
        # attribution. CC = Account No. 15/16 digits (15s already padded
        # to 16 above). Skipped when no Status column was mapped.
        if (
            len(df_out) > 0
            and "Status" in mapped
            and "Account No." in df_out.columns
            and "Status" in df_out.columns
        ):
            mask = df_out.apply(
                lambda r: vismin_cc_status_should_remove(
                    r["Account No."], r["Status"]
                ),
                axis=1,
            )
            status_keys = df_out["Status"].apply(_norm_text)
            for key in status_keys[mask]:
                label = key if key != "" else "(blanks)"
                vismin_cc_status_breakdown[label] = (
                    vismin_cc_status_breakdown.get(label, 0) + 1
                )
            vismin_cc_status_removed = int(mask.sum())
            df_out = df_out[~mask].copy()

    df_out = df_out.reset_index(drop=True)

    report = {
        "rows_in": len(df_raw),
        "rows_out": len(df_out),
        "mapped": mapped,
        "dropped": dropped,
        "padded_count": padded_count,
        "padded_samples": padded_samples,
        "ambiguous_count": ambiguous_count,
        "ambiguous_samples": ambiguous_samples,
        "mojibake_count": mojibake_count,
        "mojibake_samples": mojibake_samples,
        "pl_xdays_filter_applied": bool(apply_pl_xdays_filter),
        "remark_removed": remark_removed,
        "status_removed": status_removed,
        "status_breakdown": status_breakdown,
        "rows_removed_total": remark_removed + status_removed,
        "vismin_filter_applied": bool(apply_vismin_filter),
        "emoji_cleaned_count": emoji_cleaned_count,
        "emoji_cleaned_samples": emoji_cleaned_samples,
        "vismin_remark_removed": vismin_remark_removed,
        "vismin_remark_by_removed": vismin_remark_by_removed,
        "vismin_blank_status_removed": vismin_blank_status_removed,
        "vismin_status_removed": vismin_status_removed,
        "vismin_status_breakdown": vismin_status_breakdown,
        "vismin_cc_padded_count": vismin_cc_padded_count,
        "vismin_cc_padded_samples": vismin_cc_padded_samples,
        "vismin_cc_status_removed": vismin_cc_status_removed,
        "vismin_cc_status_breakdown": vismin_cc_status_breakdown,
        "vismin_rows_removed_total": (
            vismin_remark_removed + vismin_remark_by_removed
            + vismin_blank_status_removed + vismin_status_removed
            + vismin_cc_status_removed
        ),
        "rows_removed_total_all": (
            remark_removed + status_removed
            + vismin_remark_removed + vismin_remark_by_removed
            + vismin_blank_status_removed + vismin_status_removed
            + vismin_cc_status_removed
        ),
    }
    return df_out, report


def preview_dates(df_raw, standard_to_input, date_order="dmy", max_per_column=3, include_invalid=True):
    """Sample raw -> interpreted date previews for the confirm screen.

    Realtime: pure function of `date_order`, so the Step-2 radio refreshes
    it instantly. Invalid/unparseable dates are included as
    "— (blank)" with status instead of being skipped, so picking the
    wrong order (e.g. mdy on 15/09/2026) is visible rather than empty.
    """
    samples = []
    seen = {}
    for _, row in df_raw.iterrows():
        for std in DATE_COLUMNS:
            input_col = standard_to_input.get(std)
            if input_col is None or seen.get(std, 0) >= max_per_column:
                continue
            value, _ = defuse_cell_value(row[input_col])
            if value is None or str(value).strip() == "":
                continue
            if re.match(r"^0{4}-0{2}-0{2}", str(value).strip()):
                continue
            if re.match(r"^0+$", str(value).strip()):
                continue  # placeholder zero, not a real date attempt
            parsed, ambiguous, _ = parse_date_with_order(value, date_order)
            if parsed is None:
                if not include_invalid:
                    continue
                samples.append({
                    "column": std,
                    "raw": str(value).strip(),
                    "interpreted": "— (blank)",
                    "ambiguous": False,
                    "status": "blank/invalid",
                })
            else:
                samples.append({
                    "column": std,
                    "raw": str(value).strip(),
                    "interpreted": format_mmddyyyy(parsed),
                    "ambiguous": ambiguous,
                    "status": "ok",
                })
            seen[std] = seen.get(std, 0) + 1
        if all(
            standard_to_input.get(std) is None or seen.get(std, 0) >= max_per_column
            for std in DATE_COLUMNS
        ):
            break
    return samples


def find_ambiguous_example(df_raw, standard_to_input, fallback="10/9/2026"):
    """First ambiguous raw date in the file for the live Step-2 labels.

    Scans date columns in file order; returns the raw string of the first
    value ambiguous under both orders (e.g. "11/9/2026"). Falls back to
    `fallback` when the file has no ambiguous date.
    """
    for _, row in df_raw.iterrows():
        for std in DATE_COLUMNS:
            input_col = standard_to_input.get(std)
            if input_col is None:
                continue
            value, _ = defuse_cell_value(row[input_col])
            if value is None or str(value).strip() == "":
                continue
            text = str(value).strip()
            if re.match(r"^0{4}-0{2}-0{2}", text):
                continue
            if re.match(r"^0+$", text):
                continue
            _, ambiguous, _ = parse_date_with_order(value, "dmy")
            if ambiguous:
                return text
    return fallback


def short_date_label(raw):
    """Strip year for radio labels: "11/9/2026" -> "11/9"."""
    m = re.match(r"^\s*(\d{1,2})[/\-.](\d{1,2})[/\-.]\d{2,4}", str(raw))
    if m:
        return f"{int(m.group(1))}/{int(m.group(2))}"
    return str(raw).strip()


def output_name(uploaded_name):
    """Keep the uploaded file's name; only the extension becomes .xlsx."""
    clean = (uploaded_name or "").strip() or "XDAYS_SL_Export_Direct"
    lowered = clean.lower()
    for ext in (".xlsx", ".xls", ".csv"):
        if lowered.endswith(ext):
            clean = clean[: -len(ext)]
            break
    return clean + ".xlsx"


def write_output_workbook(df):
    """Build the .xlsx bytes: dates as mm/dd/yyyy, accounts as text.

    Strings are written as plain text (never formulas); date cells carry
    the mm/dd/yyyy number format; amounts stay numeric.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "sheet"
    ws.append(list(EXPECTED_HEADERS))

    for _, row in df.iterrows():
        values = []
        for header in EXPECTED_HEADERS:
            value = row[header]
            if header in DATE_SET:
                values.append(value if isinstance(value, (datetime, date)) else "")
            else:
                values.append(value)
        ws.append(values)

    date_positions = {EXPECTED_HEADERS.index(h) + 1 for h in DATE_COLUMNS}
    for excel_row in ws.iter_rows(min_row=2):
        for cell in excel_row:
            if cell.column in date_positions:
                if isinstance(cell.value, (datetime, date)):
                    cell.number_format = "mm/dd/yyyy"
                else:
                    cell.value = ""
            elif isinstance(cell.value, str) and cell.value.startswith("="):
                # Plain-text guarantee: openpyxl stores str as text, but
                # pin it explicitly so it can never become a live formula.
                cell.value = str(cell.value)
                cell.data_type = "s"

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ── Main App ─────────────────────────────────────────────────────────────────
# ── PL XDAYS Filter (set before uploading) ──────────────────────────────────
apply_pl_xdays = st.checkbox(
    "Apply PL XDAYS Filter",
    value=False,
    help="Optional. When off, the file is standardized only (no rows removed).",
)
with st.expander("PL XDAYS Filter — rules"):
    st.markdown(
        "**Remark** — row is removed when it:"
        f"\n- contains any of: {', '.join(f'`{p}`' for p in PL_XDAYS_REMARK_CONTAINS)}"
        f"\n- starts with any of: {', '.join(f'`{p}`' for p in PL_XDAYS_REMARK_STARTS)}"
    )
    st.markdown(
        "**Status** — row is removed when it is blank or exactly:"
        f"\n{', '.join(f'`{s}`' for s in PL_XDAYS_STATUS_TO_REMOVE)}"
    )

# ── VISMIN Filter (set before uploading) ────────────────────────────────────
apply_vismin = st.checkbox(
    "Apply VISMIN Filter",
    value=False,
    help=(
        "Optional. Removes VISMIN rows. Emoji are always stripped from the "
        "Remark column and mojibake repair always runs, with or without "
        "this filter."
    ),
)
with st.expander("VISMIN Filter — rules"):
    st.markdown(
        "**Emoji (always on)** — stripped from the `Remark` column on every "
        "run, regardless of filters (`Debtor` and all other columns keep "
        "emoji untouched)."
    )
    st.markdown(
        "**Remark** — row is removed when it contains any of:"
        f"\n{', '.join(f'`{p}`' for p in VISMIN_REMARK_PHRASES_TO_REMOVE)}"
    )
    st.markdown(
        "**Remark By** — row is removed when it exactly matches any of:"
        f"\n{', '.join(f'`{s}`' for s in sorted(VISMIN_REMARK_BY_TO_REMOVE))}"
    )
    st.markdown(
        "**Status (blank, all rows)** — row is removed when Status is blank "
        "(empty, whitespace-only, or `(blanks)`), whatever the Remark Type. "
        "Skipped when the uploaded file has no Status column mapped."
    )
    st.markdown(
        "**Status (Predictive rows only)** — when Remark Type contains "
        f"`{VISMIN_STATUS_RULE_REMARK_TYPE}`, row is removed when Status is "
        "a NEG VIA CALL other than:"
        f"\n{', '.join(f'`{s}`' for s in VISMIN_NEG_KEEP_CONTAINS)}"
        "\nNon-Predictive rows are not removed by this Status rule, and all "
        "Remark Types are otherwise retained."
    )
    st.markdown(
        "**CC rows (Account No. 15/16 digits)** — a row is CC when its "
        "cleaned Account No. is 15 or 16 digits. 15-digit CC accounts are "
        "padded to 16 digits (prepend `0`). A CC row is removed when its "
        "Status exactly matches any of:"
        f"\n{', '.join(f'`{s.upper()}`' for s in sorted(VISMIN_CC_STATUS_TO_REMOVE))}"
        "\nDates on CC rows follow the Step-2 date order like all other rows."
    )
st.markdown("---")

uploaded_file = st.file_uploader(
    "Upload Raw Export File (.csv, .xlsx, .xls — any headers)",
    type=["csv", "xlsx", "xls"],
)

if uploaded_file:
    try:
        # ── 1. Load file (raw text preserved) ────────────────────────────────
        df_raw = load_file(uploaded_file)

        if df_raw is None:
            st.error(
                "❌ Unsupported file format. "
                "Please upload a .csv, .xlsx, or .xls file."
            )
            st.stop()

        st.subheader("Preview — Raw File")
        st.dataframe(df_raw.head(10), use_container_width=True)
        st.caption(f"Raw file: {len(df_raw):,} rows | {len(df_raw.columns)} columns")

        # ── 2. Header coverage (auto-match, extras listed) ───────────────────
        standard_to_input, dropped, mapped = build_header_map(list(df_raw.columns))

        st.subheader("Step 1 — Header Coverage")
        c1, c2 = st.columns(2)
        c1.metric("Matched", f"{len(mapped)} / 51")
        c2.metric("Dropped (extras)", len(dropped))
        if dropped:
            st.caption("Dropped: " + ", ".join(f"`{d}`" for d in dropped))

        # ── 3. Date order confirm (labels live from the file) ──────────────────
        st.subheader("Step 2 — Date Order (single confirm)")
        example_raw = find_ambiguous_example(df_raw, standard_to_input)
        ex_dmy, _, _ = parse_date_with_order(example_raw, "dmy")
        ex_mdy, _, _ = parse_date_with_order(example_raw, "mdy")
        ex_short = short_date_label(example_raw)
        date_order = st.radio(
            f"How should ambiguous dates like {example_raw} be read?",
            options=["dmy", "mdy"],
            format_func=lambda o, _s=ex_short, _d=format_mmddyyyy(ex_dmy), _m=format_mmddyyyy(ex_mdy): (
                f"DD/MM — {_s} → {_d}" if o == "dmy"
                else f"MM/DD — {_s} → {_m}"
            ),
            index=0,
        )

        date_samples = preview_dates(df_raw, standard_to_input, date_order)
        if date_samples:
            st.caption("Date preview (raw → interpreted)")
            st.dataframe(
                pd.DataFrame(date_samples)[["column", "raw", "interpreted", "ambiguous", "status"]],
                use_container_width=True,
            )

        # ── 4. Convert ───────────────────────────────────────────────────────
        st.subheader("Step 3 — Standardize")
        st.caption(
            f"PL XDAYS Filter: {'ON' if apply_pl_xdays else 'OFF'} | "
            f"VISMIN Filter: {'ON' if apply_vismin else 'OFF'}"
        )
        with st.spinner("Converting..."):
            df_out, report = convert_export_direct(
                df_raw, date_order, apply_pl_xdays, apply_vismin
            )

        st.success("✅ Standardization complete.")
        m1, m2, m3, m4, m5, m6, m7, m8 = st.columns(8)
        m1.metric("Final Rows", f"{report['rows_out']:,}")
        m2.metric("Garbled fixed", f"{report.get('mojibake_count', 0):,}")
        m3.metric("Account No. padded", f"{report['padded_count']:,}")
        m4.metric("Ambiguous dates", f"{report['ambiguous_count']:,}")
        m5.metric("Rows removed (PL XDAYS)", f"{report.get('rows_removed_total', 0):,}")
        m6.metric("Rows removed (VISMIN)", f"{report.get('vismin_rows_removed_total', 0):,}")
        m7.metric("Emojis cleaned (Remark)", f"{report.get('emoji_cleaned_count', 0):,}")
        m8.metric("CC padded (15→16)", f"{report.get('vismin_cc_padded_count', 0):,}")
        if report["padded_samples"]:
            first = report["padded_samples"][0]
            st.caption(
                f"Account padding sample: `{first['before']}` → `{first['after']}`"
            )

        # ── 4a. PL XDAYS removal breakdown ───────────────────────────────
        if report.get("pl_xdays_filter_applied"):
            st.subheader("PL XDAYS Filter — Removed Rows")
            breakdown_rows = [
                {"reason": "Remark", "rule": "matches PL XDAYS remark rule",
                 "removed": report.get("remark_removed", 0)}
            ]
            for status, count in sorted(
                report.get("status_breakdown", {}).items(),
                key=lambda kv: (-kv[1], kv[0]),
            ):
                breakdown_rows.append(
                    {"reason": "Status", "rule": status, "removed": count}
                )
            st.dataframe(
                pd.DataFrame(breakdown_rows)[["reason", "rule", "removed"]],
                use_container_width=True,
                hide_index=True,
            )
            st.caption(
                f"{report.get('rows_removed_total', 0):,} row(s) removed "
                f"({report.get('remark_removed', 0):,} by Remark, "
                f"{report.get('status_removed', 0):,} by Status)."
            )
        else:
            st.caption("PL XDAYS Filter is off — no rows were removed.")

        # ── 4a-bis. VISMIN removal breakdown ─────────────────────────────
        if report.get("vismin_filter_applied"):
            st.subheader("VISMIN Filter — Removed Rows")
            breakdown_rows = [
                {"reason": "Remark", "rule": "matches VISMIN_REMARK_PHRASES_TO_REMOVE",
                 "removed": report.get("vismin_remark_removed", 0)},
                {"reason": "Remark By", "rule": "matches VISMIN_REMARK_BY_TO_REMOVE",
                 "removed": report.get("vismin_remark_by_removed", 0)},
                {"reason": "Status (blank, all rows)", "rule": "(blanks)",
                 "removed": report.get("vismin_blank_status_removed", 0)},
            ]
            status_entries = sorted(
                report.get("vismin_status_breakdown", {}).items(),
                key=lambda kv: (-kv[1], kv[0]),
            )
            if status_entries:
                for status, count in status_entries:
                    breakdown_rows.append(
                        {"reason": "Status (Predictive rows only)",
                         "rule": status, "removed": count}
                    )
            else:
                breakdown_rows.append(
                    {"reason": "Status (Predictive rows only)",
                     "rule": "(other NEG VIA CALL)", "removed": 0}
                )
            for status, count in sorted(
                report.get("vismin_cc_status_breakdown", {}).items(),
                key=lambda kv: (-kv[1], kv[0]),
            ):
                breakdown_rows.append(
                    {"reason": "Status (CC accounts only)",
                     "rule": status, "removed": count}
                )
            st.dataframe(
                pd.DataFrame(breakdown_rows)[["reason", "rule", "removed"]],
                use_container_width=True,
                hide_index=True,
            )
            st.caption(
                f"{report.get('vismin_rows_removed_total', 0):,} row(s) removed by VISMIN "
                f"({report.get('vismin_remark_removed', 0):,} by Remark, "
                f"{report.get('vismin_remark_by_removed', 0):,} by Remark By, "
                f"{report.get('vismin_blank_status_removed', 0):,} by blank Status (all rows), "
                f"{report.get('vismin_status_removed', 0):,} by Status on Predictive rows, "
                f"{report.get('vismin_cc_status_removed', 0):,} by Status on CC rows). "
                f"{report.get('vismin_cc_padded_count', 0):,} CC account(s) padded 15→16 digits."
            )
        else:
            st.caption("VISMIN Filter is off — no rows were removed by VISMIN.")

        # ── 4b. Garbled characters before/after ──────────────────────────
        mojibake_samples = report.get("mojibake_samples", [])
        mojibake_count = report.get("mojibake_count", 0)
        st.subheader("Garbled Characters — Before → After")
        if mojibake_samples:
            preview = mojibake_samples[:50]
            st.dataframe(
                pd.DataFrame(preview)[["row", "column", "before", "after"]],
                use_container_width=True,
            )
            if mojibake_count > len(preview):
                st.caption(
                    f"Showing first {len(preview)} of {mojibake_count:,} "
                    "repairs found in the file."
                )
            else:
                st.caption(f"{mojibake_count:,} garbled cell(s) fixed.")
        else:
            st.caption("No garbled characters found.")
        with st.expander("Full garbled → fixed reference"):
            st.table(pd.DataFrame(MOJIBAKE_REFERENCE))

        # ── 5. Preview ───────────────────────────────────────────────────────
        st.subheader("Preview — Standardized File")
        st.dataframe(df_out.head(20), use_container_width=True)

        # ── 6. Download (keeps uploaded name) ────────────────────────────────
        output = write_output_workbook(df_out)
        st.download_button(
            label="⬇️ Download Standardized File",
            data=output,
            file_name=output_name(uploaded_file.name),
            mime=(
                "application/vnd.openxmlformats-officedocument"
                ".spreadsheetml.sheet"
            ),
        )

    except Exception as e:
        st.error(f"An error occurred: {e}")
        st.exception(e)
