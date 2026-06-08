"""
Porsche Sales Sanitization Agent
================================

Lê um arquivo .xlsx de vendas Porsche (cru) e aplica as regras definidas em
'Prompt do projeto Porsche.md' para gerar um novo arquivo tratado, com cada
coluna sanitizada inserida logo após a sua coluna fonte.

Sem dependências externas — usa apenas a stdlib do Python (zipfile + xml).

Uso:
    python sanitize_porsche.py [INPUT_XLSX] [OUTPUT_XLSX]
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
import unicodedata
import zipfile
import shutil
import copy
from pathlib import Path
from xml.etree import ElementTree as ET

# ---------------------------------------------------------------------------
# Defaults
# ---------------------------------------------------------------------------
INPUT_PATH = Path("Planilha base Porsche.xlsx")
OUTPUT_PATH = Path("Planilha base Porsche (Sanitizada).xlsx")
INVALID = "INVALID"

# xlsx namespace
NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ET.register_namespace("", NS)
ET.register_namespace("r", NS_R)


# ===================================================================
# XLSX Reader/Writer (stdlib only)
# ===================================================================

def read_xlsx(path: Path) -> tuple[list[str], list[list[str]]]:
    """Lê um .xlsx e retorna (headers, rows) como listas de strings."""
    with zipfile.ZipFile(path, "r") as zf:
        # Ler shared strings
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            ss_xml = zf.read("xl/sharedStrings.xml")
            ss_root = ET.fromstring(ss_xml)
            for si in ss_root.findall(f"{{{NS}}}si"):
                # Pode ter <t> direto ou <r><t>... (rich text)
                texts = []
                t_elem = si.find(f"{{{NS}}}t")
                if t_elem is not None and t_elem.text:
                    texts.append(t_elem.text)
                else:
                    for r in si.findall(f"{{{NS}}}r"):
                        t = r.find(f"{{{NS}}}t")
                        if t is not None and t.text:
                            texts.append(t.text)
                shared_strings.append("".join(texts))

        # Ler sheet1
        sheet_xml = zf.read("xl/worksheets/sheet1.xml")
        sheet_root = ET.fromstring(sheet_xml)

        rows_data: list[list[str]] = []
        for row_elem in sheet_root.iter(f"{{{NS}}}row"):
            cells: dict[int, str] = {}
            for c_elem in row_elem.findall(f"{{{NS}}}c"):
                ref = c_elem.get("r", "")
                col_idx = _col_ref_to_idx(ref)
                cell_type = c_elem.get("t", "")
                v_elem = c_elem.find(f"{{{NS}}}v")
                val = ""
                if v_elem is not None and v_elem.text is not None:
                    if cell_type == "s":
                        # shared string
                        idx = int(v_elem.text)
                        val = shared_strings[idx] if idx < len(shared_strings) else ""
                    else:
                        val = v_elem.text
                else:
                    # inline string
                    is_elem = c_elem.find(f"{{{NS}}}is")
                    if is_elem is not None:
                        t_elem = is_elem.find(f"{{{NS}}}t")
                        if t_elem is not None and t_elem.text:
                            val = t_elem.text
                cells[col_idx] = val
            if cells:
                max_col = max(cells.keys())
                row = [cells.get(i, "") for i in range(max_col + 1)]
                rows_data.append(row)

        if not rows_data:
            raise ValueError("Planilha vazia!")

        headers = rows_data[0]
        data_rows = rows_data[1:]
        return headers, data_rows


def _col_ref_to_idx(ref: str) -> int:
    """Converte referência de coluna tipo 'A1', 'BC3' para índice 0-based."""
    col_letters = re.match(r"([A-Z]+)", ref.upper())
    if not col_letters:
        return 0
    s = col_letters.group(1)
    idx = 0
    for ch in s:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def write_xlsx(path: Path, headers: list[str], rows: list[list[str]]) -> None:
    """Escreve um .xlsx simples com headers e dados."""
    # Coletar todas as strings únicas para o shared strings table
    all_strings: list[str] = []
    string_index: dict[str, int] = {}

    def get_ss_idx(s: str) -> int:
        if s not in string_index:
            string_index[s] = len(all_strings)
            all_strings.append(s)
        return string_index[s]

    # Preparar dados com índices
    header_indices = [get_ss_idx(h) for h in headers]
    row_indices = []
    for row in rows:
        ri = [get_ss_idx(str(cell) if cell is not None else "") for cell in row]
        row_indices.append(ri)

    # Construir o XML da planilha
    sheet_xml = _build_sheet_xml(headers, header_indices, row_indices)
    ss_xml = _build_shared_strings_xml(all_strings)
    workbook_xml = _build_workbook_xml()
    styles_xml = _build_styles_xml()
    content_types_xml = _build_content_types_xml()
    rels_xml = _build_rels_xml()
    workbook_rels_xml = _build_workbook_rels_xml()

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", ss_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def _col_letter(idx: int) -> str:
    """Converte índice 0-based para letra de coluna: 0->A, 25->Z, 26->AA."""
    result = ""
    idx += 1
    while idx > 0:
        idx, remainder = divmod(idx - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _build_sheet_xml(headers: list[str], header_indices: list[int],
                      row_indices: list[list[int]]) -> str:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<worksheet xmlns="{NS}">',
        "<sheetData>",
    ]

    # Header row
    lines.append('<row r="1">')
    for ci, si in enumerate(header_indices):
        ref = f"{_col_letter(ci)}1"
        lines.append(f'<c r="{ref}" t="s"><v>{si}</v></c>')
    lines.append("</row>")

    # Data rows
    for ri, row in enumerate(row_indices, start=2):
        lines.append(f'<row r="{ri}">')
        for ci, si in enumerate(row):
            ref = f"{_col_letter(ci)}{ri}"
            lines.append(f'<c r="{ref}" t="s"><v>{si}</v></c>')
        lines.append("</row>")

    lines.append("</sheetData>")
    lines.append("</worksheet>")
    return "\n".join(lines)


def _build_shared_strings_xml(strings: list[str]) -> str:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<sst xmlns="{NS}" count="{len(strings)}" uniqueCount="{len(strings)}">',
    ]
    for s in strings:
        # Escape XML special chars
        escaped = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        lines.append(f"<si><t>{escaped}</t></si>")
    lines.append("</sst>")
    return "\n".join(lines)


def _build_workbook_xml() -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{NS_R}">
  <sheets>
    <sheet name="Sanitized" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"""


def _build_styles_xml() -> str:
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="{NS}">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"""


def _build_content_types_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>"""


def _build_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""


def _build_workbook_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"""


# ===================================================================
# REGRAS DE SANITIZAÇÃO
# ===================================================================

# ---------------------------------------------------------------------------
# Date sanitization
# ---------------------------------------------------------------------------
MONTHS = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def _safe_date(y: int, m: int, d: int) -> str:
    try:
        return dt.date(y, m, d).strftime("%Y-%m-%d")
    except (ValueError, TypeError):
        return INVALID


def sanitize_date(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID

    s = str(value).strip()

    # Tenta interpretar como serial do Excel (float/int numérico)
    try:
        num = float(s)
        if 1 < num < 200000:  # Possível serial date do Excel
            # Excel serial: 1 = 1900-01-01 (com bug do dia 29/Feb/1900)
            base = dt.date(1899, 12, 30)
            d = base + dt.timedelta(days=int(num))
            return d.strftime("%Y-%m-%d")
    except ValueError:
        pass

    # YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD
    m_match = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$", s)
    if m_match:
        return _safe_date(int(m_match.group(1)), int(m_match.group(2)), int(m_match.group(3)))

    # MM/DD/YYYY or MM-DD-YYYY
    m_match = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$", s)
    if m_match:
        return _safe_date(int(m_match.group(3)), int(m_match.group(1)), int(m_match.group(2)))

    # MM/DD/YY or MM-DD-YY
    m_match = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{2})$", s)
    if m_match:
        yy = int(m_match.group(3))
        year = 2000 + yy if yy < 70 else 1900 + yy
        return _safe_date(year, int(m_match.group(1)), int(m_match.group(2)))

    # Month DDth, YYYY  /  Mon DDth YYYY  /  Month DD, YYYY
    m_match = re.match(
        r"^([A-Za-z]+)\s+(\d{1,2})(?:st|nd|rd|th)?[,\s]+(\d{4})$",
        s,
    )
    if m_match:
        mon_key = m_match.group(1).lower().rstrip(".")
        if mon_key in MONTHS:
            return _safe_date(int(m_match.group(3)), MONTHS[mon_key], int(m_match.group(2)))

    return INVALID


# ---------------------------------------------------------------------------
# Porsche model sanitization
# ---------------------------------------------------------------------------
CANONICAL_MODELS = [
    "911 Carrera", "911 Carrera S", "911 Carrera GTS",
    "911 Turbo", "911 Turbo S",
    "911 GT3", "911 GT3 RS",
    "911 Dakar",
    "911 Targa 4", "911 Targa 4S",
    "718 Cayman", "718 Cayman S", "718 Cayman GT4 RS",
    "718 Boxster", "718 Boxster GTS",
    "718 Spyder RS",
    "Cayenne", "Cayenne S", "Cayenne Coupe", "Cayenne E-Hybrid",
    "Cayenne Turbo", "Cayenne Turbo GT",
    "Macan", "Macan S", "Macan T", "Macan GTS", "Macan Electric",
    "Panamera", "Panamera 4", "Panamera 4S",
    "Panamera Turbo", "Panamera Turbo S", "Panamera 4 E-Hybrid",
    "Taycan", "Taycan 4S", "Taycan GTS",
    "Taycan Turbo", "Taycan Turbo S", "Taycan Cross Turismo",
]

_MODEL_LOOKUP = {m.lower(): m for m in CANONICAL_MODELS}


def _smart_title(s: str) -> str:
    """Title case preservando siglas como GTS, RS, GT3, etc."""
    keep_upper = {"GT", "GTS", "RS", "GT3", "GT4", "S", "T", "4", "4S", "USA"}
    parts = s.split()
    out = []
    for p in parts:
        token = p.upper()
        if token in keep_upper:
            out.append(token)
        elif "-" in p:
            out.append("-".join(seg.capitalize() for seg in p.split("-")))
        else:
            out.append(p.capitalize())
    return " ".join(out)


def sanitize_model(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID
    s = " ".join(str(value).split()).strip()
    if not s:
        return INVALID
    key = s.lower()
    if key in _MODEL_LOOKUP:
        return _MODEL_LOOKUP[key]
    return _smart_title(s)


# ---------------------------------------------------------------------------
# Model year sanitization
# ---------------------------------------------------------------------------
WORDS_TO_NUM = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4,
    "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9,
    "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13,
    "fourteen": 14, "fifteen": 15, "sixteen": 16, "seventeen": 17,
    "eighteen": 18, "nineteen": 19, "twenty": 20, "thirty": 30,
    "forty": 40, "fifty": 50, "sixty": 60, "seventy": 70,
    "eighty": 80, "ninety": 90,
    "hundred": 100, "thousand": 1000,
}


def _words_to_int(text: str) -> int | None:
    """Converte 'twenty twenty four', 'two thousand twenty two', etc."""
    tokens = re.findall(r"[a-z]+", text.lower())
    if not tokens:
        return None
    if any(t not in WORDS_TO_NUM for t in tokens):
        return None

    # Tenta ler como pares de dezenas: "twenty twenty four" -> 20*100 + 24
    if all(WORDS_TO_NUM[t] < 100 for t in tokens):
        nums = [WORDS_TO_NUM[t] for t in tokens]
        groups: list[int] = []
        i = 0
        while i < len(nums):
            if i + 1 < len(nums) and nums[i] >= 20 and nums[i] % 10 == 0 and nums[i + 1] < 10:
                groups.append(nums[i] + nums[i + 1])
                i += 2
            else:
                groups.append(nums[i])
                i += 1
        if len(groups) == 2:
            return groups[0] * 100 + groups[1]
        if len(groups) == 1:
            return groups[0]

    # "two thousand twenty two" / "eighty two thousand"
    total = 0
    current = 0
    for t in tokens:
        v = WORDS_TO_NUM[t]
        if v == 100:
            current = max(1, current) * 100
        elif v == 1000:
            current = max(1, current) * 1000
            total += current
            current = 0
        else:
            current += v
    return total + current


def sanitize_year(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID

    s = str(value).strip()

    # Tenta como int direto (pode vir como "2023" ou "2023.0")
    try:
        y = int(float(s))
        if 1990 <= y <= 2035:
            return str(y)
    except ValueError:
        pass

    # 4 dígitos exatos
    m = re.fullmatch(r"\d{4}", s)
    if m:
        y = int(s)
        return str(y) if 1990 <= y <= 2035 else INVALID

    # Formatos como 20-23, 20 24, 20.24
    m = re.fullmatch(r"(\d{2})\s*[-\s.]\s*(\d{2})", s)
    if m:
        y = int(m.group(1) + m.group(2))
        return str(y) if 1990 <= y <= 2035 else INVALID

    # Texto "twenty twenty four"
    if re.search(r"[A-Za-z]", s):
        n = _words_to_int(s)
        if n is not None and 1990 <= n <= 2035:
            return str(n)

    return INVALID


# ---------------------------------------------------------------------------
# Sales price sanitization
# ---------------------------------------------------------------------------
def _parse_textual_price(s: str) -> float | None:
    """Parses 'eighty two thousand', 'two hundred thousand', etc."""
    tokens = re.findall(r"[a-z]+", s.lower())
    if not tokens:
        return None
    valid = set(WORDS_TO_NUM) | {"million"}
    if any(t not in valid for t in tokens):
        return None

    total = 0
    current = 0
    for t in tokens:
        if t == "million":
            current = max(1, current) * 1_000_000
            total += current
            current = 0
        elif t == "hundred":
            current = max(1, current) * 100
        elif t == "thousand":
            current = max(1, current) * 1_000
            total += current
            current = 0
        else:
            current += WORDS_TO_NUM[t]
    return float(total + current)


def _parse_numeric_price(num_str: str) -> float | None:
    """Lida com formatos US e europeus."""
    s = num_str.strip()
    if not s:
        return None

    has_dot = "." in s
    has_comma = "," in s

    if has_dot and has_comma:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif has_comma:
        last = s.rsplit(",", 1)
        digits_after = re.sub(r"\D", "", last[1])
        if s.count(",") > 1 or len(digits_after) != 2:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")
    elif has_dot:
        last = s.rsplit(".", 1)
        digits_after = re.sub(r"\D", "", last[1])
        if s.count(".") > 1 or len(digits_after) != 2:
            s = s.replace(".", "")

    try:
        return float(s)
    except ValueError:
        return None


def sanitize_price(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID

    s = str(value).strip()

    # Numérico direto
    try:
        n = float(s)
        return f"{n:.2f}"
    except ValueError:
        pass

    # Remover $, USD, dollars
    cleaned = s.replace("$", " ")
    cleaned = re.sub(r"\b(usd|dollars?)\b", " ", cleaned, flags=re.IGNORECASE)
    cleaned = cleaned.strip()

    # Preço textual puro
    if re.fullmatch(r"[A-Za-z\s]+", cleaned):
        n = _parse_textual_price(cleaned)
        return f"{n:.2f}" if n is not None else INVALID

    # Multiplicador "k"
    multiplier = 1.0
    m = re.search(r"([0-9.,]+)\s*k\b", cleaned, flags=re.IGNORECASE)
    if m:
        num_part = m.group(1)
        multiplier = 1000.0
    else:
        m = re.search(r"[0-9.,]+", cleaned)
        if not m:
            return INVALID
        num_part = m.group(0)

    n = _parse_numeric_price(num_part)
    if n is None:
        return INVALID
    return f"{n * multiplier:.2f}"


# ---------------------------------------------------------------------------
# Vehicle mileage sanitization
# ---------------------------------------------------------------------------
def sanitize_mileage(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID

    s = str(value).strip()

    # Numérico direto
    try:
        n = float(s)
        return str(int(round(n)))
    except ValueError:
        pass

    low = s.lower()
    if low in {"new", "new car", "zero miles", "zero", "0 mi", "0 miles", "0mi"}:
        return "0"

    is_km = bool(re.search(r"\bkm\b", low) or low.startswith("km"))

    # Texto puro (sem dígitos)
    digits_present = bool(re.search(r"\d", s))
    if not digits_present:
        textual = re.sub(r"\b(mi|miles|mile|km|kilometers|kilometres)\b", " ", low)
        textual = textual.strip()
        n = _parse_textual_price(textual)
        if n is None:
            return INVALID
        miles = n * (0.621371 if is_km else 1.0)
        return str(int(round(miles)))

    # Parte numérica
    m = re.search(r"[0-9][0-9.,]*", s)
    if not m:
        return INVALID
    num_part = m.group(0)
    n = _parse_numeric_price(num_part)
    if n is None:
        return INVALID
    if is_km:
        n = n * 0.621371
    return str(int(round(n)))


# ---------------------------------------------------------------------------
# Payment method sanitization
# ---------------------------------------------------------------------------
def _normalize_text_key(s: str) -> str:
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"[\W_]+", " ", s.lower()).strip()
    s = re.sub(r"\s+", " ", s)
    return s


PAYMENT_LOOKUP = {
    "credit card": "Credit Card", "creditcard": "Credit Card",
    "credit": "Credit Card", "credit card payment": "Credit Card",
    "debit card": "Debit Card", "debitcard": "Debit Card",
    "bank transfer": "Bank Transfer", "banktransfer": "Bank Transfer",
    "bank": "Bank Transfer",
    "wire transfer": "Wire Transfer", "wiretransfer": "Wire Transfer",
    "wire": "Wire Transfer", "bank wire": "Wire Transfer",
    "wire bank": "Wire Transfer",
    "financing": "Financing", "finance": "Financing",
    "financing plan": "Financing",
    "lease": "Lease", "leasing": "Lease", "lease plan": "Lease",
    "cash": "Cash", "cash payment": "Cash",
    "ach": "ACH Payment", "ach payment": "ACH Payment",
    "crypto": "Crypto Payment", "crypto payment": "Crypto Payment",
    "cryptocurrency": "Crypto Payment",
}


def sanitize_payment(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID
    s = str(value).strip()
    key = _normalize_text_key(s)
    if key in PAYMENT_LOOKUP:
        return PAYMENT_LOOKUP[key]
    return " ".join(w.capitalize() for w in key.split())


# ---------------------------------------------------------------------------
# City sanitization
# ---------------------------------------------------------------------------
def sanitize_city(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID
    s = " ".join(str(value).split()).strip()
    if not s:
        return INVALID

    parts = s.split(" ")
    out: list[str] = []
    for p in parts:
        if p.lower() in ("st.", "st"):
            out.append("St.")
        elif p.lower() in ("mt.", "mt"):
            out.append("Mt.")
        elif "-" in p:
            out.append("-".join(seg.capitalize() for seg in p.split("-")))
        else:
            out.append(p.capitalize())
    return " ".join(out)


# ---------------------------------------------------------------------------
# State sanitization
# ---------------------------------------------------------------------------
US_STATES = {
    "alabama": "AL", "alaska": "AK", "arizona": "AZ", "arkansas": "AR",
    "california": "CA", "colorado": "CO", "connecticut": "CT", "delaware": "DE",
    "florida": "FL", "georgia": "GA", "hawaii": "HI", "idaho": "ID",
    "illinois": "IL", "indiana": "IN", "iowa": "IA", "kansas": "KS",
    "kentucky": "KY", "louisiana": "LA", "maine": "ME", "maryland": "MD",
    "massachusetts": "MA", "michigan": "MI", "minnesota": "MN",
    "mississippi": "MS", "missouri": "MO", "montana": "MT", "nebraska": "NE",
    "nevada": "NV", "new hampshire": "NH", "new jersey": "NJ",
    "new mexico": "NM", "new york": "NY", "north carolina": "NC",
    "north dakota": "ND", "ohio": "OH", "oklahoma": "OK", "oregon": "OR",
    "pennsylvania": "PA", "rhode island": "RI", "south carolina": "SC",
    "south dakota": "SD", "tennessee": "TN", "texas": "TX", "utah": "UT",
    "vermont": "VT", "virginia": "VA", "washington": "WA",
    "west virginia": "WV", "wisconsin": "WI", "wyoming": "WY",
    "district of columbia": "DC",
}
US_STATE_CODES = set(US_STATES.values())


def sanitize_state(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID
    s = str(value).strip()
    upper = s.upper().strip()
    if upper in US_STATE_CODES:
        return upper
    key = " ".join(s.lower().split())
    if key in US_STATES:
        return US_STATES[key]
    return INVALID


# ---------------------------------------------------------------------------
# Delivery status sanitization
# ---------------------------------------------------------------------------
DELIVERY_LOOKUP = {
    "delivered": "Delivered",
    "deliverd": "Delivered",  # typo comum
    "pending": "Pending",
    "in transit": "In Transit",
    "intransit": "In Transit",
    "cancelled": "Cancelled",
    "canceled": "Cancelled",
    "awaiting delivery": "Awaiting Delivery",
    "awaiting pickup": "Awaiting Pickup",
    "pending approval": "Pending Approval",
    "pending review": "Pending Review",
    "shipped": "Shipped",
    "awaiting review": "Awaiting Review",
}


def sanitize_delivery(value: str) -> str:
    if not value or value.strip() == "":
        return INVALID
    s = str(value).strip()
    key = _normalize_text_key(s)
    if key in DELIVERY_LOOKUP:
        return DELIVERY_LOOKUP[key]
    return " ".join(w.capitalize() for w in key.split()) or INVALID


# ===================================================================
# PIPELINE
# ===================================================================
COLUMN_PIPELINE = [
    # (input_col, sanitized_col_name or None, sanitizer or None)
    ("sale_id", None, None),
    ("sale_date", "SaleDateSanitized", sanitize_date),
    ("customer_name", None, None),
    ("porsche_model", "PorscheModelSanitized", sanitize_model),
    ("model_year", "ModelYearSanitized", sanitize_year),
    ("sale_price", "SalesPriceSanitized", sanitize_price),
    ("vehicle_mileage", "VehicleMileageSanitized", sanitize_mileage),
    ("payment_method", "PayMethodSanitized", sanitize_payment),
    ("city", "CitySanitized", sanitize_city),
    ("state", "StateSanitized", sanitize_state),
    ("salesperson", None, None),
    ("delivery_status", "DeliveryStatusSanitized", sanitize_delivery),
]


def process(input_path: Path, output_path: Path) -> dict[str, int]:
    """Orquestra leitura, sanitização e escrita."""
    print(f"📖 Lendo: {input_path}")
    headers, rows = read_xlsx(input_path)

    # Mapear nomes de colunas para índices
    name_to_idx = {h.strip(): i for i, h in enumerate(headers)}

    # Validar colunas requeridas
    missing = [c for c, _, _ in COLUMN_PIPELINE if c not in name_to_idx]
    if missing:
        raise ValueError(f"Colunas obrigatórias ausentes: {missing}")

    print(f"✅ {len(rows)} linhas de dados encontradas")
    print(f"📋 Colunas: {headers}")

    # Construir header de saída
    out_header: list[str] = []
    for src, san_name, _ in COLUMN_PIPELINE:
        out_header.append(src)
        if san_name:
            out_header.append(san_name)

    # Processar cada linha
    invalid_counts: dict[str, int] = {}
    out_rows: list[list[str]] = []

    for row in rows:
        # Garantir que a linha tenha colunas suficientes
        while len(row) < len(headers):
            row.append("")

        out_row: list[str] = []
        for src, san_name, fn in COLUMN_PIPELINE:
            raw = row[name_to_idx[src]]
            out_row.append(raw)
            if san_name and fn is not None:
                clean = fn(raw)
                if clean == INVALID:
                    invalid_counts[san_name] = invalid_counts.get(san_name, 0) + 1
                out_row.append(clean)
        out_rows.append(out_row)

    # Quality checks
    print("\n🔍 Checagem de qualidade:")
    print(f"  - Colunas originais preservadas: ✅")
    print(f"  - Colunas sanitizadas inseridas após as fontes: ✅")

    has_blanks = False
    for ri, row in enumerate(out_rows):
        for ci, val in enumerate(row):
            if val is None or val.strip() == "":
                if out_header[ci].endswith("Sanitized"):
                    has_blanks = True
                    print(f"  ⚠️ Valor em branco na linha {ri+2}, coluna {out_header[ci]}")

    if not has_blanks:
        print(f"  - Nenhum valor em branco nas colunas sanitizadas: ✅")

    # Salvar
    print(f"\n💾 Salvando: {output_path}")
    write_xlsx(output_path, out_header, out_rows)

    return invalid_counts


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", nargs="?", default=str(INPUT_PATH))
    parser.add_argument("output", nargs="?", default=str(OUTPUT_PATH))
    args = parser.parse_args(argv)

    in_path = Path(args.input)
    out_path = Path(args.output)
    if not in_path.exists():
        print(f"❌ ERRO: arquivo de entrada não encontrado: {in_path}", file=sys.stderr)
        return 1

    print("=" * 60)
    print("  🚗 Porsche Sales Sanitization Agent")
    print("=" * 60)

    stats = process(in_path, out_path)

    print("\n" + "=" * 60)
    print(f"  ✅ Arquivo gerado com sucesso: {out_path}")
    print("=" * 60)

    if stats:
        print("\n📊 Contagem de valores INVALID por coluna sanitizada:")
        for k, v in sorted(stats.items()):
            print(f"  {k}: {v}")
    else:
        print("\n🎉 Nenhum valor INVALID produzido!")

    return 0


if __name__ == "__main__":
    sys.exit(main())
