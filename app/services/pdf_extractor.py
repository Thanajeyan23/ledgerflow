"""Deterministic extraction of financial records from GSTR-1 PDF returns."""

import re
from pathlib import Path
from typing import List, Optional, Tuple, Union

import fitz  # PyMuPDF

from app.models import GSTR1Record, PDFExtractionResult
from app.services.gstin_validator import validate_gstin_detailed
from app.utils.file_hashing import calculate_sha256
from app.utils.logging_config import get_logger

logger = get_logger("pdf_extractor")

# Section heading detection regexes
SEC_4A_REGEX = re.compile(r"^4A\s*[-–—]\s*Taxable\s+outward\s+supplies", re.IGNORECASE)
SEC_4B_REGEX = re.compile(r"^4B\s*[-–—]\s*Taxable\s+outward\s+supplies", re.IGNORECASE)
SEC_7_REGEX = re.compile(r"^7\s*[-–—]?\s*Taxable\s+supplies", re.IGNORECASE)
SEC_8_REGEX = re.compile(r"^8\s*[-–—]\s*Nil\s+rated", re.IGNORECASE)


def is_any_section_header(line: str) -> bool:
    """Check if a line represents the start of any GSTR-1 section."""
    cleaned = line.strip()
    return bool(
        SEC_4A_REGEX.search(cleaned)
        or SEC_4B_REGEX.search(cleaned)
        or SEC_7_REGEX.search(cleaned)
        or SEC_8_REGEX.search(cleaned)
        or re.match(r"^\d{1,2}[A-Z]?\s*[-–—]\s*[A-Za-z]", cleaned)
    )


def parse_indian_amount(raw_val: str) -> float:
    """Parse Indian currency amount strings into a two-decimal float.
    
    Handles values like '5,36,224.87', '21,848.26', '0.00', and normalized zero.
    Raises ValueError for non-numeric or malformed values.
    """
    if raw_val is None:
        raise ValueError("Amount string is None")
    
    cleaned = raw_val.strip().replace("₹", "").replace("Rs.", "").replace("Rs", "").replace(",", "")
    cleaned = cleaned.replace(" ", "")

    if not cleaned:
        raise ValueError("Amount string is empty after cleaning")

    # Reject if unexpected characters exist
    if not re.match(r"^-?\d+(\.\d+)?$", cleaned):
        raise ValueError(f"Malformed financial number format: '{raw_val}'")

    val = float(cleaned)
    if abs(val) < 1e-9:
        val = 0.0
    return round(val, 2)


def extract_gstin_from_page(page: fitz.Page) -> Tuple[Optional[str], Optional[str]]:
    """Extract and validate GSTIN from page 1.
    
    Returns (gstin, error_message).
    """
    text = page.get_text("text")
    if not text.strip():
        return None, "Page text is empty (scanned or missing text layer)"

    # Look in text blocks first
    blocks = page.get_text("blocks")
    candidate_gstin = None

    for b in blocks:
        lines = [line.strip() for line in b[4].splitlines() if line.strip()]
        for i, line in enumerate(lines):
            if "GSTIN" in line.upper():
                parts = line.split()
                for p in parts:
                    if len(p) == 15 and p[0].isdigit():
                        candidate_gstin = p
                        break
                if not candidate_gstin and i + 1 < len(lines):
                    next_line = lines[i + 1]
                    if len(next_line) == 15 and next_line[0].isdigit():
                        candidate_gstin = next_line
                        break
        if candidate_gstin:
            break

    # Fallback to regex across the full text
    if not candidate_gstin:
        match = re.search(r"\b([0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1})\b", text)
        if match:
            candidate_gstin = match.group(1)

    if not candidate_gstin:
        return None, "GSTIN could not be located on page 1 of return"

    is_valid, err = validate_gstin_detailed(candidate_gstin)
    if not is_valid:
        return candidate_gstin, f"Extracted GSTIN '{candidate_gstin}' failed validation: {err}"

    return candidate_gstin, None


def extract_page1_metadata(page: fitz.Page) -> Tuple[Optional[str], Optional[str], Optional[str], Optional[str]]:
    """Extract and validate Legal name, Financial year, and Tax period from Page 1.
    
    Returns (legal_name, financial_year, tax_period, error_message).
    
    Guarantees:
    - Extracts fields by PDF labels and associated values.
    - Layout-aware: inspects vector tables first (if present), followed by text blocks and lines.
    - Handles whitespace, line-break, and punctuation variations.
    - Validates that all three fields are non-empty strings.
    - Detects ambiguity (multiple conflicting values for the same field).
    - If any field is missing or ambiguous, returns a clear, file-specific error message.
    """
    fy_candidates: List[str] = []
    tp_candidates: List[str] = []
    ln_candidates: List[str] = []

    # Step 1: Attempt table-based extraction if vector tables exist
    try:
        tabs = page.find_tables()
        for t in tabs:
            rows = t.extract()
            for r in rows:
                if not r:
                    continue
                cells = [str(c).strip() if c is not None else "" for c in r]
                for idx, cell in enumerate(cells):
                    norm = re.sub(r"[^a-z0-9]", "", cell.lower())
                    if norm == "financialyear":
                        for sub in cells[idx + 1:]:
                            if sub and not re.search(r"(?i)\b(tax\s*period|gstin|legal\s*name)\b", sub):
                                fy_candidates.append(sub)
                                break
                    elif norm == "taxperiod":
                        for sub in cells[idx + 1:]:
                            if sub and not re.search(r"(?i)\b(financial\s*year|gstin|legal\s*name)\b", sub):
                                tp_candidates.append(sub)
                                break
                    elif "legalname" in norm:
                        for sub in cells[idx + 1:]:
                            if sub and not re.search(r"(?i)\b(trade\s*name|arn|gstin)\b", sub):
                                ln_candidates.append(sub)
                                break
    except Exception as exc:
        logger.debug("Table detection on page 1 had exception: %s", exc)

    # Step 2: Text blocks extraction
    blocks = page.get_text("blocks")
    text_blocks = [b for b in blocks if b[6] == 0]

    for b in text_blocks:
        b_text = b[4].strip()
        lines = [l.strip() for l in b_text.splitlines() if l.strip()]

        # Financial year in block
        m_fy = re.search(r"(?i)\bfinancial\s*year\b\s*[:\-–]?\s*(\d{4}\s*[-–/]\s*\d{2,4})\b", b_text)
        if m_fy:
            fy_candidates.append(m_fy.group(1).strip())
        else:
            for i, l in enumerate(lines):
                if re.search(r"(?i)^financial\s*year\s*[:\-–]?$", l) and i + 1 < len(lines):
                    cand = lines[i + 1]
                    if re.match(r"^\d{4}\s*[-–/]\s*\d{2,4}$", cand):
                        fy_candidates.append(cand)
                        break

        # Tax period in block
        m_tp = re.search(r"(?i)\btax\s*period\b\s*[:\-–]?\s*([^\r\n]+)", b_text)
        if m_tp and m_tp.group(1).strip():
            cand = m_tp.group(1).strip()
            cand = re.split(r"(?i)\b(gstin|legal\s*name|trade\s*name|financial\s*year)\b", cand)[0].strip()
            if cand:
                tp_candidates.append(cand)
        else:
            for i, l in enumerate(lines):
                if re.search(r"(?i)^tax\s*period\s*[:\-–]?$", l) and i + 1 < len(lines):
                    cand = lines[i + 1]
                    if not re.search(r"(?i)(gstin|legal\s*name|trade\s*name|financial\s*year|^\d+\b)", cand):
                        tp_candidates.append(cand)
                        break

        # Legal name in block
        for i, l in enumerate(lines):
            m_ln = re.search(
                r"(?i)(?:2\s*)?(?:\([a-z]\)\s*)?legal\s+name(?:\s+of\s+(?:the\s+)?registered\s+person)?\s*[:\-–]?\s*(.*)",
                l,
            )
            if m_ln:
                val = m_ln.group(1).strip()
                val = re.split(r"(?i)\b(?:\(?b\)?\s*)?trade\s*name\b", val)[0].strip()
                if val:
                    ln_candidates.append(val)
                else:
                    collected = []
                    for j in range(i + 1, len(lines)):
                        next_l = lines[j]
                        if re.search(r"(?i)(?:^\s*\([b-d]\)|^\s*[b-d]\s*[\.\)]|\btrade\s+name\b|\barn\b|\bdescription\b|4a\s*[-–])", next_l):
                            break
                        collected.append(next_l)
                    if collected:
                        ln_candidates.append(" ".join(collected).strip())
                break

    # Step 3: Full text fallback if any candidate list is empty
    full_text = page.get_text("text")
    all_lines = [l.strip() for l in full_text.splitlines() if l.strip()]

    if not fy_candidates:
        m_fy = re.search(r"(?i)\bfinancial\s*year\b\s*[:\-–]?\s*(\d{4}\s*[-–/]\s*\d{2,4})\b", full_text)
        if m_fy:
            fy_candidates.append(m_fy.group(1).strip())
        else:
            for i, l in enumerate(all_lines):
                if re.search(r"(?i)^financial\s*year\s*[:\-–]?$", l) and i + 1 < len(all_lines):
                    cand = all_lines[i + 1]
                    if re.match(r"^\d{4}\s*[-–/]\s*\d{2,4}$", cand):
                        fy_candidates.append(cand)
                        break

    if not tp_candidates:
        m_tp = re.search(r"(?i)\btax\s*period\b\s*[:\-–]?\s*([^\r\n]+)", full_text)
        if m_tp and m_tp.group(1).strip():
            cand = m_tp.group(1).strip()
            cand = re.split(r"(?i)\b(gstin|legal\s*name|trade\s*name|financial\s*year)\b", cand)[0].strip()
            if cand:
                tp_candidates.append(cand)
        if not tp_candidates:
            for i, l in enumerate(all_lines):
                if re.search(r"(?i)^tax\s*period\s*[:\-–]?$", l) and i + 1 < len(all_lines):
                    cand = all_lines[i + 1]
                    if not re.search(r"(?i)(gstin|legal\s*name|trade\s*name|financial\s*year|^\d+\b)", cand):
                        tp_candidates.append(cand)
                        break

    if not ln_candidates:
        for i, l in enumerate(all_lines):
            m_ln = re.search(
                r"(?i)(?:2\s*)?(?:\([a-z]\)\s*)?legal\s+name(?:\s+of\s+(?:the\s+)?registered\s+person)?\s*[:\-–]?\s*(.*)",
                l,
            )
            if m_ln:
                val = m_ln.group(1).strip()
                val = re.split(r"(?i)\b(?:\(?b\)?\s*)?trade\s*name\b", val)[0].strip()
                if val:
                    ln_candidates.append(val)
                else:
                    collected = []
                    for j in range(i + 1, len(all_lines)):
                        next_l = all_lines[j]
                        if re.search(r"(?i)(?:^\s*\([b-d]\)|^\s*[b-d]\s*[\.\)]|\btrade\s+name\b|\barn\b|\bdescription\b|4a\s*[-–])", next_l):
                            break
                        collected.append(next_l)
                    if collected:
                        ln_candidates.append(" ".join(collected).strip())
                break

    # Ambiguity and normalization checks
    # 1. Financial year
    cleaned_fys: List[str] = []
    for c in fy_candidates:
        cleaned = re.sub(r"\s+", "", c)
        if cleaned and cleaned not in cleaned_fys:
            cleaned_fys.append(cleaned)

    if not cleaned_fys:
        return None, None, None, "Financial year could not be located on page 1 of return"
    if len(cleaned_fys) > 1:
        return None, None, None, f"Ambiguous financial year detected on page 1: {cleaned_fys}"
    final_fy = cleaned_fys[0]

    # 2. Tax period
    cleaned_tps: List[str] = []
    for c in tp_candidates:
        cleaned = " ".join(c.split())
        if cleaned and cleaned not in cleaned_tps:
            cleaned_tps.append(cleaned)

    if not cleaned_tps:
        return None, None, None, "Tax period could not be located on page 1 of return"
    if len(cleaned_tps) > 1:
        return None, None, None, f"Ambiguous tax period detected on page 1: {cleaned_tps}"
    final_tp = cleaned_tps[0]

    # 3. Legal name
    cleaned_lns: List[str] = []
    for c in ln_candidates:
        cleaned = " ".join(c.split())
        if cleaned and cleaned not in cleaned_lns:
            cleaned_lns.append(cleaned)

    if not cleaned_lns:
        return None, None, None, "Legal name of the registered person could not be located on page 1 of return"
    if len(cleaned_lns) > 1:
        return None, None, None, f"Ambiguous legal name detected on page 1: {cleaned_lns}"
    final_ln = cleaned_lns[0]

    return final_ln, final_fy, final_tp, None


def parse_summary_row_values(tokens: List[str]) -> Tuple[float, float, float, float]:
    """Parse 4 financial numbers (Value, Integrated Tax, Central Tax, State/UT Tax) from Total row tokens.
    
    Standard GSTR-1 block format:
    ['Total', <record_count>, <doc_type>, <value>, <integrated_tax>, <central_tax>, <state_tax>, <cess>]
    Or variation where record count / doc type are not present:
    ['Total', <value>, <integrated_tax>, <central_tax>, <state_tax>]
    """
    cleaned_tokens = [t.strip() for t in tokens if t.strip()]
    if not cleaned_tokens or cleaned_tokens[0] != "Total":
        raise ValueError("Line block does not start with 'Total'")

    sub_tokens = cleaned_tokens[1:]

    # Known non-numeric document types
    doc_types = {"INVOICE", "NET VALUE", "NET", "NOTE", "NA", "DOCUMENT", "ALL DOCUMENTS"}
    
    # Check layout
    if len(sub_tokens) >= 5 and sub_tokens[0].isdigit() and sub_tokens[1].upper() in doc_types:
        amount_candidates = sub_tokens[2:]
    elif len(sub_tokens) >= 4:
        if sub_tokens[0].upper() in doc_types:
            amount_candidates = sub_tokens[1:]
        elif sub_tokens[0].isdigit() and len(sub_tokens) >= 6:
            amount_candidates = sub_tokens[2:]
        else:
            amount_candidates = sub_tokens
    else:
        raise ValueError(f"Insufficient fields in summary row: {cleaned_tokens}")

    # Parse financial amounts
    amounts = []
    for cand in amount_candidates:
        if is_any_section_header(cand):
            break
        try:
            val = parse_indian_amount(cand)
            amounts.append(val)
        except ValueError:
            pass

    if len(amounts) < 4:
        raise ValueError(f"Expected at least 4 monetary fields (Value, IGST, CGST, SGST), found {len(amounts)} in {cleaned_tokens}")

    value = amounts[0]
    integrated_tax = amounts[1]
    central_tax = amounts[2]
    state_ut_tax = amounts[3]

    return value, integrated_tax, central_tax, state_ut_tax


def extract_pdf(file_path: Union[str, Path]) -> PDFExtractionResult:
    """Extract financial summary records from a GSTR-1 return PDF.
    
    Guarantees:
    - Calculates SHA-256 fingerprint.
    - Validates GSTIN structure and Mod-36 checksum.
    - Extracts Section 4A summary row as Record 1 (Description: '4A').
    - Extracts Section 7 summary row as Record 2 (Description: '7'), handling page breaks.
    - Accurately parses Indian monetary formats without rounding prematurely.
    - Detects empty, scanned, or malformed PDFs and records detailed error messages.
    """
    path = Path(file_path)
    result = PDFExtractionResult(
        file_path=path,
        file_name=path.name,
    )

    if not path.is_file():
        result.is_valid = False
        result.error_message = f"File not found: {path}"
        return result

    # Fingerprint
    try:
        result.sha256 = calculate_sha256(path)
    except Exception as exc:
        result.is_valid = False
        result.error_message = f"Failed to compute file SHA-256: {exc}"
        return result

    # Open PDF
    try:
        doc = fitz.open(str(path))
    except Exception as exc:
        result.is_valid = False
        result.error_message = f"Failed to open PDF document: {exc}"
        return result

    try:
        if len(doc) == 0:
            result.is_valid = False
            result.error_message = "PDF document contains no pages"
            return result

        # Check for scanned/empty text layer
        total_text_len = sum(len(page.get_text("text").strip()) for page in doc)
        if total_text_len < 30:
            result.is_valid = False
            result.error_message = "Scanned PDF or missing OCR text layer"
            return result

        # Extract GSTIN from Page 1
        page1 = doc[0]
        gstin, gstin_err = extract_gstin_from_page(page1)
        if gstin_err:
            result.is_valid = False
            result.error_message = gstin_err
            return result
        result.gstin = gstin

        # Flatten lines across all pages and blocks
        all_lines: List[Tuple[int, str]] = []
        for pno in range(len(doc)):
            page = doc[pno]
            for b in page.get_text("blocks"):
                for line in b[4].splitlines():
                    cleaned_line = line.strip()
                    if cleaned_line:
                        all_lines.append((pno + 1, cleaned_line))

        # State machine across all lines
        state = "INIT"
        row_4a_tokens: Optional[List[str]] = None
        row_7_tokens: Optional[List[str]] = None
        ambiguous_4a = False
        ambiguous_7 = False

        i = 0
        while i < len(all_lines):
            pno, line = all_lines[i]

            # Check Section 4A Heading
            if SEC_4A_REGEX.search(line):
                state = "IN_4A"
                i += 1
                continue

            # Check Section 4B Heading (marks end of 4A)
            elif SEC_4B_REGEX.search(line):
                if state == "IN_4A":
                    state = "AFTER_4A"
                i += 1
                continue

            # Check Section 7 Heading
            elif SEC_7_REGEX.search(line):
                state = "IN_7"
                i += 1
                continue

            # Check Section 8 Heading (marks end of 7)
            elif SEC_8_REGEX.search(line):
                if state == "IN_7":
                    state = "AFTER_7"
                i += 1
                continue

            # Check for Total summary row
            is_total_line = line == "Total" or (line.startswith("Total") and (len(line) == 5 or line[5] in (" ", "\t")))
            if is_total_line:
                # Collect summary tokens until next section header, next Total, or up to 8 tokens
                chunk = line.split()
                k = i + 1
                while k < len(all_lines) and len(chunk) < 8:
                    next_tok = all_lines[k][1]
                    if (
                        next_tok == "Total"
                        or (next_tok.startswith("Total") and (len(next_tok) == 5 or next_tok[5] in (" ", "\t")))
                        or is_any_section_header(next_tok)
                    ):
                        break
                    for sub_tok in next_tok.split():
                        if len(chunk) < 8:
                            chunk.append(sub_tok)
                    k += 1

                if state == "IN_4A":
                    if row_4a_tokens is not None:
                        ambiguous_4a = True
                    else:
                        row_4a_tokens = chunk
                elif state == "IN_7":
                    if row_7_tokens is not None:
                        ambiguous_7 = True
                    else:
                        row_7_tokens = chunk

            i += 1

        if ambiguous_4a:
            result.is_valid = False
            result.error_message = "Ambiguous multiple 'Total' rows encountered in Section 4A"
            return result

        if ambiguous_7:
            result.is_valid = False
            result.error_message = "Ambiguous multiple 'Total' rows encountered in Section 7"
            return result

        # Validate extraction of both sections
        if not row_4a_tokens:
            result.is_valid = False
            result.error_message = "Section 4A summary row 'Total' not found"
            return result

        if not row_7_tokens:
            result.is_valid = False
            result.error_message = "Section 7 summary row 'Total' not found"
            return result

        # Parse numeric fields for 4A
        try:
            val_4a, igst_4a, cgst_4a, sgst_4a = parse_summary_row_values(row_4a_tokens)
        except Exception as exc:
            result.is_valid = False
            result.error_message = f"Failed to parse numeric fields in Section 4A summary: {exc}"
            return result

        # Parse numeric fields for 7
        try:
            val_7, igst_7, cgst_7, sgst_7 = parse_summary_row_values(row_7_tokens)
        except Exception as exc:
            result.is_valid = False
            result.error_message = f"Failed to parse numeric fields in Section 7 summary: {exc}"
            return result

        # Extract and validate Page 1 metadata (Legal name, Financial year, Tax period)
        legal_name, fin_year, tax_period, meta_err = extract_page1_metadata(page1)
        if meta_err:
            result.is_valid = False
            result.error_message = meta_err
            return result

        result.legal_name = legal_name
        result.financial_year = fin_year
        result.tax_period = tax_period

        # Construct records
        record_1 = GSTR1Record(
            gstin=result.gstin,
            description="4A",
            value=val_4a,
            integrated_tax=igst_4a,
            central_tax=cgst_4a,
            state_ut_tax=sgst_4a,
            source_file=path.name,
            legal_name=legal_name,
            financial_year=fin_year,
            tax_period=tax_period,
        )

        record_2 = GSTR1Record(
            gstin=result.gstin,
            description="7",
            value=val_7,
            integrated_tax=igst_7,
            central_tax=cgst_7,
            state_ut_tax=sgst_7,
            source_file=path.name,
            legal_name=legal_name,
            financial_year=fin_year,
            tax_period=tax_period,
        )

        result.records = [record_1, record_2]
        result.is_valid = True
        result.error_message = None
        return result

    except Exception as exc:
        logger.exception("Unexpected error extracting PDF %s", path.name)
        result.is_valid = False
        result.error_message = f"Extraction failed with error: {exc}"
        return result
    finally:
        doc.close()
