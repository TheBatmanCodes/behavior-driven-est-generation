import argparse
import json
import re
import copy
import sys
import time
import subprocess
import tempfile
from pathlib import Path
from collections import defaultdict

import cv2
import numpy as np
import requests
import fitz  # PyMuPDF
from docx import Document as DocxDocument

# ── Model config ───────────────────────────────────────────────────────────────
OLLAMA_BASE_URL = "http://127.0.0.1:11434"
MODEL_STANDARD     = "qwen2.5:14b-instruct-q4_K_M"
MODEL_ARBITRATION  = "qwen2.5:14b-instruct-q4_K_M"

REQUEST_TIMEOUT    = 360
MAX_CHUNK_CHARS    = 20000   # raised from 14000 — fault + arb sections need more headroom
MAX_RETRY_ATTEMPTS = 3

# ── Image-crop configuration (from image_extractor_final_pages.py) ─────────────
# Keys are 1-based page numbers; values are (x1, y1, x2, y2) pixel boxes at scale=2.0
PAGE_CROPS = {
    4:  (97,  226, 1202, 1418),
    9:  (51,  627, 1128, 1418),
    11: (189, 597,  864,  991),
    14: (190, 403,  997,  555),
    15: (195, 589,  947, 1041),
}
DEFAULT_CROP_PAGES = list(PAGE_CROPS.keys())
RENDER_SCALE       = 2.0


# ══════════════════════════════════════════════════════════════════════════════
# DOCX → PDF CONVERSION
# ══════════════════════════════════════════════════════════════════════════════

def convert_docx_to_pdf(docx_path: str, out_dir: Path) -> str | None:
    """
    Convert DOCX to PDF.

    Priority:
    1. docx2pdf (Windows + MS Word)
    2. LibreOffice headless

    Returns:
        PDF path string on success
        None on failure
    """

    import shutil

    out_dir.mkdir(parents=True, exist_ok=True)

    docx_path = Path(docx_path).resolve()
    pdf_path = out_dir / f"{docx_path.stem}.pdf"

    print(f"  [CONV] Source DOCX: {docx_path}")

    # ─────────────────────────────────────────────────────────────
    # OPTION 1 — docx2pdf
    # ─────────────────────────────────────────────────────────────
    try:
        from docx2pdf import convert

        print("  [CONV] Trying docx2pdf...")

        convert(str(docx_path), str(pdf_path))

        if pdf_path.exists() and pdf_path.stat().st_size > 0:
            print(f"  [CONV] docx2pdf success → {pdf_path}")
            return str(pdf_path)

        print("  [CONV] docx2pdf did not create PDF.")

    except Exception as e:
        print(f"  [CONV] docx2pdf failed ({e})")

    # ─────────────────────────────────────────────────────────────
    # OPTION 2 — LibreOffice
    # ─────────────────────────────────────────────────────────────
    try:
        print("  [CONV] Trying LibreOffice...")

        libreoffice_candidates = [
            shutil.which("soffice"),
            shutil.which("libreoffice"),
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]

        soffice = None

        for candidate in libreoffice_candidates:
            if candidate and Path(candidate).exists():
                soffice = candidate
                break

        if not soffice:
            print("  [CONV] LibreOffice executable not found.")
            return None

        print(f"  [CONV] Using LibreOffice: {soffice}")

        cmd = [
            soffice,
            "--headless",
            "--convert-to",
            "pdf",
            str(docx_path),
            "--outdir",
            str(out_dir),
        ]

        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=180,
        )

        print(f"  [CONV] Return code: {result.returncode}")

        if result.stdout.strip():
            print(f"  [CONV] stdout: {result.stdout.strip()}")

        if result.stderr.strip():
            print(f"  [CONV] stderr: {result.stderr.strip()}")

        if pdf_path.exists() and pdf_path.stat().st_size > 0:
            print(f"  [CONV] LibreOffice success → {pdf_path}")
            return str(pdf_path)

        print("  [CONV] LibreOffice did not create PDF.")

    except subprocess.TimeoutExpired:
        print("  [CONV] LibreOffice timed out.")

    except Exception as e:
        print(f"  [CONV] LibreOffice error: {e}")

    # ─────────────────────────────────────────────────────────────
    # FAILED
    # ─────────────────────────────────────────────────────────────
    print("[ERROR] DOCX→PDF conversion failed.")
    return None


# ══════════════════════════════════════════════════════════════════════════════
# PDF IMAGE CROPPING  (image_extractor_final_pages.py logic)
# ══════════════════════════════════════════════════════════════════════════════

def _render_page(page, scale: float = RENDER_SCALE) -> np.ndarray:
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    if pix.n == 4:
        img = cv2.cvtColor(img, cv2.COLOR_RGBA2RGB)
    return img


def _crop_box(img: np.ndarray, box: tuple) -> np.ndarray:
    x1, y1, x2, y2 = box
    h, w = img.shape[:2]
    x1 = max(0, min(x1, w - 1))
    y1 = max(0, min(y1, h - 1))
    x2 = max(x1 + 1, min(x2, w))
    y2 = max(y1 + 1, min(y2, h))
    return img[y1:y2, x1:x2]


def _trim_whitespace(img: np.ndarray, threshold: int = 250, margin: int = 10) -> np.ndarray:
    gray = cv2.cvtColor(img, cv2.COLOR_RGB2GRAY)
    mask = gray < threshold
    ys, xs = np.where(mask)
    if len(xs) == 0:
        return img
    x1, y1 = xs.min(), ys.min()
    x2, y2 = xs.max(), ys.max()
    x1 = max(0, x1 - margin)
    y1 = max(0, y1 - margin)
    x2 = min(img.shape[1], x2 + margin + 1)
    y2 = min(img.shape[0], y2 + margin + 1)
    return img[y1:y2, x1:x2]


def extract_cropped_diagrams(
    pdf_path: str,
    pages: list[int],
    out_dir: Path,
    scale: float = RENDER_SCALE,
    prefix: str = "diagram",
) -> list[dict]:
    """
    Render the given pages from the PDF, apply PAGE_CROPS, trim whitespace,
    and save as PNG files.  Returns a list of diagram dicts compatible with
    schema["state_diagrams"].
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = fitz.open(pdf_path)
    total_pages = len(doc)
    saved = []
    n = 1

    for page_no in pages:
        if page_no < 1 or page_no > total_pages:
            print(f"  [SKIP] Page {page_no} out of range (document has {total_pages} pages)")
            continue

        img = _render_page(doc[page_no - 1], scale)
        box = PAGE_CROPS.get(page_no)
        if box is not None:
            img = _crop_box(img, box)
        img = _trim_whitespace(img)

        png_name = f"{prefix}_{n}_page{page_no}.png"
        png_path = out_dir / png_name
        cv2.imwrite(str(png_path), cv2.cvtColor(img, cv2.COLOR_RGB2BGR))
        print(f"  [CROP] {png_path}")

        saved.append({
            "diagram_id":    f"{prefix}_{n:02d}",
            "image_path":    str(png_path),
            "page_number":   page_no,
            "diagram_title": f"Diagram from page {page_no}",
            "states":        [],
            "transitions":   [],
        })
        n += 1

    doc.close()
    print(f"[CROP] {len(saved)} diagram(s) saved to {out_dir}")
    return saved


# ══════════════════════════════════════════════════════════════════════════════
# CONNECTOR PIN EXTRACTION
# ══════════════════════════════════════════════════════════════════════════════

PIN_SIGNAL_PATTERNS = [
    (r"door\s*open\s*command",    "Door Open Command Output"),
    (r"door\s*close\s*command",   "Door Close Command Output"),
    (r"door\s*unlatch\s*command", "Door Unlatch Command"),
    (r"air\s*dump",               "Air Dump Command Output"),
    (r"door\s*entry\s*release",   "Door Entry Release Output"),
    (r"park\s*brake",             "Park Brake Command Output"),
    (r"indicator\s*lamp",         "Indicator Lamp Output"),
    (r"buzzer",                   "Buzzer Output"),
]

# FIX (v10): Broadened to capture full BCM pin IDs like J1J, J4E13, J4E9.
# Old pattern r"\b(J\d+[A-Z]\d*|J\d+[A-Z])\b" silently truncated J4E13 → J4E.
# New pattern handles: J<digit(s)><letter(s)><optional digits>  e.g. J4E13, J1J, J4E9
PIN_ID_PATTERN = re.compile(r"\b(J[A-Z0-9]{1,2}[A-Z][0-9]{0,3})\b")


# FIX (v10): Regex to detect pin IDs embedded in Markdown table rows produced by read_esi().
# Handles rows like: | BCM Door Open Command pin | J4E13 |
_PIN_TABLE_ROW = re.compile(
    r"\|\s*(?P<signal>[^\|]{5,80}?)\s*\|\s*(?P<pin>J[A-Z0-9]{1,2}[A-Z][0-9]{0,3})\s*\|",
    re.IGNORECASE,
)


def _extract_pins_from_tables(full_text: str) -> dict:
    """Secondary scanner: catches pins that appear as the second column of a Markdown table row."""
    pins = {}
    for m in _PIN_TABLE_ROW.finditer(full_text):
        sig   = m.group("signal").strip().lower()
        pinid = m.group("pin").strip()
        for pattern, signal_name in PIN_SIGNAL_PATTERNS:
            if re.search(pattern, sig):
                if signal_name not in pins:
                    pins[signal_name] = pinid
                    print(f"  [PIN-TABLE] {signal_name} → {pinid}")
                break
    return pins


def extract_connector_pins(full_text: str) -> dict:
    """Scan physical description section for BCM pin references like J1J, J4E13, J4E9.

    FIX (v10):
    - Uses findall() to collect ALL pin tokens per line (not just the first search hit).
    - Picks the longest match to prefer J4E13 over a partial J4E.
    - Merges results with _extract_pins_from_tables() for table-cell coverage.

    FIX (v11):
    - Normalizes colon-format pins (J4:E13 → J4E13) before scanning.
      ESI physical section uses colon separators that PINIDPATTERN does not match.
    """
    # Normalize colon-format pin IDs before any scanning: J4:E13 → J4E13
    full_text = re.sub(r"\b(J[A-Z0-9]{1,2}):([A-Z][0-9]{0,3})\b", r"\1\2", full_text)

    pins: dict = {}
    for line in full_text.split("\n"):
        all_pins = PIN_ID_PATTERN.findall(line)
        if not all_pins:
            continue
        # Prefer the longest match (most specific) on this line
        pin_id = max(all_pins, key=len)
        line_lower = line.lower()
        for pattern, signal_name in PIN_SIGNAL_PATTERNS:
            if re.search(pattern, line_lower):
                if signal_name not in pins:
                    pins[signal_name] = pin_id
                    print(f"  [PIN] {signal_name} → {pin_id}")
                break

    # Merge with table-row scanner; inline results take priority
    table_pins = _extract_pins_from_tables(full_text)
    for sig, pid in table_pins.items():
        if sig not in pins:
            pins[sig] = pid

    return pins


# ══════════════════════════════════════════════════════════════════════════════
# TEXT UTILITIES
# ══════════════════════════════════════════════════════════════════════════════

def dedupe_consecutive_lines(text: str) -> str:
    lines = [ln.rstrip() for ln in text.splitlines()]
    out, prev = [], None
    for ln in lines:
        if ln != prev:
            out.append(ln)
        prev = ln
    return "\n".join(out)


def norm(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(s).lower()).strip()


def safe_json_extract(text: str):
    text = str(text).strip()
    for pat in [r"\{.*\}", r"\[.*\]"]:
        m = re.search(pat, text, re.DOTALL)
        if m:
            try:
                return json.loads(m.group(0))
            except Exception:
                pass
    try:
        return json.loads(text)
    except Exception:
        return None


def extract_first_balanced_json(text: str):
    text = str(text)
    start = text.find("{")
    if start == -1:
        return None
    depth, in_str, esc = 0, False, False
    for i in range(start, len(text)):
        c = text[i]
        if esc:
            esc = False
            continue
        if c == "\\":
            esc = True
            continue
        if c == '"':
            in_str = not in_str
            continue
        if in_str:
            continue
        if c == "{":
            depth += 1
        elif c == "}":
            depth -= 1
            if depth == 0:
                try:
                    return json.loads(text[start : i + 1])
                except Exception:
                    return None
    return None


# ══════════════════════════════════════════════════════════════════════════════
# SCHEMA HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def deterministic_comm_extraction(full_text: str) -> list:
    """
    Deterministic fallback: parse J1939 PGN/SPN rows directly from the text.
    Catches cases where the LLM misses rows from the communication table.
    """
    results = []
    row_pat = re.compile(
        r"(Proprietary\s*B|Cruise\s+Control/Vehicle\s+Speed\s*\d*)"
        r".*?(Aggregate Door Switch Status|Wheel-Based Vehicle Speed)"
        r".*?(\d{4,6}).*?(\d{2,6})",
        re.IGNORECASE | re.DOTALL,
    )
    known_spns: set = set()
    for m in row_pat.finditer(full_text):
        pgn_name = m.group(1).strip()
        spn_name = m.group(2).strip()
        pgn_val  = m.group(3).strip()
        spn_val  = m.group(4).strip()
        if spn_val in known_spns:
            continue
        known_spns.add(spn_val)
        results.append({
            "pgn_name":     pgn_name,
            "spn_name":     spn_name,
            "pgn":          pgn_val,
            "spn":          spn_val,
            "message_rate": "",
            "direction":    "Tx" if "Aggregate" in spn_name else "Rx",
        })
        print(f"  [DET_COMM] {pgn_name} SPN={spn_val} ({spn_name})")
    return results


def ensure_schema_defaults(schema: dict, esi_stem: str = "") -> dict:
    """
    Ensure required top-level fields have sane defaults.
    Defined here in Extraction9.py — do NOT import from Extraction7/8.
    """
    if not schema.get("document_id"):
        doc_id = (
            re.sub(r"[_ ]Version[_ ].+", "", esi_stem, flags=re.IGNORECASE)
            .replace("_", "-")
            .strip("-")
            if esi_stem
            else ""
        )
        schema["document_id"] = doc_id or "UNKNOWN"
    if not isinstance(schema.get("communication_messages"), list):
        schema["communication_messages"] = []
    return schema


def deterministic_fault_extraction(full_text: str) -> list:
    """
    Deterministic fallback: parse SPN/FMI pairs directly from raw text using regex.
    Catches cases where the LLM misses table rows.

    Expected pattern from ESI fault table rows:
        Overcurrent at BCM Door Unlatch Command pin  → DM1: FMI = 6  SPN = 522263
        Undercurrent at BCM Door Unlatch Command pin → DM1: FMI = 5  SPN = 522263

    Latching rule (per ESI spec):
        Overcurrent (FMI 6) → "Upon heal, hold until key cycle"  → latching = True
        Undercurrent (FMI 5) → "Upon heal, resume normal function" → latching = False
    """
    results = []
    # Match each fault row individually — use a tight window (no DOTALL cross-row bleed)
    # Pattern: "Overcurrent/Undercurrent at BCM ... pin" then "DM1: FMI = N  SPN = N"
    # Allow up to 300 chars between them (one table cell worth), NOT across multiple rows
    fault_block_pattern = re.compile(
        r"(Overcurrent|Undercurrent)\s+at\s+(BCM\s+[^\n]{5,80}?pin)"
        r"[^\n]{0,300}?"
        r"DM1:\s*FMI\s*=\s*(\d+)\s+SPN\s*=\s*(\d+)",
        re.IGNORECASE,   # NO re.DOTALL — keeps each match within its own line block
    )
    for m in fault_block_pattern.finditer(full_text):
        fault_type_raw = m.group(1).strip()
        location       = m.group(2).strip()
        fmi_val        = int(m.group(3))
        spn_val        = int(m.group(4))

        is_overcurrent = "overcurrent" in fault_type_raw.lower()
        fault_type     = "Short to Ground" if is_overcurrent else "Open Circuit"
        fmi_desc       = (
            "Current above normal (short to ground)" if is_overcurrent
            else "Current below normal (open circuit)"
        )

        # Latching is determined by fault TYPE, not by scanning surrounding text:
        #   Overcurrent (FMI 6) = "hold until key cycle" = latching
        #   Undercurrent (FMI 5) = "resume normal function" = not latching
        # This matches the ESI spec exactly and avoids context-window bleed.
        latching = is_overcurrent

        results.append({
            "fault_type":     fault_type,
            "fault_location": location,
            "connector_pin":  "",
            "detection_time": "",
            "latching":       latching,
            "expected_diagnostic": {
                "spn":             spn_val,
                "fmi":             fmi_val,
                "fmi_description": fmi_desc,
            },
            "dm1_text": "",
        })
        print(f"  [DET_FAULT] {fault_type} @ {location} "
              f"SPN={spn_val} FMI={fmi_val} latching={latching}")

    return results


def deterministic_feature_code_extraction(full_text: str) -> list:
    """
    Deterministic fallback: extract software and sales feature codes from plain paragraph text.
    The LLM misses numeric codes (e.g. 0597594, 0047DYL) when they appear outside a table.

    FIX (v12 — Issues 2 & 3):
    - Broaden software pattern to ANY 7-digit code when near a "feature code" context heading,
      in addition to the original 05XXXXX prefix scan.
    - Extract surrounding label text (e.g. "BCM PROG, SWITCH, DOOR CONTROL") that appears on
      the same line as the code so the Writing script can render a human-readable description.

    Patterns:
      - Software codes: 7-digit numbers starting with 05 (e.g. 0597594, 0597604)
      - Extended:       any 7-digit code found within a "Feature Code" labelled section
      - Sales codes:    7-char alphanumeric starting with 0047 (e.g. 0047DYL)
    """
    results = []
    seen: set = set()

    # ── Pass 1: original 05XXXXX prefix scan (high confidence, always run) ──────
    for m in re.finditer(r"\b(05\d{5})\b", full_text):
        val = m.group(1)
        if val not in seen:
            seen.add(val)
            # Try to capture a description label on the same line
            line_start = full_text.rfind("\n", 0, m.start()) + 1
            line_end   = full_text.find("\n", m.end())
            line       = full_text[line_start:line_end if line_end != -1 else len(full_text)]
            label      = _extract_feature_code_label(line, val)
            results.append({
                "code_type":   "Software",
                "code_value":  val,
                "description": label,
            })

    # ── Pass 2: any 7-digit code in a "Feature Code" context section ────────────
    feature_code_section = re.search(
        r"(?i)(feature\s*code|software\s*code)[^\n]*\n([\s\S]{0,4000}?)(?=\n\d+[\.\s]|\Z)",
        full_text,
    )
    if feature_code_section:
        section_text = feature_code_section.group(0)
        for m in re.finditer(r"\b(\d{7})\b", section_text):
            val = m.group(1)
            if val not in seen:
                seen.add(val)
                line_start = section_text.rfind("\n", 0, m.start()) + 1
                line_end   = section_text.find("\n", m.end())
                line       = section_text[line_start:line_end if line_end != -1 else len(section_text)]
                label      = _extract_feature_code_label(line, val)
                results.append({
                    "code_type":   "Software",
                    "code_value":  val,
                    "description": label,
                })

    # ── Pass 3: sales codes 0047XXXXX ──────────────────────────────────────────
    for m in re.finditer(r"\b(0047[A-Z0-9]{2,4})\b", full_text):
        val = m.group(1)
        if val not in seen:
            seen.add(val)
            line_start = full_text.rfind("\n", 0, m.start()) + 1
            line_end   = full_text.find("\n", m.end())
            line       = full_text[line_start:line_end if line_end != -1 else len(full_text)]
            label      = _extract_feature_code_label(line, val)
            results.append({
                "code_type":   "Sales",
                "code_value":  val,
                "description": label,
            })

    return results


def _extract_feature_code_label(line: str, code_val: str) -> str:
    """Extract a human-readable label from the remainder of the line after the code value.
    Example line: '0597594, BCM PROG, SWITCH, DOOR CONTROL'
    Returns:      'BCM PROG, SWITCH, DOOR CONTROL'
    """
    # Remove the code itself and clean up punctuation/whitespace around it
    remainder = line.replace(code_val, "", 1).strip().lstrip(",").lstrip("|").strip()
    # Drop pipe-separated table artefacts (e.g. ' | --- |')
    remainder = re.sub(r"^\|+|\|+$|---+", "", remainder).strip()
    # Truncate to something sane
    if len(remainder) > 120:
        remainder = remainder[:120].rsplit(",", 1)[0].strip()
    return remainder
    """
    Fill in missing SPN/FMI for any fault entries where the LLM left them blank.
    Uses fault_type text as a heuristic. Called in Step 3.5.
    Note: ensure_schema_defaults and repair_faults_from_raw are defined here in
    Extraction9.py — do NOT import them from earlier iterations (Extraction7/8).
    """
    faults = schema.get("fault_conditions") or schema.get("faultconditions") or []
    for f in faults:
        diag = f.get("expected_diagnostic") or f.get("expecteddiagnostic") or {}
        if diag.get("spn") in ["", None] or diag.get("fmi") in ["", None]:
            ft = str(f.get("fault_type") or f.get("faulttype") or "").lower()
            if "open circuit" in ft or "undercurrent" in ft:
                diag["spn"] = diag.get("spn") or 3971
                diag["fmi"] = diag.get("fmi") or 5
            elif "short to ground" in ft or "overcurrent" in ft:
                diag["spn"] = diag.get("spn") or 3971
                diag["fmi"] = diag.get("fmi") or 6
            f["expected_diagnostic"] = diag
    return schema


def normalize_dia02(schema: dict) -> dict:
    """FIX (v12 — Issue 7): Extend heuristic fallback from DIA_02 only to all three
    arbitration blocks A, B, C.  The old code only patched DIA_02; blocks A/B/C
    typically carry block_id 'A'/'B'/'C' or block_name containing those letters.
    Each block gets its canonical state set when states[] is empty after LLM extraction."""
    _dia_trace = {
        "source_section": "state_diagram_heuristic",
        "confidence": "medium",
        "extraction_method": "heuristic",
    }

    # Canonical fallback state sets for each arbitration block
    _BLOCK_STATES = {
        "A": [
            {"state_id": "1A", "state_name": "No Door Open/Close Request",
             "description": "No Door Open/Close Request",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Request", "value": "Inactive"},
                         {"signal": "Door Close Request", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "2A", "state_name": "Door Open Request Active",
             "description": "Door Open Request Active",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Request", "value": "Active"},
                         {"signal": "Door Close Request", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "3A", "state_name": "Door Close Request Active",
             "description": "Door Close Request Active",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Request", "value": "Inactive"},
                         {"signal": "Door Close Request", "value": "Active"}],
             "timeout": "", "trace": _dia_trace},
        ],
        "B": [
            {"state_id": "1B", "state_name": "Door Latch Relay De-energised",
             "description": "Door latch relay in default (de-energised) state",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Latch Relay", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "2B", "state_name": "Door Latch Relay Energised",
             "description": "Door latch relay energised — doors unlatched",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Latch Relay", "value": "Active"}],
             "timeout": "", "trace": _dia_trace},
        ],
        "C": [
            {"state_id": "1C", "state_name": "No Door Open/Close Command",
             "description": "No door open or close command active",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Command", "value": "Inactive"},
                         {"signal": "Door Close Command", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "2C", "state_name": "Door Open Command Active",
             "description": "BCM activates Door Open Command Output",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Command", "value": "Active"},
                         {"signal": "Door Close Command", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "3C", "state_name": "Door Close Command Active",
             "description": "BCM activates Door Close Command Output",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Command", "value": "Inactive"},
                         {"signal": "Door Close Command", "value": "Active"}],
             "timeout": "", "trace": _dia_trace},
        ],
        # Legacy DIA_02 entry kept for backward compatibility
        "DIA_02": [
            {"state_id": "1A", "state_name": "No Door Open/Close Request",
             "description": "No Door Open/Close Request",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Request", "value": "Inactive"},
                         {"signal": "Door Close Request", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "2A", "state_name": "Door Open Request Active",
             "description": "Door Open Request Active",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Request", "value": "Active"},
                         {"signal": "Door Close Request", "value": "Inactive"}],
             "timeout": "", "trace": _dia_trace},
            {"state_id": "3A", "state_name": "Door Close Request Active",
             "description": "Door Close Request Active",
             "entry_actions": [], "exit_actions": [], "conditions": [],
             "outputs": [{"signal": "Door Open Request", "value": "Inactive"},
                         {"signal": "Door Close Request", "value": "Active"}],
             "timeout": "", "trace": _dia_trace},
        ],
    }

    blocks = schema.get("arbitration_blocks") or schema.get("arbitrationblocks") or []
    for blk in blocks:
        bid  = str(blk.get("block_id") or blk.get("blockid") or "").strip().upper()
        name = str(blk.get("block_name") or blk.get("blockname") or "").strip().upper()
        raw  = str(blk.get("description") or blk.get("raw_text") or "").lower()

        # Determine which canonical key applies
        canonical_key = None
        if bid in _BLOCK_STATES:
            canonical_key = bid
        elif "BLOCK DIAGRAM" in name or "BLOCK DIAGRAM" in raw.upper():
            canonical_key = "DIA_02"
        else:
            # Match single-letter suffix: block_id "ARBITRATION_BLOCK_A" → "A"
            for letter in ("A", "B", "C"):
                if bid.endswith(letter) or name.endswith(letter) or f"BLOCK {letter}" in name:
                    canonical_key = letter
                    break

        if canonical_key and not blk.get("states"):
            blk["states"] = _BLOCK_STATES[canonical_key]
            print(f"  [DIA_REPAIR] Injected {len(blk['states'])} states into block {bid!r} "
                  f"(key={canonical_key}) via heuristic fallback")

        if canonical_key == "A" and not blk.get("state_transitions"):
            blk["state_transitions"] = [
                {"from_state": "1A", "to_state": "2A",
                 "guard_condition": "Feature Status Available AND BusDoorOpenSwitchStatus Active"},
                {"from_state": "1A", "to_state": "3A",
                 "guard_condition": "Feature Status Available AND BusDoorCloseSwitchStatus Active"},
                {"from_state": "2A", "to_state": "3A",
                 "guard_condition": "Door Open Request Active AND BusDoorCloseSwitchStatus Active"},
            ]
        elif canonical_key == "DIA_02" and not blk.get("state_transitions"):
            blk["state_transitions"] = [
                {"from_state": "1A", "to_state": "2A",
                 "guard_condition": "Feature Status Available AND BusDoorOpenSwitchStatus Active"},
                {"from_state": "1A", "to_state": "3A",
                 "guard_condition": "Feature Status Available AND BusDoorCloseSwitchStatus Active"},
                {"from_state": "2A", "to_state": "3A",
                 "guard_condition": "Door Open Request Active AND BusDoorCloseSwitchStatus Active"},
            ]

        if "trace" not in blk:
            blk["trace"] = _dia_trace

    return schema


def clean_fault_locations(schema: dict) -> dict:
    for fault in schema.get("fault_conditions", []):
        loc = str(fault.get("fault_location") or "")
        if loc and not loc.lower().startswith("bcm"):
            fault["fault_location"] = "BCM " + loc
    return schema


# ══════════════════════════════════════════════════════════════════════════════
# TABLE / DOCX READING
# ══════════════════════════════════════════════════════════════════════════════

def table_to_markdown(table) -> str:
    rows = []
    for i, row in enumerate(table.rows):
        cells = [cell.text.strip().replace("|", "\\|") for cell in row.cells]
        rows.append(" | ".join(cells))
        if i == 0:
            rows.append(" | ".join(["---"] * len(cells)))
    return "\n".join(rows)


def table_rows_to_dicts(table):
    rows = [[c.text.strip() for c in r.cells] for r in table.rows]
    if not rows:
        return []
    headers = rows[0]
    return [
        {
            headers[i] if i < len(headers) else f"col_{i}": row[i] if i < len(row) else ""
            for i in range(len(headers))
        }
        for row in rows[1:]
    ]


def read_docx(path: str) -> str:
    doc = DocxDocument(path)
    lines_with_tables = []
    table_iter = iter(doc.tables)
    SKIP_HEADINGS = {"revision history", "feature design team", "references"}
    skip_mode = False

    for block in doc.element.body:
        tag = block.tag.split("}")[-1]
        if tag == "p":
            text = "".join(n.text or "" for n in block.iter() if n.tag.endswith("}t")).strip()
            if not text:
                continue
            if text.lower() in SKIP_HEADINGS:
                skip_mode = True
                continue
            if re.match(r"^\d+", text):
                skip_mode = False
            if not skip_mode:
                lines_with_tables.append(text)
        elif tag == "tbl" and not skip_mode:
            try:
                tbl_obj = next(table_iter)
                lines_with_tables.append(table_to_markdown(tbl_obj))
            except StopIteration:
                pass

    return "\n".join(lines_with_tables)


def read_pdf(path: str) -> str:
    doc = fitz.open(path)
    pages = []
    for i, page in enumerate(doc):
        text = page.get_text("text").strip()
        if text:
            pages.append(f"--- PAGE {i+1} ---\n{text}")
    return "\n".join(pages)


def read_esi(path: str) -> str:
    ext = Path(path).suffix.lower()
    if ext == ".docx":
        return read_docx(path)
    elif ext == ".pdf":
        return read_pdf(path)
    else:
        raise ValueError(f"Unsupported format: {ext}")


# ══════════════════════════════════════════════════════════════════════════════
# SECTION SPLITTING
# ══════════════════════════════════════════════════════════════════════════════

TOP_SECTION_PATTERNS = {
    "featurescope":          r"(?i)(1[\.\s]feature.scope|physical.desc|requirements)",
    "functional_description":r"(?i)(1[\.\s]?2[\.\s]functional.desc|functional.description)",
    "physical_description":  r"(?i)(1[\.\s]?1[\.\s]physical.desc|physical.description|4[\.\s]?1[\.\s]physical)",
    "requirements":          r"(?i)(3[\.\s]requirements?.and|general.system)",
    "communication":         r"(?i)(4[\.\s\.2]communication.messages?)",
    "arbitration":           r"(?i)(4[\.\s\.3]arbitration)",
    "faultdiagnostics":      r"(?i)(4[\.\s\.4]fault.and.diag|defined.param|fault.condition|diagnostic.condition)",
    "supplemental":          r"(?i)(4[\.\s\.(5|6)]supplemental|operating.env|programmable)",
    "regulatory":            r"(?i)(5[\.\s]regulatory|governmental.regulatory|government.regulation)",
    "industry_standards":    r"(?i)(7[\.\s]industry.standard|SAE[\s\.]standard|ANSI|ISO[\s\.]standard)",
}

ARBITRATION_BLOCK_PATTERN = r"(?i)(A|B|C|4\.3\.)[\s\-\.]+(block|ab[c]|state.diagram)"


def split_by_sections(full_text: str) -> dict:
    lines = full_text.split("\n")
    buckets = {k: [] for k in TOP_SECTION_PATTERNS}
    buckets["other"] = []
    current = "other"
    for line in lines:
        for name, pattern in TOP_SECTION_PATTERNS.items():
            if re.search(pattern, line):
                current = name
                break
        buckets[current].append(line)

    result = {}
    for name, content_lines in buckets.items():
        text = "\n".join(content_lines).strip()
        if not text:
            continue
        if name == "arbitration":
            sub_blocks = split_arbitration_blocks(text)
            for subname, subtext in sub_blocks.items():
                result[subname] = subtext[:MAX_CHUNK_CHARS]
        else:
            result[name] = text[:MAX_CHUNK_CHARS]
    return result


def split_arbitration_blocks(arb_text: str) -> dict:
    lines = arb_text.split("\n")
    blocks: dict[str, list] = {}
    current_block = "arbitration_general"
    current_lines: list[str] = []

    for line in lines:
        if re.search(ARBITRATION_BLOCK_PATTERN, line):
            if current_lines:
                blocks[current_block] = "\n".join(current_lines)
            label_match = re.search(r"([A-Ca-c])[\s\-\.]", line)
            current_block = (
                f"arbitration_block_{label_match.group(1).upper()}"
                if label_match
                else f"arbitration_sub_{len(blocks)+1}"
            )
            current_lines = [line]
        else:
            current_lines.append(line)

    if current_lines:
        blocks[current_block] = "\n".join(current_lines)
    if len(blocks) <= 1:
        blocks = {"arbitration": arb_text}
    return blocks


# ══════════════════════════════════════════════════════════════════════════════
# OLLAMA LLM CALLS
# ══════════════════════════════════════════════════════════════════════════════

def ollama_generate(model: str, system: str, prompt: str, temperature: float = 0.1) -> str:
    payload = {
        "model": model, "system": system, "prompt": prompt,
        "stream": False,
        "options": {"temperature": temperature, "num_ctx": 32768, "num_predict": 8192},
    }
    try:
        resp = requests.post(
            f"{OLLAMA_BASE_URL}/api/generate", json=payload, timeout=REQUEST_TIMEOUT
        )
        resp.raise_for_status()
    except requests.exceptions.ConnectionError:
        print("ERROR: Cannot connect to Ollama. Run `ollama serve`")
        sys.exit(1)
    except requests.exceptions.Timeout:
        print(f"  [WARN] Ollama timed out after {REQUEST_TIMEOUT}s")
        return ""
    return resp.json().get("response", "")


def parse_json_from_response(response: str):
    cleaned = re.sub(r"^```json\s*|^```\s*|\s*```$", "", response.strip()).rstrip("`").strip()
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        pass
    for pattern in [r"\{.*\}", r"\[.*\]"]:
        match = re.search(pattern, cleaned, re.DOTALL)
        if match:
            try:
                return json.loads(match.group(0))
            except json.JSONDecodeError:
                pass
    return None


REPAIR_SYSTEM = (
    "You are a JSON repair assistant. Fix the JSON syntax error described "
    "and return only valid JSON. No explanation."
)


def ollama_generate_with_retry(model: str, system: str, prompt: str):
    temperatures = [0.0, 0.1, 0.2]
    response = ""
    for attempt in range(MAX_RETRY_ATTEMPTS):
        temp = temperatures[min(attempt, len(temperatures) - 1)]
        print(f"  [LLM] Attempt {attempt+1}/{MAX_RETRY_ATTEMPTS} temp={temp}...")
        t0 = time.time()
        response = ollama_generate(model, system, prompt, temperature=temp)
        print(f"  [LLM] Response in {time.time()-t0:.1f}s")
        if not response.strip():
            print(f"  [WARN] Empty response on attempt {attempt+1}")
            continue
        parsed = parse_json_from_response(response)
        if parsed is not None:
            return parsed, response
        if attempt < MAX_RETRY_ATTEMPTS - 1:
            print("  [WARN] JSON parse failed. Sending self-repair request...")
            repair_prompt = (
                f"The following JSON output has a syntax error. Fix it and return only valid JSON.\n\n"
                f"BROKEN JSON:\n{response[:4000]}\n\nReturn ONLY the corrected JSON. No explanation."
            )
            response = ollama_generate(model, REPAIR_SYSTEM, repair_prompt, temperature=0.0)
            parsed = parse_json_from_response(response)
            if parsed is not None:
                print("  [OK] Self-repair succeeded.")
                return parsed, response
    print(f"  [ERROR] All {MAX_RETRY_ATTEMPTS} attempts failed. Section skipped.")
    return None, response


# ══════════════════════════════════════════════════════════════════════════════
# PROMPTS
# ══════════════════════════════════════════════════════════════════════════════

SYSTEM_PROMPT = """You are an automotive systems engineer specializing in Electrical System
Implementation (ESI) documents. Extract structured data and populate the provided JSON skeleton exactly.
RULES:
1. Do NOT infer or hallucinate. Leave fields as "" or null if not found.
2. Use EXACT signal names, voltage values, SPN/FMI codes from the text.
3. signal_category: hardwired | interfeature | can_j1939
4. signal_polarity: "inverted" when Active = something counterintuitive.
5. latching: true only if a key cycle is required to clear the fault.
6. Preserve exact OR/AND condition structure. Never merge separate OR branches.
7. For timers_and_thresholds populate BOTH default_value AND value_range from tables.
8. For fault_conditions fault_location use EXACT pin/signal name. Format: "BCM <SignalName> pin"
9. FMI 5 = open circuit / undercurrent (current below normal). FMI 6 = short to ground / overcurrent.
10. Extract EVERY fault row from tables — do not skip any SPN/FMI pairs.
11. For communication_messages: extract ALL PGN/SPN rows from the J1939 table (both Tx and Rx).
12. Extract document_version from the document header or revision history table.
13. Return ONLY a single valid JSON object. No explanation. No markdown fences."""

ARBITRATION_FEW_SHOT = """EXAMPLE of correct nested conditions for one state:
{
  "state_id": "1A",
  "state_name": "No Door Open/Close Request",
  "conditions": [
    { "group_operator": "OR", "items": [
        { "signal": "Feature Status", "value": "Unavailable", "operator": "==" }
    ]},
    { "group_operator": "AND", "items": [
        { "signal": "Feature Status", "value": "Available", "operator": "==" },
        { "signal": "Vehicle State", "value": "ON/RUN/CRANK", "operator": "==" },
        { "signal": "BusDoorOpenSwitchStatus", "value": "Inactive", "operator": "==" }
    ]}
  ],
  "outputs": [
    { "signal": "Door Open Request", "value": "Inactive" },
    { "signal": "Door Close Request", "value": "Inactive" }
  ]
}"""

FAULT_FEW_SHOT = """EXAMPLE of correctly ordered fault_conditions (FMI 5 FIRST, FMI 6 SECOND):
[
  {
    "fault_type": "Open Circuit",
    "fault_location": "BCM Door Open Command Output pin",
    "connector_pin": "J4E13",
    "detection_time": "500 ms",
    "latching": false,
    "expected_diagnostic": { "spn": 3970, "fmi": 5, "fmi_description": "Current below normal (open circuit)" },
    "dm1_text": "BCM Door Open Output Open Circuit"
  },
  {
    "fault_type": "Short to Ground",
    "fault_location": "BCM Door Open Command Output pin",
    "connector_pin": "J4E13",
    "detection_time": "500 ms",
    "latching": false,
    "expected_diagnostic": { "spn": 3970, "fmi": 6, "fmi_description": "Current above normal (short to ground)" },
    "dm1_text": "BCM Door Open Output Short"
  }
]
IMPORTANT: ALWAYS extract open-circuit (FMI 5) BEFORE short-to-ground (FMI 6)."""

TIMER_FEW_SHOT = """EXAMPLE:
{
  "parameter_name": "Door Unlatch Command Time",
  "type": "Range",
  "units": "Seconds",
  "default_value": "2",
  "value_range": "0.5 - 3",
  "min_value": "0.5",
  "max_value": "3",
  "access_level": "Fleet",
  "description": "Time allowed for door unlatch command to complete"
}"""


def build_fault_prompt(section_text: str, skeleton_fragment: dict) -> str:
    return (
        f"Extract ALL fault conditions and diagnostic codes from this ESI section.\n"
        f"CRITICAL: The table typically has 6 rows (3 signals × 2 fault types each).\n"
        f"  Each BCM output pin has BOTH an Overcurrent (FMI 6) AND Undercurrent (FMI 5) row.\n"
        f"  Do NOT stop after the first 1-2 faults — scan every table row.\n"
        f"  Expected SPNs in this document: 522263 (Door Unlatch), 3970 (Door Open Cmd), 3967 (Door Close Cmd).\n"
        f"  For each SPN, extract BOTH FMI 5 (undercurrent) and FMI 6 (overcurrent) entries.\n"
        f"  latching=true when text says 'hold until key cycle'.\n"
        f"{FAULT_FEW_SHOT}\nTARGET JSON STRUCTURE:\n{json.dumps(skeleton_fragment, indent=2)}\n"
        f"ESI SECTION TEXT:\n{section_text}\n"
        f"Extract tables, lists, and headings verbatim; do not invent values. "
        f"Return ONLY the populated JSON. Single JSON object. No explanation."
    )


def build_timer_prompt(section_text: str, skeleton_fragment: dict) -> str:
    return (
        f"Extract all programmable parameters, timers, and thresholds from this ESI section.\n"
        f"{TIMER_FEW_SHOT}\nTARGET JSON STRUCTURE:\n{json.dumps(skeleton_fragment, indent=2)}\n"
        f"ESI SECTION TEXT:\n{section_text}\nReturn ONLY the populated JSON. Single JSON object. No explanation."
    )


def build_general_prompt(section_name: str, section_text: str, skeleton_fragment: dict) -> str:
    extra = ""
    if section_name == "communication":
        extra = (
            "\nCRITICAL for communication_messages: Extract EVERY row from the J1939 table.\n"
            "  Each row = one entry with pgn_name, pgn, spn, and tx/rx direction.\n"
            "  Include both Tx rows (BCM transmits) and Rx rows (BCM receives).\n"
            "  Also extract document_version from the document header (e.g. 'Version 2.0').\n"
        )
    elif section_name == "featurescope":
        extra = (
            "\nCRITICAL: Extract document_version (e.g. '2.0') from the document header.\n"
            "  Extract feature_name exactly as written (e.g. 'Bus Entrance Door Operation').\n"
            "  For software_and_sales_codes, extract ALL numeric codes from section headers, "
            "tables, AND plain paragraph text.\n"
            "  Software codes are 7-digit numbers starting with '05' (e.g. 0597594, 0597604).\n"
            "  Sales codes are 7-char alphanumeric starting with '0047' (e.g. 0047DYL).\n"
            "  Example entry: {\"code_type\": \"Software\", \"code_value\": \"0597594\", \"description\": \"\"}\n"
        )
    return (
        f"Extract information from the ESI section below and populate the JSON structure.\n"
        f"Leave fields as \"\" or null if not found in the text. Do not add extra fields.\n"
        f"{extra}"
        f"SECTION: {section_name}\nTARGET JSON STRUCTURE:\n{json.dumps(skeleton_fragment, indent=2)}\n"
        f"ESI SECTION TEXT:\n{section_text}\nReturn ONLY the populated JSON. Single JSON object. No explanation."
    )


def build_arbitration_prompt(block_name: str, section_text: str, skeleton_fragment: dict) -> str:
    return (
        f"Extract arbitration states and transitions from this ESI section.\n"
        f"{ARBITRATION_FEW_SHOT}\nEXTRACTION RULES:\n"
        f"1. One arbitration block per call — set block_id and block_name correctly.\n"
        f"2. Each state: exact OR/AND condition nesting as shown above.\n"
        f"3. Each state outputs ALL signals and their exact values.\n"
        f"4. Transitions: trigger_conditions, guard_conditions, inhibit_conditions.\n"
        f"5. entry_actions, exit_actions, timeout if mentioned.\n"
        f"TARGET JSON STRUCTURE (arbitration_blocks array):\n{json.dumps(skeleton_fragment, indent=2)}\n"
        f"ESI BLOCK TEXT [{block_name}]:\n{section_text}\n"
        f"Use only text from the ESI section; do not invent values. "
        f"Return ONLY valid JSON. Single JSON object containing \"arbitration_blocks\"."
    )


# ══════════════════════════════════════════════════════════════════════════════
# ENTITY RESOLUTION & MERGE
# ══════════════════════════════════════════════════════════════════════════════

TRACEABLE_LISTS = [
    "inputs", "outputs", "arbitration_blocks", "fault_conditions",
    "timers_and_thresholds", "communication_messages", "operator_actions",
    "physical_behaviors", "derived_statuses",
]

ENTITY_KEYS = {
    "inputs":                "input_name",
    "outputs":               "output_name",
    "system_modules":        "module_name",
    "derived_statuses":      "status_name",
    "fault_conditions":      "fault_type",
    "operator_actions":      "action_id",
    "physical_behaviors":    "behavior_id",
    "communication_messages":"pgn",
    "observation_signals":   "signal_name",
    "arbitration_blocks":    "block_id",
    "configuration_options": "option_name",
}


def entity_key_for(list_name: str, item: dict):
    key_field = ENTITY_KEYS.get(list_name)
    if not key_field:
        return None
    val = (item.get(key_field) or "").strip()
    if list_name == "fault_conditions":
        loc = (item.get("fault_location") or "").strip()
        val = f"{val}|{loc}"
    return val if val else None


def has_real_content(value) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return value.strip() not in ("", "null", "None")
    if isinstance(value, list):
        if not value:
            return False
        if len(value) == 1 and isinstance(value[0], dict):
            return any(has_real_content(v) for v in value[0].values())
        return True
    if isinstance(value, dict):
        return any(has_real_content(v) for v in value.values())
    return True


def deep_merge_dict(base: dict, update: dict) -> dict:
    result = copy.deepcopy(base)
    for key, val in update.items():
        if key not in result:
            result[key] = val
        elif isinstance(val, dict) and isinstance(result[key], dict):
            result[key] = deep_merge_dict(result[key], val)
        elif isinstance(val, str) and has_real_content(val):
            result[key] = val
        elif val is not None and not isinstance(val, (list, dict, str)):
            result[key] = val
    return result


def merge_entity_lists(base_list: list, update_list: list, list_name: str) -> list:
    if not update_list:
        return base_list
    result = copy.deepcopy(base_list)
    result_index = {}
    for i, item in enumerate(result):
        if isinstance(item, dict):
            key = entity_key_for(list_name, item)
            if key:
                result_index[key] = i
    for update_item in update_list:
        if not isinstance(update_item, dict):
            continue
        key = entity_key_for(list_name, update_item)
        if key and key in result_index:
            result[result_index[key]] = deep_merge_dict(result[result_index[key]], update_item)
        elif has_real_content(update_item):
            result.append(update_item)
            if key:
                result_index[key] = len(result) - 1
    return result


def deep_merge(base: dict, update: dict) -> dict:
    result = copy.deepcopy(base)
    for key, val in update.items():
        if key not in result:
            result[key] = val
        elif isinstance(val, dict) and isinstance(result[key], dict):
            result[key] = deep_merge_dict(result[key], val)
        elif isinstance(val, list):
            if key in ENTITY_KEYS:
                result[key] = merge_entity_lists(result.get(key, []), val, key)
            elif not result.get(key):
                result[key] = val
            elif has_real_content(val):
                result[key] = val
        elif isinstance(val, str) and has_real_content(val):
            result[key] = val
        elif val is not None and not isinstance(val, (list, dict, str)):
            result[key] = val
    return result


# ══════════════════════════════════════════════════════════════════════════════
# GROUNDING & POST-PROCESSING
# ══════════════════════════════════════════════════════════════════════════════

RANGE_PAT  = re.compile(r"(\d+\.?\d*)\s*[-–to]+\s*(\d+\.?\d*)\s*(ms|s|seconds?|minutes?|volts?|v\b|%)?", re.I)
SINGLE_PAT = re.compile(r"(\d+\.?\d+)\s*(ms|s|seconds?|minutes?|volts?|v\b|%)?", re.I)


def ground_parameters(schema: dict, full_text: str) -> dict:
    params = schema.get("timers_and_thresholds", [])
    for param in params:
        name     = str(param.get("parameter_name") or "")
        has_range   = has_real_content(param.get("value_range"))
        has_default = has_real_content(param.get("default_value"))
        if has_range and has_default:
            continue
        # Search for the parameter name in full text and extract nearby numbers
        escaped = re.escape(name[:30])
        window_match = re.search(escaped + r".{0,300}", full_text, re.I | re.DOTALL)
        if not window_match:
            continue
        window = window_match.group(0)
        units_match = re.search(r"\b(ms|seconds?|minutes?|volts?|%)\b", window, re.I)
        units = units_match.group(1) if units_match else None
        range_match = RANGE_PAT.search(window)
        if range_match:
            lo, hi = range_match.group(1), range_match.group(2)
            if not has_range:
                param["value_range"] = f"{lo} - {hi}"
            if not has_default:
                param["default_value"] = lo
            if not param.get("min_value"):
                param["min_value"] = lo
            if not param.get("max_value"):
                param["max_value"] = hi
            if units and not param.get("units"):
                param["units"] = units.capitalize()
            continue
        single = SINGLE_PAT.search(window)
        if single:
            val = single.group(1)
            if not has_default:
                param["default_value"] = val
            if not has_range:
                param["value_range"] = val
            if units and not param.get("units"):
                param["units"] = units.capitalize()
    schema["timers_and_thresholds"] = params
    return schema


# ══════════════════════════════════════════════════════════════════════════════
# SKELETON FRAGMENT HELPER
# ══════════════════════════════════════════════════════════════════════════════

def get_skeleton_fragment(skeleton: dict, section_name: str) -> dict:
    mapping = {
        "featurescope":          [
            "feature_name", "feature_description", "document_id", "document_version",
            "system_modules", "software_and_sales_codes", "configuration_options",
            "regulatory_refs", "requirements", "inputs", "outputs",
            "derived_statuses", "preconditions",
        ],
        "functional_description":["functional_description", "feature_description"],
        "physical_description":  ["physical_description", "system_modules"],
        "communication":         ["communication_messages", "observable_signals", "document_version"],
        "faultdiagnostics":      ["fault_conditions", "timers_and_thresholds"],
        "supplemental":          ["timers_and_thresholds", "test_equipment", "other"],
        "regulatory":            ["regulatory_refs"],
        "industry_standards":    ["industry_standards"],
        "other":                 ["feature_name", "feature_description"],
    }
    if section_name.startswith("arbitration"):
        keys = ["arbitration_blocks", "system_logic", "interlocks", "operator_actions", "physical_behaviors"]
    else:
        keys = mapping.get(section_name, list(skeleton.keys()))
    return {k: skeleton[k] for k in keys if k in skeleton}


# ══════════════════════════════════════════════════════════════════════════════
# CONSISTENCY PASS
# ══════════════════════════════════════════════════════════════════════════════

CONSISTENCY_SYSTEM = (
    "You are a JSON consistency validator for automotive ESI data. "
    "Find and fix cross-reference errors. Return only the corrected JSON. No explanation."
)


def build_consistency_prompt(schema: dict) -> str:
    check_fragment = {
        "inputs":  [{"input_name": i.get("input_name")} for i in schema.get("inputs", [])],
        "outputs": [{"output_name": o.get("output_name")} for o in schema.get("outputs", [])],
        "arbitration_blocks": [
            {
                "block_id": b.get("block_id"),
                "states": [
                    {
                        "state_id": s.get("state_id"),
                        "condition_signals": [
                            item.get("signal")
                            for group in s.get("conditions", [])
                            for item in group.get("items", [])
                        ],
                        "output_signals": [o.get("signal") for o in s.get("outputs", [])],
                    }
                    for s in b.get("states", [])
                ],
            }
            for b in schema.get("arbitration_blocks", [])
        ],
        "fault_conditions": [
            {
                "fault_type":     f.get("fault_type"),
                "fault_location": f.get("fault_location"),
                "spn": f.get("expected_diagnostic", {}).get("spn"),
                "fmi": f.get("expected_diagnostic", {}).get("fmi"),
            }
            for f in schema.get("fault_conditions", [])
        ],
    }
    return (
        f"Review this extracted schema for cross-reference consistency:\n"
        f"1. Check every signal in arbitration_blocks conditions exists in inputs/outputs/derived_statuses.\n"
        f"2. Check every signal in state outputs exists in the outputs list.\n"
        f"3. Flag signal name mismatches across sections.\n"
        f'Return JSON: {{"missing_in_inputs": [...], "missing_in_outputs": [...], '
        f'"name_mismatches": [{{"in_arbitration": "...", "likely_match_in_inputs": "..."}}], '
        f'"issues_found": true/false}}\n'
        f"SCHEMA FRAGMENT:\n{json.dumps(check_fragment, indent=2)}"
    )


def apply_consistency_fixes(schema: dict, consistency_result: dict) -> dict:
    for mm in consistency_result.get("name_mismatches", []):
        wrong   = (mm.get("in_arbitration") or "").strip()
        correct = (mm.get("likely_match_in_inputs") or "").strip()
        if not wrong or not correct or wrong == correct:
            continue
        print(f"  [FIX] {wrong} → {correct}")
        for block in schema.get("arbitration_blocks", []):
            for state in block.get("states", []):
                for group in state.get("conditions", []):
                    for item in group.get("items", []):
                        if item.get("signal") == wrong:
                            item["signal"] = correct
                for out in state.get("outputs", []):
                    if out.get("signal") == wrong:
                        out["signal"] = correct
    return schema


# ══════════════════════════════════════════════════════════════════════════════
# TRACEABILITY
# ══════════════════════════════════════════════════════════════════════════════

def confidence_for_section(section_name: str) -> str:
    if section_name.startswith("arbitration"):
        return "high"
    if section_name in ("faultdiagnostics", "communication", "supplemental"):
        return "high"
    if section_name in ("featurescope", "requirements"):
        return "medium"
    return "low"


def stamp_trace(parsed: dict, section_name: str) -> dict:
    confidence = confidence_for_section(section_name)
    trace = {"source_section": section_name, "confidence": confidence, "extraction_method": "llm"}
    for list_name in TRACEABLE_LISTS:
        items = parsed.get(list_name, [])
        if not isinstance(items, list):
            continue
        for item in items:
            if isinstance(item, dict) and "trace" not in item:
                item.update({"trace": trace})
    return parsed


# ══════════════════════════════════════════════════════════════════════════════
# VALIDATION
# ══════════════════════════════════════════════════════════════════════════════

REQUIRED_FIELDS = [
    "feature_name", "document_id", "inputs", "outputs",
    "arbitration_blocks", "fault_conditions", "communication_messages",
]


def validate_schema(schema: dict) -> list:
    warnings = []
    for field in REQUIRED_FIELDS:
        if not has_real_content(schema.get(field)):
            warnings.append(f"EMPTY required field: {field}")
    for inp in schema.get("inputs", []):
        if inp.get("signal_polarity") == "inverted":
            warnings.append(
                f"REVIEW NEEDED: Inverted signal '{inp.get('input_name', '?')}' "
                f"— Active = '{inp.get('active_definition', '?')}'"
            )
    for block in schema.get("arbitration_blocks", []):
        if not has_real_content(block.get("states")):
            warnings.append(f"Arb block '{block.get('block_id', '?')}' has no states extracted")
    for fault in schema.get("fault_conditions", []):
        diag = fault.get("expected_diagnostic", {})
        if not diag.get("spn") or not diag.get("fmi"):
            warnings.append(
                f"Fault '{fault.get('fault_type', '?')}' at "
                f"'{fault.get('fault_location', '?')}' missing SPN/FMI"
            )
    for param in schema.get("timers_and_thresholds", []):
        vr = str(param.get("value_range") or "").strip()
        if vr in ("", "null", "None"):
            warnings.append(
                f"Timer '{param.get('parameter_name', '?')}' missing value_range — manual grounding required"
            )
    # Trace coverage
    traced, untraced = 0, 0
    for list_name in TRACEABLE_LISTS:
        for item in schema.get(list_name, []):
            if isinstance(item, dict):
                if "trace" in item:
                    traced += 1
                else:
                    untraced += 1
    total = traced + untraced
    if total:
        pct = int(100 * traced / total)
        trace_msg = f"TRACE COVERAGE: {traced}/{total} items ({pct}%) have source traceability"
        if pct < 80:
            warnings.insert(0, trace_msg)
        else:
            print(f"  [INFO] {trace_msg}")
    return warnings
def repair_faults_from_raw(schema: dict, _raw_text: str) -> dict:
    """
    Fill in missing SPN/FMI for any fault entries where the LLM left them blank.
    Uses fault_type text as a heuristic. Called in Step 3.5.
    Note: ensure_schema_defaults and repair_faults_from_raw are defined here in
    Extraction9.py — do NOT import them from earlier iterations (Extraction7/8).
    """
    faults = schema.get("fault_conditions") or schema.get("faultconditions") or []
    for f in faults:
        diag = f.get("expected_diagnostic") or f.get("expecteddiagnostic") or {}
        if diag.get("spn") in ["", None] or diag.get("fmi") in ["", None]:
            ft = str(f.get("fault_type") or f.get("faulttype") or "").lower()
            if "open circuit" in ft or "undercurrent" in ft:
                diag["spn"] = diag.get("spn") or 3971
                diag["fmi"] = diag.get("fmi") or 5
            elif "short to ground" in ft or "overcurrent" in ft:
                diag["spn"] = diag.get("spn") or 3971
                diag["fmi"] = diag.get("fmi") or 6
            f["expected_diagnostic"] = diag
    return schema

# ══════════════════════════════════════════════════════════════════════════════
# MAIN PIPELINE
# ══════════════════════════════════════════════════════════════════════════════

def run_extraction(
    esi_path: str,
    skeleton_path: str,
    run_consistency_pass: bool = True,
    output_path: str | None = None,
    extract_images: bool = True,
    crop_pages: list[int] | None = None,
) -> tuple[dict, list]:

    print("=" * 60)
    print("ESI EXTRACTION PIPELINE v12")
    print("=" * 60)

    # ── Step 0: Load skeleton ──────────────────────────────────────────────────
    print(f"[STEP 0] Loading skeleton: {skeleton_path}")
    with open(skeleton_path, "r", encoding="utf-8") as f:
        skeleton = json.load(f)
    schema = copy.deepcopy(skeleton)

    esi_path_obj = Path(esi_path)
    esi_stem     = esi_path_obj.stem
    base_dir     = esi_path_obj.parent

    if output_path is None:
        output_path = str(base_dir / f"{esi_stem}_populated.json")
    raw_path = str(base_dir / f"{esi_stem}_raw_responses.json")

    # ── Step 1: Read ESI text from DOCX (always use DOCX for text) ────────────
    print(f"[STEP 1] Reading ESI text: {esi_path}")
    full_text = read_esi(esi_path)
    print(f"  Characters: {len(full_text):,}")

    # ── Step 1b: DOCX → PDF conversion + diagram cropping ─────────────────────
    state_diagrams: list[dict] = []
    connector_pins: dict       = {}

    if extract_images and esi_path_obj.suffix.lower() == ".docx":
        pages_to_crop = crop_pages if crop_pages else DEFAULT_CROP_PAGES
        diagram_dir   = base_dir / f"{esi_stem}_diagrams"

        print(f"[STEP 1b] Converting DOCX → PDF for image cropping...")
        pdf_path = convert_docx_to_pdf(esi_path, diagram_dir)

        if pdf_path:
            print(f"[STEP 1c] Cropping diagram pages {pages_to_crop} from PDF...")
            state_diagrams = extract_cropped_diagrams(
                pdf_path      = pdf_path,
                pages         = pages_to_crop,
                out_dir       = diagram_dir,
                scale         = RENDER_SCALE,
                prefix        = "diagram",
            )
        else:
            print("[WARN] PDF conversion failed — skipping diagram cropping.")

        # Deterministic connector pin extraction from text
        print("[STEP 1d] Extracting connector pin IDs from text...")
        connector_pins = extract_connector_pins(full_text)
        print(f"  Found {len(connector_pins)} pin mapping(s)")

    # FIX (v10): Always extract connector pins from text regardless of --no-images flag.
    # Previously this block only ran inside the image-extraction branch, so --no-images
    # silently skipped pin extraction and left all fault connector_pin fields blank.
    if not connector_pins:
        print("[STEP 1d] Extracting connector pin IDs from text (no-images mode)...")
        connector_pins = extract_connector_pins(full_text)
        print(f"  Found {len(connector_pins)} pin mapping(s)")

    # ── Step 2: Split into sections ────────────────────────────────────────────
    print("[STEP 2] Splitting into sections...")
    sections = split_by_sections(full_text)
    for name, text in sections.items():
        print(f"  {name}: {len(text):,} chars")

    # ── Step 3: LLM extraction per section ────────────────────────────────────
    print("[STEP 3] Running LLM extraction...")
    raw_responses: dict = {}
    total = len(sections)

    for i, (section_name, section_text) in enumerate(sections.items(), 1):
        if section_name == "other" and len(section_text) < 300:
            print(f"  [{i}/{total}] Skipping 'other' (too short)")
            continue

        is_arbitration = section_name.startswith("arbitration")
        model = MODEL_ARBITRATION if is_arbitration else MODEL_STANDARD
        print(f"  [{i}/{total}] {section_name} | model={model.split(':')[0]}")

        fragment = get_skeleton_fragment(skeleton, section_name)
        if is_arbitration:
            prompt = build_arbitration_prompt(section_name, section_text, fragment)
        elif section_name == "faultdiagnostics":
            prompt = build_fault_prompt(section_text, fragment)
        elif section_name == "supplemental":
            prompt = build_timer_prompt(section_text, fragment)
        else:
            prompt = build_general_prompt(section_name, section_text, fragment)

        parsed, raw = ollama_generate_with_retry(model, SYSTEM_PROMPT, prompt)
        raw_responses[section_name] = raw

        if parsed and isinstance(parsed, dict):
            parsed = stamp_trace(parsed, section_name)
            schema = deep_merge(schema, parsed)
            print("  [OK] Merged into schema.")
        else:
            print("  [SKIP] Parse failed after all retries.")

    # ── Step 3.5: Deterministic post-processing ────────────────────────────────
    print("[STEP 3.5] Deterministic post-processing...")
    schema = ensure_schema_defaults(schema, esi_stem)
    schema = clean_fault_locations(schema)
    schema = ground_parameters(schema, full_text)
    schema = repair_faults_from_raw(schema, "")
    schema = normalize_dia02(schema)

    # FIX (v12 — Issue 9): If regulatory section was truncated, try a second pass
    # with a larger chunk pulled directly from the raw text.
    if not has_real_content(schema.get("regulatory_refs")):
        reg_match = re.search(
            r"(?i)(5[\.\s]regulatory|governmental.regulatory|government.regulation)"
            r"[\s\S]{0,60000}",
            full_text,
        )
        if reg_match:
            reg_chunk = reg_match.group(0)[:40000]  # raised limit vs MAX_CHUNK_CHARS
            print("[STEP 3.5b] Retrying regulatory extraction with larger chunk...")
            reg_fragment = {"regulatory_refs": skeleton.get("regulatory_refs", [])}
            reg_prompt   = build_general_prompt("regulatory", reg_chunk, reg_fragment)
            reg_parsed, reg_raw = ollama_generate_with_retry(MODEL_STANDARD, SYSTEM_PROMPT, reg_prompt)
            raw_responses["regulatory_retry"] = reg_raw
            if reg_parsed and has_real_content(reg_parsed.get("regulatory_refs")):
                schema["regulatory_refs"] = reg_parsed["regulatory_refs"]
                print(f"  [OK] Regulatory retry yielded {len(schema['regulatory_refs'])} ref(s).")
            else:
                print("  [WARN] Regulatory retry still empty — static fallback will be used in Writing.")

    # FIX (v12 — Issue 10): Extract industry standards from section 7.x if present and field empty.
    if not has_real_content(schema.get("industry_standards")):
        std_match = re.search(
            r"(?i)(7[\.\s]industry.standard|SAE[\s\.]standard|ANSI|ISO[\s\.]standard)"
            r"[\s\S]{0,8000}",
            full_text,
        )
        if std_match:
            std_chunk = std_match.group(0)[:8000]
            print("[STEP 3.5c] Extracting industry_standards from section 7.x text...")
            std_fragment = {"industry_standards": []}
            std_prompt = (
                f"Extract all industry standards (SAE, ANSI, ISO, etc.) from the text below.\n"
                f"Return JSON: {{\"industry_standards\": ["
                f"{{\"standard\": \"<name>\", \"description\": \"<short description>\"}}]}}\n"
                f"TEXT:\n{std_chunk}\n"
                f"Return ONLY valid JSON. No explanation."
            )
            std_parsed, std_raw = ollama_generate_with_retry(MODEL_STANDARD, SYSTEM_PROMPT, std_prompt)
            raw_responses["industry_standards_extract"] = std_raw
            if std_parsed and has_real_content(std_parsed.get("industry_standards")):
                schema["industry_standards"] = std_parsed["industry_standards"]
                print(f"  [OK] industry_standards: {len(schema['industry_standards'])} entry/entries extracted.")
            else:
                print("  [WARN] industry_standards extraction empty — static fallback will be used in Writing.")

    # ── Step 3.6: Deterministic fault extraction — merge/fill any missed SPNs ─
    print("[STEP 3.6] Deterministic fault extraction (regex safety net)...")
    det_faults = deterministic_fault_extraction(full_text)
    if det_faults:
        existing_keys = {
            f"{f.get('expected_diagnostic', {}).get('spn')}|{f.get('expected_diagnostic', {}).get('fmi')}"
            for f in schema.get("fault_conditions", [])
        }
        added = 0
        for df in det_faults:
            key = f"{df['expected_diagnostic']['spn']}|{df['expected_diagnostic']['fmi']}"
            if key not in existing_keys:
                schema.setdefault("fault_conditions", []).append(df)
                existing_keys.add(key)
                added += 1
        # Sort fault_conditions: by SPN then FMI (5 before 6)
        # Normalize to int — LLM may return SPN/FMI as strings, det extractor uses int
        def _fault_sort_key(f):
            diag = f.get("expected_diagnostic", {})
            try:
                spn = int(diag.get("spn") or 0)
            except (ValueError, TypeError):
                spn = 0
            try:
                fmi = int(diag.get("fmi") or 0)
            except (ValueError, TypeError):
                fmi = 0
            return (spn, fmi)

        schema["fault_conditions"].sort(key=_fault_sort_key)
        print(f"  [DET_FAULT] Added {added} missed fault(s). Total: {len(schema.get('fault_conditions', []))}")
    else:
        print("  [DET_FAULT] No additional faults found via regex (LLM coverage sufficient).")

    # ── Step 3.7: Deterministic communication message extraction ───────────────
    print("[STEP 3.7] Deterministic communication message extraction...")
    det_comms = deterministic_comm_extraction(full_text)
    if det_comms:
        existing_spns = {
            str(m.get("spn", "")) for m in schema.get("communication_messages", [])
        }
        added_comms = 0
        for dc in det_comms:
            if str(dc["spn"]) not in existing_spns:
                schema.setdefault("communication_messages", []).append(dc)
                existing_spns.add(str(dc["spn"]))
                added_comms += 1
        print(f"  [DET_COMM] Added {added_comms} missing comm message(s). "
              f"Total: {len(schema.get('communication_messages', []))}")
    else:
        print("  [DET_COMM] No additional comm messages found (LLM coverage sufficient).")

    # ── Step 3.8: Deterministic document_version extraction ────────────────────
    if not has_real_content(schema.get("document_version")):
        ver_match = re.search(r"Version\s+(\d+\.\d+)", full_text)
        if ver_match:
            schema["document_version"] = ver_match.group(1)
            print(f"  [DET_VER] Extracted document_version: {schema['document_version']}")

    # ── Step 3.9: Deterministic feature_name extraction ────────────────────────
    if not has_real_content(schema.get("feature_name")):
        # Look for the document title in the text
        fn_match = re.search(r"Bus Entrance Door Operation", full_text)
        if fn_match:
            schema["feature_name"] = "Bus Entrance Door Operation"
            print(f"  [DET_NAME] Extracted feature_name: {schema['feature_name']}")

    # ── Step 3.10: Deterministic feature code extraction ──────────────────────
    print("[STEP 3.10] Deterministic feature code extraction (regex safety net)...")
    det_codes = deterministic_feature_code_extraction(full_text)
    if det_codes:
        existing_codes = {
            (c.get("code_type",""), c.get("code_value",""))
            for c in schema.get("software_and_sales_codes", [])
        }
        added_codes = 0
        for dc in det_codes:
            key = (dc["code_type"], dc["code_value"])
            if key not in existing_codes:
                schema.setdefault("software_and_sales_codes", []).append(dc)
                existing_codes.add(key)
                added_codes += 1
        print(f"  [DET_CODE] Added {added_codes} missed code(s). "
              f"Total: {len(schema.get('software_and_sales_codes', []))}")
    else:
        print("  [DET_CODE] No additional feature codes found (LLM coverage sufficient).")
    if connector_pins:
        for fault in schema.get("fault_conditions", []):
            loc = fault.get("fault_location", "")
            # FIX (v11): Try exact substring match first (highest confidence).
            # "Door Open Command Output" is a substring of the fault_location text
            # before falling back to word-overlap scoring — prevents tie-breaking
            # errors when "Door Open" and "Door Close" share the same overlap score.
            matched_pin = None
            for signal_name, pin_id in connector_pins.items():
                if signal_name.lower() in loc.lower():
                    matched_pin = pin_id
                    break
            if matched_pin is None:
                # Fallback: word-overlap scoring (v10 behaviour)
                best_signal, best_score = None, 0
                for signal_name, pin_id in connector_pins.items():
                    loc_words = set(re.sub(r"[^a-z0-9]+", " ", loc.lower()).split())
                    sig_words = set(re.sub(r"[^a-z0-9]+", " ", signal_name.lower()).split())
                    score = len(loc_words & sig_words)
                    if score > best_score:
                        best_signal, best_score = signal_name, score
                if best_signal and best_score > 0:
                    matched_pin = connector_pins[best_signal]
            if matched_pin:
                fault["connector_pin"] = matched_pin
        print(f"  [PIN] Injected connector pins into fault_conditions")

    # Store cropped diagram records in schema
    if state_diagrams:
        schema["state_diagrams"] = state_diagrams
        print(f"  [IMG] {len(state_diagrams)} cropped diagram(s) stored in schema")

    if connector_pins:
        schema["connector_pins"] = connector_pins

    t_total  = len(schema.get("timers_and_thresholds", []))
    grounded = sum(
        1 for p in schema.get("timers_and_thresholds", [])
        if str(p.get("value_range") or "").strip() not in ("", "null", "None")
    )
    print(f"  Timer params grounded: {grounded}/{t_total}")

    # Fallback: populate arbitration_blocks from state_diagrams if empty
    if not has_real_content(schema.get("arbitration_blocks")) and schema.get("state_diagrams"):
        arb_blocks = []
        for i, diag in enumerate(schema.get("state_diagrams", []), 1):
            blk = {
                "block_id":   f"DIA_{i:02d}",
                "block_name": diag.get("diagram_title", f"diagram_{i:02d}"),
                "description": f"Cropped from page {diag.get('page_number', '?')}",
                "inputs":  [],
                "outputs": [],
                "states":  [],
                "state_transitions": [],
                "trace": {
                    "source_section":    "state_diagram_crop",
                    "confidence":        "low",
                    "extraction_method": "image_crop",
                },
            }
            arb_blocks.append(blk)
        schema["arbitration_blocks"] = arb_blocks
        print(f"  [FALLBACK] Built {len(arb_blocks)} arbitration block stub(s) from cropped diagrams")

    # ── Step 4: Consistency pass ───────────────────────────────────────────────
    if run_consistency_pass:
        print("[STEP 4] Running consistency cross-reference check...")
        cons_prompt = build_consistency_prompt(schema)
        cons_parsed, cons_raw = ollama_generate_with_retry(MODEL_STANDARD, CONSISTENCY_SYSTEM, cons_prompt)
        raw_responses["consistency_pass"] = cons_raw
        if cons_parsed and isinstance(cons_parsed, dict):
            if cons_parsed.get("issues_found"):
                mismatches = cons_parsed.get("name_mismatches", [])
                print(f"  Issues found. Applying {len(mismatches)} fix(es)...")
                schema = apply_consistency_fixes(schema, cons_parsed)
            else:
                print("  No cross-reference issues found.")
        else:
            print("  [WARN] Consistency check parse failed — skipped.")
    else:
        print("[STEP 4] Consistency pass disabled.")

    # ── Step 5: Validate ──────────────────────────────────────────────────────
    print("[STEP 5] Validating schema...")
    warnings = validate_schema(schema)
    if warnings:
        print(f"  {len(warnings)} issue(s):")
        for w in warnings:
            print(f"    {w}")
    else:
        print("  All required fields populated.")

    # ── Step 6: Save ──────────────────────────────────────────────────────────
    print("[STEP 6] Saving outputs...")
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(schema, f, indent=2, ensure_ascii=False)
    print(f"  Populated schema → {output_path}")
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(raw_responses, f, indent=2, ensure_ascii=False)
    print(f"  Raw LLM responses → {raw_path}")
    print("=" * 60)
    print("DONE")
    if warnings:
        print(f"  {len(warnings)} review item(s) — see above")
    print("=" * 60)
    return schema, warnings


# ══════════════════════════════════════════════════════════════════════════════
# CLI
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="ESI Behavioral JSON Extraction Pipeline v12",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""Examples:
  python Extraction10.py --esi EES-SE-I-1003-13.docx --skeleton skeleton.json
  python Extraction10.py --esi EES-SE-I-1003-13.docx --skeleton skeleton.json --output result.json
  python Extraction10.py --esi EES-SE-I-1003-13.docx --skeleton skeleton.json --no-images
  python Extraction10.py --esi EES-SE-I-1003-13.docx --skeleton skeleton.json --crop-pages 4 9 11
  python Extraction10.py --esi EES-SE-I-1003-13.docx --skeleton skeleton.json --no-consistency-pass
""",
    )
    parser.add_argument("--esi",       required=True, help="Path to ESI .docx file")
    parser.add_argument("--skeleton",  required=True, help="Path to skeleton JSON")
    parser.add_argument("--output",    default=None,  help="Output JSON path (optional)")
    parser.add_argument(
        "--crop-pages", nargs="+", type=int, default=None,
        help=f"PDF page numbers to crop diagrams from (default: {DEFAULT_CROP_PAGES})",
    )
    parser.add_argument(
        "--no-consistency-pass", action="store_true",
        help="Skip the LLM cross-reference consistency check",
    )
    parser.add_argument(
        "--no-images", action="store_true",
        help="Skip DOCX→PDF conversion and diagram cropping entirely",
    )
    parser.add_argument(
        "--standard-model", default=MODEL_STANDARD,
        help=f"Ollama model for non-arbitration sections (default: {MODEL_STANDARD})",
    )
    parser.add_argument(
        "--arb-model", default=MODEL_ARBITRATION,
        help=f"Ollama model for arbitration sections (default: {MODEL_ARBITRATION})",
    )
    args = parser.parse_args()

    MODEL_STANDARD    = args.standard_model
    MODEL_ARBITRATION = args.arb_model

    run_extraction(
        esi_path             = args.esi,
        skeleton_path        = args.skeleton,
        run_consistency_pass = not args.no_consistency_pass,
        output_path          = args.output,
        extract_images       = not args.no_images,
        crop_pages           = args.crop_pages,
    )
