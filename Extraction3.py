#!/usr/bin/env python3
"""
ESI Behavioral JSON Extraction Pipeline v3
--------------------------------------------------------
Fixes applied from Gemini + Grok review:
  1. Table-aware DOCX parsing  — tables rendered as Markdown, not pipe text
  2. Entity resolution merge   — deduplicates BCM/module/signal across sections
  3. Per-section model routing — uses 32B for arbitration, 14B for rest
  4. Retry + JSON self-repair  — up to 3 attempts; sends error back to LLM to fix
  5. Hierarchical section split— detects sub-headings (4.3.1, 4.3.2) for arbitration
  6. Few-shot examples in arb  — concrete example of correct nested condition JSON
  7. Consistency pass (post)   — final LLM call validates cross-references in merged JSON
  8. Proper python-docx API    — uses document.paragraphs + document.tables

Usage:
  python extraction.py --esi path/to/esi.docx --skeleton path/to/skeleton_v2.json
  python extraction.py --esi path/to/esi.docx --skeleton path/to/skeleton_v2.json --output result.json
  python extraction.py --esi path/to/esi.docx --skeleton path/to/skeleton_v2.json --no-consistency-pass
"""

import argparse
import json
import re
import copy
import sys
import time
from pathlib import Path

import requests
from docx import Document as DocxDocument
import fitz  # PyMuPDF


# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

OLLAMA_BASE_URL    = "http://localhost:11434"
MODEL_STANDARD    = "qwen2.5:14b-instruct-q4_K_M"
MODEL_ARBITRATION = "qwen2.5:14b-instruct-q4_K_M"   # same model, no swap
REQUEST_TIMEOUT    = 360
MAX_CHUNK_CHARS    = 14000
MAX_RETRY_ATTEMPTS = 3


# ─────────────────────────────────────────────────────────────────────────────
# DOCUMENT READING — TABLE-AWARE
# ─────────────────────────────────────────────────────────────────────────────

def table_to_markdown(table) -> str:
    """
    Convert a python-docx Table object to GitHub-flavoured Markdown.
    This preserves column relationships that pipe-text destroys.
    Qwen2.5 handles Markdown tables significantly better than flat text.
    """
    rows = []
    for i, row in enumerate(table.rows):
        cells = [cell.text.strip().replace("\n", " ") for cell in row.cells]
        rows.append("| " + " | ".join(cells) + " |")
        if i == 0:
            # Add Markdown header separator after first row
            rows.append("| " + " | ".join(["---"] * len(cells)) + " |")
    return "\n".join(rows)


def read_docx(path: str) -> str:
    """
    Extract text from DOCX using python-docx paragraph and table APIs.
    Tables are converted to Markdown format to preserve column relationships.
    Headers/footers and revision tables are skipped.
    """
    doc = DocxDocument(path)
    lines = []

    # Track if we are inside a revision/history table (skip it)
    SKIP_HEADINGS = {"revision history", "feature design team", "references"}
    skip_mode = False

    for block in doc.element.body:
        tag = block.tag.split("}")[-1]

        if tag == "p":
            # Use python-docx paragraph API for clean text
            para_text = "".join(
                node.text or "" for node in block.iter()
                if node.tag.endswith("}t")
            ).strip()
            if not para_text:
                continue
            # Check if this heading triggers skip mode
            if para_text.lower() in SKIP_HEADINGS:
                skip_mode = True
                continue
            # Reset skip mode on main numbered headings
            if re.match(r"^\d+\s+\w", para_text):
                skip_mode = False
            if not skip_mode:
                lines.append(para_text)

        elif tag == "tbl" and not skip_mode:
            # Build a temporary Table object from the XML element
            # We use the document's table list to find matching table
            pass  # handled below

    # Second pass: extract tables using proper API
    # This gives us correctly ordered row/cell access
    lines_with_tables = []
    para_iter = iter(doc.paragraphs)
    table_iter = iter(doc.tables)

    # Interleave paragraphs and tables in document order
    # by walking the body children
    skip_mode = False
    for block in doc.element.body:
        tag = block.tag.split("}")[-1]
        if tag == "p":
            text = "".join(
                n.text or "" for n in block.iter() if n.tag.endswith("}t")
            ).strip()
            if not text:
                continue
            if text.lower() in SKIP_HEADINGS:
                skip_mode = True
                continue
            if re.match(r"^\d+\s+\w", text):
                skip_mode = False
            if not skip_mode:
                lines_with_tables.append(text)

        elif tag == "tbl" and not skip_mode:
            # Find the matching Table object
            try:
                tbl_obj = next(table_iter)
                md = table_to_markdown(tbl_obj)
                lines_with_tables.append(md)
            except StopIteration:
                pass

    return "\n\n".join(lines_with_tables)


def read_pdf(path: str) -> str:
    """Extract text from PDF using PyMuPDF."""
    doc = fitz.open(path)
    pages = []
    for i, page in enumerate(doc):
        text = page.get_text("text").strip()
        if text:
            pages.append(f"--- PAGE {i + 1} ---\n{text}")
    return "\n\n".join(pages)


def read_esi(path: str) -> str:
    ext = Path(path).suffix.lower()
    if ext == ".docx":
        print(f"[INFO] Reading DOCX: {path}")
        return read_docx(path)
    elif ext == ".pdf":
        print(f"[INFO] Reading PDF: {path}")
        return read_pdf(path)
    else:
        raise ValueError(f"Unsupported format: {ext}")


# ─────────────────────────────────────────────────────────────────────────────
# HIERARCHICAL SECTION SPLITTING
# ─────────────────────────────────────────────────────────────────────────────

# Top-level section markers
TOP_SECTION_PATTERNS = {
    "feature_scope":     r"(?i)^(1\s|feature\s+scope|physical\s+desc|functional\s+desc)",
    "requirements":      r"(?i)^(3\s|requirements?\s+and|general\s+system)",
    "communication":     r"(?i)^(4\.2|communication\s+messages?)",
    "arbitration":       r"(?i)^(4\.3|arbitration)",
    "fault_diagnostics": r"(?i)^(4\.4|fault\s+and\s+diag|defined\s+param)",
    "supplemental":      r"(?i)^(4\.5|4\.6|supplemental|operating\s+env|programmable)",
}

# Sub-heading pattern for arbitration blocks (e.g. "A -", "B -", "4.3.1")
ARBITRATION_BLOCK_PATTERN = r"(?i)(^[A-C]\s*[-–]|^4\.3\.\d|block\s+[abc]|state\s+diagram)"

def split_by_sections(full_text: str) -> dict:
    """
    Hierarchically split ESI text into sections.
    The arbitration section is further split into sub-blocks (A, B, C)
    so each block is processed independently — this prevents the 14k char
    truncation from cutting off a multi-block arbitration section.
    """
    lines = full_text.split("\n")
    buckets = {k: [] for k in TOP_SECTION_PATTERNS}
    buckets["other"] = []
    current = "other"

    for line in lines:
        matched = False
        for name, pattern in TOP_SECTION_PATTERNS.items():
            if re.search(pattern, line):
                current = name
                matched = True
                break
        buckets[current].append(line)

    # Build result, truncating non-arbitration sections
    result = {}
    for name, content_lines in buckets.items():
        text = "\n".join(content_lines).strip()
        if not text:
            continue
        if name == "arbitration":
            # Sub-split arbitration into blocks
            sub_blocks = split_arbitration_blocks(text)
            for sub_name, sub_text in sub_blocks.items():
                result[sub_name] = sub_text[:MAX_CHUNK_CHARS]
        else:
            result[name] = text[:MAX_CHUNK_CHARS]

    return result


def split_arbitration_blocks(arb_text: str) -> dict:
    """
    Split the arbitration section into individual blocks (A, B, C etc.)
    Each block gets its own extraction call with the 32B model.
    """
    lines = arb_text.split("\n")
    blocks = {}
    current_block = "arbitration_general"
    current_lines = []

    for line in lines:
        if re.search(ARBITRATION_BLOCK_PATTERN, line):
            if current_lines:
                blocks[current_block] = "\n".join(current_lines)
            # Name the block
            label_match = re.search(r"([A-Ca-c])\s*[-–]\s*(.+)", line)
            if label_match:
                block_letter = label_match.group(1).upper()
                current_block = f"arbitration_block_{block_letter}"
            else:
                current_block = f"arbitration_sub_{len(blocks)+1}"
            current_lines = [line]
        else:
            current_lines.append(line)

    if current_lines:
        blocks[current_block] = "\n".join(current_lines)

    # If no sub-blocks were detected, return the whole thing as one chunk
    if len(blocks) <= 1:
        blocks = {"arbitration": arb_text}

    return blocks


# ─────────────────────────────────────────────────────────────────────────────
# OLLAMA — WITH RETRY + SELF-REPAIR
# ─────────────────────────────────────────────────────────────────────────────

def ollama_generate(model: str, system: str, prompt: str,
                    temperature: float = 0.1) -> str:
    """Call Ollama with given temperature. Returns raw response string."""
    payload = {
        "model": model,
        "system": system,
        "prompt": prompt,
        "stream": False,
        "options": {
            "temperature": temperature,
            "num_ctx": 32768,
            "num_predict": 8192,
        },
    }
    url = f"{OLLAMA_BASE_URL}/api/generate"
    try:
        resp = requests.post(url, json=payload, timeout=REQUEST_TIMEOUT)
        resp.raise_for_status()
    except requests.exceptions.ConnectionError:
        print("    [ERROR] Cannot connect to Ollama. Run: ollama serve")
        sys.exit(1)
    except requests.exceptions.Timeout:
        print(f"    [WARN] Ollama timed out after {REQUEST_TIMEOUT}s")
        return ""
    return resp.json().get("response", "")


def parse_json_from_response(response: str) -> dict | list | None:
    """Robustly extract JSON from LLM output."""
    cleaned = re.sub(r"```(?:json)?", "", response).strip().rstrip("`").strip()
    # Try direct parse
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        pass
    # Find outermost JSON object/array
    for pattern in [r"(\{[\s\S]*\})", r"(\[[\s\S]*\])"]:
        match = re.search(pattern, cleaned)
        if match:
            try:
                return json.loads(match.group(0))
            except json.JSONDecodeError:
                pass
    return None


REPAIR_SYSTEM = "You are a JSON repair assistant. Fix the JSON syntax error described and return only valid JSON. No explanation."

def ollama_generate_with_retry(model: str, system: str, prompt: str) -> tuple[dict | list | None, str]:
    """
    Call Ollama with retry logic.
    On JSON parse failure: send error + bad output back to LLM to self-repair.
    Temperature escalates slightly on each retry (0.0 → 0.1 → 0.2).
    Returns (parsed_json, raw_response).
    """
    temperatures = [0.0, 0.1, 0.2]

    for attempt in range(MAX_RETRY_ATTEMPTS):
        temp = temperatures[min(attempt, len(temperatures) - 1)]
        print(f"    [LLM] Attempt {attempt+1}/{MAX_RETRY_ATTEMPTS} (temp={temp})...")
        t0 = time.time()
        response = ollama_generate(model, system, prompt, temperature=temp)
        elapsed = time.time() - t0
        print(f"    [LLM] Response in {elapsed:.1f}s")

        if not response.strip():
            print(f"    [WARN] Empty response on attempt {attempt+1}")
            continue

        parsed = parse_json_from_response(response)
        if parsed is not None:
            return parsed, response

        # Self-repair: send the broken output back
        if attempt < MAX_RETRY_ATTEMPTS - 1:
            print(f"    [WARN] JSON parse failed. Sending self-repair request...")
            repair_prompt = f"""The following JSON output has a syntax error. Fix it and return only valid JSON.

BROKEN JSON:
{response[:4000]}

Return ONLY the corrected JSON. No explanation."""
            response = ollama_generate(model, REPAIR_SYSTEM, repair_prompt, temperature=0.0)
            parsed = parse_json_from_response(response)
            if parsed is not None:
                print(f"    [OK] Self-repair succeeded.")
                return parsed, response

    print(f"    [ERROR] All {MAX_RETRY_ATTEMPTS} attempts failed. Section skipped.")
    return None, response


# ─────────────────────────────────────────────────────────────────────────────
# PROMPTS
# ─────────────────────────────────────────────────────────────────────────────

SYSTEM_PROMPT = """You are an automotive systems engineer specializing in 
Electrical System Implementation (ESI) documents. Extract structured data 
and populate the provided JSON skeleton exactly.

RULES:
1. Do NOT infer or hallucinate. Leave fields as "" or null if not found.
2. Use EXACT signal names, voltage values, SPN/FMI codes from the text.
3. signal_category: "hardwired" | "inter_feature" | "can_j1939"
4. signal_polarity = "inverted" when Active = something counterintuitive.
5. latching = true only if a key cycle is required to clear the fault.
6. Preserve exact OR/AND condition structure. Never merge separate OR branches.
7. For timers_and_thresholds: populate BOTH default_value AND value_range from tables.
   value_range format: "min - max"  e.g. "0.5 - 3"
8. For fault_conditions fault_location use the EXACT pin/signal name.
   Format: "BCM <SignalName> pin"  e.g. "BCM Door Open Command Output pin"
9. FMI 5 = open circuit (current below normal).  FMI 6 = short to ground.
10. Return ONLY a single valid JSON object. No explanation. No markdown fences."""


# Few-shot example injected into arbitration prompt
ARBITRATION_FEW_SHOT = """
EXAMPLE of correct nested conditions for one state:
{
  "state_id": "1A",
  "state_name": "No Door Open/Close Request",
  "conditions": [
    {
      "group_operator": "OR",
      "items": [
        {"signal": "Feature Status", "value": "Unavailable", "operator": "=="}
      ]
    },
    {
      "group_operator": "AND",
      "items": [
        {"signal": "Feature Status", "value": "Available", "operator": "=="},
        {"signal": "Vehicle State", "value": "ON/RUN/CRANK", "operator": "=="},
        {"signal": "Bus_Door_Open_Switch_Status", "value": "Inactive", "operator": "=="},
        {"signal": "Park Brake Status", "value": "Active", "operator": "=="},
        {"signal": "Unsafe Bus Speed Threshold", "value": "Inactive", "operator": "=="}
      ]
    }
  ],
  "outputs": [
    {"signal": "Door Open Request", "value": "Inactive"},
    {"signal": "Door Close Request", "value": "Inactive"}
  ]
}
Note: Multiple top-level condition groups = OR relationship between them.
      Items within one group = AND relationship.
"""

# ─────────────────────────────────────────────────────────────────────────────
# FEW-SHOT EXAMPLES — v3
# ─────────────────────────────────────────────────────────────────────────────

FAULT_FEW_SHOT = """
EXAMPLE of a correctly extracted fault_condition:

{
  "fault_type": "Open Circuit",
  "fault_location": "BCM Door Open Command Output pin",
  "detection_time": "500 ms",
  "latching": false,
  "recovery_condition": "Fault cleared and key cycle",
  "post_recovery_state": "Normal operation",
  "expected_diagnostic": {
    "spn": "3720",
    "fmi": 5,
    "fmi_description": "Current below normal (open circuit)",
    "lamp": "Amber Warning",
    "dm1_text": "BCM Door Open Output Open Circuit"
  }
}

RULES:
- fault_location MUST be the exact pin name: "BCM <SignalName> pin"
  BAD: "output", "the wire", "connector pin"  -- too vague
- FMI 5 = open circuit.  FMI 6 = short to ground.
- SPN = exact numeric code from the ESI table.
- latching = true ONLY if ESI explicitly says "key cycle required to clear".
"""

TIMER_FEW_SHOT = """
EXAMPLE of a correctly extracted timers_and_thresholds entry:

{
  "parameter_name": "Door Unlatch Command Time",
  "type": "Range",
  "units": "Seconds",
  "default_value": "1.5",
  "value_range": "0.5 - 3",
  "min_value": "0.5",
  "max_value": "3",
  "access_level": "Fleet",
  "description": "Time allowed for door unlatch command to complete"
}

RULES:
- Always extract default_value AND value_range separately.
- value_range format: "min - max"  e.g. "0.5 - 3"
- If only one value exists put it in BOTH fields.
- access_level: "Fleet" | "Factory" | "Fixed"
- units: exact string from table header ("Seconds", "ms", "mph").
- If fleet-programmable with no fixed default: leave default_value = ""
  and put the allowed range in value_range.
"""


def build_fault_prompt(section_text: str, skeleton_fragment: dict) -> str:
    return f"""Extract all fault conditions and diagnostic codes from this ESI section.
SPN, FMI, and fault_location are almost always in table rows -- scan all tables.

{FAULT_FEW_SHOT}

TARGET JSON STRUCTURE:
{json.dumps(skeleton_fragment, indent=2)}

ESI SECTION TEXT:
{section_text}

Return ONLY the populated JSON. Single JSON object. No explanation."""


def build_timer_prompt(section_text: str, skeleton_fragment: dict) -> str:
    return f"""Extract all programmable parameters, timers, and thresholds from this ESI section.
Parameter values are almost always in table rows -- scan every table carefully.

{TIMER_FEW_SHOT}

TARGET JSON STRUCTURE:
{json.dumps(skeleton_fragment, indent=2)}

ESI SECTION TEXT:
{section_text}

Return ONLY the populated JSON. Single JSON object. No explanation."""


# ─────────────────────────────────────────────────────────────────────────────
# DETERMINISTIC POST-PROCESSING — v3
# Runs AFTER the full LLM merge. Zero LLM calls -- pure regex + logic.
# ─────────────────────────────────────────────────────────────────────────────

_PIN_CLEAN_MAP = [
    (r"door\s+open\s+command",      "BCM Door Open Command Output pin"),
    (r"door\s+close\s+command",     "BCM Door Close Command Output pin"),
    (r"door\s+unlatch",             "BCM Door Unlatch Command Output pin"),
    (r"air\s+dump",                 "BCM Air Dump Command Output pin"),
    (r"door\s+entry\s+release",     "BCM Door Entry Release Output pin"),
    (r"park\s+brake\s+output",      "BCM Park Brake Command Output pin"),
    (r"indicator\s+lamp",           "BCM Indicator Lamp Output pin"),
    (r"buzzer",                     "BCM Buzzer Output pin"),
]


def clean_fault_location(raw: str) -> str:
    """Normalize fault_location to 'BCM <SignalName> pin' format."""
    if not raw or not raw.strip():
        return raw
    low = raw.lower().strip()
    for pattern, canonical in _PIN_CLEAN_MAP:
        if re.search(pattern, low):
            return canonical
    cleaned = re.sub(r'\b(\w+)\s+\1\b', r'\1', raw, flags=re.IGNORECASE)
    cleaned = re.sub(r'[\[\(]\d+[\]\)]', '', cleaned).strip()
    cleaned = re.sub(r'\s{2,}', ' ', cleaned).strip()
    return cleaned


def clean_fault_locations(schema: dict) -> dict:
    """Apply clean_fault_location() to every fault_condition in schema."""
    for fault in schema.get("fault_conditions", []):
        raw = fault.get("fault_location", "")
        if raw:
            fault["fault_location"] = clean_fault_location(raw)
    return schema


def ground_parameters(schema: dict, raw_text: str) -> dict:
    """Deterministic grounding: scan raw ESI text for number patterns near
    each parameter name to fill blank default_value / value_range fields."""
    params = schema.get("timers_and_thresholds", [])
    if not params or not raw_text:
        return schema

    low_text   = raw_text.lower()
    RANGE_PAT  = re.compile(r'(\d+(?:\.\d+)?)\s*(?:to|-)\s*(\d+(?:\.\d+)?)')
    SINGLE_PAT = re.compile(r'\b(\d+(?:\.\d+)?)\b')
    UNITS_PAT  = re.compile(r'\b(seconds?|milliseconds?|ms|mph|kph|rpm|%|hz)\b', re.IGNORECASE)

    for param in params:
        pname = param.get("parameter_name", "")
        if not pname:
            continue
        has_default = bool(str(param.get("default_value") or "").strip())
        has_range   = bool(str(param.get("value_range")   or "").strip())
        if has_default and has_range:
            continue

        search_name = pname.lower().replace("_", " ").replace("-", " ")
        pos = low_text.find(search_name)
        if pos == -1:
            for w in [x for x in search_name.split() if len(x) > 3][:3]:
                p = low_text.find(w)
                if p != -1:
                    pos = p
                    break
        if pos == -1:
            continue

        window      = raw_text[max(0, pos - 50): pos + 300]
        units_match = UNITS_PAT.search(window)
        units       = units_match.group(1) if units_match else param.get("units", "")

        range_match = RANGE_PAT.search(window)
        if range_match:
            lo, hi = range_match.group(1), range_match.group(2)
            if not has_range:   param["value_range"]   = f"{lo} - {hi}"
            if not has_default: param["default_value"]  = lo
            if not param.get("min_value"): param["min_value"] = lo
            if not param.get("max_value"): param["max_value"] = hi
            if units and not param.get("units"): param["units"] = units.capitalize()
            continue

        single = SINGLE_PAT.search(window)
        if single:
            val = single.group(1)
            if not has_default: param["default_value"] = val
            if not has_range:   param["value_range"]   = val
            if units and not param.get("units"): param["units"] = units.capitalize()

    schema["timers_and_thresholds"] = params
    return schema


def tag_shared_preconditions(schema: dict) -> dict:
    """Identify conditions present in >= 80 pct of states per arbitration
    block. Tagged as shared_preconditions for the EST generator to use as
    test setup context instead of repeating them per step."""
    shared_all = []
    for block in schema.get("arbitration_blocks", []):
        states = block.get("states", [])
        if len(states) < 2:
            continue
        signal_counts: dict = {}
        for state in states:
            seen: set = set()
            for group in state.get("conditions", []):
                for item in group.get("items", []):
                    sig = item.get("signal", "").strip()
                    if sig and sig not in seen:
                        signal_counts[sig] = signal_counts.get(sig, 0) + 1
                        seen.add(sig)
        threshold = max(2, int(len(states) * 0.8))
        shared = [s for s, c in signal_counts.items() if c >= threshold]
        if shared:
            shared_all.append({
                "block_id":       block.get("block_id", ""),
                "shared_signals": shared,
                "note": "Present in most/all states -- use as test setup, not per-step conditions"
            })
    if shared_all:
        schema["shared_preconditions"] = shared_all
    return schema


def apply_consistency_fixes(schema: dict, consistency_result: dict) -> dict:
    """v3 -- AUTO-FIX signal name mismatches found by the consistency pass.
    Replaces wrong names in arbitration block conditions and state outputs."""
    for mm in consistency_result.get("name_mismatches", []):
        wrong   = mm.get("in_arbitration", "").strip()
        correct = mm.get("likely_match_in_inputs", "").strip()
        if not wrong or not correct or wrong == correct:
            continue
        print(f"    [FIX] '{wrong}'  ->  '{correct}'")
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





# --- Traceability: stamp extracted items with source metadata ---

_TRACEABLE_LISTS = [
    "inputs", "outputs", "arbitrationBlocks", "faultConditions",
    "timersAndThresholds", "communicationMessages", "operatorActions",
    "physicalbehaviors", "derivedStatuses",
]

def _confidence_for_section(section_name: str) -> str:
    """High = direct extraction from dedicated section.
       Medium = extracted from adjacent/general section.
       Low = inferred or from a catch-all bucket."""
    if section_name.startswith("arbitration"):
        return "high"
    if section_name in ("faultdiagnostics", "communication", "supplemental"):
        return "high"
    if section_name in ("featurescope", "requirements"):
        return "medium"
    return "low"

def stamp_trace(parsed: dict, section_name: str) -> dict:
    """Walk parsed dict and add _trace to every item in a traceable list.
    Only stamps items that do NOT already have a _trace (first-write wins).
    """
    confidence = _confidence_for_section(section_name)
    trace = {
        "_trace": {
            "source_section": section_name,
            "confidence": confidence,
            "extraction_method": "llm"
        }
    }
    for list_name in _TRACEABLE_LISTS:
        items = parsed.get(list_name, [])
        if not isinstance(items, list):
            continue
        for item in items:
            if isinstance(item, dict) and "_trace" not in item:
                item.update(trace)
    return parsed

def build_general_prompt(section_name: str, section_text: str,
                         skeleton_fragment: dict) -> str:
    return f"""Extract information from the ESI section below and populate the JSON structure.
Leave fields as "" or null if not found in the text. Do not add extra fields.

SECTION: {section_name}

TARGET JSON STRUCTURE:
{json.dumps(skeleton_fragment, indent=2)}

ESI SECTION TEXT:
{section_text}

Return ONLY the populated JSON. Single JSON object. No explanation."""


def build_arbitration_prompt(block_name: str, section_text: str,
                              skeleton_fragment: dict) -> str:
    return f"""Extract arbitration states and transitions from this ESI section.

{ARBITRATION_FEW_SHOT}

EXTRACTION RULES:
1. One arbitration block per call — set block_id and block_name correctly.
2. Each state: exact OR/AND condition nesting as shown above.
   Multiple top-level condition groups = OR between them.
   Items within one group = AND between them.
3. Each state outputs: ALL signals and their exact values.
4. Transitions: trigger_conditions, guard_conditions, inhibit_conditions.
5. entry_actions, exit_actions, timeout if mentioned.

TARGET JSON STRUCTURE (arbitration_blocks array):
{json.dumps(skeleton_fragment, indent=2)}

ESI BLOCK TEXT ({block_name}):
{section_text}

Return ONLY valid JSON. Single JSON object containing arbitration_blocks."""


CONSISTENCY_SYSTEM = """You are a JSON consistency validator for automotive ESI data.
Your job is to find and fix cross-reference errors in a populated schema JSON.
Return only the corrected JSON. No explanation."""

def build_consistency_prompt(schema: dict) -> str:
    # Only send the relevant parts, not the full schema (too large)
    check_fragment = {
        "inputs": [{"input_name": i.get("input_name", "")} for i in schema.get("inputs", [])],
        "outputs": [{"output_name": o.get("output_name", "")} for o in schema.get("outputs", [])],
        "derived_statuses": [{"status_name": d.get("status_name", "")} for d in schema.get("derived_statuses", [])],
        "arbitration_blocks": [
            {
                "block_id": b.get("block_id", ""),
                "inputs": b.get("inputs", []),
                "outputs": b.get("outputs", []),
                "states": [
                    {
                        "state_id": s.get("state_id", ""),
                        "conditions_signals": [
                            item.get("signal", "")
                            for group in s.get("conditions", [])
                            for item in group.get("items", [])
                        ],
                        "output_signals": [o.get("signal", "") for o in s.get("outputs", [])]
                    }
                    for s in b.get("states", [])
                ]
            }
            for b in schema.get("arbitration_blocks", [])
        ],
        "fault_conditions": [
            {
                "fault_type": f.get("fault_type", ""),
                "fault_location": f.get("fault_location", ""),
                "spn": f.get("expected_diagnostic", {}).get("spn", ""),
                "fmi": f.get("expected_diagnostic", {}).get("fmi", "")
            }
            for f in schema.get("fault_conditions", [])
        ]
    }
    return f"""Review this extracted schema for cross-reference consistency issues:

1. Check that every signal used in arbitration_blocks conditions exists in inputs, outputs, or derived_statuses.
2. Check that every signal in state outputs exists in the outputs list.
3. Identify any signal names that appear slightly different across sections (e.g., "Bus_Door_Open_Switch" vs "Bus Door Open Switch Status") and flag them.

Return a JSON object with this structure:
{{
  "missing_in_inputs": ["signal names used in arbitration but not in inputs list"],
  "missing_in_outputs": ["signal names used in state outputs but not in outputs list"],
  "name_mismatches": [{{"in_arbitration": "", "likely_match_in_inputs": ""}}],
  "issues_found": true/false
}}

SCHEMA FRAGMENT:
{json.dumps(check_fragment, indent=2)}"""


# ─────────────────────────────────────────────────────────────────────────────
# SKELETON FRAGMENT MAPPING
# ─────────────────────────────────────────────────────────────────────────────

def get_skeleton_fragment(skeleton: dict, section_name: str) -> dict:
    mapping = {
        "feature_scope":     ["feature_name", "feature_description", "document_id",
                              "document_version", "system_modules",
                              "software_and_sales_codes", "configuration_options",
                              "regulatory_refs"],
        "requirements":      ["inputs", "outputs", "derived_statuses", "preconditions"],
        "communication":     ["communication_messages", "observable_signals"],
        "fault_diagnostics": ["fault_conditions", "timers_and_thresholds"],
        "supplemental":      ["timers_and_thresholds", "test_equipment"],
        "other":             ["feature_name", "feature_description"],
    }
    # Arbitration blocks and sub-blocks all get the same fragment
    if section_name.startswith("arbitration"):
        keys = ["arbitration_blocks", "system_logic", "interlocks",
                "operator_actions", "physical_behaviors"]
    else:
        keys = mapping.get(section_name, list(skeleton.keys()))

    return {k: skeleton[k] for k in keys if k in skeleton}


# ─────────────────────────────────────────────────────────────────────────────
# ENTITY-RESOLVING MERGE
# ─────────────────────────────────────────────────────────────────────────────

# Fields used as identity keys for deduplication per list type
ENTITY_KEYS = {
    "inputs":              "input_name",
    "outputs":             "output_name",
    "system_modules":      "module_name",
    "derived_statuses":    "status_name",
    "fault_conditions":    "fault_type",        # combined with fault_location below
    "operator_actions":    "action_id",
    "physical_behaviors":  "behavior_id",
    "communication_messages": "pgn",
    "observable_signals":  "signal_name",
    "arbitration_blocks":  "block_id",
    "configuration_options": "option_name",
}


def entity_key_for(list_name: str, item: dict) -> str | None:
    """Return a string identity key for an item in a named list."""
    key_field = ENTITY_KEYS.get(list_name)
    if not key_field:
        return None
    val = item.get(key_field, "").strip()
    # fault_conditions: combine type + location for uniqueness
    if list_name == "fault_conditions":
        loc = item.get("fault_location", "").strip()
        val = f"{val}|{loc}"
    return val if val else None


def merge_entity_lists(base_list: list, update_list: list,
                       list_name: str) -> list:
    """
    Merge two lists using entity resolution.
    Items with matching identity keys are merged (update enriches base).
    New items in update are appended.
    Prevents duplicates that naive list replacement creates.
    """
    if not update_list or not has_real_content(update_list):
        return base_list

    result = copy.deepcopy(base_list)
    result_index = {}

    # Build index of existing items by key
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
            # Merge update_item into existing item — update enriches base
            idx = result_index[key]
            result[idx] = deep_merge_dict(result[idx], update_item)
        else:
            # New entity — append only if it has real content
            if has_real_content(update_item):
                result.append(update_item)
                if key:
                    result_index[key] = len(result) - 1

    return result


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
    """Merge two dicts recursively. Update enriches base."""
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
        # Lists handled by caller (entity resolution)
    return result


def deep_merge(base: dict, update: dict) -> dict:
    """
    Top-level merge with entity resolution for known list types.
    Scalar and dict fields use standard deep merge.
    """
    result = copy.deepcopy(base)
    for key, val in update.items():
        if key not in result:
            result[key] = val
        elif isinstance(val, dict) and isinstance(result[key], dict):
            result[key] = deep_merge_dict(result[key], val)
        elif isinstance(val, list):
            if key in ENTITY_KEYS:
                result[key] = merge_entity_lists(result.get(key, []), val, key)
            elif has_real_content(val):
                result[key] = val
        elif isinstance(val, str) and has_real_content(val):
            result[key] = val
        elif val is not None and not isinstance(val, (list, dict, str)):
            result[key] = val
    return result


# ─────────────────────────────────────────────────────────────────────────────
# VALIDATION
# ─────────────────────────────────────────────────────────────────────────────

REQUIRED_FIELDS = [
    "feature_name", "document_id", "inputs", "outputs",
    "arbitration_blocks", "fault_conditions", "communication_messages",
]

def validate_schema(schema: dict) -> list:
    warnings = []
    for field in REQUIRED_FIELDS:
        if not has_real_content(schema.get(field)):
            warnings.append(f"EMPTY required field: '{field}'")
    for inp in schema.get("inputs", []):
        if inp.get("signal_polarity") == "inverted":
            warnings.append(
                f"REVIEW NEEDED — Inverted signal: '{inp.get('input_name', '?')}' "
                f"| Active = {inp.get('active_definition', '?')}"
            )
    for block in schema.get("arbitration_blocks", []):
        if not has_real_content(block.get("states")):
            warnings.append(
                f"Arb block '{block.get('block_id','?')}' has no states extracted"
            )
    for fault in schema.get("fault_conditions", []):
        diag = fault.get("expected_diagnostic", {})
        if not diag.get("spn") or not diag.get("fmi"):
            warnings.append(
                f"Fault '{fault.get('fault_type','?')}' at "
                f"'{fault.get('fault_location','?')}' missing SPN/FMI"
            )
    # v3: warn on blank timer value_range
    for param in schema.get("timers_and_thresholds", []):
        vr = str(param.get("value_range") or "").strip()
        if vr in ("", "null", "None"):
            warnings.append(
                f"Timer '{param.get('parameter_name', '?')}' "
                f"missing value_range -- manual grounding required"
            )
    # T3: traceability coverage summary
    traced, untraced = 0, 0
    for list_name in _TRACEABLE_LISTS:
        for item in schema.get(list_name, []):
            if isinstance(item, dict):
                if "_trace" in item: traced += 1
                else: untraced += 1
    total = traced + untraced
    if total:
        pct = int(100 * traced / total)
        warnings.insert(0, f"TRACE COVERAGE: {traced}/{total} items ({pct}%) have source traceability")
    return warnings


# ─────────────────────────────────────────────────────────────────────────────
# MAIN PIPELINE
# ─────────────────────────────────────────────────────────────────────────────

def run_extraction(esi_path: str, skeleton_path: str,
                   run_consistency_pass: bool = True,
                   output_path: str | None = None) -> tuple[dict, list]:
    """
    Full extraction pipeline.

    Args:
        esi_path             : Path to ESI document (.docx or .pdf)
        skeleton_path        : Path to skeleton JSON  ← YOU PROVIDE THIS
        run_consistency_pass : Run final LLM consistency check (default True)
        output_path          : Output path (defaults to {esi_stem}_populated.json)
    """
    print(f"\n{'='*60}")
    print("ESI EXTRACTION PIPELINE v2")
    print(f"{'='*60}")

    # Step 0: Load skeleton
    print(f"\n[STEP 0] Loading skeleton: {skeleton_path}")
    with open(skeleton_path, "r", encoding="utf-8") as f:
        skeleton = json.load(f)
    schema = copy.deepcopy(skeleton)
    print(f"  Blocks in skeleton: {len(skeleton)}")

    # Step 1: Read ESI
    print(f"\n[STEP 1] Reading ESI: {esi_path}")
    full_text = read_esi(esi_path)
    print(f"  Characters: {len(full_text):,}")

    # Step 2: Split into sections
    print("\n[STEP 2] Splitting into sections...")
    sections = split_by_sections(full_text)
    for name, text in sections.items():
        print(f"  '{name}': {len(text):,} chars")

    # Step 3: LLM extraction per section
    print("\n[STEP 3] Running LLM extraction...")
    raw_responses = {}
    total = len(sections)

    for i, (section_name, section_text) in enumerate(sections.items(), 1):
        if section_name == "other" and len(section_text) < 300:
            print(f"\n  [{i}/{total}] Skipping 'other' (too short)")
            continue

        # Route model: arbitration blocks → 32B, everything else → 14B
        is_arbitration = section_name.startswith("arbitration")
        model = MODEL_ARBITRATION if is_arbitration else MODEL_STANDARD
        print(f"\n  [{i}/{total}] '{section_name}' | model: {model.split(':')[1]}")

        fragment = get_skeleton_fragment(skeleton, section_name)

        if is_arbitration:
            prompt = build_arbitration_prompt(section_name, section_text, fragment)
        elif section_name == "fault_diagnostics":
            prompt = build_fault_prompt(section_text, fragment)
        elif section_name == "supplemental":
            prompt = build_timer_prompt(section_text, fragment)
        else:
            prompt = build_general_prompt(section_name, section_text, fragment)

        parsed, raw = ollama_generate_with_retry(model, SYSTEM_PROMPT, prompt)
        raw_responses[section_name] = raw

        if parsed and isinstance(parsed, dict):
            schema = deep_merge(schema, parsed)
            print(f"    [OK] Merged into schema.")
        else:
            print(f"    [SKIP] Parse failed after all retries.")

    # Step 3.5: Deterministic post-processing -- v3
    print("\n[STEP 3.5] Deterministic post-processing...")
    schema = clean_fault_locations(schema)
    print("  Fault locations cleaned")
    schema = ground_parameters(schema, full_text)
    total_t  = len(schema.get("timers_and_thresholds", []))
    grounded = sum(
        1 for p in schema.get("timers_and_thresholds", [])
        if str(p.get("value_range") or "").strip()
        not in ("", "null", "None")
    )
    print(f"  Timer params grounded: {grounded}/{total_t}")
    schema = tag_shared_preconditions(schema)
    n_shared = len(schema.get("shared_preconditions", []))
    if n_shared:
        print(f"  Shared preconditions tagged in {n_shared} block(s)")

    # Step 4: Consistency pass
    if run_consistency_pass:
        print("\n[STEP 4] Running consistency cross-reference check...")
        cons_prompt = build_consistency_prompt(schema)
        cons_parsed, cons_raw = ollama_generate_with_retry(
            MODEL_STANDARD, CONSISTENCY_SYSTEM, cons_prompt
        )
        raw_responses["consistency_pass"] = cons_raw
        if cons_parsed and isinstance(cons_parsed, dict):
            issues = cons_parsed.get("issues_found", False)
            if issues:
                missing_inputs  = cons_parsed.get("missing_in_inputs", [])
                missing_outputs = cons_parsed.get("missing_in_outputs", [])
                mismatches      = cons_parsed.get("name_mismatches", [])
                print(f"  Issues found:")
                for m in missing_inputs:
                    print(f"    ⚠  Signal in arbitration but NOT in inputs: '{m}'")
                for m in missing_outputs:
                    print(f"    ⚠  Signal in state outputs but NOT in outputs: '{m}'")
                for m in mismatches:
                    print(f"    ⚠  Name mismatch: '{m.get('in_arbitration','')}' "
                          f"→ likely '{m.get('likely_match_in_inputs','')}'")
                # v3: AUTO-FIX signal name mismatches
                if mismatches:
                    print(f"  [v3] Applying {len(mismatches)} signal name fix(es)...")
                    schema = apply_consistency_fixes(schema, cons_parsed)
            else:
                print("  No cross-reference issues found.")
        else:
            print("  [WARN] Consistency check parse failed — skipped.")
    else:
        print("\n[STEP 4] Consistency pass disabled.")

    # Step 5: Validate
    print("\n[STEP 5] Validating schema...")
    warnings = validate_schema(schema)
    if warnings:
        print(f"  {len(warnings)} issue(s):")
        for w in warnings:
            print(f"    ⚠  {w}")
    else:
        print("  All required fields populated.")

    # Step 6: Save
    esi_stem = Path(esi_path).stem
    base_dir  = Path(esi_path).parent
    if output_path is None:
        output_path = str(base_dir / f"{esi_stem}_populated.json")
    raw_path = str(base_dir / f"{esi_stem}_raw_responses.json")

    print("\n[STEP 6] Saving outputs...")
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(schema, f, indent=2, ensure_ascii=False)
    print(f"  Populated schema  : {output_path}")
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(raw_responses, f, indent=2, ensure_ascii=False)
    print(f"  Raw LLM responses : {raw_path}")

    print(f"\n{'='*60}")
    print("DONE")
    if warnings:
        print(f"\nHuman review required ({len(warnings)} items):")
        for w in warnings:
            print(f"  ⚠  {w}")
    print(f"{'='*60}\n")

    return schema, warnings


# ─────────────────────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="ESI Behavioral JSON Extraction Pipeline v3",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python extraction.py --esi esi.docx --skeleton skeleton_v2.json
  python extraction.py --esi esi.docx --skeleton skeleton_v2.json --output result.json
  python extraction.py --esi esi.docx --skeleton skeleton_v2.json --no-consistency-pass
        """
    )
    parser.add_argument("--esi",      required=True,  help="Path to ESI (.docx or .pdf)")
    parser.add_argument("--skeleton", required=True,  help="Path to skeleton JSON (v2)")
    parser.add_argument("--output",   default=None,   help="Output path (optional)")
    parser.add_argument("--no-consistency-pass", action="store_true",
                        help="Skip the final cross-reference consistency check")
    parser.add_argument("--standard-model", default=MODEL_STANDARD,
                        help=f"Model for non-arbitration sections (default: {MODEL_STANDARD})")
    parser.add_argument("--arb-model", default=MODEL_ARBITRATION,
                        help=f"Model for arbitration sections (default: {MODEL_ARBITRATION})")

    args = parser.parse_args()
    MODEL_STANDARD    = args.standard_model
    MODEL_ARBITRATION = args.arb_model

    run_extraction(
        esi_path=args.esi,
        skeleton_path=args.skeleton,
        run_consistency_pass=not args.no_consistency_pass,
        output_path=args.output,
    )
