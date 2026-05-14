# 🚌 Behavior-Driven EST Generation

> Automatically generate automotive **Electrical System Test (EST)** documents from **Electrical System Implementation (ESI)** documents using a structured LLM pipeline.

***

## What This Does

Engineers currently read an ESI document, understand the system behavior, and **manually write EST documents** — a process that takes hours per feature and is only as good as the engineer who wrote it that day.

This pipeline automates that entire workflow:

```
ESI Document (.docx / .pdf)
        │
        ▼
  [ Extraction.py ]
  Reads ESI → splits by section → LLM extraction → entity resolution → consistency check
        │
        ▼
  Behavioral JSON  ←─── structured intermediate layer (the key idea)
        │
        ▼
  [ Writing.py ]
  Validation planning → fault injection → timing steps → EST DOCX generation
        │
        ▼
  EST Document (.docx)  ←── ready for a technician to follow on a real vehicle
```

The **Behavioral JSON** is the core idea — instead of asking an LLM to write an EST directly from raw text (hallucination-prone), the pipeline first extracts everything into a controlled JSON schema. EST generation then works deterministically from that JSON.

***

## What is an ESI Document?

An ESI *(Electrical System Implementation)* document defines how a vehicle feature behaves electrically:

- Feature scope and module involvement (BCM, relays, switches)
- Signal exchange — SPN/PGN numbers, voltage levels, polarity
- Arbitration / state machine logic — conditions and outputs per state
- Fault handling — SPN/FMI codes, detection, latching, recovery
- Interlocks — Park Brake, vehicle speed, Key state constraints
- Timing parameters — debounce, pulse widths, speed thresholds
- J1939 CAN diagnostics

## What is an EST Document?

An EST *(Electrical System Test)* document is what a technician follows on a real vehicle to verify the feature works:

- Pre-test checklist (air pressure, battery voltage, fault-free)
- Normal verification test — all key states, all interlocks
- Timing parameter validation — stopwatch / CANalyzer based
- Failure verification test — fault injection, DTC check, recovery
- Post-test check
- Feature requirements tables

***

## Pipeline Architecture

### Stage 1 — Extraction (`Extraction.py`)

```
ESI Document
    │
    ├─► Document Reader          python-docx (DOCX) / PyMuPDF (PDF)
    │                            Tables → Markdown (preserves column structure)
    │
    ├─► Section Splitter         Regex-based hierarchical split:
    │                            featurescope / arbitration / faultdiagnostics /
    │                            communication / supplemental / other
    │                            Arbitration sub-split: Block A, B, C separately
    │
    ├─► LLM Extraction           One call per section → skeleton fragment populated
    │                            Retry + self-repair (up to 3 attempts)
    │                            Temperature escalation: 0.0 → 0.1 → 0.2
    │
    ├─► Entity Resolution        Merge with deduplication — same signal won't appear twice
    │
    ├─► Consistency Pass         Cross-reference check: signals in arbitration
    │                            must exist in inputs/outputs list
    │
    └─► Behavioral JSON          Fully populated schema with _trace stamps
```

### Stage 2 — Writing (`Writing.py`)

```
Behavioral JSON
    │
    ├─► ValidationPlanner        Which states need positive tests?
    │                            Which signals need interlock tests?
    │                            Which faults need injection?
    │
    ├─► CoveragePlanner          Deduplicates equivalent test intents
    │                            before LLM sees them
    │
    ├─► TimingValidator          Generates timing steps deterministically
    │                            from timersAndThresholds (not LLM)
    │
    ├─► FaultSemanticEngine      Physical fault injection:
    │                            "install jumper to chassis ground" / "open circuit"
    │
    ├─► OutputLayerClassifier    Classifies outputs: electrical / command / physical / info
    │
    ├─► VoltagePlanner           Adds voltage measurements only on first active
    │                            command per direction per key-state group
    │
    ├─► LLM Step Generation      Normal verification steps from arbitration summary
    │
    ├─► Dedup + Normalize        Remove redundant steps, normalize output vocabulary
    │
    └─► EST Document Generator   Full DOCX — sections 1 through 6
```

***

## Behavioral JSON Schema

The `Skeleton-3.json` defines the schema. Key sections:

| Section | What it captures |
|---|---|
| `arbitrationBlocks` | State machines with nested OR/AND conditions, outputs per state |
| `inputs` | Signals into the system — SPN/PGN, polarity, possible states |
| `outputs` | BCM outputs — active/inactive behavior, voltage, pin location |
| `faultConditions` | Fault type, location, SPN/FMI codes, latching, recovery |
| `timersAndThresholds` | Programmable params — range, units, default, access level |
| `derivedStatuses` | Computed statuses derived from multiple inputs |
| `communicationMessages` | J1939 PGN/SPN messages |
| `testEquipment` | Tools required (CANalyzer, DLB, USBLINK2) |

> ⚠️ **Do not remove fields from `Skeleton-3.json` without end-to-end testing.** Missing fields are silently skipped during extraction — no error is raised.

***

## Quickstart

### Prerequisites

- Python 3.9+
- [Ollama](https://ollama.com) running locally

```bash
# Install dependencies
pip install -r requirements.txt

# Pull the LLM model
ollama pull qwen2.5:14b-instruct-q4_K_M
ollama serve
```

### Run

```bash
# Step 1: Extract Behavioral JSON from ESI
python Extraction.py \
  --esi your_esi_document.docx \
  --skeleton Skeleton-3.json \
  --output populated.json

# Step 2: Generate EST document from Behavioral JSON
python Writing.py \
  --json populated.json \
  --output EST_output.docx
```

### Optional flags

```bash
# Extraction — skip the final consistency cross-reference pass
python Extraction.py --esi esi.docx --skeleton Skeleton-3.json --no-consistency-pass

# Writing — use a different Ollama model
python Writing.py --json populated.json --output out.docx --model llama3:8b
```

***

## Project Structure

```
├── Extraction.py          # Stage 1 — ESI → Behavioral JSON
├── Writing.py             # Stage 2 — Behavioral JSON → EST DOCX
├── Skeleton-3.json        # Empty schema template
├── requirements.txt       # pip dependencies
├── patch_extraction_trace.py   # Traceability patch → Extraction_v3.py
├── patch_writing_trace.py      # Traceability patch → Writing_v10_trace.py
└── README.md
```

***

## Dependencies

| Package | Purpose |
|---|---|
| `python-docx` | DOCX reading + EST document generation |
| `PyMuPDF` | PDF text extraction |
| `requests` | Ollama local REST API calls |

All other dependencies (`json`, `re`, `pathlib`, `dataclasses`) are Python stdlib.

***

## Current Capabilities

| Area | Status |
|---|---|
| ESI DOCX parsing | ✅ Strong — table-aware, handles complex layouts |
| Behavioral extraction | ✅ Strong — entity resolution, retry/repair |
| Arbitration modeling | ✅ Strong — nested OR/AND, separate block extraction |
| Fault generation | ✅ Strong — physical injection steps, correct SPN/FMI |
| Timing validation | ✅ Good — deterministic from schema, not LLM |
| EST generation | ✅ Good — correct Navistar format, voltage on right steps |
| ESI PDF parsing | ⚠️ Moderate — tables not fully preserved |
| Traceability | 🔄 In Progress — `_trace` stamps implemented |
| Coverage optimization | ⚠️ Moderate — dedup fingerprint needs improvement |
| Multi-document scale | ⚠️ Untested beyond Bus Door ESI |

***

## How It Works — The JSON Layer

The Behavioral JSON is not a side effect — it's the **core design decision**. Direct ESI → EST generation via LLM produces:

- Hallucinated step content
- Missing interlocks
- Repeated steps
- Wrong voltage thresholds
- Inconsistent signal names

By extracting into a controlled JSON first:
- Every generated step traces back to a specific schema field
- Post-processing rules (voltage planner, dedup, output normalizer) run deterministically
- Errors are isolated — extraction failures don't corrupt generation
- The JSON can be manually reviewed and corrected before generation runs

***

## Known Limitations

- **LLM non-determinism** — same ESI, different run → potentially different output. Lock `populated.json` in version control after review.
- **Arbitration truncation** — blocks over 14,000 characters are silently trimmed. States at the tail of large blocks may be missing.
- **Pin-location accuracy** — pin numbers come from ESI extraction, not validated against wiring harness.
- **`Skeleton-3.json` is critical** — any missing field causes silent data loss, not an error.

***

## License

This project is a research-oriented proof of concept for automotive test automation workflows.
