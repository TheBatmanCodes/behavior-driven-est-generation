import argparse
import json
import re
import sys
import time
from pathlib import Path
from dataclasses import dataclass, field
from typing import Optional

import requests
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────

OLLAMA_BASE_URL = "http://localhost:11434"
DEFAULT_MODEL   = "qwen2.5:14b-instruct-q4_K_M"
REQUEST_TIMEOUT = 300


# ─────────────────────────────────────────────────────────────────────────────
# OUTPUT LAYER CLASSIFIER
# ─────────────────────────────────────────────────────────────────────────────

class OutputLayer:
    ELECTRICAL = "electrical"
    COMMAND    = "command"
    PHYSICAL   = "physical"
    INFO       = "info"

_ELECTRICAL_KW = ["voltage","vdc","vac","pin","relay","bcm output","bcm door","command output","pwm"]
_COMMAND_KW    = ["j1939","spn","pgn","dm1","dm2","broadcast","message"]
_PHYSICAL_KW   = ["door open","door close","doors open","doors close","lamp","buzzer","unlatch",
                  "latch","brake","remain","no change"]
_INFO_KW       = ["no measurement","perform this step","setup","end of test","key off","start engine"]

def classify_output_layer(text: str) -> str:
    low = text.lower()
    for kw in _INFO_KW:
        if kw in low: return OutputLayer.INFO
    for kw in _ELECTRICAL_KW:
        if kw in low: return OutputLayer.ELECTRICAL
    for kw in _COMMAND_KW:
        if kw in low: return OutputLayer.COMMAND
    for kw in _PHYSICAL_KW:
        if kw in low: return OutputLayer.PHYSICAL
    return OutputLayer.PHYSICAL

def classify_steps(steps: list) -> list:
    for s in steps:
        s["output_layer"] = classify_output_layer(s.get("output",""))
    return steps


# ─────────────────────────────────────────────────────────────────────────────
# OUTPUT VOCABULARY NORMALIZER
# ─────────────────────────────────────────────────────────────────────────────

_OUTPUT_VOCAB: dict[str, str] = {
    "bus door open cmd close":     "Bus entrance doors close",
    "bus door close cmd open":     "Bus entrance doors open",
    "bus door open cmd":           "Bus entrance doors open",
    "bus door close cmd":          "Bus entrance doors close",
    "bus door open command":       "Bus entrance doors open",
    "bus door close command":      "Bus entrance doors close",
    "door open cmd":               "Doors open",
    "door close cmd":              "Doors close",
    "door open command":           "Doors open",
    "door close command":          "Doors close",
    "door_open":                   "Doors open",
    "door_close":                  "Doors close",
    "entrance door open":          "Entrance doors open",
    "entrance door close":         "Entrance doors close",
    "exit door open":              "Exit doors open",
    "exit door close":             "Exit doors close",
    "park brake set":              "Park brake is applied",
    "park brake release":          "Park brake is released",
    "lamp on":                     "Indicator lamp illuminates",
    "lamp off":                    "Indicator lamp extinguishes",
    "buzzer active":               "Audible buzzer sounds",
    "buzzer inactive":             "Audible buzzer silenced",
    "air dump":                    "Bus entrance doors are unlatched and can be opened by hand",
    "hold air dump":               "Bus entrance doors are unlatched and can be opened by hand",
    "exterior door entry release": "Bus entrance doors are unlatched and can be opened by hand",
    "door entry release switch":   "Bus entrance doors are unlatched and can be opened by hand",
}

_INVALID_OUTPUT_PATTERNS = [
    r"park brake (is )?(set|applied|released|release)",
    r"wheel.based vehicle speed",
    r"vehicle speed",
    r"key (is )?(in|off|on)",
    r"park brake status",
]

def _is_input_echo(text: str) -> bool:
    low = text.strip().lower()
    for p in _INVALID_OUTPUT_PATTERNS:
        if re.search(p, low): return True
    return False

def normalize_output_text(raw: str) -> str:
    if _is_input_echo(raw):
        return "Bus entrance doors remain closed"
    lower = raw.strip().lower()
    best_key, best_val = "", ""
    for key, val in _OUTPUT_VOCAB.items():
        if key in lower and len(key) > len(best_key):
            best_key, best_val = key, val
    if best_key: return best_val
    result = raw
    for pat, rep in [
        (r"\bcmd\s+open\b","opens"),(r"\bcmd\s+close\b","closes"),
        (r"\bopen\s+cmd\b","opens"),(r"\bclose\s+cmd\b","closes"),
        (r"\bcmd\b","activates"),
    ]:
        result = re.sub(pat, rep, result, flags=re.IGNORECASE)
    return result.strip()

def normalize_steps(steps: list) -> list:
    for s in steps:
        if s.get("output"):
            s["output"] = normalize_output_text(s["output"])
    return steps


# ─────────────────────────────────────────────────────────────────────────────
# VOLTAGE PLANNER
# ─────────────────────────────────────────────────────────────────────────────

class VoltagePlanner:
    def __init__(self, schema: dict):
        self.schema = schema

    def _needs_voltage(self, step: dict) -> bool:
        out   = step.get("output","")
        layer = step.get("output_layer", OutputLayer.PHYSICAL)
        low   = out.lower()
        if layer == OutputLayer.INFO: return False
        if re.search(r"\bremain\b", low): return False
        if re.search(r"unlatched|opened by hand", low): return False
        if re.search(r"no measurement|perform this step|end of test", low): return False
        if re.search(r"\d+\s*vdc", low): return False
        return bool(re.search(r"\bdoors?\s+(open|close)\b", low))

    def _direction(self, out: str) -> str:
        return "Open" if "open" in out.lower() else "Close"

    def apply(self, steps: list) -> list:
        last_key = ""
        seen: set[str] = set()
        for step in steps:
            inp = step.get("input","").upper()
            m   = re.search(r"KEY\s+IS\s+IN\s+(?:THE\s+)?(\w[\w\s]*?)(?:\s+POSITION|\b)", inp)
            current_key = m.group(1).strip() if m else last_key
            if current_key != last_key:
                last_key = current_key
                seen = set()
            if not self._needs_voltage(step): continue
            d = self._direction(step["output"])
            if d in seen: continue
            seen.add(d)
            step["output"] += f"\nVoltage > 7Vdc measured at the BCM Door {d} Command Output pin."
        return steps


# ─────────────────────────────────────────────────────────────────────────────
# TIMING VALIDATOR  (v8 FIX 1)
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class TimingStep:
    parameter_name: str
    description:    str
    units:          str
    default_value:  str   # holds resolved display_value in v8
    test_input:     str
    test_output:    str
    category:       str


class TimingValidator:
    """
    Reads timers_and_thresholds from schema.
    Injected into normal test table as section 4.5.1.1.

    v8 FIX 1: _resolve_display_value() reads 'value_range'/'valuerange'
    when 'default_value' is empty — fixes "Doors open within  Seconds".
    """

    DEBOUNCE_KEYWORDS  = ["debounce","de-bounce","filter","glitch"]
    TIMEOUT_KEYWORDS   = ["timeout","time out","time-out","delay","hold time","minimum time"]
    THRESHOLD_KEYWORDS = ["threshold","jitter","speed","velocity","rpm","mph","kph"]
    PULSE_KEYWORDS     = ["pulse","duty","pwm","on time","off time","period"]

    @staticmethod
    def _resolve_display_value(param: dict) -> str:
        """FIX — priority: default_value → value_range → DLB placeholder.
        When both default and range exist, shows 'default (range: lo to hi)' for full clarity."""
        units   = (param.get("units") or "").strip()
        default = str(param.get("default_value") or "").strip()
        vrange  = str(param.get("value_range") or param.get("valuerange") or "").strip()

        has_default = default and default not in ("null", "None", "")
        has_range   = vrange   and vrange   not in ("null", "None", "")

        if has_range and " - " in vrange:
            lo, hi = [p.strip() for p in vrange.split(" - ", 1)]
            range_str = f"{lo} to {hi} {units}".strip()
        elif has_range:
            range_str = f"{vrange} {units}".strip()
        else:
            range_str = None

        if has_default and range_str:
            return f"{default} {units} (range: {range_str})".strip()
        if has_default:
            return f"{default} {units}".strip()
        if range_str:
            return range_str
        pname = param.get("parameter_name", "PARAM")
        return f"[{pname} — value not in ESI, set in Diamond Logic Builder]"

    def classify(self, param: dict) -> str:
        name = (param.get("parameter_name","") + " " + param.get("description","")).lower()
        if any(k in name for k in self.DEBOUNCE_KEYWORDS):  return "debounce"
        if any(k in name for k in self.TIMEOUT_KEYWORDS):   return "timeout"
        if any(k in name for k in self.THRESHOLD_KEYWORDS): return "threshold"
        if any(k in name for k in self.PULSE_KEYWORDS):     return "pulse"
        return "timeout"

    def build_steps(self, schema: dict) -> list[TimingStep]:
        steps = []
        for param in schema.get("timers_and_thresholds", []):
            pname       = param.get("parameter_name","")
            units       = param.get("units","")
            desc        = param.get("description","") or pname
            cat         = self.classify(param)
            display_val = self._resolve_display_value(param)   # FIX 1

            if not pname: continue

            if cat == "threshold" and any(
                k in pname.lower() for k in ("jitter","speed","velocity")
            ):
                continue  # covered in normal steps

            if cat == "timeout":
                steps.append(TimingStep(
                    parameter_name = pname,
                    description    = desc,
                    units          = units,
                    default_value  = display_val,
                    test_input     = (
                        "**Key is in ON position (not running)**\n"
                        "Park Brake set\n"
                        "Press and hold the bus entrance door switch to open the doors\n"
                        "Start a stopwatch or CANalyzer timestamp at the moment the switch is pressed"
                    ),
                    test_output    = (
                        f"Bus entrance doors open within {display_val}\n"
                        f"(Parameter: {pname} — range {display_val})"
                    ),
                    category = cat,
                ))

            elif cat == "debounce":
                steps.append(TimingStep(
                    parameter_name = pname,
                    description    = desc,
                    units          = units,
                    default_value  = display_val,
                    test_input     = (
                        "**Key is in ON position (not running)**\n"
                        "Park Brake set\n"
                        f"Rapidly toggle the bus entrance door switch ON and OFF "
                        f"faster than {display_val} debounce window"
                    ),
                    test_output    = (
                        f"Bus entrance doors do not respond to rapid toggle\n"
                        f"(Debounce filter: {pname} = {display_val} is active)"
                    ),
                    category = cat,
                ))

            elif cat == "pulse":
                steps.append(TimingStep(
                    parameter_name = pname,
                    description    = desc,
                    units          = units,
                    default_value  = display_val,
                    test_input     = (
                        "**Key is in ON position (not running)**\n"
                        "Park Brake set\n"
                        "Press the bus entrance door switch to open the doors\n"
                        "Measure pulse duration at BCM Door Open Command Output pin using CANalyzer"
                    ),
                    test_output    = (
                        f"BCM Door Open Command Output pulse duration = {display_val}\n"
                        f"(Parameter: {pname})"
                    ),
                    category = cat,
                ))

        return steps

    def to_step_dicts(self, schema: dict, start_step: int) -> list[dict]:
        timing_steps = self.build_steps(schema)
        result = []
        for i, ts in enumerate(timing_steps):
            result.append({
                "step":   start_step + i,
                "input":  ts.test_input,
                "output": ts.test_output,
                "notes":  f"[TIMING — {ts.category.upper()}] {ts.parameter_name} = {ts.default_value}",
            })
        return result


# ─────────────────────────────────────────────────────────────────────────────
# COVERAGE OPTIMIZER
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class ValidationIntent:
    category:    str
    subject:     str
    conditions:  list
    expected:    str
    priority:    int
    test_id:     str


class CoverageOptimizer:
    def build(self, schema: dict) -> list[ValidationIntent]:
        intents: list[ValidationIntent] = []
        seen:    set[str] = set()

        def add(cat, subject, conditions, expected, priority):
            tid = f"{cat}::{subject[:60].lower()}"
            if tid in seen: return
            seen.add(tid)
            intents.append(ValidationIntent(
                category=cat, subject=subject, conditions=conditions,
                expected=expected, priority=priority, test_id=tid
            ))

        for block in schema.get("arbitration_blocks", []):
            for state in block.get("states", []):
                sname = state.get("state_name", state.get("state_id",""))
                outs  = [f"{o.get('signal','')}={o.get('value','')}"
                         for o in state.get("outputs",[]) if o.get("signal")]
                if outs:
                    add("positive", sname, state.get("conditions",[]),
                        " + ".join(outs), 1)

        interlock_kws = ["park_brake","park brake","vehicle_speed","speed","key_state","interlock"]
        for inp in schema.get("inputs",[]):
            name = (inp.get("input_name","") + " " + inp.get("signal_name","")).lower()
            for kw in interlock_kws:
                if kw in name:
                    add("interlock",
                        f"{inp.get('input_name','')} blocks operation",
                        [], "Doors do not respond / remain in current state", 1)
                    break

        for param in schema.get("timers_and_thresholds",[]):
            pname = param.get("parameter_name","")
            if param.get("min_value") is not None or param.get("max_value") is not None:
                add("boundary", f"{pname} boundary",
                    [], "System behaves correctly at min/max/default values", 2)

        seen_spns: set[str] = set()
        for fault in schema.get("fault_conditions",[]):
            spn = str(fault.get("expected_diagnostic",{}).get("spn",""))
            if not spn: continue
            if spn not in seen_spns:
                seen_spns.add(spn)
                add("fault", f"SPN {spn} fault detection",
                    [], f"BCM logs SPN {spn} as DM1 and clears on recovery", 1)

        for inp in schema.get("inputs",[]):
            if "air dump" in inp.get("input_name","").lower() or \
               "air dump" in inp.get("signal_name","").lower():
                add("manual_override", "Air Dump manual override",
                    [], "Doors unlatch mechanically regardless of key state", 1)
                break

        intents.sort(key=lambda x: x.priority)
        return intents

    def to_prompt_text(self, intents: list[ValidationIntent]) -> str:
        lines = []
        for cat in ["positive","interlock","manual_override","fault","boundary"]:
            group = [i for i in intents if i.category == cat]
            if not group: continue
            lines.append(f"\n[{cat.upper()}]")
            for i in group:
                lines.append(f"  • {i.subject}")
                if i.expected:
                    lines.append(f"    Expected: {i.expected}")
        return "\n".join(lines)


# ─────────────────────────────────────────────────────────────────────────────
# FAULT SEMANTIC ENGINE  (v8 FIX 2)
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class FaultScenario:
    fault_type:     str
    fault_location: str
    spn:            str
    fmi:            int
    fmi_desc:       str
    inject_method:  str
    fix_method:     str
    detection_time: str
    latching:       bool
    recovery_cond:  str


class FaultSemanticEngine:
    """
    Converts fault_conditions into physical fault scenarios.

    FMI 5 = open circuit  = remove wire from BCM connector
    FMI 6 = short to gnd  = jumper wire to chassis ground

    v8 FIX 2: _clean_pin_ref() removes duplicate "BCM pin BCM pin" noise
    when pin_ref is empty or duplicates the signal_name label.
    """

    @staticmethod
    def _clean_pin_ref(signal_name: str, pin_ref: str) -> str:
        """
        FIX 2 — Return clean location string without duplication.
        - Empty or identical pin_ref  → return signal_name only
        - Real connector ref J4:E13   → append in parentheses
        - Generic noise               → suppress
        """
        if not pin_ref or pin_ref.strip() in ("", signal_name.strip()):
            return signal_name
        if re.search(r"[A-Za-z]\d+[:\-]\w+", pin_ref):
            return f"{signal_name} ({pin_ref})"
        return signal_name

    def build(self, schema: dict) -> list[FaultScenario]:
        scenarios: list[FaultScenario] = []
        for fault in schema.get("fault_conditions", []):
            ft  = fault.get("fault_type", "")
            loc = fault.get("fault_location", "")
            spn = str(fault.get("expected_diagnostic", {}).get("spn", ""))
            fmi = fault.get("expected_diagnostic", {}).get("fmi")
            if not spn: continue

            connector_pin = fault.get("connector_pin", "")  # CHANGE 1
            fmi_resolved, fmi_desc, inject, fix = self._resolve(
                ft, fmi, loc, connector_pin=connector_pin
            )
            # CHANGE 2: prefer schema fmi_description + dm1_text
            schema_fmi_desc = (fault.get("expected_diagnostic", {}).get("fmi_description") or "").strip()
            schema_dm1 = (fault.get("expected_diagnostic", {}).get("dm1_text") or "").strip()
            if schema_fmi_desc:
                fmi_desc = schema_fmi_desc

            scenarios.append(FaultScenario(
                fault_type     = ft,
                fault_location = loc,
                spn            = spn,
                fmi            = fmi_resolved,
                fmi_desc       = fmi_desc,
                inject_method  = inject,
                fix_method     = fix,
                detection_time = fault.get("detection_time", ""),
                latching       = bool(fault.get("latching", False)),
                recovery_cond  = fault.get("recovery_condition", ""),
            ))
        return scenarios

    def _resolve(self, fault_type: str, fmi_hint, location: str,
                 connector_pin: str = ""):  # CHANGE 1
        ft_low    = (fault_type or "").lower()
        # FIX 2: clean location string before embedding in sentences
        loc       = self._clean_pin_ref(location or "BCM output pin", "")

        # FIX (v16): Append connector pin ID to location text when available.
        # The reference document explicitly identifies pins (J4E13, J4E9, J1J) in every
        # fault injection step. Without this, technicians cannot identify the correct circuit.
        pin_suffix = f" (BCM connector {connector_pin})" if connector_pin else ""

        is_open  = any(k in ft_low for k in ["open","disconnect","below","fmi_5","fmi5","fmi 5","undercurrent","open circuit"])
        is_short = any(k in ft_low for k in ["short","ground","above","fmi_6","fmi6","fmi 6","overcurrent","short circuit"])

        if not is_open and not is_short:
            if fmi_hint == 5:   is_open  = True
            elif fmi_hint == 6: is_short = True
            else:               is_open  = True

        if is_open:
            return (
                5,
                "current below normal (open circuit)",
                f"Remove the wire from the {loc} on the BCM connector{pin_suffix} to create an open circuit",
                f"Reconnect the wire to the {loc} on the BCM connector{pin_suffix}",
            )
        else:
            return (
                6,
                "current above normal (short to ground)",
                f"Install a jumper wire from the {loc}{pin_suffix} to vehicle chassis ground",
                f"Remove the jumper wire from the {loc}{pin_suffix}",
            )

    def to_steps(self, scenarios: list[FaultScenario], start_step: int) -> list[dict]:
        steps: list[dict] = []
        n = start_step
        for sc in scenarios:
            steps.append({
                "step":   n,
                "input":  f"**Key is in the OFF position**\n{sc.inject_method}",
                "output": "Perform this step, no measurement required.",
                "notes":  f"SPN {sc.spn} FMI {sc.fmi} — {sc.fmi_desc}",
            })
            n += 1
            steps.append({
                "step":   n,
                "input":  "**Key is in ON Position (engine not running)**\nPress entrance door switch",
                "output": f"Doors do not operate\nBCM logs SPN {sc.spn} FMI {sc.fmi} as DM1",
                "notes":  "Latching fault — requires key cycle to clear" if sc.latching else "",
            })
            n += 1
            steps.append({
                "step":   n,
                "input":  f"**Key is in the OFF position**\n{sc.fix_method}",
                "output": "Perform this step, no measurement required.",
                "notes":  "",
            })
            n += 1
            if sc.latching:
                # Latching faults require a key cycle after repair before normal operation resumes
                steps.append({
                    "step":   n,
                    "input":  "**Key is in ON Position (engine not running)**\n"
                              "Cycle key OFF → ON to allow fault to clear",
                    "output": f"DM1 clears — SPN {sc.spn} FMI {sc.fmi} no longer active",
                    "notes":  "Key cycle required to clear latching fault",
                })
                n += 1
            steps.append({
                "step":   n,
                "input":  "**Key is in ON Position (engine not running)**\nPress entrance door switch",
                "output": f"Doors operate normally\nDM1 clears — SPN {sc.spn} FMI {sc.fmi} no longer active",
                "notes":  "",
            })
            n += 1

        steps.append({
            "step":   n,
            "input":  "**Key is in the OFF position**\nEnd of test",
            "output": "Perform this step, no measurement required.",
            "notes":  "",
        })
        return steps


# ─────────────────────────────────────────────────────────────────────────────
# VALIDATION INTENT PLANNER
# ─────────────────────────────────────────────────────────────────────────────


# ─────────────────────────────────────────────────────────────────────────────
# PARAMETER GROUNDER — v9 FIX 2
# ─────────────────────────────────────────────────────────────────────────────

class ParameterGrounder:
    @staticmethod
    def resolve(param: dict) -> str:
        units   = (param.get("units") or "").strip()
        default = str(param.get("default_value") or "").strip()
        if default and default not in ("null", "None", ""):
            return f"{default} {units}".strip()
        vrange = str(param.get("value_range") or param.get("valuerange") or "").strip()
        if vrange and vrange not in ("null", "None", ""):
            if " - " in vrange:
                lo, hi = [p.strip() for p in vrange.split(" - ", 1)]
                return f"{lo} to {hi} {units}".strip()
            return f"{vrange} {units}".strip()
        pname = param.get("parameter_name", "PARAM")
        return f"[{pname} — set in Diamond Logic Builder]"

    @classmethod
    def ground_schema(cls, schema: dict) -> dict:
        for param in schema.get("timers_and_thresholds", []):
            if not param.get("_resolved_display"):
                param["_resolved_display"] = cls.resolve(param)
        return schema


# ─────────────────────────────────────────────────────────────────────────────
# CONDITION SET BUILDER — v9 FIX 4
# ─────────────────────────────────────────────────────────────────────────────

class ConditionSetBuilder:
    @staticmethod
    def build(schema: dict) -> list:
        seen: set = set()
        result = []
        for block in schema.get("arbitration_blocks", []):
            for state in block.get("states", []):
                sname = state.get("state_name", "")
                for group in state.get("conditions", []):
                    for item in group.get("items", []):
                        sig = item.get("signal", "").strip()
                        val = item.get("value", "").strip()
                        key = f"{sig}={val}".lower()
                        if key and key not in seen:
                            seen.add(key)
                            result.append({"signal": sig, "value": val, "state": sname})
        return result

    @staticmethod
    def to_text(conditions: list) -> str:
        if not conditions:
            return "  (none extracted)"
        return "\n".join(
            f"  {c['signal']} = {c['value']}  [state: {c['state']}]"
            if c.get("state") else f"  {c['signal']} = {c['value']}"
            for c in conditions
        )


# ─────────────────────────────────────────────────────────────────────────────
# ARBITRATION GUARD — v9 FIX 3
# ─────────────────────────────────────────────────────────────────────────────

class ArbitrationGuard:
    @staticmethod
    def input_signal_names(schema: dict) -> set:
        names: set = set()
        for inp in schema.get("inputs", []):
            for key in ("input_name", "signal_name"):
                v = inp.get(key, "")
                if v:
                    names.add(v.lower().strip())
        for blk in schema.get("shared_preconditions", []):
            for sig in blk.get("shared_signals", []):
                names.add(sig.lower().strip())
        return names

    @classmethod
    def clean_outputs(cls, schema: dict, outputs: list) -> list:
        bad = cls.input_signal_names(schema)
        return [
            o for o in outputs
            if not any(b in (o.get("active", "") or "").lower() for b in bad)
        ]


# ─────────────────────────────────────────────────────────────────────────────
# STEP CHAINER — v9 FIX 1 + FIX 5
# ─────────────────────────────────────────────────────────────────────────────

_KEY_PAT_SC   = re.compile(r"key is in(?:\s+the)?\s+(.+?)\s+position", re.IGNORECASE)
_BRAKE_PAT_SC = re.compile(r"park brake (set|released|applied)", re.IGNORECASE)
_SPEED_PAT_SC = re.compile(r"drive vehicle", re.IGNORECASE)


class StepContext:
    def __init__(self, key_state="", brake_state="", driving=False):
        self.key_state   = key_state
        self.brake_state = brake_state
        self.driving     = driving

    def __eq__(self, other):
        return (isinstance(other, StepContext) and
                self.key_state   == other.key_state and
                self.brake_state == other.brake_state and
                self.driving     == other.driving)

    def label(self) -> str:
        parts = []
        if self.key_state:   parts.append(f"Key in {self.key_state}")
        if self.brake_state: parts.append(f"Park Brake {self.brake_state}")
        if self.driving:     parts.append("Vehicle in motion")
        return " | ".join(parts)


def _extract_step_context(step: dict) -> StepContext:
    inp = step.get("input", "")
    km  = _KEY_PAT_SC.search(inp)
    bm  = _BRAKE_PAT_SC.search(inp)
    dm  = _SPEED_PAT_SC.search(inp)
    return StepContext(
        key_state   = km.group(1).strip() if km else "",
        brake_state = bm.group(1).strip() if bm else "",
        driving     = bool(dm),
    )


def chain_steps(steps: list) -> list:
    """FIX 1+5 — inject context_header rows, renumber AFTER chaining."""
    if not steps:
        return steps
    result = []
    last_ctx = StepContext()
    step_num = 1
    for step in steps:
        ctx = _extract_step_context(step)
        if ctx != last_ctx and ctx.label():
            result.append({
                "step": "", "input": ctx.label(),
                "output": "", "notes": "", "context_header": True,
            })
            last_ctx = ctx
        step["step"] = step_num
        step_num += 1
        result.append(step)
    return result

class TestPlan:
    def __init__(self):
        self.intents: list[ValidationIntent] = []

    def summary(self) -> str:
        lines = ["=== VALIDATION INTENT PLAN (v8 — deduplicated) ==="]
        for cat in ["positive","interlock","manual_override","fault","boundary","timing"]:
            group = [i for i in self.intents if i.category == cat]
            if not group: continue
            lines.append(f"\n[{cat.upper()}] — {len(group)} intent(s):")
            for i in group: lines.append(f"  • {i.subject}")
        return "\n".join(lines)


def build_validation_plan(schema: dict) -> TestPlan:
    plan = TestPlan()
    plan.intents = CoverageOptimizer().build(schema)
    return plan


# ─────────────────────────────────────────────────────────────────────────────
# SECTION 4.6 DIRECT EXTRACTOR
# ─────────────────────────────────────────────────────────────────────────────

class Section46Extractor:
    def extract(self, schema: dict) -> list[dict]:
        reqs = []
        availability_rows = []
        derived = schema.get("derived_statuses", [])

        if derived:
            for ds in derived:
                status = ds.get("status_name","")
                when   = ds.get("conditions_summary") or ds.get("when","")
                if status and when:
                    availability_rows.append({"condition": f"Feature Status = {status}", "when": when})

        if not availability_rows:
            availability_rows = [
                {"condition": "Feature Status = Available",
                 "when": "Vehicle State = ON, RUN, CRANK, ACC, OFF (Awake)\nVBAT+ ∈ [9VDC to 16VDC] measured at BCM\nElectrical Load Control = Inactive"},
                {"condition": "Feature Status = Unavailable",
                 "when": "Vehicle State = OFF (Sleep)\nOR VBAT+ < 2 VDC measured at BCM\nOR Electrical Load Control = Active"},
            ]

        reqs.append({
            "title":            "The system shall define when available.",
            "section":          "4.6.1",
            "definition_table": availability_rows,
        })
        reqs.append({
            "title":   "The system shall accept the status of the vehicle state.",
            "section": "4.6.2",
            "vehicle_state_table": [
                {"IGN":"Inactive","ACC":"Inactive","STR":"Inactive","RPM":"xx",    "State":"OFF"},
                {"IGN":"Inactive","ACC":"Active",  "STR":"Inactive","RPM":"xx",    "State":"ACC"},
                {"IGN":"Active",  "ACC":"Active",  "STR":"Inactive","RPM":"< 300", "State":"ON"},
                {"IGN":"Active",  "ACC":"Active",  "STR":"Inactive","RPM":"≥ 300", "State":"RUN"},
                {"IGN":"Active",  "ACC":"Inactive","STR":"Active",  "RPM":"xx",    "State":"CRANK"},
            ],
        })

        # 4.6.3 — Park Brake interlock requirement (from schema inputs)
        has_park_brake = any(
            "park" in (inp.get("input_name","") + inp.get("signal_name","")).lower()
            for inp in schema.get("inputs", [])
        )
        if has_park_brake:
            reqs.append({
                "title":   "The system shall accept input from the Park Brake Controls.",
                "section": "4.6.3",
                "paragraph": (
                    "Park Brake Status is used as an optional interlock for Bus Entrance Door operation. "
                    "The Parking Brake status must be set (Active) before the front entrance door and the "
                    "Alternate Entrance Door can be opened with Door Request and Status.\n\n"
                    "Park Brake Status Active = Park brake is applied (as defined in EES-SE-I-3022-XX).\n"
                    "Park Brake Status Inactive = Park brake is released."
                ),
            })

        # 4.6.4 — Vehicle speed interlock
        has_speed = any(
            "speed" in (inp.get("input_name","") + inp.get("signal_name","")).lower()
            for inp in schema.get("inputs", [])
        )
        if has_speed:
            reqs.append({
                "title":   "The system shall accept vehicle communications (Wheel-Based Vehicle Speed).",
                "section": "4.6.4",
                "paragraph": (
                    "The system accepts Wheel-Based Vehicle Speed via J1939 PGN 65265, SPN 84.\n\n"
                    "Unsafe Bus Speed Threshold Active: Vehicle Speed > Drive_Shaft_Jitter\n"
                    "Unsafe Bus Speed Threshold Inactive: Vehicle Speed ≤ Drive_Shaft_Jitter\n\n"
                    "When the vehicle is moving above Drive_Shaft_Jitter and the entrance door is open, "
                    "the BCM generates an audible alarm via EGC."
                ),
            })

        return reqs


# ─────────────────────────────────────────────────────────────────────────────
# OLLAMA
# ─────────────────────────────────────────────────────────────────────────────

def ollama_generate(model: str, system: str, prompt: str) -> str:
    payload = {
        "model":   model,
        "system":  system,
        "prompt":  prompt,
        "stream":  False,
        "options": {"temperature": 0.1, "num_ctx": 32768, "num_predict": 8192},
    }
    try:
        r = requests.post(f"{OLLAMA_BASE_URL}/api/generate",
                          json=payload, timeout=REQUEST_TIMEOUT)
        r.raise_for_status()
    except requests.exceptions.ConnectionError:
        print("[ERROR] Cannot connect to Ollama. Run: ollama serve")
        sys.exit(1)
    return r.json().get("response","")

def parse_json_from_response(text: str):
    cleaned = re.sub(r"```(?:json)?","",text).strip().rstrip("`").strip()
    try: return json.loads(cleaned)
    except json.JSONDecodeError: pass
    m = re.search(r"(\{[\s\S]*\}|\[[\s\S]*\])", cleaned)
    if m:
        try: return json.loads(m.group(0))
        except json.JSONDecodeError: pass
    return None


# ─────────────────────────────────────────────────────────────────────────────
# SYSTEM PROMPT
# ─────────────────────────────────────────────────────────────────────────────

SYSTEM_PROMPT = """You are a senior automotive validation engineer writing EST (Electrical System Test)
procedures for Navistar bus vehicles. You think like an engineer — not a template filler.

CORE PRINCIPLE — OUTPUT IS NOT INPUT ECHO:
The "output" field describes what the SYSTEM DOES as a result of the technician's action.
  WRONG:  Input="Set Park Brake"   Output="Park brake is set"        ← echoes the input
  RIGHT:  Input="Set Park Brake"   Output="Bus entrance doors open"  ← system response

MEASUREMENT PHILOSOPHY:
  - Voltage measurement is written ONLY when BCM actively changes a pin state (doors open or close).
  - "Remain", "unlatched", "air dump" steps → NO voltage.
  - DO NOT add voltage to any step — post-processing handles this automatically.

RULES:
1. One atomic action per step. Never combine "press switch AND turn key" in one step.
2. Output = system response. Never echo the input condition.
3. Return ONLY valid JSON. No markdown, no explanation."""


# ─────────────────────────────────────────────────────────────────────────────
# THRESHOLD RESOLVER  (v8 FIX 3)
# ─────────────────────────────────────────────────────────────────────────────


# ─────────────────────────────────────────────────────────────────────────────
# THRESHOLD RESOLVER — v9: delegates to ParameterGrounder
# ─────────────────────────────────────────────────────────────────────────────

def _resolve_threshold(schema: dict, param_name: str) -> str:
    """v9 — uses ParameterGrounder for consistent resolution."""
    for param in schema.get("timers_and_thresholds", []):
        if param_name.lower() not in param.get("parameter_name", "").lower():
            continue
        resolved = ParameterGrounder.resolve(param)
        if " to " in resolved:
            return resolved.split(" to ")[0].strip()
        return resolved
    return param_name


def generate_normal_steps(schema: dict, model: str, plan: TestPlan) -> list:
    # v9: ground all params before LLM sees them
    schema = ParameterGrounder.ground_schema(schema)

    optimizer      = CoverageOptimizer()
    intent_text    = optimizer.to_prompt_text(plan.intents)
    speed_val      = _resolve_threshold(schema, "DriveShaftJitter")

    # v9: deduplicated condition set from arbitration blocks
    condition_text = ConditionSetBuilder.to_text(ConditionSetBuilder.build(schema))

    # v9: strip input-echo from output list
    raw_outputs = [
        {"name": o.get("output_name"), "active": o.get("active_behavior",""),
         "inactive": o.get("inactive_behavior","")}
        for o in schema.get("outputs",[]) if o.get("output_name")
        and classify_output_layer(o.get("active_behavior","")) != OutputLayer.ELECTRICAL
    ]
    outputs_physical = ArbitrationGuard.clean_outputs(schema, raw_outputs)

    # outputs_physical built above via ArbitrationGuard

    prompt = f"""Generate normal verification test steps for this automotive feature.

FEATURE: {schema.get("feature_name","")}
DESCRIPTION: {schema.get("feature_description","")}

VALIDATION COVERAGE REQUIRED (deduplicated, prioritized):
{intent_text}

ARBITRATION CONDITIONS (from ESI — do NOT echo as outputs):
{condition_text}

PHYSICAL OUTPUTS (what technician observes):
{json.dumps(outputs_physical, indent=2)}

PROGRAMMABLE PARAMETERS:
{json.dumps(schema.get("timers_and_thresholds",[]), indent=2)}

═══════════════════════════════════════
STEP GENERATION RULES
═══════════════════════════════════════

OUTPUT RULES:
  WRONG outputs (never do this):
    ✗ "Park brake is released"    ← echoes input
    ✗ "Key is in ON position"     ← echoes input
    ✗ "Switch pressed"            ← echoes action
  CORRECT outputs:
    ✓ "Bus entrance doors open"
    ✓ "Bus entrance doors remain closed"
    ✓ "Bus entrance doors are unlatched and can be opened by hand"
    ✓ "Perform this step, no measurement required."

SWITCH NAMING:
  Regular press: "Press the bus entrance door switch to open/close the doors"
  Air Dump only: "Hold Air Dump Switch (Exterior Door Entry Release Switch) in clockwise position (See 5.2 for location)"

KEY STATE FORMAT (bold prefix on its own line):
  "**Key is in the OFF position**"
  "**Key is in ACC position**"
  "**Key is in ON position (not running)**"
  "**Key is in ON position (running)**"

SPEED INTERLOCK input MUST be exactly:
  "Release Park Brake\\nDrive vehicle > {speed_val}\\nPress the bus entrance door switch to open the doors"
  Output: "Bus entrance doors remain closed"

DO NOT add voltage measurements — post-processing handles this.

TARGET: exactly 25 steps in this sequence:
 1.  Setup — confirm doors open, air pressure > 80 PSI
 2.  Key OFF + Park Brake set → press open → doors remain closed
 3.  Key ACC + Park Brake set → press open → doors remain closed
 4.  Key ON (not running) + Park Brake set → press open → doors open
 5.  Press close → doors close
 6.  Park Brake released → press open → doors remain closed  [Park Brake released = interlock active]
 7.  Park Brake set → press open → doors open
 8.  Press close → doors close
 9.  Key ON (running) + Park Brake set → press open → doors open
10.  Press close → doors close
11.  Park Brake released → press open → doors remain closed  [Park Brake released = interlock active]
12.  Park Brake set → press open → doors open
13.  Press close → doors close
14.  Press open → doors open
15.  Release PB + drive > {speed_val} → press open → doors remain closed
16.  Key OFF + Park Brake set → Air Dump → doors unlatched
17.  Key ON (not running) + Park Brake set → press close → doors close
18.  Key ACC + Park Brake set → Air Dump → doors unlatched
19.  Key ON (not running) + Park Brake set → press close → doors close
20.  Key ON (not running) + Park Brake set → Air Dump → doors unlatched
21.  Key ON (not running) + Park Brake set → press close → doors close
22.  Key ON (running) + Park Brake set → Air Dump → doors unlatched
23.  Key ON (running) + Park Brake set → press close → doors close
24.  Key OFF exterior door knob press → BCM wakes up, door opens electronically
25.  Key OFF → end of test → "Perform this step, no measurement required."

Return ONLY this JSON:
{{
  "normal_steps": [
    {{
      "step": 1,
      "input": "**Key is in the OFF position**\\nPhysical action here",
      "output": "Observable system response — never echo the input",
      "notes": ""
    }}
  ]
}}"""

    print("  [LLM] Generating normal verification steps...")
    t0  = time.time()
    raw = ollama_generate(model, SYSTEM_PROMPT, prompt)
    print(f"  [LLM] Done in {time.time()-t0:.1f}s")
    parsed = parse_json_from_response(raw)
    if parsed and "normal_steps" in parsed:
        return _deduplicate_steps(parsed["normal_steps"])
    return []

def _deduplicate_steps(steps: list) -> list:
    # FIX S (v18): Fingerprint uses 80+60 chars (was 60+40) to reduce false-positive
    # deduplication of steps that differ only in their later tokens.  Cap raised to 30
    # (was 25) so that a 23-step reference sequence is never truncated.
    seen:    set[str] = set()
    deduped: list[dict] = []
    for step in steps:
        fp = (step.get("input","")[:80] + "|" + step.get("output","")[:60]).lower()
        if fp in seen:
            print(f"  [DEDUP] Removed step {step.get('step','?')}")
            continue
        seen.add(fp)
        deduped.append(step)
    if len(deduped) > 30:
        print(f"  [DEDUP] {len(deduped)} steps → trimming to 30")
        deduped = deduped[:30]
    # v9 FIX 5: renumber inside chain_steps, not here
    return chain_steps(deduped)


# ─────────────────────────────────────────────────────────────────────────────
# DOCX HELPERS
# ─────────────────────────────────────────────────────────────────────────────


# --- FIX 2: Post-Air-Dump output correction ---

def fix_post_airdump_outputs(steps):
    """After Air Dump step doors are unlatched. Next close step -> doors close."""
    just_airdump = False
    for s in steps:
        if s.get("context_header"):
            continue
        out = (s.get("output") or "").lower()
        inp = (s.get("input")  or "").lower()
        if "unlatched" in out:
            just_airdump = True
            continue
        # Broad pattern: any close-switch action following an Air Dump step
        _close_inp = ("press the bus entrance door switch to close" in inp or
                      "entrance door switch" in inp and "close" in inp or
                      re.search(r"press.*door.*switch.*close|close.*door.*switch", inp) is not None)
        if just_airdump and _close_inp:
            # After Air Dump the doors were unlatched — next close press closes them
            if "remain closed" in out or out == "":
                s["output"] = "Bus entrance doors close"
            just_airdump = False
            continue
        just_airdump = False
    return steps


# --- FIX 3: Speed step rewrite ---

def fix_speed_steps(steps, schema):
    """
    FIX B (critical) — Post-process ALL steps after LLM generation.
    Replaces every raw parameter name token from timers_and_thresholds
    with its resolved display value. Runs AFTER LLM output so the model
    cannot escape resolution by ignoring the pre-injected prompt value.
    Handles DriveShaftJitter, Door_Unlatch_Command_Time, and any future params.
    """
    # Build name → resolved_display map for every param in schema
    param_map: dict = {}
    for param in schema.get("timers_and_thresholds", []):
        pname = (param.get("parameter_name") or "").strip()
        if not pname:
            continue
        resolved = param.get("_resolved_display") or ParameterGrounder.resolve(param)
        # Map all common variants: original, underscore, space, CamelCase-collapsed
        camel = re.sub(r"[_ ]+", "", pname)   # DriveShaftJitter from Drive_Shaft_Jitter
        for variant in (pname, pname.replace(" ", "_"), pname.replace("_", " "), camel):
            param_map[variant] = resolved

    for s in steps:
        if s.get("context_header"):
            continue
        for field_name in ("input", "output", "notes"):
            text = s.get(field_name) or ""
            for pname, resolved in param_map.items():
                # Case-insensitive check before substituting — avoids missed matches
                # when model uses DriveShaftJitter vs Drive_Shaft_Jitter vs drive shaft jitter
                if re.search(re.escape(pname), text, flags=re.IGNORECASE):
                    text = re.sub(re.escape(pname), resolved, text, flags=re.IGNORECASE)
            s[field_name] = text
    return steps



# --- Traceability rendering ---

def render_trace_note(cell, step: dict) -> None:
    """Append a faint italic source note to Notes cell if _trace present."""
    trace = step.get("_trace")
    if not trace:
        return
    src  = trace.get("source_section", "?")
    conf = trace.get("confidence", "?")
    method = trace.get("extraction_method", "llm")
    note = f"[src:{src} | conf:{conf} | via:{method}]"
    p = cell.add_paragraph()
    run = p.add_run(note)
    run.font.size = Pt(7)
    run.font.italic = True
    run.font.color.rgb = RGBColor(0x99, 0x99, 0x99)

def set_cell_bg(cell, hex_color: str):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  hex_color)
    tcPr.append(shd)

def bold_cell(cell, text: str, font_size: int = 10, bg_color: str = None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.bold      = True
    run.font.size = Pt(font_size)
    if bg_color: set_cell_bg(cell, bg_color)

def add_heading(doc: Document, text: str, level: int):
    h = doc.add_heading(text, level=level)
    h.style.font.color.rgb = RGBColor(0, 0, 0)
    return h

def _add_line_break(paragraph):
    run = paragraph.add_run()
    br  = OxmlElement("w:br")
    run._r.append(br)

def add_step_table(doc: Document, steps: list):
    if not steps:
        doc.add_paragraph("No steps generated.")
        return
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    hdr_row = table.rows[0]
    for i, hdr in enumerate(["Step #","Input","Output","Pass / Fail"]):
        bold_cell(hdr_row.cells[i], hdr, bg_color="D9D9D9")
    widths = [Cm(1.5), Cm(8.0), Cm(6.5), Cm(2.0)]
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = widths[i]
    for step in steps:
        # v9: context header row — shaded sub-header, no step number
        if step.get("context_header"):
            ctx_row = table.add_row()
            ctx_cell = ctx_row.cells[0]
            ctx_cell.merge(ctx_row.cells[3])
            bold_cell(ctx_cell, step["input"], bg_color="EBF3FB")
            continue
        row = table.add_row()
        row.cells[0].text = str(step.get("step",""))
        row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        row.cells[1].text = ""
        p = row.cells[1].paragraphs[0]
        for j, line in enumerate(step.get("input","").split("\n")):
            if j > 0: _add_line_break(p)
            clean = line.replace("**","")
            run   = p.add_run(clean)
            run.bold      = any(kw in line.upper() for kw in
                                ["KEY IS IN","KEY IN","KEY OFF","KEY ON","**KEY"])
            run.font.size = Pt(9)
        row.cells[2].text = ""
        p2 = row.cells[2].paragraphs[0]
        for j, line in enumerate(step.get("output","").split("\n")):
            if j > 0: _add_line_break(p2)
            run           = p2.add_run(line)
            run.font.size = Pt(9)
        row.cells[3].text = ""
    doc.add_paragraph("")
def add_check_table(doc: Document, steps: list):
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    hdr_row = table.rows[0]
    for i, hdr in enumerate(["Step","Step instruction","Check (yes/no)"]):
        bold_cell(hdr_row.cells[i], hdr, bg_color="D9D9D9")
    for i, step in enumerate(steps, 1):
        row = table.add_row()
        row.cells[0].text = str(i)
        row.cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        row.cells[1].text = str(step) if isinstance(step, str) else str(step[0])
        row.cells[2].text = ""
    doc.add_paragraph("")
def add_equipment_table(doc: Document, equipment: list):
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    hdr_row = table.rows[0]
    for i, h in enumerate(["Equipment / Model #","Serial Number",
                            "Last Calibrate Date","Next Calibrate Date"]):
        bold_cell(hdr_row.cells[i], h, bg_color="D9D9D9")
    default_eq = [
        ("CANalyzer 10.0 or greater","","Not applicable","Not applicable"),
        ("Vector VN1630 CAN/LIN interface","","Not applicable","Not applicable"),
        ("USBLINK2 Serial Data Interface or Equivalent","","Not applicable","Not applicable"),
        ("Diamond Logic Builder (DLB)","","Not applicable","Not applicable"),
        ("Personal PC","","Not applicable","Not applicable"),
    ]
    # Use default equipment if schema equipment is missing or all entries are empty
    schema_eq = equipment or []
    has_real_eq = any(
        (isinstance(e, dict) and e.get("tool_name")) or
        (isinstance(e, (list, tuple)) and e and e[0])
        for e in schema_eq
    )
    items_to_render = schema_eq if has_real_eq else default_eq
    for item in items_to_render:
        row = table.add_row()
        if isinstance(item, (list, tuple)):
            for j, val in enumerate(item[:4]): row.cells[j].text = str(val)
        elif isinstance(item, dict):
            row.cells[0].text = item.get("tool_name","")
            row.cells[1].text = ""
            row.cells[2].text = "Not applicable"
            row.cells[3].text = "Not applicable"
    doc.add_paragraph("")
def add_platform_table(doc: Document):
    table = doc.add_table(rows=5, cols=6)
    table.style = "Table Grid"
    hdr_row = table.rows[0]
    for i, h in enumerate(["Test platform","Test type","",
                            "Vehicle prep estimate (hrs.)",
                            "Vehicle test estimate (hrs.)","Report (hrs.)"]):
        bold_cell(hdr_row.cells[i], h, bg_color="D9D9D9")
    for i, rd in enumerate([
        ("Component","Component","","","",""),
        ("Bench","Software in loop","","","",""),
        ("Bench","Hardware in loop","","","",""),
        ("Vehicle","Vehicle in loop","X","2","6","2"),
    ], 1):
        for j, val in enumerate(rd):
            table.rows[i].cells[j].text = val
            if j == 2:
                table.rows[i].cells[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("")
def add_cover_table(doc: Document, schema: dict):
    table = doc.add_table(rows=2, cols=4)
    table.style = "Table Grid"
    hdr_row = table.rows[0]
    for i, h in enumerate(["Test Document","Implementation Document",
                            "Version/Date to EES","Engine / Platform"]):
        bold_cell(hdr_row.cells[i], h, bg_color="D9D9D9")
    doc_id = (schema.get("document_id") or "").strip()
    if not doc_id or doc_id in ("null","None"):
        doc_id = schema.get("_source_filename", "EES-SE-I-XXXX-XX")
    test_doc_id = doc_id.replace("-I-","-T-") if "-I-" in doc_id else doc_id + "-T"
    ver         = schema.get("document_version","1.0")
    test_doc_id = doc_id.replace("-I-","-T-") if "-I-" in doc_id else doc_id + "-T"
    data_row = table.rows[1]
    data_row.cells[0].text = test_doc_id
    data_row.cells[1].text = doc_id
    data_row.cells[2].text = f"{ver}/ {time.strftime('%d-%b-%y')}"
    data_row.cells[3].text = "Horizon CE Bus\nE79"
    doc.add_paragraph("")
def render_section_46(doc: Document, reqs: list):
    for req in reqs:
        sec   = req.get("section","4.6.X")
        title = req.get("title","")
        add_heading(doc, f"{sec} {title}", 3)

        if "definition_table" in req:
            tbl = doc.add_table(rows=1, cols=2)
            tbl.style = "Table Grid"
            hdr = tbl.rows[0]
            bold_cell(hdr.cells[0], "Condition", bg_color="D9D9D9")
            bold_cell(hdr.cells[1], "When",      bg_color="D9D9D9")
            for rd in req["definition_table"]:
                row = tbl.add_row()
                row.cells[0].text = rd.get("condition","")
                row.cells[1].text = rd.get("when","")
            doc.add_paragraph("")

        if "vehicle_state_table" in req:
            tbl = doc.add_table(rows=1, cols=5)
            tbl.style = "Table Grid"
            hdr = tbl.rows[0]
            for i, h in enumerate(["IGN","ACC","STR","RPM","Vehicle State"]):
                bold_cell(hdr.cells[i], h, bg_color="D9D9D9")
            for vr in req["vehicle_state_table"]:
                row = tbl.add_row()
                for i, k in enumerate(["IGN","ACC","STR","RPM","State"]):
                    row.cells[i].text = vr.get(k,"")
            doc.add_paragraph("")

        if "paragraph" in req:
            doc.add_paragraph(req["paragraph"])
def _resolve_diagram(diagrams_dir: str, name: str) -> Optional[str]:
    """
    Look up a diagram image by name stem (e.g. 'diagram_1_page4') inside
    diagrams_dir. Accepts .png, .jpg, .jpeg, .bmp, .gif, .tiff.
    Returns the full path string if found, otherwise None.
    """
    if not diagrams_dir:
        return None
    folder = Path(diagrams_dir)
    if not folder.is_dir():
        print(f"  [DIAGRAMS] Folder not found: {diagrams_dir}")
        return None
    for ext in (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff", ".tif"):
        candidate = folder / (name + ext)
        if candidate.exists():
            return str(candidate)
    # Case-insensitive fallback
    lower_name = name.lower()
    for f in folder.iterdir():
        if f.stem.lower() == lower_name and f.suffix.lower() in \
                (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff", ".tif"):
            return str(f)
    print(f"  [DIAGRAMS] Image not found for '{name}' in {diagrams_dir}")
    return None


def _insert_diagram(doc: Document, diagrams_dir: str, name: str):
    """Insert a diagram image into the document at the current position.
    Image is scaled to fit within the page width (max 6 inches wide)."""
    path = _resolve_diagram(diagrams_dir, name)
    if path:
        try:
            doc.add_picture(path, width=Inches(6.0))
            last_para = doc.paragraphs[-1]
            last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            print(f"  [DIAGRAMS] Inserted {name} from {path}")
        except Exception as e:
            print(f"  [DIAGRAMS] Failed to insert {name}: {e}")
    else:
        print(f"  [DIAGRAMS] Skipping {name} — image not found.")


def _insert_toc(doc: Document):
    r"""Insert a Word TOC field { TOC \o "1-3" \h \z \u } using raw XML.
    w:dirty="1" on the begin fldChar tells Word/LibreOffice to recalculate
    the field automatically when the document is opened — no manual right-click needed.

    Critical: instrText must use a raw string (r'...') so Python does not
    double-escape the backslashes.  ' TOC \\o ...' is WRONG — Word sees \\o
    and treats it as an unknown switch.  r' TOC \o ...' is correct — Word sees \o.
    """
    # ── "Table of Contents" heading ───────────────────────────────────────────
    toc_heading = doc.add_paragraph()
    toc_heading.style = doc.styles["Heading 1"]
    toc_heading.clear()
    run = toc_heading.add_run("Table of Contents")
    run.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    # ── TOC field paragraph ───────────────────────────────────────────────────
    para  = doc.add_paragraph()
    p_xml = para._p

    # <w:r><w:fldChar w:fldCharType="begin" w:dirty="1"/></w:r>
    r_begin  = OxmlElement("w:r")
    fc_begin = OxmlElement("w:fldChar")
    fc_begin.set(qn("w:fldCharType"), "begin")
    fc_begin.set(qn("w:dirty"),       "1")       # ← forces auto-recalc on open
    r_begin.append(fc_begin)
    p_xml.append(r_begin)

    # <w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r>
    # MUST be a raw string so single backslashes reach the XML file unchanged.
    r_instr = OxmlElement("w:r")
    instr   = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r' TOC \o "1-3" \h \z \u '    # ← raw string: \o not \\o
    r_instr.append(instr)
    p_xml.append(r_instr)

    # <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    r_sep  = OxmlElement("w:r")
    fc_sep = OxmlElement("w:fldChar")
    fc_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fc_sep)
    p_xml.append(r_sep)

    # Placeholder text shown before Word refreshes the field
    r_ph = OxmlElement("w:r")
    rpr  = OxmlElement("w:rPr")
    rpr.append(OxmlElement("w:noProof"))
    r_ph.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = "[Table of Contents will populate automatically when the document is opened in Word]"
    r_ph.append(t)
    p_xml.append(r_ph)

    # <w:r><w:fldChar w:fldCharType="end"/></w:r>
    r_end  = OxmlElement("w:r")
    fc_end = OxmlElement("w:fldChar")
    fc_end.set(qn("w:fldCharType"), "end")
    r_end.append(fc_end)
    p_xml.append(r_end)


def build_est_document(schema: dict, normal_steps: list, fault_steps: list,
                        timing_steps: list, reqs_46: list, output_path: str,
                        diagrams_dir: str = None):
    doc = Document()

    # Tell Word to refresh ALL fields (including the TOC) on open.
    # Without <w:updateFields w:val="1"/> in settings.xml, even a correctly
    # formed TOC field only shows its placeholder text instead of entries.
    _uf = OxmlElement("w:updateFields")
    _uf.set(qn("w:val"), "1")
    doc.settings.element.insert(0, _uf)

    section = doc.sections[0]
    section.top_margin    = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin   = Inches(1)
    section.right_margin  = Inches(1)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(schema.get("feature_name","Feature Name"))
    run.bold = True; run.font.size = Pt(16)

    doc_id = (schema.get("document_id") or "").strip()
    if not doc_id or doc_id in ("null", "None"):
        doc_id = schema.get("_source_filename", "EES-SE-I-XXXX-XX")
    test_doc_id = doc_id.replace("-I-", "-T-") if "-I-" in doc_id else (
        doc_id.replace("-SE-I-", "-SE-T-") if "-SE-I-" in doc_id else doc_id + "-T"
    )
    test_doc_id = doc_id.replace("-I-","-T-") if "-I-" in doc_id else doc_id
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(test_doc_id); r.bold = True
    p2 = doc.add_paragraph(f"Version {schema.get('document_version','1.0')}")
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("")
    add_cover_table(doc, schema)
    doc.add_page_break()

    # FIX O (v18): Table of Contents — Word field auto-populates on open
    _insert_toc(doc)
    doc.add_page_break()

    add_heading(doc, "1 Purpose", 1)
    doc.add_paragraph(
        f"The purpose of this document is to clearly define the testing to verify the specific "
        f"aspects of {schema.get('feature_name','this feature')} of a vehicle electrical system. "
        f"These tests shall include the required system inputs (stimuli) and the corresponding "
        f"acceptable system outputs. Also defined will be the data to be recorded during "
        f"verification and the environment in which the testing must take place.\n\n"
        f"This test is to be performed on a test vehicle with production intent hardware and software.\n\n"
        f"The tester shall record any variations from the production intent components used in the "
        f"test vehicle (OKTT) and document them in the test report. Any OKTT deviation must be "
        f"reviewed and approved prior to the start of testing.\n\n"
        f"Upon completion of the testing, all data used to make pass/fail decisions must be attached "
        f"to the test report. The tester is responsible for ensuring that all required data logs, "
        f"measurements, and photographs are collected and retained as evidence of compliance."
    )

    add_heading(doc, "2 Feature Codes", 1)
    add_heading(doc, "2.1 Software Feature Codes", 2)
    sw_codes = schema.get("software_and_sales_codes", [])
    # FIX (v16): Separate software codes from sales/pseudo codes by type field.
    # Old code emitted everything together with no type filtering.
    sw_only  = [c for c in sw_codes if (c.get("code_type","") or "").lower()
                not in ("sales","sales feature","pseudo cdms","pseudo")]
    sales_only = [c for c in sw_codes if (c.get("code_type","") or "").lower()
                  in ("sales","sales feature","047dyl","sales feature code")]
    pseudo_only = [c for c in sw_codes if (c.get("code_type","") or "").lower()
                   in ("pseudo cdms","pseudo","cdms")]
    if sw_only:
        for code in sw_only:
            val  = code.get("code_value") or code.get("code_type","")
            desc = code.get("description","")
            doc.add_paragraph(f"{val}{' — ' + desc if desc else ''}")
    else:
        doc.add_paragraph("Refer to MMI and PTM for software feature code availability.")
    add_heading(doc, "2.2 Sales Feature Codes", 2)
    if sales_only:
        for code in sales_only:
            val  = code.get("code_value") or code.get("code_type","")
            desc = code.get("description","")
            doc.add_paragraph(f"{val}{' — ' + desc if desc else ''}")
    else:
        doc.add_paragraph("Refer to MMI and PTM for availability.")
    add_heading(doc, "2.3 Pseudo CDMS", 2)
    if pseudo_only:
        for code in pseudo_only:
            doc.add_paragraph(code.get("notes") or code.get("description",""))
    else:
        # FIX P (v18): Emit a standardised placeholder instead of silently rendering nothing.
        # Pseudo CDMS codes live in an external program database, not in the ESI document itself.
        has_notes = any(code.get("notes") for code in sw_codes)
        if has_notes:
            for code in sw_codes:
                if code.get("notes"):
                    doc.add_paragraph(code.get("notes"))
        else:
            doc.add_paragraph(
                "Refer to the CDMS system for Pseudo CDMS codes applicable to this feature. "
                "These codes are not embedded in the ESI document and must be retrieved from "
                "the program database."
            )

    add_heading(doc, "3 Description", 1)
    add_heading(doc, "3.1 Logical description", 2)
    doc.add_paragraph(schema.get("feature_description",""))
    _insert_diagram(doc, diagrams_dir, "diagram_1_page4")
    add_heading(doc, "3.2 Functional description", 2)
    # FIX Q (v18): Read dedicated functional_description field extracted from ESI section 1.2.
    # Falls back to feature_description + rationale when the dedicated field is absent
    # (preserves backward compatibility with JSON produced by older Extraction versions).
    func_desc_dedicated = schema.get("functional_description","")
    func_desc = func_desc_dedicated if func_desc_dedicated else schema.get("feature_description","")
    rationale  = schema.get("feature_rationale") or schema.get("architecture_notes","")
    doc.add_paragraph(func_desc)
    if rationale:
        doc.add_paragraph(rationale)
    add_heading(doc, "3.3 Physical description", 2)
    # FIX R (v18): Write schema["physical_description"] prose (extracted from ESI sections
    # 1.1 and 4.1) BEFORE the component list and diagram image.  This preserves connector,
    # pin, and wiring-harness context that was previously discarded.
    phys_desc_prose = schema.get("physical_description", "")
    if phys_desc_prose:
        doc.add_paragraph(phys_desc_prose)
    # FIX (v16): Emit full sensor/actuator-level component list from system_modules.
    modules = schema.get("system_modules", [])
    if modules:
        component_lines = []
        for m in modules:
            name = m.get("module_name","")
            if not name:
                continue
            parts = [name]
            role = m.get("role") or m.get("description","")
            if role:
                parts.append(f"({role})")
            component_lines.append(" ".join(parts))
        if component_lines:
            doc.add_paragraph(
                "The implementation consists of the following physical components:\n"
                + "\n".join(f"  • {c}" for c in component_lines)
            )
        else:
            doc.add_paragraph("Physical components: refer to vehicle wiring diagram.")
    else:
        doc.add_paragraph("Physical components: refer to vehicle wiring diagram.")
    add_heading(doc, "3.3.1 Physical design description", 3)
    _insert_diagram(doc, diagrams_dir, "diagram_2_page9")
    add_heading(doc, "3.4 State diagram", 2)

    # Fixed mapping for the 3 state-diagram sub-headings.
    # Key   = arbitration block_id (from JSON, uppercased)
    # Value = (diagram_image_stem, heading_label, sub_heading_title)
    #   heading_label  : the "DIA_XX — Diagram from page YY" part shown in the heading
    #   sub_heading_title : the descriptive title shown on the next line / after the dash
    _ARB_DIAGRAM_MAP = {
        "A": (
            "diagram_3_page11",
            "Arbitration DIA_03 — Diagram from page 11",
            "A - Door Open/Close Request Arbitration State Diagram",
        ),
        "B": (
            "diagram_4_page14",
            "Arbitration DIA_04 — Diagram from page 14",
            "B - BCM - Door Latch Relay Arbitration State Diagram",
        ),
        "C": (
            "diagram_5_page15",
            "Arbitration DIA_05 — Diagram from page 15",
            "C - Door Open/Close Command Arbitration State Diagram",
        ),
    }

    # Only emit the 3 known arbitration blocks (A, B, C) in fixed order.
    for bid_key in ("A", "B", "C"):
        diag_name, heading_text, sub_title = _ARB_DIAGRAM_MAP[bid_key]

        # Sub-heading: e.g. "Arbitration DIA_03 — Diagram from page 11"
        add_heading(doc, heading_text, 3)
        # Descriptive label line: e.g. "A - Door Open/Close Request Arbitration State Diagram"
        doc.add_paragraph(sub_title)

        # Insert diagram image
        _insert_diagram(doc, diagrams_dir, diag_name)

        # FIX (v17): Render state descriptions from arbitration_blocks after each diagram.
        # The reference document includes a state description paragraph for every state
        # in each arbitration block. Without this, technicians cannot trace which physical
        # conditions correspond to each state box in the diagram.
        matching_block = None
        for blk in schema.get("arbitration_blocks", []):
            bid  = str(blk.get("block_id") or "").strip().upper()
            bname = str(blk.get("block_name") or "").strip().upper()
            # Match blocks labelled A/B/C or ARBITRATION_BLOCK_A etc.
            if bid_key == bid or bid_key == bid[-1:] or bid_key in bname:
                matching_block = blk
                break

        if matching_block:
            states = matching_block.get("states", [])
            if states:
                # Build a compact state description table
                tbl = doc.add_table(rows=1, cols=3)
                tbl.style = "Table Grid"
                hdr = tbl.rows[0]
                bold_cell(hdr.cells[0], "State ID",    bg_color="D9D9D9")
                bold_cell(hdr.cells[1], "State Name",  bg_color="D9D9D9")
                bold_cell(hdr.cells[2], "Description", bg_color="D9D9D9")
                for state in states:
                    sid   = str(state.get("state_id")   or state.get("stateid")   or "")
                    sname = str(state.get("state_name")  or state.get("statename")  or "")
                    sdesc = str(state.get("description") or "")
                    # Append output signal summary to description when description is thin
                    if not sdesc:
                        outs = state.get("outputs", [])
                        sdesc = "; ".join(
                            f"{o.get('signal','')}={o.get('value','')}"
                            for o in outs if o.get("signal")
                        )
                    row = tbl.add_row()
                    row.cells[0].text = sid
                    row.cells[1].text = sname
                    row.cells[2].text = sdesc
                doc.add_paragraph("")

    add_heading(doc, "4 Requirements Validation", 1)
    add_heading(doc, "4.1 Test item verification (to be filled out at time of test)", 2)
    doc.add_paragraph(
        "• Verify BCM Features are provided as described in Section 2 (use Diamond Logic Builder).\n"
        "• Document hardware and software configuration proposed/used for the test."
    )
    tiv = doc.add_table(rows=3, cols=3); tiv.style = "Table Grid"
    tiv_hdr = tiv.rows[0]
    for i, h in enumerate(["Component","Hardware Part/Serial number",
                            "Software Release/Calibration Number"]):
        bold_cell(tiv_hdr.cells[i], h, bg_color="D9D9D9")
    tiv.rows[1].cells[0].text = "VIN#"
    tiv.rows[1].cells[1].text = ""
    tiv.rows[1].cells[2].text = ""
    tiv.rows[2].cells[0].text = "BCM"
    tiv.rows[2].cells[1].text = ""
    tiv.rows[2].cells[2].text = ""
    doc.add_paragraph("")

    add_heading(doc, "4.2 Test Setup", 2)
    add_heading(doc, "4.2.1 Equipment information used to perform this test", 3)
    add_equipment_table(doc, schema.get("test_equipment",[]))
    add_heading(doc, "4.2.2 Test platform basis of estimate", 3)
    add_platform_table(doc)

    add_heading(doc, "4.3 Test data", 2)
    doc.add_paragraph(
        "a. Please fill out all tables from all steps in this test procedure.\n"
        "b. Document the setup by taking pictures.\n"
        "c. The test report shall contain a CANalyzer-compatible data log for the entire duration "
        "of the test, including two minutes prior to and following the end of test execution.\n"
        "d. The test report shall contain any voltage and/or current measurements requested by "
        "the test procedure or needed to make the final determination."
    )

    add_heading(doc, "4.4 Test conditions", 2)
    add_heading(doc, "4.4.1 Pre-test check", 3)
    add_check_table(doc, [
        "Vehicle is fault free and starts without assistance. Determine cause of all fault codes and repair. After repairs, repeat code check.",
        "Vehicle battery voltage exceeds 12.1 V with key in OFF position.",
        "Vehicle walk around safety check.",
        "Confirm all air tanks (if applicable) are charged to > 80 PSI.",
        "Record all J1939 CAN data communication using diagnostics software compatible with CANalyzer data log files (.blf).",
    ])

    add_heading(doc, "4.5 Test Procedure", 2)
    add_heading(doc, "4.5.1 Normal verification test", 3)
    if normal_steps:
        add_step_table(doc, normal_steps)
    else:
        doc.add_paragraph("[No normal steps generated — check LLM output]")

    if timing_steps:
        add_heading(doc, "4.5.1.1 Timing parameter validation", 3)
        doc.add_paragraph(
            "The following steps validate programmable timing parameters. "
            "A stopwatch or CANalyzer timestamp shall be used to verify timing."
        )
        add_step_table(doc, timing_steps)

    add_heading(doc, "4.5.2 Failure verification test", 3)
    if fault_steps:
        add_step_table(doc, fault_steps)
    else:
        doc.add_paragraph("[No fault steps generated — check LLM output]")

    add_heading(doc, "4.5.3 Post-test check", 3)
    add_check_table(doc, [
        "Ensure no active fault codes.",
        "Battery voltage above 12.1 V.",
    ])

    add_heading(doc, "4.6 General System Feature Requirements", 2)
    render_section_46(doc, reqs_46)

    add_heading(doc, "5 References", 1)
    add_heading(doc, "5.1 Graphs, tables, notes and comments", 2)
    doc.add_paragraph("N/A")
    add_heading(doc, "5.2 Human Machine Interface (HMI)", 2)
    doc.add_paragraph("Air Dump Switches — refer to vehicle wiring diagram.")
    add_heading(doc, "5.3 Programmable parameters, thresholds, and variables", 2)
    add_heading(doc, "5.3.1 Programmable", 3)
    # FIX (v16): Ensure DriveShaftJitter is always formally documented here.
    # The reference document defines this parameter with threshold behavior, alarm logic,
    # and calibration reference. Previously it was used in procedures but never documented,
    # creating a documentation inconsistency (parameter referenced but undefined).
    timers = schema.get("timers_and_thresholds", [])
    has_dsj = any(
        "driveshaftjitter" in (p.get("parameter_name","") or "").lower().replace("_","").replace(" ","")
        for p in timers
    )
    if not has_dsj:
        # Inject canonical DriveShaftJitter entry ahead of the rest
        timers = [{
            "parameter_name": "Drive_Shaft_Jitter",
            "type":           "Threshold",
            "units":          "MPH",
            "default_value":  "1.8",
            "value_range":    "0 - 5",
            "min_value":      "0",
            "max_value":      "5",
            "access_level":   "Fleet",
            "description": (
                "Vehicle speed threshold used as the Unsafe Bus Speed interlock. "
                "When Wheel-Based Vehicle Speed exceeds this value and the entrance door is open, "
                "the BCM generates an audible alarm via the EGC. "
                "Set in Diamond Logic Builder (DLB). "
                "Calibration reference: EES-SE-V-7034-00."
            ),
        }] + timers

    for param in timers:
        if not param.get("parameter_name"):
            continue
        pname = param["parameter_name"]
        default_val = str(param.get("default_value","") or "").strip()
        vrange      = str(param.get("value_range","") or param.get("valuerange","") or "").strip()
        display_default = (
            default_val if default_val and default_val not in ("null","None","")
            else (vrange if vrange and vrange not in ("null","None","") else "—")
        )
        doc.add_paragraph(pname, style="Heading 4")
        doc.add_paragraph(
            f"Type:         {param.get('type','Range')}\n"
            f"Units:        {param.get('units','')}\n"
            f"Value/Range:  {display_default}\n"
            f"Min:          {param.get('min_value','')}  "
            f"Max:          {param.get('max_value','')}\n"
            f"Access Level: {param.get('access_level','')}\n"
            f"Description:  {param.get('description','')}"
        )

    add_heading(doc, "5.4 Communication messages", 2)
    comm_msgs = schema.get("communication_messages", [])
    if comm_msgs:
        tbl = doc.add_table(rows=1, cols=5)
        tbl.style = "Table Grid"
        hdr = tbl.rows[0]
        for i, h in enumerate(["PGN Name", "SPN Name", "PGN", "SPN", "Direction"]):
            bold_cell(hdr.cells[i], h, bg_color="D9D9D9")
        for msg in comm_msgs:
            pgn_name = (msg.get("pgn_name") or msg.get("name") or msg.get("signal_name") or "")
            spn_name = (msg.get("spn_name") or msg.get("signal") or "")
            row = tbl.add_row()
            row.cells[0].text = pgn_name
            row.cells[1].text = spn_name
            row.cells[2].text = str(msg.get("pgn") or "")
            row.cells[3].text = str(msg.get("spn") or "")
            row.cells[4].text = str(msg.get("direction") or msg.get("message_direction") or "")
        doc.add_paragraph("")
    else:
        doc.add_paragraph("Refer to EES-SE-I-1003-13 Section 4.2 for J1939 communication messages.")
    add_heading(doc, "5.5 Supplier Documents", 2); doc.add_paragraph("N/A")
    add_heading(doc, "5.6 Government Regulations", 2)
    reg_refs = schema.get("regulatory_refs", [])
    if reg_refs:
        for ref in reg_refs:
            if ref.get("standard"):
                doc.add_paragraph(f"• {ref['standard']}: {ref.get('requirement_summary','')}")
    else:
        # Fallback: list the known government standards from ESI references section
        doc.add_paragraph(
            "The system shall comply with applicable regulations of the country/state of sale.\n"
            "Refer to Section 5 of EES-SE-I-1003-13 for full state-by-state regulatory requirements.\n\n"
            "Key standards reviewed:\n"
            "• FMVSS 101 — Controls, Telltales, and Indicators\n"
            "• FMVSS 108 — Lamps, Reflective Devices, and Associated Equipment\n"
            "• FMVSS 302 — Flammability of Interior Materials\n"
            "• CMVSS 101 — Location and Identification of Controls and Displays\n"
            "• CMVSS 108 — Lighting System and Retroreflective Devices\n"
            "• CMVSS 302 — Flammability of Interior Materials\n"
            "• ECE-48-06 — Installation of Lighting and Light-Signaling Devices\n"
            "• State/Provincial regulations: AK, AL, AP, AR, AZ, CO, CT, DE, FL, GA, IA, ID, "
            "IL, IN, KS, KY, LA, MA, MB, MD, ME, MI, MN, MO, MS, MT, NC, ND, NE, NH, NJ, NM, "
            "NV, NY, OH, OK, ON, OR, PA, SC, SD, TN, TX, VA, VT, WA, WI, WV, WY, Canada"
        )
    add_heading(doc, "5.7 Industry Standards", 2)
    # FIX T (v18): Loop over schema["industry_standards"] when present.
    # Falls back to static SAE list only when the field is absent or empty.
    industry_stds = schema.get("industry_standards", [])
    if industry_stds:
        for std in industry_stds:
            if isinstance(std, dict):
                label = std.get("standard") or std.get("name","")
                desc  = std.get("description") or std.get("requirement_summary","")
                doc.add_paragraph(f"• {label}{': ' + desc if desc else ''}")
            else:
                doc.add_paragraph(f"• {std}")
    else:
        doc.add_paragraph(
            "• SAE J1939-71 Ground Vehicle Standards\n"
            "• SAE J1939-73 Applications Layer — Diagnostics"
        )
    add_heading(doc, "5.8 Navistar Documents", 2)
    doc.add_paragraph(
        "• EEARCH-14 CA2.x Proprietary SPN Assignments\n"
        "• EEARCH-17 CA2.x Message Routing Table\n"
        "• EES-SE-V-7034-00 Programmable Parameters"
    )
    add_heading(doc, "5.9 Acronyms", 2)
    doc.add_paragraph("BCM — Body Control Module")
    add_heading(doc, "5.10 Definitions", 2); doc.add_paragraph("N/A")

    add_heading(doc, "6 Revision History", 1)
    rev = doc.add_table(rows=2, cols=4); rev.style = "Table Grid"
    rev_hdr = rev.rows[0]
    for i, h in enumerate(["Date","Revised By","Description","Version"]):
        bold_cell(rev_hdr.cells[i], h, bg_color="D9D9D9")
    rev_data = rev.rows[1]
    rev_data.cells[0].text = time.strftime("%d-%b-%Y")
    rev_data.cells[1].text = ""
    rev_data.cells[2].text = "Auto-generated from ESI Behavioral JSON — v12.1"
    rev_data.cells[3].text = schema.get("document_version","1.0")

    doc.save(output_path)
    print(f"\n[SAVED] EST document: {output_path}")


# ─────────────────────────────────────────────────────────────────────────────
# MAIN PIPELINE
# ─────────────────────────────────────────────────────────────────────────────


# ---------------------------------------------------------------------------
# DIAGRAM CROSS CHECKER -- CHANGE 3
# ---------------------------------------------------------------------------

class DiagramCrossChecker:
    def check(self, schema: dict) -> list:
        warnings = []
        diagrams = schema.get("state_diagrams", [])
        arb_blocks = schema.get("arbitration_blocks", [])
        if not diagrams:
            print("  [DIAGRAM] No state_diagrams -- VLM not run or --no-images used.")
            return warnings
        arb_map = {}
        for block in arb_blocks:
            bid = (block.get("block_id") or "").strip().upper()
            bname = (block.get("block_name") or "").strip()
            count = len(block.get("states", []))
            if bid:   arb_map[bid] = count
            if bname: arb_map[bname.upper()] = count
        print(f"  [DIAGRAM] {len(diagrams)} diagram(s) vs {len(arb_blocks)} arb block(s)")
        for diag in diagrams:
            did = diag.get("diagram_id", "?")
            dtitle = (diag.get("diagram_title") or "").strip().upper()
            vlm_count = len(diag.get("states", []))
            if vlm_count == 0:
                print(f"  [DIAGRAM] {did}: 0 states -- not a state diagram or VLM skipped.")
                continue
            matched_key = matched_count = None
            for arb_key, arb_count in arb_map.items():
                if arb_key in dtitle or any(
                    w in dtitle for w in arb_key.split() if len(w) > 3
                ):
                    matched_key, matched_count = arb_key, arb_count
                    break
            if matched_key is None:
                print(f"  [DIAGRAM] {did}: no arb block match for '{diag.get('diagram_title','?')}'")
                continue
            diff = abs(vlm_count - matched_count)
            if diff > 1:
                msg = (
                    f"DIAGRAM-WARN {did} vs '{matched_key}': "
                    f"VLM={vlm_count} LLM={matched_count} diff={diff} -- manual review needed"
                )
                print(f"  [!!] {msg}")
                warnings.append(msg)
            else:
                print(f"  [DIAGRAM] {did} ok: VLM={vlm_count} LLM={matched_count} diff={diff}")
        if not warnings:
            print("  [DIAGRAM] All cross-checks passed.")
        return warnings


def run_generation(json_path: str, output_path: str, model: str = DEFAULT_MODEL,
                   diagrams_dir: str = None):
    print(f"\n{'='*60}")
    print("EST GENERATION PIPELINE  —  v18")
    print(f"{'='*60}")

    print(f"\n[STEP 1] Loading populated JSON: {json_path}")
    with open(json_path, "r", encoding="utf-8") as f:
        schema = json.load(f)
    print(f" Feature: {schema.get('feature_name','Unknown')}")
    # FIX C: store JSON filename stem as doc_id fallback if field is empty
    if not (schema.get("document_id") or "").strip():
        stem = Path(json_path).stem
        m = re.search(r"EES-SE-[A-Z]-\d{4}-\d{2}", stem)
        schema["_source_filename"] = m.group(0) if m else stem.replace("_", "-").split("-Version")[0]
    # FIX 3: store filename as fallback for empty document_id
    if not (schema.get("document_id") or "").strip():
        stem = Path(json_path).stem
        m = re.search(r"EES-SE-[A-Z]-\d{4}-\d{2}", stem)
        schema["_source_filename"] = m.group(0) if m else stem.split("_")[0]

    print("\n[STEP 2a] Building validation intent plan (CoverageOptimizer)...")
    plan = build_validation_plan(schema)
    print(plan.summary())

    print("\n[STEP 2b] Building fault scenarios (FaultSemanticEngine)...")
    fault_engine    = FaultSemanticEngine()
    fault_scenarios = fault_engine.build(schema)
    print(f"  Fault scenarios: {len(fault_scenarios)}")
    for fs in fault_scenarios:
        print(f"    SPN {fs.spn} FMI {fs.fmi} — {fs.inject_method[:70]}")

    print("\n[STEP 2c] Building timing validation steps (TimingValidator)...")
    timing_validator = TimingValidator()
    timing_steps     = timing_validator.to_step_dicts(schema, start_step=1)
    print(f"  Timing steps: {len(timing_steps)}")
    for ts in timing_steps:
        print(f"    {ts['notes']}")

    print("\n[STEP 2d] Extracting Section 4.6 requirements (direct extraction)...")
    reqs_46 = Section46Extractor().extract(schema)
    print(f"  Requirements extracted: {len(reqs_46)}")

    print("\n[STEP 2e] Generating normal steps via LLM...")
    normal_steps = generate_normal_steps(schema, model, plan)

    print("\n[STEP 2e.5] CHANGE 3 -- Diagram cross-check...")
    diagram_warnings = DiagramCrossChecker().check(schema)
    if diagram_warnings:
        print(f"  [DIAGRAM-WARN] {len(diagram_warnings)} mismatch(es) -- review before sign-off.")

    print("\n[STEP 2f] Post-processing — classify + normalize + voltage...")
    normal_steps = classify_steps(normal_steps)
    normal_steps = normalize_steps(normal_steps)
    normal_steps = fix_speed_steps(normal_steps, schema)
    # Hardcoded fallback: force-replace any DriveShaftJitter variant
    for s in normal_steps:
        if not s.get("context_header") and "driveshaftjitter" in (s.get("input") or "").lower():
            s["input"] = re.sub(
                r"DriveShaftJitter|Drive_Shaft_Jitter|driveshaftjitter",
                "[DriveShaftJitter — set in Diamond Logic Builder]",
                s["input"],
                flags=re.IGNORECASE
            )      # FIX3
    normal_steps = fix_post_airdump_outputs(normal_steps)     # FIX2
    normal_steps = VoltagePlanner(schema).apply(normal_steps)

    print("\n[STEP 2g] Building fault steps (deterministic — no LLM)...")
    fault_steps = fault_engine.to_steps(fault_scenarios, start_step=1)

    print(f"\n  Normal steps  : {len(normal_steps)}")
    print(f"  Timing steps  : {len(timing_steps)}")
    print(f"  Fault steps   : {len(fault_steps)}")
    print(f"  4.6 sections  : {len(reqs_46)}")

    print("\n[STEP 3] Building DOCX document...")
    build_est_document(schema, normal_steps, fault_steps, timing_steps, reqs_46, output_path,
                       diagrams_dir=diagrams_dir)

    print(f"\n{'='*60}")
    print(f"DONE — EST document saved to: {output_path}")
    print(f"{'='*60}\n")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="EST Generation Script v17 — Populated JSON → EST DOCX",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python est_generation.py --json populated.json --output EST_output.docx
  python est_generation.py --json populated.json --output EST_output.docx --model qwen2.5:14b-instruct-q4_K_M
"""
    )
    parser.add_argument("--json",   required=True, help="Path to populated Behavioral JSON")
    parser.add_argument("--output", required=True, help="Output path for EST DOCX")
    parser.add_argument("--model",  default=DEFAULT_MODEL,
                        help=f"Ollama model (default: {DEFAULT_MODEL})")
    parser.add_argument("--diagrams", default=None,
                        help="Path to folder containing diagram images "
                             "(e.g. EES-SE-I-1003-13_Version_2_0_diagrams)")
    args = parser.parse_args()
    run_generation(args.json, args.output, args.model, args.diagrams)
