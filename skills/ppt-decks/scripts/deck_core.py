"""Source-bound deck specification, calculations and declarative scene compilation.

No network, eval, templating code execution, or input mutation. All metric calculations
use Decimal; float conversion happens only at the PowerPoint chart boundary.
"""
from __future__ import annotations

import hashlib
import json
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TOKENS = ROOT / "tokens" / "design_tokens.json"
TOKEN = re.compile(r"\{\{([\w.-]+):([a-z]+\d*)\}\}")
SLIDE_TYPES = {"title", "exec_summary", "single_chart", "two_chart", "peer_comparison", "bridge", "table", "section_divider", "appendix"}


class DeckError(ValueError):
    """An input cannot meet the package's supported production contract."""


def read_json(path):
    def pairs(items):
        obj = {}
        for key, value in items:
            if key in obj:
                raise DeckError(f"Duplicate JSON key: {key}")
            obj[key] = value
        return obj
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"), object_pairs_hook=pairs,
                          parse_constant=lambda x: (_ for _ in ()).throw(DeckError(f"Nonfinite JSON: {x}")))
    except (OSError, json.JSONDecodeError) as exc:
        raise DeckError(f"Cannot read JSON {path}: {exc}") from exc


def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def decimal(value):
    if isinstance(value, bool):
        raise DeckError("Boolean is not a numeric value")
    try:
        result = Decimal(str(value))
    except InvalidOperation as exc:
        raise DeckError(f"Invalid numeric value: {value!r}") from exc
    if not result.is_finite():
        raise DeckError("Numeric values must be finite")
    return result


class Data:
    def __init__(self, document):
        self.document = document
        self.observations = document.get("observations", {})
        self.derived = document.get("derived", {})
        self.meta = document.get("meta", {})
        self.cache = {}
        if document.get("schema_version") != 1 or not isinstance(document.get("synthetic"), bool):
            raise DeckError("Data needs schema_version=1 and boolean synthetic")
        if set(self.observations) & set(self.derived):
            raise DeckError("Observation and derived IDs must be distinct")
        for key, observation in self.observations.items():
            if not all(observation.get(k) for k in ("unit", "period", "basis", "source")):
                raise DeckError(f"{key}: missing unit, period, basis, or source")
            decimal(observation.get("value"))
        for key in list(self.observations) + list(self.derived):
            self.value(key)
        self.checks = self.reconcile()

    def value(self, key, stack=()):
        if key in self.cache:
            return self.cache[key]
        if key in stack:
            raise DeckError(f"Circular derivation: {key}")
        if key in self.observations:
            result = decimal(self.observations[key]["value"])
        elif key in self.derived:
            rule = self.derived[key]
            refs = rule.get("args", [])
            if not refs or len(set(refs)) != len(refs):
                raise DeckError(f"{key}: derivation needs unique nonempty args")
            values = [self.value(ref, stack + (key,)) for ref in refs]
            op = rule.get("op")
            records = [self.observations.get(ref, self.derived.get(ref)) for ref in refs]
            units = {record["unit"] for record in records}
            substantive = [record for record in records if record["unit"] != "multiple"]
            bases = {record["basis"] for record in substantive or records}
            if bases != {rule.get("basis")}:
                raise DeckError(f"{key}: derived basis must match its input basis; mixed FTE/non-FTE is prohibited")
            if op in ("sum", "difference", "median") and units != {rule.get("unit")}:
                raise DeckError(f"{key}: additive calculations require consistent units")
            if op == "ratio" and (len(units) != 1 or rule.get("unit") != "ratio"):
                raise DeckError(f"{key}: ratio needs like-unit inputs and ratio output units")
            if op == "rank" and (len(units) != 1 or rule.get("unit") not in ("count", "rank")):
                raise DeckError(f"{key}: rank needs like-unit inputs and count/rank output units")
            if op == "multiply" and (len(substantive) > 1 or rule.get("unit") != (substantive[0]["unit"] if substantive else "multiple")):
                raise DeckError(f"{key}: multiply supports one metric and dimensionless multiple factors")
            period_records = substantive if op == "multiply" else records
            periods = {record["period"] for record in period_records}
            if (rule.get("period") not in periods if op == "difference" else periods != {rule.get("period")}):
                raise DeckError(f"{key}: calculation periods must match its declared period (difference may use either comparison period)")
            if op == "sum":
                result = sum(values, Decimal(0))
            elif op == "difference" and len(values) == 2:
                result = values[0] - values[1]
            elif op == "ratio" and len(values) == 2:
                if not values[1]:
                    raise DeckError(f"{key}: denominator is zero")
                result = values[0] / values[1]
            elif op == "multiply":
                result = Decimal(1)
                for value in values:
                    result *= value
            elif op == "median":
                ordered = sorted(values)
                mid = len(ordered) // 2
                result = ordered[mid] if len(ordered) % 2 else (ordered[mid - 1] + ordered[mid]) / 2
            elif op == "rank" and rule.get("direction") in ("higher", "lower"):
                result = Decimal(1 + sum(v > values[0] if rule["direction"] == "higher" else v < values[0] for v in values[1:]))
            else:
                raise DeckError(f"{key}: unsupported operation or arity {op}")
            if not all(rule.get(k) for k in ("unit", "period", "basis")):
                raise DeckError(f"{key}: derived metric needs unit, period and basis")
        else:
            raise DeckError(f"Missing source reference: {key}")
        self.cache[key] = result
        return result

    def record(self, key):
        self.value(key)
        return self.observations.get(key, self.derived.get(key))

    def leaves(self, key):
        self.value(key)
        if key in self.observations:
            return {key}
        return set().union(*(self.leaves(ref) for ref in self.derived[key]["args"]))

    def reconcile(self):
        checks = self.document.get("reconciliations", [])
        if not checks:
            raise DeckError("At least one independent source reconciliation is required")
        results = []
        for check in checks:
            left, right = check.get("left"), check.get("right", [])
            if left not in self.observations or not right or len(set(right)) != len(right):
                raise DeckError("Reconciliation requires an observed control total and unique components")
            if any(left in self.leaves(ref) for ref in right):
                raise DeckError("Reconciliation is circular/tautological")
            units = {self.record(ref)["unit"] for ref in [left] + right}
            periods = {self.record(ref)["period"] for ref in [left] + right}
            bases = {self.record(ref)["basis"] for ref in [left] + right}
            if len(units) != 1 or len(periods) != 1 or len(bases) != 1:
                raise DeckError("Reconciliation components must share unit, period and basis")
            tolerance = decimal(check.get("tolerance", "0.000001"))
            cap = Decimal("0.000001") if units == {"ratio"} else Decimal("0.01")
            if not Decimal(0) <= tolerance <= cap:
                raise DeckError(f"Reconciliation tolerance must be between zero and {cap} source units")
            actual = self.value(left)
            expected = sum((self.value(ref) for ref in right), Decimal(0))
            delta = actual - expected
            if abs(delta) > tolerance:
                raise DeckError(f"Totals do not tie: {check.get('name', left)} ({actual} vs {expected}, delta {delta})")
            results.append({"name": check.get("name", left), "left": left, "right": right, "actual": str(actual), "expected": str(expected), "delta": str(delta), "tolerance": str(tolerance)})
        return results

    def format(self, key, fmt):
        if fmt == "text":
            if not key.startswith("meta.") or key[5:] not in self.meta:
                raise DeckError(f"Text metadata reference missing: {key}")
            result = self.meta[key[5:]]
            if not isinstance(result, str):
                raise DeckError(f"Metadata {key} must be text")
            if re.search(r"\d", result) and not re.fullmatch(r"(?:Q[1-4]\s*20\d{2}|20\d{2}\s*Q[1-4]|(?:FY\s*)?20\d{2}|20\d{2}-\d{2}-\d{2})", result):
                raise DeckError(f"Numeric metadata {key} must be a date/year/quarter; quantitative claims require observations")
            return result
        match = re.fullmatch(r"(pct|bps|num|int)(\d*)", fmt)
        if not match:
            raise DeckError(f"Unsupported format {fmt}")
        kind, places = match.groups()
        places = int(places or 0)
        if places > 4:
            raise DeckError("At most four decimal places on slides")
        value = self.value(key)
        if kind in ("pct", "bps") and self.record(key)["unit"] != "ratio":
            raise DeckError(f"{key}: pct/bps format requires ratio unit")
        value *= {"pct": Decimal(100), "bps": Decimal(10000)}.get(kind, Decimal(1))
        value = value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        return f"{value:,.{places}f}" + {"pct": "%", "bps": " bps"}.get(kind, "")

    def text(self, text):
        if not isinstance(text, str):
            raise DeckError("Slide copy must be text with bound numeric tokens")
        residual = TOKEN.sub("", text)
        if re.search(r"\d", residual) or "{{" in residual or "}}" in residual:
            raise DeckError(f"Unbound number or malformed token in slide copy: {text}")
        return TOKEN.sub(lambda m: self.format(m[1], m[2]), text)


def peer_summary(peer, data):
    records = peer.get("records", [])
    if not records or len({r.get("bank") for r in records}) != len(records):
        raise DeckError("Peer records need distinct bank names")
    cnb = [r for r in records if r.get("role") == "cnb"]
    peers = [r for r in records if r.get("role") == "peer"]
    gsibs = [r for r in records if r.get("role") == "gsib"]
    if len(cnb) != 1 or len(peers) < 2 or any(r.get("role") not in ("cnb", "peer", "gsib") for r in records):
        raise DeckError("Peer comparison requires one CNB, at least two peers, and optional GSIBs")
    if cnb[0]["bank"] != "CNB" or any(r["bank"].upper() == "CNB" for r in peers + gsibs):
        raise DeckError("CNB must be uniquely identified and excluded from medians")
    if len({r["ref"] for r in records}) != len(records):
        raise DeckError("Each bank needs its own source observation")
    basis = peer.get("basis", "FTE")
    if not isinstance(basis, str) or not basis.strip():
        raise DeckError("Peer basis must be a nonempty explicit measurement basis")
    direction = peer.get("direction")
    if direction not in ("higher", "lower"):
        raise DeckError("Peer rank requires higher/lower direction")
    units, periods = set(), set()
    for rec in records:
        obs = data.record(rec["ref"])
        if obs["basis"] != basis:
            raise DeckError(f"Peer basis mismatch for {rec['bank']}: expected {basis}")
        units.add(obs["unit"])
        periods.add(obs["period"])
    if units != {"ratio"} or len(periods) != 1:
        raise DeckError("Peer comparison requires ratios for one common period")
    def median(rows):
        vals = sorted(data.value(r["ref"]) for r in rows)
        mid = len(vals) // 2
        return vals[mid] if len(vals) % 2 else (vals[mid - 1] + vals[mid]) / 2
    value = data.value(cnb[0]["ref"])
    rank = 1 + sum(data.value(r["ref"]) > value if direction == "higher" else data.value(r["ref"]) < value for r in peers)
    return {"cnb": value, "median": median(peers), "rank": rank, "n": len(peers) + 1,
            "peer_n": len(peers), "gsib": median(gsibs) if gsibs else None, "basis": basis,
            "direction": direction, "records": records, "gsib_n": len(gsibs)}


def load_bundle(spec_path, tokens_path=None):
    spec_path = Path(spec_path).resolve()
    spec = read_json(spec_path)
    if spec.get("schema_version") != 1 or not spec.get("slides"):
        raise DeckError("Spec requires schema_version=1 and slides")
    if not isinstance(spec.get("source_data"), str):
        raise DeckError("Spec requires a source_data JSON path")
    data_path = (spec_path.parent / spec["source_data"]).resolve()
    data = Data(read_json(data_path))
    tokens = read_json(tokens_path or DEFAULT_TOKENS)
    if not data.document["synthetic"]:
        style = tokens["style"]
        if style.get("status") != "APPROVED" or style.get("unresolved") or not style.get("approved_by") or not re.fullmatch(r"[a-f0-9]{64}", style.get("guide_sha256", "")):
            raise DeckError("PENDING CNB STYLE GUIDE: real-data builds require corporate activation")
        if "synthetic" in (style.get("classification", "") + style.get("disclaimer", "")).lower():
            raise DeckError("Corporate classification/disclaimer still contains synthetic placeholder copy")
    return spec, data, tokens, data_path


def compile_deck(spec, data, tokens, ratio="4:3"):
    """Return expected objects; checker compares saved content to this source-bound scene."""
    if ratio not in tokens["ratios"]:
        raise DeckError("Ratio must be 4:3 or 16:9")
    grid = tokens["ratios"][ratio]
    slots, sizes = grid["slots"], grid["type"]
    for slide in spec["slides"]:
        if slide.get("type") == "peer_comparison":
            peer = slide["peer"]
            summary = peer_summary(peer, data)
            median_ref = peer.get("median_ref")
            definition = data.derived.get(median_ref, {})
            population = {record["ref"] for record in peer["records"] if record["role"] == "peer"}
            if definition.get("op") != "median" or set(definition.get("args", [])) != population or data.value(median_ref) != summary["median"]:
                raise DeckError("peer.median_ref must name the derived median of exactly the peer population excluding CNB/GSIBs")
    result = []
    for index, slide in enumerate(spec["slides"], 1):
        kind = slide.get("type")
        if kind not in SLIDE_TYPES:
            raise DeckError(f"Slide {index}: unsupported type {kind}")
        allowed = {"type", "title", "subtitle", "source_note", "takeaway", "points", "chart", "charts", "peer", "bridge", "table", "notes"}
        if set(slide) - allowed:
            raise DeckError(f"Slide {index}: unknown keys {sorted(set(slide) - allowed)}")
        objects = []
        def text(name, value, role="body", literal=False):
            value = value if literal else data.text(value)
            if not value.strip():
                raise DeckError(f"Slide {index}: empty {name}")
            objects.append({"kind": "text", "name": name, "box": slots[name], "text": value, "role": role, "font_size": sizes[role]})
        def chart(name, item):
            if item.get("kind") not in ("line", "bar", "column", "stacked_column"):
                raise DeckError("Supported chart kinds: line, bar, column, stacked_column")
            cats = [data.text(x) for x in item.get("categories", [])]
            series = item.get("series", [])
            if not 1 <= len(cats) <= tokens["chart"]["max_categories"] or not 1 <= len(series) <= tokens["chart"]["max_series"]:
                raise DeckError("Chart exceeds category/series capacity; split the slide")
            built = []
            all_refs = []
            for ser in series:
                refs = ser.get("refs", [])
                if len(refs) != len(cats):
                    raise DeckError("Chart category/series length mismatch")
                all_refs.extend(refs)
                built.append({"name": data.text(ser["name"]), "values": [float(data.value(x)) for x in refs], "refs": refs})
            units = {data.record(r)["unit"] for r in all_refs}
            bases = {data.record(r)["basis"] for r in all_refs}
            if len(units) != 1 or len(bases) != 1:
                raise DeckError("A chart cannot mix units or metric bases")
            fmt = item.get("number_format", "0.0%" if units == {"ratio"} else "0.0")
            if ("%" in fmt) != (units == {"ratio"}):
                raise DeckError("Chart percent format must match source ratio units")
            objects.append({"kind": "chart", "name": name, "box": slots[name], "chart_kind": item["kind"], "categories": cats, "series": built, "number_format": fmt, "font_size": sizes["chart"], "highlight": item.get("highlight")})
        def table(name, item):
            rows = [[data.text(c) for c in row] for row in [item["headers"]] + item["rows"]]
            cols = len(rows[0])
            if not 2 <= cols <= tokens["table"]["max_columns"] or len(rows) > tokens["table"]["max_rows"] or any(len(r) != cols for r in rows):
                raise DeckError("Table exceeds capacity or has inconsistent columns")
            widths = item.get("widths", [1 / cols] * cols)
            if len(widths) != cols or min(widths) <= 0 or abs(sum(widths) - 1) > 0.00001:
                raise DeckError("Table widths must be positive fractions summing to one")
            box = list(slots[name])
            box[3] = len(rows) * tokens["table"]["row_height"]
            if box[3] > slots[name][3] + 0.00001:
                raise DeckError("Table row height exceeds its layout slot")
            objects.append({"kind": "table", "name": name, "box": box, "rows": rows, "widths": widths, "font_size": sizes["table"]})

        if kind == "title":
            text("cover_title", slide["title"], "cover")
            text("cover_subtitle", slide["subtitle"], "body")
        elif kind == "section_divider":
            text("section_title", slide["title"], "section")
            text("section_subtitle", slide["subtitle"], "body")
        else:
            text("title", slide["title"], "title")
            text("subtitle", slide["subtitle"], "note")
            if kind == "exec_summary":
                points = slide.get("points", [])
                if not 1 <= len(points) <= 3:
                    raise DeckError("Executive summary supports one to three distinct findings")
                for i, point in enumerate(points, 1):
                    text(f"summary_{i}", point, "body")
            elif kind == "single_chart":
                chart("chart", slide["chart"])
                text("takeaway", slide["takeaway"], "takeaway")
            elif kind == "two_chart":
                if len(slide.get("charts", [])) != 2:
                    raise DeckError("two_chart requires exactly two charts")
                for side, item in zip(("left", "right"), slide["charts"]):
                    text(f"label_{side}", item["label"], "chart")
                    chart(f"chart_{side}", item)
                text("comparison_note", slide["takeaway"], "body")
            elif kind in ("table", "appendix"):
                table("table", slide["table"])
                if slide.get("takeaway"):
                    text("table_note", slide["takeaway"], "body")
            elif kind == "peer_comparison":
                peer = slide["peer"]
                summary = peer_summary(peer, data)
                records = [r for r in summary["records"] if r["role"] != "gsib"]
                records.sort(key=lambda r: data.value(r["ref"]), reverse=summary["direction"] == "higher")
                chart("peer_chart", {"kind": "bar", "categories": [r["bank"] for r in records], "series": [{"name": peer["label"], "refs": [r["ref"] for r in records]}], "number_format": "0.00%", "highlight": "CNB"})
                fmt = lambda value: f"{(value * 100).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):.2f}%"
                rows = [["Measure", summary["basis"]], ["CNB", fmt(summary["cnb"])], ["Peer median", fmt(summary["median"])], ["CNB rank", f"{summary['rank']} of {summary['n']}"]]
                if summary["gsib"] is not None:
                    rows.append(["GSIB median", fmt(summary["gsib"])])
                box = list(slots["peer_table"])
                box[3] = len(rows) * tokens["table"]["row_height"]
                objects.append({"kind": "table", "name": "peer_table", "box": box, "rows": rows, "widths": [0.6, 0.4], "font_size": sizes["table"], "peer_summary": {k: str(v) for k, v in summary.items() if k != "records"}})
                text("peer_note", f"Median excludes CNB. Rank includes CNB; {summary['direction']} is better. Ties share rank.", "note", True)
            elif kind == "bridge":
                bridge = slide["bridge"]
                start = data.value(bridge["start"])
                end = data.value(bridge["end"])
                refs = bridge["changes"]
                vals = [data.value(ref) for ref in refs]
                if start + sum(vals) != end:
                    raise DeckError("Bridge does not tie exactly to endpoint")
                if len(refs) + 2 > tokens["chart"]["max_categories"]:
                    raise DeckError("Too many bridge components")
                all_refs = [bridge["start"]] + refs + [bridge["end"]]
                if len({data.record(r)["unit"] for r in all_refs}) != 1 or len({data.record(r)["basis"] for r in all_refs}) != 1:
                    raise DeckError("Bridge components must share unit and basis")
                ratio_units = data.record(bridge["start"])["unit"] == "ratio"
                level_format = bridge.get("level_format", "pct2" if ratio_units else "num1")
                change_format = bridge.get("change_format", "bps0" if ratio_units else "num1")
                cats = [data.text(x) for x in bridge["categories"]]
                if len(cats) != len(refs) + 2:
                    raise DeckError("Bridge categories must include start, changes, end")
                base, rise, fall, total = [0.0], [0.0], [0.0], [float(start)]
                cumulative = start
                if cumulative < 0:
                    raise DeckError("Bridge cannot cross below zero; use a native table")
                for delta in vals:
                    next_value = cumulative + delta
                    if next_value < 0:
                        raise DeckError("Bridge cannot cross below zero; use a native table")
                    base.append(float(min(cumulative, next_value)))
                    rise.append(float(max(delta, 0)))
                    fall.append(float(max(-delta, 0)))
                    total.append(0.0)
                    cumulative = next_value
                for arr, value in ((base, 0), (rise, 0), (fall, 0), (total, end)):
                    arr.append(float(value))
                labels = [data.format(bridge["start"], level_format)] + [("+" if v > 0 else "") + data.format(r, change_format) for r, v in zip(refs, vals)] + [data.format(bridge["end"], level_format)]
                objects.append({"kind": "chart", "name": "bridge", "box": slots["bridge"], "chart_kind": "bridge", "categories": [f"{category}\n{label}" for category, label in zip(cats, labels)], "series": [{"name": n, "values": v, "refs": all_refs} for n, v in zip(("Base", "Increase", "Decrease", "Level"), (base, rise, fall, total))], "number_format": bridge.get("number_format", "0.00%" if ratio_units else "0.0"), "font_size": sizes["chart"], "bridge_labels": labels, "label_mode": "category"})
                text("bridge_note", slide["takeaway"], "note")
        text("source", slide["source_note"], "note")
        if not tokens["style"].get("inherited_footer"):
            footer = "SYNTHETIC EXAMPLE | Not CNB results" if data.document["synthetic"] else tokens["style"]["classification"] + " | " + tokens["style"]["disclaimer"]
            text("footer", footer, "note", True)
        text("page", str(index), "note", True)
        result.append({"type": kind, "objects": objects, "notes": data.text(slide.get("notes", ""))})
    return result
