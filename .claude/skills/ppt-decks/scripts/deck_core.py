"""Source-bound deck specification, calculations and declarative scene compilation.

No network, eval, templating code execution, or input mutation. All metric calculations
use Decimal; float conversion happens only at the PowerPoint chart boundary.
"""
from __future__ import annotations

import hashlib
import json
import math
import re
from decimal import Decimal, InvalidOperation, ROUND_FLOOR, ROUND_HALF_UP
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_TOKENS = ROOT / "assets" / "brand.json"
TOKEN = re.compile(r"\{\{([\w.-]+):([a-z]+\d*)\}\}")
SLIDE_TYPES = {"title", "exec_summary", "single_chart", "two_chart", "peer_comparison", "bridge", "table", "section_divider", "appendix"}
CHART_KINDS = ("line", "bar", "column", "stacked_column", "combo")
# Display formats. A leading "s" forces an explicit plus sign on positive values.
FORMAT = re.compile(r"(s?)(pct|bps|num|int|x|usdmm|usdbn)(\d*)")
# Chart number formats are whitelisted: literal text, scaling commas and
# conditional sections can change a displayed magnitude without changing data.
NUMBER_FORMAT = re.compile(r"\$?(?:#,##0|0)(?:\.0{1,4})?%?")
# Declared source units a dollar format may rescale. Nothing else is guessed.
USD_UNITS = {"usd": 0, "usd_thousands": 3, "usd_k": 3, "usd_millions": 6, "usd_m": 6, "usd_mm": 6,
             "usd_mn": 6, "usd_billions": 9, "usd_bn": 9, "usd_b": 9}
MEDIAN_LABEL = "Peer median"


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

    @staticmethod
    def render(value, unit, fmt, label="value"):
        """Format one Decimal for display. Rounding is half-up; arithmetic keeps full precision."""
        match = FORMAT.fullmatch(fmt)
        if not match:
            raise DeckError(f"Unsupported format {fmt}")
        signed, kind, places = match.groups()
        places = int(places or 0)
        if places > 4:
            raise DeckError("At most four decimal places on slides")
        if kind in ("pct", "bps") and unit != "ratio":
            raise DeckError(f"{label}: pct/bps format requires ratio unit")
        if kind == "x" and unit != "multiple":
            raise DeckError(f"{label}: x format requires unit 'multiple'")
        if kind in ("usdmm", "usdbn"):
            if str(unit).lower() not in USD_UNITS:
                raise DeckError(f"{label}: dollar formats require a declared USD unit ({', '.join(sorted(USD_UNITS))})")
            value = value.scaleb(USD_UNITS[str(unit).lower()] - (6 if kind == "usdmm" else 9))
        value *= {"pct": Decimal(100), "bps": Decimal(10000)}.get(kind, Decimal(1))
        value = value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        if not value:
            value = abs(value)  # never display negative zero
        sign = "-" if value < 0 else "+" if signed and value > 0 else ""
        number = f"{abs(value):,.{places}f}"
        if kind in ("usdmm", "usdbn"):
            return f"{sign}${number}{'MM' if kind == 'usdmm' else 'B'}"
        return sign + number + {"pct": "%", "bps": " bps", "x": "x"}.get(kind, "")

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
        return self.render(self.value(key), self.record(key)["unit"], fmt, key)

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


def load_bundle(spec_path, tokens_path=None, data_path=None):
    spec_path = Path(spec_path).resolve()
    spec = read_json(spec_path)
    if spec.get("schema_version") != 1 or not spec.get("slides"):
        raise DeckError("Spec requires schema_version=1 and slides")
    if not isinstance(spec.get("source_data"), str):
        raise DeckError("Spec requires a source_data JSON path")
    data_path = Path(data_path).resolve() if data_path is not None else (spec_path.parent / spec["source_data"]).resolve()
    data = Data(read_json(data_path))
    tokens = read_json(tokens_path or DEFAULT_TOKENS)
    if not data.document["synthetic"]:
        style = tokens["style"]
        if style.get("status") != "APPROVED" or style.get("unresolved") or not style.get("approved_by") or not re.fullmatch(r"[a-f0-9]{64}", style.get("guide_sha256", "")):
            raise DeckError("PENDING CNB STYLE GUIDE: real-data builds require corporate activation")
        if "synthetic" in (style.get("classification", "") + style.get("disclaimer", "")).lower():
            raise DeckError("Corporate classification/disclaimer still contains synthetic placeholder copy")
    return spec, data, tokens, data_path


def _grid(value, step=0.05):
    """Snap a computed coordinate to the layout grid so geometry checks stay exact."""
    return round(round(value / step + 1e-9) * step, 4)


def _axis(value):
    return float(f"{float(value):.10g}")


# Helvetica/Arial advance widths in 1/1000 em for ASCII 32-126. The build has no
# font files; this only decides whether a chart label is plainly too long.
_WIDTHS = (278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556,
           556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833,
           722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556,
           556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334,
           260, 334, 584)


def _text_width(text, size):
    return sum(_WIDTHS[ord(c) - 32] if 32 <= ord(c) <= 126 else 600 for c in text) * size / 72000


def _fit_labels(labels, width, size, vertical):
    """Fail early when category labels cannot fit; renderers rotate, shrink or collide instead."""
    if not vertical:
        longest = max(labels, key=lambda label: _text_width(label, size))
        if _text_width(longest, size) > width * 0.45:
            raise DeckError(f"Category label {longest!r} is too long for a bar chart in this layout; shorten it")
        return
    band = width * 0.92 / len(labels)
    for label in labels:
        for line in label.split("\n"):
            if any(_text_width(word, size) > band for word in line.split()) or _text_width(line, size) > band * 2:
                raise DeckError(f"Category label {line!r} does not fit a vertical chart in this layout; shorten it, "
                                "break it with a newline, or use kind 'bar'")


def compile_deck(spec, data, tokens, ratio="4:3"):
    """Return expected objects; checker compares saved content to this source-bound scene."""
    if ratio not in tokens["ratios"]:
        raise DeckError("Ratio must be 4:3 or 16:9")
    grid = tokens["ratios"][ratio]
    sizes, layout = grid["type"], grid.get("layout", {})
    chart_tokens, table_tokens = tokens["chart"], tokens["table"]
    def snap(value):
        return _grid(value, tokens["spacing"]["grid"])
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
        allowed = {"layout", "type", "title", "subtitle", "source_note", "takeaway", "points", "kpis", "chart", "charts", "peer", "bridge", "table", "notes"}
        if set(slide) - allowed:
            raise DeckError(f"Slide {index}: unknown keys {sorted(set(slide) - allowed)}")
        recipe_name = slide.get("layout", kind)
        recipe = grid.get("layouts", {}).get(recipe_name)
        if not isinstance(recipe, dict) or not recipe.get("components"):
            raise DeckError(f"Slide {index}: unknown or empty layout {recipe_name!r} for {ratio}")
        slots = dict(grid["slots"], **recipe.get("slot_overrides", {}))
        limits = recipe.get("limits", {})
        objects, shown, used = [], [], set()
        consumed = {"type", "layout", "notes"}

        def capacity(field, raw):
            limit = limits.get(field)
            if limit is not None and len(data.text(raw)) > limit:
                raise DeckError(f"Slide {index}: {field} exceeds {limit} characters; shorten this entry or split the slide")

        for field in ("title", "subtitle", "takeaway", "source_note"):
            if field in slide:
                capacity(field, slide[field])
        for point in slide.get("points", []):
            if isinstance(point, dict):
                capacity("summary_lead", point.get("lead", ""))
                capacity("summary_text", point.get("text", ""))
            else:
                capacity("summary_text", point)
        for item in slide.get("kpis", []):
            capacity("kpi_label", item.get("label", ""))
            capacity("kpi_caption", item.get("caption", ""))


        def need(key):
            consumed.add(key)
            if key not in slide:
                raise DeckError(f"Slide {index} ({kind}): missing required '{key}'")
            return slide[key]

        def bind(raw):
            rendered = data.text(raw)
            used.update(key for key, fmt in TOKEN.findall(raw) if fmt != "text")
            shown.append(rendered)
            return rendered

        def text(name, value, role="body", literal=False, box=None, bold=None, ink=None):
            if literal:
                shown.append(value)
            else:
                value = bind(value)
            if not value.strip():
                raise DeckError(f"Slide {index}: empty {name}")
            obj = {"kind": "text", "name": name, "box": list(box or slots[name]), "text": value, "role": role, "font_size": sizes[role]}
            if bold is not None:
                obj["bold"] = bold
            if ink:
                obj["ink"] = ink
            objects.append(obj)

        def rule(name, x, y, width):
            objects.append({"kind": "rule", "name": name, "box": [snap(x), snap(y), snap(width), 0]})

        def chart(name, item, colors=None):
            chart_kind = item.get("kind")
            if chart_kind not in CHART_KINDS:
                raise DeckError("Supported chart kinds: line, bar, column, stacked_column, combo")
            unknown = set(item) - {"kind", "categories", "series", "line_series", "number_format", "line_number_format", "highlight", "labels", "label"}
            if unknown:
                raise DeckError(f"Slide {index}: unknown chart keys {sorted(unknown)}")
            cats = [bind(x) for x in item.get("categories", [])]
            columns, lines = item.get("series", []), item.get("line_series", [])
            if chart_kind == "combo":
                if len(columns) != 1 or len(lines) != 1:
                    raise DeckError("combo needs exactly one column series and exactly one line_series")
            elif lines:
                raise DeckError("line_series is only valid for kind 'combo'")
            limit = chart_tokens.get("max_bar_categories", chart_tokens["max_categories"]) if chart_kind == "bar" else chart_tokens["max_categories"]
            if not 1 <= len(cats) <= limit or not 1 <= len(columns) + len(lines) <= chart_tokens["max_series"]:
                raise DeckError("Chart exceeds category/series capacity; split the slide")
            built, formats = [], []
            for plot, group, key in (("primary", columns, "number_format"), ("line", lines, "line_number_format")):
                if not group:
                    continue
                refs_all = []
                for ser in group:
                    refs = ser.get("refs", [])
                    if len(refs) != len(cats):
                        raise DeckError("Chart category/series length mismatch")
                    refs_all.extend(refs)
                    entry = {"name": bind(ser["name"]), "values": [float(data.value(x)) for x in refs], "refs": refs}
                    if plot == "line":
                        entry["plot"] = "line"
                    built.append(entry)
                used.update(refs_all)
                units = {data.record(r)["unit"] for r in refs_all}
                bases = {data.record(r)["basis"] for r in refs_all}
                if len(units) != 1 or len(bases) != 1:
                    raise DeckError("A chart cannot mix units or metric bases on one axis")
                unit = next(iter(units))
                fmt = item.get(key, "0.0%" if unit == "ratio" else "0.0")
                if not isinstance(fmt, str) or not NUMBER_FORMAT.fullmatch(fmt):
                    raise DeckError(f"Unsupported chart number format {fmt!r}; use a form such as 0.00%, 0.0, #,##0 or $#,##0")
                if ("%" in fmt) != (unit == "ratio"):
                    raise DeckError("Chart percent format must match source ratio units")
                if "$" in fmt and str(unit).lower() not in USD_UNITS:
                    raise DeckError("A dollar chart format requires a declared USD source unit")
                formats.append(fmt)
            primary = [s for s in built if s.get("plot") != "line"]
            values = [v for s in primary for v in s["values"]]
            mode = item.get("labels")
            if mode not in (None, "direct", "axis"):
                raise DeckError("chart.labels must be 'direct' or 'axis'")
            if chart_kind == "combo":
                if mode == "axis":
                    raise DeckError("combo charts label every point and hide both value axes; visible dual axes are not supported")
                if min(values) < 0:
                    raise DeckError("combo column series must be nonnegative")
                mode = "direct"
            elif mode is None:
                if chart_kind == "line":
                    mode = "direct" if len(built) == 1 else "axis"
                elif chart_kind == "stacked_column":
                    mode = "direct" if len(cats) <= 6 else "axis"
                else:
                    mode = "direct" if len(built) == 1 or len(built) * len(cats) <= chart_tokens.get("max_direct_labels", 8) else "axis"
            # Bars start at zero. Signed bars get room for their outside labels.
            axis, low = {"min": None, "max": None}, 0.0
            if chart_kind != "line":
                low = min(sum(min(s["values"][i], 0.0) for s in primary) for i in range(len(cats))) if chart_kind == "stacked_column" else min(values)
                if low >= 0:
                    axis["min"] = 0.0
                elif mode == "direct":
                    # Room for the outside label of the most negative bar, as a share
                    # of the plotted range; a horizontal label needs more than a vertical one.
                    axis["min"] = _axis(low - (0.22 if chart_kind == "bar" else 0.12) * (max(max(values), 0.0) - low))
            width = slots[name][2]
            _fit_labels(cats, width, sizes["chart"], vertical=chart_kind != "bar")
            obj = {"kind": "chart", "name": name, "box": slots[name], "chart_kind": chart_kind, "categories": cats, "series": built,
                   "number_format": formats[0], "font_size": sizes["chart"], "labels": mode, "legend": len(built) > 1,
                   "axis": axis, "signed": low < 0}
            if chart_kind == "combo":
                # Columns keep the lower half and the line the upper band, so
                # labels never collide and neither hidden scale implies the other.
                top = max(values)
                if top > 0:
                    axis["max"] = _axis(top * 1.9)
                line_values = [s for s in built if s.get("plot") == "line"][0]["values"]
                span = (max(line_values) - min(line_values)) or abs(max(line_values)) * 0.1 or 1.0
                obj["line_number_format"] = formats[1]
                obj["secondary_axis"] = {"min": _axis(min(line_values) - 2.2 * span), "max": _axis(max(line_values) + 0.45 * span)}
            highlight = item.get("highlight")
            if highlight is not None:
                if highlight not in cats:
                    raise DeckError("chart.highlight must name one of the chart categories")
                colors = {highlight: "accent"}
            if colors:
                obj["point_colors"] = colors
            objects.append(obj)

        def table(name, item, takeaway=None):
            unknown = set(item) - {"headers", "rows", "widths", "total_row"}
            if unknown:
                raise DeckError(f"Slide {index}: unknown table keys {sorted(unknown)}")
            for row in [item["headers"]] + item["rows"]:
                for cell in row:
                    capacity("table_cell", cell)
            rows = [[bind(c) for c in row] for row in [item["headers"]] + item["rows"]]
            cols = len(rows[0])
            if not 2 <= cols <= table_tokens["max_columns"] or len(rows) > table_tokens["max_rows"] or any(len(r) != cols for r in rows):
                raise DeckError("Table exceeds capacity or has inconsistent columns")
            weights = [2] + [1] * (cols - 1)  # the label column needs the room
            widths = item.get("widths", [w / sum(weights) for w in weights])
            if len(widths) != cols or min(widths) <= 0 or abs(sum(widths) - 1) > 0.00001:
                raise DeckError("Table widths must be positive fractions summing to one")
            # A narrow table beside its takeaway is a wide-format composition only.
            compact = bool(takeaway) and "table_compact" in slots and cols <= table_tokens.get("compact_max_columns", 2)
            slot = slots["table_compact" if compact else name]
            box = list(slot)
            box[3] = len(rows) * table_tokens["row_height"]
            if box[3] > slot[3] + 0.00001:
                raise DeckError("Table row height exceeds its layout slot")
            body = rows[1:]
            align = ["l"] + ["r" if any(r[c].strip() for r in body) and all(re.search(r"\d", r[c]) for r in body if r[c].strip()) else "l" for c in range(1, cols)]
            objects.append({"kind": "table", "name": name, "box": box, "rows": rows, "widths": widths, "font_size": sizes["table"],
                            "align": align, "total_row": bool(item.get("total_row"))})
            if takeaway:
                if compact:
                    text("table_note", takeaway, "takeaway", box=slots["table_side_note"])
                else:
                    note = list(slots["table_note"])
                    note[1] = snap(box[1] + box[3] + table_tokens.get("note_gap", 0.3))
                    text("table_note", takeaway, "body", box=note)

        # Layout recipes choose/order components; primitives only validate/render content.
        # A new corporate composition is config data, never a new slide-type branch.
        for component in recipe["components"]:
            op = component["op"]
            if op == "text":
                field = component["field"]
                if component.get("optional") and not slide.get(field):
                    continue
                text(component["slot"], need(field), component.get("role", "body"))
            elif op == "chart":
                chart(component["slot"], need(component["field"]))
            elif op == "table":
                consumed.add(component.get("takeaway"))
                table(component["slot"], need(component["field"]), slide.get(component.get("takeaway")))
            elif op == "chart_pair":
                items = need(component.get("field", "charts"))
                if len(items) != 2:
                    raise DeckError(f"Slide {index}: chart_pair requires exactly two charts")
                for side, item in zip(("left", "right"), items):
                    text(f"label_{side}", item["label"], "chart")
                    chart(f"chart_{side}", item)
            elif op == "summary":
                consumed.update(("points", "kpis"))
                points, kpis = slide.get("points", []), slide.get("kpis", [])
                if not 1 <= len(points) <= 3:
                    raise DeckError("Executive summary supports one to three distinct findings")
                if kpis and not 2 <= len(kpis) <= 3:
                    raise DeckError("Executive summary key figures: provide two or three, or none")
                lead_height = layout.get("lead_height", 0.4)
                for i, point in enumerate(points, 1):
                    box = slots[f"{'kpi_summary' if kpis else 'summary'}_{i}"]
                    if i > 1:
                        rule(f"rule_summary_{i}", box[0], box[1] - layout.get("rule_gap", 0.15), box[2])
                    if isinstance(point, dict):
                        if set(point) != {"lead", "text"}:
                            raise DeckError("A summary point object needs exactly 'lead' and 'text'")
                        text(f"summary_lead_{i}", point["lead"], "body", box=[box[0], box[1], box[2], lead_height], bold=True)
                        text(f"summary_{i}", point["text"], "body", box=[box[0], snap(box[1] + lead_height), box[2], snap(box[3] - lead_height)])
                    else:
                        text(f"summary_{i}", point, "body", box=box)
                if kpis:
                    region, gap = slots["kpi_region"], layout.get("kpi_gap", 0.3)
                    stacked = layout.get("kpi_orientation") == "column"
                    value_height, label_height, pad = layout.get("kpi_value_height", 0.6), layout.get("kpi_label_height", 0.3), 0.1
                    tile_height = pad + value_height + 2 * label_height
                    tile_width = region[2] if stacked else math.floor((region[2] - gap * (len(kpis) - 1)) / len(kpis) / 0.05 + 1e-9) * 0.05
                    for i, item in enumerate(kpis, 1):
                        if not isinstance(item, dict) or set(item) - {"value", "label", "caption"} or not {"value", "label"} <= set(item):
                            raise DeckError("A key figure needs 'value' and 'label', with optional 'caption'")
                        if not TOKEN.search(item["value"]):
                            raise DeckError("A key figure value must be a source-bound token")
                        x = region[0] if stacked else snap(region[0] + (i - 1) * (tile_width + gap))
                        y = snap(region[1] + (i - 1) * (tile_height + gap)) if stacked else region[1]
                        if y + tile_height > region[1] + region[3] + 0.00001:
                            raise DeckError("Key figures exceed their layout region")
                        rule(f"rule_kpi_{i}", x, y, tile_width)
                        text(f"kpi_{i}_value", item["value"], "kpi", box=[x, snap(y + pad), snap(tile_width), value_height], bold=True, ink="accent")
                        text(f"kpi_{i}_label", item["label"], "chart", box=[x, snap(y + pad + value_height), snap(tile_width), label_height], ink="ink")
                        if item.get("caption"):
                            text(f"kpi_{i}_caption", item["caption"], "chart", box=[x, snap(y + pad + value_height + label_height), snap(tile_width), label_height])
            elif op == "peer":
                peer = need("peer")
                summary = peer_summary(peer, data)
                peer_format = peer.get("format", "pct2")
                if peer_format not in ("pct1", "pct2"):
                    raise DeckError("peer.format must be pct1 or pct2")
                if any(r["bank"] == MEDIAN_LABEL for r in summary["records"]):
                    raise DeckError(f"'{MEDIAN_LABEL}' is reserved for the generated median bar")
                # The median is evidence for the title, so it is drawn with the banks.
                bars = [(r["bank"], r["ref"]) for r in summary["records"] if r["role"] != "gsib"] + [(MEDIAN_LABEL, peer["median_ref"])]
                bars.sort(key=lambda bar: data.value(bar[1]), reverse=summary["direction"] == "higher")
                chart("peer_chart", {"kind": "bar", "categories": [b[0] for b in bars], "series": [{"name": peer["label"], "refs": [b[1] for b in bars]}],
                                     "number_format": "0.0%" if peer_format == "pct1" else "0.00%"}, colors={"CNB": "accent", MEDIAN_LABEL: "ink"})
                fmt = lambda value: Data.render(value, "ratio", peer_format)
                rows = [["Measure", summary["basis"]], ["CNB", fmt(summary["cnb"])], ["Peer median", fmt(summary["median"])], ["CNB rank", f"{summary['rank']} of {summary['n']}"]]
                if summary["gsib"] is not None:
                    rows.append(["GSIB median", fmt(summary["gsib"])])
                shown.append(summary["basis"])
                box = list(slots["peer_table"])
                box[3] = len(rows) * table_tokens["row_height"]
                objects.append({"kind": "table", "name": "peer_table", "box": box, "rows": rows, "widths": [0.6, 0.4], "font_size": sizes["table"],
                                "align": ["l", "r"], "total_row": False, "peer_summary": {k: str(v) for k, v in summary.items() if k != "records"}})
                text("peer_note", f"Median excludes CNB. Rank includes CNB; {summary['direction']} is better. Ties share rank.", "note", True)
            elif op == "bridge":
                bridge = need("bridge")
                start = data.value(bridge["start"])
                end = data.value(bridge["end"])
                refs = bridge["changes"]
                vals = [data.value(ref) for ref in refs]
                if start + sum(vals) != end:
                    raise DeckError("Bridge does not tie exactly to endpoint")
                if len(refs) + 2 > chart_tokens["max_categories"]:
                    raise DeckError("Too many bridge components")
                all_refs = [bridge["start"]] + refs + [bridge["end"]]
                used.update(all_refs)
                if len({data.record(r)["unit"] for r in all_refs}) != 1 or len({data.record(r)["basis"] for r in all_refs}) != 1:
                    raise DeckError("Bridge components must share unit and basis")
                unit = data.record(bridge["start"])["unit"]
                ratio_units = unit == "ratio"
                level_format = bridge.get("level_format", "pct2" if ratio_units else "num1")
                change_format = bridge.get("change_format", "bps0" if ratio_units else "num1")
                number_format = bridge.get("number_format", "0.00%" if ratio_units else "0.0")
                if not NUMBER_FORMAT.fullmatch(number_format) or ("%" in number_format) != ratio_units:
                    raise DeckError("Bridge number format must be a supported form that matches its source units")
                cats = [bind(x) for x in bridge["categories"]]
                if len(cats) != len(refs) + 2:
                    raise DeckError("Bridge categories must include start, changes, end")
                _fit_labels(cats, slots["bridge"][2], sizes["chart"], vertical=True)
                base, rise, fall, total = [0.0], [0.0], [0.0], [float(start)]
                cumulative, levels = start, [start]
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
                    levels.append(cumulative)
                for arr, value in ((base, 0), (rise, 0), (fall, 0), (total, end)):
                    arr.append(float(value))
                # A walk of a few basis points on a three-percent level is invisible
                # from zero. Start just below the lowest level and say so on the slide.
                baseline = bridge.get("baseline", "auto")
                if baseline not in ("auto", "zero"):
                    raise DeckError("bridge.baseline must be 'auto' or 'zero'")
                floor, low, span = Decimal(0), min(levels), max(levels) - min(levels)
                if baseline == "auto" and low > 0 and span > 0 and span < max(levels) * Decimal("0.25"):
                    step = Decimal(1).scaleb(span.adjusted())
                    candidate = ((low - span * Decimal("1.5")) / step).to_integral_value(rounding=ROUND_FLOOR) * step
                    if candidate > 0:
                        floor = candidate
                labels = [data.format(bridge["start"], level_format)] + [("+" if v > 0 else "") + data.format(r, change_format) for r, v in zip(refs, vals)] + [data.format(bridge["end"], level_format)]
                objects.append({"kind": "chart", "name": "bridge", "box": slots["bridge"], "chart_kind": "bridge", "categories": [f"{category}\n{label}" for category, label in zip(cats, labels)], "series": [{"name": n, "values": v, "refs": all_refs} for n, v in zip(("Base", "Increase", "Decrease", "Level"), (base, rise, fall, total))], "number_format": number_format, "font_size": sizes["chart"], "bridge_labels": labels, "label_mode": "category",
                                "labels": "category", "legend": False, "axis": {"min": float(floor), "max": None}, "signed": False})
                shown.extend(labels)
                note = bind(need("takeaway"))
                if floor:
                    note += f" Vertical axis starts at {Data.render(floor, unit, level_format)}; bars show changes, not levels from zero."
                text("bridge_note", note, "note", True)
            else:
                raise DeckError(f"Slide {index}: unsupported layout component {op!r}")
        if kind in ("title", "section_divider") and not used:
            if slide.get("source_note"):
                consumed.add("source_note")
                text("source", slide["source_note"], "note")
        else:
            text("source", need("source_note"), "note")
            # A tax-equivalent adjustment must be visible wherever its numbers are.
            bases = {data.record(ref)["basis"] for ref in used}
            visible = re.sub(r"non[- ]FTE", "", " ".join(shown), flags=re.IGNORECASE)
            says_fte = re.search(r"\bFTE\b|taxable[- ]equivalent", visible, flags=re.IGNORECASE)
            if "FTE" in bases and not says_fte:
                raise DeckError(f"Slide {index}: FTE-basis figures need a visible FTE label (subtitle, chart label or source note); undisclosed basis")
            if bases and "FTE" not in bases and says_fte:
                raise DeckError(f"Slide {index}: the slide is labelled FTE but none of its figures use the FTE basis")
        if not tokens["style"].get("inherited_footer"):
            footer = tokens["style"]["synthetic_footer"] if data.document["synthetic"] else tokens["style"]["classification"] + " | " + tokens["style"]["disclaimer"]
            text("footer", footer, "note", True)
        text("page", str(index), "note", True)
        unused = set(slide) - consumed
        if unused:
            raise DeckError(f"Slide {index}: layout {recipe_name!r} does not consume fields {sorted(unused)}; choose a matching layout")
        result.append({"type": kind, "layout": recipe_name, "objects": objects, "notes": data.text(slide.get("notes", ""))})
    return result
