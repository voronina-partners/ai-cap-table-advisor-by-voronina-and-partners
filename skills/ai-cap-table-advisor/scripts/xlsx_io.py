# © 2026 Tetiana Voronina. All rights reserved.
"""Safe read/write for AI Cap Table Advisor workbook.

Why this exists: saving the workbook with openpyxl drops chart styles, colours,
add-in panes and shared strings. These functions edit the sheet XML directly,
so the workbook's design, charts and formulas stay exactly as delivered.

Usage
-----
from xlsx_io import write_inputs, read_results

write_inputs("in.xlsx", "out.xlsx",
             {"Cap Table": {"D20": 0.6, "D21": 0.4, "F70": "Post-money"}},
             unhide=("Scenario 2",))          # only sheets actually used
vals = read_results("out.xlsx", "Cap Table", ["M20", "O20", "M161"])
"""
import os
import re
import shutil
import subprocess
import tempfile
import zipfile

from lxml import etree

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
M = "{%s}" % NS["m"]


def _col_idx(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def _split(ref):
    m = re.match(r"([A-Z]+)(\d+)$", ref)
    return m.group(1), int(m.group(2))


def _sheet_paths(z):
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rid = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for s in wb.find("m:sheets", NS):
        t = rid[s.get("{%s}id" % NS["r"])].lstrip("/")
        out[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
    return out


def _set_cell(root, ref, val):
    col, row = _split(ref)
    sd = root.find("m:sheetData", NS)
    r = None
    for rr in sd.findall("m:row", NS):
        if int(rr.get("r")) == row:
            r = rr
            break
        if int(rr.get("r")) > row:
            r = etree.Element(M + "row")
            r.set("r", str(row))
            rr.addprevious(r)
            break
    if r is None:
        r = etree.SubElement(sd, M + "row")
        r.set("r", str(row))
    c = None
    for cc in r.findall("m:c", NS):
        ccol, _ = _split(cc.get("r"))
        if ccol == col:
            c = cc
            break
        if _col_idx(ccol) > _col_idx(col):
            c = etree.Element(M + "c")
            c.set("r", ref)
            cc.addprevious(c)
            break
    if c is None:
        c = etree.SubElement(r, M + "c")
        c.set("r", ref)
    if c.find("m:f", NS) is not None:
        raise ValueError(f"{ref} contains a formula - not an input cell, refusing to overwrite")
    for ch in list(c):
        c.remove(ch)
    c.attrib.pop("t", None)          # keep the cell style (s=...) untouched
    if val is None:
        return
    if isinstance(val, (int, float)):
        v = etree.SubElement(c, M + "v")
        v.text = repr(float(val))
    else:
        c.set("t", "inlineStr")
        is_ = etree.SubElement(c, M + "is")
        t = etree.SubElement(is_, M + "t")
        t.text = str(val)


def _row_el(root, row):
    """Return the <row r=row> element, creating it in order if missing."""
    sd = root.find("m:sheetData", NS)
    for rr in sd.findall("m:row", NS):
        n = int(rr.get("r"))
        if n == row:
            return rr
        if n > row:
            r = etree.Element(M + "row")
            r.set("r", str(row))
            rr.addprevious(r)
            return r
    r = etree.SubElement(sd, M + "row")
    r.set("r", str(row))
    return r


def _hide_cols(root, lo, hi):
    """Hide columns lo..hi (1-based). Existing <col> ranges are split so every
    column keeps its own width and style; only the hidden flag is added."""
    cols = root.find("m:cols", NS)
    if cols is None:
        cols = etree.Element(M + "cols")
        root.find("m:sheetData", NS).addprevious(cols)
    out = []
    covered = set()
    for c in list(cols):
        a, b = int(c.get("min")), int(c.get("max"))
        cols.remove(c)
        pieces = [(a, min(b, lo - 1), False), (max(a, lo), min(b, hi), True), (max(a, hi + 1), b, False)]
        for x, y, hid in pieces:
            if x > y:
                continue
            n = etree.Element(M + "col", dict(c.attrib))
            n.set("min", str(x))
            n.set("max", str(y))
            if hid:
                n.set("hidden", "1")
                covered.update(range(x, y + 1))
            out.append(n)
    for x in range(lo, hi + 1):               # columns with no <col> definition yet
        if x not in covered:
            n = etree.Element(M + "col", {"min": str(x), "max": str(x), "hidden": "1"})
            out.append(n)
    for n in sorted(out, key=lambda e: int(e.get("min"))):
        cols.append(n)


def write_inputs(src, dst, values, unhide=(), hide=(), layout=None):
    """values: {sheet_name: {cell_ref: value}}. Percentages as fractions (30% -> 0.3).
    unhide / hide: sheet names to make visible / hidden.
    layout: {sheet_name: {"hide_cols": ["O:AO", ...], "hide_rows": [73, 74, ...],
                          "row_heights": {11: 190.0}}}  - see report_layout()."""
    layout = layout or {}
    with zipfile.ZipFile(src) as zin:
        paths = _sheet_paths(zin)
        new = {}
        for sheet in set(values) | set(layout):
            p = paths[sheet]
            root = etree.fromstring(zin.read(p))
            for ref, v in values.get(sheet, {}).items():
                _set_cell(root, ref, v)
            lay = layout.get(sheet, {})
            for rng in lay.get("hide_cols", ()):
                a, b = rng.split(":")
                _hide_cols(root, _col_idx(a), _col_idx(b))
            for r in lay.get("hide_rows", ()):
                _row_el(root, int(r)).set("hidden", "1")
            for r, h in lay.get("row_heights", {}).items():
                el = _row_el(root, int(r))
                el.set("ht", str(h))
                el.set("customHeight", "1")
            new[p] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        wb = etree.fromstring(zin.read("xl/workbook.xml"))
        for s in wb.find("m:sheets", NS):
            if s.get("name") in unhide:
                s.attrib.pop("state", None)
            if s.get("name") in hide:
                s.set("state", "hidden")
        cp = wb.find("m:calcPr", NS)
        if cp is None:
            cp = etree.SubElement(wb, M + "calcPr")
        cp.set("fullCalcOnLoad", "1")      # Excel recalculates everything when the founder opens the file
        new["xl/workbook.xml"] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)
        ct = zin.read("[Content_Types].xml").decode()
        rel = zin.read("xl/_rels/workbook.xml.rels").decode()
        new["[Content_Types].xml"] = re.sub(r"<Override[^>]*calcChain[^>]*/>", "", ct).encode()
        new["xl/_rels/workbook.xml.rels"] = re.sub(r"<Relationship[^>]*calcChain[^>]*/>", "", rel).encode()
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == "xl/calcChain.xml":
                    continue                # stale after edits; Excel rebuilds it
                zout.writestr(item, new.get(item.filename, zin.read(item.filename)))


def _strip_cached(src, dst):
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            d = zi.read(item.filename)
            if re.match(r"xl/worksheets/sheet\d+\.xml$", item.filename):
                root = etree.fromstring(d)
                for c in root.iter(M + "c"):
                    if c.find("m:f", NS) is not None:
                        v = c.find("m:v", NS)
                        if v is not None:
                            c.remove(v)
                        if c.get("t") in ("str", "e", "b", "n"):
                            del c.attrib["t"]
                d = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zo.writestr(item, d)


def read_results(path, sheet, refs):
    """Recalculate a temporary copy with LibreOffice and return {ref: value}.
    The delivered file itself is never touched by LibreOffice."""
    import openpyxl
    tmp = tempfile.mkdtemp()
    try:
        calc = os.path.join(tmp, "calc.xlsx")
        _strip_cached(path, calc)
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir",
                        os.path.join(tmp, "out"), calc],
                       check=True, capture_output=True, timeout=180)
        ws = openpyxl.load_workbook(os.path.join(tmp, "out", "calc.xlsx"), data_only=True)[sheet]
        return {r: ws[r].value for r in refs}
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def find_errors(path, sheet):
    """Return cells showing #REF!, #VALUE!, #DIV/0!, #NAME?, #N/A after recalculation."""
    import openpyxl
    tmp = tempfile.mkdtemp()
    try:
        calc = os.path.join(tmp, "calc.xlsx")
        _strip_cached(path, calc)
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir",
                        os.path.join(tmp, "out"), calc],
                       check=True, capture_output=True, timeout=180)
        ws = openpyxl.load_workbook(os.path.join(tmp, "out", "calc.xlsx"), data_only=True)[sheet]
        return [c.coordinate for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("#")]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------------------------
# Scenario Comparison report: layout rules
# ---------------------------------------------------------------------------
REPORT = "Scenario Comparison"

# Unused scenarios: columns hidden on the report + calculation sheets hidden.
SCENARIO_LAYOUT = {
    1: {"hide_cols": ["O:AP", "AV:AW"], "hide_sheets": ["Scenario 2", "Scenario 3"]},
    2: {"hide_cols": ["AC:AP", "AW:AW"], "hide_sheets": ["Scenario 3"]},
    3: {"hide_cols": [], "hide_sheets": []},
}

# Key Findings & Recommendations: (title cell, explanation cell, rows of the block)
FINDINGS = [("AT67", "AT69", (67, 68, 69)),
            ("AT70", "AT72", (70, 71, 72)),
            ("AT73", "AT75", (73, 74, 75)),
            ("AT76", "AT78", (76, 77, 78))]
ADDITIONAL_ASSUMPTIONS = {1: "D59", 2: "R59", 3: "AF59"}
ASSUMPTIONS_TO_CLARIFY = "AT11"

_FONT_DIR = "/usr/share/fonts/opentype/inter"


class _ApproxFont:
    """Fallback when Inter is not installed: average glyph width of Inter."""
    def __init__(self, bold, size10):
        self.k = (0.60 if bold else 0.56) * size10

    def getlength(self, text):
        return len(text) * self.k


def _font(bold, size):
    size10 = int(round(size * 10))
    try:
        from PIL import ImageFont
        name = "Inter-Bold.otf" if bold else "Inter-Regular.otf"
        for d in (_FONT_DIR, "/usr/share/fonts/truetype/inter", "/usr/share/fonts/inter"):
            p = os.path.join(d, name)
            if os.path.exists(p):
                return ImageFont.truetype(p, size10)
    except Exception:
        pass
    return _ApproxFont(bold, size10)


def _wrap_lines(text, font, width_units):
    lines = 0
    for para in str(text).split("\n"):
        words, cur = para.split(" "), ""
        lines += 1
        for w in words:
            trial = (cur + " " + w).strip()
            if font.getlength(trial) <= width_units or not cur:
                cur = trial
            else:
                lines += 1
                cur = w
    return lines


def text_fit(src, sheet, texts, hidden_cols=(), mdw_px=8.0, pad_pt=6.0):
    """Estimate whether wrapped texts fit their (merged) cells.
    texts: {cell: text}. hidden_cols: ranges like "AV:AW" that will be hidden
    (a merged cell loses their width). Returns {row: required_height_pt} for every row whose
    current height is too small. Width is estimated conservatively (narrow), so
    a text that passes here is visible in Excel."""
    import openpyxl
    wb = openpyxl.load_workbook(src)
    ws = wb[sheet]
    merges = {m.coord.split(":")[0]: m for m in ws.merged_cells.ranges}
    default_w = ws.sheet_format.defaultColWidth or 8.43
    widths = {}
    for d in ws.column_dimensions.values():      # openpyxl groups ranges under one key
        if d.min and d.max and d.width:
            for ci in range(d.min, min(d.max, 1000) + 1):
                widths[ci] = d.width
    hidden = set()
    for rng in hidden_cols:
        a, b = rng.split(":")
        hidden.update(range(_col_idx(a), _col_idx(b) + 1))
    need = {}
    for ref, text in texts.items():
        if text in (None, ""):
            continue
        c = ws[ref]
        m = merges.get(ref)
        c1, c2 = (m.min_col, m.max_col) if m else (c.column, c.column)
        width_pt = 0.0
        for ci in range(c1, c2 + 1):
            if ci in hidden:
                continue
            w = widths.get(ci, default_w)
            width_pt += (w * mdw_px + 5) * 0.75
        size = c.font.sz or 11
        f = _font(bool(c.font.b), size)
        usable = (width_pt - pad_pt) * 10          # font loaded at size*10
        lines = _wrap_lines(text, f, usable)
        required = lines * size * 1.21 + pad_pt
        row = c.row
        current = ws.row_dimensions[row].height or 16
        if required > current + 0.5:
            need[row] = max(need.get(row, 0), round(required, 1))
    return need


def report_layout(src, n_scenarios, texts, findings_used):
    """Build write_inputs() arguments for the report.
    n_scenarios: 1, 2 or 3. texts: {cell: text} going into the report.
    findings_used: how many Key Findings blocks (0-4) are filled.
    Returns (layout, hide_sheets, unhide_sheets)."""
    rule = SCENARIO_LAYOUT[n_scenarios]
    hide_rows = [r for _, _, rows in FINDINGS[findings_used:] for r in rows]
    heights = text_fit(src, REPORT, texts, hidden_cols=rule["hide_cols"])
    lay = {REPORT: {"hide_cols": rule["hide_cols"], "hide_rows": hide_rows,
                    "row_heights": heights}}
    all_s = ["Scenario 2", "Scenario 3"]
    unhide = ["Cap Table"] + [s for s in all_s if s not in rule["hide_sheets"]]
    return lay, rule["hide_sheets"], unhide


def report_clear(n_scenarios, findings_used):
    """Demo texts that must be emptied in hidden blocks (never leave someone else's text)."""
    out = {}
    for t, e, _ in FINDINGS[findings_used:]:
        out[t] = None
        out[e] = None
    for k, cell in ADDITIONAL_ASSUMPTIONS.items():
        if k > n_scenarios:
            out[cell] = None
    return out


# ---------------------------------------------------------------------------
# One-call build and verification
# ---------------------------------------------------------------------------
CALC_SHEETS = ["Cap Table", "Scenario 2", "Scenario 3"]
GRAND_TOTAL = ["I168", "K168", "M168", "O168"]


def check_workbook(path, sheets):
    """Integrity checks on the calculation sheets that are in use.
    Returns a list of problems (empty list = passed)."""
    problems = []
    for s in sheets:
        errs = find_errors(path, s)
        if errs:
            problems.append(f"{s}: formula errors {errs}")
        tot = read_results(path, s, GRAND_TOTAL)
        for ref, v in tot.items():
            if v is None or abs(v - 1) > 1e-9:
                problems.append(f"{s}!{ref} = {v}, expected 100%")
    return problems


def build_workbook(template, dst, inputs, report_texts, findings_used):
    """Write all scenarios and the report in one pass, apply the report layout,
    then verify. inputs: {calc_sheet: {cell: value}} for 1-3 sheets, always
    starting with "Cap Table" and in order (Cap Table, Scenario 2, Scenario 3).
    report_texts: {cell: text} for the Scenario Comparison sheet.
    findings_used: number of Key Findings blocks filled (0-4).
    Returns the list of problems from check_workbook (empty = ready to deliver)."""
    _validate(inputs, report_texts)
    used = [s for s in CALC_SHEETS if s in inputs]
    n = len(used)
    if used != CALC_SHEETS[:n] or n == 0:
        raise ValueError("inputs must cover Cap Table, then Scenario 2, then Scenario 3, in that order")
    texts = dict(report_clear(n, findings_used))
    texts.update({k: v for k, v in report_texts.items()})
    lay, hide, unhide = report_layout(template, n, texts, findings_used)
    values = dict(inputs)
    values[REPORT] = texts
    write_inputs(template, dst, values, unhide=unhide, hide=hide, layout=lay)
    return check_workbook(dst, used)


# ---------------------------------------------------------------------------
# Approved input map (identical on Cap Table, Scenario 2, Scenario 3)
# ---------------------------------------------------------------------------
def _rng(col, r1, r2):
    return [f"{col}{r}" for r in range(r1, r2 + 1)]


CONVERTIBLE_ROWS = {"Pre-Seed": [73, 86, 99], "Seed": [120, 133, 146]}


def convertible_cells(row):
    """Cells of one convertible instrument whose block starts at `row`."""
    return {"name": f"B{row}", "amount": f"D{row}", "cap": f"F{row}",
            "discount": f"D{row + 3}", "safe_type": f"F{row + 3}",
            "interest": f"D{row + 6}", "months": f"F{row + 6}",
            "cap_base_includes_pool": f"F{row + 9}"}


INPUT_CELLS = (["C7", "C9", "C20", "D20"]
               + _rng("B", 26, 28) + _rng("C", 26, 28) + _rng("D", 26, 28)
               + _rng("B", 34, 36) + _rng("D", 34, 36) + _rng("F", 34, 36)
               + _rng("B", 42, 43) + _rng("D", 42, 43) + _rng("F", 42, 43)
               + _rng("B", 49, 54) + _rng("D", 49, 54) + _rng("F", 49, 54)
               + ["F62"] + _rng("B", 66, 67) + _rng("F", 66, 67)
               + ["F111"] + _rng("B", 114, 115) + _rng("F", 114, 115)
               + ["F158"] + _rng("B", 162, 163) + _rng("F", 162, 163)
               + [c for rows in CONVERTIBLE_ROWS.values() for r in rows
                  for c in convertible_cells(r).values()])
TEXT_INPUTS = {c for c in INPUT_CELLS if c[0] == "B"} | {"C7", "C9", "C26", "C27", "C28"} | {
    c for rows in CONVERTIBLE_ROWS.values() for r in rows
    for k, c in convertible_cells(r).items() if k in ("safe_type", "cap_base_includes_pool")}
REPORT_TEXT_CELLS = ([ASSUMPTIONS_TO_CLARIFY] + list(ADDITIONAL_ASSUMPTIONS.values())
                     + [c for t, e, _ in FINDINGS for c in (t, e)])


def blank_inputs():
    """Values that empty every input cell (text -> empty, numbers -> 0)."""
    return {c: (None if c in TEXT_INPUTS else 0) for c in INPUT_CELLS}


def _validate(inputs, report_texts):
    for sheet, cells in inputs.items():
        bad = [c for c in cells if c not in INPUT_CELLS]
        if bad:
            raise ValueError(f"{sheet}: {bad} are not approved input cells")
    bad = [c for c in report_texts if c not in REPORT_TEXT_CELLS]
    if bad:
        raise ValueError(f"{bad} are not report text cells")
