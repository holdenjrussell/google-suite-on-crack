"""Native Google Sheets builder/editor — spec v2 compiler.

Compiles a block-based JSON spec into native Sheets API requests
(spreadsheets.create + one batchUpdate). Everything is native and editable:
tables, banding, conditional formats, charts, pivots, slicers, validation,
themes, filter views. Formula-first: computed columns, totals, KPIs and
sparklines are live formulas.

Design contract:
- Values are typed (numberValue/boolValue/formulaValue), never stringly.
- Validation + conditional formats use open-ended ranges so appended rows
  inherit behavior; totals rows use INDEX-anchored SUBTOTALs so inserts
  never break them.
- Each tab's column spec is persisted as developer metadata (gog.tabspec)
  so later edits can re-apply types/formulas/formats without the original
  spec file.

This module is imported by google_workspace.py; it receives service objects
and never handles auth itself.
"""

import copy
import datetime
import json
import re
import sys

# ============================================================
# Themes & design tokens
# ============================================================

BUILTIN_THEMES = {
    "clean": {
        "name": "clean",
        "fonts": {"heading": "Montserrat", "body": "Inter"},
        "palette": {
            "primary": "#1E3A5F", "accent": "#2563EB", "accent2": "#0EA5E9",
            "bg": "#FFFFFF", "surface": "#F1F5F9", "surface2": "#E2E8F0",
            "text": "#0F172A", "muted": "#64748B", "border": "#CBD5E1",
            "good": "#15803D", "goodBg": "#DCFCE7",
            "bad": "#B91C1C", "badBg": "#FEE2E2",
            "warn": "#B45309", "warnBg": "#FEF3C7",
            "chartSeries": ["#2563EB", "#0EA5E9", "#8B5CF6", "#F59E0B", "#10B981", "#EF4444"],
        },
    },
    "midnight": {
        "name": "midnight",
        "fonts": {"heading": "Montserrat", "body": "Inter"},
        "palette": {
            "primary": "#0F172A", "accent": "#6366F1", "accent2": "#22D3EE",
            "bg": "#FFFFFF", "surface": "#F3F4F8", "surface2": "#E5E7F0",
            "text": "#111827", "muted": "#6B7280", "border": "#D1D5DB",
            "good": "#047857", "goodBg": "#D1FAE5",
            "bad": "#BE123C", "badBg": "#FFE4E6",
            "warn": "#B45309", "warnBg": "#FEF3C7",
            "chartSeries": ["#6366F1", "#0891B2", "#A78BFA", "#F59E0B", "#34D399", "#FB7185"],
        },
    },
    "boardroom": {
        "name": "boardroom",
        "fonts": {"heading": "Playfair Display", "body": "Source Sans Pro"},
        "palette": {
            "primary": "#1C1917", "accent": "#B45309", "accent2": "#A16207",
            "bg": "#FFFFFF", "surface": "#FAFAF9", "surface2": "#F5F5F4",
            "text": "#1C1917", "muted": "#78716C", "border": "#D6D3D1",
            "good": "#166534", "goodBg": "#DCFCE7",
            "bad": "#991B1B", "badBg": "#FEE2E2",
            "warn": "#92400E", "warnBg": "#FEF3C7",
            "chartSeries": ["#B45309", "#1C1917", "#A16207", "#57534E", "#166534", "#991B1B"],
        },
    },
    "forest": {
        "name": "forest",
        "fonts": {"heading": "Lexend", "body": "Open Sans"},
        "palette": {
            "primary": "#14532D", "accent": "#16A34A", "accent2": "#65A30D",
            "bg": "#FFFFFF", "surface": "#F0FDF4", "surface2": "#DCFCE7",
            "text": "#14261B", "muted": "#5B7266", "border": "#BBF7D0",
            "good": "#15803D", "goodBg": "#DCFCE7",
            "bad": "#B91C1C", "badBg": "#FEE2E2",
            "warn": "#A16207", "warnBg": "#FEF9C3",
            "chartSeries": ["#16A34A", "#65A30D", "#0D9488", "#CA8A04", "#4F46E5", "#DC2626"],
        },
    },
    "ember": {
        "name": "ember",
        "fonts": {"heading": "Montserrat", "body": "Roboto"},
        "palette": {
            "primary": "#7C2D12", "accent": "#EA580C", "accent2": "#F97316",
            "bg": "#FFFFFF", "surface": "#FFF7ED", "surface2": "#FFEDD5",
            "text": "#1C1917", "muted": "#78716C", "border": "#FED7AA",
            "good": "#15803D", "goodBg": "#DCFCE7",
            "bad": "#B91C1C", "badBg": "#FEE2E2",
            "warn": "#B45309", "warnBg": "#FEF3C7",
            "chartSeries": ["#EA580C", "#7C2D12", "#F59E0B", "#0D9488", "#4F46E5", "#DC2626"],
        },
    },
}

NUMBER_FORMATS = {
    "text": None,
    "integer": ("NUMBER", "#,##0"),
    "decimal": ("NUMBER", "#,##0.00"),
    "currency": ("CURRENCY", '"$"#,##0.00'),
    "currency0": ("CURRENCY", '"$"#,##0'),
    "currencyCompact": ("CURRENCY", '"$"#,##0,"K"'),
    "currencyM": ("CURRENCY", '"$"0.0,,"M"'),
    "accounting": ("CURRENCY", '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)'),
    "percent": ("PERCENT", "0.0%"),
    "percent2": ("PERCENT", "0.00%"),
    "ratio": ("NUMBER", '0.00"x"'),
    "date": ("DATE", "mmm d, yyyy"),
    "dateShort": ("DATE", "m/d/yy"),
    "dateTime": ("DATE_TIME", "mmm d, h:mm am/pm"),
    "deltaPercent": ("NUMBER", '[Color10]"▲ "0.0%;[Color3]"▼ "0.0%;"–"'),
    "deltaPercentDownGood": ("NUMBER", '[Color3]"▲ "0.0%;[Color10]"▼ "0.0%;"–"'),
    "deltaNumber": ("NUMBER", '[Color10]"▲ "#,##0;[Color3]"▼ "#,##0;"–"'),
    "deltaCurrency": ("NUMBER", '[Color10]"▲ $"#,##0;[Color3]"▼ $"#,##0;"–"'),
    "deltaRatio": ("NUMBER", '[Color10]"▲ "0.00"x";[Color3]"▼ "0.00"x";"–"'),
}

# Per-column-type defaults: (numberFormat key, horizontal alignment, width px)
COLUMN_TYPE_DEFAULTS = {
    "text":      (None, "LEFT", None),
    "number":    ("decimal", "RIGHT", 100),
    "integer":   ("integer", "RIGHT", 90),
    "currency":  ("currency", "RIGHT", 110),
    "currency0": ("currency0", "RIGHT", 100),
    "percent":   ("percent", "RIGHT", 90),
    "ratio":     ("ratio", "RIGHT", 84),
    "date":      ("date", "CENTER", 112),
    "datetime":  ("dateTime", "CENTER", 150),
    "checkbox":  (None, "CENTER", 84),
    "dropdown":  (None, "CENTER", 130),
    "rating":    (None, "CENTER", 110),
    "delta":     ("deltaPercent", "RIGHT", 96),
    "sparkline": (None, "CENTER", 150),
    "formula":   ("decimal", "RIGHT", 110),
}

TABLE_COLUMN_TYPES = {
    "text": "TEXT", "number": "DOUBLE", "integer": "DOUBLE", "currency": "CURRENCY",
    "currency0": "CURRENCY", "percent": "PERCENT", "ratio": "DOUBLE", "date": "DATE",
    "datetime": "DATE_TIME", "checkbox": "BOOLEAN", "dropdown": "DROPDOWN",
    "rating": "RATINGS_CHIP", "delta": "DOUBLE", "sparkline": "TEXT", "formula": "DOUBLE",
}

DEFAULT_ROW_PX = 26
HEADER_ROW_PX = 34
TITLE_ROW_PX = 46
EPOCH = datetime.date(1899, 12, 30)

METADATA_KEY = "gog.tabspec"


# ============================================================
# Small helpers
# ============================================================


def _pad(top=2, right=3, bottom=2, left=3, **kw):
    """Sheets API requires EVERY padding field when padding is written."""
    p = {"top": top, "right": right, "bottom": bottom, "left": left}
    p.update(kw)
    return p

def _hex_rgb(hex_color):
    h = (hex_color or "#000000").lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return {"red": r / 255.0, "green": g / 255.0, "blue": b / 255.0}


def _cs(hex_color):
    return {"rgbColor": _hex_rgb(hex_color)}


def _col_letter(idx):
    """0-based column index -> letter."""
    letters = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _letter_to_idx(letters):
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


_A1_RE = re.compile(r"^(?:'?([^'!]+)'?!)?\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d*))?$")


def _parse_a1(a1):
    """'Tab'!B2:D10 -> (tab or None, r1, c1, r2, c2) 0-based inclusive.
    Open-ended ranges like B2:B return r2=None."""
    m = _A1_RE.match(a1.strip())
    if not m:
        raise ValueError(f"Cannot parse A1 range: {a1!r}")
    tab, c1, r1, c2, r2 = m.groups()
    ci1 = _letter_to_idx(c1)
    ri1 = int(r1) - 1
    ci2 = _letter_to_idx(c2) if c2 else ci1
    if c2 and (r2 is None or r2 == ""):
        ri2 = None  # open-ended rows
    else:
        ri2 = int(r2) - 1 if r2 else ri1
    return tab, ri1, ci1, ri2, ci2


def _resolve_range(a1, tab_ids, default_sheet_id, context="range", local_only=False):
    """Strict A1 resolution: unknown tab qualifiers raise instead of silently
    retargeting the current sheet; local-only ranges reject foreign qualifiers."""
    tab, r1, c1, r2, c2 = _parse_a1(a1)
    if tab is None:
        return default_sheet_id, r1, c1, r2, c2
    if tab not in tab_ids:
        raise ValueError(f"{context}: unknown tab {tab!r} in {a1!r}")
    sid = tab_ids[tab]
    if local_only and sid != default_sheet_id:
        raise ValueError(f"{context}: must be on the containing tab, got {a1!r}")
    return sid, r1, c1, r2, c2


def _grid_range(sheet_id, r1, c1, r2="__same__", c2=None, open_rows=False):
    """0-based inclusive coords -> GridRange (end exclusive).
    r2=None or open_rows=True drops endRowIndex (open-ended)."""
    gr = {"sheetId": sheet_id, "startRowIndex": r1, "startColumnIndex": c1,
          "endColumnIndex": (c2 if c2 is not None else c1) + 1}
    if r2 == "__same__":
        r2 = r1
    if not open_rows and r2 is not None:
        gr["endRowIndex"] = r2 + 1
    return gr


def _date_serial(value):
    """'YYYY-MM-DD' or date -> Sheets serial number."""
    if isinstance(value, datetime.date):
        return (value - EPOCH).days
    d = datetime.date.fromisoformat(str(value)[:10])
    return (d - EPOCH).days


def resolve_theme(theme_input, themes_dir=None):
    """Accept a builtin name, a dict (merged over 'clean'), or a themes-dir JSON name."""
    if isinstance(theme_input, dict):
        base = copy.deepcopy(BUILTIN_THEMES["clean"])
        base["palette"].update(theme_input.get("palette", {}))
        base["fonts"].update(theme_input.get("fonts", {}))
        base["name"] = theme_input.get("name", "custom")
        return base
    name = (theme_input or "clean").strip()
    if themes_dir:
        import pathlib
        p = pathlib.Path(themes_dir) / f"{name}.json"
        if p.exists():
            return resolve_theme(json.loads(p.read_text()))
    if name in BUILTIN_THEMES:
        return copy.deepcopy(BUILTIN_THEMES[name])
    return copy.deepcopy(BUILTIN_THEMES["clean"])


def _number_format(key):
    if key is None:
        return None
    if key in NUMBER_FORMATS:
        nf = NUMBER_FORMATS[key]
        return None if nf is None else {"type": nf[0], "pattern": nf[1]}
    # raw custom pattern
    return {"type": "NUMBER", "pattern": key}


def _text_format(theme, size=10, bold=False, italic=False, color=None, family=None):
    tf = {"fontFamily": family or theme["fonts"]["body"], "fontSize": size,
          "bold": bold, "italic": italic}
    if color:
        tf["foregroundColorStyle"] = _cs(color)
    return tf


# ============================================================
# Formula token substitution
# ============================================================

def _sub_tokens(formula, row=None, colmap=None, body_first=None, body_last=None):
    """Replace {row} {col:Header} {colrange:Header} {firstrow} {lastrow} tokens."""
    out = formula
    if row is not None:
        out = out.replace("{row}", str(row))
    if body_first is not None:
        out = out.replace("{firstrow}", str(body_first))
    if body_last is not None:
        out = out.replace("{lastrow}", str(body_last))
    if colmap:
        def col_repl(m):
            name = m.group(1)
            if name not in colmap:
                raise ValueError(f"Formula references unknown column {name!r}")
            return _col_letter(colmap[name])
        out = re.sub(r"\{col:([^}]+)\}", col_repl, out)

        def colrange_repl(m):
            name = m.group(1)
            if name not in colmap:
                raise ValueError(f"Formula references unknown column {name!r}")
            letter = _col_letter(colmap[name])
            if body_first is None or body_last is None:
                return f"{letter}:{letter}"
            return f"{letter}{body_first}:{letter}{body_last}"
        out = re.sub(r"\{colrange:([^}]+)\}", colrange_repl, out)
    return out


# ============================================================
# Value coercion → CellData
# ============================================================

def _coerce_value(value, col_type, warnings, where=""):
    """Return (userEnteredValue dict or None). Typed, never stringly."""
    if value is None or (isinstance(value, str) and value == ""):
        return None
    if isinstance(value, str) and value.startswith("="):
        return {"formulaValue": value}
    t = col_type or "text"
    if t == "checkbox":
        if isinstance(value, bool):
            return {"boolValue": value}
        return {"boolValue": str(value).strip().lower() in ("1", "true", "yes", "y")}
    if t in ("date", "datetime"):
        try:
            if t == "datetime" and isinstance(value, str) and len(value) > 10:
                dt = datetime.datetime.fromisoformat(value)
                serial = (dt.date() - EPOCH).days + (dt.hour * 3600 + dt.minute * 60 + dt.second) / 86400.0
                return {"numberValue": serial}
            return {"numberValue": _date_serial(value)}
        except (ValueError, TypeError):
            warnings.append(f"{where}: could not parse date {value!r}; stored as text")
            return {"stringValue": str(value)}
    if t in ("number", "integer", "currency", "currency0", "percent", "ratio", "delta", "rating", "formula"):
        if isinstance(value, bool):
            return {"numberValue": 1 if value else 0}
        if isinstance(value, (int, float)):
            return {"numberValue": float(value)}
        s = str(value).strip().replace(",", "")
        is_pct = s.endswith("%")
        s = s.lstrip("$").rstrip("%").rstrip("xX").strip()
        neg = s.startswith("(") and s.endswith(")")
        if neg:
            s = s[1:-1]
        try:
            num = float(s)
            if neg:
                num = -num
            if is_pct:
                num /= 100.0
            elif t == "percent" and abs(num) > 1.5:
                warnings.append(f"{where}: percent value {value!r} > 1.5 — expected fraction (0.12 = 12%)")
            return {"numberValue": num}
        except ValueError:
            warnings.append(f"{where}: expected numeric for {t}, got {value!r}; stored as text")
            return {"stringValue": str(value)}
    return {"stringValue": str(value)}


# ============================================================
# Tab compiler
# ============================================================

class TabCompiler:
    """Compiles one tab's blocks into grid cell data + requests via a row cursor."""

    def __init__(self, tab_spec, sheet_id, theme, warnings, tab_ids, used_table_names=None):
        self.spec = tab_spec
        self.sheet_id = sheet_id
        self.theme = theme
        self.warnings = warnings
        self.tab_ids = tab_ids  # name -> sheetId for cross-tab chart ranges
        self.used_table_names = used_table_names if used_table_names is not None else set()
        self.cursor = 0
        self.max_col = 0
        self.cell_rows = {}      # row_idx -> {col_idx: CellData}
        self.requests = []       # emitted after values
        self.post_requests = []  # charts/slicers/etc (after tables)
        self.row_px = {}         # row_idx -> pixel height
        self.col_px = {}         # col_idx -> pixel width
        self.left = 0
        self.tabmeta = {"columns": None, "tables": []}
        start = tab_spec.get("startCell")
        if start:
            _, r, c, _, _ = _parse_a1(start)
            self.cursor, self.left = r, c

    # ---------- low-level cell writes ----------
    def set_cell(self, r, c, value=None, fmt=None, note=None):
        cell = self.cell_rows.setdefault(r, {}).setdefault(c, {})
        if value is not None:
            cell["userEnteredValue"] = value
        if fmt:
            merged = cell.get("userEnteredFormat", {})
            for k, v in fmt.items():
                if k == "textFormat" and "textFormat" in merged:
                    merged["textFormat"].update(v)
                else:
                    merged[k] = v
            cell["userEnteredFormat"] = merged
        if note:
            cell["note"] = note
        if c > self.max_col:
            self.max_col = c

    def base_fmt(self, size=10, bold=False, italic=False, color=None, bg=None,
                 align=None, valign="MIDDLE", nf=None, wrap=None, family=None,
                 borders=None):
        f = {"textFormat": _text_format(self.theme, size, bold, italic,
                                        color or self.theme["palette"]["text"], family)}
        if bg:
            f["backgroundColorStyle"] = _cs(bg)
        if align:
            f["horizontalAlignment"] = align
        if valign:
            f["verticalAlignment"] = valign
        if nf:
            nfd = _number_format(nf)
            if nfd:
                f["numberFormat"] = nfd
        if wrap:
            f["wrapStrategy"] = wrap
        if borders:
            f["borders"] = borders
        return f

    def merge(self, r1, c1, r2, c2):
        self.requests.append({"mergeCells": {
            "range": _grid_range(self.sheet_id, r1, c1, r2, c2), "mergeType": "MERGE_ALL"}})

    # ---------- blocks ----------
    def compile(self):
        pal = self.theme["palette"]
        if self.spec.get("hideGridlines"):
            pass  # applied via sheet properties at create time
        for block in self.spec.get("blocks", []):
            btype = block.get("type")
            if block.get("startCell"):
                _, r, c, _, _ = _parse_a1(block["startCell"])
                self.cursor, self.left = r, c
            handler = getattr(self, f"block_{_snake(btype)}", None)
            if handler is None:
                self.warnings.append(f"tab {self.spec.get('name')}: unknown block type {btype!r} skipped")
                continue
            handler(block)
        # default column width for untouched dashboard columns
        if self.spec.get("gridColumnWidthPx"):
            for c in range(0, self.max_col + 1):
                self.col_px.setdefault(c, int(self.spec["gridColumnWidthPx"]))
        for a1, note in (self.spec.get("notes") or {}).items():
            _, r, c, _, _ = _parse_a1(a1)
            self.set_cell(r, c, note=note)
        return self

    def block_spacer(self, block):
        self.cursor += int(block.get("rows", 1))

    def block_title_bar(self, block):
        pal = self.theme["palette"]
        r, c = self.cursor, self.left
        width = int(block.get("widthCells", max(8, self.max_col + 1 - c)))
        subtitle = block.get("subtitle", "")
        if subtitle == "auto-date":
            subtitle = datetime.date.today().strftime("%B %-d, %Y")
        title = block.get("title", "")
        text = title + (f"   {subtitle}" if subtitle else "")
        runs = []
        if subtitle:
            runs = [
                {"startIndex": 0, "format": _text_format(self.theme, 16, True, False, pal["text"], self.theme["fonts"]["heading"])},
                {"startIndex": len(title), "format": _text_format(self.theme, 9, False, False, pal["muted"])},
            ]
        cell = {"userEnteredValue": {"stringValue": text},
                "userEnteredFormat": self.base_fmt(16, True, family=self.theme["fonts"]["heading"],
                                                   valign="MIDDLE", bg=pal["bg"])}
        if runs:
            cell["textFormatRuns"] = runs
        self.cell_rows.setdefault(r, {})[c] = cell
        self.max_col = max(self.max_col, c + width - 1)
        self.merge(r, c, r, c + width - 1)
        self.requests.append({"updateBorders": {
            "range": _grid_range(self.sheet_id, r, c, r, c + width - 1),
            "bottom": {"style": "SOLID_THICK", "colorStyle": _cs(pal["accent"])}}})
        self.row_px[r] = TITLE_ROW_PX
        self.cursor = r + 2

    def block_text(self, block):
        pal = self.theme["palette"]
        r, c = self.cursor, self.left
        width = int(block.get("widthCells", 8))
        style = block.get("style", "note")
        fmt = self.base_fmt(9 if style == "note" else 11, style == "emphasis",
                            style == "note", pal["muted"] if style == "note" else pal["text"],
                            wrap="WRAP")
        self.set_cell(r, c, {"stringValue": block.get("text", "")}, fmt)
        self.merge(r, c, r, c + width - 1)
        self.cursor = r + 2

    def block_kpi_row(self, block):
        pal = self.theme["palette"]
        items = block.get("items", [])
        if not items:
            return
        r, c = self.cursor, self.left
        card_w = int(block.get("cardWidthCells", 2))
        gap = 1
        for i, item in enumerate(items):
            c0 = c + i * (card_w + gap)
            c1 = c0 + card_w - 1
            label_fmt = self.base_fmt(8, True, color=pal["muted"], bg=pal["surface"], align="LEFT")
            label_fmt["padding"] = _pad(left=8, top=6)
            self.set_cell(r, c0, {"stringValue": str(item.get("label", "")).upper()}, label_fmt)
            for cc in range(c0 + 1, c1 + 1):
                self.set_cell(r, cc, fmt={"backgroundColorStyle": _cs(pal["surface"])})
            self.merge(r, c0, r, c1)

            value = item.get("formula") or item.get("value")
            uev = ({"formulaValue": _sub_tokens(value)} if isinstance(value, str) and value.startswith("=")
                   else _coerce_value(value, "number", self.warnings, f"kpi {item.get('label')}"))
            val_fmt = self.base_fmt(20, True, color=pal["primary"], bg=pal["surface"],
                                    align="LEFT", nf=item.get("format", "integer"),
                                    family=self.theme["fonts"]["heading"])
            val_fmt["padding"] = _pad(left=8)
            self.set_cell(r + 1, c0, uev, val_fmt)
            for cc in range(c0 + 1, c1 + 1):
                self.set_cell(r + 1, cc, fmt={"backgroundColorStyle": _cs(pal["surface"])})
            self.merge(r + 1, c0, r + 1, c1)

            delta = item.get("delta")
            if delta:
                dfmt_key = delta.get("format") or ("deltaPercent" if delta.get("goodIsUp", True)
                                                   else "deltaPercentDownGood")
                d_uev = {"formulaValue": _sub_tokens(delta["formula"])} if str(delta.get("formula", "")).startswith("=") \
                    else _coerce_value(delta.get("value"), "number", self.warnings, "kpi delta")
                d_fmt = self.base_fmt(10, True, bg=pal["surface"], align="LEFT", nf=dfmt_key)
                d_fmt["padding"] = _pad(left=8, bottom=6)
                self.set_cell(r + 2, c0, d_uev, d_fmt)
            else:
                self.set_cell(r + 2, c0, fmt={"backgroundColorStyle": _cs(pal["surface"])})
            for cc in range(c0 + 1, c1 + 1):
                self.set_cell(r + 2, cc, fmt={"backgroundColorStyle": _cs(pal["surface"])})
            self.merge(r + 2, c0, r + 2, c1)

            self.requests.append({"updateBorders": {
                "range": _grid_range(self.sheet_id, r, c0, r + 2, c1),
                "left": {"style": "SOLID_THICK", "colorStyle": _cs(item.get("accent") and f"#{item['accent'].lstrip('#')}" or pal["accent"])}}})
        self.row_px[r] = 22
        self.row_px[r + 1] = 34
        self.row_px[r + 2] = 22
        self.max_col = max(self.max_col, c + len(items) * (card_w + gap) - gap - 1)
        self.cursor = r + 4

    def block_table(self, block):
        pal = self.theme["palette"]
        columns = block.get("columns") or []
        raw_rows = block.get("rows") or []
        if not columns:
            self.warnings.append(f"table {block.get('name')}: no columns; skipped")
            return
        # Normalize rows: dicts keyed by header, arrays padded to column count
        headers_order = [col.get("header", f"Col{i}") for i, col in enumerate(columns)]
        rows = []
        for r_i, row in enumerate(raw_rows):
            if isinstance(row, dict):
                rows.append([row.get(h) for h in headers_order])
            elif isinstance(row, (list, tuple)):
                rows.append(list(row))
            else:
                raise ValueError(
                    f"table {block.get('name')} row {r_i}: expected array or object, "
                    f"got {type(row).__name__}")
        r0, c0 = self.cursor, self.left
        header_r = r0
        body_first = header_r + 1           # 0-based
        body_last = header_r + len(rows)    # 0-based
        n_cols = len(columns)
        colmap = {col.get("header", f"Col{i}"): c0 + i for i, col in enumerate(columns)}
        self._cf_body_last = body_last

        # header
        for i, col in enumerate(columns):
            fmt = self.base_fmt(10, True, color="#FFFFFF", bg=block.get("headerBg", pal["primary"]),
                                align=("LEFT" if (col.get("type", "text") in ("text",)) else
                                       COLUMN_TYPE_DEFAULTS.get(col.get("type", "text"), (None, "LEFT", None))[1]),
                                wrap="WRAP", family=self.theme["fonts"]["body"])
            fmt["padding"] = _pad(left=6, right=6)
            self.set_cell(header_r, c0 + i, {"stringValue": col.get("header", "")}, fmt)
        self.row_px[header_r] = HEADER_ROW_PX

        # body values
        for ri, row in enumerate(rows):
            r = body_first + ri
            for ci, col in enumerate(columns):
                ctype = col.get("type", "text")
                nf_key, align, _w = COLUMN_TYPE_DEFAULTS.get(ctype, (None, "LEFT", None))
                nf_key = col.get("format", nf_key)
                fmt = self.base_fmt(10, align=col.get("align", align), nf=nf_key,
                                    wrap="CLIP" if ctype == "text" else None)
                fmt["padding"] = _pad(left=6, right=6)
                formula = col.get("formula")
                if formula:
                    f = _sub_tokens(formula, row=r + 1, colmap=colmap,
                                    body_first=body_first + 1, body_last=body_last + 1)
                    self.set_cell(r, c0 + ci, {"formulaValue": f}, fmt)
                else:
                    val = row[ci] if ci < len(row) else None
                    uev = _coerce_value(val, ctype, self.warnings,
                                        f"{block.get('name','table')}[{ri}].{col.get('header')}")
                    self.set_cell(r, c0 + ci, uev, fmt)
            self.row_px.setdefault(r, DEFAULT_ROW_PX)

        native = block.get("native", True) and not block.get("totalsInsideTable")
        table_end_r = body_last

        # totals row (below table range, INDEX-anchored so appends never break it)
        totals = block.get("totals")
        totals_r = None
        if totals:
            totals_r = body_last + 1
            label_col = 0
            self.set_cell(totals_r, c0 + label_col,
                          {"stringValue": totals.get("label", "Total")},
                          self.base_fmt(10, True, color=pal["text"], bg=pal["surface2"], align="LEFT"))
            aggs = totals.get("aggregates", {})
            agg_map = {"SUM": 109, "AVERAGE": 101, "COUNT": 102, "COUNTA": 103, "MAX": 104, "MIN": 105}
            for ci, col in enumerate(columns):
                header = col.get("header", "")
                fmt = self.base_fmt(10, True, bg=pal["surface2"],
                                    align=COLUMN_TYPE_DEFAULTS.get(col.get("type", "text"), (None, "LEFT", None))[1],
                                    nf=col.get("format", COLUMN_TYPE_DEFAULTS.get(col.get("type", "text"), (None,))[0]))
                if header in aggs:
                    spec_agg = aggs[header]
                    letter = _col_letter(c0 + ci)
                    if isinstance(spec_agg, str) and spec_agg.upper() in agg_map:
                        f = (f"=SUBTOTAL({agg_map[spec_agg.upper()]},"
                             f"{letter}{body_first + 1}:INDEX({letter}:{letter},ROW()-1))")
                    elif isinstance(spec_agg, str) and spec_agg.upper().startswith("FORMULA:"):
                        raw_f = spec_agg[8:]
                        # In totals rows, {colrange} anchors to INDEX(...,ROW()-1)
                        # so later appends stay inside the range.
                        def _anchored(m):
                            nm = m.group(1)
                            if nm not in colmap:
                                raise ValueError(f"Formula references unknown column {nm!r}")
                            letter = _col_letter(colmap[nm])
                            return f"{letter}{body_first + 1}:INDEX({letter}:{letter},ROW()-1)"
                        raw_f = re.sub(r"\{colrange:([^}]+)\}", _anchored, raw_f)
                        f = _sub_tokens(raw_f, colmap=colmap,
                                        body_first=body_first + 1, body_last=body_last + 1)
                    else:
                        self.warnings.append(f"totals: unknown aggregate {spec_agg!r} for {header}")
                        continue
                    self.set_cell(totals_r, c0 + ci, {"formulaValue": f}, fmt)
                elif ci != label_col:
                    self.set_cell(totals_r, c0 + ci, fmt=fmt)
            self.requests.append({"updateBorders": {
                "range": _grid_range(self.sheet_id, totals_r, c0, totals_r, c0 + n_cols - 1),
                "top": {"style": "DOUBLE", "colorStyle": _cs(pal["primary"])}}})
            self.row_px[totals_r] = 28

        # native table OR banding fallback
        rng = _grid_range(self.sheet_id, header_r, c0, table_end_r, c0 + n_cols - 1)
        if native and len(rows) > 0:
            # Google currently corrupts neighboring headers when columnName is
            # supplied for an offset table, while typed table columns also
            # normalize away custom number formats. The cells are already
            # strongly typed and formatted, so let AddTable infer its columns
            # from the populated range and keep validation as grid rules below.
            self.requests.append({"addTable": {"table": {
                "name": _safe_table_name(block.get("name") or f"Table_{self.sheet_id}_{r0}",
                                         self.used_table_names),
                "range": rng,
                "rowsProperties": {
                    "headerColorStyle": _cs(block.get("headerBg", pal["primary"])),
                    "firstBandColorStyle": _cs(pal["bg"]),
                    "secondBandColorStyle": _cs(pal["surface"]),
                },
            }}})
            # addTable column typing normalizes number formats (for example,
            # CURRENCY gains decimals and DOUBLE loses a custom ratio suffix).
            # Reapply only the requested number format after table creation.
            for i, col in enumerate(columns):
                ctype = col.get("type", "text")
                nf_key = col.get(
                    "format", COLUMN_TYPE_DEFAULTS.get(ctype, (None,))[0]
                )
                nfd = _number_format(nf_key)
                if nfd:
                    self.post_requests.append({"repeatCell": {
                        "range": _grid_range(
                            self.sheet_id, body_first, c0 + i,
                            r2=body_last, c2=c0 + i
                        ),
                        "cell": {"userEnteredFormat": {"numberFormat": nfd}},
                        "fields": "userEnteredFormat.numberFormat",
                    }})
            self.tabmeta["tables"].append({"name": block.get("name"), "headerRow": header_r,
                                           "startCol": c0, "nCols": n_cols, "native": True,
                                           "columns": [{"header": col.get("header"),
                                                        "type": col.get("type", "text"),
                                                        "formula": col.get("formula")}
                                                       for col in columns]})
        elif len(rows) > 0:
            self.requests.append({"addBanding": {"bandedRange": {
                "range": _grid_range(self.sheet_id, header_r, c0, table_end_r, c0 + n_cols - 1),
                "rowProperties": {
                    "headerColorStyle": _cs(block.get("headerBg", pal["primary"])),
                    "firstBandColorStyle": _cs(pal["bg"]),
                    "secondBandColorStyle": _cs(pal["surface"]),
                }}}})

        # Dropdown/checkbox validation is a grid rule for both native-table and
        # banding paths. This survives AddTable inference and keeps chip UI.
        for i, col in enumerate(columns):
            ctype = col.get("type", "text")
            if ctype == "dropdown" and col.get("options"):
                opts = [o["value"] if isinstance(o, dict) else str(o)
                        for o in col.get("options", [])]
                self.requests.append({"setDataValidation": {
                    "range": _grid_range(
                        self.sheet_id, body_first, c0 + i,
                        r2=body_last, c2=c0 + i
                    ),
                    "rule": {"condition": {
                        "type": "ONE_OF_LIST",
                        "values": [{"userEnteredValue": o} for o in opts]
                    }, "showCustomUi": True, "strict": False}}})
            elif ctype == "checkbox":
                self.requests.append({"setDataValidation": {
                    "range": _grid_range(
                        self.sheet_id, body_first, c0 + i,
                        r2=body_last, c2=c0 + i
                    ),
                    "rule": {"condition": {"type": "BOOLEAN"},
                             "showCustomUi": True}}})

        # dropdown option tints via conditional formats (works for both paths)
        for i, col in enumerate(columns):
            if col.get("type") == "dropdown":
                for opt in col.get("options", []):
                    if isinstance(opt, dict) and opt.get("color"):
                        color = pal.get(f"{opt['color']}Bg", pal.get(opt["color"], opt["color"]))
                        fg = pal.get(opt["color"], pal["text"])
                        self.post_requests.append({"addConditionalFormatRule": {"rule": {
                            "ranges": [_grid_range(self.sheet_id, body_first, c0 + i, r2=self._cf_body_last, c2=c0 + i)],
                            "booleanRule": {
                                "condition": {"type": "TEXT_EQ",
                                              "values": [{"userEnteredValue": opt["value"]}]},
                                "format": {"backgroundColorStyle": _cs(color),
                                           "textFormat": {"foregroundColorStyle": _cs(fg), "bold": True}}}},
                            "index": 0}})

        # column-level conditional format presets (bounded to body; appends extend them)
        for cf in block.get("conditionalFormats", []):
            self._table_conditional(cf, columns, colmap, body_first)

        # column widths
        for i, col in enumerate(columns):
            ctype = col.get("type", "text")
            default_w = COLUMN_TYPE_DEFAULTS.get(ctype, (None, "LEFT", None))[2]
            width = col.get("width")
            if width is None:
                if ctype == "text":
                    longest = len(str(col.get("header", "")))
                    for row in rows:
                        if i < len(row) and row[i] is not None:
                            longest = max(longest, len(str(row[i])))
                    width = min(560, max(80, int(longest * 7.2) + 24))
                else:
                    width = default_w or 100
            self.col_px[c0 + i] = int(width)

        if not self.tabmeta.get("columns"):
            self.tabmeta["columns"] = [
            {"header": col.get("header"), "type": col.get("type", "text"),
             "format": col.get("format"), "formula": col.get("formula"),
             "options": col.get("options"), "width": col.get("width")}
            for col in columns]
        if "bodyFirstRow" not in self.tabmeta:
            self.tabmeta["bodyFirstRow"] = body_first + 1
            self.tabmeta["headerRow"] = header_r + 1
            self.tabmeta["startCol"] = c0
            self.tabmeta["hasTotals"] = bool(totals)
        self.max_col = max(self.max_col, c0 + n_cols - 1)
        self.cursor = (totals_r if totals_r is not None else table_end_r) + 2

    def _table_conditional(self, cf, columns, colmap, body_first):
        pal = self.theme["palette"]
        targets = cf.get("columns") or []
        ranges = []
        for name in targets:
            if name in colmap:
                ci = colmap[name]
                ranges.append(_grid_range(self.sheet_id, body_first, ci,
                                          r2=self._cf_body_last, c2=ci))
        if cf.get("range"):
            _, r1, c1, r2, c2 = _parse_a1(cf["range"])
            ranges.append(_grid_range(self.sheet_id, r1, c1, r2, c2))
        if not ranges:
            return
        preset = cf.get("preset")
        if preset == "goodBad":
            mid = cf.get("midpoint", 0)
            self.post_requests.append({"addConditionalFormatRule": {"rule": {
                "ranges": ranges, "booleanRule": {
                    "condition": {"type": "NUMBER_GREATER", "values": [{"userEnteredValue": str(mid)}]},
                    "format": {"backgroundColorStyle": _cs(pal["goodBg"]),
                               "textFormat": {"foregroundColorStyle": _cs(pal["good"])}}}}, "index": 0}})
            self.post_requests.append({"addConditionalFormatRule": {"rule": {
                "ranges": copy.deepcopy(ranges), "booleanRule": {
                    "condition": {"type": "NUMBER_LESS", "values": [{"userEnteredValue": str(mid)}]},
                    "format": {"backgroundColorStyle": _cs(pal["badBg"]),
                               "textFormat": {"foregroundColorStyle": _cs(pal["bad"])}}}}, "index": 0}})
        elif preset == "heatmap":
            self.post_requests.append({"addConditionalFormatRule": {"rule": {
                "ranges": ranges, "gradientRule": {
                    "minpoint": {"colorStyle": _cs(cf.get("minColor", pal["badBg"])), "type": "MIN"},
                    "midpoint": {"colorStyle": _cs(cf.get("midColor", "#FFFFFF")), "type": "PERCENTILE", "value": "50"},
                    "maxpoint": {"colorStyle": _cs(cf.get("maxColor", pal["goodBg"])), "type": "MAX"}}}, "index": 0}})
        elif preset == "dataBar":
            self.warnings.append(
                "dataBar preset renders as a white→accent gradient (Google Sheets "
                "has no native data bars)")
            self.post_requests.append({"addConditionalFormatRule": {"rule": {
                "ranges": ranges, "gradientRule": {
                    "minpoint": {"colorStyle": _cs("#FFFFFF"), "type": "MIN"},
                    "maxpoint": {"colorStyle": _cs(cf.get("color", pal["accent2"])), "type": "MAX"}}}, "index": 0}})
        elif preset == "textFlags":
            for flag in cf.get("flags", []):
                key = flag.get("style", "warn")
                self.post_requests.append({"addConditionalFormatRule": {"rule": {
                    "ranges": copy.deepcopy(ranges), "booleanRule": {
                        "condition": {"type": "TEXT_CONTAINS",
                                      "values": [{"userEnteredValue": flag.get("text", "")}]},
                        "format": {"backgroundColorStyle": _cs(pal.get(f"{key}Bg", pal["warnBg"])),
                                   "textFormat": {"foregroundColorStyle": _cs(pal.get(key, pal["warn"])),
                                                  "bold": True}}}}, "index": 0}})
        elif cf.get("rule"):
            rule = copy.deepcopy(cf["rule"])
            rule["ranges"] = ranges
            self.post_requests.append({"addConditionalFormatRule": {"rule": rule, "index": 0}})

    def block_chart(self, block):
        try:
            req = compile_chart(block, self.theme, self.tab_ids, self.sheet_id,
                                self.col_px, self.row_px, self.warnings)
        except ValueError as e:
            self.warnings.append(str(e))
            return
        if req:
            self.post_requests.append(req)
            pos = block.get("position") or {}
            anchor = pos.get("cell", "A1")
            _, r, _c, _, _ = _parse_a1(anchor)
            if "heightPx" in pos:
                h_rows = -(-int(pos["heightPx"]) // DEFAULT_ROW_PX)
            else:
                h_rows = int(pos.get("hRows", 18))
            # Chart pixel height is derived from DEFAULT_ROW_PX. Materialize
            # those row heights so Google places the next block below the
            # overlay instead of using its shorter implicit row default.
            for row in range(r, r + h_rows):
                self.row_px.setdefault(row, DEFAULT_ROW_PX)
            self.cursor = max(self.cursor, r + h_rows + 3)

    def block_pivot(self, block):
        src = block.get("source")
        anchor = block.get("anchor") or f"A{self.cursor + 1}"
        if not src:
            self.warnings.append("pivot: missing source; skipped")
            return
        try:
            src_sheet, r1, c1, r2, c2 = _resolve_range(src, self.tab_ids, self.sheet_id, "pivot source")
        except ValueError as e:
            self.warnings.append(str(e))
            return
        headers = block.get("sourceHeaders") or []

        def offset(name):
            if isinstance(name, int):
                return name
            if name in headers:
                return headers.index(name)
            raise ValueError(f"pivot: header {name!r} not found; pass sourceHeaders or integer offsets")
        try:
            pivot = {"source": _grid_range(src_sheet, r1, c1, r2, c2), "valueLayout": "HORIZONTAL"}
            pivot["rows"] = [{"sourceColumnOffset": offset(g.get("sourceHeader", g) if isinstance(g, dict) else g),
                              "showTotals": True, "sortOrder": (g.get("sortOrder", "ASCENDING") if isinstance(g, dict) else "ASCENDING")}
                             for g in block.get("rows", [])]
            pivot["columns"] = [{"sourceColumnOffset": offset(g.get("sourceHeader", g) if isinstance(g, dict) else g),
                                 "showTotals": False, "sortOrder": "ASCENDING"}
                                for g in block.get("columns", [])]
            pivot["values"] = [{"sourceColumnOffset": offset(v.get("sourceHeader")),
                                "summarizeFunction": v.get("summarizeFunction", "SUM"),
                                "name": v.get("name")}
                               for v in block.get("values", [])]
        except ValueError as e:
            self.warnings.append(str(e))
            return
        _, ar, ac, _, _ = _parse_a1(anchor)
        self.post_requests.append({"updateCells": {
            "rows": [{"values": [{"pivotTable": pivot}]}],
            "fields": "pivotTable",
            "start": {"sheetId": self.sheet_id, "rowIndex": ar, "columnIndex": ac}}})
        self.cursor = max(self.cursor, ar + 12)

    def block_slicer(self, block):
        data = block.get("data")
        if not data:
            self.warnings.append("slicer: missing data range; skipped")
            return
        try:
            data_sheet, r1, c1, r2, c2 = _resolve_range(data, self.tab_ids, self.sheet_id, "slicer data")
        except ValueError as e:
            self.warnings.append(str(e))
            return
        headers = block.get("sourceHeaders") or []
        col = block.get("column", 0)
        if isinstance(col, str):
            if col not in headers:
                self.warnings.append(f"slicer: column {col!r} not in sourceHeaders; skipped")
                return
            col_idx = headers.index(col)
        else:
            col_idx = int(col)
        anchor = block.get("anchor") or f"A{self.cursor + 1}"
        _, ar, ac, _, _ = _parse_a1(anchor)
        self.post_requests.append({"addSlicer": {"slicer": {
            "spec": {"dataRange": _grid_range(data_sheet, r1, c1, r2, c2),
                     "columnIndex": col_idx, "applyToPivotTables": True,
                     "title": block.get("title", "")},
            "position": {"overlayPosition": {
                "anchorCell": {"sheetId": self.sheet_id, "rowIndex": ar, "columnIndex": ac},
                "widthPixels": int(block.get("widthPx", 260)),
                "heightPixels": int(block.get("heightPx", 100))}}}}})
        self.cursor = max(self.cursor, ar + 6)


def _snake(s):
    return re.sub(r"(?<!^)(?=[A-Z])", "_", s or "").lower().replace("-", "_")


_A1_LIKE = re.compile(r"^[A-Za-z]{1,3}\d+$")


def _safe_table_name(name, used=None):
    """Sheets table names: letters/digits/underscore, no leading digit,
    not A1/R1C1-like, not TRUE/FALSE, unique per spreadsheet."""
    n = re.sub(r"[^A-Za-z0-9_]", "_", str(name or ""))[:58] or "Table"
    if n[0].isdigit() or _A1_LIKE.match(n) or n.upper() in ("TRUE", "FALSE", "R", "C"):
        n = "T_" + n
    if used is not None:
        base = n
        i = 2
        while n in used:
            n = f"{base}_{i}"
            i += 1
        used.add(n)
    return n


# ============================================================
# Charts
# ============================================================

BASIC_CHART_TYPES = {"column": "COLUMN", "bar": "BAR", "line": "LINE", "area": "AREA",
                     "stepped": "STEPPED_AREA", "combo": "COMBO", "scatter": "SCATTER"}


def _chart_position(block, sheet_id, col_px, row_px):
    pos = block.get("position") or {}
    anchor = pos.get("cell", block.get("anchor", "A1"))
    _, r, c, _, _ = _parse_a1(anchor)
    if "widthPx" in pos or "heightPx" in pos:
        w = int(pos.get("widthPx", 620))
        h = int(pos.get("heightPx", 370))
    else:
        w_cells = int(pos.get("wCells", 6))
        h_rows = int(pos.get("hRows", 18))
        w = sum(col_px.get(c + i, 96) for i in range(w_cells))
        h = sum(row_px.get(r + i, DEFAULT_ROW_PX) for i in range(h_rows))
    return {"overlayPosition": {"anchorCell": {"sheetId": sheet_id, "rowIndex": r, "columnIndex": c},
                                "offsetXPixels": 2, "offsetYPixels": 2,
                                "widthPixels": w, "heightPixels": h}}


def compile_chart(block, theme, tab_ids, default_sheet_id, col_px=None, row_px=None, warnings=None):
    """Compile a chart block into an addChart request. Returns None on failure."""
    warnings = warnings if warnings is not None else []
    pal = theme["palette"]
    ctype = (block.get("chart") or block.get("chartType") or "column").lower()
    title = block.get("title", "")
    col_px = col_px or {}
    row_px = row_px or {}

    def src_range(a1):
        sid, r1, c1, r2, c2 = _resolve_range(a1, tab_ids, default_sheet_id, f"chart {title!r}")
        return _grid_range(sid, r1, c1, r2, c2)

    spec = {"title": title,
            "titleTextFormat": {"fontFamily": theme["fonts"]["heading"], "fontSize": 13, "bold": True},
            "fontName": theme["fonts"]["body"],
            "backgroundColorStyle": _cs(pal["bg"])}

    if ctype in BASIC_CHART_TYPES:
        data = block.get("data")
        if not data:
            warnings.append(f"chart {title!r}: missing data range; skipped")
            return None
        sid, r1, c1, r2, c2 = _resolve_range(data, tab_ids, default_sheet_id, f"chart {title!r}")
        n_series = max(0, c2 - c1)
        series = []
        series_overrides = block.get("series") or []
        # BAR charts have a horizontal value axis; targeting LEFT_AXIS is an API error
        default_axis = "BOTTOM_AXIS" if ctype == "bar" else "LEFT_AXIS"
        combo_allowed = {"line": "LINE", "area": "AREA", "column": "COLUMN"}
        for i in range(n_series):
            s = {"series": {"sourceRange": {"sources": [_grid_range(sid, r1, c1 + 1 + i, r2, c1 + 1 + i)]}},
                 "targetAxis": default_axis,
                 "colorStyle": _cs(pal["chartSeries"][i % len(pal["chartSeries"])])}
            if i < len(series_overrides):
                ov = series_overrides[i]
                if ov.get("color"):
                    s["colorStyle"] = _cs(ov["color"])
                if ov.get("type") and ctype == "combo":
                    st = combo_allowed.get(str(ov["type"]).lower())
                    if st:
                        s["type"] = st
                    else:
                        warnings.append(f"chart {title!r}: combo series type "
                                        f"{ov['type']!r} not in line|area|column; ignored")
                if ov.get("targetAxis"):
                    s["targetAxis"] = ov["targetAxis"]
            series.append(s)
        basic = {"chartType": BASIC_CHART_TYPES[ctype],
                 "legendPosition": block.get("legend", "BOTTOM_LEGEND"),
                 "headerCount": 1,
                 "domains": [{"domain": {"sourceRange": {"sources": [_grid_range(sid, r1, c1, r2, c1)]}}}],
                 "series": series}
        if block.get("stacked"):
            basic["stackedType"] = "STACKED"
        if ctype == "line" and block.get("smooth"):
            basic["lineSmoothing"] = True
        axis = []
        if block.get("xAxisTitle"):
            axis.append({"position": "BOTTOM_AXIS", "title": block["xAxisTitle"]})
        if block.get("yAxisTitle"):
            axis.append({"position": "LEFT_AXIS", "title": block["yAxisTitle"]})
        if axis:
            basic["axis"] = axis
        spec["basicChart"] = basic
    elif ctype in ("pie", "donut"):
        data = block.get("data")
        if not data:
            warnings.append(f"chart {title!r}: missing data range; skipped")
            return None
        sid, r1, c1, r2, c2 = _resolve_range(data, tab_ids, default_sheet_id, f"chart {title!r}")
        spec["pieChart"] = {
            "legendPosition": block.get("legend", "RIGHT_LEGEND"),
            "domain": {"sourceRange": {"sources": [_grid_range(sid, r1, c1, r2, c1)]}},
            "series": {"sourceRange": {"sources": [_grid_range(sid, r1, c1 + 1, r2, c1 + 1)]}},
            "pieHole": 0.55 if ctype == "donut" else 0.0}
    elif ctype == "scorecard":
        value = block.get("value")
        if not value:
            warnings.append("scorecard: missing value range; skipped")
            return None
        # aggregateType lives on the ScorecardChartSpec for range-backed charts;
        # ChartData.aggregateType is only valid for data-source charts.
        sc = {"keyValueData": {"sourceRange": {"sources": [src_range(value)]}},
              "aggregateType": "SUM",
              "keyValueFormat": {"textFormat": {"fontFamily": theme["fonts"]["heading"], "bold": True}},
              "numberFormatSource": "FROM_DATA"}
        if block.get("baseline"):
            sc["baselineValueData"] = {"sourceRange": {"sources": [src_range(block["baseline"])]}}
            sc["baselineValueFormat"] = {
                "comparisonType": "PERCENTAGE_DIFFERENCE",
                "positiveColorStyle": _cs(pal["good"]),
                "negativeColorStyle": _cs(pal["bad"])}
        spec["scorecardChart"] = sc
    elif ctype in ("treemap", "waterfall", "histogram", "bubble", "candlestick"):
        raw = block.get("raw")
        if not raw:
            warnings.append(f"chart {ctype}: pass full spec via 'raw' for this type; skipped")
            return None
        spec[f"{ctype}Chart"] = raw
    else:
        warnings.append(f"chart: unknown type {ctype!r}; skipped")
        return None

    return {"addChart": {"chart": {
        "spec": spec,
        "position": _chart_position(block, default_sheet_id, col_px, row_px)}}}


# ============================================================
# Spreadsheet compiler
# ============================================================

def compile_spreadsheet(spec, themes_dir=None):
    """Compile spec v2 → (create_body, requests, warnings, tabmeta_by_name)."""
    warnings = []
    theme = resolve_theme(spec.get("theme"), themes_dir)
    pal = theme["palette"]
    tabs = spec.get("tabs") or spec.get("sheets") or []
    if not tabs:
        raise ValueError("Spec has no tabs (use 'tabs': [...])")

    tabs = [_normalize_legacy_tab(t, warnings) for t in tabs]

    tab_ids = {t.get("name", f"Sheet{i+1}"): i for i, t in enumerate(tabs)}
    compilers = []
    used_table_names = set()
    for i, tab in enumerate(tabs):
        c = TabCompiler(tab, i, theme, warnings, tab_ids, used_table_names).compile()
        compilers.append(c)

    create_sheets = []
    tab_colors = [pal["accent"], pal["accent2"], pal["primary"], pal["good"], pal["warn"], pal["bad"]]
    for i, (tab, c) in enumerate(zip(tabs, compilers)):
        max_row = max([r for r in c.cell_rows] + [c.cursor] + [30]) + 12
        max_col = max(c.max_col + 3, 12)
        ext = _request_extents(c.requests + c.post_requests).get(i)
        if ext:
            max_row = max(max_row, ext[0] + 5)
            max_col = max(max_col, ext[1] + 2)
        grid = {"rowCount": max_row, "columnCount": max_col}
        freeze = tab.get("frozenRows")
        if freeze is None and c.tabmeta.get("headerRow"):
            freeze = c.tabmeta["headerRow"]  # freeze through table header
        if freeze:
            grid["frozenRowCount"] = int(freeze)
        if tab.get("frozenCols"):
            grid["frozenColumnCount"] = int(tab["frozenCols"])
        if tab.get("hideGridlines"):
            grid["hideGridlines"] = True
        props = {"sheetId": i, "title": tab.get("name", f"Sheet{i+1}"), "index": i,
                 "gridProperties": grid}
        tc = tab.get("tabColor")
        props["tabColorStyle"] = _cs(tab_colors[i % len(tab_colors)] if tc in (None, "auto") else tc)
        create_sheets.append({"properties": props})

    create_body = {
        "properties": {
            "title": spec.get("title", "Untitled"),
            "locale": spec.get("locale", "en_US"),
            "spreadsheetTheme": {
                "primaryFontFamily": theme["fonts"]["body"],
                "themeColors": [
                    {"colorType": "TEXT", "color": _cs(pal["text"])},
                    {"colorType": "BACKGROUND", "color": _cs(pal["bg"])},
                    {"colorType": "ACCENT1", "color": _cs(pal["accent"])},
                    {"colorType": "ACCENT2", "color": _cs(pal["accent2"])},
                    {"colorType": "ACCENT3", "color": _cs(pal["good"])},
                    {"colorType": "ACCENT4", "color": _cs(pal["warn"])},
                    {"colorType": "ACCENT5", "color": _cs(pal["bad"])},
                    {"colorType": "ACCENT6", "color": _cs(pal["primary"])},
                    {"colorType": "LINK", "color": _cs(pal["accent"])},
                ]},
        },
        "sheets": create_sheets,
    }

    requests = []
    for i, c in enumerate(compilers):
        # values first
        requests.extend(_cells_to_update_requests(c))
        # merges/borders/tables/banding/validation
        requests.extend(c.requests)
    for i, c in enumerate(compilers):
        # conditional formats, charts, pivots, slicers after structure exists
        requests.extend(c.post_requests)
    for i, (tab, c) in enumerate(zip(tabs, compilers)):
        requests.extend(_dimension_requests(i, c, tab))
        for fv in tab.get("filterViews", []):
            _, r1, c1, r2, c2 = _parse_a1(fv["range"])
            fv_body = {"title": fv.get("name", "View"),
                       "range": _grid_range(i, r1, c1, r2, c2)}
            crits = fv.get("criteria") or {}
            if crits:
                headers = [col.get("header") for col in (c.tabmeta.get("columns") or [])]
                specs = []
                for key, crit in crits.items():
                    if isinstance(key, int) or str(key).isdigit():
                        ci = int(key)
                    elif key in headers:
                        ci = (c.tabmeta.get("startCol") or 0) + headers.index(key)
                    else:
                        warnings.append(f"filterView {fv.get('name')}: unknown column {key!r}")
                        continue
                    values = crit.get("values") or ([crit["value"]] if "value" in crit else [])
                    specs.append({"columnIndex": ci, "filterCriteria": {"condition": {
                        "type": crit.get("condition", "TEXT_EQ"),
                        "values": [{"userEnteredValue": str(v)} for v in values]}}})
                if specs:
                    fv_body["filterSpecs"] = specs
            requests.append({"addFilterView": {"filter": fv_body}})
        for nr in tab.get("namedRanges", []):
            _, r1, c1, r2, c2 = _parse_a1(nr["range"])
            requests.append({"addNamedRange": {"namedRange": {
                "name": nr["name"], "range": _grid_range(i, r1, c1, r2, c2)}}})
        for pr in tab.get("protect", []):
            _, r1, c1, r2, c2 = _parse_a1(pr["range"])
            requests.append({"addProtectedRange": {"protectedRange": {
                "range": _grid_range(i, r1, c1, r2, c2),
                "description": pr.get("description", "Protected by builder"),
                "warningOnly": pr.get("warningOnly", True)}}})
        if c.tabmeta.get("columns"):
            requests.append({"createDeveloperMetadata": {"developerMetadata": {
                "metadataKey": METADATA_KEY,
                "metadataValue": json.dumps(c.tabmeta, separators=(",", ":"))[:28000],
                "location": {"sheetId": i},
                "visibility": "DOCUMENT"}}})

    tabmeta = {t.get("name", f"Sheet{i+1}"): c.tabmeta for i, (t, c) in enumerate(zip(tabs, compilers))}
    return create_body, requests, warnings, tabmeta




def _request_extents(requests):
    """Walk requests collecting per-sheet max (rows, cols) touched by any
    GridRange, GridCoordinate, dimension range, or updateCells payload."""
    ext = {}

    def bump(sid, rows=None, cols=None):
        e = ext.setdefault(sid, [0, 0])
        if rows is not None:
            e[0] = max(e[0], rows)
        if cols is not None:
            e[1] = max(e[1], cols)

    def walk(obj):
        if isinstance(obj, dict):
            if "updateCells" in obj:
                u = obj["updateCells"]
                start = u.get("start")
                if start is not None:
                    width = max((len(r.get("values", [])) for r in u.get("rows", [])), default=0)
                    bump(start.get("sheetId", 0),
                         rows=start.get("rowIndex", 0) + len(u.get("rows", [])),
                         cols=start.get("columnIndex", 0) + width)
            if "sheetId" in obj and isinstance(obj.get("sheetId"), int):
                sid = obj["sheetId"]
                for key, kind in (("endRowIndex", "r"), ("startRowIndex", "r+"),
                                  ("rowIndex", "r+"), ("endColumnIndex", "c"),
                                  ("startColumnIndex", "c+"), ("columnIndex", "c+")):
                    if key in obj and isinstance(obj[key], int):
                        v = obj[key] + (1 if kind.endswith("+") else 0)
                        bump(sid, rows=v if kind.startswith("r") else None,
                             cols=v if kind.startswith("c") else None)
                if obj.get("dimension") == "ROWS" and "endIndex" in obj:
                    bump(sid, rows=obj["endIndex"])
                if obj.get("dimension") == "COLUMNS" and "endIndex" in obj:
                    bump(sid, cols=obj["endIndex"])
            for v in obj.values():
                walk(v)
        elif isinstance(obj, list):
            for v in obj:
                walk(v)

    walk(requests)
    return ext

def _normalize_legacy_tab(tab, warnings):
    """Accept legacy v1 format ({name, data, frozenRows,...}) by wrapping into a table block."""
    if "blocks" in tab:
        return tab
    data = tab.get("data")
    if not data:
        return {**tab, "blocks": []}
    warnings.append(f"tab {tab.get('name')}: legacy v1 spec auto-converted to a table block "
                    "(consider typed columns for full styling)")
    headers = data[0]
    rows = data[1:]
    columns = [{"header": str(h), "type": _guess_type(str(h), [r[i] if i < len(r) else None for r in rows])}
               for i, h in enumerate(headers)]
    return {"name": tab.get("name"), "tabColor": tab.get("tabColor"),
            "frozenRows": tab.get("frozenRows", 1),
            "blocks": [{"type": "table", "name": tab.get("name", "Data"),
                        "columns": columns, "rows": rows}]}


_CURRENCY_HDR = re.compile(r"spend|cost|revenue|price|budget|cpa|cpc|cpm|aov|payout|fee|profit|sales", re.I)
_PERCENT_HDR = re.compile(r"\brate\b|ctr|cvr|%|share|margin|pct", re.I)
_RATIO_HDR = re.compile(r"roas|multiple|\bx\b", re.I)
_DATE_HDR = re.compile(r"date|day|week|month", re.I)
_INT_HDR = re.compile(r"orders|units|qty|count|clicks|impressions|purchases|sessions|adds", re.I)


def _guess_type(header, values):
    if _RATIO_HDR.search(header):
        return "ratio"
    if _CURRENCY_HDR.search(header):
        return "currency"
    if _PERCENT_HDR.search(header):
        return "percent"
    if _DATE_HDR.search(header):
        sample = next((v for v in values if v not in (None, "")), None)
        if sample is not None:
            try:
                _date_serial(str(sample))
                return "date"
            except (ValueError, TypeError):
                pass
    if _INT_HDR.search(header):
        return "integer"
    nums = 0
    total = 0
    for v in values[:50]:
        if v in (None, ""):
            continue
        total += 1
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            nums += 1
        else:
            s = str(v).replace(",", "").lstrip("$").rstrip("%")
            try:
                float(s)
                nums += 1
            except ValueError:
                pass
    if total and nums / total > 0.8:
        return "number"
    return "text"


def _cells_to_update_requests(compiler):
    """Convert sparse cell rows into updateCells requests over contiguous
    OWNED runs only — never pad gaps with {}, which would clear existing
    values/formats/notes when applied to a populated spreadsheet."""
    reqs = []
    if not compiler.cell_rows:
        return reqs
    for r in sorted(compiler.cell_rows):
        cols = compiler.cell_rows[r]
        run = []
        run_start = None
        prev = None
        for c in sorted(cols):
            if prev is not None and c != prev + 1:
                reqs.append(_update_cells_req(compiler.sheet_id, r, run_start, run))
                run = []
                run_start = None
            if run_start is None:
                run_start = c
            run.append(cols[c])
            prev = c
        if run:
            reqs.append(_update_cells_req(compiler.sheet_id, r, run_start, run))
    return _merge_adjacent_updatecells(reqs)


def _update_cells_req(sheet_id, row, col_start, values):
    return {"updateCells": {
        "rows": [{"values": values}],
        "fields": "userEnteredValue,userEnteredFormat,note,textFormatRuns",
        "start": {"sheetId": sheet_id, "rowIndex": row, "columnIndex": col_start}}}


def _merge_adjacent_updatecells(reqs):
    """Merge updateCells requests on consecutive rows with same start column & width."""
    merged = []
    for req in reqs:
        u = req["updateCells"]
        if merged:
            prev = merged[-1]["updateCells"]
            same_col = prev["start"]["columnIndex"] == u["start"]["columnIndex"]
            same_sheet = prev["start"]["sheetId"] == u["start"]["sheetId"]
            same_width = len(prev["rows"][0]["values"]) == len(u["rows"][0]["values"])
            contiguous = prev["start"]["rowIndex"] + len(prev["rows"]) == u["start"]["rowIndex"]
            if same_col and same_sheet and same_width and contiguous:
                prev["rows"].extend(u["rows"])
                continue
        merged.append(req)
    return merged


def _dimension_requests(sheet_id, compiler, tab):
    reqs = []
    explicit = tab.get("columnWidths") or {}
    for col_letter, width in explicit.items():
        idx = _letter_to_idx(col_letter)
        compiler.col_px[idx] = int(width)
    # contiguous runs of same width
    for idx in sorted(compiler.col_px):
        reqs.append({"updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "COLUMNS",
                      "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": compiler.col_px[idx]}, "fields": "pixelSize"}})
    for idx in sorted(compiler.row_px):
        reqs.append({"updateDimensionProperties": {
            "range": {"sheetId": sheet_id, "dimension": "ROWS",
                      "startIndex": idx, "endIndex": idx + 1},
            "properties": {"pixelSize": compiler.row_px[idx]}, "fields": "pixelSize"}})
    return _merge_dimension_runs(reqs)


def _merge_dimension_runs(reqs):
    merged = []
    for req in reqs:
        u = req["updateDimensionProperties"]
        if merged:
            prev = merged[-1]["updateDimensionProperties"]
            if (prev["range"]["sheetId"] == u["range"]["sheetId"]
                    and prev["range"]["dimension"] == u["range"]["dimension"]
                    and prev["range"]["endIndex"] == u["range"]["startIndex"]
                    and prev["properties"]["pixelSize"] == u["properties"]["pixelSize"]):
                prev["range"]["endIndex"] = u["range"]["endIndex"]
                continue
        merged.append(req)
    return merged


# ============================================================
# Entry points (called from google_workspace.py)
# ============================================================

def build_native(sheets_svc, drive_svc, spec, title=None, folder=None,
                 link_share=False, dry_run=False, themes_dir=None,
                 share_org=None, link_share_fn=None):
    if title:
        spec = {**spec, "title": title}
    create_body, requests, warnings, tabmeta = compile_spreadsheet(spec, themes_dir)
    if dry_run:
        return {"dryRun": True, "createBody": create_body,
                "requestCount": len(requests), "requests": requests,
                "warnings": warnings}
    created = sheets_svc.spreadsheets().create(
        body=create_body, fields="spreadsheetId,spreadsheetUrl").execute()
    sid = created["spreadsheetId"]
    if requests:
        _batch_update_chunked(sheets_svc, sid, requests)
    if folder:
        f = drive_svc.files().get(fileId=sid, fields="parents", supportsAllDrives=True).execute()
        drive_svc.files().update(fileId=sid, addParents=folder,
                                 removeParents=",".join(f.get("parents", [])),
                                 supportsAllDrives=True, fields="id").execute()
    if share_org:
        share_org(sid)
    if link_share and link_share_fn:
        link_share_fn(sid)
    return {"spreadsheetId": sid, "url": created.get("spreadsheetUrl"),
            "tabs": list(tabmeta.keys()), "requestCount": len(requests),
            "warnings": warnings}


def _batch_update_chunked(sheets_svc, sid, requests, chunk=400):
    replies = []
    for i in range(0, len(requests), chunk):
        resp = sheets_svc.spreadsheets().batchUpdate(
            spreadsheetId=sid, body={"requests": requests[i:i + chunk]}).execute()
        replies.extend(resp.get("replies", []))
    return replies


def apply_spec(sheets_svc, spreadsheet_id, spec, dry_run=False, themes_dir=None):
    """Apply spec blocks to an existing spreadsheet (adds tabs as needed)."""
    warnings = []
    theme = resolve_theme(spec.get("theme"), themes_dir)
    meta = sheets_svc.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        fields="sheets(properties(sheetId,title,gridProperties),tables(name))").execute()
    existing = {s["properties"]["title"]: s["properties"] for s in meta.get("sheets", [])}
    tab_ids = {name: p["sheetId"] for name, p in existing.items()}
    used_table_names = {t.get("name") for s in meta.get("sheets", [])
                        for t in s.get("tables", []) if t.get("name")}
    requests = []
    next_id = max(list(tab_ids.values()) + [0]) + 100

    tabs = [_normalize_legacy_tab(t, warnings) for t in (spec.get("tabs") or [])]
    for tab in tabs:
        name = tab.get("name", "Sheet1")
        if name not in tab_ids:
            sid = next_id
            next_id += 1
            grid = {"rowCount": 200, "columnCount": 26}
            if tab.get("hideGridlines"):
                grid["hideGridlines"] = True
            requests.append({"addSheet": {"properties": {
                "sheetId": sid, "title": name, "gridProperties": grid}}})
            tab_ids[name] = sid

    for tab in tabs:
        name = tab.get("name", "Sheet1")
        sid = tab_ids[name]
        if not tab.get("startCell") and name in existing and not tab.get("overwrite"):
            # append below existing content — scan the WHOLE used range, not
            # just column A, so sparse first columns can't cause overwrites
            vals = sheets_svc.spreadsheets().values().get(
                spreadsheetId=spreadsheet_id, range=f"'{name}'").execute().get("values", [])
            last = len(vals)
            tab = {**tab, "startCell": f"A{last + 2}" if last else "A1"}
        c = TabCompiler(tab, sid, theme, warnings, tab_ids, used_table_names).compile()
        tab_requests = (_cells_to_update_requests(c) + c.requests + c.post_requests
                        + _dimension_requests(sid, c, tab))
        # grow existing grid when any emitted range exceeds it
        if name in existing:
            ext = _request_extents(tab_requests).get(sid)
            gp = existing[name].get("gridProperties", {})
            if ext:
                need_rows = ext[0] + 2
                need_cols = ext[1] + 1
                grid_updates = {}
                if need_rows > gp.get("rowCount", 1000):
                    grid_updates["rowCount"] = need_rows
                if need_cols > gp.get("columnCount", 26):
                    grid_updates["columnCount"] = need_cols
                if grid_updates:
                    requests.append({"updateSheetProperties": {
                        "properties": {"sheetId": sid,
                                       "gridProperties": grid_updates},
                        "fields": ",".join(f"gridProperties.{k}" for k in grid_updates)}})
        requests.extend(tab_requests)
        if c.tabmeta.get("columns"):
            requests.extend(_metadata_requests(sheets_svc, spreadsheet_id, sid,
                                               c.tabmeta, warnings))

    if dry_run:
        return {"dryRun": True, "requestCount": len(requests),
                "requests": requests, "warnings": warnings}
    if requests:
        _batch_update_chunked(sheets_svc, spreadsheet_id, requests)
    return {"spreadsheetId": spreadsheet_id, "applied": [t.get("name") for t in tabs],
            "requestCount": len(requests), "warnings": warnings}




def _metadata_requests(sheets_svc, spreadsheet_id, sid, tabmeta, warnings):
    """Upsert gog.tabspec metadata for a sheet: update in place when it
    exists, create otherwise. Never truncates mid-JSON — trims optional
    detail instead, or skips with a warning."""
    payload = json.dumps(tabmeta, separators=(",", ":"))
    if len(payload) > 28000:
        slim = dict(tabmeta)
        slim["columns"] = [{k: v for k, v in col.items() if k in ("header", "type", "formula")}
                           for col in (tabmeta.get("columns") or [])]
        slim.pop("tables", None)
        payload = json.dumps(slim, separators=(",", ":"))
    if len(payload) > 28000:
        warnings.append("tabspec metadata too large; skipping persistence")
        return []
    meta_id = None
    try:
        resp = sheets_svc.spreadsheets().developerMetadata().search(
            spreadsheetId=spreadsheet_id,
            body={"dataFilters": [{"developerMetadataLookup": {
                "metadataKey": METADATA_KEY,
                "metadataLocation": {"sheetId": sid}}}]}).execute()
        items = resp.get("matchedDeveloperMetadata", [])
        if items:
            meta_id = items[0]["developerMetadata"].get("metadataId")
    except Exception as exc:
        warnings.append(f"metadata lookup failed ({exc!r}); creating fresh entry")
    body = {"metadataKey": METADATA_KEY, "metadataValue": payload,
            "location": {"sheetId": sid}, "visibility": "DOCUMENT"}
    if meta_id:
        body["metadataId"] = meta_id
        return [{"updateDeveloperMetadata": {
            "dataFilters": [{"developerMetadataLookup": {
                "metadataId": meta_id}}],
            "developerMetadata": body,
            "fields": "metadataValue"}}]
    return [{"createDeveloperMetadata": {"developerMetadata": body}}]

def _get_tabspec_metadata(sheets_svc, spreadsheet_id, sheet_id):
    try:
        resp = sheets_svc.spreadsheets().developerMetadata().search(
            spreadsheetId=spreadsheet_id,
            body={"dataFilters": [{"developerMetadataLookup": {
                "metadataKey": METADATA_KEY,
                "metadataLocation": {"sheetId": sheet_id}}}]}).execute()
        items = resp.get("matchedDeveloperMetadata", [])
        if items:
            return json.loads(items[0]["developerMetadata"]["metadataValue"])
    except Exception:
        pass
    return None


def append_rows(sheets_svc, spreadsheet_id, sheet_name, data_rows, dry_run=False,
                table_name=None):
    """Typed append with full formatting hygiene: inherit formats, extend
    tables/banding, re-fill formula columns, keep totals intact."""
    warnings = []
    meta = sheets_svc.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        fields="sheets(properties(sheetId,title,gridProperties),tables,bandedRanges)").execute()
    sheet = next((s for s in meta.get("sheets", [])
                  if s["properties"]["title"] == sheet_name), None)
    if sheet is None:
        raise ValueError(f"Sheet {sheet_name!r} not found")
    sid = sheet["properties"]["sheetId"]
    tabspec = _get_tabspec_metadata(sheets_svc, spreadsheet_id, sid) or {}
    columns = tabspec.get("columns")

    # locate the target table explicitly — never guess among several
    tables = sheet.get("tables", [])
    table = None
    if table_name:
        table = next((t for t in tables if t.get("name") == table_name), None)
        if table is None:
            raise ValueError(f"Table {table_name!r} not found on {sheet_name!r} "
                             f"(has: {[t.get('name') for t in tables]})")
    elif len(tables) == 1:
        table = tables[0]
    elif len(tables) > 1:
        raise ValueError(f"Sheet {sheet_name!r} has {len(tables)} tables — pass --table "
                         f"(one of: {[t.get('name') for t in tables]})")
    # per-table schema from metadata when available
    if table is not None:
        for tm in tabspec.get("tables", []):
            if tm.get("name") == table.get("name") and tm.get("columns"):
                columns = tm["columns"]
                break
    if table:
        body_end = table["range"]["endRowIndex"]  # exclusive, 0-based
        start_col = table["range"]["startColumnIndex"]
        n_cols = table["range"]["endColumnIndex"] - start_col
    else:
        start_col = tabspec.get("startCol", 0)
        n_cols = len(columns) if columns else max(len(r) for r in data_rows)
        grid_rows = sheet["properties"]["gridProperties"].get("rowCount", 1000)
        col_letter = _col_letter(start_col)
        vals = sheets_svc.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id,
            range=f"'{sheet_name}'!{col_letter}1:{col_letter}{grid_rows}",
            majorDimension="COLUMNS").execute().get("values", [[]])
        occupied = len(vals[0]) if vals and vals[0] else 1
        body_end = occupied - (1 if tabspec.get("hasTotals") else 0)

    n_new = len(data_rows)
    requests = [{"insertDimension": {
        "range": {"sheetId": sid, "dimension": "ROWS",
                  "startIndex": body_end, "endIndex": body_end + n_new},
        "inheritFromBefore": True}}]

    colmap = {}
    if columns:
        colmap = {c["header"]: start_col + i for i, c in enumerate(columns)}
    rows_payload = []
    for ri, row in enumerate(data_rows):
        values = []
        for ci in range(n_cols):
            ctype = columns[ci]["type"] if columns and ci < len(columns) else None
            formula = columns[ci].get("formula") if columns and ci < len(columns) else None
            if formula:
                f = _sub_tokens(formula, row=body_end + ri + 1, colmap=colmap,
                                body_first=(tabspec.get("bodyFirstRow") or 2),
                                body_last=body_end + n_new)
                if re.search(r"\{(row|col|colrange|firstrow|lastrow)[:}]", f):
                    raise ValueError(f"unresolved formula token in {f!r}")
                values.append({"userEnteredValue": {"formulaValue": f}})
                continue
            val = None
            if isinstance(row, dict):
                if columns and ci < len(columns):
                    val = row.get(columns[ci]["header"])
            elif ci < len(row):
                val = row[ci]
            uev = _coerce_value(val, ctype, warnings, f"append[{ri}][{ci}]")
            values.append({"userEnteredValue": uev} if uev else {})
        rows_payload.append({"values": values})
    requests.append({"updateCells": {
        "rows": rows_payload, "fields": "userEnteredValue",
        "start": {"sheetId": sid, "rowIndex": body_end, "columnIndex": start_col}}})

    if table:
        new_range = dict(table["range"])
        new_range["endRowIndex"] = body_end + n_new
        requests.append({"updateTable": {
            "table": {"tableId": table["tableId"], "range": new_range},
            "fields": "range"}})

    # Extend bounded conditional-format rules that ended exactly at the old body end
    try:
        cf_meta = sheets_svc.spreadsheets().get(
            spreadsheetId=spreadsheet_id,
            fields="sheets(properties(sheetId),conditionalFormats)").execute()
        for s in cf_meta.get("sheets", []):
            if s.get("properties", {}).get("sheetId") != sid:
                continue
            for idx, rule in enumerate(s.get("conditionalFormats", [])):
                rngs = rule.get("ranges", [])
                if rngs and all(r.get("endRowIndex") == body_end for r in rngs):
                    new_rule = copy.deepcopy(rule)
                    for r in new_rule["ranges"]:
                        r["endRowIndex"] = body_end + n_new
                    requests.append({"updateConditionalFormatRule": {
                        "sheetId": sid, "index": idx, "rule": new_rule}})
    except Exception as exc:
        warnings.append(f"could not extend conditional formats: {exc!r}")
    else:
        for band in sheet.get("bandedRanges", []):
            br = band.get("range", {})
            if br.get("endRowIndex") == body_end:
                nb = dict(br)
                nb["endRowIndex"] = body_end + n_new
                requests.append({"updateBanding": {
                    "bandedRange": {"bandedRangeId": band["bandedRangeId"], "range": nb},
                    "fields": "range"}})

    # re-fit text column widths
    if columns:
        for i, col in enumerate(columns):
            if col.get("type", "text") == "text" and not col.get("width"):
                requests.append({"autoResizeDimensions": {"dimensions": {
                    "sheetId": sid, "dimension": "COLUMNS",
                    "startIndex": start_col + i, "endIndex": start_col + i + 1}}})

    if dry_run:
        return {"dryRun": True, "requestCount": len(requests),
                "requests": requests, "warnings": warnings}
    _batch_update_chunked(sheets_svc, spreadsheet_id, requests)
    return {"spreadsheetId": spreadsheet_id, "sheet": sheet_name,
            "appended": n_new, "atRow": body_end + 1,
            "formatting": "inherited+extended", "warnings": warnings}


def restyle(sheets_svc, spreadsheet_id, sheet_name=None, theme_input=None,
            as_table=False, dry_run=False, themes_dir=None):
    """Full design pass over existing tab(s): infer column types, apply
    header style, banding/table, number formats, widths, freeze, filter."""
    warnings = []
    theme = resolve_theme(theme_input, themes_dir)
    pal = theme["palette"]
    meta = sheets_svc.spreadsheets().get(
        spreadsheetId=spreadsheet_id,
        fields="sheets(properties(sheetId,title,gridProperties),tables,bandedRanges)").execute()
    sheets = meta.get("sheets", [])
    if sheet_name:
        sheets = [s for s in sheets if s["properties"]["title"] == sheet_name]
        if not sheets:
            raise ValueError(f"Sheet {sheet_name!r} not found")
    all_requests = []
    styled = []
    for sheet in sheets:
        props = sheet["properties"]
        sid = props["sheetId"]
        name = props["title"]
        resp = sheets_svc.spreadsheets().values().get(
            spreadsheetId=spreadsheet_id, range=f"'{name}'",
            valueRenderOption="UNFORMATTED_VALUE").execute()
        values = resp.get("values", [])
        if not values or not values[0]:
            continue
        headers = [str(h) for h in values[0]]
        body = values[1:]
        n_cols = len(headers)
        columns = []
        for i, h in enumerate(headers):
            col_vals = [r[i] if i < len(r) else None for r in body]
            columns.append({"header": h, "type": _guess_type(h, col_vals)})

        # header style
        header_fmt = {"textFormat": _text_format(theme, 10, True, color="#FFFFFF"),
                      "backgroundColorStyle": _cs(pal["primary"]),
                      "verticalAlignment": "MIDDLE", "wrapStrategy": "WRAP",
                      "padding": _pad(left=6, right=6)}
        all_requests.append({"repeatCell": {
            "range": _grid_range(sid, 0, 0, 0, n_cols - 1),
            "cell": {"userEnteredFormat": header_fmt},
            "fields": "userEnteredFormat(textFormat,backgroundColorStyle,verticalAlignment,wrapStrategy,padding)"}})
        # per-column type formats
        for i, col in enumerate(columns):
            nf_key, align, width = COLUMN_TYPE_DEFAULTS.get(col["type"], (None, "LEFT", None))
            fmt = {"horizontalAlignment": align,
                   "textFormat": _text_format(theme, 10)}
            nfd = _number_format(nf_key)
            if nfd:
                fmt["numberFormat"] = nfd
            all_requests.append({"repeatCell": {
                "range": _grid_range(sid, 1, i, c2=i, open_rows=True),
                "cell": {"userEnteredFormat": fmt},
                "fields": "userEnteredFormat(horizontalAlignment,textFormat,numberFormat)"}})
            if width:
                all_requests.append({"updateDimensionProperties": {
                    "range": {"sheetId": sid, "dimension": "COLUMNS",
                              "startIndex": i, "endIndex": i + 1},
                    "properties": {"pixelSize": width}, "fields": "pixelSize"}})
            else:
                all_requests.append({"autoResizeDimensions": {"dimensions": {
                    "sheetId": sid, "dimension": "COLUMNS",
                    "startIndex": i, "endIndex": i + 1}}})

        last_row = len(values) - 1  # 0-based last occupied
        has_native_table = bool(sheet.get("tables"))
        if as_table and not has_native_table:
            col_props = [{"columnIndex": i, "columnName": col["header"],
                          "columnType": TABLE_COLUMN_TYPES.get(col["type"], "TEXT")}
                         for i, col in enumerate(columns)]
            all_requests.append({"addTable": {"table": {
                "name": _safe_table_name(name),
                "range": _grid_range(sid, 0, 0, last_row, n_cols - 1),
                "rowsProperties": {
                    "headerColorStyle": _cs(pal["primary"]),
                    "firstBandColorStyle": _cs(pal["bg"]),
                    "secondBandColorStyle": _cs(pal["surface"])},
                "columnProperties": col_props}}})
        elif not has_native_table:
            for band in sheet.get("bandedRanges", []):
                all_requests.append({"deleteBanding": {"bandedRangeId": band["bandedRangeId"]}})
            all_requests.append({"addBanding": {"bandedRange": {
                "range": _grid_range(sid, 0, 0, last_row, n_cols - 1),
                "rowProperties": {
                    "headerColorStyle": _cs(pal["primary"]),
                    "firstBandColorStyle": _cs(pal["bg"]),
                    "secondBandColorStyle": _cs(pal["surface"])}}}})
            all_requests.append({"setBasicFilter": {"filter": {
                "range": _grid_range(sid, 0, 0, last_row, n_cols - 1)}}})

        all_requests.append({"updateSheetProperties": {
            "properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 1}},
            "fields": "gridProperties.frozenRowCount"}})
        all_requests.append({"updateDimensionProperties": {
            "range": {"sheetId": sid, "dimension": "ROWS", "startIndex": 0, "endIndex": 1},
            "properties": {"pixelSize": HEADER_ROW_PX}, "fields": "pixelSize"}})

        tabmeta = {"columns": columns, "headerRow": 1, "bodyFirstRow": 2,
                   "startCol": 0, "hasTotals": False, "tables": []}
        all_requests.extend(_metadata_requests(sheets_svc, spreadsheet_id, sid,
                                               tabmeta, warnings))
        styled.append({"sheet": name, "columns": [(c["header"], c["type"]) for c in columns]})

    if dry_run:
        return {"dryRun": True, "requestCount": len(all_requests),
                "requests": all_requests, "styled": styled, "warnings": warnings}
    if all_requests:
        _batch_update_chunked(sheets_svc, spreadsheet_id, all_requests)
    return {"spreadsheetId": spreadsheet_id, "styled": styled,
            "requestCount": len(all_requests), "warnings": warnings}


def qa_export(sheets_svc, drive_svc, spreadsheet_id, output_dir):
    """Export the spreadsheet to PDF then PNG-per-page for vision QA."""
    import pathlib
    import subprocess
    out = pathlib.Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)
    pdf_path = out / "spreadsheet.pdf"
    data = drive_svc.files().export(fileId=spreadsheet_id,
                                    mimeType="application/pdf").execute()
    pdf_path.write_bytes(data)
    subprocess.run(["pdftoppm", "-r", "110", "-png", str(pdf_path), str(out / "page")],
                   check=True)
    pages = sorted(str(p) for p in out.glob("page-*.png"))
    return {"pdf": str(pdf_path), "pages": pages}
