"""
BBS Transformer by JK - Converts Armabeton XLS (Nomenclature) to
English Bar Bending Schedule XLSX.

Usage:
  python bbs_transformer.py                   <- GUI
  python bbs_transformer.py src.xls out.xlsx  <- CLI

Sketch options:
  - Default: preserve sketch aspect ratio and center it in the SKETCH cell.
  - Exact fit: stretch the sketch to the full SKETCH cell when requested.

This version keeps the previous workbook format but makes the sketch-placement
options explicit and easier to follow in the CLI, batch flow, and GUI.

V59: EVL no-coupler output now removes the reference coupler borders/styles,
and zero-only source coupler templates are treated as no coupler data.
"""

import re, sys, os, threading, base64, tempfile, hashlib
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import TwoCellAnchor, OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from io import BytesIO

# ── styles ──────────────────────────────────────────────────────────────────
T = Side(style="thin")
ALL_T = Border(left=T, right=T, top=T, bottom=T)

FONT_C11  = dict(name="Calibri", size=11)
FONT_A9B  = dict(name="Arial",   size=9,  bold=True)
FONT_A10R = dict(name="Arial",   size=10, bold=True, color="FFFF0000")
FONT_A10  = dict(name="Arial",   size=10)

FILL_GREY = PatternFill("solid", fgColor="FFC0C0C0")
FILL_DARK = PatternFill("solid", fgColor="FF808080")

CTR  = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left",   vertical="center")

# ── Layout (NO gap column):
#   A          = label           (col 1)
#   B:L merged = value           (cols 2-12)
#   M:N merged = right label     (cols 13-14)
#   O          = right value     (col 15)
#   P+         = dark grey (hidden area)
#
# Data columns shift to use A-O for BBS table (same 15 cols)

COL_WIDTHS = {
    "A": 20,    # label
    "B": 50,    # value (merged B:L — wide enough for long names)
    "C": 0.5, "D": 0.5, "E": 0.5, "F": 0.5,
    "G": 0.5, "H": 0.5, "I": 0.5, "J": 0.5,
    "K": 0.5, "L": 0.5,
    "M": 22,    # right label
    "N": 0.5,   # right label overflow (merged with M)
    "O": 14,    # right value
}

# BBS data table columns (target Armabeton-style English layout)
# A:Q are the visible BBS table, P/R/S are kept hidden to match the source workbook structure.
BBS_COL_WIDTHS = {
    "A": 19.86, "B": 11.00, "C": 9.71,  "D": 12.57, "E": 9.71,
    "F": 12.57, "G": 13.00, "H": 15.29, "I": 16.71, "J": 10.71,
    "K": 13.00, "L": 13.00, "M": 13.00, "N": 13.00, "O": 29.43,
    "P": 13.43, "Q": 42.00, "R": 20.29, "S": 8.14,
}

BBS_COL_HDRS = [
    "MARK", "DIAMETER", "NO. IN EACH", "NO. OF ELEMENTS", "TOTAL NO. OF BARS",
    "SPACING ", "SHAPE CODE", '"A"', '"B"', '"C"', '"D"', '"E"', '"F"', '"G"',
    "TOTAL LENGTH", "TOTAL LENGTH", "SKETCH", "ARMACAD LENGTH",
]

SUPPORT_SHEETS_TO_COPY = []  # No support sheets are copied into the output


# ── sketch ──────────────────────────────────────────────────────────────────
def _numval(v):
    try: return float(str(v).split("->")[0].strip())
    except: return 0

def draw_sketch(dims, bar_type=None, total_len=None):
    """
    Draw a schematic bar sketch for GUI preview and for generated Excel sketches.

    v10 note:
    - Better orientation for stirrups/U-bars and crank bars.
    - Rounded bends instead of sharp staircase-only shapes.
    - Schematic scaling for bars with very uneven dimensions, so hooks stay visible.
    - Keeps the old call signature: draw_sketch(dims) still works.
    - Detects closed stirrups such as bar 451 (A/B/C with C as hook length).
    """
    try:
        from PIL import Image as PI, ImageDraw as PD, ImageFont as PF
    except ImportError:
        return None

    W, H = 600, 220
    SCALE_AA = 3  # antialiasing for smoother fillet-like bends
    img = PI.new("RGBA", (W*SCALE_AA, H*SCALE_AA), (255, 255, 255, 0))
    draw = PD.Draw(img)
    RED = (200, 0, 0, 255)
    GREY = (75, 75, 75, 190)
    lw = 5 * SCALE_AA
    PAD_L = 55 * SCALE_AA; PAD_R = 35 * SCALE_AA
    PAD_T = 34 * SCALE_AA; PAD_B = 32 * SCALE_AA

    try:
        font = PF.truetype("arial.ttf", 18*SCALE_AA)
    except Exception:
        try:
            font = PF.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 18*SCALE_AA)
        except Exception:
            font = PF.load_default()

    def tw(text):
        bb = draw.textbbox((0, 0), text, font=font)
        return bb[2]-bb[0], bb[3]-bb[1]

    def num(k):
        return _numval(dims.get(k, 0))

    def label_text(k):
        return f"{k}={dims.get(k, '')}" if dims.get(k, '') not in (None, "") else k

    keys = [k for k in ["A", "B", "C", "D", "E"] if k in dims]
    n = len(keys)
    nv = {k: max(1.0, num(k)) for k in keys}

    # Helpers -----------------------------------------------------------------
    def schematic_lengths(vals, min_len=0.28, max_len=2.6):
        """Compress extreme lengths so small hooks stay visible in preview."""
        vals = [max(1.0, float(v)) for v in vals]
        m = max(vals) if vals else 1.0
        # sqrt compression keeps proportions but avoids 8000-mm segment hiding 230-mm hooks
        return [min(max_len, max(min_len, (v/m)**0.5 * max_len)) for v in vals]

    def fit_points(points):
        xs = [p[0] for p in points]; ys = [p[1] for p in points]
        minx, maxx = min(xs), max(xs); miny, maxy = min(ys), max(ys)
        ww = max(0.001, maxx-minx); hh = max(0.001, maxy-miny)
        avail_w = W*SCALE_AA - PAD_L - PAD_R
        avail_h = H*SCALE_AA - PAD_T - PAD_B
        s = min(avail_w/ww, avail_h/hh)
        # avoid giant zoom on tiny/schematic shapes
        s = min(s, 130*SCALE_AA)
        ox = PAD_L + (avail_w - ww*s)/2 - minx*s
        oy = PAD_T + (avail_h - hh*s)/2 - miny*s
        return [(int(ox + x*s), int(oy + y*s)) for x, y in points]

    def rounded_polyline(points, fill=RED, width=lw):
        if len(points) < 2:
            return
        try:
            draw.line(points, fill=fill, width=width, joint="curve")
        except TypeError:
            draw.line(points, fill=fill, width=width)
        # round caps/joints
        r = width // 2
        for x, y in points:
            draw.ellipse((x-r, y-r, x+r, y+r), fill=fill)

    def add_segment_label(k, p1, p2, side=1):
        x1, y1 = p1; x2, y2 = p2
        mx, my = (x1+x2)//2, (y1+y2)//2
        txt = label_text(k)
        w, h = tw(txt)
        dx, dy = x2-x1, y2-y1
        # normal offset
        if abs(dx) >= abs(dy):
            offx, offy = 0, -18*SCALE_AA if side >= 0 else 18*SCALE_AA
            ax = mx - w//2; ay = my + offy - h//2
        else:
            offx, offy = -26*SCALE_AA if side >= 0 else 26*SCALE_AA, 0
            ax = mx + offx - w//2; ay = my + offy - h//2
        ax = max(2*SCALE_AA, min(ax, W*SCALE_AA-w-2*SCALE_AA))
        ay = max(2*SCALE_AA, min(ay, H*SCALE_AA-h-2*SCALE_AA))
        draw.text((ax, ay), txt, fill=RED, font=font)

    def render(path, label_segments=None, label_sides=None):
        """Fit a schematic polyline to the preview canvas and label its segments.

        label_segments is a list like [("A", 0), ("B", 1)], where the
        second value is the index of the segment between fitted points. This
        small helper was added so every generated shape uses the same scaling,
        rounded bend rendering, and label placement.
        """
        fitted = fit_points(path)
        rounded_polyline(fitted)
        label_segments = label_segments or []
        label_sides = label_sides or {}
        for key, seg_idx in label_segments:
            if 0 <= seg_idx < len(fitted) - 1:
                add_segment_label(key, fitted[seg_idx], fitted[seg_idx+1], label_sides.get(key, 1))

    def looks_like_closed_stirrup(A, B, Cc):
        """Closed stirrups in Armabeton often come as A=width, B=height, C=hook.
        Example bar 451: A=225, B=210, C=160, total length around 1106.
        The total length is much bigger than A+B+C because the closed link uses
        both sides of the rectangle plus hooks/bend allowances.
        """
        try:
            tl = float(total_len) if total_len not in (None, "", 0) else 0.0
        except Exception:
            tl = 0.0
        dim_sum = A + B + Cc
        # Closed links/stirrups usually have A and B as the box sides and C as
        # a hook/overlap. The reported total length is therefore closer to the
        # full perimeter plus hook allowance than to A+B+C.
        hook_reasonable = Cc <= max(A, B) * 0.95 and Cc >= min(A, B) * 0.35
        compact_link = max(A, B) <= 900 and min(A, B) <= 650
        perimeter_hint = (2*A + 2*B) * 0.85 <= tl <= (2*A + 2*B + 2*Cc) * 1.25 if tl else False
        strong_total_hint = tl > dim_sum * 1.45 if tl else False
        near_square_link = 0.45 <= A / max(B, 1.0) <= 2.25
        return hook_reasonable and compact_link and near_square_link and (perimeter_hint or strong_total_hint)

    def render_closed_stirrup():
        # A = horizontal clear width, B = vertical clear height, C = diagonal hook.
        A = nv.get("A", 1.0); B = nv.get("B", 1.0)
        ratio = max(0.55, min(2.2, (A / max(B, 1.0))))
        rw = min(3.15, max(2.25, 2.65 * ratio**0.35))
        rh = min(1.65, max(1.05, rw / max(ratio, 0.70)))
        pts = fit_points([(0, 0), (rw, rh)])
        x1, y1 = pts[0]; x2, y2 = pts[1]
        if y2 < y1:
            y1, y2 = y2, y1
        radius = max(12*SCALE_AA, min((x2-x1)//6, (y2-y1)//3))
        try:
            draw.rounded_rectangle((x1, y1, x2, y2), radius=radius, outline=RED, width=lw)
        except Exception:
            rounded_polyline([(x1+radius,y1),(x2-radius,y1),(x2,y1+radius),(x2,y2-radius),(x2-radius,y2),(x1+radius,y2),(x1,y2-radius),(x1,y1+radius),(x1+radius,y1)])

        # Two small diagonal stirrup hooks near upper-left, kept inside the link.
        hlen = min((x2-x1)*0.22, (y2-y1)*0.46)
        p1 = (int(x1 + (x2-x1)*0.10), int(y1 + (y2-y1)*0.05))
        p2 = (int(p1[0] + hlen*0.58), int(p1[1] + hlen*0.95))
        p3 = (int(x1 + (x2-x1)*0.04), int(y1 + (y2-y1)*0.26))
        p4 = (int(p3[0] + hlen*0.56), int(p3[1] + hlen*0.58))
        rounded_polyline([p1, p2])
        rounded_polyline([p3, p4])

        # Labels: A in the body, B to the right, C by the hook.
        def draw_label(txt, x, y):
            w, h = tw(txt)
            draw.text((max(2*SCALE_AA, min(int(x-w/2), W*SCALE_AA-w-2*SCALE_AA)),
                       max(2*SCALE_AA, min(int(y-h/2), H*SCALE_AA-h-2*SCALE_AA))), txt, fill=RED, font=font)
        draw_label(label_text("A"), (x1+x2)//2, (y1+y2)//2 + 8*SCALE_AA)
        draw_label(label_text("B"), x2 + 22*SCALE_AA, (y1+y2)//2)
        draw_label(label_text("C"), x1 + (x2-x1)*0.22, y1 + (y2-y1)*0.18)

    # Shape builders -----------------------------------------------------------
    if n == 0:
        y = H*SCALE_AA // 2
        rounded_polyline([(PAD_L, y), (W*SCALE_AA-PAD_R, y)])

    elif n == 1:
        render([(0, 0), (3.2, 0)], [("A", 0)])

    elif n == 2:
        A, B = nv["A"], nv["B"]
        la, lb = schematic_lengths([A, B], max_len=3.0)
        # Common hooked longitudinal bar: short A hook + long B run.
        if A <= B * 0.55:
            path = [(0, -la), (0, 0), (lb, 0)]
            render(path, [("A", 0), ("B", 1)], {"A": 1, "B": -1})
        elif B <= A * 0.55:
            path = [(0, 0), (la, 0), (la, -lb)]
            render(path, [("A", 0), ("B", 1)], {"A": 1, "B": -1})
        else:
            # balanced L bar
            path = [(0, -la), (0, 0), (lb, 0)]
            render(path, [("A", 0), ("B", 1)], {"A": 1, "B": -1})

    elif n == 3:
        A, B, Cc = nv["A"], nv["B"], nv["C"]
        la, lb, lc = schematic_lengths([A, B, Cc], max_len=2.8)

        # Closed stirrup/link: A=width, B=height, C=hook length.
        # This fixes cases like bar 451, which should not preview as a step/crank bar.
        if looks_like_closed_stirrup(A, B, Cc):
            render_closed_stirrup()

        # U / stirrup style: two similar hooks/legs around a middle run.
        elif abs(A-Cc) / max(A, Cc) < 0.35 and B >= min(A, Cc) * 0.9:
            path = [(0, -la), (0, 0), (lb, 0), (lb, -lc)]
            render(path, [("A", 0), ("B", 1), ("C", 2)], {"A": 1, "B": -1, "C": -1})

        # Small top hook + vertical drop + horizontal leg.
        elif A <= B * 0.55 and Cc <= B * 1.4:
            path = [(la, -lb), (0, -lb), (0, 0), (lc, 0)]
            render(path, [("A", 0), ("B", 1), ("C", 2)], {"A": 1, "B": 1, "C": -1})

        # Long left/right legs with a small crank between them.
        elif B <= max(A, Cc) * 0.35:
            path = [(0, 0), (la, 0), (la, lb), (la+lc, lb)]
            render(path, [("A", 0), ("B", 1), ("C", 2)], {"A": 1, "B": -1, "C": -1})

        # Long tail with small hook at far end.
        elif Cc >= max(A, B) * 1.8:
            path = [(0, -la), (0, 0), (lb, 0), (lb, 0.42), (lb+lc, 0.42)]
            render(path, [("A", 0), ("B", 1), ("C", 3)], {"A": 1, "B": -1, "C": -1})

        else:
            # Generic crank/Z bar.
            path = [(0, 0), (la, 0), (la, lb), (la+lc, lb)]
            render(path, [("A", 0), ("B", 1), ("C", 2)], {"A": 1, "B": -1, "C": -1})

    elif n == 4:
        A, B, Cc, D = nv["A"], nv["B"], nv["C"], nv["D"]
        la, lb, lc, ld = schematic_lengths([A, B, Cc, D], max_len=2.7)
        c_is_variable = "->" in str(dims.get("C", ""))

        if c_is_variable or Cc >= max(A, B, D) * 1.3:
            # Cranked longitudinal bar: A hook, B drop, variable/long C run, D end hook.
            path = [(0, 0), (la, 0), (la, lb), (la+lc, lb), (la+lc, lb-ld)]
            render(path, [("A", 0), ("B", 1), ("C", 2), ("D", 3)],
                   {"A": 1, "B": -1, "C": -1, "D": -1})
        else:
            # Open stirrup / U bar: A top hook, B left leg, C bottom run, D right leg.
            # Schematic proportions prevent huge beam lengths from destroying the stirrup shape.
            path = [(-0.42, -1.05), (0, -1.05), (0, 0), (2.55, 0), (2.55, -0.95)]
            render(path, [("A", 0), ("B", 1), ("C", 2), ("D", 3)],
                   {"A": 1, "B": 1, "C": -1, "D": -1})

    else:
        # 5 dimensions: typical stirrup / open box with two top hooks.
        path = [(-0.42, -1.05), (0, -1.05), (0, 0), (2.55, 0), (2.55, -0.95), (3.00, -0.95)]
        render(path, [("A", 0), ("B", 1), ("C", 2), ("D", 3), ("E", 4)],
               {"A": 1, "B": 1, "C": -1, "D": -1, "E": 1})

    # Downsample for antialiased edges
    img = img.resize((W, H), PI.LANCZOS)
    buf = BytesIO(); img.save(buf, format="PNG"); buf.seek(0)
    return buf

def parse_nomenclature(src_path):
    """Parse Armabeton Nomenclature into one canonical BBS dataframe.

    Two source layouts are supported:

    1. Standard/OPERA layout used by the existing transformer, where the bar
       type/diameter is in column B and the dimension string is in column H.
    2. EVL/raw layout, where columns A:I already correspond to
       MARK / NO.IN EACH / NO.OF ELEMENTS / TOTAL NO. / TYPE+DIAMETER /
       TOTAL LENGTH / SPACING / SHAPE CODE / DIMENSIONS.

    The layout is detected per data row, so mixed or slightly different source
    files remain usable.
    """
    try:
        df = pd.read_excel(src_path, sheet_name="Nomenclature", engine="openpyxl", header=None)
    except Exception:
        # Some Armabeton files are XLSX content carrying a .xls extension.
        with open(src_path, "rb") as f:
            df = pd.read_excel(BytesIO(f.read()), sheet_name="Nomenclature", engine="openpyxl", header=None)

    rows = []

    def _txt(v):
        return "" if pd.isna(v) else str(v).strip()

    def _int(v, default=0):
        try:
            return int(float(str(v).strip()))
        except Exception:
            return default

    def _shape(v):
        t = _txt(v)
        if not t:
            return None
        try:
            n = float(t.replace(",", "."))
            return int(n) if n == int(n) else n
        except Exception:
            return t

    def _dims(text):
        result = {}
        for k, v in re.findall(r"([A-G])\s*=\s*([\d.]+(?:->\s*[\d.]+)?)", str(text or ""), flags=re.I):
            result[k.upper()] = v.replace(" ", "")
        return result

    for ridx, r in df.iterrows():
        v0 = r.iloc[0] if len(r) else None
        if pd.isna(v0) or not str(v0).strip().lstrip("-").replace(".0", "").isdigit():
            continue

        vals = [r.iloc[i] if i < len(r) else None for i in range(11)]

        # EVL/raw signature: column E contains T10/T16/T20... and column I
        # contains A=/B=/... dimensions.
        col_e = _txt(vals[4])
        col_i = _txt(vals[8])
        is_evl_layout = bool(re.match(r"^[A-Za-z]+\s*\d+(?:\.0+)?$", col_e)) and ("=" in col_i or _txt(vals[5]))

        if is_evl_layout:
            bar_type = col_e.replace(" ", "")
            no_in_each = _int(vals[1], 1)
            nb_elem = _int(vals[2], 0)
            nb_total = _int(vals[3], no_in_each * nb_elem)
            total_len = _int(vals[5], 0)
            spacing = vals[6] if not pd.isna(vals[6]) else ""
            shape_code = _shape(vals[7])
            dims = _dims(vals[8])
            mandrin = ""
        else:
            repere = _txt(vals[1])
            nb_elem = _int(vals[2], 0)
            no_in_each = _int(vals[3], 1)
            nb_total = _int(vals[4], no_in_each * nb_elem)
            mandrin = vals[5] if not pd.isna(vals[5]) else ""
            shape_code = _shape(vals[6])
            dims = _dims(vals[7])
            total_len = _int(vals[8], 0) if _txt(vals[8]).upper() != "VARIES" else 0
            spacing = mandrin
            bar_type = repere

        m = re.search(r"([A-Za-z]*)(\d+)", bar_type)
        bar_dia = _int(m.group(2), 0) if m else 0

        rows.append({
            "idx": _int(v0),
            "bar_type": bar_type,
            "nb_elem": nb_elem,
            "nb_steel": no_in_each,
            "nb_total": nb_total,
            "mandrin": mandrin,
            "spacing": spacing,
            "diameter": bar_dia,
            "shape_code": shape_code,
            "dims": dims,
            "total_len": total_len,
            # Drawing anchors in OOXML use zero-based row numbers. pandas ridx
            # is zero-based too, which is the same convention used by the
            # existing sketch extractor.
            "src_row": int(ridx) - 1,
            "source_layout": "EVL" if is_evl_layout else "STANDARD",
        })

    return pd.DataFrame(rows)


def _load_workbook_any_ext(path, **kwargs):
    """Load XLSX content even when Armabeton saved it with a .xls extension."""
    from openpyxl import load_workbook as _lwb
    try:
        return _lwb(path, **kwargs)
    except Exception:
        with open(path, "rb") as f:
            return _lwb(BytesIO(f.read()), **kwargs)


def parse_unit_weights(src_path):
    """Return {diameter_mm: exact_unit_weight} from the source Poids d'acier/TONNAGE sheet when present."""
    weights = {}
    fallback = {6:0.222, 8:0.395, 10:0.620, 12:0.888, 16:1.580,
                20:2.470, 25:3.854, 28:4.834, 32:6.310, 40:9.865}
    try:
        wb = _load_workbook_any_ext(src_path, data_only=False)
        sheet_name = None
        lower = {s.lower(): s for s in wb.sheetnames}
        for key in ("poids d'acier", "tonnage"):
            if key in lower:
                sheet_name = lower[key]
                break
        if sheet_name:
            ws = wb[sheet_name]
            for row in ws.iter_rows():
                dia = None
                # Source French sheet stores diameter in A; converted English sheet stores it in B.
                for cell in row[:2]:
                    try:
                        if cell.value not in (None, "") and float(cell.value) > 0:
                            dia = int(float(cell.value)); break
                    except Exception:
                        pass
                if not dia:
                    continue
                # Unit weight is column F in both source and target layouts.
                try:
                    w = row[5].value
                    if w not in (None, ""):
                        weights[dia] = float(str(w).replace(",", "."))
                except Exception:
                    pass
    except Exception:
        pass
    # Keep source values exact; only backfill missing common diameters.
    for d, w in fallback.items():
        weights.setdefault(d, w)
    return weights



def parse_source_tonnage(src_path):
    """Read source Poids d'acier/TONNAGE detail rows exactly.

    Returns {diameter: {"unshaped": m, "faceted": m, "unit_weight": kg_per_m}}.
    This is preferred by the EVL template because Armabeton may include length
    adjustments that cannot always be reconstructed exactly from visible BBS rows.
    """
    result = {}
    try:
        wb = _load_workbook_any_ext(src_path, data_only=True)
        sheet_name = None
        for name in wb.sheetnames:
            if name.strip().lower() in ("poids d'acier", "tonnage"):
                sheet_name = name
                break
        if not sheet_name:
            return result
        ws = wb[sheet_name]
        for r in range(1, min(ws.max_row, 100) + 1):
            dia = None
            # French source normally stores diameter in A; converted English in B.
            for c in (1, 2):
                try:
                    v = ws.cell(r, c).value
                    if v not in (None, "") and float(v) > 0:
                        dia = int(float(v))
                        break
                except Exception:
                    pass
            if not dia:
                continue
            try:
                # Source and output both use C/D for unshaped/faceted and F for unit weight.
                unshaped = float(ws.cell(r, 3).value or 0)
                faceted = float(ws.cell(r, 4).value or 0)
                unit_weight = float(ws.cell(r, 6).value or 0)
            except Exception:
                continue
            result[dia] = {
                "unshaped": unshaped,
                "faceted": faceted,
                "unit_weight": unit_weight,
            }
    except Exception:
        pass
    return result


def parse_couplers(src_path):
    """Parse the Armabeton Coupleurs sheet when it exists.

    Returns a dict with diameter columns, threaded-only counts, coupler type
    rows, and a flag showing whether any source coupler data was present.
    The source workbook can be true .xlsx content saved with a .xls extension.
    """
    try:
        wb = _load_workbook_any_ext(src_path, data_only=False)
    except Exception:
        return None

    sheet_name = None
    for name in wb.sheetnames:
        if name.strip().lower() == "coupleurs":
            sheet_name = name
            break
    if not sheet_name:
        return None

    ws = wb[sheet_name]

    # Source layout normally uses C:L for diameter/count columns, with totals in M.
    diameter_row = None
    for r in range(1, min(ws.max_row, 30) + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column, 20) + 1)]
        if any(str(v).strip().lower().startswith("diam") for v in row_vals if v is not None):
            diameter_row = r + 1
            break
    if not diameter_row:
        # Fallback for Armabeton Coupleurs default: header row 5, diameters row 6.
        diameter_row = 6

    first_dia_col = 3
    last_dia_col = 12
    diameters = []
    for c in range(first_dia_col, min(last_dia_col, ws.max_column) + 1):
        diameters.append(ws.cell(diameter_row, c).value)

    threaded_row = diameter_row + 1
    threaded_counts = [ws.cell(threaded_row, c).value for c in range(first_dia_col, min(last_dia_col, ws.max_column) + 1)]

    type_rows = []
    for r in range(threaded_row + 1, min(ws.max_row, threaded_row + 12) + 1):
        label = ws.cell(r, 1).value
        code = ws.cell(r, 2).value
        counts = [ws.cell(r, c).value for c in range(first_dia_col, min(last_dia_col, ws.max_column) + 1)]
        if label is None and code is None and not any(v not in (None, "") for v in counts):
            continue
        if str(label or "").strip().lower() == "type" or code not in (None, ""):
            type_rows.append({"label": "Type", "code": code, "counts": counts})

    def numeric_present(values):
        for v in values:
            try:
                if v not in (None, "") and float(v) != 0:
                    return True
            except Exception:
                pass
        return False

    # Diameter headings and C1/C2/C3 labels are part of the source template and
    # do not prove that the package actually contains couplers.  Only a non-zero
    # threaded-end or coupler quantity makes the section applicable.
    has_data = numeric_present(threaded_counts) or any(
        numeric_present(row.get("counts") or []) for row in type_rows
    )
    if not has_data:
        return None

    return {
        "diameters": diameters,
        "threaded_counts": threaded_counts,
        "type_rows": type_rows,
    }


def write_couplers_on_tonnage(ws, coupler_data, start_col=12, start_row=4):
    """Write a translated COUPLERS block to the right side of TONNAGE."""
    if not coupler_data:
        return

    from openpyxl.utils import get_column_letter

    diameters = list(coupler_data.get("diameters") or [])
    threaded_counts = list(coupler_data.get("threaded_counts") or [])
    type_rows = list(coupler_data.get("type_rows") or [])

    # Keep at least 10 source diameter slots so the shape matches Armabeton.
    n_dias = max(10, len(diameters), len(threaded_counts), *(len(r.get("counts", [])) for r in type_rows) if type_rows else [0])
    diameters += [None] * (n_dias - len(diameters))
    threaded_counts += [None] * (n_dias - len(threaded_counts))
    for row in type_rows:
        row["counts"] = list(row.get("counts") or []) + [None] * (n_dias - len(row.get("counts") or []))

    col_label = start_col
    col_code = start_col + 1
    col_first = start_col + 2
    col_last = col_first + n_dias - 1
    col_total = col_last + 1
    last_col_letter = get_column_letter(col_total)

    FILL_GREY = PatternFill("solid", fgColor="FFD9D9D9")
    FONT_TITLE = Font(name="Calibri", size=20, bold=True, color="FF0070C0")
    FONT_HDR = Font(name="Calibri", size=9, bold=True)
    FONT_NORM = Font(name="Arial", size=10)
    FONT_GREEN = Font(name="Arial", size=10, bold=True, color="FF00A050")
    FONT_RED = Font(name="Arial", size=10, bold=True, color="FFFF0000")
    ALIGN_CTR = Alignment(horizontal="center", vertical="center")
    ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
    THIN = Side(style="thin")
    MED = Side(style="medium")
    DOTTED = Side(style="dotted")
    BORD = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    BORD_MED = Border(left=MED, right=MED, top=MED, bottom=MED)

    def put(r, c, value=None, font=FONT_NORM, fill=None, align=ALIGN_CTR, border=BORD, fmt=None):
        cell = ws.cell(r, c, value)
        cell.font = font
        cell.alignment = align
        cell.border = border
        if fill:
            cell.fill = fill
        if fmt:
            cell.number_format = fmt
        return cell

    # Column widths for the translated block.
    ws.column_dimensions[get_column_letter(col_label)].width = 18
    ws.column_dimensions[get_column_letter(col_code)].width = 8
    for c in range(col_first, col_last + 1):
        ws.column_dimensions[get_column_letter(c)].width = 8
    ws.column_dimensions[get_column_letter(col_total)].width = 10

    # Title.
    ws.merge_cells(start_row=start_row, start_column=col_label, end_row=start_row, end_column=col_total)
    put(start_row, col_label, "COUPLERS", FONT_TITLE, FILL_GREY, ALIGN_CTR, BORD_MED)
    for c in range(col_label + 1, col_total + 1):
        ws.cell(start_row, c).fill = FILL_GREY
        ws.cell(start_row, c).border = BORD_MED

    # Diameter header and diameter values.
    dia_header_row = start_row + 3
    dia_value_row = start_row + 4
    threaded_row = start_row + 5
    ws.merge_cells(start_row=dia_header_row, start_column=col_first, end_row=dia_header_row, end_column=col_last)
    put(dia_header_row, col_first, "Diameters", FONT_HDR, None, ALIGN_CTR, BORD)
    for c in range(col_first + 1, col_last + 1):
        ws.cell(dia_header_row, c).border = BORD
    for i, d in enumerate(diameters):
        put(dia_value_row, col_first + i, d, FONT_HDR, None, ALIGN_CTR, BORD)
    put(dia_value_row, col_label, None, FONT_NORM, None, ALIGN_CTR, BORD)
    put(dia_value_row, col_code, None, FONT_NORM, None, ALIGN_CTR, BORD)
    put(dia_value_row, col_total, None, FONT_NORM, None, ALIGN_CTR, BORD)

    # Threaded-only row.
    put(threaded_row, col_label, "Threaded ends only:", FONT_NORM, None, ALIGN_LEFT, BORD)
    put(threaded_row, col_code, None, FONT_NORM, None, ALIGN_CTR, BORD)
    for i, value in enumerate(threaded_counts):
        put(threaded_row, col_first + i, value if value not in (None, "") else None, FONT_NORM, None, ALIGN_CTR, BORD)
    first_l = get_column_letter(col_first)
    last_l = get_column_letter(col_last)
    total_l = get_column_letter(col_total)
    put(threaded_row, col_total, f"=SUM({first_l}{threaded_row}:{last_l}{threaded_row})", FONT_RED, None, ALIGN_CTR, BORD)

    # Coupler type rows.
    data_rows = [threaded_row]
    row = threaded_row + 1
    if not type_rows:
        type_rows = [{"label": "Type", "code": "", "counts": [0] * n_dias}]
    for item in type_rows:
        put(row, col_label, "Type", FONT_NORM, None, ALIGN_LEFT, Border(left=THIN, right=THIN, top=DOTTED, bottom=DOTTED))
        put(row, col_code, item.get("code"), FONT_GREEN, None, ALIGN_CTR, Border(left=THIN, right=THIN, top=DOTTED, bottom=DOTTED))
        for i, value in enumerate(item.get("counts") or []):
            put(row, col_first + i, value if value not in (None, "") else None, FONT_NORM, None, ALIGN_CTR,
                Border(left=THIN, right=THIN, top=DOTTED, bottom=DOTTED))
        put(row, col_total, f"=SUM({first_l}{row}:{last_l}{row})", FONT_RED, None, ALIGN_CTR,
            Border(left=THIN, right=THIN, top=DOTTED, bottom=DOTTED))
        data_rows.append(row)
        row += 1

    # Bottom border under the table.
    for c in range(col_label, col_total + 1):
        old = ws.cell(row - 1, c).border
        ws.cell(row - 1, c).border = Border(left=old.left, right=old.right, top=old.top, bottom=THIN)

    # Total number box below table.
    box_row = row + 3
    box_first = col_first + 2
    box_last = min(col_first + 5, col_total - 2)
    ws.merge_cells(start_row=box_row, start_column=box_first, end_row=box_row, end_column=box_last)
    ws.merge_cells(start_row=box_row + 1, start_column=box_first, end_row=box_row + 1, end_column=box_last)
    put(box_row, box_first, "Total number", FONT_RED, None, ALIGN_CTR, BORD)
    put(box_row + 1, box_first, f"=SUM({total_l}{data_rows[0]}:{total_l}{data_rows[-1]})", FONT_RED, None, ALIGN_CTR, BORD)
    for c in range(box_first + 1, box_last + 1):
        ws.cell(box_row, c).border = BORD
        ws.cell(box_row + 1, c).border = BORD



def copy_support_sheets(src_path, dst_wb):
    """Copy the supporting Armabeton sheets into the output workbook, preserving values and cell formatting."""
    from copy import copy as _copy
    copied = []
    try:
        src_wb = _load_workbook_any_ext(src_path, data_only=False)
    except Exception as e:
        print(f"  [support sheet copy warning: {e}]")
        return copied

    for name in SUPPORT_SHEETS_TO_COPY:
        if name not in src_wb.sheetnames:
            continue
        src_ws = src_wb[name]
        if name in dst_wb.sheetnames:
            dst_ws = dst_wb[name]
        else:
            dst_ws = dst_wb.create_sheet(name)
        dst_ws.sheet_properties.tabColor = src_ws.sheet_properties.tabColor
        dst_ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines
        dst_ws.freeze_panes = src_ws.freeze_panes

        for col_letter, dim in src_ws.column_dimensions.items():
            dst_dim = dst_ws.column_dimensions[col_letter]
            dst_dim.width = dim.width
            dst_dim.hidden = dim.hidden
            dst_dim.outlineLevel = dim.outlineLevel
            dst_dim.collapsed = dim.collapsed
        for row_idx, dim in src_ws.row_dimensions.items():
            dst_dim = dst_ws.row_dimensions[row_idx]
            dst_dim.height = dim.height
            dst_dim.hidden = dim.hidden
            dst_dim.outlineLevel = dim.outlineLevel
            dst_dim.collapsed = dim.collapsed

        for merged in src_ws.merged_cells.ranges:
            dst_ws.merge_cells(str(merged))

        for row in src_ws.iter_rows():
            for src_cell in row:
                dst_cell = dst_ws.cell(row=src_cell.row, column=src_cell.column, value=src_cell.value)
                if src_cell.has_style:
                    dst_cell.font = _copy(src_cell.font)
                    dst_cell.fill = _copy(src_cell.fill)
                    dst_cell.border = _copy(src_cell.border)
                    dst_cell.alignment = _copy(src_cell.alignment)
                    dst_cell.number_format = src_cell.number_format
                    dst_cell.protection = _copy(src_cell.protection)
                if src_cell.comment:
                    dst_cell.comment = _copy(src_cell.comment)
                if src_cell.hyperlink:
                    dst_cell._hyperlink = _copy(src_cell.hyperlink)
        copied.append(name)

    # A few copied support sheets refer to nb_elm; define it as a constant so formulas recalculate cleanly.
    try:
        from openpyxl.workbook.defined_name import DefinedName
        if "nb_elm" not in dst_wb.defined_names:
            dst_wb.defined_names.add(DefinedName("nb_elm", attr_text="1"))
    except Exception:
        pass
    return copied




def _trim_transparent_pil_image(pil_img, pad_px=8):
    """Crop transparent padding from a generated sketch image, keeping a small margin."""
    try:
        if pil_img.mode != "RGBA":
            pil_img = pil_img.convert("RGBA")
        bbox = pil_img.getchannel("A").getbbox()
        if not bbox:
            return pil_img
        l, t, r, b = bbox
        l = max(0, l - int(pad_px))
        t = max(0, t - int(pad_px))
        r = min(pil_img.width, r + int(pad_px))
        b = min(pil_img.height, b + int(pad_px))
        return pil_img.crop((l, t, r, b))
    except Exception:
        return pil_img


def _trim_preview_sketch_buffer(buf, pad_px=10):
    """Return a PNG buffer with transparent preview-canvas padding removed.

    The GUI/Excel preview sketch generator draws into a 600x220 transparent
    canvas. If that full canvas is inserted into the BBS SKETCH cell, the actual
    bar can look small or off-center. Cropping transparent padding first makes
    the generated preview sketch fit like the source WMF sketches while still
    preserving aspect ratio.
    """
    try:
        from PIL import Image as _PILImage
        buf.seek(0)
        img = _PILImage.open(buf).convert("RGBA")
        img = _trim_transparent_pil_image(img, pad_px=pad_px)
        out = BytesIO()
        img.save(out, format="PNG")
        out.seek(0)
        return out
    except Exception:
        try:
            buf.seek(0)
        except Exception:
            pass
        return buf

def _fit_image_to_cell(
    img,
    row,
    col_zero_based,
    col_width_chars=42.0,
    row_height_points=50.0,
    pad_px=3,
    exact_fit=False,
):
    """Anchor an openpyxl image inside one worksheet cell.

    Parameters
    ----------
    exact_fit : bool
        False keeps the image's aspect ratio and centers it with padding.
        True stretches the image to exactly fill the target cell.
    """
    try:
        cell_w_px = max(24, int(float(col_width_chars) * 7 + 5))
        cell_h_px = max(20, int(float(row_height_points) * 96 / 72))

        if exact_fit:
            w_px = cell_w_px
            h_px = cell_h_px
            off_x = 0
            off_y = 0
        else:
            max_w = max(10, cell_w_px - 2 * pad_px)
            max_h = max(10, cell_h_px - 2 * pad_px)
            orig_w = max(1, float(getattr(img, "width", 1) or 1))
            orig_h = max(1, float(getattr(img, "height", 1) or 1))
            aspect = orig_w / orig_h
            w_px = min(max_w, int(max_h * aspect))
            h_px = int(w_px / aspect)
            if h_px > max_h:
                h_px = max_h
                w_px = int(h_px * aspect)
            w_px = max(8, int(w_px))
            h_px = max(8, int(h_px))
            off_x = pad_px + max(0, (max_w - w_px) // 2)
            off_y = pad_px + max(0, (max_h - h_px) // 2)

        img.width = w_px
        img.height = h_px
        anchor = OneCellAnchor()
        anchor.editAs = "oneCell"
        anchor._from = AnchorMarker(
            col=col_zero_based,
            row=row - 1,
            colOff=pixels_to_EMU(off_x),
            rowOff=pixels_to_EMU(off_y),
        )
        anchor.ext = XDRPositiveSize2D(cx=pixels_to_EMU(w_px), cy=pixels_to_EMU(h_px))
        img.anchor = anchor
    except Exception:
        # Safe fallback: still place the image in the requested cell.
        img.anchor = f"{get_column_letter(col_zero_based + 1)}{row}"
    return img

# ── write BBS sheet ─────────────────────────────────────────────────────────
def write_bbs(ws, bars, hdr, sketch_map=None, use_preview_sketches=False, fit_sketches_to_cell=False):
    ws.sheet_view.showGridLines = False

    for col, w in BBS_COL_WIDTHS.items():
        ws.column_dimensions[col].width = w
    for col in ("P", "R", "S"):
        ws.column_dimensions[col].hidden = True
    for ci in range(20, 47):
        ws.column_dimensions[get_column_letter(ci)].width = 13

    MED = Side(style="medium")
    MED_BORD = Border(left=MED, right=MED, top=MED, bottom=MED)
    BLANK_BORDER = Border()

    # ── header block rows 1-6 (matches the uploaded Armabeton-style target format) ──
    HDR_ROWS = [
        ("PROJECT NAME: ",   hdr.get("project_name", ""), "BBS REV.",          hdr.get("bbs_rev", "00")),
        ("BBS NAME : ",      hdr.get("bbs_name", ""),     "SHOP DRAWING REV.", hdr.get("sd_rev", "00")),
        ("BBS NO: ",         hdr.get("bbs_no", ""),       "OBJECT TYPE:",      hdr.get("object_type", "")),
        ("SHOP DRAWING NO.", hdr.get("sd_no", ""),        "PREPARED BY:",      hdr.get("prepared_by", "")),
        ("DETAILING OFFICE", hdr.get("office", ""),       "CHECKED BY:",       hdr.get("checked_by", "")),
        ("", "", "", ""),
    ]

    for ri, (lbl1, val1, lbl2, val2) in enumerate(HDR_ROWS, 1):
        ws.row_dimensions[ri].height = 15 if ri < 6 else 15.75
        ws.merge_cells(start_row=ri, start_column=2, end_row=ri, end_column=11)  # B:K
        ws.merge_cells(start_row=ri, start_column=14, end_row=ri, end_column=15) # N:O
        vals = {1: lbl1 or None, 2: val1 or None, 14: lbl2 or None, 17: val2 or None}
        for ci in range(1, 18):
            c = ws.cell(row=ri, column=ci, value=vals.get(ci))
            c.font = Font(**FONT_C11)
            c.alignment = LEFT if ci in (1, 2, 14) else CTR
            c.border = ALL_T
            if ci == 17:
                c.number_format = "@"
        for ci in range(20, 47):
            c = ws.cell(row=ri, column=ci)
            c.fill = FILL_DARK
            c.border = BLANK_BORDER

    # Divider row
    ws.row_dimensions[7].height = 13.5
    ws.merge_cells("A7:Q7")
    for ci in range(1, 18):
        c = ws.cell(row=7, column=ci)
        c.alignment = CTR
        c.border = Border(top=MED, bottom=MED)
    for ci in range(20, 47):
        ws.cell(row=7, column=ci).fill = FILL_DARK

    # ── row 8: column headers ──
    ws.row_dimensions[8].height = 86.25
    for ci, label in enumerate(BBS_COL_HDRS, 1):
        cell = ws.cell(row=8, column=ci, value=label)
        cell.font = Font(**FONT_A9B)
        cell.fill = FILL_GREY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = MED_BORD
    ws.cell(row=8, column=19).border = BLANK_BORDER
    for ci in range(20, 47):
        c = ws.cell(row=8, column=ci)
        c.fill = FILL_DARK
        c.border = BLANK_BORDER

    try:
        from PIL import Image as _PILImage; has_pil = True
    except ImportError:
        has_pil = False

    # ── data rows ──
    ROW_H = 50.0
    for row_off, row_data in bars.iterrows():
        xrow = 9 + row_off
        ws.row_dimensions[xrow].height = ROW_H
        dims = row_data["dims"] if isinstance(row_data["dims"], dict) else {}

        data = [
            row_data["idx"], row_data["bar_type"], row_data["nb_elem"], row_data["nb_steel"],
            row_data["nb_total"], row_data["mandrin"], row_data.get("shape_code"),
            dims.get("A"), dims.get("B"), dims.get("C"), dims.get("D"), dims.get("E"), dims.get("F"), dims.get("G"),
            row_data["total_len"], None, None, None, None,
        ]
        for ci, val in enumerate(data, 1):
            try:
                val2 = float(val) if val not in (None, "", "nan") else None
                if val2 is not None and val2 == int(val2):
                    val2 = int(val2)
                val = val2
            except Exception:
                pass
            c = ws.cell(row=xrow, column=ci, value=val)
            c.font = Font(**FONT_A10R) if ci in (1, 2) else Font(**FONT_A10)
            c.alignment = CTR
            c.border = ALL_T if ci <= 18 else BLANK_BORDER
        for ci in range(20, 47):
            c = ws.cell(row=xrow, column=ci)
            c.fill = FILL_DARK
            c.border = BLANK_BORDER

        if has_pil and (use_preview_sketches or not sketch_map):
            # Generate sketches when requested, or when no source sketches are available. Sketch column is Q.
            buf = draw_sketch(dims, total_len=row_data.get("total_len"))
            if buf:
                # Preview-toggle sketches use a generated transparent canvas.
                # Trim that canvas before anchoring. The checkbox/CLI option below
                # chooses between centered aspect-ratio fit and exact full-cell fit.
                buf = _trim_preview_sketch_buffer(buf, pad_px=10)
                img = XLImage(buf)
                img = _fit_image_to_cell(
                    img, xrow, 16,
                    col_width_chars=BBS_COL_WIDTHS.get("Q", 42.0),
                    row_height_points=ROW_H,
                    pad_px=3,
                    exact_fit=fit_sketches_to_cell,
                )
                ws.add_image(img)

    ws.freeze_panes = "A9"


# ── write TONNAGE ────────────────────────────────────────────────────────────
def write_tonnage(ws, bars, unit_weights=None):
    """Write the Armabeton-style TONNAGE sheet.

    The layout/format matches the uploaded target sheet, while derived columns
    are kept as formulas. Formula cached values are inserted after save by
    cache_tonnage_formula_values() so viewers can show values immediately.
    """
    unit_weights = unit_weights or {}

    # The uploaded target TONNAGE sheet has no tab colour. Keep gridlines visible
    # and use exact #D9D9D9 background on the title/header areas.
    ws.sheet_properties.tabColor = None
    ws.sheet_view.showGridLines = True

    for col in range(1, 14):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.column_dimensions["H"].width = 12

    FILL_GREY = PatternFill("solid", fgColor="FFD9D9D9")
    FONT_TITLE = Font(name="Calibri", size=20, bold=True, color="FF0070C0")
    FONT_ELEM  = Font(name="Calibri", size=14)
    FONT_STEEL = Font(name="Calibri", size=12, bold=True, italic=True, color="FF339966")
    FONT_HDR_B = Font(name="Calibri", size=11, bold=True, color="FF000000")
    FONT_HDR_N = Font(name="Calibri", size=11, color="FF000000")
    FONT_NORM  = Font(name="Arial",   size=10)
    FONT_TOTAL_LBL = Font(name="Arial", size=10, bold=True, italic=True, color="FFFF0000")
    FONT_TOTAL = Font(name="Arial", size=10, bold=True, color="FFFF0000")

    ALIGN_CTR  = Alignment(horizontal="center", vertical="center")
    ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
    THIN = Side(style="thin")
    MED  = Side(style="medium")
    BORD = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    BORD_MED = Border(left=MED, right=MED, top=MED, bottom=MED)

    def put(row, col, value=None, font=FONT_NORM, fill=None, align=ALIGN_CTR, border=BORD, fmt=None):
        c = ws.cell(row=row, column=col, value=value)
        c.font = font
        c.alignment = align
        c.border = border
        if fill:
            c.fill = fill
        if fmt:
            c.number_format = fmt
        return c

    # Row geometry from the uploaded target workbook.
    ws.row_dimensions[3].height = 13.5
    ws.row_dimensions[4].height = 27
    ws.row_dimensions[5].height = 19.5
    ws.row_dimensions[7].height = 15.75
    for r in (9, 10, 11):
        ws.row_dimensions[r].height = 15

    # Title block.
    ws.merge_cells("B4:I4")
    put(4, 2, "WEIGHT OF STEEL", FONT_TITLE, FILL_GREY, ALIGN_CTR, BORD_MED)
    for c in range(3, 10):
        ws.cell(row=4, column=c).fill = FILL_GREY
        ws.cell(row=4, column=c).border = BORD_MED

    ws.merge_cells("B5:I5")
    put(5, 2, "Number of elements: 1", FONT_ELEM, None, ALIGN_CTR, BORD_MED)
    for c in range(3, 10):
        ws.cell(row=5, column=c).border = BORD_MED

    # Empty framed area between title and table.  The steel grade line is kept as-is.
    for r in (6, 7, 8):
        for c in range(2, 10):
            ws.cell(row=r, column=c).border = Border(
                left=MED if c == 2 else None,
                right=MED if c == 9 else None,
                bottom=MED if r == 8 else None,
            )
    put(7, 2, "Steels HA -Fe E 420:", FONT_STEEL, None, ALIGN_LEFT, Border(left=MED))

    # Three-row table header.
    headers = {
        9:  [None, None, "Unshaped", "Faceted", "Total ", "Unit", "Unformed", "Shaped", "Total "],
        10: [None, "Diameter", "Length", "Length", "Length", "Weight", "Weight", "Weight", "Weight"],
        11: [None, "(mm)", "(m)", "(m)", "(m)", "(kg/m)", "(kg)", "(kg)", "(kg)"],
    }
    for row, vals in headers.items():
        for ci in range(2, 10):
            val = vals[ci-1]
            font = FONT_HDR_B if row in (9, 10) else FONT_HDR_N
            border = Border(
                left=MED if ci == 2 else THIN,
                right=MED if ci == 9 else THIN,
                top=MED if row == 9 else THIN,
                bottom=MED if row == 11 else THIN,
            )
            put(row, ci, val, font, FILL_GREY, ALIGN_CTR, border)

    # Build data by diameter — split unshaped vs faceted based on dims count.
    by_dia_unshaped = {}
    by_dia_faceted  = {}
    for _, r in bars.iterrows():
        d = int(r["diameter"]) if r["diameter"] else 0
        tl = float(r["total_len"]) / 1000.0 * int(r["nb_total"])
        dims = r["dims"] if isinstance(r["dims"], dict) else {}
        if len(dims) <= 1:
            by_dia_unshaped[d] = by_dia_unshaped.get(d, 0.0) + tl
        else:
            by_dia_faceted[d] = by_dia_faceted.get(d, 0.0) + tl

    diameters = [8, 10, 12, 16, 20, 25, 28, 32, 40]

    DATA_START = 12
    data_rows = []
    for d_off, d in enumerate(diameters):
        row = DATA_START + d_off
        u_m = round(by_dia_unshaped.get(d, 0.0), 3)
        f_m = round(by_dia_faceted.get(d,  0.0), 3)
        total_m = round(u_m + f_m, 3)
        wperm = unit_weights.get(d)
        if wperm is None:
            # Density-based fallback, only used when the source sheet does not provide the diameter.
            wperm = round(float(d) * float(d) * 0.006165, 3)
        wperm = float(wperm)
        data_rows.append(row)

        row_values = {
            2: d,
            3: u_m if total_m else 0,
            4: f_m if total_m else 0,
            5: f"=C{row}+D{row}",
            6: wperm,
            7: f"=C{row}*F{row}",
            8: f"=D{row}*F{row}",
            9: f"=G{row}+H{row}",
        }
        for ci in range(2, 10):
            border = Border(
                left=MED if ci == 2 else THIN,
                right=MED if ci == 9 else THIN,
                top=THIN,
                bottom=MED if row == DATA_START + len(diameters) - 1 else THIN,
            )
            # Match the target sheet: detail rows use General, totals use integer display.
            put(row, ci, row_values.get(ci), FONT_NORM, None, ALIGN_CTR, border, "General")

    # Totals row with formulas and separated blocks like the target.
    tot_row = DATA_START + len(diameters) + 2
    put(tot_row, 2, "Totals:", FONT_TOTAL_LBL, None, ALIGN_LEFT, Border())
    for ci in range(3, 10):
        if ci == 6:
            ws.cell(row=tot_row, column=ci).value = None
            ws.cell(row=tot_row, column=ci).font = FONT_TOTAL
            ws.cell(row=tot_row, column=ci).number_format = "General"
            continue
        col_l = get_column_letter(ci)
        put(tot_row, ci, f"=SUM({col_l}{data_rows[0]}:{col_l}{data_rows[-1]})",
            FONT_TOTAL, None, ALIGN_CTR, BORD, "0")


# ── extract sketches from source xls(x) ─────────────────────────────────────
def extract_source_sketches(src_path):
    """Extract WMF sketch bytes and source display aspect ratios.

    Returns {src_row: (wmf_bytes, wmf_name, aspect_ratio, orig_cx, orig_cy)}.
    The aspect ratio and original source drawing extents are taken from the
    source drawing xfrm extent when available. The injected sketch is kept at
    its original displayed size when it fits, then centered in the destination
    cell.
    """
    import zipfile
    from xml.etree import ElementTree as ET

    result = {}
    try:
        with zipfile.ZipFile(src_path) as z:
            all_files = z.namelist()
            if not any(f.endswith('.wmf') for f in all_files):
                return result

            # Find Nomenclature sheet index.
            wb_root = ET.fromstring(z.read('xl/workbook.xml').decode())
            ns_wb = {'wb': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            nom_sheet_id = 3  # fallback
            for i, s in enumerate(wb_root.findall('.//wb:sheet', ns_wb), 1):
                if 'nomenclature' in s.attrib.get('name', '').lower():
                    nom_sheet_id = i
                    break

            # Find drawing relationship for that sheet.
            rel_path = f'xl/worksheets/_rels/sheet{nom_sheet_id}.xml.rels'
            if rel_path not in all_files:
                return result
            drawing_target = None
            for rel in ET.fromstring(z.read(rel_path).decode()):
                if 'drawing' in rel.attrib.get('Type', ''):
                    drawing_target = rel.attrib['Target'].replace('../', 'xl/')
                    break
            if not drawing_target or drawing_target not in all_files:
                return result

            # Build rId -> WMF name.
            draw_rel_path = drawing_target.replace('drawings/', 'drawings/_rels/') + '.rels'
            if draw_rel_path not in all_files:
                return result
            rid_to_wmf = {}
            for rel in ET.fromstring(z.read(draw_rel_path).decode()):
                rid_to_wmf[rel.attrib['Id']] = rel.attrib['Target'].replace('../media/', '')

            ns = {
                'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
                'a':   'http://schemas.openxmlformats.org/drawingml/2006/main',
                'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
            }
            root = ET.fromstring(z.read(drawing_target).decode())

            for anchor in list(root.findall('.//xdr:twoCellAnchor', ns)) + list(root.findall('.//xdr:oneCellAnchor', ns)):
                from_el = anchor.find('xdr:from', ns)
                if from_el is None:
                    continue
                row_el = from_el.find('xdr:row', ns)
                if row_el is None:
                    continue
                row = int(row_el.text)

                blip = anchor.find('.//a:blip', ns)
                if blip is None:
                    continue
                rid = blip.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                wmf_name = rid_to_wmf.get(rid)
                if not wmf_name:
                    continue
                wmf_path = f'xl/media/{wmf_name}'
                if wmf_path not in all_files:
                    continue

                aspect = None
                orig_cx = orig_cy = None
                ext_el = anchor.find('.//a:xfrm/a:ext', ns)
                if ext_el is None:
                    ext_el = anchor.find('xdr:ext', ns)
                if ext_el is not None:
                    try:
                        cx = int(float(ext_el.attrib.get('cx', 0)))
                        cy = int(float(ext_el.attrib.get('cy', 0)))
                        if cx > 0 and cy > 0:
                            orig_cx, orig_cy = cx, cy
                            aspect = cx / cy
                    except Exception:
                        aspect = None
                        orig_cx = orig_cy = None
                if not aspect or aspect <= 0:
                    aspect = 600.0 / 220.0

                result[row] = (z.read(wmf_path), wmf_name, aspect, orig_cx, orig_cy)
    except Exception as e:
        print(f"  [sketch extract warning: {e}]")
    return result


def inject_wmf_sketches(dst_path, bars, sketch_map, col_idx=16, fit_sketches_to_cell=False,
                        col_width_chars=42.0, row_height_points=50.0):
    """Post-process saved xlsx to inject WMF sketches into the SKETCH column.

    By default, source WMF images keep their aspect ratio and are centered in the
    Q-column cell.  If fit_sketches_to_cell=True, the WMF extents are set to the
    full cell dimensions so the sketch exactly fills the cell.
    """
    import zipfile, shutil, os

    if not sketch_map:
        return

    tmp_path = dst_path + '.tmp'
    shutil.copy2(dst_path, tmp_path)

    # Build bar -> (wmf bytes, name, aspect, source extents) using src_row.
    bar_sketches = []  # list of (xrow_0based, wmf_bytes, wmf_name, aspect, orig_cx, orig_cy)
    xrow = 8  # BBS data starts at row 9 (0-based = 8), each bar = 1 row
    bar_iter = bars.to_dict('records') if hasattr(bars, 'to_dict') else bars
    for bar in bar_iter:
        src_row = bar.get('src_row', -1)
        if src_row in sketch_map:
            entry = sketch_map[src_row]
            wmf_bytes, wmf_name = entry[0], entry[1]
            aspect = entry[2] if len(entry) > 2 and entry[2] else 600.0 / 220.0
            orig_cx = entry[3] if len(entry) > 3 else None
            orig_cy = entry[4] if len(entry) > 4 else None
            try:
                aspect = float(aspect)
                if aspect <= 0:
                    aspect = 600.0 / 220.0
            except Exception:
                aspect = 600.0 / 220.0
            bar_sketches.append((xrow, wmf_bytes, wmf_name, aspect, orig_cx, orig_cy))
        xrow += 1

    if not bar_sketches:
        os.remove(tmp_path)
        return

    with zipfile.ZipFile(tmp_path, 'r') as zin:
        file_data = {n: zin.read(n) for n in zin.namelist()}

    wmf_store = {}
    row_to_safe = {}
    row_to_aspect = {}
    for xrow, wmf_bytes, wmf_name, aspect, orig_cx, orig_cy in bar_sketches:
        safe = f'sketch_{xrow}.wmf'
        wmf_store[safe] = wmf_bytes
        row_to_safe[xrow] = safe
        row_to_aspect[xrow] = aspect

    for safe, wmf_bytes in wmf_store.items():
        file_data[f'xl/media/{safe}'] = wmf_bytes

    anchors_xml = []
    rels_entries = []

    # Cell dimensions in EMU.  OPERA and EVL use different SKETCH-column
    # widths and data-row heights, so use the active template dimensions.
    COL_WIDTH_CHARS = float(col_width_chars or 42.0)
    ROW_HEIGHT_PT = float(row_height_points or 50.0)
    CELL_W = int(COL_WIDTH_CHARS * 7 * 9144)
    CELL_H = int(ROW_HEIGHT_PT * 12700)
    PAD = int(0.06 * min(CELL_W, CELL_H))
    MAX_W = max(1, CELL_W - PAD * 2)
    MAX_H = max(1, CELL_H - PAD * 2)

    for i, (xrow, wmf_bytes, wmf_name, aspect, orig_cx, orig_cy) in enumerate(bar_sketches):
        rid = f'rId{i+1}'
        safe = row_to_safe[xrow]
        rels_entries.append(
            f'<Relationship Id="{rid}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            f'Target="../media/{safe}"/>'
        )

        if fit_sketches_to_cell:
            # Exact-fit mode deliberately uses the full cell extents. This can
            # change the sketch aspect ratio, but it makes the sketch occupy the
            # whole SKETCH cell as requested.
            img_w = CELL_W
            img_h = CELL_H
            off_x = 0
            off_y = 0
        else:
            # Centered mode keeps the source display aspect ratio. Keep original
            # displayed size when it fits, scale down only if needed, and center.
            try:
                img_w = int(orig_cx or 0)
                img_h = int(orig_cy or 0)
            except Exception:
                img_w = img_h = 0
            if img_w <= 0 or img_h <= 0:
                img_h = min(MAX_H, 460375)
                img_w = int(round(img_h * aspect))
            scale = min(1.0, MAX_W / img_w, MAX_H / img_h)
            img_w = max(1, int(round(img_w * scale)))
            img_h = max(1, int(round(img_h * scale)))
            off_x = PAD + max(0, (MAX_W - img_w) // 2)
            off_y = PAD + max(0, (MAX_H - img_h) // 2)

        anchors_xml.append(
            f'<xdr:oneCellAnchor editAs="oneCell">'
            f'<xdr:from><xdr:col>{col_idx}</xdr:col><xdr:colOff>{off_x}</xdr:colOff>'
            f'<xdr:row>{xrow}</xdr:row><xdr:rowOff>{off_y}</xdr:rowOff></xdr:from>'
            f'<xdr:ext cx="{img_w}" cy="{img_h}"/>'
            f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{i+1}" name="Sketch{i+1}"/>'
            + (f'<xdr:cNvPicPr/>' if fit_sketches_to_cell else f'<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>')
            + f'</xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/>'
            f'<a:ext cx="{img_w}" cy="{img_h}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'<a:ln w="0"><a:noFill/></a:ln></xdr:spPr>'
            f'</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
        )

    ns_xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
    ns_a   = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    ns_r   = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

    drawing_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<xdr:wsDr xmlns:xdr="{ns_xdr}" xmlns:a="{ns_a}" xmlns:r="{ns_r}">' +
        ''.join(anchors_xml) + '</xdr:wsDr>'
    )

    drawing_path = 'xl/drawings/drawing_bbs.xml'
    drawing_rels_path = 'xl/drawings/_rels/drawing_bbs.xml.rels'
    drawing_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        ''.join(rels_entries) + '</Relationships>'
    )
    file_data[drawing_path] = drawing_xml.encode()
    file_data[drawing_rels_path] = drawing_rels_xml.encode()

    sheet1_path = 'xl/worksheets/sheet1.xml'
    if sheet1_path in file_data:
        s1 = file_data[sheet1_path].decode()
        if '<drawing' not in s1:
            s1 = s1.replace(
                '</worksheet>',
                '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId_draw"/></worksheet>'
            )
            file_data[sheet1_path] = s1.encode()

    sheet1_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId_draw" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
        'Target="../drawings/drawing_bbs.xml"/>'
        '</Relationships>'
    )
    file_data['xl/worksheets/_rels/sheet1.xml.rels'] = sheet1_rels.encode()

    ct_path = '[Content_Types].xml'
    if ct_path in file_data:
        ct = file_data[ct_path].decode()
        if 'Extension="wmf"' not in ct:
            ct = ct.replace('</Types>', '<Default Extension="wmf" ContentType="image/x-wmf"/></Types>')
        if 'drawing_bbs' not in ct:
            ct = ct.replace(
                '</Types>',
                '<Override PartName="/xl/drawings/drawing_bbs.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'
            )
        file_data[ct_path] = ct.encode()

    with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_STORED) as zout:
        for name, data in file_data.items():
            zout.writestr(name, data)

    os.remove(tmp_path)
    print(f"  [injected {len(bar_sketches)} WMF sketches; exact_fit={fit_sketches_to_cell}]")


# ── formula cache injection ──────────────────────────────────────────────────
def cache_tonnage_formula_values(dst_path):
    """Insert cached numeric values for TONNAGE formulas while keeping formulas.

    openpyxl writes formulas but not their cached results.  This post-process makes
    lightweight previews/data-only readers show TONNAGE values immediately without
    removing formulas for Excel.
    """
    import os, re, zipfile, shutil
    from xml.etree import ElementTree as ET

    if not os.path.isfile(dst_path):
        return

    NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    NS_REL  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    NS_PKG  = 'http://schemas.openxmlformats.org/package/2006/relationships'
    ET.register_namespace('', NS_MAIN)
    ET.register_namespace('r', NS_REL)

    def col_to_num(col):
        n = 0
        for ch in col:
            n = n * 26 + ord(ch.upper()) - 64
        return n

    def a1_to_rc(addr):
        m = re.match(r'^([A-Z]+)(\d+)$', addr.upper())
        if not m:
            return None
        return int(m.group(2)), col_to_num(m.group(1))

    def num_to_col(n):
        s = ''
        while n:
            n, rem = divmod(n - 1, 26)
            s = chr(65 + rem) + s
        return s

    def fmt_num(v):
        try:
            v = float(v)
        except Exception:
            return None
        if abs(v - round(v)) < 1e-10:
            return str(int(round(v)))
        return f'{v:.12f}'.rstrip('0').rstrip('.')

    def getv(addr, values):
        return values.get(addr.upper(), 0.0)

    def eval_formula(formula, values):
        f = (formula or '').strip()
        if f.startswith('='):
            f = f[1:]
        f = f.replace('$', '')
        m = re.fullmatch(r'([A-Z]+\d+)\+([A-Z]+\d+)', f, re.I)
        if m:
            return getv(m.group(1), values) + getv(m.group(2), values)
        m = re.fullmatch(r'([A-Z]+\d+)\*([A-Z]+\d+)', f, re.I)
        if m:
            return getv(m.group(1), values) * getv(m.group(2), values)
        m = re.fullmatch(r'SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)', f, re.I)
        if m:
            c1, r1, c2, r2 = m.group(1).upper(), int(m.group(2)), m.group(3).upper(), int(m.group(4))
            n1, n2 = col_to_num(c1), col_to_num(c2)
            total = 0.0
            for rr in range(min(r1, r2), max(r1, r2) + 1):
                for cc in range(min(n1, n2), max(n1, n2) + 1):
                    total += getv(f'{num_to_col(cc)}{rr}', values)
            return total
        return None

    tmp_path = dst_path + '.formula_cache_tmp'
    shutil.copy2(dst_path, tmp_path)
    try:
        with zipfile.ZipFile(tmp_path, 'r') as zin:
            file_data = {name: zin.read(name) for name in zin.namelist()}

        wb_xml = ET.fromstring(file_data['xl/workbook.xml'])
        wb_rels = ET.fromstring(file_data['xl/_rels/workbook.xml.rels'])
        rid = None
        for sheet in wb_xml.findall(f'.//{{{NS_MAIN}}}sheet'):
            if sheet.attrib.get('name') == 'TONNAGE':
                rid = sheet.attrib.get(f'{{{NS_REL}}}id')
                break
        if not rid:
            return
        target = None
        for rel in wb_rels.findall(f'{{{NS_PKG}}}Relationship'):
            if rel.attrib.get('Id') == rid:
                target = rel.attrib.get('Target')
                break
        if not target:
            return
        if target.startswith('/'):
            sheet_path = target.lstrip('/')
        elif target.startswith('xl/'):
            sheet_path = target
        else:
            sheet_path = 'xl/' + target
        if sheet_path not in file_data:
            return

        root = ET.fromstring(file_data[sheet_path])
        values = {}
        formulas = {}
        for c in root.findall(f'.//{{{NS_MAIN}}}c'):
            addr = c.attrib.get('r')
            if not addr:
                continue
            f_el = c.find(f'{{{NS_MAIN}}}f')
            v_el = c.find(f'{{{NS_MAIN}}}v')
            if v_el is not None and v_el.text not in (None, ''):
                try:
                    values[addr.upper()] = float(v_el.text)
                except Exception:
                    pass
            if f_el is not None and f_el.text:
                formulas[addr.upper()] = f_el.text

        # Evaluate simple arithmetic and SUM formulas iteratively, because some formulas
        # depend on other formula cells.
        for _ in range(8):
            changed = False
            for addr, formula in formulas.items():
                val = eval_formula(formula, values)
                if val is None:
                    continue
                old = values.get(addr)
                values[addr] = val
                if old is None or abs(old - val) > 1e-10:
                    changed = True
            if not changed:
                break

        for c in root.findall(f'.//{{{NS_MAIN}}}c'):
            addr = c.attrib.get('r', '').upper()
            if addr not in formulas or addr not in values:
                continue
            v_el = c.find(f'{{{NS_MAIN}}}v')
            if v_el is None:
                v_el = ET.SubElement(c, f'{{{NS_MAIN}}}v')
            v_el.text = fmt_num(values[addr])

        file_data[sheet_path] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
        with zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_STORED) as zout:
            for name, data in file_data.items():
                zout.writestr(name, data)
    finally:
        try:
            os.remove(tmp_path)
        except Exception:
            pass



# ── output-template support ──────────────────────────────────────────────────
OUTPUT_TEMPLATES = ("OPERA", "EVL")
EVL_TEMPLATE_BASENAME = "EVL_BBS_TEMPLATE.xlsx"
EVL_TEMPLATE_SHA256 = "9d6bdd2965b3940d002038cbf248038405eb0460823a5114cbb12360fc2e2119"
EVL_TEMPLATE_B64 = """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UkxhUlBBYY6ZytdkRX8hYsUqiQq6NEMkTuLQw1EcJl6Aw0EfUirs4IG5cb6meK1HzyCBkYUH/STyAhgtHlT7iSsYKP+ymJsRqxcjjBOMPT/o+74Xxj7wbck5eHl5UccGXn+mal2jmtRUfGbfIAEDB0GUEJ659Y2dmgslCFPg/VBfMcRjZkK2hufGAiIFW1VfmcqbJNjxzrPMrk9+ImX98/tbuK1Ob2ff/0Y36OOXTyO3VRi5x3hwdB9uwJN/AAAA//8DAFBLAwQUAAYACAAAACEAPfDdseshAQAcaQ8AGAAAAHhsL3dvcmtzaGVldHMvc2hlZXQ1LnhtbJyd664j55le/wfIPSgdIPllade5SrE8iG1pPEAwCCann0G71bIao1Yr3fIJQS5ormNuLMXv6cMu7lovuWzMuGe41373Q/L5imQtfuQv/+4vr3/47E8v37579ebHr551nz88++zljy/efPvqxz989ex//PdvfrE+++zdz89//Pb5D29+fPnVs7++fPfs7371b//NL//85u0/v/v+5cufP9sn/Pjuq2ff//zzT19+8cW7F9+/fP383edvfnr54/6T7968ff385/3/ffuHL9799Pbl82/bL73+4Yv+4WH+4vXzVz8+y4Qv394z481337168fK3b1788fXLH3/OkLcvf3j+857/3fevfnr3YdrrF/eMe/387T//8adfvHjz+qd9xO9f/fDq57+2oc8+e/3iy3/4w49v3j7//Q/79f5LNz5/8dlf3u7/0+//O3z4M+3yJ3/p9asXb9+8e/Pdz5/vk79I5qdXf/ti++L5i4+Tnl7/u8Z04xdvX/7p1eUO/DSq/9siddPHWf2nYcPfOGz+OOxyc7398o+vvv3q2f99eP+fX+z/dpf/evjFw3j5r0f/+X/PfvXL1pP/+vazvYwv//H56/0++G+Xuk3PvvjVL799td/7l2v82duX33317D93X/6uG4Zxvfys/d7/fPXyz+8e/d+fvfv+zZ///u2rb//Lqx9f7mXda3655J/e/Pk3b3743d7KfQW0Sy+1/v2bN/98GfAPe9yHS5KXP7x8cSnYZ8/3f/708jcvf/jh8ke7fcj/eR+gu/zpLz7+7cf/94cc37SlsF+jb19+9/yPP/y8/+X/9erbn7/fl133+dhPy9r107MPP92j/e7lqz98//P+4/7zZf9Bq9qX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2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmDq2cpY5iqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLQylnqKJY6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUm/nur6Sw1cTpKWeosljqdpSZOrdQ9mVksdTpLTZxaqXsys1jqdJaaOLVS92RmsdTpLDVxaqXuycxiqdNZauLQylnqLJY6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmDq2cpc5iqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLQylnqLJY6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmDq2cpc5iqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLQylnqLJY6naUmTq3c2sv3pc4PR/8svIlTK7f28n2p88NR0Yo/PWk6S02cfkF1T2YWS53OUhOHVs5SZ7HU6Sw1cWql7kDOYqnTWWri1ErdgZzFUqez1MSplboDOYulTmepiVMrt/ZiqdNZauLQylnqLJY6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmDq2cpc5iqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLQylnqLJY6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUm/nury1lq4nSUstSrWOrlLDVxaqXepV7FUi9nqYlTK/Uu9SqWejlLTZxaqXsyV7HUy1lq4tRK3ZO5iqVezlITh1bOUq9iqZez1MSplVt7sdTLWWri1MqtvVjq5Sw1cWrl1l4s9XKWmji1cmsvlno5S00cWjlLvYqlXs5SE6dWbu3FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tTKrb1Y6uUsNXFo5Sz1KpZ6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJUyu39mKpl7PUxKGVs9SrWOrlLDVxauXWXiz1cpaaOLVyay+WejlLTZxaubUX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Vm7txVIvZ6mJUyu39mKpl7PUxKmVW3ux1MtZauLUyq29WOrlLDVxaOUs9SqWejlLTZxaubUXS72cpSZOrdzai6VezlITp1Zu7cVSL2epiVMrt/ZiqZez1MShlbPUq1jq5Sw1cWrl1l4s9XKWmji1cmsvlno5S02cWrm1F0u9nKUmTq3c2oulXs5SE4dWzlKvYqmXs9TEqZVb+0evdJTSpatY6uUsNXFqpXTpKpZ6OUtNnFopXbqKpV7OUhOHVs5Sr2Kpl7PUxKmVstSrWOrlLDVxauXWXiz1cpaaOLVyay+WejlLTZxaubUXS72cpSb+e6vlLDVxOkpZ6iqWupylJk6t1LV9FUtdzlITp1bqlcwqlrqcpSZOrdQrmVUsdTlLTZxaqVcyq1jqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NqLpS5nqYlDK2epq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NqLpS5nqYlDK2epq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NqLpS5nqYlDK2epq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NqLpS5nqYlDK2epq1jqcpaaOLVyay+Wuj4c/fPTsolTK7f2j17pKKVLq1jqcpaaOLVSurSKpS5nqYlDK2epq1jqcpaaOLVSlrqKpS5nqYlTK2Wpq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYn/3mo7S02cjlKWuoulbmepiVMrdW3fxVK3s9TEqZW6tu9iqdtZauLUSr2S2cVSt7PUxKmVeiWzi6VuZ6mJQytnqbtY6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji0cpa6i6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJQytnqbtY6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji0cpa6i6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJQytnqbtY6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji0cpa6i6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJQytnqbtY6naWmji1cmsvlrqdpSZOrdzai6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji0cpa6i6VuZ6mJUyu39mKp21lq4tTKrb1Y6v5w9M/Cmzi1cmv/6JWOUrq0i6VuZ6mJQytnqbtY6naWmji1Upa6i6VuZ6mJUytlqbtY6naWmji1Upa6i6VuZ6mJUyu39mKp21lq4r+3up2lJk5HKUu9i6XezlITp1bq2n4XS72dpSZOrdS1/S6WejtLTZxaqWv7XSz1dpaaOLVSr2TuYqm3s9TEoZWz1LtY6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOHVs5S72Kpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTRxaOUu9i6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWjlLPUulno7S02cWrm1F0u9naUmTq3c2oul3s5SE6dWbu3FUm9nqYlTK7f2Yqm3s9TEoZWz1LtY6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOHVs5S72Kpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTRxaOUu9i6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWjlLPUulno7S02cWrm1F0u9naUmTq3c2oul3s5SE6dWbu3FUu8PR/8svIlTK7f2j17hKGepd7HU21lq4tRKWepdLPV2lpo4tVKWehdLvZ2lJk6tlKXexVJvZ6mJUytlqXex1NtZauK/t3qcpSZORylLfYqlPs5SE6dW6tr+FEt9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Ui9nqYlTK7f2YqmXs9TEoZWz1KtY6uUsNXFq5dZeLPVylpo4tXJrL5Z6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOHVs5Sr2Kpl7PUxKmVW3ux1MtZauLUyq29WOrlLDVxauXWXiz1cpaaOLVyay+WejlLTRxaOUu9iqVezlITp1Zu7cVSL2epiVMrt/ZiqZez1MSplVt7sdTLWWri1MqtvVjqcpaa+O+tlrPUxOkoZamrWOpyz6UmTq3Uc6mrPJe6Phz989NniVMr9VzqKs+lrg9HRauf/ziolXoudZXnUteHo6LVz38c0MpZ6irPpS5nqYlTK7f28lzqcs+lJk6t3NrLc6nLPZeaOLVya//olY5S1/ZVLHU5S02cWqlr+yqWupylJg6tnKWuYqnLWWri1Eq9klnFUpez1MSplXols4qlLmepiVMrt/ZiqctZauLUyq29WOpylpo4tHKWuoqlLmepiVMrt/ZiqctZauLUyq29WOpylpo4tXJrL5a6nKUmTq3c2oulLmepiUMrZ6mrWOpylpo4tXJrL5a6nKUmTq3c2oulLmepiVMrt/ZiqctZauLUyq29WOpylpo4tHKWuoqlLmepiVMrt/ZiqctZauLUyq29WOpylpo4tXJrL5a6nKUmTq3c2oulLmepiUMrZ6mrWOpylpo4tXJrL5a6nKUmTq3c2oulLmepiVMrt/ZiqctZauLUyq29WOpylpo4tHKWuoqlLmepiVMrt/ZiqctZauLUyq29WOpylpo4tXJrL5a6nKUmTq3c2oulLmepiUMrZ6mrWOpylpo4tXJrL5a6nKUmTq3c2oulLmepiVMrt/ZiqctZauLUyq29WOpylpo4tHKWuoqlLmepiVMrt/ZiqctZauLUyq29WOpylpo4tXJrL5a6nKUmTq3c2oulbmepif/eajtLTZyOUrq0i6VuZ6mJUyulS7tY6naWmji1Urq0i6VuZ6mJUytlqbtY6naWmji0cpa6i6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji1cmsvlrrdZ/wmTq3c2stn/G73Gb+JQytnqbt8xu92lpo4tXJr/+iVjlKvZHax1O0sNXFqpV7J7GKp21lq4tRKvZLZxVK3s9TEqZV6JbOLpW5nqYlDK2epu1jqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLRylrqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlDK2epu1jqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLRylrqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlDK2epu1jqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLRylrqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlDK2epu1jqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlTK7f2YqnbWWri1MqtvVjq7Sz1P8ruLbmRXIGB6JaGrCf3v7GhC/3pRDi/B0HBurBuqU7LSvz3Vq+z1MTpKHW//S2W+jpLTZxaKV16i6W+zlITp1ZKl95iqa+z1MSpldKlt1jq6yw1cWjlLPUtlvo6S02cWrm1F0t9naUmTq3c2oulvs5SE6dWbu3FUl9nqYlTK7f2Yqmvs9TEoZWz1LdY6ussNXFq5dZeLPV135eaOLVya//olY5SVzJvsdTXWWri1EpdybzFUl9nqYlTK3Ul8xZLfZ2lJg6tnKW+xVJfZ6mJUyt13f4WS32dpSZOrdzai6W+zlITp1Zu7cVSX2epiVMrt/Ziqa+z1MShlbPUt1jq6yw1cWrl1l4s9XWWmji1cmsvlvo6S02cWrm1F0t9naUmTq3c2oulvs5SE4dWzlLfYqmvs9TEqZVbe7HU11lq4tTKrb1Y6ussNXFq5dZeLPV1lpo4tXJrL5b6OktNHFo5S32Lpb7OUhOnVm7txVJfZ6mJUyu39mKpr7PUxKmVW3ux1NdZauLUyq29WOrrLDVxaOUs9S2W+jpLTZxaubUXS32dpSZOrdzai6W+zlITp1Zu7cVSX2epiVMrt/Ziqa+z1MShlbPUt1jq6yw1cWrl1l4s9XWWmji1cmsvlvo6S02cWrm1F0t9naUmTq3c2oulvs5SE4dWzlLfYqmvs9TEqZVbe7HU11lq4tTKrb1Y6ussNXFq5dZeLPV1lpo4tXJrL5a6nKUm/nur5Sw1cTpK3W9fxVKXs9TEqZW6376KpS5nqYlTK6VLq1jqcpaaOLVSurSKpS5nqYlDK2epq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjq+nD0z3+TPHFq5db+0Ssdpa5kVrHU5Sw1cWqlrmRWsdTlLDVxaOUsdRVLXc5SE6dW6rp9FUtdzlITp1bqun0VS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbO1vq9Z+y1H/xX1vt/zb2F1X+9R7yvzgdZe6376N+4nSUWfs+6idOR5n77fuonzgdZda+j/qJ01Hmfvs+6idOR5m176N+4nSU0aV91E+cjjJr30f9xOEoZanXf2yp+7+5tX9xauXWzpa6W7m1f3Fq5dbOlrpbubV/cWrl1s6Wulu5tfP3pe6j3NrZUvdRbu38fanXf8pS/8XhaVeWuo/6+eWgo9za2VL3w7i189/43Ue5tbOl7qPc2vlzqfsot3a21H2UWztb6j7Krf2L0xjc2tlSr/+Upf6LQytlqfuosnZlqfuociXz4ejfr6/YUvfDuLV/cXqu3NrZUncrt/YvTq3c2tlSdyu39i9Ordza2VKv/5Sl/otDK2Wp+6iydmWp+6iy9g9H/752ttT9MG7tX5yeK7d2ttTdyq39i1Mrt3a21N3Krf2LUyu3drbU6z9lqf/i0EpZ6j6qrF1Z6j6qrP3D0b+vnS11P4xb+xen58qtnS11t3Jr/+LUyq2dLXW3cmv/4tTKrZ0t9fpPWeq/OLRSlrqPKmtXlrqPKmv/cPTva2dL3Q/j1v7F6blya2dL3a3c2r84tXJrZ0vdrdzavzi1cmtnS73+U5b6Lw6tlKXuo8ralaXuo8raPxz9+9rZUvfDuLV/cXqu3NrZUncrt/YvTq3c2tlSdyu39i9Ordza2VKv/5Sl/otDK2Wp+6iydmWp+6iy9g9H/752ttT9MG7tX5yeK7d2ttTdyq39i1Mrt3a21N3Krf2LUyu3drbU6z9lqf/i0EpZ6j6qrF1Z6j6qrP3D0b+vnS11P4xb+xen58qtnS11t3Jr/+LUyq2dLXW3cmv/4tTKrb1Y6nCWmvjvrYaz1MTpKHW/fRRLHepzqVfi1EqtfRRLHepzqbsVW+r4cPTPv86J0w+o1j6KpY4PR0UrttShPpe6nyu21OEsNXF4rpyljmKp48PRvz9XxVKHs9TE6Qd0ay+WOpylJk6t1Gv7KJY6nKUmTq3Ua/soljqcpSYOrZylDv5c6jWcpSZOrdxre7HU4Sw1cWrl1l4sdThLTZxaubUXSx3OUhOnVm7txVLHh6N/f+krljqcpSYOP6Cz1FEsdThLTZxaqX85MIqlDmepiVMrdd0+iqUOZ6mJUyt3JVMsdThLTZxaqev2USx1OEtNHFo5Sx3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MShlbPUUSx1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNHFo5Sx3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MShlbPUUSx1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNHFo5Sx3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MShlbPUUSx1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OktN/PdW01lq4nSUut8+i6VOZ6mJUyt1v30WS53OUhOnVup++yyfS53qb/xeiVMrdb99ls+lTmepiUMrZ6mzfC51OktNnFq5tRdLnc5SE6dWbu3FUqez1MSplVt7sdTpLDVxauXWXix1OktNHFo5S53FUqez1MSplVt7sdTpLDVxauXWXix1OktNnFq5tRdLnc5SE6dWbu3FUqez1MShlbPU+cXpKPU3B2ax1OksNXFqpa7bZ7HU6Sw1cWqlrttnsdTpLDVxaqWu22ex1OksNXFqpa7bZ7HU6Sw1cWjlLHUWS53OUhOnVm7txVKns9TEqZVbe7HU6Sw1cWrl1l4sdTpLTZxaubUXS53OUhOHVs5SZ7HU6Sw1cWrl1l4sdTpLTZxaubUXS53OUhOnVm7txVKns9TEqZVbe7HU6Sw1cWjlLHUWS53OUhOnVm7txVKns9TEqZVbe7HU6Sw1cWrl1l4sdTpLTZxaubUXS53OUhOHVs5SZ7HU6Sw1cWrl1l4sdTpLTZxaubUXS53OUhOnVm7txVKns9TEqZVbe7HU6Sw1cWjlLHUWS53OUhOnVm7txVKns9TEqZVbe7HU6Sw1cWrl1l4sdTpLTZxaubUXS53OUhOHVs5SZ7HU6Sw1cWrl1l4sdTpLTZxaubUXS53OUhOnVm7txVKns9TEqZVbe7HUw1lq4r+3OpylJk5HqfvtR7HUw1lq4tRK3W8/iqUezlITp1bqfvtRLPVwlpo4tVL3249iqYez1MShlbPUo1jq4Sw1cWrl1l4s9XCWmji1cmsvlno4S02cWrm1F0s9nKUmTq3c2oulHs5SE4dWzlKPYqmHs9TEqZVbe7HUw1lq4tTKrb1Y6uEsNXFq5dZeLPVwlpo4tXJrL5Z6OEtNHFo5Sz2KpR7uc6mJUyu39vI3fg/3N34Tp1Zu7eVv/B4fjv75k8WJUyu39vI3fo8PR0Wrn8t8auXWXv7G7/HhqGjFf2HjcJaaOPyAzlKPYqmHs9TEqZV6l3oUSz2cpSZOrdS71KNY6uEsNXFqpd6lHsVSD2epiVMr9S71KJZ6OEtNHFo5Sz2KpR7OUhOnVm7txVIPZ6mJUyu39mKph7PUxKmVW3ux1MNZauLUyq29WOrhLDVxaOUs9SiWejhLTZxaubUXSz2cpSZOrdzai6UezlITp1Zu7cVSD2epiVMrt/ZiqYez1MShlbPUo1jq4Sw1cWrl1l4s9XCWmji1cmsvlno4S02cWrm1F0s9nKUmTq3c2oulHs5SE4dWzlKPYqmHs9TEqZVbe7HUw1lq4tTKrb1Y6uEsNXFq5dZeLPVwlpo4tXJrL5Z6OEtNHFo5Sz2KpR7OUhOnVm7txVIPZ6mJUyu39mKph7PUxKmVW3ux1MNZauLUyq29WOrpLDXx31udzlITp6PUHcizWOrpLDVxaqXuQJ7FUk9nqYlTK3UH8iyWejpLTZxaqTuQZ7HU01lq4tDKWepZLPV0lpo4tXJrL5Z6OktNnFq5tRdLPZ2lJk6t3NqLpZ7OUhOnVm7txVJPZ6mJQytnqWex1NNZauLUyq29WOrpLDVxauXWXiz1dJaaOLVyay+WejpLTZxaubUXSz2dpSYOrZylnsVST2epiVMrt/Ziqaez1MSplVt7sdTTWWri1MqtvVjq6Sw1cWrl1l4s9XSWmji0cpZ6fnE6Sn0K+yyWejpLTZxaqXepZ7HU01lq4tRKvUs9i6WezlITp1bqXepZLPV0lpo4tVLvUs9iqaez1MShlbPUs1jq6Sw1cWrl1l4s9XSWmji1cmsvlno6S02cWrm1F0s9naUmTq3c2oulns5SE4dWzlLPYqmns9TEqZVbe7HU01lq4tTKrb1Y6uksNXFq5dZeLPV0lpo4tXJrL5Z6OktNHFo5Sz2LpZ7OUhOnVm7txVJPZ6mJUyu39mKpp7PUxKmVW3ux1NNZauLUyq29WOrpLDVxaOUs9SyWejpLTZxaubUXSz2dpSZOrdzai6WezlITp1Zu7cVST2epiVMrt/Ziqaez1MShlbPUs1jq6Sw1cWrl1l4s9XSWmji1cmsvlno6S02cWrm1F0s9naUmTq3c2oulXs5SE/+91eUsNXE6St2BvIqlXs5SE6dW6g7kVSz1cpaaOLVSdyCvYqn7+9r3xzP+/LmJxKmVugO5vzsbPxiyv2nYteJPc+wvU1VHFUu9nKUmDs+V+77U/eWV/Fw5S72+OLVyay+WejlLTZxaubUXS72cpSZOrdzai6VezlITh1bOUvff7OZdOUu9vji1cq/txVIvZ6mJUyu39mKpl7PUxKmVW3ux1MtZauLUyq29WOrlLDVxaOUs9SqWejlLTZxaubUXS72cpSZOrdzai6VezlITp1Zu7cVSL2epiVMrt/ZiqZez1MShlbPUq1jq5T6Xmji1cmv/6JWOUu9Sr2Kpl7PUxKmVepd6FUu9nKUmTq3cdXux1MtZauLUyl23F0u9nKUmDq2cpV7FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tTKrb1Y6uUsNXFq5dZeLPVylpo4tHKWehVLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJUyu39mKpl7PUxKmVW3ux1MtZauLQylnqVSz1cpaaOLVyay+WejlLTZxaubUXS72cpSZOrdzai6VezlITp1Zu7cVSL2epiUMrZ6lXsdTLWWri1MqtvVjq5Sw1cWrl1l4s9XKWmji1cmsvlno5S02cWrm1F0u9nKUmDq2cpV7FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tTKrb1Y6uUsNXFq5dZeLPV2lpr4761uZ6mJ01HqnsxdLPV2lpo4tVJ3IO9iqbez1MSplboDeRdLvZ2lJk6t1B3Iu1jq7Sw1cWjlLPUulno7S02cWrm1F0u9naUmTq3c2oul3s5SE6dWbu3FUm9nqYlTK7f2Yqm3s9TEoZWz1LtY6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOHVs5S72Kpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTRxaOUu9i6XezlITp1Zu7cVS7w9H//zv+hKnVm7tH73SUepd6l0s9XaWmji1Uu9S72Kpt7PUxKmVepd6F0u9naUmDq2cpd7FUm9nqYlTK3VP5i6WejtLTZxaubUXS72dpSZOrdzai6XezlITp1Zu7cVSb2epiUMrZ6l3sdTbWWri1MqtvVjq7Sw1cWrl1l4s9XaWmji1cmsvlno7S02cWrm1F0u9naUmDq2cpd7FUm9nqYlTK7f2Yqm3s9TEqZVbe7HU21lq4tTKrb1Y6u0sNXFq5dZeLPV2lpo4tHKWehdLvZ2lJk6t3NqLpd7OUhOnVm7txVJvZ6mJUyu39mKpt7PUxKmVW3ux1NtZauLQylnqXSz1dpaaOLVyay+WejtLTZxaubUXS72dpSZOrdzai6XezlITp1Zu7cVSH2epif/e6nGWmjgdpe7JPMVSH2epiVMrdU/mKZb6OEtNnFqpO5BPsdTHWWri1ErdgXyKpT7OUhOHVs5Sn2Kpj7PUxKmVW3ux1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTRxaOUt9iqU+zlITp1Zu7cVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWjlLPUplvo4S02cWrm1F0t9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlTK7f2YqmPs9TEoZWz1KdY6uMsNXFq5dZeLPVxlpo4tXJrL5b6fDj6Z+FNnFq5tX/0Skepd6lPsdTHWWri1Eq9S32KpT7OUhOHVs5Sn2Kpj7PUxKmVuifzFEt9nKUmTq3UPZmnWOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTRxaOUt9iqU+zlITp1Zu7cVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWjlLPUplvo4S02cWrm1F0t9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlTK7f2YqmPs9TEoZWz1KdY6uMsNXFq5dZeLPVxlpo4tXJrL5b6OEtNnFq5tRdLfZylJk6t3NqLpT7OUhOHVs5Sn2Kpj7PUxKmVW3ux1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jpLTfz3Vq+z1MTpKHVP5i2W+jpLTZxaqXsyb7HU11lq4tRK3ZN5i6W+zlITp1bqDuRbLPV1lpo4tHKW+hZLfZ2lJk6t3NqLpb7OUhOnVm7txVJfZ6mJUyu39mKpr7PUxKmVW3ux1NdZauLQylnqWyz1dZaaOLVyay+W+jpLTZxaubUXS32dpSZOrdzai6W+zlITp1Zu7cVSX2epiUMrZ6lvsdTXWWri1MqtvVjq6yw1cWrl1l4s9XWWmji1cmsvlvo6S02cWrm1F0t9naUmDq2cpb7FUl9nqYlTK7f2Yqmvs9TEqZVbe7HU11lq4tTKrb1Y6vvh6J+FN3Fq5db+0Ssdpd6lvsVSX2epiUMrZ6lvsdTXWWri1Erdk3mLpb7OUhOnVuqezFss9XWWmji1Uvdk3mKpr7PUxKmVW3ux1NdZauLQylnqWyz1dZaaOLVyay+W+jpLTZxaubUXS32dpSZOrdzai6W+zlITp1Zu7cVSX2epiUMrZ6lvsdTXWWri1MqtvVjq6yw1cWrl1l4s9XWWmji1cmsvlvo6S02cWrm1F0t9naUmDq2cpb7FUl9nqYlTK7f2Yqmvs9TEqZVbe7HU11lq4tTKrb1Y6ussNXFq5dZeLPV1lpo4tHKW+hZLfZ2lJk6t3NqLpb7OUhOnVm7txVJfZ6mJUyu39mKpr7PUxKmVW3ux1OUsNfHfWy1nqYnTUeqezCqWupylJk6t1D2ZVSx1OUtNnFqpezKrWOpylpo4tVL3ZFax1OUsNXFo5Sx1FUtdzlITp1Zu7cVSl7PUxKmVW3ux1OUsNXFq5dZeLHU5S02cWrm1F0tdzlITh1bOUlex1OUsNXFq5dZeLHU5S02cWrm1F0tdzlITp1Zu7cVSl7PUxKmVW3ux1OUsNXFo5Sx1FUtdzlITp1Zu7cVSl7PUxKmVW3ux1OUsNXFq5dZeLHU5S02cWrm1F0tdzlITh1bOUlex1OUsNXFq5dZeLHU5S02cWrm1F0tdzlITp1Zu7cVSl7PUxKmVW3ux1PXh6J+FN3Fo5Sx1fXE6auxvhf97q2Kpy1lq4tRK3ZNZxVKXs9TEqZW6J7OKpS5nqYlTK3VPZhVLXc5SE6dW6p7MKpa6nKUmDq2cpa5iqctZauLUyq29WOpylpo4tXJrL5a6nKUmTq3c2oulLmepiVMrt/ZiqctZauLQylnqKpa6nKUmTq3c2oulLmepiVMrt/ZiqctZauLUyq29WOpylpo4tXJrL5a6nKUmDq2cpa5iqctZauLUyq29WOpylpo4tXJrL5a6nKUmTq3c2oulLmepiVMrt/ZiqctZauLQylnqKpa6nKUmTq3c2oulLmepiVMrt/ZiqctZauLUyq29WOpylpo4tXJrZ0vd33/6n3hr+S/+a6v938y71H9xOsrck9lH/cTpKLP2fdRPnI4y92T2UT9xOsqsfR/1E6ejzD2ZfdRPnI4ya99H/cTpKHNPZh/1E6ejzNr3UT9xOEpZ6v5G359fDjrKrf2jVzrKrZ0tdTd2a//i1MqtnS11t3Jr/+LUyq2dLXW3cmv/4tTKrZ0tdbdya//i0EpZ6v7S6bJ2Zan7qJ9fDmrl1s6Wuh/Grf2LUyu3drbU3cqt/YtTK7d2ttTdyq39i1Mrt3a21N3Krf2LQytlqft70cvalaXuo8raPxz96637fVS5klGWuo8qVzIfjopW5UpGWepuVa5kPhwVrcqVjLLU3apcyXw4KlqVKxllqbtVuZJRlnr/x5a6/5u7kvni8Dv44ejfnyu21N3KvbZ/cWrlXtvZUncr99rO35e6j3Kv7Wyp+yj32s5/43cf5V7b2VL3Ue61nT+Xev+nLPVfHMagPpe6jyqv7cpS91Hltf3D0b//4rCl7odxa//i9Fy5tbOl7lZu7V+cWrm1s6XuVm7tX5xaubWzpd7/KUv9F4dWylL3UWXtylL3UWXtH47+fe1sqfth3Nq/OD1Xbu1sqbuVW/sXp1Zu7Wypu5Vb+xenVm7tbKn3f8pS/8WhlbLUfVRZu7LUfVRZ+4ejf187W+p+GLf2L07PlVs7W+pu5db+xamVWztb6m7l1v7FqZVbO1vq/Z+y1H9xaKUsdR9V1q4sdR9V1v7h6N/Xzpa6H8at/YvTc+XWzpa6W7m1f3Fq5dbOlrpbubV/cWrl1s6Wev+nLPVfHFopS91HlbUrS91HlbV/OPr3tbOl7odxa//i9Fy5tbOl7lZu7V+cWrm1s6XuVm7tX5xaubUXSx3OUhP/vdVwlpo4HaXut49iqUN9LvVOnFqptY9iqUN9LnW34juQ48PRP/86J04/oFr7KJY6PhwVrfgO5FCfS93PFd+BHM5SE4fnSn0u9R7FUseHo39/roqlDmepidMP6NZeLHU4S02cWqnX9lEsdThLTZxaqdf2USx1OEtNHFo5Sx3FUoez1MSplXttL5Y6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tHKWOoqlDmepiVMrt/ZiqcNZauLUyq2dP5d6D2epiVMrt3b+XOpu5a5kiqUOZ6mJ0w+orttHsdThLDVxaOUsdRRLHc5SE6dWylJHsdTx4ejfr6+KpQ5nqYnTD+jWXix1OEtNnFq51/ZiqcNZauLQylnq4M+l3sNZauLUyr22F0sdzlITp1butb1Y6vhw9O+/OMVSh7PUxOkHdK/txVKHs9TEqZV7bS+WOpylJg6tnKWOYqnDWWri1Mq9thdLHc5SE6dW6g7kKJY6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLQylnqKJY6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmDq2cpY5iqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLQylnqKJY6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6naUm/nur6Sw1cTpKvUudxVKns9TEqZV6lzqLpU5nqYlTK3VPZpbPpU71N37vxKmVuiczy+dSp7PUxKGVs9RZPpc6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmDq2cpc5iqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLQylnqLJY6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJr57/xe0/3udTEoZWz1Fk+lzqdpSZOrdzay+dSp/tcauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiUMrZ6mzWOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/byudT54eifhTdxauXWXj6XOj8cFa34X/xOZ6mJww/oLHUWS53OUhOnVuoO5CyWOp2lJk6t1B3IWSx1OktNnFqpO5CzWOp0lpo4tVJ3IGex1OksNXFo5Sx1FkudzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0udzlITh1bOUmex1OksNXFq5dZeLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFo5Sx1FkudzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0s9nKUm/nurw1lq4nSUepd6FEs9nKUmTq3Uu9SjWOrhLDVxaqXepR7FUg9nqYlTK/Uu9SiWejhLTRxaOUs9iqUezlITp1Zu7cVSD2epiVMrt/ZiqYez1MSplVt7sdTDWWri1MqtvVjq4Sw1cWjlLPUolno4S02cWrm1F0s9nKUmTq3c2oulHs5SE6dWbu3FUg9nqYlTK7f2YqmHs9TEoZWz1KNY6uEsNXFq5dZeLPVwlpo4tXJrL5Z6OEtNnFq5tRdLPZylJk6t3NqLpR7OUhOHVs5Sj2Kph7PUxKmVW3ux1MNZauLUyq29WOrhLDVxauXWXiz1cJaaOLVyay+WejhLTRxaOUs9iqUezlITp1Zu7cVSD2epiVMrt/ZiqYez1MSplVt7sdTDWWri1MqtvVjq4Sw1cWjlLPX44nSU+vvtR7HUw1lq4tRK3YE8iqUezlITp1bqDuRRLPVwlpo4tVJ3II9iqYez1MSplboDeRRLPZylJg6tnKUexVIPZ6mJUyu39mKph7PUxKmVW3ux1MNZauLUyq29WOrhLDVxauXWXiz1cJaaOLRylnoUSz2cpSZOrdzai6UezlITp1Zu7cVSD2epiVMrt/ZiqYez1MSplVt7sdTDWWri0MpZ6lEs9XCWmji1cmsvlno4S02cWrm1F0s9nKUmTq3c2oulHs5SE6dWbu3FUk9nqYn/3up0lpo4HaXepZ7FUk9nqYlTK/Uu9SyWejpLTZxaqXepZ7HU01lq4tRKvUs9i6WezlITh1bOUs9iqaez1MSplVt7sdTTWWri1MqtvVjq6Sw1cWrl1l4s9XSWmji1cmsvlno6S00cWjlLPYulns5SE6dWbu3FUk9nqYlTK7f2Yqmns9TEqZVbe7HU01lq4tTKrb1Y6uksNXFo5Sz1LJZ6OktNnFq5tRdLPZ2lJk6t3NqLpZ7OUhOnVm7txVJPZ6mJUyu39mKpp7PUxKGVs9SzWOrpLDVxauXWXiz1dJaaOLVyay+WejpLTZxaubUXSz2dpSZOrdzai6WezlITh1bOUs9iqaez1MSplVt7sdTTWWri1MqtvVjq6Sw1cWrl1l4s9XSWmji1cmsvlno6S00cWjlLPYulnu5zqYlTK7f28n2pp/u+1MSplVt7+b7U88PRP3+yOHFq5dZevi/1/HBUtPq5YUmt3NrL96WeH46KVvwp7NNZauLwAzpLPYulns5SE6dW6n77WSz1dJaaOLVS99vPYqmns9TEqZW6334WSz2dpSZOrdT99rNY6uksNXFo5Sz1LJZ6OktNnFq5tRdLPZ2lJk6t3NqLpZ7OUhOnVm7txVJPZ6mJUyu39mKpp7PUxKGVs9SzWOrpLDVxauXWXiz1dJaaOLVyay+WejpLTZxaubUXSz2dpSZOrdzai6VezlIT/73V5Sw1cTpKXbdfxVIvZ6mJUyt13X4VS72cpSZOrdR1+1Us9XKWmji1UtftV7HUy1lq4tDKWepVLPVylpo4tXJrL5Z6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJQytnqVex1MtZauLUyq29WOrlLDVxauXWXiz1cpaaOLVyay+WejlLTZxaubUXS72cpSYOrZylXsVSL2epiVMrt/ZiqZez1MSplVt7sdTLWWri1MqtvVjq5Sw1cWrl1l4s9XKWmji0cpZ6FUu9nKUmTq3c2oulXs5SE6dWbu3FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tDKWepVLPVylpo4tXJrL5Z6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJQytnqVex1MtZauLUyq29WOrlLDVxauXWXiz1cpaaOLVyay+WejlLTZxaubUXS72cpSYOrZylXl+cjlKfwr6KpV7OUhOnVup++1Us9XKWmji1Uvfbr2Kpl7PUxKmVut9+FUu9nKUmTq3U/farWOrlLDVxaOUs9SqWejlLTZxaubUXS72cpSZOrdzai6VezlITp1Zu7cVSL2epiVMrt/ZiqZez1MShlbPUq1jq5Sw1cWrl1l4s9XKWmji1cmsvlno5S02cWrm1F0u9nKUmTq3c2oul3s5SE/+91e0sNXE6Sl2338VSb2epiVMrdd1+F0u9naUmTq3UdftdLPV2lpo4tVLX7Xex1NtZauLQylnqXSz1dpaaOLVyay+WejtLTZxaubUXS72dpSZOrdzai6XezlITp1Zu7cVSb2epiUMrZ6n7+4/xnzTfzlITp1Zu7cVS9xcQ7sZ//tfRiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWjlLPUulno7S02cWrm1F0u9naUmTq3c2oul3s5SE6dWbu3FUm9nqYlTK7f2Yqm3s9TEoZWz1LtY6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOHVs5S72Kpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTRxaOUu9i6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWjlLPUulnq7z6UmTq3c2j96paPcu9Riqbez1MSplbrffhdLvZ2lJk6t1P32u1jq7Sw1cWql7rffxVJvZ6mJQytnqXex1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTZxaubUXS72dpSYOrZyl3sVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWrl1l4s9XGWmvjvrR5nqYnTUepK5imW+jhLTZxaqev2p1jq4yw1cWqlrtufYqmPs9TEqZW6bn+KpT7OUhOHVs5Sn2Kpj7PUxKmVW3ux1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTRxaOUt9iqU+zlITp1Zu7cVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWjlLPUplvo4S02cWrm1F0t9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlTK7f2YqmPs9TEoZWz1KdY6uMsNXFq5dZeLPVxlpo4tXJrL5b6OEtNnFq5tRdLfZylJk6t3NqLpT7OUhOHVs5Sn2Kpj7PUxKmVW3ux1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTRxaOUt9iqU+zlITp1Zu7cVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWjlLPUplvo4S02cWrm1F0t9Phz987/4TZxaubV/9EpHqfvtT7HUx1lq4tRK3W9/iqU+zlITp1bqfvtTLPVxlpo4tHKW+hRLfZylJk6tlC49xVIfZ6mJUyu39mKpj7PUxKmVW3ux1MdZauLUyq29WOrjLDVxaOUs9SmW+jhLTZxaubUXS32cpSZOrdzai6U+zlITp1Zu7cVSH2epiVMrt/Ziqa+z1MR/b/U6S02cjlJXMm+x1NdZauLUSl3JvMVSX2epiVMrdd3+Fkt9naUmTq3UdftbLPV1lpo4tHKW+hZLfZ2lJk6t3NqLpb7OUhOnVm7txVJfZ6mJUyu39mKpr7PUxKmVW3ux1NdZauLQylnqWyz1dZaaOLVyay+W+jpLTZxaubUXS32dpSZOrdzai6W+zlITp1Zu7cVSX2epiUMrZ6lvsdTXWWri1MqtvVjq6yw1cWrl1l4s9XWWmji1cmsvlvo6S02cWrm1F0t9naUmDq2cpb7FUl9nqYlTK7f2Yqmvs9TEqZVbe7HU11lq4tTKrb1Y6ussNXFq5dZeLPV1lpo4tHKW+hZLfZ2lJk6t3NqLpb7OUhOnVm7txVJfZ6mJUyu39mKpr7PUxKmVW3ux1NdZauLQylnqWyz1dZaaOLVyay+W+jpLTZxaubUXS32dpSZOrdzai6W+zlITp1Zu7cVSX2epiUMrZ6lvsdTXWWri1MqtvVjq6yw1cWrl1l4s9f1w9M/Cmzi1cmv/6JWOUvfb32Kpr7PUxKmVut/+Fkt9naUmDq2cpb7FUl9nqYlTK6VLb7HU11lq4tRK6dJbLPV1lpo4tXJrL5b6OktNnFq5tRdLfZ2lJg6tnKW+xVJfZ6mJUyu39mKpr7PUxKmVW3ux1NdZauLUyq29WOrrLDVxauXWXix1OUtN/PdWy1lq4nSUupJZxVKXs9TEqZW6klnFUpez1MSplbqSWcVSl7PUxKmVum5fxVKXs9TEoZWz1FUsdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTRxaOUtdxVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEoZWz1FUsdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTRxaOUtdxVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEoZWz1FUsdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTRxaOUtdxVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEoZWz1FUsdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU9eHon4U3cWrl1v7RKx2l7revYqnLWWri0MpZ6iqWupylJk6tlC6tYqnLWWri1Erp0iqWupylJk6tlC6tYqnLWWri1MqtvVjqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NrZUvff7P35kry//p/Xv/ivrfZ/M9/8/i9OR5krmX3UT5yOMmvfR/3E6ShzJbOP+onTUWbt+6ifOB1lrmT2UT9xOsqsfR/1E6ejzJXMPuonTkeZte+jfuJwlLLU/Veo8Rsk939za//i1MqtnS11t3Jr/+LUyq2dLXW3cmv/4tTKrZ0tdbdya//i1MqtnS11t3Jr/+LQSlnq/kPpZe3KUvdRP78c1MqtnS11P4xb+xenVm7tbKm7lVv7F6dWbu1sqbuVW/sXp1Zu7Wypu5Vb+xeHVspS99/yL2tXlrqPKmv/cPTv11dsqfth3Nq/OD1Xbu1sqbuVW/sXp1Zu7Wypu5Vb+xenVm7tbKm7lVv7F4dWylL3102UtStL3UeVtX84+ve1s6Xuh3Fr/+L0XLm1s6XuVm7tX5xaubWzpe5Wbu1fnFq5tbOl7lZu7V8cWilL3d+IUtauLHUfVdb+4ejf186Wuh/Grf2L03Pl1s6Wulu5tX9xauXWzpa6W7m1f3Fq5dbOlrpbubV/cWilLHV/aU9Zu7LUfVRZ+4ejf187W+p+GLf2L07PlVs7W+pu5db+xamVWztb6m7l1v7FqZVbO1vqbuXW/sWhlbLU/b1SZe3KUvdRZe0fjv597Wyp+2Hc2vn7UvdRbu1sqfsot3b+G7/7KLd2ttR9lFs7fy51H+XWzpa6j3JrZ0vd32Xm7rd/cfjFUZa6H7msXVnqPqrcb/9w9O+/OGyp+2Hc2r84PVdu7Wypu5Vb+xenVm7tbKm7lVv7F6dWbu1sqfvr9tzavzi0Upa6H7msXVnqPqqs/cPRv6+dLXU/jFv7F6fnyq2dLXW3cmv/4tTKrZ0tdbdya//i1MqtvVjqcJaa+O+thrPUxOkodb99FEsd6nOp+xsy2VLHh6N//sVJnH5AtfZRLHV8OCpasaUO9bnU/VyxpY4PR0UrttShPpe6W7GlDmepicP/gs5SR7HU8eHo35+rYqnDWWri9AOq1/ZRLHU4S02cWqnX9lEsdThLTZxaqdf2USx1OEtNHFo5Sx3FUoez1MSplXttL5Y6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tHKWOoqlDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiUMrZ6mjWOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tHKWOoqlDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiUMrZ6mjWOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tHKWOoqlDmepiVMrt/ZiqcNZauLUyq29WOpwlpo4tXJrL5Y6nKUmTq3c2oulDmepiUMrZ6mjWOpwlpo4tXJrL5Y6nKUmTq3c2ouljg9H/36LtVjqcJaaOP2ASpdGsdThLDVxaqV0aRRLHc5SE4dWzlJHsdThLDVxaqX+ncwoljqcpSZOrZwuFUsdzlITp1Zu7cVSh7PUxKmVW3ux1OksNfHfW01nqYnTUeq1fRZLnc5SE6dW6rV9ls+lTvU3fp/EqZW6kpnlc6nTWWri1EpdyczyudTpLDVxaOUsdZbPpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlDK2eps1jqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLRyljqLpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlDK2eps1jqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLRyljqLpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlDK2eps1jqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLRyljqLpU5nqYlTK7f2YqnTWWri1MqtvVjqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlDK2eps1jqdJaaOLVyay+WOp2lJk6t3NqLpU5nqYlTK7f28rnU+eHon4U3cWrl1l4+lzo/HBWt+LNL01lq4vADOkudxVKns9TEqZWy1FksdTpLTZxaKUudxVKns9TEqZWy1FksdTpLTZxaKUudxVIPZ6mJ/97qcJaaOB2lXtuPYqmHs9TEqZV6bT+KpR7OUhOnVuq1/SiWejhLTZxaqdf2o1jq4Sw1cWjlLPUolno4S02cWrm1F0s9nKUmTq3c2oulHs5SE6dWbu3FUg9nqYlTK7f2YqmHs9TEoZWz1KNY6uEsNXFq5dZeLPVwlpo4tXJrL5Z6OEtNnFq5tRdLPZylJk6t3NqLpR7OUhOHVs5Sj2Kph7PUxKmVW3ux1MNZauLUyq29WOrhLDVxauXWXiz1cJaaOLVyay+WejhLTRxaOUs9iqUezlITp1Zu7cVSD2epiVMrt/ZiqYez1MSplVt7sdTDWWri1MqtvVjq4Sw1cWjlLPUolno4S02cWrm1/0/ZHeXGziM4FN7KYFbQtmVJXtfsHxhfsx9ziDrPTShMfl53xV9cVSz1cpaaOLVyay+WejlLTZxaubUXS72cpSZOrdzai6VezlITh1bOUq9iqZez1MSplVt7sdTLWWri1MqtvVjq5Sw1cWrl1l4s9XKWmji1cmsvlno5S00cWjlLvYqlXs5SE6dWbu3FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tTKrb1Y6uUsNXFo5Sz1KpZ6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJUyu39mKpl7PUxKGVs9SrvMfv5Sw1cWrl1l7e4/dy7/GbOLVyay/v8Xt9OPqzhidOrdzay3v8Xh+Oilb8rqeXs9TE6RtUlnoVSx3OUhP/u9Vwlpo4HaXWPoqlDmepiVMrtfZRLHU4S02cWqm1j2Kpw1lq4tRKXdtHsdThLDVxaOUsdRRLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE4dWzlJHsdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxaOUsdRRLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE4dWzlJHsdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxaOUsdRRLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE4dWzlJHsdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxaOUsdRRLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tRdLHc5SE4dWzlJHsdThLDVxauXWXix1OEtNnFq5tRdLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxaOUsdRRLHc5SE6dWbu3FUoez1MSplVt7sdThLDVxauXWXix1OEtNnFq5tZfPSx0fjv4svIn/3ep2lpo4HfXv435/bnV/9EpHqbXfxVJvZ6mJUyu19rtY6u0sNXFqpdZ+F0u9naUmTq3U2u9iqbez1MShlbPUu1jq7Sw1cWrl1l4s9XaWmji1cmsvlno7S02cWrm1F0u9naUmTq3c2oul3s5SE4dWzlLvYqm3s9TEqZVbe7HU21lq4tTKrb1Y6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNHFo5S72Lpd7OUhOnVm7txVJvZ6mJUyu39mKpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxaOUs9S6WejtLTZxaubUXS72dpSZOrdzai6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MShlbPUu1jq7Sw1cWrl1l4s9XaWmji1cmsvlno7S02cWrm1F0u9naUmTq3c2oul3s5SE4dWzlLvYqm3s9TEqZVbe7HU21lq4tTKrb1Y6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNHFo5S72Lpd7OUhOnVm7txVJvZ6mJUyu39mKpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxaOUs9S6WejtLTZxaubUXS72dpSZOrdzai6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MShlbPUu1jq7Sw1cWrl1l4s9XaWmji1cmsvlno7S02cWrm1F0u9naUmTq3c2oul3s5SE/+71XSWmjgdpSx1FkudH47+zLKJUyv1jtbzo1c6Sq19FkudzlITp1Zq7bNY6nSWmji1UmufxVKns9TEoZWz1FksdTpLTZxaqWv7LJY6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tHKWOoulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiUMrZ6mzWOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tHKWOoulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiUMrZ6mzWOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tHKWOoulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiUMrZ6mzWOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tHKWOoulTmepiVMrt/ZiqdNZauLUyq29WOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiUMrZ6mzWOp0lpo4tXJrL5Y6naUmTq3c2oulTmepiVMrt/ZiqdNZauLUyq29WOp0lpr4362Ws9TE6ShlqatY6nKWmji1Upa6iqWuD0d/Ft7EqZX6dOD10Ssdpda+iqUuZ6mJUyu19lUsdTlLTRxaOUtdxVKXs9TEqZW6tq9iqctZauLUSl3bV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOHVs5SV7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWjlLHUVS13OUhOnVm7txVKXs9TEqZVbe7HU5Sw1cWrl1l4sdTlLTZxaubUXS13OUhP/u9V2lpo4HaUsdRdL3c5SE6dWylJ3sdTtLDVxaqUsdRdL3R+O/iy8iVOrfx/3K47iTwfeH46Ko/7946BW6tOB90evcJSz1F0sdTtLTZxaqWv7Lpa6naUmTq3UtX0XS93OUhOnVuravoulbmepiVMrdW3fxVK3s9TEoZWz1F0sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTRxaOUvdxVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEoZWz1F0sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTRxaOUvdxVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEoZWz1F0sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTRxaOUvdxVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEoZWz1F0sdTtLTZxaubUXS93OUhOnVm7txVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTRxaOUvdxVK3s9TEqZVbe7HU7Sw1cWrl1l4sdTtLTZxaubUXS93OUhOnVm7txVK3s9TE/271OEtNnI5SlvoUS32cpSZOrZSlPsVSH2epiVMrZalPsdTHWWri1EpZ6vM9xkpHqbU/5bnUxz2Xmji0cpb6FEt9nKUmTq3Utf0plvo4S02cWqlr+1Ms9XGWmji1Utf2p1jq4yw1cWrl1l4s9XGWmji0cpb6FEt9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlTK7f2YqmPs9TEqZVbe7HUx1lq4tDKWepTLPVxlpo4tXJrL5b6OEtNnFq5tRdLfZylJk6t3NqLpT7OUhOnVm7txVIfZ6mJQytnqU+x1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTZxaubUXS32cpSYOrZylPsVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWrl1l4s9XGWmji0cpb6FEt9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlTK7f2YqmPs9TEqZVbe7HUx1lq4tDKWepTLPVxlpo4tXJrL5b6OEtNnFq5tRdLfZylJk6t3NqLpT7OUhOnVm7txVIfZ6mJQytnqU+x1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTZxaubUXS32cpSYOrZylPsVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWrl1l4s9XGWmvifrd7nTP8jHkX8b5yOMpb6HvUvTkeZtb9H/YvTUcZS36P+xekos/b3qH9xOspY6nvUvzgdZdb+HvUvTkcZS32PwudS3//NrP2/cWplnkt9j/oXh6OUpb5PTv/7x0FHubV/9EpHubWzpb6N3dq/OLVya2dLfVu5tX9xauXWzpb6tnJr/+LUyq2dLfVt5db+xaGVstT34f6ydmWp71Hl2v7h6K9PrL9HlWu7stT3qHJt/3BUtCrXdmWpb6tybf9wVLQq13ZlqW+rcm3/cFS0+vePgybq1v7RKxylLPV9/4mydmWp71Fl7R+O/v6zYkt9v4y7tn9x+lm5aztb6tvKXdu/OLVy13a21LeVu7Z/cWrlru1sqW8rt/YvDq2Upb5vkVLWriz1Paqs/cPR39fOlvp+Gbf2L04/K7d2ttS3lVv7F6dWbu1sqW8rt/YvTq3c2tlS31Zu7V8cWilLfd/Fp6xdWep7VFn7h6O/r50t9f0ybu1fnH5Wbu1sqW8rt/YvTq3c2tlS31Zu7V+cWrm1s6W+rdzavzi0Upb6vtFUWbuy1PeosvYPR39fO1vq+2Xc2r84/azc2tlS31Zu7V+cWrm1s6W+rdzavzi1cmtnS31bubV/cWilLHX/hy31/d/cPZkvTq3cPRm21LeVW/sXp1Zu7Wypbyu39i9Ordza2VLfVm7tX5xaubWzpb6t3Nq/OLRSlvq+u1+5titLfY8q1/YPR3+/trOlvl/Grf2L08/KrZ0t9W3l1v7FqZVbO1vq28qt/YtTK7d2ttS3lVv7F4dWylLfd5Qsa1eW+h5V1v7h6O9rZ0t9v4xb+xenn5VbO1vq28qt/YtTK7d2ttS3lVv7F6dWbu1sqW8rt/Yv/nerw1lq4nSUeiVzFEs91HOp71ux8v3248PRn//hJE7foFr7USz1+HBUtOL77Yd6LvX9WfH99kN9Xup7FN9vP5ylJk4/drX2o1jq4Sw1cWilnkt93+KXr+3Hh6O/j6FY6uEsNXH6Bt3ai6UezlITp1bq2n4USz2cpSZOrdS1/SiWejhLTRxaOUs9iqUezlITp1bqt9SjWOrhLDVxauXWzs+lvm/BrV7JJE6t3Nr5udS3lXolkzi1cmvn51LfVu7aXiz1cJaaOHyDzlKPYqmHs9TEqZV63X4USz0+HP39/3GKpR7OUhOnb9CtvVjq4Sw1cWrl1l4s9XCWmji0cpZ6FEs9nKUmTq3ctb1Y6uEsNXFq5a7txVIPZ6mJUyu39mKph7PUxKmVW3ux1MNZauLQylnqUSz1cJaaOLVyay+WejhLTZxaubUXSz2cpSZOrdzai6UezlITp1Zu7cVSD2epiUMrZ6lHsdTDWWri1MqtvVjq4Sw1cWrl1l4s9XCWmji1cmsvlno4S02cWrm1F0s9nKUmDq2cpR7FUg9nqYlTK7f2YqmHs9TEqZVbe7HUw1lq4tTKrb1Y6uEsNXFq5dZeLPVwlpo4tHKWehRLPZylJk6t3NqLpR7OUhOnVm7txVIPZ6mJUyu39mKph7PUxKmVW3ux1MNZauLQylnqUSz1cJaaOLVyay+WejhLTZxaubUXSz2cpSZOrdzai6UezlITp1Zu7cVSD2epif/d6nSWmjgdpSz1LJZ6OktNnFqpO5BneS71VO/x+3784L9/HNRK3W8/y3Opp7PUxKmVut9+Fks9naUmTq3U/fazWOrpLDVxaOUs9SyWejpLTZxaubWX51LPD0d/vt+eOLVyay/PpZ4fjopW/JcDp7PUxOkbVNf2s1jq6Sw1cWjlLPUslno6S02cWqlXMmex1NNZauLUSr2SOYulns5SE6dW6pXMWSz1dJaaOLVyay+WejpLTRxaOUs9y3Opp7PUxKmVW3t5LvV0z6UmTq3c2oulns5SE6dWbu3FUk9nqYlTK7f2Yqmns9TEoZWz1LNY6uksNXFq5dZeLPV0lpo4tXJrL5Z6OktNnFq5tRdLPZ2lJk6t3NqLpZ7OUhOHVs5Sz2Kpp7PUxKmVW3ux1NNZauLUyq29WOrpLDVxauXWXiz1dJaaOLVyay+WejpLTRxaOUs9i6WezlITp1Zu7cVST2epiVMrt/Ziqaez1MSplVt7sdTTWWri1MqtvVjq6Sw1cWjlLPUslno6S02cWrm1F0s9naUmTq3c2oulns5SE6dWbu3FUk9nqYlTK7f2Yqmns9TEoZWz1LNY6uksNXFq5dZeLPV0lpo4tXJrL5Z6OktNnFq5tRdLPZ2lJk6t3NqLpZ7OUhOHVs5Sz2Kpp7PUxKmVW3ux1NNZauLUyq29WOrpLDVxauXWXiz1dJaaOLVyay+WejpLTfzvVpez1MTpKGWpV7HUy1lq4tRK6dJVLPVylpo4tVK6dBVLvZylJk6tlKVexVIvZ6mJUytlqVex1MtZauLQylnqVSz1cpaaOLVyay+WejlLTZxaubUXS72cpSZOrdzay3v8Xh+O/iy8iVMrt/byHr+Xs9TEoZWz1Ku8x+/l3uM3cWrl1l7e4/dy7/GbOLVyay/v8Xu59/hNnFq5tZf3+L3ce/wmTq3c2stzqZez1MShlbPUqzyXernnUhOnVm7t5bnUyz2Xmji1cmsv7/F7fTj6+1W0WOrlLDVx+gbV6/arWOrlLDVxaOUs9SqWejlLTZxaqd9Sr2Kpl7PUxKmV+i31KpZ6OUtNnFqp31KvYqmXs9TEqZVbe7HUy1lq4tDKWepVLPVylpo4tXJrL5Z6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJQytnqVex1MtZauLUyq29WOrlLDVxauXWXiz1cpaaOLVyay+WejlLTZxaubUXS72cpSYOrZylXsVSL2epiVMrt/ZiqZez1MSplVt7sdTLWWri1MqtvVjq5Sw1cWrl1l4s9XKWmji0cpZ6FUu9nKUmTq3c2oulXs5SE6dWbu3FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tDKWepVLPVylpo4tXJrL5Z6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJ/91qOEtNnI5SljqKpQ5nqYlTK3UHchRLHc5SE6dW6g7kKJY6nKUmTq3U/fZRLHU4S02cWqn77aNY6nCWmji0cpY6iqUOZ6mJUyu39mKpw1lq4tTKrb1Y6nCWmji1cmsvljqcpSZOrdzai6UOZ6mJQytnqaNY6nCWmji1cmsvljqcpSZOrdzai6UOZ6mJUyu39mKpw1lq4tTKrb1Y6nCWmji0cpY6iqUOZ6mJUyu39mKpw1lq4tTKrb1Y6nCWmji1cmsvn5c6Phz9WXgTp1Zu7eXzUoez1MShlbPUUT4vdbjPS02cWrm1l89LHR+O/v5fsFjqcJaaOH2D6rfUUSx1OEtNnFqp31JHsdThLDVxaOUsdRRLHc5SE6dW6p7MKJY6nKUmTq3UPZlRLHU4S02cWrm1F0sdzlITp1Zu7cVSh7PUxKGVs9RRLHU4S02cWrm1F0sdzlITp1Zu7cVSh7PUxKmVW3ux1OEsNXFq5dZeLHU4S00cWjlLHcVSh7PUxKmVW3ux1OEsNXFq5dZeLHU4S02cWrm1F0sdzlITp1Zu7cVSh7PUxKGVs9RRLHU4S02cWrm1F0sdzlITp1Zu7cVSh7PUxKmVW3ux1OEsNXFq5dZeLHU4S00cWjlLHcVSh7PUxKmVW3ux1OEsNXFq5dZeLHU4S02cWrm1F0sdzlITp1Zu7cVSh7PUxP9udTtLTZyOUpZ6F0u9naUmTq3UPZm7WOrtLDVxaqXuQN7FUm9nqYlTK3UH8i6WejtLTZxaqTuQd7HU21lq4tDKWepdLPV2lpo4tXJrL5Z6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOnVm7txVJvZ6mJQytnqXex1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTZxaubUXS72dpSYOrZyl3sVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWrl1l4s9XaWmji0cpZ6F0u9naUmTq3c2oul3s5SE6dWbu0fvdJR6rfUu1jq7Sw1cWqlfku9i6XezlITh1bOUu9iqbez1MSplboncxdLvZ2lJk6t1D2Zu1jq7Sw1cWrl1l4s9XaWmji1cmsvlno7S00cWjlLvYul3s5SE6dWbu3FUm9nqYlTK7f2Yqm3s9TEqZVbe7HU21lq4tTKrb1Y6u0sNXFo5Sz1LpZ6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOnVm7txVJvZ6mJUyu39mKpt7PUxKGVs9S7WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTZxaubUXS72dpSZOrdzai6XezlITh1bOUu9iqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWrl1l4s9XaWmji1cmsvlno7S03871bTWWridJSy1FksdTpLTZxaqXsys1jqdJaaOLVS92RmsdTpLDVxaqXuQM5iqdNZauLUSt2BnMVSp7PUxKGVs9RZLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S00cWjlLncVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKGVs9RZLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S00cWjlLncVSp7PUxKmVW3ux1OksNXFq5dZeLHV+OPrz07KJUyu39o9e6Sj1W+osljqdpSYOrZylzmKp01lq4tRK3ZOZxVKns9TEqZW6JzOLpU5nqYlTK3VPZhZLnc5SE6dWbu3FUqez1MShlbPUWSx1OktNnFq5tRdLnc5SE6dWbu3FUqez1MSplVt7sdTpLDVxauXWXix1OktNHFo5S53FUqez1MSplVt7sdTpLDVxauXWXix1OktNnFq5tRdLnc5SE6dWbu3FUqez1MShlbPUWSx1OktNnFq5tRdLnc5SE6dWbu3FUqez1MSplVt7sdTpLDVxauXWXix1OktNHFo5S53FUqez1MSplVt7sdTpLDVxauXWXix1OktNnFq5tRdLnc5SE6dWbu3FUqez1MT/brWcpSZORylLXcVSl7PUxKmVuieziqUuZ6mJUyt1T2YVS13OUhOnVuqezCqWupylJk6t1B3IVSx1OUtNHFo5S13FUpez1MSplVt7sdTlLDVxauXWXix1OUtNnFq5tRdLXc5SE6dWbu3FUpez1MShlbPUVSx1OUtNnFq5tRdLXc5SE6dWbu3FUpez1MSplVt7sdTlLDVxauXWXix1OUtNHFo5S13FUpez1MSplVt7sdTlLDVxauXWXix1OUtNnFq5tRdLXc5SE6dWbu3FUpez1MShlbPUVSx1OUtNnFq5tRdLXc5SE6dWbu3FUpez1MSplVt7sdT14ejPwps4tXJr/+gVjnKWuoqlLmepiVMrdU9mFUtdzlITp1bqnswqlrqcpSZOrdQ9mVUsdTlLTZxaqXsyq1jqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NqLpS5nqYlDK2epq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLRylrqKpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaaOLVyay+WupylJk6t3NqLpS5nqYlDK2epq1jqcpaaOLVyay+WupylJk6t3NqLpS5nqYlTK7f2YqnLWWri1MqtvVjqcpaa+N+ttrPUxOkoZam7WOp2lpo4tVL3ZHax1O0sNXFqpe7J7GKp21lq4tRK3ZPZxVK3s9TEqZW6J7OLpW5nqYlDK2epu1jqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLRylrqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlDK2epu1jqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLRylrqLpW5nqYlTK7f2YqnbWWri1MqtvVjqdpaaOLVyay+Wup2lJk6t3NqLpW5nqYlDK2ep+4vTUeqezC6Wup2lJk6t1D2ZXSx1O0tNnFqpezK7WOp2lpo4tVL3ZHax1O0sNXFo5Sx1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITh1bOUnex1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFo5Sx1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITh1bOUnex1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNfG/Wz3OUhOno5SlPsVSH2epiVMrdU/mKZb6OEtNnFqpezJPsdTHWWri1Erdk3mKpT7OUhOnVuqezFMs9XGWmji0cpb6FEt9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlTK7f2YqmPs9TEqZVbe7HUx1lq4tDKWepTLPVxlpo4tXJrL5b6OEtNnFq5tRdLfZylJk6t3NqLpT7OUhOnVm7txVIfZ6mJQytnqU+x1MdZauLUyq29WOrjLDVxauXWXiz1cZaaOLVyay+W+jhLTZxaubUXS32cpSYOrZylPsVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri1MqtvVjq4yw1cWrl1l4s9XGWmji0cpb6FEt9Phz9+RnexKmVW/tHr3SUuifzFEt9nKUmTq3UPZmnWOrjLDVxaqXuyTzFUh9nqYlDK2epT7HUx1lq4tRK3YF8iqU+zlITp1Zu7cVSH2epiVMrt/ZiqY+z1MSplVt7sdTHWWri0MpZ6lMs9XGWmji1cmsvlvo4S02cWrm1F0t9nKUmTq3c2oulPs5SE6dWbu3FUh9nqYlDK2epT7HUx1lq4tTKrb1Y6uMsNXFq5dZeLPVxlpo4tXJrL5b6OEtNnFq5tRdLfZylJg6tnKU+xVIfZ6mJUyu39mKpj7PUxKmVW3ux1MdZauLUyq29WOrjLDVxauXWXiz1cZaa+J+tXhv9z//+z//9+vvgf+N0lLHU96h/cTrKrP096l+cjjK/pb5H/YvTUWbt71H/4nSUuSfzHvUvTkeZtb9H/YvTUeaezHvUvzgdZdb+HvUvTkeZezLvUf/icJSy1Ff7//3joKPc2tlS3y/j1v7FqZVbO1vq28qt/YtTK7d2ttS3lVv7F6dWbu1sqW8rt/YvTq3c2tlS378wcdf2Lw6tlKW+X7lc25WlvkeVa/uHo7//nxdb6vtl3Nq/OP2s3NrZUt9Wbu1fnFq5tbOlvq3c2r84tXJrZ0t9/wjKrf2LQytlqe9XLmtXlvoeVdb+4ejva2dLfb+MW/sXp5+VWztb6tvKrf2LUyu3drbUt5Vb+xenVm7tbKnv3+m5tX9xaKUs9f3KZe3KUt+jyto/HP197Wyp75dxa//i9LNya2dLfVu5tX9xauXWzpb6tnJr589LfY9ya2dLff+U1K2d3+P3Pcq9bmdLfY9yr9v5udT3KPe6nS31PcqtnS31Pcqt/YvDRD8c/f2fM1vq28qt/YtTK7d2ttS3lVv7F4dWylLfP44uv6UqS32PKtf2D0d//y/Ilvp+Gbf2L04/K7d2ttS3lVv7F6dW7trOlvq2cmv/4tTKrZ0t9W3l1v7FoZWy1Pfv98valaW+R5W1fzj6+9rZUt8v49b+xeln5dbOlvq2cmv/4tTKrZ0t9W3l1v7FqZVbO1vq28qt/YtDK2Wp7yMmZe3KUt+jyto/HP197Wyp75dxa//i9LNya2dLfVu5tX9xauXWzpb6tnJr/+LUyq2dLfVt5db+xaGVstT3KaiydmWp71Fl7R+O/r52ttT3y7i1f3H6Wbm1s6W+rdzavzi1cmtnS31bubV/cWrl1s6W+rZya//if7c6nKUmTkep31KPYqmHei71fXyQ78kcH47+/A8ncfoG1dqPYqnHh6OiFVvqoZ5LfX9WbKnHh6OiFVvqoZ5LfVuxpR4fjopWbKmHs9TEYQzqudT3sVS+th/OUhOnVurafhRLPZylJk6t1LX9KJZ6OEtNnFqpa/tRLPVwlpo4tVLX9qNY6uEsNXFo5Sz1KJZ6OEtNnFq5tRdLPZylJk6t3NqLpR7OUhOnVm7txVIPZ6mJUyu39mKph7PUxKGVs9SjWOrhLDVxauXWXiz1cJaaOLVyay+WejhLTZxaubUXSz2cpSZOrdzai6UezlITh1bOUo9iqYez1MSplVt7sdTDWWri1MqtvVjq4Sw1cWrl1l4s9XCWmji1cmsvlno4S00cWjlLPYqlHs5SE6dWbu3FUg9nqYlTK7f2YqmHs9TEqZVbe7HU48PR33+1LJZ6OEtNHL5BZ6lHsdTDWWri1Er95cBRLPVwlpo4tXL3ZIqlHs5SE6dW6g7kUSz1cJaaOLVSdyCPYqmHs9TEoZWz1KNY6uEsNXFq5dZeLPVwlpo4tXJrL5Z6OEtNnFq5tRdLPZylJk6t3NqLpR7OUhOHVs5Sj2Kph7PUxKmVW3ux1MNZauLUyq29WOrhLDVxauXWXiz1cJaaOLVyay+WejhLTRxaOUs9iqUezlITp1Zu7cVSD2epiVMrt/ZiqYez1MSplVt7sdTDWWri1MqtvVjq4Sw18b9bnc5SE6ejlKWexVJPZ6mJUyv1W+pZnks91Xv8vm+Zyc+lns5SE6dvUK39LJZ6OktNnFqptZ/FUk9nqYlDK2epZ3ku9XSWmji1Utf2szyXen44+vPNgcSplbq2n+W51PPDUdGK/3LgdJaaOH2D6p7MWSz1dJaaOLVSdyDPYqmns9TEoZWz1LNY6uksNXFq5a7txVJPZ6mJUyt1B/Islno6S02cWrm1F0s9naUmTq3c2oulns5SE4dWzlLPYqmns9TEqZVbe7HU01lq4tTKrb1Y6uksNXFq5dZeLPV0lpo4tXJrL5Z6OktNHFo5Sz2LpZ7OUhOnVm7txVJPZ6mJUyu39mKpp7PUxKmVW3ux1NNZauLUyq29WOrpLDVxaOUs9SyWejpLTZxaubUXSz2dpSZOrdzai6WezlITp1Zu7cVST2epiVMrt/byXOrpLDVxaOUs9SzPpZ7uudTEqZVbe3ku9fxw9PdfLYulns5SE6dv0N2TKZZ6OktNnFq5ezLFUk9nqYlDK2epZ7HU01lq4tTK3ZMplno6S02cWrl7MsVST2epiVMrt/Ziqaez1MSplVt7sdTTWWri0MpZ6lks9XSWmji1cmsvlno6S02cWrm1F0s9naUmTq3c2oulns5SE6dWbu3FUk9nqYlDK2epZ7HU01lq4tTKrb1Y6uksNXFq5dZeLPV0lpo4tXJrL5Z6OktNnFq5tRdLPZ2lJv53q8tZauJ0lLLUq1jq5Sw1cWqlXrdfxVIvZ6mJUyv1W+pV3uP3cs+lJk6t1G+pV3mP38s9l5o4tVK/pV7lPX4vZ6mJQytnqVd5LvVyz6UmTq3c2stzqZd7LjVxauXWXp5LvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJQytnqVex1MtZauLUyq29WOrlLDVxauXWXiz1cpaaOLVyay+WejlLTZxaubUXS72cpSYOrZylXsVSL2epiVMrt/ZiqZez1MSplVt7sdTLWWri1MqtvVjq5Sw1cWrl1l4s9XKWmji0cpZ6FUu9nKUmTq3c2oulXs5SE6dWbu3FUi9nqYlTK7f2YqmXs9TEqZVbe7HUy1lq4tDKWepVLPVylpo4tXJrL5Z6OUtNnFq5tRdLvZylJk6t3NqLpV7OUhOnVm7txVIvZ6mJQytnqVex1MtZauLUyq29WOrlLDVxauXWXt7j9/pw9GfhTZxaubWX9/i9PhwVrfi9wi5nqYnDN+gs9SqWejlLTZxaqfvtV7HUy1lq4tRK3W+/iqVezlITp1bqfvtVLPVylpo4tVL3269iqZez1MShlbPUq1jq5Sw1cWrl1l4s9XKWmji1cmsvlno5S02cWrm1F0u9nKUmTq3c2oulXs5SE4dWzlKvYqmXs9TEqZVbe7HUy1lq4tTKrb1Y6uUsNXFq5dZeLPVylpo4tXJrL5Z6OUtN/O9Ww1lq4nSUstRRLHU4S02cWqnX7aNY6nCWmji1Uq/bR7HU4Sw1cWqlXrePYqnDWWri1Er9ljqKpQ5nqYlDK2epo1jqcJaaOLVyay+WOpylJk6t3NqLpQ5nqYlTK7f2YqnDWWri1MqtvVjqcJaaOLRyljqKpQ5nqYlTK7f2YqnDWWri1MqtvVjqcJaaOLVyay+WOpylJk6t3NqLpQ5nqYlDK2epo1jqcJaaOLVyay+WOpylJk6t3NqLpQ5nqYlTK7f2YqnDWWri1MqtvVjqcJaaOLRyljqKpQ5nqYlTK7f2YqnDWWri1MqtvVjqcJaaOLVyay+WOpylJk6t3NqLpQ5nqYlDK2epo1jqcJaaOLVyay+WOpylJk6t3NqLpQ5nqYlTK7f2YqnDWWri1MqtvVjqcJaaOLRyljqKpQ5nqYlTK7f2YqnDWWri1MqtvVjqcJaaOLVyay+WOpylJk6t3NrL56UOZ6mJQytnqaN8Xupwn5eaOLVyay+flzo+HP1ZwxOnVm7t5fNSx4ejohV/ythwlpo4fYPqfvsoljqcpSYOrZyljmKpw1lq4tRK6dIoljqcpSZOrZQujWKpw1lq4tRK6dIoljqcpSZOrdzai6UOZ6mJQytnqaNY6nCWmji1cmsvljqcpSZOrdzai6UOZ6mJUyu39mKpw1lq4tTKrb1Y6nCWmvjfrW5nqYnTUcpS72Kpt7PUxKmVeiVzF0u9naUmTq3UK5m7WOrtLDVxaqVet9/FUm9nqYlTK/W6/S6WejtLTRxaOUu9i6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWjlLPUulno7S02cWrm1F0u9naUmTq3c2oul3s5SE6dWbu3FUm9nqYlTK7f2Yqm3s9TEoZWz1LtY6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOHVs5S72Kpt7PUxKmVW3ux1NtZauLUyq29WOrtLDVxauXWXiz1dpaaOLVyay+WejtLTRxaOUu9i6XezlITp1Zu7cVSb2epiVMrt/Ziqbez1MSplVt7sdTbWWri1MqtvVjq7Sw1cWjlLPUulno7S02cWrm1F0u9naUmTq3c2oul3s5SE6dWbu3FUm9nqYlTK7f2Yqm3s9TEoZWz1LtY6u0sNXFq5dZeLPV2lpo4tXJrL5Z6O0tNnFq5tX/0Skep++13sdTbWWri0MpZ6l0s9XaWmji1Urp0F0u9naUmTq2ULt3FUm9nqYlTK6VLd7HU21lq4tTKrb1Y6u0sNXFo5Sz1LpZ6O0tNnFq5tRdLvZ2lJk6t3NqLpd7OUhOnVm7txVJvZ6mJUyu39mKpt7PUxP9uNZ2lJk5HKUudxVKns9TEqZV6JTOLpU5nqYlTK/VKZhZLnc5SE6dW6pXMLJY6naUmTq3U6/ZZLHU6S00cWjlLncVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKGVs9RZLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S00cWjlLncVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKGVs9RZLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S00cWjlLncVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKGVs9RZLHU6S02cWrm1F0udzlITp1Zu7cVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S00cWjlLncVSp7PUxKmVW3ux1OksNXFq5dZeLHU6S02cWrm1F0udH47+/LRs4tTKrf2jVzjKWeosljqdpSZOrZQuzWKp01lq4tRK6dIsljqdpSZOrZQuzWKp01lq4tRK6dIsljqdpSYOrZylzmKp01lq4tTKrb1Y6nSWmji1cmsvljqdpSZOrdzai6VOZ6mJUyu39mKp01lq4n+3Ws5SE6ejlKWuYqnLWWri1Eq9klnFUpez1MSplXols4qlLmepiVMr9UpmFUtdzlITp1bqlcwqlrqcpSYOrZylrmKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tDKWeoqlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSYOrZylrmKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tDKWeoqlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSYOrZylrmKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tDKWeoqlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSYOrZylrmKpy1lq4tTKrb1Y6nKWmji1cmsvlrqcpSZOrdzai6UuZ6mJUyu39mKpy1lq4tDKWer64nSU0qVVLHU5S02cWildWsVSl7PUxKmV0qVVLHU5S02cWildWsVSl7PUxKGVs9RVLHU5S02cWrm1F0tdzlITp1Zu7cVSl7PUxKmVW3ux1OUsNXFq5dZeLHU5S03871bbWWridJSy1F0sdTtLTZxaqVcyu1jqdpaaOLVSr2R2sdTtLDVxaqVeyexiqdtZauLUSr2S2cVSt7PUxKGVs9RdLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S00cWjlL3cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKGVs9RdLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S00cWjlL3cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKGVs9RdLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S00cWjlL3cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKGVs9RdLHU7S02cWrm1F0vdzlITp1Zu7cVSt7PUxKmVW3ux1O0sNXFq5dZeLHU7S00cWjlL3cVS94ejPz/Dmzi1cmv/6JWOUrq0i6VuZ6mJUyulS7tY6naWmji1Urq0i6VuZ6mJQytnqbtY6naWmji1Upa6i6VuZ6mJUyu39mKp21lq4tTKrb1Y6naWmji1cmsvlrqdpSb+d6vHWWridJSy1KdY6uMsNXFqpa7tT7HUx1lq4tRKvZJ5iqU+zlITp1bqlcxTLPVxlpo4tVKvZJ5iqc//U3Z3yZHrCq6Fp3KjR1Ak9cdx9fwjrlKo/dYLUatfN4KG3YmjTH2Wy1lq4tDKWeoulrqdpSZOrdyrvVjqdpaaOLVyr/ZiqdtZauLUyr3ai6VuZ6mJUyv3ai+Wup2lJg6tnKXuYqnbWWri1Mq92oulbmepiVMr92ovlrqdpSZOrdyrvVjqdpaaOLVyr/ZiqdtZauLQylnqLpa6naUmTq3cq71Y6naWmji1cq/2YqnbWWri1Mq92oulbmepiVMr92ovlrqdpSYOrZyl7mKp21lq4tTKvdqLpW5nqYlTK/dqL5a6naUmTq3cq71Y6naWmji1cq/2YqnbWWri0MpZ6i6Wup2lJk6t3Ku9WOp2lpo4tXKv9mKp21lq4tTKvdqLpW5nqYlTK/dqL5a6naUmDq2cpe5iqdtZauLUyr3ai6VuZ6mJUyv3ai+Wup2lJk6t3Ku9WOp2lpo4tXKv9mKp21lq4tDKWeoulrqdpSZOrdyrvVjqdpaaOLVyr/ZiqdtZauLUyr3ai6VuZ6mJUyv3ai+Wup2lJg6tnKXuYqnbWWri1Mq92oul7g9H/1l4E6dW7tX+0SsdpXRpF0vdzlITp1ZKl3ax1O0sNXFo5Sx1F0vdzlITp1bKUnex1O0sNXFqpSx1F0vdzlITp1bu1V4sdTtLTZxauVd7sdTtLDXx/7PV+PP+3//8v//91//B+i+PhxlO/R32y+Nh5iX/O+yXx8PM/8T/Dvvl8TDzsv8d9svjYeZ/5n+H/fJ4mHnp/w775fEw88bmd9gvj4eZl//vsF8eDzNvbn6H/fJ0mALW97Avj4fJBbCx/r6SXMCXx2ZyAeysv2ZyAV8em8kFsLX+mskFfHlsJhfA3vprJhfw5bGZXACb69tMoet/eWqm2PV3WLsGKHj9HdauAZ+liksd2+vvK8kFfHn8mckFsL/+mskFfHlsJhfABvtrJhfw5bGZXAA77NtMQex/eWqmKPZ3WFuAwtjfYW0Bn6+KBbDH/r6SXMCXx5+ZXACb7K+ZXMCXx2ZyAeyyv2ZyAV8em8kFsM2+zRTO/penZopnf4e1BSig/R3WFvCZq1gAG+3vK8kFfHn8mckFsNP+mskFfHlsJhfAVvtrJhfw5bGZXAB77dtMge1/eWqmyPZ3WFuAQtvfYW0Bn8OKBbDb/r6SXMCXx5+ZXADb7a+ZXMCXx2ZyAey3v2ZyAV8em8kFsOG+zRTi/penZopxf4e1BSjI/R3WFvDZrFgAW+7vK8kFfHn8mckFsOf+mskFfHlsJhfApvtrJhfw5bGZXAC77ttMwe5/eWqmaPd3WFuAwt3fYW0Bn9eKBbDv/r6SXMCXx5+ZXAAb76+ZXMCXx2ZyAey8v2ZyAV8em8kFsPW+zRT2/penZop7f4e1BSjw/R3WFqD+FPHvsOYBCn1/hzUPUI/Q/g5rHvBJrhg6y+/vK8kFfHl8acgFsP7+mskFfHlqpgD4/eIswL//KD3gy2Mz6QGswL9m0gO+PDaT1wCW4F8zeQ348thMXgNYg3/N5AK+PDaTC2AR/jWTC/jy0Ow9Tplw8niYW8BoJjzUQ7bvUc2Ex2e8//4/jsnjt+kWMJoJj894TbNyDRjqYdvfz6yY8PiM1zQrJjzUA7e/ZsWEx2e8plkx4SFNOHl6aajHbt9vs5nwkCacPDZz14DRTHhIE04em7lrwGgmPKQJJ4/N3DVgNBMe0oSTx2buGjCaCQ9pwslTM2nCo5nwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwsljM7mAZsJDmnDy2EwuoJnwkCacPDWTJjyaCQ9pwsljM7mAZsJDmnDy2EwuoJnwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwslTM2nCo5nwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwsljM7mAZsJDmnDy2EwuoJnwkCacPDWTJjyaCQ9pwsljM7mAZsJDmnDy2EwuoJnwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwslTM2nCo5nwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwsljM7mAZsJDmnDy2EwuoJnwkCacPDWTJjyaCQ9pwsljM7mAZsJDmnDy2EwuoJnwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwslTM2nCo5nwkCacPDaTC2gmPKQJJ4/N5AKaCQ9pwsljM7mAZsLjM15xC7+Z8JAmnDx9m9KERzPhIU04eWzmTHg0Ex7ShJPHZlLEmgkPacLJYzNnwqOZ8JAmnDw2cyY8mgkPacLJQ7MpTTh5PMyZ8GwmPKUJJ4/N3DVgtueEp/rjy69VNxOe0oSTx2/TLWA2E57ShJPHZm4Bs5nwlCacPDWTJjzbc8JTmnDy2MxdA2Z7Tnh+xvvvF+HksZm7Bsz2nPD8jNc0K78VMaUJJ4/fpnsXNJsJT2nCyWMz9zlgNhOe0oSTp2bShGcz4SlNOHlsJq8BzYSnNOHksZn7HDCbCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDWTJjybCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwslTM2nCs5nwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDWTJjybCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwslTM2nCs5nwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDWTJjybCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwslTM2nCs5nwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy2EwuoD0nPKUJJ0/NpAnP9pzw/IxX3ChvJjylCSeP36b0gGbCU5pw8thMilgz4SlNOHlsJkWsmfCUJpw8NFvShJPHw5wJr2bCS5pw8tjMXQNWM+ElTTh5bOauAav97eglnxNOHpu5a8Bqfzt6yeeEk8dm7hqw2t+OXtKEk6dm0oRXe054yeeEk8dmcgHtOeElnxNOHpvJBbTnhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOnppJE17NhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSpmTTh1Ux4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOnppJE17NhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSpmTTh1Ux4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOnppJE17NhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSpmTTh1Ux4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOnppJE17NhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSpmTTh1Ux4SRNOHpvJBbS/Hb0+4/13rU4em8kFtL8dvT7jNc3KX85d0oSTx2/TmfBqJrykCScPzQ5pwsnjYc6Ej2bChzTh5LGZW8DRTPiQJpw8NnMLOJoJH9KEk8dm7hpwNBM+pAknj83cNeBoJnxIE06emkkTPpoJH9KEk8dmcgHNhA9pwsljM7mAZsKHNOHksZlcQDPhQ5pw8thMLqCZ8CFNOHlqJk34aCZ8SBNOHpvJBTQTPqQJJ4/N5AKaCR/ShJPHZnIBzYQPacLJYzO5gGbChzTh5KmZNOGjmfAhTTh5bCYX0Ez4kCacPDaTC2gmfEgTTh6byQU0Ez6kCSePzeQCmgkf0oSTp2bShI9mwoc04eSxmVxAM+FDmnDy2EwuoJnwIU04eWwmF9BM+JAmnDw2kwtoJnxIE06emkkTPpoJH9KEk8dmcgHNhA9pwsljM7mAZsKHNOHksZlcQDPhQ5pw8thMLqCZ8CFNOHlqJk34aCZ8SBNOHpvJBTQTPqQJJ4/N5AKaCR/ShJPHZnIBzYQPacLJYzO5gGbChzTh5KmZNOGjmfAhTTh5bCYX0Ez4kCacPDaTC2gmfEgTTh6byQU0Ez6kCSePzeQCmgkf0oSTp2bShI9mwoc04eSxmVxAM+FDmnDy2EwuoJnwIU04eWwmF9BM+JAmnDw2kwtoJnxIE06emkkTPpoJH9KEk8dmcgHNhA9pwsljM7mAZsKHNOHksZlcQPv3hI/PeP9dq5PHZnIB7d8TPqUJJw/Nzs94//3bTB4Pc38592z/nvAp/z3h5LGZe1L+bH87+pR/Ozp5bOaelD/b344+5d+OTh6bud+KONvfjj7l345OnppJEz7b344+pQknj83kAtrfjj7l345OHpvJBbS/HX3Kvx2dPDaTC/gMGQ9z14CzmfApTTh5bOauAWcz4VOacPLUTJrw2Uz4lCacPDZz74LOZsKnNOHksZl7F3Q2Ez6lCSePzeQCmgmf0oSTx2ZyAc2ET2nCyVMzacJnM+FTmnDy2EwuoJnwKU04eWwmF9BM+JQmnDw2kwtoJnxKE04em8kFNBM+pQknT82kCZ/NhE9pwsljM7mAZsKnNOHksZlcQDPhU5pw8thMLqCZ8ClNOHlsJhfQTPiUJpw8NZMmfDYTPqUJJ4/N5AKaCZ/ShJPHZnIBzYRPacLJYzO5gGbCpzTh5LGZXEAz4VOacPLUTJrw2Uz4lCacPDaTC2gmfEoTTh6byQU0Ez6lCSePzeQCmgmf0oSTx2ZyAc2ET2nCyVMzacJnM+FTmnDy2EwuoJnwKU04eWwmF9BM+JQmnDw2kwtoJnxKE04em8kFNBM+pQknT82kCZ/NhE9pwsljM7mAZsKnNOHksZlcQDPhU5pw8thMLqCZ8ClNOHlsJhfQTPiUJpw8NZMmfDYTPqUJJ4/N5AKaCZ/ShJPHZnIBzYRPacLJYzO5gGbCpzTh5LGZXEAz4UuacPLQ7JImnDwe5kTsaiZ8SRNOHps5EbuaCV/ShJPHZk7ErmbClzTh5LGZM+GrmfAlTTh5aiZN+GomfEkTTh6byQU0E76kCSePzeQCmglf0oSTx2ZyAc2Er894//13XJLHZnIBnyHjYe4acDUTvqQJJ0/NpAlfzYQvacLJYzP3LuhqJnxJE04em7l3QVcz4UuacPLYzL0LupoJX9KEk8dmcgHNhC9pwslTM2nCVzPhS5pw8thMLqCZ8CVNOHlsJhfQTPiSJpw8NpMLaCZ8SRNOHpvJBTQTvqQJJ0/NpAlfzYQvacLJYzO5gGbClzTh5LGZXEAz4UuacPLYTC6gmfAlTTh5bCYX0Ez4kiacPDWTJnw1E76kCSePzeQCmglf0oSTx2ZyAc2EL2nCyWMzuYBmwpc04eSxmVxAM+FLmnDy1Eya8NVM+JImnDw2kwtoJnxJE04em8kFNBO+pAknj83kApoJX9KEk8dmcgHNhC9pwslTM2nCVzPhS5pw8thMLqCZ8CVNOHlsJhfQTPiSJpw8NpMLaCZ8SRNOHpvJBTQTvqQJJ0/NpAlfzYQvacLJYzO5gGbClzTh5LGZXEAz4UuacPLYTC6gmfAlTTh5bCYX0Ez4kiacPDWTJnw1E76kCSePzeQCmglf0oSTx2ZyAc2EL2nCyWMzuYBmwpc04eSxmVxAM+FbmnDy0OyWJpw8HuZE7G4mfEsTTh6bORG7mwnf0oSTx2ZOxO5mwrc04eSxmROxu5nwLU04eWomTfhuJnxLE04em8kFNBO+pQknj83kApoJ39KEk8dmcgHNhG9pwsljM7mAZsL3Z7z/rtXJUzNpwveXx8Pcvx9wNxO+pQknj83cu6C7mfAtTTh5bObeBd3NhG9pwsljM/cu6G4mfEsTTh6buXdBdzPhW5pw8tRMmvDdTPiWJpw8NpMLaCZ8SxNOHpvJBTQTvqUJJ4/N5AKaCd/ShJPHZnIBzYRvacLJUzNpwncz4VuacPLYTC6gmfAtTTh5bCYX0Ez4liacPDaTC2gmfEsTTh6byQU0E76lCSdPzaQJ382Eb2nCyWMzuYBmwrc04eSxmVxAM+FbmnDy2EwuoJnwLU04eWwmF9BM+JYmnDw1kyZ8NxO+pQknj83kApoJ39KEk8dmcgHNhG9pwsljM7mAZsK3NOHksZlcQDPhW5pw8tRMmvDdTPiWJpw8NpMLaCZ8SxNOHpvJBTQTvqUJJ4/N5AKaCd/ShJPHZnIBzYRvacLJUzNpwncz4VuacPLYTC6gmfAtTTh5bCYX0Ez4liacPDaTC2gmfEsTTh6byQU0E76lCSdPzaQJ382Eb2nCyWMzuYBmwrc04eSxmVxAM+FbmnDy2EwuoJnwLU04eWwmF9BM+JEmnDw0e6QJJ4+HORF7mgk/0oSTx2ZOxJ5mwo804eSxmROxp5nwI004eWzmROxpJvxIE06emkkTfpoJP9KEk8dmcgHNhB9pwsljM7mAZsKPNOHksZlcQDPhR5pw8thMLqCZ8CNNOHlqJk34aSb8yOeEk8dmcgGfIeNh7l3Q00z4kSacPDZz74KeZsKPNOHksZl7F/Q0E36kCSePzdy7oKeZ8CNNOHlqJk34aSb8SBNOHpvJBTQTfqQJJ4/N5AKaCT/ShJPHZnIBzYQfacLJYzO5gGbCjzTh5KmZNOGnmfAjTTh5bCYX0Ez4kSacPDaTC2gm/EgTTh6byQU0E36kCSePzeQCmgk/0oSTp2bShJ9mwo804eSxmVxAM+FHmnDy2EwuoJnwI004eWwmF9BM+JEmnDw2kwtoJvxIE06emkkTfpoJP9KEk8dmcgHNhB9pwsljM7mAZsKPNOHksZlcQDPhR5pw8thMLqCZ8CNNOHlqJk34aSb8SBNOHpvJBTQTfqQJJ4/N5AKaCT/ShJPHZnIBzYQfacLJYzO5gGbCjzTh5KmZNOGnmfAjTTh5bCYX0Ez4kSacPDaTC2gm/EgTTh6byQU0E36kCSePzeQCmgk/0oSTp2bShJ9mwo804eSxmVxAM+FHmnDy2EwuoJnwI004eWwmF9BM+JEmnDw2kwtoJrylCScPzbY04eTxMOcBu5nwliacPDZzIrabCW9pwsljMydiu5nwliacPDZzIrabCW9pwslTM2nCu5nwliacPDaTC2gmvKUJJ4/N5AKaCW9pwsljM7mAZsJbmnDy2EwuoJnwliacPDWTJrybCW9pwsljM7mAZsL7M95/f7Y6eWwmF/AZMh7m3gXtZsJbmnDy2My9C9rNhLc04eSxmXsXtJsJb2nCyVMzacK7mfCWJpw8NnOfA3Yz4S1NOHlsJhfQTHhLE04em8kFNBPe0oSTx2ZyAc2EtzTh5KmZNOHdTHhLE04em8kFNBPe0oSTx2ZyAc2EtzTh5LGZXEAz4S1NOHlsJhfQTHhLE06emkkT3s2EtzTh5LGZXEAz4S1NOHlsJhfQTHhLE04em8kFNBPe0oSTx2ZyAc2EtzTh5KmZNOHdTHhLE04em8kFNBPe0oSTx2ZyAc2EtzTh5LGZXEAz4S1NOHlsJhfQTHhLE06emkkT3s2EtzTh5LGZXEAz4S1NOHlsJhfQTHhLE04em8kFNBPe0oSTx2ZyAc2EtzTh5KmZNOHdTHhLE04em8kFNBPe0oSTx2ZyAc2EtzTh5LGZXEAz4S1NOHlsJhfQTHhLE06emkkT3s2EtzTh5LGZXEAz4S1NOHlsJhfQTHhLE04em8kFNBPe0oSTx2ZyAcWExx9nwn/z/3ez9z+qvxv6N4+HKQ94D/vl8TC1gPewXx4PUx7wHvbL42FqAe9hvzwepkTsPeyXx8PUAt7Dfnk8TInYe9gvj4epBbyH/fJ0mDPh8aeY8Psf5QK+PDaTCygm/DaTC/jy2EwuoJjw20wu4MtjM7mAYsJvM7mAL4/N5AKKCb/N5ALKvyc8/jgT/punb9OZ8HvYbzF4mFxAMeH3K8kFlOeE38PkAooJv4fJBRQTfg+TC/jy+P8AuYBiwm8zuYAvj83kAooJjz/OhP/mqZkz4fewtgBnwu9h7V3QZ7z//FsR72HtXZAz4few9i7oM17TrL0Lcib8Nmvvgj7jNc3auyBnwm+z9i7oM17TrL0LciY8/nx5WoAz4fewtgBnwu9hbQGf8YqfWTHh9yvJa8CXx5+ZvAYUE36byWvAl8dm8hpQTPhtJq8BXx6byWtAMeHxx5nw3zw1cyb8HtYW4Ez4Pawt4DNesYBiwu9Xkgv48vgzkwsoJvw2kwv48thMLqCY8NtMLuDLYzO5gGLC448z4b95auZM+D2sLcCZ8HtYW8BnvGIBxYTfryQX8OXxZyYXUEz4bSYX8OWxmVxAMeG3mVzAl8dmcgHFhMcfZ8J/89TMmfB7WFuAM+H3sLaAz3jFAooJv19JLuDL489MLqCY8NtMLuDLYzO5gGLCbzO5gC+PzeQCigmPP86E/+apmTPh97C2AGfC72FtAZ/xigUUE36/klzAl8efmVxAMeG3mVzAl8dmcgHFhN9mcgFfHpvJBRQTHn+cCf/NUzNnwu9hbQHOhN/D2gI+4xULKCb8fiW5gC+PPzO5gGLCbzO5gC+PzeQCigm/zeQCvjw2kwtoJvx62XtL/t9fGslDs5cq5GFlAe8tZHlYWcB7d00eVu6Gvjc25GHlbuj7GVEeVu6Gvm+35WHlbuj7zkUeVu6GvhcBeVi5G/ruSR5W7oYOacLJ0wKkCY9mwuMzXrHNZsJDmnDy+G3KBTQTHtKEk8dmcgHNhIc04eSxmVxAM+EhTTh5aiZNeJTnhN/XrLwGNBMe7t8Tfr94uwZIEx7NhIc04eTx/wHyGtBMeEgTTh6byWtAM+EhTTh5bCavAc2EhzTh5KmZNOHRTHhIE04em8l3Qc2EhzTh5LGZXEB5Tvi9cslrQDPhIU04efw25TWgmfCQJpw8NZMmPJoJD2nCyWMz+TmgmfCQJpw8NpPvgpoJj894xZu9ZsJDmnDy+G3Ka0Az4SFNOHlsJq8BzYSHNOHkqZk04dFMeEgTTh6byWtAM+EhTTh5bCavAc2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE06emkkTHs2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5KmZNOHRTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE06emkkTHs2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5KmZNOHRTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5LGZXEAz4SFNOHlsJhfQTHhKE04emk1pwsnjYe5e0GzPCU9pwsljM3cvaLbnhKc04eSxmbsbOttzwlOacPLYzN0Nne054SlNOHlqJk14tueEpzTh5LGZXEAz4SlNOHlsJhfQTHhKE04em8kFNBOe0oSTx2ZyAc2EpzTh5KmZNOHZTHhKE04em8kFNBOe0oSTx2ZyAe054SmfE04em8kFtOeE52e8/y4VyWMzuYD2nPD8jNc0K78XNKUJJ0/fpjTh2Ux4ShNOHpu5zwGzmfCUJpw8NnOfA2Yz4SlNOHls5j4HzPK3o9/fMpELaCY8pQknT9+mNOHZTHhKE04em8lrQDPhKU04eWwmrwHNhKc04eSxmbwGtOeE52e84n9pmwlPacLJ47fpPgnPZsJTmnDy1Eya8GwmPKUJJ4/N5DWgmfCUJpw8NpPXgGbCU5pw8thMXgOaCU9pwsljM7mAZsJTmnDy1Eya8GwmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ0/NpAnPZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy1Eya8GwmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ0/NpAnPZsJTmnDy2EwuoJnwlCacPDaTC2gmPKUJJ4/N5AKaCU9pwsljM7mAZsJLmnDy0GxJE04eD3P3glYz4SVNOHls5u4FrWbCS5pw8tjM3QtazYSXNOHksZm7G7qaCS9pwslTM2nCq5nwkiacPDaTC2gmvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy2EwuoJnwkiacPDWTJryaCS9pwsljM7mAZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ4/N5AKaCS9pwslTM2nC68vjYe5J+dVMeEkTTh6buc8Bq5nwkiacPDZznwNWM+ElTTh5bOY+B6xmwkuacPLYzH0OWOXfE34f4nZ/Lyh5aiZNeLW/Hb3k345OHpvJBbS/Hb3k345OHpvJBbTnhJd8Tjh5bCYX0Ex4SRNOHpvJBTQTXtKEk6dm0oRXM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5aiZNeDUTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk6dm0oRXM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5aiZNeDUTXtKEk8dmcgHNhJc04eSxmVxAM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk6dm0oRXM+ElTTh5bCYX0Ex4SRNOHpvJBTQTXtKEk8dmcgHNhJc04eSxmVxAM+FDmnDy0OyQJpw8HuY84GgmfEgTTh6bOQ84mgkf0oSTx2bOA45mwoc04eSxmfOAo5nwIU04eWomTfhoJnxIE04em8kFNBM+pAknj83kApoJH9KEk8dmcgHNhA9pwsljM7mAZsKHNOHkqZk04aOZ8CFNOHlsJhfQTPiQJpw8NpMLaCZ8SBNOHpvJBTQTPqQJJ4/N5AKaCR/ShJOnZtKEj2bCh3xOOHlsJhfQ/j3hQ/57wsljM7mA9u8JH/LfE04em8kFtL8dfci/HZ08NpMLaM8JH/I54eSpmTThoz0nfEgTTh6byQW054QP+Zxw8thMLqA9J3zI54STx2ZyAe054UM+J5w8NpMLaP+e8PEZ778/wZw8NZMmfHx5PMz9XtDRTPiQJpw8NnP3go5mwoc04eSxmbsXdDQTPqQJJ4/N3L2go5nwIU04eWzm7gUdzYQPacLJUzNpwkcz4UOacPLYTC6gmfAhTTh5bCYX0Ez4kCacPDaTC2gmfEgTTh6byQU0Ez6kCSdPzaQJH82ED2nCyWMzuYBmwoc04eSxmVxAM+FDmnDy2EwuoJnwIU04eWwmF9BM+JAmnDw1kyZ8NBM+pAknj83kApoJH9KEk8dmcgHNhA9pwsljM7mAZsKHNOHksZlcQDPhQ5pw8tRMmvDRTPiQJpw8NpMLaCZ8SBNOHpvJBTQTPqQJJ4/N5AKaCR/ShJPHZnIBzYRPacLJQ7NTmnDyeJi7F3Q2Ez6lCSePzdy9oLOZ8ClNOHls5u4Fnc2ET2nCyWMzdy/obCZ8ShNOnppJEz6bCZ/ShJPHZnIBzYRPacLJYzO5gGbCpzTh5LGZXEAz4VOacPLYTC6gmfApTTh5aiZN+GwmfEoTTh6byQU0Ez6lCSePzeQCmgmf0oSTx2ZyAc2ET2nCyWMzuYBmwqc04eSpmTThs5nwKU04eWwmF9BM+JQmnDw2kwtoJnxKE04em8kFNBM+pQknj83kApoJn9KEk6dm0oTPZsKnNOHksZlcQDPhU5pw8thMLqCZ8ClNOHlsJhfQTPiUJpw8NpMLaCZ8ShNOnppJEz6bCZ/yOeHksZlcwGfIeJi7F3Q2Ez6lCSePzdy9oLOZ8ClNOHls5u4Fnc2ET2nCyWMzdy/obCZ8ShNOnppJEz6bCZ/ShJPHZnIBzYRPacLJYzO5gGbCpzTh5LGZXEAz4VOacPLYTC6gmfApTTh5aiZN+GwmfEoTTh6byQU0Ez6lCSePzeQCmgmf0oSTx2ZyAc2ET2nCyWMzuYBmwqc04eSpmTThs5nwKU04eWwmF9BM+JQmnDw2kwtoJnxKE04em8kFNBM+pQknj83kApoJn9KEk6dm0oTPZsKnNOHksZlcQDPhU5pw8thMLqCZ8ClNOHlsJhfQTPiUJpw8NpMLaCZ8SRNOHppd0oSTx8PcJ+GrmfAlTTh5bObuBV3NhC9pwsljM3cv6GomfEkTTh6buXtBVzPhS5pw8tRMmvDVTPiSJpw8NpMLaCZ8SRNOHpvJBTQTvqQJJ4/N5AKaCV/ShJPHZnIBzYQvacLJUzNpwlcz4UuacPLYTC6gmfAlTTh5bCYX0Ez4kiacPDaTC2gmfEkTTh6byQU0E76kCSdPzaQJX82EL2nCyWMzuYBmwpc04eSxmVxAM+FLmnDy2EwuoJnwJU04eWwmF9BM+JImnDw1kyZ8NRO+pAknj83kApoJX9KEk8dmcgHNhC9pwsljM7mAZsKXNOHksZlcQDPhS5pw8tRMmvDVTPiSJpw8NpMLaCZ8fcb7789WJ4/N5AI+Q8bD3L2gq5nwJU04eWzm7gVdzYQvacLJYzN3L+hqJnxJE06emkkTvpoJX9KEk8dm7m7o1Uz4kiacPDaTC2gmfEkTTh6byQU0E76kCSePzeQCmglf0oSTp2bShK9mwpc04eSxmVxAM+FLmnDy2EwuoJnwJU04eWwmF9BM+JImnDw2kwtoJnxJE06emkkTvpoJX9KEk8dmcgHNhC9pwsljM7mAZsKXNOHksZlcQDPhS5pw8thMLqCZ8CVNOHlqJk34aiZ8SRNOHpvJBTQTvqQJJ4/N5AKaCV/ShJPHZnIBzYQvacLJYzO5gGbCtzTh5KHZLU04eTzMfRK+mwnf0oSTx2buk/DdTPiWJpw8NnP3gu5mwrc04eSxmbsXdDcTvqUJJ0/NpAnfzYRvacLJYzO5gGbCtzTh5LGZXEAz4VuacPLYTC6gmfAtTTh5bCYX0Ez4liacPDWTJnw3E76lCSePzeQCmgnf0oSTx2ZyAc2Eb2nCyWMzuYBmwrc04eSxmVxAM+FbmnDy1Eya8N1M+JYmnDw2kwtoJnxLE04em8kFNBO+pQknj83kApoJ39KEk8dmcgHNhG9pwslTM2nCdzPhW5pw8thMLqCZ8C1NOHlsJhfQTPiWJpw8NpMLaCZ8SxNOHpvJBTQTvqUJJ0/NpAnfzYRvacLJYzO5gGbCtzTh5LGZXEAz4fsz3n/X6uSxmVzAZ8h4mLsXdDcTvqUJJ4/N3L2gu5nwLU04eWomTfhuJnxLE04em7m7oXcz4VuacPLYzN0NvZsJ39KEk8dmcgHNhG9pwsljM7mAZsK3NOHkqZk04buZ8C1NOHlsJhfQTPiWJpw8NpMLaCZ8SxNOHpvJBTQTvqUJJ4/N5AKaCd/ShJOnZtKE72bCtzTh5LGZXEAz4VuacPLYTC6gmfAtTTh5bCYX0Ez4liacPDaTC2gmfEsTTp6aSRO+mwnf0oSTx2ZyAc2Eb2nCyWMzuYBmwrc04eSxmVxAM+FbmnDy2EwuoJnwI004eWj2SBNOHg9zn4SfZsKPNOHksZn7JPw0E36kCSePzdwn4aeZ8CNNOHls5u4FPc2EH2nCyVMzacJPM+FHmnDy2EwuoJnwI004eWwmF9BM+JEmnDw2kwtoJvxIE04em8kFNBN+pAknT82kCT/NhB9pwsljM7mAZsKPNOHksZlcQDPhR5pw8thMLqCZ8CNNOHlsJhfQTPiRJpw8NZMm/DQTfqQJJ4/N5AKaCT/ShJPHZnIBzYQfacLJYzO5gGbCjzTh5LGZXEAz4UeacPLUTJrw00z4kSacPDaTC2gm/EgTTh6byQU0E36kCSePzeQCmgk/0oSTx2ZyAc2EH2nCyVMzacJPM+FHmnDy2EwuoJnwI004eWwmF9BM+JEmnDw2kwtoJvx8xvvvWp08NpML+AwZD3P3gp5mwo804eSpmTThp5nwI004eWzm7oY+zYQfacLJYzN3N/RpJvxIE04em7m7oU8z4UeacPLYTC6gmfAjTTh5aiZN+Gkm/EgTTh6byQU0E36kCSePzeQCmgk/0oSTx2ZyAc2EH2nCyWMzuYBmwo804eSpmTThp5nwI004eWwmF9BM+JEmnDw2kwtoJvxIE04em8kFNBN+pAknj83kApoJP9KEk6dm0oSfZsKPNOHksZlcQDPhR5pw8thMLqCZ8CNNOHlsJhfQTPiRJpw8NpMLaCa8pQknD822NOHk8TD3SXg3E97ShJPHZu6T8G4mvKUJJ4/N3Cfh3Ux4SxNOHpu5T8K7mfCWJpw8NZMmvJsJb2nCyWMzuYBmwluacPLYTC6gmfCWJpw8NpMLaCa8pQknj83kApoJb2nCyVMzacK7mfCWJpw8NpMLaCa8pQknj83kApoJb2nCyWMzuYBmwluacPLYTC6gmfCWJpw8NZMmvJsJb2nCyWMzuYBmwluacPLYTC6gmfCWJpw8NpMLaCa8pQknj83kApoJb2nCyVMzacK7mfCWJpw8NpMLaCa8pQknj83kApoJb2nCyWMzuYBmwluacPLYTC6gmfCWJpw8NZMmvJsJb2nCyWMzuYBmwluacPLYTC6gmfCWJpw8NpMLaCa8pQknj83kApoJ7894/12rk6dm0oT3l8fDxv/8v/8VzZoJb2nCyWMzdzd0NxPe0oSTx2bubuhuJrylCSePzdzd0N1MeEsTTh6bubuhu5nwliacPDWTJrybCW9pwsljM7mAZsJbmnDy2EwuoJnwliacPDaTC2gmvKUJJ4/N5AKaCW9pwslTM2nCu5nwliacPDaTC2gmvKUJJ4/N5AKaCW9pwsljM7mAZsJbmnDy2EwuoJnwliacPDWTJrybCW9pwsljM7mAZsJbmnDy2EwuoJnwliacPDaTC2gmvKUJJ4/N5AKKCc8/zoT/5v/vZu9/VJ8D/ubxMPVJ+D3sl8fD1ALew355PEx9En4P++XxMLWA97BfHg9Tn4Tfw355PEwt4D3sl8fD1Cfh97BfHg9TC3gP++XpMGfC808x4fc/ygV8eWwmF1BM+G0mF/DlsZlcQDHht5lcwJfHZnIBxYTfZnIBXx6byQUUE36byQV8eWrmTHj+KSb8/ke5gC+PzeQCigm/zeQCvjw2kwsoJvw2kwv48thMLqCY8NtMLuDLYzO5gGLCbzO5gC9PzZwJzz/FhN//KBfw5bGZXEAx4beZXMCXx2ZyAcWE32ZyAV8em8kFFBN+m8kFfHlsJhdQTPhtJhfw5amZM+H5p5jw+x/lAr48NpMLKCb8NpML+PLYTC6gmPDbTC7gy2MzuYBiwm8zuYAvj83kAooJv83kAr48NXMmPP8UE37/o1zAl8dmcgHFhN9mcgFfHpvJBRQTfpvJBZR/T/g9TC6gmPB7mFxA+dvR72FyAcWE38PkAspzwvOPM+G/eXppuOeE38N+i8HD5AI+Q8bD5AKKCb+15QK+PDaTCygm/DaTC/jy2EwuoJjw20wu4MtjM7mAYsLzjzPhv3lq5kz4PawtwJnwe1i7G/oZ7z//vsZ7WLsb6kz4PazdDf2M1zRrd0OdCb/N2t3Qz3hNs3Y31Jnw26zdDf2M1zRrd0OdCc8/X54W4Ez4PawtwJnwe1hbwGe84mdWTPj9SvIa8OXxZyavAcWE32byGvDlsZm8BhQTfpvJa8CXx2byGlBMeP5xJvw3T82cCb+HtQU4E34Pawv4jFcsoJjw+5XkAr48/szkAooJv83kAr48NpMLKCb8NpML+PLYTC6gmfCQJpw8NBvShJPHw9zngNFMeLjnhGfy2MwtYDQTHu454bdZeRc0PuP996Enj9+mW8BoJjw+4zXNyrug4Z4Tfn9m5V3QkCacPP3MpAmPZsLjM17xM2smPKQJJ4/fplxAM+EhTTh5bOauAaOZ8JAmnDw2c9eA0Ux4SBNOnppJEx7NhIc04eSxmbwGNBMe0oSTx2ZyAc2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE06emkkTHs2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5KmZNOHRTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE06emkkTHs2EhzTh5LGZXEAz4SFNOHlsJhfQTHhIE04em8kFNBMe0oSTx2ZyAc2EhzTh5KmZNOFRnhOeQ5pw8thMLqCZ8PiMV3ysbiY8pAknj9+muxs6mgkPacLJYzN5L6iZ8JAmnDw2c3dDRzPhIU04eWomTXg0Ex7ShJPHZu63IkYz4SFNOHlsJhdQnhOeQ5pw8thMLqA8J/w2k9eAZsJDmnDy9G1KEx7NhIc04eSxmbwGNBMe0oSTx2byXVAz4fEZr7g6NRMe0oSTx29TLqCZ8JAmnDw2k9eAZsJDmnDy1Eya8GgmPKQJJ4/N5DWgmfCQJpw8NpPXgGbCQ5pw8thMLqCZ8JAmnDw2kwtoJvw+Q2n+xM9MHpq9j6/Jw8pvRbxPAsnDym9FvA9VyMPKb8a9v58uDyu/Gff+qq88rJjw+yuY8rDym3Hvb6fJw8pvxr2/GCQPKyb8/o6FPKyY8CvG7rD2nPCUJpw8zUma8GwmPKUJJ4/N5AKaCU9pwsljM7mAZsLve3f50mgL+Iz339/szWbCU5pw8vQzkyb8XgT4V/qnNOHksZm8BjQTntKEk8dmcgHNhKc04eSxmVxAM+EpTTh5bCavAc2EpzTh5KmZNOHZTHhKE04em8kFNBOe0oSTx2ZyAc2EpzTh5LGZXEAz4SlNOHlsJhfQTHhKE06emkkTns2EpzTh5LGZXEAz4SlNOHlsJhfQTHhKE04em8kFNBOe0oSTx2ZyAc2EpzTh5KmZNOHZTHhKE04em8kFNBOe0oSTx2ZyAc2EpzTh5LGZXEAz4SlNOHlsJhfQTHhKE06emkkTns2EpzTh5LGZXEAz4SlNOHlsJhfQnhOen/GKj4jNhKc04eTx25SfhJsJT2nCyWMzeS+omfCUJpw8NZMmPJsJT2nCyWMzeTe0mfCUJpw8NpN3Q5sJT2nCyWMzuYBmwlOacPLYTC6g/O3oOaUJJ0/NpAnP9pzwlM8JJ4/N5ALac8JTPiecPDaTC2gmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy1Eya8GwmPKUJJ4/N5AKaCU9pwsljM7mAZsJTmnDy2EwuoJnwlCacPDaTC2gmvKQJJw/NljTh5PEw9zlgteeElzTh5LGZ+xyw2nPCS5pw8tjMfRJe7W9HL2nCyWMz90l4tb8dvaQJJ0/NpAmvZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy1Eya8GomvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ0/NpAmvZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy1Eya8GomvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ0/NpAmvZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy1Eya8GomvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy2EwuoP3t6PUZ779rdfLYTC6g/e3o9RmvaVaeD1jShJOnb1Oa8GomvKQJJ4/NnAesZsJLmnDy2Mx5wGomvKQJJ4/NnAesZsJLmnDy2Mx5wGomvKQJJ0/NpAmvZsJLmnDy2EwuoJnwkiacPDaTC2gmvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy1Eya8GomvKQJJ4/N5AKaCS9pwsljM7mAZsJLmnDy2EwuoJnwkiacPDaTC2gmfEgTTh6aHdKEk8fD3OeAo5nwIU04eWzmPgcczYQPacLJYzP3OeBoJnxIE04em7nPAUcz4UOacPLUTJrw0Uz4kCacPDaTC2gmfEgTTh6byQU0Ez6kCSePzeQCmgkf0oSTx2ZyAc2ED2nCyVMzacJHM+FDmnDy2EwuoJnwIU04eWwmF9BM+JAmnDw2kwtoJnxIE04em8kFNBM+pAknT82kCR/NhA9pwsljM7mAZsKHNOHksZlcQDPhQ5pw8thMLqCZ8CFNOHlsJhfQTPiQJpw8NZMmfDQTPqQJJ4/N5AKaCR/ShJPHZnIBzYQPacLJYzO5gGbChzTh5LGZXEAz4UOacPLUTJrw0Uz4kCacPDaTC2gmfEgTTh6byQU0Ez6kCSePzeQCmgkf0oSTx2ZyAc2ED2nCyVMzacJHM+FDmnDy2EwuoJnwIU04eWwmF9BM+JAmnDw2kwtoJnz8f8rubzeuIzHi8KsIushdInaf6X9ZWcDCiwALJNgFdoFcMyvaImKLAs0kyD5UHiJPlmaXkOTCVdDv0phSu4Ziec744xxCE1beNoMLSCZ8gyasvGsGTfh28vYwdtfEWzLhGzRh5W0z5gG3ZMI3aMLK22bMA27JhG/QhJW3zZgH3JIJ36AJK2+bMQ+4JRO+QRNW3jWDJnxLJnyDJqy8bQYXkEz4Bk1YedsMLiCZ8A2asPK2GVxAMuEbNGHlbTO4gGTCN2jCyrtm0IRvyYRv0ISVt83gApIJ36AJK2+bwQUkE75BE1beNoMLSCZ8gyasvG0GF5BMuEETVt40a9CElbeHsfcBLZlwgyasvG3G3ge0ZMINmrDythl7H9CSCTdowsrbZux9QEsm3KAJK++aQRNuyYQbNGHlbTO4gGTCDZqw8rYZXEAy4QZNWHnbDC4gmXCDJqy8bQYXkEy4QRNW3jWDJtySCTdowsrbZnAByYQbNGHlbTO4gGTCDZqw8rYZXEAy4QZNWHnbDC4gmXCDJqy8awZNuCUTbtCElbfN4AKSCTdowsrbZnAByYQbNGHlbTO4gGTCDZqw8rYZXEAy4QZNWHnXDJpwSybcoAkrb5vBBSQTbtCElbfN4AKSCTdowsrbZnAByYQbNGHlbTO4gGTCDZqw8q4ZNOGWTLhBE1beNoMLSCbcoAkrb5vBBSQTbtCElbfN4AKSCTdowsrbZnAByYQbNGHlXTNowi2ZcIMmrLxtBheQTLhBE1beNoMLSCbcoAkrb5vBBSQTbtCElbfN4AKSCTdowsq7ZtCEWzLhBj8nrLxtBhdwDNkexjygJRNu0ISVt82YB7Rkwg2asPK2GfOAlky4QRNW3jZjHtCSCTdowsq7ZtCEWzLhBk1YedsMLiCZcIMmrLxtBheQTLhBE1beNoMLSCbcoAkrb5vBBSQTbtCElXfNoAm3ZMINmrDythlcQDLhBk1YedsMLiCZcIMmrLxtBheQTLhBE1beNoMLSCbcoQkrb5p1aMLK28PYVVBPJtyhCStvm7H3AT2ZcIcmrLxtxt4H9GTCHZqw8rYZex/Qkwl3aMLKu2bQhHsy4Q5NWHnbDC4gmXCHJqy8bQYXkEy4QxNW3jaDC0gm3KEJK2+bwQUkE+7QhJV3zaAJ92TCHZqw8rYZXEAy4Q5NWHnbDC4gmXCHJqy8bQYXkEy4QxNW3jaDC0gm3KEJK++aQRPuyYQ7NGHlbTO4gGTCHZqw8rYZXEAy4Q5NWHnbDC4gmXCHJqy8bQYXkEy4QxNW3jWDJtyTCXdowsrbZnAByYQ7NGHlbTO4gGTCHZqw8rYZXEAy4Q5NWHnbDC4gmXCHJqy8awZNuCcT7tCElbfN4AKSCXdowsrbZnAByYQ7NGHlbTO4gGTCHZqw8rYZXEAy4Q5NWHnXDJpwTybcoQkrb5vBBSQT7tCElbfN4AKSCXdowsrbZnAByYQ7NGHlbTO4gGTCHZqw8q4ZNOGeTLhDE1beNoMLSCbcj/F++/22lbfN4AKOIdvDmAf0ZMIdmrDythnzgJ5MuEMTVt42Yx7Qkwl3aMLKu2bQhHsy4Q5NWHnbjIlYTybcoQkrb5vBBSQT7tCElbfN4AKSCXdowsrbZnAByYQ7NGHlXTNowj2ZcIcmrLxtBheQTLhDE1beNoMLSCbcoQkrb5vBBSQT7tCElbfN4AKSCQ9owsqbZgOasPL2MHYVNJIJD2jCyttm7CpoJBMe0ISVt83Y+4CRTHhAE1beNmPvA0Yy4QFNWHnXDJrwSCY8oAkrb5vBBSQTHtCElbfN4AKSCQ9owsrbZnAByYQHNGHlbTO4gGTCA5qw8q4ZNOGRTHhAE1beNoMLSCY8oAkrb5vBBSQTHtCElbfN4AKSCQ9owsrbZnAByYQHNGHlXTNowiOZ8IAmrLxtBheQTHhAE1beNoMLSCY8oAkrb5vBBSQTHtCElbfN4AKSCQ9owsq7ZtCERzLhAU1YedsMLiCZ8IAmrLxtBheQTHhAE1beNoMLSCY8oAkrb5vBBSQTHtCElXfNoAmPZMIDmrDythlcQDLhAU1YedsMLiCZ8IAmrLxtBheQTHhAE1beNoMLSCY8oAkr75pBEx7JhAc0YeVtM7iAZMIDmrDythlcQDLhAU1YedsMLiCZ8IAmrLxtBheQTHhAE1beNYMmPJIJD2jCyttmcAHJhAc0YeVtM7iAZMLjGO+3a7XythlcwDFkexjzgJFMeEATVt42Yx4wkgkPaMLKu2bQhEcy4QFNWHnbjInYSCY8oAkrb5sxERvJhAc0YeVtM7iAZMIDmrDythlcQDLhAU1YedcMmvBIJjygCStvm8EFJBMe0ISVt83gApIJD2jCyttmcAHJhAc0YeVtM7iAZMITmrDyptmEJqy8PYxdBc1kwhOasPK2GbsKmsmEJzRh5W0zdhU0kwlPaMLK22bsfcBMJjyhCSvvmkETnsmEJzRh5W0zuIBkwhOasPK2GVxAMuEJTVh52wwuIJnwhCasvG0GF5BMeEITVt41gyY8kwlPaMLK22ZwAcmEJzRh5W0zuIBkwhOasPK2GVxAMuEJTVh52wwuIJnwhCasvGsGTXgmE57QhJW3zeACkglPaMLK22ZwAcmEJzRh5W0zuIBkwhOasPK2GVxAMuEJTVh51wya8EwmPKEJK2+bwQUkE57QhJW3zeACkglPaMLK22ZwAcmEJzRh5W0zuIBkwhOasPKuGTThmUx4QhNW3jaDC0gmPKEJK2+bwQUkE57QhJW3zeACkglPaMLK22ZwAcmEJzRh5V0zaMIzmfCEJqy8bQYXkEx4QhNW3jaDC0gmPKEJK2+bwQUkE57QhJW3zeACkglPaMLKu2bQhGcy4QlNWHnbDC4gmfCEJqy8bQYXkEx4QhNW3jaDC0gmPI/xfrtWK2+bwQUcQ7aHMQ+YyYQnNGHlXTNowjOZ8IQmrLxtxkRsJhOe0ISVt82YiM1kwhOasPK2GROxmUx4QhNW3jaDC0gmPKEJK++aQROeyYQnNGHlbTO4gGTCE5qw8rYZXEAy4QlNWHnbDC4gmfCEJqy8bQYXkEx4QRNW3jRb0ISVt4exq6CVTHhBE1beNmNXQSuZ8IImrLxtxq6CVjLhBU1YeduMXQWtZMILmrDyrhk04ZVMeEETVt42gwtIJrygCStvm8EFJBNe0ISVt83gApIJL2jCyttmcAHJhBc0YeVdM2jCK5nwgiasvG0GF5BMeEETVt42gwtIJrygCStvm8EFJBNe0ISVt83gApIJL2jCyrtm0IRXMuEFTVh52wwuIJnwgiasvG0GF5BMeEETVt42gwtIJrygCStvm8EFJBNe0ISVd82gCa9kwguasPK2GVxAMuEFTVh52wwuIJnwgiasvG0GF5BMeEETVt42gwtIJrygCSvvmkETXsmEFzRh5W0zuIBkwguasPK2GVxAMuEFTVh52wwuIJnwgiasvG0GF5BMeEETVt41gya8kgkvaMLK22ZwAcmEFzRh5W0zuIBkwguasPK2GVxAMuEFTVh52wwuIJnwgiasvGsGTXglE17QhJW3zeACkgkvaMLK22ZwAcmEFzRh5W0zuIBkwguasPK2GVxAMuF1jPfbtVp51wya8Dp5e1h5++YX0CyZ8IImrLxtxkRsJRNe0ISVt82YiK1kwguasPK2GROxlUx4QRNW3jZjIraSCS9owsq7ZtCEVzLhBU1YedsMLiCZ8IImrLxtBheQTHhBE1beNoMLSCa8oAkrb5vBBQQTvu6YCX/N/3qz/SB6Dfiat4ehq6B92GveHoYWsA97zdvD0FXQPuw1bw9DC9iHvebtYegqaB/2mreHoQXsw17z9jB0FbQPe83bw9AC9mGveXcYM+HrLpjwfhAu4ORtM7iAYMK7GVzAydtmcAHBhHczuICTt83gAoIJ72ZwASdvm8EFBBPezeACTt41YyZ83QUT3g/CBZy8bQYXEEx4N4MLOHnbDC4gmPBuBhdw8rYZXEAw4d0MLuDkbTO4gGDCuxlcwMm7ZsyEr7tgwvtBuICTt83gAoIJ72ZwASdvm8EFBBPezeACTt42gwsIJrybwQWcvG0GFxBMeDeDCzh514yZ8HUXTHg/CBdw8rYZXEAw4d0MLuDkbTO4gGDCuxlcwMnbZnABwYR3M7iAk7fN4AKCCe9mcAEn75oxE77uggnvB+ECTt42gwsIJrybwQWcvG0GFxBMeDeDCzh52wwuIJjwbgYXcPK2GVxAMOHdDC7g5F0zZsLXXTDh/SBcwMnbZnABwYR3M7iAk7fN4AKCCe9mcAEnb5vBBQQT3s3gAk7eNoMLCCa8m8EFnLxrxkz4ugsmvB+ECzh52wwuIJjwbgYXcPK2GVxAMOHdDC4g/D7hfRhcQDDhfRhcQLh39D4MLiCY8D4MLiB8Tvi6Yyb8Ne++NdjnhPdhr4uxh8EFHEO2h8EFBBPeteECTt42gwsIJrybwQWcvG0GFxBMeDeDCzh52wwuIJjwdcdM+GveNWMmvA9LC2AmvA9LInaM95t/XmMflkSMmfA+LInYMV7SLIkYM+HdLInYMV7SLIkYM+HdLInYMV7SLIhYgSasvFlAgSasvD2MvQaUZMKFfU74Ut42Y68BJZlwYZ8T3s3CAsox3m//1lDePk32GlCSCZdjvKRZWEBhnxPeX7O0AGjCJZlwgSasvPsLOMYLvmbJhAs0YeVtM7iAZMIFmrDythm7CirJhAs0YeVtM3YVVJIJF2jCyrtm0IRLMuECTVh52wy+BiQTLtCElbfN4AKSCRdowsrbZnAByYQLNGHlbTO4gGTCBZqw8q4ZNOGSTLhAE1beNoMLSCZcoAkrb5vBBSQTLtCElbfN4AKSCRdowsrbZnAByYQLNGHlXTNowiWZcIEmrLxtBheQTLhAE1beNoMLSCZcoAkrb5vBBSQTLtCElbfN4AKSCRdowsq7ZtCESzLhAk1YedsMLiCZcIEmrLxtBheQTLhAE1beNoMLSCZcoAkrb5vBBSQTLtCElXfNoAmXZMIFmrDythlcQDLhAk1YedsMLiCZcIEmrLxtBheQTLhAE1beNoMLSCZcoAkr75pBEy7JhAs0YeVtM7iAZMIFmrDythlcQDLhAk1YedsMLiCZcIEmrLxtBheQTLhAE1beNYMmXMLnhK8CTVh52wwuIJlwOcYL/tdqMuECTVh5+zSZCZdkwgWasPK2GfSAZMIFmrDythkz4ZJMuEATVt41gyZckgkXaMLK22bspyJKMuECTVh52wwuIHxO+CrQhJW3zeACwueEdzP4GpBMuEATVt48zQpNWHl7GPvJuHoM2R7GXgNqMuEKTVh524xdBdVkwhWasPK2GbsKqulzwpXdO/pS3jZjC6jpc8IVmrDyrhk04ZpMuEITVt42gwtIJlyhCStvm8EFJBOu0ISVt83gApIJV2jCyttmcAHJhCs0YeVdM2jCNZlwhSasvG0GF5BMuEITVt42gwtIJlyhCStvm8EFJBOu0ISVt83gApIJV2jCyrtm0IRrMuEKTVh52wwuIJlwhSasvG0GF5BMuEITVt42gwtIJlyhCStvm8EFJBOu0ISVd82gCddkwhWasPK2GVxAMuEKTVh52wwuIJlwhSasvG0GF5BMuEITVt42gwtIJlyhCSvvmkETrsmEKzRh5W0zuIBkwhWasPK2GVxAMuEKTVh52wwuIJlwhSasvG0GF5BMuEITVt41gyZckwlXaMLK22ZwAcmEKzRh5W0zuIBkwhWasPK2GVxAMuEKTVh52wwuIJlwhSasvGsGTbgmE67QhJW3zeACkglXaMLK22ZwAcmEKzRh5W0zuIBkwhWasPK2GVxAMuEKTVh51wyacE0mXKEJK2+bwQUkE67QhJW3zeAC0ueE6zHeb9dq5W0zuID0OeF6jJc0C5+SrNCElbdPk5lwTSZcoQkr75pBE67JhCs0YeVtM2bCNZlwhSasvG3GTLgmE67QhJW3zZgJ12TCFZqw8rYZXEC6d/S+ry655f+lvGm2b2kKDwuflN93h4SHveZtM7aAfWO+dBh7Ddj3OEuHsQXs20Wlw9hrwL7zTjqMLWDfxCQdxq6C9s0l0mFsAftz9+EwaML7U8fpMLiAdO/oC35OWHm3AGjCV7p39HWM99svD5S3zeAC0r2jr2O8pFlaADThK907ev/UJPvvWTLh/VNG8LC0AGjC+6c/wgKgCV/p3tHXMV7wt5lM+IImrLz7pj3GS5ql1wBowle6d/R1jJc0SwuAJnyle0dfx3hJs/QaAE34SveO3pc1bE7JhC9owsq777NjvOBrlkz4giasvG0Gr4KSCV/QhJW3zeBVUDLhC5qw8rYZfA1IJnxBE1beNYMmfCUTvqAJK2+bwfcByYQvaMLK22ZwAcmEL2jCyttmcAHJhC9owsrbZnABv2LC73759PDw8rv7l/sP7798evr88PL4lz8+v/nh6fPL7z9+93b/p/zlP788fPf289P3T5///eH5l8enz2/f7ezz4+eXP3x52f/4y5tPT8+Pf91/4v6n7x8+vzw8P+w/WU7q/seHf7p//vFxh356+OFlH/h3Y47b/hUn4zb3Lwa4nV/j+fz446fz2LV/g/j+tTn/m9hvHF+evrz+qf1747b1rj7bvs37Du3vln95enl5+tk8+Onh/uPD8+uDbd8kZt+PqF59//zdbbxe1fzw9LRb/vqDr89tt/7Tw8u/fXnz5f7Lw/OfHv+6vwD7mm8/y/307l+f83dvvzw9vzzfP768ffP894/7+T7//uN5yvoX/8P5N7y5/+nxx8///Pjy6esX4fUL+uH908ePevzD39z//OU3//jb55/vv//t7/77v9787Zs//PmP79/9X+D9u/9/3of37/7j6flfz1/Zh/8BAAD//wMAUEsDBBQABgAIAAAAIQBkG/0OcgcAANgeAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDYueG1snJnbcqNIEobvN2LegeBi7iwEOmslT8iyEcedju2enWsaIYtoSbCA7e6Z2Ffah5gnm6wDouDXaKx2uCX3V1lJZfLXAXLx09fjQXtNijLNTkvd7PV1LTnF2TY9PS/1Xz7Zd1NdK6votI0O2SlZ6t+SUv/p/od/LN6y4ku5T5JKIw+ncqnvqyqfG0YZ75NjVPayPDlRyy4rjlFF/y2ejTIvkmjLOx0PhtXvj41jlJ504WFevMdHttulcfKYxS/H5FQJJ0VyiCoaf7lP87L2dozf4+4YFV9e8rs4O+bk4nN6SKtv3KmuHeO5+3zKiujzgeL+ag6jWPta0K9F/wb1ZTiHKx3TuMjKbFf1yLMhxozhz4yZEcVnTxj/u9yYQ6NIXlN2AxtX1vcNyRydfVmNs8F3OhufnbF0FfOXdLvUf+/Lnzv6NtlH/64/Yh/Kz//0+wXXyYdCIzEm/4qOdA8+MrmNqSmPnpOPSfVLTs27tPqUfSBA6tWN+4Uh+90vtilJhKVFK5LdUl+Z89AaMxNu8Z80eSuVv7Vyn71tinQbpKeE5EwTgZF/Z2/r7OCQbmmOcMqE/znLvjAHLgXUZ2NNDknMJKhF9PWarJPDYak/DsnHf/nF6c/z2FjHepzqKGw+VSikbbKLXg4VXffXdFvtKTCzN7RGk6lpjfS6lQbmJOnzvqJmqzehBi7F+fbbY1LGNDdoZD2LXTXODhQofWrHlOY43dhj9JV/vwn3o5457I+Z7/ilrLJjfVXZWXSjW8i70bfsZo57E7M/G7BrX+lISeAdzabn6FpHQ4yX36THqIruF0X2ptHkMCmbecSWGnPOnLHQrVHvcuSDEd2WmHV7YP2WOg2D7Euir/ejwcJ4pVsQS5O1MBnxgFmfx7oPSx8DTwJw+XBgd8GmC5wucLvA6wK/O46gC0IFGJSXc3Lorn5Xclg/lpw60LUASiq6Fk8CKKnogk0XOF3gdoHXBX53HEEXhApopYLNOlUnF+dFfeeZMclorKjDGrfVwafxUp82OXkSvRRiA9kAcYC4QDwgPpAASCgJvyetXNDkeH8umDHFOWmmgSTTM3kCYgPZAHGAuEA8ID6QAEioklbkdEffHzkzpshnTeSCzPpN5EBsIBsgDhAXiAfEBxIACVXSinxyS+TMuB25IGrkQGwgGyAOEBeIB8QHEgAJVdKKnJ1V3z3zmfFSn/FDA1/SHyURmyZf9YHYQDZAHCAuEA+IDyQAEqqkFfnshshXzJg20Vmz6j/UqJn7a4Eo1822OewsjMLEajo9AbGBbIA4QFwgHhAfSAAklIQvYK2Emex8916trLg1S1mzBzycWbM6riWzaGtqsjbqZK02alabJ0Q2og0iB5GLyEPkIwoQhRIN+DLYzl/3NHZtl12Z4tjSzl/NFM1Ju6uikzaq6hDZiDaIHEQuIg+RjyhAFNbogvy657Xr6RNHHXPWHLoezJqp8hPsb+QnjVT5AbKle6ux2iByELmIPEQ+ogBRKNEl+d2yva9MsVe2VrwzU+Un7K7LT9i05AfIlt4Vqw0iB5GLyEPkIwoQhTW6IL9bzggrU2y47dlbM1V+gv2N/KSRKj9AtrxkS35g5aCVi8hD5CMKEIUSXZLfLSeNlSm27Xb+aqbKT7Dr8hM2LfkBsuUVW/IDKwetXEQeIh9RgCis0QX53XRcMevDibr61UyVn9zsr2++0kiVHyBbXrIlP7By0MpF5CHyEQWIQokuyM+69CrEnP7VW6DB+VUI70iPuwPleV9sw1ZzGHxEq6caNecfG9EGkYPIReQh8mvUjCtAFLZQ+4UIvSF6/wGPMgJn4jNTpqhkV6eotFGnKCIb0QaRg8hF5CHyEQWIwhrhFCU93JI+8QKitcJxD+zMrExRya7vELWRMkUR2Yg2iBxELiIPkY8oQBRKdGmK3vLmZcXevfJHMuX54sxU+Qm76/ITNi35AbKld3WHQOQgchF5iHxEAaKwRhfkd9P5jr2+4+lTdogzU+UnD2pXdwjZUVn7nxDZiDaIHEQuIg+RjyhAxMoZLG5VfqL8Id6bH5PimZciSiqivLCKwIx2gjOVZRFrMF+Jukin5YFaHsS+AC0jauHJ7rbM5uzBmN4mdxtMk1r4q5XuAGbz1eUGc0wtfBUAZ2NyxucFtEyphfcxmvCpYrSn6mWVxqxglJ0qUbfRqm85lY1O2To7yRIoG3lepKfq55xXFLV9VqS/UY/osKaaSlIkVPHhr4xYDSqMiuf0VGqHZMfLLZPpZNg3R5PhtD8wh7MxTbtClGj6vQttVZazIs1sSsUderabjvoDqqb0aS39nFVUh/mLxj0vRrHGkWlOTbNvDcaW1R9O2LK6yzIa5eVGFpuonL3kWh7lSfEx/Y0SwE42ccSqnPSAqVHAFCkvqC71PCuqIkorqracE/GYp1QxsGYU4MSa0cZZzFlhr3C3PDFieDYfhxYd0ufTr2m1l6kS5bJsuxXt9z9Gx/yfAf+crqhSvF49/vF/7U77+dOHhdGYLQzVK5X2iuiNKtTNlbmwjHNN+v5PAAAA//8DAFBLAwQUAAYACAAAACEAsBH8w2IHAABBIAAAEwAAAHhsL3RoZW1lL3RoZW1lMS54bWzsWU9v2zYUvw/YdyB0b2MndmoHdYrYsZuuTRskboceaYmW2FCiRtJJfBva44ABw7phlwG77TBsK9ACu3SfJluHrQP6FfZISrYYy43TBNi/5OBI1I/vPb5/fI+8fuMoZuiACEl50vKqVyseIonPA5qELe9+v3el4SGpcBJgxhPS8sZEejfW33/vOl5TEYkJgvmJXMMtL1IqXVtakj4MY3mVpySBb0MuYqzgVYRLgcCHQDdmS8uVyupSjGnioQTHQPbecEh9gvqapLeeE+8yeE2U1AM+E3uaNHFmGGywX9UIOZYdJtABZi0P+AT8sE+OlIcYlgo+tLyK+fOW1q8v4bVsElNz5hbm9cxfNi+bEOwvG54iHEyYVnu15rXNCX0DYGoW1+12O93qhJ4BYN+HlVpZijRrvUa1ndMsgOzjLO1OpV6pufgC/ZUZmZvtdrvezGSxRA3IPtZm8I3Kam1j2cEbkMXXZ/C19kans+rgDcjiV2fwvWvN1ZqLN6CI0WR/Bq0N2utl1CeQIWdbpfAGwBuVDD5FgTdMvEuzGPJEzfO1GD/iogcADWRY0QSpcUqG2Acv7uB4ICjWDPAawYUvdsiXM0OaF5K+oKlqeR+kGCJiSu/Ny+/fvHyO3rx8dvz4xfHjn46fPDl+/KOl5UzcwklYnPj628/+/Ppj9Mfzb14//aIcL4v4X3/45JefPy8HQgRNJXr15bPfXjx79dWnv3/3tAS+IfCgCO/TmEh0lxyiXR7D2oxiXMnJQJxtRj/C1JmBI6BdQrqrIgd4d4xZGa5NXOU9EJA8yoA3R48cWfciMVK0hPPtKHaA25yzNhelCriteRU03B8lYTlzMSridjE+KOPdwYlj2u4ohayZO6Wj+05EHDF3GE4UDklCFNLf+D4hJat7SKmj123qCy75UKGHFLUxLVVJnw4cR5pO2qIx2GVctmYwtaOb7QeozVnZqjfJgYuEgMCsRPg+YY4ab+KRwnEZyT6OWVHhd7CKyoTcGwu/iOtKBZYOCeOoGxApy+bcE7DegtFvY8hXpWbfZuPYRQpF98to3sGcF5GbfL8T4TgtlZkmURF7S+6Di2K0w1UZfJu7EaLfwQ44mWvuB5Q45j49EdynoSPS1EH0l5HIsraTf2OavC0ZMwrZ+DIZ57vTBmxNZSGxdSIFz8P9CxPvJh4lOwR8fXbjucy7l3nX+8/n3XmxvGi2nSZYKJKndbGpkuO5RfKQMranxozckaZOlrBZBD0YNAW86eImTVMawWOW3B1cKLCZgwRXH1IV7UU4hRq7alq+UGakQ4lSLqG3M8Om+SQnaJt2kkKZbTrDuu4ZbD6QWG3zwA6vFHvDCRnTKYam/8wZrWgCizJbuXY+ZlUr1Vy1uUurGtFMqnOWNlky2HB2aTA40SZUIQhqF9DyKrToWnboTTAjgda77Ztzs2jWF2oiGeGAZDbS6561UdUYKfeV3I1KbKT7vFNsVODW1GTPwW0RIxXZ1eawy613Hivlze3USjpuT4QjS4rByRJ02PKa9eW6h3yctrwhtLXwGKdgdakLP8xCOBvylbBuf2owG3edWrNZ7pZVOKmwep9ZsJMHUiHVJpaRdQ3zKXMBlpgm3Mi/XAe1XtQCrKe/gxQrDXCGv00K0KNrWjIcEl8VjV0YMWcUBpClUj5SROxFwSEasJHYxWB+7aqwnoBKOJ0wGUG/wFGa1rb55CbnLOiKB1gGZ8cxSyOcpVsdonkkW7iJ44kM5s1Ka8SDtZXKbhZ39qWYkL+gpRTd+H+2FL2fwHHBSqAt4MNJrsBIx2vL40JFHLJQGlG/J+CQy+QO8BY4joXP4FRwnmz+C3Kg/9uYszRMWEPXp3ZpiASF/UhFgpAdSEvG+04hVs32LkuSZYSMRxXElakVe0AOCOvrHLiq93YPReDqJptkacDgTvqf+55F0CDURc4/tfKxwXzW8kBXB7bEsvMXrEVqhaRf2AqapXufqakm6eAtG/sZt1qbsWZWvFxfeKtN4dAH6R/Y/6jwmb2c0Btqn+9CbkVw12DLKwRefcUWHkgnSJseB1A42UHrTJqULViy6vbCyyg4kc4q3QlfiNJ3qXTPqOxJceayc2Lx7dXn2ZSdadjRdbHSLVE1BO3JENXlUd7IGMOYW63ixRMfPAJDb8IR/4jZqyiZwpuJg3RHoMEhNBHQmMBBIjdJ7mgoYv2VD4foyKS4cZbgYA87UsiHwSoUCTCaF9X5FH8k1U3CzXR8AFnF+G4Y5E84yp/8oyR/FJkfQuqymVVfdXkIXC+rarUmLFjfdBRYuH1Zcdd2rrwc2PnKxZLKYPFiC68JPkoCo5OI4KCbBOYMteUlcDfp6RQekwB2FgI7i34ySIUpWwRpqienksjz/47QwwMejMHccFeq7sHPkHHg5zOaAmPY56BW/miEBYjBbiXQkFYbyw24O1XmBcwh8odB/jBKYWuLwGTGC6B2k7ZUy9lmTsaSS297x+bk0tvQgt6WORnEwGy6g5wlMJyp2CvRSSIxiXL9LwAAAP//AwBQSwMEFAAGAAgAAAAhAMdjlejFDAAAiasAAA0AAAB4bC9zdHlsZXMueG1s5F3db6NIEn8/6f4HxLsD2NiJozirSTKWVtpbjTRz0r1iG9to+PABnnX2tP/7doMNjdsFDXTTnZt5yMQOFD+qquu74emXU+BrP9w48aJwoVt3pq654TraeOFuof/723L0oGtJ6oQbx49Cd6G/u4n+y/M///GUpO+++3XvuqmGSITJQt+n6eHRMJL13g2c5C46uCH6yzaKAydFH+OdkRxi19kk+KTAN8amOTMCxwv1nMJjsGYhEjjx9+NhtI6Cg5N6K8/30veMlq4F68dfd2EUOysfQT1ZtrPWTtYsHmun+HKR7FvqOoG3jqMk2qZ3iK4Rbbfe2qXhzo254axLSohyN0rW1DDHlXs/xR0p2Ubs/vCw+PTnp/AYLIM00dbRMUwX+rj4Ssv/8usGyXhm61oulddog/hkmqZuXM6tHDi9OvDufKhxvs7z0zYKy8tNxog1mOmP38Poj3CJ/4auh0Dgw56fkj+1H46Pvsmv5wRu/vlT7Dk+hmDkx+U/V+iL6hnryI9izQs37snFNwKR2TqB57/ntMe1dB/wX/mQvUDNSIb0vTWD8gTeME27M8QjAXOcieCKgXY/FtD0W0Mt1CaTviBhdKNdUZNrzetHMl8PfGjSi4+Lvlj2jQXXUV8KIWc0OcLrRKrWUk3vMwPb1SiQK8Lqp9I0KT6Lt0L3lpC72YRGj1FvVS+nzzuzvx8FCP6r43ur2MOoqBvIwqezYww8FMxQDqxiy60bC+qK1/2uVtyD8CuRNod0LPFutdCXS9O8N1+vXD6nW7uyIP2o4tvAImpcatdWgaecShvW/2aqGiCEMhFGnKWN5X2OS9nNZhY/JmhReb5fBME2jj/RF89PKF9I3Thcog/a+fdv7wcUAYcotcmXWXZcw9G72Hm3xlP2E5LI9zYYxe41i2BTlCChq1q6lno4TDfv7Pl8/mDf2+a9PR3PMhO/Oh9chLsobMchMnETOGBmAQxcH6V6+fVH5p11hSBb7G0gZEgQ61dRvEHZ5CUDmeIUJP/u+cl3tym6hdjb7fH/aXRAP1dRmqKU6/lp4zm7KHR8fJOXM8gzURqKMs6Fnu5RxkhF7Wfu4Eucr8B0fIalCuVyXuBuvGMAXinHLR02I1rEa3VYzSQZsYhz9VMASFctFbBg1F+StUtf1IK8YguTwBQzDrV8IxaakHtrsKPdLbZQ0ycMdeHyBPkZduBVG9hw3jAOpAFE6a2VcnvMqEXJvhpUCfBqlwu09FYCkYi0yh3vlpIuF3c1EOulurVu0djP4In3jhf3TkEGViEumJmE2z92qMUqKjLqKQ+pmH+epdqWzSosVSmYBS9Vyq1KsS9AvMG5SDRc1iEllWaM2m8U5RD7m+qD11ZVbi7RGU2h7kPcctvCgKSaKLD4JBqCiyZLNbhtU/02qsW4VIkIrBoZsJcTONdBLgtPMTitTV/7CoegglLbfktru8tqhFoYxH5RqlQr17ZmImj5CK70KKKrtapHVxsluUteJo1rzNc+VP1Yxd2+/kMysxk1W2xIINiIMDiErrlp95J+Z7mfhx7QDMXa9f2veNjhP9tikGKGqoCnLTGdjaY38Jw0nujGv6I5kPOv+cxE/gFxCDoJTVj9hGcZJG9zThNMtubzTmzWTttGfsPsLs7WnMPBf//ke7swcPFgEB6dR6OC+UdtH8Xen0jkeIR+jf7u5qOBpy0s5AkgYzR6dIGcXxTP6mcTSRmEl2yIp/zMExLeU3BLWfHegTMXh4Y0A1dCLaQWXHlF7PXCY3RMshmuOpGJ0JMWl7//CLxAal3VlVJhaywe2skEmElAzDW0IClRWsx9KZ237+SWH+/kubWY0FaAq3v6/Ris3HiZbcYqF7bgZV/BilhzGytljORjRZBuY6Xkqy7WTirA09LPISZSy3c474MXxm3JoqUky/9YoLrJ5BQEitKrqvR4ahAkLEpWTPYfFD3y/x3cCUQOuRmO1Cy+5JB77wDOguJIfrrQIkRBm8haOvLWgXUbNFBAK4c3kJfF6d6g9g2bj4b8dMzo+fnHUAzYGD29FGyUW7gdhUjBRtlmhbBRhl4hbJRlHggbUUeCPP7QoRFhOiBIrKZDdIJTGhIQKaPSDRgDQ/WOMQVVPvssxnUxHPvA1B8FAlBsJTIAAcNalH/JwIN2qAMVPnEhSJt4DdR+KtIecEmCxRFKiNxANfGsUrxhLpGy1EPEFE7BLHq4QBxL8RzzMtdRB2YYAREyHIyFo96JPgGFuSkgpdxGAGVuqMgGCnoptsIw99SBQdhqeHprlj31qqmzylRe771EKmDUXiRMUBUUsdormkkbZZUqyNRRZE0OD5k29k1FNi6ZAOBMpV1/UWhZsnW3UyQapcBYUGOKR6AIq0olnsZlfTZlkRcfsiv0wBgrRlFZlAxR45jK7uS0k5vL4Y05wfWsBEP5f6g8g3RTrZd+zQxI+z5UDbHWzqOGFhQo0lMh8se+JkP3pQhtAEM/ieNxYDWP4pOM7s5EVseOXMNQLYpKLoarXkNSk9XUYbC+9GDB8M0wqGeiSJqofjWPkLPi1YGSl4on3AyjAZJKaIQNBD38wEMeNo6nzhVvsO+jRpDLBBWnhtWemZSAnPR2YGeIajcKdndsDKRQKctAHtl+3TYMJn4x5kDiRizBVUs33pXQL+VCAyj0kzVrxNBoyd7TUdlrI7tbBfmzCeOkm2DVZCjlTBjn3oZDCvFUDQvNoKZq7AshfDG4ZXIiwhczNR1gSCJmufpBEjFfAyMi3S/IJUuN4TwmrGqYQqbQVFwlps2gFxg5ixv0agEP1EmBk/pt4LXe/lPTAWCmxbmR1Ng0Hovf2KLjt+ul3rrFrm0SFVJickN/7R4O/GKLbpu2O2CEGv68tqy15xqEyO7jnfOu+Jc4St11mr8jsbIp/xbMQ3G05kfr7/hdddkLTowu+755TvF20UWQq9TUCYfQNnPnHZQRinV5OaL2yghW6PpAalJG8gkRMCs7qSd6383tgQVeA8r8WMyjsMNbES1hGQLH1dIr8hjMUArRxOHQE1EpcpWlb7cbDEPVufdp/tIao/0RO4dv7il7BAyK42hHRTSaxux3wBLOibyvm7dCZDBQ7Y6rz23iJxQc92xF1D36CYp6JwJb6P3CYCSpcqnQVUF+VbUOMKFRPsW4SYw+VQzPtMFfylygeDroMiZZAd2QZSiJuWEbrZqYG0ah1ATdEJMqCbohQFQSc0ONWU3LobBG43ng2+ZOYRsNgpYY0DYFfiDmhtKwTI0GMU9V1mhwLE2lhHjQGtd5ZoRj3i5kVKNjBaRDSlU3Yg/2cAoXj47InlmqwGb9wkhfY7q+w3ajQRdqgzdHIFmWdaILNO6z6EwdUYrftznE84l0DCMAvXjCttOw+REWA60KoiwEPv+m6BO00WORTyBmmJmQKcMiqFZIhkUop7wMiwBOoggpbinwGCWKL9LncoXvlu7Q7YQ8HpV+tfEp7SM9daYSqpuWJe1Z7iBIKKIX8TglNp/dt31aF0OCLTEynf3vEc0wfIndrXcqh0R6WwHp8xFUlUHkvki8//Hmtv3B943wbKeIWBT8s1xh46P/p5k4aBTonZ8KTu7YfcSt4pyM3WcgW8UbEjKnynvuBi8C7o+95j4cJCwq4TjXafMa7LzxGiOeMEWMJXZ3ZmBlWeAzlVUXetfl8yEmUYnSXHVgQeXOEgha4UY6flj1zV6prXKvFHrMz0Tgw4c72AMQplqpAgSzSQX4Tk82NZvJLdbVkc9LbHK70iuz2QxiLnfMfSDQVPGzmvCoyegPAroymUl3BhVoy5YP9Ri+VwwVlKlgutcbrKgkpxe1mopal1a9UnkDJA+uVUTY4Wavn0UvnCXe8Vt5w2/xdlotdAJ3of+O39foEyns6uj56E2ixdtmb5+gkT3XU/x49NAWtP+Z538j9P8U/zDLH6aV//EvvGUSIFoIEs8bMREdNxMt8iBMnYnopJlosR4wdSaidjPRon6DqTMRnRJEyxcPI+FvTuWLnbOdgamz8t3slc+FOiBN3bhb5+in34o/LvTy93+5G+8YoHjsfNQX70eUZiQWevn7b95unyKfjaSKtnf8lqTZ/9ox9pBCfH65n799Xo5HD+bLw8ieuNPRfPryNprary9vb8u5OTZf/0I3G/hh8niy7IW+T9PDo2Ek670bOMld4K3jKIm26d06Coxou/XWrpEcYtfZJHvXTQPfQCowN+ZG4HghfrWyZT8mPjoqPt/sGfzX8ruFTnzI4WfbeBF8Evt8PDM/TS1ztJyY1sieOQ+jh9lkOlpOrfHbzH75PF1OCezTbtgt07CsEvz0MfUC1/fCi6wuEiK/RUJCH2tuwrhIwkjwS76/Yk49/w0AAP//AwBQSwMEFAAGAAgAAAAhAJQbDkY+BAAA6gwAABQAAAB4bC9zaGFyZWRTdHJpbmdzLnhtbJRX227jNhB9L9B/IPTSFIVjXXyJA8sLSqJjbRTJlZQE+6jYjC1EF69Ipcnf7GP9Hf6xjpxFLxztQx8M2IfDmTMzh0N6/umtLMgrb0ReV7ZmXOoa4dWm3ubVztbu0+XgSiNCZtU2K+qK29o7F9qnxc8/zYWQBPZWwtb2Uh6uh0Ox2fMyE5f1gVew8lw3ZSbhZ7MbikPDs63Ycy7LYmjq+mRYZnmlkU3dVtLWTB3CtFX+teXuB2KYhraYi3wxP4e5FodsA+HBj+DNK9cW6zj6zNyUhPSOXZP5UC7mw878vGXhOAmJ2cOlgneMsavOuHNDsJ9kFa2JF9NHP7z5nw4j7C1yzpTTL2t2rTL+T6QwUplDvmxNY+YR5wva67GU+kFHMVoufZepvj3/xk9pQFh444eMxZ0l1G/JksSPQhokZEDuaOgH9AcO3BVzb/tjJ1SNdkfjWxWDhIgfEkbdVd9StCQsYHcsTBN1OY065t1+MHJorBr0tzRZU7fLUvWmUQ1BLoY8DDEEJbcsxel4eVZyyRs1TMCrndyr6CPPd3uJcs6eCp61ZMsFgfNwKHjbCNRUCHT6U8KBUFeWecFltoPNgreFQHJJ3w8cdaEunxpOZC2zAtFpeF4UObir2+3piOKFbXk6NjXKuK52LTBHeNbseuDwzOAHvLaIcHw6vqJDUpbq/u0vp2NxOpa8koj3IasqKPObuqe3CBBvkx1y2RaZzJ8JFmrSNs8wo1Rn6zrfoshbTr4H742NnMBolFneIPzMlLQSGo4S/zsEyq80VePb3RCDLzvV7PQNBnZZwm3Qo+/v3RZn1W6aWggQYNVdAiCd0xHLlFab5qzSi06QxPhVDedmW1A3+Vg20bLmoCP5MSwCmHMpmjM0vqMu9Uj/6iPzb1ZpN2OSlLEAybAtn3hD6mfCC34W0zUxVKNEcl4IsqJksOSEkZGpo7N3X4l9duBbdGZBOhLB/cMt7Q4pGm33oBHV633V3cI4WtLL4aIsUZEveqAXUAs2fNkhrCPavqEaaEvUuI8ph0ZFuu/eDSSqinfkRUdyQQ1xkdBdS92l3WAVGRPVqruyyW/E8+GZkLIYdX5FYd2NPHT10gfV9ndX12cGvIHGcOuyt03RivyVk4ec/wGPLhLA+2fHyQV7CHA9TZR0aiDIscfYzrGNEaqGY08stF1HSMBfeUFMoOvwrBQk5nmnq835IBCA11kjiQFfku6Fhw/GPykPWJAMvPhxkHjwSeOBbgwg04E+muiofbSPnmNfGRYydWxzMp2ppXbsma5PVZTaU2uMakE7W5Q6hWhjJDT7ChfYs8fY0rMNqye+oU96MrDMK6ROahsG8MIpTKb6CKPmZNZThBHUBtsa09kVLphl9ZGYGkZPwQx9OuuBx8YUOaa2aVg96MxC1YUG6xOEUtuycNFBIWOrpw6jyb8LPIT/Kou/AAAA//8DAFBLAwQUAAYACAAAACEAzBg58gcIAADsYgAAGAAAAHhsL2RyYXdpbmdzL2RyYXdpbmcxLnhtbOydW4/jthXH3wv0Oxh+55qHdxo7E/AiNkGCZpFN0b4tHFveMerLwHZ2Jgj63Xske2bs7RIpVnAkWPOyQ8uyDi/68/Dy49m33zyuloNP5Xa32KxvhvCGDgflerqZLdYfb4b/+DkRMxzs9pP1bLLcrMub4W/lbvjN7V//8vZxth0/7OJ2gA9Y78b48WZ4t9/fj0ej3fSuXE12bzb35Rq/nW+2q8keP24/jmbbyQM+erUcMUrVaHe/LSez3V1Z7uPhm+HxeZOveNpqslgPb+uc7R82oVwu3Xp6t9keLs23m9UhNd0sb0G9HVVFqNL1LzDx43x+KyUTkj5/V12qv95uHm7N4XKVfLpWfX+8Gy/Xd9ePfTG23/yxUeCKgzg+/piRP7LKOcUqfM7Ri+kng/eL6cHy+tO7xfTdsRamf//0bjtYzG6GbDhYT1bYpN6///D+++Ln8O2Hn3785wcYDmblborN+a/3376jbx5Wc6zUybh83P+w2x9Tg1+3i5vh7ykxL4skSMIUEdQL4gthSWLcFEynwLj6T/VrUOMpNvUe37LvZk9NDOp/Gnm1mG43u818/2a6WY028/liWj69NPjKgBjVjVwX4HfrmAuu4MSb5IjwtiA2Fp7owrgQKS8Kg9ZHt29Hde6f/talODR+VRnH5sHkoZYmY6y5HzbTf+8G6024m6w/lm53X073KI/6YfVr83x7/aCzKv5lubhPiyW+V5NxlT4W9//Sx6HEcTP9dVWu9weRbMtlXXG7u8X9bjjYjsvVLyU24Pa7WZ2hyXi335b76V1lcI6Gf8LMHkr9/EWdy5eMVUXY3Vdln4wf51vUxWSMpgePWEZmpaAU+4Hf8B0RYLmkVbHrKhxM8Q4DVFnsFqZ4w+EtPNbx05Put7v938rNalAlMJ+YnfoNmnzCqj9k7OkWbJOXvNTJ59d2ulxgFcTJflL9pLrrC6K+iM5tKzrPWG2sc57ROer/ROfQYZ2z6IFyJoiiQIlwSRLrKSdJx5QkgHdOXrfO2UGBl9O5obR/OocX9/lnOvSc2cZKFxmlYw9wonTWYaXT4MCwEEmSyhKhOHp0Wzgig3UuQXKM61ePXrv6r/ToHAz0UOnQikuHjNnGSpcZpWMPcKJ03mWlM889ZQyduMGZAysoMRZ9Oo43C2+BaQhXrnR+YZ/OpWI9VDprR+kZs42VrjJKxx7gROmiy6N3GSXIlAj1FGfpkqHSJY3EBTAUR+5MObhun35xpVvBe6h03o7SM2YbK11nlI49wInSZYeVrmUogvAeVwMhERGDIpYbR2gMrHCoeRrjdStdXNinC1wF6aHSRTtKz5htrHRcO/3iyjv2ACdKVx1WuopKalUIIozG0XvUnDiQAYfw4Ky3DGfq9LqVLi+tdE1lD5Uu21F6xmxjpduM0rEHOFG67vIeW+RRWpmIUlqi3KUjxmlH0J27ZKPhjBevPr3JipykRvVQ6cf99z95M/1p2/9zs42VDrhh+kWnjl3AidRNh6XuVXIF9ZpA0jh897g45wsXcDM/CUEBR57syrfZ1IWduhRK91Dquh2nnjHbXOpIyHyZnME+4ETrtsNaj95QrigjEH3ARTlEeLyP+DE4g/7eFkKz63br+tJaN8L0UOvtMHKQMdtc61lK7hyTgy5zchG0BIM7bKA1ij0FTbwDRUThLMRC2UCvfLZ+aceuGOshJwftgHI5s83FnkPl4DNWrsuwnKJJBSdwQU4x3G5DCJY4Y3BQr4xzISBKl64cijUX9uxKIY3YOyiWtQPL5cw2F3uOloNzXA66zctFWniakICnuBgP+I9jCh09pwCF9gL9++veepPVOWVtD3k51g4vlzPbXOw5YA7OiTnoMjJnfRA4Mw8E6TiEYx1uvxmlBZFRsACOm2Cv3LNfGqTRXPcQmWPtIHM5s83FnmPm4Byagy5Tc5obLXgAooXBmTqLAVkaiTtwFK9a4Y2P5ro9u73wMF5r2UNqjrVDzeXMNhd7DpuDc24OugzOCQGeBp6IlBYPuFkHxBYUHT2KPaF7Nyxd+Wr8pefseOilh+Acawecy5ltLvYcOQfn6Bx0mZ1DOq7QiM+hupOvADocxlf7bwUSdcFIsJpdOVGDrER9oPxix1mxFnsIz7F24Lmc2eZqz9FzcI7PQZf5uSLIGDT3JISErh0DKuCk3VvitdIR3T5K376eaG2yQmeM7SE/x9rh53JmG4ud5fg5OAfooMsEnebBG4MDd47nXnDvzWOgCgPVGVekZ/H8OudVOJyrDkhzaddume4hQsfaQehyZpurPYfQVd3AaVSaLjN0OkjvjBCEC4xYIWg1kKcgCS+CYUY7nXx4DUvTxLVbJXvI0LF2GLqc2eZizzF07JyhY11m6ApmixRxp51rh5tvHrl4J4IhEQ+0Fwz32bEnuG6xX3qJDjAEVQ8hOtYORJcz21zt2Xhz5xAd6zJEZ7SuuA+Du28YrkJYqonRihEVNLUYIFRiIKpXrqaJa8etDdZDio63Q9HlzDZXe46iY58Fnes0RadicBGD0wAee8Fpu8GIsgr5+BhVofEwHCvE67T9GGH2K8POAcWpUf+gWd4OR5cz21zuOY6OnXN0rMscHZiEYSYd7rYXHOUelccgkximRhYClFdFKNJrONlDPOmvVTtgFM8eqr0dkI5fKvYcy4F07BykY10G6WJIxqjEcSifACfuYImrYkk7REKUooh88itfpbs0NQsgVXdJuroLq/6jitv/AgAA//8DAFBLAwQUAAYACAAAACEAQVUXPV4BAADEBQAAEwAAAHhsL21lZGlhL2ltYWdlMS53bWa6fvbYLAYwUKtPjO1kAzHvFzMycDIwMF9nAhIMrECSgYEFiJkZORhYgTQ3WATE4mFKjFWrB6n4DlLKCDFplBwNgdEQGIkhAColTMClBgODKbjMQPBA5QULIy+QBLGYGEGFBQcQ/wKXJgwM/6GljC5QBiSuyszEwF/11TaU66utGpgvyCDGus1ChtXS0oB1j2UAq41VDesOqy2s+tY/WBdYu7Nx2cxny7FhZD9ik80ubHuHPdw2mKPf9jzHHlt/zju2Fznfg82CmQ0yS4w1WArZDQz//4NdrcvIBKY/ILllM1+TylquXYYw/SD+LiEEX58nSNdCMEgXJr/GLkRnjV2vpQTY7VwMIL6xc4jONpdvOuau03V3uN7U2+EqbWDuGme4zeW/obHzAqM1dguMxMDqORlA/G0ujsbmro+Nd7iqmu5w5TA3d/W22ObyxsLYudcSZDYzOJEBAAAA//8DAFBLAwQUAAYACAAAACEAy0ugMl4BAADEBQAAEwAAAHhsL21lZGlhL2ltYWdlMi53bWa6fvbYLAYwUKtPjO1kAzHvFzMycDIwMF9nAhIMrECSgYEFiJkZORhYgTQ3WATE4mFKjFWrB6n4DlLKCDFplBwNgdEQGIkhAColTMClBgODKbjMQPBA5QULIy+QBLGYGEGFBQcQ/wKXJgwM/6GljC5QBiSuyszEwF/11TaU66utGpgvyCDGus1ChtXS0oB1j2UAq41VDesOqy2s+tY/WBdYu7Nx2cxny7FhZD9ik80ubHuHPdw2mKPf9jzHHlt/zju2Fznfg82CmQ0yS4w1WArZDQz//4NdrcvIBKY/ILllM1+Tylqu3YYw/SD+LiEEX58nSNdCMEgXJr/GLkRnjV2vpQTY7VwMIL6xc4jONpdvOuau03V3uN7U2+EqbWDuGme4zeW/obHzAqM1dguMxMDqORlA/G0ujsbmro+Nd7iqmu5w5TA3d/W22ObyxsLYudcSZDYzOJEBAAAA//8DAFBLAwQUAAYACAAAACEAHVgU3t8AAAAcBQAAEwAAAHhsL21lZGlhL2ltYWdlMy53bWa6fvbYLAYwUKtPjO1kAzHvFzMycDIwMDczAQkGViDJwMACxMyMHAysQJobLAJi8TAlxqrVg1R8ByllhJg0So6GwGgIjMQQAJUSJuBSg4HBFFxmIHig8oKFkRdIglhMjKDCggOIf4FLEwaG/9BSRhcoAxJXZWZiEGO9Z8Ffdc8CWR3D//9gk3UZmcD0ByT15k7LtM2dykwUwPr5GMydOnVDHd11ShyWaSvZL9N2sHPXibft1H1nk6v/zma9QbztJCMHu6vGSvZlJiUOZSahjleNzZ0mGTGDIw8AAAD//wMAUEsDBBQABgAIAAAAIQCo89SFaQIAAAwHAAATAAAAeGwvbWVkaWEvaW1hZ2U0LndtZrp+9tgsBjBQq0+M7WQDMe8XMzJwMjAwVzMzMDAxsDKBxFiAmJmRg4EVSHODRUAsHqbEWLV6kIrvQGkGRohJo+RoCIyGwEgMAVApYQIsDYAFB4MpuMxA8EDlBQsjL5AEsZgYQYUFBxD/ApcmQMb//2AdukAZkLgqMxNDqTWrdrerhB4q/6M6jK/v9FFH30lCE8afFbzRaVbwKR8JsH4uBhCfP3yjk1mEjvPMiOXOvyPmuvyOmOI6M6LLzSyC1Z0/vMF9VnCDuxhYPScDiG8W8dt9ZkSZx++IHM/fEXe9ZkZc8TaL8PfhDz/lAzJbA6xWiKEgk0WjKiNdoyVdR5Mz/SMQV2m3pNvrVGWw6BZkpus+zDqp65F7UndnXrru+nwW3aUF9joKhVXaCoUfNZcW6Giuz0/X2JnHogFz+45gFs4dwTLCMmDzeRhA/IwwFs7+8HrOkIhSru0R2dySkXd4JCNd+LdHbBUIiVgt2B++UCgjTEYYpA9mTrL/OWkRnzoJmJ9A7BveQRKTvS0lPL3NJJi83SUOeeVKTPRaIlHo9VwizctAEqYXxE7zumkD0wtiZ3tx2VZ6WdlO9Eq13eDVbXvNa7Utk/chW0PvC7ZJ3ldtYXpBbOPEq7YwvSB2SuIF28mJh2z3J662fZrYbcuSlGornWRlq5XEZaufdNMGHo9Atn7SF7ibQWytpMMS0klTJFiSMiSeJjpJ7E9UlpicyC2RkvhX3DjxhzhML4g9z/uHOMxeEDvUm1lCyFtZ4rZXiMRWrykSi73uSCz3UpU84JUt+cZrGdy/ILa133cZUHplYAAAAAD//wMAUEsDBBQABgAIAAAAIQBy8ckAZgIAAAwHAAATAAAAeGwvbWVkaWEvaW1hZ2U1LndtZuyUzUsbQRjGJ8mmJn5gq1BmTUoDRU1MtrlYoiXbQDTGmnip9EN4l/iuwprQmogeSmzMQQ+mRY9p0dBL8VYq1F6EUoRC0INn7anpobY9psQqpWJ3tmxK/4ZmYWZ/z8w87+wMy7O/V1wl2tORRSl3juHHGQOxEmKaMxFiJGYjG+PUZjJYiFl9N2gjjBqNKHVk2YpjdZoY/lSq9bUbqN3A/3gDLCW61TRQg4Nc0zLjr2J5wRma1J6R0cDCwqK2n1qaqHB2pjkEdYaNt5uM5MYw5759l179V5c7dX0yUvacjFCXruchEZyHhSjV/PWE6UosEbTh52AGx/pKeKe/hMOhDPYN2PDdQCXWG56H3vBFbb2VMG3DN+EMegdL2H6zhE+HMrgcsaElWoktRFltp7a2haTinDM9qTgXFY/LqpTVlnYvKgFPepITUnFF+JTYFQYf7ApbU4qwkeSE9VTA45hOux3TZdd6yuPaSCrOrSnOqX97ASLWAoy32rX6jYTpaCxinR0rWnvwbf0avm44xStNp/ikeQ1/ne/B7xdmx762RGPjrcyn12nDOvu+9J7qZ2JckJ7Re1KWNkuP6A4s08ewSUfhG70Obt4LM7zuZeyFvF/3Mu6Goj8IR/5RcIgPISQ+hwlxB+bEY8iJndKKqHsZ+3BF1L2MFcyJeZwTt3FCPMSQaJYdol0+8nfJRb9Xzvur+6rslX18dV+Vu+Q63i4fULP8ih7iEt3GOM3jLapgP/VhgOpexrIUqJ6XcZs0RD9AnL6AVZqBA3ofLvNJmOSX4CW/CV+q52X8I+a+xP5XQn4DAAD//wMAUEsDBBQABgAIAAAAIQAYqdoLZgIAAAwHAAATAAAAeGwvbWVkaWEvaW1hZ2U2LndtZuyU70tTURjHz7a7cnOx0tAzXCAMddN7M7CCxJOwabMyjIwieC7zuSh3y9S5YS8WpC98UQ1Cca+CgiDrhS9EsBe+EiwEhcIXkxCMkJB8FUwCpR/YfW5co78hL5xzP99zzve55xwu3w/vFp8w86keRvXhIcJPaRtzMea452DMzpx2GpOM5rAVMafxLjZHiDx2VKuHacWOMc1sfyod9Ac3cHAD/+MNUEqcNtLACA52xsyMv4ryQrIdMXoiu43Cosho3800MWBvz3QoxgyNVznsrOaKs+78TX7yX12osfRGZ0He6OQhS6dhJpyG5XZu+t2M9FZsJuxFOZLCV5E8Pm3JY641hY8ueNEZ3YqNRNMwEi0z17sYaS/+iKbwblse71zM48dLKcxf9mJH+1ZsuZ1qB821JSyZkIKZuB4c1eWQSy8YLVM3qjfLmbikJBO6snF7SWnrW1Lm+nVlekBSJpPNcuVgpq5ysBCaTMqh6QE9ONcvBa29j4PkGgd/qd+s72GkwzHJlegadik45B7D3uJtXPdsY4t3DF8fVXDqWKLreUk45i8ln1WnDN9XLKr3uXUm4qx6jbeq5/hPOMtnIcqHoI9H4AUPwBfug1M+y0vsg7Umy0t8AtxChkYRgR6hQVY8gCkxCwviM6yI4+qqsLzEDbgqLC9xN66ICVwQ8zglNjErJK1HVGiNolZzi3ptrcnyEtdr3/b3TFyrveEVWo5LWpxvYpjPY4BPYDHvxl/lDbhbbnmJr6q75dZ3iQ+rDv4WAvwxXOdxyPEbsM5vQZUvBb2+Z/By/7zEX2M7fvpfGfsNAAD//wMAUEsDBBQABgAIAAAAIQA/GpL1aQIAAAwHAAATAAAAeGwvbWVkaWEvaW1hZ2U3LndtZrp+9tgsBjBQq0+M7WQDMe8XMzJwMjAwVzMzMDAxsDKBxFiAmJmRg4EVSHODRUAsHqbEWLV6kIrvQGkGRohJo+RoCIyGwEgMAVApYQIsDYAFB4MpuMxA8EDlBQsjL5AEsZgYQYUFBxD/ApcmQMb//2AdukAZkLgqMxNDqTWrdrerhB4q/6M6jK/v9FFH30lCE8afFbzRaVbwKR8JsH4uBhCfP3yjk1mEjvPMiOXOvyPmuvyOmOI6M6LLzSyC1Z0/vMF9VnCDuxhYPScDiG8W8dt9ZkSZx++IHM/fEXe9ZkZc8TaL8PfhDz/lAzJbA6xWiKEgk0WjKiNdoyVdR5Mz/SMQV2m3pNvrVGWw6BZkpus+zDqp65F7UndnXrru+nwW3aUF9joKhVXaCoUfNZcW6Giuz0/X2JnHogFz+45gFs4dwTLCMmDzeRhA/IwwFs7+8HrOkIhSru0R2dySkXd4JCNd+LdHbBUIiVgt2B++UCgjTEYYpA9mTrL/OWkRnzoJmJ9A7BveQRKTvS0lPL3NJJi83SUOeeVKTPRaIlHo9VwizctAEqYXxE7zumkD0wtiZ3tx2VZ6WdlO9Eq13eDVbXvNa7Utk/chW0PvC7ZJ3ldtYXpBbOPEq7YwvSB2SuIF28mJh2z3J662fZrYbcuSlGornWRlq5XEZaufdNMGHo9Atn7SF7ibQWytpMMS0klTJFiSMiSeJjpJ7E9UlpicyCORkvhX3DjxhzhML4g9z/uHOMxeEDvUm1lCyFtZ4rZXiMRWrykSi73uSCz3UpU84JUt+cZrGdy/ILa133cZUHplYAAAAAD//wMAUEsDBBQABgAIAAAAIQBI7bguhgEAAPwFAAATAAAAeGwvbWVkaWEvaW1hZ2U4LndtZrp+9tgsBjBQq0+M7WQDMe8XMzJwMjAwf2YCEgysQJKBgQWImRk5GFiBNDdYBMTiYUqMVasHqfgOUsoIMWmUHA2B0RAYiSEAKiVMwKUGA4MpuMxA8EDlBQsjL5AEsZgYQYUFBxD/ApcmDAz/oaWMLlAGJK7KzMQgxhpgGeITYKkG5gsygNjqvt6Wv3xtLU/7qVnO8WezzA64a2EeuNqCKajA4lSQjkVf8ANz/5Buc55QXfOjoSfMKsOizDTDn5peDs8wLY94YgIzG8TWLD0lg+wGhv//wa7WZWQC0x+Q3LLM56EuY8BfY5h+xoCHust8/hrzgN3GwnAgaJJObLCyjnvIFS33EIQ6ueqHahLlknB7QXzVegR/VsVG/cW1G/Vh5q5SXK++SvGFiQTYXC4GEN9Qbb36FvUADRONjxpbNUy0tmqUaZto7NDZoh6pa6j2W3eV4m9dMbB6TgYQf4v6HD0TDVv9rRr1Bls1ko1MNJYab1F3MzFUe2ECMpsZnDgBAAAA//8DAFBLAwQUAAYACAAAACEAGhxxfYYBAAD8BQAAEwAAAHhsL21lZGlhL2ltYWdlOS53bWa6fvbYLAYwUKtPjO1kAzHvFzMycDIwMH9mAhIMrECSgYEFiJkZORhYgTQ3WATE4mFKjFWrB6n4DlLKCDFplBwNgdEQGIkhAColTMClBgODKbjMQPBA5QULIy+QBLGYGEGFBQcQ/wKXJgwM/6GljC5QBiSuyszEIMYaYBniE2CpBuYLMoDY6r7elr98bS1P+6lZzvFns8wOuGthHrjagimowOJUkI5FX/ADc/+QbnOeUF3zo6EnzCrDosw0w5+aXg7PMC2PeGICMxvE1iw9JYPsBob//8Gu1mVkAtMfkNyyzOeRLmPAX2OYfsaAR7rLfP4a84DdxsJwIGiSTmywso57yBUt9xCEOrnqh2oS5ZJwe0F81XoEf1bFRv3FtRv1YeauUlyvvkrxhYkE2FwuBhDfUG29+hb1AA0TjY8aWzVMtLZqlGmbaOzQ2aIeqWuo9lt3leJvXTGwek4GEH+L+hw9Ew1b/a0a9QZbNZKNTDSWGm9RdzMxVHthAjKbGZw4AQAAAP//AwBQSwMEFAAGAAgAAAAhAG28JWvfAAAAHAUAABQAAAB4bC9tZWRpYS9pbWFnZTEwLndtZrp+9tgsBjBQq0+M7WQDMe8XMzJwMjAwNzMBCQZWIMnAwALEzIwcDKxAmhssAmLxMCXGqtWDVHwHKWWEmDRKjobAaAiMxBAAlRIm4FKDgcEUXGYgeKDygoWRF0iCWEyMoMKCA4h/gUsTBob/0FJGFygDEldlZmIQY71nwV91zwJZHcP//2CTdRmZwPQHJPXmTku1zZ3KTBTA+vkYzJ06dUMd3XVKHJZqK9kv1Xawc9eJt+3UfWeTq//OZr1BvO0kIwe7q8ZK9mUmJQ5lJqGOV43NnSYZMYMjDwAAAP//AwBQSwMEFAAGAAgAAAAhAAmAeswkAwAAKA0AABgAAAB4bC9kcmF3aW5ncy9kcmF3aW5nMi54bWzkV21vmzAQ/j5p/wH5ewqY16AkVduUqVK3VdP2A1xjChpgZDsvVdX/vrOBREkbbY2mal35AGeffXd+7u6JMzld15W1ZEKWvJki98RBFmsoz8rmbop+fE9HMbKkIk1GKt6wKbpnEp3OPn6YrDORrORcWGCgkQkMp6hQqk1sW9KC1USe8JY1oM25qImCobizM0FWYLqubOw4oS1bwUgmC8bUvNOg3h45wlpNygbNTGRqxS9YVZ01tODCYlmpzuQUwQn0bL8mF7zuVlNezZyJrY+kRWMBhK95PnPHTrBV6RmjFXw1i7sdWhzmtB7HQRRsVGaHsbx1p/hv3UbYGzsH/Lru845d1/eGPRDU1vPgry1p57hZ3pT0RvRRfFneCKvMpgg7AUZWQ2rIMyxQC8EsH8AiCVura6l6yVqIcooe0hSfB5epP0pBGvnOuT86v/THoxR78SWO0gvshY96txsmFNKsoMKusiG9bvgkwXVJBZc8VyeU1zbP85KyoWCgXFzfNgk2oT44/TOCb6xfzggSBS/9+E6sP4/Ink1sE/3wNafoEq2PvUWgw4MkgNE1pz+l1fCLgjR37Ey2jCpoDUBmmBIAb6ELV09rH6ZywGBnxQx3ML6tyjYtKygtkmi5R+GPWqYDYs7pomaN6vpGsMrgKYuylcgSCatvGWRQXGUmIJJIQb9B3BAcyEowRQst5hBEPw/AbBQm4m2Q+jiyhaq4XX3mGVQDWShuCmGdC+gZkkBQ1hpOr7sDWfcghX4U40CjYQC3KKgjx4+1nsKCIHIhP31GBjOtkOoT47WlBQgfIjZuyBIS1SVvWKLtNlyDOACuI+yx31Q2rUoAaU4UGVbtMMFfJodDDbpt/x1m6Jfv9ObLWCHA/sAtPT9t2Mg9QEeu53kDgx3LCt4+KwRvkRWCd8wKuGvM12GFjhFwFODoCSOYCu4YIXTHbqcHKvpPGGEc4L759/sT4+d/tf0oHLYcTwzhOPAOOj7ARoaQn7mnvOC24O/zQvgWeSF8x7zgvSYv6OYwlwXfcR1nnxrCOIBbW0cNPtTzP3BZMNci/Sdn9gsAAP//AwBQSwMEFAAGAAgAAAAhAE6Yv4SdAgAA1AsAABQAAAB4bC9tZWRpYS9pbWFnZTExLndtZuxVv2sUQRSe2R/Z88zGqAGVGDmNWWyu0zbcgYKIcGAIrrdH3PIawYO03grpUlilWETsTCFWqay8zkLQVlY40qSyshFBhfi+2X27esf7C7yDud1v5vvxZnZ5+/nj++fK/HpJv//0LG5fbWh1Qin70FVqTrkW5hwatq4pmlInzQzu5q1+v5eA8YOWlc6dZv+zE5idwP94AugS16kb2HS9YXpGhdAvHO3TP+4sjWbh0fhtuslx0WOaNF+j+5+WW7YTuDa1pep0vWrbasXf1Q1vV6/44xbPMW5441auV4X+2NTR1HaRxk0qd3XUgnF1S1c4wBkpOUcXDlUFzNnxPtyqqhq3gB/5X27mOrvQVRmsAwdcYCmDvV7X0jucAR1wb+HdbSmDdeCACyxlsNez+rUOZ0AHfHTq8V0pg3XggAssZbDXqr+1wRnQAf86nXWkDNaBAy6wlMFe4WLjPmdAB7y3dHRPymAdOOACSxnsdWFps8sZ0AG/PPdkU8pgHTjgAksZ7NU5/7XHGdABe8t7hW76vWIdOOACSxnsdXjx0xZnQAf89tLyA2kfrAMHXGApg73eXP7+kDOgA35xpV7UNr0P1oEDLrCUwV5pEMacAR1wGkRiRqWLDBdYyoAP/EbDqHzmjEfDMF40vWNOHRhe1E3ompj8MD6gK3ei/FvAncg1feEbdaQ811FnjI8n+sB/ssZ5o3EU6kFmEgxo34M457mmW65Rt5xesxTXnQbrpMF5DWiPGNjreukxWZ/Ex7xUX+45iDPyz8h/sj7k/rtW1bdv6gmNLqNngOewT4M9JuuT+JiX64u68M6GbfJvl954p3B+02tVfaPhtqkJujTAwPuyLdYn8TEvP194tum9wqj2zvX9vYbvrlJ/AAAA//8DAFBLAwQUAAYACAAAACEAjOpmaB4DAADIDQAAFAAAAHhsL21lZGlhL2ltYWdlMTIud21m7Fa/a1NBHL/3K01iatIESw1GBCsN1FApDbVDKRVKiQ0EqRakGewgvMWh0KEuqbtgiIugswEJ1KFjh4CEkiUILhI7FZycugmixPvcvW9OE75/QVO4vPe59/nxvXf37vq1c/JWqL/yge+/SOH2/aYlIkI43ZAQIeHZ6HNlc6yw8OT1kurBXcz2/fIBGD/lY2Fpp9Hv6A2M3sBFfAPYJRbkbuDIa17tGQZhv3CtcfmLO9vCZjEm22+1m/SCPSYn+8Py/pft9bcTuOYsW0TlddpxxJelN+EP+WeuP+nepj7CK8lvM1ovAn1P1ZGznCCNNint6orLytXru8IBzkjRHCtwMBUQZyr+cpYqgAb4NGXNaZ0T6EwG6cABF5jLIK9q7OMcZUAH3JnYnucySAcOuMBcBnkdRWcXKAM64GLiT57LIB044AJzGeRVi3y/SxnQAe/EPy9xGaQDB1xgLoO87kSOlykDOuBk/HiZyyAdOOACcxnkVYu8vkcZ0AHvxOurXAbpwAEXmB+H9jqK3l8346ivAhcT+2v8OLQOHHCRw8+H9qrGTjbMfOyvAXcm0gV+PrQOHHCRw68r7TUV/1Ey6ypdAD5N7RX5daV14ICLHP770F4ryXeb5vvYKwL7k7sl/vvQOnDARQ6XQV7nVz5tme98twT89GrvAZdBOnDABeYyyCuV3nhMGdABN6+NP+QySAcOuMBcBnlVr89sUwZ0wE9uvHrEZZAOHHCB2TkPvNZvFsqUAR3w/PTzoLbhPZFqAAdcYC6DvDLZRj8DOuBMts1mGF1bcYG5DPjAr1lp9+eccLPSKCfUeRESi4onM5Gr8hvlRXml00ef/3T6eOosOJenkM51RVL5jLE+8B+sMaY0rkA9yHSzLTnuVjAWT52Qt+QJOfzMFlR3JluTGryvlhwjGsZa63sM1sfx0c/Vpz1b5a7070p/zTP1Iff/Z6a+uqqnoXRdOQeYh7ps5DFYH8dHP19fewve3cqh9D/se2Pd4v0NPzP1NStnqiboMlk0rJcztj6Oj35+fuEp61LNjJ3q+/cZ/tcS4i8AAAD//wMAUEsDBBQABgAIAAAAIQB44r8tuQYAANAaAAAUAAAAeGwvbWVkaWEvaW1hZ2UxMy53bWbsWF1sFFUUPju7dxYKlKaki4YfpelSWtmwu2ljDdQY64NBH0QKJE009SeKJkaUvwd2E0CDD9CEn6REXwiRB0zaBx+AvpRgCGLAlgcbiRKiSQvREENjiK2EgPeb2TNnZqeH6LOQDJ1zz/ed79xzztxO5+rIt1+Q929Duafn1zrc3u9N0Gyi5GvziFwyDtZS9komZpGxP+d4K7ib6/T0bCgDMWXdlPAjPfr/UQUeVeD/WAGcEm32NEjan+3emSEWzotUwh4p3hniJHBYpO11zztNHlTOmJxdn2Xv7zomOE4QNZdwqMb+bEomqaGzb3FD52DGZPoWy5pvm8xgxudThf/AyyOXSFbU+JDyo6ao1otqQlH9SFDxMYlKBMkAKlBfUp9ayBmw3bhgpMJLVniiwTxgwIWtacAPXHftrMdYg+2NdX1LfF5cg3nAgAtb04AfuIs1Xz/OGmyfnndxqabBPGDAha1pwA/cofTkItZge9Ocj57UNJgHDLiwNQ34gbucOr2UNdheO7vcqGkwDxhwYWsa8AO33/ljGWuwfTx9vUnTYB4w4MLWNOAHbpx2ZVmD7c1uubnOm1WX+p2flwG726HG/vRkEzAD6UtNPPn+2cOTb7w5nLRPAM98vRcnrcZB/Ooc53qcFLHWcHqs6VT6ZmXfxns6s/bpRB5Rn0OcN/Dg91lut7utGXsqufuafS0/z1wiRZyfhhddeTY5P4651f28udc9HMRGPZEf9KI+yQ948Le4m5tv0TtZ9OEaHcxq+Wl40Y3nxzEv0GfZK/RxEJvzg17UJ/kBD/4UfZo95vzlzcBOZ6LSq3j9NLzoxvPDXCHmHmd0mcyB9Dfuk3MRtSNa0xKeX7aJLq3gmcYa0UstwMuab580a1t5XsI9CNda64eGx7o2z9zvve6HzWX3k9i8YBaiPukH8OCvd3c2HzEvtCL3YfNKq5afhhfdeD845pB5q/WE6Q1i87xAL+pzgt9p9rdxy4Bp8/ICl+iNFs6N+ViHBnA4P7JJh3APLttEb7aIdjj+9hWjtN2byWnakyV6Iogv3KUt8LEe7jEf4DEG90Q7Vvi5OcTPMuPG6PWs9FBmEbyoT2YR84V9Ed1ZKTN2Z6V9l8hhXdZ8+12Ty/G7wMPqVl2Tf1PH6n1xvc+Zjtaz5uVYT1H/qE9mDnjwD5sXW9eZp3LIu2xW5bSZ0/CiG585jrnLdNn4XUFs3iv0or7wTCy0HFw5j0sU5yOm71+Y43qCQyQ2eKId7ivi5iz2fl56eD9PNL+AdVnz7ZOmLi991XOTvvq6vNeH5VrdV97TLruXsu1N9bOGPUZ9obOk0st1traHTX0eeZ81tXn1LFHwojvTWeLHPGca8wNmeRCb9wq9qC/c17/zJ8zdVcgLXKLlher9YR1+4LieuCeazkt9lxdEO9zX+QVwiQ4WuIdsj9MvbeE12Jvd60Xpq55btS7v9WG5xp9Xf09DZmrVsKmJ1Q17jPqkr8BjH0dMJr/eHS8i77J7taj1VcOL7kzvPH7Mve6t4hb3zyB28LxavahP8gMeOfW63xWv0aU21PYW3WnT8tPwojvTO48fc4zutY3SjSA25we9qC88d6sL0/STlxe4RDdic4d15A0c9xv39j2jIP2fKIi2zB3P0n7ngw6eMdQD9vF0uZ3fRcK1CddAq5OGx7r+LuL3Yav7TbHkjsX6iB5FfdJH4JF3t3uz2Jfe147cT6W3tWv5aXjRjfeRYw7b+APpg0Fs7iP0oj7JD3jw+9Pvt+92ejpQ335nd4eWn4YX3ZneXf2Ye5wDHTudHUFszg96UZ/kBzxyOua83TFFP3rzdIV+U58DDS+6Mz8HiHmBfmiTOZD3mbhP5pTn8XLqy9U8p6gn7LWzrz+tffVAfScT8rcBn5kcD1zEgF09l6zDGofS7z3La+DB3jTn92d8XvxbBPOAARa2psGxLtZ89RxrgAf79LwjFV5cg3nAAAtb0+BY3bWvPs8a4MHeWPf9Gm0fzAMGWNiaBsdaUr+hizXAg9244ECnpsE8YICFrWlwLPv9KNAAD7bJjKgawhvxsLA1DcRBvNHSSCfvg+3R0mAXn4uLPNxI5+0GXNAf7Fpkr//6LUKLg3XtvIQWNG83nLe65yt7kecp7pPn3WSOermCN1rChb0eDWL4mvItQsNjXcvPj3m+a8LGn7Dx+azj8wi6UZ/kN+TlM+jxJmwP0Iche2nnpYbHup7fSCdiT5TO2PhngticX9wn+Y2Wxr2cwDMZXJiXcTU/DY91vb+IecbOFS7ZO+cX9uGbM9E/AAAA//8DAFBLAwQUAAYACAAAACEASHJVNPSDAABTBwQAGAAAAHhsL3dvcmtzaGVldHMvc2hlZXQxLnhtbKzda3Mc17Ue4O+pyn9gmG+pOiLBG0iX5FRj7vf79RtNQRbLoqiQtH18UvnvWQOip3v3fogj+0wqsZRn1u4ZAO9aaAwXoe//979/+OXR324/fX7/8dcfHl999/Txo9tf33388f2vf/7h8Wbd/bfXjx99/vL21x/f/vLx19sfHv/j9vPj//3H//7fvv/7x09/+fzz7e2XR3GFXz//8PjnL19++8OTJ5/f/Xz74e3n7z7+dvtrPPLTx08f3n6J/++nPz/5/Nun27c/3h368MuTZ0+fvnry4e37Xx9/vcIfPv2ea3z86af3727bH9/99cPtr1++XuTT7S9vv8Tr//zz+98+l1f78O73XO7D209/+etv//bu44ff4hJ/ev/L+y//uLvo40cf3v1h8OdfP356+6df4uP+96sXb989+vdP8X+fxf97Xj7NnWfP9OH9u08fP3/86ct3ceUnX19z/uG/efLmydt35yvlH//vuszViyefbv/2/vQFrC717F97SVcvz9d6Vl3s+b94sVfni50+XZ/+8Nf3P/7w+P8+vf8//xb/vDr9z9Pqf8rH/t/jP35/l5P5p0cRxtvp2w/xNVid4nYVD315+6fWx18+fnr06c9/+uFxt/vmWfvpy6ePn/zx+9/e/vl2dftl81scfPvXLx/n8f+/idT9JQIa0f7p/Zf1nUXUT+VP7p/kj9//+D7ydPocPvp0+9MPj4urPxTr51d317yr2b6//fvn+xd1+vdH8RpWt7/cvvtyGx/U1eNH//Hx44fVu7e/3E5Pif8l7Gk84alL/vTx419ORwZR+DRe/W9vf7199I/Vb5G1Hx5He335+Nv49qcvrdtf4lTx5vGjt+++vP/b7TzKfnj8p49fvnz8cHr8rg+/BP306eN/3P56evmf717A6UWfrpkWf73I14v2rl7F6f9z95Gd/v38kZ9eVvlZqH+E3buujc/hj7c/vf3rL1+WH//ev33/55/jBV89++76ZXw5T/3whx//0b79/C4aMT6y756drvvu4y/xaYr/ffTh/WmgRB+9/fe7f/79/Y9ffo5/e/Pd65cvX7x6fbrK5y//ODXX1dP4NPzp9vOX7ulTEmfe/fVzfNS7+xP31/16xcjl3RXjn+UV40D9Qg8cjhzeHY5/ng9/9/L66fOrZ7VX87tfy4v7y8U/y8s90+UeeEXxtHevKP6JD+d3v5L4+t5dJv55f5k33z17/fLq5at/6QO7vr9cfFn+1Q8scnz3iuKf5SVe/ldeUvTifZRObXWfjFffXV89ffO8HqUHw3N1zmPt8/30n71I+ck+dVX5Sp5/9+LZy+vXjRz9/P7HH2+/tsEDGbgqP92nf7m/4LO777tfu+PhDykKv7ZY9cV6Fs14/uL/ztdQfr2uqi/Y6++uXjy9C9Dvu8az8kt0+pdzDM9foYeauvy6PIt/KT8DnANPvg6Yu5ncfvvl7R+///Tx74/iW+dpCMQUjDl/9YcXp3F3GivxsXx91q8D7a7qboh9a4LF6DpdrDhdLaqvoi4m0ueY2n/749Pvn/wthuW7+5qb+5pX8STnmtcv06LWfdH13XeSu2u3c+rk1M2pl1M/p0FOw5xGOY1LuvvOePdSJ/f04vndCD59ZqZlVczf80d9lX7Qs7KmOjYvP6F333zuLr4oP3/1z/GbxqWW5bnq87fKaZ3TJqdtTruc9jkdcjrmVJxDU73WogzJ1zuJr9kqM1G3MhR1K1NRtzIWdStzUbcyGHUrk1G3Mhp1K7NRtzIcdSvTUbcyHnUr41C3cx5qn6syEPU6fP0LBKBIE/AkZsJ5MERQLzgYTlc7DYaY1Of4P2sMhvua67gtONe8aRS1yqKX59Zq59TJqZtTL6d+ToOchjmNchqXVPXu5J5eVLNiqo/6eWMw5Befl5/Q1+fPw+KeXj04GMpztcGQ0zqnTU7bnHY57XM65HTMqShgN7AyE8lgQF2ZimQwoK7MRTIYUFcmIxkMqCuzkQwG1JXpSAYD6mawcx7qgwF1S9gKliYgGQzxQ8AFB8Ppas3B8KIxGO5r0sHQ6JFWWVQbDDl1curm1Mupn9Mgp2FOo5zGJdUGwz3VB4M+6sZt0iy/+Lz8hL6pBsM9xe3l6SfN0+3IsqyqjYGc1jltctrmtMtpn9Mhp2NORQG7gZUJSMYA6soMJGMAdWUKkjGAujIHyRhAXZmEZAygbgKbwsovfnJ/gLoFDF//YoW6NAHJGIjv0hccA6erNcfAq8YYuK95eAyURbUxkFMnp25OvZz6OQ1yGuY0ymlcUm0M3FN9DOijvm7cH+QXn5ef0NoYuKfTT5nVD16NWbssz9UGQ07rnDY5bXPa5bTP6ZDTMaeigN3AWrA2rExFMhhQV+YiGQyoK5ORDAbUldlIBgPqJrApbAY756F+f4A6fP2LFerSBCSD4fSO4OXeUThdrTkYXjcGw31NOhgabyiUNbW5kFMnp25OvZz6OQ1yGuY0ymlcUm0u3FN9LuiDvmq81zLLrz4vP6G1wXBPpzeRqvcmmu8olOdqgyGndU6bnLY57XLa53TI6ZhTUcBuYC1YG1bGIhkMqCuDkQwG1JXRSAYD6spwJIMBdRPYFFbGIbljQN0CtoStYGkCksFwenfxnxgMd39e8uXn9+/+cvPx6x9v6A9PXsZ7jF/fH7p/8zLeqy7vcm/u6fr6TK2Sqp+b2zl1curm1Mupn9Mgp2FOo5zGJVWdOrmnF1//zOjujcV7el315ayk6jMxLz85L6qfCkqqrrUsqdbjOa1z2uS0zWmX0z6nQ07HnIoCVn696/kuv+DJTwU4W37Jkx5HXflFT3ocdeWXPelx1JVf+KTHUVd+6et1U9SVX/ykx1G3gOHrX6xQlyYg6fF4f++f6PHn38UE+Sda/HT1uBl4VTXvTU6tnNo5dXLq5tTLqZ/TIKdhTqOcxjlNcprmNMtpntMip+U91eKxymmd0yanbU67nPY5HXI65lQUsPLrnbQ46sqveL2u/JInLY6z5Rc9aXHUlV/2pMVRV37hkxZHXfmlT1ocdeUXP2lx1JVf/nodvv4FAlCkCUha/PQnrNm38Xh6/onh61ffnf4k/etj512Ib+xBlN/JT89w2piINySq+9HmnxaURfHmZVXUfFOQRY0fedssarzT1lHR68Zr6qroZeOH9R6frvFeR59P1/joBrxS4+mGfE2NpxvxSo0fs8YsepP+nDVR0bPGjyVTFV03/9CDn4LGlea/5zO+4Gtq/nxzXxTNUuXpZeNTsKqKynvMdU6bnLY57XLa53TI6ZhTUcBuYC1Ymf9kVKKuTHe9rgxzMipxtoxqMipRVwYxGZWoK2OWjErUzWBlZupny4gkoxJnEYAiTUAyKmPFIRmVpx2K5xGwf24cnq5yuuu5vlunaOT25sFHW/ePXj2/O9to+/aDj3aqR2vvFzYu0U0v8fr6aaNDe1VB2TL99EwszzYm8kDP/KZRNGRRY2yP8mcf5zTJaZrTLKd5ToucljmtSvo6bW7jq/PTH//nstP9H//r7n+/f/LTaXXm/t/r6zPr6mT5+dzktM1pl9M+p0NOx5yK07rl3dty9Z0N2Dl/tbpz6mp2zlrNztGq2TlNNTvHqWbnBNXsHJianfNRs3NAanZOSM3OEanZOSM1O4ekZueU1Owck5rVclJ+tYs0Acm8OX3zusDAubtMNXGad16NhxsDqVU+fD9zmndbDz/cqT38wNRpXOT5sxeN79S9WsV57jROYfDw2bPJ46rmPRVewRg2gU1hM9gctoAtYauzVXlbwzawLWwH28MOsCMs9sJOaT69919riBthFblaZVuVVbxqlV1VVgGqjxpVDoRD4UhYZaI+b1RZpaI+cVRZ5aI+c1RZJaM+dVTZyEY6d05rffWfCf+1G53TmnHtTqfxA8FN4+Fs7pS7hb7XKU/7VqhTe/ihuZM+x5uX142u79WuU82d9JTmTlVR231r3vHwNb5p/MA3wisYwyawKWwGm8MWsCVsdbZ//t6ndvR88wPbwnawPewAO8JiPGGX9ZzR+sxqqbItrFKYjCc8UZWzZDyhcqAnGgqr5NSuWUUnGU94oio8yXhCZRWfZDyhsgpQMp5QuU4/onQ8nRbcLjCe7vfk7n8Qa26pXaUPZ+Op3LL7xnh68OFOefGYXg+Np/Qi189fNu7derXrVOMpPdX4AW7Ap37TuN8a4sIj2Bg2gU1hM9gctoAtYauz1e+A8mXIDeq2sB1sDzvAjrAYMdjMvBG2hG1hlaRkxOCJqqwkIwaVVURqlVUialhFIhkxuGYVilpllYpkxOB4lYtkxKCySkYyYrQTm34+0xFzWp67wIi538G7HzGNdzNuTt3/7beCWuXD33i35+GHO7WHayOmMca6jYu8ib96mr4D3KtVVCOm3C38OvyyEVM9XLv9aby1PMSFR7AxbAKbwmawOWwBW8JWZ6uPmHzRcoO6LWwH28MOsCMsRgy2Ps85S+9iUNnW8SpJyYjB8SoryYhB5UBPVCUiGTE4XmWiVlmFIhkxOF7FolZZ5SIZMdq21YtXNOLv4yTH0xFzWsO7wIi53+YrR0zjx4ebq/Tx7DamXAb82skvGiOqXR6PD+T0Dmbz8U7t8dqUabyIbuMq8bcysxuZ9HXEb0VIx1C/cYn4S7TNPz7jS4m/fp5eaOhX3Lj/GX3jYo1P3/gbZY2PblIrK2foFDaDzWEL2BK2Olt9XOXrnxvUbWE72B52gB1hMa6wi3qObDquUFmls9ayVSSTcYXjPT17FbTa8YEqqyQl4wpPVMUkGVfa/9UTVbFIxhWOV8GoVVbJqKGiEeMquWY6rk7LgRcYV/c7huW4au7+nv6q8UO3ROWK4rfG1cOPd8rLn+ZytTSfjav0Ks+evsneFmpWZOMqLdC4qipqGw/5uFLZ68a91Igf19XTbFz5ORuTdFK7WjWuqqOlzVA3hy1gS9jqbPVxlS+lblC3he1ge9gBdoTFuMKG7I2wJWwLq0gm4wpP1NPxvnAgHAqr4NSefazKKhTJ3RVeZxWLZFyhsgpGMq5QqWjEuEoq03F12nO8wLi6X5csx1Wj727ufqPMN/8wv1U+XN49Nf/A/j95vFN7/KFxVe50fh2KurtqVOR3V2mBxlVV8eC4Utnr7O7KF8vGlcuyu6uqrBpXuc1qn82ybg5bwJaw1dnq4yrfr92gbgvbwfawA+wIi3GFZd9zZNO7K1S2dbyKZDKucPzrb1tq/HlfX9ccCIfCkXAsnAinwioWybjCR1QFIxlXqFQ0Ylwllem4Ou17XmBc3a+N3o+rV9nvakkfz34YLLdO7++usnH18OOd06+DuPsT3ofvrtKr6O6qWZHdXaUFGld6KfhhkK84u7vyxbJx5bLs7qoqq8ZVbrPaZ7MaV3ndAnVL2Ops9XFVXq+yDeq2sB1sDzvAjrAYV/mLid8cA2wJ28Iqksm4wjV7Ot4XDoRD4Ug4Fk6EU2EVi2Rc4SOqgpGMK1QqGjGuksp0XJ12KS8wru5XMstx1dyFvEofz8ZVudH5dVw9b9wXtMvj93dfzcc7tccfurtKn0V3V42K/O4qLdC4qioevLtSWX535Ytl48pl2d1VVVaNq9xmtc9mNa7yugXqlrDV2erjKt/h3aBuC9vB9rAD7AiLcYWF4hthS1ils9adVSSTcYUn6umafeFAOBSOhGPhRDgVVrFIxhU+oioYybhCpaIR4yqpTMfVaZX1AuPqfiO2HFfZImX6eDauqr3h01vp+bh6+PHO6VcS/o67q/QqurtqVmR3V2mBxpVeCu6u+IqzuytfLBtXLsvurqqyalzlNqt9NqtxldctULeErc5WH1fl9ep3V7ltcXYH28MOsCMsxlX+xHF3BWwJ28Iqksm4wjV7Ot4XDoRD4Ug4Fk6EU2EVi2Rc4SOqgpGMK1QqGjGukspkXJ1+o8sFxtXdZar3pl41F5wajzfHVfnw/d1T82fBhx/u1B5+YMGpcZEXz1802rlXqzhvHzRONV74gE991fxLKcNvlDX/xglewBg2gU1hM9gctoAtYauz1eYObAPbwnawPewAO8Lit/5p7VvYEraFVbrqc0eVVX5qlX1VVrGpVVYhqeFIx6tM1CqrUNSwSkUNq1jU546eqApGfe6oUtEo1mllOncus/Z9+r0ztT/Ce9Xcemo8ns2dh/e+y9MeS53aww/NncYG91XsPTXWnmoXqgZPeqy59sTnvnramJxDXHkEG8MmsClsBpvDFrAlbHW2+pTJ13Y3qNvCdrA97AA7wmLKaHtb2BK2hVWWkimj7W0d7wsHwioRyZTBE1WZSKaMtrf1RFUskimD41UwkimDSkUjpkxSmU6Zy2xvP0vXs181f7tg4/Fsyjy8vl2e/taUqU4/NGUaz3HdvAfp1Z6mGjIPr2/XjtTfKWr+mgBceQQbwyawKWwGm8MWsCVsdbb6kMH+Nuq2sB1sDzvAjrAYMtrfFraEbWFH2BVWYUluZbS/reNDYRWJ2jWrTCRDBk9UpSK5ldH+tp69CkYyZHBc0Yghk1SmQ+Yy+9unX1lSv5Vp/vF/4/FsyKRr0tmPUA8+3Ckvnu4qNf/Cfq3q9K7SqzfNSdirVVRDJn3q7Eeo6uH6kGn+JRG+wvjPTaS3UiO8gDFsApvCZrA5bAFbwlZnq8+dfO93g7otbAfbww6wIyzmDpaQb4QtYVtYpSu5udFSt473hQPhUFhFIpk7ePYqFLXKKhXJ3MHxKhe1yioYydzBcUUj5s63l7qfXWap++4y1Vs3180/GGs8ns2dxlJ32o/t8nS5lZQ+3Kk9/NDNTfocL69eZz9BVRXV3ElPZXOnerg2d5q/BnXIV3h11bjaqFZWvoAxbAKbwmawOWwBW8JWZ6vPHWxno24L28H2sAPsCIu5o+1sYUtY5azWZlW6krmj7Wxdsy8cCKuQ1J6oikQyd/DsVSiSuYPKKha1yioXydzB8SoZtUpFI+bOt7ez7/7zZv/1P+G6u0xt7mT/SZf7hUv/7qJWefxbbxmnO9GNO5lO7fRDcye9yPXVVfOvktSuU82d9FT2zg33optXHuLKI9gYNoFNYTPYHLaALWGrs9WHDHaqUbeF7WB72AF2hMWQ0U61sIpXrVPaqqyilAwZ7VTreF84EFaJSIYMnqjKRK2yCkUyZLRTrWevcpEMGRyvkpEMGVSu0ydKf6g67S9eYMjcr0HeD5HmLwq8eZY+nt3cVJu9dz/wNG9uHny4U178P/mhKr3I1dXzV42X0atdqJoyjWP5b0Lj08flG39HjWVvGlNrhJcwhk1gU9gMNoctYEvY6mz10YP9aNRtYTvYHnaAHWExerQfLWwJ28IqYMno0X60jveFA+FQWEUiub/Bs1ehSEYPKqtYJPc32o/WS6qSkYweHF+nx9PRc9pFvMDouV9pLEdP9kfi6ePZ6Km2bzl6Hny480zrwa+z93PSi7y8um7+KrTadarJk57K7m/01FdXzV9IhCuPYGPYBDaFzWBz2AK2hK3OVh8y2GpG3Ra2g+1hB9gRFkNGW83ClrAtrKKUDBltNet4XzgQDoVVJJIhg2evQpEMGVRWsUiGDCqrYNQqq2QkQwbH1+lHlA6Z0wbhBYbM/SJiOWSyP/9OH8+GTLUzyyHz4MOdu/9g8ukv3SR/BaPxHN1a1ek5nl0370B6tYpqyKRPjd97xmeP/3xw8/ZGm8f57U2+PDzGy5rAprAZbA5bwJaw1dnqkwcLyqjbwnawPewAO8Ji8mhBWdgStoVVvpLJowVlHe8LB8KhcCSsMlF7SVUoksmD11nFIpk8WlDWs1fJSCYPjq/T4+nkOS0DXmDy3O8UlpMn+zPx9PFs8lTrr5w8Dz7ceVY9XHv7Jps86UXw+4Zq16kmT3oqe9tYT311lS3euKz5CxfxAsawCWwKm8HmsAVsCVudrT538r3TDeq2sB1sDzvAjrCYO1iCvRG2hG1hla5k7mjTWMf7woFwKBwJq0wkcwcvqUpFrbKKRTJ3cLwKRnLHg0pFI942TiqTuXP65fUXmDt3l6m9bdz8HUSNx5tzp3z4G28bP/xwp/bwA3OncRHMnVrFee40TjV/rOJTv2n+njNceAQbwyawKWwGm8MWsCVsdbbajIFtYFvYDraHHWBHWPxHhLVVLGwJ28IqSfUZo8qesC8cCIfCKhK1Z68yUZ8xOl6loj5jVFnlolZZBaM+Y3Rc0SjWaWU6Yy6zVfw83Spuvity03g8mzEPbxWXp7+x71d7+KEZkz7H8+fN/1BOr3adasY8vFTMp766aq7i4Moj2Bg2gU1hM9gctoAtYauz1YcMlopRt4XtYHvYAXaExZDRUrGwJWwLO8KusApLrSX7qhwIh8IqEsmQwYdZhaJWWaUiGTI4XuUiGTKorJJRq1Q0Ysh8e6n4+WWWiu8uU93INFdabhqPZ0Pm4aXi8vS3hszvWipuXOT66mnzr0zVKqohk74yvHVTO1VfvcluZvQis7du8BLGsAlsCpvB5rAFbAlbna0+ebBpjLotbAfbww6wIywmjzaNhS1hW9gRdoU9YV84EA6FI2GVieT2RpvGOl7Fona8ykUyeXDNKhnJ5EHlOn329PbmMpvGz9NN49fNjb/G49nkeXjTuDz9rcmjdd/sT6YaF3nxKvsz8VpFNXnSV5b9CMVN4+aN0xBXHsHGsAlsCpvB5rAFbAlbna0+ZLBWjLotbAfbww6wIyyGjNaKhS1hW9gRdoU9YV84EFaJqDVvFYnk9kZrxbpmlYrk9kZrxTpeBaN2vEpGMmRwzXV6zXTIXGat+Hm+f3gDa8HasA6sC+vB+rABbAgbwcawCWwKm8HmsAVsCVvB1rANbAvbwfawA+wIi87XYq9QUSiUhUJhKJSGQnEolIdCgSiUiEKRKJSJQqEolIpCsSiUi0LBKJSMQtGIH2y+vdj7/LSj91//k6G7y6S/i/EG1oK1YR1YF9aD9WED2BA2go1hE9gUNoPNYQvYEraCrWEb2Ba2g+1hB9gRFp2vbVuhohCdj+MKQ3S+tm2FykN0Po4rEdH52rYVKhTR+dq2FSoX0fnathUqGtH5yfH0e/5ltm2f55t2N7AWrA3rwLqwHqwPG8CGsBFsDJvAprAZbA5bwJawFWwN28C2sB1sDzvAjrDofC27ChWF6HwcVxii87XsKlQeovNxXImIzkelMhHf81GpVMT3fFQqF9H5qFQy4nu+ll1TTDv/Msuuz/P1txtYC9aGdWBdWA/Whw1gQ9gINoZNYFPYDDaHLWBL2Aq2hm1gW9gOtocdYEdYdL42UIWKQnQ+jisM0fnaQBUqD9H5OK5EROejUpmIzkelUhGdj0rlIjoflUpGdL42UFNMO/8yG6jP8/WzG1gL1oZ1YF1YD9aHDWBD2Ag2hk1gU9gMNoctYEvYCraGbWBb2A62hx1gR1h0vjZAhYpCdD6OKwzR+doAFSoP0fk4rkRE56NSmYjOR6VSEZ2PSuUiOh+VSkZ0vjZAU0w7/7SkdYGf8/OtsJvnubVgbVgH1oX1YH3YADaEjWBj2AQ2hc1gc9gCtoStYGvYBraF7WB72AF2hEXnawdTqChE5+O4whCdrx1MofIQnY/jSkR0PiqVieh87WAKFYt4h087mEIlIzofxxvZSDr/xWV2MO8u03iHD9aCtWEdWBfWg/VhA9gQNoKNYRPYFDaDzWEL2BK2gq1hG9gWtoPtYQfYEVYUwhuholAoC4XCUCgNheJQKA+FAlEoEYUiUSgThUJRKBWFYlEoF4WCUSgZhaJRNLKRdv5lNiNf5FtVN7AWrA3rwLqwHqwPG8CGsBFsDJvAprAZbA5bwJawFWwN28C2sB1sDzvAjrDofK0rChWF6HwcVxii81GpOETno1KBiM5HpSIRna91RaFSEZ2vdUWhghGdj+OKRnT+t9cVX1xmXfHuMs3v+fn+Ugt1bVgH1oX1YH3YADaEjWBj2AQ2hc1gc9gCtoStYGvYBraF7WB72AF2hEXna11QqChE5+O4whCdj0rFIToflQpEdD4qFYnofFQqFPE9H5WKRXzPR6WCEZ2PSkUjOj+pTL/nX2Zd8EW+QHQDa8HasA6sC+vB+rABbAgbwcawCWwKm8HmsAVsCVvB1rANbAvbwfawA+wIi87XDp9QUYjOx3GFIToflYpDdD4qFYjofFQqEtH52uETKhXxPV87fEIFIzofxxWN6PykMu38y+zwvcAOH6wFa8M6sC6sB+vDBrAhbAQbwyawKWwGm8MWsCVsBVvDNrAtbAfbww6wIyw6Xzt8QkUhOh/HFYbofP1yTqHyED/n47gSET/no1KZiJ/zUalUROejUrmIn/P1yzmFikZ0/rd3+F5cZofv7jLNu/18/aiFujasA+vCerA+bAAbwkawMWwCm8JmsDlsAVvCVrA1bAPbwnawPewAO8Ki87XDJ1QUovO1wydUGuIdPhxXHqLztcMnVCTiez6OKxRxt68dPqFyEZ2vHT6hohGd/+0dvheX2eG7u0yz8/Olohbq2rAOrAvrwfqwAWwIG8HGsAlsCpvB5rAFbAlbwdawDWwL28H2sAPsCIvO1w6fUFGIztcOn1BpiM7HceUhOl87fEJFIjofxxWK6HxUKhbxcz4qFYy420elohGdn1Smd/uX2eF7gR0+WAvWhnVgXVgP1ocNYEPYCDaGTWBT2Aw2hy1gS9gKtoZtYFvYDraHHWBHWHS+dviEikJ0vnb4hEpDdD6OKw/R+drhEyoS0fk4rlBE56NSsYjOR6WCEZ2PSkUjOj+pTDv/Mjt8L7DDB2vB2rAOrAvrwfqwAWwIG8HGsAlsCpvB5rAFbAlbwdawDWwL28H2sAPsCIvO1w6fUFGIztcOn1BpiM7HceUhOl87fEJFIjofxxWK6HxUKhbR+ahUMKLzUaloROcnlWnnX2aH7wV2+GAtWBvWgXVhPVgfNoANYSPYGDaBTWEz2By2gC1hK9gatoFtYTvYHnaAHWHR+drhEyoK0fna4RMqDdH5OK48ROdrh0+oSETn47hCEZ2PSsUiOl87fEIlIzZ5tMOXYtL5Ly+zw3d3mcbP+bAWrA3rwLqwHqwPG8CGsBFsDJvAprAZbA5bwJawFWwN28C2sB1sDzvAjrCiEN4IFYVCWSgUhkJpKBSHQnkoFIhCiSgUiUKZKBSKQqkoFItCuSgUjELJKBSNopGNtPMvs8P3Ejt8sBasDevAurAerA8bwIawEWwMm8CmsBlsDlvAlrAVbA3bwLawHWwPO8COsOh87fAJFYXofO3wCZWG6HwcVx6i81GpRETno1KZiM5HpVIRna8dPqGCEZ2vHT5hIxtp519mh+9lvlV0A2vB2rAOrAvrwfqwAWwIG8HGsAlsCpvB5rAFbAlbwdawDWwL28H2sAPsCIvO1w6fUFGIztcOn1BpiM7HceUhOh+VSkR0PiqVieh8VCoV0fmoVC7iez4qlYz4no/KRjbSzr/MDt9L7PDBWrA2rAPrwnqwPmwAG8JGsDFsApvCZrA5bAFbwlawNWwD28J2sD3sADvCovO1wydUFKLztcMnVBqi83FceYjOR6USEZ2PSmUiOh+VSkV0vnb4hApGfM/XDp+wkY208y+zw/cSO3ywFqwN68C6sB6sDxvAhrARbAybwKawGWwOW8CWsBVsDdvAtrAdbA87wI6w6Hzt8AkVheh87fAJlYbofBxXHqLztcMnVCTi53wcVyji53xUKhbxcz4qFYzofFQqGvFz/rd3+F5eZofv7jLNd/iww4e6NqwD68J6sD5sABvCRrAxbAKbwmawOWwBW8JWsDVsA9vCdrA97AA7wqLztcMnbAmVhXiHD9dUGqLztcMnVCDiHT4cVySi87XDJ1Qq4ns+jisXcbevHT6hohGd/+0dvpeX2eG7u0yz87HDh7o2rAPrwnqwPmwAG8JGsDFsApvCZrA5bAFbwlawNWwD28J2sD3sADvCovO1wydsCZWF6HxcU2mIztcOn1CBiM7HcUUiOl87fEKlIjofx5WL6HxUKhnxcz4qG9lI7/Yvs8P3Ejt8sBasDevAurAerA8bwIawEWwMm8CmsBlsDlvAlrAVbA3bwLawHWwPO8COsOh87fAJFYW429cOn1BpiM7XDp9QgYjOx3FFIjpfO3xCpSI6H8eVi+h8VCoZ0fmobGQj7fzL7PC9xA4frAVrwzqwLqwH68MGsCFsBBvDJrApbAabwxawJWwFW8M2sC1sB9vDDrAjLDpfO3xCRSE6Xzt8QqUhOl87fEIFIjofxxWJ6Hzt8AmViuh8HFcuovNRqWRE56OykY208y+zw/cSO3ywFqwN68C6sB6sDxvAhrARbAybwKawGWwOW8CWsBVsDdvAtrAdbA87wI6w6Hzt8AkVheh87fAJlYbofO3wCRWI6HwcVySi87XDJ1QqovNxXLmIzkelkhGdrx2+FJPOf3WZHb67yzR+zoe1YG1YB9aF9WB92AA2hI1gY9gENoXNYHPYAraErWBr2Aa2he1ge9gBdoQVhfBGqCgUykKhMBRKQ6E4FMpDoUAUSkShSBTKRKFQFEpFoVgUykWhYBRKRqFoFI1spJ1/mR2+V9jhg7VgbVgH1oX1YH3YADaEjWBj2AQ2hc1gc9gCtoStYGvYBraF7WB72AF2hEXna4dPqChE52uHT6g0ROdrh0+oQETn47giEZ2PSoUiOh+VikV0PioVjOh87fAJG9lIO/8yO3yvsMMHa8HasA6sC+vB+rABbAgbwcawCWwKm8HmsAVsCVvB1rANbAvbwfawA+wIi87XDp9QUYjO1w6fUGmIztcOn1CBiM7HcUUiOh+VCkV0PioVi+h8VCoY0fmoVDTie35SmXb+ZXb4XmGHD9aCtWEdWBfWg/VhA9gQNoKNYRPYFDaDzWEL2BK2gq1hG9gWtoPtYQfYERadrx0+oaIQna8dPqHSEJ2vHT6hAhGdj+OKRHQ+KhWK6HxUKhbR+ahUMKLztcMnbGQj7fzL7PC9wg4frAVrwzqwLqwH68MGsCFsBBvDJrApbAabwxawJWwFW8M2sC1sB9vDDrAjLDpfO3xCRSE6Xzt8QqUhOl87fEIFIjofxxWJ6Hzt8AmVivg5H8eVi/g5H5VKRvycj8pGNtLOv8wO36t81egG1oK1YR1YF9aD9WED2BA2go1hE9gUNoPNYQvYEraCrWEb2Ba2g+1hB9gRFp2vHT6hohCdj+MKQ7zDh0rFId7hQ6UCEZ2vHT6hMhHv8OG4UhGdrx0+oYIR3/NxXNGIu/1v7/C9uswO391lmu/tY4cPdW1YB9aF9WB92AA2hI1gY9gENoXNYHPYAraErWBr2Aa2he1ge9gBdoRF52uHT9gSKgvx3r52+ISKQ3Q+jisQ0fna4RMqE9H5OK5UROdrh0+oYETn47iiEZ2fVKbf8y+zw/cKO3ywFqwN68C6sB6sDxvAhrARbAybwKawGWwOW8CWsBVsDdvAtrAdbA87wI6w6Hzt8AkVhfierx0+odIQd/va4RMqENH52uETKhPR+TiuVETna4dPqGBE5+O4ohGdn1SmnX+ZHb5X2OGDtWBtWAfWhfVgfdgANoSNYGPYBDaFzWBz2AK2hK1ga9gGtoXtYHvYAXaERedrh0+oKETna4dPqDRE52uHT6hAROdrh0+oTETn47hSEZ2vHT6hghGdj+OKRnR+Upl2/mV2+F5hhw/WgrVhHVgX1oP1YQPYEDaCjWET2BQ2g81hC9gStoKtYRvYFraD7WEH2BEWna8dPqGiEJ2vHT6h0hCdrx0+oQIRna8dPqEyEZ2P40pFdL52+IQKRnQ+jisa0flJZdL515fZ4bu7TOPnfFgL1oZ1YF1YD9aHDWBD2Ag2hk1gU9gMNoctYEvYCraGbWBb2A62hx1gR1hRCG+EikKhLBQKQ6E0FIpDoTwUCkShRBSKRKFMFApFoVQUikWhXBQKRqFkFIpG0chG2vmX2eG7xg4frAVrwzqwLqwH68MGsCFsBBvDJrApbAabwxawJWwFW8M2sC1sB9vDDrAjLDpfO3xCRSE6Xzt8QqUhOl87fEIFIjpfO3xCZSI6H8eViuh8VCoX0fmoVDKi81HZyEba+ZfZ4bvGDh+sBWvDOrAurAfrwwawIWwEG8MmsClsBpvDFrAlbAVbwzawLWwH28MOsCMsOl87fEJFITpfO3xCpSE6Xzt8QgUiOl87fEJlIjofx5WK6HxUKhfR+ahUMqLzUdnIRtr5l9nhu8YOH6wFa8M6sC6sB+vDBrAhbAQbwyawKWwGm8MWsCVsBVvDNrAtbAfbww6wIyw6Xzt8QkUhOl87fEKlITpfO3xCBSI6Xzt8QmUiOh/HlYrofFQqF9H5qFQyovNR2chG2vmX2eG7xg4frAVrwzqwLqwH68MGsCFsBBvDJrApbAabwxawJWwFW8M2sC1sB9vDDrAjLDpfO3xCRSE6Xzt8QqUhOl87fEIFIjpfO3xCZSI6H8eViuh87fAJFYz4OR/HFY34OT+pTDv/Mjt819jhg7VgbVgH1oX1YH3YADaEjWBj2AQ2hc1gc9gCtoStYGvYBraF7WB72AF2hEXna4dPqChE52uHT6g0ROfjuPIQ7/ChUomId/hQqUxE52uHT6hYxDt8OK5gROdrh0/YyEba+ZfZ4bvOt4puYC1YG9aBdWE9WB82gA1hI9gYNoFNYTPYHLaALWEr2Bq2gW1hO9gedoAdYdH52uETKgrR+TiuMMR7+6hUHOK9fe3wCZWI6HwcVyai87XDJ1QsovNxXMGIztcOn7CRjbTzL7PDd40dPlgL1oZ1YF1YD9aHDWBD2Ag2hk1gU9gMNoctYEvYCraGbWBb2A62hx1gR1h0vnb4hIpCdL52+IRKQ3zP1w6fUIGIu33t8AmVieh87fAJFYvofBxXMKLztcMnbGQj7fzL7PBdY4cP1oK1YR1YF9aD9WED2BA2go1hE9gUNoPNYQvYEraCrWEb2Ba2g+1hB9gRFp2vHT6hohCdrx0+odIQna8dPqECEZ2vHT6hMhGdrx0+oWIRnY/jCkZ0vnb4hI1spJ1/mR2+a+zwwVqwNqwD68J6sD5sABvCRrAxbAKbwmawOWwBW8JWsDVsA9vCdrA97AA7wqLztcMnVBSi87XDJ1QaovO1wydUIKLztcMnVCai87XDJ1QsovNxXMGIztcOn7CRjaTzX19mh+/uMo0dPlgL1oZ1YF1YD9aHDWBD2Ag2hk1gU9gMNoctYEvYCraGbWBb2A62hx1gR1hRCG+EikKhLBQKQ6E0FIpDoTwUCkShRBSKRKFMFApFoVQUikWhXBQKRqFkFIpG0chG2vmX2eF7jR0+WAvWhnVgXVgP1ocNYEPYCDaGTWBT2Aw2hy1gS9gKtoZtYFvYDraHHWBHWHS+dviEikJ0vnb4hEpDdL52+IQKRHS+dviEykR0vnb4hIpFdD6OKxjR+ahUNKLzk8q08y+zw/caO3ywFqwN68C6sB6sDxvAhrARbAybwKawGWwOW8CWsBVsDdvAtrAdbA87wI6w6Hzt8AkVheh87fAJlYbofO3wCRWI6Hzt8AmVieh87fAJFYvofBxXMKLzUaloROcnlWnnX2aH7zV2+GAtWBvWgXVhPVgfNoANYSPYGDaBTWEz2By2gC1hK9gatoFtYTvYHnaAHWHR+drhEyoK0fna4RMqDdH52uETKhDR+drhEyoT0fna4RMqFtH5OK5gROejUtGIzk8q086/zA7fa+zwwVqwNqwD68J6sD5sABvCRrAxbAL7/6yd2a5cWZYcf6WQH6Dmza7KTjbUAm5e3nmeh7dGqSDpQS1B1QKkv5dtakes2Mvt8bwaVgSTdDcni9iVeSfsXtiDsEdhT8Kehb0IexX2Juxd2IewT2FfwjDf3vAZtCpgvr3hM2htwHx7w2fQCoH59obPoHUC8+0Nn0GrBebLx60YmG9v+Ay2bqzmb/OG73d5wyfsRNgPYafCzoSdC7sQdinsSti1sBtht8LuhN0LexD2KOxJ2LOwF2Gvwt6EvQv7EPYp7EsY5tsbPoNWBcy3N3wGrQ2Yb2/4DFohMF8+bpXgb/jk0krB3/DJpdUC8+0Nn0FrBn/DJx9v3VjN3+YN3+/yhk/YibAfwk6FnQk7F3Yh7FLYlbBrYTfCboXdCbsX9iDsUdiTsGdhL8Jehb0Jexf2IexT2JcwzLc3fAatCphvb/gMWhswXz5ufeDv9uXSGsHf7dsbPoNWCsyXj1stMN/e8Bm0ZmC+fLx1YzV/mzd8v8sbPmEnwn4IOxV2Juxc2IWwS2FXwq6F3Qi7FXYn7F7Yg7BHYU/CnoW9CHsV9ibsXdiHsE9hX8Iw397wGbQqYL694TNobcB8e8Nn0ArB7/n2hs+gdYI/7dsbPoNWC8y3N3wGrRmYLx9v3VjN3+YN3+/yhk/YibAfwk6FnQk7F3Yh7FLYlbBrYTfCboXdCbsX9iDsUdiTsGdhL8Jehb0Jexf2IexT2JcwzLc3fAatCphvb/gMWhsw397wGbRCYL694TNoncB8e8Nn0GqB+faGz6A1A/Pl460bq/nbvOH7Xd7wCTsR9kPYqbAzYefCLoRdCrsSdi3sRtitsDth98IehD0KexL2LOxF2KuwN2Hvwj6EfQr7Eob59obPoFUB8+0Nn0FrA+bbGz6DVgjMtzd8Bq0TmG9v+AxaLTDf3vAZtGZgvny8dWMx//s2b/h+fk17wyfsRNgPYafCzoSdC7sQdinsSti1sBtht8LuhN0LexD2KOxJ2LOwF2Gvwt6EvQv7EPYp7EvY8bHBPwxaFY6tC8dWhmNrw7HV4dj6cGyFOLZGHFsljq0Tx1aKY2vFsdXi2HpxbMU4tmYcWzWOWzdW87d5w/dd3vAJOxH2Q9ipsDNh58IuhF0KuxJ2LexG2K2wO2H3wh6EPQp7EvYs7EXYq7A3Ye/CPoR9CvsShvn2hs+gVQHz7Q2fQWsD5tsbPoNWCMy3N3wGrROYb2/4DFotMN/e8Bm0ZmC+fLx1YzV/mzd83+UNn7ATYT+EnQo7E3Yu7ELYpbArYdfCboTdCrsTdi/sQdijsCdhz8JehL0KexP2LuxD2KewL2GYb2/4DFoVMN/e8Bm0NmC+veEzaIXAfHvDZ9A6gfn2hs+g1QLz7Q2fQWsG5svHWzdW87d5w/dd3vAJOxH2Q9ipsDNh58IuhF0KuxJ2LexG2K2wO2H3wh6EPQp7EvYs7EXYq7A3Ye/CPoR9CvsShvn2hs+gVQHz7Q2fQWsD5tsbPoNWCMy3N3wGrROYb2/4DFotMN/e8Bm0ZmC+fLx1YzV/mzd83+UNn7ATYT+EnQo7E3Yu7ELYpbArYdfCboTdCrsTdi/sQdijsCdhz8JehL0KexP2LuxD2KewL2GYb2/4DFoVMN/e8Bm0NmC+veEzaIXAfHvDZ9A6gfn2hs+g1QLz7Q2fQWsG5svHWzdW87d5w/dd3vAJOxH2Q9ipsDNh58IuhF0KuxJ2LexG2K2wO2H3wh6EPQp7EvYs7EXYq7A3Ye/CPoR9CvsShvn2hs+gVQHz7Q2fQWsD5tsbPoNWCMy3N3wGrROYLx+3VvA3fHJpveBv+OTSmoH59oZvhav527zh+y5v+ISdCPsh7FTYmbBzYRfCLoVdCbsWdiPsVtidsHthD8IehT0Jexb2IuxV2Juwd2Efwj6FfQnDfHvDZ9CqgPn2hs+gtQHz7Q2fQSsE5svHrRL83b5cWin4u317w2fQeoH58nFrBubbG74VruZv84bv+3xA9Nuvv/zDf/qPf/3T//qXX/4QdrJn3/Z3P4SdCjsTdi7sQtilsCth18JuhN0Ku9uxb9/3P7d7YQ/CHoU97dhR/Vo9C3sR9irsTdi7sA9hn8K+hGG+veEzuK/CwU8P8+0Nn8F9Gw4/vq/DIdz34RDuC3EI9404hPtKHMJ9Jw7hvhSHcN+KQ7ivxSHc9+IQ7otxCK0ZmG9v+Fa4mr/NG77v8wHRYn6yk/3dofm7u2Kncncm7FzYhbDLPTvaW3kl7FrYjbBbYXc7tpg/f24H7EHuHoU97dhifj7UepG7V2Fvwt6FfQj7FPYlDPPtDZ/BfRVW8+0Nn31834bVfHvDZx/fF2I1397w2cf3nVjNtzd89vF7g/terObLd1ozMN/e8K1wNX+bN3zf5wOixfxkJ/u7Q/N3d4fmJzuTz54LuxB2KexK2LWwG2G3wu52bDF//jwW85M9ymefdmwxPx9qvcjdq7A3Ye/CPoR9CvsShvn2hs/gvgqr+faGzz6+b8Nqvr3hs4/vC7Gab2/47OP7Tqzm2xs++/i9wQeD+2Ksv+fLD/RsH2/dWMw/+rbNI77//z284jt03+BJwQP7DZ4aPDN4bvDC4KXBK4PXBm8M3hq828PDITD4YPDR4NMeHo6BwReDrwbfDL4b/DD4afDL4PGx0j+UVkmWXdDbqsnhbfVkmQb9hmrK4W1VZVkH/YYqy+FttWUZCP2G6svh7b3eVmOWPx7orXbm+Flve2vaUGzz5u/o23xxtA5FQjqwg8tQJKQBCSlAQoYiIfEnJP0dPPifCQbJPi+JPiFDkZDgJ1yHIiGxJ2QoEhL6hOtQJCTyhAxFQoYiIUORkKFIyFAkZCgSjqEQylAIrZK0oZDbqkkbCrmtohzeVlPaUMg38JuK0CpLGwq5rboc3lZf2lDIN1Rj2lDIrXZmDIXc9ta0odjmieDRt/lAaR2KhHRgB5ehSEgDEjIUCck/IfEnZCgSEn5Csk/IUCQk+YQEP+E6FAmJPSFDkZDQJ1yHIiGRJ2QoEjIUCRmKhAxFQoYiIUORcAyFUIZCaJWkDYXcVk3aUMhtFaUNhdxWVQ5vqyuHtMrShkK+t+rShkJu+ROF0GpMGwq51c6MoZDb3po2FNu8KDz6Nt8zrUORkA7s4DIUCWlAQoYiIfknZCgSkn5Cwk9I9gkZioQkn5ChmHAdioTEnpChSEjoE65DkZDIEzIUCRmKhAxFQoYiIUORkKFIOIZCKEMhtErShkJuqyZtKOS2itKGQm6rKm0o5LbK0oZCbqsubSjklqEQWo1pQyG32pkxFHLbW9OGYpsHiEff5vOndSgS0oEdXIYiIQ1IyFAkJP+EDEVC0k/IUCQk+4QMRUKST8hQTLgORUJiT8hQJCT0CdehSEjkCRmKhAxFQoYiIUORkKFIyFAkHEMhlKEQWiVpQyG3VZM2FHJbRWlDIbdVlTYUcltlaUMht1WXNhRyy1AIrca0oZBb7cwYCrntrWlDsc17xaNv87XUOhQJ6cAOLkORkAYkZCgSkn9ChiIh6SdkKBKSfUKGIiHJJ2QoJlyHIiGxJ2QoEhL6hOtQJCTyhAxFQoYiIUORkKFIyFAkZCgSjqEQylAIrZK0oZDbqkkbCrmtorShkNuqShsKua2ytKGQ26pLGwq5ZSiEVmPaUMitdmYMhdz21rSh2OZ549G3+bjqL/XChxIkpAMT/rYMRUIakJChSEj+CRmKhKSfkKFISPYJGYqEJJ+QoZhwHYqExJ6QoUhI6BOuQ5GQyBMyFAkZioQMRUKGIiFDkZChSDiGQmh15LD0VZI2FPINVZM2FHJbRWlDIbdVlTYUcltlaUMht1WXNhRyy1AIrca0oZBb7cwYCrntrWlDsc1ryKNv8y3WOhQJ6cDu4eQyFAlpQEKGIiH5J2QoEpJ+QoYiIdknZCgSknxChmLCdSgSEntChiIhoU+4DkVCIk/IUCRkKBIyFAkZioQMRUKGIuEYCqEMhdAqSRsKua2atKGQ2ypKGwq5raq0oZDbKksbCrmturShkFuGQmg1pg2F3GpnxlDIbW9NG4ptHk8efZtPt9ahSEgH8q3kD4M0IC8ZioTkn5ChSEj6CRmKhGSfkKFISPIJGYoJ16FISOwJGYqEhD7hOhQJiTwhQ5GQoUjIUCRkKBIyFAkZioRjKIQyFEKrJG0o5LZq0oZCbqsobSjktqrShkJuqyxtKOS26tKGQm4ZCqHVmDYUcqudGUMht701bSi2eWt5hA9/+jsPrtahSEgH8hklQyHvLQ0yFHlJ/gkZioSkn5ChSEj2CRmKhCSfkKGYcB2KhMSekKFISOgTrkORkMgTMhQJGYqEDEVChiIhQ5GQoUg4hkIoQyG0StKGQm4ZCqHVk8NvqKK0oZBvqKq0oZDbKksbCrmturShkFuGQmg1pg2F3GpnxlDIbW/NOhT8WH/6+//8138bkv/zn/lfLv/13//ll38E/vV///3f/8d/v/jbf/svg/A+4/8c/flf//rP//n//vjb3//6t3+DffsPv/4y/09Xx0c/v6cPhcCT/eXydxS7ywN4apdnBs8NXhi8NHhl8NrgjcFbg3d7uAzF7qd5AB/s8tHg0x4uQ7H7zgP4YpevBt8Mvhv8MPhp8MsgQyH/oMd/KK2SrENh31A1ObytnhzSKsohraYc0qrKIa2uHNIqyyGtthzSqsshrb4c0nv91anGHN5WZQ6pdoahsF/J3po2FOOJ1hZDMZ96LX+iOEpIByZchyIhDUhIARKSf0LiT0j6CQk/IdknJPqEJJ+Q4CdchyIhsSck9YSEPuFBFcg8IZEnZCgSMhQJGYqEDEVChiIhQ5FwDIVQhkJolaQNhdxWTdpQyG0VpQ2F3FZV2lDIbZWlDYXcVl3aUMgtQyG0GtOGQm61M2Mo5La3pg3FeKK1xVDMp17rUCSkAxOuQ5GQBiRkKBKSf0KGIiHpJ2QoEpJ9QoYiIcknZCgmXIciIbEnZCgSEvqE61AkJPKEDEVChiIhQ5GQoUjIUCRkKBKOoRDKUAitkrShkNuqSRsKua2itKGQ26pKGwq5rbK0oZDbqksbCrllKIRWY9pQyK12ZgyF3PbWtKEYT7S2GIr51GsdioR0YMJ1KBLSgIQMRULyT8hQJCT9hAxFQrJPyFAkJPmEDMWE61AkJPaEDEVCQp9wHYqERJ6QoUjIUCRkKBIyFAkZioQMRcIxFEIZCqFVkjYUcls1aUMht1WUNhRyW1VpQyG3VZY2FHJbdWlDIbcMhdBqTBsKudXOjKGQ296aNhTjidYWQzGfeq1DkZAOTLgORUIakJChSEj+CRmKhKSfkKFISPYJGYqEJJ+QoZhwHYqExJ6QoUhI6BOuQ5GQyBMyFAkZioQMRUKGIiFDkZChSDiGQihDIbRK0oZCbqsmbSjktorShkJuqyptKOS2ytKGQm6rLm0o5JahEFqNaUMht9qZMRRy21vThmI80dpiKOZTr3UoEtKBCdehSEgDEjIUCck/IUORkPQTMhQJyT4hQ5GQ5BMyFBOuQ5GQ2BMyFAkJfcJ1KBISeUKGIiFDkZChSMhQJGQoEjIUCcdQCGUohFZJ2lDIbdWkDYXcVlHaUMhtVaUNhdxWWdpQyG3VpQ2F3DIUQqsxbSjkVjszhkJue2vaUIwnWlsMxXzqtQ5FQjow4ToUCWlAQoYiIfknZCgSkn5ChiIh2SdkKBKSfEKGYsJ1KBISe0KGIiGhT7gORUIiT8hQJGQoEjIUCRmKhAxFQoYi4RgKoQyF0CpJGwq5rZq0oZDbKkobCrmtqrShkNsqSxsKua26tKGQW4ZCaDWmDYXcamfGUMhtb00bivFEa4uhmE+91qFISAcmXIciIQ1IyFAkJP+EDEVC0k/IUCQk+4QMRUKST8hQTLgORUJiT8hQJCT0CdehSEjkCRmKhAxFQoYiIUORkKFIyFAkHEMhlKEQWiVpQyG3VZM2FHJbRWlDIbdVlTYUcltlaUMht1WXNhRyy1AIrca0oZBb7cwYCrntrWlDMZ5obTEU86nXOhQJ6cCE61AkpAEJGYqE5J+QoUhI+gkZioRkn5ChSEjyCRmKCdehSEjsCRmKhIQ+4ToUCYk8IUORkKFIyFAkZCgSMhQJGYqEYyiEMhRCqyRtKOS2atKGQm6rKG0o5Laq0oZCbqssbSjkturShkJuGQqh1Zg2FHKrnRlDIbe9NW0oxhOtLYZiPvVahyIhHZhwHYqENCAhQ5GQ/BMyFAlJPyFDkZDsEzIUCUk+IUMx4ToUCYk9IUORkNAnXIciIZEnZCgSMhQJGYqEDEVChiIhQ5FwDIVQhkJolaQNhdxWTdpQyG0VpQ2F3FZV2lDIbZWlDYXcVl3aUMgtQyG0GtOGQm61M2Mo5La3Zh2KXzd6mfnze/rLTIEnRzu4DIXAU7s8M3hu8MLgpcErg9cGbwzeGrzbw2Uodj/N5WWmwEf7+NMeLkOx+/gBfLHLV4NvBt8Nfhj8NPhlkKGQf1BeZhqtkqxDYbdVk3Uo7LaKsg6F3VZV1qGw2yrLOhR2W3VZh8Ju7/VX50FpVebwe7UzDIX9aL01bSjGE60N/kTx63zqtfyJQiAdmJfrUCSkAQkZioTkn5ChSEj6CRmKhGSfkKFISPIJGYoJ16FISOwJST0hoU+4DkVCIk/IUCRkKBIyFAkZioQMRUKGIuEYCqEMhdAqSRsKua2atKGQ2ypKGwq5raq0oZDbKksbCrmturShkFuGQmg15vAbqjJtKOQbGAqhvTVtKMYTrS2GYj71WociIR2YcB2KhDQgIUORkPwTMhQJST8hQ5GQ7BMyFAlJPiFDMeE6FAmJPSGpJ2QoJlyHIiGRJ2QoEjIUCRmKhAxFQoYiIUORcAyFUIZCaJWkDYXcVk3aUMhtFaUNhdxWVdpQyG2VpQ2F3FZd2lDILUMhtBrThkJutTPjTxRy21vThmI80dpiKOZTr3UoEtKBCdehSEgDEjIUCck/IUORkPQTMhQJyT4hQ5GQ5BMyFBOuQ5GQ2BMyFAkJfcJ1KBISeUKGIiFDkZChSMhQJGQoEjIUCcdQCGUohFZJ2lDIbdWkDYXcVlHaUMhtVaUNhdxWWdpQyG3VpQ2F3DIUQqsxbSjkVjszhkJue2vaUIwnWlsMxXzqtQ5FQjow4ToUCWlAQoYiIfknZCgSkn5ChiIh2SdkKBKSfEKGYsJ1KBISe0KGIiGhT7gORUIiT8hQJGQoEjIUCRmKhAxFQoYi4RgKoQyF0CpJGwq5rZq0oZDbKkobCrmtqrShkNsqSxsKua26tKGQW4ZCaDWmDYXcamfGUMhtb00bivFEa4uhmE+91qFISAcmXIciIQ1IyFAkJP+EDEVC0k/IUCQk+4QMRUKST8hQTLgORUJiT8hQJCT0CdehSEjkCRmKhAxFQoYiIUORkKFIyFAkHEMhlKEQWiVpQyG3VZM2FHJbRWlDIbdVlTYUcltlaUMht1WXNhRyy1AIrca0oZBb7cwYCrntrWlDMZ5obTEU86nXOhQJ6cCE61AkpAEJGYqE5J+QoUhI+gkZioRkn5ChSEjyCRmKCdehSEjsCRmKhIQ+4ToUCYk8IUORkKFIyFAkZCgSMhQJGYqEYyiEMhRCqyRtKOS2atKGQm6rKG0o5Laq0oZCbqssbSjkturShkJuGQqh1Zg2FHKrnRlDIbe9NW0oxhOtLYZiPvVahyIhHZhwHYqENCAhQ5GQ/BMyFAlJPyFDkZDsEzIUCUk+IUMx4ToUCYk9IUORkNAnXIciIZEnZCgSMhQJGYqEDEVChiIhQ5FwDIVQhkJolaQNhdxWTdpQyG0VpQ2F3FZV2lDIbZWlDYXcVl3aUMgtQyG0GtOGQm61M2Mo5La3pg3FeKK1xVDMp17rUCSkAxOuQ5GQBiRkKBKSf0KGIiHpJ2QoEpJ9QoYiIcknZCgmXIciIbEnZCgSEvqE61AkJPKEDEVChiIhQ5GQoUjIUCRkKBKOoRDKUAitkrShkNuqSRsKua2itKGQ26pKGwq5rbK0oZDbqksbCrllKIRWY9pQyK12ZgyF3PbWtKEYT7S2GIr51GsdioR0YMJ1KBLSgIQMRULyT8hQJCT9hAxFQrJPyFAkJPmEDMWE61AkJPaEDEVCQp9wHYqERJ6QoUjIUCRkKBIyFAkZioQMRcIxFEIZCqFVkjYUcls1aUMht1WUNhRyW1VpQyG3VZY2FHJbdWlDIbcMhdBqTBsKudXOjKGQ296adSjGvx5zi6H4+T39ZabAk6MdXIZC4Kldnhk8N3hh8NLglcFrgzcGbw3e7eEyFLuf5vIyU+CjffxpD5eh2H38AL7Y5avBN4PvBj8Mfhr8MshQyD8oLzONVknWobDbqsk6FHZbRVmHwm6rKutQ2G2VZR0Ku626rENht/f6q/OgtCpz+L3aGYbCfrTemjYU44nWBn+i+Mf51Gv5E4VAOjAv16FISAMSMhQJyT8hQ5GQ9BMyFAnJPiFDkZDkEzIUE65DkZDYE5J6QkKfcB2KhESekKFIyFAkZCgSMhQJGYqEDEXCMRRCGQqhVZI2FHJbNWlDIbdVlDYUcltVaUMht1WWNhRyW3VpQyG3DIXQaszhN1Rl2lDINzAUQntr2lCMJ1pbDMV86rUORUI6MOE6FAlpQEKGIiH5J2QoEpJ+QoYiIdknZCgSknxChmLCdSgSEntCUk/IUEy4DkVCIk/IUCRkKBIyFAkZioQMRUKGIuEYCqEMhdAqSRsKua2atKGQ2ypKGwq5raq0oZDbKksbCrmturShkFuGQmg1pg2F3Gpnxp8o5La3pg3FeKK1xVDMp17rUCSkAxOuQ5GQBiRkKBKSf0KGIiHpJ2QoEpJ9QoYiIcknZCgmXIciIbEnZCgSEvqE61AkJPKEDEVChiIhQ5GQoUjIUCRkKBKOoRDKUAitkrShkNuqSRsKua2itKGQ26pKGwq5rbK0oZDbqksbCrllKIRWY9pQyK12ZgyF3PbWtKEYT7S2GIr51GsdioR0YMJ1KBLSgIQMRULyT8hQJCT9hAxFQrJPyFAkJPmEDMWE61AkJPaEDEVCQp9wHYqERJ6QoUjIUCRkKBIyFAkZioQMRcIxFEIZCqFVkjYUcls1aUMht1WUNhRyW1VpQyG3VZY2FHJbdWlDIbcMhdBqTBsKudXOjKGQ296aNhTjidYWQzGfeq1DkZAOTLgORUIakJChSEj+CRmKhKSfkKFISPYJGYqEJJ+QoZhwHYqExJ6QoUhI6BOuQ5GQyBMyFAkZioQMRUKGIiFDkZChSDiGQihDIbRK0oZCbqsmbSjktorShkJuqyptKOS2ytKGQm6rLm0o5JahEFqNaUMht9qZMRRy21vThmI80dpiKOZTr3UoEtKBCdehSEgDEjIUCck/IUORkPQTMhQJyT4hQ5GQ5BMyFBOuQ5GQ2BMyFAkJfcJ1KBISeUKGIiFDkZChSMhQJGQoEjIUCcdQCGUohFZJ2lDIbdWkDYXcVlHaUMhtVaUNhdxWWdpQyG3VpQ2F3DIUQqsxbSjkVjszhkJue2vaUIwnWlsMxXzq9duvv/zD/O8MUoKEdGAHD/9r5gJpQF4yFAnJPyFDkZD0EzIUCck+IUORkOQTMhQTrkORkNgTMhQJCX3CdSgSEnlChiIhQ5GQoUjIUCRkKBIyFAnHUAitjhyWvkrShkK+oWrShkJuqyhtKOS2qtKGQm6rLG0o5Lbq0oZCbhkKodWYNhRyq50ZQyG3vTVtKMYTrS2GYj71WociIR3YwWUoEtKAhAxFQvJPyFAkJP0dPNoPGkORkOwTMhQJST4hQzHhOhQJiT0hQ5GQ0CdchyIhkSdkKBIyFAkZioQMRUKGIiFDkXAMhVCGQmiVpA2F3FZN2lDIbRWlDYXcVlXaUMhtlaUNhdxWXdpQyC1DIbQa04ZCbrUzYyjktremDcV4orXFUMynXutQJKQDO7gMRUIakJChSEj+CRmKhKSfkKFISPYJGYqEJJ+QoZhwHYqExJ6QoUhI6BOuQ5GQyBMyFAkZioQMRUKGIiFDkZChSDiGQihDIbRK0oZCbqsmbSjktorShkJuqyptKOS2ytKGQm6rLm0o5JahEFqNaUMht9qZMRRy21uzDsWfN3qZ+fN7eJm5DIXAk6M9PBwKgad2eWbw3OCFwUuDVwavDd4YvDV4t4fLUOx+msvLTIGP9vGnPVyGYvfxA/hil68G3wy+G/ww+GnwyyBDIf+gvMw0WiVZh8JuqybrUNhtFWUdCrutqqxDYbdVlnUo7Lbqsg6F3d7rr86D0qrM4fdqZxgK+9F6a9pQjCdaG/yJ4s/zqdc6FAnpwA4uQ5GQBiRkKBKSf0KGIiHpJ2QoEpJ9QoYiIcknZCgmXIciIbEnJPWEhD7hOhQJiTwhQ5GQoUjIUCRkKBIyFAkZioRjKIQyFEKrJG0o5LZq0oZCbqsobSjktqrShkJuqyxtKOS26tKGQm4ZCqHVmMNvqMq0oZBvYCiE9ta0oRhPtLYYivnUax2KhHRgB5ehSEgDEjIUCck/IUORkPQTMhQJyT4hQ5GQ5BMidb59I5+ExJMQqRMidUKkTojUCZE6IVInHFILRWqhFWiTWm4r0ia13FaoTWq5rVib1HJbwTap5baibVLLLVILRWqhSC1UOzN+95fb3pom9XhOtYXU81nWKnVCOrCDi9QJaUBCpE5I/gmROiHpJ0TqhGSfEKkTknxCAsp3auSTkHgSInVCpE6I1AmROiFSJ0TqhENqoUgttAJtUsttRdqkltsKtUkttxVrk1puK9gmtdxWtE1quUVqoUgtFKmFameG1HLbW9OkHk+ftpB6PqFapU5IB3ZwkTohDUiI1AnJPyFSJyT9hEidkOwTInVCkk9IQPmmjHwSEk9CpE6I1AmROiFSJ0TqhEidcEgtFKmFVqBNarmtSJvUcluhNqnltmJtUsttBdukltuKtkktt0gtFKmFIrVQ7cyQWm57a5rU45nSFlLP506r1AnpwA4uUiekAQmROiH5J0TqhKSfEKkTkn1CpE5I8gkJKN9/kU9C4kmI1AmROiFSJ0TqhEidEKkTDqmFIrXQCrRJLbcVaZNabivUJrXcVqxNarmtYJvUclvRNqnlFqmFIrVQpBaqnRlSy21vTZN6PCnaQur5NGmVOiEd2MFF6oQ0ICFSJyT/hEidkPQTInVCsk+I1AlJPiEB5Vst8klIPAmROiFSJ0TqhEidEKkTInXCIbVQpBZagTap5bYibVLLbYXapJbbirVJLbcVbJNabivaJrXcIrVQpBaK1EK1M0Nque2taVKP5z9bSD2fEa1SJ6QDO7hInZAGJETqhOSfEKkTkn5CpE5I9gmROiHJJySgfFdFPgmJJyFSJ0TqhEidEKkTInVCpE44pBaK1EIr0Ca13FakTWq5rVCb1HJbsTap5baCbVLLbUXbpJZbpBaK1EKRWqh2Zkgtt701TerxVGcLqeeTn1XqhHRgBxepE9KAhEidkPwTInVC0k+I1AnJPiFSJyT5hASUb6DIJyHxJETqhEidEKkTInVCpE6I1AmH1EKRWmgF2qSW24q0SS23FWqTWm4r1ia13FawTWq5rWib1HKL1EKRWihSC9XODKnltremST2e1Wwh9Xyes0qdkA7s4CJ1QhqQEKkTkn9CpE5I+gmROiHZJ0TqhCSfkIDyvRL5JCSehEidEKkTInVCpE6I1AmROuGQWihSC61Am9RyW5E2qeW2Qm1Sy23F2qSW2wq2SS23FW2TWm6RWihSC0VqodqZIbXc9tasUv9lo5dvP7+nv3wTeHK0h4dSCzy1yzOD5wYvDF4avDJ4bfDG4K3Bpz08qMOzwReDrwbfDL4b/DD4afDLIFLv8jgs8x9KK9BVavuGinSV2m4r1FVqu61YV6nttoJdpbbbinaV2m7v9VfnQemjUu0MUtuP1lvTpB7PVTb4nfov89nL8ju1QDqwu1ykTkgDEiJ1QvJPiNQJST8hUick+4RInZDkExJQvgMin4TEkxCpEyJ1QqROiNQJkTohUiccUgtFaqEVaJNabivSJrXcVqhNarmtWJvUclvBNqnltqJtUsstUgtFaqFILVQ7M6SW296aJvV4rrKF1PPZyyp1Qjqwg4vUCWlAQqROSP4JkToh6SdE6oRknxCpE5J8QgLKd0Dkk5B4EiJ1QqROiNQJkTohUidE6oRDaqFILbQCbVLLbUXapJbbCrVJLbcVa5NabivYJrXcVrRNarlFaqFILRSphWpnhtRy21vTpB7PVbaQej57WaVOSAd2cJE6IQ1IiNQJyT8hUick/YRInZDsEyJ1QpJPSED5Doh8EhJPQqROiNQJkTohUidE6oRInXBILRSphVagTWq5rUib1HJboTap5bZibVLLbQXbpJbbirZJLbdILRSphSK1UO3MkFpue2ua1OO5yhZSz2cvq9QJ6cAOLlInpAEJkToh+SdE6oSknxCpE5J9QqROSPIJCSjfAZFPQuJJiNQJkTohUidE6oRInRCpEw6phSK10Aq0SS23FWmTWm4r1Ca13FasTWq5rWCb1HJb0Tap5RaphSK1UKQWqp0ZUsttb02TejxX2ULq+exllTohHdjBReqENCAhUick/4RInZD0EyJ1QrJPiNQJST4hAeU7IPJJSDwJkTohUidE6oRInRCpEyJ1wiG1UKQWWoE2qeW2Im1Sy22F2qSW24q1SS23FWyTWm4r2ia13CK1UKQWitRCtTNDarntrWlSj+cqW0g9n72sUiekAzu4SJ2QBiRE6oTknxCpE5J+QqROSPYJkTohySckoHwHRD4JiSchUidE6oRInRCpEyJ1QqROOKQWitRCK9AmtdxWpE1qua1Qm9RyW7E2qeW2gm1Sy21F26SWW6QWitRCkVqodmZILbe9NU3q8VxlC6nns5dV6oR0YAcXqRPSgIRInZD8EyJ1QtJPiNQJyT4hUick+YQElO+AyCch8SRE6oRInRCpEyJ1QqROiNQJh9RCkVpoBdqkltuKtEkttxVqk1puK9YmtdxWsE1qua1om9Ryi9RCkVooUgvVzgyp5ba3pkk9nqtsIfV89rJKnZAO7OAidUIakBCpE5J/QqROSPoJkToh2SdE6oQkn5CA8h0Q+SQknoRInRCpEyJ1QqROiNQJkTrhkFooUgutQJvUcluRNqnltkJtUsttxdqkltsKtkkttxVtk1pukVooUgtFaqHamSG13PbWNKnHc5UtpJ7PXlapE9KBHVykTkgDEiJ1QvJPiNQJST8hUick+4RInZDkExJQvgMin4TEkxCpEyJ1QqROiNQJkTohUiccUgtFaqEVaJNabivSJrXcVqhNarmtWJvUclvBNqnltqJtUsstUgtFaqFILVQ7M6SW296aVWr+reubSP3ze/qLMoEnR3t4KLXAU7s8M3hu8MLgpcErg9cGbwzeGnzaw4M6PBt8Mfhq8M3gu8EPg58Gvwwi9S6PwzL/obQCXaW2b6hIV6nttkJdpbbbinWV2m4r2FVqu61oV6nt9l5/dR6UPirVziC1/Wi9NU3q8Vxlg9+pf5vPXpbfqQXSgd3lInVCGpAQqROSf0KkTkj6CZE6IdknROqEJJ+QgPIdEPkkJJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUCb1HJbkTap5bZCbVLLbcXapJbbCrZJLbcVbZNabpFaKFILRWqh2pkhtdz21jSpx3OVLaSez15WqRPSgR1cpE5IAxIidULyT4jUCUk/IVInJPuESJ2Q5BMSUL4DIp+ExJMQqRMidUKkTojUCZE6IVInHFILRWqhFWiTWm4r0ia13FaoTWq5rVib1HJbwTap5baibVLLLVILRWqhSC1UOzOkltvemib1eK6yhdTz2Qv/BPVfUfktIR3YwUXqhDQgIVInJP+ESJ2Q9BMidUKyT4jUCUk+IQHlOyDySUg8CZE6IVInROqESJ0QqRMidcIhtVCkFlqBNqnltiJtUstthdqkltuKtUkttxVsk1puK9omtdwitVCkForUQrUzQ2q57a1pUo/nKltIPZ+9rFInpAM7uEidkAYkROqE5J8QqROSfkKkTkj2CZE6IcknJKB8B0Q+CYknIVInROqESJ0QqRMidUKkTjikForUQivQJrXcVqRNarmtUJvUcluxNqnltoJtUsttRdukllukForUQpFaqHZmSC23vTVN6vFcZQup57OXVeqEdGAHF6kT0oCESJ2Q/BMidULST4jUCck+IVInJPmEBJTvgMgnIfEkROqESJ0QqRMidUKkTojUCYfUQpFaaAXapJbbirRJLbcVapNabivWJrXcVrBNarmtaJvUcovUQpFaKFIL1c4MqeW2t6ZJPZ6rbCH1fPaySp2QDuzgInVCGpAQqROSf0KkTkj6CZE6IdknROqEJJ+QgPIdEPkkJJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUCb1HJbkTap5bZCbVLLbcXapJbbCrZJLbcVbZNabpFaKFILRWqh2pkhtdz21jSpx3OVLaSez15WqRPSgR1cpE5IAxIidULyT4jUCUk/IVInJPuESJ2Q5BMSUL4DIp+ExJMQqRMidUKkTojUCZE6IVInHFILRWqhFWiTWm4r0ia13FaoTWq5rVib1HJbwTap5baibVLLLVILRWqhSC1UOzOkltvemib1eK6yhdTz2csqdUI6sIOL1AlpQEKkTkj+CZE6IeknROqEZJ8QqROSfEICyndA5JOQeBIidUKkTojUCZE6IVInROqEQ2qhSC20Am1Sy21F2qSW2wq1SS23FWuTWm4r2Ca13Fa0TWq5RWqhSC0UqYVqZ4bUcttb06Qez1W2kHo+e1mlTkgHdnCROiENSIjUCck/IVInJP2ESJ2Q7BMidUKST0hA+Q6IfBIST0KkTojUCZE6IVInROqESJ1wSC0UqYVWoE1qua1Im9RyW6E2qeW2Ym1Sy20F26SW24q2SS23SC0UqYUitVDtzJBabntrVqn/aaMXZT+/p78oE3hytIeHUgs8tcszg+cGLwxeGrwyeG3wxuCtwac9PKjDs8EXg68G3wy+G/ww+GnwyyBS7/I4LPMfSivQVWr7hop0ldpuK9RVarutWFep7baCXaW224p2ldpu7/VX50Hpo1LtDFLbj9Zb06Qez1U2+J36n+azl+V3aoF0YHe5SJ2QBiRE6oTknxCpE5J+QqROSPYJkTohySckoHwHRD4JiSchUidE6oRInRCpEyJ1QqROOKQWitRCK9AmtdxWpE1qua1Qm9RyW7E2qeW2gm1Sy21F26SWW6QWitRCkVqodmZILbe9NU3q8VxlC6nns5dV6oR0YAcXqRPSgIRInZD8EyJ1QtJPiNQJyT4hUick+YQElO+AyCch8SRE6oRInRCpEyJ1QqROiNQJh9RCkVpoBdqkltuKtEkttxVqk1puK9YmtdxWsE1qua1om9Ryi9RCkVooUgvVzgyp5ba3pkk9nqtsIfV89rJKnZAO7OAidUIakBCpE5J/QqROSPoJkToh2SdE6oQkn5CA8h0Q+SQknoRInRCpEyJ1QqROiNQJkTrhkFooUgutQJvUcluRNqnltkJtUsttxdqkltsKtkkttxVtk1pukVooUgtFaqHamSG13PbWNKnHc5UtpJ7PXlapE9KBHVykTkgDEiJ1QvJPiNQJST8hUick+4RInZDkExJQvgMin4TEkxCpEyJ1QqROiNQJkTohUiccUgtFaqEVaJNabivSJrXcVqhNarmtWJvUclvBNqnltqJtUsstUgtFaqFILVQ7M6SW296aJvV4rrKF1PPZyyp1Qjqwg4vUCWlAQqROSP4JkToh6SdE6oRknxCpE5J8QgLKd0Dkk5B4EiJ1QqROiNQJkTohUidE6oRDaqFILbQCbVLLbUXapJbbCrVJLbcVa5NabivYJrXcVrRNarlFaqFILRSphWpnhtRy21vTpB7PVbaQej57WaVOSAd2cJE6IQ1IiNQJyT8hUick/YRInZDsEyJ1QpJPSED5Doh8EhJPQqROiNQJkTohUidE6oRInXBILRSphVagTWq5rUib1HJboTap5bZibVLLbQXbpJbbirZJLbdILRSphSK1UO3MkFpue2ua1OO5yhZSz2cvq9QJ6cAOLlInpAEJkToh+SdE6oSknxCpE5J9QqROSPIJCSjfAZFPQuJJiNQJkTohUidE6oRInRCpEw6phSK10Aq0SS23FWmTWm4r1Ca13FasTWq5rWCb1HJb0Tap5RaphSK1UKQWqp0ZUsttb02TejxX2ULq+exllTohHdjBReqENCAhUick/4RInZD0EyJ1QrJPiNQJST4hAeU7IPJJSDwJkTohUidE6oRInRCpEyJ1wiG1UKQWWoE2qeW2Im1Sy22F2qSW24q1SS23FWyTWm4r2ia13CK1UKQWitRCtTNDarntrWlSj+cqW0g9n72sUiekAzu4SJ2QBiRE6oTknxCpE5J+QqROSPYJkTohySckoHwHRD4JiSchUidE6oRInRCpEyJ1QqROOKQWitRCK9AmtdxWpE1qua1Qm9RyW7E2qeW2gm1Sy21F26SWW6QWitRCkVqodmZILbe9NavUv2/0ouzn9/QXZQJPjvbwUGqBp3Z5ZvDc4IXBS4NXBq8N3hi8Nfi0hwd1eDb4YvDV4JvBd4MfBj8NfhlE6l0eh2X+Q2kFukpt31CRrlLbbYW6Sm23Fesqtd1WsKvUdlvRrlLb7b3+6jwofVSqnUFq+9F6a5rU47nKBr9T/z6fvSy/UwukA7vLReqENCAhUick/4RInZD0EyJ1QrJPiNQJST4hAeU7IPJJSDwJkTohUidE6oRInRCpEyJ1wiG1UKQWWoE2qeW2Im1Sy22F2qSW24q1SS23FWyTWm4r2ia13CK1UKQWitRCtTNDarntrWlSj+cqW0g9n72sUiekAzu4SJ2QBiRE6oTknxCpE5J+QqROSPYJkTohySckoHwHRD4JiSchUidE6oRInRCpEyJ1QqROOKQWitRCK9AmtdxWpE1qua1Qm9RyW7E2qeW2gm1Sy21F26SWW6QW+v9YO7flKq/0ir4KxUXu0ggJSVjBVAHmLBp8PtwpRrap2IaS1emkHyoPkSfLWNv/5tvrmyNUNfpvUl3DU9v0mnN4e9mLDlILRWqhupkhtWT7aprU47nKGlIvz15mqROygS2cpE7IAhIidUL6T4jUCWk/IVInpPuESJ2Q5hNSUL4Dop+E1JMQqRMidUKkTojUCZE6IVInHFILRWqhVWiTWrJVaZNaslVqk1qyVWuTWrJVbJNaslVtk1qySC0UqYUitVDdzJBasn01TerxXGUNqZdnL7PUCdnAFk5SJ2QBCZE6If0nROqEtJ8QqRPSfUKkTkjzCSko3wHRT0LqSYjUCZE6IVInROqESJ0QqRMOqYUitdAqtEkt2aq0SS3ZKrVJLdmqtUkt2Sq2SS3ZqrZJLVmkForUQpFaqG5mSC3Zvpom9XiusobUy7OXWeqEbGALJ6kTsoCESJ2Q/hMidULaT4jUCek+IVInpPmEFJTvgOgnIfUkROqESJ0QqRMidUKkTojUCYfUQpFaaBXapJZsVdqklmyV2qSWbNXapJZsFduklmxV26SWLFILRWqhSC1UNzOklmxfTZN6PFdZQ+rl2cssdUI2sIWT1AlZQEKkTkj/CZE6Ie0nROqEdJ8QqRPSfEIKyndA9JOQehIidUKkTojUCZE6IVInROqEQ2qhSC20Cm1SS7YqbVJLtkptUku2am1SS7aKbVJLtqptUksWqYUitVCkFqqbGVJLtq+mST2eq6wh9fLsZZY6IRvYwknqhCwgIVInpP+ESJ2Q9hMidUK6T4jUCWk+IQXlOyD6SUg9CZE6IVInROqESJ0QqRMidcIhtVCkFlqFNqklW5U2qSVbpTapJVu1NqklW8U2qSVb1TapJYvUQpFaKFIL1c0MqSXbV9OkHs9V1pB6efYyS52QDWzhJHVCFpAQqRPSf0KkTkj7CZE6Id0nROqENJ+QgvIdEP0kpJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUKb1JKtSpvUkq1Sm9SSrVqb1JKtYpvUkq1qm9SSRWqhSC0UqYXqZobUku2raVKP5yprSL08e5mlTsgGtnCSOiELSIjUCek/IVInpP2ESJ2Q7hMidUKaT0hB+Q6IfhJST0KkTojUCZE6IVInROqESJ1wSC0UqYVWoU1qyValTWrJVqlNaslWrU1qyVaxTWrJVrVNaskitVCkForUQnUzQ2rJ9tXMUn+y0ouyzef0F2UCH9x8D3elFvjQko8MPjb4xOBTg88MPjd4avCFwS/ew505fGnwK4NfG/zG4LcGvzP4vcEfDCL1to/dMd9XWoXOUtsnVKWz1JatUmepLVu1zlJbtoqdpbZsVTtLbdmXejqvlH6uVDeD1PZn66tpUo/nKit8U3+yPHuZvqkFsoFtcpI6IQtIiNQJ6T8hUiek/YRInZDuEyJ1QppPSEH5Doh+ElJPQqROiNQJkTohUidE6oRInXBILRSphVahTWrJVqVNaslWqU1qyVatTWrJVrFNaslWtU1qySK1UKQWitRCdTNDasn21TSpx3OVNaRenr3MUidkA1s4SZ2QBSRE6oT0nxCpE9J+QqROSPcJkTohzSekoHwHRD8JqSchUidE6oRInRCpEyJ1QqROOKQWitRCq9AmtWSr0ia1ZKvUJrVkq9YmtWSr2Ca1ZKvaJrVkkVooUgtFaqG6mSG1ZPtqmtTjucoaUi/PXmapE7KBLZykTsgCEiJ1QvpPiNQJaT8hUiek+4RInZDmE1JQvgOin4TUkxCpEyJ1QqROiNQJkTohUiccUgtFaqFVaJNaslVpk1qyVWqTWrJVa5NaslVsk1qyVW2TWrJILRSphSK1UN3MkFqyfTVN6vFcZQ2pl2cvs9QJ2cAWTlInZAEJkToh/SdE6oS0nxCpE9J9QqROSPMJKSjfAdFPQupJiNQJkTohUidE6oRInRCpEw6phSK10Cq0SS3ZqrRJLdkqtUkt2aq1SS3ZKrZJLdmqtkktWaQWitRCkVqobmZILdm+mib1eK6yhtTLs5dZ6oRsYAsnqROygIRInZD+EyJ1QtpPiNQJ6T4hUiek+YQUlO+A6Cch9SRE6oRInRCpEyJ1QqROiNQJh9RCkVpoFdqklmxV2qSWbJXapJZs1dqklmwV26SWbFXbpJYsUgtFaqFILVQ3M6SWbF9Nk3o8V1lD6uXZyyx1QjawhZPUCVlAQqROSP8JkToh7SdE6oR0nxCpE9J8QgrKd0D0k5B6EiJ1QqROiNQJkTohUidE6oRDaqFILbQKbVJLtiptUku2Sm1SS7ZqbVJLtoptUku2qm1SSxaphSK1UKQWqpsZUku2r6ZJPZ6rrCH18uxlljohG9jCSeqELCAhUiek/4RInZD2EyJ1QrpPiNQJaT4hBeU7IPpJSD0JkTohUidE6oRInRCpEyJ1wiG1UKQWWoU2qSVblTapJVulNqklW7U2qSVbxTapJVvVNqkli9RCkVooUgvVzQypJdtX06Qez1XWkHp59nL4yfUbd+/8eO3i0+uMICEbWODRJHVCFpAQqRPSf0KkTkj7CZE6Id0nROqENJ+QgvIdEP0kpJ6ESJ0QqRMidUKkTojUCZE64ZBaaPW5O/EqtEktn1CVNqklW6U2qSVbtTapJVvFNqklW9U2qSWL1EKRWihSC9XNDKkl21fTpB7PVdaQenn2MkudkA0scJY6IQtIiNRbePP9Xz3oP5NInZD288eROiHdJ0TqhDSfkILyHRD9JKSehEidEKkTInVCpE6I1AmROuGQWihSC61Cm9SSrUqb1JKtUpvUkq1am9SSrWKb1JKtapvUkkVqoUgtFKmF6maG1JLtq5mk3t9b50XZn5/Di7JdqQ0+eA93pTb40OAjg48NPjH41OAzg88Nnhp8YfCL93BnDl8a/Mrg1wa/Mfitwe8Mfm/wB4P37im9r7QKnaTWbFU6Sa3ZKnWSWrNV6yS1ZqvYSWrNVrWT1Jp9qfSV0s+V6mbu6Wju9dU0qcdzlat/U+/vLc9eZqkTsoEFzlInZAEJkXoLd76pLYnU+eO0nz+O1AnpPiFSJ6T5hBSU74DoJyH1JETqhEidEKkTInVCpE6I1AmH1EKRWmgV2qSWbFXapJYsUgutVnc/oWptUssnVLFNaslWtU1qySK1UKQWitRCdTNDasn21TSpx3OVNaRenr3MUidkAwucpU7IAhIidUL6T0j9CWk/IVInpPuESJ2Q5hNSUL4Dop+E1JMQqRMidUKkTojUCZE6IVInHFILRWqhVWiTWrJVaZNaslVq+6aWbNXapJZsFduklmxV26SWLFILRWqhSC1UNzOklmxfTZN6PFdZQ+rl2cssdUI2sMBZ6oQsICFSJ6T/hEidkPYTInVCuk+I1AlpPiEF5Tsg+klIPQmROiFSJ0TqhEidEKkTInXCIbVQpBZahTapJVuVNqklW6U2qSVbtTapJVvFNqklW9U2qSWL1EKRWihSC9XNDKkl21fTpB7PVdaQenn2MkudkA0scJY6IQtIiNQJ6T8hUiek/YRInZDuEyJ1QppPSEH5Doh+ElJPQqROiNQJkTohUidE6oRInXBILRSphVahTWrJVqVNaslWqU1qyVatTWrJVrFNaslWtU1qySK1UKQWitRCdTNDasn21TSpx3OVNaRenr3MUidkAwucpU7IAhIi9RZOd+pMInVC2s8fR+qEdJ8QqRPSfEIKyndA9JOQehIidUKkTojUCZE6IVInROqEQ2qhSC20Cm1SS7YqbVJLFqmFVqu7n1C1NqnlE6rYJrVkq9omtWSRWihSC0VqobqZIbVk+2qa1OO5yhpSL89eZqkTsoEFzlInZAEJkToh/Sek/oS0nxCpE9J9QqROSPMJKSjfAdFPQupJiNQJkTohUidE6oRInRCpEw6phSK10Cq0SS3ZqrRJLdkqtX1TS7ZqbVJLtoptUku2qm1SSxaphSK1UKQWqpsZUku2r6ZJPZ6rrCH18uxlljohG1jgLHVCFpAQqbdw+qbOJFInpP38caROSPcJkTohzSekoHwHRD8JqSchUidE6oRInRCpEyJ1QqROOKQWitRCq9AmtWSr0ia1ZJFaaLXavqklW73uZqvYJrV8QlXbpJYsUgtFaqFILVQ3M6SWbF9Nk3o8V1lD6uXZyyx1QjawwFnqhCwgIVInpP+E1J8QqRNSfkK6T4jUCWk+IQXlOyD6SUg9CZE6IVInROqESJ0QqRMidcIhtVCkFlqFNqklW5U2qSVbpbZvaslWre2bWrJVbJNaslVtk1qySC0UqYUitVDdzJBasn01TerxXGUNqZdnL7PUCdnAAmepE7KAhEi9hdM3dSaROiHt548jdUK6T4jUCWk+IQXlOyD6SUg9CZE6IVInROqESJ0QqRMidcIhtVCkFlqFNqklW5U2qSWL1EKr1fZNLdnqtX1TS7aa3c1WtU1q+QSkForUQpFaqG5mSC3ZvppZan61q0i9+Zz+okzgg/0tnKQW+NCSjww+NvjE4FODzww+N3hq8IXBL97DnTl8afArg18b/Mbgtwa/M/i9wR8MIvW2j90x31dahc5S2ydUpbPUlq1Sd7PV6i6tWndp9bpLq9hdWs3u0qp2l/5Vz+Gl0ldKP1eqm0FqO52+mib1eK6ywjf1zeXZy/RNLZANLMlZ6oQsICFSb+HuN7UkqT9/nPbzxyk/Id0npPqENJ+QgvIdEP0kpJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUKb1JKtSpvUkkVqodVqk1qy1WuTWrLVbJNaskgtFKmFIrVQpBaqmxlSS7avpkk9nqusIfXy7GWWOiEbWOAsdUIWkBCpE9J/QupPiNQJKT8hUiek+oRInZCC8h0Q/SSknoRInRCpEyJ1QqROiNQJkTrhkFooUgutQpvUkq1Km9SSrVLbN7Vkq9b2TS3ZKrZ9U0u2qm3f1JJFaqFILRSphepmhtSS7atpUo/nKmtIvTx7maVOyAYWOEudkAUkROqE9J8QqRPSfkKkTkj3CZE6Ic0npKB8B0Q/CaknIVInROqESJ0QqRMidUKkTjikForUQqvQJrVkq9ImtWSr1Ca1ZKvWJrVkq9gmtWSr2ia1ZJFaKFILRWqhupkhtWT7aprU47nKGlIvz15mqROygQXOUidkAQmROiH9J0TqhLSfEKkT0n1CpE5I8wkpKN8B0U9C6kmI1AmROiFSJ0TqhEidEKkTDqmFIrXQKrRJLdmqtEkt2Sq1SS3ZqrVJLdkqtkkt2aq2SS1ZpBaK1EKRWqhuZkgt2b6aJvV4rrKG1Muzl1nqhGxggbPUCVlAQqROSP8JkToh7SdE6oR0nxCpE9J8QgrKd0D0k5B6EiJ1QqROiNQJkTohUidE6oRDaqFILbQKbVJLtiptUku2Sm1SS7ZqbVJLtoptUku2qm1SSxaphSK1UKQWqpsZUku2r6ZJPZ6rrCH18uxlljohG1jgLHVCFpAQqRPSf0KkTkj7CZE6Id0nROqENJ+QgvIdEP0kpJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUKb1JKtSpvUkq1Sm9SSrVqb1JKtYpvUkq1qm9SSRWqhSC0UqYXqZobUku2raVKP5yprSL08e5mlTsgGFjhLnZAFJETqhPSfEKkT0n5CpE5I9wmROiHNJ6SgfAdEPwmpJyFSJ0TqhEidEKkTInVCpE44pBaK1EKr0Ca1ZKvSJrVkq9QmtWSr1ia1ZKvYJrVkq9omtWSRWihSC0VqobqZIbVk+2qa1OO5yhpSL89eZqkTsoEFzlInZAEJkToh/SdE6oS0nxCpE9J9QqROSPMJKSjfAdFPQupJiNQJkTohUidE6oRInRCpEw6phSK10Cq0SS3ZqrRJLdkqtUkt2aq1SS3ZKrZJLdmqtkktWaQWitRCkVqobmZILdm+mib1eK6yhtTLs5dZ6oRsYIGz1AlZQEKkTkj/CZE6Ie0nROqEdJ8QqRPSfEIKyndA9JOQehIidUKkTojUCZE6IVInROqEQ2qhSC20Cm1SS7YqbVJLtkptUku2am1SS7aKbVJLtqptUksWqYUitVCkFqqbGVJLtq9mlnp/pRdlm8/pL8oEPtjfwklqgQ8t+cjgY4NPDD41+Mzgc4OnBl8Y/OI93JnDlwa/Mvi1wW8MfmvwO4PfG/zBIFJv+9gd832lVegstX1CVTpLbdkqdZbaslXrLLVlq9hZastWtbPUln2pp/NK6edKdTNIbX+2vpom9XiussI39f7y7GX6phbIBpbkLHVCFpAQqbdw90WZJJE6f5z288eROiHdJ0TqhDSfkILyHRD9JKSehEidEKkTInVCpE6I1AmROuGQWihSC61Cm9SSrUqb1JJFaqHV6u4nVK1NavmEKrZJLdmqtkktWaQWitRCkVqobmZILdm+mib1eK6yhtTLs5dZ6oRsYIGz1AlZQEKkTkj/Cak/Ie0nROqEdJ8QqRPSfEIKyndA9JOQehIidUKkTojUCZE6IVInROqEQ2qh95VWoU1q+YSqtEkt2Sq1fVNLtmptUku2im1SS7aqbVJLFqmFIrVQpBaqmxlSS7avpkk9nqusIfXy7GWWOiEbWOAsdUIWkBCpE9J/QqROSPsJkToh3SdE6oQ0n5CC8h0Q/SSknoRInRCpEyJ1QqROiNQJkTrhkFooUgutQpvUkq1Km9SSrVKb1JKtWpvUkq1im9SSrWqb1JJFaqFILRSphepmhtSS7atpUo/nKmtIvTx7maVOyAYWOEudkAUkROqE9J8QqRPSfkKkTkj3CZE6Ic0npKB8B0Q/CaknIVInROqESJ0QqRMidUKkTjikForUQqvQJrVkq9ImtWSr1Ca1ZKvWJrVkq9gmtWSr2ia1ZJFaKFILRWqhupkhtWT7aprU47nKGlIvz15mqROygQXOUidkAQmROiH9J0TqhLSfEKkT0n1CpE5I8wkpKN8B0U9C6kmI1AmROiFSJ0TqhEidEKkTDqmFIrXQKrRJLdmqtEkt2Sq1SS3ZqrVJLdkqtkkt2aq2SS1ZpBaK1EKRWqhuZkgt2b6aJvV4rrKG1Muzl1nqhGxggbPUCVlAQqROSP8JkToh7SdE6oR0nxCpE9J8QgrKd0D0k5B6EiJ1QqROiNQJkTohUidE6oRDaqFILbQKbVJLtiptUku2Sm1SS7ZqbVJLtoptUku2qm1SSxaphSK1UKQWqpsZUku2r6ZJPZ6rrCH18uxlljohG1jgLHVCFpAQqRPSf0KkTkj7CZE6Id0nROqENJ+QgvIdEP0kpJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUKb1JKtSpvUkq1Sm9SSrVqb1JKtYpvUkq1qm9SSRWqhSC0UqYXqZobUku2raVKP5yprSL08e5mlTsgGFjhLnZAFJETqhPSfEKkT0n5CpE5I9wmROiHNJ6SgfAdEPwmpJyFSJ0TqhEidEKkTInVCpE44pBaK1EKr0Ca1ZKvSJrVkq9QmtWSr1ia1ZKvYJrVkq9omtWSRWihSC0VqobqZIbVk+2qa1OO5yhpSL89eZqkTsoEFzlInZAEJkToh/SdE6oS0nxCpE9J9QqROSPMJKSjfAdFPQupJiNQJkTohUidE6oRInRCpEw6phSK10Cq0SS3ZqrRJLdkqtUkt2aq1SS3ZKrZJLdmqtkktWaQWitRCkVqobmZILdm+mlnqg5VelG0+p78oE/hgfwsnqQU+tOQjg48NPjH41OAzg88Nnhp8YfCL93BnDl8a/Mrg1wa/Mfitwe8Mfm/wB4NIve1jd8z3lVahs9T2CVXpLLVlq9RZastWrbPUlq1iZ6ktW9XOUlv2pZ7OK6WfK9XNILX92fpqmtTjucoK39QHy7OX6ZtaIBtYkrPUCVlAQqROSP8JkToh7SdE6oR0nxCpE9J8QgrKd0D0k5B6EiJ1QqROiNQJkTohUidE6oRDaqFILbQKbVJLtiptUku2Sm1SS7ZqbVJLtoptUku2qm1SSxaphSK1UKQWqpsZUku2r6ZJPZ6rrCH18uxlljohG1jgLHVCFpAQqRPSf0KkTkj7CZE6Id0nROqENJ+QgvIdEP0kpJ6ESJ0QqRMidUKkTojUCZE64ZBaKFILrUKb1JKtSpvUkq1Sm9SSrVqb1JKtYpvUkq1qm9SSRWqhSC0UqYXqZu7paPj/Tz1/QpN6PFdZQ+rl2cssdUI2sMBZ6oQsICFSJ6T/hEidkPYTInVCuk+I1AlpPiEF5Tsg+klIPQmROiFSJ0TqhEidEKkTInXCIbVQpBZahTapJVuVNqklW6U2qSVbtTapJVvFNqklW9U2qSWL1EKRWihSC9XNDKkl21fTpB7PVdaQenn2MkudkA0scJY6IQtIiNQJ6T8hUiek/YRInZDuEyJ1QppPSEH5Doh+ElJPQqROiNQJkTohUidE6oRInXBILRSphVahTWrJVqVNaslWqU1qyVatTWrJVrFNaslWtU1qySK1UKQWitRCdTNDasn21TSpx3OVNaRenr3MUidkAwucpU7IAhIidUL6T4jUCWk/IVInpPuESJ2Q5hNSUL4Dop+E1JMQqRMidUKkTojUCZE6IVInHFILRWqhVWiTWrJVaZNaslVqk1qyVWuTWrJVbJNaslVtk1qySC0UqYUitVDdzJBasn01TerxXGUNqZdnL7PUCdnAAmepE7KAhEidkP4TInVC2k+I1AnpPiFSJ6T5hBSU74DoJyH1JETqhEidEKkTInVCpE6I1AmH1EKRWmgV2qSWbFXapJZsldqklmzV2qSWbBXbpJZsVduklixSC0VqoUgtVDczpJZsX02TejxXWUPq5dnLLHVCNrDAWeqELCAhUiek/4RInZD2EyJ1QrpPiNQJaT4hBeU7IPpJSD0JkTohUidE6oRInRCpEyJ1wiG1UKQWWoU2qSVblTapJVulNqklW7U2qSVbxTapJVvVNqkli9RCkVooUgvVzQypJdtX06Qez1XWkHp59jJLnZANLHCWOiELSIjUCek/IVInpP2ESJ2Q7hMidUKaT0hB+Q6IfhJST0KkTojUCZE6IVInROqESJ1wSC0UqYVWoU1qyValTWrJVqlNaslWrU1qyVaxTWrJVrVNaskitVCkForUQnUzQ2rJ9tU0qcdzlTWkXp69zFInZAMLnKVOyAISInVC+k+I1AlpPyFSJ6T7hEidkOYTUlC+A6KfhNSTEKkTInVCpE6I1AmROiFSJxxSC0VqoVVok1qyVWmTWrJVapNaslVrk1qyVWyTWrJVbZNaskgtFKmFIrVQ3cyQWrJ9NbPUt1Z6Ubb5nP6iTOCD/S2cpBb40JKPDD42+MTgU4PPDD43eGrwRYPtfMfLge1fNMf/A5VfLj+9Pt4I/fi3Py7f/vbk/M3Pg5D6r5u3zn48ef3fn53/8eP577C9v+xfv3vnx2sXn16/t39reYEw/UVTIOe7JOfzTcj5JuR8E3K+CTnfhJxvQs43IeebkPNNyPlOsJ3v+Be+a5zv8i+O5/NNyPkucD7fhJxvQs43IeebkPNNyPkm5HwTcr4JOd+EnO8E2/mOf5+2xvku/15uPt+EnO8C5/NNyPkm5HwTcr4JOd+EnG9Czjch55uQ803I+U6wne/4VxtrnO/yr0jm803I+S5wPt+EnG9CzncLd//n5CTJ+eaPc77545xvQs43IeebkPOdYDvf8U+Z1zjf5Z9Wz+ebkPNd4Hy+CTnfhJxvQvabkPNNyPkm5HwTcr4JOd+EnO8E2/mOf+C3xvku/+BwPt+EnO8C5/NNyPkm5HwTcr4JOd+EnG9Czjch55uQ803I+U6wne/4Zy9rnO/yz3Dm803I+S5wPt+EnG9Czjch55uQ803I+SbkfBNyvgk534Sc7wTb+Y5r8Brnu1yn5/NNyPkucD7fhJxvQs43IeebkPNNyPkm5HwTcr4JOd+EnO8E2/mOG8ka57vcbObzTcj5LnA+34Scb0LONyHnm5DzTcj5JuR8E3K+CTnfhJzvBOfzPdy9v13hfrH5nH5/E/hgfwun8xX40JKPDD42+MTgU4PPDD43eGrwRYPtfFe6vx3a/U0g52v3N4Gcr93fBHK+dn8TyPna/U0g52v3N4Gc7wfub4cr3d82nxP7tfvbNjnv1+5vkmS/dn8TyH7t/iaQ/dr9TSD7tfvbDNt+V7q/Hdr9TSD7tfubQPZr9zeB7NfubwLZr93fBLJfu78JZL8fuL8drnR/23xO7Nfub9vkvF+7v0mS/WaS803Ifu3+JpD9ZpLzTch+E3K+E2z7Xen+dmj3N4Hs1+5vAtmv3d8Ecr52fxPIfu3+JpDztfubQM73A/e3w5Xub5vPif3a/W2bnPdr9zdJsl+7vwlkv3Z/E8h+7f4mkP3a/W2Gbb8r3d8O7f4mkP3a/U0g+7X7m0D2a/c3gezX7m8C2a/d3wSy3w/c3w5Xur9tPif2a/e3bXLer93fJMl+7f4mkP3a/U0g+7X7m0D2a/e3Gbb9rnR/49527Y84X7u/bZPz+dr9TZKcr93fBHK+dn8TyPna/U0g52v3txnO58t/y1Xux5vP6ecr8MH+Fk7nK/ChJR8ZfGzwicGnBp8ZfG7w1OCLBtv5rnR/O7L7m0DO1+5vAjlfu78J5Hzt/iaQ87X7m0DO1+5vAjnfD9zfjla6v20+J/Zr97dtct6v3d8kyX7t/iaQ/dr9TSD7tfubQPZr97cZtv2udH87svubQPZr9zeB7NfubwLZr93fBLJfu78JZL92fxPIfj9wfzta6f62+ZzYr93ftsl5v3Z/kyT7tfubQPZr9zeB7NfubwLZr93fZtj2u9L97cjubwLZr93fBLJfu78JZL92fxPIfu3+JpD92v1NIPv9wP3taKX72+ZzYr92f9sm5/3a/U2S7NfubwLZr93fBLJfu78JZL92f5th2+9K97cju78JZL92fxPIfu3+JpD92v1NIPu1+5tA9mv3N4Hs9wP3t6OV7m+bz4n92v1tm5z3a/c3SbJfu78JZL92fxPIfu3+JpD92v1thm2/K93fjuz+JpD95hXoM4PsN5Ocr93fBHK+dn8TyPna/U0g52v3txnO53u80v1t8zl9vwIf7G/htF+BDy35yOBjg08MPjX4zOBzg6cGXzTYznel+9ux3d8Ecr52fxPI+dr9TSDna/c3gZyv3d8Ecr52fxPI+X7g/na80v1t8zmxX7u/bZPzfu3+Jkn2a/c3gezX7m8C2a/d3wSyX7u/zbDtd6X727Hd3wSyX7u/CWS/dn8TyH7t/iaQ/dr9TSD7tfubQPb7gfvb8Ur3t83nxH7t/rZNzvu1+5sk2a/d3wSyX7u/CWS/dn8TyH7t/jbDtt+V7m/Hdn8TyH7t/iaQ/dr9TSD7tfubQPZr9zeB7NfubwLZ7wfub8cr3d82nxP7tfvbNjnv1+5vkmS/dn8TyH7t/iaQ/dr9TSD7tfvbDNt+V7q/Hdv9TSD7tfubQPZr9zeB7NfubwLZr93fBLJfu78JZL8fuL8dX+3+duPunYu3fx+/xWX/+Go3lZ1Pun21vyff/aSr/d3n7idd7e+zdj/pan9HsftJV/vu3P2kq31L7H7S1f56uPtJVzN/95NW2/htNv7P/QawnV/GJ8z643+YJX/8DzPej/9h9vrxP8xEP/6HWeXH/zBD/PgfZnsf/8PM7eN/+AoLO9i7wsIO9q6wsIO9KyzsYO8KCzvYu8LCDvausLCDvSss7GDvCgs72LvCwg72rrIwfnP0P7/tG3/8cn5++dnZ5dndO7+dX/x8/uD811//uPbj27+N3ybLo/cdfO3i/Cd+v+zxyefH1/lr5/v4n/z+zZPTze9ba/yvN09eGr+/f3K6L5/z1/2Tl8bvH5ycHlj+4OSl8fu3Tk5vWf7WyUvj9w9PTg8tf3jy0vj9o5PTI8sfnbzc8Bt1nnfvvLt48/vly3eXb97+/se1X95evPnH298vz359wO9GPr84f81Rj496d/bz+Yuzi5/fEPr1/KfNb1Q++OTgeG/v+Pbxrb2bh8e3biPkxZ+/sXnvL/LHLt++G7+9+ZPbt3gb/snR7cO9TQgT//3tJb8r+v/5g7+cn70+528V9/5yePPm7Zs39/ifm9rf37t1vM9fPX56+5Zfpf/B5Vf95fnl395de3f27vziyzf/OP/0+vg7zh/PfuU/3USnn95cfvV2+xuy2SkHwH/zs3Ecn15/9/bi8uLszSXzfX8wn717w2dg8X+eX1y+4YPeg4uTNxzXxdPXmxP789f9aPMLvHb265uff//2zeUvyxnyK2a/b1+//vOP3/2Xs9/e/dvp5v/evnfx29mDe5/97/9c+9drL796tYFfvOL8r23+46s7N+rn7tzY/dPcvfP64uzvb37/+dr7X8pmrzf+/vbiPzY63f0/AAAA//8DAFBLAwQUAAYACAAAACEAMvgNcIEIAABVJQAAGAAAAHhsL3dvcmtzaGVldHMvc2hlZXQyLnhtbJxa3Y+jNhB/r9T/AfHUDx3BfBPtptIlEHioVLW99pklZIMuCSmwu3eq+r93bGzwB7DkVrvZ3ZnxzzOe8dhj++GXL5ez9lrUTVldH3VkmLpWXPPqUF6fH/VPf8YfAl1r2ux6yM7VtXjUvxaN/svm++8e3qr6c3MqilYDhGvzqJ/a9rZerZr8VFyyxqhuxRU4x6q+ZC38Wz+vmltdZAfS6HJeWabprS5ZedU7hHW9BKM6Hsu82FX5y6W4th1IXZyzFvRvTuWtYWiXfAncJas/v9w+5NXlBhBP5blsvxJQXbvk6/T5WtXZ0xns/oKcLNe+1PBtwY/NuiF0padLmddVUx1bA5BXnc6q+eEqXGV5j6TavwgGOau6eC2xAwco69tUQm6PZQ1g9jeCeT0YHq56/VIeHvV/Tfr1AX4j/GF+MBH+4L7+0zcPhxI8jK3S6uL4qH+016lt6qvNAwmgv8rireH+1nA8PlXVZ8xIoR8TIJriXOQ4MrQMfr0W2+J8ftQTG0FM/0NQ4e91YlsYdtXj8n+zPmISx7/V2qE4Zi/n9vfqLSnK51MLk8YyfBcMxBGyPnzdFU0OoQkaGAQ3r84AAp/apYQpBvPpkn151ENdeysP7Qm317WnomnjEoPpWv7StNXlb8okqnUYRMFd1mabh7p60yBeYFybW4Znn7UGQKKNbYAy7anMP3+sOsAxzVyMS1EcFcXyF2GAXViNjxgBdA/AEuiygaF/3bjhw+oVhjKnQlsmZOOuSbudSopUUqyS9iopUUkpIzlkEMHa3mQYImXgwoUDx4zGGNhoPNzMaM+UjGZC3mC0SopUUqyS9iopUUkpI/mK0Z5o9GjAMuOwLA7NQe8tJZnhYIpKilRSrJL2KilRSSlTQjUFwlPxnzs9DZlVuBm2Cibh4DIkuYwK8XaqpEglxSppr5ISlZQytVQ78erLTfBZl2FZyWWUxJuikiKVFKukvUpKVFLKlFBNgfykumwibTJ/4TbYpCHktpQESwHnQkt04W5UyBaFolEhRxSKmRDk5SFiXFFoPyrkiULJqJAvCqVMiE+k3qDTis9hCIbg7hEljWBIbVg6eoMsafy2vRRk0EFKGsDdIqlokVTcS/HZ1JK8sV8klSySSnspyDKDjVNjjbcM8ko7teiz6EW4ER5rvJj2K0QgpZteSkhK0uK5WyQVLZKKeymItl4vX1q59qNYvpQsk0VSKZNy+FnLYYlxDcG/OOnhzRMeY88jmw5lcCnbcQhbsnHHWo+zI4F93GyR9TM0eVgd8f5GwoqZsEW7MuzQ5fe0pjTJ9ir6TwAyjp5IwqDGtHAqCUNPPwOAgiyOurSXnF1qEBbGibmzFcm7HsafGnbanLI9MzA80xkGS5r2kQB3JDF7yurioHelAfDXkYWzYUn2/Vtkg58gWxE/vYceS8aYhoe8UPiS0v076uxBnT1TB+kQNjb4iqkjDVXyDhjw1wkDs/QN2MWB2b5ruGbgeVLcp++gAn+dMlRb34DKECFMxRFUMVSkgmE+VOgmnIWKstRQ/lSozLIjxLOFyOhiASqNkZkqqmQaQRAIM1VKcvv5XhDeDyu9JPONSGmoNErnG5HKiW8kukUqaubdQssE5hZpt7JFlE/dgizfCOVdliTjQ8Hr8wMpYUaC/JSzUBgY8DP4Q3JGzFCY5oYrdGoqzuMtUXqlzrNMZASu73usX2Wdm0Wh3kQIYikMvIDlMmnE0vkRoO61yYGC5zgMZWpPck89h1gtRTO2slBS/tQ0nGVHDJ20XjwNRZWU5ZHvcspvSjadbTQ16WYbvTPppEp0ftKxQq9zgqUsm5RPnWC5vuE4cE46EZQ7JMrblmWYpjssXVJ1EQnyU25y/RB69QcUKVRihkInoGU4Xj9tsKaKI3ktpxzp2Q5MQBT6zFypxkrmdaee9UPHMD3PD9kgSCjpPAp1NXKswAhR4HPLqphp7ynLESuJqdMllbaMPzXzaPOpLSrPXjzzRJVsGHmbXwAVD852MrX+zTaamoqzjd6ZitIJw/xUZEcLnVdsZVtC+VNemWVHiGcv9oqokmfAQsBvQ6XZvJ/vZMors5pNeWW20bxXyC5z6REWER7qCkdOkIw/4ZV5dlciAPpdq5SkUmgEHlepmKaUHbuN/2QnE14RFFfiZcIr843e8Yp0njE7Vyx6jgEJn53cbxkNxrI/zR+hRSO0eARvPyKXjNBSkSZkZeuecwMijM8N+HMwX84CTMpy4fjguPnj068/wCHAGqz/kVaXduAatset0fImWYRQatedZUElhjWH2hVyEe4Civv1bugCLsdIiSIdX04Dd1CkKEF24BmWtOTEvfGD8/aL4ALbM3wz9G1msHQkmCxTygpMw/Ed5Mhl66LmFkK+gQI7GFqLcXBPeQox3d3i8KdvvnQAse2luLsPRgv5s1r5JDXqpYZbr5jRHHK5Iup+Tw0HUUl0D8m1KLlR2/Y0kmm6WzZKC7ojMjkaIpEtr4QxQ3TUI324HVp+UkeEcWIURlreDfVS5IKS6s+uhviR9uXqkrU056TiHp94Uhz7e7by+IIUn4C5/ImmJVdVvRR/feBLC/mOSsGvkXOEaJYb9z3A2ZBwCCGads+GFd+OEdOEKwLFNCbFXxH4ktSOYsGN+6hpHcY4N+71wMl38tQD7obuiEG6kXHnTWNSgmnyiTzpGK7gJ0zrMKZMYz3MmobvuBYfhBNhHJDCdYbstV6KTOZuelGaPx5+s9y4xwtGfdS9qeieLFyK+pm8wGi0vHrBDyTw1run0lcezhpu7WHpkunuGi62R+iWA6vxGGcHHJx98cuOoevNwy17Ln7N6ufy2mjn4kjeacBcrru3HKaB72qqG369gR91PFUtvMVg/53g+VIB7x1MA+LnWFUt+wd30j+I2vwPAAD//wMAUEsDBBQABgAIAAAAIQA5MbWR2wAAANABAAAjAAAAeGwvd29ya3NoZWV0cy9fcmVscy9zaGVldDEueG1sLnJlbHOskc1qwzAMgO+DvoPRvXbSwxijTi9j0OvaPYBnK4lZIhtLW9e3n3coLKWwy276QZ8+oe3ua57UJxaOiSy0ugGF5FOINFh4PT6vH0CxOApuSoQWzsiw61Z32xecnNQhHmNmVSnEFkaR/GgM+xFnxzplpNrpU5md1LQMJjv/7gY0m6a5N+U3A7oFU+2DhbIPG1DHc66b/2anvo8en5L/mJHkxgoTijvVyyrSlQHFgtaXGl+CVldlMLdt2v+0ySWSYDmgSJXihdVVz1zlrX6L9CNpFn/ovgEAAP//AwBQSwMEFAAGAAgAAAAhABPELBPCAAAAQgEAACMAAAB4bC93b3Jrc2hlZXRzL19yZWxzL3NoZWV0My54bWwucmVsc4SPwWrDMBBE74X8g9h7JDuHUIolX0oh1yb9AEVe26L2Smi3Jfn76NiEQo7DY94wXX9ZF/WLhWMiC61uQCGFNESaLHydPravoFg8DX5JhBauyNC7zUv3iYuXWuI5ZlbVQmxhFslvxnCYcfWsU0aqZExl9VJjmUz24dtPaHZNszflrwPcnVMdBgvlMLSgTtdcl5+70zjGgO8p/KxI8s+EySWSYDmiSD3IVe3LhGJB60f2mHf6HAmM68zdc3cDAAD//wMAUEsDBBQABgAIAAAAIQA0oQmSwgAAAEIBAAAjAAAAeGwvd29ya3NoZWV0cy9fcmVscy9zaGVldDQueG1sLnJlbHOEj8FqwzAQRO+B/IPYeyQnhVKC5VxCINc2/QBVXssi9kpot6X5++pYm0KPw2PeMO3pe57UFxaOiSzsdQMKyac+UrDwfrvsXkCxOOrdlAgtPJDh1G037StOTmqJx5hZVQuxhVEkH41hP+LsWKeMVMmQyuykxhJMdv7uAppD0zyb8tsB3cKprr2Fcu33oG6PXJf/d6dhiB7PyX/OSPLHhMklkmB5Q5F6kKvalYBiQes1W+cn/REJTNeaxfPuBwAA//8DAFBLAwQUAAYACAAAACEAQ5YRo8IAAABCAQAAIwAAAHhsL3dvcmtzaGVldHMvX3JlbHMvc2hlZXQ1LnhtbC5yZWxzhI/BasMwEETvgfyD2HskJ5RSguVcQiDXNv0AVV7LIvZKaLel+fvqWJtCj8Nj3jDt6Xue1BcWjoks7HUDCsmnPlKw8H677F5AsTjq3ZQILTyQ4dRtN+0rTk5qiceYWVULsYVRJB+NYT/i7FinjFTJkMrspMYSTHb+7gKaQ9M8m/LbAd3Cqa69hXLt96Buj1yX/3enYYgez8l/zkjyx4TJJZJgeUORepCr2pWAYkHrNVvnJ/0RCUzXmsXz7gcAAP//AwBQSwMEFAAGAAgAAAAhAElDSNLbAAAA0AEAACMAAAB4bC93b3Jrc2hlZXRzL19yZWxzL3NoZWV0Ni54bWwucmVsc6yRzUoDMRCA74LvEOZusl1QRJrtRYRetT5ATGZ3Q3cnITOt9u2Nh4JbCl68zQ/zzTfMevM1T+qIhWMiCyvdgELyKUQaLLzvXu4eQbE4Cm5KhBZOyLDpbm/Wrzg5qUM8xsyqUogtjCL5yRj2I86OdcpItdOnMjupaRlMdn7vBjRt0zyY8psB3YKptsFC2YYW1O6U6+a/2anvo8fn5A8zklxZYUJxn/WyinRlQLGg9bnG56DVVRnMdZvVf9rkEkmwvKFIleKF1UXPXOT3+iPSj6RZ/KH7BgAA//8DAFBLAwQUAAYACAAAACEAje1Qk/wAAADlBQAAIwAAAHhsL2RyYXdpbmdzL19yZWxzL2RyYXdpbmcxLnhtbC5yZWxzvNTLagMhFAbgfaHvIGdfnZkkk6TEyaYUsi3pA4iemZGOF9Re8vYVSqGBYHcuVfz/D8RzOH6ZhXxgiNpZDi1tgKCVTmk7cXg9Pz/sgMQkrBKLs8jhghGOw/3d4QUXkfKlOGsfSU6xkcOckn9kLMoZjYjUebT5ZHTBiJSXYWJeyDcxIeuapmfhbwYMV5nkpDiEk8r954vPzf9nu3HUEp+cfDdo040Kpk3uzoEiTJg4UMoMKi1+9nf004zAbjNW1RirEmNbjbEtMbpqjK7EaKsx2hKjr8boS4xNNcam+Ch5hFT6sW1TgqyrOdYlxr4aY//LYFfDefgGAAD//wMAUEsDBBQABgAIAAAAIQDwFcTO0AAAADUCAAAjAAAAeGwvZHJhd2luZ3MvX3JlbHMvZHJhd2luZzIueG1sLnJlbHO8kU1rAjEQhu8F/0OYu5ndFaQUs15E8FrsDxiS2d3g5oMkrfrvGyiFCmJvHmeG93kfmM324mbxxSnb4BW0sgHBXgdj/ajg47hfvoLIhbyhOXhWcOUM237xsnnnmUoN5cnGLCrFZwVTKfENMeuJHWUZIvt6GUJyVOqYRoykTzQydk2zxvSXAf0NUxyMgnQwKxDHa6zN/7PDMFjNu6A/HftypwKtq90VSGnkokBKdGws/ezblTy7AfC+R/c8j+6RR/s8j/bXA2+e3X8DAAD//wMAUEsDBBQABgAIAAAAIQCrH+XB4gAAAIQHAAAnAAAAeGwvcHJpbnRlclNldHRpbmdzL3ByaW50ZXJTZXR0aW5nczQuYmlu8mAIYFBg8GdIA8JMhmSGVAYvIC4BirkDcTCQXQQUT2UoZsAOGFmkHe4wrGBjvs8gx8jACVaUwsDIwM4QwcQEpBkYmIE4kSEHaEcekKxk0GFwAZpZxuDMkI/DTGKFYaaDaBBGBzbNqe2MZ27totCaUe3DMQSokC5MOBgYZnEj0h4oDaZAwwqSExgYYoDQnyEEmMt0gSnemcGEwZXBgMESCF0YDBmMgPwYBg+i86ACUCUoP+YBcygoZ+ow+ABzUTLO/JUHzGcgdSWjaXg0BEZDYABDAFv9BHIOqI4CAAAA//8DAFBLAwQUAAYACAAAACEABkoTRuIAAACEBwAAJwAAAHhsL3ByaW50ZXJTZXR0aW5ncy9wcmludGVyU2V0dGluZ3M1LmJpbvJgCGBQYPBnSAPCTIZkhlQGLyAuAYq5A3EwkF0EFE9lKGbADhhZpB3uMKxgY77PIMfIwAlWlMLAyMDO8Pc/E5BmYGAG4kSGHKAdeUCykkGHwQVoZhmDM0M+DjOJFYaZDqJBGB3YNKe2M565tYtCa0a1D8cQoEK6MOFgYJjFjUh7oDSYAg0rSE5gYIgBQn+GEGAu02UwZTBjMGEwAJKuDJZA0o3BCJgLYhg8iM6DCkCVoPyYB8yhoJypw+ADzEXJOPNXHjCfgdSVjKbh0RAYDYEBDAFs9RPIOaA6CgAAAP//AwBQSwMEFAAGAAgAAAAhAJ0HR1ZSAQAAowQAABAAAAB4bC9jYWxjQ2hhaW4ueG1sdJRdT8IwGEbvTfwPS++ldCiKYXDBV3vBFfoDmq2yJVtH1sXov7dxHy/00SvC6eG8W9OyXH9VZfRpGlfUNmFiMmWRsWmdFfacsPe3/cMLi1yrbabL2pqEfRvH1qv7u2Wqy3ST68JGvmBdwvK2vbxy7tLcVNpN6ouxfuWjbird+q/NmbtLY3TmcmPaquTxdDrnlQ+w1TKNmoTJ2A8vEjbzH6V/Fsb7hQMtDEhduX42uTt0pVgM3bGISBGKbovoSuF3pXtSKgJSZIVFcKV4xiIgRVZYBFeKORYBKbLCIrhSPGERkCIrLIIrxSMWASmywiK4UsywCEiRFRb/cOOwKAWgA6Idom08/vD2hG9ogQ79P65Ed4dIIToJ8fsmsd+1m/t16u6H58Pwbb8NgXjsz+3oHfubRUD0d/iKdFNnI9l08cUI9sORoXF8/HtZ/QAAAP//AwBQSwMEFAAGAAgAAAAhAC38A7+wAQAAMQMAABEACAFkb2NQcm9wcy9jb3JlLnhtbCCiBAEooAABAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAHyS3W7bMAyF7wf0HQzdO7KdpeuExAX6B3RY2qB2sWF3qsSmWm3JkJi6fvvKcuIkQ7E7kTz8RB1xfv5eV9EbWKeMXpB0kpAItDBS6fWCPJY38RmJHHIteWU0LEgHjpznJ1/momHCWFhZ04BFBS7yJO2YaBbkBbFhlDrxAjV3E6/QvvhsbM3Rh3ZNGy5e+RpoliSntAbkkiOnPTBuRiLZIqUYkc3GVgEgBYUKatDoaDpJ6V6LYGv3aUOoHChrhV3j37Qd95AtxVAc1e9OjcK2bSftNIzh50/p7+XPIjw1Vrr3SgDJ51IwVFhBPqf7oz+5zdNfEDikx8AXhAWOxuYbBzb07BK91a/QtcZK59uOIt8nwQmrGvQfOECPEl5dcYdL/6PPCuRFl19dr6LVw/2P68uyiIrHi+VtUdze3wXwP9L+Zgtvql+O4eZ9JEWwcxgbZOQNYoOdu8qv6eVVeUNy71EWJ2mcZGU6Y+lXNp396R941N8bNiTq7aj/JWancXIWZ1mZfGezlGXfDog7QB52lCOsje2G8cUYhfXV6PenQI6brbHCfJI6XPL8AwAA//8DAFBLAwQUAAYACAAAACEArgv9ibsBAAAsFQAAJwAAAHhsL3ByaW50ZXJTZXR0aW5ncy9wcmludGVyU2V0dGluZ3MxLmJpbuyUzUrjUBTH/2n8qM5iLAhuZjEUV2IZS+PHTkvTOpXGhKYVN7MoNkKgJiVNkRkZQeYtxAeZ5Sxd+gCzdiU+gBv939gizhQp4kY4N5x7Pu655+b+uBwLPg4QIUSPcogYn+HQ9xEkdsyoipioYNTQJvSpv3Dm9S8aNMzg/IORbtP6iP1Uino/pXMuwhi5+3VBbbBN6RRF6XuO7ar77BizutvM4hKL+nJm89vJ6UunTSaLk0mtN/xVKfWOCAzf1Ti/fMkk12rsqNw5/MYJVrDBV16hznMuIocy1lBgLEcxsc4vx5wC42VaK/QN+nnqEr0CVhPvJyvWy65Zq6EZ+JHXU5bT6nqR6//wUDRgR74XxK3YDwM4dr1RL1YbqHu9sNNPYjTtrrLyKIWdMLLCtvdo/X+z5QywZ5jW8O4Xs93sJ6bdUHTKnWanjetj69ft9NeFP6tnV4zVBmtIP9VTucpfGmjlb1H2lD8H3j9kn+njCF7SWZrsNx77jIMWrR6OuR6hzeR/M22uBWPmlljjO7rsXC53qPNUJ4sZkyEEhIAQEAJCQAgIASEgBISAEBACQkAICIFxCDwAAAD//wMAUEsDBBQABgAIAAAAIQDW8US04gAAAIQHAAAnAAAAeGwvcHJpbnRlclNldHRpbmdzL3ByaW50ZXJTZXR0aW5nczIuYmlu8mAIYFBg8GdIA8JMhmSGVAYvIC4BirkDcTCQXQQUT2UoZsAOGFmkHe4wrGBjvs8gx8jACVaUwsDIwM7w9z8TkGZgYAbiRIYcoB15QLKSQYfBBWhmGYMzQz4OM4kVhpkOokEYHdg0p7Yznrm1i0JrRrUPxxCgQrow4WBgmMWNSHugNJgCDStITmBgiAFCf4YQYC7TBaZ4ZwYTBlcGAwZLIHRhMGQwAvJjGDyIzoMKQJWg/JgHzKGgnKnD4APMRck481ceMJ+B1JWMpuHREBgNgQEMAWz1E8g5oDoKAAAA//8DAFBLAwQUAAYACAAAACEAqx/lweIAAACEBwAAJwAAAHhsL3ByaW50ZXJTZXR0aW5ncy9wcmludGVyU2V0dGluZ3MzLmJpbvJgCGBQYPBnSAPCTIZkhlQGLyAuAYq5A3EwkF0EFE9lKGbADhhZpB3uMKxgY77PIMfIwAlWlMLAyMDOEMHEBKQZGJiBOJEhB2hHHpCsZNBhcAGaWcbgzJCPw0xihWGmg2gQRgc2zantjGdu7aLQmlHtwzEEqJAuTDgYGGZxI9IeKA2mQMMKkhMYGGKA0J8hBJjLdIEp3pnBhMGVwYDBEghdGAwZjID8GAYPovOgAlAlKD/mAXMoKGfqMPgAc1EyzvyVB8xnIHUlo2l4NARGQ2AAQwBb/QRyDqiOAgAAAP//AwBQSwMEFAAGAAgAAAAhAFyrtO0iAgAAFQUAABAACAFkb2NQcm9wcy9hcHAueG1sIKIEASigAAEAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAArFTLbtswELwX6D+wuuQUS04DozBoBX41LuA4hiWnx2BNrWwiFCmQlGH3j/od/bFSFiLLjdJD0dvuzmo4HO2S3h0yQfaoDVdy4HU7gUdQMpVwuR146/jr9RePGAsyAaEkDrwjGu8u/PiBLrXKUVuOhjgKaQbeztq87/uG7TAD03GwdEiqdAbWpXrrqzTlDCeKFRlK698EQc/Hg0WZYHKd14Rexdjf238lTRQr9Zmn+Jg7wSEd5rngDKy7ZfjAmVZGpZZMDwwF9ZsgdeoiZIXm9hgG1G+mNGIgcOyIwxSEQeqfC3SGUJq2BK5NSPe2v0dmlSaG/3C23XpkAwZLOQNvD5qDtE5W2VYlp1jkxurwu9IvZodoDfVdQ1U8hc3eZsxvw96pwQV/bay4FpBhQlYgt/gfjig1Vnd1Z1+6EHMr0DymS9C2xZTuTdOVk7bKk0rmaLgio+li8m1xT6LxbDpZz6dNR2pv4sfFYnjfjo1VkQss9MVFz19q5EJwQ4wqkl8/W9lXyCAncdQKzpXcFiU9SZCUY2UuLa1Peo6jbjsDbFC0Q1dtDlx9Wmou7XPl7XuK3XHtVsHmPcjCRrA3E3caYvdj//iVDyBhi9oBdTRWWQ7y6Ep1NOfyxazzWE3A4uvOXBZptAONiVuzeqfqAp25ddHCkYzc7pTTdZnXqRnvymFOXineAuUD8FS9cmG31wk+B263GzXqn9+z8DcAAAD//wMAUEsBAi0AFAAGAAgAAAAhAM7qlf+6AQAAUAkAABMAAAAAAAAAAAAAAAAAAAAAAFtDb250ZW50X1R5cGVzXS54bWxQSwECLQAUAAYACAAAACEAtVUwI/QAAABMAgAACwAAAAAAAAAAAAAAAADzAwAAX3JlbHMvLnJlbHNQSwECLQAUAAYACAAAACEAEbnmb78EAADGDgAADwAAAAAAAAAAAAAAAAAYBwAAeGwvd29ya2Jvb2sueG1sUEsBAi0AFAAGAAgAAAAhAGcMW6UpAQAAAQYAABoAAAAAAAAAAAAAAAAABAwAAHhsL19yZWxzL3dvcmtib29rLnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhANLnPOJRBgAA9RQAABgAAAAAAAAAAAAAAAAAbQ4AAHhsL3dvcmtzaGVldHMvc2hlZXQzLnhtbFBLAQItABQABgAIAAAAIQCCZQUdNgQAAEYLAAAYAAAAAAAAAAAAAAAAAPQUAAB4bC93b3Jrc2hlZXRzL3NoZWV0NC54bWxQSwECLQAUAAYACAAAACEAPfDdseshAQAcaQ8AGAAAAAAAAAAAAAAAAABgGQAAeGwvd29ya3NoZWV0cy9zaGVldDUueG1sUEsBAi0AFAAGAAgAAAAhAGQb/Q5yBwAA2B4AABgAAAAAAAAAAAAAAAAAgTsBAHhsL3dvcmtzaGVldHMvc2hlZXQ2LnhtbFBLAQItABQABgAIAAAAIQCwEfzDYgcAAEEgAAATAAAAAAAAAAAAAAAAAClDAQB4bC90aGVtZS90aGVtZTEueG1sUEsBAi0AFAAGAAgAAAAhAMdjlejFDAAAiasAAA0AAAAAAAAAAAAAAAAAvEoBAHhsL3N0eWxlcy54bWxQSwECLQAUAAYACAAAACEAlBsORj4EAADqDAAAFAAAAAAAAAAAAAAAAACsVwEAeGwvc2hhcmVkU3RyaW5ncy54bWxQSwECLQAUAAYACAAAACEAzBg58gcIAADsYgAAGAAAAAAAAAAAAAAAAAAcXAEAeGwvZHJhd2luZ3MvZHJhd2luZzEueG1sUEsBAi0AFAAGAAgAAAAhAEFVFz1eAQAAxAUAABMAAAAAAAAAAAAAAAAAWWQBAHhsL21lZGlhL2ltYWdlMS53bWZQSwECLQAUAAYACAAAACEAy0ugMl4BAADEBQAAEwAAAAAAAAAAAAAAAADoZQEAeGwvbWVkaWEvaW1hZ2UyLndtZlBLAQItABQABgAIAAAAIQAdWBTe3wAAABwFAAATAAAAAAAAAAAAAAAAAHdnAQB4bC9tZWRpYS9pbWFnZTMud21mUEsBAi0AFAAGAAgAAAAhAKjz1IVpAgAADAcAABMAAAAAAAAAAAAAAAAAh2gBAHhsL21lZGlhL2ltYWdlNC53bWZQSwECLQAUAAYACAAAACEAcvHJAGYCAAAMBwAAEwAAAAAAAAAAAAAAAAAhawEAeGwvbWVkaWEvaW1hZ2U1LndtZlBLAQItABQABgAIAAAAIQAYqdoLZgIAAAwHAAATAAAAAAAAAAAAAAAAALhtAQB4bC9tZWRpYS9pbWFnZTYud21mUEsBAi0AFAAGAAgAAAAhAD8akvVpAgAADAcAABMAAAAAAAAAAAAAAAAAT3ABAHhsL21lZGlhL2ltYWdlNy53bWZQSwECLQAUAAYACAAAACEASO24LoYBAAD8BQAAEwAAAAAAAAAAAAAAAADpcgEAeGwvbWVkaWEvaW1hZ2U4LndtZlBLAQItABQABgAIAAAAIQAaHHF9hgEAAPwFAAATAAAAAAAAAAAAAAAAAKB0AQB4bC9tZWRpYS9pbWFnZTkud21mUEsBAi0AFAAGAAgAAAAhAG28JWvfAAAAHAUAABQAAAAAAAAAAAAAAAAAV3YBAHhsL21lZGlhL2ltYWdlMTAud21mUEsBAi0AFAAGAAgAAAAhAAmAeswkAwAAKA0AABgAAAAAAAAAAAAAAAAAaHcBAHhsL2RyYXdpbmdzL2RyYXdpbmcyLnhtbFBLAQItABQABgAIAAAAIQBOmL+EnQIAANQLAAAUAAAAAAAAAAAAAAAAAMJ6AQB4bC9tZWRpYS9pbWFnZTExLndtZlBLAQItABQABgAIAAAAIQCM6mZoHgMAAMgNAAAUAAAAAAAAAAAAAAAAAJF9AQB4bC9tZWRpYS9pbWFnZTEyLndtZlBLAQItABQABgAIAAAAIQB44r8tuQYAANAaAAAUAAAAAAAAAAAAAAAAAOGAAQB4bC9tZWRpYS9pbWFnZTEzLndtZlBLAQItABQABgAIAAAAIQBIclU09IMAAFMHBAAYAAAAAAAAAAAAAAAAAMyHAQB4bC93b3Jrc2hlZXRzL3NoZWV0MS54bWxQSwECLQAUAAYACAAAACEAMvgNcIEIAABVJQAAGAAAAAAAAAAAAAAAAAD2CwIAeGwvd29ya3NoZWV0cy9zaGVldDIueG1sUEsBAi0AFAAGAAgAAAAhADkxtZHbAAAA0AEAACMAAAAAAAAAAAAAAAAArRQCAHhsL3dvcmtzaGVldHMvX3JlbHMvc2hlZXQxLnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhABPELBPCAAAAQgEAACMAAAAAAAAAAAAAAAAAyRUCAHhsL3dvcmtzaGVldHMvX3JlbHMvc2hlZXQzLnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhADShCZLCAAAAQgEAACMAAAAAAAAAAAAAAAAAzBYCAHhsL3dvcmtzaGVldHMvX3JlbHMvc2hlZXQ0LnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhAEOWEaPCAAAAQgEAACMAAAAAAAAAAAAAAAAAzxcCAHhsL3dvcmtzaGVldHMvX3JlbHMvc2hlZXQ1LnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhAElDSNLbAAAA0AEAACMAAAAAAAAAAAAAAAAA0hgCAHhsL3dvcmtzaGVldHMvX3JlbHMvc2hlZXQ2LnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhAI3tUJP8AAAA5QUAACMAAAAAAAAAAAAAAAAA7hkCAHhsL2RyYXdpbmdzL19yZWxzL2RyYXdpbmcxLnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhAPAVxM7QAAAANQIAACMAAAAAAAAAAAAAAAAAKxsCAHhsL2RyYXdpbmdzL19yZWxzL2RyYXdpbmcyLnhtbC5yZWxzUEsBAi0AFAAGAAgAAAAhAKsf5cHiAAAAhAcAACcAAAAAAAAAAAAAAAAAPBwCAHhsL3ByaW50ZXJTZXR0aW5ncy9wcmludGVyU2V0dGluZ3M0LmJpblBLAQItABQABgAIAAAAIQAGShNG4gAAAIQHAAAnAAAAAAAAAAAAAAAAAGMdAgB4bC9wcmludGVyU2V0dGluZ3MvcHJpbnRlclNldHRpbmdzNS5iaW5QSwECLQAUAAYACAAAACEAnQdHVlIBAACjBAAAEAAAAAAAAAAAAAAAAACKHgIAeGwvY2FsY0NoYWluLnhtbFBLAQItABQABgAIAAAAIQAt/AO/sAEAADEDAAARAAAAAAAAAAAAAAAAAAogAgBkb2NQcm9wcy9jb3JlLnhtbFBLAQItABQABgAIAAAAIQCuC/2JuwEAACwVAAAnAAAAAAAAAAAAAAAAAPEiAgB4bC9wcmludGVyU2V0dGluZ3MvcHJpbnRlclNldHRpbmdzMS5iaW5QSwECLQAUAAYACAAAACEA1vFEtOIAAACEBwAAJwAAAAAAAAAAAAAAAADxJAIAeGwvcHJpbnRlclNldHRpbmdzL3ByaW50ZXJTZXR0aW5nczIuYmluUEsBAi0AFAAGAAgAAAAhAKsf5cHiAAAAhAcAACcAAAAAAAAAAAAAAAAAGCYCAHhsL3ByaW50ZXJTZXR0aW5ncy9wcmludGVyU2V0dGluZ3MzLmJpblBLAQItABQABgAIAAAAIQBcq7TtIgIAABUFAAAQAAAAAAAAAAAAAAAAAD8nAgBkb2NQcm9wcy9hcHAueG1sUEsFBgAAAAArACsA2QsAAJcqAgAAAA=="""



def _app_resource_dirs():
    """Folders checked for bundled template resources in script and EXE mode."""
    dirs = []
    try:
        if getattr(sys, "frozen", False):
            dirs.append(os.path.dirname(os.path.abspath(sys.executable)))
            bundle = getattr(sys, "_MEIPASS", None)
            if bundle:
                dirs.append(bundle)
        else:
            dirs.append(os.path.dirname(os.path.abspath(__file__)))
    except Exception:
        pass
    dirs.append(os.getcwd())
    out = []
    for d in dirs:
        if d and d not in out:
            out.append(d)
    return out


def resolve_evl_template_path(explicit_path=None):
    """Materialize the built-in EVL template embedded in this program.

    The EVL workbook is intentionally not user-selectable. This keeps OPERA and
    EVL as two controlled output templates and makes PyInstaller builds portable.
    """
    root = os.path.join(tempfile.gettempdir(), "BBS_Transformer_by_JK")
    os.makedirs(root, exist_ok=True)
    path = os.path.join(root, EVL_TEMPLATE_BASENAME)
    expected = EVL_TEMPLATE_SHA256
    valid = False
    if os.path.isfile(path):
        try:
            with open(path, "rb") as fh:
                valid = hashlib.sha256(fh.read()).hexdigest() == expected
        except Exception:
            valid = False
    if not valid:
        data = base64.b64decode(EVL_TEMPLATE_B64.encode("ascii"))
        with open(path, "wb") as fh:
            fh.write(data)
    return path


def _copy_row_style(ws, src_row, dst_row, start_col=1, end_col=18):
    """Copy cell/row formatting from one EVL template data row to another."""
    from copy import copy as _copy
    if src_row == dst_row:
        return
    ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for ci in range(start_col, end_col + 1):
        s = ws.cell(src_row, ci)
        d = ws.cell(dst_row, ci)
        if s.has_style:
            d._style = _copy(s._style)
        d.number_format = s.number_format
        d.font = _copy(s.font)
        d.fill = _copy(s.fill)
        d.border = _copy(s.border)
        d.alignment = _copy(s.alignment)
        d.protection = _copy(s.protection)


def _clear_cell_value(ws, row, col):
    """Clear a normal cell while safely ignoring merged placeholders."""
    try:
        ws.cell(row, col).value = None
    except Exception:
        pass


def populate_evl_bbs_sheet(ws, bars, hdr, sketch_map=None,
                           use_preview_sketches=False,
                           fit_sketches_to_cell=False):
    """Populate the supplied EVL BBS reference layout without redesigning it."""
    # Remove old template pictures. Source/generated sketches are added below.
    try:
        ws._images = []
    except Exception:
        pass

    # All header values come from the current batch/default data.  The embedded
    # EVL workbook is a formatting reference only; sample project/personnel or
    # revision values from that reference must never leak into a new package.
    ws["B1"] = hdr.get("project_name", "") or ""
    ws["B2"] = hdr.get("bbs_name", "") or ""
    ws["B3"] = hdr.get("bbs_no", "") or ""
    ws["B4"] = hdr.get("sd_no", "") or ""
    ws["B5"] = hdr.get("office", "") or ""
    ws["Q1"] = hdr.get("bbs_rev", "") or "00"
    ws["Q2"] = hdr.get("sd_rev", "") or "00"
    ws["Q3"] = hdr.get("object_type", "") or ""
    ws["Q4"] = hdr.get("prepared_by", "") or ""
    ws["Q5"] = hdr.get("checked_by", "") or ""

    DATA_START = 9
    template_style_row = DATA_START
    existing_max = max(ws.max_row, DATA_START)
    need_last = DATA_START + max(0, len(bars) - 1)

    # Make enough formatted data rows if a future package exceeds the reference.
    if need_last > existing_max:
        for rr in range(existing_max + 1, need_last + 1):
            _copy_row_style(ws, template_style_row, rr)

    # Clear all existing EVL reference data values while preserving formatting.
    for rr in range(DATA_START, max(existing_max, need_last) + 1):
        for cc in range(1, 47):
            _clear_cell_value(ws, rr, cc)

    try:
        from PIL import Image as _PILImage
        has_pil = True
    except Exception:
        has_pil = False

    default_h = ws.row_dimensions[template_style_row].height or 45.0
    sketch_col_width = ws.column_dimensions["Q"].width or 35.0

    for off, row_data in bars.iterrows():
        rr = DATA_START + off
        # The EVL reference workbook contains several later sample rows with
        # different legacy styles.  Reapply the clean first data-row format to
        # every output row so long schedules stay visually consistent.
        if rr != template_style_row:
            _copy_row_style(ws, template_style_row, rr)
        ws.row_dimensions[rr].height = default_h
        dims = row_data["dims"] if isinstance(row_data.get("dims"), dict) else {}

        values = {
            1: row_data.get("idx"),
            2: row_data.get("nb_steel"),
            3: row_data.get("nb_elem"),
            4: row_data.get("nb_total"),
            5: row_data.get("bar_type"),
            6: row_data.get("total_len"),
            7: row_data.get("spacing") if row_data.get("spacing") not in (None, "") else None,
            8: row_data.get("shape_code"),
            16: None,
            18: None,
        }
        for i, key in enumerate(("A", "B", "C", "D", "E", "F", "G"), start=9):
            v = dims.get(key)
            values[i] = (f"{key}={v}" if v not in (None, "") else None)

        for cc, val in values.items():
            ws.cell(rr, cc).value = val

        if has_pil and (use_preview_sketches or not sketch_map):
            buf = draw_sketch(dims, bar_type=row_data.get("bar_type"), total_len=row_data.get("total_len"))
            if buf:
                buf = _trim_preview_sketch_buffer(buf, pad_px=10)
                img = XLImage(buf)
                img = _fit_image_to_cell(
                    img, rr, 16,
                    col_width_chars=sketch_col_width,
                    row_height_points=default_h,
                    pad_px=3,
                    exact_fit=fit_sketches_to_cell,
                )
                ws.add_image(img)

    # Remove the long tail of reference data rows so the EVL workbook opens and
    # prints at the size of the actual package rather than the sample package.
    last_data = DATA_START + len(bars) - 1 if len(bars) else DATA_START
    if ws.max_row > last_data:
        ws.delete_rows(last_data + 1, ws.max_row - last_data)

    ws.freeze_panes = "A9"
    try:
        ws.print_area = f"A1:Q{last_data}"
    except Exception:
        pass


def write_evl_tonnage(ws, bars, unit_weights=None, source_tonnage=None):
    """Populate the EVL template TONNAGE sheet while keeping its layout/styles."""
    unit_weights = unit_weights or {}
    source_tonnage = source_tonnage or {}

    by_dia_unshaped = {}
    by_dia_faceted = {}
    for _, r in bars.iterrows():
        d = int(r["diameter"]) if r.get("diameter") else 0
        tl = float(r.get("total_len") or 0) / 1000.0 * int(r.get("nb_total") or 0)
        dims = r["dims"] if isinstance(r.get("dims"), dict) else {}
        target = by_dia_unshaped if len(dims) <= 1 else by_dia_faceted
        target[d] = target.get(d, 0.0) + tl

    # Controlled tonnage diameter range shared by both built-in templates.
    # Values outside this range are intentionally excluded from the output.
    data_start = 12
    dias = [8, 10, 12, 16, 20, 25, 28, 32, 40]

    # The supplied EVL template has Totaux at row 22. Rebuild only the data and
    # totals area; keep the title/header formatting above it intact.
    old_total_row = None
    for r in range(data_start, min(ws.max_row, 40) + 1):
        if str(ws.cell(r, 2).value or "").strip().lower().startswith(("totaux", "totals")):
            old_total_row = r
            break
    if old_total_row is None:
        old_total_row = data_start + len(dias) + 1

    # Ensure enough rows before totals and preserve the first detail row style.
    required_total_row = data_start + len(dias) + 1
    if required_total_row > old_total_row:
        ws.insert_rows(old_total_row, required_total_row - old_total_row)
        old_total_row = required_total_row

    from copy import copy as _copy
    for i, d in enumerate(dias):
        r = data_start + i
        if r > data_start:
            for c in range(2, 10):
                src = ws.cell(data_start, c)
                dst = ws.cell(r, c)
                if src.has_style:
                    dst._style = _copy(src._style)
                dst.number_format = src.number_format
                dst.alignment = _copy(src.alignment)
                dst.border = _copy(src.border)
                dst.font = _copy(src.font)
                dst.fill = _copy(src.fill)
        if d in source_tonnage:
            u = float(source_tonnage[d].get("unshaped", 0.0) or 0.0)
            f = float(source_tonnage[d].get("faceted", 0.0) or 0.0)
            w = source_tonnage[d].get("unit_weight")
        else:
            u = round(by_dia_unshaped.get(d, 0.0), 3)
            f = round(by_dia_faceted.get(d, 0.0), 3)
            w = unit_weights.get(d)
        if w is None:
            w = round(float(d) * float(d) * 0.006165, 3)
        ws.cell(r, 2).value = d
        ws.cell(r, 3).value = u
        ws.cell(r, 4).value = f
        ws.cell(r, 5).value = f"=C{r}+D{r}"
        ws.cell(r, 6).value = float(w)
        ws.cell(r, 7).value = f"=C{r}*F{r}"
        ws.cell(r, 8).value = f"=D{r}*F{r}"
        ws.cell(r, 9).value = f"=G{r}+H{r}"

    total_row = data_start + len(dias) + 1
    ws.cell(total_row, 2).value = "Totals:"
    for c in (3, 4, 5, 7, 8, 9):
        letter = get_column_letter(c)
        ws.cell(total_row, c).value = f"=SUM({letter}{data_start}:{letter}{data_start + len(dias) - 1})"
    ws.cell(total_row, 6).value = None

    # Clear obsolete detail rows left between the new detail range and totals.
    for r in range(data_start + len(dias), total_row):
        for c in range(2, 10):
            if r != total_row:
                ws.cell(r, c).value = None

    return total_row



def write_evl_couplers_reference_style(ws, coupler_data, start_row=24):
    """Write EVL couplers in the same compact format as the EVL reference TONNAGE.

    The embedded EVL workbook contains the approved visual reference at B24:F30:
    a merged ``Coupler`` label, a ``Diameter`` band, ``Thread Only:`` and Type
    rows.  This routine reuses those cell styles instead of placing a separate
    OPERA-style coupler panel at the right side of the sheet.
    """
    from copy import copy as _copy

    # Capture the reference styles before changing merges/content.
    ref = {}
    for r in range(start_row, start_row + 7):
        for c in range(2, 7):
            ref[(r, c)] = _copy(ws.cell(r, c)._style)

    # Clear any old coupler output in the compact EVL area and any legacy
    # right-side coupler block created by older transformer versions.  Clearing
    # values alone is not sufficient because the embedded EVL reference carries
    # borders/fills in B24:F30.  Reset the complete cell style so a no-coupler
    # package leaves a genuinely blank area.
    cleanup_first_col = 2   # B
    cleanup_last_col = 24   # X, also covers old right-side variants
    cleanup_last_row = start_row + 12
    for merged in list(ws.merged_cells.ranges):
        intersects_rows = merged.max_row >= start_row and merged.min_row <= cleanup_last_row
        intersects_cols = merged.max_col >= cleanup_first_col and merged.min_col <= cleanup_last_col
        if intersects_rows and intersects_cols:
            try:
                ws.unmerge_cells(str(merged))
            except Exception:
                pass

    from openpyxl.styles.cell_style import StyleArray
    for r in range(start_row, cleanup_last_row + 1):
        for c in range(cleanup_first_col, cleanup_last_col + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell._style = StyleArray()
            cell.comment = None
            cell.hyperlink = None

    def set_no_coupler_print_area():
        total_row = None
        for rr in range(1, start_row):
            label = str(ws.cell(rr, 2).value or "").strip().lower()
            if label.startswith(("totaux", "totals")):
                total_row = rr
        if total_row:
            try:
                ws.print_area = f"B4:I{total_row}"
            except Exception:
                pass

    if not coupler_data:
        set_no_coupler_print_area()
        return

    diameters = list(coupler_data.get("diameters") or [])
    threaded = list(coupler_data.get("threaded_counts") or [])
    type_rows = list(coupler_data.get("type_rows") or [])

    active = []
    for i, d in enumerate(diameters):
        if d not in (None, ""):
            active.append((i, d))
    if not active:
        set_no_coupler_print_area()
        return

    # The reference uses two diameter slots (D:E) plus a total column (F).
    # Keep at least those two slots, while allowing wider current packages.
    n_slots = max(2, len(active))
    dia_first = 4  # D
    dia_last = dia_first + n_slots - 1
    total_col = dia_last + 1

    def set_style(r, c, src_r, src_c):
        ws.cell(r, c)._style = _copy(ref[(src_r, src_c)])

    # Left two-column title block: B24:C25.
    for r in (start_row, start_row + 1):
        set_style(r, 2, r, 2)
        set_style(r, 3, r, 3)
    ws.merge_cells(start_row=start_row, start_column=2, end_row=start_row + 1, end_column=3)
    ws.cell(start_row, 2).value = "Coupler"

    # Diameter band and values.
    for c in range(dia_first, dia_last + 1):
        set_style(start_row, c, start_row, 4 if c == dia_first else 5)
        set_style(start_row + 1, c, start_row + 1, 4)
    if dia_last > dia_first:
        ws.merge_cells(start_row=start_row, start_column=dia_first, end_row=start_row, end_column=dia_last)
    ws.cell(start_row, dia_first).value = "Diameter"
    for pos in range(n_slots):
        value = active[pos][1] if pos < len(active) else None
        ws.cell(start_row + 1, dia_first + pos).value = value

    # Total-column styles follow the reference F column.
    for rr in range(start_row, start_row + 7):
        src_rr = min(max(rr, start_row), start_row + 6)
        set_style(rr, total_col, src_rr, 6)

    # Thread-only row.
    thread_row = start_row + 2
    set_style(thread_row, 2, 26, 2)
    set_style(thread_row, 3, 26, 3)
    ws.cell(thread_row, 2).value = "Thread Only:"
    for pos in range(n_slots):
        c = dia_first + pos
        set_style(thread_row, c, 26, 4)
        if pos < len(active):
            src_idx = active[pos][0]
            value = threaded[src_idx] if src_idx < len(threaded) else None
            ws.cell(thread_row, c).value = 0 if value in (None, "") else value
        else:
            ws.cell(thread_row, c).value = None
    # Match the reference: the thread-only row has no displayed total.
    ws.cell(thread_row, total_col).value = None

    # Reference provides four Type rows (C1/C2/C3/blank).  Keep all source rows,
    # with at least four so the compact table retains the familiar EVL shape.
    n_types = max(4, len(type_rows))
    first_type_row = start_row + 3
    for j in range(n_types):
        rr = first_type_row + j
        is_last = (j == n_types - 1)
        if j == 0:
            style_row = 27
        elif is_last:
            style_row = 30
        else:
            style_row = 28
        set_style(rr, 2, style_row, 2)
        set_style(rr, 3, style_row, 3)
        ws.cell(rr, 2).value = "Type"
        item = type_rows[j] if j < len(type_rows) else {"code": None, "counts": []}
        ws.cell(rr, 3).value = item.get("code")
        counts = list(item.get("counts") or [])
        for pos in range(n_slots):
            c = dia_first + pos
            set_style(rr, c, style_row, 4)
            if pos < len(active):
                src_idx = active[pos][0]
                value = counts[src_idx] if src_idx < len(counts) else None
                ws.cell(rr, c).value = 0 if value in (None, "") else value
            else:
                ws.cell(rr, c).value = None
        set_style(rr, total_col, style_row, 6)
        first_l = get_column_letter(dia_first)
        last_l = get_column_letter(dia_last)
        ws.cell(rr, total_col).value = f"=SUM({first_l}{rr}:{last_l}{rr})"

    # Preserve the compact print area used by the EVL reference and ensure the
    # output does not include the legacy right-side coupler panel.
    try:
        ws.print_area = f"B4:{get_column_letter(max(9, total_col))}{first_type_row + n_types - 1}"
    except Exception:
        pass


def build_evl_workbook(template_path, bars, hdr, unit_weights, coupler_data,
                       source_tonnage=None, sketch_map=None, use_preview_sketches=False,
                       fit_sketches_to_cell=False):
    """Load and populate the built-in EVL reference workbook."""
    from openpyxl import load_workbook as _lwb
    wb = _lwb(template_path, data_only=False)
    required = {"BAR BENDING SCHEDULE", "TONNAGE"}
    missing = required.difference(wb.sheetnames)
    if missing:
        raise ValueError("EVL template is missing required sheet(s): " + ", ".join(sorted(missing)))

    # The transformer output intentionally keeps only the two established output
    # sheets. Couplers, when present, are translated into the TONNAGE block.
    for name in list(wb.sheetnames):
        if name not in required:
            del wb[name]

    ws_bbs = wb["BAR BENDING SCHEDULE"]
    ws_ton = wb["TONNAGE"]
    populate_evl_bbs_sheet(
        ws_bbs, bars, hdr,
        sketch_map=sketch_map,
        use_preview_sketches=use_preview_sketches,
        fit_sketches_to_cell=fit_sketches_to_cell,
    )
    write_evl_tonnage(ws_ton, bars, unit_weights=unit_weights, source_tonnage=source_tonnage)

    # EVL keeps the compact coupler table beneath WEIGHT OF STEEL, matching the
    # supplied EVL reference workbook.  OPERA continues to use its own format.
    write_evl_couplers_reference_style(ws_ton, coupler_data, start_row=24)

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    return wb

# ── convert ──────────────────────────────────────────────────────────────────
def convert(src, dst, hdr, progress_cb=None, use_preview_sketches_for_excel=False,
            fit_sketches_to_cell=False, output_template="OPERA", evl_template_path=None):
    def pct(p, m=""):
        if progress_cb:
            progress_cb(p, m)

    template_name = str(output_template or "OPERA").strip().upper()
    if template_name not in OUTPUT_TEMPLATES:
        raise ValueError(f"Unknown output template: {output_template}")

    pct(5, "Reading source...")
    bars = parse_nomenclature(src)
    pct(18, f"Parsed {len(bars)} bars")
    pct(22, "Reading exact unit weights...")
    unit_weights = parse_unit_weights(src)
    pct(24, "Reading source tonnage...")
    source_tonnage = parse_source_tonnage(src)
    pct(25, "Reading couplers...")
    coupler_data = parse_couplers(src)
    pct(28, "Extracting sketches...")
    sketch_map = extract_source_sketches(src)

    if use_preview_sketches_for_excel:
        mode = "exact full-cell" if fit_sketches_to_cell else "centered aspect-ratio"
        pct(43, f"Using generated preview sketches ({mode})...")
    elif sketch_map:
        pct(43, f"Found {len(sketch_map)} source sketches...")
    else:
        pct(43, "No source sketches found - using generated sketches...")

    if template_name == "EVL":
        resolved = resolve_evl_template_path()
        if not resolved:
            raise FileNotFoundError("Built-in EVL template could not be materialized.")
        pct(48, "Loading EVL template...")
        wb = build_evl_workbook(
            resolved, bars, hdr, unit_weights, coupler_data,
            source_tonnage=source_tonnage,
            sketch_map=None if use_preview_sketches_for_excel else sketch_map,
            use_preview_sketches=use_preview_sketches_for_excel,
            fit_sketches_to_cell=fit_sketches_to_cell,
        )
    else:
        wb = Workbook()
        ws_bbs = wb.active
        ws_bbs.title = "BAR BENDING SCHEDULE"
        ws_bbs.sheet_properties.tabColor = "92D050"
        pct(50, "Writing BBS sheet...")
        write_bbs(
            ws_bbs, bars, hdr,
            sketch_map=None if use_preview_sketches_for_excel else sketch_map,
            use_preview_sketches=use_preview_sketches_for_excel,
            fit_sketches_to_cell=fit_sketches_to_cell,
        )
        pct(65, "Writing Tonnage sheet...")
        ws_ton = wb.create_sheet("TONNAGE")
        write_tonnage(ws_ton, bars, unit_weights=unit_weights)
        if coupler_data:
            pct(70, "Writing couplers block...")
            write_couplers_on_tonnage(ws_ton, coupler_data)
        wb.calculation.calcMode = "auto"
        wb.calculation.fullCalcOnLoad = True

    pct(85, "Saving...")
    wb.save(dst)
    if sketch_map and not use_preview_sketches_for_excel:
        pct(90, "Injecting source sketches...")
        if template_name == "EVL":
            inject_wmf_sketches(
                dst, bars, sketch_map, fit_sketches_to_cell=fit_sketches_to_cell,
                col_width_chars=28.0, row_height_points=30.0,
            )
        else:
            inject_wmf_sketches(
                dst, bars, sketch_map, fit_sketches_to_cell=fit_sketches_to_cell,
                col_width_chars=BBS_COL_WIDTHS.get("Q", 42.0), row_height_points=50.0,
            )
    pct(96, "Caching tonnage formula values...")
    cache_tonnage_formula_values(dst)
    pct(100, f"Done ({template_name})!")


# ── batch convert ────────────────────────────────────────────────────────────
def batch_convert(jobs, hdr_defaults=None, progress_cb=None, log_cb=None, use_preview_sketches_for_excel=False, fit_sketches_to_cell=False, output_template="OPERA", evl_template_path=None):
    """
    Convert multiple files.

    Parameters
    ----------
    jobs : list of dict
        Each dict must have:
          'src'  – source .xls/.xlsx path
          'dst'  – output .xlsx path  (auto-derived if absent/empty)
        Optionally:
          'hdr'  – per-file header overrides (merged with hdr_defaults)
    hdr_defaults : dict, optional
        Header values applied to every job unless overridden per-job.
    progress_cb : callable(job_index, n_jobs, file_pct, message), optional
        Called frequently with overall + per-file progress info.
    log_cb : callable(message), optional
        Called with one-line status strings (success / skip / error per file).
    use_preview_sketches_for_excel : bool, optional
        If True, generated preview sketches are written into Excel instead of source WMF sketches.
    fit_sketches_to_cell : bool, optional
        If True, sketches are stretched to exactly fill the SKETCH cell.

    Returns
    -------
    results : list of dict  {'src', 'dst', 'ok': bool, 'error': str|None}
    """
    hdr_defaults = hdr_defaults or {}
    results = []
    n = len(jobs)

    for i, job in enumerate(jobs):
        src = job.get("src", "").strip()
        dst = job.get("dst", "").strip()
        if not dst:
            base = os.path.splitext(src)[0]
            dst = base + "_BBS.xlsx"
        hdr = {**hdr_defaults, **job.get("hdr", {})}
        job_use_preview = job.get("use_preview_sketches_for_excel", use_preview_sketches_for_excel)
        job_fit_to_cell = job.get("fit_sketches_to_cell", fit_sketches_to_cell)
        job_template = job.get("output_template", output_template)
        job_evl_template = job.get("evl_template_path", evl_template_path)

        if not os.path.isfile(src):
            msg = f"[{i+1}/{n}] SKIP (not found): {src}"
            if log_cb: log_cb(msg)
            results.append({"src": src, "dst": dst, "ok": False, "error": "File not found"})
            continue

        if log_cb: log_cb(f"[{i+1}/{n}] Converting: {os.path.basename(src)} …")

        def _pct(p, m, _i=i):
            if progress_cb:
                progress_cb(_i, n, p, m)

        try:
            convert(src, dst, hdr, progress_cb=_pct,
                    use_preview_sketches_for_excel=job_use_preview,
                    fit_sketches_to_cell=job_fit_to_cell,
                    output_template=job_template,
                    evl_template_path=job_evl_template)
            msg = f"[{i+1}/{n}] ✔  {os.path.basename(src)}  →  {os.path.basename(dst)}"
            if log_cb: log_cb(msg)
            results.append({"src": src, "dst": dst, "ok": True, "error": None})
        except Exception as e:
            msg = f"[{i+1}/{n}] ✘  {os.path.basename(src)}: {e}"
            if log_cb: log_cb(msg)
            results.append({"src": src, "dst": dst, "ok": False, "error": str(e)})

    if log_cb:
        n_ok  = sum(r["ok"] for r in results)
        n_err = n - n_ok
        log_cb(f"\nBatch complete — {n_ok} succeeded, {n_err} failed.")
    return results


# ── GUI ──────────────────────────────────────────────────────────────────────
def launch_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox
    import json, math, ctypes

    def get_config_path():
        """Return a persistent config path that also works after PyInstaller EXE build.

        In a bundled EXE, __file__ can point to a temporary extraction folder, so
        saving beside __file__ may disappear after closing the app. Store user
        settings in AppData instead, and fall back to the script folder only if
        AppData is not available.
        """
        app_name = "BBS Transformer"
        file_name = "bbs_transformer_config.json"

        if sys.platform == "win32":
            base = (os.environ.get("APPDATA") or
                    os.environ.get("LOCALAPPDATA") or
                    os.path.expanduser("~"))
            config_dir = os.path.join(base, app_name)
        else:
            config_dir = os.path.join(os.path.expanduser("~"), ".config", "bbs_transformer")

        try:
            os.makedirs(config_dir, exist_ok=True)
            return os.path.join(config_dir, file_name)
        except Exception:
            return os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), file_name)

    CONFIG_PATH = get_config_path()

    def migrate_old_config_if_needed():
        """Move old beside-script/temporary config into the persistent path once."""
        if os.path.exists(CONFIG_PATH):
            return
        old_locations = []
        try:
            old_locations.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), "bbs_transformer_config.json"))
        except Exception:
            pass
        try:
            old_locations.append(os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "bbs_transformer_config.json"))
        except Exception:
            pass

        for old_path in old_locations:
            try:
                if old_path and old_path != CONFIG_PATH and os.path.exists(old_path):
                    with open(old_path, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    os.makedirs(os.path.dirname(CONFIG_PATH), exist_ok=True)
                    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                        json.dump(data, f, indent=2)
                    return
            except Exception:
                pass

    migrate_old_config_if_needed()

    def load_config():
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def save_config(data):
        try:
            os.makedirs(os.path.dirname(CONFIG_PATH), exist_ok=True)
            with open(CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
        except Exception as e:
            try:
                messagebox.showwarning("Settings not saved", f"Could not save settings:\n{e}\n\nPath:\n{CONFIG_PATH}")
            except Exception:
                pass

    # ── Windows 11 Mica glass + rounded corners ────────────────────────────
    def set_win11_glass(win):
        """Best-effort Win11 Mica/Acrylic backdrop + rounded corners. No-op elsewhere."""
        try:
            if sys.platform != "win32": return
            win.update_idletasks()
            hwnd = ctypes.windll.user32.GetParent(win.winfo_id()) or win.winfo_id()
            dwm = ctypes.windll.dwmapi

            # DWMWA_WINDOW_CORNER_PREFERENCE = 33, DWMWCP_ROUND = 2
            dwm.DwmSetWindowAttribute(hwnd, 33, ctypes.byref(ctypes.c_int(2)), 4)

            # DWMWA_SYSTEMBACKDROP_TYPE = 38. 3 = Acrylic, 2 = Mica.
            # Acrylic gives the closest "glass" feel; if unavailable Windows
            # simply ignores it, and the Tk light-glass palette remains.
            backdrop = ctypes.c_int(3)
            if dwm.DwmSetWindowAttribute(hwnd, 38, ctypes.byref(backdrop), 4) != 0:
                backdrop = ctypes.c_int(2)
                dwm.DwmSetWindowAttribute(hwnd, 38, ctypes.byref(backdrop), 4)

            # DWMWA_USE_IMMERSIVE_DARK_MODE = 20; match the dark-blue UI.
            dwm.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(ctypes.c_int(1)), 4)
        except Exception:
            pass

    # ── RoundedCard / RoundedButton ──────────────────────────────────────────
    class RoundedCard(tk.Frame):
        """Clean Win11-style rounded card.

        The outer frame uses the parent's background.  A rounded shape is drawn
        behind an inset inner frame.  Children go into .inner, which prevents
        the jagged/saw-tooth edges that happen when labels are placed directly
        on a transparent-looking rounded frame.
        """
        def __init__(self, parent, fill, outline, radius=18, pad=8, **kw):
            kw.pop("bg", None)
            try:
                parent_bg = parent.cget("bg")
            except Exception:
                parent_bg = C.get("bg", fill) if "C" in globals() else fill
            super().__init__(parent, bg=parent_bg, **kw)
            self._fill = fill
            self._outline = outline
            self._radius = radius
            self._pad = pad
            self._parent_bg = parent_bg
            # Keep the rectangular inner Frame slightly away from the edge so
            # the canvas-painted rounded corner remains visible instead of
            # looking like a square tab.
            self._inner_inset = max(6, min(10, radius // 3))

            self._cv = tk.Canvas(self, bg=parent_bg, highlightthickness=0, bd=0)
            self._cv.place(x=0, y=0, relwidth=1, relheight=1)

            self.inner = tk.Frame(self, bg=fill, padx=pad, pady=pad)
            self.inner.pack(fill="both", expand=True,
                            padx=self._inner_inset, pady=self._inner_inset)
            self.bind("<Configure>", self._redraw)

        def _rrect(self, x1, y1, x2, y2, r, **kw):
            r = max(4, min(r, int((x2-x1)/2), int((y2-y1)/2)))
            pts = [x1+r,y1, x2-r,y1, x2,y1, x2,y1+r,
                   x2,y2-r, x2,y2, x2-r,y2, x1+r,y2,
                   x1,y2, x1,y2-r, x1,y1+r, x1,y1]
            self._cv.create_polygon(pts, smooth=True, splinesteps=24, tags="bg", **kw)

        def _redraw(self, e=None):
            w = max(4, self.winfo_width() if e is None else e.width)
            h = max(4, self.winfo_height() if e is None else e.height)
            self._cv.config(width=w, height=h, bg=self._parent_bg)
            self._cv.delete("bg")
            self._rrect(1, 1, w-2, h-2, self._radius,
                        fill=self._fill, outline=self._outline, width=1)
            self._cv.tag_lower("bg")

        def set_colors(self, fill=None, outline=None):
            if fill is not None:
                self._fill = fill
                self.inner.configure(bg=fill)
            if outline is not None:
                self._outline = outline
            self._redraw()

    class RoundedButton(tk.Canvas):
        """Canvas button so main controls can have Win11-style rounded edges."""
        def __init__(self, parent, text, command=None, fill=None, hover=None, fg=None,
                     radius=12, padx=14, pady=7, font=("Segoe UI", 9, "bold"), **kw):
            self._bg = kw.pop("bg", None)
            if self._bg is None:
                try: self._bg = parent.cget("bg")
                except Exception: self._bg = "#000000"
            super().__init__(parent, bg=self._bg, highlightthickness=0, bd=0, **kw)
            self.text = text; self.command = command
            self.fill = fill or C["button"]; self.hover = hover or C["button_hover"]
            self.fg = fg or C["text"]; self.radius = radius
            self.padx = padx; self.pady = pady; self.font = font
            self.state = "normal"
            self._is_hover = False
            self.bind("<Configure>", lambda e: self._draw())
            self.bind("<Enter>", lambda e: self._set_hover(True))
            self.bind("<Leave>", lambda e: self._set_hover(False))
            self.bind("<Button-1>", self._click)
            self.after_idle(self._autosize)

        def _autosize(self):
            tmp = self.create_text(0, 0, text=self.text, font=self.font, anchor="nw")
            bb = self.bbox(tmp) or (0, 0, 80, 22)
            self.delete(tmp)
            # Call the real Tk Canvas configure here. Using self.config would
            # call this class override again and recurse forever on Python 3.13.
            tk.Canvas.configure(self, width=(bb[2]-bb[0]) + self.padx*2,
                                height=(bb[3]-bb[1]) + self.pady*2)
            self._draw()

        def _rrect(self, x1, y1, x2, y2, r, **kw):
            pts = [x1+r,y1, x2-r,y1, x2,y1, x2,y1+r, x2,y2-r, x2,y2,
                   x2-r,y2, x1+r,y2, x1,y2, x1,y2-r, x1,y1+r, x1,y1]
            self.create_polygon(pts, smooth=True, **kw)

        def _draw(self):
            self.delete("all")
            w, h = max(4, self.winfo_width()), max(4, self.winfo_height())
            col = self.hover if self._is_hover and self.state != "disabled" else self.fill
            if self.state == "disabled": col = C["card3"]
            self._rrect(1, 1, w-2, h-2, min(self.radius, h//2),
                        fill=col, outline=C["stroke_soft"], width=1)
            self.create_text(w//2, h//2, text=self.text, fill=(C["muted"] if self.state=="disabled" else self.fg),
                             font=self.font, anchor="center")

        def _set_hover(self, value):
            self._is_hover = value; self._draw()

        def _click(self, e):
            if self.state != "disabled" and self.command:
                self.command()

        def configure(self, cnf=None, **kw):
            if cnf is None:
                cnf = {}
            elif isinstance(cnf, str):
                # Preserve normal Tkinter behavior for widget.cget/configure("option") calls.
                return tk.Canvas.configure(self, cnf)
            else:
                cnf = dict(cnf)

            for source in (cnf, kw):
                if "text" in source: self.text = source.pop("text")
                if "command" in source: self.command = source.pop("command")
                if "state" in source: self.state = source.pop("state")

            result = tk.Canvas.configure(self, cnf, **kw)
            if cnf or kw:
                self._autosize()
            else:
                self._draw()
            return result
        config = configure

    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES
        root = TkinterDnD.Tk(); HAS_DND = True
    except:
        root = tk.Tk(); HAS_DND = False

    cfg = load_config()

    # ── Windows 11 dark-blue glass / Mica palette ───────────────────────────
    # Tkinter cannot do true per-widget acrylic blur, so the theme uses a
    # dark translucent-glass palette plus native Win11 Mica/rounded corners
    # through DWM when available.
    C = {
        "bg":           "#0f1724",
        "sidebar":      "#0b1220",
        "card":         "#172235",
        "card2":        "#1b2a42",
        "card3":        "#132033",
        "stroke":       "#3b587a",
        "stroke_soft":  "#26364e",
        "text":         "#f6f8fb",
        "subtext":      "#d7e1ef",
        "muted":        "#a9bbd1",
        "accent":       "#60cdff",
        "green":        "#6cff6c",
        "warn":         "#ffd84d",
        "error":        "#ff7a7a",
        "field_bg":     "#101c2f",
        "field_fg":     "#f6f8fb",
        "field_border": "#3c526f",
        "button":       "#233a59",
        "button_hover": "#2f4e78",
        "sb_bg":        "#0b1220",
        "sb_thumb":     "#4f78a8",
    }

    # T() / ACC() shims — keep all original sidebar plumbing unchanged
    def T():
        return {"bg": C["bg"], "bg2": C["sidebar"], "bg3": C["button"],
                "fg": C["text"], "fg2": C["muted"], "sep": C["stroke_soft"]}
    def ACC(): return C["accent"]

    def card(parent, fill=None, outline=None, radius=16, pad=14, **kw):
        return RoundedCard(parent, fill=fill or C["card"],
                           outline=outline or C["stroke_soft"],
                           radius=radius, pad=pad, **kw)

    # diameter color map
    DIA_COLORS = {10:"#64b5f6",12:"#4fc3f7",16:"#81c784",20:"#e57373",
                  25:"#ffb74d",32:"#ce93d8",40:"#f06292"}

    def dia_color(d):
        try: return DIA_COLORS.get(int(d), ACC())
        except: return ACC()

    # weight/m lookup
    WPM = {6:0.222,8:0.395,10:0.617,12:0.888,16:1.578,20:2.466,25:3.854,28:4.834,32:6.313,40:9.865}
    def bar_weight(dia, total_len_mm, qty):
        try: return WPM.get(int(dia),0) * total_len_mm/1000 * qty
        except: return 0.0

    root.title("BBS Transformer by JK - v54")
    root.minsize(1100, 680)
    root.configure(bg=C["bg"])
    root.after(120, lambda: set_win11_glass(root))

    # ── app icon & logo ──
    _logo_photo = None  # keep reference alive
    try:
        from PIL import Image, ImageTk
        _logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo.png")
        if os.path.exists(_logo_path):
            _logo_img = Image.open(_logo_path).convert("RGBA")
            # Window icon (32x32)
            _icon = _logo_img.copy(); _icon.thumbnail((32,32), Image.LANCZOS)
            _icon_photo = ImageTk.PhotoImage(_icon)
            root.iconphoto(True, _icon_photo)
    except Exception:
        pass
    root.columnconfigure(0, weight=0, minsize=430)
    root.columnconfigure(1, weight=1)
    root.rowconfigure(0, weight=1)

    style = ttk.Style(root); style.theme_use("clam")

    def apply_theme():
        root.configure(bg=C["bg"])
        style.configure("TLabel",         background=C["bg"],      foreground=C["text"],   font=("Segoe UI",9))
        style.configure("TFrame",         background=C["bg"])
        style.configure("TSeparator",     background=C["stroke_soft"])
        style.configure("TLabelframe",    background=C["bg"],      foreground=C["accent"])
        style.configure("TLabelframe.Label", background=C["bg"],   foreground=C["accent"], font=("Segoe UI",9,"bold"))
        style.configure("TButton",        background=C["button"],  foreground=C["text"],   font=("Segoe UI",9,"bold"),
                        padding=(10,5),   borderwidth=1,            relief="flat",
                        bordercolor=C["stroke_soft"], lightcolor=C["button"], darkcolor=C["button"])
        style.map("TButton",              background=[("active",C["button_hover"]),("pressed","#3b5f91"),("disabled",C["card3"])],
                                          foreground=[("disabled",C["muted"])])
        style.configure("Accent.TButton", background=C["green"],   foreground="#071307",
                        font=("Segoe UI",9,"bold"), padding=(8,4), relief="flat",
                        bordercolor=C["green"], lightcolor=C["green"], darkcolor=C["green"])
        style.map("Accent.TButton",       background=[("active","#55ee55"),("pressed","#43d943"),("disabled",C["stroke"])])
        style.configure("TProgressbar",   troughcolor=C["card3"],  background=C["accent"],
                        bordercolor=C["stroke"], lightcolor=C["accent"], darkcolor=C["accent"], thickness=10)
        style.configure("TCombobox",      fieldbackground=C["field_bg"], background=C["field_bg"],
                        foreground=C["field_fg"], arrowcolor=C["accent"],
                        bordercolor=C["field_border"], selectbackground=C["button"],
                        selectforeground=C["text"], padding=4,
                        lightcolor=C["field_bg"], darkcolor=C["field_bg"])
        style.map("TCombobox",            fieldbackground=[("readonly",C["field_bg"])],
                                          foreground=[("readonly",C["field_fg"])],
                                          background=[("readonly",C["field_bg"])])
        try: root.update_idletasks()
        except: pass

    apply_theme()

    # ══════════════════════════════════════════════════════════════════════
    # LEFT SIDEBAR  (scrollable, minimal custom scrollbar)
    # ══════════════════════════════════════════════════════════════════════
    _sb_shell = tk.Frame(root, bg=C["sidebar"])
    _sb_shell.grid(row=0, column=0, sticky="nsew")
    _sb_shell.columnconfigure(0, weight=1)
    _sb_shell.rowconfigure(0, weight=1)

    _sb_canvas = tk.Canvas(_sb_shell, bg=C["sidebar"], highlightthickness=0, bd=0, width=430)
    _sb_canvas.grid(row=0, column=0, sticky="nsew")

    # Minimal custom scrollbar — 6 px wide, rounded thumb, no arrows
    _SB_W = 6
    _sb_bar = tk.Canvas(_sb_shell, width=_SB_W, bg=C["sidebar"],
                        highlightthickness=0, bd=0)
    _sb_bar.grid(row=0, column=1, sticky="ns")
    _sb_thumb_id = None

    def _sb_draw_thumb():
        nonlocal _sb_thumb_id
        _sb_bar.delete("all")
        try:
            lo, hi = _sb_canvas.yview()
        except Exception:
            return
        if hi - lo >= 1.0:          # nothing to scroll — hide thumb
            return
        h = _sb_bar.winfo_height() or 1
        ty = int(lo * h)
        th = max(24, int((hi - lo) * h))
        r  = _SB_W // 2
        col = C["sb_thumb"]
        # rounded rectangle via oval+rect
        _sb_bar.create_oval(0, ty,      _SB_W, ty + _SB_W,      fill=col, outline="")
        _sb_bar.create_oval(0, ty+th-_SB_W, _SB_W, ty+th, fill=col, outline="")
        _sb_bar.create_rectangle(0, ty+r, _SB_W, ty+th-r, fill=col, outline="")
        _sb_thumb_id = (ty, th)

    def _sb_set(lo, hi):
        _sb_canvas.yview_moveto(lo)
        _sb_bar.after_idle(_sb_draw_thumb)

    _sb_canvas.configure(yscrollcommand=_sb_set)
    _sb_bar.bind("<Configure>", lambda e: _sb_draw_thumb())

    # Drag the thumb
    _sb_drag = {}
    def _sb_bar_press(e):
        _sb_drag["y"] = e.y
        _sb_drag["lo"] = _sb_canvas.yview()[0]
    def _sb_bar_drag(e):
        h = _sb_bar.winfo_height() or 1
        delta = (e.y - _sb_drag["y"]) / h
        _sb_canvas.yview_moveto(_sb_drag["lo"] + delta)
        _sb_draw_thumb()
    _sb_bar.bind("<ButtonPress-1>",  _sb_bar_press)
    _sb_bar.bind("<B1-Motion>",      _sb_bar_drag)

    # Inner frame — all sidebar content lives here
    sidebar = tk.Frame(_sb_canvas, bg=C["sidebar"], padx=12, pady=14)
    _sb_win = _sb_canvas.create_window((0, 0), window=sidebar, anchor="nw")

    def _sb_on_configure(e):
        _sb_canvas.configure(scrollregion=_sb_canvas.bbox("all"))
        _sb_draw_thumb()
    def _sb_on_canvas_resize(e):
        _sb_canvas.itemconfig(_sb_win, width=e.width)
        _sb_draw_thumb()
    sidebar.bind("<Configure>", _sb_on_configure)
    _sb_canvas.bind("<Configure>", _sb_on_canvas_resize)

    def _sb_mousewheel(e):
        if e.num == 4 or (hasattr(e, 'delta') and e.delta > 0):
            _sb_canvas.yview_scroll(-1, "units")
        elif e.num == 5 or (hasattr(e, 'delta') and e.delta < 0):
            _sb_canvas.yview_scroll(1, "units")
        _sb_draw_thumb()
    for _w in (_sb_canvas, _sb_bar, sidebar):
        _w.bind("<MouseWheel>", _sb_mousewheel)
        _w.bind("<Button-4>",   _sb_mousewheel)
        _w.bind("<Button-5>",   _sb_mousewheel)

    sidebar.columnconfigure(0, weight=1)
    sr = 0  # sidebar row counter

    # Title row
    title_fr = tk.Frame(sidebar, bg=C["sidebar"])
    title_fr.grid(row=sr, column=0, sticky="ew"); sr+=1

    # Logo thumbnail in sidebar
    try:
        from PIL import Image, ImageTk
        _logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo.png")
        if os.path.exists(_logo_path):
            _thumb = Image.open(_logo_path).convert("RGBA")
            _thumb.thumbnail((48, 30), Image.LANCZOS)
            # Composite onto dark bg
            _bg = Image.new("RGBA", _thumb.size, (
                int(C["sidebar"][1:3],16),
                int(C["sidebar"][3:5],16),
                int(C["sidebar"][5:7],16), 255))
            _bg.paste(_thumb, mask=_thumb)
            _logo_photo = ImageTk.PhotoImage(_bg)
            tk.Label(title_fr, image=_logo_photo, bg=C["sidebar"], bd=0).pack(side="left", padx=(0,6))
            title_fr._logo_photo = _logo_photo  # keep reference
    except Exception:
        pass

    tk.Label(title_fr, text="BBS Transformer by JK", bg=C["sidebar"], fg=C["accent"],
             font=("Segoe UI",13,"bold")).pack(side="left")


    tk.Label(sidebar, text="Batch Armabeton → Bar Bending Schedule",
             bg=C["sidebar"], fg=C["muted"], font=("Segoe UI",8)).grid(
             row=sr, column=0, sticky="w", pady=(0,10)); sr+=1

    ttk.Separator(sidebar).grid(row=sr, column=0, sticky="ew", pady=(0,10)); sr+=1

    # ── batch-first application state ──
    # Single-file conversion controls were removed from the GUI. The application
    # is now organized around the batch queue; selecting a queued file drives the
    # preview on the right.
    preview_excel_var = tk.BooleanVar(value=bool(cfg.get("excel_preview_sketches", False)))
    fit_sketches_to_cell_var = tk.BooleanVar(value=bool(cfg.get("fit_sketches_to_cell", False)))
    output_template_var = tk.StringVar(value=str(cfg.get("output_template", "OPERA") or "OPERA").upper())

    # ── built-in output template selector ──
    template_card = RoundedCard(sidebar, fill=C["card"], outline=C["stroke_soft"], radius=16, pad=10)
    template_card.grid(row=sr, column=0, sticky="ew", pady=(0,8)); sr += 1
    template_card.inner.columnconfigure(0, weight=1)
    template_card.inner.columnconfigure(1, weight=1)
    tk.Label(template_card.inner, text="Output Template", bg=C["card"], fg=C["text"],
             font=("Segoe UI",9,"bold"), anchor="w").grid(row=0, column=0, columnspan=2, sticky="ew")
    tk.Label(template_card.inner,
             text="Choose one controlled built-in template. No external template file is required.",
             bg=C["card"], fg=C["muted"], font=("Segoe UI",7),
             anchor="w", justify="left", wraplength=360).grid(row=1, column=0, columnspan=2, sticky="ew", pady=(2,7))
    for col, name in enumerate(OUTPUT_TEMPLATES):
        rb = tk.Radiobutton(template_card.inner, text=name, value=name, variable=output_template_var,
                            indicatoron=False, bg=C["button"], fg=C["text"],
                            selectcolor=C["button_hover"], activebackground=C["button_hover"],
                            activeforeground=C["text"], font=("Segoe UI",9,"bold"),
                            relief="flat", bd=0, padx=12, pady=6)
        rb.grid(row=2, column=col, sticky="ew", padx=(0,4) if col == 0 else (4,0))
    template_status_var = tk.StringVar()
    def refresh_template_ui(*_):
        current = output_template_var.get().upper()
        if current == "EVL":
            template_status_var.set("EVL - built-in Exclusive Viewing Lounge template")
        else:
            template_status_var.set("OPERA - built-in Royal Diriyah Opera House template")
    tk.Label(template_card.inner, textvariable=template_status_var, bg=C["card"], fg=C["accent"],
             font=("Segoe UI",7), anchor="w").grid(row=3, column=0, columnspan=2, sticky="ew", pady=(6,0))
    output_template_var.trace_add("write", refresh_template_ui)
    refresh_template_ui()

    # ── Excel sketch source toggle ──
    sketch_opt = RoundedCard(sidebar, fill=C["card"], outline=C["stroke_soft"], radius=14, pad=8)
    sketch_opt.grid(row=sr, column=0, sticky="ew", pady=(0,8)); sr += 1
    sketch_opt.inner.columnconfigure(0, weight=1)
    tk.Checkbutton(sketch_opt.inner,
                   text="Use preview sketches in Excel",
                   variable=preview_excel_var,
                   bg=C["card"], fg=C["text"], selectcolor=C["field_bg"],
                   activebackground=C["card"], activeforeground=C["accent"],
                   font=("Segoe UI", 8, "bold"), relief="flat", bd=0,
                   highlightthickness=0).grid(row=0, column=0, sticky="w")
    tk.Label(sketch_opt.inner,
             text="On = generated sketches; Off = source WMF when available",
             bg=C["card"], fg=C["muted"], font=("Segoe UI", 7),
             anchor="w", wraplength=300, justify="left").grid(row=1, column=0, sticky="ew", pady=(2,0))
    tk.Checkbutton(sketch_opt.inner,
                   text="Fit sketches exactly to SKETCH cell",
                   variable=fit_sketches_to_cell_var,
                   bg=C["card"], fg=C["text"], selectcolor=C["field_bg"],
                   activebackground=C["card"], activeforeground=C["accent"],
                   font=("Segoe UI", 8, "bold"), relief="flat", bd=0,
                   highlightthickness=0).grid(row=2, column=0, sticky="w", pady=(6,0))
    tk.Label(sketch_opt.inner,
             text="Off = centered/aspect-ratio; On = full-cell exact fit",
             bg=C["card"], fg=C["muted"], font=("Segoe UI", 7),
             anchor="w", wraplength=300, justify="left").grid(row=3, column=0, sticky="ew", pady=(2,0))

    ttk.Separator(sidebar).grid(row=sr, column=0, sticky="ew", pady=(0,8)); sr+=1

    # ── header fields + presets ──
    hdr_hdr = tk.Frame(sidebar, bg=C["sidebar"])
    hdr_hdr.grid(row=sr, column=0, sticky="ew"); sr+=1
    hdr_hdr.columnconfigure(0, weight=1)
    hdr_open = tk.BooleanVar(value=True)
    def toggle_hdr():
        if hdr_open.get(): hf_inner.grid()
        else: hf_inner.grid_remove()
    hdr_toggle_btn = tk.Button(hdr_hdr, text="▼ Batch Header Defaults", bg=C["sidebar"], fg=C["accent"],
                               font=("Segoe UI",9,"bold"), relief="flat", bd=0,
                               cursor="hand2", command=toggle_hdr)
    hdr_toggle_btn.grid(row=0, column=0, sticky="w")

    # Header preset identity is fixed by the selected output template.
    # There is exactly one future-batch preset per controlled template:
    # OPERA -> preset name OPERA, EVL -> preset name EVL.
    # The name is display-only and cannot be edited by the user.
    preset_var = tk.StringVar(value=str(output_template_var.get() or "OPERA").upper())

    # Retain legacy preset data only for migration. Older builds allowed
    # arbitrary preset names; v54 collapses them into the corresponding
    # fixed OPERA / EVL future-batch preset.
    legacy_presets = cfg.get("presets", {})
    presets_by_template = cfg.get("presets_by_template", {})
    if not isinstance(presets_by_template, dict):
        presets_by_template = {}

    tk.Label(hdr_hdr, text="Preset:", bg=C["sidebar"], fg=C["muted"],
             font=("Segoe UI",7,"bold")).grid(row=0, column=1, padx=(4,2))
    preset_name_entry = tk.Entry(
        hdr_hdr, textvariable=preset_var, state="readonly", width=9,
        readonlybackground=C["field_bg"], fg=C["accent"],
        relief="flat", bd=0, font=("Segoe UI",8,"bold"),
        justify="center", highlightthickness=1,
        highlightbackground=C["field_border"]
    )
    preset_name_entry.grid(row=0, column=2, padx=(0,4))

    hdr_vars = {}
    # Batch-first UI: only shared values belong in the main header area.
    # Per-file values (BBS Name/No, SD No, BBS Rev, Shop Drawing Rev)
    # are managed only in the Batch Rename / Metadata popup.
    fields = [("Project:", "project_name"),
              ("Office:", "office"),
              ("Object:", "object_type"),
              ("Prepared By:", "prepared_by"),
              ("Checked By:", "checked_by")]

    HEADER_UNIQUE_KEYS = {"bbs_name", "bbs_no", "sd_no", "bbs_rev", "sd_rev"}
    HEADER_PRESET_KEYS = [key for _, key in fields]

    # OPERA and EVL are separate controlled templates. Each has one fixed
    # future-batch header preset with the same name as the output template.
    # Editing these fields affects the CURRENT batch immediately. Save Preset
    # only makes the values the default for FUTURE batches.
    BUILTIN_BATCH_HEADER_DEFAULTS = {
        "OPERA": {
            "project_name": "ROYAL DIRIYAH OPERA HOUSE",
            "office": "DIGITAL ENGINEERING PROFESSIONALS - MANILA OFFICE",
            "object_type": "",
            "prepared_by": "",
            "checked_by": "",
        },
        "EVL": {
            "project_name": "QC00912005 - Exclusive Viewing Lounge (EVL)",
            "office": "DIGITAL ENGINEERING PROFESSIONALS - MANILA OFFICE",
            "object_type": "",
            "prepared_by": "",
            "checked_by": "",
        },
    }

    header_defaults_by_template = cfg.get("header_defaults_by_template", {})
    if not isinstance(header_defaults_by_template, dict):
        header_defaults_by_template = {}

    def _extract_legacy_saved_header(template_name):
        """Best-effort migration from older named-preset configurations."""
        template_name = str(template_name or "OPERA").upper()
        bucket = presets_by_template.get(template_name, {})
        if isinstance(bucket, dict) and bucket:
            saved = bucket.get(template_name)
            if saved is None:
                last_map = cfg.get("last_preset_by_template", {})
                last_name = last_map.get(template_name, "") if isinstance(last_map, dict) else ""
                saved = bucket.get(last_name) if last_name in bucket else next(iter(bucket.values()), None)
            if isinstance(saved, dict) and "non_unique" in saved:
                saved = saved.get("non_unique", {})
            if isinstance(saved, dict):
                return {k: str(saved.get(k, "") or "") for k in HEADER_PRESET_KEYS if k in saved}

        if template_name == "OPERA" and isinstance(legacy_presets, dict) and legacy_presets:
            saved = legacy_presets.get("OPERA")
            if saved is None:
                saved = next(iter(legacy_presets.values()), None)
            if isinstance(saved, dict) and "non_unique" in saved:
                saved = saved.get("non_unique", {})
            if isinstance(saved, dict):
                return {k: str(saved.get(k, "") or "") for k in HEADER_PRESET_KEYS if k in saved}
        return {}

    # Migrate old presets only if a fixed saved header preset does not yet exist.
    for _tpl in OUTPUT_TEMPLATES:
        if not isinstance(header_defaults_by_template.get(_tpl), dict):
            migrated = _extract_legacy_saved_header(_tpl)
            if migrated:
                header_defaults_by_template[_tpl] = migrated

    # Older top-level fields were OPERA-first. Import them only once if no
    # explicit OPERA saved preset exists.
    if not isinstance(header_defaults_by_template.get("OPERA"), dict):
        legacy = {k: str(cfg.get(k, "") or "") for k in HEADER_PRESET_KEYS}
        if any(legacy.values()):
            header_defaults_by_template["OPERA"] = legacy

    def _saved_header_values_for_template(name):
        name = str(name or "OPERA").upper()
        vals = dict(BUILTIN_BATCH_HEADER_DEFAULTS.get(name, {}))
        saved = header_defaults_by_template.get(name, {})
        if isinstance(saved, dict):
            vals.update({k: str(saved.get(k, "") or "") for k in HEADER_PRESET_KEYS if k in saved})
        return vals

    _initial_template = output_template_var.get().upper()
    _active_header_template = {"name": _initial_template}
    # Session-only working values preserve current-batch edits when temporarily
    # switching templates, without making them future defaults automatically.
    _working_header_by_template = {}

    _hdr_card = RoundedCard(sidebar, fill=C["card"], outline=C["stroke_soft"], radius=18, pad=8)
    _hdr_card.grid(row=sr, column=0, sticky="ew", pady=(4,8)); sr+=1
    hf_inner = _hdr_card.inner
    hf_inner.columnconfigure(1, weight=1)
    _init_vals = _saved_header_values_for_template(_initial_template)
    for i, (lbl, key) in enumerate(fields):
        tk.Label(hf_inner, text=lbl, bg=C["card"], fg=C["muted"],
                 font=("Segoe UI",7), width=9, anchor="e").grid(
                 row=i, column=0, sticky="e", padx=(0,3), pady=1)
        v = tk.StringVar(value=_init_vals.get(key, "")); hdr_vars[key] = v
        tk.Entry(hf_inner, textvariable=v,
                 bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
                 relief="flat", bd=0, font=("Segoe UI",9), highlightthickness=1,
                 highlightbackground=C["field_border"], highlightcolor=C["accent"]
                 ).grid(row=i, column=1, sticky="ew", pady=1)

    tk.Label(
        hf_inner,
        text="Save Preset stores these header values for future batches of the selected template.",
        bg=C["card"], fg=C["muted"], font=("Segoe UI",7),
        anchor="w", justify="left", wraplength=285
    ).grid(row=len(fields), column=0, columnspan=2, sticky="ew", pady=(5,0))

    def _current_header_snapshot():
        return {k: hdr_vars[k].get() for k in HEADER_PRESET_KEYS if k in hdr_vars}

    def save_preset():
        template_name = output_template_var.get().upper()
        snapshot = _current_header_snapshot()
        header_defaults_by_template[template_name] = dict(snapshot)
        _working_header_by_template[template_name] = dict(snapshot)
        preset_var.set(template_name)
        # Persist immediately. The button exists specifically to define the
        # header defaults used by future batches.
        persist()
        messagebox.showinfo(
            "Preset Saved",
            f"{template_name} header preset saved for future batches.\n\n"
            f"Preset name is fixed as {template_name}."
        )

    RoundedButton(
        hdr_hdr, text="Save Preset", command=save_preset,
        fill=C["button"], hover=C["button_hover"], radius=10, padx=10
    ).grid(row=0, column=3)

    def _switch_batch_header_defaults(*_):
        old_name = _active_header_template.get("name")
        new_name = output_template_var.get().upper()
        if old_name == new_name:
            preset_var.set(new_name)
            return
        if old_name:
            # Keep unsaved edits only for this running session/current batch.
            _working_header_by_template[old_name] = _current_header_snapshot()
        vals = _working_header_by_template.get(new_name)
        if not isinstance(vals, dict):
            vals = _saved_header_values_for_template(new_name)
        for k in HEADER_PRESET_KEYS:
            hdr_vars[k].set(vals.get(k, ""))
        _active_header_template["name"] = new_name
        preset_var.set(new_name)
        hdr_toggle_btn.configure(text=f"▼ Batch Header Defaults — {new_name}")

    output_template_var.trace_add("write", _switch_batch_header_defaults)
    preset_var.set(_initial_template)
    hdr_toggle_btn.configure(text=f"▼ Batch Header Defaults — {_initial_template}")

    ttk.Separator(sidebar).grid(row=sr, column=0, sticky="ew", pady=(0,8)); sr+=1

    ttk.Separator(sidebar).grid(row=sr, column=0, sticky="ew", pady=(0,8)); sr += 1

    # ── batch workspace (primary workflow) ──
    tk.Label(sidebar, text="Batch Workspace", bg=C["sidebar"], fg=C["accent"],
             font=("Segoe UI",10,"bold"), anchor="w").grid(row=sr, column=0, sticky="ew", pady=(0,4)); sr += 1
    _batch_card = RoundedCard(sidebar, fill=C["card"], outline=C["stroke_soft"], radius=18, pad=8)
    _batch_card.grid(row=sr, column=0, sticky="ew", pady=(0,6)); sr += 1
    _batch_card.inner.columnconfigure(0, weight=1)
    batch_section = _batch_card.inner

    # ── batch queue list ──
    queue_lbl = tk.Label(batch_section, text="Queue (source files):",
                         bg=C["card"], fg=C["muted"], font=("Segoe UI",8))
    queue_lbl.grid(row=0, column=0, sticky="w")

    queue_frame = tk.Frame(batch_section, bg=C["card"])
    queue_frame.grid(row=1, column=0, sticky="nsew")
    queue_frame.columnconfigure(0, weight=1)
    batch_section.rowconfigure(1, weight=0)

    queue_lb = tk.Listbox(queue_frame, bg=C["card2"], fg=C["text"],
                          selectbackground=C["button_hover"], font=("Segoe UI",8),
                          activestyle="none", relief="flat", bd=0, highlightthickness=0, height=6)
    queue_lb.pack(side="left", fill="both", expand=True)
    # Minimal canvas scrollbar — no arrows, themed thumb
    _QL_W = 5
    _ql_sb = tk.Canvas(queue_frame, width=_QL_W, bg=C["card2"], highlightthickness=0, bd=0)
    _ql_sb.pack(side="right", fill="y")
    def _ql_draw(lo=None, hi=None):
        _ql_sb.delete("all")
        try: lo, hi = (float(lo), float(hi)) if lo is not None else queue_lb.yview()
        except: return
        if hi - lo >= 1.0: return
        h = _ql_sb.winfo_height() or 1
        ty = int(lo * h); th = max(16, int((hi - lo) * h))
        r = _QL_W // 2; col = C["sb_thumb"]
        _ql_sb.create_oval(0,ty,_QL_W,ty+_QL_W,fill=col,outline="")
        _ql_sb.create_oval(0,ty+th-_QL_W,_QL_W,ty+th,fill=col,outline="")
        _ql_sb.create_rectangle(0,ty+r,_QL_W,ty+th-r,fill=col,outline="")
    queue_lb.configure(yscrollcommand=_ql_draw)
    _ql_sb.bind("<Configure>", lambda e: _ql_draw())
    _ql_drag = {}
    def _ql_press(e): _ql_drag["y"]=e.y; _ql_drag["lo"]=queue_lb.yview()[0]
    def _ql_move(e):
        h=_ql_sb.winfo_height() or 1; d=(e.y-_ql_drag["y"])/h
        queue_lb.yview_moveto(_ql_drag["lo"]+d); _ql_draw()
    _ql_sb.bind("<ButtonPress-1>",_ql_press); _ql_sb.bind("<B1-Motion>",_ql_move)

    # Batch queue items keep optional per-file header overrides.
    # Only these five fields are unique per queued file. Everything else
    # (project, office, prepared/checked by, object type, etc.) is inherited
    # from the main Header Info section at run time. Batch filenames use
    # BBS No as the output filename plus the BBS Rev suffix, defaulting to -00.
    BATCH_UNIQUE_KEYS = ["bbs_name", "bbs_no", "sd_no", "bbs_rev", "sd_rev"]
    BATCH_UNIQUE_LABELS = [
        ("BBS Name", "bbs_name"),
        ("BBS No", "bbs_no"),
        ("SD No", "sd_no"),
        ("BBS Rev", "bbs_rev"),
        ("Shop Drawing Rev", "sd_rev"),
    ]
    batch_queue = []  # list of {"src": path, "hdr": {only the five unique overrides}}
    batch_selected_idx = {"idx": -1}

    def clean_unique_hdr(hdr):
        """Keep only the allowed per-file unique fields."""
        hdr = hdr or {}
        return {k: str(hdr.get(k, "")).strip() for k in BATCH_UNIQUE_KEYS if str(hdr.get(k, "")).strip()}

    def safe_filename_part(value):
        """Return a Windows-safe filename component."""
        value = str(value or "").strip()
        value = re.sub(r'[<>:"/\\|?*]+', '-', value)
        value = re.sub(r'\s+', ' ', value).strip(' .-_')
        return value

    def normalize_revision(value):
        """Return a safe BBS revision suffix. Blank revision defaults to 00."""
        rev = safe_filename_part(value)
        if not rev:
            return "00"
        rev = rev.strip()
        if rev.upper().startswith("REV"):
            rev = rev[3:].strip(" .-_") or "00"
        return rev

    def append_revision_to_filename(base_name, bbs_rev):
        """Use BBS No as the filename base and append the BBS revision.

        Example: BV-BSW-105-0000-ECM-BBS-001 + 00 ->
        BV-BSW-105-0000-ECM-BBS-001-00. If the base already ends with the
        same revision suffix, it is not duplicated.
        """
        base = safe_filename_part(base_name)
        rev = normalize_revision(bbs_rev)
        if not base:
            return ""
        if base.upper().endswith(("-" + rev).upper()):
            return base
        return f"{base}-{rev}"

    def evl_json_bbs_filename_stem(base_name, bbs_rev):
        """EVL JSON filename rule: DRAWING-NO-BBS[REV].

        This rule is intentionally limited to rows imported from Drawing Metadata
        Exchange records whose reader_preset is EVL. The BBS No stored in the
        workbook remains the plain drawing number; only the output filename gets
        the -BBS[append] suffix.
        """
        base = safe_filename_part(base_name)
        rev = normalize_revision(bbs_rev)
        if not base:
            return ""
        # Avoid duplicating an existing BBS[...] suffix if a value was reused.
        base = re.sub(r"-BBS\[[^\]]*\]$", "", base, flags=re.IGNORECASE)
        return f"{base}-BBS[{rev}]"

    def output_stem_for_item(item, header_defaults=None):
        """Return the batch output filename stem.

        Normal/OPERA rows use BBS No + '-' + BBS Rev. Rows imported from an EVL
        Drawing Metadata Exchange JSON use DRAWING-NO-BBS[append] instead.
        """
        header_defaults = header_defaults or {}
        hdr = clean_unique_hdr(item.get("hdr", {}))
        rev = hdr.get("bbs_rev") or header_defaults.get("bbs_rev")

        if item.get("json_filename_style") == "EVL_BBS_BRACKETS":
            stem = evl_json_bbs_filename_stem(hdr.get("bbs_no"), rev)
            if stem:
                return stem

        stem = append_revision_to_filename(hdr.get("bbs_no"), rev)
        if stem:
            return stem
        # Fallback if BBS No is blank: keep the source file stem and add the rev.
        src_stem = safe_filename_part(os.path.splitext(os.path.basename(item.get("src", "")))[0])
        rev = normalize_revision(rev)
        if src_stem and not src_stem.upper().endswith(("-" + rev).upper()):
            return f"{src_stem}-{rev}"
        return src_stem or f"BBS-{rev}"

    def unique_output_path(folder, stem):
        """Avoid overwriting previous batch outputs with the same BBS Name/revision."""
        stem = safe_filename_part(stem) or "BBS-00"
        candidate = os.path.join(folder, stem + ".xlsx")
        if not os.path.exists(candidate):
            return candidate
        n = 2
        while True:
            candidate = os.path.join(folder, f"{stem} ({n}).xlsx")
            if not os.path.exists(candidate):
                return candidate
            n += 1

    def batch_item_label(item):
        hdr = clean_unique_hdr(item.get("hdr", {}))
        base = os.path.basename(item.get("src", ""))
        bits = []
        if hdr.get("bbs_name"):
            bits.append(f"BBS Name: {hdr['bbs_name']}")
        if hdr.get("bbs_no"):
            bits.append(f"BBS No: {hdr['bbs_no']}")
        if hdr.get("sd_no"):
            bits.append(f"SD No: {hdr['sd_no']}")
        if hdr.get("bbs_rev"):
            bits.append(f"BBS Rev: {hdr['bbs_rev']}")
        if hdr.get("sd_rev"):
            bits.append(f"SD Rev: {hdr['sd_rev']}")
        return base if not bits else base + "  |  " + "  |  ".join(bits)

    def refresh_batch_list(keep_selection=True):
        cur = batch_selected_idx["idx"] if keep_selection else -1
        queue_lb.delete(0, "end")
        for item in batch_queue:
            queue_lb.insert("end", batch_item_label(item))
        if keep_selection and 0 <= cur < len(batch_queue):
            queue_lb.selection_set(cur)
            queue_lb.see(cur)

    def load_batch_selection(idx):
        batch_selected_idx["idx"] = idx
        if 0 <= idx < len(batch_queue):
            selected_src = batch_queue[idx].get("src", "")
            batch_log_var.set(os.path.basename(selected_src) + " selected. Click Edit Info to rename.")
            if selected_src and os.path.isfile(selected_src):
                threading.Thread(target=lambda p=selected_src: load_preview(p), daemon=True).start()
        else:
            batch_log_var.set("")

    def on_batch_select(e=None):
        sel = list(queue_lb.curselection())
        load_batch_selection(sel[0] if sel else -1)

    def default_batch_hdr_for_path(path):
        # Use the source filename as an initial BBS No because batch output filenames
        # are based on BBS No + BBS Rev. The user can edit it in the popup.
        stem = safe_filename_part(os.path.splitext(os.path.basename(path))[0])
        return {"bbs_no": stem, "bbs_rev": "00"} if stem else {"bbs_rev": "00"}

    def apply_batch_popup_values(rows, popup=None):
        for row in rows:
            item = row["item"]
            item["hdr"] = {k: row["vars"][k].get().strip() for k in BATCH_UNIQUE_KEYS if row["vars"][k].get().strip()}
        refresh_batch_list(keep_selection=True)
        if popup is not None:
            popup.destroy()

    def batch_bbs_name_from_file(rows):
        # Direction: source file stem -> BBS Name field.
        for row in rows:
            stem = safe_filename_part(os.path.splitext(os.path.basename(row["item"].get("src", "")))[0])
            row["vars"]["bbs_name"].set(stem)

    def batch_bbs_no_from_file(rows):
        # Direction: source file stem -> BBS No field.
        for row in rows:
            stem = safe_filename_part(os.path.splitext(os.path.basename(row["item"].get("src", "")))[0])
            row["vars"]["bbs_no"].set(stem)


    def batch_file_to_number_fields(rows):
        # Direction: source file stem -> BBS No and SD No.
        # The filename preview follows automatically because batch filenames use BBS No + BBS Rev.
        for row in rows:
            stem = safe_filename_part(os.path.splitext(os.path.basename(row["item"].get("src", "")))[0])
            row["vars"]["bbs_no"].set(stem)
            row["vars"]["sd_no"].set(stem)

    def batch_sd_no_from_bbs_no(rows):
        # Direction: BBS No field -> SD No field.
        for row in rows:
            row["vars"]["sd_no"].set(row["vars"].get("bbs_no", tk.StringVar(value="")).get().strip())

    def batch_sd_rev_from_bbs_rev(rows):
        # Direction: BBS Rev field -> Shop Drawing Rev field.
        for row in rows:
            row["vars"]["sd_rev"].set(row["vars"].get("bbs_rev", tk.StringVar(value="")).get().strip())

    def batch_sd_fields_from_bbs_fields(rows):
        # Combined helper: BBS No -> SD No and BBS Rev -> Shop Drawing Rev.
        batch_sd_no_from_bbs_no(rows)
        batch_sd_rev_from_bbs_rev(rows)

    def clear_batch_rows(rows):
        for row in rows:
            for key in BATCH_UNIQUE_KEYS:
                row["vars"][key].set("")

    def open_batch_info_popup(indices=None):
        if not batch_queue:
            messagebox.showwarning("Batch Info", "Queue is empty - add files first.")
            return
        if indices is None:
            indices = list(range(len(batch_queue)))
        indices = [i for i in indices if 0 <= i < len(batch_queue)]
        if not indices:
            messagebox.showwarning("Batch Info", "Select a queued file first.")
            return

        popup = tk.Toplevel(root)
        popup.title("Batch BBS Info")
        popup.configure(bg=C["bg"])
        popup.geometry("960x520")
        popup.minsize(760, 360)
        popup.transient(root)
        popup.grab_set()
        popup.columnconfigure(0, weight=1)
        popup.rowconfigure(1, weight=1)
        popup.after(120, lambda: set_win11_glass(popup))

        tk.Label(
            popup,
            text="Batch rename table: BBS Name uses Drawing Title, BBS No / SD No uses Drawing No, and BBS Rev / Shop Drawing Rev uses Append. JSON export follows the Drawing Metadata Exchange schema. EVL JSON writes reader_preset EVL plus PDF/CAD bracket fields; the generated EVL workbook still uses DRAWING-NO-BBS[00].xlsx.",
            bg=C["bg"], fg=C["subtext"], font=("Segoe UI", 9), anchor="w", justify="left",
            wraplength=900
        ).grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))

        body = tk.Frame(popup, bg=C["card"])
        body.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 8))
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        canvas2 = tk.Canvas(body, bg=C["card"], highlightthickness=0, bd=0)
        canvas2.grid(row=0, column=0, sticky="nsew")

        # Themed popup scrollbar - same slim canvas style used by the sidebar
        # and queue list.  This avoids the default ttk scrollbar looking out of
        # place against the dark Win11-style theme.
        POP_SB_W = 6
        popup_scrollbar = tk.Canvas(body, width=POP_SB_W, bg=C["card"],
                                    highlightthickness=0, bd=0)
        popup_scrollbar.grid(row=0, column=1, sticky="ns")
        popup_scroll_state = {"drag_y": 0, "drag_lo": 0.0}

        grid = tk.Frame(canvas2, bg=C["card"])
        win_id = canvas2.create_window((0, 0), window=grid, anchor="nw")

        def draw_popup_scrollbar():
            popup_scrollbar.delete("all")
            try:
                lo, hi = canvas2.yview()
            except Exception:
                return
            if hi - lo >= 1.0:
                return
            h = popup_scrollbar.winfo_height() or 1
            thumb_y = int(lo * h)
            thumb_h = max(24, int((hi - lo) * h))
            radius = POP_SB_W // 2
            color = C["sb_thumb"]
            popup_scrollbar.create_oval(0, thumb_y, POP_SB_W, thumb_y + POP_SB_W,
                                        fill=color, outline="")
            popup_scrollbar.create_oval(0, thumb_y + thumb_h - POP_SB_W, POP_SB_W, thumb_y + thumb_h,
                                        fill=color, outline="")
            popup_scrollbar.create_rectangle(0, thumb_y + radius, POP_SB_W, thumb_y + thumb_h - radius,
                                             fill=color, outline="")

        def popup_yview(*args):
            canvas2.yview(*args)
            draw_popup_scrollbar()

        def on_popup_scrollbar_press(e):
            popup_scroll_state["drag_y"] = e.y
            popup_scroll_state["drag_lo"] = canvas2.yview()[0]

        def on_popup_scrollbar_drag(e):
            h = popup_scrollbar.winfo_height() or 1
            delta = (e.y - popup_scroll_state["drag_y"]) / h
            canvas2.yview_moveto(max(0.0, min(1.0, popup_scroll_state["drag_lo"] + delta)))
            draw_popup_scrollbar()

        def on_popup_mousewheel(e):
            if e.num == 4 or (hasattr(e, "delta") and e.delta > 0):
                canvas2.yview_scroll(-1, "units")
            elif e.num == 5 or (hasattr(e, "delta") and e.delta < 0):
                canvas2.yview_scroll(1, "units")
            draw_popup_scrollbar()

        popup_scrollbar.bind("<Configure>", lambda e: draw_popup_scrollbar())
        popup_scrollbar.bind("<ButtonPress-1>", on_popup_scrollbar_press)
        popup_scrollbar.bind("<B1-Motion>", on_popup_scrollbar_drag)
        popup_scrollbar.bind("<MouseWheel>", on_popup_mousewheel)
        popup_scrollbar.bind("<Button-4>", on_popup_mousewheel)
        popup_scrollbar.bind("<Button-5>", on_popup_mousewheel)
        canvas2.configure(yscrollcommand=lambda lo, hi: draw_popup_scrollbar())

        def on_grid_configure(e=None):
            canvas2.configure(scrollregion=canvas2.bbox("all"))
            draw_popup_scrollbar()
        def on_canvas_configure(e):
            canvas2.itemconfigure(win_id, width=e.width)
            draw_popup_scrollbar()
        grid.bind("<Configure>", on_grid_configure)
        canvas2.bind("<Configure>", on_canvas_configure)
        for _w in (popup, body, canvas2, grid):
            _w.bind("<MouseWheel>", on_popup_mousewheel)
            _w.bind("<Button-4>", on_popup_mousewheel)
            _w.bind("<Button-5>", on_popup_mousewheel)

        headers = ["File", "BBS Name / Drawing Title", "BBS No / SD No / Filename", "BBS Rev / Shop Drawing Rev / Append"]
        widths = [30, 30, 34, 26]
        row_line_color = "#3a4d66"  # subtle light divider, consistent with the dark theme
        for ci, title in enumerate(headers):
            tk.Label(grid, text=title, bg=C["card2"], fg=C["accent"], font=("Segoe UI", 8, "bold"),
                     anchor="w", padx=6, pady=5).grid(row=0, column=ci, sticky="ew", padx=0, pady=0)
            grid.columnconfigure(ci, weight=1)
        # Only horizontal separators are drawn.  Columns stay visually clean,
        # while each batch row remains easy to distinguish in the dark popup.
        tk.Frame(grid, bg=row_line_color, height=1).grid(row=1, column=0, columnspan=len(headers), sticky="ew")

        rows = []
        for ri, idx in enumerate(indices, 1):
            grid_row = ri * 2
            separator_row = grid_row + 1
            item = batch_queue[idx]
            hdr = clean_unique_hdr(item.get("hdr", {}))
            vars_for_row = {k: tk.StringVar(value=hdr.get(k, "")) for k in BATCH_UNIQUE_KEYS}
            preview_var = tk.StringVar()

            row_rec = {"item": item, "vars": vars_for_row, "preview": preview_var}
            rows.append(row_rec)

            tk.Label(grid, text=os.path.basename(item.get("src", "")), bg=C["card"], fg=C["text"],
                     font=("Segoe UI", 8), anchor="w", padx=6, wraplength=220).grid(row=grid_row, column=0, sticky="nsew", padx=0, pady=(4, 4))

            ent_name = tk.Entry(grid, textvariable=vars_for_row["bbs_name"], width=widths[1],
                                bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
                                relief="flat", bd=0, font=("Segoe UI", 8), highlightthickness=1,
                                highlightbackground=C["field_border"], highlightcolor=C["accent"])
            ent_name.grid(row=grid_row, column=1, sticky="ew", padx=(6, 6), pady=(4, 4))

            number_frame = tk.Frame(grid, bg=C["card"])
            number_frame.grid(row=grid_row, column=2, sticky="nsew", padx=(6, 6), pady=(4, 4))
            number_frame.columnconfigure(1, weight=1)
            tk.Label(number_frame, text="BBS No", bg=C["card"], fg=C["muted"], font=("Segoe UI", 7), width=8, anchor="e").grid(row=0, column=0, sticky="e", padx=(0, 4), pady=1)
            tk.Entry(number_frame, textvariable=vars_for_row["bbs_no"], bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
                     relief="flat", bd=0, font=("Segoe UI", 8), highlightthickness=1,
                     highlightbackground=C["field_border"], highlightcolor=C["accent"]).grid(row=0, column=1, sticky="ew", pady=1)
            tk.Label(number_frame, text="SD No", bg=C["card"], fg=C["muted"], font=("Segoe UI", 7), width=8, anchor="e").grid(row=1, column=0, sticky="e", padx=(0, 4), pady=1)
            tk.Entry(number_frame, textvariable=vars_for_row["sd_no"], bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
                     relief="flat", bd=0, font=("Segoe UI", 8), highlightthickness=1,
                     highlightbackground=C["field_border"], highlightcolor=C["accent"]).grid(row=1, column=1, sticky="ew", pady=1)
            tk.Label(number_frame, text="Filename", bg=C["card"], fg=C["muted"], font=("Segoe UI", 7), width=8, anchor="e").grid(row=2, column=0, sticky="e", padx=(0, 4), pady=1)
            tk.Label(number_frame, textvariable=preview_var, bg=C["card"], fg=C["accent"],
                     font=("Segoe UI", 8), anchor="w").grid(row=2, column=1, sticky="ew", pady=1)

            rev_frame = tk.Frame(grid, bg=C["card"])
            rev_frame.grid(row=grid_row, column=3, sticky="nsew", padx=(6, 6), pady=(4, 4))
            rev_frame.columnconfigure(1, weight=1)
            tk.Label(rev_frame, text="BBS Rev", bg=C["card"], fg=C["muted"], font=("Segoe UI", 7), width=12, anchor="e").grid(row=0, column=0, sticky="e", padx=(0, 4), pady=1)
            tk.Entry(rev_frame, textvariable=vars_for_row["bbs_rev"], bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
                     relief="flat", bd=0, font=("Segoe UI", 8), highlightthickness=1,
                     highlightbackground=C["field_border"], highlightcolor=C["accent"]).grid(row=0, column=1, sticky="ew", pady=1)
            tk.Label(rev_frame, text="Shop DWG Rev", bg=C["card"], fg=C["muted"], font=("Segoe UI", 7), width=12, anchor="e").grid(row=1, column=0, sticky="e", padx=(0, 4), pady=1)
            tk.Entry(rev_frame, textvariable=vars_for_row["sd_rev"], bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
                     relief="flat", bd=0, font=("Segoe UI", 8), highlightthickness=1,
                     highlightbackground=C["field_border"], highlightcolor=C["accent"]).grid(row=1, column=1, sticky="ew", pady=1)

            tk.Frame(grid, bg=row_line_color, height=1).grid(
                row=separator_row, column=0, columnspan=len(headers), sticky="ew"
            )

            def update_preview(*args, _row=row_rec):
                fake = {
                    "src": _row["item"].get("src", ""),
                    "hdr": {k: v.get() for k, v in _row["vars"].items()},
                    "json_filename_style": _row["item"].get("json_filename_style", ""),
                }
                _row["preview"].set(output_stem_for_item(fake, {"bbs_rev": "00"}) + ".xlsx")
            for v in vars_for_row.values():
                v.trace_add("write", update_preview)
            update_preview()

        def _norm_key(value):
            """Return a stable matching key for layout/file-name comparisons."""
            value = "" if value is None else str(value).strip()
            if not value:
                return ""
            value = value.strip().strip('"').strip("'")
            # If a full path is supplied, compare using the file stem only.
            value = os.path.basename(value)
            value = os.path.splitext(value)[0]
            value = value.strip().lower()
            # Normalize common separators/spaces so 5001.xlsx, 5001, and 5001-01
            # style values can be compared consistently by the caller.
            value = re.sub(r"\s+", " ", value)
            return value

        def _without_revision_suffix(value, append_value=None):
            key = _norm_key(value)
            if not key:
                return ""
            rev = normalize_revision(append_value) if append_value not in (None, "") else ""
            candidates = []
            # EVL exchange names use bracket suffixes such as -PDF[00],
            # -CAD[00], and the BBS output convention -BBS[00].
            m = re.match(r"^(.*)-(?:pdf|cad|bbs)\[([a-z0-9]{1,3})\]$", key, re.I)
            if m:
                candidates.append(m.group(1))
            if rev and key.endswith("-" + rev.lower()):
                candidates.append(key[:-(len(rev) + 1)])
            # Generic final -00 / -01 / -A style suffix fallback.
            m = re.match(r"^(.*)-([a-z0-9]{1,3})$", key)
            if m:
                candidates.append(m.group(1))
            return candidates[0] if candidates else key

        def _file_name_match_keys_metadata_exchange(src):
            """Keys for Drawing Metadata Exchange PDF filename fallback matching.

            Current EVL exchange files use ``pdf_file_name``. Older exchange
            files used ``file_name``. Accept both on import so old JSON files
            remain usable while new exports follow the current schema.
            """
            keys = []
            if not isinstance(src, dict):
                return keys
            append = src.get("append", "")
            names = [src.get("pdf_file_name", ""), src.get("file_name", "")]
            for file_name in names:
                for candidate in (file_name, _without_revision_suffix(file_name, append)):
                    key = _norm_key(candidate)
                    if key and key not in keys:
                        keys.append(key)
            return keys

        def _pdf_match_keys_title_case(src):
            """Keys for CAD Plot Center/BBS Transformer PDF Filename fallback matching."""
            keys = []
            pdf_name = src.get("PDF Filename", "") if isinstance(src, dict) else ""
            append = src.get("Append", "") if isinstance(src, dict) else ""
            for candidate in (pdf_name, _without_revision_suffix(pdf_name, append)):
                key = _norm_key(candidate)
                if key and key not in keys:
                    keys.append(key)
            return keys

        def _apply_import_metadata_exchange(row, src):
            """Apply one Drawing Metadata Exchange record into one popup row.

            The record metadata is retained on the queued item so a later JSON
            export can round-trip fields such as layout, drawing, PDF append,
            CAD append, and CAD file name using the exchange schema.
            """
            v = row["vars"]
            bbs_name = str(src.get("drawing_title", "") or "").strip()
            drawing_no = str(src.get("drawing_no", "") or "").strip()
            append = normalize_revision(str(src.get("append", "") or "").strip())
            reader_preset = str(src.get("reader_preset", "") or "").strip().lower()

            row["item"]["json_exchange_meta"] = {
                key: src.get(key, "")
                for key in (
                    "drawing", "layout", "reader_preset",
                    "pdf_file_name", "file_name", "cad_file_name"
                )
            }

            # EVL JSON affects the generated BBS workbook filename only; workbook
            # BBS No / SD No continue to use the plain drawing_no value.
            selected_template = str(output_template_var.get() or "OPERA").strip().lower()
            if reader_preset == "evl" or selected_template == "evl":
                row["item"]["json_filename_style"] = "EVL_BBS_BRACKETS"
            else:
                row["item"].pop("json_filename_style", None)

            if bbs_name:
                v["bbs_name"].set(bbs_name)
            if drawing_no:
                v["bbs_no"].set(drawing_no)
                v["sd_no"].set(drawing_no)
            if append:
                v["bbs_rev"].set(append)
                v["sd_rev"].set(append)

        def _apply_import_title_case(row, src):
            """Apply one title-case rename JSON row into one popup row."""
            v = row["vars"]
            bbs_name = str(src.get("Drawing Title", "") or "").strip()
            drawing_no = str(src.get("Detected Drawing No", "") or "").strip()
            append = normalize_revision(str(src.get("Append", "") or "").strip())
            if bbs_name:
                v["bbs_name"].set(bbs_name)
            if drawing_no:
                v["bbs_no"].set(drawing_no)
                v["sd_no"].set(drawing_no)
            if append:
                v["bbs_rev"].set(append)
                v["sd_rev"].set(append)

        def import_rename_json():
            path = filedialog.askopenfilename(
                title="Import BBS rename JSON",
                filetypes=[("JSON", "*.json"), ("All", "*.*")])
            if not path:
                return
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if not isinstance(data, dict):
                    raise ValueError("Invalid JSON file.")

                fmt = str(data.get("format", "")).strip()
                fmt_key = fmt.lower()

                # Pick the correct row container before any format-specific logic.
                # Drawing Metadata Exchange uses records[].
                # CAD Plot Center PDF Rename and BBS Transformer Rename use rows[].
                if fmt_key == "drawing metadata exchange":
                    src_rows = data.get("records", [])
                else:
                    src_rows = data.get("rows", [])
                if not isinstance(src_rows, list):
                    raise ValueError("Invalid rename JSON: expected records[] or rows[].")

                matched = 0
                used_json_rows = set()

                # Supported import formats:
                # 1) Drawing Metadata Exchange: records[] with lowercase keys.
                # 2) CAD Plot Center PDF Rename / BBS Transformer Rename: rows[] with title-case keys.
                if fmt_key == "drawing metadata exchange":
                    # Presets are for the reader/CAD software only.
                    # BBS Transformer ignores data["presets"], preset boxes,
                    # notes, and excluded_drawing_numbers.
                    #
                    # Import priority for records[] is:
                    #   1) reader_preset filter/check, before any layout matching
                    #      - OPERA template accepts blank / Opera
                    #      - EVL template accepts blank / EVL
                    #   2) layout primary match
                    #   3) pdf_file_name fallback match (legacy file_name also accepted)
                    selected_template = str(output_template_var.get() or "OPERA").strip().lower()
                    expected_reader_preset = "evl" if selected_template == "evl" else "opera"
                    preset_allowed = {"", expected_reader_preset}
                    valid_records = []
                    skipped_reader_preset = 0
                    for src in src_rows:
                        if not isinstance(src, dict):
                            continue
                        reader_preset = str(src.get("reader_preset", "") or "").strip().lower()
                        if reader_preset not in preset_allowed:
                            skipped_reader_preset += 1
                            continue
                        valid_records.append(src)

                    json_by_layout = {}
                    json_by_file_name = {}
                    for src in valid_records:
                        layout_key = _norm_key(src.get("layout", ""))
                        if layout_key and layout_key not in json_by_layout:
                            json_by_layout[layout_key] = src
                        for file_key in _file_name_match_keys_metadata_exchange(src):
                            if file_key and file_key not in json_by_file_name:
                                json_by_file_name[file_key] = src

                    matched_by_layout = 0
                    matched_by_file_name = 0
                    for row in rows:
                        source_key = _norm_key(row["item"].get("src", ""))
                        src = json_by_layout.get(source_key)
                        if src:
                            _apply_import_metadata_exchange(row, src)
                            matched += 1
                            matched_by_layout += 1
                            used_json_rows.add(id(src))
                            continue

                        src = json_by_file_name.get(source_key)
                        if src:
                            _apply_import_metadata_exchange(row, src)
                            matched += 1
                            matched_by_file_name += 1
                            used_json_rows.add(id(src))

                    messagebox.showinfo(
                        "Import Rename JSON",
                        f"Imported {matched} row(s).\n"
                        f"Format: Drawing Metadata Exchange.\n"
                        f"reader_preset check: blank/{expected_reader_preset.upper()} accepted before layout matching.\n"
                        f"Records skipped by reader_preset: {skipped_reader_preset}.\n"
                        f"Layout matches: {matched_by_layout}.\n"
                        f"PDF file name fallback matches: {matched_by_file_name}.\n"
                        f"Presets block ignored: yes.\n"
                        f"Unmatched popup row(s): {len(rows) - matched}."
                    )
                    return

                # CAD Plot Center PDF Rename imports use Layout as the primary
                # matching reference. If a queued file cannot be matched by Layout,
                # it falls back to the JSON PDF Filename field. Both references are
                # compared against the original XLS/XLSX filename stem.
                if fmt_key == "cad plot center pdf rename":
                    json_by_layout = {}
                    json_by_pdf_filename = {}

                    for src in src_rows:
                        if not isinstance(src, dict):
                            continue
                        layout_key = _norm_key(src.get("Layout", ""))
                        if layout_key and layout_key not in json_by_layout:
                            json_by_layout[layout_key] = src
                        for pdf_key in _pdf_match_keys_title_case(src):
                            if pdf_key and pdf_key not in json_by_pdf_filename:
                                json_by_pdf_filename[pdf_key] = src

                    matched_by_layout = 0
                    matched_by_pdf = 0
                    for row in rows:
                        source_key = _norm_key(row["item"].get("src", ""))
                        src = json_by_layout.get(source_key)
                        if src:
                            _apply_import_title_case(row, src)
                            matched += 1
                            matched_by_layout += 1
                            used_json_rows.add(id(src))
                            continue

                        src = json_by_pdf_filename.get(source_key)
                        if src:
                            _apply_import_title_case(row, src)
                            matched += 1
                            matched_by_pdf += 1
                            used_json_rows.add(id(src))

                    messagebox.showinfo(
                        "Import Rename JSON",
                        f"Imported {matched} row(s).\n"
                        f"Layout matches: {matched_by_layout}.\n"
                        f"PDF Filename fallback matches: {matched_by_pdf}.\n"
                        f"Unmatched popup row(s): {len(rows) - matched}."
                    )
                    return

                # BBS Transformer Rename imports also prefer Layout-to-filename
                # matching when possible, then fall back to visible row order.
                json_by_layout = {}
                for src in src_rows:
                    if not isinstance(src, dict):
                        continue
                    layout_key = _norm_key(src.get("Layout", ""))
                    if layout_key and layout_key not in json_by_layout:
                        json_by_layout[layout_key] = src

                for row in rows:
                    source_key = _norm_key(row["item"].get("src", ""))
                    src = json_by_layout.get(source_key)
                    if src:
                        _apply_import_title_case(row, src)
                        matched += 1
                        used_json_rows.add(id(src))

                if matched == 0:
                    count = min(len(rows), len(src_rows))
                    for i in range(count):
                        src = src_rows[i] if isinstance(src_rows[i], dict) else {}
                        _apply_import_title_case(rows[i], src)
                    matched = count
                    messagebox.showinfo("Import Rename JSON", f"Imported {matched} row(s) by row order.")
                else:
                    messagebox.showinfo("Import Rename JSON", f"Imported {matched} row(s) by Layout.")
            except Exception as e:
                messagebox.showerror("Import Rename JSON", str(e))

        def export_rename_json():
            path = filedialog.asksaveasfilename(
                title="Export BBS rename JSON",
                defaultextension=".json",
                filetypes=[("JSON", "*.json")])
            if not path:
                return
            try:
                selected_template = str(output_template_var.get() or "OPERA").strip().upper()
                out_records = []

                for i, row in enumerate(rows, 1):
                    v = row["vars"]
                    item = row["item"]
                    meta = item.get("json_exchange_meta", {})
                    if not isinstance(meta, dict):
                        meta = {}

                    bbs_name = v["bbs_name"].get().strip()
                    bbs_no = v["bbs_no"].get().strip()
                    sd_no = v["sd_no"].get().strip()
                    bbs_rev = normalize_revision(v["bbs_rev"].get().strip())
                    sd_rev = v["sd_rev"].get().strip() or bbs_rev
                    drawing_no = sd_no or bbs_no
                    append = normalize_revision(sd_rev or bbs_rev)
                    source_name = safe_filename_part(
                        os.path.splitext(os.path.basename(item.get("src", "")))[0]
                    )

                    if selected_template == "EVL":
                        # EVL export follows the current CAD Plot Center exchange
                        # schema exactly: pdf_file_name + cad_file_name, without
                        # the older file_name/pdf_append/cad_append fields.
                        layout = str(meta.get("layout", "") or "").strip()
                        if not layout and drawing_no:
                            layout = str(drawing_no).rsplit("-", 1)[-1].strip()
                        if not layout:
                            layout = source_name

                        pdf_file_name = f"{drawing_no}-PDF[{append}]" if drawing_no else ""
                        cad_file_name = f"{drawing_no}-CAD[{append}]" if drawing_no else ""

                        out_records.append({
                            "no": i,
                            "drawing": cad_file_name,
                            "layout": layout,
                            "drawing_no": drawing_no,
                            "append": append,
                            "pdf_file_name": pdf_file_name,
                            "drawing_title": bbs_name,
                            "reader_preset": "EVL",
                            "cad_file_name": cad_file_name,
                        })
                    else:
                        # OPERA keeps its established exchange fields and naming.
                        layout = str(meta.get("layout", "") or "").strip() or source_name
                        file_name = append_revision_to_filename(drawing_no, append) if drawing_no else ""
                        drawing = str(meta.get("drawing", "") or "").strip() or "null_bbs_source"
                        cad_file_name = str(meta.get("cad_file_name", "") or "").strip()

                        out_records.append({
                            "no": i,
                            "drawing": drawing,
                            "layout": layout,
                            "drawing_no": drawing_no,
                            "append": append,
                            "file_name": file_name,
                            "drawing_title": bbs_name,
                            "reader_preset": "Opera",
                            "cad_file_name": cad_file_name,
                        })

                if selected_template == "EVL":
                    exchange_presets = [
                        {
                            "preset_name": "EVL",
                            "type": "built_in",
                            "drawing_no_box": [1030.0, 9.0, 1180.0, 24.0],
                            "append_box": [1118.0, 24.0, 1147.0, 39.0],
                            "drawing_title_box": [1030.0, 54.0, 1180.0, 71.0]
                        }
                    ]
                else:
                    exchange_presets = [
                        {
                            "preset_name": "Opera",
                            "type": "built_in",
                            "drawing_no_box": [1057.0, 12.0, 1147.0, 32.0],
                            "append_box": [1147.0, 12.0, 1177.0, 42.0],
                            "drawing_title_box": [1057.0, 62.0, 1177.0, 82.0],
                            "fallback_drawing_no_box": [1045.0, 0.0, 1135.0, 20.0],
                            "fallback_append_box": [1135.0, 0.0, 1165.0, 30.0],
                            "fallback_drawing_title_box": [1045.0, 62.0, 1165.0, 92.0],
                            "excluded_drawing_numbers": [
                                "BV-BSW-105-0000-ECM-SOA-DDE-ST-A00-0100100"
                            ],
                            "notes": "Portable description only; CAD Plot Center's Opera reader remains hard-coded and protected."
                        }
                    ]

                payload = {
                    "format": "Drawing Metadata Exchange",
                    "version": 1,
                    "source_app": "BBS Transformer by JK",
                    "presets": exchange_presets,
                    "records": out_records,
                }
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(payload, f, indent=2, ensure_ascii=False)
                messagebox.showinfo(
                    "Export Rename JSON",
                    f"Exported {len(out_records)} record(s) using Drawing Metadata Exchange format."
                )
            except Exception as e:
                messagebox.showerror("Export Rename JSON", str(e))

        btns = tk.Frame(popup, bg=C["bg"])
        btns.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 12))
        btns.columnconfigure(0, weight=1)
        RoundedButton(btns, text="Import JSON", command=import_rename_json, radius=10, padx=12, pady=6).pack(side="left", padx=(0, 6))
        RoundedButton(btns, text="Export JSON", command=export_rename_json, radius=10, padx=12, pady=6).pack(side="left", padx=(0, 6))
        RoundedButton(btns, text="File -> BBS No", command=lambda: batch_bbs_no_from_file(rows), radius=10, padx=12, pady=6).pack(side="left", padx=(0, 6))
        RoundedButton(btns, text="BBS No/Rev -> SD No/Shop DWG Rev", command=lambda: batch_sd_fields_from_bbs_fields(rows), radius=10, padx=12, pady=6).pack(side="left", padx=(0, 6))
        RoundedButton(btns, text="Save", command=lambda: apply_batch_popup_values(rows, popup), fill=C["green"], hover="#55ee55", fg="#071307", radius=10, padx=18, pady=6).pack(side="right", padx=(6, 0))
        RoundedButton(btns, text="Cancel", command=popup.destroy, radius=10, padx=16, pady=6).pack(side="right")

        popup.bind("<Escape>", lambda e: popup.destroy())
        popup.bind("<Control-s>", lambda e: apply_batch_popup_values(rows, popup))
        popup.after(50, lambda: popup.focus_force())

    def batch_add_files():
        paths = filedialog.askopenfilenames(
            title="Add files to batch",
            filetypes=[("Excel","*.xls *.xlsx"),("All","*.*")])
        existing = {item["src"] for item in batch_queue}
        new_indices = []
        for p in paths:
            if p not in existing:
                batch_queue.append({"src": p, "hdr": default_batch_hdr_for_path(p)})
                existing.add(p)
                new_indices.append(len(batch_queue) - 1)
        if paths:
            if batch_selected_idx["idx"] < 0 and batch_queue:
                batch_selected_idx["idx"] = 0
            refresh_batch_list(keep_selection=True)
            if new_indices:
                batch_selected_idx["idx"] = new_indices[0]
                refresh_batch_list(keep_selection=True)
                open_batch_info_popup(new_indices)

    def batch_edit_selected():
        sel = list(queue_lb.curselection())
        if not sel:
            messagebox.showwarning("Batch Info", "Select one or more queued files to edit.")
            return
        open_batch_info_popup(sel)

    def batch_edit_all():
        open_batch_info_popup(list(range(len(batch_queue))))

    def batch_remove_sel():
        sel = list(queue_lb.curselection())
        for i in reversed(sel):
            del batch_queue[i]
        new_idx = min(sel[0], len(batch_queue)-1) if sel else -1
        batch_selected_idx["idx"] = new_idx
        refresh_batch_list(keep_selection=True)
        load_batch_selection(new_idx)

    def batch_clear_queue():
        batch_queue.clear()
        queue_lb.delete(0, "end")
        batch_selected_idx["idx"] = -1
        load_batch_selection(-1)

    queue_lb.bind("<<ListboxSelect>>", on_batch_select)
    queue_lb.bind("<Double-Button-1>", lambda e: batch_edit_selected())

    qbtn_fr = tk.Frame(batch_section, bg=C["card"])
    qbtn_fr.grid(row=2, column=0, sticky="ew", pady=(2,4))
    RoundedButton(qbtn_fr, text="+ Add", command=batch_add_files, radius=10, padx=10, pady=5).pack(side="left", padx=(0,4))
    RoundedButton(qbtn_fr, text="Edit Info", command=batch_edit_selected, radius=10, padx=10, pady=5).pack(side="left", padx=(0,4))
    RoundedButton(qbtn_fr, text="Edit All", command=batch_edit_all, radius=10, padx=10, pady=5).pack(side="left", padx=(0,4))
    RoundedButton(qbtn_fr, text="Remove", command=batch_remove_sel, radius=10, padx=10, pady=5).pack(side="left", padx=(0,4))
    RoundedButton(qbtn_fr, text="Clear", command=batch_clear_queue, radius=10, padx=10, pady=5).pack(side="left")

    tk.Label(batch_section,
             text="Double-click a queued file or use Edit Info. Batch output filenames use BBS No + BBS Rev, for example BBS-NO-00.xlsx.",
             bg=C["card"], fg=C["muted"], font=("Segoe UI", 7), anchor="w", wraplength=300,
             justify="left").grid(row=3, column=0, sticky="ew", pady=(0,6))

    # Output folder for batch
    batch_out_fr = tk.Frame(batch_section, bg=C["card"])
    batch_out_fr.grid(row=4, column=0, sticky="ew", pady=(0,4))
    batch_out_fr.columnconfigure(1, weight=1)
    tk.Label(batch_out_fr, text="Out folder:", bg=C["card"], fg=C["muted"],
             font=("Segoe UI",8)).grid(row=0, column=0, sticky="w", padx=(0,4))
    batch_outdir_var = tk.StringVar(value="")
    tk.Entry(batch_out_fr, textvariable=batch_outdir_var,
             bg=C["field_bg"], fg=C["field_fg"], insertbackground=C["accent"],
             relief="flat", bd=0, font=("Segoe UI",9), highlightthickness=1,
             highlightbackground=C["field_border"], highlightcolor=C["accent"]
             ).grid(row=0, column=1, sticky="ew", padx=(0,4))
    def browse_batch_outdir():
        d = filedialog.askdirectory(title="Select output folder")
        if d: batch_outdir_var.set(d)
    RoundedButton(batch_out_fr, text="…", command=browse_batch_outdir, radius=10, padx=10).grid(row=0, column=2)
    tk.Label(batch_out_fr, text="(leave blank = same folder as source)",
             bg=C["card"], fg=C["muted"], font=("Segoe UI",7)
             ).grid(row=1, column=0, columnspan=3, sticky="w")

    # Batch log
    batch_log_var = tk.StringVar(value="")
    batch_status_lbl = tk.Label(batch_section, textvariable=batch_log_var,
                                bg=C["card"], fg=C["muted"],
                                font=("Segoe UI",8), wraplength=280, justify="left",
                                anchor="w")
    batch_status_lbl.grid(row=5, column=0, sticky="ew", pady=(2,2))

    batch_progress = ttk.Progressbar(batch_section, maximum=100)
    batch_progress.grid(row=6, column=0, sticky="ew", pady=(0,4))

    batch_run_btn = RoundedButton(batch_section, text="▶  Run Batch", fill=C["green"], hover="#55ee55", fg="#071307", radius=14, pady=6)

    def do_batch():
        if not batch_queue:
            messagebox.showwarning("Batch", "Queue is empty — add files first.")
            return
        hdr = {k: v.get().strip() for k, v in hdr_vars.items()}
        outdir = batch_outdir_var.get().strip()
        jobs = []
        for item in batch_queue:
            src = item["src"]
            folder = outdir if outdir else os.path.dirname(src)
            stem = output_stem_for_item(item, hdr)
            dst = unique_output_path(folder, stem)
            jobs.append({"src": src, "dst": dst, "hdr": clean_unique_hdr(item.get("hdr", {}))})

        batch_run_btn.configure(state="disabled")
        batch_log_var.set("Starting batch…")
        batch_progress["value"] = 0

        log_lines = []
        def log_cb(msg):
            log_lines.append(msg)
            # Keep last 3 lines visible
            batch_log_var.set("\n".join(log_lines[-3:]))
            root.update_idletasks()

        def pct_cb(job_idx, n_jobs, file_pct, msg):
            overall = int((job_idx / n_jobs) * 100 + (file_pct / n_jobs))
            batch_progress["value"] = overall
            root.update_idletasks()

        def run():
            try:
                batch_convert(jobs, hdr_defaults=hdr,
                              progress_cb=pct_cb, log_cb=log_cb,
                              use_preview_sketches_for_excel=preview_excel_var.get(),
                              fit_sketches_to_cell=fit_sketches_to_cell_var.get(),
                              output_template=output_template_var.get(),
                              evl_template_path=None)
                batch_progress["value"] = 100
                n_ok = sum(1 for j in jobs if os.path.isfile(j.get("dst", "")))
                root.after(0, lambda: messagebox.showinfo(
                    "Batch Complete", f"Batch finished.\n{n_ok} of {len(jobs)} file(s) processed."))
            except Exception as e:
                root.after(0, lambda: messagebox.showerror("Batch Error", str(e)))
            finally:
                root.after(0, lambda: batch_run_btn.configure(state="normal"))

        threading.Thread(target=run, daemon=True).start()

    batch_run_btn.configure(command=do_batch)
    batch_run_btn.grid(row=7, column=0, sticky="ew", pady=(0,4))

    # ══════════════════════════════════════════════════════════════════════
    # RIGHT PANEL
    # ══════════════════════════════════════════════════════════════════════
    right = tk.Frame(root, bg=C["bg"], padx=12, pady=12)
    right.grid(row=0, column=1, sticky="nsew")
    right.columnconfigure(0, weight=1)
    right.rowconfigure(2, weight=1)

    # ── stats bar ──
    _stats_card = RoundedCard(right, fill=C["card"], outline=C["stroke_soft"], radius=18, pad=8)
    _stats_card.grid(row=0, column=0, sticky="ew", pady=(0,8))
    stats_fr = _stats_card.inner
    stat_defs = [("Bars","bars"),("Diameters","dias"),("Tonnage","tons"),
                 ("Bar Type","type"),("Total Length","length"),
                 ("Qty (total)","qty"),("Weight (bar)","weight")]
    stat_vals = {}
    for i,(lbl,key) in enumerate(stat_defs):
        stats_fr.columnconfigure(i, weight=1)
        tk.Label(stats_fr, text=lbl, bg=C["card"], fg=C["muted"],
                 font=("Segoe UI",7), anchor="center").grid(row=0,column=i,sticky="ew",padx=4)
        lbl2 = tk.Label(stats_fr, text="—", bg=C["card"], fg=C["accent"],
                        font=("Segoe UI",10,"bold"), anchor="center")
        lbl2.grid(row=1,column=i,sticky="ew",padx=4)
        stat_vals[key] = lbl2

    # ── thumbnail strip ──
    _thumb_card = RoundedCard(right, fill=C["card"], outline=C["stroke_soft"], radius=18, pad=6)
    _thumb_card.grid(row=1, column=0, sticky="ew", pady=(0,8))
    thumb_fr = _thumb_card.inner
    THUMB_H = 56; THUMB_W = 80
    # Extra vertical room keeps the bar-mark labels visible above the scrollbar.
    thumb_canvas = tk.Canvas(thumb_fr, height=THUMB_H+32, bg=C["card"],
                             highlightthickness=0)
    thumb_canvas.pack(side="top", fill="x", expand=True)

    # Minimal horizontal scrollbar — 5 px tall, rounded thumb, no arrows
    _TH_H = 5
    _th_sb = tk.Canvas(thumb_fr, height=_TH_H, bg=C["card"],
                       highlightthickness=0, bd=0)
    _th_sb.pack(side="bottom", fill="x", pady=(4,0))

    def _th_draw(lo=None, hi=None):
        _th_sb.delete("all")
        try: lo, hi = (float(lo), float(hi)) if lo is not None else thumb_canvas.xview()
        except: return
        if hi - lo >= 1.0: return
        w = _th_sb.winfo_width() or 1
        tx = int(lo * w); tw = max(20, int((hi - lo) * w))
        r = _TH_H // 2; col = C["sb_thumb"]
        _th_sb.create_oval(tx,0,tx+_TH_H,_TH_H,       fill=col, outline="")
        _th_sb.create_oval(tx+tw-_TH_H,0,tx+tw,_TH_H, fill=col, outline="")
        _th_sb.create_rectangle(tx+r,0,tx+tw-r,_TH_H,  fill=col, outline="")

    _th_drag = {}
    def _th_press(e): _th_drag["x"]=e.x; _th_drag["lo"]=thumb_canvas.xview()[0]
    def _th_move(e):
        w=_th_sb.winfo_width() or 1; d=(e.x-_th_drag["x"])/w
        thumb_canvas.xview_moveto(_th_drag["lo"]+d); _th_draw()
    _th_sb.bind("<ButtonPress-1>", _th_press)
    _th_sb.bind("<B1-Motion>",     _th_move)
    _th_sb.bind("<Configure>",     lambda e: _th_draw())
    thumb_canvas.configure(xscrollcommand=_th_draw)
    thumb_inner = tk.Frame(thumb_canvas, bg=C["card"])
    thumb_window = thumb_canvas.create_window((0,0), window=thumb_inner, anchor="nw")
    def on_thumb_configure(e):
        thumb_canvas.configure(scrollregion=thumb_canvas.bbox("all"))
    thumb_inner.bind("<Configure>", on_thumb_configure)

    # ── main sketch preview ──
    _prev_card = RoundedCard(right, fill=C["card2"], outline=C["stroke"], radius=22, pad=8)
    _prev_card.grid(row=2, column=0, sticky="nsew")
    _prev_card.inner.columnconfigure(0, weight=1)
    # Keep only the sketch pane row expandable. If row 0 also has weight,
    # the title row can take the preview height and the sketch becomes hidden.
    _prev_card.inner.rowconfigure(0, weight=0)
    _prev_card.inner.rowconfigure(1, weight=1)
    _prev_card.inner.rowconfigure(2, weight=0)
    prev_fr = _prev_card.inner

    # Card header label
    tk.Label(prev_fr, text="Sketch Preview", bg=C["card2"], fg=C["accent"],
             font=("Segoe UI",8,"bold")).grid(row=0, column=0, sticky="w", padx=(2,0), pady=(0,5))

    pane = tk.PanedWindow(prev_fr, orient="horizontal", bg=C["card2"],
                          sashwidth=6, sashrelief="flat", bd=0, opaqueresize=True)
    pane.grid(row=1, column=0, sticky="nsew", pady=(2, 2))

    canvas = tk.Canvas(pane, bg=C["card3"], highlightthickness=0,
                       bd=0, width=560, height=340)
    pane.add(canvas, stretch="always")
    canvas.create_text(280, 170, text="Sketch preview will appear here",
                       fill=C["muted"], font=("Segoe UI", 11, "bold"))

    # Info panel on the right of the sketch
    _info_card = RoundedCard(pane, fill=C["card"], outline=C["stroke_soft"], radius=18, pad=8)
    pane.add(_info_card, stretch="never", width=172)
    info_fr = _info_card.inner
    info_fr.columnconfigure(0, weight=1)
    info_rows = [("Bar Mark","idx"),("Type","bar_type"),("Diameter","diameter"),
                 ("No. Elements","nb_elem"),("No. Steel","nb_steel"),
                 ("Total Qty","nb_total"),("Total Length","total_len"),
                 ("Unit Weight","unit_wt"),("Total Weight","total_wt"),
                 ("Mandrin","mandrin")]
    info_labels = {}
    for i,(lbl,key) in enumerate(info_rows):
        tk.Label(info_fr, text=lbl, bg=C["card"], fg=C["muted"],
                 font=("Segoe UI",7), anchor="w").grid(row=i*2, column=0, sticky="w", pady=(4,0))
        vl = tk.Label(info_fr, text="—", bg=C["card"], fg=C["accent"],
                      font=("Segoe UI",9,"bold"), anchor="w")
        vl.grid(row=i*2+1, column=0, sticky="ew")
        info_labels[key] = vl

    # Nav bar
    nav_fr = tk.Frame(prev_fr, bg=C["card2"])
    nav_fr.grid(row=2, column=0, sticky="ew", pady=(8,0))
    nav_fr.columnconfigure(1, weight=1)
    RoundedButton(nav_fr, text="◀ Prev", command=lambda: render_preview(ps["idx"]-1), radius=12, padx=12, pady=6).grid(row=0,column=0,padx=(0,8))
    nav_label = tk.Label(nav_fr, text="No file loaded", bg=C["card2"],
                         fg=C["muted"], font=("Segoe UI",8), anchor="center")
    nav_label.grid(row=0, column=1, sticky="ew")
    RoundedButton(nav_fr, text="Next ▶", command=lambda: render_preview(ps["idx"]+1), radius=12, padx=12, pady=6).grid(row=0,column=2,padx=(8,0))

    root.bind("<Left>",  lambda e: render_preview(ps["idx"]-1))
    root.bind("<Right>", lambda e: render_preview(ps["idx"]+1))

    # ══════════════════════════════════════════════════════════════════════
    # PREVIEW STATE & RENDERING
    # ══════════════════════════════════════════════════════════════════════
    ps = {"bars":[],"idx":0,"wmf_map":{},"photo":None,"thumb_photos":[]}

    def render_preview(idx):
        if not ps["bars"]: return
        idx = max(0, min(idx, len(ps["bars"])-1))
        ps["idx"] = idx
        bar  = ps["bars"][idx]
        dims = bar.get("dims", {})
        dia  = bar.get("diameter", 0)
        dc   = dia_color(dia)
        qty  = bar.get("nb_total", 0)
        tlen = bar.get("total_len", 0)
        uwt  = bar_weight(dia, tlen, 1)
        twt  = bar_weight(dia, tlen, qty)
        has_wmf = bar.get("src_row",-1) in ps["wmf_map"]

        nav_label.configure(
            text=f"Bar {bar.get('idx','')}  –  {bar.get('bar_type','')}  │  "
                 f"{'[WMF ✓]' if has_wmf else '[generated]'}  │  {idx+1} / {len(ps['bars'])}")

        # Update info panel
        info_labels["idx"].configure(      text=str(bar.get("idx","")),       fg=dc)
        info_labels["bar_type"].configure( text=str(bar.get("bar_type","")),  fg=dc)
        info_labels["diameter"].configure( text=f"T{dia}" if dia else "—",    fg=dc)
        info_labels["nb_elem"].configure(  text=str(bar.get("nb_elem","")))
        info_labels["nb_steel"].configure( text=str(bar.get("nb_steel","")))
        info_labels["nb_total"].configure( text=str(qty))
        info_labels["total_len"].configure(text=f"{tlen} mm" if tlen else "—")
        info_labels["unit_wt"].configure(  text=f"{uwt:.3f} kg" if uwt else "—")
        info_labels["total_wt"].configure( text=f"{twt:.2f} kg" if twt else "—")
        info_labels["mandrin"].configure(  text=str(bar.get("mandrin","")) or "—")

        # Update current stats bar
        stat_vals["type"].configure(  text=bar.get("bar_type","—"))
        stat_vals["length"].configure(text=f"{tlen} mm" if tlen else "—")
        stat_vals["qty"].configure(   text=str(qty))
        stat_vals["weight"].configure(text=f"{twt:.2f} kg" if twt else "—")

        # Scroll thumbnail strip to current
        if ps["thumb_photos"]:
            total_w = len(ps["bars"]) * (THUMB_W+4)
            frac = idx / max(len(ps["bars"])-1, 1)
            thumb_canvas.xview_moveto(max(0, frac - 0.3))

        # Draw sketch
        cw = max(canvas.winfo_width(),  400)
        ch = max(canvas.winfo_height(), 200)
        canvas.delete("all")
        canvas.configure(bg=C["card3"])

        try:
            from PIL import Image, ImageTk, ImageFilter
            buf = draw_sketch(dims, total_len=tlen)
            if buf:
                raw = Image.open(buf).convert("RGBA")
                raw = _trim_transparent_pil_image(raw, pad_px=12)
                # Tint lines with diameter color
                r,g,b = int(dc[1:3],16), int(dc[3:5],16), int(dc[5:7],16)
                data = raw.load()
                for py in range(raw.height):
                    for px in range(raw.width):
                        pr,pg,pb,pa = data[px,py]
                        if pa > 10 and pr > 100:  # red pixels -> recolor
                            data[px,py] = (r,g,b,pa)
                raw.thumbnail((cw-32, ch-32), Image.LANCZOS)
                bg = Image.new("RGBA",(cw,ch),(
                    int(C["card3"][1:3],16),
                    int(C["card3"][3:5],16),
                    int(C["card3"][5:7],16),255))
                bg.paste(raw,((cw-raw.width)//2,(ch-raw.height)//2), raw)
                photo = ImageTk.PhotoImage(bg)
                ps["photo"] = photo
                canvas.create_image(0, 0, anchor="nw", image=photo)
                if has_wmf:
                    canvas.create_rectangle(cw-96,4,cw-4,20,fill=C["card"],outline=C["green"])
                    canvas.create_text(cw-8,12,anchor="e",
                                       text="⚡ WMF source",fill=C["green"],font=("Segoe UI",7))
            else:
                canvas.create_text(cw//2,ch//2,
                    text="Straight bar  —  no sketch",
                    fill=C["muted"], font=("Segoe UI",11))
        except Exception as ex:
            canvas.create_text(cw//2,ch//2,text=f"Preview unavailable\n{ex}",
                               fill=C["muted"],font=("Segoe UI",9))

    def on_resize(e):
        if ps["bars"]: root.after(60, lambda: render_preview(ps["idx"]))
    canvas.bind("<Configure>", on_resize)

    def build_thumbnails():
        for w in thumb_inner.winfo_children(): w.destroy()
        ps["thumb_photos"] = []
        try:
            from PIL import Image, ImageTk, ImageDraw
        except: return
        for i, bar in enumerate(ps["bars"]):
            dims = bar.get("dims",{})
            dia  = bar.get("diameter",0)
            dc   = dia_color(dia)
            r,g,b= int(dc[1:3],16),int(dc[3:5],16),int(dc[5:7],16)
            bg_hex = C["card2"]
            bg_rgb = (int(bg_hex[1:3],16),int(bg_hex[3:5],16),int(bg_hex[5:7],16))

            bg_img = Image.new("RGBA",(THUMB_W,THUMB_H),bg_rgb+(255,))
            buf = draw_sketch(dims, total_len=bar.get("total_len", 0))
            if buf:
                raw = Image.open(buf).convert("RGBA")
                raw = _trim_transparent_pil_image(raw, pad_px=8)
                data = raw.load()
                for py in range(raw.height):
                    for px in range(raw.width):
                        pr,pg,pb,pa = data[px,py]
                        if pa>10 and pr>100: data[px,py]=(r,g,b,pa)
                raw.thumbnail((THUMB_W-8, THUMB_H-8), Image.LANCZOS)
                bg_img.paste(raw,((THUMB_W-raw.width)//2,(THUMB_H-raw.height)//2),raw)
            # Color indicator strip at bottom
            draw = ImageDraw.Draw(bg_img)
            draw.rectangle([0,THUMB_H-4,THUMB_W,THUMB_H], fill=(r,g,b,255))

            photo = ImageTk.PhotoImage(bg_img)
            ps["thumb_photos"].append(photo)

            idx_copy = i
            fr = tk.Frame(thumb_inner, bg=C["card2"], padx=1, pady=1, cursor="hand2")
            fr.pack(side="left", padx=2, pady=4)
            lbl = tk.Label(fr, image=photo, bg=C["card2"], relief="flat", bd=0)
            lbl.pack()
            tk.Label(fr, text=str(bar.get("idx",i+1)), bg=C["card2"],
                     fg=dc, font=("Segoe UI",7)).pack()
            def on_click(e, ix=idx_copy):
                render_preview(ix)
            lbl.bind("<Button-1>", on_click)
            fr.bind("<Button-1>",  on_click)

    def load_preview(path):
        try:
            bars_df = parse_nomenclature(path)
            sketch_map = extract_source_sketches(path)
            bars = bars_df.to_dict("records")
            ps["bars"] = bars; ps["wmf_map"] = sketch_map; ps["idx"] = 0

            dias  = sorted(set(int(b.get("diameter",0)) for b in bars if b.get("diameter",0)))
            total_tons = sum(bar_weight(b.get("diameter",0),
                                        b.get("total_len",0),
                                        b.get("nb_total",0))
                             for b in bars) / 1000

            def upd():
                stat_vals["bars"].configure( text=str(len(bars)))
                stat_vals["dias"].configure( text="  ".join(f"T{d}" for d in dias))
                stat_vals["tons"].configure( text=f"{total_tons:.3f} t")
                build_thumbnails()
                render_preview(0)
            root.after(0, upd)
        except Exception as ex:
            root.after(0, lambda: nav_label.configure(text=f"Error: {ex}"))

    # ══════════════════════════════════════════════════════════════════════
    # RESTORE + ACTIONS
    # ══════════════════════════════════════════════════════════════════════

    def _refresh_sidebar_bg():
        _sb_shell.configure(bg=C["sidebar"])
        _sb_canvas.configure(bg=C["sidebar"])
        _sb_bar.configure(bg=C["sidebar"])
        sidebar.configure(bg=C["sidebar"])
        _sb_draw_thumb()
        right.configure(bg=C["bg"])

    def persist():
        # Only explicitly saved header presets become future-batch defaults.
        # Unsaved current header edits stay valid for the current session/batch
        # but are intentionally not persisted on close.
        fixed_presets = {}
        for _tpl in OUTPUT_TEMPLATES:
            saved = header_defaults_by_template.get(_tpl, {})
            if isinstance(saved, dict):
                fixed_presets[_tpl] = {
                    _tpl: {
                        "type": "non_unique_header",
                        "template": _tpl,
                        "non_unique": {k: str(saved.get(k, "") or "") for k in HEADER_PRESET_KEYS}
                    }
                }

        active_tpl = output_template_var.get().upper()
        active_saved = _saved_header_values_for_template(active_tpl)
        config_data = {
            "presets_by_template": fixed_presets,
            "last_preset_by_template": {tpl: tpl for tpl in OUTPUT_TEMPLATES},
            # Legacy compatibility: older builds can still see OPERA as one preset.
            "presets": fixed_presets.get("OPERA", {}),
            "excel_preview_sketches": preview_excel_var.get(),
            "fit_sketches_to_cell": fit_sketches_to_cell_var.get(),
            "output_template": output_template_var.get(),
            "header_defaults_by_template": header_defaults_by_template,
        }
        # Top-level values mirror the SAVED preset, never unsaved current edits.
        config_data.update(active_saved)
        save_config(config_data)

    # Propagate mousewheel to sidebar scroll from any child widget
    def _bind_mousewheel_recursive(widget):
        widget.bind("<MouseWheel>", _sb_mousewheel, add="+")
        widget.bind("<Button-4>",   _sb_mousewheel, add="+")
        widget.bind("<Button-5>",   _sb_mousewheel, add="+")
        for child in widget.winfo_children():
            _bind_mousewheel_recursive(child)
    root.after(200, lambda: _bind_mousewheel_recursive(sidebar))

    root.protocol("WM_DELETE_WINDOW", lambda:(persist(),root.destroy()))

    root.update_idletasks()
    sw,sh = root.winfo_screenwidth(), root.winfo_screenheight()
    w = cfg.get("win_w", 1200); h = cfg.get("win_h", 700)
    root.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
    root.mainloop()

# ── entry point ──────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(
        description="BBS Transformer by JK — batch Armabeton XLS/XLSX conversion",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  Batch (explicit files):
    python bbs_transformer.py --batch src1.xls src2.xls --outdir ./output

  Batch (folder scan):
    python bbs_transformer.py --folder ./nomenclatures --outdir ./output
""",
    )
    parser.add_argument("files", nargs="*",
                        help="Source .xls/.xlsx file(s) for batch conversion.")
    parser.add_argument("--batch", action="store_true",
                        help="Treat all positional args as source files (batch mode).")
    parser.add_argument("--folder", metavar="DIR",
                        help="Scan a folder for .xls/.xlsx files and batch-convert all.")
    parser.add_argument("--outdir", metavar="DIR",
                        help="Output directory for batch mode (default: same as source).")
    parser.add_argument("--preview-sketches-excel", action="store_true",
                        help="Write generated preview sketches into Excel instead of source WMF sketches; fitted/centered in SKETCH cells.")
    parser.add_argument("--source-sketches-excel", action="store_true",
                        help="Use original source WMF sketches when available (default).")
    parser.add_argument("--fit-sketches-to-cell", "--exact-fit-sketches", action="store_true",
                        help="Stretch sketches to exactly fill each SKETCH cell instead of centered aspect-ratio fit.")
    parser.add_argument("--template", choices=OUTPUT_TEMPLATES, default="OPERA",
                        help="Output BBS template: OPERA (current) or EVL (Exclusive Viewing Lounge).")
    # Header fields
    parser.add_argument("--project",    default="", metavar="TEXT")
    parser.add_argument("--bbs-name",   default="", metavar="TEXT")
    parser.add_argument("--bbs-no",     default="", metavar="TEXT")
    parser.add_argument("--sd-no",      default="", metavar="TEXT")
    parser.add_argument("--office",     default="", metavar="TEXT")
    parser.add_argument("--bbs-rev",    default="00", metavar="REV")
    parser.add_argument("--sd-rev",     default="00", metavar="REV")
    parser.add_argument("--prepared-by",default="",  metavar="INITIALS")
    parser.add_argument("--checked-by", default="",  metavar="INITIALS")

    args = parser.parse_args()

    hdr = {
        "project_name": args.project,
        "bbs_name":     args.bbs_name,
        "bbs_no":       args.bbs_no,
        "sd_no":        args.sd_no,
        "office":       args.office,
        "bbs_rev":      args.bbs_rev,
        "sd_rev":       args.sd_rev,
        "prepared_by":  args.prepared_by,
        "checked_by":   args.checked_by,
    }

    # ── batch mode ──
    srcs = list(args.files)

    if args.folder:
        folder = args.folder
        if not os.path.isdir(folder):
            print(f"Error: --folder path not found: {folder}", file=sys.stderr)
            sys.exit(1)
        found = [os.path.join(folder, f) for f in os.listdir(folder)
                 if f.lower().endswith((".xls", ".xlsx")) and not f.startswith("~$")]
        srcs.extend(found)
        print(f"Found {len(found)} file(s) in {folder}")

    if not srcs:
        # No files and no folder → launch GUI
        launch_gui()
        sys.exit(0)

    outdir = args.outdir
    if outdir and not os.path.isdir(outdir):
        os.makedirs(outdir, exist_ok=True)
        print(f"Created output folder: {outdir}")

    jobs = []
    for src in srcs:
        if outdir:
            dst = os.path.join(outdir,
                               os.path.splitext(os.path.basename(src))[0] + "_BBS.xlsx")
        else:
            dst = os.path.splitext(src)[0] + "_BBS.xlsx"
        jobs.append({"src": src, "dst": dst, "hdr": {}})

    print(f"\nBatch: {len(jobs)} file(s) to convert")
    print("-" * 50)

    def cli_pct(job_idx, n_jobs, file_pct, msg):
        print(f"  [{file_pct:3d}%] {msg}")

    results = batch_convert(jobs, hdr_defaults=hdr,
                            progress_cb=cli_pct,
                            log_cb=lambda m: print(m),
                            use_preview_sketches_for_excel=args.preview_sketches_excel,
                            fit_sketches_to_cell=args.fit_sketches_to_cell,
                            output_template=args.template,
                            evl_template_path=None)

    n_ok  = sum(r["ok"] for r in results)
    n_err = len(results) - n_ok
    sys.exit(0 if n_err == 0 else 1)
