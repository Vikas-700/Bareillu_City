"""PDF export for the Bareilly dashboard (needs: pip install reportlab).

Every function takes plain Python data (dicts / lists / strings) and returns PDF bytes.
Layouts are deliberately dense (small type, side-by-side columns, multi-block tables)
so each export uses as few pages as possible.

Fonts: Windows' Nirmala UI is used when found (Latin + Hindi). To force a font,
put regular.ttf and bold.ttf in a "fonts" folder next to this file.
"""
from __future__ import annotations

import io
import math
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Flowable, KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

INK = colors.HexColor("#0F1B2D")
MUTED = colors.HexColor("#5B6778")
LINE = colors.HexColor("#D9E0E8")
ACCENT = colors.HexColor("#C2570C")
BLUE = colors.HexColor("#1F4E79")
SOFT = colors.HexColor("#F4F7FA")
SOFT_ACCENT = colors.HexColor("#FCEBDD")
TRACK = colors.HexColor("#E8EDF3")
PALETTE = [colors.HexColor(c) for c in ("#C2570C", "#1F4E79", "#0E7C66", "#7C3AED", "#B45309", "#0369A1")]

MARGIN = 11 * mm


# ------------------------------------------------------------------
# Fonts
# ------------------------------------------------------------------
FONT, FONT_B, _UNICODE = "Helvetica", "Helvetica-Bold", False
HINDI_OK = False          # True when the chosen font has Devanagari letters
FONT_FILE = ""            # which font file was chosen (shown in the app if Hindi is missing)

try:  # reportlab uses this (when installed) to join Hindi letters and matras correctly
    import uharfbuzz  # noqa: F401
    SHAPING_OK = hasattr(TTFont, "shapable")  # older reportlab versions cannot shape at all
except Exception:  # noqa: BLE001
    SHAPING_OK = False

try:
    import reportlab
    RL_VERSION = reportlab.Version
except Exception:  # noqa: BLE001
    RL_VERSION = "?"


def _has_hindi(font_name):
    try:
        glyphs = pdfmetrics.getFont(font_name).face.charToGlyph
        return 0x0905 in glyphs and 0x41 in glyphs  # Hindi "अ" and Latin "A" both present
    except Exception:  # noqa: BLE001
        return False


def _register(reg, bold):
    """Register `reg`/`bold` as UI / UI-Bold. Returns True if it worked."""
    try:
        is_ttc = reg.suffix.lower() == ".ttc"
        pdfmetrics.registerFont(TTFont("UI", str(reg), **({"subfontIndex": 0} if is_ttc else {})))
        if bold.exists():
            pdfmetrics.registerFont(TTFont("UI-Bold", str(bold), **({"subfontIndex": 0} if bold.suffix.lower() == ".ttc" else {})))
            return True
        if is_ttc:  # one collection file: look for its bold member
            for i in range(1, 6):
                try:
                    pdfmetrics.registerFont(TTFont("UI-Bold", str(reg), subfontIndex=i))
                except Exception:  # noqa: BLE001
                    break
                if "bold" in str(pdfmetrics.getFont("UI-Bold").face.name).lower():
                    return True
        pdfmetrics.registerFont(TTFont("UI-Bold", str(reg), **({"subfontIndex": 0} if is_ttc else {})))
        return True
    except Exception:  # noqa: BLE001  (bad / unsupported font file)
        return False


def _setup_fonts():
    """Prefer a font with Hindi letters; otherwise any Unicode font; otherwise Helvetica."""
    global FONT, FONT_B, _UNICODE, HINDI_OK, FONT_FILE
    here = Path(__file__).resolve().parent / "fonts"
    win = Path(r"C:\Windows\Fonts")
    pairs = [
        (here / "regular.ttf", here / "bold.ttf"),
        (win / "Nirmala.ttf", win / "NirmalaB.ttf"),
        (win / "Nirmala.ttc", win / "NirmalaB.ttc"),
        (win / "mangal.ttf", win / "mangalb.ttf"),
        (win / "Kokila.ttf", win / "Kokilab.ttf"),
        (win / "Aparaj.ttf", win / "Aparajb.ttf"),
        (Path("/usr/share/fonts/truetype/noto/NotoSansDevanagari-Regular.ttf"),
         Path("/usr/share/fonts/truetype/noto/NotoSansDevanagari-Bold.ttf")),
        (win / "segoeui.ttf", win / "segoeuib.ttf"),
        (win / "arial.ttf", win / "arialbd.ttf"),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
        (Path("/Library/Fonts/Arial Unicode.ttf"), Path("/Library/Fonts/Arial Unicode.ttf")),
    ]
    first_ok = None
    for reg, bold in pairs:
        if not reg.exists() or not _register(reg, bold):
            continue
        if _has_hindi("UI"):
            FONT, FONT_B, _UNICODE, HINDI_OK, FONT_FILE = "UI", "UI-Bold", True, True, str(reg)
            return
        if first_ok is None:
            first_ok = (reg, bold)
    if first_ok and _register(*first_ok):  # no Hindi font anywhere: keep a Latin Unicode font
        FONT, FONT_B, _UNICODE, FONT_FILE = "UI", "UI-Bold", True, str(first_ok[0])


_setup_fonts()


def _styles(k=1.0):
    def ps(name, **kw):
        kw.setdefault("fontName", FONT)
        kw.setdefault("textColor", INK)
        kw.setdefault("shaping", 1)  # joins Hindi letters/matras (needs uharfbuzz; ignored if missing)
        kw["fontSize"] = kw["fontSize"] * k
        kw["leading"] = kw["leading"] * k
        return ParagraphStyle(name, **kw)

    return {
        "title": ps("title", fontName=FONT_B, fontSize=15, leading=18, textColor=colors.white),
        "subtitle": ps("subtitle", fontSize=8.5, leading=11, textColor=colors.HexColor("#B8C4D4")),
        "sec": ps("sec", fontName=FONT_B, fontSize=7.8, leading=10, textColor=BLUE),
        "cell": ps("cell", fontSize=7.2, leading=10.2),
        "cellr": ps("cellr", fontSize=7.2, leading=10.2, alignment=TA_RIGHT),
        "cellb": ps("cellb", fontName=FONT_B, fontSize=7.2, leading=10.2),
        "cellbr": ps("cellbr", fontName=FONT_B, fontSize=7.2, leading=10.2, alignment=TA_RIGHT),
        "key": ps("key", fontSize=7.2, leading=10.2, textColor=MUTED),
        "val": ps("val", fontName=FONT_B, fontSize=7.4, leading=10.4, alignment=TA_RIGHT),
        "th": ps("th", fontName=FONT_B, fontSize=6.8, leading=8.2, textColor=MUTED),
        "thr": ps("thr", fontName=FONT_B, fontSize=6.8, leading=8.2, textColor=MUTED, alignment=TA_RIGHT),
        "tv": ps("tv", fontName=FONT_B, fontSize=13, leading=15),
        "tl": ps("tl", fontSize=6.8, leading=8.2, textColor=MUTED),
        "party": ps("party", fontName=FONT_B, fontSize=11, leading=13, textColor=ACCENT),
        "remark": ps("remark", fontSize=8, leading=13, spaceBefore=3),
        "muted": ps("muted", fontSize=7.4, leading=9, textColor=MUTED),
    }


K = 1.0          # current font scale (set per export by _build)
ST = _styles(K)


def _use_scale(k):
    global K, ST
    K = k
    ST = _styles(k)


# ------------------------------------------------------------------
# Small building blocks
# ------------------------------------------------------------------
def clean(v, default="-"):
    if v is None:
        return default
    s = str(v).strip()
    if s.lower() in ("", "nan", "none", "nat", "not available"):
        return default
    if not _UNICODE:
        s = s.encode("latin-1", "replace").decode("latin-1")
    return s


def para(v, style="cell", default="-"):
    return Paragraph(escape(clean(v, default)), ST[style])


def na(text="Data not available"):
    return Paragraph(escape(text), ST["muted"])


def section(title, width):
    t = Table([[Paragraph(escape(clean(title, "").upper()), ST["sec"])]], colWidths=[width])
    t.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -1), 1.2, ACCENT),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 7 * K), ("BOTTOMPADDING", (0, 0), (-1, -1), 2 * K),
    ]))
    return t


def header(title, subtitle, width):
    rows = [[Paragraph(escape(clean(title, "")), ST["title"])]]
    if clean(subtitle, ""):
        rows.append([Paragraph(escape(clean(subtitle, "")), ST["subtitle"])])
    t = Table(rows, colWidths=[width])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), INK),
        ("LINEBELOW", (0, -1), (-1, -1), 3, ACCENT),
        ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, 0), 8 * K), ("BOTTOMPADDING", (0, -1), (-1, -1), 8 * K),
        ("TOPPADDING", (0, 1), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -2), 1),
    ]))
    return t


def tiles(items, width):
    items = [(l, v) for l, v in items]
    if not items:
        return Spacer(1, 1)
    n = len(items)
    cells = [[[Paragraph(escape(clean(v, "-")), ST["tv"]), Paragraph(escape(clean(l, "")), ST["tl"])] for l, v in items]]
    t = Table(cells, colWidths=[width / n] * n)
    style = [
        ("BOX", (0, 0), (-1, -1), 0.6, LINE), ("INNERGRID", (0, 0), (-1, -1), 0.6, LINE),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("LEFTPADDING", (0, 0), (-1, -1), 7 * K), ("TOPPADDING", (0, 0), (-1, -1), 5 * K), ("BOTTOMPADDING", (0, 0), (-1, -1), 5 * K),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]
    for i in range(n):
        style.append(("LINEABOVE", (i, 0), (i, 0), 2.4, PALETTE[i % len(PALETTE)]))
    t.setStyle(TableStyle(style))
    return t


def kv_table(pairs, width, key_share=0.42):
    pairs = [(k, v) for k, v in pairs]
    if not pairs:
        return na()
    kw = width * key_share
    t = Table([[para(k, "key"), para(v, "val")] for k, v in pairs], colWidths=[kw, width - kw])
    t.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -2), 0.4, LINE),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 2.2 * K), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.2 * K),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    return t


def grid_table(head, rows, widths, right_cols=(), total=False, hl_first=False, repeat=True, pad=1.8):
    """Compact table. Cells may be text or flowables. `total` styles the last row as a total row."""
    def cell(v, col, bold=False):
        if isinstance(v, Flowable):
            return v
        style = ("cellb" if bold else "cell") if col not in right_cols else ("cellbr" if bold else "cellr")
        return para(v, style)

    data = [[para(h, "thr" if i in right_cols else "th", "") for i, h in enumerate(head)]]
    for ri, r in enumerate(rows):
        last = total and ri == len(rows) - 1
        data.append([cell(v, ci, last) for ci, v in enumerate(r)])
    t = Table(data, colWidths=widths, repeatRows=1 if repeat else 0)
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), TRACK),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, SOFT]),
        ("LINEBELOW", (0, 0), (-1, -1), 0.3, LINE),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), pad * K), ("BOTTOMPADDING", (0, 0), (-1, -1), pad * K),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]
    if total and rows:
        style += [("LINEABOVE", (0, -1), (-1, -1), 1, INK), ("BACKGROUND", (0, -1), (-1, -1), SOFT_ACCENT)]
    if hl_first and rows:
        style.append(("BACKGROUND", (0, 1), (-1, 1), SOFT_ACCENT))
    t.setStyle(TableStyle(style))
    return t


def block_table(head, rows, widths, n_blocks, per_block, total_w, right_cols=(), total_row=None, gap=4 * mm):
    """Split a long table into side-by-side blocks so it uses fewer pages."""
    if not rows:
        return na()
    per_block = max(1, per_block)
    cw = total_w / n_blocks
    scale = (cw - gap) / float(sum(widths))
    widths = [w * scale for w in widths]
    chunks = [rows[i:i + per_block] for i in range(0, len(rows), per_block)]
    if total_row is not None:
        chunks[-1] = chunks[-1] + [total_row]
    outer = []
    for i in range(0, len(chunks), n_blocks):
        group = []
        for j, chunk in enumerate(chunks[i:i + n_blocks]):
            is_last = total_row is not None and (i + j) == len(chunks) - 1
            group.append(grid_table(head, chunk, widths, right_cols, total=is_last, pad=0.9))
        group += [""] * (n_blocks - len(group))
        outer.append(group)
    t = Table(outer, colWidths=[cw] * n_blocks)
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    return t


def two_col(left, right, col_w, gap=6 * mm):
    t = Table([[left, "", right]], colWidths=[col_w, gap, col_w])
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    return t


class Bars(Flowable):
    """Horizontal bar chart: label, bar, value."""

    def __init__(self, items, width, limit=10, row_h=None, label_share=0.40, highlight_first=True):
        super().__init__()
        self.items = [(clean(l, "-"), float(v)) for l, v in list(items)[:limit]]
        self.width = width
        row_h = row_h or 11.5 * K
        self.k = K
        self.row_h = row_h
        self.label_w = width * label_share
        self.highlight_first = highlight_first
        self.height = row_h * len(self.items)

    def wrap(self, aw, ah):
        return self.width, self.height

    def _fit(self, text, font, size, max_w):
        if pdfmetrics.stringWidth(text, font, size) <= max_w:
            return text
        while text and pdfmetrics.stringWidth(text + "..", font, size) > max_w:
            text = text[:-1]
        return text + ".."

    def draw(self):
        c = self.canv
        peak = max([v for _, v in self.items] + [1.0])
        k = self.k
        val_w = 38 * k
        bar_x = self.label_w
        bar_w = self.width - self.label_w - val_w - 4
        for i, (label, v) in enumerate(self.items):
            y = self.height - (i + 1) * self.row_h + 2.5 * k
            c.setFillColor(INK)
            c.setFont(FONT, 7.2 * k)
            c.drawString(0, y + 0.8 * k, self._fit(label, FONT, 7.2 * k, self.label_w - 5))
            c.setFillColor(TRACK)
            c.roundRect(bar_x, y, bar_w, 6 * k, 3 * k, stroke=0, fill=1)
            c.setFillColor(ACCENT if (i == 0 and self.highlight_first) else BLUE)
            c.roundRect(bar_x, y, max(bar_w * v / peak, 2), 6 * k, 3 * k, stroke=0, fill=1)
            c.setFillColor(INK)
            c.setFont(FONT_B, 7.2 * k)
            c.drawRightString(self.width, y + 0.8 * k, f"{int(round(v)):,}")


def bars(items, width, **kw):
    items = [(l, v) for l, v in items]
    return Bars(items, width, **kw) if items else na()


def share_rows(items, extra=None):
    """items [(label, value)] -> rows [#, label, votes, share%, (extra)]"""
    total = max(sum(v for _, v in items), 1)
    out = []
    for n, (label, v) in enumerate(items, 1):
        row = [str(n), label, f"{int(v):,}", f"{v / total * 100:.1f}%"]
        if extra is not None:
            row.append(str(extra.get(label, "-")))
        out.append(row)
    return out


# ------------------------------------------------------------------
# Document plumbing
# ------------------------------------------------------------------
def _footer(canvas, doc):
    canvas.saveState()
    w, _ = doc.pagesize
    canvas.setStrokeColor(LINE)
    canvas.line(doc.leftMargin, 10 * mm, w - doc.rightMargin, 10 * mm)
    canvas.setFont(FONT, 6.5)
    canvas.setFillColor(MUTED)
    canvas.drawString(doc.leftMargin, 6.8 * mm,
                      f"Bareilly City Vidhan Sabha - Data Analysis Dashboard   |   Generated {datetime.now():%d-%m-%Y %H:%M}")
    canvas.drawRightString(w - doc.rightMargin, 6.8 * mm, f"Page {doc.page}")
    canvas.restoreState()


def _build_once(make_story, size, title):
    """Try the dense side-by-side layout first; if a block is too tall, fall back to a stacked layout.
    Returns (pdf_bytes, page_count)."""
    last_error = None
    for dense in (True, False):
        buf = io.BytesIO()
        doc = SimpleDocTemplate(
            buf, pagesize=size, leftMargin=MARGIN, rightMargin=MARGIN,
            topMargin=MARGIN, bottomMargin=14 * mm, title=title, author="Bareilly City Vidhan Sabha Dashboard",
        )
        try:
            doc.build(make_story(dense, size[0] - 2 * MARGIN), onFirstPage=_footer, onLaterPages=_footer)
            return buf.getvalue(), doc.page
        except Exception as exc:  # noqa: BLE001
            last_error = exc
    raise last_error


def _build(make_story, size, title, scales=()):
    """Build at normal size, then use the LARGEST font scale in `scales` (biggest first)
    that does not need more pages than normal size."""
    _use_scale(1.0)
    best, pages0 = _build_once(make_story, size, title)
    try:
        for k in scales:
            _use_scale(k)
            try:
                data, pages = _build_once(make_story, size, title)
            except Exception:  # noqa: BLE001
                continue
            if pages <= pages0:
                return data
        return best
    finally:
        _use_scale(1.0)


# Biggest first. Raise the first number for even larger text (it is skipped if it would add pages).
FIT_BOOTH = (2.1, 1.95, 1.8, 1.65, 1.5, 1.4, 1.3, 1.2, 1.1)
FIT_WARD = (1.3, 1.2, 1.1, 1.05)
FIT_OVERVIEW = (1.3, 1.2, 1.1, 1.05)


def _stack(dense, left, right, col_w, total_w, gap=6 * mm):
    """Side by side when dense, one after the other otherwise (items are lists of flowables)."""
    if dense:
        return [two_col(left, right, col_w, gap)]
    return list(left) + list(right)


# ------------------------------------------------------------------
# 1. One booth  (A4 portrait, normally 1 page)
# ------------------------------------------------------------------
def booth_pdf(d):
    def story(dense, W):
        gap = 6 * mm
        cw = (W - gap) / 2 if dense else W
        probs = [(f"Problem {i}", p) for i, p in enumerate(d.get("problems", []), 1)]
        castes = [[str(i), c] for i, c in enumerate(d.get("castes", []), 1)]
        remark = d.get("remark") or "No special comment recorded."
        left = [section("Basic booth information", cw), kv_table(d.get("basic", []), cw),
                section("Main problems", cw), kv_table(probs, cw, 0.34) if probs else na()]
        right = [section("Party influence", cw), para(d.get("party"), "party"),
                 section("Top 5 caste / community", cw),
                 grid_table(["Rank", "Caste / Community"], castes, [cw * 0.18, cw * 0.82]) if castes else na(),
                 section("Special comment", cw), para(remark, "remark")]
        s = [header(d["title"], d.get("subtitle", ""), W), Spacer(1, 4)]
        s += _stack(dense, left, right, cw, W, gap)

        team = d.get("team", [])
        s.append(section("Booth team", W))
        if team:
            rows = []
            for n, m in enumerate(team, 1):
                rows.append([str(n), m.get("role"), m.get("name"), m.get("caste"), m.get("address"), m.get("mobile")])
            widths = [W * x for x in (0.04, 0.16, 0.19, 0.14, 0.27, 0.20)]
            s.append(grid_table(["#", "Role", "Name", "Caste", "Address", "Mobile"], rows, widths,
                                hl_first=bool(d.get("has_lead"))))
        else:
            s.append(na())
        if d.get("survey"):
            s += [section("Survey details", W), kv_table(d["survey"], W * 0.5, 0.5)]
        return s

    return _build(story, A4, d["title"], FIT_BOOTH)


# ------------------------------------------------------------------
# 2. List of booths  (A4 landscape, many rows per page)
# ------------------------------------------------------------------
def booth_list_pdf(d):
    def story(dense, W):
        s = [header(d["title"], d.get("subtitle", ""), W), Spacer(1, 5)]
        rows = d.get("rows", [])
        if not rows:
            return s + [na("No booths to show.")]
        widths = [W * x for x in (0.05, 0.19, 0.14, 0.11, 0.09, 0.24, 0.18)]
        s.append(grid_table(["Booth", "Booth name", "Ward", "Zone", "Influence", "Main problems", "Top castes"],
                            [list(r) for r in rows], widths))
        return s

    return _build(story, landscape(A4), d["title"])


# ------------------------------------------------------------------
# 3. One ward  (A4 portrait, normally 1-2 pages)
# ------------------------------------------------------------------
def ward_pdf(d):
    def story(dense, W):
        gap = 6 * mm
        cw = (W - gap) / 2 if dense else W
        s = [header(d["title"], d.get("subtitle", ""), W), Spacer(1, 5), tiles(d.get("tiles", []), W), Spacer(1, 2)]

        probs = [(f"Problem {i}", p) for i, p in enumerate(d.get("problems", []), 1)]
        left = [section("Basic information", cw), kv_table(d.get("basic", []), cw),
                section("Current party", cw), para(d.get("party"), "party"),
                section("Main problems", cw), kv_table(probs, cw, 0.34) if probs else na()]

        el = d.get("election", [])
        religion = d.get("religion", [])
        castes = d.get("castes", [])
        right = [section("Election 2022 - votes by party", cw), bars(el, cw, limit=8)]
        if el:
            right.append(kv_table([("Total votes", f"{int(sum(v for _, v in el)):,}"), ("Most votes", el[0][0])], cw))
        right += [section("Religion (voters)", cw), bars(religion, cw, limit=6)]
        if castes:
            grand = max(sum(c[2] for c in castes), 1)
            top = castes[:12]
            rows = [[str(i), c[0], c[1], f"{int(c[2]):,}", f"{c[2] / grand * 100:.1f}%"] for i, c in enumerate(top, 1)]
            if len(castes) > 12:
                rest = sum(c[2] for c in castes[12:])
                rows.append(["", f"Other ({len(castes) - 12} more)", "", f"{int(rest):,}", f"{rest / grand * 100:.1f}%"])
            widths = [cw * x for x in (0.08, 0.40, 0.18, 0.19, 0.15)]
            right += [section(f"Caste / community (top 12 of {len(castes)})", cw),
                      grid_table(["#", "Caste", "Religion", "Voters", "Share"], rows, widths, right_cols=(3, 4))]
        s += _stack(dense, left, right, cw, W, gap)

        booths = d.get("booths", [])
        s.append(section(f"Booth details ({len(booths)} booths)", W))
        if booths:
            n_blocks = 3
            per = min(max(math.ceil((len(booths) + 1) / n_blocks), 1), max(int(24 / K), 4))
            tm, tf, tt = d.get("booth_total", (0, 0, 0))
            s.append(block_table(["Booth", "Male", "Female", "Total"], [list(b) for b in booths], [16, 14, 14, 16],
                                 n_blocks, per, W, right_cols=(1, 2, 3),
                                 total_row=["Total", f"{tm:,}", f"{tf:,}", f"{tt:,}"]))
        else:
            s.append(na())

        persons = d.get("persons", [])
        s.append(section("Influential persons", W))
        if persons:
            rows = [[str(i), *p] for i, p in enumerate(persons, 1)]
            widths = [W * x for x in (0.04, 0.24, 0.20, 0.17, 0.17, 0.18)]
            s.append(grid_table(["#", "Name", "Designation", "Community", "Party", "Mobile"], rows, widths))
        else:
            s.append(na())

        sat = d.get("survey_sat", [])
        s.append(KeepTogether([
            section(f"Public survey - {d.get('survey_n', 0)} responses", W),
            bars(sat, W * 0.5, limit=6) if sat else na("Open the dashboard to view individual survey responses."),
        ]))
        return s

    return _build(story, A4, d["title"], FIT_WARD)


# ------------------------------------------------------------------
# 4. All wards overview  (A4 landscape, normally 2 pages)
# ------------------------------------------------------------------
def overview_pdf(d):
    def story(dense, W):
        gap = 6 * mm
        cw = (W - gap) / 2 if dense else W
        s = [header(d["title"], d.get("subtitle", ""), W), Spacer(1, 5),
             tiles(d.get("tiles1", []), W), Spacer(1, 4), tiles(d.get("tiles2", []), W), Spacer(1, 2)]

        castes = d.get("castes", [])
        left = [section("Male vs female voters", cw), bars(d.get("gender", []), cw, limit=2),
                section("Religion-wise voters", cw), bars(d.get("religion", []), cw, limit=6),
                section("Top 10 castes / communities by voters", cw)]
        if castes:
            widths = [cw * x for x in (0.07, 0.43, 0.25, 0.25)]
            left.append(grid_table(["#", "Caste / Community", "Voters", "Share"], share_rows(castes), widths, right_cols=(2, 3)))
        else:
            left.append(na())

        el = d.get("election", [])
        right = [section("Wards by current party", cw), bars(d.get("parties", []), cw, limit=8),
                 section("Election 2022 - all wards", cw)]
        if el:
            items = [(p, v) for p, v, _ in el]
            wins = {p: w for p, _, w in el}
            widths = [cw * x for x in (0.07, 0.33, 0.22, 0.16, 0.22)]
            right.append(grid_table(["#", "Party", "Votes", "Share", "Wards won"], share_rows(items, wins), widths,
                                    right_cols=(2, 3, 4)))
        else:
            right.append(na())
        right += [section("Top 10 wards by voters", cw), bars(d.get("top_wards", []), cw, limit=10)]
        s += _stack(dense, left, right, cw, W, gap)

        wards = d.get("wards", [])
        per = min(max(math.ceil(len(wards) / 2), 1), max(int(38 / K), 6))
        s.append(KeepTogether([
            section(f"All wards ({len(wards)})", W),
            block_table(["Ward", "Name", "Booths", "Male", "Female", "Total", "Party"],
                        [list(w) for w in wards], [9, 40, 12, 16, 16, 17, 22], 2, per, W,
                        right_cols=(2, 3, 4, 5)),
        ]))
        return s

    return _build(story, landscape(A4), d["title"], FIT_OVERVIEW)