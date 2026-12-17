#!/usr/bin/env python3
"""
lao_pdf2docx — convert Lao PDFs to editable Word (.docx) with Lao Unicode repair.

Pipeline
  1. inspect   : per page, count text chars / images / fonts; flag pages whose Lao
                 vowels & tone marks were extracted badly (PUA, U+FFFD, missing).
  2. recover   : rebuild glyph-id -> Unicode for every embedded font, in layers:
                   a. the embedded font's own cmap table
                   b. glyph names  (uni0EC9, uni0EC9.small, uni0EB40EC9, u0EC9 ...)
                   c. outline matching against reference Lao fonts (system fonts
                      or --ref-font), for subset fonts with no names / no cmap
                   d. user mapping file (--map), e.g. for legacy non-Unicode fonts
  3. normalize : Lao-specific cleanup (ໍ+າ -> ຳ, tone/vowel order, duplicate marks).
  4. layout    : lines -> paragraphs, alignment, bold, font size, tables, images.
  5. write     : .docx with Lao font set on ascii/hAnsi/cs/eastAsia + lang lo-LA.
  6. verify    : JSON report + optional PNG preview of the .docx (LibreOffice).

Usage
  python lao_pdf2docx.py input.pdf [-o out.docx] [--font "Phetsarath OT"]
         [--ref-font /path/Phetsarath_OT.ttf] [--map map.json] [--keep-lines]
         [--ocr] [--preview] [--report report.json]
  python lao_pdf2docx.py input.pdf --inspect        # diagnosis only
"""
from __future__ import annotations

import argparse
import glob
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, defaultdict
from dataclasses import dataclass, field

import pymupdf as fitz  # PyMuPDF
from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, RGBColor

# ----------------------------------------------------------------------------
# Lao character classes
# ----------------------------------------------------------------------------
LAO_START, LAO_END = 0x0E80, 0x0EFF
ABOVE_VOWELS = {0x0EB1, 0x0EB4, 0x0EB5, 0x0EB6, 0x0EB7, 0x0EBB, 0x0ECD}
BELOW_VOWELS = {0x0EB8, 0x0EB9, 0x0EBC}
TONE_MARKS = {0x0EC8, 0x0EC9, 0x0ECA, 0x0ECB, 0x0ECC}
COMBINING = ABOVE_VOWELS | BELOW_VOWELS | TONE_MARKS
PRE_VOWELS = {0x0EC0, 0x0EC1, 0x0EC2, 0x0EC3, 0x0EC4}


def is_lao(ch: str) -> bool:
    return LAO_START <= ord(ch) <= LAO_END


def is_bad(ch: str) -> bool:
    """Characters that signal a broken ToUnicode mapping."""
    if not ch:
        return True
    o = ord(ch)
    return (o == 0xFFFD or o < 0x20 and ch not in "\t\n"
            or 0xE000 <= o <= 0xF8FF            # Private Use Area
            or 0xF0000 <= o)


def lao_ratio(text: str) -> float:
    letters = [c for c in text if not c.isspace()]
    return sum(is_lao(c) for c in letters) / len(letters) if letters else 0.0


# ----------------------------------------------------------------------------
# Lao normalization
# ----------------------------------------------------------------------------
def normalize_lao(s: str) -> str:
    s = s.replace("\u0ECD\u0EB2", "\u0EB3")          # nikhahit + aa -> am
    out: list[str] = []
    for ch in s:
        o = ord(ch)
        # drop exact duplicate combining marks (ສິ່່ -> ສິ່)
        if o in COMBINING and out and out[-1] == ch:
            continue
        # tone mark must come AFTER above/below vowel:  ກ່ິ -> ກິ່
        if (o in ABOVE_VOWELS or o in BELOW_VOWELS) and out and ord(out[-1]) in TONE_MARKS:
            tone = out.pop()
            out.append(ch)
            out.append(tone)
            continue
        out.append(ch)
    s = "".join(out)
    s = re.sub(r" *\t[ \t]*", "\t", s)     # keep layout tabs (left/right text on one line)
    s = re.sub(r" +", " ", s)
    return s


def invalid_sequences(s: str) -> int:
    """Combining marks that do not follow a Lao consonant / another mark."""
    bad = 0
    prev = ""
    for ch in s:
        if ord(ch) in COMBINING:
            if not prev or not is_lao(prev) or ord(prev) in PRE_VOWELS:
                bad += 1
        prev = ch
    return bad


# ----------------------------------------------------------------------------
# Glyph recovery
# ----------------------------------------------------------------------------
# Lao production names used by Noto / Phetsarath / Saysettha style fonts
LAO_GLYPH_NAMES = {
    "niggahita": "\u0ECD", "niggahitalao": "\u0ECD", "nikhahitlao": "\u0ECD",
    "maiEklao": "\u0EC8", "maiTholao": "\u0EC9", "maiTilao": "\u0ECA",
    "maiCatawalao": "\u0ECB", "maiKanlao": "\u0EB1", "maiKonlao": "\u0EBB",
    "canceLlationlao": "\u0ECC", "yamakkanlao": "\u0ECE",
}
_UNI_RE = re.compile(r"^uni((?:[0-9A-Fa-f]{4})+)$")
_U_RE = re.compile(r"^u([0-9A-Fa-f]{4,6})$")


def glyphname_to_text(name: str) -> str | None:
    if not name or name.startswith("."):
        return None
    stem = name.split(".")[0]
    if stem in LAO_GLYPH_NAMES:
        return LAO_GLYPH_NAMES[stem]
    base = name.split(".")[0].split("_")[0] if not name.startswith("uni") else name.split(".")[0]
    m = _UNI_RE.match(base)
    if m:
        hx = m.group(1)
        return "".join(chr(int(hx[i:i + 4], 16)) for i in range(0, len(hx), 4))
    m = _U_RE.match(base)
    if m:
        return chr(int(m.group(1), 16))
    # ligature names like uni0EB4_uni0EC9
    if "_" in name:
        parts = [glyphname_to_text(p) for p in name.split(".")[0].split("_")]
        if all(parts):
            return "".join(parts)
    try:
        from fontTools.agl import toUnicode
        t = toUnicode(base)
        return t or None
    except Exception:
        return None


def _outline_key(glyphset, gname) -> str | None:
    from fontTools.pens.recordingPen import DecomposingRecordingPen
    try:
        pen = DecomposingRecordingPen(glyphset)   # flatten composites
        glyphset[gname].draw(pen)
        if not pen.value:
            return None
        rounded = [(op, tuple((round(x), round(y)) for x, y in pts)) for op, pts in pen.value]
        return hashlib.md5(repr(rounded).encode()).hexdigest()
    except Exception:
        return None


def _load_font(buf: bytes, ext: str):
    """Return (glyph_order, cmap_rev, glyphset) for an embedded font buffer."""
    from fontTools.ttLib import TTFont
    if ext in ("ttf", "otf", "ttc"):
        f = TTFont(io.BytesIO(buf), lazy=True, fontNumber=0)
        order = f.getGlyphOrder()
        rev = {}
        try:
            for cp, g in (f.getBestCmap() or {}).items():
                if 0xE000 <= cp <= 0xF8FF:
                    continue
                rev.setdefault(g, chr(cp))
        except Exception:
            pass
        try:
            gs = f.getGlyphSet()
        except Exception:
            gs = None
        return order, rev, gs
    if ext == "cff":
        from fontTools.cffLib import CFFFontSet
        cs = CFFFontSet()
        cs.decompile(io.BytesIO(buf), None)
        top = cs[cs.fontNames[0]]
        order = top.charset
        return order, {}, top.CharStrings
    return None, {}, None


class RefIndex:
    """Outline-hash -> text index built from reference Lao fonts."""

    def __init__(self, paths: list[str]):
        self.map: dict[str, str] = {}
        self.sources: list[str] = []
        from fontTools.ttLib import TTFont
        for p in paths:
            try:
                f = TTFont(p, lazy=True, fontNumber=0)
                cmap = f.getBestCmap() or {}
                if not any(LAO_START <= cp <= LAO_END for cp in cmap):
                    continue
                gs = f.getGlyphSet()
                g2t = {g: chr(cp) for cp, g in cmap.items()}
                for g in f.getGlyphOrder():
                    t = g2t.get(g) or glyphname_to_text(g)
                    if not t:
                        continue
                    k = _outline_key(gs, g)
                    if k:
                        self.map.setdefault(k, t)
                self.sources.append(os.path.basename(p))
            except Exception:
                continue


def system_lao_fonts() -> list[str]:
    out = []
    try:
        r = subprocess.run(["fc-list", ":lang=lo", "file"], capture_output=True, text=True, timeout=20)
        out = [l.split(":")[0].strip() for l in r.stdout.splitlines() if l.strip()]
    except Exception:
        pass
    if sys.platform == "win32":                                          # no fontconfig on Windows
        dirs = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts"),
                os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts")]
        for d in dirs:
            for f in glob.glob(os.path.join(d, "*")):
                if f.lower().endswith((".ttf", ".otf")) and \
                        re.search(r"lao|phetsarath|saysettha|leelawui|leeluisl", os.path.basename(f), re.I):
                    out.append(f)
    out = [f for f in set(out) if "unifont" not in f.lower()]           # bitmap-style, slow
    return sorted(out, key=lambda f: (not re.search(r"lao|phetsarath|saysettha", f, re.I), f))


@dataclass
class FontMap:
    name: str
    gid2text: dict[int, str] = field(default_factory=dict)
    method: Counter = field(default_factory=Counter)

    @property
    def is_lao(self) -> bool:
        return sum(any(is_lao(c) for c in t) for t in self.gid2text.values()) >= 5


class GlyphRecovery:
    def __init__(self, doc: fitz.Document, ref: RefIndex | None, user_map: dict,
                 glyph_mode: str = "auto"):
        self.doc = doc
        self.glyph_mode = glyph_mode
        self.ref = ref
        self.user_map = user_map  # {"F70A": "ໍ", "fontname:gid": "..."}
        self.cache: dict[str, FontMap] = {}

    def for_page(self, page: fitz.Page) -> dict[str, list[FontMap]]:
        """Font name (without subset prefix) -> its font maps. Several embedded subsets can share
        one name (ABCDEF+PhetsarathOT, GHIJKL+PhetsarathOT); text spans only carry the name."""
        res: dict[str, list[FontMap]] = defaultdict(list)
        for xref, ext, ftype, basefont, *_ in page.get_fonts(full=True):
            key = basefont.split("+")[-1]
            if basefont in self.cache:
                res[key].append(self.cache[basefont])
                continue
            fm = FontMap(basefont)
            try:
                _, fext, _, buf = self.doc.extract_font(xref)
                order, rev, gs = _load_font(buf, fext) if buf else (None, {}, None)
            except Exception:
                order, rev, gs = None, {}, None
            if order:
                for gid, g in enumerate(order):
                    t = rev.get(g)
                    if t:
                        fm.method["cmap"] += 1
                    else:
                        t = glyphname_to_text(g)
                        if t:
                            fm.method["glyph-name"] += 1
                    if not t and self.ref and gs is not None:
                        k = _outline_key(gs, g)
                        t = self.ref.map.get(k) if k else None
                        if t:
                            fm.method["outline"] += 1
                    if t:
                        fm.gid2text[gid] = t
            for k, v in self.user_map.items():
                if ":" in k:
                    fn, gid = k.rsplit(":", 1)
                    if fn in basefont:
                        fm.gid2text[int(gid)] = v
            self.cache[basefont] = fm
            res[key].append(fm)
        return res


def pick_fontmap(cands: list[FontMap] | None, chars) -> FontMap | None:
    """Choose the subset whose glyph ids agree best with this span's characters."""
    if not cands:
        return None
    if len(cands) == 1:
        return cands[0]
    def score(fm):
        hit = miss = 0
        for uc, gid, *_ in chars:
            if gid < 0:
                continue
            t = fm.gid2text.get(gid)
            if t is None:
                miss += 1
            elif uc > 0 and t == chr(uc):
                hit += 1
        return hit - miss
    return max(cands, key=score)


# ----------------------------------------------------------------------------
# Extraction
# ----------------------------------------------------------------------------
@dataclass
class Glyph:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    oy: float          # baseline
    size: float
    bold: bool
    italic: bool
    color: int
    font: str


@dataclass
class Stats:
    chars: int = 0
    lao: int = 0
    bad_in: int = 0
    recovered: int = 0
    bad_left: int = 0
    invalid_seq: int = 0
    images: int = 0
    tables: int = 0
    mode: str = "text"


def extract_glyphs(page: fitz.Page, rec: GlyphRecovery, user_cp_map: dict, st: Stats) -> list[Glyph]:
    fmaps = rec.for_page(page)
    out: list[Glyph] = []
    for span in page.get_texttrace():
        if span.get("type", 0) == 3:  # invisible text (e.g. OCR layer) still useful
            pass
        fname = span["font"]
        fm = pick_fontmap(fmaps.get(fname) or next((v for k, v in fmaps.items() if fname in k or k in fname), None),
                          span["chars"])
        size = span["size"]
        flags = span.get("flags", 0)
        bold = bool(flags & 16) or "bold" in fname.lower() or span.get("type", 0) in (1, 2)
        italic = bool(flags & 2) or "italic" in fname.lower()
        col = span.get("color", (0, 0, 0))
        try:
            color = (int(col[0] * 255) << 16) | (int(col[1] * 255) << 8) | int(col[2] * 255)
        except Exception:
            color = 0
        # For Lao fonts the glyph identity (from the font itself) is more reliable than
        # ToUnicode: Word/LibreOffice often map a whole cluster ("ບົ") onto the base
        # glyph and leave mark glyphs unmapped or mapped to ASCII.
        trust_glyph = rec.glyph_mode == "always" or (
            rec.glyph_mode == "auto" and fm is not None and fm.is_lao)
        prev_key = None
        for (uc, gid, origin, bbox) in span["chars"]:
            ch = chr(uc) if uc and uc >= 0 else ""
            if trust_glyph and gid < 0:
                continue                     # tail of a multi-char ToUnicode entry
            if trust_glyph and fm and gid in fm.gid2text:
                key = (gid, round(origin[0], 2), round(origin[1], 2))
                if key == prev_key:          # extra chars of a multi-char ToUnicode entry
                    continue
                prev_key = key
                st.chars += 1
                new = fm.gid2text[gid]
                if new != ch:
                    st.recovered += 1
                    if is_bad(ch):
                        st.bad_in += 1
                out.append(Glyph(new, bbox[0], bbox[1], bbox[2], bbox[3], origin[1], size,
                                 bold, italic, color, fname))
                continue
            prev_key = None
            st.chars += 1
            if is_bad(ch):
                st.bad_in += 1
                fixed = None
                if ch and f"{ord(ch):04X}" in user_cp_map:
                    fixed = user_cp_map[f"{ord(ch):04X}"]
                elif fm and gid in fm.gid2text:
                    fixed = fm.gid2text[gid]
                if fixed:
                    st.recovered += 1
                    ch = fixed
                else:
                    st.bad_left += 1
                    continue
            elif ch and f"{ord(ch):04X}" in user_cp_map:   # legacy font remap
                ch = user_cp_map[f"{ord(ch):04X}"]
            out.append(Glyph(ch, bbox[0], bbox[1], bbox[2], bbox[3], origin[1], size,
                             bold, italic, color, fname))
    # drop overprinted duplicates (fake bold / shadow text draws the same glyph twice)
    seen, uniq = {}, []
    for g in out:
        k = (g.text, round(g.x0), round(g.oy))
        if k in seen and not g.text.isspace():
            if g.bold:                       # outline drawn over the fill = synthetic bold
                seen[k].bold = True
            continue
        seen[k] = g
        uniq.append(g)
    out = uniq
    st.lao += sum(is_lao(c) for g in out for c in g.text)
    return out


@dataclass
class Line:
    glyphs: list[Glyph]

    @property
    def text(self) -> str:
        return "".join(g.text for g in self.glyphs)

    @property
    def x0(self): return min(g.x0 for g in self.glyphs)
    @property
    def x1(self): return max(g.x1 for g in self.glyphs)
    @property
    def y0(self): return min(g.y0 for g in self.glyphs)
    @property
    def y1(self): return max(g.y1 for g in self.glyphs)
    @property
    def size(self): return Counter(round(g.size, 1) for g in self.glyphs).most_common(1)[0][0]


SPACE_GAP = 0.33


def build_lines(glyphs: list[Glyph]) -> list[Line]:
    if not glyphs:
        return []
    order = {id(g): i for i, g in enumerate(glyphs)}
    rows: list[list[Glyph]] = []
    for g in sorted(glyphs, key=lambda g: g.oy):
        if rows and abs(rows[-1][0].oy - g.oy) <= max(1.5, rows[-1][0].size * 0.5):
            rows[-1].append(g)
        else:
            rows.append([g])
    def marks_only(row):
        return all(not g.text.strip() or ord(g.text[0]) in COMBINING or g.text[0] == "\u0EB3" for g in row)
    if len(rows) > 1:
        keep = [r for r in rows if not marks_only(r)] or rows
        for r in rows:
            if r not in keep:
                min(keep, key=lambda k: abs(k[0].oy - r[0].oy)).extend(r)
        rows = keep
    lines = []
    for row in rows:
        # stable sort by x but keep combining marks attached to their base
        clusters: list[list[Glyph]] = []
        for g in sorted(row, key=lambda g: order[id(g)]):   # back to content-stream order
            if clusters and g.text and (ord(g.text[0]) in COMBINING or g.text[0] == "\u0EB3"):
                clusters[-1].append(g)
            else:
                clusters.append([g])
        clusters.sort(key=lambda c: c[0].x0)
        seq: list[Glyph] = []
        prev_right = None
        for c in clusters:
            if seq and c[0].text.strip() and prev_right is not None:
                gap = c[0].x0 - prev_right
                if gap > c[0].size * SPACE_GAP and not seq[-1].text.isspace():
                    seq.append(Glyph(" ", prev_right, c[0].y0, c[0].x0, c[0].y1, c[0].oy,
                                     c[0].size, c[0].bold, c[0].italic, c[0].color, c[0].font))
            seq.extend(c)
            base = [g for g in c if g.text and ord(g.text[0]) not in COMBINING] or c
            right = max(g.x1 for g in base)
            prev_right = right if prev_right is None else max(prev_right, right) if c[0].text.isspace() else right
        # trim spaces
        while seq and seq[0].text.isspace():
            seq.pop(0)
        while seq and seq[-1].text.isspace():
            seq.pop()
        if seq:
            lines.append(Line(seq))
    return lines


def row_in_stream_order(row):
    return row


@dataclass
class Para:
    lines: list[Line]
    align: str = "left"

    @property
    def y0(self): return self.lines[0].y0


LIST_START = re.compile(r"^\s*(?:[-•▪●○■*–]|\(?[0-9໐-໙]{1,3}(?:\.[0-9໐-໙]{1,3})*[.)]|\(?[IVXivx]{1,5}[.)]|[ກ-ຮ][.)])(?:\s|$)")


def build_paragraphs(lines: list[Line], page_w: float, keep_lines: bool) -> list[Para]:
    paras: list[Para] = []
    left = min((l.x0 for l in lines), default=0)
    right = max((l.x1 for l in lines), default=page_w)
    for ln in lines:
        if paras and not keep_lines:
            cur = paras[-1].lines
            last = cur[-1]
            gap = ln.glyphs[0].oy - last.glyphs[0].oy          # baseline distance
            same_style = abs(ln.size - last.size) < 0.6 and ln.glyphs[0].bold == last.glyphs[0].bold
            indent_ok = abs(ln.x0 - cur[0].x0) < ln.size * 3 or ln.x0 < last.x0 + ln.size
            new_indent = len(cur) >= 2 and ln.x0 > last.x0 + ln.size * 0.8     # first-line indent of a new paragraph
            if 0 < gap < ln.size * 2.1 and same_style and indent_ok and not new_indent \
                    and last.x1 > page_w * 0.6 and last.x1 > right - ln.size * 2.5 \
                    and not LIST_START.match(ln.text):
                cur.append(ln)
                continue
        paras.append(Para([ln]))
    mid = (left + right) / 2
    for p in paras:
        x0 = min(l.x0 for l in p.lines)
        x1 = max(l.x1 for l in p.lines)
        size = p.lines[0].size
        centred = all(abs((l.x0 + l.x1) / 2 - mid) < l.size * 1.5 for l in p.lines)
        full = sum(l.x0 <= left + size * 2 for l in p.lines)       # lines starting at the margin
        if centred and full <= 1 and max(l.x0 for l in p.lines) > left + size * 2:
            p.align = "center"
        elif x0 > mid and x1 >= right - p.lines[0].size:
            p.align = "right"
    return paras


def join_lines(lines: list[Line]) -> list[Glyph]:
    seq: list[Glyph] = []
    for i, ln in enumerate(lines):
        if i:
            prev, nxt = seq[-1].text[-1:], ln.glyphs[0].text[:1]
            if not (prev and nxt and is_lao(prev) and is_lao(nxt)):  # Lao: no space at wrap
                g = ln.glyphs[0]
                seq.append(Glyph(" ", 0, 0, 0, 0, g.oy, g.size, g.bold, g.italic, g.color, g.font))
        seq.extend(ln.glyphs)
    return seq


# ----------------------------------------------------------------------------
# DOCX writer
# ----------------------------------------------------------------------------
def set_run_font(run, font: str, size: float | None, lang="lo-LA"):
    run.font.name = font
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), font)
    if size:
        run.font.size = Pt(size)
        szcs = OxmlElement("w:szCs")
        szcs.set(qn("w:val"), str(int(round(size * 2))))
        rpr.append(szcs)
    l = OxmlElement("w:lang")
    l.set(qn("w:val"), lang)
    l.set(qn("w:bidi"), lang)
    rpr.append(l)


def styled_runs(glyphs: list[Glyph]):
    """Group consecutive glyphs with the same style into runs."""
    runs = []
    for g in glyphs:
        key = (g.bold, g.italic, round(g.size), g.color)
        if runs and runs[-1][0] == key:
            runs[-1][1].append(g.text)
        else:
            runs.append([key, [g.text]])
    return [(k, normalize_lao("".join(t))) for k, t in runs]


def write_para(doc, glyphs, align, font, keep_size=True, fmt: dict | None = None, container=None):
    p = (container or doc).add_paragraph()
    p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(
        align, WD_ALIGN_PARAGRAPH.LEFT)
    pf = p.paragraph_format
    if fmt is None:                      # "flow" layout: plain paragraphs
        pf.space_after = Pt(4)
    else:                                # "pdf" layout: reproduce position and spacing
        pf.space_after = Pt(0)
        pf.space_before = Pt(fmt.get("space_before", 0))
        if fmt.get("line_height"):
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(fmt["line_height"])
        for k in ("left_indent", "right_indent", "first_line_indent"):
            if fmt.get(k):
                setattr(pf, k, Pt(fmt[k]))
        if fmt.get("page_break_before"):
            pf.page_break_before = True
        for kind, pos in fmt.get("_tabs", []):
            pf.tab_stops.add_tab_stop(Pt(max(1.0, pos)), WD_TAB_ALIGNMENT.RIGHT if kind == "right" else WD_TAB_ALIGNMENT.LEFT)
    for (bold, italic, size, color), text in styled_runs(glyphs):
        if not text:
            continue
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        set_cs_style(r, bold, italic)
        if color:
            r.font.color.rgb = RGBColor((color >> 16) & 255, (color >> 8) & 255, color & 255)
        set_run_font(r, font, size if keep_size else None)
    return p


def set_cs_style(run, bold, italic):
    """Word applies w:bCs / w:iCs (not w:b / w:i) to complex scripts such as Lao."""
    rpr = run._element.get_or_add_rPr()
    for flag, tag in ((bold, "w:bCs"), (italic, "w:iCs")):
        if flag:
            el = OxmlElement(tag)
            b = rpr.find(qn(tag[:-2] if tag.endswith("Cs") else tag))
            (b.addnext(el) if b is not None else rpr.append(el))


def spacer(doc, height: float, page_break=False):
    """Empty paragraph of an exact height (vertical gap before a table, or between tables)."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(max(1.0, height))
    pf.page_break_before = page_break
    return p


def add_page_field(paragraph, font, size):
    """Insert a PAGE field (live page number) into a header/footer paragraph."""
    run = paragraph.add_run("1")
    set_run_font(run, font, size)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    paragraph._p.remove(run._r)
    fld.append(run._r)
    paragraph._p.append(fld)


TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize",
               "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook"]


def tblpr_insert(tblPr, el):
    """Insert a table property in schema order (Microsoft Word rejects out-of-order elements)."""
    name = el.tag.split("}")[-1]
    old = tblPr.find(qn(f"w:{name}"))
    if old is not None:
        tblPr.remove(old)
    later = TBLPR_ORDER[TBLPR_ORDER.index(name) + 1:]
    for child in tblPr:
        if child.tag.split("}")[-1] in later:
            child.addprevious(el)
            return
    tblPr.append(el)


def set_cell_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for b in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{b}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), "808080")
        borders.append(e)
    tblpr_insert(tblPr, borders)


# ----------------------------------------------------------------------------
# OCR fallback (scanned pages)
# ----------------------------------------------------------------------------
def ocr_page(page: fitz.Page, lang="lao") -> str:
    if not shutil.which("tesseract"):
        return ""
    langs = subprocess.run(["tesseract", "--list-langs"], capture_output=True, text=True).stdout
    if lang not in langs.split():
        sys.stderr.write(f"[warn] tesseract language '{lang}' not installed; skipping OCR\n")
        return ""
    pix = page.get_pixmap(dpi=300)
    with tempfile.TemporaryDirectory() as td:
        img = os.path.join(td, "p.png")
        pix.save(img)
        r = subprocess.run(["tesseract", img, "stdout", "-l", lang, "--psm", "6"],
                           capture_output=True, text=True)
        return r.stdout


# ----------------------------------------------------------------------------
# Main conversion
# ----------------------------------------------------------------------------
def inspect(doc: fitz.Document) -> list[dict]:
    rows = []
    for i, page in enumerate(doc):
        txt = page.get_text()
        fonts = page.get_fonts(full=True)
        rows.append({
            "page": i + 1,
            "chars": len(txt.strip()),
            "lao_chars": sum(is_lao(c) for c in txt),
            "bad_glyphs": sum(1 for sp in page.get_texttrace() for c in sp["chars"]
                              if c[1] >= 0 and (c[0] < 0 or is_bad(chr(c[0])))),
            "images": len(page.get_images()),
            "fonts": sorted({f"{f[3].split('+')[-1]} ({f[1]})" for f in fonts}),
            "scanned": len(txt.strip()) < 20 and len(page.get_images()) > 0,
        })
    return rows


@dataclass
class TableData:
    bbox: tuple
    cells: list          # rows -> [(text, size, bold) | None]
    col_w: list
    row_h: list


@dataclass
class PageData:
    pno: int
    st: Stats
    rect: object
    scan: bool = False
    scan_text: str = ""
    scan_png: bytes | None = None
    lines: list = field(default_factory=list)
    tables: list = field(default_factory=list)
    images: list = field(default_factory=list)      # (Rect, png)


def _median(xs, default=0.0):
    xs = sorted(xs)
    return xs[len(xs) // 2] if xs else default


def _baseline(line: Line) -> float:
    return Counter(round(g.oy, 1) for g in line.glyphs).most_common(1)[0][0]


def analyze_page(page, pno, rec, cp_map, use_ocr, detect_tables) -> PageData:
    st = Stats()
    pd = PageData(pno, st, page.rect)
    glyphs = extract_glyphs(page, rec, cp_map, st)

    if len(glyphs) < 10 and page.get_images():
        pd.scan = True
        st.mode = "ocr" if use_ocr else "image"
        pd.scan_text = ocr_page(page) if use_ocr else ""
        if pd.scan_text.strip():
            st.lao = sum(is_lao(c) for c in pd.scan_text)
        else:   # keep the page as an image so nothing is lost
            pd.scan_png = page.get_pixmap(dpi=200).tobytes("png")
        return pd

    used = set()
    if detect_tables:
        try:
            tabs = page.find_tables().tables
        except Exception:
            tabs = []
        for t in tabs:
            if t.row_count < 2 or t.col_count < 2:
                continue
            cells, row_h, widths = [], [], defaultdict(list)
            for row in t.rows:
                rb = row.bbox
                row_h.append(rb[3] - rb[1])
                rc = []
                for ci, cb in enumerate(row.cells):
                    if cb is None:
                        rc.append(None)
                        continue
                    r = fitz.Rect(cb)
                    nxt = row.cells[ci + 1] if ci + 1 < len(row.cells) else "end"
                    if nxt is not None:          # not spanning into the next column
                        widths[ci].append(r.width)
                    inside = [i for i, g in enumerate(glyphs)
                              if r.contains(fitz.Point((g.x0 + g.x1) / 2, (g.y0 + g.y1) / 2))]
                    used.update(inside)
                    gl = [glyphs[i] for i in inside]
                    txt = normalize_lao("\n".join(l.text for l in build_lines(gl)))
                    size = _median([g.size for g in gl], None)
                    bold = bool(gl) and sum(g.bold for g in gl) > len(gl) / 2
                    rc.append((txt, size, bold))
                cells.append(rc)
            even = (t.bbox[2] - t.bbox[0]) / t.col_count
            col_w = [_median(widths[ci], even) for ci in range(t.col_count)]
            pd.tables.append(TableData(tuple(t.bbox), cells, col_w, row_h))
            st.tables += 1

    pd.lines = build_lines([g for i, g in enumerate(glyphs) if i not in used])

    for info in page.get_image_info(xrefs=True):
        bb = fitz.Rect(info["bbox"])
        if bb.width < 20 or bb.height < 20 or bb.width > page.rect.width * 0.95 and bb.height > page.rect.height * 0.9:
            continue  # skip tiny marks and full-page backgrounds
        try:
            pd.images.append((bb, page.get_pixmap(clip=bb, dpi=200).tobytes("png")))
            st.images += 1
        except Exception:
            pass
    return pd


def split_line_at_gaps(line: Line) -> list[Line]:
    """Split a line where words are far apart (e.g. 'Report ........ page 3')."""
    segs, cur, prev_x1 = [], [], None
    for g in line.glyphs:
        if g.text.isspace():
            cur.append(g)
            continue
        base = ord(g.text[0]) not in COMBINING
        if base and prev_x1 is not None and g.x0 - prev_x1 > g.size * 3:   # wide gap (one or many spaces)
            segs.append(cur)
            cur = []
        cur.append(g)
        if base:
            prev_x1 = g.x1
    if cur:
        segs.append(cur)
    out = []
    for s in segs:
        while s and s[-1].text.isspace():
            s.pop()
        if s:
            out.append(Line(s))
    return out


def find_running_lines(pages: list[PageData], zone=0.09) -> dict:
    """Text repeated at the top/bottom of most pages -> Word header/footer."""
    text_pages = [p for p in pages if not p.scan]
    need = max(2, (len(text_pages) + 1) // 2)
    cands = defaultdict(list)                     # (where, key) -> [(page, line_idx, segment)]
    for pd in text_pages:
        h = pd.rect.height
        for li, ln in enumerate(pd.lines):
            where = "header" if ln.y1 < h * zone else "footer" if ln.y0 > h * (1 - zone) else None
            if not where:
                continue
            for seg in split_line_at_gaps(ln):
                key = re.sub(r"\d+", "#", normalize_lao(seg.text).strip())
                if key:
                    cands[(where, key)].append((pd, li, seg))
    running = {k: v for k, v in cands.items() if len({pd.pno for pd, _, _ in v}) >= need}
    # remove those lines from the body
    drop = defaultdict(set)
    for occ in running.values():
        for pd, li, _ in occ:
            drop[pd.pno].add(li)
    for pd in text_pages:
        if drop[pd.pno]:
            pd.lines = [ln for i, ln in enumerate(pd.lines) if i not in drop[pd.pno]]
    return running


def write_header_footer(d, sec, running: dict, pages: list[PageData], font: str):
    W = pages[0].rect.width
    text_w = (sec.page_width - sec.left_margin - sec.right_margin) / 12700     # EMU -> pt
    first_text = next((p.pno for p in pages if not p.scan), 0)
    for where in ("header", "footer"):
        items = []
        for (w, key), occ in running.items():
            if w != where:
                continue
            pd0, _, seg = occ[0]
            text, page_field, start = normalize_lao(seg.text).strip(), False, None
            if "#" in key:
                nums = [(pd.pno, int(re.findall(r"\d+", s.text)[-1])) for pd, _, s in occ]
                offs = {n - pno for pno, n in nums}
                if len(offs) == 1 and next(iter(offs)) >= 0:
                    page_field, start = True, next(iter(offs))
            mid = (seg.x0 + seg.x1) / 2
            slot = 1 if abs(mid - W / 2) < W * 0.1 else 2 if mid > W / 2 else 0
            items.append(dict(text=text, field=page_field, start=start, slot=slot, oy=_baseline(seg),
                              y0=seg.y0, y1=seg.y1, size=seg.size, bold=seg.glyphs[0].bold,
                              on_first=any(pd.pno == first_text for pd, _, _ in occ)))
        if not items:
            continue
        if not all(it["on_first"] for it in items):
            sec.different_first_page_header_footer = True     # e.g. no page number on the cover
        hf = sec.header if where == "header" else sec.footer
        hf.is_linked_to_previous = False
        if where == "header":
            sec.header_distance = Pt(max(8, min(it["y0"] for it in items)))
        else:
            sec.footer_distance = Pt(max(8, pages[0].rect.height - max(it["y1"] for it in items)))
        rows = []
        for it in sorted(items, key=lambda i: (i["oy"], i["slot"])):
            if rows and abs(rows[-1][0]["oy"] - it["oy"]) < 3:
                rows[-1].append(it)
            else:
                rows.append([it])
        for ri, row in enumerate(rows):
            p = hf.paragraphs[0] if ri == 0 else hf.add_paragraph()
            pf = p.paragraph_format
            pf.space_before = pf.space_after = Pt(0)
            pf.tab_stops.add_tab_stop(Pt(text_w / 2), WD_TAB_ALIGNMENT.CENTER)
            pf.tab_stops.add_tab_stop(Pt(text_w), WD_TAB_ALIGNMENT.RIGHT)
            slot_now = 0
            for it in sorted(row, key=lambda i: i["slot"]):
                while slot_now < it["slot"]:
                    p.add_run("\t")
                    slot_now += 1
                text = it["text"]
                if it["field"]:
                    m = list(re.finditer(r"\d+", text))[-1]
                    before, after = text[:m.start()], text[m.end():]
                    if before:
                        set_run_font(p.add_run(before), font, it["size"])
                    add_page_field(p, font, it["size"])
                    if after:
                        set_run_font(p.add_run(after), font, it["size"])
                    if it["start"] not in (None, 1):
                        pg = OxmlElement("w:pgNumType")
                        pg.set(qn("w:start"), str(it["start"]))
                        cols = sec._sectPr.find(qn("w:cols"))
                        if sec._sectPr.find(qn("w:pgNumType")) is None:
                            (cols.addprevious(pg) if cols is not None else sec._sectPr.append(pg))
                else:
                    r = p.add_run(text)
                    r.bold = it["bold"]
                    set_cs_style(r, it["bold"], False)
                    set_run_font(r, font, it["size"])


def page_margins(pages: list[PageData]):
    """Margins = where the body text sits on a typical page."""
    ext = []
    for pd in pages:
        boxes = [(l.x0, l.y0, l.x1, l.y1) for l in pd.lines]
        boxes += [t.bbox for t in pd.tables] + [tuple(b) for b, _ in pd.images]
        if boxes:
            ext.append((min(b[0] for b in boxes), min(b[1] for b in boxes),
                        max(b[2] for b in boxes), max(b[3] for b in boxes)))
    if not ext:
        return None
    W, H = pages[0].rect.width, pages[0].rect.height
    clamp = lambda v, hi: max(14.0, min(v, hi))
    return dict(left=clamp(_median([e[0] for e in ext]) - 1, W / 3),
                top=clamp(_median([e[1] for e in ext]) - 2, H / 4),
                right=clamp(W - _median([e[2] for e in ext]) - 1, W / 3),
                bottom=clamp(H - _median([e[3] for e in ext]) - 2, H / 4))


def para_format(para: Para, m: dict, ratio: float, cursor: float, page_w: float) -> tuple[dict, float]:
    """Indents, exact line height and space-before so the paragraph lands where it is in the PDF.
    `cursor` is where the previous item ends (PDF points from the page top); returns the new cursor."""
    lines = para.lines
    size = lines[0].size
    bases = [_baseline(l) for l in lines]
    if len(lines) > 1:
        lh = _median([b - a for a, b in zip(bases, bases[1:]) if b > a], size * ratio)
    else:
        lh = size * ratio
    lh = max(lh, size * 1.3)                # Lao stacked marks need room or Word clips them
    fmt = {}
    if len(lines) == 1 and para.align == "left":
        segs = split_line_at_gaps(lines[0])
        if len(segs) > 1:                    # e.g. "Office name ........ No. 123/ABC"
            right_edge = page_w - m["right"]
            fmt["_tabs"] = [("right", s.x1 - m["left"]) if s.x1 > right_edge - size else ("left", s.x0 - m["left"])
                            for s in segs[1:]]
            fmt["_segments"] = segs
    top = bases[0] - 0.8 * lh
    # set lines ~4% tighter than the PDF while positioning by the PDF pitch: this leaves about
    # a line of slack per page, so a slightly wider font does not push text onto a new page
    word_lh = max(lh * 0.96, size * 1.3)
    fmt.update(line_height=round(word_lh, 1), space_before=round(max(0.0, top - cursor), 1))
    if para.align == "left":
        left = (min(l.x0 for l in lines[1:]) if len(lines) > 1 else lines[0].x0) - m["left"]
        first = lines[0].x0 - m["left"] - max(0.0, left)
        if left > 2:
            fmt["left_indent"] = round(left, 1)
        if abs(first) > 2:
            fmt["first_line_indent"] = round(first, 1)
        if len(lines) > 1:
            right = (page_w - m["right"]) - max(l.x1 for l in lines)
            if right > size * 3:
                fmt["right_indent"] = round(right, 1)
    return fmt, cursor + fmt["space_before"] + lh * len(lines)


def convert(pdf: str, out: str, font: str, ref_fonts: list[str], map_file: str | None,
            keep_lines: bool, use_ocr: bool, detect_tables: bool = True,
            glyph_mode: str = "auto", layout: str = "pdf") -> dict:
    """layout: "pdf"  = match the PDF (margins, header/footer, indents, spacing, table sizes)
               "flow" = plain reflowed paragraphs with 2 cm margins"""
    doc = fitz.open(pdf)
    user_map = json.load(open(map_file, encoding="utf-8")) if map_file else {}
    cp_map = {k.upper(): v for k, v in user_map.items() if ":" not in k}
    ref = RefIndex(ref_fonts + system_lao_fonts())
    rec = GlyphRecovery(doc, ref if ref.map else None, user_map, glyph_mode)
    like_pdf = layout == "pdf"

    # pass 1: read every page
    pages = [analyze_page(page, pno, rec, cp_map, use_ocr, detect_tables) for pno, page in enumerate(doc)]
    running = find_running_lines(pages) if like_pdf and len(pages) > 1 else {}

    d = Document()
    sec = d.sections[0]
    p0 = doc[0].rect
    sec.page_width, sec.page_height = Pt(p0.width), Pt(p0.height)
    m = page_margins(pages) if like_pdf else None
    if m:
        # room down to the footer (or half the empty band) so a slightly longer page still fits
        foot = [seg.y0 for (w, _), occ in running.items() if w == "footer" for _, _, seg in occ]
        H = p0.height
        m["bottom"] = max(14.0, H - min(foot) + 4) if foot else max(14.0, m["bottom"] * 0.5)
        sec.left_margin, sec.right_margin = Pt(m["left"]), Pt(m["right"])
        sec.top_margin, sec.bottom_margin = Pt(m["top"]), Pt(m["bottom"])
    else:
        for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
            setattr(sec, side, Cm(2))
        m = {"left": Cm(2).pt, "right": Cm(2).pt, "top": Cm(2).pt, "bottom": Cm(2).pt}
    normal = d.styles["Normal"]
    normal.font.name = font
    normal.element.rPr.rFonts.set(qn("w:cs"), font)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    if like_pdf:
        normal.paragraph_format.space_after = Pt(0)
        normal.paragraph_format.widow_control = False     # Word would push lines to the next page
        write_header_footer(d, sec, running, pages, font)
    text_w = p0.width - m["left"] - m["right"]

    # typical line pitch / font size, used for one-line paragraphs
    all_paras = {pd.pno: build_paragraphs(pd.lines, pd.rect.width, keep_lines) for pd in pages if not pd.scan}
    ratios = [(_baseline(b) - _baseline(a)) / a.size for ps in all_paras.values() for p in ps
              for a, b in zip(p.lines, p.lines[1:]) if _baseline(b) > _baseline(a)]
    ratio = min(2.2, max(1.2, _median(ratios, 1.5)))

    pages_report = []
    for pd in pages:
        st = pd.st
        new_page = pd.pno > 0
        if pd.scan:
            if pd.scan_text.strip():
                for ln in pd.scan_text.splitlines():
                    if ln.strip():
                        p = d.add_paragraph()
                        p.paragraph_format.page_break_before = new_page
                        new_page = False
                        set_run_font(p.add_run(normalize_lao(ln.strip())), font, None)
            else:
                d.add_picture(io.BytesIO(pd.scan_png), width=Pt(text_w))
                d.paragraphs[-1].paragraph_format.page_break_before = new_page
            pages_report.append({"page": pd.pno + 1, **st.__dict__})
            continue

        items: list[tuple[float, str, object]] = []   # (y, kind, payload)
        items += [(t.bbox[1], "table", t) for t in pd.tables]
        # sort by text-line position: Lao glyph boxes reach far above the letters
        items += [(_baseline(p.lines[0]) - p.lines[0].size, "para", p) for p in all_paras[pd.pno]]
        items += [(b.y0, "image", (b, png)) for b, png in pd.images]
        items.sort(key=lambda x: x[0])
        if not items and new_page:
            spacer(d, 1, page_break=True)

        cursor = m["top"]
        all_text = []
        for _, kind, payload in items:
            if kind == "para":
                g = join_lines(payload.lines)
                if like_pdf:
                    fmt, cursor = para_format(payload, m, ratio, cursor, p0.width)
                    if fmt.get("_segments"):
                        g = []
                        for si, seg in enumerate(fmt["_segments"]):
                            if si:
                                h = seg.glyphs[0]
                                g.append(Glyph("\t", 0, 0, 0, 0, h.oy, h.size, h.bold, h.italic, h.color, h.font))
                            g.extend(seg.glyphs)
                else:
                    fmt = None
                    cursor = 0
                p = write_para(d, g, payload.align, font, fmt=fmt)
                if new_page:
                    p.paragraph_format.page_break_before = True
                all_text.append("".join(x.text for x in g))
            elif kind == "table":
                t: TableData = payload
                gap = t.bbox[1] - cursor
                if new_page or (like_pdf and gap > 3):
                    spacer(d, gap if like_pdf and gap > 3 else 1, page_break=new_page)
                cols = max(len(r) for r in t.cells)
                tb = d.add_table(rows=len(t.cells), cols=cols)
                set_cell_borders(tb)
                if like_pdf:
                    tb.autofit = False
                    x0 = t.bbox[0] - m["left"]
                    centred = abs((t.bbox[0] + t.bbox[2]) / 2 - (m["left"] + text_w / 2)) < 6
                    tb.alignment = WD_TABLE_ALIGNMENT.CENTER if centred else WD_TABLE_ALIGNMENT.LEFT
                    if not centred and x0 > 2:
                        ind = OxmlElement("w:tblInd")
                        ind.set(qn("w:w"), str(int(x0 * 20)))
                        ind.set(qn("w:type"), "dxa")
                        tblpr_insert(tb._tbl.tblPr, ind)
                else:
                    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
                for ri, row in enumerate(t.cells):
                    if like_pdf and ri < len(t.row_h):
                        tb.rows[ri].height = Pt(t.row_h[ri])
                        tb.rows[ri].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                    for ci, c in enumerate(row):
                        cell = tb.cell(ri, ci)
                        if like_pdf and ci < len(t.col_w):
                            cell.width = Pt(t.col_w[ci])
                        cell.text = ""
                        if c is None:
                            continue
                        txt, size, bold = c
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.space_after = Pt(0)
                        r = cp.add_run(txt)
                        r.bold = bold if like_pdf else None
                        set_cs_style(r, bold and like_pdf, False)
                        set_run_font(r, font, size if like_pdf else None)
                        all_text.append(txt)
                spacer(d, 1)                      # keeps consecutive tables apart
                cursor = t.bbox[3] + 1
            elif kind == "image":
                bb, png = payload
                w = min(bb.width, text_w)
                d.add_picture(io.BytesIO(png), width=Pt(w))
                p = d.paragraphs[-1]
                if like_pdf:
                    mid = (bb.x0 + bb.x1) / 2 - m["left"]
                    if abs(mid - text_w / 2) < 10:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif bb.x0 - m["left"] > 2:
                        p.paragraph_format.left_indent = Pt(min(bb.x0 - m["left"], text_w - w))
                    p.paragraph_format.space_before = Pt(max(0.0, bb.y0 - cursor))
                    p.paragraph_format.space_after = Pt(0)
                    cursor = max(cursor, bb.y0) + bb.height * (w / bb.width)
                p.paragraph_format.page_break_before = new_page
            new_page = False
        st.invalid_seq = invalid_sequences(normalize_lao("".join(all_text)))
        pages_report.append({"page": pd.pno + 1, **st.__dict__})

    d.save(out)
    fonts_report = {fm.name: dict(fm.method) for fm in rec.cache.values()}
    return {"input": pdf, "output": out, "font": font, "layout": layout,
            "header_footer": sorted({f"{w}: {k}" for w, k in running}),
            "reference_fonts": ref.sources, "pages": pages_report, "fonts": fonts_report}


def preview(docx_path: str, out_png: str, dpi=80) -> str | None:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    with tempfile.TemporaryDirectory() as td:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", td, docx_path],
                       capture_output=True, timeout=180)
        pdfs = glob.glob(os.path.join(td, "*.pdf"))
        if not pdfs:
            return None
        pdoc = fitz.open(pdfs[0])
        pdoc[0].get_pixmap(dpi=dpi).save(out_png)
    return out_png


def print_table(rows, cols):
    w = {c: max(len(c), *(len(str(r.get(c, ""))) for r in rows)) for c in cols}
    print(" | ".join(c.ljust(w[c]) for c in cols))
    print("-+-".join("-" * w[c] for c in cols))
    for r in rows:
        print(" | ".join(str(r.get(c, "")).ljust(w[c]) for c in cols))


def main(argv=None):
    ap = argparse.ArgumentParser(description="Lao PDF -> editable DOCX with Lao Unicode repair")
    ap.add_argument("pdf", nargs="+")
    ap.add_argument("-o", "--output", help="output .docx (single input) or folder")
    ap.add_argument("--font", default="Phetsarath OT", help="Lao font for the Word file")
    ap.add_argument("--ref-font", action="append", default=[],
                    help="reference Lao font (.ttf/.otf) for outline matching; repeatable")
    ap.add_argument("--map", help="JSON map: {'F70A': 'ໍ'} or {'FontName:123': 'ິ'}")
    ap.add_argument("--keep-lines", action="store_true", help="keep original line breaks")
    ap.add_argument("--no-tables", action="store_true")
    ap.add_argument("--flow", action="store_true",
                    help="plain reflowed text with 2 cm margins instead of matching the PDF layout")
    ap.add_argument("--glyph-mode", choices=["auto", "always", "bad-only"], default="auto",
                    help="auto: trust font glyph identity for Lao fonts; bad-only: only fix PUA/FFFD")
    ap.add_argument("--ocr", action="store_true", help="OCR scanned pages (tesseract -l lao)")
    ap.add_argument("--inspect", action="store_true", help="only diagnose the PDF")
    ap.add_argument("--preview", action="store_true", help="render page 1 of the docx to PNG")
    ap.add_argument("--report", help="write JSON report here")
    a = ap.parse_args(argv)

    reports = []
    for pdf in a.pdf:
        if a.inspect:
            rows = inspect(fitz.open(pdf))
            print(f"\n== {pdf}")
            print_table(rows, ["page", "chars", "lao_chars", "bad_glyphs", "images", "scanned"])
            fonts = sorted({f for r in rows for f in r["fonts"]})
            print("fonts:", ", ".join(fonts))
            reports.append({"input": pdf, "pages": rows})
            continue
        if a.output and len(a.pdf) == 1 and a.output.endswith(".docx"):
            out = a.output
        else:
            folder = a.output or os.path.dirname(os.path.abspath(pdf))
            os.makedirs(folder, exist_ok=True)
            out = os.path.join(folder, os.path.splitext(os.path.basename(pdf))[0] + ".docx")
        rep = convert(pdf, out, a.font, a.ref_font, a.map, a.keep_lines, a.ocr, not a.no_tables, a.glyph_mode,
                      "flow" if a.flow else "pdf")
        print(f"\n== {pdf} -> {out}")
        print_table(rep["pages"], ["page", "mode", "chars", "lao", "bad_in", "recovered",
                                   "bad_left", "invalid_seq", "tables", "images"])
        for fn, m in rep["fonts"].items():
            print(f"  font {fn}: {m}")
        if a.preview:
            png = preview(out, os.path.splitext(out)[0] + "_preview.png")
            if png:
                print("  preview:", png)
                rep["preview"] = png
        reports.append(rep)
    if a.report:
        json.dump(reports, open(a.report, "w", encoding="utf-8"), ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
