"""
PPT Build Engine v2 — 슬라이드 복제 방식
① 템플릿의 실제 슬라이드(표지/내지)를 복제 → 디자인 100% 유지
② 복제된 슬라이드의 텍스트만 비우기
③ 카테고리별 하드코딩 구조를 그 위에 덧그림

사용법:
    python build_engine.py <template.pptx> <deck.json> <tokens.json> <output.pptx>
"""
import sys
import json
import shutil
import copy
import math
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ── 슬라이드 고정 치수 (3개 템플릿 공통) ────────────────────────────────────
SLIDE_W   = 13.333
SLIDE_H   =  7.500
MARGIN    =  0.50   # 좌우 여백
CONTENT_X =  0.50   # 콘텐츠 시작 X
CONTENT_Y =  2.08   # 콘텐츠 시작 Y (내지 placeholder bottom 1.881 + 0.2 여백)
CONTENT_W = 12.333  # 콘텐츠 너비  (13.333 - 0.5*2)
CONTENT_H =  5.07   # 콘텐츠 높이  (7.5 - 2.08 - 0.35 하단여백)


def in_(x):
    return Inches(x)


# ═══════════════════════════════════════════════════════════════════════════════
# Palette
# ═══════════════════════════════════════════════════════════════════════════════
class Palette:
    def __init__(self, tokens: dict):
        c = tokens.get("colors", {})
        self.primary   = self._parse(c.get("accent1", "#4966F5"))
        self.secondary = self._parse(c.get("accent2", "#ED7D31"))
        self.dark      = self._parse(c.get("dk1",     "#111842"))
        self.light     = self._parse(c.get("lt1",     "#FFFFFF"))
        self.primary_light = self._lighten(self.primary, 0.72)
        self.primary_pale  = self._lighten(self.primary, 0.92)
        self.dark_mid      = self._lighten(self.dark,    0.45)
        self.gray_600  = RGBColor(0x4B, 0x55, 0x63)
        self.gray_400  = RGBColor(0x9C, 0xA3, 0xAF)
        self.gray_200  = RGBColor(0xE5, 0xE7, 0xEB)
        self.gray_100  = RGBColor(0xF3, 0xF4, 0xF6)
        self.white     = RGBColor(0xFF, 0xFF, 0xFF)

    @staticmethod
    def _parse(hex_str: str) -> RGBColor:
        h = hex_str.lstrip("#")
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    @staticmethod
    def _lighten(color: RGBColor, factor: float) -> RGBColor:
        r = min(int(color[0] + (255 - color[0]) * factor), 255)
        g = min(int(color[1] + (255 - color[1]) * factor), 255)
        b = min(int(color[2] + (255 - color[2]) * factor), 255)
        return RGBColor(r, g, b)


# ═══════════════════════════════════════════════════════════════════════════════
# Shape helpers
# ═══════════════════════════════════════════════════════════════════════════════
def _set_fill_line(s, fill, line=None, line_pt=0.75):
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line:
        s.line.color.rgb = line
        s.line.width = Pt(line_pt)
    else:
        s.line.fill.background()
    try:
        s.shadow.inherit = False
    except Exception:
        pass


def add_rect(slide, x, y, w, h, fill, line=None, line_pt=0.75):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, in_(x), in_(y), in_(w), in_(h))
    _set_fill_line(s, fill, line, line_pt)
    return s


def add_round(slide, x, y, w, h, fill, line=None, line_pt=0.75):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, in_(x), in_(y), in_(w), in_(h))
    _set_fill_line(s, fill, line, line_pt)
    return s


def add_oval(slide, x, y, w, h, fill, line=None, line_pt=0.75):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, in_(x), in_(y), in_(w), in_(h))
    _set_fill_line(s, fill, line, line_pt)
    return s


def add_arrow(slide, x, y, w, h, fill):
    s = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, in_(x), in_(y), in_(w), in_(h))
    _set_fill_line(s, fill)
    return s


def add_textbox(slide, x, y, w, h, text, size=14, color=None, bold=False,
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=None, scale=1.0,
                line_spacing_pt=6):
    tb = slide.shapes.add_textbox(in_(x), in_(y), in_(w), in_(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left   = Emu(int(30000 * scale))
    tf.margin_right  = Emu(int(30000 * scale))
    tf.margin_top    = Emu(int(20000 * scale))
    tf.margin_bottom = Emu(int(20000 * scale))

    lines = (text or "").split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        if i > 0:
            p.space_before = Pt(line_spacing_pt)
        if p.runs:
            r = p.runs[0]
            r.font.size = Pt(max(size, 16))
            if color:
                r.font.color.rgb = color
            r.font.bold = bold
            r.font.name = font or "Pretendard"
    return tb


def add_label(slide, shape_type, x, y, w, h, text, size, color,
              fill=None, line=None, bold=True, align=PP_ALIGN.CENTER, font=None, scale=1.0):
    s = slide.shapes.add_shape(shape_type, in_(x), in_(y), in_(w), in_(h))
    if fill is not None:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = line
    else:
        s.line.fill.background()
    try:
        s.shadow.inherit = False
    except Exception:
        pass
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Emu(int(20000 * scale))
    tf.margin_top  = tf.margin_bottom = Emu(int(10000 * scale))
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    if p.runs:
        r = p.runs[0]
        r.font.size = Pt(max(size, 16))
        r.font.color.rgb = color
        r.font.bold = bold
        r.font.name = font or "Pretendard"
    return s


# ═══════════════════════════════════════════════════════════════════════════════
# 레이아웃 빌더 — 11개 카테고리
# ═══════════════════════════════════════════════════════════════════════════════

def _cy(spec):
    return CONTENT_Y


def suppress_all_layout_hints(slide):
    """레이아웃 placeholder hint text가 슬라이드에 비쳐 나오지 않도록
    slide-level override가 없는 모든 layout placeholder에 빈 sp 주입."""
    from pptx.oxml.ns import qn as _qn
    from lxml import etree as _et

    layout = slide.slide_layout
    new_tree = slide.shapes._spTree

    existing_idxs = set()
    for sp in new_tree.findall(_qn("p:sp")):
        ph = sp.find(f".//{_qn('p:ph')}")
        if ph is not None:
            existing_idxs.add(ph.get("idx", "0"))

    PML = "http://schemas.openxmlformats.org/presentationml/2006/main"
    DML = "http://schemas.openxmlformats.org/drawingml/2006/main"

    for lsp in layout.shapes._spTree.findall(_qn("p:sp")):
        ph_el = lsp.find(f".//{_qn('p:ph')}")
        if ph_el is None:
            continue
        idx = ph_el.get("idx", "0")
        if idx in existing_idxs:
            continue
        ph_type = ph_el.get("type", "")
        type_attr = f' type="{ph_type}"' if ph_type else ""
        idx_attr  = f' idx="{idx}"'      if idx != "0" else ""
        xml = (
            f'<p:sp xmlns:p="{PML}" xmlns:a="{DML}">'
            f'<p:nvSpPr>'
            f'<p:cNvPr id="9{idx}" name="ph_blank_{idx}"/>'
            f'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr><p:ph{type_attr}{idx_attr}/></p:nvPr>'
            f'</p:nvSpPr>'
            f'<p:spPr/>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/>'
            f'<a:p><a:endParaRPr lang="ko-KR" dirty="0"/></a:p>'
            f'</p:txBody>'
            f'</p:sp>'
        )
        try:
            new_tree.append(_et.fromstring(xml))
            existing_idxs.add(idx)
        except Exception:
            pass


def _ph_top_inches(ph) -> float:
    """placeholder의 top 위치(인치). 슬라이드에 없으면 레이아웃에서 가져옴."""
    top = ph.top
    if top is not None:
        return top / 914400
    try:
        target_idx = ph.placeholder_format.idx
        for lph in ph.part.slide_layout.placeholders:
            if lph.placeholder_format.idx == target_idx and lph.top is not None:
                return lph.top / 914400
    except Exception:
        pass
    return 0.0


def fill_all_placeholders(slide, deck_title: str, slide_title: str = "",
                          font: str = "Pretendard"):
    """슬라이드의 placeholder를 top 위치 순서대로 채움.
    1번째(최상단) → deck_title, 2번째 이후 → slide_title.
    직접 XML 조작으로 idx/type에 무관하게 동작."""
    from pptx.oxml.ns import qn as _qn
    from lxml import etree as _et
    DML = "http://schemas.openxmlformats.org/drawingml/2006/main"
    _font = font or "Pretendard"

    def _write(ph, text):
        txBody = ph.text_frame._txBody
        for p in txBody.findall(_qn("a:p")):
            txBody.remove(p)
        new_p = _et.SubElement(txBody, f"{{{DML}}}p")
        if text:
            new_r = _et.SubElement(new_p, f"{{{DML}}}r")
            rPr = _et.SubElement(new_r, f"{{{DML}}}rPr",
                                  attrib={"lang": "ko-KR", "dirty": "0"})
            _et.SubElement(rPr, f"{{{DML}}}latin", attrib={"typeface": _font})
            _et.SubElement(new_r, f"{{{DML}}}t").text = text
        else:
            _et.SubElement(new_p, f"{{{DML}}}endParaRPr", attrib={"lang": "ko-KR"})

    phs = []
    for ph in slide.placeholders:
        if ph.has_text_frame:
            phs.append((_ph_top_inches(ph), ph))
    phs.sort(key=lambda x: x[0])

    print(f"  [PH] {len(phs)}개  tops={[round(x[0],2) for x in phs]}", file=sys.stderr)
    for i, (_, ph) in enumerate(phs):
        _write(ph, deck_title if i == 0 else slide_title)


def _cover_has_dark_bg(prs, cover_idx: int) -> bool:
    """표지 슬라이드 마스터에 이미지 배경이 있으면 어두운 배경으로 간주"""
    from pptx.oxml.ns import qn as _qn
    try:
        master = prs.slides[cover_idx].slide_layout.slide_master
        # 마스터에 blip(이미지) 배경이 있으면 → 어두운 배경
        if master.element.find(f".//{_qn('a:blip')}") is not None:
            return True
        # 단색 배경 밝기 확인
        for clr in master.element.findall(f".//{_qn('a:srgbClr')}"):
            val = clr.get("val", "FFFFFF")
            r, g, b = int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
            if (r * 299 + g * 587 + b * 114) / 1000 < 100:
                return True
    except Exception:
        pass
    return False


def build_cover(slide, spec, pal, font):
    """표지: 제목은 placeholder에서 채워짐. 부제목만 textbox로 그림."""
    items    = spec.get("items") or []
    subtitle = items[0].get("description", "") if items else ""
    dark_bg  = spec.get("_dark_bg", False)
    sc       = pal.gray_400 if dark_bg else pal.gray_600

    if subtitle:
        add_textbox(slide, CONTENT_X, 4.15, CONTENT_W, 0.55,
                    subtitle, size=15, color=sc,
                    align=PP_ALIGN.LEFT, font=font)


def build_list_2(slide, spec, pal, font):
    items = (spec.get("items") or [])[:2]
    gap = 0.28
    cw = (CONTENT_W - gap) / 2
    ch = 4.20  # fixed card height
    base_y = CONTENT_Y + (CONTENT_H - ch) / 2

    fills = [pal.primary,      pal.primary_pale]
    tcs   = [pal.white,        pal.dark]
    dcs   = [pal.primary_pale, pal.gray_600]

    for i, item in enumerate(items):
        cx = CONTENT_X + i * (cw + gap)
        cy = base_y + 0.08

        add_round(slide, cx, cy, cw, ch, fills[i], None if i == 0 else pal.gray_200, 1.0)
        # thin top accent line
        add_rect(slide, cx, cy, cw, 0.05, pal.primary if i == 1 else pal.dark_mid)

        # number badge
        badge_c = pal.white if i == 0 else pal.primary
        badge_t = pal.primary if i == 0 else pal.white
        add_oval(slide, cx + 0.28, cy + 0.22, 0.62, 0.62, badge_c)
        add_label(slide, MSO_SHAPE.OVAL, cx + 0.28, cy + 0.22, 0.62, 0.62,
                  f"0{i+1}", 15, badge_t, fill=None, bold=True, font=font)

        label = item.get("label", "")
        add_textbox(slide, cx + 0.28, cy + 1.00, cw - 0.55, 0.48,
                    label, size=17, color=tcs[i], bold=True, font=font)
        add_rect(slide, cx + 0.28, cy + 1.55, cw - 0.55, 0.04,
                 pal.white if i == 0 else pal.gray_200)

        desc = item.get("description", "")
        values = item.get("values") or []
        body = desc
        if values:
            body = (desc + "\n" if desc else "") + "\n".join(f"• {v}" for v in values)
        add_textbox(slide, cx + 0.28, cy + 1.68, cw - 0.55, ch - 2.05,
                    body, size=16, color=dcs[i], font=font, line_spacing_pt=12)


def build_list_3(slide, spec, pal, font):
    items = (spec.get("items") or [])[:3]
    gap = 0.22
    cw = (CONTENT_W - gap * 2) / 3
    ch = 4.20  # fixed card height — vertically centered in available area
    base_y = _cy(spec) + (CONTENT_H - ch) / 2

    fills  = [pal.primary,  pal.primary_pale, pal.white]
    lines  = [None,         pal.gray_200,     pal.gray_200]
    tcs    = [pal.white,    pal.dark,         pal.dark]
    dcs    = [pal.primary_pale, pal.gray_600, pal.gray_600]
    badge_fills = [pal.white,  pal.primary,   pal.primary]
    badge_tcs   = [pal.primary, pal.white,    pal.white]

    for i, item in enumerate(items):
        cx = CONTENT_X + i * (cw + gap)
        cy = base_y + 0.08

        add_round(slide, cx, cy, cw, ch, fills[i], lines[i], 1.0)
        # thin top line — no orange
        add_rect(slide, cx, cy, cw, 0.05, pal.primary if i > 0 else pal.dark_mid)

        mid_x = cx + (cw - 0.56) / 2
        add_oval(slide, mid_x, cy + 0.20, 0.56, 0.56, badge_fills[i])
        add_label(slide, MSO_SHAPE.OVAL, mid_x, cy + 0.20, 0.56, 0.56,
                  f"{i+1:02d}", 14, badge_tcs[i], fill=None, bold=True, font=font)

        label = item.get("label", "")
        add_textbox(slide, cx + 0.18, cy + 0.92, cw - 0.36, 0.46,
                    label, size=16, color=tcs[i], bold=True,
                    align=PP_ALIGN.CENTER, font=font)
        add_rect(slide, cx + 0.24, cy + 1.45, cw - 0.48, 0.03,
                 pal.white if i == 0 else pal.gray_200)

        desc = item.get("description", "")
        values = item.get("values") or []
        body = desc
        if values:
            body = (desc + "\n" if desc else "") + "\n".join(f"• {v}" for v in values)
        add_textbox(slide, cx + 0.18, cy + 1.56, cw - 0.36, ch - 1.76,
                    body, size=16, color=dcs[i], font=font, line_spacing_pt=12)


def build_list_4(slide, spec, pal, font):
    items = (spec.get("items") or [])[:4]
    gap = 0.18
    cw = (CONTENT_W - gap) / 2
    ch = (CONTENT_H - gap) / 2  # fixed row height based on content area
    base_y = _cy(spec) + (CONTENT_H - ch * 2 - gap) / 2

    for i, item in enumerate(items):
        col, row = i % 2, i // 2
        cx = CONTENT_X + col * (cw + gap)
        cy = base_y + 0.08 + row * (ch + gap)

        add_round(slide, cx, cy, cw, ch, pal.white, pal.gray_200, 1.0)
        add_rect(slide, cx, cy, cw, 0.05, pal.primary)

        num_c = pal.primary_pale
        add_round(slide, cx + 0.18, cy + 0.14, 0.44, 0.44, num_c, None, 0)
        add_label(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                  cx + 0.18, cy + 0.14, 0.44, 0.44,
                  f"0{i+1}", 13, pal.primary, fill=None, bold=True, font=font)

        label = item.get("label", "")
        add_textbox(slide, cx + 0.74, cy + 0.10, cw - 0.88, 0.38,
                    label, size=15, color=pal.dark, bold=True, font=font)

        desc = item.get("description", "")
        values = item.get("values") or []
        body = desc
        if values:
            body = (desc + "\n" if desc else "") + "\n".join(f"• {v}" for v in values)
        add_textbox(slide, cx + 0.18, cy + 0.60, cw - 0.36, ch - 0.72,
                    body, size=13, color=pal.gray_600, font=font, line_spacing_pt=14)


def build_list_5(slide, spec, pal, font):
    items = spec.get("items") or []
    n = min(len(items), 6)
    gap = 0.10
    base_y = _cy(spec)
    avail_h = SLIDE_H - base_y - 0.30
    ih = (avail_h - gap * (n - 1)) / max(n, 1)

    for i, item in enumerate(items[:n]):
        cy = base_y + 0.08 + i * (ih + gap)
        add_round(slide, CONTENT_X, cy, CONTENT_W, ih, pal.white, pal.gray_200, 0.75)
        add_rect(slide, CONTENT_X, cy, 0.07, ih, pal.primary)

        add_label(slide, MSO_SHAPE.RECTANGLE,
                  CONTENT_X + 0.14, cy, 0.58, ih,
                  f"{i+1:02d}", 14, pal.primary,
                  fill=pal.primary_pale, bold=True, font=font)

        label = item.get("label", "")
        add_textbox(slide, CONTENT_X + 0.84, cy + 0.05, 3.20, ih - 0.10,
                    label, size=14, color=pal.dark, bold=True,
                    anchor=MSO_ANCHOR.MIDDLE, font=font)
        add_rect(slide, CONTENT_X + 4.10, cy + ih * 0.18, 0.04, ih * 0.64, pal.gray_200)

        desc = item.get("description", "")
        values = item.get("values") or []
        body = desc
        if values:
            body = (desc + "\n" if desc else "") + "\n".join(f"• {v}" for v in values)
        add_textbox(slide, CONTENT_X + 4.24, cy + 0.05, CONTENT_W - 4.32, ih - 0.10,
                    body, size=13, color=pal.gray_600,
                    anchor=MSO_ANCHOR.MIDDLE, font=font)


def build_compare_2(slide, spec, pal, font):
    items = (spec.get("items") or [])[:2]
    gap = 0.35
    cw = (CONTENT_W - gap) / 2
    hdr_h = 0.52
    base_y = _cy(spec)
    hdr_y = base_y + 0.08
    fills = [pal.primary, pal.dark_mid]

    for i, item in enumerate(items):
        cx = CONTENT_X + i * (cw + gap)
        add_round(slide, cx, hdr_y, cw, hdr_h, fills[i])
        add_label(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, hdr_y, cw, hdr_h,
                  item.get("label", ""), 16, pal.white, fill=None, bold=True, font=font)

        values = item.get("values") or []
        desc = item.get("description", "")
        if desc and not values:
            values = [desc]

        val_y = hdr_y + hdr_h + 0.12
        total_h = SLIDE_H - hdr_y - hdr_h - 0.35
        vh = min(total_h / max(len(values), 1), 0.78)
        pale = pal.primary_pale if i == 0 else pal.gray_100

        for j, val in enumerate(values):
            vy = val_y + j * (vh + 0.08)
            add_round(slide, cx, vy, cw, vh, pale, pal.gray_200, 0.75)
            add_textbox(slide, cx + 0.18, vy, cw - 0.36, vh,
                        val, size=14, color=pal.dark,
                        anchor=MSO_ANCHOR.MIDDLE, font=font)


def build_compare_3(slide, spec, pal, font):
    items = (spec.get("items") or [])[:3]
    gap = 0.20
    cw = (CONTENT_W - gap * 2) / 3
    hdr_h = 0.52
    base_y = _cy(spec)
    hdr_y = base_y + 0.08
    fills = [pal.primary, pal.primary_light, pal.dark_mid]
    pales = [pal.primary_pale, pal.gray_100, pal.gray_100]

    for i, item in enumerate(items):
        cx = CONTENT_X + i * (cw + gap)
        add_round(slide, cx, hdr_y, cw, hdr_h, fills[i])
        add_label(slide, MSO_SHAPE.ROUNDED_RECTANGLE, cx, hdr_y, cw, hdr_h,
                  item.get("label", ""), 15, pal.white, fill=None, bold=True, font=font)

        values = item.get("values") or []
        desc = item.get("description", "")
        if desc and not values:
            values = [desc]

        val_y = hdr_y + hdr_h + 0.12
        vh = 0.58
        for j, val in enumerate(values):
            vy = val_y + j * (vh + 0.08)
            add_round(slide, cx, vy, cw, vh, pales[i], pal.gray_200, 0.75)
            add_textbox(slide, cx + 0.14, vy, cw - 0.28, vh,
                        val, size=13, color=pal.dark,
                        anchor=MSO_ANCHOR.MIDDLE, font=font)


def build_roadmap(slide, spec, pal, font):
    items = spec.get("items") or []
    n = min(len(items), 5)
    if n == 0:
        return

    base_y = _cy(spec)
    avail_h = SLIDE_H - base_y - 0.30
    slot_w = CONTENT_W / n

    # timeline positions
    tl_y   = base_y + avail_h * 0.20   # center Y of timeline
    node_d = 0.82                        # node circle diameter (larger to fit labels)

    # background connector line
    lx = CONTENT_X + slot_w * 0.5
    ly = tl_y + (node_d - 0.05) / 2
    add_rect(slide, lx, ly, CONTENT_W - slot_w, 0.05, pal.primary_light)

    for i, item in enumerate(items[:n]):
        center_x = CONTENT_X + slot_w * i + slot_w / 2
        nx = center_x - node_d / 2

        is_mid = (i == n // 2)
        nfill  = pal.primary if is_mid else pal.white
        ntc    = pal.white   if is_mid else pal.primary

        # node circle — use step number instead of full label to avoid wrapping
        step_label = f"{i+1}"
        add_oval(slide, nx, tl_y, node_d, node_d, nfill, pal.primary, 1.5)
        add_label(slide, MSO_SHAPE.OVAL, nx, tl_y, node_d, node_d,
                  step_label, 16, ntc, fill=None, bold=True, font=font)

        # step label text below node
        label_text = item.get("label", "")
        add_textbox(slide, nx - 0.10, tl_y + node_d + 0.06, node_d + 0.20, 0.36,
                    label_text, size=12, color=pal.dark, bold=True,
                    align=PP_ALIGN.CENTER, font=font)

        # description card below node (pushed down to leave room for label text)
        card_x = CONTENT_X + slot_w * i + 0.10
        card_w = slot_w - 0.20
        card_y = tl_y + node_d + 0.50
        card_h = base_y + avail_h - card_y - 0.05

        cfill = pal.primary      if is_mid else pal.primary_pale
        cline = None             if is_mid else pal.gray_200
        dc    = pal.white        if is_mid else pal.gray_600

        desc = item.get("description", "")
        values = item.get("values") or []
        body = desc
        if values:
            body = (desc + "\n" if desc else "") + "\n".join(f"• {v}" for v in values)
        add_round(slide, card_x, card_y, card_w, card_h, cfill, cline, 1.0)
        add_textbox(slide, card_x + 0.10, card_y + 0.12, card_w - 0.20, card_h - 0.20,
                    body, size=13, color=dc, font=font,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP)


def build_flow_connect(slide, spec, pal, font):
    items = spec.get("items") or []
    n = min(len(items), 6)
    if n == 0:
        return

    cols = min(n, 3)
    rows = math.ceil(n / cols)
    gx, gy = 0.22, 0.22
    nw = (CONTENT_W - gx * (cols - 1)) / cols
    base_y = _cy(spec)
    avail_h = SLIDE_H - base_y - 0.30
    nh = (avail_h - gy * (rows - 1)) / rows

    for i, item in enumerate(items[:n]):
        col, row = i % cols, i // cols
        cx = CONTENT_X + col * (nw + gx)
        cy = base_y + 0.08 + row * (nh + gy)
        is_first = (i == 0)
        fill = pal.primary      if is_first else pal.white
        line = None             if is_first else pal.gray_200
        tc   = pal.white        if is_first else pal.dark
        dc   = pal.primary_pale if is_first else pal.gray_600

        add_round(slide, cx, cy, nw, nh, fill, line, 1.0)
        add_rect(slide, cx, cy, nw, 0.05, pal.primary if is_first else pal.primary_light)

        add_textbox(slide, cx + 0.18, cy + 0.18, nw - 0.36, 0.40,
                    item.get("label", ""), size=15, color=tc, bold=True, font=font)
        add_rect(slide, cx + 0.18, cy + 0.60, nw - 0.36, 0.03,
                 pal.white if is_first else pal.gray_200)
        desc = item.get("description", "")
        values = item.get("values") or []
        body = desc
        if values:
            body = (desc + "\n" if desc else "") + "\n".join(f"• {v}" for v in values)
        add_textbox(slide, cx + 0.18, cy + 0.70, nw - 0.36, nh - 0.84,
                    body, size=13, color=dc, font=font)


def build_table_simple(slide, spec, pal, font):
    items = spec.get("items") or []
    if not items:
        return

    n_cols = max((len(item.get("values") or []) for item in items), default=0) + 1
    n_rows = len(items)
    base_y = _cy(spec)
    avail_h = SLIDE_H - base_y - 0.20
    label_w = min(3.00, CONTENT_W * 0.30)
    val_w = (CONTENT_W - label_w) / max(n_cols - 1, 1) if n_cols > 1 else 0
    row_h = min(avail_h / (n_rows + 1), 0.68)
    hdr_h = row_h * 1.05
    table_y = base_y + 0.10

    add_rect(slide, CONTENT_X, table_y, label_w, hdr_h, pal.primary)
    add_label(slide, MSO_SHAPE.RECTANGLE, CONTENT_X, table_y, label_w, hdr_h,
              "항목", 13, pal.white, fill=None, bold=True, font=font)
    for j in range(n_cols - 1):
        hx = CONTENT_X + label_w + j * val_w
        add_rect(slide, hx, table_y, val_w, hdr_h, pal.primary_light)
        add_label(slide, MSO_SHAPE.RECTANGLE, hx, table_y, val_w, hdr_h,
                  f"항목 {j+1}", 12, pal.dark, fill=None, bold=True, font=font)

    for i, item in enumerate(items):
        ry = table_y + hdr_h + i * row_h
        bg = pal.white if i % 2 == 0 else pal.gray_100
        add_rect(slide, CONTENT_X, ry, CONTENT_W, row_h, bg, pal.gray_200, 0.5)
        add_textbox(slide, CONTENT_X + 0.14, ry, label_w - 0.14, row_h,
                    item.get("label", ""), size=13, color=pal.dark, bold=True,
                    anchor=MSO_ANCHOR.MIDDLE, font=font)
        for j, val in enumerate(item.get("values") or []):
            vx = CONTENT_X + label_w + j * val_w
            add_textbox(slide, vx + 0.10, ry, val_w - 0.20, row_h,
                        val, size=13, color=pal.gray_600,
                        anchor=MSO_ANCHOR.MIDDLE, font=font)


def build_table_detail(slide, spec, pal, font):
    items = spec.get("items") or []
    if not items:
        return

    n_cols = max((len(item.get("values") or []) for item in items), default=0) + 1
    n_rows = len(items)
    base_y = _cy(spec)
    avail_h = SLIDE_H - base_y - 0.20
    label_w = min(2.60, CONTENT_W * 0.25)
    val_w = (CONTENT_W - label_w) / max(n_cols - 1, 1) if n_cols > 1 else 0
    row_h = min(avail_h / (n_rows + 1), 0.55)
    hdr_h = row_h * 1.15
    table_y = base_y + 0.10

    add_rect(slide, CONTENT_X, table_y, label_w, hdr_h, pal.primary)
    add_label(slide, MSO_SHAPE.RECTANGLE, CONTENT_X, table_y, label_w, hdr_h,
              "항목", 12, pal.white, fill=None, bold=True, font=font)
    for j in range(n_cols - 1):
        hx = CONTENT_X + label_w + j * val_w
        add_rect(slide, hx, table_y, val_w, hdr_h, pal.primary_light)
        add_label(slide, MSO_SHAPE.RECTANGLE, hx, table_y, val_w, hdr_h,
                  f"항목 {j+1}", 11, pal.dark, fill=None, bold=True, font=font)

    for i, item in enumerate(items):
        ry = table_y + hdr_h + i * row_h
        bg = pal.white if i % 2 == 0 else pal.gray_100
        add_rect(slide, CONTENT_X, ry, CONTENT_W, row_h, bg, pal.gray_200, 0.5)
        add_textbox(slide, CONTENT_X + 0.12, ry, label_w - 0.12, row_h,
                    item.get("label", ""), size=12, color=pal.dark, bold=True,
                    anchor=MSO_ANCHOR.MIDDLE, font=font)
        for j, val in enumerate(item.get("values") or []):
            vx = CONTENT_X + label_w + j * val_w
            add_textbox(slide, vx + 0.08, ry, val_w - 0.16, row_h,
                        val, size=12, color=pal.gray_600,
                        anchor=MSO_ANCHOR.MIDDLE, font=font)


# ── 디스패치 테이블 ───────────────────────────────────────────────────────────
BUILDERS = {
    "COVER":        build_cover,
    "LIST_2":       build_list_2,
    "LIST_3":       build_list_3,
    "LIST_4":       build_list_4,
    "LIST_5":       build_list_5,
    "COMPARE_2":    build_compare_2,
    "COMPARE_3":    build_compare_3,
    "ROADMAP":      build_roadmap,
    "FLOW_CONNECT": build_flow_connect,
    "TABLE_SIMPLE": build_table_simple,
    "TABLE_DETAIL": build_table_detail,
}


# ═══════════════════════════════════════════════════════════════════════════════
# 슬라이드 복제 유틸
# ═══════════════════════════════════════════════════════════════════════════════

def clone_slide_full(prs, tmpl_idx: int):
    """spTree 전체 복제 (표지용 — 디자인 100% 보존).
    레이아웃 placeholder hint text가 비쳐 보이지 않도록 빈 override도 주입.
    """
    from pptx.oxml.ns import qn as _qn
    tmpl = prs.slides[tmpl_idx]
    new_slide = prs.slides.add_slide(tmpl.slide_layout)

    # add_slide가 만든 layout placeholder override shapes 저장
    layout_ph_spElems = {
        sp.find(f".//{_qn('p:ph')}").get("idx", "0"): copy.deepcopy(sp)
        for sp in new_slide.shapes._spTree.findall(_qn("p:sp"))
        if sp.find(f".//{_qn('p:ph')}") is not None
    }

    # spTree 전체 교체
    new_tree  = new_slide.shapes._spTree
    tmpl_tree = tmpl.shapes._spTree
    for child in list(new_tree):
        new_tree.remove(child)
    for child in tmpl_tree:
        new_tree.append(copy.deepcopy(child))

    # 슬라이드에 없는 layout placeholder → 빈 override 주입 (hint text 억제)
    existing_ph_idxs = {
        sp.find(f".//{_qn('p:ph')}").get("idx", "0")
        for sp in new_tree.findall(_qn("p:sp"))
        if sp.find(f".//{_qn('p:ph')}") is not None
    }
    for idx, sp_elem in layout_ph_spElems.items():
        if idx not in existing_ph_idxs:
            # 텍스트 비우기
            for txBody in sp_elem.findall(_qn("p:txBody")):
                for p in txBody.findall(f".//{_qn('a:p')}"):
                    for r in p.findall(_qn("a:r")):
                        p.remove(r)
            new_tree.append(sp_elem)

    return new_slide


def clone_slide(prs, tmpl_idx: int):
    """내지용 복제 — layout placeholder 유지 + 템플릿 장식 shapes 추가"""
    from pptx.oxml.ns import qn as _qn
    tmpl = prs.slides[tmpl_idx]
    new_slide = prs.slides.add_slide(tmpl.slide_layout)
    new_tree  = new_slide.shapes._spTree
    tmpl_tree = tmpl.shapes._spTree

    COPY_TAGS = {_qn("p:sp"), _qn("p:pic"), _qn("p:grpSp"),
                 _qn("p:cxnSp"), _qn("p:graphicFrame")}
    for child in tmpl_tree:
        if child.tag not in COPY_TAGS:
            continue
        if child.tag == _qn("p:sp"):
            if child.find(f".//{_qn('p:ph')}") is not None:
                continue
        new_tree.append(copy.deepcopy(child))
    return new_slide


def clear_text(slide):
    """슬라이드의 모든 텍스트 프레임을 비움 (shape 위치·색상은 유지)"""
    for shape in slide.shapes:
        if shape.has_text_frame:
            try:
                tf = shape.text_frame
                for para in tf.paragraphs:
                    for run in para.runs:
                        run.text = ""
                # 첫 단락만 남기고 나머지 제거
                from pptx.oxml.ns import qn
                txBody = tf._txBody
                paras = txBody.findall(qn("a:p"))
                for p in paras[1:]:
                    txBody.remove(p)
            except Exception:
                pass




def detect_content_y(slide) -> float:
    """슬라이드 상단 헤더 영역 bottom + 여백 → 본문 시작 Y (인치).
    top<2.0in이고 height<1.5in인 모든 shape을 헤더로 간주."""
    bottoms = []
    for shape in slide.shapes:
        try:
            top_in = (shape.top or 0) / 914400
            h_in   = (shape.height or 0) / 914400
            if 0 < top_in < 2.0 and h_in < 1.5:
                bottoms.append(top_in + h_in)
        except Exception:
            pass
    if bottoms:
        return max(bottoms) + 0.15
    return CONTENT_Y


def remove_layout_hint_shapes(prs):
    """레이아웃에 박힌 '제목을 입력해주세요' 같은 힌트 텍스트박스 제거.
    placeholder가 아닌 일반 shape으로 들어간 경우를 처리."""
    from pptx.oxml.ns import qn as _qn
    hints = ["제목을 입력해주세요", "주제를 입력해주세요", "내용을 입력해주세요",
             "텍스트를 입력해주세요", "클릭하여 입력", "click to add"]
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            spTree = layout.shapes._spTree
            to_del = []
            for sp in spTree.findall(_qn("p:sp")):
                if sp.find(f".//{_qn('p:ph')}") is not None:
                    continue  # placeholder는 건드리지 않음
                text = "".join(
                    t.text for t in sp.findall(f".//{_qn('a:t')}") if t.text
                ).lower()
                if any(h.lower() in text for h in hints):
                    to_del.append(sp)
            for sp in to_del:
                spTree.remove(sp)


def remove_first_n_slides(prs, n: int):
    """처음 n개 슬라이드 제거 (원본 템플릿 슬라이드 정리)"""
    sldIdLst = prs.slides._sldIdLst
    to_remove = list(sldIdLst)[:n]
    rids = [el.rId for el in to_remove]
    for el in to_remove:
        sldIdLst.remove(el)
    for rId in rids:
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass


# ═══════════════════════════════════════════════════════════════════════════════
# 메인 빌드
# ═══════════════════════════════════════════════════════════════════════════════

def build(template_path: str, deck_path: str, tokens_path: str, output_path: str) -> dict:
    shutil.copy(template_path, output_path)
    prs = Presentation(output_path)

    deck   = json.loads(Path(deck_path).read_text(encoding="utf-8-sig"))
    tokens = json.loads(Path(tokens_path).read_text(encoding="utf-8-sig")) if Path(tokens_path).exists() else {}

    pal  = Palette(tokens)
    font = "Pretendard"  # 모든 텍스트는 Pretendard 고정

    # 레이아웃에 박힌 힌트 텍스트박스 제거 (출력 파일에만 적용)
    remove_layout_hint_shapes(prs)

    n_tmpl = len(prs.slides)
    cover_idx   = 0
    content_idx = 1 if n_tmpl > 1 else 0

    # 표지 배경 어두움 감지
    dark_bg = _cover_has_dark_bg(prs, cover_idx)

    # 본문 시작 Y를 내지 슬라이드에서 감지
    content_y = detect_content_y(prs.slides[content_idx])

    deck_title = deck.get("deck_title", "")
    skipped, added = [], 0
    for slide_spec in deck["slides"]:
        category = slide_spec.get("category", "LIST_3")
        builder  = BUILDERS.get(category)
        if builder is None:
            skipped.append({"index": slide_spec["index"], "category": category, "reason": "unknown_category"})
            continue

        if category == "COVER":
            slide = clone_slide_full(prs, cover_idx)
            clear_text(slide)
            suppress_all_layout_hints(slide)
            # 표지 placeholder (1개): 덱 제목
            fill_all_placeholders(slide, deck_title, "", font)
            slide_spec["_dark_bg"] = dark_bg
        else:
            # 내지: placeholder 2개 채우기 → 내용 그리기
            slide = clone_slide(prs, content_idx)
            clear_text(slide)
            suppress_all_layout_hints(slide)
            # 위에서부터: 1번째=덱 제목(타이틀), 2번째=슬라이드 제목
            fill_all_placeholders(slide, deck_title, slide_spec.get("title", ""), font)
            slide_spec["_content_y"] = content_y

        builder(slide, slide_spec, pal, font)
        added += 1

    # ⑤ 원본 템플릿 슬라이드 제거
    remove_first_n_slides(prs, n_tmpl)

    prs.save(output_path)
    return {
        "deck_title":   deck.get("deck_title", ""),
        "total_slides": len(deck["slides"]),
        "added":        added,
        "skipped":      skipped,
        "output":       output_path,
    }


def main():
    if len(sys.argv) != 5:
        print("사용법: python build_engine.py <template.pptx> <deck.json> <tokens.json> <output.pptx>",
              file=sys.stderr)
        sys.exit(1)

    template_path, deck_path, tokens_path, output_path = sys.argv[1:]

    print(f"\n[Build Engine v2] 빌드 시작", file=sys.stderr)
    print(f"  Template : {template_path}", file=sys.stderr)
    print(f"  Deck     : {deck_path}", file=sys.stderr)
    print(f"  Tokens   : {tokens_path}", file=sys.stderr)
    print(f"  Output   : {output_path}", file=sys.stderr)

    result = build(template_path, deck_path, tokens_path, output_path)

    print(f"\n[Build Result]", file=sys.stderr)
    print(f"  Title  : {result['deck_title']}", file=sys.stderr)
    print(f"  Total  : {result['total_slides']}", file=sys.stderr)
    print(f"  Added  : {result['added']}", file=sys.stderr)
    if result["skipped"]:
        print(f"  Skipped: {len(result['skipped'])}", file=sys.stderr)
        for s in result["skipped"]:
            print(f"    [{s['index']}] {s['category']} — {s['reason']}", file=sys.stderr)
    print(f"\n[Output] {result['output']}")


if __name__ == "__main__":
    main()
