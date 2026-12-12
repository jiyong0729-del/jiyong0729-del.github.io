# -*- coding: utf-8 -*-
"""
청년 독립률 분석 발표 PPT  — v2 디자인
무드: 밝고 깔끔 + 파스텔 포인트 (화이트 베이스 / 파랑·오렌지 파스텔)
내용·숫자는 원본과 1:1 동일. 디자인(색·레이아웃·장식)만 강화.
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
IMG = os.path.join(HERE, "images")

# ---------- 팔레트 (밝고 깔끔 + 파스텔) ----------
BG        = RGBColor(0xF7, 0xF9, 0xFC)   # 전체 배경(아주 옅은 블루그레이)
CARD      = RGBColor(0xFF, 0xFF, 0xFF)   # 카드 흰색
INK       = RGBColor(0x2B, 0x31, 0x3C)   # 본문 진한 글씨
SUB       = RGBColor(0x6A, 0x72, 0x82)   # 보조 글씨
FOOT      = RGBColor(0xAE, 0xB6, 0xC2)   # 푸터

# 포인트 컬러 (파스텔 + 선명 포인트)
BLUE      = RGBColor(0x4C, 0x7E, 0xF3)   # 독립할 이유 메인
BLUE_DK   = RGBColor(0x2F, 0x5A, 0xC6)
BLUE_PA   = RGBColor(0xE7, 0xEE, 0xFE)   # 파스텔 파랑 배경
ORANGE    = RGBColor(0xF5, 0x8A, 0x3C)   # 집값 요인 메인
ORANGE_DK = RGBColor(0xE2, 0x6D, 0x1E)
ORANGE_PA = RGBColor(0xFD, 0xEC, 0xDD)   # 파스텔 주황 배경
MINT      = RGBColor(0x35, 0xB8, 0x97)   # 채택/긍정 포인트
MINT_PA   = RGBColor(0xDE, 0xF4, 0xEE)
CORAL     = RGBColor(0xEF, 0x5A, 0x6B)   # 기각/주의 포인트
CORAL_PA  = RGBColor(0xFD, 0xE4, 0xE7)
VIOLET    = RGBColor(0x8B, 0x7D, 0xF0)   # 액센트 보조
GRAY_PA   = RGBColor(0xED, 0xF0, 0xF5)   # 중립 파스텔

WHITE     = RGBColor(0xFF, 0xFF, 0xFF)

# 표
HDR1      = RGBColor(0x4C, 0x7E, 0xF3)   # 머리글 파랑
HDR2      = RGBColor(0x3A, 0x66, 0xD6)   # 머리글 진한 파랑(구분열)
ROW_ALT   = RGBColor(0xF2, 0xF6, 0xFE)
ROW_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE      = RGBColor(0xDD, 0xE4, 0xF0)

RED, GREEN = CORAL, MINT
FONT = "맑은 고딕"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
BLANK = prs.slide_layouts[6]
FOOTER_TEXT = "청년은 집값 때문에 독립을 못 하는 걸까?  ·  경영정보학원론"


# ================= 저수준 헬퍼 =================
def _set_font(run, size=None, bold=None, color=None, name=FONT, italic=None):
    f = run.font
    f.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {}); rPr.append(el)
        el.set("typeface", name)
    if size is not None:  f.size = Pt(size)
    if bold is not None:  f.bold = bold
    if italic is not None: f.italic = italic
    if color is not None: f.color.rgb = color


def add_text(slide, l, t, w, h, lines, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    for m in ("margin_left","margin_right","margin_top","margin_bottom"):
        setattr(tf, m, 0)
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if isinstance(line, dict):
            line = [line]
        for rd in line:
            r = p.add_run()
            r.text = rd.get("t", "")
            _set_font(r, rd.get("size"), rd.get("bold"), rd.get("color"),
                      rd.get("name", FONT), rd.get("italic"))
        if line and line[0].get("space_after") is not None:
            p.space_after = Pt(line[0]["space_after"])
        if line and line[0].get("space_before") is not None:
            p.space_before = Pt(line[0]["space_before"])
        if line and line[0].get("line") is not None:
            p.line_spacing = line[0]["line"]
    return tb


def _set_gradient(shape, c1, c2, angle=90):
    """shape 채우기를 선형 그라데이션으로 (lxml 직접 조작)"""
    spPr = shape.fill._xPr  # fill element parent
    # 기존 fill 제거
    for tag in ("a:noFill","a:solidFill","a:gradFill","a:blipFill","a:pattFill","a:grpFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)
    grad = etree.SubElement(spPr, qn('a:gradFill'))
    gsLst = etree.SubElement(grad, qn('a:gsLst'))
    for pos, col in ((0, c1), (100000, c2)):
        gs = etree.SubElement(gsLst, qn('a:gs')); gs.set('pos', str(pos))
        clr = etree.SubElement(gs, qn('a:srgbClr'))
        clr.set('val', '%02X%02X%02X' % (col[0], col[1], col[2]))
    lin = etree.SubElement(grad, qn('a:lin'))
    lin.set('ang', str(int(angle * 60000))); lin.set('scaled', '1')
    # 위치 정렬
    ln = spPr.find(qn('a:ln'))
    if ln is not None:
        spPr.remove(ln); spPr.append(ln)


def _add_shadow(shape, blur=0.08, dist=0.045, alpha=76, dir=5400000):
    """부드러운 드롭 섀도우"""
    spPr = shape._element.spPr
    effLst = spPr.find(qn('a:effectLst'))
    if effLst is None:
        effLst = etree.SubElement(spPr, qn('a:effectLst'))
    sh = etree.SubElement(effLst, qn('a:outerShdw'))
    sh.set('blurRad', str(Emu(Inches(blur))))
    sh.set('dist', str(Emu(Inches(dist))))
    sh.set('dir', str(dir)); sh.set('rotWithShape', '0')
    clr = etree.SubElement(sh, qn('a:srgbClr')); clr.set('val', '9AA6B8')
    a = etree.SubElement(clr, qn('a:alpha')); a.set('val', str(alpha * 1000))


def add_rect(slide, l, t, w, h, fill=None, grad=None, line_color=None, line_w=None,
             round_=False, radius=0.08, shadow=False):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE, l, t, w, h)
    if round_:
        try: shp.adjustments[0] = radius
        except Exception: pass
    if grad is not None:
        shp.fill.solid()  # init
        _set_gradient(shp, grad[0], grad[1], grad[2] if len(grad) > 2 else 90)
    elif fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color; shp.line.width = Pt(line_w or 1)
    shp.shadow.inherit = False
    if shadow:
        _add_shadow(shp)
    return shp


def add_oval(slide, l, t, w, h, fill=None, grad=None, shadow=False):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, l, t, w, h)
    if grad is not None:
        shp.fill.solid(); _set_gradient(shp, grad[0], grad[1], grad[2] if len(grad)>2 else 90)
    elif fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    shp.line.fill.background(); shp.shadow.inherit = False
    if shadow: _add_shadow(shp)
    return shp


def bg_fill(slide, color=BG):
    add_rect(slide, 0, 0, SW, SH, fill=color)


def deco_blobs(slide):
    """배경 장식: 옅은 원 몇 개 (파스텔)"""
    add_oval(slide, Inches(11.2), Inches(-1.1), Inches(3.4), Inches(3.4), fill=BLUE_PA)
    add_oval(slide, Inches(-1.0), Inches(5.9), Inches(2.6), Inches(2.6), fill=ORANGE_PA)


def slide_base(title_text, page_no, kicker=None, accent=BLUE):
    s = prs.slides.add_slide(BLANK)
    bg_fill(s)
    deco_blobs(s)
    # 좌측 악센트 바
    add_rect(s, Inches(0.55), Inches(0.5), Inches(0.14), Inches(0.62),
             grad=(accent, _lighten(accent)), round_=True, radius=0.5)
    # kicker (작은 라벨)
    ty = Inches(0.42)
    if kicker:
        add_text(s, Inches(0.82), Inches(0.4), Inches(8), Inches(0.3),
                 [[{"t": kicker, "size": 11, "bold": True, "color": accent}]])
        ty = Inches(0.66)
    add_text(s, Inches(0.82), ty, Inches(11.3), Inches(0.8),
             [[{"t": title_text, "size": 29, "bold": True, "color": INK}]],
             anchor=MSO_ANCHOR.TOP)
    # 얇은 구분선
    add_rect(s, Inches(0.82), Inches(1.4) if kicker else Inches(1.28),
             Inches(11.7), Pt(1.4), fill=LINE)
    # 푸터
    add_text(s, Inches(0.82), Inches(7.05), Inches(10.5), Inches(0.33),
             [[{"t": FOOTER_TEXT, "size": 9, "color": FOOT}]], anchor=MSO_ANCHOR.MIDDLE)
    add_oval(s, Inches(12.5), Inches(7.04), Inches(0.34), Inches(0.34), fill=accent)
    add_text(s, Inches(12.5), Inches(7.04), Inches(0.34), Inches(0.34),
             [[{"t": str(page_no), "size": 10, "bold": True, "color": WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return s


def _lighten(c, f=0.35):
    return RGBColor(int(c[0]+(255-c[0])*f), int(c[1]+(255-c[1])*f), int(c[2]+(255-c[2])*f))


def card(slide, l, t, w, h, fill=CARD, accent=None, shadow=True, radius=0.05):
    shp = add_rect(slide, l, t, w, h, fill=fill, round_=True, radius=radius, shadow=shadow)
    if accent is not None:
        # 좌측 컬러 바
        add_rect(slide, l, t + Emu(Inches(0.18)), Inches(0.1), h - Emu(Inches(0.36)),
                 grad=(accent, _lighten(accent)), round_=True, radius=0.5)
    return shp


def add_picture_fit(slide, path, l, t, w, h, shadow=True, frame=True):
    from PIL import Image
    with Image.open(path) as im:
        iw_px, ih_px = im.size
    iw, ih = Emu(int(iw_px)), Emu(int(ih_px))
    scale = min(w/iw, h/ih)
    nw, nh = int(iw*scale), int(ih*scale)
    nl = int(l + (w-nw)/2); nt = int(t + (h-nh)/2)
    if frame:
        pad = Emu(Inches(0.12))
        add_rect(slide, nl-pad, nt-pad, nw+2*pad, nh+2*pad, fill=CARD,
                 round_=True, radius=0.03, shadow=shadow)
    return slide.shapes.add_picture(path, nl, nt, nw, nh)


def _cell_runs(cell, runs, align=PP_ALIGN.LEFT, size=11, color=INK, bold=False,
               fill=None, anchor=MSO_ANCHOR.MIDDLE):
    if fill is not None:
        cell.fill.solid(); cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = anchor
    cell.margin_left = Inches(0.1); cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.03); cell.margin_bottom = Inches(0.03)
    tf = cell.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    if isinstance(runs, str):
        runs = [{"t": runs}]
    for rd in runs:
        r = p.add_run(); r.text = rd.get("t", "")
        _set_font(r, rd.get("size", size), rd.get("bold", bold),
                  rd.get("color", color))


def _no_borders(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for tag in ('a:lnL','a:lnR','a:lnT','a:lnB'):
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
        ln = etree.SubElement(tcPr, qn(tag))
        ln.set('w','3175'); ln.set('cap','flat')
        nofill = etree.SubElement(ln, qn('a:solidFill'))
        c = etree.SubElement(nofill, qn('a:srgbClr')); c.set('val','FFFFFF')
        a = etree.SubElement(c, qn('a:alpha')); a.set('val','0')
    # reorder: borders must precede fill — simplest: move fill to end
    fill = tcPr.find(qn('a:solidFill'))


def make_table(slide, l, t, w, h, data, col_widths, row_heights,
               header_fill=HDR1, header_color=WHITE, base_size=11, header_size=11.5):
    nrows, ncols = len(data), len(data[0])
    gtbl = slide.shapes.add_table(nrows, ncols, l, t, w, h)
    tbl = gtbl.table
    tbl.first_row = False; tbl.horz_banding = False
    tblPr = tbl._tbl.tblPr
    for child in list(tblPr):
        if child.tag == qn('a:tableStyleId'):
            tblPr.remove(child)
    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = cw
    for i in range(min(len(row_heights), nrows)):
        tbl.rows[i].height = row_heights[i]
    for i, row in enumerate(data):
        for j, cd in enumerate(row):
            cell = tbl.cell(i, j)
            if i == 0:
                _cell_runs(cell, cd, align=PP_ALIGN.CENTER, size=header_size,
                           color=header_color, bold=True, fill=header_fill)
            else:
                default_fill = ROW_ALT if i % 2 == 0 else ROW_WHITE
                align = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                custom_fill = None
                if isinstance(cd, dict):
                    if "fill" in cd: custom_fill = cd["fill"]
                    cd = cd.get("runs", "")
                _cell_runs(cell, cd, align=align, size=base_size, color=INK,
                           fill=custom_fill or default_fill)
    return tbl


def note(slide, l, t, w, lines, size=8.5, color=SUB):
    add_text(slide, l, t, w, Inches(0.6),
             [[{"t": x, "size": size, "color": color, "italic": True}] for x in lines])


def chip(slide, l, t, text, fg, bg):
    w = Inches(0.4 + 0.14*len(text))
    add_rect(slide, l, t, w, Inches(0.42), fill=bg, round_=True, radius=0.5)
    add_text(slide, l, t, w, Inches(0.42),
             [[{"t": text, "size": 11, "bold": True, "color": fg}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return w


# ======================================================================
# ① 표지
# ======================================================================
s = prs.slides.add_slide(BLANK)
bg_fill(s, BG)
# 큰 장식 블롭
add_oval(s, Inches(9.3), Inches(-2.2), Inches(6.5), Inches(6.5), fill=BLUE_PA)
add_oval(s, Inches(10.6), Inches(2.4), Inches(3.6), Inches(3.6), fill=ORANGE_PA)
add_oval(s, Inches(-1.8), Inches(4.6), Inches(4.3), Inches(4.3), fill=MINT_PA)
# 상단 kicker 칩
add_rect(s, Inches(1.1), Inches(1.7), Inches(3.5), Inches(0.5),
         fill=WHITE, round_=True, radius=0.5, shadow=True)
add_text(s, Inches(1.1), Inches(1.7), Inches(3.5), Inches(0.5),
         [[{"t": "경영정보학원론 · 팀 프로젝트", "size": 12, "bold": True, "color": BLUE}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# 제목
add_text(s, Inches(1.1), Inches(2.55), Inches(9.6), Inches(2.0),
         [[{"t": "청년은 집값 때문에 독립을 못 하는 걸까,", "size": 34, "bold": True, "color": INK, "line": 1.15}],
          [{"t": "독립할 ", "size": 34, "bold": True, "color": INK},
           {"t": "'이유'", "size": 34, "bold": True, "color": ORANGE},
           {"t": "가 없는 걸까?", "size": 34, "bold": True, "color": INK}]])
# 밑줄 악센트
add_rect(s, Inches(1.13), Inches(4.5), Inches(2.3), Inches(0.1),
         grad=(ORANGE, BLUE, 0), round_=True, radius=0.5)
# 부제
add_text(s, Inches(1.1), Inches(4.8), Inches(9.5), Inches(0.5),
         [[{"t": "수도권 66개 시군구 청년 독립률 결정요인 분석", "size": 16, "color": SUB}]])
# 하단 메타
add_text(s, Inches(1.1), Inches(6.35), Inches(10), Inches(0.5),
         [[{"t": "2026.11.25   ·   완혁 · 현승 · 지용", "size": 12.5, "bold": True, "color": BLUE_DK}]])


# ======================================================================
# ② 집값 때문에 독립을 못 한다?
# ======================================================================
s = slide_base("집값 때문에 독립을 못 한다?", 2, kicker="문제 제기", accent=ORANGE)
cy, ch = Inches(1.75), Inches(3.0)
# 통념
card(s, Inches(0.82), cy, Inches(5.75), ch, fill=ORANGE_PA, accent=ORANGE)
add_text(s, Inches(1.2), Inches(1.98), Inches(5.0), Inches(0.5),
         [[{"t": "통념", "size": 15, "bold": True, "color": ORANGE_DK}]])
add_text(s, Inches(1.2), Inches(2.55), Inches(5.1), Inches(2.2),
         [[{"t": '"집값이 비싸서 청년이 독립을 못 한다"', "size": 14.5, "bold": True, "color": INK, "space_after": 12}],
          [{"t": "·  정부 청년 주거정책도 주거비 지원 중심", "size": 12.5, "color": INK, "space_after": 7}],
          [{"t": "·  청년월세 지원 · 전월세 보증금 대출", "size": 12.5, "color": INK}]])
# 실제
card(s, Inches(6.78), cy, Inches(5.75), ch, fill=BLUE_PA, accent=BLUE)
add_text(s, Inches(7.16), Inches(1.98), Inches(5.0), Inches(0.5),
         [[{"t": "청년의 실제", "size": 15, "bold": True, "color": BLUE_DK}]])
add_text(s, Inches(7.16), Inches(2.55), Inches(5.1), Inches(2.2),
         [[{"t": '"학교나 회사 때문에 자취를 시작한다"', "size": 14.5, "bold": True, "color": INK, "space_after": 12}],
          [{"t": "·  집이 싸서 독립하는 게 아니라", "size": 12.5, "color": INK, "space_after": 7}],
          [{"t": "·  갈 이유가 있는 곳에서 독립한다", "size": 12.5, "color": INK}]])
# 질문 바 (그라데이션)
qb = add_rect(s, Inches(0.82), Inches(5.05), Inches(11.71), Inches(1.05),
              grad=(BLUE_DK, VIOLET, 0), round_=True, radius=0.12, shadow=True)
add_text(s, Inches(0.82), Inches(5.05), Inches(11.71), Inches(1.05),
         [[{"t": "정책은 맞는 곳을 보고 있을까?", "size": 20, "bold": True, "color": WHITE}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
note(s, Inches(0.82), Inches(6.35), Inches(11),
     ["의사결정자: 국토교통부 · 수도권 지자체    /    출처: 완혁이 찾은 정책·기사"])


# ======================================================================
# ③ 세 가지 가설
# ======================================================================
s = slide_base("세 가지 가설", 3, kicker="가설", accent=BLUE)
cards3 = [
    ("H1", "통념", ORANGE, ORANGE_PA, ["주거비 부담이 클수록", "청년 독립률이 낮다"]),
    ("H2", "대안 설명", BLUE, BLUE_PA, ["일자리·대학이 많을수록", "청년 독립률이 높다"]),
    ("H3", "지역 차이", VIOLET, GRAY_PA, ["집값의 효과는", "서울과 인천·경기에서", "다르다"]),
]
cw, gap, x0, cy, ch = Inches(3.82), Inches(0.21), Inches(0.82), Inches(1.95), Inches(3.5)
for i, (tag, head, hc, bg, body) in enumerate(cards3):
    x = x0 + i*(cw+gap)
    card(s, x, cy, cw, ch, fill=CARD, accent=hc)
    # 원형 배지
    add_oval(s, x+Inches(0.35), cy+Inches(0.38), Inches(0.95), Inches(0.95),
             grad=(hc, _lighten(hc)), shadow=True)
    add_text(s, x+Inches(0.35), cy+Inches(0.38), Inches(0.95), Inches(0.95),
             [[{"t": tag, "size": 20, "bold": True, "color": WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, x+Inches(0.42), cy+Inches(1.55), cw-Inches(0.8), Inches(0.5),
             [[{"t": head, "size": 16, "bold": True, "color": hc}]])
    add_text(s, x+Inches(0.42), cy+Inches(2.15), cw-Inches(0.8), Inches(1.3),
             [[{"t": b, "size": 13.5, "color": INK, "line": 1.25}] for b in body])
note(s, Inches(0.82), Inches(5.65), Inches(12),
     ["원래 질문(월세 vs 보증금)은 H1 통념 안에서 그대로 검증한다"])


# ======================================================================
# ④ 변수 정의표
# ======================================================================
s = slide_base("집값 요인 vs 독립할 이유", 4, kicker="변수 정의", accent=BLUE)
data = [
    ["구분", "변수", "의미 · 측정"],
    [{"runs":[{"t":"종속","bold":True,"color":INK}]}, "청년 독립률", "20~34세 중 혼자 사는 비율 (1인가구 ÷ 청년 인구)"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}],"fill":ORANGE_PA}, {"runs":"보증금 장벽","fill":ORANGE_PA}, {"runs":"원룸 보증금이 연소득 몇 년치인가","fill":ORANGE_PA}],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}],"fill":ROW_WHITE}, {"runs":"월세 부담률","fill":ROW_WHITE}, {"runs":"연소득 중 월세로 나가는 비율","fill":ROW_WHITE}],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}],"fill":ORANGE_PA}, {"runs":"월세화 비율","fill":ORANGE_PA}, {"runs":"원룸 거래 중 월세 비중 (전세가 사라진 정도)","fill":ORANGE_PA}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE_DK}],"fill":BLUE_PA}, {"runs":"일자리 밀도","fill":BLUE_PA}, {"runs":"인구 천 명당 사업체 종사자 수","fill":BLUE_PA}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE_DK}],"fill":ROW_WHITE}, {"runs":"대학 규모","fill":ROW_WHITE}, {"runs":"청년 천 명당 4년제 대학 졸업자 수","fill":ROW_WHITE}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE_DK}],"fill":BLUE_PA}, {"runs":"서울 여부","fill":BLUE_PA}, {"runs":"일자리·대학·문화가 모인 곳 (서울 = 1)","fill":BLUE_PA}],
]
make_table(s, Inches(0.82), Inches(1.7), Inches(11.7), Inches(4.0), data,
           col_widths=[Inches(1.9), Inches(2.5), Inches(7.3)],
           row_heights=[Inches(0.55)] + [Inches(0.48)]*7, base_size=12, header_size=12.5)
note(s, Inches(0.82), Inches(6.2), Inches(12),
     ["포인트: 금액이 아니라 '소득 대비'로 측정 · 대학을 있다/없다가 아니라 '규모'로 측정"])


# ======================================================================
# ⑤ 데이터
# ======================================================================
s = slide_base("공개 데이터로 수도권 66개 시군구를 분석", 5, kicker="데이터", accent=MINT)
stats = [
    ("66", "곳", MINT, "수도권 시군구", "서울 25 · 인천 10 · 경기 31"),
    ("43.7", "만 건", ORANGE, "원룸(40㎡ 이하) 전월세 실거래", "전체 70.9만 건 중"),
    ("5", "종", BLUE, "공개 데이터", "KOSIS · 국토부 · 국세청 · 대학알리미"),
]
cw, gap, x0 = Inches(3.82), Inches(0.21), Inches(0.82)
for i, (num, unit, col, s1, s2) in enumerate(stats):
    x = x0 + i*(cw+gap)
    card(s, x, Inches(1.65), cw, Inches(1.75), fill=CARD, accent=col)
    add_text(s, x+Inches(0.4), Inches(1.82), cw-Inches(0.7), Inches(0.9),
             [[{"t": num, "size": 40, "bold": True, "color": col},
               {"t": " "+unit, "size": 16, "bold": True, "color": col}]])
    add_text(s, x+Inches(0.42), Inches(2.72), cw-Inches(0.7), Inches(0.6),
             [[{"t": s1, "size": 12, "bold": True, "color": INK}],
              [{"t": s2, "size": 10.5, "color": SUB}]])
data = [
    ["데이터", "출처", "기준"],
    ["1인가구 · 주민등록인구", "KOSIS (통계청 · 행정안전부)", "2024"],
    ["전월세 실거래 (연립다세대 · 오피스텔 · 단독다가구)", "국토교통부 실거래가 공개시스템", "2024.1~12"],
    ["시군구별 근로소득", "KOSIS (국세청)", "2023"],
    ["사업체 종사자", "KOSIS (경제총조사)", "2020"],
    ["대학 졸업자 · 캠퍼스 위치", "대학알리미 · 대교협 전국대학주소록", "2024 · 2025"],
]
make_table(s, Inches(0.82), Inches(3.65), Inches(11.7), Inches(2.4), data,
           col_widths=[Inches(5.3), Inches(4.6), Inches(1.8)],
           row_heights=[Inches(0.48)] + [Inches(0.4)]*5, base_size=11)
note(s, Inches(0.82), Inches(6.3), Inches(12),
     ["소득 2024년·사업체 2024년 시군구 자료는 아직 미공개라 가장 최신 연도 사용 (한계로 언급)"])


# ======================================================================
# ⑥ 기술통계
# ======================================================================
s = slide_base("청년 독립률, 지역마다 8배 차이", 6, kicker="기술통계", accent=BLUE)
data = [
    ["구분", "변수", "평균", "표준편차", "최소", "최대", "최소 지역", "최대 지역"],
    [{"runs":[{"t":"종속","bold":True}]}, "청년 독립률 (%)", "22.47", "9.90", "6.78", "54.46", "경기 과천시", "서울 관악구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}]}, "보증금 장벽 (연소득 대비, 년)", "0.24", "0.12", "0.03", "0.55", "인천 옹진군", "서울 송파구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}]}, "월세 부담률 (연소득 대비, %)", "12.54", "1.69", "8.33", "15.91", "서울 서초구", "서울 강북구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}]}, "월세화 비율 (%)", "73.46", "8.17", "45.84", "95.75", "서울 용산구", "인천 옹진군"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE_DK}]}, "일자리 밀도 (인구 천 명당 종사자)", "553.1", "470.7", "235.1", "3385.2", "서울 은평구", "서울 중구"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE_DK}]}, "대학 규모 (청년 천 명당 졸업자)", "25.4", "41.0", "0.0", "172.1", "경기 가평군", "서울 종로구"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE_DK}]}, "서울 여부 (서울=1)", "0.38", "0.49", "0", "1", "인천·경기 41곳", "서울 25곳"],
]
make_table(s, Inches(0.82), Inches(1.75), Inches(8.5), Inches(3.9), data,
           col_widths=[Inches(1.25), Inches(2.5), Inches(0.72), Inches(0.82),
                       Inches(0.62), Inches(0.68), Inches(0.95), Inches(0.96)],
           row_heights=[Inches(0.6)] + [Inches(0.4)]*7, base_size=9.5, header_size=9.5)
note(s, Inches(0.82), Inches(5.7), Inches(8),
     ["N = 66개 시군구 (서울 25 · 인천 10 · 경기 31)"])
# 우측 큰 숫자 카드 2개
card(s, Inches(9.55), Inches(1.85), Inches(2.95), Inches(1.6), fill=GRAY_PA, accent=SUB)
add_text(s, Inches(9.9), Inches(2.0), Inches(2.5), Inches(0.9),
         [[{"t":"6.8","size":36,"bold":True,"color":SUB},{"t":"%","size":18,"bold":True,"color":SUB}]])
add_text(s, Inches(9.9), Inches(2.95), Inches(2.5), Inches(0.4),
         [[{"t":"최저 · 경기 과천시","size":11,"color":INK}]])
card(s, Inches(9.55), Inches(3.65), Inches(2.95), Inches(1.7), fill=BLUE_PA, accent=BLUE)
add_text(s, Inches(9.9), Inches(3.82), Inches(2.5), Inches(0.9),
         [[{"t":"54.5","size":42,"bold":True,"color":BLUE_DK},{"t":"%","size":20,"bold":True,"color":BLUE_DK}]])
add_text(s, Inches(9.9), Inches(4.85), Inches(2.5), Inches(0.4),
         [[{"t":"최고 · 서울 관악구","size":11,"color":INK}]])


# ======================================================================
# ⑦ 반전: 비쌀수록 독립률이 높다
# ======================================================================
s = slide_base("반전: 비쌀수록 독립률이 높다", 7, kicker="상관관계", accent=ORANGE)
data = [
    ["변수", "(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)"],
    ["(1) 청년 독립률", "1", "", "", "", "", "", ""],
    ["(2) 보증금 장벽", {"runs":[{"t":"0.45***","bold":True,"color":ORANGE_DK}]}, "1", "", "", "", "", ""],
    ["(3) 월세 부담률", "0.05", "-0.10", "1", "", "", "", ""],
    ["(4) 월세화 비율", "0.00", {"runs":[{"t":"-0.37***","bold":True}]}, "0.21*", "1", "", "", ""],
    ["(5) 일자리 밀도", {"runs":[{"t":"0.38***","bold":True,"color":BLUE_DK}]}, "0.19", "-0.15", "-0.15", "1", "", ""],
    ["(6) 대학 규모", {"runs":[{"t":"0.50***","bold":True,"color":BLUE_DK}]}, "0.05", "0.09", "0.09", {"runs":[{"t":"0.34***","bold":True}]}, "1", ""],
    ["(7) 서울 여부", {"runs":[{"t":"0.68***","bold":True,"color":BLUE_DK}]}, {"runs":[{"t":"0.77***","bold":True}]}, "-0.05", {"runs":[{"t":"-0.24**","bold":True}]}, {"runs":[{"t":"0.32***","bold":True}]}, {"runs":[{"t":"0.39***","bold":True}]}, "1"],
]
make_table(s, Inches(0.82), Inches(1.7), Inches(6.2), Inches(3.3), data,
           col_widths=[Inches(1.65)] + [Inches(0.65)]*7,
           row_heights=[Inches(0.42)] + [Inches(0.36)]*7, base_size=9, header_size=9)
note(s, Inches(0.82), Inches(5.1), Inches(6.5),
     ["* p<.10, ** p<.05, *** p<.01",
      "보증금 장벽↔서울 여부 상관 0.77 → '비쌀수록 독립률↑'엔 서울 효과가 섞여 있음"])
# r=+0.45 강조 카드
card(s, Inches(0.82), Inches(5.95), Inches(6.2), Inches(1.0), fill=ORANGE_PA, accent=ORANGE)
add_text(s, Inches(1.2), Inches(6.02), Inches(2.3), Inches(0.9),
         [[{"t":"r = +0.45","size":28,"bold":True,"color":ORANGE_DK}]], anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(3.5), Inches(5.95), Inches(3.4), Inches(1.0),
         [[{"t":"보증금이 비쌀수록","size":12,"bold":True,"color":INK}],
          [{"t":"독립률이 높다 — 통념과 반대","size":12,"color":INK}]], anchor=MSO_ANCHOR.MIDDLE)
add_picture_fit(s, os.path.join(IMG, "graph_scatter_bojung.png"),
                Inches(7.25), Inches(1.6), Inches(5.3), Inches(4.9))


# ======================================================================
# ⑧ 집값 24% vs 이유 55%
# ======================================================================
s = slide_base("집값 24% vs 독립할 이유 55%", 8, kicker="블록 회귀", accent=BLUE)
# 좌측 숫자 카드 3개
mini = [
    ("24%", ORANGE, ORANGE_PA, ["집값 요인만으로", "설명되는 지역 차이"]),
    ("55%", BLUE, BLUE_PA, ["독립할 이유만으로", "설명되는 지역 차이"]),
    ("+3.6%p", SUB, GRAY_PA, ["이유 통제 시 집값의", "추가 설명력 (p=0.17)"]),
]
my = Inches(1.7)
for i,(num,col,bg,sub) in enumerate(mini):
    y = my + i*Inches(1.5)
    card(s, Inches(0.82), y, Inches(3.15), Inches(1.32), fill=bg, accent=col)
    sz = 34 if len(num)<=3 else 26
    add_text(s, Inches(1.15), y+Inches(0.12), Inches(2.7), Inches(0.7),
             [[{"t":num,"size":sz,"bold":True,"color":col}]])
    add_text(s, Inches(1.17), y+Inches(0.78), Inches(2.7), Inches(0.5),
             [[{"t":sub[0],"size":10.5,"color":INK}],[{"t":sub[1],"size":10.5,"color":SUB}]])
data = [
    ["구분", "변수", "모델 1\n(집값 요인만)", "모델 2\n(독립할 이유만)", "모델 3\n(전체)"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "보증금 장벽 (연소득 대비, 년)", {"runs":[{"t":"0.52***","bold":True,"color":ORANGE_DK}]}, "", "0.07"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세 부담률 (연소득 대비, %)", "0.06", "", "0.10"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세화 비율 (%)", "0.19", "", "0.16*"],
    [{"runs":[{"t":"독립할 이유","color":BLUE_DK,"bold":True}]}, "일자리 밀도", "", {"runs":[{"t":"0.20**","bold":True}]}, {"runs":[{"t":"0.25***","bold":True,"color":BLUE_DK}]}],
    [{"runs":[{"t":"독립할 이유","color":BLUE_DK,"bold":True}]}, "대학 규모", "", {"runs":[{"t":"0.23**","bold":True}]}, {"runs":[{"t":"0.22**","bold":True}]}],
    [{"runs":[{"t":"독립할 이유","color":BLUE_DK,"bold":True}]}, "서울 여부 (서울=1)", "", {"runs":[{"t":"0.57***","bold":True}]}, {"runs":[{"t":"0.55***","bold":True,"color":BLUE_DK}]}],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "설명력 R²", "0.24", "0.55", "0.59"],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "조정 R²", "0.20", "0.53", "0.55"],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "예측 오차 (%p)", "9.5", "7.1", "7.5"],
]
make_table(s, Inches(4.25), Inches(1.7), Inches(8.3), Inches(4.3), data,
           col_widths=[Inches(1.4), Inches(2.85), Inches(1.4), Inches(1.5), Inches(1.15)],
           row_heights=[Inches(0.6)] + [Inches(0.38)]*10, base_size=9.5, header_size=9.5)
note(s, Inches(4.25), Inches(6.1), Inches(8.5),
     ["계수 = 표준화 계수(β) · * p<.10, ** p<.05, *** p<.01 · N = 66 · 예측 오차 = 5겹 교차검증 RMSE (평균 10.0%p)",
      "다른 블록 통제 후 추가 설명력: 집값 요인 ΔR² = 0.036 (p = 0.17) · 독립할 이유 ΔR² = 0.351 (p < .001)"])


# ======================================================================
# ⑨ 통념은 기각, 단 인천·경기는 다르다
# ======================================================================
s = slide_base("통념은 기각, 단 인천·경기는 다르다", 9, kicker="가설 검증", accent=BLUE)
badges = [
    ("H1 · 통념", "기각", CORAL, CORAL_PA),
    ("H2 · 대안 설명", "채택", MINT, MINT_PA),
    ("H3 · 지역 차이", "채택", MINT, MINT_PA),
]
bw, gap, x0, by = Inches(3.82), Inches(0.21), Inches(0.82), Inches(1.65)
for i,(name,res,rc,bg) in enumerate(badges):
    x = x0 + i*(bw+gap)
    card(s, x, by, bw, Inches(0.7), fill=bg, shadow=True, radius=0.25)
    add_text(s, x, by, bw, Inches(0.7),
             [[{"t": name+"   ","size":14,"bold":True,"color":INK},
               {"t": res,"size":14,"bold":True,"color":rc}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
data = [
    ["구분", "변수", "인천·경기\n(N=41)", "서울\n(N=25)"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "보증금 장벽 (연소득 대비, 년)", {"runs":[{"t":"-0.49***","bold":True,"color":ORANGE_DK}]}, "0.36*"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세 부담률 (연소득 대비, %)", {"runs":[{"t":"-0.33**","bold":True}]}, "0.33*"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세화 비율 (%)", "0.00", "0.11"],
    [{"runs":[{"t":"독립할 이유","color":BLUE_DK,"bold":True}]}, "일자리 밀도", "0.26*", {"runs":[{"t":"0.40**","bold":True,"color":BLUE_DK}]}],
    [{"runs":[{"t":"독립할 이유","color":BLUE_DK,"bold":True}]}, "대학 규모", "0.10", {"runs":[{"t":"0.54**","bold":True,"color":BLUE_DK}]}],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "설명력 R²", "0.38", "0.47"],
]
make_table(s, Inches(0.82), Inches(2.6), Inches(6.7), Inches(2.9), data,
           col_widths=[Inches(1.4), Inches(2.8), Inches(1.3), Inches(1.2)],
           row_heights=[Inches(0.55)] + [Inches(0.4)]*6, base_size=9, header_size=9)
note(s, Inches(0.82), Inches(5.6), Inches(6.9),
     ["표준화 계수(β) · * p<.10, ** p<.05, *** p<.01",
      "집값 효과 차이 검정(상호작용항 F검정): p = 0.003 → 차이가 우연이 아님"])
# 우측 요약 카드
card(s, Inches(7.75), Inches(2.6), Inches(4.78), Inches(3.55), fill=CARD, accent=VIOLET)
add_text(s, Inches(8.15), Inches(2.85), Inches(4.1), Inches(0.5),
         [[{"t":"지역 차이 (H3)","size":15,"bold":True,"color":VIOLET}]])
add_text(s, Inches(8.15), Inches(3.5), Inches(4.1), Inches(2.5),
         [[{"t":"· 인천·경기: 보증금↑ → 독립률↓ (p=.005)","size":12,"color":INK,"space_after":12,"line":1.1}],
          [{"t":"· 서울: 오히려 반대 방향 · 대학 규모가 핵심","size":12,"color":INK,"space_after":12,"line":1.1}],
          [{"t":"· 두 지역 차이 검정 p=.003 → 우연 아님","size":12,"color":INK,"space_after":12,"line":1.1}],
          [{"t":"· 단, 강건성 4/7 유지 → '가능성' 수준","size":12,"bold":True,"color":CORAL,"line":1.1}]])


# ======================================================================
# ⑩ 청년은 이유가 있는 곳에서 독립한다
# ======================================================================
s = slide_base("청년은 이유가 있는 곳에서 독립한다", 10, kicker="핵심 메시지", accent=MINT)
# 핵심 메시지 바 (그라데이션)
add_rect(s, Inches(0.82), Inches(1.6), Inches(11.71), Inches(1.15),
         grad=(BLUE_DK, MINT, 0), round_=True, radius=0.1, shadow=True)
add_text(s, Inches(1.1), Inches(1.6), Inches(11.15), Inches(1.15),
         [[{"t":'"청년은 집값이 싸서 독립하는 게 아니라,',"size":15.5,"bold":True,"color":WHITE}],
          [{"t":'독립할 이유가 있는 곳에서 비싼 집값을 감수하고 독립한다."',"size":15.5,"bold":True,"color":WHITE}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# 좌: 지도 플레이스홀더
ph = add_rect(s, Inches(0.82), Inches(3.0), Inches(6.1), Inches(3.55),
              fill=GRAY_PA, round_=True, radius=0.04, line_color=LINE, line_w=1.0)
add_text(s, Inches(0.82), Inches(3.0), Inches(6.1), Inches(3.55),
         [[{"t":"지도 들어갈 자리","size":15,"bold":True,"color":SUB,"space_after":10}],
          [{"t":"지도용_데이터.csv → 청년독립률(%) 열","size":11,"color":SUB}],
          [{"t":"Datawrapper 시군구 지도 (진할수록 높음)","size":11,"color":SUB}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# 우: 인사이트 3
items = [
    ("1", CORAL, "통념이 틀렸다", "비싼 곳일수록 청년이 더 많이 독립해 있다"),
    ("2", BLUE, "독립을 만드는 건 '이유'", "일자리·대학이 집값보다 훨씬 많이 설명한다"),
    ("3", ORANGE, "단, 인천·경기 외곽은 예외일 수도", "보증금이 장벽일 가능성 (검증 필요)"),
]
for i,(n,col,head,sub) in enumerate(items):
    y = Inches(3.1) + i*Inches(1.18)
    card(s, Inches(7.2), y, Inches(5.33), Inches(1.0), fill=CARD, shadow=True, radius=0.1)
    add_oval(s, Inches(7.45), y+Inches(0.24), Inches(0.52), Inches(0.52),
             grad=(col,_lighten(col)), shadow=True)
    add_text(s, Inches(7.45), y+Inches(0.24), Inches(0.52), Inches(0.52),
             [[{"t":n,"size":17,"bold":True,"color":WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(8.2), y+Inches(0.17), Inches(4.1), Inches(0.4),
             [[{"t":head,"size":14,"bold":True,"color":INK}]])
    add_text(s, Inches(8.2), y+Inches(0.56), Inches(4.2), Inches(0.4),
             [[{"t":sub,"size":10.5,"color":SUB}]])


# ======================================================================
# ⑪ 정책 제안 · 한계 · 결론
# ======================================================================
s = slide_base("정책 제안 · 한계 · 결론", 11, kicker="결론", accent=BLUE)
pol = [
    ("국토교통부", BLUE, BLUE_PA, ["청년 주거 지원의 목적을", "'독립 늘리기'가 아니라", "'이미 독립한 청년의 부담 덜기'로"]),
    ("경기도 · 인천시", MINT, MINT_PA, ["청년이 머물게 하려면", "주거비보다 일자리·대학", "유치와 접근성이 먼저"]),
    ("외곽 시군", ORANGE, ORANGE_PA, ["보증금 지원을 일부 지역만", "시범 시행해 비교", "(A/B 테스트)"]),
]
cw, gap, x0, cy, ch = Inches(3.82), Inches(0.21), Inches(0.82), Inches(1.7), Inches(2.5)
for i,(head,hc,bg,body) in enumerate(pol):
    x = x0 + i*(cw+gap)
    card(s, x, cy, cw, ch, fill=CARD, accent=hc)
    chip(s, x+Inches(0.38), cy+Inches(0.32), head, WHITE if False else hc, bg)
    add_text(s, x+Inches(0.42), cy+Inches(1.0), cw-Inches(0.8), Inches(1.4),
             [[{"t":b,"size":12.5,"color":INK,"line":1.25}] for b in body])
# 한계 바
add_rect(s, Inches(0.82), Inches(4.4), Inches(11.71), Inches(0.9),
         fill=GRAY_PA, round_=True, radius=0.15)
add_text(s, Inches(1.15), Inches(4.4), Inches(11.1), Inches(0.9),
         [[{"t":"한계  ","size":12,"bold":True,"color":CORAL},
           {"t":"상관관계 ≠ 인과관계 · 지역 단위 분석 · 지역 평균 소득 사용 · 인천·경기 결과는 계산 방식에 따라 약해짐","size":11.5,"color":INK}]],
         anchor=MSO_ANCHOR.MIDDLE)
# 마지막 한 줄
add_text(s, Inches(0.82), Inches(5.6), Inches(11.71), Inches(1.0),
         [[{"t":'"집값만 낮추면 청년이 독립할 거라는 직관,',"size":18,"bold":True,"color":INK}],
          [{"t":'데이터는 다르게 말했습니다."',"size":18,"bold":True,"color":BLUE_DK}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ======================================================================
# 부록 A
# ======================================================================
s = slide_base("부록 A · 검증 요약", 12, kicker="질문 대비", accent=VIOLET)
data = [
    ["확인 항목", "결과", "판단"],
    ["다중공선성 (VIF)", "최대 3.24", "문제 없음 (기준 < 10)"],
    ["예측력 (교차검증)", "평균 찍기 10.0 → 이유 요인 모델 7.1%p",
     {"runs":[{"t":"오차 29% 감소\n집값을 더해도 개선 없음"}]}],
    ["인천·경기 보증금 효과 강건성", "7가지 조건 중 4개 유지",
     {"runs":[{"t":"약화 조건\n· 보증금 산술평균 기준\n· 원룸 월세 거래 100건 미만 지역 제외\n· 거래 수로 가중한 회귀(WLS)\n→ 외곽·작은 시장 중심 경향"}]}],
]
make_table(s, Inches(0.82), Inches(1.75), Inches(11.7), Inches(3.6), data,
           col_widths=[Inches(3.3), Inches(4.3), Inches(4.1)],
           row_heights=[Inches(0.55), Inches(0.55), Inches(0.9), Inches(1.6)],
           base_size=11, header_size=11.5)


# ======================================================================
# 부록 B
# ======================================================================
s = slide_base("부록 B · 조건 대비 독립률이 낮은 지역 Top 10", 13, kicker="질문 대비", accent=CORAL)
add_picture_fit(s, os.path.join(IMG, "graph_top10.png"),
                Inches(0.82), Inches(1.65), Inches(6.7), Inches(4.9))
card(s, Inches(7.9), Inches(1.9), Inches(4.63), Inches(3.9), fill=CARD, accent=CORAL)
add_text(s, Inches(8.25), Inches(2.18), Inches(4.0), Inches(0.5),
         [[{"t":"해석 주의","size":15,"bold":True,"color":CORAL}]])
add_text(s, Inches(8.25), Inches(2.8), Inches(4.0), Inches(2.6),
         [[{"t":"· 일자리·대학·집값 조건에 비해 독립률이 낮은 곳","size":12,"color":INK,"space_after":12,"line":1.15}],
          [{"t":"· '낮다 = 나쁘다'가 아닐 수 있음","size":12,"color":INK,"space_after":12,"line":1.15}],
          [{"t":"· 부모 집에서 통근·통학이 가능한 지역일 수 있음","size":12,"color":INK,"space_after":16,"line":1.15}],
          [{"t":"→ '점검이 필요한 지역'으로 표현","size":12.5,"bold":True,"color":INK}]])


out = os.path.join(HERE, "청년독립률_분석_발표.pptx")
prs.save(out)
print("SAVED:", out)
print("슬라이드 수:", len(prs.slides._sldIdLst))
