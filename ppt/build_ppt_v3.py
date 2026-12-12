# -*- coding: utf-8 -*-
"""
v3 — 템플릿(과학/리서치 테마) 기반 발표 PPT
전략(b):
  - 템플릿 표지(슬라이드1)의 틸 그라데이션+점 장식 배경을 그대로 재사용, 텍스트만 교체
  - 본문은 템플릿 톤(밝은 베이스 + 딥틸/세이지 포인트)으로 13장 구성
  - 내용·숫자는 원본과 1:1 동일, 발표자/시간 태그 없음
방법: 템플릿 .pptx를 복제본으로 열어 표지를 남기고, 본문 슬라이드를 추가한다.
"""
import os, copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
IMG = os.path.join(HERE, "images")
TPL = r"C:\Users\PC2601\OneDrive - KookminUNIV\바탕 화면\[PPT템플릿131]_과학_실험_테마_제작 (1).pptx"

# ---- 템플릿 색 (렌더에서 추출한 딥틸/세이지) ----
TEAL      = RGBColor(0x2E, 0x5B, 0x5E)   # 딥틸 메인
TEAL_DK   = RGBColor(0x23, 0x45, 0x48)
SAGE      = RGBColor(0x5E, 0x8B, 0x7E)   # 세이지그린
SAGE_PA   = RGBColor(0xDD, 0xE8, 0xE4)   # 파스텔 세이지
TEAL_PA   = RGBColor(0xDA, 0xE7, 0xE7)   # 파스텔 틸
INK       = RGBColor(0x2A, 0x2F, 0x33)
SUB       = RGBColor(0x66, 0x6E, 0x72)
FOOT      = RGBColor(0xA7, 0xB0, 0xB0)
BG        = RGBColor(0xEF, 0xF1, 0xF2)   # 본문 밝은 베이스 (템플릿 본문색)
CARD      = RGBColor(0xFF, 0xFF, 0xFF)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LINE      = RGBColor(0xD6, 0xDD, 0xDD)

# 집값=주황 유지 / 이유=틸
ORANGE    = RGBColor(0xD9, 0x7A, 0x34)
ORANGE_DK = RGBColor(0xBE, 0x63, 0x1E)
ORANGE_PA = RGBColor(0xF7, 0xE7, 0xD6)
BLUE      = TEAL          # 이유 = 틸로 통일
BLUE_DK   = TEAL_DK
BLUE_PA   = TEAL_PA
MINT      = SAGE
MINT_PA   = SAGE_PA
CORAL     = RGBColor(0xC6, 0x4B, 0x4B)
CORAL_PA  = RGBColor(0xF3, 0xDF, 0xDF)
VIOLET    = SAGE
GRAY_PA   = RGBColor(0xE7, 0xEB, 0xEC)

HDR1 = TEAL
HDR2 = TEAL_DK
ROW_ALT = RGBColor(0xEC, 0xF1, 0xF0)
ROW_WHITE = WHITE

FONT = "맑은 고딕"
FOOTER_TEXT = "청년은 집값 때문에 독립을 못 하는 걸까?  ·  경영정보학원론"

prs = Presentation(TPL)
SW, SH = prs.slide_width, prs.slide_height   # 20 x 11.25 in
SCALE = Emu(SW).inches / 13.333              # 좌표 스케일 (13.333 기준 → 20in)

def X(v):  # 13.333 기준 인치를 템플릿(20in) 좌표로
    return Inches(v * SCALE)
def Y(v):
    return Inches(v * SCALE)


# =============== 저수준 헬퍼 ===============
def _set_font(run, size=None, bold=None, color=None, name=FONT, italic=None):
    f = run.font; f.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin","a:ea","a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {}); rPr.append(el)
        el.set("typeface", name)
    if size is not None: f.size = Pt(size * SCALE)
    if bold is not None: f.bold = bold
    if italic is not None: f.italic = italic
    if color is not None: f.color.rgb = color


def add_text(slide, l, t, w, h, lines, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, wrap=True):
    tb = slide.shapes.add_textbox(X(l), Y(t), X(w), Y(h))
    tf = tb.text_frame; tf.word_wrap = wrap; tf.vertical_anchor = anchor
    for m in ("margin_left","margin_right","margin_top","margin_bottom"):
        setattr(tf, m, 0)
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if isinstance(line, dict): line = [line]
        for rd in line:
            r = p.add_run(); r.text = rd.get("t","")
            _set_font(r, rd.get("size"), rd.get("bold"), rd.get("color"),
                      rd.get("name", FONT), rd.get("italic"))
        if line and line[0].get("space_after") is not None:
            p.space_after = Pt(line[0]["space_after"]*SCALE)
        if line and line[0].get("line") is not None:
            p.line_spacing = line[0]["line"]
    return tb


def _gradient(shape, c1, c2, angle=90):
    spPr = shape.fill._xPr
    for tag in ("a:noFill","a:solidFill","a:gradFill","a:blipFill","a:pattFill","a:grpFill"):
        for el in spPr.findall(qn(tag)): spPr.remove(el)
    grad = etree.SubElement(spPr, qn('a:gradFill'))
    gsLst = etree.SubElement(grad, qn('a:gsLst'))
    for pos, col in ((0,c1),(100000,c2)):
        gs = etree.SubElement(gsLst, qn('a:gs')); gs.set('pos', str(pos))
        clr = etree.SubElement(gs, qn('a:srgbClr'))
        clr.set('val', '%02X%02X%02X' % (col[0],col[1],col[2]))
    lin = etree.SubElement(grad, qn('a:lin'))
    lin.set('ang', str(int(angle*60000))); lin.set('scaled','1')
    ln = spPr.find(qn('a:ln'))
    if ln is not None: spPr.remove(ln); spPr.append(ln)


def _shadow(shape, blur=0.09, dist=0.05, alpha=70):
    spPr = shape._element.spPr
    eff = spPr.find(qn('a:effectLst'))
    if eff is None: eff = etree.SubElement(spPr, qn('a:effectLst'))
    sh = etree.SubElement(eff, qn('a:outerShdw'))
    sh.set('blurRad', str(Emu(Inches(blur)))); sh.set('dist', str(Emu(Inches(dist))))
    sh.set('dir','5400000'); sh.set('rotWithShape','0')
    c = etree.SubElement(sh, qn('a:srgbClr')); c.set('val','7A8A8A')
    a = etree.SubElement(c, qn('a:alpha')); a.set('val', str(alpha*1000))


def rect(slide, l, t, w, h, fill=None, grad=None, line_color=None, line_w=None,
         round_=False, radius=0.08, shadow=False):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE,
        X(l), Y(t), X(w), Y(h))
    if round_:
        try: shp.adjustments[0] = radius
        except Exception: pass
    if grad is not None:
        shp.fill.solid(); _gradient(shp, grad[0], grad[1], grad[2] if len(grad)>2 else 90)
    elif fill is None: shp.fill.background()
    else: shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line_color is None: shp.line.fill.background()
    else: shp.line.color.rgb = line_color; shp.line.width = Pt((line_w or 1)*SCALE)
    shp.shadow.inherit = False
    if shadow: _shadow(shp)
    return shp


def oval(slide, l, t, w, h, fill=None, grad=None, shadow=False):
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, X(l), Y(t), X(w), Y(h))
    if grad is not None:
        shp.fill.solid(); _gradient(shp, grad[0], grad[1], grad[2] if len(grad)>2 else 90)
    elif fill is None: shp.fill.background()
    else: shp.fill.solid(); shp.fill.fore_color.rgb = fill
    shp.line.fill.background(); shp.shadow.inherit = False
    if shadow: _shadow(shp)
    return shp


def _lighten(c, f=0.4):
    return RGBColor(int(c[0]+(255-c[0])*f), int(c[1]+(255-c[1])*f), int(c[2]+(255-c[2])*f))


def blank_slide():
    """템플릿의 Blank 레이아웃으로 새 슬라이드"""
    layout = None
    for lay in prs.slide_layouts:
        if lay.name == "Blank":
            layout = lay; break
    if layout is None: layout = prs.slide_layouts[6]
    return prs.slides.add_slide(layout)


def body_bg(slide):
    rect(slide, 0, 0, 13.333, 7.5, fill=BG)
    # 구석 점/원 장식 (은은하게)
    oval(slide, 11.4, -1.1, 3.2, 3.2, fill=TEAL_PA)
    oval(slide, -0.9, 6.0, 2.4, 2.4, fill=SAGE_PA)


def slide_base(title_text, page_no, kicker=None, accent=TEAL):
    s = blank_slide()
    body_bg(s)
    rect(s, 0.6, 0.52, 0.14, 0.6, grad=(accent,_lighten(accent)), round_=True, radius=0.5)
    ty = 0.44
    if kicker:
        add_text(s, 0.88, 0.42, 8, 0.3, [[{"t":kicker,"size":11,"bold":True,"color":accent}]])
        ty = 0.68
    add_text(s, 0.88, ty, 11.3, 0.8, [[{"t":title_text,"size":28,"bold":True,"color":INK}]])
    rect(s, 0.88, 1.42 if kicker else 1.3, 11.7, 0.02, fill=LINE)
    oval(s, 12.5, 7.04, 0.34, 0.34, fill=accent)
    add_text(s, 12.5, 7.04, 0.34, 0.34, [[{"t":str(page_no),"size":10,"bold":True,"color":WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return s


def card(slide, l, t, w, h, fill=CARD, accent=None, shadow=True, radius=0.05):
    shp = rect(slide, l, t, w, h, fill=fill, round_=True, radius=radius, shadow=shadow)
    if accent is not None:
        rect(slide, l, t+0.18, 0.1, h-0.36, grad=(accent,_lighten(accent)), round_=True, radius=0.5)
    return shp


def pic_fit(slide, path, l, t, w, h, frame=True, shadow=True):
    from PIL import Image
    with Image.open(path) as im:
        iw_px, ih_px = im.size
    box_w, box_h = X(w), Y(h)
    iw, ih = Emu(int(iw_px)), Emu(int(ih_px))
    sc = min(box_w/iw, box_h/ih)
    nw, nh = int(iw*sc), int(ih*sc)
    nl = int(X(l) + (box_w-nw)/2); nt = int(Y(t) + (box_h-nh)/2)
    if frame:
        pad = Emu(Inches(0.1))
        r = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, nl-pad, nt-pad, nw+2*pad, nh+2*pad)
        try: r.adjustments[0]=0.03
        except Exception: pass
        r.fill.solid(); r.fill.fore_color.rgb=CARD; r.line.fill.background(); r.shadow.inherit=False
        _shadow(r)
    return slide.shapes.add_picture(path, nl, nt, nw, nh)


def _cell_runs(cell, runs, align=PP_ALIGN.LEFT, size=11, color=INK, bold=False, fill=None):
    if fill is not None:
        cell.fill.solid(); cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.1*SCALE); cell.margin_right = Inches(0.08*SCALE)
    cell.margin_top = Inches(0.03*SCALE); cell.margin_bottom = Inches(0.03*SCALE)
    tf = cell.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    if isinstance(runs, str): runs = [{"t":runs}]
    for rd in runs:
        r = p.add_run(); r.text = rd.get("t","")
        _set_font(r, rd.get("size", size), rd.get("bold", bold), rd.get("color", color))


def table(slide, l, t, w, h, data, col_widths, row_heights, base_size=11, header_size=11.5):
    nrows, ncols = len(data), len(data[0])
    g = slide.shapes.add_table(nrows, ncols, X(l), Y(t), X(w), Y(h))
    tbl = g.table; tbl.first_row = False; tbl.horz_banding = False
    tblPr = tbl._tbl.tblPr
    for ch in list(tblPr):
        if ch.tag == qn('a:tableStyleId'): tblPr.remove(ch)
    for j, cw in enumerate(col_widths): tbl.columns[j].width = X(cw)
    for i in range(min(len(row_heights), nrows)): tbl.rows[i].height = Y(row_heights[i])
    for i, row in enumerate(data):
        for j, cd in enumerate(row):
            cell = tbl.cell(i, j)
            if i == 0:
                _cell_runs(cell, cd, align=PP_ALIGN.CENTER, size=header_size, color=WHITE, bold=True, fill=HDR1)
            else:
                dfill = ROW_ALT if i % 2 == 0 else ROW_WHITE
                align = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                cfill = None
                if isinstance(cd, dict):
                    if "fill" in cd: cfill = cd["fill"]
                    cd = cd.get("runs","")
                _cell_runs(cell, cd, align=align, size=base_size, color=INK, fill=cfill or dfill)
    return tbl


def note(slide, l, t, w, lines, size=8.5, color=SUB):
    add_text(slide, l, t, w, 0.6, [[{"t":x,"size":size,"color":color,"italic":True}] for x in lines])


def chip(slide, l, t, text, fg, bg):
    w = 0.4 + 0.14*len(text)
    rect(slide, l, t, w, 0.42, fill=bg, round_=True, radius=0.5)
    add_text(slide, l, t, w, 0.42, [[{"t":text,"size":11,"bold":True,"color":fg}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# =============== 템플릿 표지 텍스트 교체 ===============
def _set_tf_text(tf, new):
    """텍스트프레임의 첫 런만 남기고 텍스트 교체, 나머지 런·단락 제거"""
    p0 = tf.paragraphs[0]
    if p0.runs:
        p0.runs[0].text = new
        for r in p0.runs[1:]:
            r._r.getparent().remove(r._r)
    for p in tf.paragraphs[1:]:
        p._p.getparent().remove(p._p)


def replace_title_text():
    s = list(prs.slides)[0]
    EMU_IN = 914400
    for sh in list(s.shapes):
        if not sh.has_text_frame: continue
        txt = sh.text_frame.text.strip()
        if txt == "Company Name":
            _set_tf_text(sh.text_frame, "경영정보학원론 · 팀 프로젝트")
        elif txt == "2023":
            # 중복되는 작은 윗줄 — 제거
            sh._element.getparent().remove(sh._element)
        elif txt == "Research & Proposal":
            # 큰 제목 (두 줄로 전체 질문 표시)
            tf = sh.text_frame
            _set_tf_text(tf, "청년은 집값 때문일까,")
            p2 = tf.add_paragraph()
            r2 = p2.add_run(); r2.text = "독립할 이유가 없는 걸까?"
            # 2번째 줄 서식을 1번째 줄과 맞춤
            r1 = tf.paragraphs[0].runs[0]
            for rr in (r1, r2):
                rr.font.size = Pt(40); rr.font.bold = True
                rr.font.color.rgb = WHITE; rr.font.name = FONT
            sh.top = int(4.3 * EMU_IN)
            sh.left = int(1.12 * EMU_IN)
            sh.width = int(11.5 * EMU_IN)
            sh.height = int(2.0 * EMU_IN)
        elif txt.startswith("Lorem"):
            tf = sh.text_frame
            _set_tf_text(tf, "수도권 66개 시군구 청년 독립률 결정요인 분석")
            # 팀원 이름 줄 추가
            pn = tf.add_paragraph()
            rn = pn.add_run(); rn.text = "이현승 · 윤완혁 · 정지용"
            rn.font.size = Pt(15); rn.font.bold = True
            rn.font.color.rgb = WHITE; rn.font.name = FONT
            pn.space_before = Pt(10)
            sh.top = int(6.45 * EMU_IN)
            sh.left = int(1.15 * EMU_IN)
            sh.width = int(11.0 * EMU_IN)
            sh.height = int(1.4 * EMU_IN)


# =============== 템플릿 슬라이드 2,3,4 삭제 ===============
def delete_template_body_slides():
    """표지(1번)만 남기고 2,3,4 슬라이드를 패키지에서 완전히 제거"""
    xml_slides = prs.slides._sldIdLst
    slides = list(xml_slides)
    part = prs.part
    for sldId in slides[1:]:
        rId = sldId.get(qn('r:id'))
        slide_part = part.related_part(rId)
        # presentation ↔ slide 관계 끊기
        part.drop_rel(rId)
        # sldIdLst에서 제거
        xml_slides.remove(sldId)
        # 패키지에서 슬라이드 파트 제거
        try:
            prs.part.package._parts  # noqa (touch)
        except Exception:
            pass


replace_title_text()
delete_template_body_slides()


# ===================== ② 문제 제기 =====================
s = slide_base("집값 때문에 독립을 못 한다?", 2, kicker="문제 제기", accent=ORANGE)
card(s, 0.82, 1.75, 5.75, 3.0, fill=ORANGE_PA, accent=ORANGE)
add_text(s, 1.2, 1.98, 5.0, 0.5, [[{"t":"통념","size":15,"bold":True,"color":ORANGE_DK}]])
add_text(s, 1.2, 2.55, 5.1, 2.2,
         [[{"t":'"집값이 비싸서 청년이 독립을 못 한다"',"size":14.5,"bold":True,"color":INK,"space_after":12}],
          [{"t":"·  정부 청년 주거정책도 주거비 지원 중심","size":12.5,"color":INK,"space_after":7}],
          [{"t":"·  청년월세 지원 · 전월세 보증금 대출","size":12.5,"color":INK}]])
card(s, 6.78, 1.75, 5.75, 3.0, fill=TEAL_PA, accent=TEAL)
add_text(s, 7.16, 1.98, 5.0, 0.5, [[{"t":"청년의 실제","size":15,"bold":True,"color":TEAL_DK}]])
add_text(s, 7.16, 2.55, 5.1, 2.2,
         [[{"t":'"학교나 회사 때문에 자취를 시작한다"',"size":14.5,"bold":True,"color":INK,"space_after":12}],
          [{"t":"·  집이 싸서 독립하는 게 아니라","size":12.5,"color":INK,"space_after":7}],
          [{"t":"·  갈 이유가 있는 곳에서 독립한다","size":12.5,"color":INK}]])
rect(s, 0.82, 5.05, 11.71, 1.05, grad=(TEAL_DK, SAGE, 0), round_=True, radius=0.12, shadow=True)
add_text(s, 0.82, 5.05, 11.71, 1.05, [[{"t":"정책은 맞는 곳을 보고 있을까?","size":20,"bold":True,"color":WHITE}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
note(s, 0.82, 6.35, 11, ["의사결정자: 국토교통부 · 수도권 지자체    /    출처: 완혁이 찾은 정책·기사"])

# ===================== ③ 세 가지 가설 =====================
s = slide_base("세 가지 가설", 3, kicker="가설", accent=TEAL)
cards3 = [
    ("H1","통념",ORANGE,["주거비 부담이 클수록","청년 독립률이 낮다"]),
    ("H2","대안 설명",TEAL,["일자리·대학이 많을수록","청년 독립률이 높다"]),
    ("H3","지역 차이",SAGE,["집값의 효과는","서울과 인천·경기에서","다르다"]),
]
cw,gap,x0,cy,ch = 3.82,0.21,0.82,1.95,3.5
for i,(tag,head,hc,body) in enumerate(cards3):
    x = x0+i*(cw+gap)
    card(s, x, cy, cw, ch, fill=CARD, accent=hc)
    oval(s, x+0.35, cy+0.38, 0.95, 0.95, grad=(hc,_lighten(hc)), shadow=True)
    add_text(s, x+0.35, cy+0.38, 0.95, 0.95, [[{"t":tag,"size":20,"bold":True,"color":WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, x+0.42, cy+1.55, cw-0.8, 0.5, [[{"t":head,"size":16,"bold":True,"color":hc}]])
    add_text(s, x+0.42, cy+2.15, cw-0.8, 1.3, [[{"t":b,"size":13.5,"color":INK,"line":1.25}] for b in body])
note(s, 0.82, 5.65, 12, ["원래 질문(월세 vs 보증금)은 H1 통념 안에서 그대로 검증한다"])

# ===================== ④ 변수 정의표 =====================
s = slide_base("집값 요인 vs 독립할 이유", 4, kicker="변수 정의", accent=TEAL)
data = [
    ["구분","변수","의미 · 측정"],
    [{"runs":[{"t":"종속","bold":True,"color":INK}]}, "청년 독립률", "20~34세 중 혼자 사는 비율 (1인가구 ÷ 청년 인구)"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}],"fill":ORANGE_PA}, {"runs":"보증금 장벽","fill":ORANGE_PA}, {"runs":"원룸 보증금이 연소득 몇 년치인가","fill":ORANGE_PA}],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}],"fill":ROW_WHITE}, {"runs":"월세 부담률","fill":ROW_WHITE}, {"runs":"연소득 중 월세로 나가는 비율","fill":ROW_WHITE}],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}],"fill":ORANGE_PA}, {"runs":"월세화 비율","fill":ORANGE_PA}, {"runs":"원룸 거래 중 월세 비중 (전세가 사라진 정도)","fill":ORANGE_PA}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":TEAL_DK}],"fill":TEAL_PA}, {"runs":"일자리 밀도","fill":TEAL_PA}, {"runs":"인구 천 명당 사업체 종사자 수","fill":TEAL_PA}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":TEAL_DK}],"fill":ROW_WHITE}, {"runs":"대학 규모","fill":ROW_WHITE}, {"runs":"청년 천 명당 4년제 대학 졸업자 수","fill":ROW_WHITE}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":TEAL_DK}],"fill":TEAL_PA}, {"runs":"서울 여부","fill":TEAL_PA}, {"runs":"일자리·대학·문화가 모인 곳 (서울 = 1)","fill":TEAL_PA}],
]
table(s, 0.82, 1.7, 11.7, 4.0, data, [1.9,2.5,7.3], [0.55]+[0.48]*7, base_size=12, header_size=12.5)
note(s, 0.82, 6.2, 12, ["포인트: 금액이 아니라 '소득 대비'로 측정 · 대학을 있다/없다가 아니라 '규모'로 측정"])

# ===================== ⑤ 데이터 =====================
s = slide_base("공개 데이터로 수도권 66개 시군구를 분석", 5, kicker="데이터", accent=SAGE)
stats = [
    ("66","곳",SAGE,"수도권 시군구","서울 25 · 인천 10 · 경기 31"),
    ("43.7","만 건",ORANGE,"원룸(40㎡ 이하) 전월세 실거래","전체 70.9만 건 중"),
    ("5","종",TEAL,"공개 데이터","KOSIS · 국토부 · 국세청 · 대학알리미"),
]
cw,gap,x0 = 3.82,0.21,0.82
for i,(num,unit,col,s1,s2) in enumerate(stats):
    x = x0+i*(cw+gap)
    card(s, x, 1.65, cw, 1.75, fill=CARD, accent=col)
    add_text(s, x+0.4, 1.82, cw-0.7, 0.9,
             [[{"t":num,"size":40,"bold":True,"color":col},{"t":" "+unit,"size":16,"bold":True,"color":col}]])
    add_text(s, x+0.42, 2.72, cw-0.7, 0.6,
             [[{"t":s1,"size":12,"bold":True,"color":INK}],[{"t":s2,"size":10.5,"color":SUB}]])
data = [
    ["데이터","출처","기준"],
    ["1인가구 · 주민등록인구","KOSIS (통계청 · 행정안전부)","2024"],
    ["전월세 실거래 (연립다세대 · 오피스텔 · 단독다가구)","국토교통부 실거래가 공개시스템","2024.1~12"],
    ["시군구별 근로소득","KOSIS (국세청)","2023"],
    ["사업체 종사자","KOSIS (경제총조사)","2020"],
    ["대학 졸업자 · 캠퍼스 위치","대학알리미 · 대교협 전국대학주소록","2024 · 2025"],
]
table(s, 0.82, 3.65, 11.7, 2.4, data, [5.3,4.6,1.8], [0.48]+[0.4]*5, base_size=11)
note(s, 0.82, 6.3, 12, ["소득 2024년·사업체 2024년 시군구 자료는 아직 미공개라 가장 최신 연도 사용 (한계로 언급)"])

# ===================== ⑥ 기술통계 =====================
s = slide_base("청년 독립률, 지역마다 8배 차이", 6, kicker="기술통계", accent=TEAL)
data = [
    ["구분","변수","평균","표준편차","최소","최대","최소 지역","최대 지역"],
    [{"runs":[{"t":"종속","bold":True}]}, "청년 독립률 (%)","22.47","9.90","6.78","54.46","경기 과천시","서울 관악구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}]}, "보증금 장벽 (연소득 대비, 년)","0.24","0.12","0.03","0.55","인천 옹진군","서울 송파구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}]}, "월세 부담률 (연소득 대비, %)","12.54","1.69","8.33","15.91","서울 서초구","서울 강북구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE_DK}]}, "월세화 비율 (%)","73.46","8.17","45.84","95.75","서울 용산구","인천 옹진군"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":TEAL_DK}]}, "일자리 밀도 (인구 천 명당 종사자)","553.1","470.7","235.1","3385.2","서울 은평구","서울 중구"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":TEAL_DK}]}, "대학 규모 (청년 천 명당 졸업자)","25.4","41.0","0.0","172.1","경기 가평군","서울 종로구"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":TEAL_DK}]}, "서울 여부 (서울=1)","0.38","0.49","0","1","인천·경기 41곳","서울 25곳"],
]
table(s, 0.82, 1.75, 8.5, 3.9, data, [1.25,2.5,0.72,0.82,0.62,0.68,0.95,0.96], [0.6]+[0.4]*7, base_size=9.5, header_size=9.5)
note(s, 0.82, 5.7, 8, ["N = 66개 시군구 (서울 25 · 인천 10 · 경기 31)"])
card(s, 9.55, 1.85, 2.95, 1.6, fill=GRAY_PA, accent=SUB)
add_text(s, 9.9, 2.0, 2.5, 0.9, [[{"t":"6.8","size":36,"bold":True,"color":SUB},{"t":"%","size":18,"bold":True,"color":SUB}]])
add_text(s, 9.9, 2.95, 2.5, 0.4, [[{"t":"최저 · 경기 과천시","size":11,"color":INK}]])
card(s, 9.55, 3.65, 2.95, 1.7, fill=TEAL_PA, accent=TEAL)
add_text(s, 9.9, 3.82, 2.5, 0.9, [[{"t":"54.5","size":42,"bold":True,"color":TEAL_DK},{"t":"%","size":20,"bold":True,"color":TEAL_DK}]])
add_text(s, 9.9, 4.85, 2.5, 0.4, [[{"t":"최고 · 서울 관악구","size":11,"color":INK}]])

# ===================== ⑦ 상관 + 산점도 =====================
s = slide_base("반전: 비쌀수록 독립률이 높다", 7, kicker="상관관계", accent=ORANGE)
data = [
    ["변수","(1)","(2)","(3)","(4)","(5)","(6)","(7)"],
    ["(1) 청년 독립률","1","","","","","",""],
    ["(2) 보증금 장벽",{"runs":[{"t":"0.45***","bold":True,"color":ORANGE_DK}]},"1","","","","",""],
    ["(3) 월세 부담률","0.05","-0.10","1","","","",""],
    ["(4) 월세화 비율","0.00",{"runs":[{"t":"-0.37***","bold":True}]},"0.21*","1","","",""],
    ["(5) 일자리 밀도",{"runs":[{"t":"0.38***","bold":True,"color":TEAL_DK}]},"0.19","-0.15","-0.15","1","",""],
    ["(6) 대학 규모",{"runs":[{"t":"0.50***","bold":True,"color":TEAL_DK}]},"0.05","0.09","0.09",{"runs":[{"t":"0.34***","bold":True}]},"1",""],
    ["(7) 서울 여부",{"runs":[{"t":"0.68***","bold":True,"color":TEAL_DK}]},{"runs":[{"t":"0.77***","bold":True}]},"-0.05",{"runs":[{"t":"-0.24**","bold":True}]},{"runs":[{"t":"0.32***","bold":True}]},{"runs":[{"t":"0.39***","bold":True}]},"1"],
]
table(s, 0.82, 1.7, 6.2, 3.3, data, [1.65]+[0.65]*7, [0.42]+[0.36]*7, base_size=9, header_size=9)
note(s, 0.82, 5.1, 6.5, ["* p<.10, ** p<.05, *** p<.01",
     "보증금 장벽↔서울 여부 상관 0.77 → '비쌀수록 독립률↑'엔 서울 효과가 섞여 있음"])
card(s, 0.82, 5.95, 6.2, 1.0, fill=ORANGE_PA, accent=ORANGE)
add_text(s, 1.2, 5.95, 2.3, 1.0, [[{"t":"r = +0.45","size":28,"bold":True,"color":ORANGE_DK}]], anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 3.5, 5.95, 3.4, 1.0, [[{"t":"보증금이 비쌀수록","size":12,"bold":True,"color":INK}],
     [{"t":"독립률이 높다 — 통념과 반대","size":12,"color":INK}]], anchor=MSO_ANCHOR.MIDDLE)
pic_fit(s, os.path.join(IMG, "graph_scatter_bojung.png"), 7.25, 1.6, 5.3, 4.9)

# ===================== ⑧ 블록회귀 =====================
s = slide_base("집값 24% vs 독립할 이유 55%", 8, kicker="블록 회귀", accent=TEAL)
mini = [("24%",ORANGE,ORANGE_PA,["집값 요인만으로","설명되는 지역 차이"]),
        ("55%",TEAL,TEAL_PA,["독립할 이유만으로","설명되는 지역 차이"]),
        ("+3.6%p",SUB,GRAY_PA,["이유 통제 시 집값의","추가 설명력 (p=0.17)"])]
for i,(num,col,bg,sub) in enumerate(mini):
    y = 1.7+i*1.5
    card(s, 0.82, y, 3.15, 1.32, fill=bg, accent=col)
    sz = 34 if len(num)<=3 else 26
    add_text(s, 1.15, y+0.12, 2.7, 0.7, [[{"t":num,"size":sz,"bold":True,"color":col}]])
    add_text(s, 1.17, y+0.78, 2.7, 0.5, [[{"t":sub[0],"size":10.5,"color":INK}],[{"t":sub[1],"size":10.5,"color":SUB}]])
data = [
    ["구분","변수","모델 1\n(집값 요인만)","모델 2\n(독립할 이유만)","모델 3\n(전체)"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "보증금 장벽 (연소득 대비, 년)",{"runs":[{"t":"0.52***","bold":True,"color":ORANGE_DK}]},"","0.07"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세 부담률 (연소득 대비, %)","0.06","","0.10"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세화 비율 (%)","0.19","","0.16*"],
    [{"runs":[{"t":"독립할 이유","color":TEAL_DK,"bold":True}]}, "일자리 밀도","",{"runs":[{"t":"0.20**","bold":True}]},{"runs":[{"t":"0.25***","bold":True,"color":TEAL_DK}]}],
    [{"runs":[{"t":"독립할 이유","color":TEAL_DK,"bold":True}]}, "대학 규모","",{"runs":[{"t":"0.23**","bold":True}]},{"runs":[{"t":"0.22**","bold":True}]}],
    [{"runs":[{"t":"독립할 이유","color":TEAL_DK,"bold":True}]}, "서울 여부 (서울=1)","",{"runs":[{"t":"0.57***","bold":True}]},{"runs":[{"t":"0.55***","bold":True,"color":TEAL_DK}]}],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "설명력 R²","0.24","0.55","0.59"],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "조정 R²","0.20","0.53","0.55"],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "예측 오차 (%p)","9.5","7.1","7.5"],
]
table(s, 4.25, 1.7, 8.3, 4.3, data, [1.4,2.85,1.4,1.5,1.15], [0.6]+[0.38]*10, base_size=9.5, header_size=9.5)
note(s, 4.25, 6.1, 8.5, ["계수 = 표준화 계수(β) · * p<.10, ** p<.05, *** p<.01 · N = 66 · 예측 오차 = 5겹 교차검증 RMSE (평균 10.0%p)",
     "다른 블록 통제 후 추가 설명력: 집값 요인 ΔR² = 0.036 (p = 0.17) · 독립할 이유 ΔR² = 0.351 (p < .001)"])

# ===================== ⑨ 가설 검증 =====================
s = slide_base("통념은 기각, 단 인천·경기는 다르다", 9, kicker="가설 검증", accent=TEAL)
badges = [("H1 · 통념","기각",CORAL,CORAL_PA),("H2 · 대안 설명","채택",SAGE,SAGE_PA),("H3 · 지역 차이","채택",SAGE,SAGE_PA)]
bw,gap,x0,by = 3.82,0.21,0.82,1.65
for i,(name,res,rc,bg) in enumerate(badges):
    x = x0+i*(bw+gap)
    card(s, x, by, bw, 0.7, fill=bg, shadow=True, radius=0.25)
    add_text(s, x, by, bw, 0.7, [[{"t":name+"   ","size":14,"bold":True,"color":INK},{"t":res,"size":14,"bold":True,"color":rc}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
data = [
    ["구분","변수","인천·경기\n(N=41)","서울\n(N=25)"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "보증금 장벽 (연소득 대비, 년)",{"runs":[{"t":"-0.49***","bold":True,"color":ORANGE_DK}]},"0.36*"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세 부담률 (연소득 대비, %)",{"runs":[{"t":"-0.33**","bold":True}]},"0.33*"],
    [{"runs":[{"t":"집값 요인","color":ORANGE_DK,"bold":True}]}, "월세화 비율 (%)","0.00","0.11"],
    [{"runs":[{"t":"독립할 이유","color":TEAL_DK,"bold":True}]}, "일자리 밀도","0.26*",{"runs":[{"t":"0.40**","bold":True,"color":TEAL_DK}]}],
    [{"runs":[{"t":"독립할 이유","color":TEAL_DK,"bold":True}]}, "대학 규모","0.10",{"runs":[{"t":"0.54**","bold":True,"color":TEAL_DK}]}],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "설명력 R²","0.38","0.47"],
]
table(s, 0.82, 2.6, 6.7, 2.9, data, [1.4,2.8,1.3,1.2], [0.55]+[0.4]*6, base_size=9, header_size=9)
note(s, 0.82, 5.6, 6.9, ["표준화 계수(β) · * p<.10, ** p<.05, *** p<.01",
     "집값 효과 차이 검정(상호작용항 F검정): p = 0.003 → 차이가 우연이 아님"])
card(s, 7.75, 2.6, 4.78, 3.55, fill=CARD, accent=SAGE)
add_text(s, 8.15, 2.85, 4.1, 0.5, [[{"t":"지역 차이 (H3)","size":15,"bold":True,"color":TEAL_DK}]])
add_text(s, 8.15, 3.5, 4.1, 2.5,
         [[{"t":"· 인천·경기: 보증금↑ → 독립률↓ (p=.005)","size":12,"color":INK,"space_after":12,"line":1.1}],
          [{"t":"· 서울: 오히려 반대 방향 · 대학 규모가 핵심","size":12,"color":INK,"space_after":12,"line":1.1}],
          [{"t":"· 두 지역 차이 검정 p=.003 → 우연 아님","size":12,"color":INK,"space_after":12,"line":1.1}],
          [{"t":"· 단, 강건성 4/7 유지 → '가능성' 수준","size":12,"bold":True,"color":CORAL,"line":1.1}]])

# ===================== ⑩ 핵심 메시지 =====================
s = slide_base("청년은 이유가 있는 곳에서 독립한다", 10, kicker="핵심 메시지", accent=SAGE)
rect(s, 0.82, 1.6, 11.71, 1.15, grad=(TEAL_DK, SAGE, 0), round_=True, radius=0.1, shadow=True)
add_text(s, 1.1, 1.6, 11.15, 1.15,
         [[{"t":'"청년은 집값이 싸서 독립하는 게 아니라,',"size":15.5,"bold":True,"color":WHITE}],
          [{"t":'독립할 이유가 있는 곳에서 비싼 집값을 감수하고 독립한다."',"size":15.5,"bold":True,"color":WHITE}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
_map = os.path.join(IMG, "map_independence.png")
if os.path.exists(_map):
    pic_fit(s, _map, 0.7, 2.95, 6.4, 3.75, frame=False)
    add_text(s, 0.82, 6.55, 6.1, 0.3,
             [[{"t":"진할수록 청년 독립률이 높음 · 출처: 분석 데이터 66개 시군구","size":9,"color":SUB,"italic":True}]],
             align=PP_ALIGN.CENTER)
else:
    rect(s, 0.82, 3.0, 6.1, 3.55, fill=GRAY_PA, round_=True, radius=0.04, line_color=LINE, line_w=1.0)
    add_text(s, 0.82, 3.0, 6.1, 3.55,
             [[{"t":"지도 들어갈 자리","size":15,"bold":True,"color":SUB}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
items = [("1",CORAL,"통념이 틀렸다","비싼 곳일수록 청년이 더 많이 독립해 있다"),
         ("2",TEAL,"독립을 만드는 건 '이유'","일자리·대학이 집값보다 훨씬 많이 설명한다"),
         ("3",ORANGE,"단, 인천·경기 외곽은 예외일 수도","보증금이 장벽일 가능성 (검증 필요)")]
for i,(n,col,head,sub) in enumerate(items):
    y = 3.1+i*1.18
    card(s, 7.2, y, 5.33, 1.0, fill=CARD, shadow=True, radius=0.1)
    oval(s, 7.45, y+0.24, 0.52, 0.52, grad=(col,_lighten(col)), shadow=True)
    add_text(s, 7.45, y+0.24, 0.52, 0.52, [[{"t":n,"size":17,"bold":True,"color":WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 8.2, y+0.17, 4.1, 0.4, [[{"t":head,"size":14,"bold":True,"color":INK}]])
    add_text(s, 8.2, y+0.56, 4.2, 0.4, [[{"t":sub,"size":10.5,"color":SUB}]])

# ===================== ⑪ 인사이트 도출 =====================
s = slide_base("인사이트 도출", 11, kicker="분석 결과 → 해결 방향", accent=CORAL)
ins = [
    ("01", TEAL, "지역마다 '독립 엔진'이 다르다",
     "서울은 대학·일자리가 독립을 만든다  /  인천·경기 외곽은 그 엔진이 비어 있다",
     "지역을 한 묶음으로 보면 안 된다 — 맞춤 처방 필요"),
    ("02", ORANGE, "저독립 지역엔 '주거비'가 아니라 '일자리'",
     "월세 지원은 독립률과 거의 무관 (r = 0.05)  /  비싼 송파·중랑도 독립률은 낮다",
     "현금성 주거비 지원 → 직주근접·거점 육성으로 전환"),
    ("03", CORAL, "청년정책의 목표를 다시 정의",
     "집값만 낮춘다고 독립이 늘지 않는다 (집값 설명력 24% < 이유 55%)",
     "'독립 늘리기'가 아니라 '이미 독립한 청년의 부담 덜기'"),
]
y0, ch, gap = 1.6, 1.52, 0.17
for i,(num,col,head,found,arrow) in enumerate(ins):
    y = y0 + i*(ch+gap)
    card(s, 0.82, y, 11.71, ch, fill=CARD, accent=col)
    oval(s, 1.15, y+0.35, 0.82, 0.82, grad=(col,_lighten(col)), shadow=True)
    add_text(s, 1.15, y+0.35, 0.82, 0.82, [[{"t":num,"size":18,"bold":True,"color":WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, 2.3, y+0.22, 10.0, 0.4, [[{"t":head,"size":16,"bold":True,"color":INK}]])
    add_text(s, 2.3, y+0.7, 10.0, 0.35, [[{"t":found,"size":11,"color":SUB}]])
    add_text(s, 2.3, y+1.04, 10.0, 0.4,
             [[{"t":"→ "+arrow,"size":12.5,"bold":True,"color":col}]])

# ===================== ⑫ 정책/결론 =====================
s = slide_base("정책 제안 · 한계 · 결론", 12, kicker="결론", accent=TEAL)
# --- 정책 제안: 키워드 중심 3개 카드 ---
pol = [("국토교통부",TEAL,TEAL_PA,"독립 늘리기 →","부담 덜기로 전환"),
       ("경기 · 인천",SAGE,SAGE_PA,"주거비보다","일자리 · 대학 먼저"),
       ("외곽 시군",ORANGE,ORANGE_PA,"보증금 지원","시범 후 효과 검증")]
cw,gap,x0,cy,ch = 3.82,0.21,0.82,1.65,1.85
for i,(head,hc,bg,l1,l2) in enumerate(pol):
    x = x0+i*(cw+gap)
    card(s, x, cy, cw, ch, fill=CARD, accent=hc)
    chip(s, x+0.38, cy+0.28, head, hc, bg)
    add_text(s, x+0.42, cy+0.95, cw-0.8, 0.8,
             [[{"t":l1,"size":14,"bold":True,"color":INK}],
              [{"t":l2,"size":14,"bold":True,"color":hc}]])
# --- 한계 (키워드) ---
add_text(s, 0.82, 3.95, 11.7, 0.35,
         [[{"t":"한계","size":12,"bold":True,"color":CORAL}]])
lim = ["상관 ≠ 인과", "지역 단위 분석", "지역 평균 소득 사용", "인천·경기는 방식 따라 약화"]
lx = 0.82
for t in lim:
    w = 0.5 + 0.17*len(t)
    chip(s, lx, 4.35, t, INK, GRAY_PA)
    lx += w + 0.2
# --- 결론 바 ---
rect(s, 0.82, 5.5, 11.71, 1.1, grad=(TEAL_DK, SAGE, 0), round_=True, radius=0.12, shadow=True)
add_text(s, 0.82, 5.5, 11.71, 1.1,
         [[{"t":'집값만 낮추면 독립한다는 직관,',"size":18,"bold":True,"color":WHITE}],
          [{"t":'데이터는 다르게 말했다',"size":18,"bold":True,"color":RGBColor(0xCF,0xE3,0xDD)}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# ===================== 부록 A =====================
s = slide_base("부록 A · 검증 요약", 13, kicker="질문 대비", accent=SAGE)
data = [
    ["확인 항목","결과","판단"],
    ["다중공선성 (VIF)","최대 3.24","문제 없음 (기준 < 10)"],
    ["예측력 (교차검증)","평균 찍기 10.0 → 이유 요인 모델 7.1%p",{"runs":[{"t":"오차 29% 감소\n집값을 더해도 개선 없음"}]}],
    ["인천·경기 보증금 효과 강건성","7가지 조건 중 4개 유지",{"runs":[{"t":"약화 조건\n· 보증금 산술평균 기준\n· 원룸 월세 거래 100건 미만 지역 제외\n· 거래 수로 가중한 회귀(WLS)\n→ 외곽·작은 시장 중심 경향"}]}],
]
table(s, 0.82, 1.75, 11.7, 3.6, data, [3.3,4.3,4.1], [0.55,0.55,0.9,1.6], base_size=11, header_size=11.5)

# ===================== 부록 B =====================
s = slide_base("부록 B · 조건 대비 독립률이 낮은 지역 Top 10", 14, kicker="질문 대비", accent=CORAL)
pic_fit(s, os.path.join(IMG, "graph_top10.png"), 0.82, 1.65, 6.7, 4.9)
card(s, 7.9, 1.9, 4.63, 3.9, fill=CARD, accent=CORAL)
add_text(s, 8.25, 2.18, 4.0, 0.5, [[{"t":"해석 주의","size":15,"bold":True,"color":CORAL}]])
add_text(s, 8.25, 2.8, 4.0, 2.6,
         [[{"t":"· 일자리·대학·집값 조건에 비해 독립률이 낮은 곳","size":12,"color":INK,"space_after":12,"line":1.15}],
          [{"t":"· '낮다 = 나쁘다'가 아닐 수 있음","size":12,"color":INK,"space_after":12,"line":1.15}],
          [{"t":"· 부모 집에서 통근·통학이 가능한 지역일 수 있음","size":12,"color":INK,"space_after":16,"line":1.15}],
          [{"t":"→ '점검이 필요한 지역'으로 표현","size":12.5,"bold":True,"color":INK}]])

# ===================== 감사합니다 (마지막) =====================
s = blank_slide()
rect(s, 0, 0, 13.333, 7.5, grad=(TEAL_DK, SAGE, 60))
# 장식 원
oval(s, -1.2, -1.2, 3.4, 3.4, fill=TEAL)
oval(s, 11.4, 5.4, 3.2, 3.2, fill=TEAL)
# 감사합니다
add_text(s, 0.9, 2.55, 7.5, 1.6,
         [[{"t":"감사합니다","size":48,"bold":True,"color":WHITE}]],
         anchor=MSO_ANCHOR.MIDDLE)
add_text(s, 0.95, 4.2, 7.5, 0.6,
         [[{"t":"이현승 · 윤완혁 · 정지용","size":16,"bold":True,"color":RGBColor(0xCF,0xE3,0xDD)}]])
# 핑크 캐릭터 이미지 (우측)
_ty = os.path.join(IMG, "thankyou.png")
if os.path.exists(_ty):
    pic_fit(s, _ty, 7.9, 2.2, 4.8, 3.2, frame=False)


out = os.path.join(HERE, "청년독립률_분석_발표_템플릿.pptx")
prs.save(out)
print("SAVED:", out)
print("슬라이드 수:", len(prs.slides._sldIdLst))
