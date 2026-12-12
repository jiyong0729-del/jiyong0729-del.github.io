# -*- coding: utf-8 -*-
"""
청년 독립률 분석 발표 PPT 생성 스크립트
- 13장 (표지 + 10 본문 + 부록 2)
- 표/그래프 값은 원본 사진 그대로 (수정 금지)
- 집값 요인 = 주황 / 독립할 이유 = 파랑
- 우측 상단 발표자/시간 태그 제거
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
IMG = os.path.join(HERE, "images")

# ---------- 색 팔레트 ----------
NAVY      = RGBColor(0x1F, 0x2D, 0x50)   # 표지 배경 / 제목
TITLE     = RGBColor(0x1F, 0x2D, 0x50)
INK       = RGBColor(0x22, 0x27, 0x2E)   # 본문 진한 글씨
GRAY_TXT  = RGBColor(0x6B, 0x70, 0x7A)   # 보조 글씨
FOOT      = RGBColor(0xA8, 0xAD, 0xB5)   # 푸터
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)

ORANGE    = RGBColor(0xE8, 0x6A, 0x33)   # 집값 요인 강조
ORANGE_BG = RGBColor(0xFB, 0xE7, 0xDA)   # 집값 요인 카드 배경
BLUE      = RGBColor(0x3B, 0x5B, 0xDB)   # 독립할 이유 강조
BLUE_BG   = RGBColor(0xDF, 0xE5, 0xFB)   # 독립할 이유 카드 배경
GRAY_BG   = RGBColor(0xEE, 0xEF, 0xF2)   # 중립 카드 배경

RED       = RGBColor(0xC0, 0x2A, 0x2A)   # 기각
GREEN     = RGBColor(0x2E, 0x7D, 0x32)   # 채택

HDR_BLUE  = RGBColor(0x44, 0x6D, 0xC4)   # 표 머리글
HDR_DARK  = RGBColor(0x2E, 0x4C, 0x9A)   # 표 머리글(진한 구분열)
ROW_ALT   = RGBColor(0xF1, 0xF4, 0xFB)   # 짝수행 줄무늬
ROW_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE      = RGBColor(0xD4, 0xDA, 0xE6)

FONT = "맑은 고딕"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW = prs.slide_width
SH = prs.slide_height
BLANK = prs.slide_layouts[6]

FOOTER_TEXT = "청년은 집값 때문에 독립을 못 하는 걸까? · 경영정보학원론"


# ---------- 공통 헬퍼 ----------
def _set_font(run, size=None, bold=None, color=None, name=FONT, italic=None):
    f = run.font
    f.name = name
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set("typeface", name)
    if size is not None:  f.size = Pt(size)
    if bold is not None:  f.bold = bold
    if italic is not None: f.italic = italic
    if color is not None: f.color.rgb = color


def add_text(slide, l, t, w, h, lines, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, wrap=True):
    """lines: list of list of run-dict. 각 줄 = [{'t':..,'size':..,'bold':..,'color':..}, ...]"""
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = 0; tf.margin_right = 0
    tf.margin_top = 0; tf.margin_bottom = 0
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
        sp = line[0].get("space_after") if line else None
        if sp is not None:
            p.space_after = Pt(sp)
        lh = line[0].get("line") if line else None
        if lh is not None:
            p.line_spacing = lh
    return tb


def add_rect(slide, l, t, w, h, fill=None, line_color=None, line_w=None,
             round_=False, shadow=False):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE,
        l, t, w, h)
    if round_:
        try:
            shp.adjustments[0] = 0.06
        except Exception:
            pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line_color is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line_color
        shp.line.width = Pt(line_w or 1)
    shp.shadow.inherit = False
    return shp


def slide_base(title_text, page_no, title_color=TITLE):
    s = prs.slides.add_slide(BLANK)
    # 제목 — 모든 슬라이드 동일 위치/크기
    add_text(s, Inches(0.55), Inches(0.33), Inches(11.0), Inches(0.9),
             [[{"t": title_text, "size": 30, "bold": True, "color": title_color}]],
             anchor=MSO_ANCHOR.MIDDLE)
    # 푸터
    add_text(s, Inches(0.55), Inches(7.04), Inches(10.0), Inches(0.33),
             [[{"t": FOOTER_TEXT, "size": 9, "color": FOOT}]],
             anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(12.3), Inches(7.04), Inches(0.7), Inches(0.33),
             [[{"t": str(page_no), "size": 9, "color": FOOT}]],
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    return s


def section_label(slide, text, l, t, color=BLUE):
    add_text(slide, l, t, Inches(6), Inches(0.35),
             [[{"t": text, "size": 13, "bold": True, "color": color}]])


def add_picture_fit(slide, path, l, t, w, h):
    """박스(l,t,w,h) 안에 비율 유지하며 가운데 배치"""
    from PIL import Image
    with Image.open(path) as im:
        iw_px, ih_px = im.size
    iw, ih = Emu(int(iw_px)), Emu(int(ih_px))
    scale = min(w / iw, h / ih)
    nw, nh = int(iw * scale), int(ih * scale)
    nl = int(l + (w - nw) / 2)
    nt = int(t + (h - nh) / 2)
    return slide.shapes.add_picture(path, nl, nt, nw, nh)


def placeholder(slide, l, t, w, h, caption_lines):
    box = add_rect(slide, l, t, w, h, fill=GRAY_BG, line_color=LINE, line_w=1.0)
    # 점선 느낌은 생략, 안내 문구만
    add_text(slide, l + Inches(0.2), t, w - Inches(0.4), h,
             caption_lines, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return box


def _cell_runs(cell, runs, align=PP_ALIGN.LEFT, size=11, color=INK, bold=False,
               fill=None, anchor=MSO_ANCHOR.MIDDLE):
    """runs: str 또는 [{'t':..,'bold':..,'color':..,'size':..}, ...]"""
    if fill is not None:
        cell.fill.solid(); cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = anchor
    cell.margin_left = Inches(0.08); cell.margin_right = Inches(0.08)
    cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    if isinstance(runs, str):
        runs = [{"t": runs}]
    for rd in runs:
        r = p.add_run()
        r.text = rd.get("t", "")
        _set_font(r, rd.get("size", size), rd.get("bold", bold),
                  rd.get("color", color))


def make_table(slide, l, t, w, h, data, col_widths, row_heights,
               header_fill=HDR_BLUE, header_color=WHITE,
               first_col_dark=True, base_size=11, header_size=11.5):
    """
    data: 2차원 리스트. 각 셀 = str 또는 run-list(dict).
    row 0 = 헤더. 짝수/홀수 줄무늬 자동.
    셀 dict에 'fill' 키가 있으면 그 배경 사용.
    """
    nrows = len(data); ncols = len(data[0])
    gtbl = slide.shapes.add_table(nrows, ncols, l, t, w, h)
    tbl = gtbl.table
    tbl.first_row = False
    tbl.horz_banding = False
    # 스타일 테이블 지우기(기본 파란 줄무늬 제거)
    tblPr = tbl._tbl.tblPr
    for child in list(tblPr):
        if child.tag == qn('a:tableStyleId'):
            tblPr.remove(child)
    # 열 너비
    for j, cw in enumerate(col_widths):
        tbl.columns[j].width = cw
    for i in range(min(len(row_heights), nrows)):
        tbl.rows[i].height = row_heights[i]

    for i, row in enumerate(data):
        for j, cell_data in enumerate(row):
            cell = tbl.cell(i, j)
            # 정렬: 0열은 왼쪽/가운데, 숫자열은 가운데
            if i == 0:
                fill = header_fill
                align = PP_ALIGN.CENTER
                _cell_runs(cell, cell_data, align=align, size=header_size,
                           color=header_color, bold=True, fill=fill)
            else:
                # 기본 배경(줄무늬)
                default_fill = ROW_ALT if i % 2 == 0 else ROW_WHITE
                # 셀 전용 fill 지정 가능
                fill = default_fill
                align = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                cd = cell_data
                custom_fill = None
                if isinstance(cd, dict):
                    if "fill" in cd:
                        custom_fill = cd["fill"]
                    cd = cd.get("runs", "")
                _cell_runs(cell, cd, align=align, size=base_size,
                           color=INK, fill=custom_fill or fill)
    return tbl


def note(slide, l, t, w, lines, size=8.5, color=GRAY_TXT):
    add_text(slide, l, t, w, Inches(0.6),
             [[{"t": x, "size": size, "color": color, "italic": True}] for x in lines])


# ======================================================================
# ① 표지
# ======================================================================
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, SW, SH, fill=NAVY)
add_text(s, Inches(1.3), Inches(2.35), Inches(10.7), Inches(1.9),
         [[{"t": "청년은 집값 때문에 독립을 못 하는 걸까,", "size": 33, "bold": True, "color": WHITE}],
          [{"t": "독립할 '이유'가 없는 걸까?", "size": 33, "bold": True, "color": WHITE}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
add_text(s, Inches(1.3), Inches(4.35), Inches(10.7), Inches(0.6),
         [[{"t": "수도권 66개 시군구 청년 독립률 결정요인 분석", "size": 16, "color": RGBColor(0xB9,0xC2,0xDA)}]],
         align=PP_ALIGN.CENTER)
add_text(s, Inches(1.3), Inches(5.95), Inches(10.7), Inches(0.5),
         [[{"t": "경영정보학원론 팀별 실습 · 2026.11.25 · 완혁 · 현승 · 지용", "size": 12, "color": RGBColor(0x8A,0x93,0xB0)}]],
         align=PP_ALIGN.CENTER)


# ======================================================================
# ② 집값 때문에 독립을 못 한다?
# ======================================================================
s = slide_base("집값 때문에 독립을 못 한다?", 2)
cy = Inches(1.5); ch = Inches(2.9)
# 통념 카드 (주황)
add_rect(s, Inches(0.55), cy, Inches(5.9), ch, fill=ORANGE_BG, round_=True)
add_text(s, Inches(0.95), Inches(1.75), Inches(5.2), Inches(0.5),
         [[{"t": "통념", "size": 15, "bold": True, "color": ORANGE}]])
add_text(s, Inches(0.95), Inches(2.3), Inches(5.2), Inches(2.0),
         [[{"t": '"집값이 비싸서 청년이 독립을 못 한다"', "size": 14, "bold": True, "color": INK, "space_after": 10}],
          [{"t": "·  정부 청년 주거정책도 주거비 지원 중심", "size": 12.5, "color": INK, "space_after": 6}],
          [{"t": "·  청년월세 지원 · 전월세 보증금 대출", "size": 12.5, "color": INK}]])
# 실제 카드 (파랑)
add_rect(s, Inches(6.85), cy, Inches(5.9), ch, fill=BLUE_BG, round_=True)
add_text(s, Inches(7.25), Inches(1.75), Inches(5.2), Inches(0.5),
         [[{"t": "청년의 실제", "size": 15, "bold": True, "color": BLUE}]])
add_text(s, Inches(7.25), Inches(2.3), Inches(5.2), Inches(2.0),
         [[{"t": '"학교나 회사 때문에 자취를 시작한다"', "size": 14, "bold": True, "color": INK, "space_after": 10}],
          [{"t": "·  집이 싸서 독립하는 게 아니라", "size": 12.5, "color": INK, "space_after": 6}],
          [{"t": "·  갈 이유가 있는 곳에서 독립한다", "size": 12.5, "color": INK}]])
# 질문 바
add_rect(s, Inches(0.55), Inches(4.75), Inches(12.2), Inches(1.0), fill=GRAY_BG, round_=True)
add_text(s, Inches(0.55), Inches(4.75), Inches(12.2), Inches(1.0),
         [[{"t": "정책은 맞는 곳을 보고 있을까?", "size": 20, "bold": True, "color": INK}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
note(s, Inches(0.55), Inches(6.1), Inches(12), 
     ["의사결정자: 국토교통부 · 수도권 지자체    /    출처: 완혁이 찾은 정책·기사 넣기"])


# ======================================================================
# ③ 세 가지 가설
# ======================================================================
s = slide_base("세 가지 가설", 3)
cards = [
    ("H1 · 통념", ORANGE, ORANGE_BG, ["주거비 부담이 클수록", "청년 독립률이 낮다"]),
    ("H2 · 대안 설명", BLUE, BLUE_BG, ["일자리·대학이 많을수록", "청년 독립률이 높다"]),
    ("H3 · 지역 차이", INK, GRAY_BG, ["집값의 효과는", "서울과 인천·경기에서", "다르다"]),
]
cw = Inches(3.95); gap = Inches(0.17); x0 = Inches(0.55); cy = Inches(1.75); ch = Inches(3.3)
for i, (head, hc, bg, body) in enumerate(cards):
    x = x0 + i * (cw + gap)
    add_rect(s, x, cy, cw, ch, fill=bg, round_=True)
    add_text(s, x + Inches(0.35), cy + Inches(0.35), cw - Inches(0.7), Inches(0.5),
             [[{"t": head, "size": 16, "bold": True, "color": hc}]])
    add_text(s, x + Inches(0.35), cy + Inches(1.15), cw - Inches(0.7), Inches(2.0),
             [[{"t": b, "size": 15, "color": INK, "line": 1.25}] for b in body])
note(s, Inches(0.55), Inches(5.4), Inches(12),
     ["원래 질문(월세 vs 보증금)은 H1 통념 안에서 그대로 검증한다"])


# ======================================================================
# ④ 집값 요인 vs 독립할 이유 (변수 정의표)
# ======================================================================
s = slide_base("집값 요인 vs 독립할 이유", 4)
data = [
    ["구분", "변수", "의미 · 측정"],
    [{"runs":[{"t":"종속","bold":True,"color":INK}]}, "청년 독립률", "20~34세 중 혼자 사는 비율 (1인가구 ÷ 청년 인구)"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE}], "fill":ORANGE_BG}, {"runs":"보증금 장벽","fill":ORANGE_BG}, {"runs":"원룸 보증금이 연소득 몇 년치인가","fill":ORANGE_BG}],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE}], "fill":ROW_WHITE}, {"runs":"월세 부담률","fill":ROW_WHITE}, {"runs":"연소득 중 월세로 나가는 비율","fill":ROW_WHITE}],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE}], "fill":ORANGE_BG}, {"runs":"월세화 비율","fill":ORANGE_BG}, {"runs":"원룸 거래 중 월세 비중 (전세가 사라진 정도)","fill":ORANGE_BG}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE}], "fill":BLUE_BG}, {"runs":"일자리 밀도","fill":BLUE_BG}, {"runs":"인구 천 명당 사업체 종사자 수","fill":BLUE_BG}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE}], "fill":ROW_WHITE}, {"runs":"대학 규모","fill":ROW_WHITE}, {"runs":"청년 천 명당 4년제 대학 졸업자 수","fill":ROW_WHITE}],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE}], "fill":BLUE_BG}, {"runs":"서울 여부","fill":BLUE_BG}, {"runs":"일자리·대학·문화가 모인 곳 (서울 = 1)","fill":BLUE_BG}],
]
make_table(s, Inches(0.55), Inches(1.45), Inches(12.2), Inches(4.4), data,
           col_widths=[Inches(2.0), Inches(2.6), Inches(7.6)],
           row_heights=[Inches(0.55)] + [Inches(0.52)]*7, base_size=12, header_size=12.5)
note(s, Inches(0.55), Inches(6.2), Inches(12),
     ["포인트: 금액이 아니라 '소득 대비'로 측정 · 대학을 있다/없다가 아니라 '규모'로 측정"])


# ======================================================================
# ⑤ 데이터
# ======================================================================
s = slide_base("공개 데이터로 수도권 66개 시군구를 분석", 5)
# 큰 숫자 3개
bignum = [
    ("66곳", INK, ["수도권 시군구", "서울 25 · 인천 10 · 경기 31"]),
    ("43.7만 건", ORANGE, ["원룸(40㎡ 이하) 전월세 실거래", "전체 70.9만 건 중"]),
    ("5종", BLUE, ["공개 데이터 (KOSIS · 국토부 · 국세청", "대학알리미 · 대교협)"]),
]
x0 = Inches(0.7); step = Inches(4.15)
for i, (num, col, sub) in enumerate(bignum):
    x = x0 + i * step
    add_text(s, x, Inches(1.4), Inches(3.9), Inches(0.9),
             [[{"t": num, "size": 40, "bold": True, "color": col}]])
    add_text(s, x, Inches(2.4), Inches(3.9), Inches(0.8),
             [[{"t": sub[0], "size": 11.5, "color": INK}],
              [{"t": sub[1], "size": 11.5, "color": GRAY_TXT}]])
# 출처 표
data = [
    ["데이터", "출처", "기준"],
    ["1인가구 · 주민등록인구", "KOSIS (통계청 · 행정안전부)", "2024"],
    ["전월세 실거래 (연립다세대 · 오피스텔 · 단독다가구)", "국토교통부 실거래가 공개시스템", "2024.1~12"],
    ["시군구별 근로소득", "KOSIS (국세청)", "2023"],
    ["사업체 종사자", "KOSIS (경제총조사)", "2020"],
    ["대학 졸업자 · 캠퍼스 위치", "대학알리미 · 대교협 전국대학주소록", "2024 · 2025"],
]
make_table(s, Inches(0.55), Inches(3.55), Inches(12.2), Inches(2.6), data,
           col_widths=[Inches(5.6), Inches(4.8), Inches(1.8)],
           row_heights=[Inches(0.5)] + [Inches(0.42)]*5, base_size=11)
note(s, Inches(0.55), Inches(6.35), Inches(12),
     ["소득 2024년·사업체 2024년 시군구 자료는 아직 미공개라 가장 최신 연도 사용 (한계로 언급)"])


# ======================================================================
# ⑥ 청년 독립률, 지역마다 8배 차이  (기술통계 표 + 큰 숫자)
# ======================================================================
s = slide_base("청년 독립률, 지역마다 8배 차이", 6)
section_label(s, "⑥ 기술통계", Inches(0.55), Inches(1.3), color=BLUE)
B = {"bold": True}
def rr(txt, **kw):  # right-side plain run helper
    return txt
data = [
    ["구분", "변수", "평균", "표준편차", "최소", "최대", "최소 지역", "최대 지역"],
    [{"runs":[{"t":"종속","bold":True}]}, "청년 독립률 (%)", "22.47", "9.90", "6.78", "54.46", "경기 과천시", "서울 관악구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE}]}, "보증금 장벽 (연소득 대비, 년)", "0.24", "0.12", "0.03", "0.55", "인천 옹진군", "서울 송파구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE}]}, "월세 부담률 (연소득 대비, %)", "12.54", "1.69", "8.33", "15.91", "서울 서초구", "서울 강북구"],
    [{"runs":[{"t":"집값 요인","bold":True,"color":ORANGE}]}, "월세화 비율 (%)", "73.46", "8.17", "45.84", "95.75", "서울 용산구", "인천 옹진군"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE}]}, "일자리 밀도 (인구 천 명당 종사자)", "553.1", "470.7", "235.1", "3385.2", "서울 은평구", "서울 중구"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE}]}, "대학 규모 (청년 천 명당 졸업자)", "25.4", "41.0", "0.0", "172.1", "경기 가평군", "서울 종로구"],
    [{"runs":[{"t":"독립할 이유","bold":True,"color":BLUE}]}, "서울 여부 (서울=1)", "0.38", "0.49", "0", "1", "인천·경기 41곳", "서울 25곳"],
]
make_table(s, Inches(0.55), Inches(1.75), Inches(8.55), Inches(3.9), data,
           col_widths=[Inches(1.25), Inches(2.55), Inches(0.72), Inches(0.82),
                       Inches(0.62), Inches(0.68), Inches(0.95), Inches(0.96)],
           row_heights=[Inches(0.6)] + [Inches(0.4)]*7, base_size=9.5, header_size=9.5)
note(s, Inches(0.55), Inches(5.75), Inches(8),
     ["N = 66개 시군구 (서울 25 · 인천 10 · 경기 31)"])
# 우측 큰 숫자
add_text(s, Inches(9.4), Inches(1.9), Inches(3.4), Inches(1.0),
         [[{"t": "6.8%", "size": 40, "bold": True, "color": GRAY_TXT}]])
add_text(s, Inches(9.4), Inches(2.9), Inches(3.4), Inches(0.5),
         [[{"t": "최저 · 경기 과천시", "size": 12, "color": INK}]])
add_text(s, Inches(9.4), Inches(3.7), Inches(3.4), Inches(1.0),
         [[{"t": "54.5%", "size": 46, "bold": True, "color": BLUE}]])
add_text(s, Inches(9.4), Inches(4.8), Inches(3.4), Inches(0.5),
         [[{"t": "최고 · 서울 관악구", "size": 12, "color": INK}]])


# ======================================================================
# ⑦ 반전: 비쌀수록 독립률이 높다  (상관표 + 산점도)
# ======================================================================
s = slide_base("반전: 비쌀수록 독립률이 높다", 7)
section_label(s, "⑦ 상관관계", Inches(0.55), Inches(1.28), color=BLUE)
# 상관 행렬 (하삼각). 빈 셀은 ""
data = [
    ["변수", "(1)", "(2)", "(3)", "(4)", "(5)", "(6)", "(7)"],
    ["(1) 청년 독립률", "1", "", "", "", "", "", ""],
    ["(2) 보증금 장벽", {"runs":[{"t":"0.45***","bold":True}]}, "1", "", "", "", "", ""],
    ["(3) 월세 부담률", "0.05", "-0.10", "1", "", "", "", ""],
    ["(4) 월세화 비율", "0.00", {"runs":[{"t":"-0.37***","bold":True}]}, "0.21*", "1", "", "", ""],
    ["(5) 일자리 밀도", {"runs":[{"t":"0.38***","bold":True}]}, "0.19", "-0.15", "-0.15", "1", "", ""],
    ["(6) 대학 규모", {"runs":[{"t":"0.50***","bold":True}]}, "0.05", "0.09", "0.09", {"runs":[{"t":"0.34***","bold":True}]}, "1", ""],
    ["(7) 서울 여부", {"runs":[{"t":"0.68***","bold":True}]}, {"runs":[{"t":"0.77***","bold":True}]}, "-0.05", {"runs":[{"t":"-0.24**","bold":True}]}, {"runs":[{"t":"0.32***","bold":True}]}, {"runs":[{"t":"0.39***","bold":True}]}, "1"],
]
make_table(s, Inches(0.55), Inches(1.68), Inches(6.3), Inches(3.4), data,
           col_widths=[Inches(1.7)] + [Inches(0.657)]*7,
           row_heights=[Inches(0.42)] + [Inches(0.37)]*7, base_size=9, header_size=9)
note(s, Inches(0.55), Inches(5.15), Inches(6.5),
     ["* p<.10, ** p<.05, *** p<.01",
      "보증금 장벽↔서울 여부 상관 0.77 → '비쌀수록 독립률↑'엔 서울 효과가 섞여 있음"])
# r=+0.45 큰 글씨
add_text(s, Inches(0.55), Inches(5.95), Inches(6.3), Inches(0.9),
         [[{"t": "r = +0.45", "size": 30, "bold": True, "color": ORANGE}]])
add_text(s, Inches(0.55), Inches(6.7), Inches(6.3), Inches(0.5),
         [[{"t": "보증금이 비쌀수록 독립률이 높다 — 통념과 반대", "size": 11, "color": INK}]])
# 산점도 이미지
add_picture_fit(s, os.path.join(IMG, "graph_scatter_bojung.png"),
                Inches(7.0), Inches(1.5), Inches(5.9), Inches(5.0))


# ======================================================================
# ⑧ 집값 24% vs 이유 55%  (블록회귀)
# ======================================================================
s = slide_base("집값 24% vs 독립할 이유 55%", 8)
# 왼쪽 큰 숫자
add_text(s, Inches(0.55), Inches(1.6), Inches(3.1), Inches(1.0),
         [[{"t": "24%", "size": 44, "bold": True, "color": ORANGE}]])
add_text(s, Inches(0.55), Inches(2.6), Inches(3.1), Inches(0.8),
         [[{"t": "집값 요인만으로 설명되는", "size": 12, "color": INK}],
          [{"t": "지역 차이", "size": 12, "color": INK}]])
add_text(s, Inches(0.55), Inches(3.45), Inches(3.1), Inches(1.0),
         [[{"t": "55%", "size": 44, "bold": True, "color": BLUE}]])
add_text(s, Inches(0.55), Inches(4.45), Inches(3.1), Inches(0.8),
         [[{"t": "독립할 이유만으로 설명되는", "size": 12, "color": INK}],
          [{"t": "지역 차이", "size": 12, "color": INK}]])
add_text(s, Inches(0.55), Inches(5.35), Inches(3.1), Inches(0.9),
         [[{"t": "+3.6%p", "size": 34, "bold": True, "color": GRAY_TXT}]])
add_text(s, Inches(0.55), Inches(6.15), Inches(3.1), Inches(0.8),
         [[{"t": "이유를 통제하면 집값의 추가 설명력", "size": 10.5, "color": INK}],
          [{"t": "(p = 0.17, 의미 없음)", "size": 10.5, "color": GRAY_TXT}]])
# 블록회귀 표
section_label(s, "⑧ 블록 회귀 (집값 vs 이유)", Inches(4.0), Inches(1.28), color=BLUE)
data = [
    ["구분", "변수", "모델 1\n(집값 요인만)", "모델 2\n(독립할 이유만)", "모델 3\n(전체)"],
    [{"runs":[{"t":"집값 요인","color":ORANGE,"bold":True}]}, "보증금 장벽 (연소득 대비, 년)", {"runs":[{"t":"0.52***","bold":True}]}, "", "0.07"],
    [{"runs":[{"t":"집값 요인","color":ORANGE,"bold":True}]}, "월세 부담률 (연소득 대비, %)", "0.06", "", "0.10"],
    [{"runs":[{"t":"집값 요인","color":ORANGE,"bold":True}]}, "월세화 비율 (%)", "0.19", "", "0.16*"],
    [{"runs":[{"t":"독립할 이유","color":BLUE,"bold":True}]}, "일자리 밀도", "", {"runs":[{"t":"0.20**","bold":True}]}, {"runs":[{"t":"0.25***","bold":True}]}],
    [{"runs":[{"t":"독립할 이유","color":BLUE,"bold":True}]}, "대학 규모", "", {"runs":[{"t":"0.23**","bold":True}]}, {"runs":[{"t":"0.22**","bold":True}]}],
    [{"runs":[{"t":"독립할 이유","color":BLUE,"bold":True}]}, "서울 여부 (서울=1)", "", {"runs":[{"t":"0.57***","bold":True}]}, {"runs":[{"t":"0.55***","bold":True}]}],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "설명력 R²", "0.24", "0.55", "0.59"],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "조정 R²", "0.20", "0.53", "0.55"],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "예측 오차 (%p)", "9.5", "7.1", "7.5"],
]
make_table(s, Inches(4.0), Inches(1.7), Inches(8.75), Inches(4.3), data,
           col_widths=[Inches(1.5), Inches(2.95), Inches(1.45), Inches(1.5), Inches(1.35)],
           row_heights=[Inches(0.62)] + [Inches(0.38)]*10, base_size=9.5, header_size=9.5)
note(s, Inches(4.0), Inches(6.1), Inches(8.8),
     ["계수 = 표준화 계수(β): 단위가 다른 변수끼리 영향 크기를 비교할 수 있게 맞춤 · * p<.10, ** p<.05, *** p<.01 · N = 66",
      "예측 오차 = 5겹 교차검증 RMSE (평균으로만 찍으면 10.0%p)",
      "다른 블록 통제 후 추가 설명력: 집값 요인 ΔR² = 0.036 (p = 0.17) · 독립할 이유 ΔR² = 0.351 (p < .001)"])


# ======================================================================
# ⑨ 통념은 기각, 단 인천·경기는 다르다
# ======================================================================
s = slide_base("통념은 기각, 단 인천·경기는 다르다", 9)
# 상단 3개 가설 배지
badges = [
    ("H1 통념", "기각", ORANGE_BG, RED),
    ("H2 대안 설명", "채택", RGBColor(0xDD,0xEF,0xDD), GREEN),
    ("H3 지역 차이", "채택", RGBColor(0xDD,0xEF,0xDD), GREEN),
]
bw = Inches(3.95); gap = Inches(0.17); x0 = Inches(0.55); by = Inches(1.4)
for i, (name, res, bg, rc) in enumerate(badges):
    x = x0 + i*(bw+gap)
    add_rect(s, x, by, bw, Inches(0.75), fill=bg, round_=True)
    add_text(s, x, by, bw, Inches(0.75),
             [[{"t": name + "   ", "size": 15, "bold": True, "color": INK},
               {"t": res, "size": 15, "bold": True, "color": rc}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# 좌: 서울 vs 인천경기 표
section_label(s, "⑨-2 서울 vs 인천·경기", Inches(0.55), Inches(2.45), color=BLUE)
data = [
    ["구분", "변수", "인천·경기\n(N=41)", "서울\n(N=25)"],
    [{"runs":[{"t":"집값 요인","color":ORANGE,"bold":True}]}, "보증금 장벽 (연소득 대비, 년)", {"runs":[{"t":"-0.49***","bold":True}]}, "0.36*"],
    [{"runs":[{"t":"집값 요인","color":ORANGE,"bold":True}]}, "월세 부담률 (연소득 대비, %)", {"runs":[{"t":"-0.33**","bold":True}]}, "0.33*"],
    [{"runs":[{"t":"집값 요인","color":ORANGE,"bold":True}]}, "월세화 비율 (%)", "0.00", "0.11"],
    [{"runs":[{"t":"독립할 이유","color":BLUE,"bold":True}]}, "일자리 밀도", "0.26*", {"runs":[{"t":"0.40**","bold":True}]}],
    [{"runs":[{"t":"독립할 이유","color":BLUE,"bold":True}]}, "대학 규모", "0.10", {"runs":[{"t":"0.54**","bold":True}]}],
    [{"runs":[{"t":"모델 성능","bold":True}]}, "설명력 R²", "0.38", "0.47"],
]
make_table(s, Inches(0.55), Inches(2.85), Inches(6.8), Inches(3.0), data,
           col_widths=[Inches(1.4), Inches(2.9), Inches(1.3), Inches(1.2)],
           row_heights=[Inches(0.55)] + [Inches(0.4)]*6, base_size=9, header_size=9)
note(s, Inches(0.55), Inches(5.95), Inches(6.9),
     ["표준화 계수(β) · * p<.10, ** p<.05, *** p<.01",
      "두 지역의 집값 효과 차이 검정(상호작용항 F검정): p = 0.003 → 차이가 우연이 아님"])
# 우: 지역 차이 요약 카드
add_rect(s, Inches(7.6), Inches(2.85), Inches(5.15), Inches(3.5), fill=GRAY_BG, round_=True)
add_text(s, Inches(7.95), Inches(3.1), Inches(4.5), Inches(0.5),
         [[{"t": "지역 차이 (H3)", "size": 15, "bold": True, "color": INK}]])
add_text(s, Inches(7.95), Inches(3.7), Inches(4.6), Inches(2.5),
         [[{"t": "·  인천·경기: 보증금↑ → 독립률↓ (p = .005)", "size": 12, "color": INK, "space_after": 10}],
          [{"t": "·  서울: 오히려 반대 방향 · 대학 규모가 핵심", "size": 12, "color": INK, "space_after": 10}],
          [{"t": "·  두 지역 차이 검정 p = .003 → 우연 아님", "size": 12, "color": INK, "space_after": 10}],
          [{"t": "·  단, 강건성 4/7 유지 → '가능성' 수준", "size": 12, "color": RED}]])


# ======================================================================
# ⑩ 청년은 이유가 있는 곳에서 독립한다  (지도 플레이스홀더 + 인사이트 3)
# ======================================================================
s = slide_base("청년은 이유가 있는 곳에서 독립한다", 10)
# 핵심 메시지 바
add_rect(s, Inches(0.55), Inches(1.35), Inches(12.2), Inches(1.15), fill=BLUE_BG, round_=True)
add_text(s, Inches(0.8), Inches(1.35), Inches(11.7), Inches(1.15),
         [[{"t": '"청년은 집값이 싸서 독립하는 게 아니라,', "size": 16, "bold": True, "color": INK}],
          [{"t": '독립할 이유가 있는 곳에서 비싼 집값을 감수하고 독립한다."', "size": 16, "bold": True, "color": INK}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# 왼쪽 지도 플레이스홀더
placeholder(s, Inches(0.55), Inches(2.75), Inches(6.3), Inches(3.75),
            [[{"t": "지도 들어갈 자리", "size": 15, "color": GRAY_TXT, "space_after": 8}],
             [{"t": "지도용_데이터.csv → 청년독립률(%) 열", "size": 11, "color": GRAY_TXT}],
             [{"t": "Datawrapper 시군구 지도 (진할수록 높음)", "size": 11, "color": GRAY_TXT}]])
# 오른쪽 인사이트 3개
items = [
    ("1", RED, "통념이 틀렸다", "비싼 곳일수록 청년이 더 많이 독립해 있다"),
    ("2", BLUE, "독립을 만드는 건 '이유'", "일자리·대학이 집값보다 훨씬 많이 설명한다"),
    ("3", ORANGE, "단, 인천·경기 외곽은 예외일 수도", "보증금이 장벽일 가능성 (검증 필요)"),
]
iy = Inches(2.95)
for i, (n, col, head, sub) in enumerate(items):
    y = iy + i*Inches(1.2)
    c = add_rect(s, Inches(7.2), y, Inches(0.55), Inches(0.55), fill=col, round_=False)
    c.adjustments  # noop
    add_text(s, Inches(7.2), y, Inches(0.55), Inches(0.55),
             [[{"t": n, "size": 18, "bold": True, "color": WHITE}]],
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_text(s, Inches(8.0), y - Inches(0.05), Inches(4.8), Inches(0.5),
             [[{"t": head, "size": 15, "bold": True, "color": INK}]])
    add_text(s, Inches(8.0), y + Inches(0.42), Inches(4.8), Inches(0.5),
             [[{"t": sub, "size": 11.5, "color": GRAY_TXT}]])


# ======================================================================
# ⑪ 정책 제안 · 한계 · 결론
# ======================================================================
s = slide_base("정책 제안 · 한계 · 결론", 11)
cards = [
    ("국토교통부", BLUE, BLUE_BG, ["청년 주거 지원의 목적을", "'독립 늘리기'가 아니라", "'이미 독립한 청년의 부담 덜기'로"]),
    ("경기도 · 인천시", BLUE, BLUE_BG, ["청년이 머물게 하려면", "주거비보다 일자리·대학", "유치와 접근성이 먼저"]),
    ("외곽 시군", ORANGE, ORANGE_BG, ["보증금 지원을 일부 지역만", "시범 시행해 비교", "(A/B 테스트)"]),
]
cw = Inches(3.95); gap = Inches(0.17); x0 = Inches(0.55); cy = Inches(1.5); ch = Inches(2.5)
for i, (head, hc, bg, body) in enumerate(cards):
    x = x0 + i*(cw+gap)
    add_rect(s, x, cy, cw, ch, fill=bg, round_=True)
    add_text(s, x + Inches(0.3), cy + Inches(0.3), cw - Inches(0.6), Inches(0.5),
             [[{"t": head, "size": 15, "bold": True, "color": hc}]])
    add_text(s, x + Inches(0.3), cy + Inches(0.95), cw - Inches(0.6), Inches(1.5),
             [[{"t": b, "size": 12.5, "color": INK, "line": 1.2}] for b in body])
# 한계 바
add_rect(s, Inches(0.55), Inches(4.25), Inches(12.2), Inches(0.95), fill=GRAY_BG, round_=True)
add_text(s, Inches(0.85), Inches(4.25), Inches(11.6), Inches(0.95),
         [[{"t": "한계  ", "size": 12, "bold": True, "color": INK},
           {"t": "상관관계 ≠ 인과관계 · 지역 단위 분석 · 지역 평균 소득 사용 · 인천·경기 결과는 계산 방식에 따라 약해짐", "size": 11.5, "color": INK}]],
         anchor=MSO_ANCHOR.MIDDLE)
# 마지막 한 줄
add_text(s, Inches(0.55), Inches(5.5), Inches(12.2), Inches(1.0),
         [[{"t": '"집값만 낮추면 청년이 독립할 거라는 직관, 데이터는 다르게 말했습니다."', "size": 19, "bold": True, "color": INK}]],
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ======================================================================
# 부록 A · 검증 요약
# ======================================================================
s = slide_base("부록 A · 검증 요약", 12)
section_label(s, "⑨-3 검증 요약", Inches(0.55), Inches(1.3), color=BLUE)
data = [
    ["확인 항목", "결과", "판단"],
    ["다중공선성 (VIF)", "최대 3.24", "문제 없음 (기준 < 10)"],
    ["예측력 (교차검증)", "평균 찍기 10.0 → 이유 요인 모델 7.1%p",
     {"runs":[{"t":"오차 29% 감소\n집값을 더해도 개선 없음"}]}],
    ["인천·경기 보증금 효과 강건성", "7가지 조건 중 4개 유지",
     {"runs":[{"t":"약화 조건\n· 보증금 산술평균 기준\n· 원룸 월세 거래 100건 미만 지역 제외\n· 거래 수로 가중한 회귀(WLS)\n→ 외곽·작은 시장 중심 경향"}]}],
]
make_table(s, Inches(0.55), Inches(1.75), Inches(12.2), Inches(3.6), data,
           col_widths=[Inches(3.4), Inches(4.4), Inches(4.4)],
           row_heights=[Inches(0.55), Inches(0.55), Inches(0.9), Inches(1.6)],
           base_size=11, header_size=11.5)


# ======================================================================
# 부록 B · 조건 대비 독립률이 낮은 지역 Top 10
# ======================================================================
s = slide_base("부록 B · 조건 대비 독립률이 낮은 지역 Top 10", 13)
# 왼쪽 그래프
add_picture_fit(s, os.path.join(IMG, "graph_top10.png"),
                Inches(0.55), Inches(1.4), Inches(7.1), Inches(5.1))
# 오른쪽 해석 카드
add_rect(s, Inches(8.0), Inches(1.7), Inches(4.75), Inches(3.9), fill=GRAY_BG, round_=True)
add_text(s, Inches(8.35), Inches(2.0), Inches(4.1), Inches(0.5),
         [[{"t": "해석 주의", "size": 15, "bold": True, "color": INK}]])
add_text(s, Inches(8.35), Inches(2.65), Inches(4.1), Inches(2.5),
         [[{"t": "·  일자리·대학·집값 조건에 비해 독립률이 낮은 곳", "size": 12, "color": INK, "space_after": 10, "line":1.1}],
          [{"t": "·  '낮다 = 나쁘다'가 아닐 수 있음", "size": 12, "color": INK, "space_after": 10, "line":1.1}],
          [{"t": "·  부모 집에서 통근·통학이 가능한 지역일 수 있음", "size": 12, "color": INK, "space_after": 14, "line":1.1}],
          [{"t": "→ '점검이 필요한 지역'으로 표현", "size": 12.5, "bold": True, "color": INK}]])


# ---------- 저장 ----------
out = os.path.join(HERE, "청년독립률_분석_발표.pptx")
prs.save(out)
print("SAVED:", out)
print("슬라이드 수:", len(prs.slides._sldIdLst))
