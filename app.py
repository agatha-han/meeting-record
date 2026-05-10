import streamlit as st
import json
import re
from io import BytesIO
from anthropic import Anthropic
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLUE    = "1F5C99"
LT_BLUE = "D6E4F0"
GRAY    = "F2F2F2"
WHITE   = "FFFFFF"

# ── 셀 스타일 ────────────────────────────────────────────────
def shade_cell(cell, fill):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)

def border_cell(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), "AAAAAA")
        tcBorders.append(el)
    tcPr.append(tcBorders)

def set_cell_margins(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    m = OxmlElement("w:tcMar")
    for side, val in (("top", 100), ("bottom", 100), ("left", 120), ("right", 120)):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        m.append(el)
    tcPr.append(m)

def set_col_width(cell, width_dxa):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(width_dxa))
    tcW.set(qn("w:type"), "dxa")
    tcPr.insert(0, tcW)

def cell_text(cell, text, bold=False, color=None, align=WD_ALIGN_PARAGRAPH.LEFT, size=20):
    cell.paragraphs[0].clear()
    p = cell.paragraphs[0]
    p.alignment = align
    run = p.add_run(str(text))
    run.font.name = "맑은 고딕"
    run.font.size = Pt(size / 2)
    run.font.bold = bold
    if color:
        r, g, b = int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)
        run.font.color.rgb = RGBColor(r, g, b)

def style_cell(cell, text, width, bg=WHITE, bold=False, color=None,
               align=WD_ALIGN_PARAGRAPH.LEFT, size=20):
    shade_cell(cell, bg)
    border_cell(cell)
    set_cell_margins(cell)
    set_col_width(cell, width)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    cell_text(cell, text, bold=bold, color=color, align=align, size=size)

def hdr(cell, text, width):
    style_cell(cell, text, width, bg=BLUE, bold=True, color=WHITE,
               align=WD_ALIGN_PARAGRAPH.CENTER)

def lbl(cell, text, width):
    style_cell(cell, text, width, bg=LT_BLUE, bold=True, color=BLUE,
               align=WD_ALIGN_PARAGRAPH.CENTER)

def val(cell, text, width, zebra=False, center=False):
    bg = GRAY if zebra else WHITE
    align = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    style_cell(cell, text, width, bg=bg, align=align)

def set_table_width(table, w=9360):
    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(w))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)

def set_row_min_height(row, v=700):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    trH = OxmlElement("w:trHeight")
    trH.set(qn("w:val"), str(v))
    trH.set(qn("w:hRule"), "atLeast")
    trPr.append(trH)

# ── 문서 헬퍼 ────────────────────────────────────────────────
def add_title(doc, text, subtitle):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "맑은 고딕"
    run.font.size = Pt(24)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1F, 0x5C, 0x99)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot = OxmlElement("w:bottom")
    bot.set(qn("w:val"), "single")
    bot.set(qn("w:sz"), "12")
    bot.set(qn("w:color"), "1F5C99")
    pBdr.append(bot)
    pPr.append(pBdr)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(4)
    p2.paragraph_format.space_after = Pt(16)
    r2 = p2.add_run(subtitle)
    r2.font.name = "맑은 고딕"
    r2.font.size = Pt(10)
    r2.font.color.rgb = RGBColor(0x66, 0x66, 0x66)

def add_section(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    run.font.name = "맑은 고딕"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x1F, 0x5C, 0x99)

def add_blank(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)

def add_note(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "맑은 고딕"
    run.font.size = Pt(8)
    run.font.italic = True
    run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

# ── 공통 테이블 ───────────────────────────────────────────────
def action_table(doc, items):
    widths = [4200, 1800, 1800, 1560]
    t = doc.add_table(rows=0, cols=4)
    set_table_width(t)
    hr = t.add_row()
    for i, (text, w) in enumerate(zip(["후속조치 항목", "담당자", "기한", "실행여부"], widths)):
        hdr(hr.cells[i], text, w)
    for idx, item in enumerate(items or [{}]):
        r = t.add_row()
        set_row_min_height(r, 560)
        z = idx % 2 == 1
        status = item.get("실행여부", "미착수")
        s = f"{'V' if status=='완료' else ' '} 완료  {'V' if status=='진행' else ' '} 진행  {'V' if status=='미착수' else ' '} 미착수"
        val(r.cells[0], item.get("항목", ""), widths[0], z)
        val(r.cells[1], item.get("담당자", ""), widths[1], z, center=True)
        val(r.cells[2], item.get("기한", ""), widths[2], z, center=True)
        val(r.cells[3], s, widths[3], z, center=True)

def decision_table(doc, items):
    widths = [600, 8760]
    t = doc.add_table(rows=0, cols=2)
    set_table_width(t)
    hr = t.add_row()
    hdr(hr.cells[0], "No.", widths[0])
    hdr(hr.cells[1], "결정사항", widths[1])
    for idx, item in enumerate(items or [""]):
        r = t.add_row()
        set_row_min_height(r, 560)
        z = idx % 2 == 1
        val(r.cells[0], str(idx + 1), widths[0], z, center=True)
        val(r.cells[1], item if isinstance(item, str) else "", widths[1], z)

def discussion_table(doc, items):
    widths = [600, 2760, 6000]
    t = doc.add_table(rows=0, cols=3)
    set_table_width(t)
    hr = t.add_row()
    for i, (text, w) in enumerate(zip(["No.", "안건", "논의 내용"], widths)):
        hdr(hr.cells[i], text, w)
    for idx, item in enumerate(items or [{}]):
        r = t.add_row()
        set_row_min_height(r, 700)
        z = idx % 2 == 1
        val(r.cells[0], str(idx + 1), widths[0], z, center=True)
        val(r.cells[1], item.get("안건", ""), widths[1], z)
        val(r.cells[2], item.get("내용", ""), widths[2], z)

def agenda_table(doc, items):
    t = doc.add_table(rows=1, cols=2)
    set_table_width(t)
    row = t.rows[0]
    lbl(row.cells[0], "주요 안건", 1800)
    c = row.cells[1]
    shade_cell(c, WHITE); border_cell(c); set_cell_margins(c); set_col_width(c, 7560)
    c.paragraphs[0].clear()
    for j, agenda in enumerate(items or ["", "", ""]):
        p = c.paragraphs[0] if j == 0 else c.add_paragraph()
        run = p.add_run(f"{j+1}. {agenda}")
        run.font.name = "맑은 고딕"
        run.font.size = Pt(10)

def two_col_table(doc, rows_data):
    widths = [1800, 2880, 1800, 2880]
    t = doc.add_table(rows=0, cols=4)
    set_table_width(t)
    for rd in rows_data:
        r = t.add_row()
        lbl(r.cells[0], rd[0], widths[0])
        val(r.cells[1], rd[1] if len(rd) > 1 else "", widths[1])
        lbl(r.cells[2], rd[2] if len(rd) > 2 else "", widths[2])
        val(r.cells[3], rd[3] if len(rd) > 3 else "", widths[3])

def one_col_table(doc, rows_data, min_height=False):
    t = doc.add_table(rows=0, cols=2)
    set_table_width(t)
    for label, value in rows_data:
        r = t.add_row()
        if min_height:
            set_row_min_height(r, 700)
        lbl(r.cells[0], label, 1800)
        val(r.cells[1], value, 7560)

def next_meeting_table(doc, data, labels=("다음 회의 일시", "다음 회의 장소", "다음 회의 안건")):
    two_col_table(doc, [(labels[0], data.get("다음회의일시", ""), labels[1], data.get("다음회의장소", ""))])
    t = doc.add_table(rows=1, cols=2)
    set_table_width(t)
    r = t.rows[0]
    lbl(r.cells[0], labels[2], 1800)
    val(r.cells[1], data.get("다음회의안건", ""), 7560)

def misc_table(doc, text=""):
    one_col_table(doc, [("기타 사항", text)], min_height=True)

# ── 회의 유형별 빌더 ─────────────────────────────────────────
def build_general(doc, data, title, subtitle):
    add_title(doc, title, subtitle)
    add_section(doc, "1. 기본 정보")
    two_col_table(doc, [
        ("일시", data.get("일시", ""), "장소", data.get("장소", "")),
        ("참석자", data.get("참석자", ""), "작성자", data.get("작성자", "")),
    ])
    add_blank(doc)
    add_section(doc, "2. 회의 목적 및 안건")
    one_col_table(doc, [("회의 목적", data.get("회의목적", ""))])
    add_blank(doc)
    agenda_table(doc, data.get("주요안건", []))
    add_blank(doc)
    add_section(doc, "3. 논의 내용")
    discussion_table(doc, data.get("논의내용", []))
    add_blank(doc)
    add_section(doc, "4. 결정사항")
    decision_table(doc, data.get("결정사항", []))
    add_blank(doc)
    add_section(doc, "5. 후속조치 (Action Item)")
    action_table(doc, data.get("후속조치", []))
    add_blank(doc)
    add_section(doc, "6. 기타 및 다음 회의")
    misc_table(doc, data.get("기타사항", ""))
    add_blank(doc)
    next_meeting_table(doc, data)

def build_allhands(doc, data):
    add_title(doc, "전체직원회의 회의록", "All Hands Meeting Minutes")
    add_section(doc, "1. 기본 정보")
    two_col_table(doc, [
        ("일시", data.get("일시", ""), "장소", data.get("장소", "")),
        ("총 인원", data.get("총인원", ""), "작성자", data.get("작성자", "")),
    ])
    add_blank(doc)
    add_section(doc, "2. 불참자 현황")
    add_note(doc, "※ 불참자만 기재합니다. 사전 보고 여부를 반드시 확인하세요.")
    widths = [600, 2760, 2400, 2400, 1200]
    t = doc.add_table(rows=0, cols=5)
    set_table_width(t)
    hr = t.add_row()
    for i, (text, w) in enumerate(zip(["No.", "성명", "소속/부서", "불참 사유", "사전 보고"], widths)):
        hdr(hr.cells[i], text, w)
    for idx, ab in enumerate(data.get("불참자") or [{}]):
        r = t.add_row()
        set_row_min_height(r, 560)
        z = idx % 2 == 1
        yn = ab.get("사전보고", "")
        yn_text = f"{'V' if yn == '예' else ' '} 예  {'V' if yn == '아니오' else ' '} 아니오"
        val(r.cells[0], str(idx + 1), widths[0], z, center=True)
        val(r.cells[1], ab.get("성명", ""), widths[1], z)
        val(r.cells[2], ab.get("소속", ""), widths[2], z)
        val(r.cells[3], ab.get("불참사유", ""), widths[3], z)
        val(r.cells[4], yn_text, widths[4], z, center=True)
    add_blank(doc)
    add_section(doc, "3. 회의 목적 및 안건")
    one_col_table(doc, [("회의 목적", data.get("회의목적", ""))])
    add_blank(doc)
    agenda_table(doc, data.get("주요안건", []))
    add_blank(doc)
    add_section(doc, "4. 논의 내용")
    discussion_table(doc, data.get("논의내용", []))
    add_blank(doc)
    add_section(doc, "5. 결정사항")
    decision_table(doc, data.get("결정사항", []))
    add_blank(doc)
    add_section(doc, "6. 후속조치 (Action Item)")
    action_table(doc, data.get("후속조치", []))
    add_blank(doc)
    add_section(doc, "7. 기타 및 다음 회의")
    misc_table(doc, data.get("기타사항", ""))
    add_blank(doc)
    next_meeting_table(doc, data)

def build_oneone(doc, data):
    add_title(doc, "관리자 1:1 회의록", "1-on-1 Meeting Minutes")
    add_section(doc, "1. 기본 정보")
    two_col_table(doc, [
        ("일시", data.get("일시", ""), "장소", data.get("장소", "")),
        ("관리자", data.get("관리자", ""), "구성원", data.get("구성원", "")),
    ])
    one_col_table(doc, [("작성자", data.get("작성자", ""))])
    add_blank(doc)
    add_section(doc, "2. 회의 목적 및 안건")
    one_col_table(doc, [("회의 목적", data.get("회의목적", ""))])
    add_blank(doc)
    agenda_table(doc, data.get("주요안건", []))
    add_blank(doc)
    add_section(doc, "3. 주요 논의")
    widths = [2400, 6960]
    t = doc.add_table(rows=0, cols=2)
    set_table_width(t)
    hr = t.add_row()
    hdr(hr.cells[0], "구분", widths[0])
    hdr(hr.cells[1], "내용", widths[1])
    for idx, (label, key) in enumerate([
        ("업무 현황 공유", "업무현황"),
        ("어려움 / 이슈", "어려움이슈"),
        ("피드백 및 코칭", "피드백코칭"),
        ("경력 개발 / 목표", "경력개발목표"),
    ]):
        r = t.add_row()
        set_row_min_height(r, 700)
        z = idx % 2 == 1
        val(r.cells[0], label, widths[0], z)
        val(r.cells[1], data.get(key, ""), widths[1], z)
    add_blank(doc)
    add_section(doc, "4. 결정사항")
    decision_table(doc, data.get("결정사항", []))
    add_blank(doc)
    add_section(doc, "5. 후속조치 (Action Item)")
    action_table(doc, data.get("후속조치", []))
    add_blank(doc)
    add_section(doc, "6. 기타 및 다음 1:1 일정")
    misc_table(doc, data.get("기타사항", ""))
    add_blank(doc)
    next_meeting_table(doc, data, ("다음 1:1 일시", "다음 1:1 장소", "다음 1:1 안건"))

def build_study(doc, data):
    add_title(doc, "팀장 스터디 회의록", "Team Leaders Study Group Minutes")
    add_section(doc, "1. 기본 정보")
    two_col_table(doc, [
        ("일시", data.get("일시", ""), "장소", data.get("장소", "")),
        ("참석자", data.get("참석자", ""), "작성자", data.get("작성자", "")),
    ])
    add_blank(doc)
    add_section(doc, "2. 스터디 주제 및 목표")
    one_col_table(doc, [
        ("스터디 주제", data.get("스터디주제", "")),
        ("학습 목표", data.get("학습목표", "")),
        ("참고 자료", data.get("참고자료", "")),
    ])
    add_blank(doc)
    add_section(doc, "3. 발표 / 공유 내용")
    widths = [600, 2160, 6600]
    t = doc.add_table(rows=0, cols=3)
    set_table_width(t)
    hr = t.add_row()
    for i, (text, w) in enumerate(zip(["No.", "발표자", "발표 내용 요약"], widths)):
        hdr(hr.cells[i], text, w)
    for idx, item in enumerate(data.get("발표내용") or [{}]):
        r = t.add_row()
        set_row_min_height(r, 700)
        z = idx % 2 == 1
        val(r.cells[0], str(idx + 1), widths[0], z, center=True)
        val(r.cells[1], item.get("발표자", ""), widths[1], z)
        val(r.cells[2], item.get("내용", ""), widths[2], z)
    add_blank(doc)
    add_section(doc, "4. 토론 및 인사이트")
    widths2 = [2400, 6960]
    t2 = doc.add_table(rows=0, cols=2)
    set_table_width(t2)
    hr2 = t2.add_row()
    hdr(hr2.cells[0], "구분", widths2[0])
    hdr(hr2.cells[1], "내용", widths2[1])
    for idx, (label, key) in enumerate([
        ("주요 토론 내용", "주요토론"),
        ("핵심 인사이트", "핵심인사이트"),
        ("팀 적용 방안", "팀적용방안"),
    ]):
        r = t2.add_row()
        set_row_min_height(r, 700)
        z = idx % 2 == 1
        val(r.cells[0], label, widths2[0], z)
        val(r.cells[1], data.get(key, ""), widths2[1], z)
    add_blank(doc)
    add_section(doc, "5. 후속조치 (Action Item)")
    action_table(doc, data.get("후속조치", []))
    add_blank(doc)
    add_section(doc, "6. 다음 스터디 일정")
    two_col_table(doc, [("다음 일시", data.get("다음스터디일시", ""), "장소", data.get("다음스터디장소", ""))])
    one_col_table(doc, [
        ("다음 주제", data.get("다음스터디주제", "")),
        ("발표 담당자", data.get("다음스터디발표자", "")),
    ])
    add_blank(doc)
    misc_table(doc, data.get("기타사항", ""))

def build_doc(data):
    doc = Document()
    section = doc.sections[0]
    section.page_width  = Cm(21)
    section.page_height = Cm(29.7)
    section.top_margin = section.bottom_margin = Cm(1.8)
    section.left_margin = section.right_margin = Cm(2.0)
    meeting_type = data.get("회의유형", "팀회의")
    if "전체" in meeting_type:
        build_allhands(doc, data)
    elif "1:1" in meeting_type or "일대일" in meeting_type:
        build_oneone(doc, data)
    elif "스터디" in meeting_type:
        build_study(doc, data)
    elif "팀장" in meeting_type:
        build_general(doc, data, "팀장회의 회의록", "Team Leaders Meeting Minutes")
    else:
        build_general(doc, data, "팀회의 회의록", "Team Meeting Minutes")
    return doc

# ── Claude 분석 ───────────────────────────────────────────────
PROMPT = """다음은 클로바노트에서 내보낸 회의 녹취 텍스트입니다.
내용을 분석해서 아래 JSON 형식으로만 응답하세요. (설명 없이 JSON만)

텍스트:
{text}

JSON:
{{
  "회의유형": "전체직원회의 또는 팀회의 또는 1:1회의 또는 팀장회의 또는 팀장스터디",
  "일시": "", "장소": "", "참석자": "", "작성자": "", "회의목적": "",
  "주요안건": ["안건1"], "논의내용": [{{"안건": "", "내용": ""}}],
  "결정사항": ["결정1"],
  "후속조치": [{{"항목": "", "담당자": "", "기한": "", "실행여부": "미착수"}}],
  "기타사항": "", "다음회의일시": "", "다음회의장소": "", "다음회의안건": "",
  "총인원": "", "불참자": [{{"성명": "", "소속": "", "불참사유": "", "사전보고": "예 또는 아니오"}}],
  "관리자": "", "구성원": "", "업무현황": "", "어려움이슈": "", "피드백코칭": "", "경력개발목표": "",
  "스터디주제": "", "학습목표": "", "참고자료": "",
  "발표내용": [{{"발표자": "", "내용": ""}}],
  "주요토론": "", "핵심인사이트": "", "팀적용방안": "",
  "다음스터디일시": "", "다음스터디장소": "", "다음스터디주제": "", "다음스터디발표자": ""
}}"""

def analyze(text, api_key):
    client = Anthropic(api_key=api_key)
    resp = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4096,
        messages=[{"role": "user", "content": PROMPT.format(text=text)}]
    )
    raw = resp.content[0].text.strip()
    match = re.search(r'\{.*\}', raw, re.DOTALL)
    if match:
        raw = match.group()
    return json.loads(raw)

# ── Streamlit UI ──────────────────────────────────────────────
st.set_page_config(page_title="회의록 자동 생성기", page_icon="📋", layout="centered")

st.title("📋 회의록 자동 생성기")
st.caption("클로바노트 텍스트 파일을 업로드하면 회의록 Word 파일을 자동으로 만들어드립니다.")
st.divider()

# API 키 (Streamlit secrets 또는 직접 입력)
api_key = None
try:
    api_key = st.secrets["ANTHROPIC_API_KEY"]
except Exception:
    pass

if not api_key:
    api_key = st.text_input("Anthropic API 키 입력", type="password",
                            placeholder="sk-ant-...")
    if not api_key:
        st.info("API 키를 입력하거나 Streamlit Secrets에 등록해주세요.")

st.divider()

uploaded = st.file_uploader("클로바노트 텍스트 파일 업로드 (.txt)", type=["txt"])

if uploaded and api_key:
    text = uploaded.read().decode("utf-8-sig")
    st.text_area("파일 내용 미리보기", text[:500] + ("..." if len(text) > 500 else ""),
                 height=150, disabled=True)

    if st.button("회의록 생성", type="primary", use_container_width=True):
        with st.spinner("Claude가 회의 내용을 분석 중입니다..."):
            try:
                data = analyze(text, api_key)
                meeting_type = data.get("회의유형", "?")
                st.success(f"분석 완료! 감지된 회의 유형: **{meeting_type}**")

                with st.spinner("Word 파일 생성 중..."):
                    doc = build_doc(data)
                    bio = BytesIO()
                    doc.save(bio)
                    bio.seek(0)

                filename = uploaded.name.replace(".txt", "_회의록.docx")
                st.download_button(
                    label="📥 회의록 다운로드",
                    data=bio,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    use_container_width=True,
                )
            except json.JSONDecodeError:
                st.error("분석 결과 파싱에 실패했습니다. 다시 시도해주세요.")
            except Exception as e:
                st.error(f"오류가 발생했습니다: {e}")
