#!/usr/bin/env python3
"""주간 검토 data.json 한 개로 Word(.docx)와 HTML을 함께 만든다.

사용: python3 weekly-review/tools/build.py weekly-review/제01호
서식: 범양이엔씨 디자인 시스템(흰 바탕, 오렌지 틴트 표, 검정 글자, 모서리 없음).
"""
import html
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

ORANGE = "F5821F"
O300, O200, O100 = "FCBC86", "FED5B2", "FFEBD9"
G200, G400 = "D7D9DA", "A7A9AC"
INK = RGBColor(0x23, 0x1F, 0x20)
FONT = "맑은 고딕"
ZONES = ["수직구", "본선터널", "정거장터널", "공통"]
TITLE = "공기단축, 원가절감 사례 주간 검토"


# ---------------------------------------------------------------- docx
def shade(cell, color):
    pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    pr.append(shd)


def borders(table):
    pr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for side, sz, color in (("top", "8", G400), ("bottom", "4", G400),
                            ("insideH", "4", G200), ("insideV", "4", G200),
                            ("left", "0", "FFFFFF"), ("right", "0", "FFFFFF")):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "single" if sz != "0" else "nil")
        e.set(qn("w:sz"), sz)
        e.set(qn("w:color"), color)
        b.append(e)
    pr.append(b)
    m = OxmlElement("w:tblCellMar")
    for side, w in (("top", "60"), ("bottom", "60"), ("left", "100"), ("right", "100")):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:w"), w)
        e.set(qn("w:type"), "dxa")
        m.append(e)
    pr.append(m)


def run(par, text, size=9.5, bold=False, color=INK):
    r = par.add_run(text)
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    r.font.name = FONT
    r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    return r


def put(cell, text, bold=False, size=9.5, align=None, fill=None):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.25
    if align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(p, text, size=size, bold=bold)
    if fill:
        shade(cell, fill)


def table(doc, widths):
    t = doc.add_table(rows=0, cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    borders(t)
    for col, w in zip(t.columns, widths):
        col.width = Mm(w)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(lay)
    tw = t._tbl.tblPr.find(qn("w:tblW"))
    if tw is None:
        tw = OxmlElement("w:tblW")
        t._tbl.tblPr.append(tw)
    tw.set(qn("w:type"), "dxa")
    tw.set(qn("w:w"), str(int(sum(widths) * 56.7)))
    t._widths = widths
    return t


def add_row(t, cells, fills=None, bold=None, align=None, size=9.5, keep=True):
    row = t.add_row()
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))
    for i, text in enumerate(cells):
        c = row.cells[i]
        c.width = Mm(t._widths[i])
        put(c, text, bold=bool(bold and bold[i]), size=size,
            align=(align[i] if align else None), fill=(fills[i] if fills else None))
        if keep:
            c.paragraphs[0].paragraph_format.keep_with_next = True
    return row


def para(doc, text="", size=9.5, bold=False, color=INK, before=0, after=4, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.keep_with_next = keep
    if text:
        run(p, text, size=size, bold=bold, color=color)
    return p


def heading(doc, text):
    p = para(doc, text, size=14, bold=True, color=RGBColor(0xF5, 0x82, 0x1F), before=14, after=6, keep=True)
    return p


def rule(par, color=ORANGE):
    ppr = par._p.get_or_add_pPr()
    b = OxmlElement("w:pBdr")
    e = OxmlElement("w:bottom")
    e.set(qn("w:val"), "single")
    e.set(qn("w:sz"), "6")
    e.set(qn("w:space"), "4")
    e.set(qn("w:color"), color)
    b.append(e)
    ppr.append(b)


def page_field(par):
    for kind, text in (("begin", None), (None, "PAGE"), ("end", None)):
        r = par.add_run()
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0xF5, 0x82, 0x1F)
        if kind:
            f = OxmlElement("w:fldChar")
            f.set(qn("w:fldCharType"), kind)
            r._r.append(f)
        else:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = text
            r._r.append(it)


def build_docx(d, out):
    doc = Document()
    s = doc.sections[0]
    s.orientation = WD_ORIENT.PORTRAIT
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.left_margin = s.right_margin = Mm(17)
    s.top_margin, s.bottom_margin = Mm(20), Mm(17)
    W = 176
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.font.size = Pt(9.5)

    hp = s.header.paragraphs[0]
    run(hp, "Best Solution & Best Partner: ", size=8, color=RGBColor(0x63, 0x64, 0x66))
    run(hp, "PUMYANG E&C", size=8, bold=True, color=RGBColor(0x63, 0x64, 0x66))
    rule(hp)
    fp = s.footer.paragraphs[0]
    page_field(fp)
    run(fp, f"   {TITLE} 제{d['issue']:02d}호   |   (주)범양이엔씨 인프라사업부", size=8, color=RGBColor(0x63, 0x64, 0x66))

    para(doc, f"제{d['issue']:02d}호  |  {d['week']}", size=9, color=RGBColor(0x63, 0x64, 0x66), after=2)
    para(doc, TITLE, size=22, bold=True, color=RGBColor(0xF5, 0x82, 0x1F), after=2)
    p = para(doc, d["site"], size=12, bold=True, after=8)
    rule(p)

    t = table(doc, [26, 62, 26, 62])
    add_row(t, ["검토 구간", d["scope"], "작성일", d["date"]], fills=[O200, None, O200, None], bold=[1, 0, 1, 0], align=["c", None, "c", None])
    add_row(t, ["작성", "(주)범양이엔씨 인프라사업부", "검토 건수", f"{len(d['cases'])}건"], fills=[O200, None, O200, None], bold=[1, 0, 1, 0], align=["c", None, "c", None])

    if d.get("sites"):
        para(doc, "검토 대상 현장", size=11, bold=True, before=10, after=4, keep=True)
        t = table(doc, [40, 62, 74])
        add_row(t, ["현장", "검토 대상", "비고"], fills=[G200] * 3, bold=[1] * 3, align=["c"] * 3)
        for x in d["sites"]:
            add_row(t, [x["name"], x["scope"], x["note"]], fills=[O200, None, None], bold=[1, 0, 0], align=["c", None, None])

    heading(doc, "1. 이번 주 요약")
    t = table(doc, [W])
    row = t.add_row()
    c = row.cells[0]
    c.width = Mm(W)
    shade(c, O100)
    first = True
    for line in d["summary"]:
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.left_indent = Mm(3)
        p.paragraph_format.first_line_indent = Mm(-3)
        run(p, "• " + line)

    heading(doc, "2. 검토 우선순위")
    t = table(doc, [11, 44, 19, 13, 13, 13, 63])
    add_row(t, ["순위", "과제(사례 번호)", "구간", "공기\n효과", "원가\n효과", "착수\n용이", "다음 조치"],
            fills=[G200] * 7, bold=[1] * 7, align=["c"] * 7, size=9)
    for r in d["priority"]:
        top = r["rank"] <= 2
        lv = lambda v: O300 if v == "상" else None
        add_row(t, [str(r["rank"]), f"{r['title']}\n({r['ids']})", r["zone"], r["schedule"], r["cost"], r["ease"], r["action"]],
                fills=[O300 if top else O200, O100 if top else None, None, lv(r["schedule"]), lv(r["cost"]), lv(r["ease"]), None],
                bold=[1, top, 0, 0, 0, 0, 0], align=["c", None, "c", "c", "c", "c", None], size=9)
    para(doc, "순위와 상, 중, 하는 현장 실측 자료 없이 매긴 잠정 등급입니다. 진한 음영은 상위 2개 과제와 '상' 등급입니다.",
         size=8, color=RGBColor(0x63, 0x64, 0x66), before=3)

    heading(doc, "3. 구간별 사례")
    for z in ZONES:
        cs = [c for c in d["cases"] if c["zone"] == z]
        if not cs:
            continue
        para(doc, f"{z} ({len(cs)}건)", size=11, bold=True, before=8, after=4, keep=True)
        for c in cs:
            t = table(doc, [26, 150])
            row = add_row(t, [c["id"], c["title"]], fills=[O300, O300], bold=[1, 1], align=["c", None], size=10)
            for k, v, fill in (("출처", "\n".join([c["source"]] + [r[0] for r in c.get("refs", [])]), None), ("내용", c["what"], None),
                               ("효과", c["effect"], O100), ("적용 검토", c["apply"], None),
                               ("확인 수준", c["level"], None)):
                add_row(t, [k, v], fills=[O200, fill], bold=[1, k == "효과" and 0], align=["c", None])
            for cell in t.rows[-1].cells:
                cell.paragraphs[0].paragraph_format.keep_with_next = False
            para(doc, after=5)

    heading(doc, "4. 현장 확인 필요 사항")
    t = table(doc, [30, 146])
    add_row(t, ["구분", "확인 항목"], fills=[G200, G200], bold=[1, 1], align=["c", "c"])
    for a, b in d["checks"]:
        add_row(t, [a, b], fills=[O200, None], bold=[1, 0], align=["c", None])

    heading(doc, "5. 다음 호 검토 예정")
    for n in d["next"]:
        p = para(doc, "• " + n, after=2)
        p.paragraph_format.left_indent = Mm(3)
        p.paragraph_format.first_line_indent = Mm(-3)

    heading(doc, "6. 검토 방법과 한계")
    para(doc, d["method"])
    para(doc, "출처 링크", bold=True, before=6, after=2)
    for c in d["cases"]:
        for label, url in c.get("refs", []):
            para(doc, f"{c['id']}  {label}  {url}", size=8, after=1)
        if c["url"]:
            para(doc, f"{c['id']}  {c['source']}  {c['url']}", size=8, after=1)
    doc.save(out)


# ---------------------------------------------------------------- html
CSS = """
:root{--o5:#f5821f;--o3:#fcbc86;--o2:#fed5b2;--o1:#ffebd9;--ink:#231f20;--g7:#636466;--g4:#a7a9ac;--g2:#d7d9da}
*{box-sizing:border-box}
body{margin:0;background:#fff;color:var(--ink);font-family:"KoPubDotum","Noto Sans KR","Malgun Gothic",sans-serif;font-size:15px;line-height:1.65;font-weight:400;-webkit-text-size-adjust:100%}
.page{max-width:1040px;margin:0 auto;padding:28px 28px 56px}
.run{font-family:"Barlow","Arial Narrow",sans-serif;font-size:13px;color:var(--g7);padding-bottom:8px;border-bottom:1px solid var(--o5)}
.run b{font-weight:700}
.meta{margin:28px 0 4px;color:var(--g7);font-size:13px}
h1{margin:0;font-size:38px;line-height:1.2;font-weight:500;color:var(--o5);text-wrap:balance}
.site{margin:8px 0 20px;font-size:18px;font-weight:700}
h2{margin:44px 0 14px;font-size:26px;line-height:1.2;font-weight:500;color:var(--o5)}
h3{margin:28px 0 10px;font-size:17px;font-weight:700}
.wrap{overflow-x:auto}
table{width:100%;border-collapse:collapse;border-top:1px solid var(--g4);border-bottom:1px solid var(--g4);font-size:14px}
th,td{padding:8px 12px;border-bottom:1px solid var(--g2);text-align:left;vertical-align:middle}
thead th{background:var(--g2);font-weight:700;text-align:center;white-space:nowrap}
tbody th{background:var(--o2);font-weight:700;text-align:center;white-space:nowrap;width:104px}
.info+h3{margin-top:22px}
.info td{width:36%}
.sum{margin:0;padding:16px 20px 16px 36px;background:var(--o1)}
.sum li{margin:4px 0}
.c{text-align:center;white-space:nowrap}
.hi{background:var(--o3);font-weight:700}
.top th{background:var(--o3)}.top td:nth-child(2){background:var(--o1);font-weight:700}
.ids{display:block;color:var(--g7);font-size:12.5px;font-weight:400}
td:has(.ids){min-width:150px}td:has(.ids)~td:last-child{min-width:240px}
.note{margin:8px 0 0;color:var(--g7);font-size:13px}
nav{display:flex;flex-wrap:wrap;gap:6px;margin:0 0 6px}
nav a{padding:5px 12px;border:1px solid var(--g4);color:var(--ink);text-decoration:none;font-size:13.5px}
nav a:hover{background:var(--o1)}
.case{margin:0 0 18px;break-inside:avoid}
.case caption{background:var(--o3);padding:8px 12px;text-align:left;font-weight:700;font-size:15.5px;border-top:1px solid var(--g4)}
.case caption span{display:inline-block;min-width:56px;font-family:"Barlow",sans-serif}
.case .eff td{background:var(--o1)}
a{color:#00509a}
ul.plain{margin:0;padding-left:20px}
footer{margin-top:48px;padding-top:10px;border-top:1px solid var(--o5);color:var(--g7);font-size:13px;display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap}
@media(max-width:640px){.page{padding:18px 14px 40px}h1{font-size:28px}h2{font-size:22px}tbody th{width:76px;white-space:normal}th,td{padding:7px 8px}.info,.info tbody,.info tr{display:block}.info th,.info td{display:block;width:auto;text-align:left}}
@media print{@page{size:A4;margin:15mm}body{font-size:11px}.page{max-width:none;padding:0}nav{display:none}h2{margin-top:22px;break-after:avoid}table{font-size:10.5px}}
"""


def e(s):
    return html.escape(str(s))


def build_html(d, out):
    n = f"{d['issue']:02d}"
    h = []
    a = h.append
    a(f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{TITLE}</title>
<meta name="claude:search" content="철도 터널 현장의 수직구, 본선터널, 정거장터널에 대한 공기단축과 원가절감 사례를 매주 정리하는 검토 보고서입니다. 이번 주 요약, 검토 우선순위 표, 구간별 사례 표, 현장 확인 사항을 차례로 읽습니다. 흰 바탕에 오렌지 제목과 표로 된 인쇄물형 페이지입니다. 주간 기술 검토, VE 사례집.">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;700&family=Barlow:wght@400;700&display=swap">
<style>{CSS}</style></head><body><div class="page">
<div class="run">Best Solution &amp; Best Partner: <b>PUMYANG E&amp;C</b></div>
<p class="meta">제{n}호 | {e(d['week'])}</p>
<h1>{TITLE}</h1>
<p class="site">{e(d['site'])}</p>
<div class="wrap"><table class="info"><tbody>
<tr><th>검토 구간</th><td>{e(d['scope'])}</td><th>작성일</th><td>{e(d['date'])}</td></tr>
<tr><th>작성</th><td>(주)범양이엔씨 인프라사업부</td><th>검토 건수</th><td>{len(d['cases'])}건</td></tr>
</tbody></table></div>""")
    if d.get("sites"):
        a('<h3>검토 대상 현장</h3><div class="wrap"><table><thead><tr><th>현장</th><th>검토 대상</th><th>비고</th></tr></thead><tbody>')
        for x in d["sites"]:
            a(f'<tr><th>{e(x["name"])}</th><td>{e(x["scope"])}</td><td>{e(x["note"])}</td></tr>')
        a("</tbody></table></div>")
    a("""<h2>1. 이번 주 요약</h2><ul class="sum">""")
    for s in d["summary"]:
        a(f"<li>{e(s)}</li>")
    a("""</ul><h2>2. 검토 우선순위</h2><div class="wrap"><table><thead><tr>
<th>순위</th><th>과제</th><th>구간</th><th>공기 효과</th><th>원가 효과</th><th>착수 용이</th><th>다음 조치</th></tr></thead><tbody>""")
    for r in d["priority"]:
        lv = lambda v: f'<td class="c{" hi" if v == "상" else ""}">{e(v)}</td>'
        a(f'<tr class="{"top" if r["rank"] <= 2 else ""}"><th>{r["rank"]}</th><td>{e(r["title"])}<span class="ids">{e(r["ids"])}</span></td>'
          f'<td class="c">{e(r["zone"])}</td>{lv(r["schedule"])}{lv(r["cost"])}{lv(r["ease"])}<td>{e(r["action"])}</td></tr>')
    a("""</tbody></table></div><p class="note">순위와 상, 중, 하는 현장 실측 자료 없이 매긴 잠정 등급입니다. 진한 음영은 상위 2개 과제와 '상' 등급입니다.</p>
<h2>3. 구간별 사례</h2><nav>""")
    for i, z in enumerate(ZONES):
        k = sum(1 for c in d["cases"] if c["zone"] == z)
        if k:
            a(f'<a href="#zone-{i}">{z} {k}건</a>')
    a("</nav>")
    for i, z in enumerate(ZONES):
        cs = [c for c in d["cases"] if c["zone"] == z]
        if not cs:
            continue
        a(f'<h3 id="zone-{i}">{z} ({len(cs)}건)</h3>')
        for c in cs:
            src = f'<a href="{e(c["url"])}">{e(c["source"])}</a>' if c["url"] else e(c["source"])
            for label, url in c.get("refs", []):
                src += f'<br><a href="{e(url)}">{e(label)}</a>'
            a(f'<table class="case"><caption><span>{e(c["id"])}</span>{e(c["title"])}</caption><tbody>'
              f'<tr><th>출처</th><td>{src}</td></tr><tr><th>내용</th><td>{e(c["what"])}</td></tr>'
              f'<tr class="eff"><th>효과</th><td>{e(c["effect"])}</td></tr><tr><th>적용 검토</th><td>{e(c["apply"])}</td></tr>'
              f'<tr><th>확인 수준</th><td>{e(c["level"])}</td></tr></tbody></table>')
    a('<h2>4. 현장 확인 필요 사항</h2><div class="wrap"><table><thead><tr><th>구분</th><th>확인 항목</th></tr></thead><tbody>')
    for x, y in d["checks"]:
        a(f"<tr><th>{e(x)}</th><td>{e(y)}</td></tr>")
    a('</tbody></table></div><h2>5. 다음 호 검토 예정</h2><ul class="plain">')
    for x in d["next"]:
        a(f"<li>{e(x)}</li>")
    a(f'</ul><h2>6. 검토 방법과 한계</h2><p>{e(d["method"])}</p>'
      f'<footer><span>{TITLE} 제{n}호</span><span>(주)범양이엔씨 인프라사업부</span></footer></div></body></html>')
    Path(out).write_text("\n".join(h), encoding="utf-8")


if __name__ == "__main__":
    folder = Path(sys.argv[1])
    data = json.loads((folder / "data.json").read_text(encoding="utf-8"))
    name = f"공기단축_원가절감_주간검토_제{data['issue']:02d}호"
    build_docx(data, folder / f"{name}.docx")
    build_html(data, folder / f"{name}.html")
    print("ok", name)
