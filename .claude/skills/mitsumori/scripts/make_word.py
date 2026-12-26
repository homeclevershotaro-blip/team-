#!/usr/bin/env python3
"""御見積書を Word（.docx）でも作る。書式は make_estimate.py（令和8年12月の書式）と同じ並び：
1枚目＝会社情報・御見積金額・工事の内訳、2枚目から＝明細、最後のページ＝補足・お見積りの条件。

使い方: python3 make_word.py 案件.json 御見積書_〇〇様.docx
金額の計算は make_estimate.py の compute() をそのまま使う（数量×単価が合わない行があると止まる）。
"""
import json
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from make_estimate import compute  # noqa: E402

FONT = "游ゴシック"
GRAY = "D9D9D9"


def font(run, size=9.5, bold=False):
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(k), FONT)


def para(container, text="", size=9.5, bold=False, align=None, space_after=0):
    p = container.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    if align:
        p.alignment = align
    add_rich(p, text, size, bold)
    return p


def add_rich(p, text, size=9.5, bold=False):
    """**太字** を太字にして書く。"""
    for i, part in enumerate(re.split(r"\*\*", str(text))):
        if part:
            font(p.add_run(part), size, bold or i % 2 == 1)


def shade(cell, color=GRAY):
    tcpr = cell._element.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), color)
    tcpr.append(sh)


def cell_text(cell, text, size=9, bold=False, align=None, small=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    if align:
        p.alignment = align
    add_rich(p, text, size, bold)
    for s in small or []:
        q = cell.add_paragraph()
        q.paragraph_format.space_after = Pt(0)
        font(q.add_run(s), size - 1.5)


def money(n):
    return "" if n is None else f"{n:,}"


def make_table(doc, widths_mm, head):
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for i, h in enumerate(head):
        c = t.rows[0].cells[i]
        cell_text(c, h, 9, True, WD_ALIGN_PARAGRAPH.CENTER)
        shade(c)
    set_widths(t, widths_mm)
    return t


def set_widths(t, widths_mm):
    """列幅を固定する（Word・LibreOfficeとも同じ幅になるよう、表の格子と各セルの両方に入れる）。"""
    tblpr = t._element.tblPr
    lay = tblpr.find(qn("w:tblLayout"))
    if lay is None:
        lay = OxmlElement("w:tblLayout")
        tblpr.append(lay)
    lay.set(qn("w:type"), "fixed")
    grid = t._element.find(qn("w:tblGrid"))
    for i, gc in enumerate(grid.findall(qn("w:gridCol"))):
        if i < len(widths_mm):
            gc.set(qn("w:w"), str(int(widths_mm[i] * 56.7)))
    for row in t.rows:
        for i, w in enumerate(widths_mm):
            if i < len(row.cells):
                row.cells[i].width = Mm(w)


def add_row(t, values, aligns, bold=False, gray=False, widths=None, small=None):
    row = t.add_row()
    for i, v in enumerate(values):
        cell_text(row.cells[i], v, 9, bold, aligns[i], (small or {}).get(i))
        if gray:
            shade(row.cells[i])
    if widths:
        for i, w in enumerate(widths):
            row.cells[i].width = Mm(w)
    return row


def merge_label(row, upto, text, bold):
    """先頭から upto 列をまとめて、右寄せのラベルにする。"""
    a = row.cells[0].merge(row.cells[upto - 1])
    cell_text(a, text, 9, bold, WD_ALIGN_PARAGRAPH.RIGHT)


def heading(doc, text):
    """見出し：左に太い線（PDFの見出しと同じ形）。"""
    p = para(doc, text, 10.5, True, space_after=3)
    p.paragraph_format.space_before = Pt(8)
    ppr = p._element.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    left = OxmlElement("w:left")
    for k, v in (("w:val", "single"), ("w:sz", "36"), ("w:space", "4"), ("w:color", "333333")):
        left.set(qn(k), v)
    bdr.append(left)
    ppr.append(bdr)


def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def no_borders(t):
    tblpr = t._element.tblPr
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        x = OxmlElement(f"w:{e}")
        x.set(qn("w:val"), "nil")
        b.append(x)
    tblpr.append(b)


def build(data, company, r, out):
    L, C, R = WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT
    blank = r["blank"]
    m = (lambda n: "" if blank else money(n))
    doc = Document()
    for s in doc.sections:
        s.page_width, s.page_height = Mm(210), Mm(297)
        s.left_margin = s.right_margin = Mm(15)
        s.top_margin, s.bottom_margin = Mm(14), Mm(16)
        fp = s.footer.paragraphs[0]
        fp.alignment = C
        font(fp.add_run("　".join(company["license_lines"])), 7.5)

    # --- 1枚目：左上に発行日など、右上に会社情報 ---
    top = doc.add_table(rows=1, cols=2)
    no_borders(top)
    set_widths(top, [100, 80])
    lc, rc = top.rows[0].cells
    lc.text = rc.text = ""
    left = [("発行日　", data["date"]), ("工事名称", data.get("project", "")),
            ("工事場所", data.get("place", "")), ("有効期限", data.get("valid", company["default_valid"]))]
    for i, (k, v) in enumerate(left):
        p = lc.paragraphs[0] if i == 0 else lc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        font(p.add_run(f"{k}　{v}"), 9)
    right = [(company["name"], True), (f'{company["rep_title"]}　{company["rep_name"]}', False)]
    right += [(x, False) for x in company["header_lines"]]
    for i, (x, b) in enumerate(right):
        p = rc.paragraphs[0] if i == 0 else rc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        p.alignment = R
        font(p.add_run(x), 10 if b else 8.5, b)

    h = para(doc, data.get("title", "御 見 積 書"), 20, True, C, 6)
    h.paragraph_format.space_before = Pt(10)
    p = para(doc, "", space_after=4)
    run = p.add_run(f'{data["customer"]}　{data.get("honorific", "様")}')
    font(run, 14, True)
    run.font.underline = True
    para(doc, data.get("intro", company["default_intro"]), 9.5, space_after=6)

    amt = doc.add_table(rows=1, cols=3)
    amt.style = "Table Grid"
    set_widths(amt, [55, 70, 55])
    a0, a1, a2 = amt.rows[0].cells
    cell_text(a0, "御見積金額（税込）", 11, True, C)
    shade(a0)
    cell_text(a1, f'¥{m(r["total"])}', 18, True, C)
    cell_text(a2, f'税抜 {m(r["net"])} 円', 9, False, R, [f'消費税 {m(r["tax"])} 円'])
    pn = data.get("price_note", [])
    for x in ([pn] if isinstance(pn, str) else pn):
        para(doc, f"※{x}", 8.5)

    heading(doc, "工事の内訳")
    w1 = [12, 128, 40]
    t = make_table(doc, w1, ["No.", "工事", "金額（税抜）"])
    for i, s in enumerate(r["sections"], 1):
        add_row(t, [str(i), s.get("summary") or s["name"], money(s["subtotal"])], [C, L, R], widths=w1)
    tots = []
    if r["discount"]:
        tots += [("小計（税抜）", r["subtotal"], False), ("出精値引き", -r["discount"], False)]
    tots += [("合計（税抜）", r["net"], True), (f'消費税（{r["rate"]}％）', r["tax"], False),
             ("御見積金額（税込）", r["total"], True)]
    for label, v, b in tots:
        row = add_row(t, ["", "", m(v)], [L, L, R], bold=b, widths=w1)
        merge_label(row, 2, label, b)

    if data.get("pending"):
        heading(doc, "金額が確定していない工事（上の金額には含まれておりません）")
        w = [90, 90]
        t = make_table(doc, w, ["工事", "内容"])
        for x in data["pending"]:
            add_row(t, [x["name"], x["content"]], [L, L], widths=w)
    if data.get("notes"):
        heading(doc, "ご確認いただきたいこと")
        for x in data["notes"]:
            para(doc, f"・{x}", 9)

    # --- 2枚目から：明細 ---
    page_break(doc)
    heading(doc, "明細（金額は税抜）")
    w2 = [96, 18, 14, 24, 28]
    t = make_table(doc, w2, ["工事内容・仕様", "数量", "単位", "単価", "金額"])
    for i, s in enumerate(r["sections"], 1):
        row = add_row(t, ["", "", "", "", money(s["subtotal"])], [L, C, C, R, R], bold=True, gray=True, widths=w2)
        merged = row.cells[0].merge(row.cells[3])
        cell_text(merged, f'{i}　{s["name"]}', 9, True, L)
        for it in s["items"]:
            name = it["name"] + (f'（{it["note"]}）' if it.get("note") else "")
            small = {0: [it["detail"]]} if it.get("detail") else None
            q = it.get("qty")
            add_row(t, ["　" + name, "" if q is None else f"{q:g}" if isinstance(q, float) else str(q),
                        it.get("unit") or "", money(it["unit_price"]), money(it["amount"])],
                    [L, C, C, R, R], widths=w2, small=small)
    ends = [("小計（税抜）" if r["discount"] else "合計（税抜）", r["subtotal"], True)]
    if r["discount"]:
        ends += [("出精値引き", -r["discount"], False), ("合計（税抜）", r["net"], True)]
    for label, v, b in ends:
        row = add_row(t, ["", "", "", "", m(v)], [L, C, C, R, R], bold=b, widths=w2)
        merge_label(row, 4, label, b)

    # --- 最後のページ：補足・条件 ---
    if data.get("extras"):
        page_break(doc)
    for x in data.get("extras", []):
        heading(doc, x["title"])
        if x.get("text"):
            para(doc, x["text"], 9, space_after=3)
        if x.get("table"):
            tb = x["table"]
            n = len(tb["head"])
            w = [55, 85, 40] if n == 3 else [180 / n] * n
            tt = make_table(doc, w, tb["head"])
            for rowv in tb["rows"]:
                add_row(tt, [money(v) if isinstance(v, (int, float)) else v for v in rowv],
                        [R if isinstance(v, (int, float)) else L for v in rowv], widths=w)
            if tb.get("total_label"):
                row = add_row(tt, [""] * (n - 1) + [money(sum(rv[-1] for rv in tb["rows"]))],
                              [L] * (n - 1) + [R], bold=True, widths=w)
                merge_label(row, n - 1, tb["total_label"], True)
        for b in x.get("bullets", []):
            para(doc, f"・{b}", 9)
    cond = [f"{k}：{data[f]}" for k, f in (("工期", "period"), ("お支払い条件", "payment")) if data.get(f)]
    if data.get("conditions"):
        cond.append(data["conditions"])
    if cond:
        heading(doc, "お見積りの条件")
        for c in cond:
            para(doc, f"・{c}", 9)

    doc.core_properties.title = data.get("file_title") or "御見積書_" + re.sub(r"\s", "", data["customer"]) + "様"
    doc.save(out)


def main():
    if len(sys.argv) < 3:
        sys.exit("使い方: python3 make_word.py 案件.json 出力.docx")
    data = json.load(open(sys.argv[1], encoding="utf-8"))
    company = json.load(open(os.path.join(HERE, "..", "assets", "company.json"), encoding="utf-8"))
    r = compute(data, company)
    build(data, company, r, sys.argv[2])
    print(f"Word: {sys.argv[2]}")
    if not r["blank"]:
        print(f'税抜 {r["net"]:,} ／ 消費税 {r["tax"]:,} ／ 税込 {r["total"]:,} 円')


if __name__ == "__main__":
    main()
