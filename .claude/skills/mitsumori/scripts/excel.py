"""御見積書のExcel版（PDFと同じ並び）。「御見積書」と「明細」の2シート。
明細の数量・単価を直すと、1枚目の内訳・消費税・合計まで自動で変わる。"""
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "游ゴシック"
GRAY = PatternFill("solid", fgColor="E8E8E8")
LIGHT = PatternFill("solid", fgColor="F0F0F0")
THIN, MED = Side(style="thin"), Side(style="medium")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
YEN = '#,##0;"－"#,##0;0'
YEN_BLANK = '#,##0;"－"#,##0;""'


def plain(s):
    return str(s or "").replace("**", "")


def units(s):
    """全角＝2、半角＝1 で数えた長さ"""
    return sum(2 if ord(c) > 0x7f else 1 for c in s)


def put(ws, r, c1, c2, value, size=10.5, bold=False, align="left", fill=None, fmt=None, border=True, indent=0, width=None):
    """c1〜c2列を結合して書く。width（半角の文字数）を渡すと折り返しの行数に合わせて行の高さを決める。"""
    if c2 > c1:
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    for c in range(c1, c2 + 1):
        x = ws.cell(r, c)
        if border:
            x.border = BOX
        if fill:
            x.fill = fill
    x = ws.cell(r, c1)
    x.value = value
    if isinstance(value, str) and not fmt:
        x.data_type = "s"           # 「=」で始まる文字も数式にしない
    x.font = Font(name=FONT, size=size, bold=bold)
    x.alignment = Alignment(horizontal=align, vertical="center", wrap_text=align == "left", indent=indent)
    if fmt:
        x.number_format = fmt
    if width:
        n = sum(max(1, -(-units(l) // width)) for l in str(value).split("\n"))
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 5 + 16 * n * size / 10.5)
    return x


def setup(ws, widths, title_rows=None):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.sheet_view.showGridLines = False
    m = ws.page_margins
    m.left = m.right = 0.55
    m.top, m.bottom, m.header, m.footer = 0.45, 0.7, 0.3, 0.35
    if title_rows:
        ws.print_title_rows = title_rows


def build_xlsx(data, company, r, out):
    blank = r["blank"]
    fmt = YEN_BLANK if blank else YEN
    wb = Workbook()
    ws, wd = wb.active, wb.create_sheet("明細")
    ws.title = "御見積書"
    setup(ws, [6, 38, 24, 12, 16])
    setup(wd, [62, 9, 7, 13, 15], "2:2")

    # --- 明細シート ---
    put(wd, 1, 1, 5, "明細（金額は税抜）", 12, True, border=False)
    for c, h in enumerate(["工事内容・仕様", "数量", "単位", "単価", "金額"], 1):
        put(wd, 2, c, c, h, bold=True, align="center", fill=GRAY)
    n, sec_ref = 2, []
    for i, s in enumerate(r["sections"], 1):
        n += 1
        head = n
        put(wd, n, 1, 4, f'{i}　{plain(s["name"])}', bold=True, fill=LIGHT, width=88)
        for it in s["items"]:
            n += 1
            name = plain(it["name"]) + (f'（{plain(it["note"])}）' if it.get("note") else "")
            if it.get("detail"):
                name += "\n" + plain(it["detail"])
            put(wd, n, 1, 1, name, indent=1, width=56)
            put(wd, n, 2, 2, it.get("qty"), align="center")
            put(wd, n, 3, 3, plain(it.get("unit")), align="center")
            put(wd, n, 4, 4, it["unit_price"], align="right", fmt=fmt)
            if blank:
                v = f'=IF(OR(B{n}="",D{n}=""),0,ROUND(B{n}*D{n},0))'
            else:
                v = it["amount"] if it["unit_price"] is None or it.get("qty") in (None, "") else f"=ROUND(B{n}*D{n},0)"
            put(wd, n, 5, 5, v, align="right", fmt=fmt)
        put(wd, head, 5, 5, f"=SUM(E{head + 1}:E{n})" if n > head else 0, bold=True, align="right", fill=LIGHT, fmt=fmt)
        sec_ref.append(f"明細!E{head}")
    n += 1
    put(wd, n, 1, 4, "合計（税抜）" if not r["discount"] else "小計（税抜）", bold=True, align="right")
    put(wd, n, 5, 5, "=" + "+".join(x.split("!")[1] for x in sec_ref), bold=True, align="right", fmt=fmt)

    # --- 1枚目 ---
    left = [("発行日", data["date"]), ("工事名称", data.get("project", "")), ("工事場所", data.get("place", "")),
            ("有効期限", data.get("valid", company["default_valid"]))]
    right = [company["name"], f'{company["rep_title"]}　{company["rep_name"]}'] + company["header_lines"]
    for i in range(max(len(left), len(right))):
        if i < len(left):
            k, v = left[i]
            put(ws, i + 1, 1, 2, f'{k}{"　" if k == "発行日" else ""}　{v}', 9.5, border=False, width=50)
        if i < len(right):
            put(ws, i + 1, 3, 5, right[i], 11 if i == 0 else 9.5, i == 0, "right", border=False)
    n = max(len(left), len(right))
    for c in range(1, 6):
        ws.cell(n, c).border = Border(bottom=MED)
    n += 1
    put(ws, n, 1, 5, data.get("title", "御 見 積 書"), 18, True, "center", border=False)
    ws.row_dimensions[n].height = 42
    n += 1
    put(ws, n, 1, 2, f'{data["customer"]}　{data.get("honorific", "様")}', 15, True, border=False)
    ws.row_dimensions[n].height = 26
    for c in (1, 2):
        ws.cell(n, c).border = Border(bottom=THIN)
    n += 1
    put(ws, n, 1, 5, plain(data.get("intro", company["default_intro"])), 11, border=False, width=88)
    n += 1
    amt = n
    put(ws, n, 1, 2, "御見積金額（税込）", 12, True, border=False, indent=1)
    ws.row_dimensions[n].height = 48
    pn = data.get("price_note", [])
    for x in ([pn] if isinstance(pn, str) else pn):
        n += 1
        put(ws, n, 1, 5, "※" + plain(x), 9.5, border=False, width=96)
    n += 2
    put(ws, n, 1, 5, "工事の内訳", 12, True, border=False)
    n += 1
    put(ws, n, 1, 1, "No.", bold=True, align="center", fill=GRAY)
    put(ws, n, 2, 4, "工事", bold=True, align="center", fill=GRAY)
    put(ws, n, 5, 5, "金額（税抜）", bold=True, align="center", fill=GRAY)
    first = n + 1
    for i, s in enumerate(r["sections"], 1):
        n += 1
        put(ws, n, 1, 1, i, align="center")
        put(ws, n, 2, 4, plain(s.get("summary") or s["name"]), width=68)
        put(ws, n, 5, 5, "=" + sec_ref[i - 1], align="right", fmt=fmt)
    last = n

    def tot(label, f, bold):
        nonlocal n
        n += 1
        put(ws, n, 1, 4, label, bold=bold, align="right")
        put(ws, n, 5, 5, f, bold=bold, align="right", fmt=fmt)
        return n
    if r["discount"]:
        a = tot("小計（税抜）", f"=SUM(E{first}:E{last})", False)
        b = tot("出精値引き", -r["discount"], False)
        net = tot("合計（税抜）", f"=E{a}+E{b}", True)
    else:
        net = tot("合計（税抜）", f"=SUM(E{first}:E{last})", True)
    tax = tot(f'消費税（{r["rate"]}％）', f'=ROUNDDOWN(E{net}*{r["rate"]}/100,0)', False)
    total = tot("御見積金額（税込）", f"=E{net}+E{tax}", True)

    x = put(ws, amt, 3, 3, f"=E{total}", 20, True, fmt='"¥"#,##0;"¥－"#,##0;"¥"' if blank else '"¥"#,##0', border=False)
    x.alignment = Alignment(horizontal="left", vertical="center")
    x = put(ws, amt, 4, 5, f'="税抜 "&TEXT(E{net},"#,##0")&"円"&CHAR(10)&"消費税 "&TEXT(E{tax},"#,##0")&"円"', 10, fmt="General", border=False)
    for c in range(1, 6):
        ws.cell(amt, c).border = Border(top=MED, bottom=MED, left=MED if c == 1 else None, right=MED if c == 5 else None)

    def heading(s):
        nonlocal n
        n += 2
        put(ws, n, 1, 5, s, 12, True, border=False)

    def lines(xs, mark="・"):
        nonlocal n
        for s in xs:
            n += 1
            put(ws, n, 1, 5, mark + plain(s), border=False, width=88)
    if data.get("pending"):
        heading("金額が確定していない工事（上の金額には含まれておりません）")
        n += 1
        put(ws, n, 1, 2, "工事", bold=True, align="center", fill=GRAY)
        put(ws, n, 3, 5, "内容", bold=True, align="center", fill=GRAY)
        for p in data["pending"]:
            n += 1
            put(ws, n, 1, 2, plain(p["name"]), width=42)
            put(ws, n, 3, 5, plain(p["content"]), width=48)
    if data.get("notes"):
        heading("ご確認いただきたいこと")
        lines(data["notes"])
    for e in data.get("extras", []):
        heading(plain(e["title"]))
        if e.get("text"):
            lines([e["text"]], "")
        if e.get("table"):
            tb = e["table"]
            k = len(tb["head"])
            span = {2: [(1, 3), (4, 5)], 3: [(1, 2), (3, 4), (5, 5)]}.get(k)
            if span:
                n += 1
                for (a, b), h in zip(span, tb["head"]):
                    put(ws, n, a, b, h, bold=True, align="center", fill=GRAY)
                top = n + 1
                for row in tb["rows"]:
                    n += 1
                    for (a, b), v in zip(span, row):
                        num = isinstance(v, (int, float))
                        w = sum([6, 38, 24, 12, 16][a - 1:b]) - 4
                        put(ws, n, a, b, v if num else plain(v), align="right" if num else "left", fmt=YEN if num else None, width=None if num else w)
                if tb.get("total_label"):
                    n += 1
                    put(ws, n, 1, span[-1][0] - 1, tb["total_label"], bold=True, align="right")
                    put(ws, n, span[-1][0], 5, f"=SUM({get_column_letter(span[-1][0])}{top}:{get_column_letter(span[-1][0])}{n - 1})", bold=True, align="right", fmt=YEN)
            else:
                lines([" ／ ".join(str(v) for v in row) for row in [tb["head"]] + tb["rows"]])
        if e.get("bullets"):
            lines(e["bullets"])
    cond = [f"{k}：{data[f]}" for k, f in (("工期", "period"), ("お支払い条件", "payment")) if data.get(f)]
    if data.get("conditions"):
        cond.append(data["conditions"])
    if cond:
        heading("お見積りの条件")
        lines(cond)
    ws.oddFooter.left.text = "　".join(company["license_lines"])
    ws.oddFooter.right.text = "&P／&N"
    wd.oddFooter.right.text = "&P／&N"
    ws.oddFooter.left.size = 8
    wb.save(out)
