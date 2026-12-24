#!/usr/bin/env python3
"""株式会社ホームクレバー 御見積書の生成（1枚目＝工事の内訳、2枚目から＝明細 の書式）

使い方: python3 make_estimate.py 入力.json 出力.pdf
  → 出力.pdf のほかに、同じ名前の .html（EdgeでPDFにする用）と .xlsx も作る。
PDFは Edge / Chrome の印刷機能で作る。WindowsのPCなら、入っている游ゴシックがそのまま使われる。
游ゴシックが無い環境では「出力_確認用.pdf」という名前にして、お客様用と間違えないようにする。
入力JSONの書式は assets/sample_mihon.json を参照。標準ライブラリだけで動く（Excelだけ openpyxl が要る）。
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal
from html import escape
from pathlib import Path

HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / "assets"


# ---------- 計算 ----------

def yen_round(v):
    """円未満は四捨五入（25.05×6,250＝156,562.5 → 156,563）"""
    return int(Decimal(v).quantize(Decimal(1), ROUND_HALF_UP))


def compute(data, company):
    """金額をすべて計算する。数量×単価と金額が合わない行があれば止める。"""
    blank = bool(data.get("blank"))
    sections, subtotal = [], 0
    for s in data["sections"]:
        items = []
        for it in s["items"]:
            qty, price, amt = it.get("qty"), it.get("unit_price"), it.get("amount")
            if blank:
                items.append({**it, "unit_price": None, "amount": None})
                continue
            if price is not None and qty not in (None, ""):
                calc = yen_round(Decimal(str(qty)) * Decimal(str(price)))
                if amt is not None and amt != calc:
                    sys.exit(f'金額が合いません: {it["name"]}  数量{qty}×単価{price:,}＝{calc:,} ／ 金額{amt:,}')
                amt = calc
            if amt is None:
                sys.exit(f'金額がありません: {it["name"]}（amount か qty と unit_price を入れる）')
            if price is None and qty not in (None, "", 0):      # 割り切れるときだけ単価を出す
                p = Decimal(amt) / Decimal(str(qty))
                price = int(p) if p == int(p) else None
            items.append({**it, "unit_price": price, "amount": amt})
        sub = None if blank else sum(i["amount"] for i in items)
        sections.append({**s, "items": items, "subtotal": sub})
        subtotal += sub or 0
    discount = 0 if blank else int(data.get("discount", 0))          # 出精値引き（税抜・正の数で書く）
    net = subtotal - discount
    rate = company["tax_rate_percent"]
    tax = int((Decimal(net) * rate / 100).quantize(Decimal(1), ROUND_DOWN))   # 端数切り捨て
    return {"sections": sections, "subtotal": subtotal, "discount": discount, "net": net,
            "tax": tax, "total": net + tax, "rate": rate, "blank": blank}


# ---------- HTML ----------

def t(s):
    """文字の出力。**太字** だけ使える。改行はそのまま改行。"""
    s = escape(str(s if s is not None else ""))
    return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", s).replace("\n", "<br>")


def money(n):
    return "" if n is None else (f"－{-n:,}" if n < 0 else f"{n:,}")


def table(cls, widths, head, rows):
    cols = "".join(f'<col style="width:{w}pt">' for w in widths)
    ths = "".join(f"<th>{t(h)}</th>" for h in head)
    return (f'<table class="{cls}"><colgroup>{cols}</colgroup><thead><tr>{ths}</tr></thead>'
            f'<tbody>{"".join(rows)}</tbody></table>')


def bullets(xs):
    return "<ul>" + "".join(f"<li>{t(x)}</li>" for x in xs) + "</ul>"


CSS = """
@font-face{font-family:YG;font-weight:400;src:local("YuGothic-Regular"),local("Yu Gothic Regular")}
@font-face{font-family:YG;font-weight:700;src:local("YuGothic-Bold"),local("Yu Gothic Bold")}
@page{size:210mm 297mm;margin:0}
*{box-sizing:border-box;margin:0;padding:0}
html{-webkit-print-color-adjust:exact;print-color-adjust:exact}
body{font-family:YG,"Yu Gothic",YuGothic,FB,IPAGothic,sans-serif;font-size:10.5pt;line-height:calc(15.4pt*var(--k,1));color:#000;line-break:strict;overflow-wrap:anywhere}
.pg{position:relative;width:210mm;height:296.9mm;overflow:hidden;background:#fff;break-after:page}
.pg:last-child{break-after:auto}
.in{position:absolute;left:39.7pt;top:29pt;width:515.6pt;height:776pt}
.ft{position:absolute;left:39.7pt;width:515.6pt;top:807.5pt;border-top:.75pt solid #999;padding-top:3pt;font-size:9pt;line-height:13.5pt;display:flex;justify-content:space-between}
.top{display:flex;justify-content:space-between;border-bottom:1.5pt solid #000;padding-bottom:4pt;font-size:9.5pt;line-height:13.5pt}
.top .l{max-width:270pt}.top .l div{padding-left:47.5pt;text-indent:-47.5pt}
.top .r{text-align:right;white-space:nowrap}.top .r b{font-size:11pt}
h1{font-size:18pt;line-height:27pt;text-align:center;margin:11pt 0 6pt;white-space:pre}
.to{display:inline-block;min-width:138.5pt;font-size:15pt;line-height:23pt;font-weight:700;border-bottom:.75pt solid #000;padding-bottom:3pt;white-space:pre}
.intro{font-size:11pt;line-height:17pt;margin:5pt 0 6pt}
.amt{display:flex;align-items:center;border:1.5pt solid #000;padding:8pt 12pt 8pt;min-height:57pt}
.amt .k{font-size:12pt;font-weight:700;width:125pt}.amt .v{font-size:20pt;line-height:28pt;font-weight:700;min-width:104pt;margin-right:17pt;white-space:nowrap}
.amt .s{font-size:10pt;line-height:15.5pt}
.pn{font-size:9.5pt;line-height:14.25pt;margin-top:3pt}
h2{font-size:12pt;line-height:18pt;border-left:3pt solid #000;padding-left:5.6pt;margin:11pt 0 3.7pt}
.in>:first-child,.in>.x:first-child>h2{margin-top:0}
table{border-collapse:collapse;table-layout:fixed;width:515.6pt}
th,td{border:.75pt solid #000;padding:1.5pt 5.3pt;text-align:left;vertical-align:middle;font-weight:400;height:calc(19.2pt*var(--k,1))}
th{background:#e8e8e8;font-weight:700;text-align:center;padding:1.5pt 2pt}
.c{text-align:center;padding-left:2pt;padding-right:2pt}.n{text-align:right;white-space:nowrap}
tr.b td{font-weight:700}tr.sec td{background:#f0f0f0;font-weight:700}
.dt td.i{padding-left:11.6pt}
small{font-size:9.5pt}small.d{display:block}
ul{list-style:none}li{position:relative;padding-left:14.2pt;margin-bottom:1.4pt}
li::before{content:"";position:absolute;left:2.5pt;top:6.4pt;width:3.6pt;height:3.6pt;border-radius:50%;background:#000}
.box{border:.75pt solid #000;padding:4pt 9pt;margin-top:8pt}
.x p{margin-bottom:3.7pt}.x ul{margin-top:2pt}
#src{display:none}
#bar{font:14px/1.7 sans-serif;padding:12px 18px;background:#fff7d6;border-bottom:2px solid #e0b400}
#bar.ng{background:#ffe1e1;border-color:#c00}
@media screen{body{background:#888}.pg{margin:12px auto}}
@media print{#bar{display:none}}
"""

# ページ分け: #src の中身を順にA4の紙へ流し込む。表は行ごとに分け、続きのページにも見出しを付ける。
JS = """
(async()=>{
const bar=document.getElementById('bar');let ok=true;
for(const f of document.fonts){if(!f.family.includes('YG'))continue;try{await f.load()}catch(e){ok=false}}
await document.fonts.ready;
const out=document.getElementById('out'),src=document.getElementById('src'),D=document.body.dataset;let cur;
const page=()=>{const p=document.createElement('section');p.className='pg';p.innerHTML='<div class="in"></div>';out.append(p);cur=p.firstChild};
const H=()=>cur.getBoundingClientRect().height;
const used=()=>{const l=cur.lastElementChild;return l?l.getBoundingClientRect().bottom-cur.getBoundingClientRect().top:0};
const over=()=>used()>H()+.5;
const put=(...e)=>{const n=e.map(x=>x.cloneNode(true));cur.append(...n);
  if(over()&&cur.children.length>n.length){n.forEach(x=>x.remove());page();cur.append(...n)}};
const split=(h,tb,cont)=>{ // h:見出し tb:表 cont:続きの見出し
  const rows=[...tb.tBodies[0].rows];let body;
  const start=x=>{const a=[];if(x){a.push(x.cloneNode(true))}const k=tb.cloneNode(true);k.tBodies[0].replaceChildren();a.push(k);cur.append(...a);body=k.tBodies[0];return a};
  const next=()=>{page();let x=h&&h.cloneNode(true);if(x)x.textContent=cont;start(x)};
  // まとまり: 工事ごと（見出し行＋明細）。見出し行がない表は1行ずつ。最後の合計行は前の行と離さない
  const g=[];for(const r of rows){if(r.classList.contains('sec')||!g.length||!g[g.length-1][0].classList.contains('sec')&&!r.classList.contains('keep'))g.push([r]);else g[g.length-1].push(r)}
  const first=start(h);
  const tryAdd=rs=>{const n=rs.map(r=>r.cloneNode(true));body.append(...n);if(over()){n.forEach(x=>x.remove());return false}return true};
  g.forEach((rs,i)=>{
    if(tryAdd(rs))return;
    const fill=used()/H();
    if(!body.rows.length){ if(cur.children.length>first.length){first.forEach(x=>x.remove());next();if(tryAdd(rs))return} }
    else if(fill>.7){next();if(tryAdd(rs))return}
    // 1つの工事が1ページに入りきらない（または空きが大きい）ときは行で分ける。工事名だけがページの下に残らないようにする
    let k=0;while(k<rs.length){let u=k===0&&rs.length>1?2:1;if(rs[k+u]&&rs[k+u].classList.contains('keep'))u++;
      const part=rs.slice(k,k+u);
      if(!tryAdd(part)){if(!body.rows.length){body.append(...part.map(r=>r.cloneNode(true)))}else{next();if(!tryAdd(part))body.append(...part.map(r=>r.cloneNode(true)))}}
      k+=u}
  })};
// 少しだけはみ出してページが増えるときは、行の高さを最大6%まで詰めて収める
const layout=k=>{out.style.setProperty('--k',k);out.replaceChildren();page();
for(const e of [...src.children]){
  if(e.dataset.newpage!==undefined&&cur.children.length)page();
  if(e.classList.contains('split'))split(e.querySelector('h2'),e.querySelector('table'),e.dataset.cont);
  else put(...(e.classList.contains('grp')?e.children:[e]));
}return out.children.length};
const n0=layout(1);let best=1,min=n0;
for(const k of [.98,.96,.94]){const n=layout(k);if(n<min){min=n;best=k}}
layout(best);src.remove();
const ps=[...out.children];
ps.forEach((p,i)=>{const f=document.createElement('div');f.className='ft';const a=document.createElement('span'),b=document.createElement('span');
  a.textContent=i?D.ft2:D.ft1;b.textContent=(i+1)+'／'+ps.length;f.append(a,b);p.append(f)});
document.body.dataset.ready='1';
if(ok)bar.textContent='游ゴシックで表示しています。Ctrl＋P →「PDFとして保存」で保存してください。（この帯はPDFに出ません）';
else{bar.className='ng';bar.textContent='このパソコンでは游ゴシックを確認できませんでした。このままPDFにすると、別のフォントになるおそれがあります。'}
})();
"""


def render(data, company, r, fallback_font=None):
    blank = r["blank"]
    cust = f'{data["customer"]}　{data.get("honorific", "様")}'
    project = data.get("project", "")
    out = []

    # --- 1枚目 ---
    left = [("発行日", data["date"]), ("工事名称", project), ("工事場所", data.get("place", "")),
            ("有効期限", data.get("valid", company["default_valid"]))]
    pad = {"発行日": "発行日　"}
    right = [f'<b>{t(company["name"])}</b>', f'{t(company["rep_title"])}　{t(company["rep_name"])}']
    right += [t(x) for x in company["header_lines"]]
    out.append('<div class="top"><div class="l">'
               + "".join(f"<div>{pad.get(k, k)}　{t(v)}</div>" for k, v in left)
               + '</div><div class="r">' + "".join(f"<div>{x}</div>" for x in right) + "</div></div>")
    out.append(f'<h1>{t(data.get("title", "御 見 積 書"))}</h1>')
    out.append(f'<div><span class="to">{t(cust)}</span></div>')
    out.append(f'<p class="intro">{t(data.get("intro", company["default_intro"]))}</p>')
    y = (lambda n: "" if blank else f"{n:,}")
    out.append(f'<div class="amt"><span class="k">御見積金額（税込）</span><span class="v">¥{y(r["total"])}</span>'
               f'<span class="s">税抜 {y(r["net"])}{"　　　　　　　" if blank else ""}円<br>'
               f'消費税 {y(r["tax"])}{"　　　　　　" if blank else ""}円</span></div>')
    pn = data.get("price_note", [])
    for x in ([pn] if isinstance(pn, str) else pn):
        out.append(f'<p class="pn">※{t(x)}</p>')

    rows = [f'<tr><td class="c">{i}</td><td>{t(s.get("summary") or s["name"])}</td><td class="n">{money(s["subtotal"])}</td></tr>'
            for i, s in enumerate(r["sections"], 1)]

    def tot(label, v, bold):
        return f'<tr class="keep{" b" if bold else ""}"><td class="n" colspan="2">{label}</td><td class="n">{v}</td></tr>'
    m = (lambda n: "" if blank else money(n))
    if r["discount"]:
        rows += [tot("小計（税抜）", m(r["subtotal"]), False), tot("出精値引き", m(-r["discount"]), False)]
    rows += [tot("合計（税抜）", m(r["net"]), True), tot(f'消費税（{r["rate"]}％）', m(r["tax"]), False),
             tot("御見積金額（税込）", m(r["total"]), True)]
    out.append('<div class="split" data-cont="工事の内訳（つづき）"><h2>工事の内訳</h2>'
               + table("st", [28.4, 401.7, 85.5], ["No.", "工事", "金額（税抜）"], rows) + "</div>")

    if data.get("pending"):
        rows = [f'<tr><td>{t(p["name"])}</td><td>{t(p["content"])}</td></tr>' for p in data["pending"]]
        out.append('<div class="grp"><h2>金額が確定していない工事（上の金額には含まれておりません）</h2>'
                   + table("st", [267.8, 247.8], ["工事", "内容"], rows) + "</div>")
    if data.get("notes"):
        out.append(f'<div class="box"><b>ご確認いただきたいこと</b>{bullets(data["notes"])}</div>')

    # --- 明細 ---
    rows = []
    for i, s in enumerate(r["sections"], 1):
        rows.append(f'<tr class="sec"><td colspan="4">{i}　{t(s["name"])}</td><td class="n">{money(s["subtotal"])}</td></tr>')
        for it in s["items"]:
            name = t(it["name"])
            if it.get("note"):
                name += f'<small>（{t(it["note"])}）</small>'
            if it.get("detail"):
                name += f'<small class="d">{t(it["detail"])}</small>'
            q = it.get("qty")
            rows.append(f'<tr><td class="i">{name}</td><td class="c">{t(q)}</td><td class="c">{t(it.get("unit"))}</td>'
                        f'<td class="n">{money(it["unit_price"])}</td><td class="n">{money(it["amount"])}</td></tr>')
    label = "小計（税抜）" if r["discount"] else "合計（税抜）"
    rows.append(f'<tr class="keep b"><td class="n" colspan="4">{label}</td><td class="n">{m(r["subtotal"])}</td></tr>')
    if r["discount"]:
        rows.append(f'<tr class="keep"><td class="n" colspan="4">出精値引き</td><td class="n">{m(-r["discount"])}</td></tr>')
        rows.append(f'<tr class="keep b"><td class="n" colspan="4">合計（税抜）</td><td class="n">{m(r["net"])}</td></tr>')
    out.append('<div class="split" data-newpage data-cont="明細（つづき・金額は税抜）"><h2>明細（金額は税抜）</h2>'
               + table("dt", [307.5, 42.8, 31.5, 62.2, 71.6], ["工事内容・仕様", "数量", "単位", "単価", "金額"], rows) + "</div>")

    # --- 最後のページ（補足・行わない工事・条件） ---
    tail = []
    for x in data.get("extras", []):
        h = f'<div class="x"><h2>{t(x["title"])}</h2>'
        if x.get("text"):
            h += f'<p>{t(x["text"])}</p>'
        if x.get("table"):
            tb = x["table"]
            n = len(tb["head"])
            w = tb.get("widths") or ([179.3, 251.2, 85.1] if n == 3 else [515.6 / n] * n)
            num = (lambda v: isinstance(v, (int, float)))
            rs = ["<tr>" + "".join(f'<td class="n">{money(v)}</td>' if num(v) else f"<td>{t(v)}</td>" for v in row) + "</tr>"
                  for row in tb["rows"]]
            if tb.get("total_label"):
                s = sum(row[-1] for row in tb["rows"])
                rs.append(f'<tr class="b"><td class="n" colspan="{n - 1}">{t(tb["total_label"])}</td><td class="n">{money(s)}</td></tr>')
            h += table("st", w, tb["head"], rs)
        if x.get("bullets"):
            h += bullets(x["bullets"])
        tail.append(h + "</div>")
    cond = [f"{k}：{data[f]}" for k, f in (("工期", "period"), ("お支払い条件", "payment")) if data.get(f)]
    if data.get("conditions"):
        cond.append(data["conditions"])
    if len(cond) == 1:
        tail.append(f'<div class="box"><b>お見積りの条件</b>　{t(cond[0])}</div>')
    elif cond:
        tail.append(f'<div class="box"><b>お見積りの条件</b>{bullets(cond)}</div>')
    if tail and data.get("extras"):
        tail[0] = tail[0].replace("<div ", "<div data-newpage ", 1)
    out += tail

    name = re.sub(r"\s", "", data["customer"])
    label = data.get("footer") or (f'{name}{data.get("honorific", "様")}{"邸" if data.get("honorific", "様") == "様" else ""}' if name else "")
    ft2 = f'{label}　御見積書（{re.sub("（.）$", "", data["date"])}）'
    css = CSS.replace("FB,", "FB," if fallback_font else "")
    if fallback_font:
        css = f'@font-face{{font-family:FB;src:url("{fallback_font}")}}' + css
    return (f'<!DOCTYPE html>\n<html lang="ja"><head><meta charset="utf-8"><title>{t(data.get("file_title") or "御見積書_" + name + "様")}</title>'
            f'<style>{css}</style></head><body data-ft1="{t("　".join(company["license_lines"]))}" data-ft2="{t(ft2)}">'
            f'<div id="bar">準備中です…</div><div id="out"></div><div id="src">{"".join(out)}</div><script>{JS}</script></body></html>')


# ---------- PDF（Edge / Chrome の印刷機能） ----------

def find_browser():
    c = []
    for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles"), os.environ.get("LOCALAPPDATA")):
        if base:
            c += [Path(base) / "Microsoft/Edge/Application/msedge.exe", Path(base) / "Google/Chrome/Application/chrome.exe"]
    c += [Path("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"),
          Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"), Path("/opt/pw-browsers/chromium")]
    for p in c:
        if p.exists():
            return str(p)
    return next((w for w in map(shutil.which, ("msedge", "google-chrome", "chromium", "chromium-browser")) if w), None)


def to_pdf(html, pdf):
    """HTMLをPDFにする。成功したら True。"""
    br = find_browser()
    if not br:
        return False
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as d:
        src, tmp = Path(d) / "m.html", Path(d) / "m.pdf"
        src.write_text(html, encoding="utf-8")
        cmd = [br, "--headless=new", "--disable-gpu", "--no-first-run", f"--user-data-dir={Path(d) / 'prof'}",
               "--no-pdf-header-footer", "--virtual-time-budget=15000", f"--print-to-pdf={tmp}", src.as_uri()]
        if hasattr(os, "geteuid") and os.geteuid() == 0:
            cmd.insert(1, "--no-sandbox")
        try:
            subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=90)
        except (OSError, subprocess.TimeoutExpired):
            pass
        for _ in range(20):
            if tmp.exists() and tmp.stat().st_size and tmp.read_bytes().rstrip().endswith(b"%%EOF"):
                shutil.copyfile(tmp, pdf)
                return True
            time.sleep(0.5)
    return False


def main():
    if len(sys.argv) != 3:
        sys.exit("usage: make_estimate.py input.json output.pdf")
    sys.stdout.reconfigure(errors="replace")      # Windowsの画面で出せない文字があっても止めない
    data = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    company = json.loads((ASSETS / "company.json").read_text(encoding="utf-8"))
    pdf = Path(sys.argv[2]).resolve()
    r = compute(data, company)

    html = pdf.with_suffix(".html")
    html.write_text(render(data, company, r), encoding="utf-8")
    print(f"HTML : {html}")

    fb = ASSETS / "ipag.ttf"
    check = pdf.with_name(pdf.stem + "_確認用.pdf")
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d) / "o.pdf"
        if to_pdf(render(data, company, r, fb.as_uri() if fb.exists() else None), tmp):
            raw = tmp.read_bytes()
            yu = b"YuGothic-Regular" in raw and b"YuGothic-Bold" in raw
            dst = pdf if yu else check
            shutil.copyfile(tmp, dst)
            print(f"PDF  : {dst}  全{len(re.findall(rb'/Type */Page[^s]', raw))}ページ")
            print("PDFのフォント: 游ゴシック" if yu else
                  "PDFのフォント: 游ゴシックではありません（確認用）。お客様用は、HTMLをWindowsのEdgeで開いて Ctrl+P でPDFにする")
        else:
            print("PDFは作れませんでした（Edge/Chromeが見つからない等）。HTMLをEdgeで開いて Ctrl+P でPDFにする")

    try:
        from excel import build_xlsx
        xlsx = pdf.with_suffix(".xlsx")
        build_xlsx(data, company, r, xlsx)
        print(f"Excel: {xlsx}")
    except ImportError:
        print("Excelは作れませんでした（pip install openpyxl が必要）")
    if not r["blank"]:
        print(f'税抜 {r["net"]:,} ／ 消費税 {r["tax"]:,} ／ 税込 {r["total"]:,} 円')


if __name__ == "__main__":
    main()
