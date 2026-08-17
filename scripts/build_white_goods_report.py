from __future__ import annotations

import csv
import json
import math
import os
import statistics
import urllib.parse
import urllib.request
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


ROOT = Path(__file__).resolve().parents[1]
REPORT_DIR = ROOT / "docs" / "04_行业研究"
DATA_DIR = ROOT / "data" / "白色家电"
ASSET_DIR = REPORT_DIR / "白色家电报告_assets"
REPORT_DIR.mkdir(parents=True, exist_ok=True)
DATA_DIR.mkdir(parents=True, exist_ok=True)
ASSET_DIR.mkdir(parents=True, exist_ok=True)

REPORT_DATE = "2026-08-07"
REPORT_PATH = REPORT_DIR / f"白色家电行业发展与股价盈利周期研究_{REPORT_DATE}.docx"
DATA_PATH = DATA_DIR / f"白色家电龙头历史数据_{REPORT_DATE}.csv"

COMPANIES = {
    "美的集团": {"code": "000333", "secid": "0.000333", "secucode": "000333.SZ", "color": "#246BCE"},
    "格力电器": {"code": "000651", "secid": "0.000651", "secucode": "000651.SZ", "color": "#DB6B2D"},
    "海尔智家": {"code": "600690", "secid": "1.600690", "secucode": "600690.SH", "color": "#1B9278"},
}

NAVY = "16324F"
BLUE = "2E74B5"
MID_BLUE = "5B8FC4"
LIGHT_BLUE = "EAF2F8"
PALE_BLUE = "F4F8FB"
GRAY = "5F6B76"
LIGHT_GRAY = "F2F4F7"
MID_GRAY = "D8DEE6"
DARK = "20262E"
GREEN = "1B7F5F"
RED = "A33A3A"
GOLD = "A6761D"
WHITE = "FFFFFF"

FONT_REG = r"C:\Windows\Fonts\msyh.ttc"
FONT_BOLD = r"C:\Windows\Fonts\msyhbd.ttc"


def fetch_json(url: str) -> dict:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))


def fetch_prices(secid: str) -> list[dict]:
    fields2 = "f51,f52,f53,f54,f55,f56,f57,f58,f59,f60,f61"
    url = (
        "https://push2his.eastmoney.com/api/qt/stock/kline/get?"
        + urllib.parse.urlencode(
            {
                "secid": secid,
                "klt": 103,
                "fqt": 2,
                "beg": "19900101",
                "end": "20260807",
                "fields1": "f1,f2,f3,f4,f5,f6",
                "fields2": fields2,
            }
        )
    )
    payload = fetch_json(url)
    rows = []
    for line in payload["data"]["klines"]:
        p = line.split(",")
        rows.append(
            {
                "date": datetime.strptime(p[0], "%Y-%m-%d").date(),
                "open": float(p[1]),
                "close": float(p[2]),
                "high": float(p[3]),
                "low": float(p[4]),
            }
        )
    return rows


def fetch_financials(secucode: str) -> dict[int, dict]:
    filt = f'(SECUCODE="{secucode}")'
    url = (
        "https://datacenter-web.eastmoney.com/api/data/v1/get?"
        + urllib.parse.urlencode(
            {
                "reportName": "RPT_F10_FINANCE_MAINFINADATA",
                "columns": "ALL",
                "filter": filt,
                "pageNumber": 1,
                "pageSize": 100,
                "sortTypes": -1,
                "sortColumns": "REPORT_DATE",
            }
        )
    )
    payload = fetch_json(url)
    out = {}
    for row in payload["result"]["data"]:
        if row.get("REPORT_TYPE") != "年报":
            continue
        year = int(row["REPORT_YEAR"])
        if year not in out:
            out[year] = {
                "revenue": row.get("TOTALOPERATEREVE"),
                "net_profit": row.get("PARENTNETPROFIT"),
                "gross_margin": row.get("XSMLL"),
                "net_margin": row.get("XSJLL"),
                "roe": row.get("ROEJQ"),
                "ocf_ratio": row.get("JYXJLYYSR"),
                "revenue_yoy": row.get("TOTALOPERATEREVETZ"),
                "profit_yoy": row.get("PARENTNETPROFITTZ"),
            }
    return out


def load_data():
    all_prices = {}
    all_fin = {}
    for name, meta in COMPANIES.items():
        all_prices[name] = fetch_prices(meta["secid"])
        all_fin[name] = fetch_financials(meta["secucode"])
    return all_prices, all_fin


def year_end_prices(rows: list[dict]) -> dict[int, float]:
    result = {}
    for r in rows:
        result[r["date"].year] = r["close"]
    return result


def annual_returns(rows: list[dict], start_year=2013, end_year=2025) -> dict[int, float | None]:
    yp = year_end_prices(rows)
    out = {}
    years = sorted(yp)
    for year in range(start_year, end_year + 1):
        prev = yp.get(year - 1)
        curr = yp.get(year)
        if prev and curr:
            out[year] = curr / prev - 1
        elif year == min(years) and curr:
            first = next(r["close"] for r in rows if r["date"].year == year)
            out[year] = curr / first - 1
        else:
            out[year] = None
    return out


def max_drawdown(rows: list[dict], start_date="2013-09-01") -> tuple[float, str, str]:
    start = datetime.strptime(start_date, "%Y-%m-%d").date()
    peak = -1.0
    peak_date = None
    worst = 0.0
    trough_date = None
    worst_peak_date = None
    for r in rows:
        if r["date"] < start:
            continue
        x = r["close"]
        if x > peak:
            peak = x
            peak_date = r["date"]
        dd = x / peak - 1
        if dd < worst:
            worst = dd
            trough_date = r["date"]
            worst_peak_date = peak_date
    return worst, str(worst_peak_date), str(trough_date)


def cagr(start, end, years):
    if not start or not end or start <= 0 or years <= 0:
        return None
    return (end / start) ** (1 / years) - 1


def write_data_csv(all_prices, all_fin):
    with DATA_PATH.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["公司", "年份", "年末后复权收盘价", "营业收入(亿元)", "归母净利润(亿元)", "毛利率(%)", "净利率(%)", "ROE(%)"])
        for name in COMPANIES:
            yp = year_end_prices(all_prices[name])
            years = sorted(set(yp) | set(all_fin[name]))
            for y in years:
                fin = all_fin[name].get(y, {})
                w.writerow(
                    [
                        name,
                        y,
                        round(yp[y], 4) if y in yp else "",
                        round(fin.get("revenue", 0) / 1e8, 2) if fin.get("revenue") else "",
                        round(fin.get("net_profit", 0) / 1e8, 2) if fin.get("net_profit") else "",
                        round(fin.get("gross_margin"), 2) if fin.get("gross_margin") is not None else "",
                        round(fin.get("net_margin"), 2) if fin.get("net_margin") is not None else "",
                        round(fin.get("roe"), 2) if fin.get("roe") is not None else "",
                    ]
                )


def font(size, bold=False):
    path = FONT_BOLD if bold else FONT_REG
    return ImageFont.truetype(path, size=size)


def draw_title(draw, title, subtitle=None, width=1600):
    draw.text((90, 45), title, fill="#16324F", font=font(42, True))
    if subtitle:
        draw.text((92, 103), subtitle, fill="#6B7580", font=font(23))
    draw.line((90, 145, width - 90, 145), fill="#D8DEE6", width=2)


def save_price_chart(all_prices):
    W, H = 1600, 920
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    draw_title(d, "图1  龙头股价长期走势：盈利复利之上叠加估值大周期", "后复权月末收盘价，2013年9月=100；截至2026-08-07")
    left, top, right, bottom = 130, 190, 1530, 785
    start = datetime(2013, 9, 1).date()
    end = datetime(2026, 8, 7).date()
    series = {}
    maxv = 0
    for name, rows in all_prices.items():
        vals = [r for r in rows if r["date"] >= start]
        base = vals[0]["close"]
        pts = [(r["date"], r["close"] / base * 100) for r in vals]
        series[name] = pts
        maxv = max(maxv, max(v for _, v in pts))
    maxv = math.ceil(maxv / 100) * 100
    for i in range(6):
        v = maxv * i / 5
        y = bottom - (bottom - top) * i / 5
        d.line((left, y, right, y), fill="#E8ECF1", width=1)
        d.text((35, y - 15), f"{v:.0f}", fill="#6B7580", font=font(20))
    for year in [2014, 2016, 2018, 2020, 2022, 2024, 2026]:
        dt = datetime(year, 1, 1).date()
        x = left + (dt - start).days / (end - start).days * (right - left)
        d.line((x, top, x, bottom), fill="#F1F3F5", width=1)
        d.text((x - 26, bottom + 18), str(year), fill="#6B7580", font=font(19))
    for name, pts in series.items():
        xy = []
        for dt, v in pts:
            x = left + (dt - start).days / (end - start).days * (right - left)
            y = bottom - v / maxv * (bottom - top)
            xy.append((x, y))
        d.line(xy, fill=COMPANIES[name]["color"], width=5)
    x = 980
    for name in COMPANIES:
        d.line((x, 855, x + 48, 855), fill=COMPANIES[name]["color"], width=6)
        d.text((x + 60, 839), name, fill="#303841", font=font(21, True))
        x += 190
    path = ASSET_DIR / "price_index.png"
    img.save(path)
    return path


def save_profit_chart(all_fin):
    years = list(range(2013, 2026))
    W, H = 1600, 900
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    draw_title(d, "图2  归母净利润：龙头长期上行，但增长路径明显分化", "单位：亿元；年度数据，2013—2025")
    left, top, right, bottom = 140, 190, 1520, 770
    maxv = max((all_fin[n].get(y, {}).get("net_profit") or 0) / 1e8 for n in COMPANIES for y in years)
    maxv = math.ceil(maxv / 100) * 100
    for i in range(6):
        v = maxv * i / 5
        ypix = bottom - (bottom - top) * i / 5
        d.line((left, ypix, right, ypix), fill="#E8ECF1", width=1)
        d.text((45, ypix - 14), f"{v:.0f}", fill="#6B7580", font=font(20))
    for idx, year in enumerate(years):
        x = left + idx / (len(years) - 1) * (right - left)
        if year % 2 == 1:
            d.text((x - 25, bottom + 18), str(year), fill="#6B7580", font=font(18))
    for name in COMPANIES:
        pts = []
        for idx, year in enumerate(years):
            val = all_fin[name].get(year, {}).get("net_profit")
            if val is None:
                continue
            v = val / 1e8
            x = left + idx / (len(years) - 1) * (right - left)
            ypix = bottom - v / maxv * (bottom - top)
            pts.append((x, ypix))
        d.line(pts, fill=COMPANIES[name]["color"], width=5)
        for p in pts:
            d.ellipse((p[0] - 4, p[1] - 4, p[0] + 4, p[1] + 4), fill=COMPANIES[name]["color"])
    x = 965
    for name in COMPANIES:
        d.line((x, 845, x + 48, 845), fill=COMPANIES[name]["color"], width=6)
        d.text((x + 60, 829), name, fill="#303841", font=font(21, True))
        x += 190
    path = ASSET_DIR / "profit_trend.png"
    img.save(path)
    return path


def save_return_heatmap(all_prices):
    years = list(range(2014, 2026))
    W, H = 1600, 630
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    draw_title(d, "图3  年度股价回报热力图：行情往往成段出现，而非平滑复利", "后复权口径；红色为负收益、蓝绿色为正收益")
    left, top = 260, 205
    cw, ch = 100, 105
    for i, year in enumerate(years):
        d.text((left + i * cw + 20, top - 40), str(year), fill="#59636E", font=font(18, True))
    for r, name in enumerate(COMPANIES):
        d.text((55, top + r * ch + 32), name, fill="#26313B", font=font(24, True))
        rets = annual_returns(all_prices[name])
        for i, year in enumerate(years):
            val = rets.get(year)
            if val is None:
                fill = "#E5E7EA"
                txt = "—"
            elif val >= 0:
                intensity = min(1, val / 0.8)
                fill = blend("#E7F3F0", "#1B9278", intensity)
                txt = f"{val*100:.0f}%"
            else:
                intensity = min(1, abs(val) / 0.5)
                fill = blend("#F7EAEA", "#B64A4A", intensity)
                txt = f"{val*100:.0f}%"
            x, y = left + i * cw, top + r * ch
            d.rounded_rectangle((x + 4, y + 4, x + cw - 5, y + ch - 5), radius=8, fill=fill)
            color = "white" if val is not None and abs(val) > 0.35 else "#24313A"
            tw = d.textbbox((0, 0), txt, font=font(19, True))[2]
            d.text((x + (cw - tw) / 2, y + 37), txt, fill=color, font=font(19, True))
    d.text((55, 550), "注：单年结果不构成规律；更重要的是识别盈利趋势与估值方向是否同向。", fill="#6B7580", font=font(19))
    path = ASSET_DIR / "return_heatmap.png"
    img.save(path)
    return path


def blend(c1, c2, t):
    a = tuple(int(c1[i : i + 2], 16) for i in (1, 3, 5))
    b = tuple(int(c2[i : i + 2], 16) for i in (1, 3, 5))
    c = tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))
    return "#%02x%02x%02x" % c


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths_dxa):
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    tbl_pr = table._tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths_dxa)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")
    grid = table._tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for w in widths_dxa:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(w))
        grid.append(col)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths_dxa[i]))
            tc_w.set(qn("w:type"), "dxa")
            set_cell_margins(cell)


def set_run_font(run, size=10.5, bold=None, color=DARK, name="Microsoft YaHei"):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:ascii"), name)
    run._element.get_or_add_rPr().rFonts.set(qn("w:hAnsi"), name)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    if bold is not None:
        run.bold = bold


def set_paragraph_border(paragraph, color=MID_GRAY, size="8"):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "6")
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def add_field(paragraph, field):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = field
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.extend([fld_begin, instr, fld_sep, text, fld_end])
    set_run_font(run, 9, color=GRAY)


def setup_styles(doc):
    sec = doc.sections[0]
    sec.page_width = Inches(8.5)
    sec.page_height = Inches(11)
    sec.top_margin = Inches(0.78)
    sec.bottom_margin = Inches(0.74)
    sec.left_margin = Inches(0.82)
    sec.right_margin = Inches(0.82)
    sec.header_distance = Inches(0.36)
    sec.footer_distance = Inches(0.38)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Microsoft YaHei"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(DARK)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15

    for style_name, size, color, before, after in [
        ("Heading 1", 16, NAVY, 14, 7),
        ("Heading 2", 12.5, BLUE, 10, 5),
        ("Heading 3", 11.2, NAVY, 7, 3),
    ]:
        st = styles[style_name]
        st.font.name = "Microsoft YaHei"
        st._element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True


def setup_header_footer(doc):
    sec = doc.sections[0]
    header = sec.header
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("行业研究  |  白色家电")
    set_run_font(r, 8.5, bold=True, color=GRAY)
    set_paragraph_border(p, color=MID_GRAY, size="4")

    footer = sec.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run("资料日期：2026-08-07   |   第 ")
    set_run_font(r, 8.5, color=GRAY)
    add_field(p, "PAGE")
    r = p.add_run(" 页")
    set_run_font(r, 8.5, color=GRAY)


def add_title_page(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(75)
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run("白色家电行业发展与\n股价盈利周期研究")
    set_run_font(r, 27, bold=True, color=NAVY)
    p.paragraph_format.line_spacing = 1.08

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(22)
    r = p.add_run("从渗透率红利到存量换新：产业演进、盈利机制与估值规律")
    set_run_font(r, 13.5, color=BLUE)
    set_paragraph_border(p, color=MID_BLUE, size="10")

    meta = doc.add_table(rows=2, cols=2)
    set_table_geometry(meta, [4680, 4680])
    labels = [("研究范围", "中国白电；代表公司：美的、格力、海尔智家"), ("数据截止", "2026年8月7日；2026年盈利仅引用一季报信息")]
    for i, (lab, val) in enumerate(labels):
        cell = meta.rows[i].cells[0]
        cell.merge(meta.rows[i].cells[1])
        p = cell.paragraphs[0]
        r = p.add_run(lab + "  ")
        set_run_font(r, 9.5, bold=True, color=GRAY)
        r = p.add_run(val)
        set_run_font(r, 9.5, color=DARK)
        set_cell_shading(cell, PALE_BLUE if i == 0 else WHITE)

    doc.add_paragraph().paragraph_format.space_after = Pt(8)
    p = doc.add_paragraph()
    r = p.add_run("核心结论")
    set_run_font(r, 13, bold=True, color=NAVY)
    p.paragraph_format.space_after = Pt(7)

    conclusions = [
        ("01", "行业从“新增普及”转向“更新换代+全球化”", "总量增速下降，但品牌、渠道、供应链和现金流优势向龙头集中。"),
        ("02", "盈利比收入更有韧性", "高集中度、产品升级、效率改善和海外扩张，使龙头利润可在弱需求期继续增长。"),
        ("03", "股价是盈利与估值的乘积", "长期跟随利润与分红，中期常因利率、资金风格和预期变化领先盈利拐点。"),
    ]
    t = doc.add_table(rows=3, cols=3)
    set_table_geometry(t, [700, 3500, 5160])
    for i, (num, title, textv) in enumerate(conclusions):
        for c in t.rows[i].cells:
            set_cell_shading(c, LIGHT_BLUE if i % 2 == 0 else WHITE)
            c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = t.rows[i].cells[0].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(num)
        set_run_font(r, 15, bold=True, color=BLUE)
        p = t.rows[i].cells[1].paragraphs[0]
        r = p.add_run(title)
        set_run_font(r, 10.5, bold=True, color=NAVY)
        p = t.rows[i].cells[2].paragraphs[0]
        r = p.add_run(textv)
        set_run_font(r, 9.5, color=DARK)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    r = p.add_run("阅读提示：本报告讨论历史规律，不构成个股买卖建议。股价采用后复权口径，以更接近长期股东回报。")
    set_run_font(r, 9, color=GRAY)
    doc.add_page_break()


def add_para(doc, text, bold_lead=None, color=DARK, after=6, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.keep_together = keep
    if bold_lead and text.startswith(bold_lead):
        r = p.add_run(bold_lead)
        set_run_font(r, 10.5, bold=True, color=NAVY)
        r = p.add_run(text[len(bold_lead) :])
        set_run_font(r, 10.5, color=color)
    else:
        r = p.add_run(text)
        set_run_font(r, 10.5, color=color)
    return p


def add_bullet(doc, text, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.left_indent = Inches(0.48 + level * 0.22)
    p.paragraph_format.first_line_indent = Inches(-0.22)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run(text)
    set_run_font(r, 10.2, color=DARK)
    return p


def add_note(doc, label, text, fill=PALE_BLUE, accent=BLUE):
    t = doc.add_table(rows=1, cols=1)
    set_table_geometry(t, [9360])
    c = t.cell(0, 0)
    set_cell_shading(c, fill)
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(label + "  ")
    set_run_font(r, 10, bold=True, color=accent)
    r = p.add_run(text)
    set_run_font(r, 10, color=DARK)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)


def add_table(doc, headers, rows, widths, font_size=9.0, header_fill=LIGHT_GRAY, alignments=None):
    t = doc.add_table(rows=1, cols=len(headers))
    set_table_geometry(t, widths)
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]
        set_cell_shading(c, header_fill)
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(str(h))
        set_run_font(r, font_size, bold=True, color=NAVY)
    for ridx, row in enumerate(rows):
        cells = t.add_row().cells
        for i, val in enumerate(row):
            if ridx % 2 == 1:
                set_cell_shading(cells[i], "FAFBFC")
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cells[i].paragraphs[0]
            p.alignment = (alignments[i] if alignments else WD_ALIGN_PARAGRAPH.LEFT)
            r = p.add_run(str(val))
            set_run_font(r, font_size, color=DARK)
        set_table_geometry(t, widths)
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    return t


def add_picture(doc, path, caption, source):
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r.add_picture(str(path), width=Inches(6.55))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(caption)
    set_run_font(r, 8.5, bold=True, color=GRAY)
    r = p.add_run("\n" + source)
    set_run_font(r, 7.8, color=GRAY)


def company_metrics(all_prices, all_fin):
    rows = []
    for name in COMPANIES:
        fin = all_fin[name]
        y0 = 2013 if 2013 in fin else min(fin)
        y1 = 2025 if 2025 in fin else max(y for y in fin if y <= 2025)
        p0 = fin[y0]["net_profit"]
        p1 = fin[y1]["net_profit"]
        profit_cagr = cagr(p0, p1, y1 - y0)
        prices = [r for r in all_prices[name] if r["date"] >= datetime(2013, 9, 1).date()]
        price_cagr = cagr(prices[0]["close"], prices[-1]["close"], (prices[-1]["date"] - prices[0]["date"]).days / 365.25)
        dd, dd_start, dd_end = max_drawdown(all_prices[name])
        latest = fin[y1]
        rows.append(
            [
                name,
                f"{fin[y0]['net_profit']/1e8:.1f}→{p1/1e8:.1f}",
                f"{profit_cagr*100:.1f}%",
                f"{price_cagr*100:.1f}%",
                f"{latest['roe']:.1f}%" if latest.get("roe") is not None else "—",
                f"{dd*100:.0f}%",
            ]
        )
    return rows


def build_report(all_prices, all_fin, charts):
    doc = Document()
    setup_styles(doc)
    setup_header_footer(doc)
    add_title_page(doc)

    doc.add_heading("一、结论先行：白电的“慢行业、强公司”特征", level=1)
    add_para(doc, "白色家电主要包括空调、冰箱、洗衣机等耐用消费品。它的总需求由新增住房、家庭渗透、更新换代、天气、政策和出口共同决定；龙头盈利还取决于份额、产品结构、渠道效率、成本与汇率。行业进入存量阶段后，销量中枢放缓，但竞争格局改善，利润与现金流未必同步变差。")
    add_note(doc, "一句话框架", "销量决定行业景气，份额与产品结构决定收入质量，成本与效率决定利润弹性，利率与风险偏好决定估值。股价最终是这四层变量的合成结果。")

    doc.add_heading("1.1 六条最重要的历史规律", level=2)
    rules = [
        "长期看，龙头股价回报主要来自净利润复利、现金分红和估值中枢变化；其中利润与分红最可持续。",
        "短中期看，股价常领先基本面6—12个月。估值先压缩时，即使当期利润仍增长，股价也可能下跌。",
        "政策刺激通常带来销量前置，结束后存在透支效应；政策更适合判断节奏，不能替代竞争力分析。",
        "空调比冰箱、洗衣机更具周期性：受地产竣工、夏季天气、渠道库存和铜铝价格影响更大。",
        "需求偏弱时，龙头仍可通过提价、升级、降本、渠道改革和抢份额实现利润快于收入；但这种背离不能无限延续。",
        "海外从代工出口走向本地研发、制造和品牌运营后，增长空间扩大，但关税、汇率、海运与并购整合也进入利润函数。",
    ]
    for x in rules:
        add_bullet(doc, x)

    doc.add_heading("1.2 样本量化概览", level=2)
    metrics = company_metrics(all_prices, all_fin)
    add_table(
        doc,
        ["公司", "归母净利润\n2013→2025(亿元)", "利润CAGR", "后复权股价\n年化回报", "2025 ROE", "最大月度回撤"],
        metrics,
        [1250, 2300, 1250, 1550, 1300, 1710],
        font_size=8.4,
        alignments=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * 5,
    )
    add_para(doc, "说明：后复权用于近似展示包含分红、送转影响的长期持有结果；最大回撤以2013年9月以来的月末收盘价计算。不同公司上市起点、资产重组和业务结构不同，横向比较只用于观察趋势。", color=GRAY, after=6)

    doc.add_page_break()
    doc.add_heading("二、产业发展史：四十年完成五次换挡", level=1)
    stages = [
        ["1978—1991", "导入与短缺", "引进生产线、地方国企与集体企业起步；产品稀缺、价格高、渠道分散。", "供给能力与质量"],
        ["1992—2001", "规模化与价格战", "产能扩张、品牌淘汰、全国渠道形成；国产品牌取代大量进口品牌。", "规模、成本、渠道"],
        ["2002—2008", "入世与全球制造", "出口加速、产业集群完善、核心零部件国产化；龙头开始多品类布局。", "出口与产业链"],
        ["2009—2013", "政策普及高峰", "家电下乡、以旧换新、节能惠民叠加；农村渗透与城镇更新共同放量。", "补贴、渗透率、地产"],
        ["2014—2020", "存量化与龙头化", "需求降速，竞争从价格转向品质、能效、渠道和效率；电商渗透、海外并购加快。", "份额、升级、估值重估"],
        ["2021—至今", "全球化与换新", "地产下行、原料波动、政策换新并存；海外本地化、智能化、绿色节能成为增量。", "换新、全球运营、现金流"],
    ]
    add_table(doc, ["阶段", "产业状态", "主要变化", "核心盈利变量"], stages, [1350, 1650, 4300, 2060], font_size=8.6)

    doc.add_heading("2.1 从短缺到普及：需求决定一切", level=2)
    add_para(doc, "改革开放早期，冰箱、洗衣机和空调都是高价值耐用品，家庭渗透率低，行业增长主要来自“从无到有”。这一阶段企业胜负取决于能否建立产能、保证质量并铺设全国经销网络。随着产能快速增加，1990年代出现激烈价格竞争和品牌淘汰，规模经济与渠道控制力成为第一道护城河。[1]")
    add_para(doc, "2001年加入世界贸易组织后，中国承接全球制造转移，珠三角、长三角、环渤海等产业集群形成，压缩机、电机、模具、注塑、控制器等配套日益完整。中国家电由满足国内需求转向同时服务全球市场。国家统计局总结称，空调、冰箱、洗衣机等产量已居世界首位。[1]")

    doc.add_heading("2.2 2009—2013：政策把普及周期推向高潮", level=2)
    add_para(doc, "2007年至2013年间，家电下乡、以旧换新与节能惠民三类政策先后叠加。其作用不是凭空创造需求，而是降低购买门槛、加快农村普及、推动高能效产品替代，并把一部分未来需求提前释放。政策期内销量、渠道库存和制造排产同步上行；政策退出后，行业必须消化高基数与提前消费。[2][3]")
    add_note(doc, "投资含义", "补贴最直接影响销量和产品结构，但股价是否持续取决于政策退出后，企业能否把新增用户转化为品牌、渠道和成本优势。", fill="FFF7E6", accent=GOLD)

    doc.add_heading("2.3 2014—2020：从“卖得更多”转向“赚得更好”", level=2)
    add_para(doc, "普及率提高后，行业进入存量阶段。销量增速放缓迫使企业提升均价、能效、外观和套系化能力，并通过电商、扁平化渠道和数字化供应链降低费用。竞争格局持续集中，龙头从规模制造商转为品牌与效率平台。2016—2020年，A股核心资产风格、外资流入和低利率环境又推动估值上移，因此股价涨幅阶段性快于利润增幅。")

    doc.add_heading("2.4 2021年至今：国内存量换新与海外本地化并行", level=2)
    add_para(doc, "2021年后，地产销售下行削弱新增需求，铜、铝、钢材、塑料与海运价格波动加大；但高端化、渠道提效、出口以及海外本地运营提供对冲。2024年启动的新一轮以旧换新，对高能效家电按销售价格给予补贴，2025年进一步加力扩围。[4][5]")
    add_para(doc, "产业的长期增量正在从“国内多卖一台”转向三类价值：旧机更新带来的结构升级、海外品牌与本地供应链带来的份额提升、智能与绿色技术带来的单机价值提升。国家统计局数据显示，家用电器出口量由2020年的33.9亿台升至2025年的44.5亿台。[6]")

    doc.add_page_break()
    doc.add_heading("三、盈利历史：收入周期弱化，利润能力分化", level=1)
    add_picture(doc, charts["profit"], "归母净利润趋势", "数据来源：上市公司年报口径，经东方财富Choice公开接口整理；2025年为已披露年报数据。")

    doc.add_heading("3.1 三家龙头的盈利路径为什么不同", level=2)
    add_table(
        doc,
        ["公司", "业务结构", "盈利优势", "主要波动源"],
        [
            ["美的集团", "多品类家电+ToB业务+全球布局", "规模采购、供应链效率、品类分散、海外扩张", "并购整合、海外需求、工业业务周期"],
            ["格力电器", "空调占比较高，渠道与制造一体化", "空调品牌、渠道掌控、盈利能力和现金分红", "天气、空调库存、地产与渠道改革"],
            ["海尔智家", "冰洗优势明显，海外收入占比较高", "全球品牌矩阵、本地化运营、高端品牌", "海外费用、汇率、原材料、整合效率"],
        ],
        [1300, 2600, 2900, 2560],
        font_size=8.7,
    )
    add_para(doc, "美的的利润曲线最接近“多元化平台复利”；格力的利润对空调景气和渠道周期更敏感，历史高盈利与高波动并存；海尔的海外并购曾压低短期利润率，但本地化和高端化使利润率逐步改善。因而“白电行业景气”只能解释部分差异，业务结构和治理效率同样重要。")

    doc.add_heading("3.2 盈利的五个齿轮", level=2)
    gears = [
        ["销量", "地产竣工、更新周期、天气、补贴、出口", "收入与产能利用率"],
        ["价格/结构", "高端化、能效、套系化、渠道价格纪律", "毛利率与品牌力"],
        ["原材料", "铜、铝、钢、塑料及零部件", "成本通常滞后1—2个季度传导"],
        ["费用效率", "渠道扁平化、数字化、广告、研发、物流", "净利率与现金转化"],
        ["海外与汇率", "出口、本地制造、关税、海运、汇率", "收入分散与利润波动"],
    ]
    add_table(doc, ["齿轮", "关键变量", "财务表现"], gears, [1350, 4850, 3160], font_size=8.8)
    add_note(doc, "常见盈利拐点", "最典型的利润改善组合是：收入低个位数增长 + 原材料回落 + 产品结构升级 + 费用率下降。此时利润可显著快于收入，股价往往在财报确认前反应。")

    doc.add_heading("3.3 现金流与分红：白电估值的重要底盘", level=2)
    add_para(doc, "白电采用经销预收、规模采购和较强供应商议价的商业模式，成熟期资本开支相对可控，龙头通常具有较好的经营现金流和分红能力。对低增长阶段的估值而言，现金流质量、股息率与回购比单纯收入增速更重要。需要警惕三种背离：利润增长但经营现金流长期下降；应收和存货增速显著快于收入；高分红依赖新增负债而非自由现金流。")

    doc.add_page_break()
    doc.add_heading("四、股价历史：盈利复利与估值钟摆", level=1)
    add_picture(doc, charts["price"], "三家龙头后复权股价指数", "数据来源：东方财富公开行情接口；月末收盘价，后复权。")
    add_picture(doc, charts["heatmap"], "年度股价回报热力图", "数据来源：东方财富公开行情接口；以各年最后一个月末收盘价计算。")

    doc.add_heading("4.1 典型行情分段", level=2)
    periods = [
        ["2013—2015", "政策退出后消化高基数；地产与市场风格扰动", "盈利质量和公司差异开始替代行业普涨"],
        ["2016—2017", "补库存、地产后周期、原料传导；外资偏好龙头", "利润上行与估值扩张同向，形成戴维斯双击"],
        ["2018", "贸易摩擦、去杠杆、需求预期转弱", "估值先跌，股价回撤通常大于利润波动"],
        ["2019—2020", "核心资产重估、低利率、疫情后出口和居家需求", "盈利韧性+估值扩张，股价创新高"],
        ["2021—2022", "原材料上涨、地产下行、核心资产估值收缩", "业绩尚未全面转弱时股价已先行下跌"],
        ["2023—2025", "利润修复、分红价值、出海与换新政策", "从全面估值扩张转向公司分化和股息定价"],
    ]
    add_table(doc, ["阶段", "基本面与资金环境", "股价规律"], periods, [1500, 4800, 3060], font_size=8.6)

    doc.add_heading("4.2 股价为何会与当期盈利错位", level=2)
    add_para(doc, "可用一个简化等式理解长期股东回报：")
    add_note(doc, "股价回报 ≈", "净利润增长 + 分红收益 + 估值变化 - 股本稀释。", fill="EAF2F8", accent=NAVY)
    add_para(doc, "净利润增长决定长期方向，但估值变化决定中期斜率。若利润每年增长10%，而市盈率从25倍压缩到12倍，两三年内股价仍可能下跌；反之，当盈利刚触底而市盈率从低位回升，股价会先于报表上涨。白电现金流和分红较强，使低估值阶段通常存在一定下行缓冲，但不能消除周期性回撤。")

    doc.add_heading("4.3 三种最常见的“买错时间”", level=2)
    for text in [
        "把短期补贴销量当成永久增长，在高基数、高库存与高估值同时出现时追涨。",
        "只看低市盈率，不判断利润是否处在下修通道；周期股的低PE可能来自盈利高点。",
        "只看当期利润增速，忽略股价已经提前反映两年的高增长预期。",
    ]:
        add_bullet(doc, text)

    doc.add_page_break()
    doc.add_heading("五、规律总结：怎样把产业、盈利和股价连起来", level=1)
    doc.add_heading("5.1 周期传导链", level=2)
    add_table(
        doc,
        ["领先信号", "经营变量", "财务结果", "市场定价"],
        [
            ["地产竣工/天气/补贴/出口订单", "零售与出货、渠道库存", "收入增速", "盈利预期上修或下修"],
            ["原料价格/均价/促销纪律", "单机毛利", "毛利率", "利润弹性预期"],
            ["渠道改革/数字化/组织效率", "费用率与周转", "净利率、现金流", "质量溢价"],
            ["利率/外资/风险偏好", "估值中枢", "与当期利润无直接关系", "PE扩张或收缩"],
        ],
        [2300, 2300, 2200, 2560],
        font_size=8.7,
    )
    add_para(doc, "观察顺序应从领先信号开始，而不是等年报发布后才判断周期。空调出货与渠道库存往往最先反映景气，原材料和均价决定毛利，费用率和现金流验证盈利质量，最后再结合估值判断股价是否已经透支。")

    doc.add_heading("5.2 行业进入成熟期后的三条新规律", level=2)
    add_bullet(doc, "总量波动下降，但结构分化上升：高端、节能、嵌入式、烘干、中央空调等细分品类可以对冲传统品类成熟。")
    add_bullet(doc, "国内地产权重下降，海外宏观权重上升：汇率、关税、当地消费和海外产能利用率越来越重要。")
    add_bullet(doc, "资本回报的重要性上升：在中低增长行业中，稳定ROE、自由现金流、分红与回购比“讲新故事”更能决定长期回报。")

    doc.add_heading("5.3 不能机械套用的例外", level=2)
    add_para(doc, "第一，公司治理、渠道冲突或并购整合可使个股长期偏离行业；第二，异常炎夏可让空调需求短期脱离地产；第三，汇率与海运可使出口收入和利润方向相反；第四，会计利润可能受处置收益、减值或补贴影响，应以扣非利润和现金流复核。")

    doc.add_heading("六、当前阶段（截至2026年8月）的判断框架", level=1)
    add_para(doc, "当前白电处于“国内存量换新托底、地产新增需求偏弱、海外继续扩张、估值偏向现金流与分红”的阶段。2024—2025年的以旧换新政策改善了零售节奏和高能效产品结构，但也可能造成跨期前置；2026年判断重点应从“补贴卖了多少”转向“补贴退坡后自然需求、渠道库存和利润率能否维持”。")
    watch = [
        ["需求", "空调零售/出货差、地产竣工、更新订单、海外订单", "判断真实终端与库存"],
        ["价格", "均价、促销强度、高端与一级能效占比", "判断毛利率可持续性"],
        ["成本", "铜、铝、钢、塑料、海运与汇率", "判断利润的滞后压力"],
        ["效率", "销售费用率、存货周转、经营现金流/净利润", "判断盈利质量"],
        ["估值", "PE分位、股息率、十年期国债收益率、外资风格", "判断预期是否透支"],
    ]
    add_table(doc, ["层面", "跟踪指标", "用途"], watch, [1200, 5400, 2760], font_size=8.8)
    add_note(doc, "相对有利的组合", "低库存 + 原材料稳定/回落 + 均价不降 + 现金流改善 + 估值处于历史偏低区域。若再叠加出口或份额上行，盈利与估值可能同向。")
    add_note(doc, "需要回避的组合", "政策刺激后的高基数 + 渠道库存上升 + 价格战 + 原料上涨 + 估值仍高。此时即使当期报表尚好，股价风险也可能提前释放。", fill="FBEFEF", accent=RED)

    doc.add_page_break()
    doc.add_heading("七、公司观察清单", level=1)
    add_table(
        doc,
        ["维度", "美的集团", "格力电器", "海尔智家"],
        [
            ["核心看点", "多品类与ToB平台化、全球协同", "空调龙头盈利与高分红", "海外本地化与高端品牌"],
            ["最重要领先指标", "海外收入、ToB订单、费用效率", "空调出货、渠道库存、均价", "海外利润率、GEA与欧洲经营"],
            ["盈利上行信号", "品类协同+海外份额+ROE稳定", "价格纪律+成本回落+渠道顺畅", "海外收入增长+费用率下降"],
            ["主要风险", "多元化复杂度、并购与海外关税", "品类集中、渠道改革、天气波动", "海外成本、汇率、整合与消费疲弱"],
            ["估值更看重", "增长持续性与平台溢价", "股息率与利润稳定性", "海外利润改善与估值折价收敛"],
        ],
        [1300, 2686, 2687, 2687],
        font_size=8.2,
    )

    doc.add_heading("八、结论", level=1)
    add_para(doc, "白电行业的历史可以概括为：渗透率创造收入，规模与渠道创造份额，升级与效率创造利润，现金流与分红创造估值底盘，全球化打开第二增长曲线。行业已不再依赖单一的国内新增需求，但也不意味着没有周期。")
    add_para(doc, "对股价而言，最值得把握的不是某个单月销量，而是“盈利方向”和“估值方向”何时同向。盈利由需求、份额、价格、成本和效率共同决定；估值由利率、风险偏好、资金结构与增长可信度决定。历史上回报最好的阶段通常是：基本面刚从底部改善、市场仍以低估值定价、现金流已先行验证。")
    add_para(doc, "因此，研究白电应坚持三点：用库存和终端数据判断景气，而不是只看出货；用利润率与现金流判断竞争力，而不是只看收入；用估值分位和预期差判断股价空间，而不是把“好公司”等同于“好价格”。", bold_lead="因此，")

    doc.add_heading("附录A：数据口径与局限", level=1)
    for x in [
        "股价：东方财富公开行情接口的月末后复权收盘价；后复权有助于展示分红送转影响，但与真实税后再投资回报不完全相同。",
        "财务：上市公司年度报告口径，经东方财富公开财务接口整理；归母净利润、ROE和利润率可能受会计口径变化影响。",
        "样本：三家公司可代表A股白电龙头，但美的含ToB业务，海尔海外占比较高，格力空调集中度高，不能简单视为同质公司。",
        "历史规律用于建立概率框架，不保证未来重复；政策、技术、治理、关税与竞争格局都可能改变行业参数。",
    ]:
        add_bullet(doc, x)

    doc.add_heading("附录B：主要资料来源", level=1)
    sources = [
        "[1] 国家统计局，《改革开放铸就工业辉煌 创新转型做强制造大国》：https://www.stats.gov.cn/zt_18555/ztfx/ggkf40n/202302/t20230209_1902586.html",
        "[2] 中国家用电器协会，《家电以旧换新：打通市场循环链条是王道》：https://www.cheaa.org/contents/619/11019.html",
        "[3] 财政部、商务部，2009年家电以旧换新政策答记者问：https://www.mof.gov.cn/zhengwuxinxi/caizhengxinwen/200907/t20090703_176257.htm",
        "[4] 商务部等14部门，《推动消费品以旧换新行动方案》：https://www.mofcom.gov.cn/zfxxgk/gkml/art/2024/art_dd00bbed993c4a35a2bc9c163413b82c.html",
        "[5] 商务部等4部门，2025年家电以旧换新工作通知：https://www.mofcom.gov.cn/hygq/art/2025/art_f84c2ac1b17e4d6d9e5b83be6c64809d.html",
        "[6] 国家统计局，《“十四五”经济社会发展成就系列报告之十》：https://www.stats.gov.cn/sj/zxfbhjd/202606/t20260604_1963888.html",
        "[7] 中国信通院，《中国家电行业新实践——数智化引领高质量新发展（2024年）》：https://www.caict.ac.cn/kxyj/qwfb/ztbg/202403/P020240327361229116588.pdf",
        "[8] 美的集团2025年年度报告（巨潮资讯）：https://static.cninfo.com.cn/finalpage/2026-03-31/1225058118.PDF",
        "[9] 格力电器投资者关系与年度报告：https://www.gree.com/about/investor",
        "[10] 海尔智家投资者关系与业绩报告：https://smart-home.haier.com/cn/gpxx/?id=share_history",
        "[11] 东方财富公开行情与财务数据接口（用于本报告图表与历史测算）：https://quote.eastmoney.com/",
    ]
    for s in sources:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(s)
        set_run_font(r, 8.2, color=GRAY)

    doc.add_heading("附录C：免责声明", level=1)
    add_para(doc, "本报告基于公开资料整理，仅用于行业研究与学习，不构成证券研究报告、投资建议或收益承诺。读者应独立核验数据，并结合自身风险承受能力作出决策。", color=GRAY)

    doc.core_properties.title = "白色家电行业发展与股价盈利周期研究"
    doc.core_properties.subject = "产业发展史、盈利机制、股价周期与投资观察框架"
    doc.core_properties.author = "行业研究"
    doc.core_properties.keywords = "白色家电, 美的集团, 格力电器, 海尔智家, 股价, 盈利周期"
    doc.save(REPORT_PATH)
    return REPORT_PATH


def main():
    all_prices, all_fin = load_data()
    write_data_csv(all_prices, all_fin)
    charts = {
        "price": save_price_chart(all_prices),
        "profit": save_profit_chart(all_fin),
        "heatmap": save_return_heatmap(all_prices),
    }
    path = build_report(all_prices, all_fin, charts)
    summary = {
        "report": str(path),
        "data": str(DATA_PATH),
        "companies": {},
    }
    for name in COMPANIES:
        fin = all_fin[name]
        summary["companies"][name] = {
            "2025_revenue_bn": round(fin[2025]["revenue"] / 1e9, 2),
            "2025_net_profit_bn": round(fin[2025]["net_profit"] / 1e9, 2),
            "2025_roe": fin[2025]["roe"],
        }
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
