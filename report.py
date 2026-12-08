"""
Amazon 每日銷售 × 廣告效益報表

每天從 amazon_orders 資料庫的 amazon.order_items（SP-API 訂單）與 amazon.ads_advertised_product（Ads API 廣告報表）
抓資料，依 SKU 彙整成「整體銷售 + 廣告」報表，輸出 昨天 / 近3天 / 近7天 與趨勢、效益診斷。

用法：
    python report.py                 # 報表日 = 日本時間昨天
    python report.py --date 2026-11-09
    python report.py --demo          # 用假資料 (SQLite) 試跑
"""
import argparse
import datetime as dt
import logging
import os
import random
import re
import sys
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sqlalchemy import create_engine, inspect, text

import config as C

log = logging.getLogger("amz_report")
UTC = ZoneInfo("UTC")
TZ = ZoneInfo(C.MARKET_TZ)
NUM = ["units", "sales_jpy", "impressions", "clicks", "cost", "ad_orders", "ad_units", "ad_sales"]


# ============================================================
# 1. 抓資料
# ============================================================
def _select(cols: dict) -> str:
    return ", ".join(f"{src} AS {alias}" for alias, src in cols.items())


def _is_pg(engine) -> bool:
    return engine.dialect.name == "postgresql"


def _tbl(engine, name: str) -> str:
    """PostgreSQL 加上 schema 前綴（amazon.order_items）；SQLite 試跑不加。"""
    return f"{C.DB_SCHEMA}.{name}" if _is_pg(engine) and C.DB_SCHEMA else name


def load_orders(engine, start: dt.date, end: dt.date) -> pd.DataFrame:
    """抓 start~end（市場當地日期，含頭尾）的訂單商品。"""
    s = dt.datetime.combine(start, dt.time.min, TZ)
    e = dt.datetime.combine(end + dt.timedelta(days=1), dt.time.min, TZ)
    if C.SP_DATE_IS_UTC:
        s, e = s.astimezone(UTC), e.astimezone(UTC)
    c = C.SP_COLS
    sql = text(
        f"SELECT {_select(c)} FROM {_tbl(engine, C.SP_TABLE)} "
        f"WHERE {c['purchase_date']} >= :s AND {c['purchase_date']} < :e"
    )
    # PostgreSQL timestamptz：帶 +00:00 時區，避免被當成資料庫的本地時間
    fmt = "%Y-%m-%d %H:%M:%S%z" if _is_pg(engine) and C.SP_DATE_IS_UTC else "%Y-%m-%d %H:%M:%S"
    df = pd.read_sql(sql, engine, params={"s": s.strftime(fmt), "e": e.strftime(fmt)})
    if df.empty:
        return pd.DataFrame(columns=["date", "sku", "asin", "title", "units", "sales_jpy"])

    ts = pd.to_datetime(df["purchase_date"], utc=C.SP_DATE_IS_UTC)
    if C.SP_DATE_IS_UTC:
        ts = ts.dt.tz_convert(TZ)
    df["date"] = ts.dt.date
    excluded = {s.upper() for s in C.EXCLUDE_STATUS}          # 不分大小寫（資料庫是 CANCELLED）
    df = df[~df["status"].fillna("").str.upper().isin(excluded)].copy()
    df["units"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0)
    df = df[df["units"] > 0]                                  # 數量 0 = 單品取消／無效列
    df["sales_jpy"] = pd.to_numeric(df["item_price"], errors="coerce").fillna(0)
    # Pending 訂單 SP-API 不給金額 → 先不算金額，只算數量
    return df[["date", "sku", "asin", "title", "units", "sales_jpy"]]


def load_ads(engine, start: dt.date, end: dt.date) -> pd.DataFrame:
    c = C.ADS_COLS
    empty = pd.DataFrame(columns=["date", "sku", "asin"] + NUM[2:])
    schema = C.DB_SCHEMA if _is_pg(engine) else None
    if not inspect(engine).has_table(C.ADS_TABLE, schema=schema):
        log.warning("找不到廣告表 %s，本次報表的廣告欄位都會是 0", _tbl(engine, C.ADS_TABLE))
        return empty
    sql = text(
        f"SELECT {_select(c)} FROM {_tbl(engine, C.ADS_TABLE)} "
        f"WHERE {c['date']} >= :s AND {c['date']} < :e"
    )
    df = pd.read_sql(sql, engine, params={
        "s": start.isoformat(), "e": (end + dt.timedelta(days=1)).isoformat()})
    if df.empty:
        return empty
    df["date"] = pd.to_datetime(df["date"]).dt.date
    for col in NUM[2:]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    return df


# ============================================================
# 2. 彙整
# ============================================================
def build_daily(orders: pd.DataFrame, ads: pd.DataFrame) -> pd.DataFrame:
    """每日 × SKU 一列，合併銷售與廣告。"""
    o = orders.groupby(["date", "sku"], as_index=False).agg(
        units=("units", "sum"), sales_jpy=("sales_jpy", "sum"))
    a = ads.groupby(["date", "sku"], as_index=False)[NUM[2:]].sum()
    daily = o.merge(a, on=["date", "sku"], how="outer")
    for col in NUM:
        if col not in daily:
            daily[col] = 0
    daily[NUM] = daily[NUM].fillna(0)

    # 商品名稱：訂單 title → 廣告 ASIN → SKU
    names = {}
    for df in (ads, orders):
        for _, r in df.dropna(subset=["sku"]).iterrows():
            v = r.get("title") if isinstance(r.get("title"), str) and r.get("title") else r.get("asin")
            if isinstance(v, str) and v:
                names[r["sku"]] = v
    daily["product"] = daily["sku"].map(names).fillna(daily["sku"])
    return daily


def product_key(sku) -> str:
    """SKU → 商品編號，例如 ERICA61_CA_25137_SV40 → #25137。"""
    if not C.PRODUCT_GROUP_REGEX:
        return str(sku)
    m = re.search(C.PRODUCT_GROUP_REGEX, str(sku))
    return C.PRODUCT_LABEL_FMT.format(m.group(1)) if m else str(sku)


def to_product_level(daily: pd.DataFrame) -> pd.DataFrame:
    """把尺寸/顏色層級的每日資料合併成商品層級（報表與趨勢用）。"""
    if not C.PRODUCT_GROUP_REGEX or daily.empty:
        return daily
    d = daily.assign(group=daily["sku"].map(product_key))
    names = d.groupby("group")["product"].first()
    g = d.groupby(["date", "group"], as_index=False)[NUM].sum().rename(columns={"group": "sku"})
    g["product"] = g["sku"].map(names)
    return g


def _div(a, b):
    return a / b if b else 0.0


def add_metrics(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    r = C.JPY_PER_USD
    df["sales_usd"] = df["sales_jpy"] / r
    df["cost_usd"] = df["cost"] / r
    df["roas"] = [_div(s, c) for s, c in zip(df.sales_jpy, df.cost)]
    df["ctr"] = [_div(k, i) for k, i in zip(df.clicks, df.impressions)]
    df["cvr"] = [_div(o, k) for o, k in zip(df.ad_orders, df.clicks)]
    df["ad_roas"] = [_div(s, c) for s, c in zip(df.ad_sales, df.cost)]
    df["acos"] = [_div(c, s) for c, s in zip(df.cost, df.ad_sales)]
    df["tacos"] = [_div(c, s) for c, s in zip(df.cost, df.sales_jpy)]
    return df


def summarize(daily: pd.DataFrame, start: dt.date, end: dt.date, with_total=True) -> pd.DataFrame:
    """某期間依 SKU 加總；最後加一列合計。"""
    d = daily[(daily["date"] >= start) & (daily["date"] <= end)]
    g = d.groupby(["sku", "product"], as_index=False)[NUM].sum()
    g = g.sort_values(["sales_jpy", "cost"], ascending=False)
    if with_total:
        total = g[NUM].sum().to_frame().T
        total["sku"], total["product"] = "", "合計"
        g = pd.concat([g, total], ignore_index=True)
    return add_metrics(g)


# ============================================================
# 3. 趨勢與廣告效益診斷
# ============================================================
def trend_arrow(now, base, th=0.10):
    if base == 0:
        return "↑" if now > 0 else "→"
    chg = (now - base) / base
    return "↑" if chg > th else ("↓" if chg < -th else "→")


def diagnose(r7, r3) -> tuple[str, str]:
    """回傳 (等級, 建議)。以近7天為主、近3天看動向。"""
    if r7.cost == 0:
        return "—", "未投放廣告"
    tips, level = [], "良好"
    if r7.clicks >= 10 and r7.ad_orders == 0:
        tips.append("有點擊無轉換：檢查詳情頁/價格/評論，否定無效關鍵字")
        level = "警示"
    elif r7.ad_roas < C.TARGET_ROAS:
        tips.append(f"廣告ROAS {r7.ad_roas:.2f} 低於目標 {C.TARGET_ROAS}：降出價或暫停低效字")
        level = "警示" if r7.ad_roas < C.TARGET_ROAS / 2 else "注意"
    elif r7.ad_roas >= C.TARGET_ROAS * 1.5:
        tips.append("廣告效益佳：可提高預算/出價擴量")
    if r7.impressions < 1000:
        tips.append("曝光不足：提高出價或增加關鍵字")
    elif r7.ctr < 0.002:
        tips.append("點擊率偏低(<0.2%)：優化主圖/標題/價格")
    if r7.ad_roas > 0 and r3.ad_roas < r7.ad_roas * 0.8:
        tips.append("近3天ROAS明顯下滑")
        level = "注意" if level == "良好" else level
    if r7.tacos > 0.3:
        tips.append(f"TACoS {r7.tacos:.0%} 偏高，廣告佔營收比重過大")
    return level, "；".join(tips) or "維持現狀"


def build_trend(periods: dict) -> pd.DataFrame:
    """SKU × (昨天/近3天/近7天) 的日均與效率指標比較。"""
    y, d3, d7 = (periods[k].set_index("sku") for k in ("昨天", "近3天", "近7天"))
    rows = []
    for sku in d7.index:
        r1 = y.loc[sku] if sku in y.index else None
        r3 = d3.loc[sku] if sku in d3.index else d7.loc[sku] * 0
        r7 = d7.loc[sku]
        g = lambda r, k, n=1: (r[k] / n) if r is not None else 0.0
        level, tip = diagnose(r7, r3) if sku else ("", "")
        rows.append({
            "商品": r7["product"], "商品編號": sku,
            "日均銷售額 昨": g(r1, "sales_jpy"), "日均銷售額 3天": g(r3, "sales_jpy", 3),
            "日均銷售額 7天": g(r7, "sales_jpy", 7),
            "日均廣告花費 昨": g(r1, "cost"), "日均廣告花費 3天": g(r3, "cost", 3),
            "日均廣告花費 7天": g(r7, "cost", 7),
            "廣告ROAS 昨": g(r1, "ad_roas"), "廣告ROAS 3天": r3["ad_roas"], "廣告ROAS 7天": r7["ad_roas"],
            "ROAS趨勢(3天vs7天)": trend_arrow(r3["ad_roas"], r7["ad_roas"]),
            "點擊率 3天": r3["ctr"], "點擊率 7天": r7["ctr"],
            "轉換率 3天": r3["cvr"], "轉換率 7天": r7["cvr"],
            "ACOS 7天": r7["acos"], "TACoS 7天": r7["tacos"],
            "等級": level, "建議": tip,
        })
    return pd.DataFrame(rows)


def ai_analysis(periods: dict, trend: pd.DataFrame) -> str:
    """把彙整數據丟給本地 LLM 產生文字分析；失敗時回傳空字串，不影響報表。"""
    if not C.LLM_ENABLED:
        return ""
    lines = ["【各期間合計】（注意：各期間天數不同，金額是加總值；比較趨勢請用「日均」與比率指標，不可把7天加總當成長）"]
    for (k, df), n in zip(periods.items(), (1, 3, 7)):
        t = df.iloc[-1]
        lines.append(f"{k}: 日均銷售額¥{t.sales_jpy / n:,.0f} 日均廣告花費¥{t.cost / n:,.0f} "
                     f"整體ROAS(總銷售/廣告費) {t.roas:.2f} "
                     f"廣告ROAS {t.ad_roas:.2f} 點擊率 {t.ctr:.2%} 轉換率 {t.cvr:.2%} "
                     f"ACOS {t.acos:.1%} TACoS {t.tacos:.1%}")
    lines.append(f"\n【SKU 趨勢（目標廣告ROAS {C.TARGET_ROAS}）】")
    # 只給廣告花費最高的 20 個商品，避免提示太長
    top = trend.sort_values("日均廣告花費 7天", ascending=False).head(20)
    for _, r in top.iterrows():
        lines.append(f"{r['商品編號']} {r['商品']}: 日均銷售 昨¥{r['日均銷售額 昨']:,.0f}/3天¥{r['日均銷售額 3天']:,.0f}"
                     f"/7天¥{r['日均銷售額 7天']:,.0f}，廣告ROAS 3天 {r['廣告ROAS 3天']:.2f}/7天 {r['廣告ROAS 7天']:.2f}"
                     f"({r['ROAS趨勢(3天vs7天)']})，點擊率7天 {r['點擊率 7天']:.2%}，轉換率7天 {r['轉換率 7天']:.2%}，"
                     f"規則判定：[{r['等級']}] {r['建議']}")
    try:
        from llm_client import llm
        # /chat 沒有 system 角色 → 指示與數據合併成一個 query；報表是排程執行，不需要即時顯示
        query = C.LLM_SYSTEM_PROMPT + "\n\n以下是報表數據：\n" + "\n".join(lines)
        return llm(query)
    except Exception as e:
        log.warning("AI 分析失敗（報表照常輸出）：%s", e)
        return ""


# ============================================================
# 4. 輸出 Excel
# ============================================================
REPORT_COLS = [  # (欄名, 欄位, 格式)
    ("商品", "product", "@"), ("商品編號", "sku", "@"),
    ("整體銷售量", "units", "#,##0"),
    ("整體銷售額(日幣)", "sales_jpy", "¥#,##0"), ("整體銷售額(美金)", "sales_usd", "$#,##0.00"),
    ("ROAS", "roas", "0.00"),
    ("廣告花費(日幣)", "cost", "¥#,##0"), ("廣告花費(美金)", "cost_usd", "$#,##0.00"),
    ("廣告曝光數", "impressions", "#,##0"), ("廣告點擊數", "clicks", "#,##0"),
    ("廣告點擊率", "ctr", "0.00%"), ("廣告銷售數", "ad_units", "#,##0"),
    ("廣告轉換率", "cvr", "0.00%"), ("廣告銷售額", "ad_sales", "¥#,##0"),
    ("廣告ROAS", "ad_roas", "0.00"), ("ACOS", "acos", "0.00%"), ("TACoS", "tacos", "0.00%"),
]
THIN = Side(style="thin", color="999999")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
TITLE_FILL = PatternFill("solid", fgColor="FFFF00")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
LEVEL_FILL = {"警示": "F8CBAD", "注意": "FFE699", "良好": "C6EFCE"}


def _fmt_for(name: str) -> str:
    if "率" in name or "ACOS" in name or "TACoS" in name:
        return "0.00%"
    if "ROAS" in name and "趨勢" not in name:
        return "0.00"
    if "銷售額" in name or "花費" in name:
        return "¥#,##0"
    return "@" if name in ("商品", "商品編號", "等級", "建議") else "#,##0"


def write_table(ws, row0: int, title: str, headers, rows, fmts, total_last=False):
    ws.cell(row0, 1, title).font = Font(bold=True)
    ws.cell(row0, 1).fill = TITLE_FILL
    for j, h in enumerate(headers, 1):
        c = ws.cell(row0 + 1, j, h)
        c.font, c.fill, c.border = Font(bold=True), HEAD_FILL, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, vals in enumerate(rows):
        r = row0 + 2 + i
        is_total = total_last and i == len(rows) - 1
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border, c.number_format = BORDER, fmts[j - 1]
            if is_total:
                c.font, c.fill = Font(bold=True), TOTAL_FILL
    ws.row_dimensions[row0 + 1].height = 32
    return row0 + 2 + len(rows)


def write_period_sheet(wb, name, df, start, end):
    ws = wb.create_sheet(name)
    label = start.strftime("%Y/%m/%d") + ("" if start == end else " ~ " + end.strftime("%Y/%m/%d"))
    rows = [[r[f] for _, f, _ in REPORT_COLS] for _, r in df.iterrows()]
    write_table(ws, 1, f"報表區間  {label}", [h for h, _, _ in REPORT_COLS], rows,
                [f for _, _, f in REPORT_COLS], total_last=True)
    for j in range(1, len(REPORT_COLS) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 28 if j == 1 else 13
    ws.freeze_panes = "C3"


def write_trend_sheet(wb, daily_total: pd.DataFrame, trend: pd.DataFrame):
    ws = wb.create_sheet("趨勢與廣告效益")
    # (a) 每日總覽 + 折線圖
    cols = [("日期", "date", "yyyy/mm/dd"), ("整體銷售額", "sales_jpy", "¥#,##0"),
            ("廣告花費", "cost", "¥#,##0"), ("廣告銷售額", "ad_sales", "¥#,##0"),
            ("ROAS", "roas", "0.00"), ("廣告ROAS", "ad_roas", "0.00"),
            ("點擊率", "ctr", "0.00%"), ("轉換率", "cvr", "0.00%"),
            ("ACOS", "acos", "0.00%"), ("TACoS", "tacos", "0.00%")]
    rows = [[r[f] for _, f, _ in cols] for _, r in daily_total.iterrows()]
    end_row = write_table(ws, 1, "近7天 每日總覽", [h for h, _, _ in cols], rows, [f for *_, f in cols])
    first, last = 3, end_row - 1

    def chart(title, col_idx, anchor, y_title):
        ch = LineChart()
        ch.title, ch.height, ch.width, ch.y_axis.title = title, 7, 16, y_title
        for ci in col_idx:
            ch.add_data(Reference(ws, min_col=ci, min_row=2, max_row=last), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
        ws.add_chart(ch, anchor)

    chart("銷售額 vs 廣告花費", [2, 3, 4], "L1", "日幣")
    chart("ROAS 趨勢", [5, 6], "L16", "倍")

    # (b) SKU 趨勢比較 + 診斷
    r0 = max(end_row + 2, 32)
    headers = list(trend.columns)
    rows = trend.values.tolist()
    write_table(ws, r0, f"SKU 趨勢比較與廣告效益診斷（目標廣告ROAS {C.TARGET_ROAS}）",
                headers, rows, [_fmt_for(h) for h in headers])
    lvl_col = headers.index("等級") + 1
    for i in range(len(rows)):
        c = ws.cell(r0 + 2 + i, lvl_col)
        if c.value in LEVEL_FILL:
            c.fill = PatternFill("solid", fgColor=LEVEL_FILL[c.value])
    for j, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(j)].width = 60 if h == "建議" else (24 if h == "商品" else 12)


def write_excel(path, periods, ranges, daily, trend, ai_text=""):
    wb = Workbook()
    wb.remove(wb.active)
    if ai_text:
        ws = wb.create_sheet("AI分析")
        ws.column_dimensions["A"].width = 120
        ws.cell(1, 1, f"AI 廣告效益分析（模型 {C.LLM_MODEL}）").font = Font(bold=True, size=14)
        for i, line in enumerate(ai_text.splitlines(), 3):
            ws.cell(i, 1, line).alignment = Alignment(wrap_text=True, vertical="top")
    for name in ("昨天", "近3天", "近7天"):
        write_period_sheet(wb, name, periods[name], *ranges[name])

    s, e = ranges["近7天"]
    days = pd.DataFrame({"date": [s + dt.timedelta(days=i) for i in range((e - s).days + 1)]})
    dt_tot = days.merge(daily.groupby("date", as_index=False)[NUM].sum(), on="date", how="left").fillna(0)
    write_trend_sheet(wb, add_metrics(dt_tot), trend)

    ws = wb.create_sheet("每日明細")
    det = daily.assign(product=daily["sku"].map(product_key))   # 商品欄放商品編號，商品編號欄放尺寸顏色 SKU
    det = add_metrics(det.sort_values(["date", "product", "sku"]))
    cols = [("日期", "date", "yyyy/mm/dd")] + REPORT_COLS
    write_table(ws, 1, "每日 × 尺寸顏色 SKU 明細", [h for h, _, _ in cols],
                [[r[f] for _, f, _ in cols] for _, r in det.iterrows()], [f for *_, f in cols])
    wb.save(path)


# ============================================================
# 5. 寫回資料庫（長期趨勢用）
# ============================================================
def save_summary(engine, daily, start, end):
    out = add_metrics(daily)
    out["report_date"] = pd.to_datetime(out["date"])
    out = out.drop(columns=["date"])
    schema = C.DB_SCHEMA if _is_pg(engine) else None
    with engine.begin() as conn:
        if inspect(conn).has_table(C.SUMMARY_TABLE, schema=schema):
            conn.execute(text(f"DELETE FROM {_tbl(engine, C.SUMMARY_TABLE)} "
                              f"WHERE report_date >= :s AND report_date <= :e"),
                         {"s": f"{start} 00:00:00", "e": f"{end} 23:59:59"})
        out.to_sql(C.SUMMARY_TABLE, conn, schema=schema, if_exists="append", index=False)


# ============================================================
# 6. 主流程
# ============================================================
def run(report_date: dt.date, db_url: str):
    engine = create_engine(db_url)
    start = report_date - dt.timedelta(days=C.LOOKBACK_DAYS - 1)
    ranges = {
        "昨天": (report_date, report_date),
        "近3天": (report_date - dt.timedelta(days=2), report_date),
        "近7天": (start, report_date),
    }
    log.info("抓取 %s ~ %s", start, report_date)
    orders, ads = load_orders(engine, start, report_date), load_ads(engine, start, report_date)
    log.info("訂單商品 %d 筆、廣告 %d 筆", len(orders), len(ads))

    daily = build_daily(orders, ads)            # 尺寸/顏色 SKU 層級（明細、寫回資料庫）
    pdaily = to_product_level(daily)            # 商品層級（報表、趨勢、AI）
    log.info("SKU %d 個 → 商品 %d 個", daily["sku"].nunique(), pdaily["sku"].nunique())
    periods = {k: summarize(pdaily, *v) for k, v in ranges.items()}
    trend = build_trend({k: v[v["product"] != "合計"] for k, v in periods.items()})

    os.makedirs(C.OUTPUT_DIR, exist_ok=True)
    path = os.path.join(C.OUTPUT_DIR, f"amazon_report_{report_date:%Y%m%d}.xlsx")
    log.info("呼叫 AI 分析（%s）…", C.LLM_MODEL)
    ai_text = ai_analysis(periods, trend)
    write_excel(path, periods, ranges, daily, trend, ai_text)
    log.info("報表輸出：%s", path)

    if C.SAVE_SUMMARY_TO_DB and not daily.empty:
        try:
            save_summary(engine, daily, start, report_date)
            log.info("已寫回 %s", _tbl(engine, C.SUMMARY_TABLE))
        except Exception as e:  # 例如帳號沒有建表權限 → 不影響 Excel 報表
            log.warning("寫回 %s 失敗（Excel 報表已產出）：%s", C.SUMMARY_TABLE, e)

    # 終端機摘要
    print(f"\n=== 廣告效益摘要（報表日 {report_date}）===")
    print(f"{'期間':<6}{'銷售額¥':>12}{'廣告花費¥':>12}{'ROAS':>8}{'廣告ROAS':>10}{'ACOS':>8}{'TACoS':>8}")
    for k, df in periods.items():
        t = df.iloc[-1]
        print(f"{k:<6}{t.sales_jpy:>12,.0f}{t.cost:>12,.0f}{t.roas:>8.2f}{t.ad_roas:>10.2f}"
              f"{t.acos:>8.1%}{t.tacos:>8.1%}")
    warn = trend[trend["等級"].isin(["警示", "注意"])]
    if not warn.empty:
        print("\n需要注意的 SKU：")
        for _, r in warn.iterrows():
            print(f"  [{r['等級']}] {r['商品編號']}  {r['建議']}")
    if ai_text:
        print(f"\n=== AI 分析 ===\n{ai_text}")
    return path


# ============================================================
# 試跑用假資料
# ============================================================
def make_demo_db(path: str, report_date: dt.date) -> str:
    if os.path.exists(path):
        os.remove(path)
    engine = create_engine(f"sqlite:///{path}")
    skus = {"#25137": ("黑色尖頭高跟鞋", 4800, 0.03), "#25079": ("米色休閒鞋", 5200, 0.0),
            "#25173": ("棕色樂福鞋", 5500, 0.02), "#25121": ("白色帆布鞋", 4500, 0.005),
            "#SA_403": ("灰色運動鞋", 6200, 0.01)}
    rnd = random.Random(42)
    orders, ads = [], []
    for d in range(10):
        day = report_date - dt.timedelta(days=d)
        for sku, (title, price, cvr) in skus.items():
            imp = rnd.randint(2000, 30000)
            clk = int(imp * rnd.uniform(0.0015, 0.003))
            ad_o = sum(rnd.random() < cvr for _ in range(clk))
            arow = {"date": day.isoformat(), "sku": sku, "asin": "B0" + sku[-5:],
                    "campaign": "SP-" + sku, "impressions": imp, "clicks": clk,
                    "cost": round(clk * rnd.uniform(35, 55)), "ad_orders": ad_o,
                    "ad_units": ad_o, "ad_sales": ad_o * price}
            ads.append({C.ADS_COLS[k]: v for k, v in arow.items()})  # 用 config 的欄位名
            for n in range(ad_o + rnd.randint(0, 2)):
                local = dt.datetime.combine(day, dt.time(rnd.randint(0, 23), rnd.randint(0, 59)), TZ)
                row = {"order_id": f"503-{d}{n}-{sku}", "status": "Shipped",
                       "purchase_date": local.astimezone(UTC).strftime("%Y-%m-%d %H:%M:%S"),
                       "sku": sku, "asin": "B0" + sku[-5:], "title": title, "qty": 1, "item_price": price}
                orders.append({C.SP_COLS[k]: v for k, v in row.items()})  # 用 config 的欄位名
    pd.DataFrame(orders).to_sql(C.SP_TABLE, engine, index=False)
    pd.DataFrame(ads).to_sql(C.ADS_TABLE, engine, index=False)
    return f"sqlite:///{path}"


def show_schema(db_url: str):
    """列出資料庫所有資料表、欄位與型別、筆數，用來對照 config.py 的欄位設定。"""
    engine = create_engine(db_url)
    cols = pd.read_sql(text(
        "SELECT table_schema, table_name, column_name, data_type FROM information_schema.columns "
        "WHERE table_schema NOT IN ('pg_catalog', 'information_schema') "
        "ORDER BY table_schema, table_name, ordinal_position"), engine)
    if cols.empty:
        print("資料庫裡沒有資料表")
        return
    with engine.connect() as conn:
        for (schema, table), g in cols.groupby(["table_schema", "table_name"], sort=False):
            try:
                n = conn.execute(text(f'SELECT COUNT(*) FROM "{schema}"."{table}"')).scalar()
            except Exception:
                n = "?"
            print(f"\n== {schema}.{table}  ({n} 筆) ==")
            for _, r in g.iterrows():
                print(f"   {r.column_name:<35} {r.data_type}")

    # 上面只列得出「有權限」的表；這裡列出資料庫裡全部的表與 view，含沒權限的
    if _is_pg(engine):
        allt = pd.read_sql(text(
            "SELECT schemaname AS s, tablename AS t, 'table' AS kind FROM pg_catalog.pg_tables "
            "WHERE schemaname NOT IN ('pg_catalog', 'information_schema') "
            "UNION ALL SELECT schemaname, viewname, 'view' FROM pg_catalog.pg_views "
            "WHERE schemaname NOT IN ('pg_catalog', 'information_schema') ORDER BY 1, 2"), engine)
        seen = set(zip(cols.table_schema, cols.table_name))
        hidden = [r for r in allt.itertuples() if (r.s, r.t) not in seen]
        print(f"\n== 資料庫內全部資料表/view 共 {len(allt)} 個 ==")
        for r in allt.itertuples():
            print(f"   {r.s}.{r.t}  ({r.kind}){'  ← 目前帳號沒有讀取權限' if (r.s, r.t) in {(h.s, h.t) for h in hidden} else ''}")


FAKE_CAMPAIGN = "FAKE_DEMO"   # 假廣告資料的 campaign_id，用來辨識與清除


def clear_fake_ads(engine) -> int:
    schema = C.DB_SCHEMA if _is_pg(engine) else None
    if not inspect(engine).has_table(C.ADS_TABLE, schema=schema):
        return 0
    with engine.begin() as conn:
        return conn.execute(text(f"DELETE FROM {_tbl(engine, C.ADS_TABLE)} WHERE campaign_id = :c"),
                            {"c": FAKE_CAMPAIGN}).rowcount


def fake_ads(engine, end: dt.date, days: int = 30, seed: int = 42):
    """依真實訂單的 SKU 與每日銷量，產生看起來合理的假廣告資料寫進廣告表。
    全部標記 campaign_id = FAKE_DEMO，之後可用 --clear-fake-ads 一鍵刪除。"""
    start = end - dt.timedelta(days=days - 1)
    c = C.SP_COLS
    skus = pd.read_sql(text(
        f"SELECT DISTINCT {c['sku']} AS sku, {c['asin']} AS asin FROM {_tbl(engine, C.SP_TABLE)} "
        f"WHERE {c['sku']} IS NOT NULL"), engine).drop_duplicates("sku")
    if skus.empty:
        raise RuntimeError("訂單表裡找不到任何 SKU，無法產生假廣告資料")
    orders = load_orders(engine, start, end)
    real = orders.groupby(["date", "sku"])[["units", "sales_jpy"]].sum()

    rnd = random.Random(seed)
    # 廣告花費依「該商品的實際日均銷售額」等比例產生，規模才會跟真實營收相符
    # 同一商品（例如 #25137）的各尺寸顏色共用一組體質，讓商品之間有好有壞
    avg_sales = orders.groupby("sku")["sales_jpy"].sum() / days
    grp_avg = avg_sales.groupby(avg_sales.index.map(product_key)).mean()
    grp_profile = {}
    for g in skus.sku.map(product_key).unique():
        grp_profile[g] = {
            "acos": rnd.choice([rnd.uniform(0.10, 0.25), rnd.uniform(0.25, 0.45), rnd.uniform(0.45, 0.9)]),
            "ctr": rnd.uniform(0.0018, 0.0045), "cpc": rnd.uniform(30, 60),
            "ad_share": rnd.uniform(0.3, 0.7),            # 廣告帶來的訂單佔實際訂單的比例
        }
    rows = []
    for s, asin in zip(skus.sku, skus.asin):
        g = product_key(s)
        p = grp_profile[g]
        if rnd.random() < 0.25:                           # 約 1/4 的尺寸顏色沒有投廣告
            continue
        # 這個尺寸顏色的日均預算：有銷售的照銷售額 × ACOS；沒銷售的給商品平均的一小部分
        base = avg_sales.get(s, 0) or grp_avg.get(g, 0) * 0.2
        base_cost = max(base * p["ad_share"] * p["acos"], 30)   # 預期廣告銷售額 × ACOS
        for i in range(days):
            day = start + dt.timedelta(days=i)
            cost = round(base_cost * rnd.uniform(0.6, 1.4))
            clk = max(int(cost / p["cpc"]), 0)
            imp = int(clk / p["ctr"] * rnd.uniform(0.8, 1.2)) if clk else rnd.randint(50, 400)
            units, sales = real.loc[(day, s)] if (day, s) in real.index else (0, 0)
            ad_units = sum(rnd.random() < p["ad_share"] for _ in range(int(units)))  # 不超過實際件數
            ad_sales = round(sales / units * ad_units) if units else 0
            rows.append({
                "report_date": day, "campaign_id": FAKE_CAMPAIGN, "ad_group_id": FAKE_CAMPAIGN,
                "ad_id": f"FAKE-{s}", "campaign_name": f"【假資料】SP-{s}",
                "campaign_budget_currency_code": "JPY",
                C.ADS_COLS["sku"]: s, C.ADS_COLS["asin"]: asin,
                C.ADS_COLS["impressions"]: imp, C.ADS_COLS["clicks"]: clk,
                C.ADS_COLS["cost"]: cost,
                C.ADS_COLS["ad_orders"]: ad_units, C.ADS_COLS["ad_units"]: ad_units,
                C.ADS_COLS["ad_sales"]: ad_sales,
            })
    df = pd.DataFrame(rows)
    removed = clear_fake_ads(engine)
    schema = C.DB_SCHEMA if _is_pg(engine) else None
    df.to_sql(C.ADS_TABLE, engine, schema=schema, if_exists="append", index=False)
    print(f"已寫入假廣告資料 {len(df)} 筆（{df[C.ADS_COLS['sku']].nunique()}/{len(skus)} 個 SKU 有投廣告 × "
          f"{days} 天，{start} ~ {end}；總花費 ¥{df[C.ADS_COLS['cost']].sum():,.0f}，"
          f"同期實際銷售 ¥{orders['sales_jpy'].sum():,.0f}）"
          f"{f'，先刪除舊假資料 {removed} 筆' if removed else ''}")
    print(f"清除方式：python report.py --clear-fake-ads")


def run_sql_file(db_url: str, filename: str):
    """執行 sql/ 資料夾裡的 SQL 檔。"""
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sql", filename)
    with open(path, encoding="utf-8") as f:
        sql = f.read()
    engine = create_engine(db_url)
    raw = engine.raw_connection()   # 用原生連線執行，避免 SQL 裡的「:」「%」被當成參數
    try:
        cur = raw.cursor()
        cur.execute(sql)
        raw.commit()
    finally:
        raw.close()
    return engine


def create_views(db_url: str):
    """建立語意層 view（sql/create_views.sql），對話助理會優先查它。"""
    engine = run_sql_file(db_url, "create_views.sql")
    with engine.connect() as conn:
        n = conn.execute(text(f"SELECT COUNT(*) FROM {C.DB_SCHEMA}.{C.SEMANTIC_VIEW}")).scalar()
    print(f"已建立 view {C.DB_SCHEMA}.{C.SEMANTIC_VIEW}（目前 {n} 列）")


def create_ads_table(db_url: str):
    """執行 sql/create_ads_table.sql 建立廣告表（已存在則略過）。"""
    engine = run_sql_file(db_url, "create_ads_table.sql")
    with engine.begin() as conn:
        cols = conn.execute(text(
            "SELECT COUNT(*) FROM information_schema.columns "
            "WHERE table_schema = :s AND table_name = :t"), {"s": C.DB_SCHEMA, "t": C.ADS_TABLE}).scalar()
    print(f"已建立 {C.DB_SCHEMA}.{C.ADS_TABLE}（{cols} 個欄位）")


def open_ssh_tunnel():
    """建立 SSH 通道：本機隨機埠 → 伺服器 → 伺服器上的 PostgreSQL。回傳 (tunnel, db_url)。"""
    from sshtunnel import SSHTunnelForwarder
    if not (C.SSH_PASSWORD or C.SSH_KEY_FILE):
        raise RuntimeError("未設定 SSH 登入方式：請設定環境變數 AMZ_SSH_PASSWORD 或 AMZ_SSH_KEY")
    tunnel = SSHTunnelForwarder(
        (C.SSH_HOST, C.SSH_PORT),
        ssh_username=C.SSH_USER,
        ssh_password=C.SSH_PASSWORD,
        ssh_pkey=C.SSH_KEY_FILE,
        remote_bind_address=(C.DB_HOST, C.DB_PORT),
        local_bind_address=("127.0.0.1", 0),   # 0 = 自動挑空閒埠
    )
    tunnel.start()
    log.info("SSH 通道已建立：127.0.0.1:%d → %s → %s:%d",
             tunnel.local_bind_port, C.SSH_HOST, C.DB_HOST, C.DB_PORT)
    return tunnel, C.make_db_url("127.0.0.1", tunnel.local_bind_port)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", help="報表日 YYYY-MM-DD，預設為市場時間昨天")
    ap.add_argument("--demo", action="store_true", help="用假資料 SQLite 試跑")
    ap.add_argument("--schema", action="store_true", help="列出資料庫的資料表與欄位後結束")
    ap.add_argument("--create-ads-table", action="store_true", help="執行 sql/create_ads_table.sql 建立廣告表")
    ap.add_argument("--create-views", action="store_true", help="執行 sql/create_views.sql 建立對話助理用的 view")
    ap.add_argument("--fake-ads", type=int, nargs="?", const=30, metavar="天數",
                    help="依真實訂單產生假廣告資料寫入廣告表（預設 30 天）")
    ap.add_argument("--clear-fake-ads", action="store_true", help="刪除廣告表裡的假資料")
    args = ap.parse_args()

    os.makedirs(C.OUTPUT_DIR, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                        handlers=[logging.StreamHandler(sys.stdout),
                                  logging.FileHandler(os.path.join(C.OUTPUT_DIR, "report.log"), encoding="utf-8")])

    report_date = (dt.date.fromisoformat(args.date) if args.date
                   else dt.datetime.now(TZ).date() - dt.timedelta(days=1))
    tunnel = None
    try:
        if args.demo:
            db_url = make_demo_db(os.path.join(C.OUTPUT_DIR, "demo.db"), report_date)
        elif C.SSH_ENABLED:
            tunnel, db_url = open_ssh_tunnel()
        else:
            db_url = C.DB_URL
        if args.schema:
            show_schema(db_url)
            return
        if args.create_ads_table:
            create_ads_table(db_url)
            return
        if args.create_views:
            create_views(db_url)
            return
        if args.clear_fake_ads:
            print(f"已刪除假廣告資料 {clear_fake_ads(create_engine(db_url))} 筆")
            return
        if args.fake_ads:
            fake_ads(create_engine(db_url), report_date, args.fake_ads)
            return
        run(report_date, db_url)
    except Exception:
        log.exception("報表產生失敗")
        sys.exit(1)
    finally:
        if tunnel:
            tunnel.stop()


if __name__ == "__main__":
    main()
