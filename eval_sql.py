"""
對話助理「AI 寫 SQL」的正確率評測

做法：準備一組常見問題，標準答案由 pandas 直接從 view 計算（不經過 AI），
再讓 AI 照平常流程寫 SQL、執行，比對結果數字是否正確。

用法：
    python eval_sql.py --demo            # 用假資料 SQLite 評測（不需要連線）
    python eval_sql.py                   # 用真實資料庫評測（透過 SSH 通道，需先 --create-views）
    python eval_sql.py --demo --runs 3   # 每題跑 3 次（AI 每次寫法可能不同，次數越多越準）
    python eval_sql.py --demo --only 7,8 # 只跑指定題號
結果會存成 reports/sql_eval_*.md，失敗的題目會附上 AI 寫的 SQL 方便找原因。
"""
import argparse
import datetime as dt
import logging
import math
import os
import time

import pandas as pd
from sqlalchemy import create_engine

import config as C
import report as R
import chat

# ============================================================
# 標準答案（pandas 直接算，不經過 AI）
# ============================================================
NUM = ["orders", "units", "sales_jpy", "impressions", "clicks", "ad_cost_jpy",
       "ad_orders", "ad_units", "ad_sales_jpy"]


def load_view(engine) -> pd.DataFrame:
    df = pd.read_sql(f"SELECT * FROM {R._tbl(engine, C.SEMANTIC_VIEW)}", engine)
    df["report_date"] = pd.to_datetime(df["report_date"]).dt.date
    df["product"] = df["product"].astype(str)
    for c in NUM:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    return df


class GT:
    def __init__(self, view: pd.DataFrame, yesterday: dt.date):
        self.v, self.y = view, yesterday

    def rng(self, n, off=0):
        end = self.y - dt.timedelta(days=off)
        return self.v[(self.v.report_date > end - dt.timedelta(days=n)) & (self.v.report_date <= end)]

    def by_product(self, n, off=0):
        return self.rng(n, off).groupby("product")[NUM].sum()

    def by_date(self, n, product=None):
        d = self.rng(n)
        if product:
            d = d[d["product"] == product]
        g = d.groupby("report_date")[NUM].sum()
        g.index = g.index.map(str)
        return g


def ratio(a, b):
    return {k: (a[k] / b[k] if b[k] else None) for k in a.index}


def build_cases(g: GT):
    p7, p7prev, p14 = g.by_product(7), g.by_product(7, 7), g.by_product(14)
    y, y1 = g.by_product(1), g.by_product(1, 1)
    t7 = p7.sum()
    roas7 = ratio(p7["ad_sales_jpy"], p7["ad_cost_jpy"])
    worst = min(v for v in roas7.values() if v is not None)
    d7_25137 = g.by_date(7, "25137")
    cases = [
        # (題號, 類別, 問題, 檢查方式, 標準答案, 先問的問題[多輪用])
        (1, "加總", "近7天每個商品的銷售額？", "key", [p7["sales_jpy"].to_dict()], None),
        (2, "加總", "昨天的總銷售額是多少？", "scalar", y["sales_jpy"].sum(), None),
        (3, "加總", "近7天每個商品的訂單數和件數？", "key",
         [p7["orders"].to_dict(), p7["units"].to_dict()], None),
        (4, "加總", "前天每個商品的廣告花費？", "key", [y1["ad_cost_jpy"].to_dict()], None),
        (5, "加總", "近3天每天的總銷售額？", "key", [g.by_date(3)["sales_jpy"].to_dict()], None),
        (6, "加總", "近14天每個商品的廣告點擊數？", "key", [p14["clicks"].to_dict()], None),
        (7, "比率", "近7天每個商品的廣告ROAS？", "key", [roas7], None),
        (8, "比率", "近7天每個商品的ACOS？", "key", [ratio(p7["ad_cost_jpy"], p7["ad_sales_jpy"])], None),
        (9, "比率", "近7天每個商品的點擊率？", "key", [ratio(p7["clicks"], p7["impressions"])], None),
        (10, "比率", "近7天每個商品的廣告轉換率？", "key", [ratio(p7["ad_orders"], p7["clicks"])], None),
        (11, "比率", "近7天每個商品的TACOS？", "key", [ratio(p7["ad_cost_jpy"], p7["sales_jpy"])], None),
        (12, "比率", "近7天整體的ROAS是多少？", "scalar", t7["sales_jpy"] / t7["ad_cost_jpy"], None),
        (13, "比率", "近7天每個商品的CPC（平均點擊成本）？", "key",
         [ratio(p7["ad_cost_jpy"], p7["clicks"])], None),
        (14, "比較", "近7天跟前7天比，每個商品的銷售額成長率？", "key",
         [{k: ((p7.loc[k, "sales_jpy"] - p7prev.loc[k, "sales_jpy"]) / p7prev.loc[k, "sales_jpy"]
                if k in p7prev.index and p7prev.loc[k, "sales_jpy"] else None) for k in p7.index}], None),
        (15, "比較", "昨天跟前天比，總銷售額差多少？", "scalar",
         y["sales_jpy"].sum() - y1["sales_jpy"].sum(), None),
        (16, "比較", "近7天銷售額最高的商品是哪個？", "top", {p7["sales_jpy"].idxmax()}, None),
        (17, "比較", "近7天廣告ROAS最差的商品是哪個？", "top",
         {k for k, v in roas7.items() if v is not None and abs(v - worst) < 1e-9}, None),
        (18, "比較", "近7天每個商品的銷售額占比？", "key",
         [(p7["sales_jpy"] / t7["sales_jpy"]).to_dict()], None),
        (19, "比較", "近7天每個商品平均每天的銷售額？", "key", [(p7["sales_jpy"] / 7).to_dict()], None),
        (20, "多輪", "那前7天呢？", "key", [p7prev["sales_jpy"].to_dict()], "近7天每個商品的銷售額？"),
        (21, "多輪", "那25137每天的呢？", "key",
         [ratio(d7_25137["ad_sales_jpy"], d7_25137["ad_cost_jpy"])], "近7天每個商品的廣告ROAS？"),
    ]
    return cases


# ============================================================
# 比對（不管欄位名稱、順序、有沒有多一列合計；比率接受百分比寫法）
# ============================================================
def close(x: float, v: float) -> bool:
    if abs(x - v) <= max(abs(v) * 0.01, 0.0006):
        return True
    return abs(x - v * 100) <= max(abs(v * 100) * 0.01, 0.06)        # 0.0312 寫成 3.12（%）


def row_numbers(row) -> list[float]:
    out = []
    for c in row:
        try:
            f = float(c)
            if not math.isnan(f):
                out.append(f)
        except (TypeError, ValueError):
            pass
    return out


def norm(s) -> str:
    return str(s).strip().lstrip("#")


def check(df: pd.DataFrame, kind: str, expected) -> tuple[bool, str]:
    if df is None or df.empty:
        return False, "結果是空的"
    if kind == "scalar":
        nums = [x for _, r in df.iterrows() for x in row_numbers(r)]
        return (any(close(x, expected) for x in nums),
                f"找不到 {expected:.4f}" if not any(close(x, expected) for x in nums) else "")
    if kind == "top":
        first = next((r for _, r in df.iterrows() if "合計" not in map(str, r.values)), None)
        ok = first is not None and any(norm(c) in expected for c in first.values)
        return ok, "" if ok else f"第一列應該是 {expected}"
    # key：每個商品／日期的數字都要對
    for metric in expected:
        for key, v in metric.items():
            if v is None or (isinstance(v, float) and math.isnan(v)):
                continue                                   # 分母為 0，任何寫法都接受
            rows = [r for _, r in df.iterrows() if any(norm(c) == norm(key) for c in r.values)]
            if not rows:
                if abs(v) < 1e-9:                          # 值為 0 的列沒出現也算對
                    continue
                return False, f"缺少 {key}"
            if not any(close(x, float(v)) for r in rows for x in row_numbers(r)):
                return False, f"{key} 應為 {float(v):.4f}"
    return True, ""


# ============================================================
# 主程式
# ============================================================
def main():
    ap = argparse.ArgumentParser(description="評測 AI 寫 SQL 的正確率")
    ap.add_argument("--demo", action="store_true", help="用假資料 SQLite")
    ap.add_argument("--runs", type=int, default=1, help="每題跑幾次")
    ap.add_argument("--only", help="只跑指定題號，例如 7,8,14")
    args = ap.parse_args()
    logging.basicConfig(level=logging.WARNING)
    logging.getLogger("paramiko").setLevel(logging.WARNING)

    tunnel = None
    try:
        if args.demo:
            os.makedirs(C.OUTPUT_DIR, exist_ok=True)
            url = R.make_demo_db(os.path.join(C.OUTPUT_DIR, "eval_demo.db"),
                                 dt.datetime.now(R.TZ).date() - dt.timedelta(days=1))
            with create_engine(url).begin() as conn:
                conn.exec_driver_sql(chat.SQLITE_DEMO_VIEW)
        elif C.SSH_ENABLED:
            tunnel, url = R.open_ssh_tunnel()
        else:
            url = C.DB_URL
        engine = create_engine(url)
        yesterday = dt.datetime.now(R.TZ).date() - dt.timedelta(days=1)
        cases = build_cases(GT(load_view(engine), yesterday))
        if args.only:
            keep = {int(x) for x in args.only.split(",")}
            cases = [c for c in cases if c[0] in keep]

        agent = chat.ChatAgent(engine, emit=lambda *a: None)     # 不印過程
        rows = []
        total = len(cases) * args.runs
        n = 0
        for run in range(args.runs):
            for no, cat, q, kind, exp, prev in cases:
                n += 1
                agent.history.clear()
                t0 = time.time()
                try:
                    if prev:                                      # 多輪：先問前一題，放進對話紀錄
                        p0 = agent.plan_sql(prev)
                        d0 = p0["df"]
                        agent.history.append({"q": prev, "sql": p0["sql"], "answer": "（略）",
                                              "result": "" if d0 is None else
                                              f"{len(d0)} 列，欄位 {list(d0.columns)}；前 5 列：{d0.head(5).to_dict('records')}"})
                    p = agent.plan_sql(q)
                    if p["action"] == "answer":
                        status, why = "沒查SQL", p["answer"][:60]
                    elif p["error"]:
                        status, why = "執行失敗", p["error"][:120]
                    else:
                        ok, why = check(p["df"], kind, exp)
                        status = "正確" if ok else "答案錯"
                except Exception as e:
                    p, status, why = {"sql": "", "fixes": 0}, "程式錯誤", str(e)[:120]
                sec = time.time() - t0
                rows.append({"題號": no, "類別": cat, "問題": q, "第幾次": run + 1, "結果": status,
                             "修正次數": p.get("fixes", 0), "秒數": round(sec, 1), "原因": why,
                             "SQL": p.get("sql", "")})
                mark = "✅" if status == "正確" else "❌"
                fix = f"（修正 {p.get('fixes', 0)} 次）" if p.get("fixes") else ""
                print(f"[{n}/{total}] {mark} Q{no:<2} {q:<28} {status}{fix} {why} {sec:.0f}s", flush=True)

        # ---- 統計 ----
        df = pd.DataFrame(rows)
        acc = (df["結果"] == "正確").mean()
        print("\n========== 評測結果 ==========")
        print(f"資料：{'假資料 SQLite' if args.demo else '真實資料庫'}　模型：{C.LLM_MODEL}　"
              f"thinking：{C.LLM_THINKING}　共 {len(df)} 次")
        print(f"整體正確率：{acc:.0%}　平均每題 {df['秒數'].mean():.0f} 秒　"
              f"第一次就成功執行：{(df['修正次數'] == 0).mean():.0%}")
        print("\n依類別：")
        print(df.groupby("類別")["結果"].apply(lambda s: f"{(s == '正確').mean():.0%}（{(s == '正確').sum()}/{len(s)}）")
              .to_string())
        print("\n錯誤類型：")
        print(df["結果"].value_counts().to_string())

        os.makedirs(C.OUTPUT_DIR, exist_ok=True)
        path = os.path.join(C.OUTPUT_DIR, f"sql_eval_{dt.datetime.now():%Y%m%d_%H%M%S}.md")
        with open(path, "w", encoding="utf-8") as f:
            f.write(f"# SQL 評測結果\n\n- 資料：{'假資料' if args.demo else '真實資料庫'}\n"
                    f"- 模型：{C.LLM_MODEL}（thinking={C.LLM_THINKING}）\n- 次數：{len(df)}\n"
                    f"- **整體正確率：{acc:.0%}**\n\n")
            cols = [c for c in df.columns if c != "SQL"]
            f.write("| " + " | ".join(cols) + " |\n|" + "---|" * len(cols) + "\n")
            for r in rows:
                f.write("| " + " | ".join(str(r[c]).replace("|", "／").replace("\n", " ") for c in cols) + " |\n")
            f.write("\n## 失敗的 SQL\n")
            for r in rows:
                if r["結果"] != "正確":
                    f.write(f"\n### Q{r['題號']} {r['問題']}（{r['結果']}：{r['原因']}）\n```sql\n{r['SQL']}\n```\n")
        print(f"\n詳細結果：{path}")
    finally:
        if tunnel:
            tunnel.stop()


if __name__ == "__main__":
    main()
