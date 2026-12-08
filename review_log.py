"""
檢視對話助理的問答紀錄，找出「可能答錯」的題目

用法：
    python review_log.py              # 近 30 天
    python review_log.py --days 7     # 近 7 天
    python review_log.py --all        # 列出全部題目（不只有問題的）
    python review_log.py --days 1     # 每日排程用：存成 reports/log_review/log_review_年-月-日.md
結果同時存成 reports/log_review/ 裡的 .md 檔，可以直接貼給開發者，
再把真的答錯的題目加進 eval_sql.py 的題庫（附標準答案），之後修改 prompt 時就能自動檢查。

「有問題」的定義：使用者按 👎、SQL 執行失敗、出現 ⚠ 警示（例如 AI 輸出不是 SQL）、查詢結果 0 列、AI 沒查資料就直接回答
（只用標準函式庫，不需要資料庫連線）
"""
import argparse
import datetime as dt
import glob
import json
import os
from collections import Counter

import config as C

LOG_DIR = os.path.join(C.OUTPUT_DIR, "chat_log")


def load(days: int | None):
    turns, feedback = {}, {}
    since = None if days is None else dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=days)
    for path in sorted(glob.glob(os.path.join(LOG_DIR, "*.jsonl"))):
        with open(path, encoding="utf-8") as f:
            for line in f:
                try:
                    r = json.loads(line)
                except json.JSONDecodeError:
                    continue
                if r.get("type") == "feedback":
                    feedback[r["id"]] = r            # 同一題按多次，以最後一次為準
                elif r.get("type") == "turn":
                    if since and dt.datetime.fromisoformat(r["time"]) < since:
                        continue
                    turns[r["id"]] = r
    for rid, fb in feedback.items():
        if rid in turns:
            turns[rid]["feedback"] = fb["feedback"]
    return list(turns.values())


def problems(t: dict) -> list[str]:
    p = []
    if t.get("feedback") == "bad":
        p.append("👎 使用者回報答錯")
    if t.get("error"):
        p.append("執行失敗")
    if t.get("warn"):
        p.append("AI 未產生 SQL" if "沒有產生 SQL" in t["warn"] or "不是 SQL" in t["warn"] else "⚠ 警示")
    if t.get("action") == "sql" and not t.get("error") and t.get("rows") == 0:
        p.append("查無資料")
    if t.get("action") == "answer":
        p.append("沒查資料直接回答")
    return p


def main():
    ap = argparse.ArgumentParser(description="檢視問答紀錄")
    ap.add_argument("--days", type=int, default=30)
    ap.add_argument("--all", action="store_true", help="列出全部題目")
    args = ap.parse_args()

    turns = sorted(load(args.days), key=lambda t: t["time"])
    if not turns:
        print(f"{dt.datetime.now():%Y-%m-%d %H:%M} 近 {args.days} 天沒有問答紀錄（{LOG_DIR}）")
        return
    n = len(turns)
    tagged = [(t, problems(t)) for t in turns]
    bad = [(t, p) for t, p in tagged if p]
    cnt = Counter(x for _, p in tagged for x in p)
    fb = Counter(t.get("feedback") for t in turns if t.get("feedback"))
    secs = [t["seconds"] for t in turns if t.get("seconds") is not None]

    lines = [f"# 問答紀錄檢視（近 {args.days} 天）", "",
             f"- 題數：{n}（網頁 {sum(t.get('source') == 'web' for t in turns)}、"
             f"終端機 {sum(t.get('source') != 'web' for t in turns)}）",
             f"- 平均回答時間：{sum(secs) / len(secs):.0f} 秒" if secs else "- 平均回答時間：—",
             f"- 使用者回饋：👍 {fb.get('good', 0)}　👎 {fb.get('bad', 0)}",
             f"- **可能有問題：{len(bad)} 題（{len(bad) / n:.0%}）**"]
    for k, v in cnt.most_common():
        lines.append(f"  - {k}：{v}")
    lines += ["", "## 可能有問題的題目" if not args.all else "## 全部題目", ""]

    for t, p in (tagged if args.all else bad):
        lines.append(f"### {t['time'][:16].replace('T', ' ')}　{t['question']}")
        lines.append(f"- 狀況：{'、'.join(p) if p else '正常'}　｜　{t.get('seconds')} 秒　｜　"
                     f"結果 {t.get('rows')} 列　｜　修正 {t.get('fixes', 0)} 次　｜　{t.get('model')}")
        if t.get("error"):
            lines.append(f"- 錯誤：{t['error']}")
        if t.get("warn"):
            lines.append(f"- 警示：{t['warn'].replace(chr(10), '；')}")
        if t.get("sql"):
            lines += ["```sql", t["sql"].strip(), "```"]
        lines.append("")

    text = "\n".join(lines)
    print(text)
    out_dir = os.path.join(C.OUTPUT_DIR, "log_review")
    os.makedirs(out_dir, exist_ok=True)
    # 每日排程（--days 1）→ log_review_2026-11-13.md；其他 → 加上時間避免覆蓋
    name = f"log_review_{dt.date.today()}.md" if args.days == 1 and not args.all \
        else f"log_review_{dt.datetime.now():%Y%m%d_%H%M%S}_{args.days}d.md"
    path = os.path.join(out_dir, name)
    with open(path, "w", encoding="utf-8") as f:
        f.write(text)
    print(f"\n已存成 {path}")


if __name__ == "__main__":
    main()
