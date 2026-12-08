"""
Amazon 資料對話助理：網頁版（Streamlit）

啟動：
    streamlit run web.py              # 連真實資料庫（透過 SSH 通道）
    streamlit run web.py -- --demo    # 用假資料 SQLite 試玩
開啟瀏覽器 http://localhost:8501 （同一個區網的電腦可用 http://<這台電腦 IP>:8501）
"""
import argparse
import datetime as dt
import io
import logging
import os
import re
import sys
import time

import pandas as pd
import streamlit as st
from sqlalchemy import create_engine

import config as C
import report as R
import chat
import llm_client
st.set_page_config(page_title="Amazon 銷售與廣告資訊系統", page_icon="📊", layout="wide")
logging.getLogger("paramiko").setLevel(logging.WARNING)

EXAMPLES = [
    "七月份的25137賣了多少雙？",
    "九月份整個月的ROAS？",
    "十月份總共花了多少廣告費？",
    "庫存總共有多少？",
    "十月每周的廣告費趨勢怎麼變化？",
]


def _args():
    ap = argparse.ArgumentParser()
    ap.add_argument("--demo", action="store_true")
    return ap.parse_known_args(sys.argv[1:])[0]


@st.cache_resource(show_spinner="連線資料庫中…")
def get_engine(demo: bool):
    """整個網頁伺服器共用一個連線（SSH 通道開著不關）"""
    if demo:
        os.makedirs(C.OUTPUT_DIR, exist_ok=True)
        url = R.make_demo_db(os.path.join(C.OUTPUT_DIR, "web_demo.db"),
                             dt.datetime.now(R.TZ).date() - dt.timedelta(days=1))
        with create_engine(url).begin() as conn:
            conn.exec_driver_sql(chat.SQLITE_DEMO_VIEW)
        return create_engine(url)
    if C.SSH_ENABLED:
        tunnel, url = R.open_ssh_tunnel()
        get_engine.tunnel = tunnel          # 留住參考，避免通道被回收
        return create_engine(url, pool_pre_ping=True)
    return create_engine(C.DB_URL, pool_pre_ping=True)


@st.cache_data(ttl=300, show_spinner=False)
def server_models() -> list[str]:
    """AI 伺服器上的模型清單（5 分鐘更新一次）；連不到時只列 config 的預設模型"""
    try:
        names = llm_client.list_models()
    except Exception as e:
        logging.warning("讀不到模型清單：%s", e)
        names = []
    return names if C.LLM_MODEL in names else [C.LLM_MODEL, *names]


def md(text: str) -> str:
    """Streamlit 的 Markdown 會把 $ 當數學公式、~ 當刪除線，先跳脫"""
    text = text.replace("$", r"\$").replace("~", r"\~")
    # AI 常用 # / ## 當標題，網頁上太大 → 一律縮成小標題
    return re.sub(r"(?m)^#{1,3}\s", "#### ", text)


def to_excel(df: pd.DataFrame, sql: str) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as w:
        chat.excel_safe_frame(df).to_excel(w, sheet_name="結果", index=False)
        pd.DataFrame({"SQL": [sql]}).to_excel(w, sheet_name="SQL", index=False)
        pd.DataFrame({"說明": ["有時區的日期時間已轉為日本時間（Asia/Tokyo），移除時區標記以相容 Excel；原本沒有時區的值保持不變。"]}).to_excel(w, sheet_name="說明", index=False)
    return buf.getvalue()


def show_turn(t: dict, key: str):
    """畫出一則 AI 回覆（歷史紀錄重畫時用）"""
    for s in t.get("sqls", []):
        with st.expander("查看 SQL" if not s.get("error") else "查看 SQL（執行失敗）"):
            st.code(s["sql"], language="sql")
            if s.get("error"):
                st.error(s["error"])
    df = t.get("df")
    if df is not None and not df.empty:
        st.dataframe(df, hide_index=True, use_container_width=True)
        st.download_button("下載 Excel", to_excel(df, t["sqls"][-1]["sql"]), key=key,
                           file_name=f"query_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if t.get("answer"):
        st.markdown(md(t["answer"]))
    if t.get("warn"):
        st.warning(t["warn"])
    if t.get("log_id"):                 # 👍/👎：答錯的題目之後會加進評測題庫
        fk = f"fb_{t['log_id']}"
        st.feedback("thumbs", key=fk, on_change=_send_feedback, args=(t["log_id"], fk))
        if st.session_state.get(fk) == 0:
            st.caption("感謝回報！這題會被記錄下來，之後用來改善 AI。")


def _send_feedback(log_id: str, key: str):
    v = st.session_state.get(key)
    if v is not None:
        chat.write_feedback(log_id, good=(v == 1))


# ------------------------------------------------------------
# 初始化
# ------------------------------------------------------------
args = _args()
try:
    engine = get_engine(args.demo)
except Exception as e:
    st.error(f"資料庫連線失敗：{e}")
    st.info("請確認已設定環境變數 AMZ_SSH_PASSWORD / AMZ_DB_PASSWORD，或用 `streamlit run web.py -- --demo` 試玩。")
    st.stop()

if "agent" not in st.session_state:
    with st.spinner("讀取資料表結構中…"):
        st.session_state.agent = chat.ChatAgent(engine, source="web")
    st.session_state.messages = []
agent: chat.ChatAgent = st.session_state.agent

# ------------------------------------------------------------
# 側邊欄
# ------------------------------------------------------------
with st.sidebar:
    st.header("📊 Amazon 資料助理")
    st.caption("🧪 試玩資料" if args.demo else "🟢 已連線真實資料庫")
    models = server_models()
    # 只改這個使用者用的模型（存在 session_state），不改全域設定
    model = st.selectbox("模型", models, key="model",
                         index=models.index(C.LLM_MODEL),
                         format_func=lambda n: f"{n}（預設）" if n == C.LLM_MODEL else n)
    llm_client.MODEL_OVERRIDE.set(model)
    thinking_options = {"預設": None, "關閉": False, "低": "low", "中": "medium", "高": "high"}
    thinking = st.selectbox("思考", list(thinking_options), key="thinking",
                            index=list(thinking_options).index("關閉"),
                            help="關閉（預設）最快。「預設」= 依 config.py：規劃 SQL 不思考、分析結果用中等思考。"
                                 "開越高越仔細但越慢。gpt-oss 無法完全關閉，選「關閉」時會用最低程度。")
    llm_client.THINKING_OVERRIDE.set(thinking_options[thinking])
    style = st.radio("回答風格", ["詳細", "精簡"],
                     index=0 if C.LLM_ANSWER_STYLE == "detailed" else 1)
    # 只改這個使用者的對話，不改全域設定（否則多人同時使用會互相影響）
    agent.answer_style = "detailed" if style.startswith("詳細") else "brief"
    if st.button("🗑️ 清除對話", use_container_width=True):
        agent.history.clear()
        st.session_state.messages = []
        st.rerun()
    st.divider()
    st.markdown("**範例問題**")
    for q in EXAMPLES:
        if st.button(q, use_container_width=True):
            st.session_state.pending = q
    st.divider()
    st.caption("小技巧：輸入 `sql: SELECT ...` 可以直接執行自己寫的查詢（只允許查詢，不會改到資料）。\n\n"
               "表格裡的數字由資料庫計算；AI 只負責解讀。出現 ⚠ 時請核對數字。\n\n"
               "答錯了請按回答下方的 👎，會幫助我們改善 AI。")

# ------------------------------------------------------------
# 對話紀錄
# ------------------------------------------------------------
st.title("Amazon 銷售與廣告資訊系統")
if not st.session_state.messages:
    st.info("直接用中文問問題，例如「近七天銷售如何？」，AI 會查資料庫並分析。左側有範例問題。")

for i, m in enumerate(st.session_state.messages):
    with st.chat_message(m["role"]):
        if m["role"] == "user":
            st.markdown(md(m["content"]))
        else:
            show_turn(m, key=f"dl_{i}")

# ------------------------------------------------------------
# 新問題
# ------------------------------------------------------------
question = st.chat_input("輸入問題…（例如：近7天廣告ROAS最差的是哪個商品？）")
question = question or st.session_state.pop("pending", None)
if question:
    st.session_state.messages.append({"role": "user", "content": question})
    with st.chat_message("user"):
        st.markdown(md(question))

    with st.chat_message("assistant"):
        turn = {"role": "assistant", "sqls": [], "df": None, "answer": "", "warn": ""}
        status = st.status("AI 處理中…", expanded=False)
        body = st.container()
        ui = {"answer": None, "text": "", "last": 0.0}

        def emit(kind, data=None):
            if kind == "step":
                status.update(label=f"{data}…")
            elif kind == "sql":
                turn["sqls"].append({"sql": data})
                with status:
                    st.code(data, language="sql")
            elif kind == "sql_error":
                turn["sqls"][-1]["error"] = data
                with status:
                    st.error(f"執行失敗：{data}")
            elif kind == "table":
                turn["df"] = data
                status.update(label=f"取得 {len(data)} 列資料")
                with body:
                    if not data.empty:
                        st.dataframe(data, hide_index=True, use_container_width=True)
            elif kind == "answer_start":
                status.update(label="AI 撰寫分析中…")
                with body:
                    ui["answer"] = st.empty()
            elif kind == "token":
                ui["text"] += data
                now = time.time()
                if ui["answer"] is not None and now - ui["last"] > 0.08:   # 太頻繁重畫會卡
                    ui["answer"].markdown(md(ui["text"]) + " ▌")
                    ui["last"] = now
            elif kind == "answer_end":
                if ui["answer"] is not None:
                    ui["answer"].markdown(md(ui["text"]))
            elif kind == "warn":
                # 一題可能有多個警示（例如「不是 SQL」→ 重試），全部保留
                turn["warn"] = f"{turn['warn']}\n\n{data}" if turn["warn"] else data
                with body:
                    st.warning(data)

        agent.emit = emit
        user_sql = question[4:].strip() if question.lower().startswith("sql:") else None
        t0 = time.time()
        try:
            answer = agent.ask(f"分析這個查詢的結果：{user_sql}" if user_sql else question, user_sql)
            turn["answer"] = answer
            if not agent.streamed:            # 沒有串流（或直接回答、查詢失敗）就一次顯示
                with body:
                    st.markdown(md(answer))
            status.update(label=f"完成（{time.time() - t0:.0f} 秒）", state="complete")
        except Exception as e:
            turn["answer"] = f"發生錯誤：{e}"
            status.update(label="發生錯誤", state="error")
            with body:
                st.error(turn["answer"])
        finally:
            agent.emit = chat.terminal_emit
        turn["log_id"] = agent.last_log_id
        st.session_state.messages.append(turn)
    st.rerun()       # 重畫一次，讓下載按鈕等元件出現在歷史紀錄裡
