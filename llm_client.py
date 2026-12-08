"""
本地 LLM（Ollama API Server 的 /chat）共用呼叫函式，report.py 與 chat.py 都用這支。

- thinking：False / True / "low" / "medium" / "high"，預設 config.LLM_THINKING
- stream  ：True 時伺服器一個字一個字回傳純文字，可用 on_token 即時顯示，預設 config.LLM_STREAM
"""
import codecs
import contextvars
import logging
import re
import time

import requests

import config as C

log = logging.getLogger("llm_client")

# 網頁版每個使用者可以自己選模型：在處理該使用者請求的執行緒裡設定，不改全域的 C.LLM_MODEL
# （否則多人同時使用會互相影響）。沒設定時用 config 的 LLM_MODEL。
MODEL_OVERRIDE: contextvars.ContextVar[str | None] = contextvars.ContextVar("llm_model", default=None)


# 網頁版的思考設定：None = 依 config（規劃用 LLM_THINKING、分析用 LLM_THINKING_ANSWER）；
# 其他值（False / "low" / "medium" / "high"）會套用到這個使用者的所有呼叫。
THINKING_OVERRIDE: contextvars.ContextVar = contextvars.ContextVar("llm_thinking", default=None)


def current_model() -> str:
    return MODEL_OVERRIDE.get() or C.LLM_MODEL


def list_models() -> list[str]:
    """AI 伺服器上可用的模型名稱（/models，Ollama 的 tags 格式），依名稱排序。連不到時丟出例外。"""
    resp = requests.get(f"{C.LLM_BASE_URL}/models", timeout=10)
    resp.raise_for_status()
    return sorted(m["name"] for m in resp.json().get("models", []) if m.get("name"))


def _post(query: str, think, stream: bool, on_token):
    """送出一次請求，回傳 (內容, done_reason)。斷線時在收到第一個字之前自動重試。"""
    if think is False and current_model().startswith("gpt-oss"):
        think = "low"                    # gpt-oss 無法關閉思考，用最低程度
    payload = {
        "model": current_model(), "query": query, "thinking": think, "stream": stream,
        "max_tokens": C.LLM_MAX_TOKENS, "length": C.LLM_CONTEXT_LENGTH, "timeout": C.LLM_TIMEOUT,
    }
    for attempt in range(3):
        got_any = False
        try:
            resp = requests.post(f"{C.LLM_BASE_URL}/chat", json=payload,
                                 stream=stream, timeout=C.LLM_TIMEOUT + 60)
            resp.raise_for_status()
            if not stream:
                data = resp.json()
                return (data.get("message") or {}).get("content") or "", data.get("done_reason")
            # 串流：回傳的是純文字片段（只有回答內容，沒有思考段）
            dec = codecs.getincrementaldecoder("utf-8")()
            parts = []
            for chunk in resp.iter_content(chunk_size=None):
                s = dec.decode(chunk)
                if s:
                    got_any = True
                    parts.append(s)
                    if on_token:
                        on_token(s)
            tail = dec.decode(b"", final=True)
            if tail:
                parts.append(tail)
                if on_token:
                    on_token(tail)
            return "".join(parts), "stream"
        except (requests.ConnectionError, requests.Timeout,
                requests.exceptions.ChunkedEncodingError) as e:
            if got_any or attempt == 2:      # 已經印出一半就不重試，避免畫面重複
                raise RuntimeError(f"AI 伺服器連線中斷：{e}") from e
            log.warning("AI 伺服器連線中斷，%d 秒後重試", 5 * (attempt + 1))
            time.sleep(5 * (attempt + 1))


def llm(query: str, thinking=None, stream=None, on_token=None) -> str:
    """呼叫 LLM 回傳回答文字（已去掉 <think> 段）。
    on_token：串流時每收到一段文字就呼叫一次，例如 lambda s: print(s, end="", flush=True)
    開思考卻回覆空白（思考用光 token）時，自動改成不思考再試一次。"""
    override = THINKING_OVERRIDE.get()
    if override is not None:
        thinking = override
    thinking = C.LLM_THINKING if thinking is None else thinking
    stream = C.LLM_STREAM if stream is None else stream
    done = ""
    for think in ([thinking, False] if thinking not in (False, None) else [False]):
        content, done = _post(query, think, stream, on_token)
        content = re.sub(r"<think>.*?</think>", "", content, flags=re.S).strip()
        if content:
            return content
        log.warning("AI 回覆為空（thinking=%s, done_reason=%s）%s", think, done,
                    "，改成不思考重試" if think else "")
    raise RuntimeError(f"AI 回覆為空（done_reason={done}），請再問一次或把問題問得更具體")
