"""
報表設定檔 —— 依你實際的資料表欄位名稱修改這裡即可，主程式不用動。
"""
import os

# ---------- 資料庫（PostgreSQL）----------
# 密碼用環境變數，不要寫死在程式裡：
#   setx AMZ_DB_PASSWORD "你的密碼"
from urllib.parse import quote_plus

# 走 SSH 通道時，DB_HOST/DB_PORT 是「從伺服器本身看」的位址，通常就是 127.0.0.1:5432
DB_HOST = os.getenv("AMZ_DB_HOST", "127.0.0.1")
DB_PORT = int(os.getenv("AMZ_DB_PORT", "5432"))
DB_NAME = os.getenv("AMZ_DB_NAME", "amazon_orders")
DB_USER = os.getenv("AMZ_DB_USER", "amazon")   # PostgreSQL 帳號（SSH 帳號是 poesen，資料庫帳號是 amazon）
DB_PASSWORD = os.getenv("AMZ_DB_PASSWORD", "")


def make_db_url(host: str = DB_HOST, port: int = DB_PORT) -> str:
    return (f"postgresql+psycopg2://{DB_USER}:{quote_plus(DB_PASSWORD)}"
            f"@{host}:{port}/{DB_NAME}")


DB_URL = make_db_url()

# ---------- SSH 通道（資料庫只能從伺服器內部連時使用）----------
#   setx AMZ_SSH_PASSWORD "SSH 登入密碼"      ← 用密碼登入
#   或 setx AMZ_SSH_KEY "C:\Users\H11\.ssh\id_ed25519"  ← 用金鑰登入（較安全）
SSH_ENABLED = False
SSH_HOST = "192.168.1.19"
SSH_PORT = 22
SSH_USER = "poesen"
SSH_PASSWORD = os.getenv("AMZ_SSH_PASSWORD") or None
SSH_KEY_FILE = os.getenv("AMZ_SSH_KEY") or None

# ---------- 市場 / 匯率 ----------
MARKET_TZ = "Asia/Tokyo"      # 以日本時間切「昨天」
JPY_PER_USD = 160.0           # 美金 = 日幣 / 160（截圖 9,486 → $59.29）
TARGET_ROAS = 3.0             # 廣告 ROAS 目標，用於效益診斷
LOOKBACK_DAYS = 7             # 最長抓幾天（昨天 / 近3天 / 近7天）

# 資料表所在的 schema（PostgreSQL）
DB_SCHEMA = "amazon"

# ---------- SP-API 訂單表 ----------
# amazon.order_items：每列 = 一個訂單商品
SP_TABLE = "order_items"
SP_COLS = {
    "order_id":      "order_id",
    "purchase_date": "created_time",       # timestamp with time zone
    "status":        "order_status",
    "sku":           "seller_sku",
    "asin":          "asin",
    "title":         "title",
    "qty":           "quantity_ordered",
    "item_price":    "sales_amount",       # 該訂單商品的銷售額（日幣）
}
SP_DATE_IS_UTC = True                      # timestamptz 一律當成有時區的時間處理

# ---------- 商品分組（尺寸/顏色 SKU → 商品）----------
# 你的 SKU 每個尺寸顏色各一個，例如 ERICA61_CA_25137_SV40、25173_BK39、SA_403_LB38
# 報表以「商品」為單位（截圖的 #25137），用這個正規表示式從 SKU 抓出商品編號
# 抓不到的 SKU 會自己成為一個商品；設成 None 則不分組、每個 SKU 一列
PRODUCT_GROUP_REGEX = r"(SA_\d+|\d{5})"
PRODUCT_LABEL_FMT = "#{}"                  # 25137 → #25137
EXCLUDE_STATUS = ("Canceled", "Cancelled")   # 比對時不分大小寫；數量 0 的列也會一併排除

# ---------- Ads API 廣告表 ----------
# amazon.ads_advertised_product（建表指令見 sql/create_ads_table.sql）
#   表還不存在或沒資料時，報表照樣產出，廣告欄位都是 0。
# 每列 = 某天某廣告商品，欄位對應 Sponsored Products spAdvertisedProduct 報表
ADS_TABLE = "ads_advertised_product"
ADS_COLS = {
    "date":        "report_date",          # 市場當地日期
    "sku":         "advertised_sku",
    "asin":        "advertised_asin",
    "campaign":    "campaign_name",
    "impressions": "impressions",
    "clicks":      "clicks",
    "cost":        "cost",                 # 日幣
    "ad_orders":   "purchases_7d",
    "ad_units":    "units_sold_clicks_7d",
    "ad_sales":    "sales_7d",             # 日幣
}

# ---------- AI 分析（本地 Ollama API Server 的 /chat）----------
LLM_ENABLED = True
LLM_BASE_URL = os.getenv("AMZ_LLM_URL", "http://192.168.1.19:8000")
LLM_MODEL = "qwen3.8:latest"
# 思考模式（/chat 的 thinking 參數），依模型不同：
#   gpt-oss   ："low" / "medium" / "high"（無法完全關閉；"low" 實測約 2 秒，最快）
#   qwen3.5:4b：False = 不思考（快）；True = 先思考（常花好幾分鐘，甚至用光 token 回覆空白）
LLM_THINKING = False          # 注意是布林 False，不是字串 "False"（字串會被當成「要思考」）
# 對話助理「分析結果」那一步的思考程度（規劃 SQL 仍用上面的 LLM_THINKING）
# 想清楚再寫，邏輯錯誤較少，但每題多等幾秒；設成 None 就跟 LLM_THINKING 一樣
LLM_THINKING_ANSWER = "medium"
# 對話助理的回答風格："detailed" = 完整報告（結論、數據表、分析、建議，給主管看）；"brief" = 精簡幾行
LLM_ANSWER_STYLE = "brief"
# 問答紀錄：每題的問題、SQL、錯誤、警告、👍/👎 存到 reports/chat_log/，用 python review_log.py 檢視
CHAT_LOG_ENABLED = True
# 串流輸出：True = AI 回答時一個字一個字即時顯示（對話助理用）；False = 等整段生成完才顯示
LLM_STREAM = True
# 開思考時思考也算 token，至少給 8000；不思考時 8000 也綽綽有餘
LLM_MAX_TOKENS = 8000
LLM_CONTEXT_LENGTH = 32768    # /chat 的 length（上下文長度，預設 10240）；提示＋思考＋回答都要放得下
LLM_TIMEOUT = 600             # 秒
LLM_SYSTEM_PROMPT = (
    "你是 Amazon 日本站廣告投放分析師。一律用繁體中文回答，"
    "根據提供的數據，條列重點：整體趨勢、表現最好與最差的商品、"
    "具體的廣告調整建議（出價/預算/關鍵字/詳情頁）。不要編造數據。若可以的話請提供下一部可以考慮的行動。"
)

# ---------- 對話助理（chat.py）----------
# 語意層 view：訂單＋廣告依 日期 × SKU 合併好（sql/create_views.sql），AI 優先查它
SEMANTIC_VIEW = "v_daily_sku"

# ---------- 輸出 ----------
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reports")
# 是否把每日 SKU 彙總寫回資料庫（方便之後做長期趨勢）
SAVE_SUMMARY_TO_DB = False
SUMMARY_TABLE = "daily_sku_report"
