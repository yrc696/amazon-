-- ============================================================
-- 語意層 view：把「訂單」和「廣告」依 日期 × SKU 合併好
-- 給對話助理（chat.py）和人工查詢用，不用自己 JOIN，也不會重複計算
--
-- 建立方式（任選一種）：
--   Windows：python report.py --create-views
--   伺服器： psql -h localhost -U amazon -d amazon_orders -f create_views.sql
-- 重複執行沒關係（只重建 view 本身），不會動到任何資料表的資料
-- ============================================================

-- 先 DROP 再建：CREATE OR REPLACE 不允許改變既有欄位的型別
DROP VIEW IF EXISTS amazon.v_daily_sku;
CREATE VIEW amazon.v_daily_sku AS
WITH o AS (                                   -- 訂單：日本時間的日期 × SKU
    SELECT (created_time AT TIME ZONE 'Asia/Tokyo')::date AS report_date,
           seller_sku                                     AS sku,
           max(title)                                     AS title,
           count(DISTINCT order_id)                       AS orders,
           sum(quantity_ordered)                          AS units,
           sum(coalesce(sales_amount, 0))                 AS sales_jpy
    FROM amazon.order_items
    -- 排除取消（不分大小寫：資料庫裡是 CANCELLED）與數量 0 的列（單品取消、無效列）
    WHERE upper(coalesce(order_status, '')) NOT IN ('CANCELED', 'CANCELLED')
      AND coalesce(quantity_ordered, 0) > 0
    GROUP BY 1, 2
),
a AS (                                        -- 廣告：日期 × SKU
    SELECT report_date,
           advertised_sku              AS sku,
           sum(impressions)            AS impressions,
           sum(clicks)                 AS clicks,
           sum(cost)                   AS ad_cost_jpy,
           sum(purchases_7d)           AS ad_orders,
           sum(units_sold_clicks_7d)   AS ad_units,
           sum(sales_7d)               AS ad_sales_jpy
    FROM amazon.ads_advertised_product
    GROUP BY 1, 2
)
-- 數值欄位一律轉成 numeric：避免 integer / integer 被當成整數除法（例如點擊率變成 0）
SELECT
    coalesce(o.report_date, a.report_date)                         AS report_date,
    coalesce(o.sku, a.sku)                                         AS sku,
    coalesce(substring(coalesce(o.sku, a.sku) FROM '(SA_\d+|\d{5})'),
             coalesce(o.sku, a.sku))                               AS product,   -- 25137、SA_403…
    o.title,
    coalesce(o.orders, 0)::numeric          AS orders,          -- 訂單數
    coalesce(o.units, 0)::numeric           AS units,           -- 銷售件數
    coalesce(o.sales_jpy, 0)::numeric       AS sales_jpy,       -- 總銷售額（日幣）
    coalesce(a.impressions, 0)::numeric     AS impressions,     -- 廣告曝光
    coalesce(a.clicks, 0)::numeric          AS clicks,          -- 廣告點擊
    coalesce(a.ad_cost_jpy, 0)::numeric     AS ad_cost_jpy,     -- 廣告花費（日幣）
    coalesce(a.ad_orders, 0)::numeric       AS ad_orders,       -- 廣告訂單（7 天歸因）
    coalesce(a.ad_units, 0)::numeric        AS ad_units,        -- 廣告件數（7 天歸因）
    coalesce(a.ad_sales_jpy, 0)::numeric    AS ad_sales_jpy     -- 廣告銷售額（7 天歸因，日幣）
FROM o
FULL OUTER JOIN a ON o.report_date = a.report_date AND o.sku = a.sku;

COMMENT ON VIEW amazon.v_daily_sku IS
    '每日 × SKU 的銷售與廣告合併資料（日本時間）。product = 商品編號（SKU 去掉顏色尺寸）';
