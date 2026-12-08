-- ============================================================
-- Amazon Ads API 廣告報表資料表
-- 對應 Reporting API v3 的 Sponsored Products「spAdvertisedProduct」報表
--   timeUnit = DAILY、groupBy = advertiser → 每天 × 每個廣告 (adId) 一列
-- 欄位依官方 Base metrics 清單（camelCase → snake_case），2026-11-12 核對：
--   https://advertising.amazon.com/API/docs/en-us/guides/reporting/v3/report-types/advertised-product
-- 未收錄：Kindle 電子書專用欄位（kindleEditionNormalizedPages*、qualifiedBorrows、
--   royaltyQualifiedBorrows、addToList）；startDate/endDate 只在 SUMMARY 報表才有意義。
--
-- 執行方式（SSH 進伺服器後）：
--   psql -h localhost -U amazon -d amazon_orders -f create_ads_table.sql
-- ============================================================

CREATE TABLE IF NOT EXISTS amazon.ads_advertised_product (
    -- 維度 -------------------------------------------------------
    report_date                       date          NOT NULL,  -- date
    portfolio_id                      text,                    -- portfolioId
    campaign_id                       text          NOT NULL,  -- campaignId
    campaign_name                     text,                    -- campaignName
    campaign_status                   text,                    -- campaignStatus
    campaign_budget_type              text,                    -- campaignBudgetType
    campaign_budget_amount            numeric(14,2),           -- campaignBudgetAmount
    campaign_budget_currency_code     char(3),                 -- campaignBudgetCurrencyCode
    ad_group_id                       text          NOT NULL,  -- adGroupId
    ad_group_name                     text,                    -- adGroupName
    ad_id                             text          NOT NULL,  -- adId
    advertised_asin                   varchar(20),             -- advertisedAsin
    advertised_sku                    text,                    -- advertisedSku

    -- 曝光 / 點擊 / 花費 ------------------------------------------
    impressions                       integer       NOT NULL DEFAULT 0,  -- impressions
    clicks                            integer       NOT NULL DEFAULT 0,  -- clicks
    cost                              numeric(14,2) NOT NULL DEFAULT 0,  -- cost（報表程式用這欄）
    spend                             numeric(14,2),                     -- spend（官方另一個花費欄位）
    cost_per_click                    numeric(14,4),                     -- costPerClick
    click_through_rate                numeric(12,6),                     -- clickThroughRate

    -- 訂單數 purchases（點擊後 N 天內歸因）-------------------------
    purchases_1d                      integer       DEFAULT 0,
    purchases_7d                      integer       NOT NULL DEFAULT 0,  -- 報表程式用：廣告訂單
    purchases_14d                     integer       DEFAULT 0,
    purchases_30d                     integer       DEFAULT 0,
    purchases_same_sku_1d             integer       DEFAULT 0,
    purchases_same_sku_7d             integer       DEFAULT 0,
    purchases_same_sku_14d            integer       DEFAULT 0,
    purchases_same_sku_30d            integer       DEFAULT 0,

    -- 銷售件數 units ----------------------------------------------
    units_sold_clicks_1d              integer       DEFAULT 0,
    units_sold_clicks_7d              integer       NOT NULL DEFAULT 0,  -- 報表程式用：廣告銷售數
    units_sold_clicks_14d             integer       DEFAULT 0,
    units_sold_clicks_30d             integer       DEFAULT 0,
    units_sold_same_sku_1d            integer       DEFAULT 0,
    units_sold_same_sku_7d            integer       DEFAULT 0,
    units_sold_same_sku_14d           integer       DEFAULT 0,
    units_sold_same_sku_30d           integer       DEFAULT 0,
    units_sold_other_sku_7d           integer       DEFAULT 0,

    -- 銷售額 sales -------------------------------------------------
    sales_1d                          numeric(14,2) DEFAULT 0,
    sales_7d                          numeric(14,2) NOT NULL DEFAULT 0,  -- 報表程式用：廣告銷售額
    sales_14d                         numeric(14,2) DEFAULT 0,
    sales_30d                         numeric(14,2) DEFAULT 0,
    attributed_sales_same_sku_1d      numeric(14,2) DEFAULT 0,
    attributed_sales_same_sku_7d      numeric(14,2) DEFAULT 0,
    attributed_sales_same_sku_14d     numeric(14,2) DEFAULT 0,
    attributed_sales_same_sku_30d     numeric(14,2) DEFAULT 0,
    sales_other_sku_7d                numeric(14,2) DEFAULT 0,

    -- 效率指標（API 算好的）---------------------------------------
    acos_clicks_7d                    numeric(12,4),
    acos_clicks_14d                   numeric(12,4),
    roas_clicks_7d                    numeric(12,4),
    roas_clicks_14d                   numeric(12,4),

    -- 管理 ---------------------------------------------------------
    imported_at                       timestamptz   NOT NULL DEFAULT now(),

    -- 同一天同一個廣告只有一列 → 廣告數據會回溯更新，重抓時用 ON CONFLICT 覆蓋
    PRIMARY KEY (report_date, campaign_id, ad_group_id, ad_id)
);

CREATE INDEX IF NOT EXISTS idx_ads_ap_date ON amazon.ads_advertised_product (report_date);
CREATE INDEX IF NOT EXISTS idx_ads_ap_sku  ON amazon.ads_advertised_product (advertised_sku, report_date);

COMMENT ON TABLE amazon.ads_advertised_product IS
    'Amazon Ads Reporting API v3 spAdvertisedProduct 每日報表（Sponsored Products）';

-- 如果這張表不是用 amazon 帳號建立的，要授權給 amazon（用 amazon 建立的話可略過）
-- GRANT SELECT, INSERT, UPDATE, DELETE ON amazon.ads_advertised_product TO amazon;
