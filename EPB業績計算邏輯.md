# EPB 業績計算邏輯總整理

本文件整理 live-store-report-app 從 800AB ERP（EPB）抓取業績資料的完整邏輯：連線方式、資料表、欄位標準化、KPI 計算公式、業務慣例。供其他專案調用或對帳時參考。

程式碼對照：查詢層在 `server.py`，計算層在 `fill_weekly_excel.py`（下稱「引擎」）。

---

## 1. 連線與查詢層

### 架構
```
Python (server.py run_remote)
  └─ subprocess 啟動 JVM → EPBReportQuery.java
       └─ SOAP pullRowSetStream → EPB AP 服務（內網 192.168.1.177:8080）
            回傳 zlib 壓縮的 Java 序列化 RowSet → Java 端反序列化 → tab 分隔文字 stdout
```
- **不能純 Python 直連**：回應是 Java 序列化物件，必須由 JVM 解。
- 免帳密（系統帳號執行）、需公司內網/VPN。
- 可覆寫設定：`EPB_WSDL_URL`、`EPB_JAVA_HOME` 環境變數，或 `local_config.json` 的 `epb.wsdlUrl`。
- SQL 為 **Oracle 語法**；字串一律經 `quote_sql()` 跳脫。
- 效能慣例：多個日期區間用 OR 合併成單一 SQL（一次 JVM/SOAP 約 20 秒，大頭在伺服器端）。

### 資料表
| 資料表 | 用途 | 關鍵欄位 |
|---|---|---|
| `poslinev_bi` | POS 銷售明細（行層級） | trans_type, doc_date, doc_id, emp_id1, stk_id, name, stk_qty, line_total_net, line_tax, cost_price, trn_cost_price, brand_id, cat1_id, cat3_id, cat4_id, cat6_id, disc_num, line_no |
| `ep_user` | 員工名稱 | `e.user_id = l.emp_id1` |
| `pos_shop` | 門市主檔 | shop_id, name |

固定條件：`org_id = '01'`；士林 = `shop_id = '004'`。
日期過濾：`doc_date >= to_date(起) and doc_date < to_date(迄+1天)`（迄日含當天整天）。

### 欄位標準化（`standardize_remote_records`）
EPB 原始欄位 → 標準中文欄位 DataFrame（與 800AB 匯出格式一致）：
- `銷售金額(含稅)` = line_total_net + line_tax
- `淨銷售金額(未稅)` = line_total_net
- `單位成本` = trn_cost_price，為 0 時退回 cost_price（**未稅**成本）
- `NET` = 銷售金額(含稅) + 銷退金額（計算用主金額欄；銷退列數量/金額本身為負）
- 交易類型代碼：A=銷售、E=銷退、G=訂金、H=尾款、J=退訂

---

## 2. 核心業務慣例（所有計算共用）

### 交易類型處理（最重要的慣例）
- `SALE_TYPES = {'銷售', '尾款'}`：**台數**在銷售完成日計入 — 現金交易看「銷售」、分期完成看「尾款」；「訂金」只計營業額、不計台數。
- **SAcare 營業額**只計 銷售/尾款，排除訂金（避免雙重計算）；銷退另扣。
- **成交筆數** = 「銷售」單據代碼集合 − 「銷退」單據代碼集合（排除正負沖銷單）。

### 商品分類體系
- **C3（類別3）大分類**：3001=Apple 主機、3002=Apple 原廠配件、3003=3PP 第三方配件、3032=ACPP（AppleCare+ 代收保費）、3033/3046=其他原廠類
- **C4（類別4）產品線**（跨年代穩定，新機上市不變）：iPhone=4004；iPad=4005/4006/4041；Watch=4038；MacBook=4002、mini+iMac=4001
- **C6（類別6）細分型號**（每代更新）：Mac 台數必須用 C6 區分 MacBook/mini/iMac — `C6_CPU` 常數（6001=iMac、6002=mini、6277=Mac Studio、634x/635x=各代 MacBook；桌機集合 `C6_MAC_DESKTOP`），**新 Mac 世代上市只需更新引擎的 `C6_CPU`**
- **SAcare 各機種 C6**：cpu=6533、ipad=6534、iphone=6535、watch=6536、airpods=6537
- **認證機（整新機）品牌** {881,885,886,888}：計台數時 bypass C3 條件
- **VAP 品牌** {59, 224, 277, 106}

### SAcare 特殊處理
- SAcare 品項不在 EPB 內判定，以 `銷售資料/SAcare對應價目表.xlsx` 的存貨代碼→價格對照表為準。
- SAcare 營業額 = 對照表價格 × 數量（不用 ERP 的 NET），毛利 = 營業額 ÷ 2。
- 所有「非 SA」營收計算都先剔除 SAcare 存貨代碼。

---

## 3. 門市層級 KPI（`calc_metrics`，Sheet 6/16 使用）

輸入：已用 `period(df, start, end)` 過濾日期的標準 DataFrame + SAcare 價目。

| KPI | 公式 |
|---|---|
| 零售營業額(a) retail_rev | 非 SA、交易類型∈{銷售,銷退} 的 NET（不含訂金/退訂/尾款） |
| 訂單出貨金額(b) order_ship | 尾款列的 `LINE_TOTAL_AFTDISC`（標準欄「折後金額」；尾款 NET=0，出貨金額在這欄） |
| 零售訂金營業額(c) deposit_rev | 非 SA、交易類型∈{訂金,退訂} 的 NET |
| 總營業額 total_rev | a + c + SAcare 營業額(e)（專案 d＝0；尾款 NET 不計）；當日零售營業收入＝a+b |
| 分類營收 rev_3001/3002/3003 | 非 SA、該 C3 的 NET 合計（含所有交易類型）；第 6/16 頁「Apple 主機營業額」用 rev_host＝3001＋AirPods（3002 且 C6∈C6_AIRPODS），「Apple 配件營業額」用 rev_acc＝3002−AirPods（日報口徑） |
| ACPP 營業額 acpp_rev | 非 SA、C3=3032 的 NET；3PP/ACPP/SA 搭售率分母都是總營業額 |
| 保固（AC+SA） | 營業額 warranty_rev＝ACPP 營業額＋SA Care 營業額；毛利 warranty_gross＝ACPP 毛利＋SA 毛利（ACPP 在 ERP 的 unit_cost 為 0，第 6/16 頁 BI 毛利改用 std_unit_cost×1.05 當成本）；各機種套數＝ACPP 套數＋SA 套數；保固搭售率分母＝總營業額 |
| 舊換新台數 tradein | C3=3020 且名稱開頭「舊換新」的銷退列淨台數＝−Σ數量（換購列 −1、退貨沖回列 +1 互相抵銷；回收舊機以銷退入帳，同單另有「(正數)舊換新…折抵金額」銷售列） |
| Apple/3PP/ACPP 毛利（Sheet 6/16） | **直接重現 ERP BI「02-日報 Apple 毛利額 含稅」「03-日報 3PP 毛利額 含稅」**（`server.epb_store_gross_bi`，BIPOS_VIEW）：round(Σqty×unit_price) − round(Σqty×unit_cost×1.05)，含尾款、排除訂金/退訂(G/I/J/K)、cat6∉(6888,6889)、cat1∉(1002,1004,1008)、brand≠297、class_id≠05；Apple＝cat3∉(3047,3003,3004,3018,3019,3006) 且扣掉 3032、ACPP＝其中 3032 部分、3PP＝cat3∈(3003,3004,3018,3019,3006)，排除碼見 `_BI_DAILY_*_STK_EXCL`。BI 失敗時退回引擎近似值（C3∈{3001,3002,3033} / 3003 / 3032，排尾款：Σ NET − round(單位成本×1.05)×數量） |
| 總毛利 | Apple + 3PP + 保固（ACPP + SA；SA 毛利=SA 營收÷2）；第 6/16 頁（公司週報 2026-12 版）總毛利額＝Apple 主機毛利＋Apple 配件毛利（C3=3002 扣 AirPods）＋3PP 毛利＋保固毛利；上週/本週欄的 ACPP 毛利成本不乘 1.05（公司「當週」算法），本月/上月/去年/年累積仍乘 1.05 |
| 台數（Mac） | C6 判定（C6_MACBOOK / mini=6002 / iMac=6001），銷售+尾款 − 銷退 |
| 台數（iPhone/iPad/Watch） | C4 判定 +（C3=3001 或認證機品牌），銷售+尾款 − 銷退 |
| AirPods 台數 | C3=3002（或認證機）且 C6∈C6_AIRPODS，銷售+尾款 − 銷退 |
| ACPP-MAC/iPad/iPhone/Watch/AirPods 套數 | C3=3032 且名稱含 mac/ipad/iphone/watch/airpods，銷售+尾款 − 銷退 |
| SAcare 各機種件數 | C6_SA 判定 + SA 存貨代碼，銷售+尾款 − 銷退 |
| 成交筆數 txn_count | 銷售單據集合 − 銷退單據集合 |
| 來客數 | ShopperTrak（外部 API，非 EPB） |
| 人均產值 | 零售營業額(a) ÷ 編制人數（前端輸入，存 local_config.json；日報口徑） |

附加率慣例：Sheet 6/16「保固加總 X 搭售率」＝(ACPP 套數＋SA 套數) ÷ 該機種台數；Sheet 13/14 搭售率只算 ACPP：ACPP 套數 ÷ 該機種台數（不含 SA Care，2026-11-29 起）。

新機種上市時：AirPods 要把新 C6 加進 `C6_AIRPODS`；Mac 加進 `C6_CPU`；第 1 頁要在模板插列並更新 `PRODUCT_ROWS`/`SUBTOTAL_ROWS`（iPhone/iPad/Watch 其他頁用 C4，不必改）。2026-09：iPhone 18 Pro=6345、18 Pro Max=6346、AirPods 5=6348、Watch S12=6349、Ultra 4=6350。2026-10：iPhone Duo=6347（無對照機種，分析檔「新機上市追蹤」改追 AppleCare+ 搭售率，`LAUNCH_ACPP`，ACPP 以品名含「iphone duo」對機種、不含 SAcare）。2026-11：iPad mini A20 Pro=6351/6352（第 1 頁併入「iPad mini」列）、MacBook Pro 14 M6=6353、14/16 PRO OLED XDR=6354/6355（品名「MBP PXD 14/16」，第 1 頁併入 14/16 吋列；新機上市追蹤分別對照 MBP 14 M5=6342、16 M5=6343）。第 1 頁 iPad 各列：類別 6 不在該六列的舊款／認證機 iPad（舊款類別 6 常不分尺寸），依品名尺寸（mini／Pro／Air＋13 或 12.9 吋）併入同尺寸列（`IPAD_SIZE_ROWS`），iPad 合計＝第 6 頁 iPad 台數。

## 4. 個人層級 KPI（`calc_employee`，Sheet 12-15 使用）

以 `員工代碼`（emp_id1）過濾後計算。與門市層級不同的重點：

### D 欄「原廠商品營業額」（獎金基準）
非 SA、交易類型∈{銷售,尾款,銷退}，**排除**：
- C1∈{1002,1004,1008}、C3∈{3047,3003,3004,3018,3019,3012}、C6∈{6888,6889}
- 指定存貨代碼（點數折抵 888、教育價 99200202、SA Care 檢測 99901780 等內部代碼，完整清單見引擎 `SKU_EXCLUDED_FROM_APPLE`）

### H 欄「Apple 毛利（未稅）」— 對齊 ERP 報表「13-門市獎金Apple毛利額未稅-員工」
- C3 白名單 {3001,3002,3032,3033,3046} ＋ 存貨代碼 99901689（抵用券兌換）
- 交易類型：**含 銷售/訂金/銷退，排除 尾款/退訂**（800AB 訂金列記原廠全額未稅收入；尾款列收入=0）
- 公式：`淨銷售金額(未稅) − 單位成本×數量`（不乘 1.05）
- C3=3032（ACPP）特例：800AB 把含稅金額存進未稅欄位，需 ÷1.05 修正
- C3=3032（ACPP）成本：ERP unit_cost 全為 0，BI 版（`server.epb_sheet8_bi`）改用 std_unit_cost（同「11-門市獎金ACPP 毛利額 未稅 -員工」），2026-11 起；引擎備援算法未改
- 額外排除碼：`SA_APPLE_GROSS_EXCL`（引擎內，含 7307154 等門號/特殊代碼）

### I 欄「3PP 毛利（未稅）」— 對齊 ERP「14-門市獎金3PP毛利額未稅-員工」
- C3 白名單 {3003,3006,3004,3018,3019,3012}
- 交易類型：**只排除尾款**（訂金/退訂/銷退皆納入 — ERP 以訂金時點認列 3PP；尾款列是贈品成本補登，ERP 不計；退訂自動與訂金相抵）
- 排除碼：`SA_CARE_GROSS_EXCL`（教育價 99200202、促銷組合 99200201、預收訂金 99500203 等會計/內部代碼）

### 其他個人指標
- 個人台數/ACPP/SAcare 件數：與門市層級同邏輯，ACPP 依品名關鍵字分機種（mac/ipad/iphone/watch/airpods）
- 3PP 配件分類營收：C3=3003 依 C4 分（4007=CPU週邊、4009=iPhone週邊、4012=CPU/iOS通用、4022=iOS通用、4039=Watch、4069=AirPods…完整對照見引擎 `C4_ROWS`）
- 獎金計算（Sheet 12 公式）：F=SA營收/(SA+D欄)、G=3PP/原廠比、J=SA毛利=E÷2÷1.05、K=H+I+J

## 5. 期間與會計週期慣例

- **週**：日曜起算、週六結束（週日~週六）；預設「上個完整週六」為週結束日。
- **會計年度**：52 週（4 季 × 13 週），起始日讀模板「設定」sheet D2；季起始 = 年起 + 季序×13 週。Sheet 1 顯示當季 13 週逐週台數。
- **本月**：若週跨月則取整個報表月；否則 1 日~週結束日。
- **上月/去年同期**：同日期範圍對齊，月底日數不足取 `min(day, 當月天數)`（自動處理 2/29）。
- **YOY（Sheet 16/17）**：1/1 累積至截止日（可自訂 `yoyEnd`），對比前一年同日。

---

## 6. 其他專案如何調用（最省力做法）

### 方式 A：直接 import（Python 專案，推薦）
查詢層與計算層都是可直接 import 的模組，零改動即可重用：

```python
import sys
sys.path.insert(0, "/Users/sa/Claude/週報製作/報表製作_士林/live-store-report-app")
import server   # import 不會啟動 web server

from datetime import date
start, end = date(2026, 6, 1), date(2026, 6, 7)

# 1) 抓標準化銷售明細（任意門市、多區間合併單次查詢）
df = server.remote_sales_df("004", [(start, end)])

# 2) 門市 KPI（營業額/毛利/台數/附加率原料）
prices  = server.load_sacare_cached()                 # SAcare 價目表
d       = server.engine.period(df, start, end)        # 期間過濾
metrics = server.engine.calc_metrics(d, prices)       # → dict（total_rev, apl_gross, cpu_total, iphone, ...）

# 3) 個人 KPI
emp = server.engine.calc_employee(d, "員工代碼", prices)

# 4) 任意自訂 SQL（Oracle 語法）
headers, rows = server.run_remote("select shop_id, name from pos_shop where org_id = '01'")
```

注意事項：
- 跑在公司內網/VPN 下、本機需有 JDK 1.8 與 `/Library/EPBrowser` classpath（同一台 Mac 都已具備）。
- `server.engine` 就是 fill_weekly_excel 引擎；所有分類常數（C6_CPU、C4_ROWS、排除碼）都在引擎模組層級，可直接引用，新機種只要改引擎一處。
- SAcare 價目表路徑固定在本專案 `銷售資料/` 下，import 方式會自動沿用。

### 方式 B：HTTP API（非 Python 或不想 import）
啟動 `python3 server.py`（埠 8783）後：
- `POST /api/generate` `{"shopId":"004","weekEnd":"YYYY-MM-DD"}` → 輪詢 `/api/status` → `/api/download` 拿 17-sheet Excel
- 適合只要成品報表、或從 Shortcuts/排程腳本觸發的場景。

### 不建議
- 在新專案複製貼上 SQL 與公式 — 排除碼與機種常數每季可能更新，會出現兩份不同步的邏輯。一律以本專案為唯一邏輯來源（single source of truth）。

---

## 附錄：DSS 搭售統計邏輯（Sheet 10/11，2026-06 反推驗證）

來源系統：DSS 決策支援系統（dss.studioa.com.tw:8443）「3PP搭售率報表(人)」（rptId=3PP_aggregate_E）。
以下規則由「3PP搭售明細」（rptId=3PP_incentive）231 列逐列反推，並以 EPB poslinev_bi
完全重現（當週 231/231 列、6 員工×5 機種×3 欄位 30/30 聚合全中）。實作：`server.py::epb_bundle_stats`。

### 機種判定
| 機種 | 條件 |
|------|------|
| CPU | C3=3001 且 C4∈{4001,4002} |
| iPhone | C3=3001 且 C4=4004 |
| iPad | C3=3001 且 C4∈{4005,4006,4041} |
| Watch | C3=3001 且 C4=4038 |
| AirPods | **C3=3002** 且 C4=4014 且 C6∈C6_AIRPODS（引擎常數） |

### 配件（C3=3003，3PP）歸類（2026-08-23 改版，見 v5 補充）
1. 跟著**同單「單價最高」的主機**的類別 — 不看配件自身 C4。
   （例：iPhone 17 Pro 38,000＋Watch S11 13,238 同單，連 Apple Watch 錶帶都算 iPhone 的配件）
2. 3001 主機層優先於 AirPods 機層：同單同時有 3001 主機與 AirPods 機時，只在 3001 主機中比價
3. 無主機的純配件單 → 跟著**同 VIP 當日**最高價主機的類別；VIP 當日沒買主機 → **不列入統計**

### 排除：會員產業別
- `poslinev_bi.OCCUPATION_ID`（＝POS_VIP_MAS.OCCUPATION_ID）為 **88 企業公司戶**、**99 通訊業（大量購買）**
  的會員，整張單不列入 3PP 統計。程式常數 `server.py::BUNDLE_EXCLUDE_OCC`

### 搭售/零搭售台數
- 每「單據×類別」若有歸類到該類的配件 → 該類**單價最高的 1 台**記「搭售」，同單同類其餘台數記「零搭售」
  （POS 組合販賣行為；同單 2 台 CPU＋8 配件仍是 1 搭售＋1 零搭售）
- 純配件單的配件可讓**同 VIP 同日同類別**尚無搭售的 1 台零搭售升級為搭售（跨單配對）
- 交易類型：A 銷售/H 尾款 正計、E 銷退 負計（沖銷自然相抵）；訂金 G 不出現在明細

### 衍生欄位（報表顯示）
- 搭售率 = 配件數 ÷ 搭售台數（顯示為倍數，四捨五入 2 位）
- 零搭售比例 = 零搭售 ÷（搭售＋零搭售）
- AA「3PP搭售率」= Σ配件 ÷ Σ搭售台數（五類合計）

### 區間定義（週報模板 Sheet 10/11）
- Sheet 10（週）：本期＝本週日～週六；歷史 3 列＝前 3 個完整週，標籤 W{財務季週次}
- Sheet 11（月）：本期＝本月 1 日～週結束日；歷史 3 列＝前 3 個完整日曆月
- 比對工具：`GET /api/bundle/preview?shopId=004&start=…&end=…&source=epb|dss|both`
- 報表填寫目前以 DSS 為準（EPB 版為驗證用；規則僅以一週樣本驗證，跨週期穩定性待觀察）

### v3 規則補充（2026-06-10 五週 155 數據點驗證後定版）
- **交易類型**：只計 A 銷售 / E 銷退 / H 尾款；**G 訂金、J 退訂不計**（DSS 明細不含）
- **配件歸類優先序**：同單 3001 主機 → 同單 AirPods 機 → 同 VIP 當日 3001 主機 → 當日 AirPods 機 → 都沒有則不計。
  每一層內：配件自身 C4 類別若在主機類別集合中→用自身；否則唯一主機類別→跟主機；多類別→用自身（可能不計）。
  例：Watch+AirPods 同單，AirPods 耳機套（4069）歸 **Watch** 配件（AirPods 機不參與第一層歸類）。
- **跨單配對**：純配件單（無主機）可讓同 VIP 同日同類別「還沒有搭售」的 1 台零搭售升級搭售；
  無會員（VIP 空/0）不做跨單配對。配件歸戶跨員工（A 員工賣的配件可配 B 員工賣的主機，配件數記 A）。
- **驗證結果**：5/3–6/6 五週、155 個（員工×機種×3欄）數據點，**154 吻合（99.4%）**。
  唯一差異：2026-05-06 一張 mini＋點數折抵單（7572-004e02-20260506172924-0009）整張不在 DSS 明細
  （同日其他門市同型號都在），判定為 **DSS 端漏單**，EPB 較準。
- **正式報表已切換 EPB 為主、DSS 備援**（`load_bundle_stats`，單次大區間查詢切片提速）。
  local_config.json 設 `"bundleSource": "dss"` 可強制改回 DSS 為主。

### v4 補充：認證機＋驗證總結
- **認證機/整新機也算主機**：品牌∈{881,885,886,888} 時 bypass C3（實例：C3=3035 整新 iPhone、C3=3033 認證 MacBook），
  類別仍依 C4 判定。已納入 `_bundle_mach_cat`。
- **最終驗證**（士林，2026-03-01～06-06）：
  - 週層級（5 週 × 員工 × 機種）：155 點對 154
  - 月層級（3/4/5 月店合計）：45 點對 40
  - **所有差異（6 點）皆源自 5 張「整張不在 DSS 明細」的單據**（多為 mini＋2點折1元；
    但同結構單據如 2026-05-31 的 mini＋點折 DSS 又有收），已逐張用 DSS 明細查無、判定為 DSS 端 ETL 漏單，
    EPB 數字較完整。確認過的漏單：20260302172735-0009、20260320160344-0009、20260501123203-0001、
    20260506172924-0009（另 3 月 iPhone +1/+1/+1 推定同類）。

### v5 補充：最高價主機歸屬＋會員產業排除（2026-08-23 定版）
兩項規則變更，皆以 DSS 主站逐日比對確認：

1. **配件掛「同單最高價主機」**（取代舊的「配件自身 C4 優先」）。實證：
   - 2026-07-15 單 7573-004e03-20260715213821-0017：iPhone 17 Pro 37,998＋iPad Air 27,048，
     3 個 iPad 殼＋3 個 iPhone 殼 → DSS 6 個配件全掛 iPhone，**iPad 記零搭售**
   - 2026-07-14 單 …20260714150042-0007：iPhone 38,000＋Watch 13,238，含 Apple Watch 錶帶（C4=4039）
     → DSS 錶帶也算 iPhone 配件，Watch 零搭售
   - 2026-07-07：iPhone＋Watch 同單，另有同會員同日純配件單（2 條錶帶）→ DSS 一樣掛 iPhone，
     故跨單配對層也用「最高價主機」
2. **排除會員產業 88/99**（`OCCUPATION_ID`，對照表 `VIP_OCCUPATION`：88=企業公司戶、99=通訊業大量購買）。
   **修正 v4 的結論**：v4 判定為「DSS ETL 漏單」的 20260501123203-0001、20260506172924-0009 等，
   實際上都是 occupation 99/88 的客戶單，DSS 是「刻意排除」而非漏單。

**驗證**（逐日 × 員工 × 機種 × m/s/ms 三欄，對 DSS 3PP_aggregate_E）：

| 門市 | 期間 | 舊規則 | 新規則 |
|---|---|---|---|
| 士林 004 | 2026-05-01～08-21（113 天） | 1507/1530 = 98.50% | **1515/1517 = 99.87%** |
| 裕隆城 068 | 2026-07-01～08-21（52 天） | 973/999 = 97.40% | **984/992 = 99.19%** |
| 阿波羅 046 | 2026-07-01～08-21（52 天） | 951/980 = 97.04% | **961/965 = 99.59%** |

以報表實際使用的區間（週／月）比對士林 6 週＋3 個月共 553 點：**551 點吻合（99.64%）**，
6 週與 5、6 月全數 100%。唯一殘差是 2026-07-04 的「買 Watch→退貨→再買」單（m/ms 各差 1，台數總和相同）：
DSS 把退貨那台算零搭售 −1、原單算搭售，EPB 兩台都歸搭售側。試過改跨單升級規則配合，整體吻合率反而下降，不採用。

**DSS 資料延遲一天**：2026-08-23 查 8/22 的 DSS 回傳全空（EPB 有 11 個數據點）。
週報若在週日製作、區間到週六，用 DSS 當來源會漏掉最後一天 — 這是「強制使用 DSS」不建議勾選的主因。
