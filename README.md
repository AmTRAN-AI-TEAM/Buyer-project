# Buyer Reports 自動整理工具

由 **DPS 來源工作表** 與 **PP 樞紐快取或非樞紐工作表** 自動生成「整理後」、`DPS+PP`、`CTB` 與 `ETA` 報表。
數值一律以原始檔為唯一來源，人工整理版只在 `--compare` 模式下用來對帳。
目前支援 AVTC / RAKEN 兩組輸入資料夾；RAKEN 的 DPS 會合併多份 DPS 檔，
同料號同日期累加。
所有輸出的 Excel 檔案儲存前都會取消欄位隱藏與凍結窗格，避免沿用來源範本的 hidden / freeze panes 狀態。

## 資料整理規則與前置條件

### DPS

1. 檔名需包含 `DPS` 字眼；程式會依活頁簿順序抓第一張名稱包含 `DPS` 的工作表作為來源。
2. 表頭列需包含：`Line`、`W/O`，以及 `buyer_reports.ini` 內設定的其中一個 DPS 料號欄別名。
3. 日期欄必須是 Excel 日期格式；若日期是用公式累加產生也可以，但檔案需經 Excel 計算並儲存，讓程式讀得到日期值。
4. 正常格式下，每個日期應該有兩欄，也就是 `D` / `N` 兩班。程式預設會把同一天的欄位加總。
5. 料號欄預設可使用 `AVTC P/N`、`P/N` 或 `Model`。
6. 料號結尾帶 `*` 的資料預設會被排除。
7. AVTC DPS 維持「第一份格式正確檔案」的原本邏輯；RAKEN DPS 會合併資料夾內所有格式正確的 DPS 檔。

### PP

1. 檔名需包含 `PP` 字眼。
2. 程式會優先依活頁簿順序抓第一張名稱包含 `PP` 或 `Data` 且含樞紐分析表的工作表，作為欄位版面與客戶排序來源。
3. 該樞紐分析表對應的 pivot cache 內必須有 `Plan`、`Customer`、`Model`，並有名稱包含 `Part Number` 的料號欄位。
4. 若找不到可用樞紐分析表，程式會改讀非樞紐 PP 工作表：先找名稱包含 `PP` 或 `Data` 的 sheet，找不到就抓第一張 sheet；該 sheet 必須有 `Customer`、`Model`、名稱包含 `Part Number` 的料號欄，以及 `WKxx` / 月份期間欄。
5. 樞紐 PP 的 `Plan` 欄位預設必須是 `Production Input`，程式才會納入計算；非樞紐 PP 視為 buyer 已篩選好的結果，不再套用 `Plan` 篩選。
6. 週別與月份欄位需符合 Excel 樞紐表 / pivot cache 或非樞紐表頭格式。
7. 跨月但同週的項目，只有在來源版面同時列出兩個月份的週欄時才會合併加總，例如 `WK36` 和 `WK36 Sep` 會寫進同一個 `WK36`；若下一月已改用 FCST，該月週明細不會再併入前一個 WK。
8. 樞紐 PP 會抓 pivot cache 的更新日所在週再減一，作為可見版面起始週。例如更新日是 `2026-07-31`，屬於第 31 週，所以可見版面會從 `WK30` 開始銜接；非樞紐 PP 未指定起始週時，會從來源表第一個 `WKxx` 期間欄開始。
9. 起始週以前、同年度的 WK 週欄會從 pivot cache 補齊輸出，即使來源樞紐欄位清單未勾選也會顯示在整理後檔案中，但不納入 `total`。
10. 來源工作表中被隱藏的時間欄位也會納入計算，並在整理後檔案中顯示出來。
11. 沒有週明細的月份會直接以月份欄位作為輸出。

### DPS+PP

1. `DPS+PP.xlsx` 會在同一個客戶資料夾內同時找到 DPS 與 PP 來源後產出。
2. 週別採 buyer week：週六到週五。例如 `2026-08-08` 到 `2026-08-14` 是 `WK33`。
3. 自動判斷目前週時，週六到週四用執行日所在 buyer week；週五會提前使用隔天週六的新 buyer week。例如 `2026-08-15` 到 `2026-08-20` 會用 `WK34`，`2026-08-21` 會提前用 `WK35`。
4. AVTC 預設 DPS 保留「含目前 buyer week 共 5 週」；例如目前 `WK34`，DPS 到 `WK38`，PP 從 `WK39` 開始。
5. RAKEN 的 DPS 保留週數可在 INI 設定；Windows exe 雙擊執行時，若 `input/RAKEN` 有 Excel，會先跳出視窗讓使用者選擇 RAKEN 保留 2 / 3 / 4 週。
6. DPS 若在 PP 接續週含之後仍有數字，AVTC 會併入 DPS 保留週的最後一天；RAKEN 會排除截止日之後的 DPS，由 PP 接續週接手，避免重複。
7. PP 接續週開始後的週欄與月 FCST 欄會沿用 PP pivot cache 或非樞紐 PP 期間欄的數字。
8. 若來源檔內有 `BOM1` 工作表，程式會用 `BOM1` 的 B 欄料號對應 H 欄 `vendor` / `vender` 寫入 `BOM`；若沒有，`BOM` 欄留空。

### CTB

1. AVTC 現在分成兩種互斥模式：`DPS+PP` 模式只產出 DPS整理後、PP整理後與 `DPS+PP.xlsx`；`CTB` 模式只讀取一份 CTB 版型，直接排程 ETA，不讀取 DPS、PP 或 `DPS+PP.xlsx`。
2. RAKEN 維持原本流程：由 `DPS+PP` 成品需求對到參考檔 `demand`，再用 `PART_NO` 建立料號；有 CTB sheet 時沿用 CTB 版型，沒有時仍依既有規則建立版型。
3. `over shortage` 用來取得 shortage 起始值；來源 sheet 必須有 `Part No` 與 `OVER SHORTAGE` / `Over Shortage` 欄，程式會直接使用該欄作為 CTB 的 `OVER SHORTAGE` / balance 起始值。RAKEN 來源為 `shortage.xlsx`。
4. AVTC 的 CTB-only 模式以 CTB 版型現有的 Demand、other、Balance、ETA 列與公式為準；程式只清除並填寫 ETA 期間數字。CTB 版型內的 `BOM1`、`open po`、`over shortage` 會保留在輸出檔作為必要支援頁，但不再重建 Demand；檔內 `DPS`、`PP`、`DPS+PP` 也會保留作為 BOM1 公式的相依工作表，不會讀取外部 DPS/PP 輸入。
5. RAKEN `PO` 用 `行标签` 對應料號與 `Quantity Due`；Supplier site 會由 `ERP Price` 的 `Vendor Site` 帶入，Supplier 會由 `Vendor` 帶入。
6. AVTC CTB 會依共同核心資料結構自動辨識，不要求固定欄位位置或固定版本。檔名需含 `CTB`，且至少有一個工作表名稱含 `CTB`；核心資料需能辨識日期期間、類別欄，以及 Demand / ETA / other / Balance 列。料號、Model、Vendor、PO 等欄位只用於 ETA 報表或保留資料，不參與核心排程判斷，也不要求 `BOM1`、`DPS`、`PP` 或 `DPS+PP` 工作表。
   產出時仍會依輸入資料的實際結構保留原始表頭、日期欄、列順序、公式與格式；固定欄位的舊版 CTB 會使用相容的公式與支援頁處理，其他 CTB 則使用自動辨識的核心欄位處理。
7. AVTC ETA 先將所有 ETA 視為空白計算 Balance。若有負數，從目前第一個負 Balance 期間回推，
   依類別使用 SET / `SET/AV BAR` = 14、SMT / `PD2` / `PD2&SET` = 28、JIT = 7 個日曆日，並將該負值的絕對值填入 ETA；填入後會重新計算 Balance，繼續處理後續負數，因此同一料號可以產生多筆 ETA，直到沒有可處理的負值。未符合這些類別的值（例如 `呆料`、`#N/A`、`EX`）略過該群組，不替它排程。ETA 數量不再依 PO `Quantity Due` 計算，
   `MOQ` 暫時只保留版型內容、不參與計算。
8. Balance row 會寫入 Excel 公式：第一期沿用既有起算邏輯，後續期間為上一期 Balance + 上一期 ETA - 本期 Demand - 本期 other；使用者開啟檔案後修改 ETA / other 數字，後續 Balance 會由 Excel 連動重算。
9. 若 CTB 版型以週欄表示一整週，cutoff 日期會對應到涵蓋該日期的週欄；例如 `WK41` 的 `10/3-10/9` 會涵蓋 `2026-10-09`，不要求欄位日期必須等於週末日期。
10. AVTC CTB-only 必須提供檔名含 `CTB`、且至少有一個工作表名稱含 `CTB`；同時需能辨識日期期間、類別與 Demand / ETA / other / Balance 核心結構。若沒有可辨識的核心欄位，AVTC CTB 會阻止執行並在介面與 log 顯示原因。程式只清除既有 ETA 並依規則填入新的 ETA 數量，不修改原始檔。
11. 程式會依輸入 CTB 的核心結構選擇相容的處理方式；必要時只在暫存工作簿中保留 CTB 計算與公式相依工作表，原始輸入檔不會被修改。
12. CTB 輸出會移除支援頁中指向外部活頁簿的歷史公式連結；若外部公式可對應到輸出內的工作表，會改寫成內部參照，避免 Excel / LibreOffice 開啟時出現 `#NAME?` 或外部連結提示。
13. CTB 主表的 `OVER SHORTAGE` 與 Balance 期間欄、輔助頁 `over shortage` 的 `Over Shortage` 欄若為負數，會以紅色字體顯示。

### ETA

1. 每個客戶的 `CTB.xlsx` 成功產出時，會在同一個模式輸出資料夾額外產出獨立的 `ETA.xlsx`；AVTC 與 RAKEN 各自產出，不會合併成總表。
2. ETA 報表不依賴外部模板檔，固定輸出 `model`、`Part No`、`PO Remain`、`Vendor` 與後續期間欄，版面參照現有 buyer ETA 檔。
3. ETA 的期間欄與該客戶 CTB 使用的期間一致；AVTC 若套用 CTB 版型，ETA 也會沿用同一組版型期間。
4. AVTC CTB-only 的 ETA 資料列與 `PO Remain` 直接取自輸入 CTB 的 ETA 列；每次排程數量是當次負 Balance 的絕對值，不依 PO 數量拆分；同一料號可能因後續再次出現負 Balance 而產生多個 ETA 期間。
5. AVTC 的 `model` 取 CTB B 欄同義資訊，也就是 `BOM1` 的 `Model + USE` 彙總；`Part No` 取 CTB C 欄同義資訊；`Vendor` 優先使用 `BOM1` 的 `vendor` / `vender`，BOM1 找不到、空白或 `#N/A` 時，才 fallback 到符合條件的 CTB 版型既有 ETA row 的 Supplier site 對應短 vendor。
6. RAKEN 的 `model` 由 `demand` / CTB 展開資料取得；`Part No` 取實際子件料號；`Vendor` 優先使用 `ERP Price` 的 `Vendor`，若 ERP 對不到才 fallback 到 `demand` 的 `VENDOR`。

## 目錄結構

```
buyer-reports/
├── build_exe.bat               # Windows 打包腳本（產生 exe）
├── generate_buyer_reports.py   # 入口檔
├── buyer_reports.ini           # sheet / 欄位偵測關鍵字設定
├── assets/
│   └── app_background.png      # Windows GUI 背景圖
├── AVTC_ctb_eta_days.ini       # 舊版 AVTC 設定，現行 AVTC 不再讀取
├── Raken_ctb_eta_days.ini      # RAKEN CTB ETA Supplier Site 提前天數
├── buyer_reports/              # 主程式模組
│   ├── common.py               # Excel / 設定相容門面（保留既有匯入名稱）
│   ├── runtime.py              # 終端機、GUI log / progress、Windows exe 判斷
│   ├── source_check.py         # GUI 執行前的輸入格式檢查
│   ├── ctb_components/         # CTB 子元件
│   │   ├── models.py           # CTB 共用資料模型
│   │   ├── schedule.py         # CTB / ETA 純排程計算
│   │   └── sources.py          # BOM、open po、over shortage、DPS+PP 讀取
│   ├── ctb_models.py           # 舊匯入名稱的相容門面
│   ├── ctb_schedule.py         # 舊匯入名稱的相容門面
│   ├── runner_components/      # CLI / 執行流程子元件
│   │   ├── cli.py              # 命令列參數
│   │   └── models.py           # RunContext
│   ├── raken_components/       # RAKEN 資料模型
│   │   └── models.py
│   ├── pp_components/          # PP 資料模型
│   │   └── models.py
│   ├── report_logging.py       # DPS cutoff 與執行摘要
│   ├── dps.py                  # DPS 解析與輸出
│   ├── pp.py                   # PP 樞紐快取 / 非樞紐工作表解析、期間推導與輸出
│   ├── dps_pp.py               # DPS+PP 整合輸出
│   ├── ctb.py                  # CTB 整合輸出
│   ├── eta.py                  # ETA 獨立輸出
│   ├── compare.py              # 對帳工具
│   └── runner.py               # CLI、找檔與執行流程
├── tests/                      # 不需載入大型 Excel 的排程單元測試
├── input/                      # 輸入：把來源 Excel 放這裡
│   ├── AVTC/
│   │   ├── DPS_PP/              # AVTC DPS、PP 原始檔
│   │   └── CTB/                 # AVTC 檔名與工作表含 CTB、且具核心結構的排程原檔
│   └── RAKEN/
│       ├── RAKEN 的 DPS 檔，可放多份
│       ├── RAKEN 的 PP 檔
│       ├── RAKEN 參考檔（檔名不限；需含 demand / PO，CTB sheet 可選）
│       └── shortage.xlsx（含 over shortage，若要產 CTB）
├── output/                     # 輸出：執行時自動建立（已列入 .gitignore）
│   ├── AVTC/
│   │   ├── DPS_PP/
│   │   │   ├── DPS整理後.xlsx
│   │   │   ├── PP整理後.xlsx
│   │   │   └── DPS+PP.xlsx
│   │   └── CTB/
│   │       ├── CTB.xlsx
│   │       └── ETA.xlsx
│   └── RAKEN/
│       ├── DPS整理後.xlsx
│       ├── PP整理後.xlsx
│       ├── DPS+PP.xlsx
│       ├── CTB.xlsx
│       └── ETA.xlsx
├── requirements.txt
├── Windows執行檔(exe)使用說明.txt
└── README.md
```

## 安裝與執行

```bash
cd ~/buyer-reports
source .venv/bin/activate

pip install -r requirements.txt

# Linux 桌面環境：開啟可點選的 Buyer Reports 介面
python generate_buyer_reports.py

# 若 Linux 沒有安裝 Tkinter，先安裝系統套件（Ubuntu / Debian）
# sudo apt install python3-tk

# 命令列模式：自動抓 input/AVTC、input/RAKEN 下的檔案，產出到 output/
python generate_buyer_reports.py --customer AVTC --avtc-mode ctb

# 只處理單一工廠（AVTC 或 RAKEN）
python generate_buyer_reports.py --customer AVTC
python generate_buyer_reports.py --customer RAKEN

# AVTC 明確指定模式；省略 --avtc-mode 時，Linux 會顯示互動式選單
python generate_buyer_reports.py --customer AVTC --avtc-mode dps-pp
python generate_buyer_reports.py --customer AVTC --avtc-mode ctb

# 產出後順便跟來源檔內既有的人工整理版逐格對帳
python generate_buyer_reports.py --compare
```

輸入檔以檔名關鍵字自動辨識（含 `DPS` → DPS 檔，含 `PP` → PP 檔）。
AVTC 同類有多個檔案時會依修改時間由新到舊嘗試，第一份格式正確者產出；
RAKEN DPS 會把所有格式正確的 DPS 檔合併，格式不符的檔案會被略過並列出警告。
也可用 `--dps` / `--pp` 明確指定。
每次執行都會在本次處理的客戶輸出資料夾寫入 `log`，例如
`output/RAKEN/log`，方便回查成功訊息或錯誤原因。
不帶參數或使用 `--gui` 時，會開啟使用 `assets/app_background.png` 的桌面介面：先選 AVTC / RAKEN；選 AVTC 後再選 `整理DPS+PP` 或 `整理CTB排程`。介面會先檢查輸入格式，檢查未通過時不允許開始執行；檢查通過後才會顯示進度條與執行紀錄。Windows 版支援將 Excel 拖放到輸入區，檔案會複製到對應 `input` 資料夾並重新檢查。
AVTC `dps-pp` 模式只需要 `input/AVTC/DPS_PP/` 內的 DPS 與 PP 原始檔；`ctb` 模式只需要 `input/AVTC/CTB/` 內的一份可辨識 CTB 排程版型，兩種模式的輸出分別放在 `output/AVTC/DPS_PP/` 與 `output/AVTC/CTB/`。
AVTC 根目錄不再搜尋 Excel；若檔案仍直接放在 `input/AVTC/`，程式會在 log 提醒，必須移到對應的 `DPS_PP/` 或 `CTB/` 子資料夾。
RAKEN 若有含 `demand` / `PO` 的參考檔與 `shortage.xlsx`，會依 RAKEN 專用規則再產出 `CTB.xlsx` 與 `ETA.xlsx`；參考檔沒有 CTB sheet 時，會新建只有固定欄位標題的 CTB 版型。
若完全沒有該客戶所需的 CTB 來源，程式只會產出 DPS / PP / DPS+PP，不會嘗試產 CTB；若只有部分 CTB 來源，CTB 會略過並在 log 中顯示原因。

## 偵測關鍵字設定

程式啟動時會讀取專案根目錄或 exe 同層的 `buyer_reports.ini`。若檔案不存在，
會使用內建預設值：DPS 抓名稱包含 `DPS` 的 sheet；PP 先抓名稱包含 `PP` 或
`Data` 且含樞紐分析表的 sheet，若沒有可用樞紐分析表，會改讀 PP 關鍵字 sheet
或第一張 sheet 上的非樞紐表頭。DPS 料號欄可接受 `AVTC P/N`、`P/N`、`Model`，
PP 料號欄會抓名稱包含 `Part Number` 的欄位；若有多個符合欄位，會優先選擇
包含 `FG` 的欄位。
RAKEN 預設會略過 DPS 中日期數量全為 0 的列，避免尾端備註或簽核文字被當成料號；
同時只輸出到最後一個有數量的日期，尾端全空日期欄會被略過。

```ini
[sheet_detection]
dps_sheet_keywords = DPS
pp_sheet_keywords = PP, Data

[dps]
part_number_headers = AVTC P/N, P/N, Model

[pp]
part_number_field_keywords = Part Number

[customers]
names = AVTC, RAKEN

[customer.AVTC]
dps_mode = first_valid
pp_mode = first_valid
dps_drop_zero_total_rows = false
dps_trim_trailing_zero_dates = false
dps_pp_dps_weeks_ahead = 5
dps_pp_late_dps_mode = merge_to_cutoff

[customer.RAKEN]
dps_mode = merge_all
pp_mode = first_valid
dps_drop_zero_total_rows = true
dps_trim_trailing_zero_dates = true
dps_pp_dps_weeks_ahead = 2
dps_pp_late_dps_mode = drop
```

未來若 PP sheet 又有新命名，例如 `Pivot`，或 DPS 料號欄又有新表頭，可直接改成：

```ini
[sheet_detection]
pp_sheet_keywords = PP, Data, Pivot

[dps]
part_number_headers = AVTC P/N, P/N, Model, Buyer P/N
```

Windows 使用者只要修改 exe 同層的 `buyer_reports.ini` 即可，不需要重新 build。
其中 `dps_mode = first_valid` 代表取第一份格式正確的 DPS，`dps_mode = merge_all`
代表合併該客戶資料夾內所有格式正確的 DPS。
`dps_drop_zero_total_rows = true` 代表 DPS 來源列若所有日期欄都沒有非 0 數量，
就不輸出該列；RAKEN 預設開啟，AVTC 預設關閉。
`dps_trim_trailing_zero_dates = true` 代表 DPS 輸出只列到最後一個有非 0 數量的日期；
只會裁掉尾端連續空白日期，中間空白日期仍保留。RAKEN 預設開啟，AVTC 預設關閉。
料號前後的空白、實際 tab，或 Excel XML 轉義的 `_x0009_` tab，會在讀取時自動清除後再合併。
`dps_pp_dps_weeks_ahead` 代表 `DPS+PP` 中 DPS 要保留幾週，會包含目前 buyer week；
目前 buyer week 在自動模式下會套用週五提前使用下一週的規則。
`dps_pp_late_dps_mode = merge_to_cutoff` 代表 DPS 截止日之後的數字併入 DPS 最後一天；
`drop` 代表截止日之後的 DPS 不納入 `DPS+PP`，由 PP 接續週接手。

## RAKEN CTB ETA Supplier Site 設定

命令列或 Windows exe 執行時，現行只有 RAKEN CTB 會讀取並更新 ETA 設定檔
`Raken_ctb_eta_days.ini`。AVTC 的舊檔 `AVTC_ctb_eta_days.ini` 仍可保留作為歷史資料，
但現行 AVTC 不讀取、不更新，也不顯示 Supplier site ETA 設定視窗。

AVTC 仍會從 `open po` 的 `Supplier Site` 或 `Trading Vendor` 取得 Code 作為資料對應；提前天數改由
CTB E 欄的 `SET` / `SMT` / `JIT` 決定。RAKEN 會從參考檔的 `PO` sheet 讀取料號與
`Quantity Due`，再用 `ERP Price` 的 `Part No.` 對回 `Vendor Site` 作為 Supplier site、
`Vendor` 作為 Supplier。

檔案格式如下：

```ini
[ctb_eta]
default_lead_days = 15

[supplier_site]
SITE_A = 15
SITE_B = 20

# ＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝
# 本次新偵測的 Supplier Site；下一次執行時會自動移到上方。
# ＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝＝
[supplier_site_new]
SITE_C = 15

[supplier_by_site]
# Supplier 欄位；會由來源檔偵測帶入，也可手動補充。
SITE_A = Supplier A
SITE_B = Supplier B
SITE_C = Supplier C

[note_by_site]
# 備註欄位；可自由填寫，ETA 設定視窗的搜尋備註會查這裡。
SITE_A =
SITE_B = 重要料號
SITE_C =
```

`default_lead_days` 是 RAKEN 未個別設定 Supplier site 時的預設提前天數；`[supplier_site]` 內可直接修改
各 Supplier site 的提前天數，允許填 `0`。第一次偵測到的 Supplier site 會先放在
`[supplier_site_new]`，並以預設值計算。執行時按 Enter 後，程式會詢問是否開啟設定檔；
命令列回答 `Y` 時，若有新 Supplier site 會先跳出警告視窗，再使用作業系統預設文字編輯器開啟檔案；
編輯器關閉後按 Enter，當次 CTB 就會重新讀取設定。Windows exe 則會依序顯示客戶選擇、
RAKEN 週次（適用時）與 ETA 設定視窗；已確認區與新偵測區都可以修改，按下「確定並開始執行」
後才會產出報表。下一次執行時，上一輪的 `[supplier_site_new]` 會自動移到
`[supplier_site]` 上方區域，並保留你修改過的天數。
`[supplier_by_site]` 會保存每個 Supplier site 對應的 Supplier；來源檔有 Supplier 時會自動帶入，
本次未偵測到的舊 Supplier site 也可以在這裡手動補。`[note_by_site]` 是自由備註欄，預設空白，
可以直接在文字檔填寫，Windows ETA 設定視窗也會顯示並保存。

Windows ETA 設定視窗提供 Supplier site、Supplier 與備註三個搜尋欄，直接輸入文字會篩選包含該文字的項目；
搜尋可輸入繁體中文、簡體中文、英文、數字，也會正規化全形/半形英數。輸入兩個連續星號 `**` 可代表中間任意長度的文字，
例如 `CN**SIO` 可找到 `CNF22556V-WIESIO`。單一星號 `*` 會視為一般文字，清除後恢復全部 Supplier site。
表格中的備註與提前天數可用雙擊直接編輯，提前天數按 Enter 後會要求確認；Supplier site 表頭的「隱藏」按鈕可收縮該欄，
收縮後只留下紅底「展開」按鈕，再按即可展開。清單支援 Ctrl 多選、Shift 連續選取與 Ctrl+A，
可在「將選取的 Supplier site 設定提前天數」列批次套用。各欄位表頭右側的 ↑/↓ 按鈕可依 Supplier、Supplier site、備註、提前天數或狀態進行順序／倒序排列，
預設會將尚未設定的新 Supplier site 排在最前面。「全部套用預設值」按下後會先要求確認，確認後才將所有 Supplier site
套用目前的預設提前天數；尚未套用設定的新 Supplier site 會只在狀態欄以紅底標示，完成套用後恢復一般底色。
新 Supplier site 提醒視窗的標題與項目之間以空白行分隔。

程式會直接使用作業系統預設的文字檔案應用程式開啟設定檔；檔案開啟後，程式會等待你
編輯並關閉檔案，再按 Enter 繼續讀取設定。
設定檔內但本次沒有出現在來源 PO 的已確認 Supplier site，也會列在 RAKEN Windows ETA 設定視窗中，
仍可修改。現行 AVTC 不使用 Supplier site 設定檔。

## Windows 執行檔

正式給 Windows 使用者時，建議交付整個資料夾，而不是只給單一 exe：

```
BuyerReports/
├── BuyerReports.exe
├── _internal/
├── buyer_reports.ini
├── AVTC_ctb_eta_days.ini       # 舊版檔案，可保留但現行 AVTC 不使用
├── Raken_ctb_eta_days.ini      # 可選；RAKEN CTB ETA 設定
├── input/
│   ├── AVTC/
│   │   ├── DPS_PP/
│   │   └── CTB/
│   └── RAKEN/
├── output/
│   ├── AVTC/
│   │   ├── DPS_PP/
│   │   └── CTB/
│   └── RAKEN/
└── Windows執行檔(exe)使用說明.txt
```

使用者可將 AVTC DPS / PP 放進 `input/AVTC/DPS_PP/`，將一份檔名含 `CTB`、且至少有一個工作表名稱含 `CTB` 並具備核心排程結構的原檔放進 `input/AVTC/CTB/`；RAKEN 檔案放進 `input/RAKEN/`，再雙擊 `BuyerReports.exe`。
程式會先讓使用者選擇 `AVTC` 或 `RAKEN`；選擇 AVTC 後會顯示 `整理DPS+PP` / `整理CTB排程` 兩個按鈕，介面不提供「全部執行」。
選定流程後會先檢查輸入檔，缺檔或格式不符時會停在檢查頁並說明原因；Windows 版也可將 Excel 拖放到輸入區，檔案會同步複製到對應 input 子資料夾。
AVTC 的 CTB 模式只讀取 CTB 版型，不要求本次先產出 `DPS+PP.xlsx`。
RAKEN 則使用該資料夾內所有 DPS、PP、參考檔與 `shortage.xlsx` 的專用輸入規則，
其中參考檔檔名不限，但需同時含 `demand`、`PO` 工作表，`CTB` sheet 可選。
產出的 AVTC `CTB.xlsx` 沿用輸入 CTB sheet 的欄位、日期區與列格式；沒有可辨識核心欄位時不產出 AVTC CTB。
AVTC 不顯示 Supplier site ETA 設定視窗；ETA 提前天數由 CTB 類別欄決定。RAKEN 若選定客戶有 CTB 來源，會依客戶顯示 CTB ETA Supplier site 設定視窗。已確認 Supplier site
與新偵測 Supplier site 都可以選取並修改提前天數；表格會顯示 Supplier，備註欄可雙擊編輯，
也可用 Supplier site、Supplier、備註三個搜尋欄篩選；此設定流程只適用 RAKEN。
「全部套用預設值」會先要求確認，確認後才將目前清單全部設為預設值，預設為 15 天。
尚未完成設定的新偵測 Supplier site 會只在狀態欄以紅底標示，完成套用後恢復一般底色。按「確定並開始執行」後才會繼續產出。
exe 會以自身所在資料夾為根目錄，因此整包資料夾可搬到其他位置使用；
請務必先完整解壓縮，不要在 zip 壓縮檔視窗內直接執行。
若 SmartScreen 顯示「Windows 已保護你的電腦」，請確認來源可信後點
「更多資訊」→「仍要執行」。
執行時 console 會顯示階段式進度條；若某一種報表因格式錯誤失敗，另一種報表仍會繼續嘗試產出。
若失敗報表的同名輸出檔已存在，摘要會提醒該檔可能是前次執行留下的舊檔。

若要打包 exe，請先在 Windows 安裝 Python 3，確認 `py -3 --version` 或
`python --version` 其中一個可執行，然後執行：

```bat
build_exe.bat
```

打包完成後產物會在 `release/BuyerReports/`。腳本會自動建立 `input/`、
`output/`，並複製使用說明、`buyer_reports.ini`、`AVTC_ctb_eta_days.ini` 與
`Raken_ctb_eta_days.ini`。若要提供 zip 給使用者，
可自行壓縮要交付的 release 資料夾；使用者仍需要先完整解壓縮後再執行。

## 資料規律（本工具依據的規則）

### DPS

| 項目 | 規則 |
|---|---|
| 來源工作表 | 依活頁簿順序取第一張名稱包含 `buyer_reports.ini` 內 DPS 關鍵字的工作表，預設為 `DPS` |
| 表頭 | 自動尋找同時含 `Line` / `W/O`，且含有 `buyer_reports.ini` 內 DPS 料號欄別名的那一列 |
| 日期欄 | 表頭為日期型別的欄位。正常格式下，每個日期應該有兩欄，也就是 `D` / `N` 兩班。程式預設會把同一天的欄位加總 |
| 列標籤 | 使用選定的 DPS 料號欄；料號結尾帶 `*` 者預設會被排除（與人工整理一致，可用 `--include-star-parts` 保留） |
| 排序 | 模擬 Excel 樞紐：數字型標籤在前（依數值），文字型在後 |
| 空值 | 數量為 0 時留白，不填 0（與人工版一致） |
| 尾端空白日期 | 可由 `dps_trim_trailing_zero_dates` 控制；RAKEN 預設略過最後有數量日期之後的全空日期欄 |
| total | 由程式計算後以數值寫入，不再使用 Excel 公式 |
| 客戶模式 | AVTC 預設 `first_valid` 且保留 0 數量列；RAKEN 預設 `merge_all`，會合併所有可用 DPS 檔，同料號同日期累加，並略過日期數量全為 0 的列 |

**末欄彙總桶**：人工版是 Excel 樞紐日期群組的產物，最後一個日期欄其實是
「> 前一日」的彙總桶（本次檔案為 `9/4`，等於 9/4~9/26 全部相加）。
`--dps-tail-cutoff` 控制此行為：

- `auto`（預設）— 若來源檔內還有人工版 `DPS整理後` 或舊版 `DPS整理后`，就沿用它的末欄日期
- `none` — 每個日期各自成欄（未來只拿到原始檔時的預設結果）
- `YYYY-MM-DD` — 指定彙總桶起始日

### PP

PP 會優先讀取樞紐快取（`xl/pivotCache/`，來源可指向外部活頁簿的 `Raw Data`）。
本工具會先找第一張名稱包含 `buyer_reports.ini` 內 PP 關鍵字且含樞紐分析表的工作表，
預設關鍵字為 `PP`、`Data`。若沒有可用樞紐分析表，會改讀非樞紐 PP 工作表：
先找名稱包含 PP 關鍵字的 sheet，找不到就抓第一張 sheet，並用表頭驗證格式。

| 項目 | 規則 |
|---|---|
| 篩選 | 樞紐 PP 的 `Plan` 欄位預設必須是 `Production Input`（可用 `--pp-plan` 改）；非樞紐 PP 視為 buyer 已篩選資料，不套用 `Plan` |
| 列 | 使用名稱符合 `buyer_reports.ini` 內 PP 料號欄關鍵字的欄位，預設抓 `Part Number`；期間內合計為 0 者不輸出 |
| 欄 | 樞紐 PP：起始週以前的同年度 WK 從 pivot cache 補齊，起始週以後由樞紐版面推導；非樞紐 PP：直接使用來源表頭上的 `WKxx` / 月份欄 |
| 重複週次 | 跨月重複的週（如 `WK36` 同時在 Aug/Sep）若來源版面兩個月份都有週欄，會相加為單一欄；若下一月已改用 FCST，該月週明細不會再併入前一個 WK |
| 月小計欄 | 已有週明細的月份，其月欄是小計，不重複輸出 |
| 樞紐清單未勾選週欄 | 僅樞紐 PP 適用；pivot cache 中同年度、起始週以前的 WK 週欄會補齊輸出，但不納入 `total` |
| 隱藏欄 | 來源工作表中 hidden 的 WK / FCST 時間欄仍會納入，整理後會強制顯示 |
| 年度合計欄 | 略過 |
| 列序 | 依選定 PP 工作表上的客戶顯示順序，同客戶內依料號排序 |
| total | 由程式計算後以數值寫入，不再使用 Excel 公式；PP 只從起始週開始累加，欄名會寫成如 `total(WK31起)` |

**期間欄怎麼決定的**：樞紐 PP 的輸出期間分兩段處理。第一段會從 pivot cache 補齊主年度中
早於起始週的所有 WK 週欄；第二段讀取選定 PP 工作表上描述樞紐版面的那一列
（`WK27 Jul | WK28 | … | Oct-26 | Nov26FCST | 2026 TOTAL | Jan'27 FCST | …`），
從起始週開始往右取，跳過小計欄。因此來源樞紐清單未勾選的歷史週可以補回，
而 `total` 仍只從起始週開始累加；「週明細到哪個月為止、之後改用月預測」
也仍會跟著來源檔自動調整，不需改程式。
樞紐快取週欄目前支援 `WK31 26'Aug` 與 `WK31 Jul '26` 兩種格式。
非樞紐 PP 直接使用表頭上的 `WKxx` 與月份欄，並略過 `TOTAL` / `W0W`。

起始週預設為**報表基準日所在週的前一週**（保留上一週作參照），它是可見版面
銜接點，不代表輸出檔第一個 WK 一定從該週開始；報表基準日預設取樞紐快取的
更新日期。非樞紐 PP 沒有快取更新日，會先從檔名中的 `YYYYMMDD` 或 `MMDDYYYY`
推報表日，起始週預設取來源表第一個 `WKxx`。可用 `--pp-start-week` /
`--pp-report-date` 覆寫。

RAKEN 非樞紐 PP 若有 `Base on model`，輸出料號會以該欄取代
`RAKEN FG Part Number`；這只是顯示/對應名稱替換，內部計算仍保留來源列，
不會因替換後名稱相同而合併數值。

### DPS+PP

`DPS+PP.xlsx` 會直接讀取 DPS 原始解析結果與 PP 原始解析結果
（pivot cache 或非樞紐工作表），而不是把
`DPS整理後.xlsx` / `PP整理後.xlsx` 兩個檔案再相加。這樣可以套用整合專用規則：

| 項目 | 規則 |
|---|---|
| 週別 | buyer week，週六到週五 |
| 目前週 | 預設依執行日推算；週六到週四用當週，週五提前用下一週。可用 `--dps-pp-current-week` 覆寫 |
| AVTC | DPS 保留含目前週共 5 週，後續改用 PP |
| RAKEN | INI 可設定 DPS 保留週數，後續改用 PP；Windows exe 可在啟動畫面選 2 / 3 / 4 週 |
| DPS 後段數字 | AVTC 併入 DPS 保留週的最後一天；RAKEN 排除截止日之後的 DPS，由 PP 接續週接手 |
| PP 接續欄 | 只取 cutover 之後的 PP 週欄與月 FCST 欄 |
| DPS 尾端空白日期 | 若客戶設定啟用 `dps_trim_trailing_zero_dates`，只會裁掉 DPS 日期區段尾端全空日期欄，不會改變 PP 接續週 |
| BOM | AVTC 若來源檔有 `BOM1`，用 B 欄料號對應 H 欄 `vendor` / `vender`；RAKEN 由 demand 建立料號，有 CTB sheet 時使用 CTB F 欄用量與展開關係，沒有 CTB sheet 時使用 demand `特别用量` |
| RAKEN DPS | 合併 `input/RAKEN/` 內所有可解析的 DPS 檔案，包含 `PRE DPS` 檔案，不因檔名含 PRE 排除 |
| RAKEN PP Base on model | 非樞紐 PP 有 `Base on model` 時，DPS+PP A 欄顯示該值；同名顯示列仍分開保留，不因名稱替換合併數值 |
| total | 由程式加總整份 `DPS+PP` 期間欄，以數值寫入 |

### CTB

AVTC 的 `CTB.xlsx` 在 `ctb` 模式直接由輸入 CTB 版型產出；RAKEN 使用下列專用輸入流程。

| 項目 | 規則 |
|---|---|
| AVTC DPS+PP 模式 | 只需要 DPS、PP 原始檔，不產出 CTB / ETA |
| AVTC CTB 模式 | 只需要一份檔名含 `CTB`、且至少有一個工作表名稱含 `CTB` 的工作簿；程式會自動辨識日期期間、類別與 Demand/ETA/other/Balance 核心結構，不要求固定欄位位置 |
| AVTC CTB 版型 | 保留原始表頭、日期欄、列順序、公式與格式；只清除 ETA 期間值，再依 Balance 排程填值 |
| AVTC ETA | 先以 ETA 全空計算；每次找到負 Balance 就回推 SET/AV BAR=14、SMT/PD2/PD2&SET=28、JIT=7 天並重新計算後續 Balance；未辨識類別略過，不參考 PO 數量或 MOQ |
| RAKEN 參考檔 | 檔名不限，需為 `.xlsx` 且同時有 `demand`、`PO`；`CTB` sheet 可選。若多份符合會取修改時間最新者。有 CTB sheet 時沿用其版型並補 A/C/E/F/I；沒有 CTB sheet 時新建固定欄位標題版型 |
| RAKEN demand 對應 | 使用 `demand` 的 `FG PN`、`PART_NO`、`Model`、`VENDOR`；沒有 CTB sheet 時也使用 `特别用量` 作為 F 欄與需求展開用量 |
| RAKEN BOM | 先從本次 `DPS+PP` 有需求的成品料號對應 demand `FG PN`，再取該列 `PART_NO`。有 CTB sheet 時，若 `PART_NO` 是 CTB 複合群組，會依 CTB F 欄展開成實際子件；沒有 CTB sheet 時直接使用 demand `PART_NO` |
| RAKEN CTB 排序 | 有 CTB sheet 時，可計算料號依 input CTB 群組/來源列順序輸出；沒有 CTB sheet 時依 demand 來源列順序輸出。缺 mapping 成品統一放在末端 |
| RAKEN 缺 mapping 成品 | 若 `DPS+PP` 有需求的成品料號找不到 demand `FG PN`，仍會在 CTB 末端輸出該成品料號作為補資料提示；F/G/H 與期間計算欄、Balance 公式皆留白 |
| RAKEN open po | 使用參考檔 `PO` 的 `行标签` 與 `求和项:Quantity Due`，排除 `(空白)`、`總計`；只補到 DPS+PP→demand 展開出的實際料號，並用 `ERP Price` 依 `Part No.` 補 Supplier / Supplier site 後套用 ETA 提前天數 |
| RAKEN ERP Price | 使用參考檔 `ERP Price` 的 `Part No.`、`Price`、`Vendor`、`Vendor Site`；`Vendor Site` 對應 Supplier site，`Vendor` 對應 Supplier。同料號多筆時沿用第一筆，維持與 Excel VLOOKUP 類似的 first match 行為 |
| RAKEN over shortage | 使用 `shortage.xlsx` 的 `over shortage`，讀取 `Part No`、`Po Remain`、`Over Shortage`；只補到 DPS+PP→demand 展開出的實際料號 |
| AVTC Demand | CTB-only 直接沿用輸入 CTB 的 Demand，不由 DPS+PP/BOM 重建 |
| AVTC ETA | 先以 ETA 全空計算 Balance；沒有負值則全部留白，有負值則依類別回推：SET/AV BAR 14、SMT/PD2/PD2&SET 28、JIT 7 個日曆日；未辨識類別略過，不參考 PO 數量或 MOQ |
| RAKEN ETA | 依 PO 的 `Quantity Due` 逐筆模擬 Balance；每筆 PO 放在加入前第一個負值期間依 Supplier Site 往前設定的日曆日所對應的期間，未個別設定時預設 15 天。若整個期間沒有負值，則 fallback 至該筆 `Need By Date` |
| Balance | 使用 `Over Shortage` 作為 balance 起始值，Balance row 輸出為 Excel 公式，會隨 ETA / other 修改連動重算；RAKEN 的數值會直接寫入 CTB，避免引用未輸出的輔助工作表 |

AVTC CTB-only 會保留輸入 CTB A:O 欄位內容，只有 ETA 期間欄會被清空並重新填入：

| 欄位 | 規則 |
|---|---|
| A:O | 原樣保留輸入 CTB 的欄位、公式與格式 |
| 類別欄 | 決定提前天數：SET/AV BAR=14、SMT/PD2/PD2&SET=28、JIT=7；其他值略過 |
| G MOQ | 保留內容，目前不參與計算 |
| 列別欄 | 依辨識出的 Demand / ETA / other / Balance 列別分組，原樣保留 |
| 日期期間欄 | 依輸入檔自動辨識日期期間欄，清除 ETA row 的既有數值，逐次在排程日填入當次負 Balance 的絕對值，直到沒有可處理負值 |

RAKEN CTB 有 CTB sheet 時會沿用光學 CTB 版型；沒有 CTB sheet 時會新建固定欄位標題版型。A:J 與期間欄規則如下：

| 欄位 | RAKEN 規則 |
|---|---|
| A org | 有 CTB sheet 時取 input CTB A 欄；沒有 CTB sheet 時資料列留白 |
| B 樂軒料號 | 由 DPS+PP 成品料號對 demand `FG PN`，再取 `PART_NO`；有 CTB sheet 時依 CTB 展開後的實際子件料號輸出，沒有 CTB sheet 時直接輸出 demand `PART_NO`。若找不到 demand `FG PN`，則先顯示 DPS+PP 成品料號作為補資料 placeholder |
| C XM 料號AVAP管控 | 有 CTB sheet 時取 input CTB C 欄；沒有 CTB sheet 時資料列留白 |
| D Model | 取 demand 可對應的 Model；沒有則留白 |
| E Description | 有 CTB sheet 時取 input CTB E 欄；沒有 CTB sheet 時資料列留白 |
| F 用量 | 有 CTB sheet 時取 input CTB F 欄；沒有 CTB sheet 時取 demand `特别用量` |
| G Price | 取 ERP Price 對應料號的 Price；沒有則留白 |
| H Open PO | 取 PO sheet 的 `Quantity Due`；輸出到實際料號列 |
| I Allocation | 有 CTB sheet 時取 input CTB I 欄；沒有 CTB sheet 時資料列留白 |
| J 包裝MOQ | 固定留白 |
| K 與期間欄 | K 保留 demand / ETA / Balance 列類型；可計算料號會寫入 RAKEN 重算結果，缺 mapping placeholder 的期間欄與 Balance 公式留白 |

## 常用參數

| 參數 | 說明 |
|---|---|
| `--input-dir` / `--out-dir` | 輸入 / 輸出資料夾 |
| `--customer AVTC\|RAKEN` | 只處理指定工廠；省略時處理所有有輸入資料的工廠 |
| `--dps` / `--pp` | 明確指定來源檔 |
| `--skip-dps` / `--skip-pp` / `--skip-dps-pp` / `--skip-ctb` | 略過指定報表 |
| `--include-star-parts` | 保留結尾帶 `*` 的 DPS 料號 |
| `--dps-tail-cutoff` | `auto` / `none` / `YYYY-MM-DD` |
| `--pp-plan` | Plan 篩選值，預設 `Production Input` |
| `--pp-start-week` | `auto` 或週數 |
| `--pp-base-year` | 主年度兩位數，例 `26` |
| `--pp-report-date` | 報表基準日 `YYYY-MM-DD` |
| `--dps-pp-current-week` | `DPS+PP` 目前週：`auto` 或週數；`auto` 時週五提前用下一週 |
| `--raken-dps-pp-weeks` | RAKEN `DPS+PP` 的 DPS 保留週數：`2` / `3` / `4`，會覆寫 INI 與 Windows 選擇視窗 |
| `--compare` | 與來源檔內的人工整理版逐格對帳 |
| `--quiet` | 只輸出錯誤訊息 |
| `--no-pause` | Windows exe 模式下完成後不等待按 Enter |

## 對帳結果（2026-07 版來源檔）

```
=== 對帳：DPS ===
  人工版 143 列 / 本次產出 143 列
  數值差異：0 格

=== 對帳：PP ===
  人工版 109 列 / 本次產出 111 列
  ▲ 人工版漏記（原始有、人工無）共 2 筆：
      + P75WWCV22EO-.CG75VT1  {'WK32': 1241.0}
      + P98WWCV22EO-.CG98VT1  {'WK30': 6.0}
  數值差異：2 格
      ! M27USSS22ESH.HG356-1 | WK43 | 人工=1600 原始=0
      ! M27USSS22ESH.HG35C-1 | WK43 | 人工=0 原始=1600
```

DPS 完全一致。PP 的 3 處差異均為人工整理疏漏，本工具產出的是原始檔的正確值：

1. 漏記 `P75WWCV22EO-.CG75VT1`（CVTE VS）WK32 = 1,241 pcs
2. 漏記 `P98WWCV22EO-.CG98VT1`（CVTE VS）WK30 = 6 pcs
3. WK43 的 1,600 pcs 記到相鄰料號 `…HG356-1`，應為 `…HG35C-1`

> 兩筆漏記都是 CVTE VS 客戶——人工版的客戶區塊直接從 Telly 跳到 Ubiquiti，
> 整個 CVTE 群組被跳過。每月產出後建議用 `--compare` 複核。

## 內建檢核

每次執行都會列印：來源檔、實際使用的 DPS / PP 工作表、表頭列、日期欄數與區間、
被排除的 `*` 料號清單與數量、PP 來源格式、樞紐快取更新日期或非樞紐來源、
Plan 篩選筆數、
期間欄清單、`DPS+PP` cutover 週、輸出列數與合計。
另外會在下列情況示警：

- 單一 DPS / PP 來源檔格式錯誤，已略過並嘗試下一個候選檔或下一種報表
- 某個日期的欄數不是 2（D/N 兩班）
- 表頭未被判定為日期、但底下有數量的欄位（避免靜默漏算）
- 樞紐 PP 的快取更新日距今超過 45 天（可能是舊快照）
- 找不到選定 PP 工作表上的樞紐版面，改用推導模式

## 版面說明

輸出刻意貼近人工版，標題與料號欄以文字格式寫入，數量欄與 total 以數值格式寫入；
DPS / PP 的 `total` 都由程式先算好後寫入，不再依賴 Excel `=SUM()` 公式；
CTB 主表的 `OVER SHORTAGE`、`PO Remain`、`total`、Demand / PO summary 與 Balance 期間欄會寫入 Excel 公式，方便使用者開檔後手動調整 ETA / other 並連動重算。
PP 的 `total` 仍保留在期間欄後方，前面留 3 個空白欄，與人工版一致；
欄名會標示起算欄，例如 `total(WK31起)`。
差別只有一處：PP 的 A/B/C 欄補上了 `Customer` / 選定料號欄 / `Model`
標題（人工版該三格是空的）。

產出檔會自動在標題列套用篩選下拉（AutoFilter）。若來源檔內已有人工整理版
工作表（DPS：`DPS整理後` / `DPS整理后`；PP：`PP整理後` / `整理后PP`），
程式會參考該工作表複製欄寬、列高、字型、填色、框線、對齊與數字格式。
若未來只拿到原始資料、沒有人工整理版工作表，程式仍會用內建基本版面產出報表，
並保留篩選下拉功能。

## 已知限制

- 樞紐 PP 的數字來自樞紐快取**快照**。若提供者交檔前未 refresh 樞紐，工具讀到的會是舊數字。
  非樞紐 PP 會直接讀工作表上的期間欄數字。最穩健的做法仍是直接取得 `Raw Data`
  原始活頁簿，就能完全繞開快取解析。
- DPS 表頭日期在原始檔中是公式，需由 Excel 存檔（含快取值）才讀得到。
  若偵測到此問題會示警並列出受影響欄位。
