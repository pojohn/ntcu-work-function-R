# ntcu-work-function-R

國立臺中教育大學（NTCU）基本學力檢測作業之 R 語言自動化資料處理與報表產出工具集，涵蓋 **預試分析報告**、**正試成績計算**、**正試縣市／全國學力報告（Excel & PowerPoint）** 及 **因材網匯入資料轉換** 四大作業階段。

---

## 作業流程與架構

```mermaid
flowchart LR
    A["1. 預試學力報告<br/>(各校預試計分與圖表 Excel)"]
    B["2. 正試成績計算<br/>(各縣市/科目/年級計分與 PR)"]
    C["3. 正試學力報告<br/>(各縣市 Excel / PPT & 全體 PPT)"]
    D["4. 學力資料轉因材網<br/>(能力指標精熟度匯入檔)"]

    B -->|"產出個人成績、各向度答對率<br/>與二元作答反應"| C
    B -->|"產出科目×年級<br/>二元作答反應 CSV"| D
```

### 目錄結構

```text
ntcu-work-function-R/
├── R/                              # 共用設定與工具函式庫
│   ├── config.R                    # 路徑、測驗年度、字型與例外題規則設定
│   ├── utils.R                     # 跨平台字型、Base R 向度矩陣、PR/排名、直排文字
│   ├── report_helpers.R            # 家庭背景、CFA 清洗、高低分組、相關表、ggplot 主題
│   └── pretest_plots.R             # 預試報告 4 類長條圖共用繪圖函式
├── 預試學力報告/                     # 模組 1：各校預試計分與圖表 Excel
├── 正試成績計算/                     # 模組 2：各縣市／科目／年級正試計分與 PR
├── 正試學力報告/                     # 模組 3：各縣市 Excel、各縣市 PPT、全體 PPT
├── 學力資料轉因材網/                 # 模組 4：二元作答反應轉因材網能力指標匯入檔
├── legacy/                         # 原始 2020 年未修改版本之完整備份
├── README.md
└── .gitignore
```

---

## 環境需求與套件安裝

- **R 版本**：建議 R 4.1 以上（使用原生 pipe `|>`，支援 Windows / macOS / Linux）。
- **不再需要已下架套件**：已移除自 CRAN 下架的 `dummies`（改由 `R/utils.R` 內建 Base R `make_dimension_matrix()` 實作）以及未使用的 `reticulate`。
- **必要 R 套件**：

```r
install.packages(c(
  "tidyverse", "data.table", "openxlsx", "readxl",
  "ggrepel", "gridExtra", "officer", "flextable", "customLayout"
))
```

---

## 快速開始：路徑與年度設定

所有腳本皆統一讀取 `R/config.R` 的 `get_project_config()`。建議**不要直接修改硬編碼路徑**，而是在 `R/` 下建立本機覆寫檔 `R/config.local.R`（已列入 `.gitignore`，不會影響版控）：

```r
# R/config.local.R 範例
override_project_config <- function(cfg) {
  cfg$year_roc    <- "109"
  cfg$exam_yyyymm <- "202006"

  cfg$scoring$input_dir  <- "C:/data/00科目csv"
  cfg$scoring$answer_dir <- "C:/data/答案"
  cfg$scoring$output_dir <- "C:/output/scoring"

  cfg$report$input_dir   <- "C:/data/分割檔案"
  cfg$report$cfa_dir     <- "C:/data/問卷資料"
  cfg$report$output_dir  <- "C:/output/report"

  cfg$adl$input_dir      <- "C:/data/正式區"
  cfg$adl$user_id_file   <- "C:/data/1082學年度學力學生資料.xlsx"
  cfg$adl$ability_file   <- "C:/data/109答對率分布-1027.xlsx"
  cfg$adl$output_dir     <- "C:/output/adl"
  cfg
}
```

### 跨年度例外題調整

109 年度特定科目年級的刪題、多選給分或跨向度設定（`數4`、`數5`、`數6`、`國8`、`英5`）皆集中於 `R/config.R` 的 `scoring$special_rules`。切換至新年度時，僅需更新 `special_rules` 與答案檔清單即可。

---

## 四大模組說明

### 1. 預試學力報告（`預試學力報告/`）

| 檔案 | 功能 |
| :--- | :--- |
| `RtoEXCEL程式(第一版0616).R` | 定義 `school.score.plot.cc()`：從原始作答檔 + 答案檔 + 全體通過率完成計分、分向度統計並嵌入 4 類長條圖。 |
| `RtoEXCEL程式(第二版0616).R` | 定義 `school.score.plot.cc.2()`：適用於 A／B 卷需先分開計分合併之情境，直接讀入已計分 Excel 並補繪圖表。 |
| `RtoEXCEL程式使用.R` | 兩版本函式之呼叫範例。 |

- **輸入規格**：學校作答 Excel 前 8 欄為身分欄位（`卷別`、`縣市`、`學校`、`班級`、`座號`、`姓名`、`資源班`、`體育班`），第 9 欄起依題號順序排列；答案檔需含 `預試題號`、`評量向度`、`正確答案`。
- **輸出**：`{校名}109年學力預試報告.xlsx`，含 `個人成績(校)`、`各班成績(校)` 及各班級獨立分頁與內嵌長條圖。

### 2. 正試成績計算（`正試成績計算/`）

| 檔案 | 功能 |
| :--- | :--- |
| `正試程式-1020(csv科目年級總成績完整版).R` | 定義並執行 `run_formal_scoring()`，依科目（`C`/`E`/`M`/`S`）與年級批次計算個人與團體成績。 |

- **計分與統計規則**：
  - 依 `(縣市, 年級, 班級代碼, 座號)` 排序，排除 `缺考 != "0"`。
  - PR 值採 `floor(((rank_max - 1) / N) * 100 + 1e-14)`，並將 PR = 100 壓為 99。
  - 班級、學校、縣市、全體平均均排除 `缺考`、`補考`、`資源班`。
- **輸出**：依科目×年級產出 Excel，含 `個人成績計算`、`各校各班通過率`、`各校通過率`、`縣市通過率`、`全體通過率` 共 5 個分頁。

### 3. 正試學力報告（`正試學力報告/`）

| 檔案 | 功能 |
| :--- | :--- |
| `正試學力報告(all-new-excel)-1007.R` | `run_county_excel_reports()`：產出各縣市 Excel 分析報告（`家庭背景`、`各年段表現`、`各卷人數與成績相關`、`各卷學力表現`、`問卷相關係數`、`{N}年級整體學力表現`）。 |
| `正試學力報告(all-ppt-flextable)-1008.R` | `run_county_ppt_reports()`：產出各縣市 PowerPoint 簡報（含折線圖、高低分組長條圖、家庭背景、flextable 統計表與 CFA 相關圖）。 |
| `正試學力報告(全體-ppt)-1020.R` | `run_overall_ppt_report()`：產出全國跨縣市整體 PowerPoint 簡報（單縣市科目自動切換為長條圖）。 |

- **輸入規格**：成績總檔（如 `00all-1007.csv`，須為輸入目錄第 1 個檔案）、各科目×年級成績 CSV（如 `數學五年級.csv`）及 CFA 問卷相關 Excel。

### 4. 學力資料轉因材網（`學力資料轉因材網/`）

| 檔案 | 功能 |
| :--- | :--- |
| `學力資料轉因材網.R` | `run_adl_conversion()`：將 `@XX@` 分隔的學生二元作答反應，以矩陣相乘核對能力指標是否全對（`○` / `X`），並結合因材網 `user_id` 匯出。 |

- **重點規則**：
  - 因測驗在學期末、匯入因材網為新學年，年級自動 `+1` 並正規化為兩位數（班級、座號亦補齊兩位數）。
  - 預設每 `15,000` 位學生自動拆分為獨立 Excel 分檔（`-1.xlsx`, `-2.xlsx`, ...）。
  - 可將 `cfg$adl$test_mode <- TRUE` 開啟驗算 CSV 輸出。

---

## 重構與修復摘要

原始 2020 年版本已完整保留於 `legacy/`，現行版本主要改進包含：
- **跨平台支援**：新增 `setup_cjk_font()` 與 `vertical_text()`，Windows 下沿用「標楷體」，Linux／macOS 下可無錯執行。
- **Bug 修復**：
  - 預試報告圖 2 迴圈由 `1:cn` 修正為 `1:subscale`，並修正 `g2.width`、`g2.height`、`g3.nrow` 誤覆蓋 `g1.*` 的問題。
  - 全體 PPT 單縣市國中長條圖標題由「國小」修正為「國中」，並修正 `geom_text(hjust = c(-0.9, 1.5))` 長度錯誤。
  - 縣市／全體 PPT 修正 `g3.text` 誤設為 10、CFA 標籤與 Y 軸標題誤植，以及表格列數 `>= 40` 時 `f.size` 未定義之錯誤。
  - 因材網轉換修正年級字串比較陷阱、分檔切片 off-by-one 與 `deleteData` 欄位上限硬編碼。
