# ==============================================================================
# 預試學力報告 - 呼叫範例腳本
# ==============================================================================
# 說明：
#   - 可於專案根目錄或「預試學力報告/」目錄下執行。
#   - 路徑設定預設讀取 R/config.R（可建立 R/config.local.R 覆蓋本機路徑）。
#   - 原檔尾部重複的 6/16 舊版備份函式已移除（避免覆蓋 source 載入的新版），
#     完整原始備份保留於 legacy/預試學力報告/RtoEXCEL程式使用.R。
# ==============================================================================

root_dir <- if (file.exists("R/config.R")) "." else ".."
source(file.path(root_dir, "R", "config.R"), encoding = "UTF-8")
source(file.path(root_dir, "預試學力報告", "RtoEXCEL程式(第一版0616).R"), encoding = "UTF-8")
source(file.path(root_dir, "預試學力報告", "RtoEXCEL程式(第二版0616).R"), encoding = "UTF-8")

cfg <- get_project_config()

# ------------------------------------------------------------------------------
# 範例 1：使用第一版（從原始作答檔直接計分 + 繪圖）
# ------------------------------------------------------------------------------
# data.path      <- cfg$pretest$input_file
# soc.all.in.one <- read_excel(cfg$pretest$answer_file, sheet = cfg$pretest$all_pass_sheet)
# data           <- read_excel(data.path)
# key            <- read_excel(cfg$pretest$answer_file, sheet = cfg$pretest$answer_sheet)
# school.score.plot.cc(data.path, data, soc.all.in.one, key, plot.turn = TRUE)

# ------------------------------------------------------------------------------
# 範例 2：使用第二版（讀入已計算好成績的合併 Excel 僅補繪圖表）
# ------------------------------------------------------------------------------
# data.path <- cfg$pretest$input_file
# data      <- read_excel(data.path, sheet = 1) |> data.table()
# soc.all   <- read_excel(data.path, sheet = 2) |> data.table()
# school.score.plot.cc.2(data.path, data, soc.all, plot.turn = TRUE)
