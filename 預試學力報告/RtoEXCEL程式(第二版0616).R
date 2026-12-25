# ==============================================================================
# 預試學力報告 - 第二版：讀入已計算好成績之 Excel，保留分頁並補繪圖表
# ==============================================================================
# 說明：
#   - 適用於 A、B 卷需先分開計分再合併共同欄位後繪圖之情境。
#   - 共用 R/pretest_plots.R 繪圖邏輯，並移除已下架套件 dummies。
#   - 原始舊檔備份於 legacy/預試學力報告/RtoEXCEL程式(第二版0616).R。
# ==============================================================================

library(dplyr)
library(tidyr)
library(openxlsx)
library(readxl)
library(data.table)
library(ggplot2)

.load_pretest_deps_v2 <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
  source(file.path(root, "R", "pretest_plots.R"), encoding = "UTF-8")
}
.load_pretest_deps_v2()

#' 讀入已計分之預試 Excel 並補繪圖表（第二版）
#'
#' @param data.path 已計算好成績的 Excel 路徑（會複製全部原有分頁）
#' @param data 第 1 分頁之個人成績資料（第 3 欄為座號，繪圖前會排除）
#' @param soc.all 第 2 分頁之班級 + 校平均 + 全體通過率表
#' @param plot.turn 是否繪製並插入圖表（預設 FALSE）
#' @param output_dir 輸出目錄（預設使用 R/config.R 的 pretest$output_dir）
#' @param report_suffix 匯出檔名後綴（預設使用 R/config.R 的 pretest$report_suffix）
school.score.plot.cc.2 <- function(data.path,
                                   data,
                                   soc.all,
                                   plot.turn = FALSE,
                                   output_dir = NULL,
                                   report_suffix = NULL) {
  cfg <- get_project_config()
  if (is.null(output_dir))    output_dir    <- cfg$pretest$output_dir
  if (is.null(report_suffix)) report_suffix <- cfg$pretest$report_suffix
  ensure_dir(output_dir)

  # 第一步：複製原檔所有分頁至新 Workbook
  wb          <- createWorkbook()
  dn          <- basename(data.path) |> strsplit("[,. ]")
  school.name <- dn[[1]][1]
  data$班級   <- as.factor(data$班級)

  sheet_names <- getSheetNames(data.path)
  for (i in seq_along(sheet_names)) {
    addWorksheet(wb, sheetName = sheet_names[i])
    df_sheet <- readWorkbook(data.path, sheet = i)
    writeData(wb, sheet = sheet_names[i], x = df_sheet)
  }

  # 第二步：繪製圖表並嵌入工作表
  if (isTRUE(plot.turn)) {
    font_family <- setup_cjk_font(cfg$font_family)

    # 排除第 3 欄（座號）以符合繪圖格式（學校、班級、姓名、總平均、各向度...）
    soc.s <- data[, -3]
    soc.1 <- soc.s |>
      group_by(班級) |>
      summarise(across(where(is.numeric), ~ mean(.x, na.rm = TRUE)), .groups = "drop")

    # 確保 soc.all 與 soc.1 欄位名稱一致
    soc_all_clean <- as.data.frame(soc.all)
    if (ncol(soc_all_clean) == ncol(soc.1)) {
      colnames(soc_all_clean) <- colnames(soc.1)
    }

    insert_pretest_plots(
      wb          = wb,
      soc1        = soc.1,
      soc3        = soc_all_clean,
      soc_s       = soc.s,
      school_name = school.name,
      font_family = font_family
    )
  }

  # 儲存輸出檔案
  out_file <- file.path(output_dir, paste0(school.name, report_suffix, ".xlsx"))
  saveWorkbook(wb, out_file, overwrite = TRUE)
  invisible(out_file)
}
