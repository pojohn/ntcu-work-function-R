# ==============================================================================
# 預試學力報告 - 第一版：從原始作答計算成績並產出含圖表之 Excel 報告
# ==============================================================================
# 說明：
#   - 輸入原始作答資料、答案檔與全體通過率，計算個人／各班／校平均與各向度通過率。
#   - 已移除未使用套件 reticulate 與已下架套件 dummies，改用 R/utils.R 與 R/pretest_plots.R。
#   - 原始舊檔備份於 legacy/預試學力報告/RtoEXCEL程式(第一版0616).R。
# ==============================================================================

library(dplyr)
library(tidyr)
library(openxlsx)
library(readxl)
library(data.table)
library(ggplot2)

.load_pretest_deps <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
  source(file.path(root, "R", "pretest_plots.R"), encoding = "UTF-8")
}
.load_pretest_deps()

#' 計算預試成績並產出學校 Excel 報告（第一版）
#'
#' @param data.path 原始學校作答檔路徑（用來擷取檔名作為學校標題）
#' @param data 已讀入之學校作答資料（前 8 欄為基本資料，第 9 欄起為題目）
#' @param soc.all.in.one 全體通過率資料框（欄位需與各班平均表一致）
#' @param key 答案檔（需包含 正確答案、評量向度 欄位）
#' @param plot.turn 是否繪製並插入圖表（預設 FALSE）
#' @param output_dir 輸出目錄（預設使用 R/config.R 的 pretest$output_dir）
#' @param report_suffix 匯出檔名後綴（預設使用 R/config.R 的 pretest$report_suffix）
school.score.plot.cc <- function(data.path,
                                 data,
                                 soc.all.in.one,
                                 key,
                                 plot.turn = FALSE,
                                 output_dir = NULL,
                                 report_suffix = NULL) {
  cfg <- get_project_config()
  if (is.null(output_dir))    output_dir    <- cfg$pretest$output_dir
  if (is.null(report_suffix)) report_suffix <- cfg$pretest$report_suffix
  ensure_dir(output_dir)

  wb <- createWorkbook()

  # 取得學校檔名前綴
  dn          <- basename(data.path) |> strsplit("[,. ]")
  school.name <- dn[[1]][1]
  data$班級   <- as.factor(data$班級)

  # ----------------------------------------------------------------------------
  # 第一部份：計算分數（向量化核對二元作答反應）
  # ----------------------------------------------------------------------------
  # 前 8 欄是學生基本資料，第 9 欄起為依序排列之作答題目
  data.q <- as.matrix(data[, -1:-8, drop = FALSE])
  key.a  <- as.character(key$正確答案)

  # 向量化比對答案，取代原本逐列 rbind 迴圈
  key_mat <- matrix(rep(key.a, each = nrow(data.q)), nrow = nrow(data.q), ncol = length(key.a))
  df.2    <- ifelse(as.character(data.q) == key_mat, 1L, 0L)
  df.2    <- matrix(df.2, nrow = nrow(data.q), ncol = ncol(data.q))
  df.2[is.na(df.2)] <- 0L
  df.2    <- as.data.frame(df.2)

  總平均 <- rowSums(df.2) / ncol(df.2)

  # 分出評量向度（使用 Base R make_dimension_matrix 取代已下架的 dummies::dummy）
  key.dummy <- make_dimension_matrix(key$評量向度)
  dim_names <- names(key.dummy)

  # 計算各向度平均答對率
  list.1 <- lapply(dim_names, function(dn_col) {
    idx <- which(key.dummy[[dn_col]] == 1L)
    rowSums(df.2[, idx, drop = FALSE]) / length(idx)
  })
  names(list.1) <- dim_names
  d1 <- do.call("cbind", list.1)

  # 報表標題加上各向度題數，例："代數(3)"
  sub.names <- vapply(
    seq_along(dim_names),
    function(idx) paste0(dim_names[idx], "(", sum(key.dummy[[idx]]), ")"),
    character(1)
  )
  d2 <- d1
  colnames(d2) <- sub.names

  # 以班級／全校為單位計算平均
  soc.1 <- data.table(班級 = data$班級, 總平均, d2)
  soc.2 <- data.table(班級 = "校平均", 總平均, d2)

  soc1 <- soc.1 |>
    group_by(班級) |>
    summarise(across(where(is.numeric), ~ mean(.x, na.rm = TRUE)), .groups = "drop")

  soc2 <- soc.2 |>
    group_by(班級) |>
    summarise(across(where(is.numeric), ~ mean(.x, na.rm = TRUE)), .groups = "drop")

  # 確保 soc.all.in.one 欄位名稱與 soc1/soc2 對齊後合併
  soc_all_aligned <- soc.all.in.one
  if (ncol(soc_all_aligned) == ncol(soc1)) {
    colnames(soc_all_aligned) <- colnames(soc1)
  }
  soc3 <- rbind(soc1, soc2, soc_all_aligned)

  # 個人成績表（供繪圖用）
  soc.s <- data.table(學校 = data$學校, 班級 = data$班級, 姓名 = data$姓名, 總平均, d1)

  # 加入表尾註釋
  note1     <- data.table(班級 = "註1:全體通過率是指參與本次預試的全國所有學生平均通過率。")
  note2     <- data.table(班級 = "註2:標題刮號內數字表示各向度包含之題數。")
  note3     <- full_join(note1, note2, by = "班級")
  soc3.note <- full_join(soc3, note3, by = "班級")

  # 寫入「個人成績(校)」與「各班成績(校)」
  out <- data.table(data[, 1:8], 總平均, d1)
  addWorksheet(wb, sheetName = "個人成績(校)")
  addWorksheet(wb, sheetName = "各班成績(校)")
  writeData(wb, sheet = "個人成績(校)", x = out)
  writeData(wb, sheet = "各班成績(校)", x = soc3.note)

  # 寫入各班獨立分頁
  class.n <- nrow(soc1)
  for (i in seq_len(class.n)) {
    classroom <- as.character(soc1$班級[i])
    class.out <- filter(out, as.character(班級) == classroom)
    note4     <- data.table(卷別 = "註1:全體通過率是指參與本次預試的全國所有學生平均通過率。")
    class.out.note <- full_join(class.out, note4, by = "卷別")
    sheet_name     <- paste0("個人與班級成績(", classroom, ")")
    addWorksheet(wb, sheetName = sheet_name)
    writeData(wb, sheet = sheet_name, x = class.out.note)
  }

  # ----------------------------------------------------------------------------
  # 第二部份：繪製圖片並嵌入工作表
  # ----------------------------------------------------------------------------
  if (isTRUE(plot.turn)) {
    font_family <- setup_cjk_font(cfg$font_family)
    plain_cols  <- c("班級", "總平均", dim_names)
    colnames(soc1) <- plain_cols
    colnames(soc3) <- plain_cols

    insert_pretest_plots(
      wb          = wb,
      soc1        = soc1,
      soc3        = soc3,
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
