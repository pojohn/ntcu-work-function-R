# ==============================================================================
# 正試成績計算主程式（科目 × 年級總成績完整版）
# ==============================================================================
# 說明：
#   - 讀取各科目 CSV 原始作答檔與對應答案檔，計算個人總平均、各向度通過率、
#     縣市／全體排名與 PR 值，以及班級、學校、縣市、全體四層級統計表。
#   - 已改用 R/config.R 管理路徑與年度例外題規則、R/utils.R 取代已下架套件 dummies。
#   - 原始舊檔備份於 legacy/正試成績計算/正試程式-1020(csv科目年級總成績完整版).R。
# ==============================================================================

library(data.table)
library(dplyr)
library(openxlsx)
library(readxl)

options(digits = 15)

.load_scoring_deps <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
}
.load_scoring_deps()

#' 依科目代碼取得中文前綴與對應答案檔路徑
.resolve_answer_sheet <- function(subject_code, grade_val, cfg) {
  prefix_map <- c(C = "國", E = "英", M = "數", S = "自")
  subj_code  <- as.character(subject_code)
  if (!subj_code %in% names(prefix_map)) {
    stop("未知的測驗科目代碼：", subj_code)
  }
  sheet_name <- paste0(prefix_map[[subj_code]], grade_val)
  ans_file   <- file.path(cfg$scoring$answer_dir, cfg$scoring$answer_files[[subj_code]])
  list(sheet_name = sheet_name, ans_file = ans_file)
}

#' 執行正試成績批次計算
#'
#' @param cfg 專案設定（預設呼叫 get_project_config()）
#' @return 已輸出之 Excel 檔案路徑向量
run_formal_scoring <- function(cfg = get_project_config()) {
  old.path <- cfg$scoring$input_dir
  new.path <- list.files(path = old.path, full.names = TRUE)
  if (length(new.path) == 0L) {
    stop("找不到輸入檔案，請確認 cfg$scoring$input_dir 路徑：", old.path)
  }

  ensure_dir(cfg$scoring$output_dir)
  exported_files <- character(0)

  # 第一個迴圈：依序處理目錄內所有科目／縣市 CSV 檔（取代原寫死 1:4）
  for (i in seq_along(new.path)) {
    dn            <- basename(new.path[i]) |> strsplit("[,. ]")
    counties.name <- dn[[1]][1]
    out_subdir    <- file.path(cfg$scoring$output_dir, counties.name)
    ensure_dir(out_subdir)

    # 讀入檔案並依 (縣市, 年級, 班級代碼, 座號) 排序
    df <- fread(new.path[i], na.strings = "", encoding = "UTF-8")
    setorder(df, 縣市, 年級, 班級代碼, 座號)
    df$班級代碼 <- as.factor(df$班級代碼)
    df[is.na(df)] <- "0"

    # 取得此檔案包含的所有「科目 × 年級」組合
    科目種類 <- df[, .(N = .N), by = .(測驗科目代碼, 年級)]

    # 第二個迴圈：依科目與年級計分並匯出
    for (j in seq_len(nrow(科目種類))) {
      指定科目 <- as.character(科目種類[[j, 1]])
      年級值   <- 科目種類[[j, 2]]

      ans_info <- .resolve_answer_sheet(指定科目, 年級值, cfg)
      指定年級 <- ans_info$sheet_name
      ans      <- read_excel(ans_info$ans_file, sheet = 指定年級)

      # 篩選指定科目年級並排除缺考學生
      df.s <- df[
        as.character(測驗科目代碼) == 指定科目 &
          as.character(年級) == as.character(年級值) &
          as.character(缺考) == "0"
      ]
      if (nrow(df.s) == 0L) next

      # 套用年度例外題規則（例如 109 年 數4/數5/數6/國8 刪題或重編碼）
      df.s <- apply_scoring_special_rules(df.s, 指定年級, cfg$scoring$special_rules)

      # 依答案題數截取前 21 欄基本資料 + 題目欄
      df.s <- df.s[, 1:(21L + nrow(ans)), with = FALSE]

      # ------------------------------------------------------------------------
      # 成績計算（前 21 欄為學生基本資料，第 22 欄起為依序排列之題目）
      # ------------------------------------------------------------------------
      df.q  <- df.s[, -1:-21, with = FALSE]
      key   <- ans
      key.a <- as.character(key$正確答案)

      # 核對出二元作答反應
      n_students <- nrow(df.s)
      q_mat      <- as.matrix(df.q)
      key_mat    <- matrix(rep(key.a, each = n_students), nrow = n_students, ncol = length(key.a))
      bin_mat    <- ifelse(as.character(q_mat) == key_mat, 1L, 0L)
      bin_mat    <- matrix(bin_mat, nrow = n_students, ncol = ncol(df.q))
      bin_mat[is.na(bin_mat)] <- 0L

      df.binary.response <- as.data.frame(bin_mat)
      names(df.binary.response) <- gsub("第", "二元第", names(df.q))

      # 計算個人總平均
      總平均 <- rowSums(df.binary.response) / ncol(df.binary.response)

      # 建構評量向度矩陣並套用跨向度規則（如 109 年 英5 第 34 題）
      key.dummy <- make_dimension_matrix(key$評量向度)
      key.dummy <- apply_dimension_special_rules(key.dummy, 指定年級, cfg$scoring$special_rules)
      dim_names <- names(key.dummy)

      # 計算個人各向度平均通過率
      l1 <- lapply(dim_names, function(dn_col) {
        idx <- which(key.dummy[[dn_col]] == 1L)
        rowSums(df.binary.response[, idx, drop = FALSE]) / length(idx)
      })
      names(l1) <- dim_names
      d1 <- do.call("cbind", l1)

      # 合併個人身分資訊與成績
      soc.all <- data.table(df.s[, c(1:9, 11, 13:21), with = FALSE], 總平均, d1)

      # 計算全體排名與全體 PR 值
      all_pr_rank <- calc_pr_and_rank(soc.all$總平均)

      # 依縣市分別計算縣市排名與縣市 PR 值（維持原有縣市順序）
      counties_names <- unique(soc.all[["縣市"]])
      county_pr_list   <- vector("list", length(counties_names))
      county_rank_list <- vector("list", length(counties_names))
      for (k in seq_along(counties_names)) {
        df.Counties <- soc.all[縣市 == counties_names[k]]
        res_k <- calc_pr_and_rank(df.Counties$總平均)
        county_pr_list[[k]]   <- data.table(`百分等級(縣市PR值)` = res_k$pr)
        county_rank_list[[k]] <- data.table(`排名(縣市)` = res_k$rank)
      }
      df.4 <- rbindlist(county_pr_list)
      df.6 <- rbindlist(county_rank_list)

      # 整合個人成績總表
      soc.person <- data.table(
        df.s[, c(1:9, 11, 13:21), with = FALSE],
        df.6,
        df.4,
        `排名(全體)`         = all_pr_rank$rank,
        `百分等級(全體PR值)` = all_pr_rank$pr,
        總平均,
        d1,
        df.q,
        df.binary.response
      )

      # 團體平均需排除 缺考、補考、資源班
      soc_valid <- filter(
        soc.all,
        as.character(缺考) == "0" & as.character(補考) == "0" & as.character(資源班) == "0"
      )

      summarise_group <- function(tbl) {
        summarise(tbl, across(where(is.numeric), ~ round_half_up(.x |> mean(), 15)), .groups = "drop")
      }

      soc.class    <- soc_valid |> group_by(縣市, 學校代碼, 學校名稱, 測驗科目代碼, 年級, 班級代碼) |> summarise_group()
      soc.school   <- soc_valid |> group_by(縣市, 學校代碼, 學校名稱, 測驗科目代碼, 年級)           |> summarise_group()
      soc.counties <- soc_valid |> group_by(縣市, 測驗科目代碼, 年級)                               |> summarise_group()
      soc.total    <- soc_valid |> group_by(測驗科目代碼, 年級)                                     |> summarise_group()

      # ------------------------------------------------------------------------
      # 匯出 Excel
      # ------------------------------------------------------------------------
      wb <- createWorkbook()
      addWorksheet(wb, sheetName = "個人成績計算")
      addWorksheet(wb, sheetName = "各校各班通過率")
      addWorksheet(wb, sheetName = "各校通過率")
      addWorksheet(wb, sheetName = "縣市通過率")
      addWorksheet(wb, sheetName = "全體通過率")

      writeData(wb, sheet = "個人成績計算",   x = soc.person)
      writeData(wb, sheet = "各校各班通過率", x = soc.class)
      writeData(wb, sheet = "各校通過率",     x = soc.school)
      writeData(wb, sheet = "縣市通過率",     x = soc.counties)
      writeData(wb, sheet = "全體通過率",     x = soc.total)

      out_file <- file.path(out_subdir, paste0(counties.name, 指定科目, 年級值, "(含班級).xlsx"))
      saveWorkbook(wb, out_file, overwrite = TRUE)
      exported_files <- c(exported_files, out_file)
    }
  }

  invisible(exported_files)
}

if (!isTRUE(getOption("ntcu.no_autorun", FALSE))) {
  system.time(run_formal_scoring())
}
