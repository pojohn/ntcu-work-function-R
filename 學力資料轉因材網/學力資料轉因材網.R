# ==============================================================================
# 學力資料轉因材網格式主程式
# ==============================================================================
# 說明：
#   - 讀取各科目×年級學生二元作答反應 CSV、因材網學生 user_id 對照檔與年度能力指標檔，
#     透過矩陣相乘計算各能力指標是否全對（○ / X），並依 15,000 人自動分檔匯出 Excel。
#   - 已修復：年級比較字串陷阱與 ifelse 賦值副作用、分檔切片 off-by-one 邊界問題、
#     deleteData 欄位上限硬編碼 16000，並抽離路徑與年度設定至 R/config.R。
#   - 原始舊檔備份於 legacy/學力資料轉因材網/學力資料轉因材網.R。
# ==============================================================================

library(tidyverse)
library(openxlsx)
library(readxl)
library(data.table)

.load_adl_deps <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
}
.load_adl_deps()

#' 執行學力資料轉因材網批次轉換
#'
#' @param cfg 專案設定（預設呼叫 get_project_config()）
#' @return 已輸出之 Excel 檔案路徑向量
run_adl_conversion <- function(cfg = get_project_config()) {
  old.path      <- cfg$adl$input_dir
  new.path      <- list.files(path = old.path, full.names = TRUE)
  if (length(new.path) == 0L) {
    stop("找不到輸入檔案，請確認 cfg$adl$input_dir 路徑：", old.path)
  }

  person.n      <- as.integer(cfg$adl$person_per_file)
  test_mode     <- isTRUE(cfg$adl$test_mode)
  export_result <- isTRUE(cfg$adl$export_result)
  ensure_dir(cfg$adl$output_dir)

  # 讀入因材網學生 user_id / priori_name 對照檔
  user.id <- read_excel(
    cfg$adl$user_id_file,
    sheet     = 1,
    col_types = rep("text", 10)
  )
  user.id <- user.id[, -6]
  user.id[["學生名稱"]] <- enc2utf8(user.id[["學生名稱"]])

  # 新學年年級進位 +1 並補零為兩位數（例：5 -> "06"）
  user_grade_num <- suppressWarnings(as.integer(user.id[[2]])) + 1L
  user.id[[2]]   <- sprintf("%02d", user_grade_num)

  grade_zh_map <- c("1" = "一", "2" = "二", "3" = "三", "4" = "四", "5" = "五",
                    "6" = "六", "7" = "七", "8" = "八", "9" = "九")
  subj_code_map <- c("自然" = "S", "數學" = "M", "國語文" = "C", "英語文" = "E")

  exported_files <- character(0)

  # 注意事項：能力指標分頁年級已 +1；作答反應檔名與內容未 +1，由本程式統一 +1 對應
  for (i in seq_along(new.path)) {
    df.original <- fread(
      new.path[i],
      colClasses = list(character = 1:6), # 文字格式以保留學校 ID 開頭的 "0"
      na.strings = "",
      encoding   = "UTF-8"
    )
    # 刪除多餘的第 2 欄「年級」
    df.original <- df.original[, -2]

    # 取得原始年級數值並組成報表左上標題（修正原版 ifelse 賦值與字串比較問題）
    df.year.old <- as.integer(df.original[["年級"]][1])
    df.year.inc <- df.year.old + 1L
    subj_zh     <- as.character(df.original[["科目名稱"]][1])

    stage_label <- if (df.year.old < 6L) "國小" else "國中"
    Body.title  <- paste0(
      "補救教學評量系統 - ", cfg$exam_yyyymm, " ", subj_zh,
      " - ", cfg$year_roc, "年", stage_label, "基本學力檢測報告統計表"
    )

    # 正規化年級、班級、座號為兩位數文字格式
    df.year.new            <- sprintf("%02d", df.year.inc)
    df.original[["年級"]]  <- df.year.new

    cls_raw <- as.character(df.original[["班級"]])
    cls_n   <- nchar(cls_raw)
    df.original[["班級"]] <- ifelse(
      cls_n == 3L,
      substr(cls_raw, 2, 3),
      ifelse(cls_n == 1L, paste0("0", cls_raw), substr(cls_raw, 1, 2))
    )

    seat_raw <- as.character(df.original[["座號"]])
    df.original[["座號"]] <- ifelse(
      nchar(seat_raw) >= 2L,
      substr(seat_raw, 1, 2),
      paste0("0", seat_raw)
    )

    # 與因材網學生名單 left_join，並組合成唯一「學生資訊」識別鍵
    df.original   <- left_join(df.original, user.id, by = c("學校ID", "年級", "班級", "座號", "學生名稱"))
    df.original.1 <- df.original[, 1:10] |> unite(學生資訊, 學校ID, 年級, 班級, 座號, 學生名稱, sep = "")

    # 拆解 @XX@ 分隔之二元作答反應並矩陣化
    BR.name.length   <- length(strsplit(as.character(df.original[["二元作答反應"]][1]), "@XX@", fixed = TRUE)[[1]])
    BR.name.original <- paste0("第", seq_len(BR.name.length))

    df.BR <- df.original[, 14] |>
      separate(`二元作答反應`, into = BR.name.original, sep = "@XX@") |>
      as.data.frame()
    df.BR[df.BR == "" | is.na(df.BR)] <- 0
    df.BR.person <- df.BR |> mutate(across(everything(), as.numeric)) |> as.matrix()

    df.BR.allone <- matrix(1, nrow = nrow(df.BR.person), ncol = ncol(df.BR.person))

    # 產生匯出檔名年級與能力指標工作表名稱（例：M6）
    df.year.out <- grade_zh_map[[as.character(df.year.inc)]]
    if (is.null(df.year.out)) df.year.out <- as.character(df.year.inc)
    匯出年級 <- paste0(subj_zh, df.year.out)

    subj_code <- subj_code_map[[subj_zh]]
    if (is.null(subj_code)) subj_code <- subj_zh
    指定年級 <- paste0(subj_code, df.year.inc)

    # 讀取能力指標對照表並轉為「題目 × 能力指標」寬矩陣
    ans.original <- read_excel(
      cfg$adl$ability_file,
      sheet     = 指定年級,
      col_types = c("numeric", "text", "text", "text", "text")
    )
    ans.original[["題號"]] <- paste0("第", ans.original[["題號"]])
    ans.use       <- ans.original[, c("代號", "題號", "能力指標")]
    ans.use.W     <- pivot_wider(ans.use, names_from = 能力指標, values_from = 代號)
    ans.use.W[is.na(ans.use.W)] <- 0
    ans.use.W.out <- ans.use.W
    ans.use.mat   <- as.matrix(ans.use.W[, -1, drop = FALSE])

    # 矩陣運算比對各能力指標是否全對（全對為 1 -> ○，否則為 0 -> X）
    df.BR.person.ans <- df.BR.person %*% ans.use.mat
    df.BR.allone.ans <- df.BR.allone %*% ans.use.mat
    df.BR.end.ans    <- ifelse(df.BR.person.ans == df.BR.allone.ans, 1L, 0L) |> as.data.table()
    df.new.ans       <- ifelse(df.BR.end.ans == 1L, "○", "X")

    df.end.ans <- data.table(
      學生資訊    = df.original.1[["學生資訊"]],
      user_id     = df.original[["user_id"]],
      priori_name = df.original[["priori_name"]],
      學校ID      = df.original[["學校ID"]],
      年級        = df.original[["年級"]],
      班級        = df.original[["班級"]],
      座號        = df.original[["座號"]],
      df.new.ans
    )
    names(df.end.ans) <- enc2utf8(names(df.end.ans))

    df.end.ans.c <- df.end.ans |> mutate(across(where(is.numeric), as.character))
    df.end.ans.L <- pivot_longer(df.end.ans.c, cols = -學生資訊, names_to = "能力指標", values_to = "代碼")
    df.end.ans.W <- pivot_wider(df.end.ans.L, names_from = 學生資訊, values_from = 代碼)

    df.BR.end.ans.person <- data.table(學生資訊 = df.original.1[["學生資訊"]], df.BR.end.ans)
    df.BR.end.ans.pL     <- pivot_longer(df.BR.end.ans.person, cols = -學生資訊, names_to = "能力指標", values_to = "代碼")
    df.BR.end.ans.pW     <- pivot_wider(df.BR.end.ans.pL, names_from = 學生資訊, values_from = 代碼)

    # 除錯驗算模式輸出
    if (test_mode) {
      fwrite(as.data.table(df.BR.person),
             file = file.path(cfg$adl$output_dir, paste0("測試", 指定年級, "個人作答.csv")),
             sep = ",", bom = TRUE)
      fwrite(as.data.table(ans.use.W.out),
             file = file.path(cfg$adl$output_dir, paste0("測試", 指定年級, "能力指標.csv")),
             sep = ",", bom = TRUE)
      fwrite(df.BR.end.ans,
             file = file.path(cfg$adl$output_dir, paste0("測試", 指定年級, "核對結果.csv")),
             sep = ",", bom = TRUE)
    }

    # 正式結果匯出（依 person.n 精準分檔，避免遺漏或重複學生）
    if (export_result) {
      n_student_cols <- ncol(df.end.ans.W) - 1L
      df.cut.n       <- max(1L, as.integer(ceiling(n_student_cols / person.n)))

      for (j in seq_len(df.cut.n)) {
        col_start     <- 2L + (j - 1L) * person.n
        col_end       <- min(1L + j * person.n, ncol(df.end.ans.W))
        selected_cols <- c(1L, seq.int(col_start, col_end))

        df.out.right <- df.end.ans.W[, selected_cols, drop = FALSE]
        df.out.left  <- df.BR.end.ans.pW[, selected_cols, drop = FALSE]

        left.1   <- rowSums(as.matrix(df.out.left[, -1, drop = FALSE]), na.rm = TRUE)
        left.sum <- ncol(df.out.left) - 1L
        left.0   <- left.sum - left.1

        df.out.left.end <- data.table(
          "序號"         = seq_along(left.1),
          "基本學習內容" = df.out.left[[1]],
          "能力指標"     = df.out.left[[1]],
          "○"            = left.1,
          "△"            = "0",
          "X"            = left.0,
          "合計"         = left.sum
        )

        sheet_name <- paste0(指定年級, "-", j)
        wb <- createWorkbook()
        modifyBaseFont(wb, fontSize = 12, fontColour = "#000000", fontName = "新細明體")
        addWorksheet(wb, sheetName = sheet_name)

        # Part 1：左上報表標題
        writeData(wb, sheet = sheet_name, startCol = 1, startRow = 1, x = Body.title)

        # Part 2：左側能力指標與統計表
        writeData(wb, sheet = sheet_name, startCol = 1, startRow = 8, x = df.out.left.end)
        writeData(wb, sheet = sheet_name, startCol = 1, startRow = 2, x = df.out.left.end[1, 1:3])

        # Part 3：右側學生資訊與 ○ / X 矩陣
        right_body <- df.out.right[, -1, drop = FALSE]
        writeData(wb, sheet = sheet_name, startCol = 8, startRow = 2, x = right_body)
        writeData(wb, sheet = sheet_name, startCol = 8, startRow = 1, x = right_body[1:6, , drop = FALSE])
        deleteData(wb, sheet = sheet_name, cols = 8:(ncol(right_body) + 7L), rows = 1, gridExpand = TRUE)
        writeData(wb, sheet = sheet_name, startCol = 8, startRow = 8, x = right_body[0, , drop = FALSE])

        # 合併儲存格
        mergeCells(wb, sheet_name, cols = 1:7, rows = 1)
        mergeCells(wb, sheet_name, cols = 1,   rows = 2:8)
        mergeCells(wb, sheet_name, cols = 2,   rows = 2:8)
        mergeCells(wb, sheet_name, cols = 3,   rows = 2:8)

        out_file <- file.path(cfg$adl$output_dir, paste0(cfg$year_roc, "檢測報告_", 匯出年級, "-", j, ".xlsx"))
        saveWorkbook(wb, out_file, overwrite = TRUE)
        exported_files <- c(exported_files, out_file)
      }
    }
  }

  invisible(exported_files)
}

if (!isTRUE(getOption("ntcu.no_autorun", FALSE))) {
  system.time(run_adl_conversion())
}
