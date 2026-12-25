# ==============================================================================
# 專案共用工具函式 (R/utils.R)
# ==============================================================================
# 說明：
#   提供跨平台字型設定、Base R 向度矩陣（取代已下架的 dummies 套件）、
#   浮點進位修正、PR 與名次計算、文字直排與例外題套用等通用函式。
# ==============================================================================

#' 跨平台中文字型初始化
#'
#' 在 Windows 環境會註冊 windowsFonts(A = windowsFont(preferred)) 並回傳 "A"；
#' 在 Linux / macOS 環境則安全回傳 "sans"，避免呼叫 Windows 專屬函式而報錯。
#'
#' @param preferred Windows 下偏好的字型名稱（預設 "標楷體"）
#' @return 可直接傳入 ggplot2 / gridExtra 的字型家族名稱
setup_cjk_font <- function(preferred = "標楷體") {
  if (identical(.Platform$OS.type, "windows") && exists("windowsFonts", mode = "function")) {
    tryCatch({
      grDevices::windowsFonts(A = grDevices::windowsFont(preferred))
      return("A")
    }, error = function(e) {
      return("sans")
    })
  }
  "sans"
}

#' 安全建立目錄
ensure_dir <- function(path) {
  if (!is.null(path) && nzchar(path) && !dir.exists(path)) {
    dir.create(path, recursive = TRUE, showWarnings = FALSE)
  }
  invisible(path)
}

#' 浮點數四捨五入修正（延續原程式 +1e-16 避免 0.005 捨去偏差之行為）
round_half_up <- function(x, digits = 2) {
  round(x + 1e-16, digits)
}

#' 以 Base R 建構評量向度 0/1 指示矩陣（完全取代已自 CRAN 下架的 dummies::dummy）
#'
#' @param dimensions 長度為題數的向度名稱向量
#' @return data.table，各欄為依 factor levels 排序的向度 0/1 指標
make_dimension_matrix <- function(dimensions) {
  dim_factor <- factor(dimensions)
  dim_levels <- levels(dim_factor)
  mat <- vapply(
    dim_levels,
    function(lvl) as.integer(dim_factor == lvl),
    integer(length(dim_factor))
  )
  if (!is.matrix(mat)) {
    mat <- matrix(mat, nrow = length(dim_factor), ncol = length(dim_levels))
  }
  dt <- data.table::as.data.table(mat)
  data.table::setnames(dt, dim_levels)
  dt
}

#' 計算百分等級 (PR) 與排名
#'
#' 排名採降冪 min tie；PR 值採 (rank_max - 1) / N * 100 無條件捨去，
#' 並依學力檢測規範將 PR = 100 壓為 99。
#'
#' @param scores 數值向量（例如學生總平均）
#' @return list(rank = integer/numeric, pr = numeric)
calc_pr_and_rank <- function(scores) {
  n_valid <- sum(!is.na(scores))
  if (n_valid == 0L) {
    return(list(rank = rep(NA_real_, length(scores)), pr = rep(NA_real_, length(scores))))
  }
  rank_val <- rank(-scores, ties.method = "min", na.last = "keep")
  pr_raw   <- (rank(scores, ties.method = "max", na.last = "keep") - 1) / n_valid
  pr_val   <- floor(pr_raw * 100 + 1e-14)
  pr_val[pr_val >= 100] <- 99
  list(rank = rank_val, pr = pr_val)
}

#' 將中文地名／縣市名轉為逐字換行的直排文字
#'
#' 取代原本相依正則引擎行為的 gsub("*", "\n", x)，確保跨平台結果一致。
vertical_text <- function(x) {
  vapply(
    as.character(x),
    function(s) {
      if (is.na(s) || !nzchar(s)) return(s)
      paste(strsplit(s, "", fixed = TRUE)[[1]], collapse = "\n")
    },
    character(1),
    USE.NAMES = FALSE
  )
}

#' 套用正試計分階段的題目例外規則（刪題、多選重編碼）
#'
#' @param df_s 單一科目年級的學生作答 data.table
#' @param grade_subject_key 例如 "數4"、"數5"、"數6"、"國8"
#' @param special_rules 來自 config$scoring$special_rules
#' @return 套用規則後的 data.table
apply_scoring_special_rules <- function(df_s, grade_subject_key, special_rules) {
  rule <- special_rules[[grade_subject_key]]
  if (is.null(rule)) return(df_s)

  # 1. 移除不計分題目（優先依欄名移除，找不到時才退回欄位索引）
  if (!is.null(rule$drop_questions)) {
    matched_cols <- intersect(rule$drop_questions, names(df_s))
    if (length(matched_cols) > 0L) {
      df_s <- df_s[, !matched_cols, with = FALSE]
    } else if (!is.null(rule$drop_col_index)) {
      valid_idx <- rule$drop_col_index[rule$drop_col_index <= ncol(df_s)]
      if (length(valid_idx) > 0L) {
        df_s <- df_s[, -valid_idx, with = FALSE]
      }
    }
  }

  # 2. 特定題目作答重編碼（例如 數5 第19題：1、2、複選12 皆改為 9）
  if (!is.null(rule$recode_rules)) {
    for (col_name in names(rule$recode_rules)) {
      if (col_name %in% names(df_s)) {
        rec <- rule$recode_rules[[col_name]]
        vals <- as.character(df_s[[col_name]])
        for (idx in seq_along(rec$patterns)) {
          vals <- gsub(rec$patterns[idx], rec$replacements[idx], vals)
        }
        df_s[[col_name]] <- vals
      }
    }
  }

  df_s
}

#' 套用跨向度題目規則（例如 英5 第34題同時歸入額外向度）
apply_dimension_special_rules <- function(key_dummy, grade_subject_key, special_rules) {
  rule <- special_rules[[grade_subject_key]]
  if (is.null(rule) || is.null(rule$cross_dimension)) return(key_dummy)

  for (item in rule$cross_dimension) {
    dim_name <- item$dimension
    q_idx    <- item$question_index
    if (dim_name %in% names(key_dummy) && q_idx <= nrow(key_dummy)) {
      key_dummy[[dim_name]][q_idx] <- 1L
    }
  }
  key_dummy
}

#' 跨平台將 ggplot / grob 物件存為暫存 PNG 並嵌入 openxlsx Workbook
#'
#' 取代依賴互動式繪圖視窗的 openxlsx::insertPlot()，在 Windows 與無頭 Linux 皆可穩定運作。
insert_gg_plot <- function(wb, sheet, plot_obj, startRow, startCol,
                           width, height, units = "cm", dpi = 150) {
  tmp_png <- tempfile(fileext = ".png")
  ggplot2::ggsave(
    filename = tmp_png,
    plot     = plot_obj,
    width    = width,
    height   = height,
    units    = units,
    dpi      = dpi,
    bg       = "white",
    limitsize = FALSE
  )
  openxlsx::insertImage(
    wb       = wb,
    sheet    = sheet,
    file     = tmp_png,
    startRow = startRow,
    startCol = startCol,
    width    = width,
    height   = height,
    units    = units
  )
  invisible(tmp_png)
}
