# ==============================================================================
# 正試學力報告共用統計與繪圖函式 (R/report_helpers.R)
# ==============================================================================
# 說明：
#   抽離「各縣市 Excel」、「各縣市 PPT」、「全體 PPT」三支腳本重複使用的
#   常數、家庭背景分類、CFA 問卷清洗、高低分組統計、各區相關係數與 ggplot 主題。
# ==============================================================================

SUBJECT_LEVELS     <- c("國語文", "英語文", "數學", "自然")
GRADE_LEVELS       <- c("一年級", "二年級", "三年級", "四年級", "五年級", "六年級", "七年級", "八年級")
ELEMENTARY_GRADES  <- GRADE_LEVELS[1:6]
JUNIOR_HIGH_GRADES <- GRADE_LEVELS[7:8]

#' 依原住民／新住民欄位新增家庭背景「身份」欄位
add_family_identity <- function(df) {
  identity_vec <- rep("一般生", nrow(df))
  identity_vec[df$原住民 == 1 & df$新住民 == 0] <- "原住民"
  identity_vec[df$原住民 == 0 & df$新住民 == 1] <- "新住民"
  identity_vec[df$原住民 == 1 & df$新住民 == 1] <- "原+新住民"
  identity_fac <- factor(identity_vec, levels = c("一般生", "原住民", "新住民", "原+新住民"))

  # 保持原有欄位順序：前 20 欄 + 身份 + 第 21 欄（總平均）
  if (ncol(df) >= 21L) {
    data.table::data.table(df[, 1:20], 身份 = identity_fac, df[, 21:ncol(df)])
  } else {
    dt <- data.table::as.data.table(df)
    dt[, 身份 := identity_fac]
    dt
  }
}

#' 讀取並清洗 CFA 問卷相關係數總檔
load_cfa_data <- function(file_path,
                          subject_levels = SUBJECT_LEVELS,
                          grade_levels   = GRADE_LEVELS,
                          county_levels  = NULL) {
  df_cfa <- readxl::read_excel(file_path, sheet = 1, col_names = TRUE, na = "") |>
    data.table::as.data.table()

  df_cfa_p <- dplyr::filter(df_cfa, `顯著性` <= 0.05)
  df_cfa_p$`Pearson 相關` <- round_half_up(df_cfa_p$`Pearson 相關`, 2)
  df_cfa_p[is.na(df_cfa_p)] <- 0

  # 年級代碼轉中文
  grade_map <- c(
    "1" = "一年級", "2" = "二年級", "3" = "三年級",
    "4" = "四年級", "5" = "五年級", "6" = "六年級",
    "7" = "七年級", "8" = "八年級", "9" = "九年級"
  )
  for (code in names(grade_map)) {
    df_cfa_p[["年級"]] <- gsub(paste0(code, "$"), grade_map[[code]], df_cfa_p[["年級"]])
  }

  # 科目代碼轉中文
  subj_map <- c("CHI" = "國語文", "ENG" = "英語文", "MATH" = "數學", "SCI" = "自然")
  for (code in names(subj_map)) {
    df_cfa_p[["科目"]] <- gsub(paste0(code, "$"), subj_map[[code]], df_cfa_p[["科目"]])
  }

  df_cfa_p$科目 <- factor(df_cfa_p$科目, levels = unique(subject_levels))
  df_cfa_p$年級 <- factor(df_cfa_p$年級, levels = unique(grade_levels))
  if (!is.null(county_levels) && "縣市" %in% names(df_cfa_p)) {
    df_cfa_p$縣市 <- factor(df_cfa_p$縣市, levels = unique(county_levels))
  }

  data.table::as.data.table(df_cfa_p)
}

#' 計算高低分組（27% / 73% 分位數）各向度平均、標準差與高分組-低分組
#'
#' @param df_scores 單一科目年級（可為全體或單一縣市）資料，第 21 欄起為總平均與各向度
#' @param sub_col_name 向度欄位輸出標題名稱
#' @param include_diff 是否包含「高分組-低分組」列（預設 TRUE）
#' @return list(long = 長表格供繪圖, wide = 寬表格供表格輸出)
calc_high_low_summary <- function(df_scores, sub_col_name, include_diff = TRUE) {
  low_cut  <- stats::quantile(df_scores$總平均, probs = 0.27, na.rm = TRUE)
  high_cut <- stats::quantile(df_scores$總平均, probs = 0.73, na.rm = TRUE)

  hl_group <- rep("中間組", nrow(df_scores))
  hl_group[df_scores$總平均 <= low_cut]  <- "低分組"
  hl_group[df_scores$總平均 >= high_cut] <- "高分組"
  hl_group <- factor(hl_group, levels = c("高分組", "中間組", "低分組"))

  df_hl <- data.table::data.table(高低分組 = hl_group, df_scores[, 21:ncol(df_scores), with = FALSE])

  mean_row <- df_hl |>
    dplyr::summarise(dplyr::across(dplyr::where(is.numeric), ~ round_half_up(mean(.x), 2))) |>
    data.table::as.data.table()
  sd_row <- df_hl |>
    dplyr::summarise(dplyr::across(dplyr::where(is.numeric), ~ round_half_up(stats::sd(.x), 2))) |>
    data.table::as.data.table()

  rows_list <- list(
    data.table::data.table(計算類別 = "平均", mean_row),
    data.table::data.table(計算類別 = "標準差", sd_row)
  )

  if (isTRUE(include_diff)) {
    high_row <- df_hl[高低分組 == "高分組"] |>
      dplyr::summarise(dplyr::across(dplyr::where(is.numeric), ~ round_half_up(mean(.x), 2))) |>
      data.table::as.data.table()
    low_row <- df_hl[高低分組 == "低分組"] |>
      dplyr::summarise(dplyr::across(dplyr::where(is.numeric), ~ round_half_up(mean(.x), 2))) |>
      data.table::as.data.table()
    diff_row <- high_row - low_row
    rows_list[[3]] <- data.table::data.table(計算類別 = "高分組-低分組", diff_row)
  }

  combined <- dplyr::bind_rows(rows_list)
  combined$計算類別 <- factor(combined$計算類別, levels = c("平均", "標準差", "高分組-低分組"))

  long_tbl <- tidyr::pivot_longer(
    combined,
    cols      = -計算類別,
    names_to  = sub_col_name,
    values_to = "平均數"
  )
  wide_tbl <- tidyr::pivot_wider(long_tbl, names_from = 計算類別, values_from = 平均數)

  ordered_levels <- unique(wide_tbl[[sub_col_name]])
  long_tbl[[sub_col_name]] <- factor(long_tbl[[sub_col_name]], levels = ordered_levels)
  wide_tbl[[sub_col_name]] <- factor(wide_tbl[[sub_col_name]], levels = ordered_levels)

  list(long = long_tbl, wide = wide_tbl)
}

#' 計算單一縣市各區域人數與答對率／標準差之 Pearson 相關表
#'
#' @param df_single_county 單一科目年級且已篩選縣市的 data.table
#' @param title_prefix 標題前綴（例如 "數學五年級" 或 "五年級數學"）
#' @param transpose_for_ppt 是否轉置為 PPT flextable 使用的 3 欄格式
calc_region_correlation <- function(df_single_county, title_prefix, transpose_for_ppt = FALSE) {
  df_cs <- data.table::data.table(
    地區 = df_single_county[["地區"]],
    df_single_county[, 21:ncol(df_single_county), with = FALSE]
  )

  cor_mean <- df_cs |>
    dplyr::group_by(地區) |>
    dplyr::summarise(dplyr::across(dplyr::where(is.numeric), ~ round_half_up(mean(.x), 2)), .groups = "drop") |>
    data.table::as.data.table()

  cor_n <- df_cs |>
    dplyr::group_by(地區) |>
    dplyr::summarise(人數 = dplyr::n(), .groups = "drop") |>
    data.table::as.data.table()

  cor_sd <- df_cs |>
    dplyr::group_by(地區) |>
    dplyr::summarise(dplyr::across(dplyr::where(is.numeric), ~ round_half_up(stats::sd(.x), 2)), .groups = "drop") |>
    data.table::as.data.table()

  joined_mean <- dplyr::full_join(cor_n, cor_mean, by = "地區") |> data.table::as.data.table()
  joined_sd   <- dplyr::full_join(cor_n, cor_sd,   by = "地區") |> data.table::as.data.table()

  score_cols <- 3:ncol(joined_mean)
  r_mean <- stats::cor(
    x = joined_mean[["人數"]],
    y = joined_mean[, score_cols, with = FALSE],
    method = "pearson",
    use = "pairwise.complete.obs"
  ) |> round(digits = 2) |> data.table::as.data.table()

  r_sd <- stats::cor(
    x = joined_sd[["人數"]],
    y = joined_sd[, score_cols, with = FALSE],
    method = "pearson",
    use = "pairwise.complete.obs"
  ) |> round(digits = 2) |> data.table::as.data.table()

  wide_res <- dplyr::bind_rows(
    data.table::data.table(Pearson相關 = "各區人數--答對率相關", r_mean),
    data.table::data.table(Pearson相關 = "各區人數--標準差相關", r_sd)
  )

  first_col <- paste0(title_prefix, "-Pearson相關")
  names(wide_res)[1] <- first_col

  if (!isTRUE(transpose_for_ppt)) {
    return(wide_res)
  }

  long_res <- tidyr::pivot_longer(
    wide_res,
    cols      = -dplyr::all_of(first_col),
    names_to  = "向度",
    values_to = "平均數"
  )
  ppt_tbl <- tidyr::pivot_wider(
    long_res,
    names_from  = dplyr::all_of(first_col),
    values_from = 平均數
  )
  names(ppt_tbl) <- c(paste0(title_prefix, "-各向度"), "各區人數\n答對率相關", "各區人數\n標準差相關")
  ppt_tbl
}

#' 統一的 ggplot2 報告主題建構函式
make_report_theme <- function(font_family        = "sans",
                              axis_text_x_size   = 14,
                              axis_text_x_angle  = 0,
                              axis_text_x_colour = "black",
                              axis_text_y_size   = 16,
                              plot_title_size    = 18,
                              axis_title_size    = 16,
                              legend_title_size  = 16,
                              legend_text_size   = 12,
                              strip_text_size    = 12,
                              legend_position    = "bottom") {
  ggplot2::theme(
    axis.text.x     = ggplot2::element_text(colour = axis_text_x_colour, angle = axis_text_x_angle, vjust = 0.5, size = axis_text_x_size, family = font_family),
    axis.text.y     = ggplot2::element_text(angle = 0, vjust = 0.5, size = axis_text_y_size, family = font_family),
    strip.text.x    = ggplot2::element_text(size = strip_text_size, family = font_family),
    plot.title      = ggplot2::element_text(hjust = 0.5, size = plot_title_size, family = font_family),
    axis.title.x    = ggplot2::element_text(hjust = 0.5, color = "black", face = "bold", size = axis_title_size, family = font_family),
    axis.title.y    = ggplot2::element_text(hjust = 0.5, color = "black", angle = 0, vjust = 0.5, face = "bold", size = axis_title_size, family = font_family),
    legend.title    = ggplot2::element_text(colour = "black", size = legend_title_size, face = "bold", family = font_family),
    legend.text     = ggplot2::element_text(colour = "black", size = legend_text_size, family = font_family),
    legend.position = legend_position
  )
}

#' 依表格列數安全決定 PPT flextable 字體大小（修正原版列數 >= 40 時未定義之問題）
calc_table_font_size <- function(n_rows) {
  if (n_rows < 14L) return(14)
  if (n_rows < 21L) return(13)
  if (n_rows < 29L) return(12)
  if (n_rows < 35L) return(11)
  if (n_rows < 40L) return(9)
  8
}
