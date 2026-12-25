# ==============================================================================
# 正試學力報告 - 全國跨縣市整體 PowerPoint 簡報產出主程式
# ==============================================================================
# 說明：
#   - 彙整全國跨縣市之各年級／各科目折線圖（單縣市時改繪長條圖）、各科向度表現、
#     高低分組長條圖、家庭背景表現、各縣市平均學力表格與全國 CFA 問卷相關圖。
#   - 已修復：單縣市國中標題誤植「國小」、geom_text(hjust = c(-0.9, 1.5)) 長度錯誤、
#     g.text 誤設為 10、CFA Y 軸標題誤植「平均數」、表格列數 >= 40 時 f.size 未定義。
#   - 原始舊檔備份於 legacy/正試學力報告/正試學力報告(全體-ppt)-1020.R。
# ==============================================================================

library(tidyverse)
library(openxlsx)
library(readxl)
library(data.table)
library(ggrepel)
library(gridExtra)
library(grid)
library(officer)
library(customLayout)
library(flextable)

.load_overall_ppt_deps <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
  source(file.path(root, "R", "report_helpers.R"), encoding = "UTF-8")
}
.load_overall_ppt_deps()

#' 產出全國跨縣市整體正試學力 PowerPoint 簡報
#'
#' @param cfg 專案設定（預設呼叫 get_project_config()）
#' @return 已輸出之 PPTX 檔案路徑
run_overall_ppt_report <- function(cfg = get_project_config()) {
  old.path <- cfg$report$input_dir
  new.path <- list.files(path = old.path, full.names = TRUE)
  if (length(new.path) == 0L) {
    stop("找不到輸入檔案，請確認 cfg$report$input_dir 路徑：", old.path)
  }

  ensure_dir(cfg$report$output_dir)
  font_family   <- setup_cjk_font(cfg$font_family)
  ppt_font_name <- cfg$font_family

  df.all <- fread(new.path[1], na.strings = "", encoding = "UTF-8")
  df.all[is.na(df.all)] <- 0

  df.all$縣市 <- factor(df.all$縣市, levels = unique(df.all$縣市))
  df.all$科目 <- factor(df.all$科目, levels = unique(SUBJECT_LEVELS))
  df.all$年級 <- factor(df.all$年級, levels = unique(GRADE_LEVELS))
  df.all.id   <- add_family_identity(df.all)

  # 讀入全國 CFA 問卷相關總檔（若存在）
  new.CFA.path <- list.files(path = cfg$report$cfa_dir, full.names = TRUE)
  cfa_idx      <- cfg$report$cfa_overall_file_index
  has_cfa_file <- length(new.CFA.path) >= cfa_idx
  df.CFA.p     <- if (has_cfa_file) {
    load_cfa_data(new.CFA.path[cfa_idx], SUBJECT_LEVELS, GRADE_LEVELS)
  } else {
    data.table()
  }

  # 依各縣市總人數排序
  df.all.people <- df.all.id |>
    group_by(縣市) |>
    summarise(人數 = n(), .groups = "drop") |>
    as.data.table() |>
    setorder(人數)
  df.all.people[["縣市"]] <- vertical_text(df.all.people[["縣市"]])
  county_order_levels     <- unique(df.all.people[["縣市"]])

  df.all.cs <- df.all.id |>
    group_by(科目, 年級) |>
    summarise(人數 = n(), .groups = "drop") |>
    as.data.table() |>
    setorder(科目, 年級)

  present_grades   <- GRADE_LEVELS[GRADE_LEVELS %in% unique(as.character(df.all.id$年級))]
  present_subjects <- SUBJECT_LEVELS[SUBJECT_LEVELS %in% unique(as.character(df.all.id$科目))]

  # 兩欄表格版面配置
  lay       <- lay_new(matrix(1:2, ncol = 2), widths = c(1, 1), heights = c(1))
  titleLay  <- lay_new(1, widths = 1, heights = 1)
  layout    <- lay_bind_row(titleLay, lay, heights = c(1, 7))
  offLayout <- phl_layout(layout, margins = c(0.2, 0.2, 0.2, 0.2), innerMargins = rep(0.15, 4))

  my_ppt <- read_pptx()

  # ----------------------------------------------------------------------------
  # 1. 各縣市各年級學力表現（分科折線圖）
  # ----------------------------------------------------------------------------
  for (grade_name in present_grades) {
    df.all.idy <- df.all.id[年級 == grade_name]
    df.subject <- df.all.idy |>
      group_by(縣市, 科目) |>
      summarise(平均數 = round_half_up(mean(總平均), 2), 人數 = n(), .groups = "drop") |>
      as.data.table()

    df.subject[["縣市"]] <- factor(vertical_text(df.subject[["縣市"]]), levels = county_order_levels)
    df.subject[["科目"]] <- factor(df.subject[["科目"]], levels = unique(SUBJECT_LEVELS))

    subject.plot <- ggplot(data = df.subject, aes(x = 縣市, y = 平均數, group = 科目, color = 科目, label = 平均數)) +
      geom_line(linewidth = 1) +
      geom_point(size = 1) +
      labs(title = paste0("各縣市", grade_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
      theme_minimal() +
      make_report_theme(font_family)

    my_ppt <- add_slide(my_ppt)
    my_ppt <- ph_with(my_ppt, value = subject.plot, location = ph_location_fullsize())
  }

  # ----------------------------------------------------------------------------
  # 2. 各縣市各科目學力表現（分年級：多縣市折線圖／單縣市長條圖）
  # ----------------------------------------------------------------------------
  for (subj_name in present_subjects) {
    df.all.ids <- df.all.id[科目 == subj_name]
    counties.N <- length(unique(df.all.ids[["縣市"]]))

    df.year <- df.all.ids |>
      group_by(年級, 縣市) |>
      summarise(平均數 = round_half_up(mean(總平均), 2), 人數 = n(), .groups = "drop") |>
      as.data.table()

    df.year[["縣市"]] <- factor(vertical_text(df.year[["縣市"]]), levels = county_order_levels)
    df.year[["年級"]] <- factor(df.year[["年級"]], levels = unique(GRADE_LEVELS))

    df.year.es <- filter(df.year, 年級 %in% ELEMENTARY_GRADES)
    df.year.ms <- filter(df.year, 年級 %in% JUNIOR_HIGH_GRADES)

    if (counties.N != 1L) {
      if (nrow(df.year.es) > 0L) {
        es.plot <- ggplot(data = df.year.es, aes(x = 縣市, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
          geom_line(linewidth = 1) +
          geom_point(size = 1) +
          labs(title = paste0("各縣市國小", subj_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
          theme_minimal() +
          make_report_theme(font_family)
        my_ppt <- add_slide(my_ppt)
        my_ppt <- ph_with(my_ppt, value = es.plot, location = ph_location_fullsize())
      }

      if (nrow(df.year.ms) > 1L) {
        ms.plot <- ggplot(data = df.year.ms, aes(x = 縣市, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
          geom_line(linewidth = 1) +
          geom_point(size = 1) +
          labs(title = paste0("各縣市國中", subj_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
          theme_minimal() +
          make_report_theme(font_family)
        my_ppt <- add_slide(my_ppt)
        my_ppt <- ph_with(my_ppt, value = ms.plot, location = ph_location_fullsize())
      }
    } else {
      # 單縣市改繪長條圖（修正：使用 hjust = 0.5 避免長度錯誤，並修正國中標題）
      if (nrow(df.year.es) > 0L) {
        es.plot <- ggplot(data = df.year.es, aes(x = 縣市, y = 平均數, fill = 年級, label = 平均數)) +
          geom_bar(colour = "black", stat = "identity", position = position_dodge(0.9), linewidth = 0.3, width = 0.5) +
          geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = 6) +
          labs(title = paste0("各縣市國小", subj_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
          guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
          theme_minimal() +
          make_report_theme(font_family)
        my_ppt <- add_slide(my_ppt)
        my_ppt <- ph_with(my_ppt, value = es.plot, location = ph_location_fullsize())
      }

      if (nrow(df.year.ms) > 0L) {
        ms.plot <- ggplot(data = df.year.ms, aes(x = 縣市, y = 平均數, fill = 年級, label = 平均數)) +
          geom_bar(colour = "black", stat = "identity", position = position_dodge(0.9), linewidth = 0.3, width = 0.5) +
          geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = 6) +
          labs(title = paste0("各縣市國中", subj_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
          guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
          theme_minimal() +
          make_report_theme(font_family)
        my_ppt <- add_slide(my_ppt)
        my_ppt <- ph_with(my_ppt, value = ms.plot, location = ph_location_fullsize())
      }
    }
  }

  # ----------------------------------------------------------------------------
  # 3. 各縣市各科目各年級學力表現（向度）
  # ----------------------------------------------------------------------------
  for (c_idx in seq_len(nrow(df.all.cs))) {
    subj_name      <- as.character(df.all.cs[[c_idx, 1]])
    grade_name     <- as.character(df.all.cs[[c_idx, 2]])
    df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
    if (!file.exists(df.single.path)) next

    df.single <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
    df.single[["縣市"]] <- vertical_text(df.single[["縣市"]])

    df.single.order <- df.single |>
      group_by(縣市) |>
      summarise(人數 = n(), 平均數 = round_half_up(mean(總平均), 2), .groups = "drop") |>
      as.data.table()

    df.single.cs <- df.single[, c(-3:-21)]
    df.subscale  <- df.single.cs |>
      group_by(縣市) |>
      summarise(across(where(is.numeric), ~ round_half_up(mean(.x), 2)), .groups = "drop") |>
      as.data.table()

    n.max          <- max(nchar(as.character(unique(names(df.single.cs)))), na.rm = TRUE)
    nl             <- length(unique(names(df.single.cs)))
    gnrow          <- if (nl <= 8L && n.max <= 5L) 1L else if (nl <= 10L || n.max <= 8L) 2L else 3L
    leg_text_size  <- if (subj_name %in% c("自然", "英語文")) 9 else 11
    thm_sub        <- make_report_theme(font_family, legend_text_size = leg_text_size)

    if (nrow(df.single.order) != 1L) {
      # 依參與人數排序
      df.single.order.p <- copy(df.single.order) |> setorder(人數)
      df.subscale.p     <- copy(df.subscale)
      df.subscale.p[["縣市"]] <- factor(df.subscale.p[["縣市"]], levels = unique(df.single.order.p[["縣市"]]))
      df.subscale.PL <- pivot_longer(df.subscale.p, cols = -縣市, names_to = "向度", values_to = "平均數")

      subscale.p.plot <- ggplot(data = df.subscale.PL, aes(x = 縣市, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
        geom_line(linewidth = 1) +
        geom_point(size = 1) +
        labs(title = paste0("各縣市", subj_name, grade_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
        guides(col = guide_legend(nrow = gnrow)) +
        theme_minimal() + thm_sub

      my_ppt <- add_slide(my_ppt)
      my_ppt <- ph_with(my_ppt, value = subscale.p.plot, location = ph_location_fullsize())

      # 依平均答對率排序
      df.single.order.s <- copy(df.single.order) |> setorder(平均數)
      df.subscale.s     <- copy(df.subscale)
      df.subscale.s[["縣市"]] <- factor(df.subscale.s[["縣市"]], levels = unique(df.single.order.s[["縣市"]]))
      df.subscale.SL <- pivot_longer(df.subscale.s, cols = -縣市, names_to = "向度", values_to = "平均數")

      subscale.s.plot <- ggplot(data = df.subscale.SL, aes(x = 縣市, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
        geom_line(linewidth = 1) +
        geom_point(size = 1) +
        labs(title = paste0("各縣市", subj_name, grade_name, "學力表現"), x = "縣市平均答對率由低➜高", y = "平\n均\n數") +
        guides(col = guide_legend(nrow = gnrow)) +
        theme_minimal() + thm_sub

      my_ppt <- add_slide(my_ppt)
      my_ppt <- ph_with(my_ppt, value = subscale.s.plot, location = ph_location_fullsize())
    } else {
      df.subscale.PL <- pivot_longer(df.subscale, cols = -縣市, names_to = "向度", values_to = "平均數")
      subscale.p.plot <- ggplot(data = df.subscale.PL, aes(x = 縣市, y = 平均數, fill = 向度, label = 平均數)) +
        geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
        geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = 4) +
        labs(title = paste0("各縣市", subj_name, grade_name, "學力表現"), x = "縣市參與人數由少➜多", y = "平\n均\n數") +
        guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
        theme_minimal() + thm_sub

      my_ppt <- add_slide(my_ppt)
      my_ppt <- ph_with(my_ppt, value = subscale.p.plot, location = ph_location_fullsize())
    }
  }

  # ----------------------------------------------------------------------------
  # 4. 全國各科目各年級高低分組（長條圖）
  # ----------------------------------------------------------------------------
  for (c_idx in seq_len(nrow(df.all.cs))) {
    subj_name      <- as.character(df.all.cs[[c_idx, 1]])
    grade_name     <- as.character(df.all.cs[[c_idx, 2]])
    df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
    if (!file.exists(df.single.path)) next

    df.single <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
    sub.names <- paste0(subj_name, grade_name, "向度名稱")
    hl_res    <- calc_high_low_summary(df.single, sub.names, include_diff = TRUE)

    n.max     <- max(nchar(as.character(unique(hl_res$long[[sub.names]]))), na.rm = TRUE)
    nl        <- length(unique(hl_res$long[[sub.names]]))
    bar_text  <- if (nl <= 6L && n.max <= 6L) 5 else if (nl <= 8L && n.max <= 8L) 3 else 2
    x_size    <- if (nl <= 6L || n.max <= 6L) 16 else if (nl <= 8L && n.max <= 8L) 10 else 8

    hl.sc.plot <- ggplot(data = hl_res$long, aes(x = .data[[sub.names]], y = 平均數, fill = 計算類別, label = 平均數)) +
      geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
      geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = bar_text) +
      scale_fill_manual(values = c("#2b47d2", "#71ccfe", "#fe0733")) +
      labs(title = paste0(subj_name, grade_name, "整體學力表現"), x = "向度名稱", y = "平\n均\n數") +
      guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
      theme_minimal() +
      make_report_theme(font_family, axis_text_x_size = x_size, axis_text_x_angle = 20)

    my_ppt <- add_slide(my_ppt)
    my_ppt <- ph_with(my_ppt, value = hl.sc.plot, location = ph_location_fullsize())
  }

  # ----------------------------------------------------------------------------
  # 5. 不同家庭背景各年級整體學力表現
  # ----------------------------------------------------------------------------
  for (grade_name in present_grades) {
    df.all.idy <- df.all.id[年級 == grade_name]
    df.Identity.2 <- df.all.idy |>
      group_by(科目, 身份) |>
      summarise(平均數 = round_half_up(mean(總平均), 2), .groups = "drop") |>
      as.data.table()

    Identity.plot <- ggplot(data = df.Identity.2, aes(x = 身份, y = 平均數, fill = 科目, label = 平均數)) +
      geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
      geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = 5) +
      labs(title = paste0("不同家庭背景", grade_name, "學生整體學力表現"), y = "平\n均\n數") +
      guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
      theme_minimal() +
      make_report_theme(font_family)

    my_ppt <- add_slide(my_ppt)
    my_ppt <- ph_with(my_ppt, value = Identity.plot, location = ph_location_fullsize())
  }

  # ----------------------------------------------------------------------------
  # 6. 各年級各縣市平均學力表格（flextable，使用安全的 calc_table_font_size）
  # ----------------------------------------------------------------------------
  for (grade_name in present_grades) {
    df.all.idy    <- df.all.id[年級 == grade_name]
    科目種類.idcs <- df.all.idy[, .(N = .N), by = .(科目)] |> setorder(科目)

    for (h in seq_len(nrow(科目種類.idcs))) {
      subj_name      <- as.character(科目種類.idcs[[h, 1]])
      df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
      if (!file.exists(df.single.path)) next

      df.single <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
      soc.s.table <- df.single |>
        group_by(縣市) |>
        summarise(
          人數   = n(),
          平均數 = round_half_up(mean(總平均), 2),
          標準差 = round_half_up(sd(總平均), 2),
          .groups = "drop"
        )
      names(soc.s.table) <- gsub("縣市$", paste0(subj_name, "-縣市"), names(soc.s.table))

      if (h == 1L || h == 3L) {
        my_ppt <- add_slide(my_ppt)
        style_cor <- fpar(ftext(paste0(grade_name, "各縣市平均學力"),
                                fp_text(bold = TRUE, font.family = ppt_font_name, font.size = 40, color = "#333333")))
        my_ppt <- ph_with(my_ppt, value = style_cor, location = ph_location_type(type = "title"))
      }

      id_cor  <- if (h %in% c(1L, 2L)) h + 1L else h - 1L
      f_size  <- calc_table_font_size(nrow(soc.s.table))
      flTable <- phl_adjust_table(soc.s.table, olay = offLayout, id = id_cor)
      flTable <- bg(flTable, bg = "#add8e6", part = "header")
      flTable <- bg(flTable, bg = "#ffffff", part = "body")
      flTable <- color(flTable, color = "#000000")
      flTable <- fontsize(flTable, part = "all", size = f_size)
      flTable <- width(flTable, width = c(1.5, 1, 1, 1))
      flTable <- font(flTable, part = "all", fontname = ppt_font_name)

      my_ppt <- phl_with_flextable(my_ppt, olay = offLayout, id_cor, flTable)
    }
  }

  # ----------------------------------------------------------------------------
  # 7. 全國 CFA 問卷與成績相關（長條圖；修正 Y 軸標題為「相關係數」）
  # ----------------------------------------------------------------------------
  if (nrow(df.CFA.p) > 0L) {
    年級科目種類.CFA.id <- df.CFA.p[, .(N = .N), by = .(年級, 科目)] |> setorder(年級, 科目)
    for (i in seq_len(nrow(年級科目種類.CFA.id))) {
      cfa_grade   <- as.character(年級科目種類.CFA.id[[i, 1]])
      cfa_subj    <- as.character(年級科目種類.CFA.id[[i, 2]])
      df.CFA.p.ys <- df.CFA.p[年級 == cfa_grade & 科目 == cfa_subj] |> setorder(-`Pearson 相關`)
      df.CFA.p.ys[["向度"]] <- factor(df.CFA.p.ys[["向度"]], levels = unique(df.CFA.p.ys[["向度"]]))

      CFA.plot <- ggplot(data = df.CFA.p.ys, aes(x = `向度`, y = `Pearson 相關`, label = `Pearson 相關`)) +
        geom_bar(fill = "#b8e6fa", stat = "identity", position = position_dodge(), linewidth = 0.3) +
        geom_text(hjust = 0.5, vjust = 1.6, color = "#000000", position = position_dodge(0.9), size = 4) +
        labs(
          title = paste0(cfa_grade, "整體學生個人變項與", cfa_subj, "學力表現之相關"),
          x     = NULL,
          y     = "相\n關\n係\n數"
        ) +
        guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
        theme_minimal() +
        make_report_theme(font_family, axis_text_x_angle = 20)

      my_ppt <- add_slide(my_ppt)
      my_ppt <- ph_with(my_ppt, value = CFA.plot, location = ph_location_fullsize())
    }
  }

  out_file <- file.path(cfg$report$output_dir, paste0("整體學力-", cfg$report$output_tag_overall, ".pptx"))
  print(my_ppt, target = out_file)
  invisible(out_file)
}

if (!isTRUE(getOption("ntcu.no_autorun", FALSE))) {
  run_overall_ppt_report()
}
