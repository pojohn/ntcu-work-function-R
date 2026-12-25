# ==============================================================================
# 正試學力報告 - 各縣市 PowerPoint 簡報產出主程式 (officer + flextable)
# ==============================================================================
# 說明：
#   - 依縣市產出學力表現折線圖、高低分組長條圖、家庭背景長條圖、相關表、
#     各科學力表現表、各區平均學力表與 CFA 問卷相關圖之 PPTX 簡報。
#   - 已修復：g3.text 誤設為 10、CFA 標籤誤用 g1.text 與 Y 軸標題誤植、
#     表格列數 >= 40 時 f.size 未定義等問題。
#   - 原始舊檔備份於 legacy/正試學力報告/正試學力報告(all-ppt-flextable)-1008.R。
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

.load_report_ppt_deps <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
  source(file.path(root, "R", "report_helpers.R"), encoding = "UTF-8")
}
.load_report_ppt_deps()

#' 建立兩欄式 PPT 表格版面配置
.make_two_col_layout <- function() {
  lay      <- lay_new(matrix(1:2, ncol = 2), widths = c(1, 1), heights = c(1))
  titleLay <- lay_new(1, widths = 1, heights = 1)
  layout   <- lay_bind_row(titleLay, lay, heights = c(1, 7))
  phl_layout(layout, margins = c(0.2, 0.2, 0.2, 0.2), innerMargins = rep(0.15, 4))
}

#' 建立 2x2 四格 PPT 表格版面配置
.make_four_grid_layout <- function() {
  lay      <- lay_new(matrix(1:4, ncol = 2), widths = c(1, 1), heights = c(1, 1))
  titleLay <- lay_new(1, widths = 1, heights = 1)
  layout   <- lay_bind_row(titleLay, lay, heights = c(1, 7))
  phl_layout(layout, margins = c(0.2, 0.2, 0.2, 0.2), innerMargins = rep(0.15, 4))
}

#' 套用共用 flextable 樣式
.style_ppt_flextable <- function(tbl, offLayout, slot_id, widths, font_size, font_name) {
  fl <- phl_adjust_table(tbl, olay = offLayout, id = slot_id)
  fl <- bg(fl, bg = "#add8e6", part = "header")
  fl <- bg(fl, bg = "#ffffff", part = "body")
  fl <- color(fl, color = "#000000")
  fl <- fontsize(fl, part = "all", size = font_size)
  fl <- width(fl, width = widths)
  fl <- font(fl, part = "all", fontname = font_name)
  fl
}

#' 依縣市批次產出正試學力 PowerPoint 簡報
#'
#' @param cfg 專案設定（預設呼叫 get_project_config()）
#' @return 已輸出之 PPTX 檔案路徑向量
run_county_ppt_reports <- function(cfg = get_project_config()) {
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
  縣市種類    <- df.all[, .(N = .N), by = .(縣市)] |> setorder(縣市)
  df.all$科目 <- factor(df.all$科目, levels = unique(SUBJECT_LEVELS))
  df.all$年級 <- factor(df.all$年級, levels = unique(GRADE_LEVELS))

  df.all.id <- add_family_identity(df.all)

  # 讀入 CFA 問卷相關總檔
  new.CFA.path <- list.files(path = cfg$report$cfa_dir, full.names = TRUE)
  cfa_idx      <- cfg$report$cfa_county_file_index
  has_cfa_file <- length(new.CFA.path) >= cfa_idx
  df.CFA.p     <- if (has_cfa_file) {
    load_cfa_data(new.CFA.path[cfa_idx], SUBJECT_LEVELS, GRADE_LEVELS, levels(df.all$縣市))
  } else {
    data.table()
  }

  enable_plots   <- cfg$report$enable_plots
  two_col_layout <- .make_two_col_layout()
  grid4_layout   <- .make_four_grid_layout()
  exported_files <- character(0)

  for (a in seq_len(nrow(縣市種類))) {
    county_name <- as.character(縣市種類[[a, 1]])
    df.all.idc  <- df.all.id[縣市 == county_name]

    has_county_cfa <- nrow(df.CFA.p) > 0L && nrow(df.CFA.p[縣市 == county_name]) > cfg$report$min_cfa_rows
    if (has_county_cfa) {
      df.CFA.p.idc         <- df.CFA.p[縣市 == county_name]
      年級科目種類.CFA.idc <- df.CFA.p.idc[, .(N = .N), by = .(年級, 科目)] |> setorder(年級, 科目)
    }

    幾年級.idc   <- df.all.idc[, .(N = .N), by = .(年級)] |> setorder(年級)
    科目種類.idc <- df.all.idc[, .(N = .N), by = .(科目)] |> setorder(科目)

    my_ppt <- read_pptx()

    # --------------------------------------------------------------------------
    # 1. 縣市各科目各區域「學力表現」(折線圖：國小／國中)
    # --------------------------------------------------------------------------
    if (isTRUE(enable_plots$stage_performance)) {
      for (b in seq_len(nrow(科目種類.idc))) {
        subj_name   <- as.character(科目種類.idc[[b, 1]])
        df.all.idcs <- copy(df.all.idc[科目 == subj_name])
        df.all.idcs[["地區"]] <- vertical_text(df.all.idcs[["地區"]])

        df.year <- df.all.idcs |>
          group_by(年級, 地區) |>
          summarise(平均數 = round_half_up(mean(總平均), 2), 人數 = n(), .groups = "drop") |>
          as.data.table() |>
          setorder(人數)
        df.year$地區 <- factor(df.year$地區, levels = unique(df.year$地區))

        nl       <- length(unique(df.year$地區))
        x_size   <- if (nl < 25L) 14 else 12
        thm_reg  <- make_report_theme(font_family, axis_text_x_size = x_size)

        df.year.es <- filter(df.year, 年級 %in% ELEMENTARY_GRADES)
        df.year.ms <- filter(df.year, 年級 %in% JUNIOR_HIGH_GRADES)

        if (nrow(df.year.es) > 0L) {
          es.p2 <- ggplot(data = df.year.es, aes(x = 地區, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, "國小各區域", subj_name, "學力表現"),
                 x = "區域參與人數由少➜多", y = "平\n均\n數") +
            theme_minimal() + thm_reg

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = es.p2, location = ph_location_fullsize())
        }

        if (nrow(df.year.ms) > 1L) {
          ms.p2 <- ggplot(data = df.year.ms, aes(x = 地區, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, "國中各區域", subj_name, "學力表現"),
                 x = "區域參與人數由少➜多", y = "平\n均\n數") +
            theme_minimal() + thm_reg

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = ms.p2, location = ph_location_fullsize())
        }
      }

      # ------------------------------------------------------------------------
      # 2. 縣市各科目各校「學力表現」(折線圖：國小／國中)
      # ------------------------------------------------------------------------
      for (b in seq_len(nrow(科目種類.idc))) {
        subj_name   <- as.character(科目種類.idc[[b, 1]])
        df.all.idcs <- df.all.idc[科目 == subj_name]

        df.year <- df.all.idcs |>
          group_by(年級, 學校ID) |>
          summarise(平均數 = round_half_up(mean(總平均), 2), 人數 = n(), .groups = "drop") |>
          as.data.table() |>
          setorder(人數)
        df.year$學校ID <- factor(df.year$學校ID, levels = unique(df.year$學校ID))

        x_size  <- if (nrow(df.year) < 25L) 14 else 12
        thm_sch <- make_report_theme(font_family, axis_text_x_size = x_size, axis_text_x_colour = "white")

        df.year.es <- filter(df.year, 年級 %in% ELEMENTARY_GRADES)
        df.year.ms <- filter(df.year, 年級 %in% JUNIOR_HIGH_GRADES)

        if (nrow(df.year.es) > 0L) {
          es.p2 <- ggplot(data = df.year.es, aes(x = 學校ID, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
            geom_line(linewidth = 0.5) +
            geom_point(size = 0.5) +
            labs(title = paste0(county_name, "國小各校", subj_name, "學力表現"),
                 x = "學校參與人數由少➜多", y = "平\n均\n數") +
            theme_minimal() + thm_sch

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = es.p2, location = ph_location_fullsize())
        }

        if (nrow(df.year.ms) > 1L) {
          ms.p2 <- ggplot(data = df.year.ms, aes(x = 學校ID, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
            geom_line(linewidth = 0.5) +
            geom_point(size = 0.5) +
            labs(title = paste0(county_name, "國中各校", subj_name, "學力表現"),
                 x = "學校參與人數由少➜多", y = "平\n均\n數") +
            theme_minimal() + thm_sch

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = ms.p2, location = ph_location_fullsize())
        }
      }
    }

    # --------------------------------------------------------------------------
    # 3. 縣市各年級各區域整體表現 + 各科向度分區／分校折線圖 + 高低分組長條圖
    # --------------------------------------------------------------------------
    for (c_idx in seq_len(nrow(幾年級.idc))) {
      grade_name    <- as.character(幾年級.idc[[c_idx, 1]])
      df.all.idcy   <- copy(df.all.idc[年級 == grade_name])
      科目種類.idcs <- df.all.idcy[, .(N = .N), by = .(科目)] |> setorder(科目)

      df.all.idcy[["地區"]] <- vertical_text(df.all.idcy[["地區"]])
      g4.01 <- df.all.idcy |>
        group_by(地區, 科目) |>
        summarise(
          人數   = n(),
          平均數 = round_half_up(mean(總平均), 2),
          標準差 = round_half_up(sd(總平均), 2),
          .groups = "drop"
        ) |>
        as.data.table() |>
        setorder(人數)
      g4.01$地區 <- factor(g4.01$地區, levels = unique(g4.01$地區))

      x_size <- if (nrow(g4.01) < 25L) 14 else 12
      p4 <- ggplot(g4.01, aes(x = 地區, y = 平均數, group = 科目, color = 科目, label = 平均數)) +
        geom_line(linewidth = 1) +
        geom_point(size = 1) +
        labs(title = paste0(county_name, grade_name, "各區域整體學力表現"),
             x = "區域參與人數由少➜多", y = "平\n均\n數") +
        theme_minimal() +
        make_report_theme(font_family, axis_text_x_size = x_size)

      my_ppt <- add_slide(my_ppt)
      my_ppt <- ph_with(my_ppt, value = p4, location = ph_location_fullsize())

      for (d in seq_len(nrow(科目種類.idcs))) {
        subj_name      <- as.character(科目種類.idcs[[d, 1]])
        df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
        if (!file.exists(df.single.path)) next

        df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
        df.single.c <- copy(df.single[縣市 == county_name])
        if (nrow(df.single.c) == 0L) next

        df.single.c[["地區"]] <- vertical_text(df.single.c[["地區"]])

        if (isTRUE(enable_plots$region_performance)) {
          # (a) 各區域向度折線圖
          df.single.c2 <- df.single.c[, c(2, 5, 21:ncol(df.single.c)), with = FALSE]
          soc.s.21.m <- df.single.c2 |>
            group_by(地區) |>
            summarise(across(where(is.numeric), ~ round_half_up(mean(.x), 2)), .groups = "drop")
          soc.s.21.p <- df.single.c2 |>
            group_by(縣市, 地區) |>
            summarise(人數 = n(), .groups = "drop") |>
            as.data.table() |>
            setorder(人數)
          soc.s.21 <- full_join(soc.s.21.p, soc.s.21.m, by = "地區") |> as.data.table()

          soc.t.order <- copy(soc.s.21) |> setorder(總平均)
          soc.t.order$地區 <- factor(soc.t.order$地區, levels = unique(soc.t.order$地區))
          soc.t.22 <- pivot_longer(soc.t.order[, c(-1, -3:-4)], cols = -地區, names_to = "向度", values_to = "平均數")

          soc.p.order <- copy(soc.s.21) |> setorder(人數)
          soc.p.order$地區 <- factor(soc.p.order$地區, levels = unique(soc.p.order$地區))
          soc.p.22 <- pivot_longer(soc.p.order[, c(-1, -3:-4)], cols = -地區, names_to = "向度", values_to = "平均數")

          n.max         <- max(nchar(as.character(unique(names(soc.s.21)))), na.rm = TRUE)
          nl            <- length(unique(names(soc.s.21)))
          reg_x_size    <- if (nrow(soc.s.21) < 25L) 14 else 12
          leg_text_size <- if (n.max < 6L) 12 else 9
          gnrow         <- if (nl <= 10L && n.max <= 5L) 1L else if (nl <= 10L || n.max <= 8L) 2L else 3L
          thm4_sub      <- make_report_theme(font_family, axis_text_x_size = reg_x_size, legend_text_size = leg_text_size)

          p5 <- ggplot(soc.t.22, aes(x = 地區, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, grade_name, subj_name, "各區域學力表現"),
                 x = paste0(subj_name, "區域平均答對率由低➜高"), y = "平\n均\n數") +
            guides(col = guide_legend(nrow = gnrow)) +
            theme_minimal() + thm4_sub

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = p5, location = ph_location_fullsize())

          p6 <- ggplot(soc.p.22, aes(x = 地區, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, grade_name, subj_name, "各區域學力表現"),
                 x = "區域參與人數由少➜多", y = "平\n均\n數") +
            guides(col = guide_legend(nrow = gnrow)) +
            theme_minimal() + thm4_sub

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = p6, location = ph_location_fullsize())

          # (b) 各校向度折線圖
          thm5 <- make_report_theme(font_family, axis_text_x_size = reg_x_size, axis_text_x_angle = 20,
                                    axis_text_x_colour = "white", legend_text_size = leg_text_size)
          df.single.c.school <- df.single.c[, c(2, 4, 21:ncol(df.single.c)), with = FALSE]
          soc.school.21.m <- df.single.c.school |>
            group_by(學校ID) |>
            summarise(across(where(is.numeric), ~ round_half_up(mean(.x), 2)), .groups = "drop")
          soc.school.21.p <- df.single.c.school |>
            group_by(縣市, 學校ID) |>
            summarise(人數 = n(), .groups = "drop") |>
            as.data.table() |>
            setorder(人數)
          soc.school.21 <- full_join(soc.school.21.p, soc.school.21.m, by = "學校ID") |> as.data.table()

          soc.school.t <- copy(soc.school.21) |> setorder(總平均)
          soc.school.t$學校ID <- factor(soc.school.t$學校ID, levels = unique(soc.school.t$學校ID))
          soc.school.t.22 <- pivot_longer(soc.school.t[, c(-1, -3:-4)], cols = -學校ID, names_to = "向度", values_to = "平均數")

          soc.school.p <- copy(soc.school.21) |> setorder(人數)
          soc.school.p$學校ID <- factor(soc.school.p$學校ID, levels = unique(soc.school.p$學校ID))
          soc.school.p.22 <- pivot_longer(soc.school.p[, c(-1, -3:-4)], cols = -學校ID, names_to = "向度", values_to = "平均數")

          p7 <- ggplot(soc.school.t.22, aes(x = 學校ID, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
            geom_line(linewidth = 0.5) +
            geom_point(size = 0.5) +
            labs(title = paste0(county_name, grade_name, subj_name, "各校學力表現"),
                 x = paste0(subj_name, "學校平均答對率由低➜高"), y = "平\n均\n數") +
            guides(col = guide_legend(nrow = gnrow)) +
            theme_minimal() + thm5

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = p7, location = ph_location_fullsize())

          p8 <- ggplot(soc.school.p.22, aes(x = 學校ID, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
            geom_line(linewidth = 0.5) +
            geom_point(size = 0.5) +
            labs(title = paste0(county_name, grade_name, subj_name, "各校學力表現"),
                 x = "學校參與人數由少➜多", y = "平\n均\n數") +
            guides(col = guide_legend(nrow = gnrow)) +
            theme_minimal() + thm5

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = p8, location = ph_location_fullsize())
        }

        # (c) 高低分組長條圖（修正原版 g3.text = g3.axis.text.x = 10 誤賦值）
        if (isTRUE(enable_plots$high_low_group)) {
          sub.names <- paste0(subj_name, grade_name, "向度名稱")
          hl_res    <- calc_high_low_summary(df.single.c, sub.names, include_diff = TRUE)

          n.max     <- max(nchar(as.character(unique(hl_res$long[[sub.names]]))), na.rm = TRUE)
          nl        <- length(unique(hl_res$long[[sub.names]]))
          g3.text   <- if (nl <= 6L && n.max <= 6L) 5 else if (nl <= 8L && n.max <= 8L) 3 else 2
          g3.axis.x <- if (nl <= 6L || n.max <= 6L) 16 else if (nl <= 8L && n.max <= 8L) 10 else 8

          p9 <- ggplot(data = hl_res$long, aes(x = .data[[sub.names]], y = 平均數, fill = 計算類別, label = 平均數)) +
            geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
            geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = g3.text) +
            scale_fill_manual(values = c("#2b47d2", "#71ccfe", "#fe0733")) +
            labs(title = paste0(county_name, subj_name, grade_name, "學力表現"), x = "向度名稱", y = "平\n均\n數") +
            guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
            theme_minimal() +
            make_report_theme(font_family, axis_text_x_size = g3.axis.x, axis_text_x_angle = 20)

          my_ppt <- add_slide(my_ppt)
          my_ppt <- ph_with(my_ppt, value = p9, location = ph_location_fullsize())
        }
      }
    }

    # --------------------------------------------------------------------------
    # 4. 不同家庭背景（長條圖）
    # --------------------------------------------------------------------------
    if (isTRUE(enable_plots$family_background)) {
      for (e in seq_len(nrow(幾年級.idc))) {
        grade_name  <- as.character(幾年級.idc[[e, 1]])
        df.all.idcy <- df.all.idc[年級 == grade_name]

        df.Identity.2 <- df.all.idcy |>
          group_by(科目, 身份) |>
          summarise(總平均數 = round_half_up(mean(總平均), 2), .groups = "drop") |>
          as.data.table()

        p10 <- ggplot(data = df.Identity.2, aes(x = 身份, y = 總平均數, fill = 科目, label = 總平均數)) +
          geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
          geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = 5) +
          labs(title = paste0(county_name, "不同家庭背景", grade_name, "學生學力表現"), y = "平\n均\n數") +
          guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
          theme_minimal() +
          make_report_theme(font_family)

        my_ppt <- add_slide(my_ppt)
        my_ppt <- ph_with(my_ppt, value = p10, location = ph_location_fullsize())
      }
    }

    # --------------------------------------------------------------------------
    # 5. 各卷人數與成績相關表格（flextable）
    # --------------------------------------------------------------------------
    if (isTRUE(enable_plots$correlation_tables)) {
      for (g in seq_len(nrow(幾年級.idc))) {
        grade_name    <- as.character(幾年級.idc[[g, 1]])
        df.all.idcy   <- df.all.idc[年級 == grade_name]
        科目種類.idcs <- df.all.idcy[, .(N = .N), by = .(科目)] |> setorder(科目)

        for (h in seq_len(nrow(科目種類.idcs))) {
          subj_name      <- as.character(科目種類.idcs[[h, 1]])
          df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
          if (!file.exists(df.single.path)) next

          df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
          df.single.c <- df.single[縣市 == county_name]
          if (nrow(df.single.c) == 0L) next

          cor.ct3.W <- calc_region_correlation(df.single.c, paste0(grade_name, subj_name), transpose_for_ppt = TRUE)

          if (h == 1L || h == 3L) {
            my_ppt <- add_slide(my_ppt)
            style_cor <- fpar(ftext("相關表", fp_text(bold = TRUE, font.family = ppt_font_name, font.size = 40, color = "#333333")))
            my_ppt <- ph_with(my_ppt, value = style_cor, location = ph_location_type(type = "title"))
          }

          id_cor  <- if (h %in% c(1L, 2L)) h + 1L else h - 1L
          flTable <- .style_ppt_flextable(cor.ct3.W, two_col_layout, id_cor, c(2, 1, 1), 12, ppt_font_name)
          my_ppt  <- phl_with_flextable(my_ppt, olay = two_col_layout, id_cor, flTable)
        }
      }
    }

    # --------------------------------------------------------------------------
    # 6. 各卷學力表現表格（平均／標準差，2x2 四格 flextable）
    # --------------------------------------------------------------------------
    if (isTRUE(enable_plots$high_low_group)) {
      for (k in seq_len(nrow(幾年級.idc))) {
        grade_name    <- as.character(幾年級.idc[[k, 1]])
        df.all.idcy   <- df.all.idc[年級 == grade_name]
        科目種類.idcs <- df.all.idcy[, .(N = .N), by = .(科目)] |> setorder(科目)

        for (m in seq_len(nrow(科目種類.idcs))) {
          subj_name      <- as.character(科目種類.idcs[[m, 1]])
          df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
          if (!file.exists(df.single.path)) next

          df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
          df.single.c <- df.single[縣市 == county_name]
          if (nrow(df.single.c) == 0L) next

          sub.names <- paste0(subj_name, grade_name, "向度名稱")
          hl_res    <- calc_high_low_summary(df.single.c, sub.names, include_diff = FALSE)

          if (m == 1L) {
            my_ppt <- add_slide(my_ppt)
            style_cor <- fpar(ftext(paste0(county_name, grade_name, "各科學力表現"),
                                    fp_text(bold = TRUE, font.family = ppt_font_name, font.size = 40, color = "#333333")))
            my_ppt <- ph_with(my_ppt, value = style_cor, location = ph_location_type(type = "title"))
          }

          flTable <- .style_ppt_flextable(hl_res$wide, grid4_layout, m + 1L, c(3, 0.7, 0.7), 12, ppt_font_name)
          my_ppt  <- phl_with_flextable(my_ppt, olay = grid4_layout, m + 1L, flTable)
        }
      }
    }

    # --------------------------------------------------------------------------
    # 7. 各區平均學力表格（flextable，使用安全的 calc_table_font_size）
    # --------------------------------------------------------------------------
    if (isTRUE(enable_plots$correlation_tables)) {
      for (g in seq_len(nrow(幾年級.idc))) {
        grade_name    <- as.character(幾年級.idc[[g, 1]])
        df.all.idcy   <- df.all.idc[年級 == grade_name]
        科目種類.idcs <- df.all.idcy[, .(N = .N), by = .(科目)] |> setorder(科目)

        for (h in seq_len(nrow(科目種類.idcs))) {
          subj_name      <- as.character(科目種類.idcs[[h, 1]])
          df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
          if (!file.exists(df.single.path)) next

          df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
          df.single.c <- df.single[縣市 == county_name]
          if (nrow(df.single.c) == 0L) next

          soc.s.11 <- df.single.c |>
            group_by(地區) |>
            summarise(
              人數   = n(),
              平均數 = round_half_up(mean(總平均), 2),
              標準差 = round_half_up(sd(總平均), 2),
              .groups = "drop"
            )
          names(soc.s.11) <- gsub("地區$", paste0(subj_name, "-地區"), names(soc.s.11))

          if (h == 1L || h == 3L) {
            my_ppt <- add_slide(my_ppt)
            style_cor <- fpar(ftext(paste0(county_name, grade_name, "各區平均學力"),
                                    fp_text(bold = TRUE, font.family = ppt_font_name, font.size = 40, color = "#333333")))
            my_ppt <- ph_with(my_ppt, value = style_cor, location = ph_location_type(type = "title"))
          }

          id_cor  <- if (h %in% c(1L, 2L)) h + 1L else h - 1L
          f_size  <- calc_table_font_size(nrow(soc.s.11))
          flTable <- .style_ppt_flextable(soc.s.11, two_col_layout, id_cor, c(1.5, 1, 1, 1), f_size, ppt_font_name)
          my_ppt  <- phl_with_flextable(my_ppt, olay = two_col_layout, id_cor, flTable)
        }
      }
    }

    # --------------------------------------------------------------------------
    # 8. CFA 問卷與成績相關（長條圖；修正誤用 g1.text 與 Y 軸標題誤植）
    # --------------------------------------------------------------------------
    if (has_county_cfa) {
      for (i in seq_len(nrow(年級科目種類.CFA.idc))) {
        cfa_grade      <- as.character(年級科目種類.CFA.idc[[i, 1]])
        cfa_subj       <- as.character(年級科目種類.CFA.idc[[i, 2]])
        df.CFA.p.idcys <- df.CFA.p.idc[年級 == cfa_grade & 科目 == cfa_subj] |> setorder(-`Pearson 相關`)
        df.CFA.p.idcys$`向度` <- factor(df.CFA.p.idcys$`向度`, levels = unique(df.CFA.p.idcys$`向度`))

        p11 <- ggplot(data = df.CFA.p.idcys, aes(x = `向度`, y = `Pearson 相關`, label = `Pearson 相關`)) +
          geom_bar(fill = "#b8e6fa", stat = "identity", position = position_dodge(), linewidth = 0.3) +
          geom_text(hjust = 0.5, vjust = 1.6, color = "#000000", position = position_dodge(0.9), size = 5) +
          labs(
            title = paste0(county_name, cfa_grade, "學生個人變項與", cfa_subj, "學力表現之相關"),
            x     = NULL,
            y     = "相\n關\n係\n數"
          ) +
          guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
          theme_minimal() +
          make_report_theme(font_family, axis_text_x_angle = 20)

        my_ppt <- add_slide(my_ppt)
        my_ppt <- ph_with(my_ppt, value = p11, location = ph_location_fullsize())
      }
    }

    out_file <- file.path(cfg$report$output_dir, paste0(county_name, "-", cfg$report$output_tag_county, ".pptx"))
    print(my_ppt, target = out_file)
    exported_files <- c(exported_files, out_file)
  }

  invisible(exported_files)
}

if (!isTRUE(getOption("ntcu.no_autorun", FALSE))) {
  run_county_ppt_reports()
}
