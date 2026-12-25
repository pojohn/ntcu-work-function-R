# ==============================================================================
# 正試學力報告 - 各縣市 Excel 報告產出主程式
# ==============================================================================
# 說明：
#   - 讀取成績總檔、各科目×年級 CSV 與 CFA 問卷相關檔，依縣市產出 Excel 報告。
#   - 共用 R/config.R、R/utils.R、R/report_helpers.R，支援跨平台字型與無頭繪圖。
#   - 原始舊檔備份於 legacy/正試學力報告/正試學力報告(all-new-excel)-1007.R。
# ==============================================================================

library(tidyverse)
library(openxlsx)
library(readxl)
library(data.table)
library(ggrepel)
library(gridExtra)
library(grid)

.load_report_excel_deps <- function() {
  root <- if (file.exists("R/config.R")) "." else ".."
  source(file.path(root, "R", "config.R"), encoding = "UTF-8")
  source(file.path(root, "R", "utils.R"), encoding = "UTF-8")
  source(file.path(root, "R", "report_helpers.R"), encoding = "UTF-8")
}
.load_report_excel_deps()

#' 依縣市批次產出正試學力 Excel 報告
#'
#' @param cfg 專案設定（預設呼叫 get_project_config()）
#' @return 已輸出之 Excel 檔案路徑向量
run_county_excel_reports <- function(cfg = get_project_config()) {
  old.path <- cfg$report$input_dir
  new.path <- list.files(path = old.path, full.names = TRUE)
  if (length(new.path) == 0L) {
    stop("找不到輸入檔案，請確認 cfg$report$input_dir 路徑：", old.path)
  }

  ensure_dir(cfg$report$output_dir)
  font_family <- setup_cjk_font(cfg$font_family)
  mytheme     <- gridExtra::ttheme_default(base_family = font_family)

  # 讀入總檔（資料夾中第 1 個檔案）
  df.all <- fread(new.path[1], na.strings = "", encoding = "UTF-8")
  df.all[is.na(df.all)] <- 0

  df.all$縣市 <- factor(df.all$縣市, levels = unique(df.all$縣市))
  縣市種類    <- df.all[, .(N = .N), by = .(縣市)] |> setorder(縣市)

  df.all$科目 <- factor(df.all$科目, levels = unique(SUBJECT_LEVELS))
  df.all$年級 <- factor(df.all$年級, levels = unique(GRADE_LEVELS))

  # 新增家庭背景「身份」欄位
  df.all.id <- add_family_identity(df.all)

  # Excel 表頭樣式
  hs1 <- createStyle(
    fontColour     = "#000000",
    fgFill         = "#ffffff",
    halign         = "center",
    valign         = "center",
    textDecoration = "bold",
    border         = "TopBottomLeftRight"
  )

  # 讀入 CFA 問卷相關總檔（若存在）
  new.CFA.path <- list.files(path = cfg$report$cfa_dir, full.names = TRUE)
  cfa_idx      <- cfg$report$cfa_county_file_index
  has_cfa_file <- length(new.CFA.path) >= cfa_idx
  df.CFA.p     <- if (has_cfa_file) {
    load_cfa_data(new.CFA.path[cfa_idx], SUBJECT_LEVELS, GRADE_LEVELS, levels(df.all$縣市))
  } else {
    data.table()
  }

  enable_plots   <- cfg$report$enable_plots
  exported_files <- character(0)

  # 逐縣市產出 Excel 報告
  for (a in seq_len(nrow(縣市種類))) {
    county_name <- as.character(縣市種類[[a, 1]])
    wb <- createWorkbook()
    addWorksheet(wb, sheetName = "家庭背景")
    addWorksheet(wb, sheetName = "各年段表現")
    addWorksheet(wb, sheetName = "各卷人數與成績相關")
    addWorksheet(wb, sheetName = "各卷學力表現")
    addWorksheet(wb, sheetName = "問卷相關係數")

    df.all.idc       <- df.all.id[縣市 == county_name]
    幾年級.idc       <- df.all.idc[, .(N = .N), by = .(年級)]       |> setorder(年級)
    科目種類.idc     <- df.all.idc[, .(N = .N), by = .(科目)]       |> setorder(科目)
    年級科目種類.idc <- df.all.idc[, .(N = .N), by = .(年級, 科目)] |> setorder(年級, 科目)

    has_county_cfa <- nrow(df.CFA.p) > 0L && nrow(df.CFA.p[縣市 == county_name]) > cfg$report$min_cfa_rows
    if (has_county_cfa) {
      df.CFA.p.idc     <- df.CFA.p[縣市 == county_name]
      年級種類.CFA.idc <- df.CFA.p.idc[, .(N = .N), by = .(年級)] |> setorder(年級)
    }

    # --------------------------------------------------------------------------
    # 分頁 1：家庭背景
    # --------------------------------------------------------------------------
    for (b in seq_len(nrow(幾年級.idc))) {
      grade_name  <- as.character(幾年級.idc[[b, 1]])
      df.all.idcy <- df.all.idc[年級 == grade_name]

      df.Identity.1 <- df.all.idcy |>
        group_by(科目, 身份) |>
        summarise(人數 = n(), .groups = "drop") |>
        as.data.table()
      df.Identity.1$科目 <- paste0(df.Identity.1$科目, "-人數")
      df.Identity.1w <- pivot_wider(df.Identity.1, names_from = 科目, values_from = 人數)

      df.Identity.2 <- df.all.idcy |>
        group_by(科目, 身份) |>
        summarise(總平均數 = round_half_up(mean(總平均), 2), .groups = "drop") |>
        as.data.table()
      df.Identity.2$科目 <- paste0(df.Identity.2$科目, "平均數")
      df.Identity.2w <- pivot_wider(df.Identity.2, names_from = 科目, values_from = 總平均數)

      df.Identity.ww <- data.table(df.Identity.1w[, -1], df.Identity.2w)
      names(df.Identity.ww)[ncol(df.Identity.2w)] <- grade_name

      writeData(
        wb, sheet = "家庭背景",
        startCol = max(1L, 6L - ncol(df.Identity.2w)),
        startRow = (24L * b - 22L),
        headerStyle = hs1, borders = "all", x = df.Identity.ww
      )

      if (isTRUE(enable_plots$family_background)) {
        p1 <- ggplot(data = df.Identity.2, aes(x = 身份, y = 總平均數, fill = 科目, label = 總平均數)) +
          geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
          geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = 4) +
          labs(title = paste0(county_name, "不同家庭背景", grade_name, "學生學力表現"), y = "平\n均\n數") +
          guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
          theme_minimal() +
          make_report_theme(font_family, legend_title_size = 22, legend_position = "right")

        insert_gg_plot(wb, sheet = "家庭背景", plot_obj = p1, startCol = 11, startRow = (24L * b - 22L),
                       width = 22, height = 11)
      }
    }

    # --------------------------------------------------------------------------
    # 分頁 2：各年段表現
    # --------------------------------------------------------------------------
    for (c_idx in seq_len(nrow(科目種類.idc))) {
      subj_name   <- as.character(科目種類.idc[[c_idx, 1]])
      df.all.idcs <- df.all.idc[科目 == subj_name]

      df.year.1 <- df.all.idcs |>
        group_by(年級, 地區) |>
        summarise(人數 = n(), .groups = "drop") |>
        as.data.table()
      df.year.1w <- pivot_wider(df.year.1, names_from = 年級, values_from = 人數)
      names(df.year.1w) <- gsub("年級$", "年級-人數", names(df.year.1w))

      df.year.2 <- df.all.idcs |>
        group_by(年級, 地區) |>
        summarise(平均數 = round_half_up(mean(總平均), 2), .groups = "drop") |>
        as.data.table()
      df.year.2w <- pivot_wider(df.year.2, names_from = 年級, values_from = 平均數)
      names(df.year.2w) <- gsub("年級$", "年級平均數", names(df.year.2w))

      df.es.ms <- df.all.idcs |>
        group_by(地區) |>
        summarise(總人數 = n(), .groups = "drop")

      df.year.ww <- data.table(df.es.ms[, -1], df.year.1w[, -1], df.year.2w) |> setorder(總人數)
      df.year.ww <- df.year.ww[, -1]
      names(df.year.ww)[ncol(df.year.2w)] <- paste0(subj_name, "-地區")

      n_reg <- nrow(df.year.ww)
      if (n_reg <= 13L) {
        p2.sc <- 26L * c_idx - 24L; g2.width <- 26; g2.height <- 13
      } else if (n_reg <= 20L) {
        p2.sc <- 32L * c_idx - 30L; g2.width <- 30; g2.height <- 15
      } else if (n_reg <= 30L) {
        p2.sc <- 42L * c_idx - 40L; g2.width <- 32; g2.height <- 15
      } else {
        p2.sc <- 52L * c_idx - 50L; g2.width <- 34; g2.height <- 15
      }

      # 輸出至分頁：各年段表現
      writeData(wb, sheet = "各年段表現", startCol = 1, startRow = p2.sc,
                headerStyle = hs1, borders = "all", x = df.year.ww)

      df.es.ms.order <- df.all.idcs |>
        group_by(地區) |>
        summarise(人數 = n(), .groups = "drop") |>
        as.data.table() |>
        setorder(人數)
      df.es.ms.order[["地區"]] <- vertical_text(df.es.ms.order[["地區"]])
      reg_levels <- unique(df.es.ms.order[["地區"]])

      df.year.2.es <- filter(df.year.2, 年級 %in% ELEMENTARY_GRADES)
      df.year.2.es[["地區"]] <- factor(vertical_text(df.year.2.es[["地區"]]), levels = reg_levels)

      df.year.2.ms <- filter(df.year.2, 年級 %in% JUNIOR_HIGH_GRADES)
      df.year.2.ms[["地區"]] <- factor(vertical_text(df.year.2.ms[["地區"]]), levels = reg_levels)

      if (isTRUE(enable_plots$stage_performance)) {
        thm2 <- make_report_theme(font_family, legend_title_size = 22)

        if (nrow(df.year.2.es) > 0L) {
          p2.es <- ggplot(data = df.year.2.es, aes(x = 地區, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, "國小各區域", subj_name, "學力表現"),
                 x = "區域參與人數由少➜多", y = "平\n均\n數") +
            theme_minimal() + thm2

          insert_gg_plot(wb, sheet = "各年段表現", plot_obj = p2.es, startCol = 18, startRow = p2.sc,
                         width = g2.width, height = g2.height)
        }

        if (nrow(df.year.2.ms) > 1L) {
          ms.p2 <- ggplot(data = df.year.2.ms, aes(x = 地區, y = 平均數, group = 年級, color = 年級, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, "國中各區域", subj_name, "學力表現"),
                 x = "區域參與人數由少➜多", y = "平\n均\n數") +
            theme_minimal() + thm2

          insert_gg_plot(wb, sheet = "各年段表現", plot_obj = ms.p2, startCol = (g2.width + 10L), startRow = p2.sc,
                         width = g2.width, height = g2.height)
        }
      }
    }

    # --------------------------------------------------------------------------
    # 分頁 3：各卷人數與成績相關
    # --------------------------------------------------------------------------
    for (d in seq_len(nrow(年級科目種類.idc))) {
      grade_name     <- as.character(年級科目種類.idc[[d, 1]])
      subj_name      <- as.character(年級科目種類.idc[[d, 2]])
      df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
      if (!file.exists(df.single.path)) next

      df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
      df.single.c <- df.single[縣市 == county_name]
      if (nrow(df.single.c) == 0L) next

      cor.ct3 <- calc_region_correlation(df.single.c, paste0(subj_name, grade_name), transpose_for_ppt = FALSE)
      writeData(wb, sheet = "各卷人數與成績相關", startCol = 1, startRow = (6L * d - 5L),
                headerStyle = hs1, borders = "all", x = cor.ct3)
    }

    # --------------------------------------------------------------------------
    # 分頁 4：各卷學力表現（高低分組）
    # --------------------------------------------------------------------------
    for (e in seq_len(nrow(幾年級.idc))) {
      grade_name     <- as.character(幾年級.idc[[e, 1]])
      df.single.idcy <- df.all.idc[年級 == grade_name]
      科目種類.idcs  <- df.single.idcy[, .(N = .N), by = .(科目)] |> setorder(科目)

      for (f in seq_len(nrow(科目種類.idcs))) {
        subj_name      <- as.character(科目種類.idcs[[f, 1]])
        df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
        if (!file.exists(df.single.path)) next

        df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
        df.single.c <- df.single[縣市 == county_name]
        if (nrow(df.single.c) == 0L) next

        sub.names <- paste0(subj_name, grade_name, "向度名稱")
        hl_res    <- calc_high_low_summary(df.single.c, sub.names, include_diff = TRUE)

        # 輸出至分頁：各卷學力表現
        writeData(wb, sheet = "各卷學力表現", startCol = (10L * f - 9L), startRow = (43L * e - 42L),
                  headerStyle = hs1, borders = "all", x = hl_res$wide)

        if (isTRUE(enable_plots$high_low_group)) {
          nl            <- length(unique(hl_res$long[[sub.names]]))
          g3.text       <- if (nl <= 6L) 4 else 2
          g3.axis.x     <- if (nl <= 6L) 14 else 8

          p3 <- ggplot(data = hl_res$long, aes(x = .data[[sub.names]], y = 平均數, fill = 計算類別, label = 平均數)) +
            geom_bar(colour = "black", stat = "identity", position = position_dodge(), linewidth = 0.3) +
            geom_text(hjust = 0.5, vjust = 1.6, color = "white", position = position_dodge(0.9), size = g3.text) +
            scale_fill_manual(values = c("#2b47d2", "#71ccfe", "#fe0733")) +
            labs(title = paste0(county_name, subj_name, grade_name, "學力表現"), x = "向度名稱", y = "平\n均\n數") +
            guides(color = guide_colorbar(order = 0), fill = guide_legend(order = 1)) +
            theme_minimal() +
            make_report_theme(font_family, axis_text_x_size = g3.axis.x, axis_text_x_angle = 20,
                              legend_title_size = 22, legend_position = "right")

          insert_gg_plot(wb, sheet = "各卷學力表現", plot_obj = p3, startCol = (10L * f - 9L), startRow = (43L * e - 27L),
                         width = 22, height = 11)
        }
      }
    }

    # --------------------------------------------------------------------------
    # 分頁 5：問卷相關係數
    # --------------------------------------------------------------------------
    if (has_county_cfa) {
      for (i in seq_len(nrow(年級種類.CFA.idc))) {
        cfa_grade      <- as.character(年級種類.CFA.idc[[i, 1]])
        df.CFA.p.idcys <- df.CFA.p.idc[年級 == cfa_grade] |> setorder(-`Pearson 相關`)
        df.CFA.p.idcys$`向度` <- factor(df.CFA.p.idcys$`向度`, levels = unique(df.CFA.p.idcys$`向度`))
        df.CFA.p.idcys <- df.CFA.p.idcys[, 1:min(6L, ncol(df.CFA.p.idcys)), with = FALSE]

        df.CFA.p.idcys.L <- df.CFA.p.idcys |>
          group_by(科目, `向度`) |>
          summarise(across(where(is.numeric), ~ round_half_up(mean(.x), 2)), .groups = "drop") |>
          as.data.table()

        df.CFA.p.idcys.W <- pivot_wider(df.CFA.p.idcys.L, names_from = 科目, values_from = `Pearson 相關`)
        names(df.CFA.p.idcys.W)[1] <- paste0(cfa_grade, "相關係數")

        writeData(wb, sheet = "問卷相關係數", startCol = 2, startRow = (i * 15L - 13L),
                  headerStyle = hs1, borders = "all", x = df.CFA.p.idcys.W)
      }
    }

    # --------------------------------------------------------------------------
    # 分頁 6+：N年級整體學力表現
    # --------------------------------------------------------------------------
    for (g in seq_len(nrow(幾年級.idc))) {
      grade_name    <- as.character(幾年級.idc[[g, 1]])
      df.all.idcy   <- df.all.idc[年級 == grade_name]
      科目種類.idcs <- df.all.idcy[, .(N = .N), by = .(科目)] |> setorder(科目)
      n.page        <- paste0(grade_name, "整體學力表現")
      addWorksheet(wb, sheetName = n.page)

      df.all.person.l <- df.all.idcy |>
        group_by(科目, 地區) |>
        summarise(人數 = n(), .groups = "drop") |>
        as.data.table() |>
        setorder(人數)
      names(df.all.person.l) <- c("科目-人數", "地區", "人數")
      df.all.person.w <- pivot_wider(df.all.person.l, names_from = 地區, values_from = 人數)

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

      g4.02 <- g4.01[, .(地區, 科目 = paste0(科目, "平均數"), 平均數)]
      g4.03 <- pivot_wider(g4.02, names_from = 科目, values_from = 平均數)

      n_reg_g <- nrow(g4.03)
      if (n_reg_g <= 13L) {
        p0.sc <- 20L; g4.width <- 26; g4.height <- 13
      } else if (n_reg_g <= 20L) {
        p0.sc <- 28L; g4.width <- 40; g4.height <- 15
      } else if (n_reg_g <= 30L) {
        p0.sc <- 36L; g4.width <- 55; g4.height <- 17
      } else {
        p0.sc <- 45L; g4.width <- 65; g4.height <- 19
      }

      writeData(wb, sheet = n.page, startCol = 1,  startRow = p0.sc, headerStyle = hs1, borders = "all", x = g4.03)
      writeData(wb, sheet = n.page, startCol = 24, startRow = 3,     headerStyle = hs1, borders = "all", x = df.all.person.w)

      if (isTRUE(enable_plots$grade_overview)) {
        g4.01[["地區"]] <- vertical_text(g4.01[["地區"]])
        g4.01[["地區"]] <- factor(g4.01[["地區"]], levels = unique(g4.01[["地區"]]))

        p4 <- ggplot(g4.01, aes(x = 地區, y = 平均數, group = 科目, color = 科目, label = 平均數)) +
          geom_line(linewidth = 1) +
          geom_point(size = 1) +
          labs(title = paste0(county_name, grade_name, "各區域整體學力表現"),
               x = "區域參與人數由少➜多", y = "平\n均\n數") +
          theme_minimal() +
          make_report_theme(font_family, legend_title_size = 22)

        tbl4 <- gridExtra::tableGrob(df.all.person.w, rows = NULL, theme = mytheme)
        g4_comb <- gridExtra::arrangeGrob(p4, tbl4, nrow = 2, as.table = TRUE, heights = c(10, 5))
        insert_gg_plot(wb, sheet = n.page, plot_obj = g4_comb, startRow = p0.sc, startCol = 7,
                       width = g4.width, height = g4.height)
      }

      for (h in seq_len(nrow(科目種類.idcs))) {
        subj_name      <- as.character(科目種類.idcs[[h, 1]])
        df.single.path <- file.path(old.path, paste0(subj_name, grade_name, ".csv"))
        if (!file.exists(df.single.path)) next

        df.single   <- fread(df.single.path, na.strings = "", encoding = "UTF-8")
        df.single.c <- df.single[縣市 == county_name]
        if (nrow(df.single.c) == 0L) next

        # 單科各區人數、平均、標準差
        soc.s.11 <- df.single.c |>
          group_by(地區) |>
          summarise(
            人數   = n(),
            平均數 = round_half_up(mean(總平均), 2),
            標準差 = round_half_up(sd(總平均), 2),
            .groups = "drop"
          ) |>
          as.data.table() |>
          setorder(人數)
        names(soc.s.11) <- gsub("地區$", paste0(subj_name, "-地區"), names(soc.s.11))
        writeData(wb, sheet = n.page, startCol = (h * 5L - 4L), startRow = 1,
                  headerStyle = hs1, borders = "all", x = soc.s.11)

        # 單科各向度分區（總答對率排序 & 人數排序）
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

        soc.t.order  <- copy(soc.s.21) |> setorder(總平均)
        soc.t.order$地區 <- factor(soc.t.order$地區, levels = unique(soc.t.order$地區))
        soc.t2.order <- soc.t.order[, c(-1, -3:-4)]

        soc.p.order  <- copy(soc.s.21) |> setorder(人數)
        soc.p.order$地區 <- factor(soc.p.order$地區, levels = unique(soc.p.order$地區))
        soc.p2.order <- soc.p.order[, c(-1, -3:-4)]

        soc.t3.order <- soc.t.order[, 1:3] |> pivot_wider(names_from = 地區, values_from = 人數)
        soc.p3.order <- soc.p.order[, 1:3] |> pivot_wider(names_from = 地區, values_from = 人數)
        names(soc.t3.order) <- gsub("縣市$", paste0(subj_name, "-縣市人數"), names(soc.t3.order))
        names(soc.p3.order) <- gsub("縣市$", paste0(subj_name, "-縣市人數"), names(soc.p3.order))

        soc.t.22 <- pivot_longer(soc.t2.order, cols = -地區, names_to = "向度", values_to = "平均數")
        soc.p.22 <- pivot_longer(soc.p2.order, cols = -地區, names_to = "向度", values_to = "平均數")

        names(soc.t2.order) <- gsub("地區$", paste0(subj_name, "-地區"), names(soc.t2.order))
        names(soc.p2.order) <- gsub("地區$", paste0(subj_name, "-地區"), names(soc.p2.order))

        if (n_reg_g <= 13L) {
          p4.sc <- h * 60L - 10L; p5.sc <- h * 60L + 20L; g4.width <- 26; g4.height <- 13
        } else if (n_reg_g <= 20L) {
          p4.sc <- h * 80L - 10L; p5.sc <- h * 80L + 30L; g4.width <- 40; g4.height <- 15
        } else if (n_reg_g <= 30L) {
          p4.sc <- h * 90L - 10L; p5.sc <- h * 90L + 35L; g4.width <- 55; g4.height <- 17
        } else {
          p4.sc <- h * 120L - 20L; p5.sc <- h * 120L + 40L; g4.width <- 65; g4.height <- 19
        }

        writeData(wb, sheet = n.page, startCol = 1, startRow = p4.sc, headerStyle = hs1, borders = "all", x = soc.t2.order)
        writeData(wb, sheet = n.page, startCol = 1, startRow = p5.sc, headerStyle = hs1, borders = "all", x = soc.p2.order)

        if (isTRUE(enable_plots$grade_overview)) {
          n.max          <- max(nchar(as.character(unique(soc.t.22[["向度"]]))), na.rm = TRUE)
          nl             <- length(unique(soc.t.22[["向度"]]))
          leg_title_size <- if (n.max < 6L) 18 else 14
          leg_text_size  <- if (n.max < 6L) 12 else 9
          gnrow          <- if (nl <= 6L && n.max <= 5L) 1L else if (nl <= 10L && n.max <= 6L) 2L else 3L
          thm4_sub       <- make_report_theme(font_family, legend_title_size = leg_title_size, legend_text_size = leg_text_size)

          soc.t.22[["地區"]] <- vertical_text(soc.t.22[["地區"]])
          soc.t.22[["地區"]] <- factor(soc.t.22[["地區"]], levels = unique(soc.t.22[["地區"]]))
          p5 <- ggplot(soc.t.22, aes(x = 地區, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, grade_name, subj_name, "各區域學力表現"),
                 x = paste0(subj_name, "區域平均答對率由低➜高"), y = "平\n均\n數") +
            guides(col = guide_legend(nrow = gnrow)) +
            theme_minimal() + thm4_sub

          tbl5 <- gridExtra::tableGrob(soc.t3.order, rows = NULL, theme = mytheme)
          g5_comb <- gridExtra::arrangeGrob(p5, tbl5, nrow = 2, as.table = TRUE, heights = c(10, 2))
          insert_gg_plot(wb, sheet = n.page, plot_obj = g5_comb, startRow = p4.sc, startCol = 18,
                         width = g4.width, height = g4.height)

          soc.p.22[["地區"]] <- vertical_text(soc.p.22[["地區"]])
          soc.p.22[["地區"]] <- factor(soc.p.22[["地區"]], levels = unique(soc.p.22[["地區"]]))
          p6 <- ggplot(soc.p.22, aes(x = 地區, y = 平均數, group = 向度, color = 向度, label = 平均數)) +
            geom_line(linewidth = 1) +
            geom_point(size = 1) +
            labs(title = paste0(county_name, grade_name, subj_name, "各區域學力表現"),
                 x = "區域參與人數由少➜多", y = "平\n均\n數") +
            guides(col = guide_legend(nrow = gnrow)) +
            theme_minimal() + thm4_sub

          tbl6    <- gridExtra::tableGrob(soc.p3.order, rows = NULL, theme = mytheme)
          g6_comb <- gridExtra::arrangeGrob(p6, tbl6, nrow = 2, as.table = TRUE, heights = c(10, 2))
          insert_gg_plot(wb, sheet = n.page, plot_obj = g6_comb, startRow = p5.sc, startCol = 18,
                         width = g4.width, height = g4.height)
        }
      }
    }

    setColWidths(wb, sheet = "家庭背景",           cols = 1:10, widths = "auto")
    setColWidths(wb, sheet = "各年段表現",         cols = 1:18, widths = "auto")
    setColWidths(wb, sheet = "各卷人數與成績相關", cols = 1,    widths = 30)
    setColWidths(wb, sheet = "各卷學力表現",       cols = 1:35, widths = "auto")
    setColWidths(wb, sheet = "問卷相關係數",       cols = 1:10, widths = "auto")

    out_file <- file.path(cfg$report$output_dir, paste0(county_name, "-", cfg$report$output_tag_county, ".xlsx"))
    saveWorkbook(wb, out_file, overwrite = TRUE)
    exported_files <- c(exported_files, out_file)
  }

  invisible(exported_files)
}

if (!isTRUE(getOption("ntcu.no_autorun", FALSE))) {
  run_county_excel_reports()
}
