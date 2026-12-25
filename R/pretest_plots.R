# ==============================================================================
# 預試學力報告共用繪圖函式 (R/pretest_plots.R)
# ==============================================================================
# 說明：
#   由「RtoEXCEL程式(第一版0616).R」與「RtoEXCEL程式(第二版0616).R」共用，
#   統一繪製 4 類長條圖並嵌入 Excel 工作表。
#
# 已修復原版問題：
#   1. 圖 2 迴圈原誤寫為 for (i in 1:cn)，已修正為 for (i in seq_len(subscale))，
#      避免班級數與向度數不同時發生越界報錯或漏畫向度圖。
#   2. 修正 g2.width / g2.height / g3.nrow 條件式內誤寫覆蓋 g1.* 之問題。
#   3. 以 aes(.data[[...]]) 與 pivot_longer() 取代棄用的 aes_string() 與 gather()。
#   4. 改用跨平台字型 setup_cjk_font() 取代 Windows 專屬 windowsFonts()。
# ==============================================================================

#' 繪製預試學力報告 4 類長條圖並插入 openxlsx Workbook
#'
#' @param wb openxlsx Workbook 物件
#' @param soc1 各班平均表（第 1 欄為 班級，後續欄位為 總平均 與各向度）
#' @param soc3 各班 + 校平均 + 全體通過率合併表（欄位與 soc1 相同）
#' @param soc_s 個人成績表（前 3 欄為 學校、班級、姓名，後續欄位為 總平均 與各向度）
#' @param school_name 學校名稱（用於圖表標題）
#' @param font_family 字型家族（來自 setup_cjk_font()）
insert_pretest_plots <- function(wb, soc1, soc3, soc_s, school_name, font_family = "sans") {
  cn       <- nrow(soc1)
  subscale <- ncol(soc3) - 1L
  dim_cols <- colnames(soc3)[-1]
  nl       <- max(nchar(dim_cols), na.rm = TRUE)

  # 排除班級列，僅保留校平均與全體通過率作為水平參考線
  soc_sall1 <- soc3[-seq_len(cn), , drop = FALSE]
  soc_sall2 <- dplyr::rename(soc_sall1, 群體 = 班級)

  soc_sall3 <- tidyr::pivot_longer(soc_sall2, cols = -群體, names_to = "向度", values_to = "平均")
  socs_1    <- tidyr::pivot_longer(soc1, cols = -班級, names_to = "向度", values_to = "平均")
  socs_1$平均 <- round(socs_1$平均, digits = 2)

  # 固定向度順序
  socs_1$向度    <- factor(as.character(socs_1$向度), levels = dim_cols)
  soc_sall3$向度 <- factor(as.character(soc_sall3$向度), levels = dim_cols)

  pretest_theme <- function(axis_x_size, axis_x_angle, axis_y_size, plot_title_size,
                            axis_title_size, legend_title_size, legend_text_size,
                            strip_x_size = NULL) {
    th <- ggplot2::theme(
      axis.text.x  = ggplot2::element_text(angle = axis_x_angle, vjust = 0.5, size = axis_x_size, family = font_family),
      axis.text.y  = ggplot2::element_text(angle = 0, vjust = 0.5, size = axis_y_size, family = font_family),
      plot.title   = ggplot2::element_text(hjust = 0.5, size = plot_title_size, family = font_family),
      axis.title.x = ggplot2::element_text(hjust = 0.5, color = "black", face = "bold", size = axis_title_size, family = font_family),
      axis.title.y = ggplot2::element_text(hjust = 0.5, color = "black", angle = 0, vjust = 0.5, face = "bold", size = axis_title_size, family = font_family),
      legend.title = ggplot2::element_text(colour = "black", size = legend_title_size, face = "bold", family = font_family),
      legend.text  = ggplot2::element_text(size = legend_text_size, family = font_family)
    )
    if (!is.null(strip_x_size)) {
      th <- th + ggplot2::theme(strip.text.x = ggplot2::element_text(size = strip_x_size, family = font_family))
    }
    th
  }

  # ----------------------------------------------------------------------------
  # 1. 該校各班各向度答對率（Facet 長條圖）
  # ----------------------------------------------------------------------------
  g1_text         <- if (cn <= 3 && subscale <= 10) 8 else if (cn <= 5 && subscale <= 14) 5 else if (cn <= 10 && subscale <= 14) 3 else 2
  g1_strip_text_x <- if (subscale <= 5) 30 else if (nl <= 5) 26 else 13
  g1_axis_text_x  <- if (cn <= 5) 20 else if (cn <= 10) 10 else 6
  g1_width        <- if (cn >= 10) 48 else 40
  g1_height       <- if (cn >= 10) 24 else 20
  g1_nrow         <- if (subscale >= 6) 2 else 1

  p1 <- ggplot2::ggplot(data = socs_1, ggplot2::aes(x = 班級, y = 平均, fill = 班級)) +
    ggplot2::geom_bar(colour = "black", stat = "identity", position = ggplot2::position_dodge(), linewidth = 0.3) +
    ggplot2::geom_text(data = socs_1, ggplot2::aes(label = 平均), vjust = 1.6, color = "white",
                       position = ggplot2::position_dodge(0.9), size = g1_text) +
    ggplot2::geom_hline(data = soc_sall3, ggplot2::aes(linetype = 群體, yintercept = 平均), linewidth = 1) +
    ggplot2::facet_wrap(~向度, nrow = g1_nrow) +
    ggplot2::guides(color = ggplot2::guide_colorbar(order = 0), fill = ggplot2::guide_legend(order = 1)) +
    ggplot2::labs(title = paste(school_name, "各向度答對率", sep = " "), y = "答\n對\n率") +
    pretest_theme(g1_axis_text_x, 20, 30, 40, 26, 36, 26, strip_x_size = g1_strip_text_x)

  insert_gg_plot(wb, sheet = 2, plot_obj = p1, startRow = (cn + 8), startCol = 2,
                 width = g1_width, height = g1_height)

  # ----------------------------------------------------------------------------
  # 2. 各向度分班成績（校）（修正：依向度數 subscale 迴圈而非班級數 cn）
  # ----------------------------------------------------------------------------
  g2_text        <- if (cn <= 4) 12 else if (cn <= 10) 8 else 4
  g2_axis_text_x <- if (cn <= 5) 26 else 16
  g2_width       <- if (cn + subscale >= 20) 26 else 22
  g2_height      <- if (cn + subscale >= 20) 26 else 22

  for (i in seq_len(subscale)) {
    dim_name <- dim_cols[i]
    soc_sub  <- soc1[, c("班級", dim_name), drop = FALSE]
    soc_sub[[dim_name]] <- round(soc_sub[[dim_name]], digits = 2)

    p2 <- ggplot2::ggplot(data = soc_sub, ggplot2::aes(x = 班級, y = .data[[dim_name]], fill = 班級)) +
      ggplot2::geom_bar(colour = "black", stat = "identity", position = ggplot2::position_dodge(), linewidth = 0.3) +
      ggplot2::geom_hline(data = soc_sall2, ggplot2::aes(linetype = 群體, yintercept = .data[[dim_name]]), linewidth = 1) +
      ggplot2::geom_text(data = soc_sub, ggplot2::aes(label = .data[[dim_name]]), vjust = 1.6, color = "white",
                         position = ggplot2::position_dodge(0.9), size = g2_text) +
      ggplot2::guides(color = ggplot2::guide_colorbar(order = 0), fill = ggplot2::guide_legend(order = 1)) +
      ggplot2::labs(title = paste(school_name, dim_name, sep = " "), y = "答\n對\n率") +
      pretest_theme(g2_axis_text_x, 20, 20, 22, 26, 36, 26)

    insert_gg_plot(wb, sheet = 2, plot_obj = p2, startRow = (cn + 50 + 44 * (i - 1)), startCol = 2,
                   width = g2_width, height = g2_height)
  }

  # ----------------------------------------------------------------------------
  # 3. 各班各向度成績（插入各班級分頁）
  # ----------------------------------------------------------------------------
  g3_text         <- if (nl <= 5 && subscale <= 5) 14 else 10
  g3_strip_text_x <- if (nl <= 7) 28 else 12
  g3_nrow         <- if (subscale >= 10) 2 else 1

  for (i in seq_len(cn)) {
    classroom <- as.character(soc1$班級[i])
    soc_classroom <- tidyr::pivot_longer(soc1[i, , drop = FALSE], cols = -班級, names_to = "向度", values_to = "平均")
    soc_classroom$平均 <- round(soc_classroom$平均, digits = 2)
    soc_classroom$向度 <- factor(as.character(soc_classroom$向度), levels = dim_cols)

    classroom_n <- sum(as.character(soc_s$班級) == classroom, na.rm = TRUE)

    p3 <- ggplot2::ggplot(data = soc_classroom, ggplot2::aes(x = 班級, y = 平均, fill = 班級)) +
      ggplot2::geom_bar(colour = "black", stat = "identity", position = ggplot2::position_dodge(), linewidth = 0.3) +
      ggplot2::geom_text(data = soc_classroom, ggplot2::aes(label = 平均), vjust = 1.5, color = "white",
                         position = ggplot2::position_dodge(0.9), size = g3_text) +
      ggplot2::geom_hline(data = soc_sall3, ggplot2::aes(linetype = 群體, yintercept = 平均), linewidth = 1) +
      ggplot2::facet_wrap(~向度, nrow = g3_nrow) +
      ggplot2::guides(color = ggplot2::guide_colorbar(order = 0), fill = ggplot2::guide_legend(order = 1)) +
      ggplot2::labs(title = paste(school_name, classroom, "各向度答對率", sep = " "), y = "答\n對\n率") +
      pretest_theme(34, 0, 20, 30, 28, 36, 26, strip_x_size = g3_strip_text_x)

    insert_gg_plot(wb, sheet = (i + 2), plot_obj = p3, startRow = (classroom_n + 5), startCol = 2,
                   width = 40, height = 20)
  }

  # ----------------------------------------------------------------------------
  # 4. 個人成績（各班各向度）
  # ----------------------------------------------------------------------------
  for (i in seq_len(cn)) {
    classroom   <- as.character(soc1$班級[i])
    stud_class  <- dplyr::filter(soc_s, as.character(班級) == classroom)
    classroom_n <- nrow(stud_class)

    for (j in seq_len(subscale)) {
      dim_name <- dim_cols[j]
      stud_plot <- stud_class
      stud_plot[[dim_name]] <- round(stud_plot[[dim_name]], digits = 2)

      p4 <- ggplot2::ggplot(data = stud_plot, ggplot2::aes(x = 姓名, y = .data[[dim_name]])) +
        ggplot2::geom_bar(fill = "royalblue", stat = "identity", position = ggplot2::position_dodge(), linewidth = 0.3) +
        ggplot2::geom_text(data = stud_plot, ggplot2::aes(label = .data[[dim_name]]), vjust = 1.6, color = "white",
                           position = ggplot2::position_dodge(0.9), size = 5) +
        ggplot2::geom_hline(data = soc_sall2, ggplot2::aes(linetype = 群體, yintercept = .data[[dim_name]]), linewidth = 1) +
        ggplot2::guides(color = ggplot2::guide_colorbar(order = 0), fill = ggplot2::guide_legend(order = 1)) +
        ggplot2::labs(title = paste(school_name, classroom, dim_name, sep = " "), y = "答\n對\n率") +
        pretest_theme(13, 20, 30, 36, 30, 36, 26)

      insert_gg_plot(wb, sheet = (i + 2), plot_obj = p4, startRow = (classroom_n + 5 + 42 * j), startCol = 2,
                     width = 40, height = 20)
    }
  }

  invisible(wb)
}
