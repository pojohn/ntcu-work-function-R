# ==============================================================================
# 專案共用設定檔 (R/config.R)
# ==============================================================================
# 說明：
#   1. 集中管理各模組的預設輸入／輸出路徑、測驗年度、字型與例外題規則。
#   2. 如需在本機調整路徑而不影響版控，請於同目錄新增 R/config.local.R
#      並定義 override_project_config <- function(cfg) { ...; cfg }。
# ==============================================================================

#' 尋找專案根目錄（支援從專案根目錄或任一子資料夾執行）
find_project_root <- function(start_dir = getwd()) {
  cur <- normalizePath(start_dir, winslash = "/", mustWork = FALSE)
  for (i in seq_len(5)) {
    if (file.exists(file.path(cur, "R", "config.R"))) {
      return(cur)
    }
    parent <- dirname(cur)
    if (identical(parent, cur)) break
    cur <- parent
  }
  normalizePath(start_dir, winslash = "/", mustWork = FALSE)
}

#' 取得專案完整設定
#'
#' @param overrides 選用 list，可覆蓋回傳設定中的頂層欄位
#' @return 具名 list，包含年度、字型與四大模組設定
get_project_config <- function(overrides = NULL) {
  root_dir <- find_project_root()

  cfg <- list(
    project_root = root_dir,
    year_roc     = "109",
    exam_yyyymm  = "202006",
    font_family  = "標楷體",

    # 1. 預試學力報告模組
    pretest = list(
      input_file      = file.path(root_dir, "data", "pretest", "school_input.xlsx"),
      answer_file     = file.path(root_dir, "data", "pretest", "數學答案.xlsx"),
      answer_sheet    = "4A",
      all_pass_sheet  = "4all",
      output_dir      = file.path(root_dir, "output", "pretest"),
      report_suffix   = "109年學力預試報告"
    ),

    # 2. 正試成績計算模組
    scoring = list(
      input_dir   = file.path(root_dir, "data", "scoring", "00科目csv"),
      answer_dir  = file.path(root_dir, "data", "scoring", "答案"),
      output_dir  = file.path(root_dir, "output", "scoring"),
      answer_files = list(
        C = "109計分用答案檔-國文.xlsx",
        E = "109計分用答案檔-英文.xlsx",
        M = "109計分用答案檔-數學.xlsx",
        S = "109計分用答案檔-自然.xlsx"
      ),
      # 109 年度特定科目年級之例外題處理規則（跨年度時僅需調整此處）
      special_rules = list(
        "數4" = list(
          drop_questions = c("第18題"),
          drop_col_index = 39L
        ),
        "數5" = list(
          recode_rules = list(
            "第19題" = list(
              patterns     = c("1", "2", "99"),
              replacements = c("9", "9", "9")
            )
          )
        ),
        "數6" = list(
          drop_questions = c("第25題"),
          drop_col_index = 46L
        ),
        "國8" = list(
          drop_questions = c("第8題"),
          drop_col_index = 29L
        ),
        "英5" = list(
          cross_dimension = list(
            list(question_index = 34L, dimension = "閱讀能力-文化節慶理解")
          )
        )
      )
    ),

    # 3. 正試學力報告模組（Excel / 各縣市 PPT / 全體 PPT）
    report = list(
      input_dir              = file.path(root_dir, "data", "report", "分割檔案"),
      cfa_dir                = file.path(root_dir, "data", "report", "問卷資料"),
      cfa_county_file_index  = 2L,
      cfa_overall_file_index = 1L,
      output_dir             = file.path(root_dir, "output", "report"),
      output_tag_county      = "1020",
      output_tag_overall     = "1021",
      min_cfa_rows           = 5L,
      enable_plots = list(
        family_background   = TRUE,
        stage_performance   = TRUE,
        region_performance  = TRUE,
        high_low_group      = TRUE,
        correlation_tables  = TRUE,
        grade_overview      = TRUE
      )
    ),

    # 4. 學力資料轉因材網模組
    adl = list(
      input_dir       = file.path(root_dir, "data", "adl", "正式區"),
      user_id_file    = file.path(root_dir, "data", "adl", "學生id", "1082學年度學力學生資料.xlsx"),
      ability_file    = file.path(root_dir, "data", "adl", "109答對率分布-1027.xlsx"),
      output_dir      = file.path(root_dir, "output", "adl"),
      person_per_file = 15000L,
      test_mode       = FALSE,
      export_result   = TRUE
    )
  )

  # 若存在本機覆寫設定檔，自動套用
  local_cfg_path <- file.path(root_dir, "R", "config.local.R")
  if (file.exists(local_cfg_path)) {
    local_env <- new.env(parent = baseenv())
    sys.source(local_cfg_path, envir = local_env)
    if (exists("override_project_config", envir = local_env, inherits = FALSE)) {
      cfg <- local_env$override_project_config(cfg)
    }
  }

  # 若呼叫端提供 overrides，進行淺層／巢狀合併
  if (!is.null(overrides) && is.list(overrides)) {
    cfg <- utils::modifyList(cfg, overrides)
  }

  cfg
}
