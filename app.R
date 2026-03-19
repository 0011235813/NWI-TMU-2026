# NWI TMU & QA Documentation App
# Required: install.packages(c("shiny", "officer", "htmltools"))
# Optional PDF: install.packages("pagedown")  +  Chrome/Chromium must be installed

library(shiny)
library(officer)
library(htmltools)

# ── Helper ────────────────────────────────────────────────────────────────────
vv <- function(x, fallback = "[Not provided]") {
  if (is.null(x) || trimws(x) == "") fallback else trimws(x)
}

# ── Build DOCX ────────────────────────────────────────────────────────────────
# Matches the HTML preview as closely as Word XML allows:
#   - Thick dark-green border under letterhead (paragraph bottom border)
#   - Thin grey border under each section heading (paragraph bottom border)
#   - Thin grey border above footer line (paragraph top border)
#   - Indented, spaced QA bullet items
#   - Consistent spacing via space_before / space_after on fp_par
#
# fp_text_lite() = correct API for officer >= 0.5
# fp_par() padding.* and border.* args ARE supported in officer >= 0.6 via
# the underlying XML; we use them here since they were confirmed working once
# fp_text_lite replaced fp_text.
build_docx <- function(project_name, tmu, qa_methods_vec, data_sources, pa, notes) {

  dt <- format(Sys.Date(), "%B %d, %Y")

  qa_display <- if (length(qa_methods_vec) == 0) {
    "[No QA methods selected]"
  } else {
    paste(qa_methods_vec, collapse = "; ")
  }

  para_tmu <- paste0(
    "The Target Mapping Unit (TMU) for the ", project_name, " project is ", tmu, ". ",
    "Wetland polygons smaller than this size may exist but are not consistently mapped. ",
    "This TMU is consistent with the 2025 FGDC Wetlands Mapping Standard and defines the ",
    "minimum size of features reliably represented in this dataset."
  )

  para_qa <- paste0(
    "Quality assurance procedures for the ", project_name, " project were conducted using ",
    qa_display, ". Edits were applied to correct classification errors and refine wetland ",
    "boundaries using ", data_sources, ". Based on these QA procedures, the project mapping ",
    "meets the Producer\u2019s Accuracy (PA) requirement of ", pa, "% as specified in the ",
    "2025 FGDC Wetlands Mapping Standard."
  )

  # ── Text styles ────────────────────────────────────────────────────────────
  ft_title  <- fp_text_lite(bold = TRUE,  font.size = 18, color = "#1c3a2f", font.family = "Arial")
  ft_sub    <- fp_text_lite(bold = FALSE, font.size = 11, color = "#7a8f84", italic = TRUE, font.family = "Arial")
  ft_meta   <- fp_text_lite(bold = FALSE, font.size =  9, color = "#8a9e94", font.family = "Arial")
  ft_sec    <- fp_text_lite(bold = TRUE,  font.size = 11, color = "#1c3a2f", font.family = "Arial")
  ft_lbl    <- fp_text_lite(bold = TRUE,  font.size = 10, color = "#4a6356", font.family = "Arial")
  ft_val    <- fp_text_lite(bold = FALSE, font.size = 10, color = "#1a1a1a", font.family = "Arial")
  ft_body   <- fp_text_lite(bold = FALSE, font.size = 10, color = "#2a2a2a", font.family = "Arial")
  ft_pa     <- fp_text_lite(bold = TRUE,  font.size = 10, color = "#1c6b41", font.family = "Arial")
  ft_footer <- fp_text_lite(bold = FALSE, font.size =  9, color = "#8a9e94", font.family = "Arial")

  # ── Border definitions ─────────────────────────────────────────────────────
  bdr_green  <- fp_border(color = "#1c3a2f", width = 2)   # thick green — letterhead
  bdr_grey   <- fp_border(color = "#cccccc", width = 1)   # thin grey  — section headings & footer

  # ── Paragraph styles ───────────────────────────────────────────────────────
  # officer fp_par() spacing uses padding.top / padding.bottom (in points)
  # and border.top / border.bottom for rule lines.

  # Letterhead title: thick green rule below
  pp_lh <- fp_par(
    text.align     = "left",
    line_spacing   = 1.15,
    padding.bottom = 6,
    border.bottom  = bdr_green
  )
  # Meta line (date / standard)
  pp_meta <- fp_par(
    text.align    = "left",
    line_spacing  = 1,
    padding.top   = 6,
    padding.bottom = 14
  )
  # Document title (project name)
  pp_doctitle <- fp_par(
    text.align     = "left",
    line_spacing   = 1.15,
    padding.bottom = 2
  )
  # Document subtitle
  pp_sub <- fp_par(
    text.align     = "left",
    line_spacing   = 1,
    padding.bottom = 18
  )
  # Section heading: thin grey rule below
  pp_sec <- fp_par(
    text.align     = "left",
    line_spacing   = 1,
    padding.top    = 14,
    padding.bottom = 8,
    border.bottom  = bdr_grey
  )
  # Field label+value rows
  pp_field <- fp_par(
    text.align     = "left",
    line_spacing   = 1.15,
    padding.bottom = 4
  )
  # Body paragraphs (justified)
  pp_body <- fp_par(
    text.align    = "justify",
    line_spacing  = 1.3,
    padding.top   = 8,
    padding.bottom = 6
  )
  # QA method label line
  pp_qa_lbl <- fp_par(
    text.align    = "left",
    line_spacing  = 1,
    padding.top   = 6,
    padding.bottom = 2
  )
  # Bullet items: indented
  pp_bullet <- fp_par(
    text.align     = "left",
    line_spacing   = 1.1,
    padding.bottom = 3,
    padding.left   = 360
  )
  # Footer: centered, thin grey rule above
  pp_footer <- fp_par(
    text.align  = "center",
    line_spacing = 1,
    padding.top  = 14,
    border.top   = bdr_grey
  )

  # ── Assemble document ──────────────────────────────────────────────────────
  doc <- read_docx()
  doc <- body_set_default_section(doc,
    prop_section(
      page_size    = page_size(width = 8.5, height = 11, orient = "portrait"),
      page_margins = page_mar(top = 1, bottom = 1, left = 1, right = 1, gutter = 0)
    )
  )

  # Letterhead
  doc <- body_add_fpar(doc, fpar(ftext("NWI Program  |  U.S. Fish & Wildlife Service", ft_title), fp_p = pp_lh))
  doc <- body_add_fpar(doc, fpar(ftext(paste0("Date: ", dt, "  |  Standard: 2025 FGDC"), ft_meta),  fp_p = pp_meta))

  # Document title block
  doc <- body_add_fpar(doc, fpar(ftext(project_name, ft_title),                              fp_p = pp_doctitle))
  doc <- body_add_fpar(doc, fpar(ftext("TMU & Quality Assurance Documentation", ft_sub),     fp_p = pp_sub))

  # ── Section 1: TMU ────────────────────────────────────────────────────────
  doc <- body_add_fpar(doc, fpar(ftext("TARGET MAPPING UNIT (TMU)", ft_sec),                 fp_p = pp_sec))
  doc <- body_add_fpar(doc, fpar(ftext("Project Name:  ", ft_lbl), ftext(project_name, ft_val), fp_p = pp_field))
  doc <- body_add_fpar(doc, fpar(ftext("TMU:  ",          ft_lbl), ftext(tmu,          ft_val), fp_p = pp_field))
  doc <- body_add_fpar(doc, fpar(ftext(para_tmu, ft_body),                                   fp_p = pp_body))

  # ── Section 2: QA ─────────────────────────────────────────────────────────
  doc <- body_add_fpar(doc, fpar(ftext("PRODUCER'S ACCURACY & QUALITY ASSURANCE", ft_sec),   fp_p = pp_sec))
  doc <- body_add_fpar(doc, fpar(ftext("PA Achieved:  ",  ft_lbl), ftext(paste0(pa, "%"), ft_pa),   fp_p = pp_field))
  doc <- body_add_fpar(doc, fpar(ftext("Data Sources:  ", ft_lbl), ftext(data_sources,   ft_val),   fp_p = pp_field))

  if (length(qa_methods_vec) > 0) {
    doc <- body_add_fpar(doc, fpar(ftext("QA Methods Applied:", ft_lbl), fp_p = pp_qa_lbl))
    for (m in qa_methods_vec) {
      doc <- body_add_fpar(doc, fpar(ftext(paste0("\u2713  ", m), ft_body), fp_p = pp_bullet))
    }
  }

  doc <- body_add_fpar(doc, fpar(ftext(para_qa, ft_body), fp_p = pp_body))

  # ── Optional notes ─────────────────────────────────────────────────────────
  if (!is.null(notes) && trimws(notes) != "") {
    doc <- body_add_fpar(doc, fpar(ftext("ADDITIONAL NOTES", ft_sec),       fp_p = pp_sec))
    doc <- body_add_fpar(doc, fpar(ftext(trimws(notes), ft_body),            fp_p = pp_body))
  }

  # Footer
  doc <- body_add_fpar(doc, fpar(
    ftext("FGDC Wetlands Mapping Standard \u2014 2025  |  NWI Compliant", ft_footer),
    fp_p = pp_footer
  ))

  doc
}

# ── Build HTML (used by PDF download and Print Preview) ───────────────────────
build_html <- function(project_name, tmu, qa_methods_vec, data_sources, pa, notes) {

  dt <- format(Sys.Date(), "%B %d, %Y")

  qa_display <- if (length(qa_methods_vec) == 0) {
    "[No QA methods selected]"
  } else {
    paste(qa_methods_vec, collapse = "; ")
  }

  bullets <- if (length(qa_methods_vec) > 0) {
    paste0("<li>", htmlEscape(qa_methods_vec), "</li>", collapse = "\n")
  } else {
    "<li>[No QA methods selected]</li>"
  }

  notes_block <- if (!is.null(notes) && trimws(notes) != "") {
    paste0("<h2>Additional Notes</h2><p>", htmlEscape(trimws(notes)), "</p>")
  } else {
    ""
  }

  paste0(
    '<!DOCTYPE html>\n<html>\n<head>\n<meta charset="UTF-8">\n<style>\n',
    '  @media print { .no-print { display:none !important; } body { margin:0; } }\n',
    '  body { font-family:Arial,sans-serif; margin:60px 72px; color:#2a2a2a; font-size:11pt; background:#fff; }\n',
    '  .lh  { border-bottom:2.5px solid #1c3a2f; padding-bottom:12px; margin-bottom:20px; display:flex; justify-content:space-between; align-items:flex-end; }\n',
    '  .ln  { font-size:18pt; font-weight:700; color:#1c3a2f; }\n',
    '  .ls  { font-size:8pt; letter-spacing:2px; text-transform:uppercase; color:#7eb89a; margin-top:2px; }\n',
    '  .mt  { font-size:9pt; color:#8a9e94; text-align:right; line-height:2; }\n',
    '  h1   { font-size:17pt; color:#1a1a1a; margin-bottom:2px; margin-top:20px; }\n',
    '  .st  { font-size:10pt; color:#7a8f84; font-style:italic; margin-bottom:24px; }\n',
    '  h2   { font-size:9pt; font-weight:700; letter-spacing:2px; text-transform:uppercase; color:#1c3a2f; border-bottom:1px solid #ccc; padding-bottom:5px; margin-top:24px; margin-bottom:12px; }\n',
    '  .f   { display:flex; gap:12px; margin-bottom:6px; font-size:10pt; }\n',
    '  .f b { min-width:140px; color:#4a6356; }\n',
    '  .pv  { color:#1c6b41; font-weight:700; }\n',
    '  p    { line-height:1.75; text-align:justify; margin-top:12px; }\n',
    '  ul   { margin:8px 0 8px 18px; }\n',
    '  li   { margin-bottom:4px; font-size:10pt; }\n',
    '  .ft  { margin-top:40px; border-top:1px solid #ccc; padding-top:12px; font-size:9pt; color:#9aafa4; text-align:center; }\n',
    '  .pb  { position:fixed; top:18px; right:20px; background:#1c3a2f; color:#fff; border:none; padding:9px 18px; border-radius:4px; font-size:11px; font-weight:700; letter-spacing:1px; cursor:pointer; }\n',
    '  .pb:hover { background:#2e5a44; }\n',
    '</style>\n</head>\n<body>\n',
    '<button class="pb no-print" onclick="window.print()">Print / Save PDF</button>\n',
    '<div class="lh">',
      '<div><div class="ln">NWI Program</div><div class="ls">U.S. Fish &amp; Wildlife Service</div></div>',
      '<div class="mt">Date: ', htmlEscape(dt), '<br>Standard: 2025 FGDC</div>',
    '</div>\n',
    '<h1>', htmlEscape(project_name), '</h1>\n',
    '<div class="st">TMU &amp; Quality Assurance Documentation</div>\n',
    '<h2>Target Mapping Unit (TMU)</h2>\n',
    '<div class="f"><b>Project Name:</b><span>', htmlEscape(project_name), '</span></div>\n',
    '<div class="f"><b>TMU:</b><span>', htmlEscape(tmu), '</span></div>\n',
    '<p>The Target Mapping Unit (TMU) for the <b>', htmlEscape(project_name), '</b> project is\n',
    '<b>', htmlEscape(tmu), '</b>. Wetland polygons smaller than this size may exist but are not\n',
    'consistently mapped. This TMU is consistent with the 2025 FGDC Wetlands Mapping Standard and\n',
    'defines the minimum size of features reliably represented in this dataset.</p>\n',
    '<h2>Producer&#8217;s Accuracy &amp; Quality Assurance</h2>\n',
    '<div class="f"><b>PA Achieved:</b><span class="pv">', htmlEscape(pa), '%</span></div>\n',
    '<div class="f"><b>Data Sources:</b><span>', htmlEscape(data_sources), '</span></div>\n',
    '<div class="f"><b>QA Methods:</b></div>\n',
    '<ul>', bullets, '</ul>\n',
    '<p>Quality assurance procedures for the <b>', htmlEscape(project_name), '</b> project were\n',
    'conducted using <b>', htmlEscape(qa_display), '</b>. Edits were applied to correct\n',
    'classification errors and refine wetland boundaries using <b>', htmlEscape(data_sources), '</b>.\n',
    'Based on these QA procedures, the project mapping meets the Producer&#8217;s Accuracy (PA)\n',
    'requirement of <b>', htmlEscape(pa), '%</b> as specified in the 2025 FGDC Wetlands Mapping Standard.</p>\n',
    notes_block, '\n',
    '<div class="ft">FGDC Wetlands Mapping Standard &#8212; 2025 &nbsp;|&nbsp; NWI Compliant</div>\n',
    '</body></html>'
  )
}

# ── UI ────────────────────────────────────────────────────────────────────────
ui <- fluidPage(
  title = "NWI TMU & QA Documentation",

  tags$head(
    tags$style(HTML(paste0(
      '@import url("https://fonts.googleapis.com/css2?family=Playfair+Display:wght@500;700&family=Source+Sans+3:wght@300;400;600&display=swap");',
      'body{background:#f4f1ec;font-family:"Source Sans 3",sans-serif;margin:0;padding:0;}',
      '.outer-grid{display:grid;grid-template-columns:1fr 1fr;min-height:100vh;}',
      '.form-panel{background:#1c3a2f;padding:40px 36px;overflow-y:auto;height:100vh;position:sticky;top:0;}',
      '.form-eyebrow{font-size:10px;font-weight:600;letter-spacing:3px;text-transform:uppercase;color:#7eb89a;margin-bottom:6px;}',
      '.form-title{font-family:"Playfair Display",serif;font-size:24px;font-weight:700;color:#f0ede6;line-height:1.3;margin-bottom:8px;}',
      '.form-desc{font-size:12px;color:#8aab97;line-height:1.6;margin-bottom:24px;}',
      '.form-divider{border:none;border-top:1px solid #2e5444;margin:20px 0;}',
      '.section-label{font-size:10px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:#7eb89a;margin-bottom:12px;margin-top:4px;}',
      '.form-panel label{color:#9dbfae !important;font-size:12px !important;font-weight:600 !important;}',
      '.form-panel .form-control{background:#162d22 !important;border:1px solid #2e5444 !important;color:#f0ede6 !important;font-size:13px;border-radius:4px;}',
      '.form-panel .form-control:focus{border-color:#7eb89a !important;box-shadow:none !important;}',
      '.form-panel .radio label,.form-panel .checkbox label{color:#c8ddd3 !important;font-size:13px !important;font-weight:400 !important;}',
      '.form-panel .shiny-input-container{margin-bottom:16px;}',
      '.validation-msg{font-size:11px;color:#f4a261;margin-top:-10px;margin-bottom:10px;}',
      '.btn-row{display:flex;gap:10px;margin-top:4px;flex-wrap:wrap;}',
      '.btn-row .btn,.btn-row a.btn{flex:1;font-size:11px !important;font-weight:700 !important;letter-spacing:1.2px;text-transform:uppercase;border-radius:4px !important;padding:11px 8px !important;border:none !important;text-align:center;transition:opacity 0.2s;}',
      '.btn-row .btn:hover,.btn-row a.btn:hover{opacity:0.85;text-decoration:none;}',
      '#dl_docx{background:#4a9e72 !important;color:#fff !important;}',
      '#dl_pdf{background:#2a6496 !important;color:#fff !important;}',

      '.btn[disabled],.btn:disabled{opacity:0.4 !important;cursor:not-allowed !important;}',
      '.pdf-notice{font-size:11px;color:#8aab97;margin-top:6px;}',
      '.preview-panel{padding:40px 44px;overflow-y:auto;height:100vh;}',
      '.preview-eyebrow{font-size:10px;font-weight:600;letter-spacing:3px;text-transform:uppercase;color:#6b8f7a;margin-bottom:28px;}',
      '.document-box{background:#fffdf9;border:1px solid #e0dbd0;border-radius:6px;padding:44px 50px;box-shadow:0 2px 20px rgba(0,0,0,0.06);}',
      '.doc-letterhead{display:flex;justify-content:space-between;align-items:flex-start;padding-bottom:18px;border-bottom:2px solid #1c3a2f;margin-bottom:24px;}',
      '.doc-logo-name{font-family:"Playfair Display",serif;font-size:19px;font-weight:700;color:#1c3a2f;}',
      '.doc-logo-sub{font-size:10px;letter-spacing:2px;text-transform:uppercase;color:#7eb89a;margin-top:2px;}',
      '.doc-meta{text-align:right;font-size:11px;color:#8a9e94;line-height:1.9;}',
      '.doc-main-title{font-family:"Playfair Display",serif;font-size:21px;font-weight:700;color:#1a1a1a;margin-bottom:4px;}',
      '.doc-subtitle{font-size:12px;color:#7a8f84;letter-spacing:0.5px;margin-bottom:26px;}',
      '.doc-section-title{font-size:10px;font-weight:700;letter-spacing:2.5px;text-transform:uppercase;color:#1c3a2f;padding-bottom:6px;border-bottom:1px solid #e0dbd0;margin-bottom:12px;margin-top:22px;}',
      '.doc-field-row{display:grid;grid-template-columns:150px 1fr;gap:4px 14px;margin-bottom:7px;font-size:13px;}',
      '.doc-field-label{font-weight:600;color:#4a6356;}',
      '.doc-field-value{color:#1a1a1a;}',
      '.doc-para{font-size:13.5px;line-height:1.78;color:#2a2a2a;margin-top:12px;margin-bottom:6px;}',
      '.doc-highlight{color:#1c6b41;font-weight:600;}',
      '.doc-checklist{margin:8px 0 4px 0;padding-left:0;list-style:none;}',
      '.doc-checklist li{font-size:13px;color:#2a2a2a;padding:3px 0;display:flex;align-items:center;gap:8px;}',
      '.doc-footer{margin-top:32px;padding-top:16px;border-top:1px solid #e0dbd0;display:flex;justify-content:space-between;align-items:center;font-size:11px;color:#9aafa4;}',
      '.doc-badge{background:#eaf4ee;color:#2e7a50;font-size:10px;font-weight:700;letter-spacing:1px;text-transform:uppercase;padding:4px 10px;border-radius:20px;}',
      '.validation-banner{background:#f4a261;color:#1a1a1a;border-radius:6px;padding:12px 18px;font-size:13px;font-weight:600;margin-bottom:18px;}'
    )))
  ),

  div(class = "outer-grid",

    div(class = "form-panel",
      div(class = "form-eyebrow", "USFWS NWI Program"),
      div(class = "form-title", "TMU & QA Documentation Template"),
      div(class = "form-desc", "2025 FGDC Wetlands Mapping Standard \u2014 fill in the fields to generate your compliance document."),

      hr(class = "form-divider"),
      div(class = "section-label", "Project Info"),
      textInput("project_name", "Project Name *", placeholder = "e.g., Eastern Oklahoma Wetlands Update"),
      uiOutput("err_project"),

      hr(class = "form-divider"),
      div(class = "section-label", "Target Mapping Unit"),
      radioButtons("tmu", "Select TMU *",
        choices  = c("0.25 acre", "0.5 acre", "1.0 acre", "Other"),
        selected = character(0)
      ),
      conditionalPanel("input.tmu == 'Other'",
        textInput("tmu_other", "Specify TMU", placeholder = "e.g., 2.0 acres")
      ),
      uiOutput("err_tmu"),

      hr(class = "form-divider"),
      div(class = "section-label", "QA Methods"),
      checkboxGroupInput("qa_methods", "Check all that apply",
        choices = c(
          "100% ocular review of mapped features",
          "Statistical validation / sampling",
          "Automated classification / GIS workflow",
          "Other"
        )
      ),
      conditionalPanel("input.qa_methods.includes('Other')",
        textInput("qa_other", "Describe other QA method", placeholder = "e.g., Field verification transects")
      ),

      hr(class = "form-divider"),
      div(class = "section-label", "Data Sources"),
      textAreaInput("data_sources", "Imagery, LiDAR, GIS layers used for QA *",
        placeholder = "e.g., 2022 NAIP imagery, LiDAR-derived DEM, SSURGO soils, NHD hydrology",
        rows = 3
      ),
      uiOutput("err_sources"),

      hr(class = "form-divider"),
      div(class = "section-label", "Producer's Accuracy"),
      textInput("pa", "PA Achieved (%)", value = "98"),
      textAreaInput("notes", "Additional Notes (optional)",
        placeholder = "Justifications, exceptions, or supplemental comments...",
        rows = 3
      ),

      hr(class = "form-divider"),
      div(class = "section-label", "Download / Export"),
      div(class = "btn-row",
        uiOutput("dl_docx_ui"),
        uiOutput("dl_pdf_ui")
      ),
      uiOutput("pdf_notice")
    ),

    div(class = "preview-panel",
      div(class = "preview-eyebrow", "Live Document Preview"),
      uiOutput("document_preview")
    )
  )
)

# ── Server ────────────────────────────────────────────────────────────────────
server <- function(input, output, session) {

  tmu_label <- reactive({
    val <- input$tmu
    if (is.null(val) || length(val) == 0) return("")
    if (val == "Other") vv(input$tmu_other, "") else val
  })

  project_name <- reactive({ vv(input$project_name, "") })
  data_sources <- reactive({ vv(input$data_sources, "") })
  pa_val       <- reactive({ vv(input$pa, "98") })

  qa_list <- reactive({
    methods <- input$qa_methods
    if (is.null(methods) || length(methods) == 0) return(character(0))
    out <- methods[methods != "Other"]
    if ("Other" %in% methods) {
      out <- c(out, vv(input$qa_other, "other methods"))
    }
    out
  })

  form_valid <- reactive({
    nchar(project_name()) > 0 &&
    nchar(tmu_label())    > 0 &&
    nchar(data_sources()) > 0
  })

  output$err_project <- renderUI({
    if (nchar(project_name()) == 0) div(class = "validation-msg", "\u26a0 Project name is required")
  })
  output$err_tmu <- renderUI({
    if (nchar(tmu_label()) == 0) div(class = "validation-msg", "\u26a0 Please select or specify a TMU")
  })
  output$err_sources <- renderUI({
    if (nchar(data_sources()) == 0) div(class = "validation-msg", "\u26a0 Data sources are required")
  })

  output$dl_docx_ui <- renderUI({
    if (form_valid()) {
      downloadButton("dl_docx", "\u2913  Word (.docx)")
    } else {
      tags$button("\u2913  Word (.docx)", disabled = NA, class = "btn",
                  title = "Fill in all required fields first")
    }
  })

  has_pagedown <- requireNamespace("pagedown", quietly = TRUE)

  output$dl_pdf_ui <- renderUI({
    if (has_pagedown) downloadButton("dl_pdf", "\u2913  PDF") else NULL
  })

  output$pdf_notice <- renderUI({
    if (!has_pagedown) {
      div(class = "pdf-notice",
        HTML('PDF export requires <b>pagedown</b>.<br>Run: <code>install.packages("pagedown")</code>')
      )
    }
  })

  output$document_preview <- renderUI({

    pn  <- if (nchar(project_name()) > 0) project_name() else "[Project Name]"
    tmu <- if (nchar(tmu_label())    > 0) tmu_label()    else "[Select TMU]"
    ds  <- if (nchar(data_sources()) > 0) data_sources() else "[List data sources]"
    pa  <- pa_val()
    ql  <- qa_list()
    dt  <- format(Sys.Date(), "%B %d, %Y")
    qad <- if (length(ql) == 0) "[Select QA methods]" else paste(ql, collapse = "; ")

    missing_fields <- character(0)
    if (nchar(project_name()) == 0) missing_fields <- c(missing_fields, "Project Name")
    if (nchar(tmu_label())    == 0) missing_fields <- c(missing_fields, "TMU")
    if (nchar(data_sources()) == 0) missing_fields <- c(missing_fields, "Data Sources")

    banner <- if (length(missing_fields) > 0) {
      div(class = "validation-banner",
          paste0("\u26a0 Required fields missing: ", paste(missing_fields, collapse = ", ")))
    } else {
      NULL
    }

    checklist <- if (length(ql) > 0) {
      paste0('<ul class="doc-checklist">',
             paste0("<li>", htmlEscape(ql), "</li>", collapse = ""),
             "</ul>")
    } else {
      '<p style="color:#b5b5b5;font-style:italic;font-size:13px;">No QA methods selected yet.</p>'
    }

    notes_block <- if (!is.null(input$notes) && trimws(input$notes) != "") {
      paste0('<div class="doc-section-title">Additional Notes</div>',
             '<p class="doc-para">', htmlEscape(trimws(input$notes)), "</p>")
    } else {
      ""
    }

    tagList(
      banner,
      HTML(paste0(
        '<div class="document-box">',
        '<div class="doc-letterhead">',
        '<div><div class="doc-logo-name">NWI Program</div>',
        '<div class="doc-logo-sub">U.S. Fish &amp; Wildlife Service</div></div>',
        '<div class="doc-meta">Date: ', dt, '<br>Standard: 2025 FGDC</div>',
        '</div>',
        '<div class="doc-main-title">', htmlEscape(pn), '</div>',
        '<div class="doc-subtitle">TMU &amp; Quality Assurance Documentation</div>',
        '<div class="doc-section-title">Target Mapping Unit (TMU)</div>',
        '<div class="doc-field-row"><span class="doc-field-label">Project Name:</span>',
        '<span class="doc-field-value">', htmlEscape(pn), '</span></div>',
        '<div class="doc-field-row"><span class="doc-field-label">TMU:</span>',
        '<span class="doc-field-value">', htmlEscape(tmu), '</span></div>',
        '<p class="doc-para">The Target Mapping Unit (TMU) for the ',
        '<span class="doc-highlight">', htmlEscape(pn), '</span> project is ',
        '<span class="doc-highlight">', htmlEscape(tmu), '</span>. ',
        'Wetland polygons smaller than this size may exist but are not consistently mapped. ',
        'This TMU is consistent with the 2025 FGDC Wetlands Mapping Standard and defines the ',
        'minimum size of features reliably represented in this dataset.</p>',
        '<div class="doc-section-title">Producer\'s Accuracy &amp; Quality Assurance</div>',
        '<div class="doc-field-row"><span class="doc-field-label">PA Achieved:</span>',
        '<span class="doc-field-value doc-highlight">', htmlEscape(pa), '%</span></div>',
        '<div style="font-size:12px;margin-top:10px;margin-bottom:5px;font-weight:600;color:#4a6356;">QA Methods Applied:</div>',
        checklist,
        '<div class="doc-field-row" style="margin-top:10px;"><span class="doc-field-label">Data Sources:</span>',
        '<span class="doc-field-value">', htmlEscape(ds), '</span></div>',
        '<p class="doc-para">Quality assurance procedures for the ',
        '<span class="doc-highlight">', htmlEscape(pn), '</span> project were conducted ',
        'using <span class="doc-highlight">', htmlEscape(qad), '</span>. ',
        'Edits were applied to correct classification errors and refine wetland boundaries ',
        'using <span class="doc-highlight">', htmlEscape(ds), '</span>. ',
        'Based on these QA procedures, the project mapping meets the Producer\'s Accuracy (PA) ',
        'requirement of <span class="doc-highlight">', htmlEscape(pa), '%</span> ',
        'as specified in the 2025 FGDC Wetlands Mapping Standard.</p>',
        notes_block,
        '<div class="doc-footer"><span>FGDC Wetlands Mapping Standard &mdash; 2025</span>',
        '<span class="doc-badge">NWI Compliant</span></div>',
        '</div>'
      ))
    )
  })

  output$dl_docx <- downloadHandler(
    filename = function() {
      paste0(gsub("[^A-Za-z0-9]", "_", vv(input$project_name, "NWI_Project")), "_QA_Documentation.docx")
    },
    content = function(file) {
      doc <- build_docx(
        project_name   = project_name(),
        tmu            = tmu_label(),
        qa_methods_vec = qa_list(),
        data_sources   = data_sources(),
        pa             = pa_val(),
        notes          = input$notes
      )
      print(doc, target = file)
    }
  )

  if (has_pagedown) {
    output$dl_pdf <- downloadHandler(
      filename = function() {
        paste0(gsub("[^A-Za-z0-9]", "_", vv(input$project_name, "NWI_Project")), "_QA_Documentation.pdf")
      },
      content = function(file) {
        tmp <- tempfile(fileext = ".html")
        writeLines(
          build_html(project_name(), tmu_label(), qa_list(), data_sources(), pa_val(), input$notes),
          tmp, useBytes = FALSE
        )
        pagedown::chrome_print(tmp, output = file, wait = 15)
      }
    )
  }

}

shinyApp(ui = ui, server = server)
