# NWI TMU & QA Documentation App

A Shiny application for generating FGDC-compliant Target Mapping Unit (TMU) and Quality Assurance documentation for National Wetlands Inventory (NWI) mapping projects.

Built for the **Oklahoma Water Resources Board** NWI Program in accordance with the **2025 FGDC Wetlands Mapping Standard**.

---

## Run the App

You can launch the app directly from R without downloading anything:

```r
# Install required packages first (one-time setup)
install.packages(c("shiny", "officer", "htmltools"))

# Optional — enables PDF export (requires Chrome/Chromium installed on your machine)
install.packages("pagedown")

# Launch the app
shiny::runGitHub("nwi-tmu-qa-app", "YOUR-GITHUB-USERNAME")
```

> Replace `YOUR-GITHUB-USERNAME` with your actual GitHub username.

---

## Features

- **Live document preview** — see the formatted document update as you fill in fields
- **Input validation** — required fields are flagged before download is allowed
- **Word (.docx) export** — styled document matching the preview, ready to submit
- **PDF export** — requires the `pagedown` package and Chrome/Chromium
- **2025 FGDC compliant** — TMU and Producer's Accuracy language built in

---

## Required Packages

| Package | Purpose | Install |
|---|---|---|
| `shiny` | App framework | `install.packages("shiny")` |
| `officer` | Word document generation | `install.packages("officer")` |
| `htmltools` | HTML escaping in preview | `install.packages("htmltools")` |
| `pagedown` | PDF export *(optional)* | `install.packages("pagedown")` |

> **PDF note:** `pagedown` uses headless Chrome to render the PDF. Chrome or Chromium must be installed on your machine. If `pagedown` is not installed, the PDF button will not appear and a notice will be shown instead.

---

## Repository Structure

```
app.R          # Main Shiny application
DESCRIPTION    # Package metadata
README.md      # This file
```

---

## About

Developed by the Oklahoma Water Resources Board — Wetlands / NWI Program.  
For questions or issues, open a GitHub Issue on this repository.
