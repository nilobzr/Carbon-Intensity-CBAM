# 🔩 CBAM Data Processing Scripts

Two Python scripts for extracting and cleaning **steel and iron emission intensity data** from EU Carbon Border Adjustment Mechanism documentation, producing standardized Excel outputs ready for analysis.

---

## Scripts Overview

| Script | Input | Output |
|---|---|---|
| `clean_excel.py` | `JRC_AçoeFerro_Convertido.xlsx` | `output_clean.xlsx` |
| `extract_pdf.py` | `JRC134682_AçoeFerro-1-10.pdf` | `iron_steel_emission_intensities.xlsx` |

---

## Prerequisites

- Python 3.8+

Install dependencies:

```bash
pip install pandas openpyxl pdfplumber
```

---

## Script 1 — `clean_excel.py`

### What it does

Cleans and normalizes a converted Excel spreadsheet of steel/iron CN product codes and their associated direct, indirect, and total emission values.

### Processing steps

1. **Loads** the Excel file, forcing all columns to string type to prevent parsing issues.
2. **Renames columns** to: `Product CN Code`, `Description`, `Direct`, `Indirect`, `Total`.
3. **Cleans numeric columns** — handles comma-as-decimal separators and strips non-numeric characters.
4. **Removes 4-digit CN codes** that contain "see below" in their description (these are parent/header rows with no real data).
5. **Truncates 8-digit CN codes to 6 digits** — when duplicates arise from this truncation, keeps only the row with the **highest Total** value.
6. **Sorts** the final output by `Product CN Code` and saves to Excel.

### Configuration

Edit these variables at the top of the script before running:

```python
input_file  = "JRC_AçoeFerro_Convertido.xlsx"  # Input file path
output_file = "output_clean.xlsx"               # Output file path
sheet_name  = 0                                 # Sheet index (0 = first sheet)
```

### Run

```bash
python clean_excel.py
```

### Output columns

| Column | Description |
|---|---|
| `Product CN Code` | 6-digit Combined Nomenclature product code |
| `Description` | Product description |
| `Direct` | Direct emission intensity |
| `Indirect` | Indirect emission intensity |
| `Total` | Total emission intensity |

---

## Script 2 — `extract_pdf.py`

### What it does

Extracts tabular data from a CBAM PDF report on steel and iron emission intensities and saves it to Excel.

### Processing steps

1. **Opens the PDF** using `pdfplumber` and iterates over all pages.
2. **Extracts all tables** found on each page.
3. **Cleans each cell** — collapses whitespace and strips leading/trailing spaces.
4. **Skips header rows** (rows containing `"Country"` or `"Product"`).
5. **Skips blank rows**.
6. **Normalizes row lengths** — pads shorter rows with empty strings so all rows have the same column count.
7. **Saves** the result to Excel without a row index.

### Configuration

Edit the path at the top of the script:

```python
pdf_path = r"JRC134682_AçoeFerro-1-10.pdf"  # Input PDF path
```

### Run

```bash
python extract_pdf.py
```

### Output

The file `iron_steel_emission_intensities.xlsx` will contain raw extracted table data from the PDF. Column headers will reflect the original PDF table structure (auto-indexed as `0, 1, 2, ...` since headers are skipped during extraction).

> **Note:** Depending on the PDF's formatting, some manual column renaming may be needed after extraction.

---

## Project Structure

```
.
├── clean_excel.py                        # Script 1 — Excel cleaner
├── extract_pdf.py                        # Script 2 — PDF extractor
├── JRC_AçoeFerro_Convertido.xlsx         # Input for Script 1
├── JRC134682_AçoeFerro-1-10.pdf         # Input for Script 2
├── output_clean.xlsx                     # Output of Script 1
└── iron_steel_emission_intensities.xlsx  # Output of Script 2
```

---

## Notes

- Both scripts are designed to be run independently.
- The CN code truncation logic in Script 1 (8 → 6 digits, keep highest Total) is intentional for CBAM reporting alignment, where 6-digit codes are the standard granularity.
- If the PDF layout changes between CBAM report versions, the table extraction in Script 2 may require adjustment of the header-skip logic.
