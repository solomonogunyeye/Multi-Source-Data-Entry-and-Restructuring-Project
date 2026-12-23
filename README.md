<p align="center">
  <img src="images/banner.png">
</p>

# Multi-Source Data Entry and Restructuring Project

## Project Overview

This project transforms unstructured, messy business data from six different sources into clean, structured datasets ready for SQL analysis and business intelligence reporting. The sources span invoice text files, customer emails, WhatsApp chat logs, JSON API exports, logistics tracking logs, and support ticket records. Each source was restructured into its own dataset because of fundamental differences in data structure and business purpose, then cleaned, validated, and exported for downstream analysis.

## Project Objectives

1. Transform six heterogeneous data sources into clean, structured tabular datasets.
2. Preserve data integrity during entry, standardisation, and cleaning.
3. Prepare datasets optimised for SQL querying, joining, and business intelligence reporting.
4. Document cleaning decisions, validation steps, and remaining data-quality issues.

## Business Context

Organisations collect data from many disconnected sources — invoices, emails, chat logs, API exports, shipment logs, and support tickets — each with its own structure, format, and quality issues. This project demonstrates how to bring that fragmented information into a consistent, analysis-ready form without forcing dissimilar data into a single table.

## Business and Analytical Questions

- How can data from six structurally different sources be consistently entered and standardised?
- What field structure should each source use to support downstream SQL analysis?
- How should mixed date formats, OCR errors, and missing values be handled?
- How can calculation errors and duplicate records be flagged without destroying the audit trail?
- How can the cleaned datasets be joined across sources (e.g., orders → logistics → support tickets)?

## Dataset Overview

| Source | File | Format | Business Purpose |
|---|---|---|---|
| Invoices | `FILE_1_INVOICES.txt` | Semi-structured text | Transactional sales data (product-level granularity) |
| Emails | `FILE_2_EMAILS.txt` | Unstructured text | Customer communication and order requests |
| WhatsApp | `FILE_3_WHATSAPP.txt` | Chat log | Message-by-message communication events |
| API JSON | `FILE_4_API_JSON.json` | Nested JSON | Structured order data with line items |
| Logistics | `FILE_5_LOGISTICS.txt` | Tracking log | Shipment lifecycle events |
| Support Tickets | `FILE_6_SUPPORT_TICKETS.txt` | Issue log | Customer issue resolution tracking |

### Data Sources

| File | Purpose |
|---|---|
| `Raw-Data/FILE_1_INVOICES.txt` | Raw invoice data (input) |
| `Cleaned-Data-Entry/FILE_1_INVOICES.xlsx` | Cleaned invoices (output) |
| `Raw-Data/FILE_2_EMAILS.txt` | Raw email data (input) |
| `Cleaned-Data-Entry/FILE_2_EMAILS.xlsx` | Cleaned emails (output) |
| `Raw-Data/FILE_3_WHATSAPP.txt` | Raw WhatsApp chat log (input) |
| `Cleaned-Data-Entry/FILE_3_WHATSAPP.xlsx` | Cleaned WhatsApp messages (output) |
| `Raw-Data/FILE_4_API_JSON.json` | Raw API JSON orders (input) |
| `Cleaned-Data-Entry/FILE_4_API_JSON.xlsx` | Cleaned API orders (output) |
| `Raw-Data/FILE_5_LOGISTICS.txt` | Raw logistics tracking (input) |
| `Cleaned-Data-Entry/FILE_5_LOGISTICS.xlsx` | Cleaned logistics data (output) |
| `Raw-Data/FILE_6_SUPPORT_TICKETS.txt` | Raw support tickets (input) |
| `Cleaned-Data-Entry/FILE_6_SUPPORT_TICKETS.xlsx` | Cleaned support tickets (output) |

### Dataset Dimensions

The previous README reported a total of 222 records across the six datasets. This figure could not be reconciled with the cleaned workbooks during this documentation review and is therefore not presented as a verified total. Each source's entry volume is described in its section below based on the documentation retained in the repository.

## Technology Stack

| Technology | Role |
|---|---|
| **Microsoft Excel** | Primary tool — data entry, Excel Forms, formulas, cleaning, validation |
| **Excel Functions** | `PROPER()`, `TRIM()`, `COUNTIF()`, `IF()`, `TEXT()`, `DATEVALUE()` |
| **Data Validation** | Dropdown lists and list constraints for categorical fields |

## Analytical Workflow

**Raw source files → Excel Form-based entry → Cleaning & validation → Cleaned Excel workbooks → SQL-ready structure**

1. **Raw data:** Six source files (TXT and JSON) in unstructured or semi-structured formats.
2. **Data entry:** Manual entry via Excel Forms, with the first 2–3 records used to define each form.
3. **Cleaning:** Name standardisation, date standardisation, duplicate flagging, calculation validation, OCR error correction.
4. **Cleaned output:** Six cleaned Excel workbooks in `Cleaned-Data-Entry/`.
5. **SQL-ready structure:** Consistent column naming, proper data types, primary/foreign keys documented, no merged cells.

## Methodology and Cleaning Decisions

### File 1: Invoices (`FILE_1_INVOICES.txt`)

**Problem:** OCR-style semi-structured invoice text with mixed date formats and calculation errors.

**Decision:** Multi-item invoices entered as multiple rows (one row per product line) sharing the same `Invoice_ID`, enabling product-level SQL analysis.

**Reasoning:** A single row per invoice would obscure product-level detail; line-item granularity enables revenue and quantity analysis per product.

**Implementation:** Excel Form for bulk entry; `=PROPER(TRIM())` for name standardisation; `=IF(Quantity*Unit_Price=Line_Total,"OK","ERROR")` for calculation validation; `Data_Quality_Notes` column flags issues.

**Evidence:** `Cleaned-Data-Entry/FILE_1_INVOICES.xlsx`

**Observed Result:** 25 invoice records entered and cleaned (3 manual form entries + 22 bulk entries).

**Limitation:** Multi-row invoice structure means invoice-level totals appear repeatedly across line items; aggregation must account for this to avoid double-counting.

### File 2: Emails (`FILE_2_EMAILS.txt`)

**Problem:** Unstructured customer emails containing order requests, refunds, complaints, and inquiries.

**Decision:** Extract `Order_ID` and `Order_Type` from email content using text search; standardise customer names.

**Reasoning:** Email content is free-form; extracting structured fields enables categorisation and cross-referencing with order data.

**Implementation:** Columns: `Email_Subject`, `Customer_Name`, `Order_Type`, `Order_ID`, `Product`, `Address`, `Full_Email_Content`. `Order_Type` standardised into: New Order, Refund Request, Complaint, Inquiry, Cancellation, Address Change, Quality Issue.

**Evidence:** `Cleaned-Data-Entry/FILE_2_EMAILS.xlsx`

**Observed Result:** 20 email records entered and cleaned (3 manual + 17 bulk).

**Limitation:** Order_ID extraction relies on text search patterns; emails without clear order references may have incomplete `Order_ID` values.

### File 3: WhatsApp (`FILE_3_WHATSAPP.txt`)

**Problem:** Chat logs where one message per row is the appropriate granularity for communication analysis.

**Decision:** One message per row, entered via direct cell entry (not Excel Form) because copy-paste and timestamp autofill were more efficient.

**Reasoning:** One-message-per-row enables response-time calculations, message-frequency analysis, and sentiment tracking.

**Implementation:** Columns: `Timestamp`, `Customer Name`, `Support Name`, `Message`, `Product Mentioned`, `Order Status`. Data validation dropdown for `Role` (Customer/Support). Timestamps standardised to `YYYY-MM-DD HH:MM`.

**Evidence:** `Cleaned-Data-Entry/FILE_3_WHATSAPP.xlsx`

**Observed Result:** 101 WhatsApp message records entered and cleaned.

**Limitation:** Original message abbreviations and tone (`u`, `pls`, `2day`) were preserved, which may limit automated text analysis.

### File 4: API JSON (`FILE_4_API_JSON.json`)

**Problem:** Nested JSON with inconsistent key naming (`customerName` vs `customer_name`, `delivery.date` vs `delivery_date`) and multi-item orders.

**Decision:** Normalise field names, add three derived columns (`tracking_id`, `refunded`, `disputed`), and enter multi-item orders as multiple rows sharing the same `order_id`.

**Reasoning:** Normalised field names enable consistent querying; derived flags enable refund/dispute analysis; line-item granularity enables product-level revenue analysis.

**Implementation:** 12 fields extracted from JSON; 3 additional columns added; `customer_name` standardised; TRUE/FALSE boolean flags validated.

**Evidence:** `Cleaned-Data-Entry/FILE_4_API_JSON.xlsx`

**Observed Result:** 25 API records entered and cleaned via form.

**Limitation:** The three added columns (`tracking_id`, `refunded`, `disputed`) are derived fields not present in the original JSON; their values were standardised during entry.

### File 5: Logistics (`FILE_5_LOGISTICS.txt`)

**Problem:** Shipment tracking events with mixed status values and date formats.

**Decision:** Apply data validation dropdowns for `Status` and `Courier`; standardise dates to `YYYY-MM-DD` and times to `HH:MM`.

**Reasoning:** Dropdowns prevent typos and ensure categorical consistency; standardised dates enable chronological shipment analysis.

**Implementation:** Columns: `Tracking_ID`, `Order_ID`, `Status`, `Courier`, `Update Timestamp`, `Notes`, `Destination`. Status values: PENDING, SHIPPED, IN_TRANSIT, DELIVERED, RETURNED, CANCELLED.

**Evidence:** `Cleaned-Data-Entry/FILE_5_LOGISTICS.xlsx`

**Observed Result:** 20 logistics records entered and cleaned (3 manual + 17 bulk).

**Limitation:** Duplicate `Tracking_ID` values (e.g., NX-DEL-7782) were retained and flagged rather than deleted to maintain the audit trail.

### File 6: Support Tickets (`FILE_6_SUPPORT_TICKETS.txt`)

**Problem:** Customer support tickets with mixed categories, severities, and missing assignments.

**Decision:** Extract `Related_Order_ID` from issue descriptions; leave `Assigned_To` blank where "(unassigned)" and `Category` blank where "(missing)" appeared.

**Reasoning:** Preserving missing values as blank (rather than "N/A" or "Unknown") avoids introducing false information; cross-referencing order IDs links tickets to order data.

**Implementation:** Columns include `Ticket`, `Customer`, `Date`, `Category`, `Severity`, `Issue Description`, `Status`, `Assigned`. Dropdown validations for Category, Severity, and Status.

**Evidence:** `Cleaned-Data-Entry/FILE_6_SUPPORT_TICKETS.xlsx`

**Observed Result:** 15 support tickets entered and cleaned (3 manual + 12 bulk).

**Limitation:** Missing categories and assignments are retained as blanks; these records cannot be fully categorised without additional information.

## Results and Key Findings

| Source | Records Entered | Cleaning Approach | Key Decision |
|---|---|---|---|
| Invoices | 25 | Excel Form + `PROPER`/`TRIM` + calculation validation | Multi-row per invoice (line-item granularity) |
| Emails | 20 | Text search + `PROPER` + order-type categorisation | Order_ID extraction from free text |
| WhatsApp | 101 | Direct cell entry + timestamp standardisation | One message per row |
| API JSON | 25 | Form entry + field normalisation + 3 derived columns | Line-item granularity per order |
| Logistics | 20 | Excel Form + dropdown validation + date standardisation | Duplicate Tracking_IDs flagged, not deleted |
| Support Tickets | 15 | Excel Form + dropdown validation + blank missing values | Missing values left blank, not filled |

**Key Findings:**
1. **Multi-dataset architecture is appropriate:** Each source has a distinct structure and business purpose; forcing them into one table would lose information.
2. **Form-based entry improves efficiency:** Excel Forms accelerated bulk entry for structured sources (invoices, emails, logistics, API, support tickets).
3. **Direct cell entry suits chat data:** WhatsApp messages were entered directly (not via Form) because copy-paste and timestamp autofill were more efficient.
4. **Data validation prevents typos:** Dropdown constraints on Status, Courier, Category, Severity, and Role ensure categorical consistency.
5. **Missing values should be preserved:** Blank cells (not "N/A") maintain data integrity and avoid introducing false information.

## Visual Documentation

All twelve before/after images are preserved in the `images/` directory:

| Source | Before Image | After Image |
|---|---|---|
| File 1: Invoices | `images/FILE_1_INVOICES BEFORE.png` | `images/FILE_1_INVOICES AFTER.png` |
| File 2: Emails | `images/FILE_2_EMAILS BEFORE.png` | `images/FILE_2_EMAILS AFTER.png` |
| File 3: WhatsApp | `images/FILE_3_WHATSAPP BEFORE.png` | `images/FILE_3_WHATSAPP AFTER.png` |
| File 4: API JSON | `images/FILE_4_API_JSON BEFORE.png` | `images/FILE_4_API_JSON AFTER.png` |
| File 5: Logistics | `images/FILE_5_LOGISTICS BEFORE.png` | `images/FILE_5_LOGISTICS AFTER.png` |
| File 6: Support Tickets | `images/FILE_6_SUPPORT_TICKETS BEFORE.png` | `images/FILE_6_SUPPORT_TICKETS AFTER.png` |

Each image pair documents the transformation from raw source format to cleaned structured output.

## Business Implications

- **Cross-dataset analysis is now possible:** Consistent column naming and primary/foreign key documentation enable SQL joins across sources (e.g., orders → logistics → support tickets).
- **Data quality is documented, not hidden:** OCR errors, calculation errors, duplicate tracking IDs, and missing values are flagged rather than silently corrected.
- **Structured data enables BI reporting:** The cleaned workbooks are ready for import into SQL databases and visualisation tools (Tableau, Power BI) for revenue analysis, customer-issue tracking, and support-efficiency metrics.

## Data Integrity and Validation

- **Name standardisation:** `=PROPER(TRIM(cell))` applied across all name fields (e.g., `sarah CHEN` → `Sarah Chen`).
- **Date standardisation:** All dates converted to ISO format `YYYY-MM-DD`; mixed source formats (`DD/MM/YYYY`, `MM-DD-YYYY`, `"March 18th 2026"`) unified.
- **Duplicate flagging:** `=IF(COUNTIF($A$2:$A$100,A2)>1,"DUPLICATE","OK")` applied to `Order_IDs`, `Tracking_IDs`, `Invoice_IDs`.
- **Calculation validation:** `=IF(Quantity*Unit_Price=Line_Total,"OK","ERROR")` flagged arithmetic errors in source invoices.
- **Missing data handling:** Left cells blank rather than filled with "N/A" or "Unknown"; critical gaps documented in `Data_Quality_Notes`.
- **OCR error handling:** Errors entered as they appeared during initial entry, then corrected during the cleaning phase with manual review.

## Limitations and Analytical Constraints

- **Record count discrepancy:** The previous README reported 222 total records across 6 datasets. The per-file entry counts documented in this repository (25 + 20 + 101 + 25 + 20 + 15 = 206) do not reconcile with that figure, and the cleaned workbooks could not be independently counted during this review. The 222 figure is therefore not presented as verified.
- **Time-saving claim:** The README's "~60% reduction in data entry time" claim cannot be independently verified from the available project files; no before/after timing measurements are retained.
- **Duplicate records:** Duplicate `Tracking_ID` values were retained and flagged rather than deleted; this preserves the audit trail but means duplicates must be handled during downstream analysis.
- **Calculation errors:** Source invoice calculation errors were flagged in `Data_Quality_Notes` but not auto-corrected, preserving the audit trail at the cost of requiring manual resolution downstream.
- **No SQL database:** The datasets are prepared for SQL use but no actual database was built; SQL readiness is structural, not operational.

## Skills Demonstrated

| Skill Category | Specific Competencies |
|---|---|
| **Data Entry** | Excel Form creation, bulk data entry, form field mapping |
| **Data Cleaning** | Name standardisation, date standardisation, duplicate flagging, calculation validation |
| **Data Structuring** | Multi-dataset architecture, line-item granularity, primary/foreign key documentation |
| **Excel Functions** | `PROPER()`, `TRIM()`, `COUNTIF()`, `IF()`, `TEXT()`, `DATEVALUE()` |
| **Data Validation** | Dropdown lists, list constraints, categorical consistency |
| **Data Quality** | OCR error correction, missing-value preservation, audit-trail maintenance |
| **Business Intelligence** | Preparing SQL-ready datasets for downstream reporting and analysis |

## Repository Structure

```text
Multi-Source-Data-Entry-and-Restructuring-Project/
│
├── Raw-Data/
│   ├── FILE_1_INVOICES.txt                 # Raw invoice data
│   ├── FILE_2_EMAILS.txt                   # Raw email data
│   ├── FILE_3_WHATSAPP.txt                 # Raw WhatsApp chat log
│   ├── FILE_4_API_JSON.json                # Raw API JSON orders
│   ├── FILE_5_LOGISTICS.txt                # Raw logistics tracking
│   └── FILE_6_SUPPORT_TICKETS.txt          # Raw support tickets
│
├── Cleaned-Data-Entry/
│   ├── FILE_1_INVOICES.xlsx                # Cleaned invoices
│   ├── FILE_2_EMAILS.xlsx                  # Cleaned emails
│   ├── FILE_3_WHATSAPP.xlsx                # Cleaned WhatsApp messages
│   ├── FILE_4_API_JSON.xlsx                # Cleaned API orders
│   ├── FILE_5_LOGISTICS.xlsx               # Cleaned logistics data
│   └── FILE_6_SUPPORT_TICKETS.xlsx         # Cleaned support tickets
│
├── images/
│   ├── banner.png                          # Project banner
│   ├── FILE_1_INVOICES BEFORE.png / AFTER.png
│   ├── FILE_2_EMAILS BEFORE.png / AFTER.png
│   ├── FILE_3_WHATSAPP BEFORE.png / AFTER.png
│   ├── FILE_4_API_JSON BEFORE.png / AFTER.png
│   ├── FILE_5_LOGISTICS BEFORE.png / AFTER.png
│   └── FILE_6_SUPPORT_TICKETS BEFORE.png / AFTER.png
│
├── README.md
└── LICENSE                                 # MIT License
```

## Reproducibility

**Requirements:** Microsoft Excel with Data Validation and formula support.

**To inspect the cleaning workflow:**
1. Open each `Cleaned-Data-Entry/*.xlsx` workbook to review the cleaned output.
2. Compare against the corresponding `Raw-Data/` source file to observe transformations.
3. View the `Images/` before/after screenshots for visual documentation.

**Note:** Excel Forms and data-validation rules are embedded in the workbooks but are not separately documented as text. Reproduction requires opening the workbooks in Excel and reviewing applied validations and formulas.

## License

The code and documentation in this repository are released under the [MIT License](LICENSE). Third-party datasets remain subject to their applicable source terms; this license does not grant redistribution rights over third-party data.