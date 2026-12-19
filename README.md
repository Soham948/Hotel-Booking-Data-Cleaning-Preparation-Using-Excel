Hotel Booking Data Cleaning & Preparation (Excel)
Project Overview
This project focuses on cleaning, standardizing, validating, and preparing a hotel booking dataset for reliable analysis using Microsoft Excel. The workbook is structured as a hands-on data-cleaning project: it includes raw booking records, reference/master tables, business rules, a cleaning checklist, category mappings, and text-cleaning practice examples.

The objective is to improve data quality before using the booking data for reporting or further analysis.
Workbook at a Glance
The Excel workbook contains 9 worksheets:
Worksheet	Purpose
Raw Hotel Bookings	Main source table containing hotel booking records and intentionally introduced data-quality issues.
Hotel Master	Reference table for hotel IDs, hotel names, cities, and states.
Guest Master	Reference table for guest IDs, names, email addresses, and phone references.
Room Master	Reference table for room codes, hotel relationships, room types, rates, and guest capacity.
Category Mapping	Maps inconsistent booking channels, payment methods, booking statuses, and payment statuses to standard categories.
Business Rules	Defines the rules to use when validating and preparing booking records.
Cleaning Checklist	Step-by-step checklist for carrying out and documenting the cleaning process.
Validation Practice	Practice area for applying data validation rules.
Text Cleaning Practice	Examples of text-quality problems, expected values, and suggested Excel functions.
Dataset Profile
Initial inspection of the Raw Hotel Bookings worksheet shows:
- 4,992 rows and 29 columns in the worksheet.
- 4,897 non-blank booking records with unique Booking_ID values.
- 95 fully blank rows in the raw worksheet.
- 8 hotels in the Hotel Master table.
- 1,200 guest records in the Guest Master table.
- 32 room records in the Room Master table.
- 34 category-mapping entries in the Category Mapping table.
The 95 fully blank rows are included in the raw worksheet profile; they should be reviewed and handled as part of the cleaning process. They are not valid booking records.
Data Quality Issues Covered
The workbook is designed to practice identifying and handling issues such as:
- Blank rows and missing values.
- Inconsistent or duplicated column names and spelling errors in headers.
- Leading, trailing, and repeated spaces.
- Non-breaking spaces, tabs, and line breaks.
- Inconsistent capitalization and unwanted text labels or symbols.
- Inconsistent email formats, delimiters, and domains.
- Inconsistent hotel locations and booking-reference formats.
- Non-standard booking channels, payment methods, and booking/payment statuses.
- Date, numeric, currency, and discount-format inconsistencies.
- Invalid or inconsistent room, guest, hotel, and booking details.
- Reported amount mismatches and formula errors.
- Outliers and business-rule validation issues.
The Text Cleaning Practice sheet lists 24 text-cleaning examples with 35 affected rows per issue, and notes 840 additional text issues across distinct booking rows. These are practice scenarios documented in the workbook, not a claim that the data has already been cleaned.
Cleaning and Validation Approach
The workbook's Cleaning Checklist and Business Rules provide the intended workflow:
1. Preserve the original raw data and create a separate working copy.
2. Profile rows, columns, unique IDs, missing values, data types, and errors.
3. Identify fully blank rows and exact duplicate records.
4. Check repeated booking IDs and quarantine unresolved conflicting records rather than silently deleting them.
5. Clean text using TRIM, CLEAN, and SUBSTITUTE (including CHAR(160), CHAR(9), and CHAR(10) where needed).
6. Standardize text case with UPPER, LOWER, and PROPER, while checking names against trusted master data.
7. Split and normalize combined fields using Text to Columns or TEXTSPLIT.
8. Extract booking-reference components using functions such as TEXTBEFORE, TEXTAFTER, LEFT, MID, and RIGHT.
9. Convert numeric text and currency values using VALUE or NUMBERVALUE after removing unwanted symbols and separators.
10. Normalize discount values and convert dates using an explicit day-first interpretation.
11. Standardize categories using the mapping table and lookup functions such as XLOOKUP.
12. Validate guest, hotel, and room details against their respective master tables.
13. Recalculate nights and booking amounts, then compare calculated values with reported amounts.
14. Apply data validation and check invalid values, occupancy, room capacity, rates, and discounts.
15. Keep rejected or unresolved rows in a separate quarantine area with the source row and reason.
16. Reconcile the raw, accepted, duplicate, and quarantined row counts, and document the final results.
Business Rules Highlighted
Examples of rules documented in the workbook include:
- Each valid booking should have one Booking_ID.
- Guest IDs must exist in the Guest Master table.
- Hotel IDs must exist in the Hotel Master table.
- A room code must exist in the Room Master table and belong to the booking's hotel.
- Optional special-request fields may remain blank.
- Gross booking amount is based on booked nights, rooms booked, and nightly rate.
- Net booked amount is calculated as gross booked amount multiplied by one minus the discount.
- Reported amounts should be recalculated and checked for mismatches before being replaced.
- Unrecoverable or conflicting records should be quarantined, not silently removed.
Excel Skills Demonstrated
- Data profiling and quality checks
- Data cleaning and text transformation
- Date and number standardization
- TRIM, CLEAN, SUBSTITUTE, CHAR
- IF, IFERROR, IFNA, ISERROR
- COUNTIF and COUNTIFS
- XLOOKUP
- TEXTSPLIT, TEXTBEFORE, and TEXTAFTER
- VALUE and NUMBERVALUE
- Data validation and dropdown lists
- Reconciliation and business-rule validation
How to Use
1. Download the Excel workbook from this repository.
2. Open it in Microsoft Excel.
3. Start with Business Rules and Cleaning Checklist to understand the expected rules and sequence.
4. Profile and clean a separate working copy of Raw Hotel Bookings.
5. Use the master tables and category mapping sheet to validate and standardize records.
6. Use Text Cleaning Practice and Validation Practice to test the relevant Excel functions and controls.
7. Record corrections, rejected rows, and final reconciliation results.
Project Status
This repository contains the source workbook and its cleaning framework/practice materials. The checklist in the supplied workbook is marked Not Started, so this README does not claim that a final cleaned dataset or completed analysis has been produced. Update this section after completing the cleaning steps and documenting the results.
Repository Structure
hotel-booking-data-cleaning/
├── hotel_booking.xlsx
└── README.md
Project Goal
To build a reliable, analysis-ready hotel booking dataset by applying systematic data-cleaning techniques, reference-table lookups, data validation, and business-rule checks in Microsoft Excel.
