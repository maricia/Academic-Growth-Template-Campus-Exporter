# Academic Growth Template – Campus Exporter
⚠️ This repository contains VBA automation code only.
No student data, district data, or proprietary templates are included.

## What this does
Automates the creation of campus-level Academic Growth files from the
Lead4ward template by:
- Reading STAAR and Local Assessment selections from Info_Sheet
- Filtering student_data by campus
- Populating campus name and summaries
- Preserving cut points via full calculation rebuild
- Exporting one macro-free .xlsx per campus

## Required setup
1. Paste Eduphoria data into student_data starting at A1
2. Run the custom sort ONCE
3. Select assessments in Info_Sheet:
   - B5: 2025 STAAR
   - B6: 2025–26 Local
4. Do not manually filter student_data

## How to run
1. Open the template workbook
2. Set Info_Sheet dropdowns
3. Run macro: MakeCampusFiles_FromGrowthTemplate_XLSX
4. Choose output folder
5. Output naming: Local Assessment - Campus.xlsx
6. Share resulting .xlsx files with campuses

## Notes
- Macro reads dropdown values; code does not need updating when lists change
- Temporary files may appear if OneDrive is syncing; safe to delete
- Cut points depend on full recalculation — do not remove that step

## Files
- MakeCampusFiles_FromGrowthTemplate_XLSX.bas – VBA module

## Recent Enhancements
 - Row 2 Filter Anchoring
 - Filters are explicitly applied using Row 2 as the header row to prevent filter drift caused by merged cells or template layout structure.
 - Language-Aware File Naming
 - Assessment language is now determined from Info_Sheet!B2.
 - Spanish assessments are labeled “Spanish”
 - English assessments are labeled “English”
 - Prevents file overwriting between language versions
## Overwrite Protection
 - If a file name already exists, a numeric suffix is appended automatically.
