# PayBridge - WH-347 Generator PRD

## Original Problem Statement
Build an automated workflow that converts a QuickBooks Timesheet Report export (XLSX) into a Davis-Bacon WH-347 weekly certified payroll in an Excel template.

## What's Been Implemented (Feb 17, 2026)

### File Upload & Parsing
- [x] Web-based upload interface with drag & drop
- [x] QuickBooks timesheet parsing with column auto-detection
- [x] Multiple timesheet file uploads
- [x] Project grouping by job address
- [x] Default template storage
- [x] Custom Cheat Sheet Upload

### WH-347 Form Generation
- [x] Worker classification via service item → SOC code mapping
- [x] Week ending auto-detection
- [x] Worker ID from payroll_id column
- [x] Work week dates (day numbers)
- [x] Hourly wage lookup
- [x] Gross amount formula
- [x] Rounded hours (nearest whole number)
- [x] Checkboxes with ✓ character (rows 35-37, 38, 57)
- [x] Total wages (7B, 9)
- [x] Merged cell handling

### Page 1 Header (Rows 4, 6)
- [x] C4: Project Name
- [x] K4: Project No
- [x] S4: Certified Payroll No
- [x] AA4: Contractor Name
- [x] C6: Project Location
- [x] K6: Wage Determination No
- [x] S6: Week Ending Date
- [x] AA6: Contractor Address

### Page 2 Header (Rows 31, 33)
- [x] B31: Project Name
- [x] M31: Project No
- [x] V31: Payroll No (Certified Payroll No)
- [x] AC31: Contractor Name
- [x] B33: Project Location
- [x] V33: Week Ending Date

### Per-Project Configuration
- [x] Global config: Phone, Email (shared across all forms)
- [x] Per-project config: Project No, Payroll No, Contractor Name, Address, Location, Wage Determination
- [x] Copy to All button

### Download & Export
- [x] Multi-project batch generation
- [x] Individual file download
- [x] Download All (ZIP)
- [x] Step-by-step UI flow

## WH-347 Cell Mapping Reference

### Page 1 (Rows 1-28)
| Field | Cell | Merged Range |
|-------|------|--------------|
| Project Name | C4 | C4:J4 |
| Project No | K4 | K4:R4 |
| Certified Payroll No | S4 | S4:Z4 |
| Contractor Name | AA4 | AA4:AO4 |
| Project Location | C6 | C6:J6 |
| Wage Determination | K6 | K6:R6 |
| Week Ending | S6 | S6:Z6 |
| Contractor Address | AA6 | AA6:AO6 |
| Day Dates | S10-Y10 | Individual |

### Page 2 (Rows 29-62)
| Field | Cell | Merged Range |
|-------|------|--------------|
| Project Name | B31 | B31:L31 |
| Project No | M31 | M31:U31 |
| Payroll No | V31 | V31:AB31 |
| Contractor Name | AC31 | AC31:AP31 |
| Project Location | B33 | B33:U33 |
| Week Ending | V33 | V33:AB33 |
| Phone | AC61 | AC61:AI61 |
| Email | AJ61 | AJ61:AP61 |

### Checkboxes
| Row | Merged Range | Description |
|-----|--------------|-------------|
| 35 | B35:C35 | Payroll info correct |
| 36 | B36:C36 | Records maintained |
| 37 | B37:C37 | Classifications correct |
| 38-42 | B38:C42 | Apprenticeship section |
| 57 | B57:C57 | Final certification |

## Prioritized Backlog

### P0 - Critical
- [ ] Support for continuation pages (>8 workers per project)

### P1 - Important
- [ ] PDF export option
- [ ] Preview generated data before download

### P2 - Nice to Have
- [ ] Historical upload tracking
- [ ] Worker database for persistent payroll_id lookup
