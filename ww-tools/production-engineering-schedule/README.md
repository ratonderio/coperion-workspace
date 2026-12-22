# Production Engineering Schedule: workbook reference

This file describes what the production engineering schedule workbook actually looks like (sheets,
cell layout, where each value comes from) so that new VBA subs can be written without opening the
workbook. Read it before writing or changing anything that reads or writes a cell on these sheets.

It was built from two sources, and every statement below says which one it came from:

| Tag | Meaning |
| --- | --- |
| **[code]** | Read directly from the VBA in this folder. Reliable, unless the code is stale. |
| **[shot]** | Read from screenshots of the workbook taken 2026-12-22 (file `ProdEng_Schedule_fixes.xlsm`, Rev 1.17). Shows values, not formulas. |
| **[inferred]** | A reasoned guess from code plus screenshots. Verify before relying on it. |
| **[unseen]** | Not shown in the screenshots or the code. Listed so nobody assumes it. |
| **[formula]** | Formula text supplied by the owner (2026-12-22). Reliable. |
| **[owner]** | Stated by the owner in conversation. Reliable. |
| **[schema]** | From the database column export (`ww-tools/sql-tables.md`). Reliable. |

The screenshots themselves are not committed because they contain real customer names, order
numbers and employee names and emails. The layouts below are transcribed from them.

## Revision history and what is still missing

- **First pass (2026-12-22):** written from the VBA plus screenshots of Schedule, Order_Details, Query_Results
  and Query_Results2. Several guesses were made.
- **Second pass (2026-12-22):** the owner supplied the formulas for Schedule, Released, Query_Results and
  Query_Results2, a screenshot of Released, the conditional formatting rules for the whole workbook, the
  meaning of the DocTypes letters, which macro each button runs, and the new file server paths. Items that
  these confirmed or corrected are updated; the corrections are called out where they matter.

- **Third pass (2026-12-22):** the owner exported the SQL Tables sheet (now `ww-tools/sql-tables.md`), ran the
  query that tests the blank history rows, answered the open questions, and confirmed the new server paths and
  the M/MR release form names. Corrections: the `Prod_Eng` field map was checked against the database (four
  hand-typed headers were misspelled, and column 59 is `Price`); `WW_Prod_Eng_Names` has seven columns and no
  username; the blank history row problem is confirmed in the data.

Still missing:

- **Data validation** (for example the status dropdown source, assumed to be `Schedule!Z4:Z12`).
- **The three hand-typed tables on Query_Results2** (`BH3:BK24`, `BH50:BJ97`, `BH101:BK121`) are described from the owner's account, not from a screenshot. See the cleanup plan.
- **Hidden columns on Released** (`J`, `L`). `J` is Actual Hours, see below.
- **Tables in other databases** (for example `Dashboards.dbo.wwo_issues`); the export covers PAC1CPE only.
- Sheets outside the five main ones (Later_Notes, Weekly_Notes, the Add/Delete sheets, Dev_Tools,
  Full Database Dump) are only summarised.

The screenshots themselves are not committed because they contain real customer names, order numbers and
employee names and emails. The layouts below are transcribed from them.

## Sheets at a glance

The VBA refers to sheets by code name (for example `ScheduleWS`), not tab name. Code names that were
matched to a tab only by similarity of name are **[inferred]**.

| Tab | Code name | Role | Hidden by `hide_worksheets`? |
| --- | --- | --- | --- |
| Schedule | `ScheduleWS` | **Main sheet.** One engineer's open orders. Also holds helper cells (right of the visible area). | No |
| Released | `ReleasedWS` | The same engineer's released orders for the current year, with LATE/OK and on-time statistics. Orange sheet background. | No |
| Order_Details | `OrderDetailsWS` | Look up one order by number: people, dates, statuses, line items, comment history. | No |
| Query_Results | `QueryResultsWS` | Scratch area: raw `Prod_Eng` rows for the schedule, plus comment and release-count scratch. | Yes |
| Query_Results2 | `QueryResults2WS` | Scratch area: raw `Prod_Eng` rows for one order, plus the AE contact list. | Yes |
| Later_Notes | `LaterNotesWS` | Add a note to a released order; read all notes for an order. | No |
| Weekly_Notes | `WeeklyNotesWS` | This week's notes, used by the dashboard email. | No |
| Add_Delete_Entry, AddDeleteInfo, AddDeleteSupplement, AddDeleteKPIs | `AddDeleteEntryWS`, `AddDeleteInfoWS`, `AddDeleteSupplementWS`, `AddDeleteKPIsWS` | Add/delete (revision) tracking and BOM compare. Red tabs. | Info, Supplement, KPIs |
| Full Database Dump | `FullDatabaseDumpWS` | Scratch: six tables for one order, side by side (see Order_Details). | Yes |
| SQL Tables, Dev_Tools | `SQL_TablesWS`, `DevToolsWS` | Developer utilities (table/column dictionary, dropdowns). | Dev_Tools |
| Update Des... | `SAP_DescriptionsUpdateWS` **[inferred]** | SAP material description updater (`get_sap_object`). | Yes |
| Email_Templates | (by name) | Created on first use by `EmailTemplates.bas`. | n/a |
| Order Count | (by name) | KPI report (`GetOrderCount`), reads `B3`/`B4`, writes `B6:C8`. | n/a |

## How data flows

```
Workbook_Open (ThisWorkbook.doccls)
  Windows username -> Schedule!AF3
  SQL: WW_Prod_Eng_Names (active ME + PC) -> Schedule!AE4 (roster)
  Schedule!AE3 looks the username up (XLOOKUP formula) -> initials -> Schedule!A2
  Order_Query
  update_user_registry (creates %localappdata%\WW_Tools folders and registry settings)

Order_Query (Schedule.bas)                    "Update" button [owner]
  clears Schedule, Released, Query_Results
  SQL: SELECT * FROM Prod_Eng WHERE PC1 (or ME1) = <initials>   -> Query_Results!B3
  loops Query_Results rows (one row per order LINE, ordered by order)
    RELEASED orders -> Released sheet
    all other orders -> Schedule sheet (+ checkbox, comments, Kronos string, folder link)
  Release_Count -> Query_Results!CJ:DI

Update_Sched (Schedule.bas)                   "Update Status or Comments" button [owner]
  per Schedule row: INSERT cpe_schedule (history/comments)
  per changed status: UPDATE Prod_Eng; may send emails
  Order_Query (reload)

Order_Details (Schedule.bas)                  "Run Query" button on Order_Details [shot]
  SQL for one order -> Query_Results2!B3
  get_all_order_information -> Full Database Dump (6 tables) -> comment tables on Order_Details

get_documents_order_details                   "Get Documents" button on Order_Details [shot]
  Order_Details, then get_documents -> WindchillObject + file-server copies -> Documents\Orders\<order> - <customer>
```

## Schedule sheet

Header row is **row 3**. Data starts at **row 4** and grows downward, one row per order (`JJ` in
`Order_Query`). `Update_Sched` only processes rows 4 to 50, so more than 47 open orders would not be
updated (and the dashboard email stops at row 59). **[code]**

### Top rows (rows 1 and 2)

| Cell | Content |
| --- | --- |
| A1 | Title "PRODUCTION ENGINEERING SCHEDULE". |
| A2 | Engineer initials. This is the **input cell**: `AE2` is `=A2`, so the whole schedule follows it. `Workbook_Open` fills it from `AE3`; `Order_Query` upper-cases it. Typing someone else's initials loads their schedule, and `Update_Sched` would then record comments under those initials (`EngInit = A2`) and update their lines. **[formula]**, **[code]** |
| B2 | `=SUBTOTAL(3,B4:B500) & " Orders"` (counts visible filled rows, so it respects filters; rows to 500). **[formula]** |
| C2 | `=" " & AG2 & "'s Schedule"` (first name from the roster). **[formula]** |
| D1 | `=YEAR(NOW())`. **Not editable**: it is always the current year and rolls over on 1 January. With the year filter on (`Z3`), released orders from the previous year drop off the Released list on that day. **[formula]** |
| E1:F2 | "Update" button, runs `Order_Query`. **[owner]** |
| J2, K2 | `=ROUND(SUM(J4:J500),2) & " hrs"` and the same for K (text, not numbers). **[formula]** |
| M1:N2 | "Update Status or Comments" button, runs `Update_Sched`. **[owner]** |

### Visible columns (rows 4+)

| Col | # | Header | Written by `Order_Query` from | Notes |
| --- | --- | --- | --- | --- |
| B | 2 | Order | `Query_Results` col C (Order_Num) | Also given a hyperlink to a `J:\Orders\...` folder (see Stale items). |
| C | 3 | Customer | Customer_Name (col D) | |
| D | 4 | Kronos Activity | built string | Only for the line whose material is `V065022.A01` or description contains "WW ENG". Format `<order>/<6-digit line>/<Network1>/0020` for PC, `/0030` for ME. Orders numbered below 1100109999 use `VK-<order>/1.1.1.3.1/<Network1>/0020`. Blank when `Network1` is empty. |
| E | 5 | Document Types | DocTypes (col M) | Slash-separated letters: **A = approvals, C = certified drawings, E = electrical, M = mechanical** **[owner]**. So it says whether the order needs customer approvals and certified drawings, and whether it has an electrical and/or mechanical engineering component. Values seen: `A/C/E/M`, `A/C/E`, `C/E`. |
| F | 6 | Other Engineer | the *other* discipline's engineer: ME1 (col R) when you are PC, PC1 (col P) when you are ME | |
| G | 7 | Scheduled Pre-Release | PC_PreRel (col 46) or ME_PreRel (col 47) | Shows `-` when the stored date is 3 or less (the "no date" placeholder). |
| H | 8 | Scheduled Approvals Out | Apps_Out_0 (col 41), only if greater than 3 | Also decides whether the checkbox in P is created. **Planned change:** decide this from DocTypes containing `A` instead (see Decided changes). |
| I | 9 | Scheduled Release | PC_Rel_F (col 50) or ME_Rel_F (col 51) | The forecast ("final") release date. |
| J | 10 | Estimated Hours | PC_Est + PC_CO_Est (cols 25+26) or ME_Est + ME_CO_Est (cols 27+28), summed over the order's lines | |
| K | 11 | Actual Hours | nothing | Never written. Actual hours are not maintained (README). |
| L | 12 | Order Content | `[Line] first 40 chars of Description`, one per line, joined with line feeds | |
| M | 13 | Status | PC_Status (col 35) or ME_Status (col 36) | Editable. Valid values listed in `Z4:Z12` (below). |
| N | 14 | New Comments | nothing | Typed by the engineer; saved by `Update_Sched`. Quotes and line feeds are replaced with spaces; max 254 characters stored. |
| O | 15 | Previous Comments | `GetOrdComments` | `[mm/dd/yy] comment`, only this engineer's non-blank comments, joined with line feeds. |
| P | 16 | Approvals Received | a checkbox shape | Linked cell is `P<row>`. Ticked when PC_Apps_Back / ME_Apps_Back is a real date. Created only when H has a date. Clicking runs `UpdateAppsBackDate`, which opens `UserForm1`. Each checkbox is named with its row number, which is how the form finds its row (`Application.Caller`). |

### Helper cells (right of the visible area)

| Cell(s) | Content | Source |
| --- | --- | --- |
| X4:X... | Pending-action flag per row: 0 none, 1 "send approval email", 2 "send certified + production emails". Pre-filled with 0. | **[code]** `Update_Sched` |
| Z1 | `=TODAY()` (`Tday`, used when stamping dates in SQL). AA1 holds the revision label ("Rev 1.17"). | **[formula]** |
| Z2 | "Highlight Days" = 5. Used by the date highlighting rules on G:I (see Conditional formatting). It is **not** used by the approval reminder rule, which is hard-coded to 14 days. | **[shot]**, **[owner]** |
| Z3 | "Filter By Year?" = Yes. If it is `NO` (any case), released orders from all years are loaded; otherwise only released in the active year plus everything not yet released. | **[code]** |
| AA3 | Seconds the last `Order_Query` took. | **[code]** |
| Z4:Z12 | Status list: IN QUEUE, IN DESIGN, CHECKING, WAITING FOR CUSTOMER APPROVAL, WORKING ON PRODUCTION RELEASE, RELEASED, CHANGE ORDER, HOLD, OTHER. Presumably the dropdown source for column M. | **[shot]** |
| AC | "J-Drive Path": folder name found by `Dir` for the order. **Blank for every row in the screenshot.** | **[code]**/**[shot]** |
| AD | "Status Before Update": copy of the status as loaded. `Update_Sched` compares M against it to detect a change. | **[code]** |
| AE1:AL1 | Roster headers: INITIALS, NAME, FIRST, LAST, EMAIL, ENG TYPE, ACTIVE, USERNAME. `AE:AK` are the seven columns of `WW_Prod_Eng_Names` (`WW_Initials, WW_Name, WW_First_Name, WW_Last_Name, WW_Email, WW_Department, WW_Active`). The table has **no username column**, so `AL` USERNAME (values like `J.PURDON`) must be a sheet formula next to the pasted data **[inferred]**. | **[shot]**, **[schema]** |
| AE2:AL2 | The active engineer's roster row. `AE2 =A2`; `AF2:AK2 =XLOOKUP(AE2, AE4:AE100, <same column>, "N/A")`; `AL2 =XLOOKUP(AF2, AF4:AF100, AL4:AL100, "N/A")` (username is keyed on the name). `Order_Query` reads `AE2` (initials, `ProdEng`) and `AJ2` (ME or PC, `EType`). `AG2` is the first name used in the sheet title. | **[formula]** |
| AE3:AL3 | `AF3` is written by `Workbook_Open` (the Windows username, or the login-format alias). `AE3 =XLOOKUP(AF3, AF4:AF100, AE4:AE100, "N/A")` returns the initials, and `AG3:AL3` look up the rest by name. Roster lookups stop at row 100. **XLOOKUP needs Excel 2021 or Microsoft 365**; older Excel shows `#NAME?` and nobody gets loaded. | **[formula]**, **[code]** |
| AE4:AL... | Roster rows from SQL (`WW_Department IN ('ME','PC')`, active). Note duplicates (for example two rows for the same person); harmless because lookups take the first match. | **[code]**/**[shot]** |
| AM1 | Scratch: PO number returned by the email subs (cleared right after). | **[code]** |
| AX4:AX42 | Header text: "Column to use for conditional formatting of the check box column for approval reminders". Formula: `=IF(AND(BA4<TODAY()-14, NOT(ISBLANK(BA4)), M4="WAITING FOR CUSTOMER APPROVAL"), "TRUE", "FALSE")`. It returns the **text** "TRUE"/"FALSE". Nothing in the VBA reads it, and the conditional formatting rules test `BA` and `M` directly (same 14 day rule), so it looks unused. Verify with Trace Dependents before deleting. Corrects the first pass, which guessed 5 days. | **[formula]** |
| BA | "Last approval reminder sent" = `PC_Apps_Out` / `ME_Apps_Out` date. Passed to the approval email as the last update date. | **[code]** |
| BB | Production scheduler on the order (Scheduler col V, upper-cased). | **[code]** |
| BC4:BD100 | Scratch for the other engineer's email addresses (`BD`). Cleared after use. | **[code]** |

### Conditional formatting rules (whole workbook) **[shot]**

Schedule sheet, applied to rows 4 to 42 only (the highlighting stops after 39 orders, while `Update_Sched` handles up to row 50):

| Applies to | Rules, in order | Effect |
| --- | --- | --- |
| P4:P42 (Approvals Received) | 1) `BA < 3`: no format, stop. 2) `M` is not `WAITING FOR CUSTOMER APPROVAL`: no format, stop. 3) `BA + 14 < TODAY()`: red fill. | The checkbox cell turns red when the order is waiting for customer approval and the last approvals-out or reminder date (`BA`) is more than 14 days ago. |
| G4:H42 (Scheduled Pre-Release, Scheduled Approvals Out) | between `Z1` and `Z1+Z2`: light yellow fill. `= Z1`: light yellow fill, bold red text. blank: none. `< Z1`: orange text. | Due within the next 5 days is yellow, due today is bold red, past due is orange text. |
| I4:I42 (Scheduled Release) | between `Z1` and `Z1+Z2`: pink fill. `= Z1`: pink fill, bold red text. blank: none. `< Z1`: red text. | Same idea for the release date, in red tones. |

Other sheets: Released `M4:M1048576` (cell = "LATE": red fill, stop). Full Database Dump `A2:BR18` and
Order_Details `BK4:BM5` (cell = "uniqid": pink fill; header highlighting left over from pasted tables).
AddDeleteSupplement `J2:L100` (red fill when `L < 0`, in addition to the colouring done by `color_code_diff_bom`).
Weekly_Notes and Later_Notes only apply cell borders.

## Released sheet **[shot]**, **[formula]**, **[code]**

Header row is **row 3** (AutoFilter on B3:N3). Data starts at row 4. The code clears `B4:O10000` on each load.
The sheet background is orange.

| Col | Header | Content |
| --- | --- | --- |
| B | Order | Order number |
| C | Customer | Customer name |
| D | Kronos Activity | Same string as Schedule column D |
| E | Order Content | Same format as Schedule column L |
| F | Other Engineer | The other discipline's engineer |
| G | Scheduled Release | PC_Rel_F / ME_Rel_F (the forecast, not the original `_0` date) |
| H | Actual Release | PC_Act_Rel / ME_Act_Rel |
| I | Estimated Hours | Summed over the order's lines |
| J | (hidden) Actual Hours | Not written by any code; actual hours are not maintained |
| K | Shipped Date | ShippedDate (col 54) if greater than 3 |
| L | (hidden) | Unused |
| M | On Time? | `=IF(H4>G4,"LATE","OK")`, written row by row by `Order_Query` (so only populated rows have it, as you suspected) |
| N | Manager Override | PC_Override / ME_Override, read from `Prod_Eng`. Nothing in this workbook writes it back, so a value typed here is lost on the next load. |
| Z | (helper) | `=IF(M4="LATE",IF(N4="",1,0),0)`: 1 when late with no override. Pre-filled to row 2500, and also written by `Order_Query`. |

Summary cells:

| Cell | Formula | Shows |
| --- | --- | --- |
| C2 | `=" " & Schedule!AG2 & "'s Released Orders (" & Z1 & " Orders)"` | Title |
| I2, J2 | `="Total " & SUM(I4:I1048576)` (J2 the same over J) | Total estimated hours (shows "Total 21"); J2 is in the hidden column |
| M1 / N1 | `=(SUM(I4:I1048576)-SUM(J4:J1048576))/Z1` and a label that flips between "Average Under Estimate hours" and "Average Over Estimate hours" | Average of estimate minus actual hours per order |
| M2 | `=1-(Z2/Z1)` | "On Time" percentage |
| Z1 | `=COUNT(G4:G1048576)` | Number of released orders |
| Z2 | `=SUM(Z4:Z1048576)` | Number of late orders with no override |

Because actual hours (J) are never filled in, `M1` currently reports the *estimate* per order (10.50 in the
screenshot, "Average Under Estimate hours"). That statistic is meaningless until actual hours exist. The on-time
percentage is meaningful: it compares the actual release date with the forecast release date, excluding overridden orders.

## Order_Details sheet **[shot]** unless tagged

Layout (labels sit in the row above their values):

| Row | B | C | E | F | G | H | I | J |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | banner "ORDER DETAILS AND DATES" | | "Run Query" button | | | | | |
| 2 (labels) | Order | Customer | Control Designer | Mechanical Designer | Project Manager | Project Engineer | Doc Types | Scheduler |
| 3 (values) | **order number, typed by the user** | Customer_Name | `QueryResults2!BJ1` | `BJ2` | `BJ47` | `BJ48` | DocTypes | Scheduler (upper-cased) |
| 4 (labels) | Order Content | | Project Level | MultiPlant? | Scheduled Pre-Order | ME Actual Pre-Order | PC Actual Pre-Order | |
| 5 (values) | order content text (merged block B5:C13) | | Pjt_Lvl | MultiPlnt | PC_PreRel | ME_Act_PreRel | PC_Act_PreRel | |
| 6 (labels) | | | Scheduled Approvals Out | Mechanical Approvals Out | Mechanical Approvals Back | Control Approvals Out | Control Approvals Back | |
| 7 (values) | | | Apps_Out_0 | ME_Apps_Out | ME_Apps_Back | PC_Apps_Out | PC_Apps_Back | |
| 8 (labels) | | | Initial Production Release | Final ME Production Release | Actual ME Production Release | Final PC Production Release | Actual PC Production Release | |
| 9 (values) | | | Prod_Rel_0 | ME_Rel_F | ME_Act_Rel | PC_Rel_F | PC_Act_Rel | |
| 10-11 | | | "ME Status" label / ME_Status value in E11 | | | | I11 = legacy link | |
| 12-13 | | | "PC Status" label / PC_Status value in E13 | | | | I13 = legacy link | |

Dates are shown through `copy_if_date`, which blanks any value of 3 or less. The "Run Query" button (E1) runs `Order_Details` and the "Get Documents" button (L1) runs
`get_documents_order_details`. **[owner]**

Lower block, from row 15 down (headers in row 15, data from row 16 to 116; `B16:Y1000` is cleared first):

| Block starts at column | Header | Copied from Full Database Dump column | Underlying table |
| --- | --- | --- | --- |
| B | CPE Ship Meet Comments | BR | `cpe_shipmeet` **[inferred]** |
| F | CPE Scheduling Comments | CY | `cpe_scheduling` **[inferred]** |
| K | Prod Status Comments | E | `prod_status` **[inferred]** |
| P | CPE Schedule Comments | CA | `cpe_schedule` **[inferred]** |
| U | WWO Issues Comments | DJ | `wwo_issues` **[inferred]** |

(The Full Database Dump sheet holds six queries side by side, in this order: `prod_status`, `Prod_Eng`,
`cpe_shipmeet`, `cpe_schedule`, `cpe_scheduling`, `wwo_issues`, each with its SQL text in row 1, field
names in row 2 and data from row 3. Which table each copied column really comes from was not verified;
it is a hand-set column reference and will break if a table gains a column.)

Far right of Order_Details (columns BA to BQ, dark blue area) is a small scratch table with
`datestamp, expectship, comments, act_prod_date, status, PC_Confirmed` and one old row from 2022. It
looks like a leftover from the old ship meet comments. **[shot]**, **[inferred]**

## Query_Results sheet (raw `Prod_Eng` rows for the schedule)

Row 1 holds each column's number, row 2 holds a hand-typed header, data starts at row 3. Column A is
unused. `Order_Query` pastes the recordset at `B3`, and it clears `B3:BF25000` before each load.
**The column numbers in the code are the position in `SELECT *`**: if `Prod_Eng` gains a column anywhere but
the end, every `Cells(i, N)` in `Schedule.bas` is wrong. The full field list is in `ww-tools/sql-tables.md`;
the hand-typed headers on the sheet had four misspellings, corrected below.

### `Prod_Eng` column map (shared with Query_Results2) **[schema]**, uses in code **[code]**

| # | Col | Field | # | Col | Field |
| --- | --- | --- | --- | --- | --- |
| 2 | B | uniqid (GUID) | 31 | AE | PM_Est |
| 3 | C | Order_Num | 32 | AF | Eng_Loc |
| 4 | D | Customer_Name | 33 | AG | MultiPlnt |
| 5 | E | Line_Num | 34 | AH | Pjt_Lvl |
| 6 | F | Material | 35 | AI | PC_Status |
| 7 | G | Description | 36 | AJ | ME_Status |
| 8 | H | Network1 | 37 | AK | PC_Override |
| 9 | I | Network2 | 38 | AL | ME_Override |
| 10 | J | Network3 | 39 | AM | Active_Year |
| 11 | K | Network4 | 40 | AN | Into_Eng |
| 12 | L | Industry | 41 | AO | Apps_Out_0 |
| 13 | M | DocTypes | 42 | AP | PC_Apps_Out |
| 14 | N | FileNum | 43 | AQ | ME_Apps_Out |
| 15 | O | Region_AE | 44 | AR | PC_Apps_Back |
| 16 | P | PC1 | 45 | AS | ME_Apps_Back |
| 17 | Q | PC2 | 46 | AT | PC_PreRel |
| 18 | R | ME1 | 47 | AU | ME_PreRel |
| 19 | S | ME2 | 48 | AV | PC_Act_PreRel |
| 20 | T | PM | 49 | AW | ME_Act_PreRel |
| 21 | U | PE | 50 | AX | PC_Rel_F |
| 22 | V | Scheduler | 51 | AY | ME_Rel_F |
| 23 | W | PC_Chkr | 52 | AZ | PC_Act_Rel |
| 24 | X | ME_Chkr | 53 | BA | ME_Act_Rel |
| 25 | Y | PC_Est | 54 | BB | ShippedDate |
| 26 | Z | PC_CO_Est | 55 | BC | PC_Rel_0 |
| 27 | AA | ME_Est | 56 | BD | ME_Rel_0 |
| 28 | AB | ME_CO_Est | 57 | BE | Prod_Rel_0 |
| 29 | AC | Supp_Est | 58 | BF | Ship_Date_0 |
| 30 | AD | Soft_Est | 59 | BG | Price |

Reading notes:

- **Two "no date" placeholders exist.** Most unset dates are SQL `1900-01-01` (shows as `1/2/1900` in
  Excel, serial 2), which the code treats as empty with `> 3` or `< 3`. But `Apps_Out_0` for the order
  1100601119 is `1/1/1990`, which is a *real-looking* date and passes `> 3` (see Bugs below).
- `PC1`/`ME1` are the engineers the schedule is filtered on. The "other engineer" column is the opposite
  discipline's `ME1`/`PC1`.
- `_0` suffix fields (`Apps_Out_0`, `PC_Rel_0`, `ME_Rel_0`, `Prod_Rel_0`, `Ship_Date_0`) are the original
  dates as first entered; `_F` is the current forecast; `_Act` is actual. **[inferred]** from usage.
- `Eng_Loc` is `WW` for every row seen. `Industry` values seen: L, H. `Active_Year` is the order's year.

### Other areas on Query_Results

| Area | Content | Status |
| --- | --- | --- |
| BG (59) | **`Price`** (the 58th and last `Prod_Eng` field). `Order_Query` clears only `B3:BF25000`, so `BG` is never cleared: old prices stay below the end of a shorter result. Nothing in the VBA reads it. | Stale residue, **[schema]** |
| BH:BK, rows 2+ (green headers) | Initials / First Name / Full Name / Eng Type list of engineers | See Stale items |
| BL:BV | Old time-tracking block from the `cpe_time` table: `BM` id, `BN` Initials, `BO` Empl Num, `BP` Date, `BQ` Network, `BR` Activity (**20 = PC, 30 = ME**, the same codes as the Kronos `/0020` and `/0030` suffixes), `BS` Hours. `BT` PC Hrs `=IF(BR3=20,BS3,0)`, `BU` ME Hrs (`BR=30`), `BV` Other Hrs (anything else); row 1 sums them. Formulas run to row 999 but no VBA fills `BM:BS`. | Stale, **[formula]** |
| BX:CD (76 to 82) | Scratch: `cpe_schedule` rows for the **last order processed** by `GetOrdComments`: uniqid, engineer, orderno, prev_status, new_status, comments, datestamp, Act_Release (the table has eight columns; `BX:CE`). Cleared and refilled for every order. | In use |
| CF, CG, CH | `CF =MONTH(CD3)`, `CG =DAY(CD3)` (to row 99), `CH ="[" & TEXT(CD3,"MM/DD/YY") & "] "` (to row 2892). CH is prefixed onto each comment by `GetOrdComments`. Note `CF`/`CG` stop at row 99, so an order with more than 97 history rows would lose them (nothing reads them in the VBA). | In use, **[formula]** |
| CI | Order numbers list (probably `=C3`). Purpose unknown; nothing in the VBA reads it. | **[unseen]** |
| CJ:DI | Release counts written by `Release_Count`: `CJ` PC, `CK` ME, `CL:CW` PC by month Jan to Dec, `CX:DI` ME by month Jan to Dec. Row 1: `CJ1 =SUM(CL1:CW1)`, `CK1 =SUM(CX1:DI1)`, each month `=SUM(<col>3:<col>5000)`. **The list of formulas supplied has no `DE1` (ME, August).** If it really is empty, `CK1` never counts August ME releases. Nothing in the VBA reads this block. | In use, **[formula]**, check `DE1` |

## Query_Results2 sheet (raw `Prod_Eng` rows for one order)

Same layout as Query_Results (same column numbers, own hand-typed headers; for example C2 reads
"OrderNum"). `Order_Details` pastes at `B3` and clears `B3:BF5000`. One row per line of the order.

| Area | Content |
| --- | --- |
| B:BF | Prod_Eng rows for the order entered in `Order_Details!B3` |
| BG | `Price`, never cleared (`Order_Details` clears `B3:BF5000`), so rows below the current order show leftover prices from earlier lookups (visible in the screenshot, rows 5 to 17). |
| BH:BK (rows 3 to 24) | Engineer list: Initials, First Name, Full Name, Eng_Type (ME and PC). Out of date, and **no supplied formula reads it** (the lookups below use the Schedule roster and two other tables). | Stale candidate |
| BH1:BJ2, BH47:BJ48 | `BH1 =P3` (PC1), `BH2 =R3` (ME1), `BH47 =T3` (PM), `BH48 =U3` (PE), taken from the first line of the order. `BJ1 =XLOOKUP(BH1, Schedule!AE4:AE52, Schedule!AF4:AF52, "")`, `BJ2` the same with rows 4 to 55 (so the name, in `WW_Name` format, comes from the Schedule roster). `BJ47` and `BJ48` look up in **`BH50:BH97` to `BJ50:BJ97`**, a table not shown in any screenshot. `BJ99`/`BK99 =VLOOKUP(BT3, BH101:BK121, 3 or 4, FALSE)` read a third unseen table. `Order_Details` reads `BJ1`, `BJ2`, `BJ47`, `BJ48`. **The roster ranges stop at row 52 and 55 here but row 100 on Schedule; if the roster grows past about 50 rows, the designer names silently come back blank.** | **[formula]** |
| BR:BS | AE (application engineer) Name and Email, rows 4 to 21 (so at most 18 AEs). `BR4 =BW4 & " " & BX4` (first and last name), `BS4 =BY4`. Used by `FindEmailToPerson` to turn the SAP "project responsible" name into a CC address. | **[formula]** |
| BU:CB, rows 4+ | AE rows from SQL (`WW_Prod_Eng_Names` where department is AE): the same seven fields (`BU:CA`), with `CB` a username formula **[inferred]**. Filled by `get_ae_users` (the "Update AE" button near BQ). |

## SQL objects the workbook touches

| Object | Database | Used for |
| --- | --- | --- |
| `Prod_Eng` | PAC1CPE | Everything. One row per order line. Read by `Order_Query`, `Order_Details`, email lookups, KPI. Updated by `Update_Sched` and `UserForm1` (status, release date, approvals dates). |
| `cpe_schedule` | PAC1CPE | Comment and status history: `uniqid, engineer, orderno, prev_status, new_status, comments, datestamp`. Inserted by `Update_Sched` and `LaterNotes`. |
| `cpe_scheduling` | PAC1CPE | PO number (`po_num`) for emails. |
| `cpe_shipmeet`, `prod_status`, `wwo_issues` (Dashboards) | PAC1CPE / Dashboards | Read into Full Database Dump for Order_Details. |
| `WW_Prod_Eng_Names` | PAC1CPE | People: `WW_Initials, WW_Name, WW_First_Name, WW_Last_Name, WW_Email, WW_Department, WW_Active`. Departments in use: `ME`, `PC`, `PS` (schedulers), `AE`. One row per person per department. |
| `Order_KPI` | PAC1CPE | Add/delete entries. |

Connection strings are constants (`databaseConnectionString` in `Schedule.bas`,
`PAC1CPE_CONNECTION_STRING` in `WW_Tools_Lib.bas`) with a SQL login in plain text in **both** modules.

## What changes when a status is changed (`Update_Sched`)

| Change in column M | SQL | Side effect |
| --- | --- | --- |
| any change, or any non-blank note | `INSERT cpe_schedule` (see Bugs item 1: the first press after opening may insert for every row) | none |
| to RELEASED | `UPDATE Prod_Eng SET PC_Status='RELEASED', PC_Act_Rel=<Z1>` (or ME_) for lines where PC1 (or ME1) is this engineer | flag 2: certified email, then production email |
| to anything else | `UPDATE Prod_Eng SET PC_Status=<new>` (or ME_) | none |
| to WAITING FOR CUSTOMER APPROVAL | also `PC_Apps_Out=<Z1>` (or ME_) | flag 1: approval email |

Approvals Received checkbox (`UserForm1`): updates `PC_Apps_Back` / `ME_Apps_Back` (reset to 0, today, or a typed date),
or sends an approval reminder (which also resets `Apps_Out` to today), or opens `ChangeOrderForm`
to build a change-order email.

## Windchill touchpoints

- `Order_Details` "Get Documents" -> `get_documents` -> `download_release_forms` -> `WindchillObject`.
  Documents land in `Documents\Orders\<order> - <customer>\` (developer account: `C:\Users\purdon-jos\Documents\Orders`).
- Release form names: customer `<order>E`, production `<order>ER` for PC; `<order>M` / `<order>MR` for ME.
  Confirmed by the owner (E/ER and M/MR).
  See `windchill/usage-in-ww-tools.md`.
- `Order_Details!I11`, `I13` (old `pacdwg.schenckprocess.com` links) and the Schedule column B `J:\Orders` link are
  both dead or obsolete. The replacement is a link to the order's Windchill folder
  (`WindchillObject.GetFolderUrlByOrderNumber`). **Pinned by the owner: needs some programming, later.**

## Decided changes (agreed with the owner, not yet implemented)

1. **Approvals required comes from DocTypes, not from a date.** Today `Order_Query` shows Scheduled Approvals Out
   (column H) and creates the Approvals Received checkbox only when `Apps_Out_0` is greater than 3. That
   field holds bad data for some orders (for example `1/1/1990`, "a quirk of bad DB data entry" **[owner]**). Instead, the order needs approvals
   when DocTypes contains an `A`. When `A` is present but the date is missing or bogus, column H stays blank and the checkbox is still created **[owner]**. Only `Order_Query` uses the date test in the VBA; `Order_Details` just displays the dates.
2. **Windchill folder link** replaces the `J:\Orders` and `pacdwg` links (pinned, see above).
3. **Old server paths get fixed on the next pass** (below).

## Old server paths **[owner]** (to fix next pass)

| Old | New |
| --- | --- |
| `\\USWWQ-P-FS01` (also `\\uswwq-p-fs01.cps.local`) | `\\cop.hi.corp\fileserver\CFE\CPS\WWQ-FS01` |
| `\\USLXA-P-FS01` | `\\cop.hi.corp\fileserver\CFE\CPS\FS01` |

Not affected: `USLXA-P-SQL01(.cps.local)` is the SQL Server, not a file server. The owner confirmed that every old
share exists unchanged as a folder under the new location, so the change is a plain prefix replace
(`\\USLXA-P-FS01\sabetha\...` becomes `\\cop.hi.corp\fileserver\CFE\CPS\FS01\sabetha\...`). I have not tested a path myself.

Drive letters are per user and are not reliable to code against. The owner's mapped drives (screenshot) include
`J:`, `K:`, `O:`, `S:`, `Z:` all pointing at `...\CPS\FS01`, `R:`, `T:`, `U:`, `W:` pointing at `...\CPS\WWQ-FS01`, and
`P:` still pointing at the old `\\uswwq-p-fs01.cps.local`. Use the full UNC path in code.

Where the old names still appear (found by searching the repo):

| Where | What |
| --- | --- |
| `WW_Tools_Lib.bas:322, 354, 385` | `\\USLXA-P-FS01\sabetha\Orders\Orders\...` in `download_order_review`, `download_order_entry`, `download_order_text` (used by Get Documents) |
| `Emails.bas:430` | same path in `TransferFiles` (only called from commented-out code) |
| `Schedule.bas:259, 265` | `J:\Orders\...` (drive dead) |
| `Schedule.bas:409, 419` | `pacdwg.schenckprocess.com` release form links |
| `production-engineering-manager/prodeng-manager.bas:439, 446, 593, 601` | `J:\Orders\...` |
| `sap-tools/Module3_POtext.bas:39, 41` | `\\USLXA-P-FS01\kansas_city\Distributed Information SOURCE\...` |
| `prodeng-manager.bas:907, 2345, 2387`; `sap-tools/BOMCreation.frm:736`, `Module2_BOM.bas:678` | `@schenckprocess.com` email addresses (README says addresses are now `ktron.com`) |

Already on the new path: the `WW_User` constants and `download_production_order`
(`\\cop.hi.corp\fileserver\CFE\CPS\WWQ-FS01\...`).

## Stale, leftover or suspect (candidates for cleanup)

Confidence: **High** = evidence in code, screenshots or the owner's confirmation; **Medium** = strong hint;
**Low** = guess. Nothing here has been removed. Each item needs the owner's yes first.

| # | Item | Evidence | Confidence |
| --- | --- | --- | --- |
| 1 | `Order_Details!I11`/`I13` old release form links (`pacdwg.schenckprocess.com`) and the checksum code that builds them | Old company domain; release forms now live in Windchill | High |
| 2 | `J:\Orders\...` hyperlink on Schedule column B and the `AC` "J-Drive Path" helper | Drive is dead **[owner]**; `AC` is blank for every row | High (replace with Windchill link, pinned) |
| 3 | Schedule column K "Actual Hours" and `K2` | Never written; actual hours are not maintained | High |
| 4 | Released: hidden `J` (Actual Hours), `M1`/`N1` "Average Under/Over Estimate hours", `J2` | Depends on actual hours, so `M1` just shows the estimate per order | High |
| 5 | Query_Results `BL:BV` time-tracking block and its `BT:BV` formulas | No VBA fills `BM:BS`; all zeros | High |
| 6 | Query_Results2 `BH3:BK24` (old PC and ME list) | **[owner]**: hand-typed years ago, stale. No formula reads it | High: clear it |
| 7 | Schedule `AX4:AX42` | Not read by VBA or by the visible conditional formatting (which repeats the same test) | Medium |
| 8 | Order_Details far-right scratch table (2022 row) and the "uniqid" highlight rule on `BK4:BM5` | One 2022 row; nothing in code writes it | Medium |
| 9 | `ChangeOrderForm` drag-and-drop tree and the commented-out attachment code in `Emails.ChangeOrderEmail` | Code is commented out | Medium |
| 10 | Test and dev routines with `Stop` statements or hard-coded personal paths: `collect_boms`, `test_bom_import` (`C:\Users\j.purdon\...`), `cell_validation_using_collection`, `SendProductionTest`, `SendApprovalTest`, `SendDashboardTest`, `SendCertifiedTest` | Obvious from code | High |
| 11 | Duplicate constants in two modules (`Schedule.bas` and `WW_Tools_Lib.bas` both define server, user and password) | Both present | High |
| 12 | `Release_Count` and its output `Query_Results!CJ:DI` (plus `CI`) | **[owner]**: "very likely old stale code used for metrics no longer in use". No VBA in the repo reads the block. `DE1` was simply missed in the sums | High: remove `Release_Count`, its call in `Order_Query`, and the block |
| 13 | The roster has duplicate rows (for example the same person listed twice) | Visible in the Schedule roster; XLOOKUP just takes the first | Low impact |
| 14 | Query_Results2 `BH50:BJ97` (PM and PE list) and `BH101:BK121` (AE and aftermarket sales list) | `BH50` is **still read**, by `BJ47`/`BJ48` for Order_Details `G3`/`H3`. `BH101` is read only by `BJ99`/`BK99 =VLOOKUP(BT3, ...)`, and `BT3` is in the dead time-tracking block, so that lookup is dead | `BH101`: High (clear). `BH50`: replace with the database first (see cleanup plan) |
| 15 | `Query_Results!BG` and `Query_Results2!BG` (`Price`) | Never cleared, never read | High |

## Bugs and quirks found while mapping

1. **Blank history rows on the first Update after opening: confirmed.** `Update_Sched` decides whether to insert a
   `cpe_schedule` row with `If Notes <> "" Or OrdStatus <> CurStat(i)`, but `CurStat` is only filled by a *later*
   loop in the same routine, so it is empty on the first press after the workbook opens and every order passes
   the test. Each session therefore writes one blank-comment row with identical previous and new status per order.
   The owner ran `SELECT engineer, prev_status, new_status, comments, datestamp FROM cpe_schedule WHERE orderno = 1100607510 AND comments = ''`
   and got 12 rows (2026-12-08 to 2026-12-21), all `IN QUEUE -> IN QUEUE`, blank comment, initials NJG, JMP,
   ACP and `njg`. These are the same rows that sit in the hidden Query_Results scratch area (`BZ3:CD17`),
   which is why they are not visible on the normal sheets (those skip blank comments). The code explains the
   rows; it does not explain why several engineers wrote to one order, which is probably people viewing it
   through the initials cell. Fix: compare `M` against `AD` (status before update) directly instead of `CurStat`.
2. **`SendCertifiedEmail` never sets `OthEngType`.** It uses whatever the global held from an earlier
   approval email. For an ME engineer who sends a certified email first in a session, the "other engineer" CC
   list is built from the wrong discipline. **Medium confidence** (code reading only).
3. **Roster lookups with different row limits:** Schedule uses rows 4 to 100, `Query_Results2!BJ1`/`BJ2` use 52 and 55. See Query_Results2.
4. **Positional column access.** All of `Schedule.bas` indexes `Prod_Eng` by position (`Cells(i, 35)`). If `Prod_Eng`
   gains a column anywhere but the end, every index is wrong. The SQL Tables sheet is the reference.
5. **Heavy use of public module-level variables** (`Ord`, `CustName`, `ProdEng`, `EType`, `i`, `j`, `K`,
   `oCon`, `oRs`, ...) shared by `Schedule.bas`, `Emails.bas`, `UserForm1`. A sub that changes `Ord` or `i`
   silently changes the behaviour of the next one. New subs should declare their own variables.
6. **Row caps:** `Update_Sched` loops rows 4 to 50 and the dashboard email stops at row 59; conditional formatting and
   `AX` stop at row 42; sheet totals go to row 500.
7. **SQL is built by string concatenation** and dates are written with `Date`/`Tday` in regional text format.
   Works today with US settings only. New SQL should use `yyyymmdd` literals or `ADODB.Command` parameters.
8. **XLOOKUP dependency** (Excel 2021 or Microsoft 365) for the roster, the title and the user lookup.
9. **`Price` (BG) is never cleared** on either query sheet; see Query_Results.
10. **`WW_Prod_Eng_Names` can hold the same person twice** (visible in the roster), and `Emails.bas` looks up email addresses by initials without `DISTINCT`, so a duplicate row puts the same address twice in a CC line. Adding more rows per person (see the cleanup plan) makes this more likely.
11. **Initials case.** One of the blank rows above is lowercase `njg`. `Order_Query` upper-cases `A2`, `Update_Sched` does not, and `GetOrdComments` compares initials case-sensitively (VBA text comparison is binary by default), so a lowercase row never appears in that engineer's Previous Comments. **Medium confidence** (code reading plus that one row).

## Cleanup plan (proposed; nothing here has been done)

The owner will review, then decide. Grouped by what has to change, safest first.

**A. Sheet only, no VBA, no database (can be done by hand in the workbook)**

1. `Query_Results2`: clear `BH3:BK24`. Delete `BH101:BK121` and `BJ99:BK99` (dead).
2. `Query_Results`: delete the dead time-tracking block `BL:BV`. Keep `CH` (`GetOrdComments` still uses it); `CF` and `CG` are unused.
3. `Schedule`: delete column `AX` (unused); `Released`: remove hidden `J`, `L`, and the `M1`/`N1` statistic (or leave until actual hours exist).
4. Add `DE1 =SUM(DE3:DE5000)` only if the release count block is kept; it will not be if item C1 goes ahead.

**B. Database (`WW_Prod_Eng_Names`)**

1. Add department codes `PM` and `PE` (project managers and project engineers, from the hand-typed `BH50` list) and decide on
   one for aftermarket sales. `ME`, `PC`, `PS`, `AE` already exist. Every current query filters on an explicit
   department, so extra codes do not change existing lists.
2. Remove duplicate rows. Check any person who needs two departments: `Emails.bas` looks addresses up by initials without
   `DISTINCT`, so a person on two rows is copied twice.
3. Look names up for historical orders **without** a `WW_Active = 'Y'` filter, because people leave and old orders still name them.

**C. VBA (each is a small, separate change)**

1. Remove `Release_Count` and the `CJ:DI` block (owner: stale metric).
2. `Order_Details`: replace the `BJ1`, `BJ2`, `BJ47`, `BJ48` XLOOKUPs (and the roster range bug) with one SQL lookup of
   `PC1`, `ME1`, `PM`, `PE` initials in `WW_Prod_Eng_Names`. Needs B1 first for PM and PE names.
3. Approvals from DocTypes (decided above).
4. Fix the history row bug (compare `M` with `AD`); upper-case initials consistently.
5. Clear through column `BG` when loading (or stop selecting `Price`).
6. Old server paths (table above).
7. Delete test routines (cleanup item 10) and the duplicate connection constants.

**D. Pinned:** Windchill folder link replacing the `J:` and `pacdwg` links.

## Conventions for writing new subs against this workbook

- Refer to sheets by code name (`ScheduleWS`, `OrderDetailsWS`, ...), never by tab name, unless the sheet is created at runtime.
- Prefer finding a column by its header (`Application.Match` on `Query_Results` row 2 or the SQL Tables sheet)
  over a hard-coded number, or select explicit field names in SQL instead of `SELECT *`.
- Use `PAC1CPE_CONNECTION_STRING` (`WW_Tools_Lib`) and `get_sql_recordset` / `get_and_paste_sql_query` for new queries; do not add more constants.
- Treat any date of 3 or less as "no date". Some fields also hold `1/1/1990` as bad data; do not use `Apps_Out_0` to decide whether approvals are needed (use DocTypes).
- Statuses are free text in code (`"RELEASED"`, `"WAITING FOR CUSTOMER APPROVAL"`); keep the exact spelling.
- Anything that writes to Windchill or SQL should say so in its name or a confirmation, as the existing `Windchill_Tests` do.

## Open questions for the owner

1. Which department code for aftermarket sales (and do the existing AE and PS rows look right)?
2. Is `Schedule!AX` safe to delete (nothing reads it)?
3. Which order should the cleanup plan run in? Suggested: A (by hand) and C3, C4 first, then B, then C2.
4. Please send a screenshot of the Add_Delete_Entry sheet if you want the add/delete tool documented the same way.
