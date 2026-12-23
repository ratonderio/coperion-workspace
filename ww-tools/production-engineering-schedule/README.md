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

- **Fourth pass (2026-12-22):** the owner sent the data validation list and screenshots of Later_Notes,
  Weekly_Notes and Add_Delete_Entry, decided that every sales contact (including aftermarket) uses department
  `AE`, and asked for Email_Templates to be hidden and Order Count to stay visible. `hide_worksheets` in
  `WW_Tools_Lib.bas` now does both (the only VBA change so far). New sections: Data validation, Later_Notes,
  Weekly_Notes, Add_Delete_Entry and the AddDelete sheets. Corrections: `AddDeleteInfo` is **not** a pure BOM
  leftover (live code uses it), `Query_Results2!BJ99` is not keyed on the dead time block, and columns must be
  cleared rather than deleted (see Cleanup plan, group A).

- **Fifth pass (2026-12-23):** the owner sent a workbook object inventory (sheets, buttons, named ranges), the
  `AddDeleteInfo` formulas and a Dashboards database column export (now `ww-tools/sql-tables-dashboards.md`).
  VBA changed: the unfinished BOM compare code and the Add/Delete helper-sheet dependencies are removed,
  `Workbook_Open` now calls `hide_worksheets` (it never had), Later_Notes fills its Scheduler Notes table, and
  `ShowEmailTemplates` un-hides its sheet first. **None of this VBA has been compiled or run.**

- **Sixth pass (2026-12-23):** the owner imported the fifth-pass VBA, reported that all tests passed, and deleted
  the three Add/Delete helper sheets. VBA changed since (batch 1): approvals come from DocTypes, the blank history
  row and initials case bugs, the certified email's discipline, and the old file server paths.
  The owner tested it: approval checkboxes, history, certified email and the PO text search work.
  Get Documents downloaded, but into the OneDrive Documents folder.
- **Seventh pass (2026-12-23):** Get Documents saves to `Documents\Orders` for the developer account, asks before
  replacing files, and an approval reminder with no recorded date no longer says `12:00:00 AM`.
  **This last change has not been compiled or run.**

Still missing:

- **The three hand-typed tables on Query_Results2** (`BH3:BK24`, `BH50:BJ97`, `BH101:BK121`) are described from the owner's account, not from a screenshot. See the cleanup plan.
- **Hidden columns on Released** (`J`, `L`). `J` is Actual Hours, see below.
- **Tables in other databases** (for example `Dashboards.dbo.wwo_issues`); the export covers PAC1CPE only.
- Dev_Tools, SQL Tables and Full Database Dump are only summarised. The three buttons' macro assignments on
  Later_Notes, Weekly_Notes and Add_Delete_Entry are matched to subs by name and comments, because button
  assignments are not in the VBA export.

The screenshots themselves are not committed because they contain real customer names, order numbers and
employee names and emails. The layouts below are transcribed from them.

## Sheets at a glance

`Workbook_Open` hides the sheets marked Yes for everyone except the developer (`jpurdon` or `purdon-jos`), who can
use `hide_worksheets` / `unhide_worksheets` by hand. The VBA refers to sheets by code name (for example `ScheduleWS`), not tab name. Code names that were
matched to a tab only by similarity of name are **[inferred]**.

| Tab | Code name | Role | Hidden by `hide_worksheets`? |
| --- | --- | --- | --- |
| Schedule | `ScheduleWS` | **Main sheet.** One engineer's open orders. Also holds helper cells (right of the visible area). | No |
| Released | `ReleasedWS` | The same engineer's released orders for the current year, with LATE/OK and on-time statistics. Orange sheet background. | No |
| Order_Details | `OrderDetailsWS` | Look up one order by number: people, dates, statuses, line items, comment history. | No |
| Query_Results | `QueryResultsWS` | Scratch area: raw `Prod_Eng` rows for the schedule, plus comment and release-count scratch. | Yes |
| Query_Results2 | `QueryResults2WS` | Scratch area: raw `Prod_Eng` rows for one order, plus the AE contact list. | Yes |
| Later_Notes | `LaterNotesWS` | Add a note to a released order; read all notes for an order. See "Later_Notes sheet". | No |
| Weekly_Notes | `WeeklyNotesWS` | This week's notes, used by the dashboard email. See "Weekly_Notes sheet". | No |
| Add_Delete_Entry | `AddDeleteEntryWS` | Add/delete (revision) tracking. Red tab. See "Add_Delete_Entry sheet". | No |
| AddDeleteInfo, AddDeleteSupplement, AddDeleteKPIs | `AddDeleteInfoWS`, `AddDeleteSupplementWS`, `AddDeleteKPIsWS` | **Deleted** by the owner on 2026-12-23 (see "Add_Delete_Entry sheet"). |
| Full Database Dump | `FullDatabaseDumpWS` | Scratch: six tables for one order, side by side (see Order_Details). | Yes |
| SQL Tables, Dev_Tools | `SQL_TablesWS`, `DevToolsWS` | Developer utilities (table/column dictionary, dropdowns). | Dev_Tools |
| Update Descriptions | `SAP_DescriptionsUpdateWS` | SAP material description updater (`get_sap_object`). | Yes |
| Email_Templates | `EmailTemplatesWS` **[owner]** (`EmailTemplates.bas` itself still finds it by tab name and creates it if missing) | Email wording read by `EmailTemplates.bas`; created on first use. Meant to be edited in place, so use right-click, Unhide to edit it. | **Yes** (since 2026-12-22) |
| Order Count | `OrderCountWS` **[owner]** | KPI report (`GetOrderCount`), reads `B3`/`B4`, writes `B6:C8`. | No: `hide_worksheets` now explicitly makes it visible (also un-hides it if it was very hidden) |

## How data flows

```
Workbook_Open (ThisWorkbook.doccls)
  hide_worksheets (skipped for the developer account)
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
| H | 8 | Scheduled Approvals Out | Apps_Out_0 (col 41), only for orders that need approvals and only if later than 1/1/1990 | Blank when the date is missing or bad. |
| I | 9 | Scheduled Release | PC_Rel_F (col 50) or ME_Rel_F (col 51) | The forecast ("final") release date. |
| J | 10 | Estimated Hours | PC_Est + PC_CO_Est (cols 25+26) or ME_Est + ME_CO_Est (cols 27+28), summed over the order's lines | |
| K | 11 | Actual Hours | nothing | Never written. Actual hours are not maintained (README). |
| L | 12 | Order Content | `[Line] first 40 chars of Description`, one per line, joined with line feeds | |
| M | 13 | Status | PC_Status (col 35) or ME_Status (col 36) | Editable. Valid values listed in `Z4:Z12` (below). |
| N | 14 | New Comments | nothing | Typed by the engineer; saved by `Update_Sched`. Quotes and line feeds are replaced with spaces; max 254 characters stored. |
| O | 15 | Previous Comments | `GetOrdComments` | `[mm/dd/yy] comment`, only this engineer's non-blank comments, joined with line feeds. |
| P | 16 | Approvals Received | a checkbox shape | Linked cell is `P<row>`. Ticked when PC_Apps_Back / ME_Apps_Back is a real date. Created when DocTypes contains an `A` (`RequiresApprovals` in `Schedule.bas`; `N/A` does not count). Clicking runs `UpdateAppsBackDate`, which opens `UserForm1`. Each checkbox is named with its row number, which is how the form finds its row (`Application.Caller`). |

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
The inventory also showed a rule on the since deleted AddDeleteSupplement sheet.
Weekly_Notes and Later_Notes only apply cell borders.

## Buttons, shapes and named ranges **[owner]**

From a workbook object inventory (2026-12-23). The inventory does not include the macro assigned to each shape;
run a loop over `ws.Shapes` printing `shp.OnAction` to get that. Sheets not listed have no shapes.

| Sheet | Shapes (cell) |
| --- | --- |
| Schedule | `update_button` (E1), `update_status_button` (M1), approval checkboxes created by `Order_Query` in column P |
| Later_Notes | Button 2 "Store Notes" (C2), Button 1 "Get All Notes By Order" (C17) |
| Weekly_Notes | Rounded Rectangle 1 "Get Notes" (E2), Rounded Rectangle 3 "Send Email" (G2) |
| Order_Details | Run Query (E1), Get Documents (K1) |
| Add_Delete_Entry | Get Order Info (C1), Line Items Listbox (A3), Insert Add Delete (H1), Update Production Transmittal (H7), Get Order History (P2), Button 19 = Clear Local Cache (P7), plus 11 hover comments |
| AddDeleteSupplement (deleted since) | Button 4 (M2), Button 5 (Z2), Button 6 (Z5): BOM-era buttons |
| Query_Results2 | Button 1 "Update AE" (BP4) |
| Order Count | `btnGetOrderCount` (A10) |

Workbook names: `OrderDetailsOrderNumber` = `Order_Details!B3`, `OrderDetailsCustomerName` = `Order_Details!C3`,
`add_del_*` = the Add_Delete_Entry input cells (`A1`, `B1`, `B2`, `G2:G8`), and `FullOrderNumber` =
`AddDeleteInfo!C1`. No VBA refers to any of them by name. `_xlfn.XLOOKUP` is the hidden entry Excel keeps for newer
functions and is normal. Released has an autofilter on `B3:O382` and a print area of only `A1:O36`, so printing
misses anything below row 36.

## Data validation **[owner]**

Listed by the owner with a `ListDataValidation` macro (2026-12-22). Type 3 is a list; type 0 is "input message
only" (a hover note, no restriction).

| Sheet | Cells | Type | Source | Meaning |
| --- | --- | --- | --- | --- |
| Schedule | `M4:M42` | list | `=$Z$4:$Z$12` | Status dropdown. **Only rows 4 to 42.** `Update_Sched` reads rows 4 to 50, so rows 43 to 50 have no dropdown (and no conditional formatting). |
| Schedule | `Z3` | list | `=Later_Notes!$N$1:$N$2` | "Filter By Year?" Yes/No. **Depends on `Later_Notes!N1:N2`: do not clear those two cells.** |
| Schedule | `L15`, `O6` | hover note only | none | A message on single data cells. Looks like a leftover. |
| Later_Notes | `B17` | list | `=$N$1:$N$2` | "Filter By <initials>?" Yes/No (see below). |
| Weekly_Notes | `E27` | hover note only | none | A stray message in an empty area. Leftover. |
| SQL Tables | `Z1` | list | `test1,test2,test3` | Test leftover. |
| Add_Delete_Entry | `G4` | list | `=$A$12:$A$14` | Action performed: ADD, DELETE, NOTE. |
| Add_Delete_Entry | `G8` | list | `=$D$12:$D$16` | Reason code with its text, for example "E001: Production Engineering Error". |
| Add_Delete_Entry | `B7` | hover note only | none | The "hover over any cell with a red triangle" help sits on these cells. |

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
| BH1:BJ2, BH47:BJ48 | `BH1 =P3` (PC1), `BH2 =R3` (ME1), `BH47 =T3` (PM), `BH48 =U3` (PE), taken from the first line of the order. `BJ1 =XLOOKUP(BH1, Schedule!AE4:AE52, Schedule!AF4:AF52, "")`, `BJ2` the same with rows 4 to 55 (so the name, in `WW_Name` format, comes from the Schedule roster). `BJ47` and `BJ48` look up in **`BH50:BH97` to `BJ50:BJ97`**, a table not shown in any screenshot. `BJ99`/`BK99 =VLOOKUP(BT3, BH101:BK121, 3 or 4, FALSE)` read a third table (the hand-typed AE and aftermarket sales list). `Order_Details` reads `BJ1`, `BJ2`, `BJ47`, `BJ48` only, so `BJ99:BK99` are read by nothing. (`BT3` here is on Query_Results2, not the time-tracking block that lives on Query_Results.) **The roster ranges stop at row 52 and 55 here but row 100 on Schedule; if the roster grows past about 50 rows, the designer names silently come back blank.** | **[formula]** |
| BR:BS | AE (application engineer) Name and Email, rows 4 to 21 (so at most 18 AEs). `BR4 =BW4 & " " & BX4` (first and last name), `BS4 =BY4`. Used by `FindEmailToPerson` to turn the SAP "project responsible" name into a CC address. | **[formula]** |
| BU:CB, rows 4+ | AE rows from SQL (`WW_Prod_Eng_Names` where department is AE): the same seven fields (`BU:CA`), with `CB` a username formula **[inferred]**. Filled by `get_ae_users` (the "Update AE" button near BQ). |

## Later_Notes sheet **[shot]**, **[code]**

Two jobs on one sheet. Blue-grey background, title "Notes After Release" in `A1`.

| Cells | Content |
| --- | --- |
| `B4`, `C4` | Order number and the note text (a large merged box). The **Store Notes** button runs `LaterNotes` (`Schedule.bas`). **[inferred]** button |
| `LaterNotes` | Inserts one `cpe_schedule` row: engineer = `Schedule!A2`, previous and new status both `RELEASED`, comment = `C4` with quotes and line feeds turned into spaces and cut to **254 characters**, date = `Date$`. Does nothing if the order is 0. |
| `B16:B17` | "Filter By <initials>?" label and a Yes/No dropdown at `B17` (`=$N$1:$N$2`). **`N1:N2` also feeds `Schedule!Z3`.** |
| **Get All Notes By Order** | Runs `Notes_By_Order`. Reads the engineer initials from `A20` and the order number from `B20` (both formulas, `A20` shows the active engineer in muted text). If `B17` is Yes: only that engineer's rows for the order; otherwise every row with a non-blank comment. Clears `C20:GF500000` and pastes five columns at `C20`: Comments, Engineer, Date Stamp, Previous Status, New Status. Header row is 19. |
| `O19:P19` "Date Stamp", "Scheduler Notes" | Wanted **[owner]**. It was always blank because the code pasted an already used-up recordset. `Notes_By_Order` now runs a second query: `datestamp, comments` from `cpe_scheduling` for the order, non-blank only, oldest first, at `O20`. That these comments are what "Scheduler Notes" means is **[inferred]**; scheduling records have revisions (`revno`), so a comment can repeat. **Untested.** |

## Weekly_Notes sheet **[shot]**, **[code]**

Grey sheet titled "Notes by Date". Used by the Dashboard email (`Emails.bas`).

| Cells | Content |
| --- | --- |
| `C3` | Engineer name (shows "Joey Purdon"), as intended **[owner]**. The dashboard email reads it into a placeholder called `{WeekLabel}` (`Emails.bas:757`); the default subject is `Dashboard: {WeekLabel} ({StartDate} - {EndDate})`, which reads correctly with a name. Only the placeholder's name is misleading. |
| `C5` | "# of days" (7). The query covers today minus `C5` days up to today. |
| **Get Notes** | Runs `WeeklyNotes`. Queries `cpe_schedule` for this engineer and date range into the hidden helper columns `AA:AC` (date, order, comment) then `FindCustName` fills `AD` (customer). It then groups by order into the visible table: `D` Order #, `E` Customer Name, `F` Date, `G` Comments (bullet character in front), header row 8, data from row 9. |
| **Send Email** | Builds the Dashboard email from the visible table (`Emails.bas` around lines 724 to 757). **[inferred]** button |

## Add_Delete_Entry sheet and the AddDelete helper sheets **[shot]**, **[code]**

The Add/Delete entry tool records revisions to a production release (what changed, why) in `Order_KPI`, and
can write the next revision line onto the release form. **The owner says it is still used for Add/Delete metrics.**

Add_Delete_Entry layout (dark blue form on top, reference lists below, history table far right):

| Cells | Content |
| --- | --- |
| `A1`, `B1` | Engineer initials (`JMP`) and today's date. |
| `B2` | Order number. The **Get Order Info** button runs `get_all_add_delete_order_information` (or `reset_add_delete_form`, which also resets the form). **[inferred]** button. It fills Full Database Dump with six queries and then the line item list box. |
| `A3:D8` | The line-items list box ("10: V383639.B21 - Update Mechanical and Electrical drawing" and so on). Selecting items writes the line numbers to `G3`. |
| `G2` | Revision letter (default `A`). |
| `G3` | Lines affected (set by the list box, or typed). |
| `G4` | Action performed: ADD, DELETE, NOTE (dropdown). The screenshot does not show the label; rows 4 to 6 are probably collapsed. **[inferred]** |
| `G5`, `G6` | Quantity and material number (used for ADD/DELETE of a part). **[inferred]** |
| `G7` | Description (single quotes doubled before the INSERT). |
| `G8` | Reason code (dropdown); only the first four characters (`E001`) are stored. |
| `A11:D16` | Reference lists: actions in `A12:A14`, reason codes in `C12:C16` and `D12:D16`. Reason codes: E001 Production Engineering Error, E002 Internal Change Order, E003 Customer Change Order, E004 Other, E005 R&D Design Error. |
| **Insert Add/Delete Entry** | `insert_add_delete`: skips the insert if a row with the same order, revision and description already exists (`is_duplicate`), else INSERTs into `Order_KPI`. |
| **Update Production Transmittal** | `update_production_release_button_click`, which calls `update_production_release_add_delete(B2, Schedule!AJ2)`; `AJ2` is the active engineer's ENG TYPE (PC or ME). It downloads the order's production release form (`<order>ER` for PC, `<order>MR` for ME) to the local cache, adds the next revision letter, today's date, `G3`, `G7` and the reason code (`Cover_Sheet`, first free row from row 18 down), and saves it as `<form>_REV_<letter>` (same format, so `.xlsm`). The new workbook is left open. It does **not** check anything back in to Windchill; that is the natural next feature for `WindchillObject`. The next letter comes from a plain string comparison of column `A`. |
| **Get Order History** | `get_order_add_deletes`: pastes all `Order_KPI` rows for the order (newest revision first) at `R10` and reports the latest revision (`AB10`). |
| **Clear Local Cache** | `clear_cache_button_press`: deletes **every** file in the local tools cache folder (`...\WW_Tools\Tools Cache`) except `Open.XLS`, `Parts.XLS` and `Shipped.XLS`, shows a message, then lists what is left in `AddDeleteSupplement!AA`. |
| `R10:AF` | History table = the 15 `Order_KPI` columns: `R` KPI_ID, `S` order, `T` date, `U` engineer, `V` lines affected, `W` description, `X` reason code, `Y` action, `Z` material, `AA` quantity, `AB` revision, `AC` ad_active, `AD` eng_complete, `AE` manufacturing_eng_complete, `AF` production_complete. `AC:AF` hold Y/N flags that this workbook never writes (its INSERT names ten columns), so they come from database defaults or another tool. |

### The three helper sheets (deleted)

`AddDeleteInfo!B3:B300` held `=IF('Full Database Dump'!K3 = "", "", K3 & ": " & L3 & " - " & M3)` **[owner]**, the
source of the list box. The owner deleted all three sheets on 2026-12-23 after testing the VBA that stopped using them:

- `fill_listbox_items` builds the same strings straight from Full Database Dump `K:M`.
- `is_duplicate` counts matching `Order_KPI` rows instead of pasting them to `AddDeleteInfo!AA1`. It is **used**,
  by Insert Add/Delete Entry, so it stays.
- The Clear Local Cache button no longer lists the remaining files onto `AddDeleteSupplement`.
- Removed as unfinished BOM comparison work: `CompareBOMs`, `color_code_diff_bom`, `get_yearly_eng_orders`,
  `get_yearly_engineering_orders`, `collect_boms`, `testgetbom`, `get_BOM` and its three SAP table helpers,
  `test_bom_import`, `import_bom_from_workbook`, `test_get_sql_recordset`, `check_cache`, `check_cache_button_press`.
- `AddDeleteKPIs` holds an old list pulled from `Prod_Eng`; a formula search for it finds nothing **[owner]**.

If a `FullOrderNumber` name is still listed in Formulas, Name Manager it now points nowhere and can be deleted.

The reason code table on Add_Delete_Entry (`A11:D16`) is live and is not part of any of this.

Note: `is_duplicate` also refreshes the history table (with its message box) before the insert, so the history
shown after an insert does not include the new row until Get Order History is pressed. The list box shape is named
"Line Items Listbox" but code also calls it "List Box 16"; it works, so Excel evidently still resolves the old name.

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
  Documents land in `<order> - <customer>\` under the user's Documents folder (redirected to OneDrive where that is
  set up). The developer account (`jpurdon` / `purdon-jos`) uses `%USERPROFILE%\Documents\Orders` instead
  **[owner]**. An existing folder that starts with the order number is reused. When files already exist, the first
  clash asks once: keep all (new copies are numbered `(2)`, existing files untouched), overwrite all, or ask
  about each file. Release forms are fetched into `%TEMP%\WW_Tools_Download\` first. The Add/Delete download to
  the tools cache still overwrites.
- Release form names: customer `<order>E`, production `<order>ER` for PC; `<order>M` / `<order>MR` for ME.
  Confirmed by the owner (E/ER and M/MR).
  See `windchill/usage-in-ww-tools.md`.
- `Order_Details!I11`, `I13` (old `pacdwg.schenckprocess.com` links) and the Schedule column B `J:\Orders` link are
  both dead or obsolete. The replacement is a link to the order's Windchill folder
  (`WindchillObject.GetFolderUrlByOrderNumber`). **Pinned by the owner: needs some programming, later.**

## Decided changes (agreed with the owner)

1. **Approvals required comes from DocTypes, not from a date. Done (tested).** `Apps_Out_0` holds bad data for
   some orders (for example `1/1/1990`, "a quirk of bad DB data entry" **[owner]**), so `Order_Query` now creates
   the Approvals Received checkbox when DocTypes contains an `A`. When the date is missing or bad, column H stays
   blank and the checkbox is still created **[owner]**. `Order_Details` still just displays the dates.
2. **Windchill folder link** replaces the `J:\Orders` and `pacdwg` links (pinned, see above).
3. **Old server paths. Done (tested)** for Get Documents and the PO text search (below).

## Old server paths **[owner]**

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
| `Schedule.bas:259, 265` | `J:\Orders\...` (drive dead) |
| `Schedule.bas:409, 419` | `pacdwg.schenckprocess.com` release form links |
| `production-engineering-manager/prodeng-manager.bas:439, 446, 593, 601` | `J:\Orders\...` |
| `prodeng-manager.bas:907, 2345, 2387`; `sap-tools/BOMCreation.frm:736`, `Module2_BOM.bas:678` | `@schenckprocess.com` email addresses (README says addresses are now `ktron.com`) |

Already on the new path: the `WW_User` constants and `download_production_order`
(`\\cop.hi.corp\fileserver\CFE\CPS\WWQ-FS01\...`). Fixed in batch 1 (tested): the three Get Documents
downloads and `TransferFiles` now use `SABETHA_ORDERS_PATH` (`WW_Tools_Lib.bas`), and the two PO text search
databases in `sap-tools/Module3_POtext.bas` use the new `FS01` path.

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
| 14 | Query_Results2 `BH50:BJ97` (PM and PE list) and `BH101:BK121` (AE and aftermarket sales list) | `BH50` is **still read**, by `BJ47`/`BJ48` for Order_Details `G3`/`H3`. `BH101` is read only by `BJ99`/`BK99`, which nothing reads. **[owner]**: all sales contacts are department `AE`, which the SQL AE list (`BU:CB`) already supplies | `BH101`: High (clear). `BH50`: replace with the database first (cleanup plan B1, C2) |
| 15 | `Query_Results!BG` and `Query_Results2!BG` (`Price`) | Never cleared, never read | High |
| 16 | `AddDeleteInfo`, `AddDeleteSupplement`, `AddDeleteKPIs` sheets | The BOM code and every VBA dependency were removed, then the sheets were deleted | **Done** |
| 17 | Released print area `A1:O36` | Rows below 36 do not print | Medium |
| 18 | `SQL Tables` sheet is not in `hide_worksheets` | A developer utility that every user still sees | Low: ask the owner |
| 19 | Data validation leftovers: `Schedule!L15`, `O6`, `Weekly_Notes!E27`, `SQL Tables!Z1` | Hover notes in odd places and a `test1,test2,test3` list | Medium |

## Bugs and quirks found while mapping

1. **Fixed (tested). Blank history rows on the first Update after opening (confirmed).** `Update_Sched` decides whether to insert a
   `cpe_schedule` row with `If Notes <> "" Or OrdStatus <> CurStat(i)`, but `CurStat` is only filled by a *later*
   loop in the same routine, so it is empty on the first press after the workbook opens and every order passes
   the test. Each session therefore writes one blank-comment row with identical previous and new status per order.
   The owner ran `SELECT engineer, prev_status, new_status, comments, datestamp FROM cpe_schedule WHERE orderno = 1100607510 AND comments = ''`
   and got 12 rows (2026-12-08 to 2026-12-21), all `IN QUEUE -> IN QUEUE`, blank comment, initials NJG, JMP,
   ACP and `njg`. These are the same rows that sit in the hidden Query_Results scratch area (`BZ3:CD17`),
   which is why they are not visible on the normal sheets (those skip blank comments). The code explains the
   rows; it does not explain why several engineers wrote to one order, which is probably people viewing it
   through the initials cell. The fix compares `M` against `AD` (status before update) instead of `CurStat`. Rows already written stay in the table.
2. **Fixed (tested). `SendCertifiedEmail` never set `OthEngType`.** It used whatever the global held from an earlier
   approval email. For an ME engineer who sent a certified email first in a session, the "other engineer" CC
   list was built from the wrong discipline. **Medium confidence** (code reading only).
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
11. **Fixed. Initials case.** One of the blank rows above is lowercase `njg`. `Order_Query` upper-cases `A2`, `Update_Sched` does not, and `GetOrdComments` compares initials case-sensitively (VBA text comparison is binary by default), so a lowercase row never appeared in that engineer's Previous Comments. Initials are now upper-cased when written and compared without case.
12. **Fixed (untested). Approval reminder with no sent date.** The email said the approvals were last sent on
    `12:00:00 AM` when `BA` was blank. It now drops the date ("I last sent."), and also treats `1/1/1990` as no date.

## Cleanup plan

Grouped by what has to change, safest first.

**A. Sheet only, no VBA, no database (done by hand in the workbook)**

Three rules before touching anything:

1. **Clear contents; do not delete columns or rows** on any sheet the code addresses by position (Schedule,
   Released, Query_Results, Query_Results2, Order_Details, Full Database Dump). Excel adjusts *formulas* when a
   column is deleted but VBA's `Cells(r, 54)` and `"BA"` constants do not move. Example: `Schedule!BA` and `BB`
   are written by code, and deleting `AX` would shift them.
2. **Look for readers first**: Ctrl+F, Look in "Formulas", Within "Workbook", search for the sheet name and
   address; also check Formulas, Name Manager. The code search covers VBA only.
3. Work on a copy of the workbook.

| # | Do | Why it is safe, and the check |
| --- | --- | --- |
| A1 | `Query_Results2!BH3:BK24`: clear | Hand-typed stale PC/ME list. No reader. |
| A2 | `Query_Results2!BH101:BK121` and `BJ99:BK99`: clear. **First** compare the names in `BH101:BK121` with `Update AE` output (`BU:CB`) and add anyone missing to `WW_Prod_Eng_Names` as department `AE` | Nothing reads them. The comparison makes sure the old list holds no one the database lacks. |
| A3 | `Query_Results!BL:BV`: clear (and `BT1:BV1`). **Query_Results, not Query_Results2**: Query_Results2 has the live AE list in `BU:CB`, the same letters | No VBA fills `BM:BS`. Check Trace Dependents on `BT1:BV1` before clearing. Keep `CF:CH`. |
| A4 | `Schedule!AX4:AX42`: clear the formulas, keep the column | Not read by VBA; the conditional formatting repeats its test. Check that the rule on `P4:P42` uses `BA`, not `AX`. |
| A5 | Data validation leftovers: `Schedule!L15`, `Schedule!O6`, `Weekly_Notes!E27`, `SQL Tables!Z1`: Data, Data Validation, Clear All | Hover notes and a test list. Do **not** touch `Later_Notes!N1:N2` (feeds two dropdowns). |
| A6 | Optional: extend `Schedule!M43:M50` dropdown and the conditional formatting from row 42 to row 50 | `Update_Sched` handles rows 4 to 50. |
| A7 | `Released`: clear hidden column `J` and the `M1`/`N1` averages; keep the columns | Actual hours are not maintained. Skip if you plan to start tracking them. |
| A8 | **Done:** deleted `AddDeleteInfo`, `AddDeleteSupplement`, `AddDeleteKPIs` | Imported and tested first. |

Wait until the matching VBA change (group C) before clearing: `Query_Results!CJ:DI` and `CI` (`Release_Count` refills
them on every Update), and `Query_Results!BG` and `Query_Results2!BG` (every query refills them).

**B. Database (`WW_Prod_Eng_Names`)**

1. Add department codes `PM` and `PE` (project managers and project engineers, from the hand-typed `BH50` list). Aftermarket sales
   are `AE` too **[owner]**, so no new code for them. `ME`, `PC`, `PS`, `AE` already exist. Every current query filters on an explicit
   department, so extra codes do not change existing lists.
2. Remove duplicate rows. Check any person who needs two departments: `Emails.bas` looks addresses up by initials without
   `DISTINCT`, so a person on two rows is copied twice.
3. Look names up for historical orders **without** a `WW_Active = 'Y'` filter, because people leave and old orders still name them.

**C. VBA (each is a small, separate change)**

1. Remove `Release_Count` and the `CJ:DI` block (owner: stale metric).
2. `Order_Details`: replace the `BJ1`, `BJ2`, `BJ47`, `BJ48` XLOOKUPs (and the roster range bug) with one SQL lookup of
   `PC1`, `ME1`, `PM`, `PE` initials in `WW_Prod_Eng_Names`. Needs B1 first for PM and PE names.
3. **Done (tested):** approvals from DocTypes.
4. **Done (tested):** history row bug and initials case; also the certified email discipline.
5. Clear through column `BG` when loading (or stop selecting `Price`).
6. **Done (tested):** old server paths, except the `J:` and `pacdwg` links (group D).
7. Delete test routines (cleanup item 10) and the duplicate connection constants.
8. **Done (tested):** removed the BOM compare code and the Add/Delete helper-sheet dependencies.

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

1. Should the `SQL Tables` sheet be hidden from users like Dev_Tools?
2. Run the `OnAction` loop (see "Buttons, shapes and named ranges") so the button-to-macro matches stop being guesses.
3. Are the `cpe_scheduling.comments` values what you mean by "Scheduler Notes"?
4. Would `Dashboards.dbo.[AD User XREF]` be a better source for the username conversion in `Workbook_Open`? Its contents have not been looked at.
