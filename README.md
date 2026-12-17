# Coperion Workspace

A personal workspace for version controlling and modernizing the engineering
tooling I build and maintain at work. The repository is named "Coperion" because
that was the company name when it was created. The company has since been renamed
again (now K-Tron), but the repo name is unchanged.

The original goal was to put the VBA behind our most heavily used Excel
workbooks under version control. It has grown into a place to experiment with
newer approaches (for example Windchill OData) as these tools are modernized.

## Repository layout

```
coperion-workspace/
├── windchill/   OData metadata for Windchill (XML + odata.json)
└── ww-tools/    Exported VBA workbooks, one folder per tool
    ├── order-review/
    ├── production-engineering-manager/
    ├── production-engineering-schedule/
    ├── production-order-entry/
    ├── scheduler-status/
    ├── scheduling-tool/
    └── sap-tools/
```

### `windchill/`

XML metadata documents (one per Windchill domain, e.g. `DocMgmt.xml`,
`ChangeMgmt.xml`, `ProdMgmt.xml`) plus `odata.json`, used as reference while
working with Windchill's OData API.

### `ww-tools/`

Each folder holds the exported VBA for one workbook: standard modules (`.bas`),
class modules (`.cls`), forms (`.frm` with its `.frx`) and sheet/workbook code
(`.doccls`). The workbooks themselves (`.xlsm`/`.docm`) are not stored here.
They live on the network drive (see Network paths), and `.gitignore` keeps them
out of the repo. Worksheet modules with no code are not exported either.

Keep each `.frm` and `.frx` together. A form imported without its `.frx` loses
its control layout and images.

| Tool | Purpose |
| --- | --- |
| `order-review` | Order review forms (EE and ME). Mostly saves a copy of the completed form to the appropriate network folder. |
| `production-engineering-manager` | "Front end" for manually updating SQL fields used for tracking. Overlaps with some functionality in the production engineering schedule. |
| `production-engineering-schedule` | Each engineer's personal schedule. Includes the approval and certified date dashboard, order comments, scripts that generate email templates, scripts that download associated order files, and add/delete entry and history. |
| `production-order-entry` | Entry of new orders and assignment to engineers, plus change orders and their emails. This is where orders are inserted into the `Prod_Eng` SQL table. |
| `scheduler-status` | What orders each scheduler has, with comments and associated dates. |
| `scheduling-tool` | Used by schedulers to email the engineering manager their intended schedule for new orders and announce that orders need assignment. |
| `sap-tools` | Creating BOMs and new part numbers in SAP, plus searching SQL databases that replicate SAP data for easier retrieval. |

## How the tools fit together

1. Sales sends an order and an **order review** is completed. The review is
   saved to a network drive.
2. The **schedulers** build a schedule for the order and generate an order
   announcement PDF using the **scheduling tool**, which goes to the
   engineering manager.
3. The engineering manager uses **production order entry** to assign the order
   to engineers and insert it into the `Prod_Eng` database for tracking.
4. Engineers manage their own work in the **production engineering schedule**
   (status, approvals, certified/release dates, comments, add/deletes).
5. **Scheduler status** gives schedulers visibility into their orders, and the
   **SAP tools** support the BOM and part number work throughout.

## Status and direction

Read this before proposing large refactors.

- These workbooks are being phased out. The company is moving to Monday (monday.com) as the single
  tool for everything, and IT is leading that implementation. The repo owner's involvement is not settled. The timeline is
  "the next few weeks" as of December 2026 and is not firm. Treat new work here as maintenance
  and as a record of how the numbers are defined, not as a long-lived investment.
- `production-engineering-manager` is on the chopping block. It is rarely used and adds noise.
  Its only remaining purpose is a sheet that can update any `Prod_Eng` field by hand. Do not build
  new features on it, and do not copy its patterns.
- Actual hours (the `cpe_time` table that `production-engineering-manager` reads) have not been
  filled in for a long time. Do not use them for reporting or for estimate versus actual
  comparisons. Estimated hours (`PC_Est`, `ME_Est`) are the only usable hours data.
- Because the data will be re-created in another system, writing down what the data means
  (below) matters more than polishing the VBA. Nobody outside this repo knows these quirks.

## Working with the VBA

- Edit the code in the repo, then update the live workbook: download the repo
  as a zip, delete the changed modules in the workbook's VBA project, import
  the matching files from the zip, and save over the file on the network drive.
  Archive the previous version in the archive folder first.
- The VBA editor and Rubberduck add `Attribute` header lines when exporting.
  If code is edited in the workbook instead, re-export it back into
  `ww-tools/<tool>/` so the repo does not fall behind.
- `.doccls` files hold sheet and `ThisWorkbook` code. These cannot be imported
  as new modules; paste their code into the existing sheet module instead.
- Some modules require references (e.g. Microsoft ActiveX Data Objects 6.1,
  Microsoft VBScript Regular Expressions, Scripting Runtime, Outlook, and the
  SAP GUI Scripting library).
- Some exported files use a legacy Windows-1252 encoding rather than UTF-8
  (for example `Emails.bas`), so use tooling that preserves encoding.
- Exports from the VBA editor use CRLF line endings; the repo copies are LF.
  Whitespace-only differences of this kind are not real changes.

## Network paths

The shared files now live on a consolidated file server that is mapped as `I:`
(`I:` = `\\cop.hi.corp\fileserver\CFE\CPS`). Several shares that used to be
separate servers are now folders under it, for example:

| Old UNC | New location |
| --- | --- |
| `\\uswwq-p-fs01.cps.local` | `I:\WWQ-FS01` (`\\cop.hi.corp\fileserver\CFE\CPS\WWQ-FS01`) |

The old UNC paths still resolve to the same place, so the old names found in
the code (`\\uswwq-p-fs01.cps.local\...`, `\\USWWQ-P-FS01\...`) keep working for
now. This looks like redirection set up by IT, not a permanent guarantee. When
a path stops working, check here first. Prefer the UNC form over the `I:`
letter in code, because drive letters are mapped per user.

## Windows usernames and the schedule login

The production engineering schedule identifies the engineer from the Windows username
(`Environ$("Username")`), which `Workbook_Open` matches against `WW_Name` in
`WW_Prod_Eng_Names`. `WW_Name` is in the `lastname-firstthree` format (`purdon-jos`).

Some accounts now log in as first initial plus last name (`jpurdon`) instead. IT is still
investigating why. `Workbook_Open` handles both:

1. It looks the username up as-is (worksheet cell `AE3`, keyed on `AF3`).
2. If that returns `N/A`, it converts each active ME/PC `WW_Name` to the login format (first
   letter after the last `-`, followed by everything before it) and looks for exactly one match.
   If found, that `WW_Name` is put in `AF3` and the lookup runs again.
3. If the user still cannot be found, or two names map to the same login (for example
   `purdon-jos` and `purdon-jim`), a message is shown and no orders are loaded.

Other code that matches on the username (for example `scheduling-tool.bas`, and the developer
account check in `WW_Tools_Lib.bas`) has not been changed and still only understands the
`lastname-firstthree` format.

## Editable email templates

Emails in the production engineering schedule are moving from hardcoded HTML to a
worksheet, `Email_Templates`, in the schedule workbook, so the wording can be changed
without touching VBA. The sheet is created automatically the first time an email that
uses it is built. `EmailTemplates.bas` holds the loader, the built-in default wording
(used to create the sheet, to add any email missing from it, and by the restore macros)
and the sheet layout.

- One Subject row and several Body rows per email (column A = email, B = part, C = HTML).
  Body rows are joined in order; use `<BR>` for a visible line break.
- Placeholders are plain text, e.g. `{OrderNumber}`; optional blocks are wrapped in
  `[[IF Reminder]] ... [[/IF]]`. Each email's placeholders are listed on the sheet.
- Emails on the sheet: Approval, Certified, Production Release, Change Order and Dashboard. For the
  dashboard, the two order lists are still generated in code (`{ThisWeek}`, `{NextWeek}`); the
  greeting, headings and the Travel/PTO, Concerns and Crisis sections are editable.
- Known limitation: VBA-created emails need classic Outlook. The new Outlook does not
  support VBA/COM automation.

## Email addresses

Addresses are now `first.last@ktron.com`. The old shared engineering clerk mailbox
(`fpm_PAC_EngineeringClerk`) has been retired. Anything that used to go to the
clerks now goes to `orderdashboard2@coperion.com`. It is defined once as
`ENGINEERING_CLERK_EMAIL` in `Schedule.bas` and in the order entry module, so any
future change is a one line edit per workbook. Some addresses also come from the `WW_Prod_Eng_Names` SQL table
(`WW_Email`), which is outside this repo.

The production release email (`SendProductionEmail` in `Emails.bas`) goes to Matt and Carl in the manufacturing
engineering group and copies Brian and the production scheduler on the order. The scheduler is not read from SAP:
`Prod_Eng.Scheduler` holds the scheduler's initials, and `LookupSchedulerEmail` maps them to `WW_Email` in
`WW_Prod_Eng_Names`. If the order has no scheduler (or `N/A`), nobody extra is copied.

Anything that goes to the customer (the approval and certified emails, both built through
`FindEmailToPerson`) also copies the sales rep. The rep's name comes from the SAP VA03 header,
"Additional data B" tab, field `ZZKFM_NAM` (next to the Application Engineer field `ZZPJB_NAM`). SAP
only gives a name, so `RepNameToEmail` builds the address as `firstname.lastname@ktron.com`
(accepting "First Last" or "Last, First"). That is an assumption that is wrong for some reps, so check
the CC line before sending. There is no rep email table anywhere to look it up in.

## `Prod_Eng` data notes and KPI definitions

Everything here was confirmed against the VBA in this repo or stated by the repo owner, except
where it says "assumed".

### How `Prod_Eng` is shaped

- **One row per order line**, keyed by `Order_Num` plus `Line_Num`. An order has several rows, so
  count orders with `COUNT(DISTINCT Order_Num)` and never `COUNT(*)`.
- **PC and ME are the two engineering components.** `PC1`/`PC2` are the controls/electrical
  engineers and `ME1`/`ME2` are the mechanical engineers. (The older `cpe_main` table called PC
  "EE".) Each has its own status, release dates and estimate.
- **An unassigned component stores `N/A`** in `PC1` or `ME1` (order entry also treats `0` and
  blank as unassigned). That is how to tell that an order has no PC or no ME component.
- **Release dates:** `PC_Rel_F`/`ME_Rel_F` are the forecast release, and `PC_Act_Rel`/`ME_Act_Rel`
  are the actual release. `Schedule.bas` stamps the actual date on every line of the order that
  belongs to the engineer doing the release (`WHERE Order_Num = ... AND PC1 = ...`). It is
  per engineer, not per order, so one order can have lines released on different days or by
  different engineers.
- **Unreleased lines hold a placeholder date near 1900**, not NULL. `Schedule.bas` tests this as
  `Act_Rel < 3` (a date serial under 3). Anything on or after 1901-01-01 is a real release date.
  A normal range test (`>= start AND < end`) excludes the placeholder, but a one-sided test such
  as `Act_Rel < end` does not.
- **`PC_Est` and `ME_Est` are estimated hours and are stored per line**, so summing them over
  lines is correct. `PC_CO_Est` and `ME_CO_Est` are change-order hours (start at 0).
- **`Supp_Est`, `Soft_Est` and `PM_Est` are order-level values copied onto every line** by order
  entry. Never `SUM` them across lines, because that multiplies them by the line count.
- Dates in SQL strings should be `yyyymmdd` literals, and an inclusive end date is written as
  `< (end date + 1 day)`.

### Order Count report (`GetOrderCount` in `KPI_Reporting.bas`)

Reads a start and end date from the `Order Count` sheet (`B3`, `B4`, end date inclusive) and
fills `B6:C8`. The definitions below were set by the repo owner. The query and these definitions
must stay in sync, and the code comment on `GetOrderCount` repeats them.

| Row | Orders (column B) | Est hours (column C) |
| --- | --- | --- |
| PC | Distinct orders with at least one line whose `PC_Act_Rel` is in the range. | `SUM(PC_Est)` over only the lines whose `PC_Act_Rel` is in the range. |
| ME | Same, using `ME_Act_Rel`. | `SUM(ME_Est)` over only the lines whose `ME_Act_Rel` is in the range. |
| Total | Orders that are **complete**, counted once, in the range in which they completed. | PC hours plus ME hours. |

A few points that are easy to get wrong:

- **Total orders needs both components done.** An order has a PC (or ME) component if any line
  has a PC1 (or ME1) engineer assigned, or has a release date. The component is complete once
  any of its lines has a real release date. The order is complete when every component it has is
  complete, so a PC-only completion counts in the PC row but not in the Total row if ME is still
  open (and the same for ME). An order with only a PC or only an ME component completes when
  that one does.
- **An order is counted in Total exactly once,** in the range that contains its completion date,
  which is the later of its components' first release dates. It is never counted twice because
  lines were released on different days or by different engineers.
- **PC and ME rows are not de-duplicated across ranges.** An order whose PC lines were released
  in January and February appears in the PC row of both months. Within one range it is counted
  once.
- **Hours cover released lines, not every line of the order.** This was a deliberate choice by
  the repo owner: hours follow the lines that were actually released for that component in the
  range. They are not limited to complete orders. That means Total hours does not necessarily
  match the hours of the orders in the Total orders count, and that is intended.
- **Check with the owner before changing a definition.** A diagnostic against live data (an
  earlier question about whether released-line hours differ from all-line hours) found only two
  ME orders where they differed, which is why the line-level definition was kept.

Verification: the query was checked against a synthetic SQLite copy of the table covering PC-only
orders, ME-only orders, open ME or PC, different engineers per line, completion across months,
the end date boundary and unreleased orders. It has not been run against the production SQL
Server by an AI. T-SQL specific points to re-check if it errors are the `COALESCE` and `MIN(CASE
...)` aggregates and the column types of the `Est` fields (assumed numeric).

## Notes

- Several modules contain database connection details as constants. Moving
  these out of source control is worth doing as these tools are modernized.
