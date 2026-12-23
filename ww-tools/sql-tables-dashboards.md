# Dashboards database: tables and columns

Source: a column export of the **Dashboards** database on `USLXA-P-SQL01`, sent by the owner on 2026-12-23.
Column order is as exported. It lists 52 objects; the database explorer shows 50 tables, so two are probably views. The workbooks mostly use **PAC1CPE** (see `sql-tables.md`); from there a table here
is addressed as `Dashboards.dbo.<table>`.

"Referenced by" is a plain whole-word text search of the exported VBA in this repo (workbook folder names).

The names suggest a legacy web app with modules for orders (`wwo_`), "am_" orders, returns (`ra`), shortages,
non-conformance (`ncm`), employees (`code_`) and engineering releases (`ERS_`). That reading is **inferred from
names only**; no data has been looked at.

## Possibly useful for the schedule tools

| Table | Why it may matter |
| --- | --- |
| `wwo_issues` | Already read by the add/delete "Get Order Info" query. |
| `AD User XREF` | `Old User` / `New User`: looks like a login rename map. `ThisWorkbook.Workbook_Open` currently converts usernames by string manipulation; this may be a sturdier source. Contents unchecked. |
| `code_employees` | Master employee list with `loginID`, `initials`, `dept`, `title`, `manager`. A candidate source for usernames, which `WW_Prod_Eng_Names` lacks. |
| `wwo_schedulers`, `wwo_oelist` | Scheduler and order entry people. |
| `wwo_custorder` | Order header with stage flags (`stat_prodeng`, `stat_scheduled`, ...), `scheduler`, CPE needed/due/received dates. |

**Sensitive columns:** `code_emailsetup.defpw` and `tblSecurity.CommPass` are named like stored passwords. Do not
select, export or log them.

## Tables

| Table | Columns | Referenced by |
| --- | --- | --- |
| `AD User XREF` | 2 | none |
| `am_admins` | 2 | none |
| `am_cmalog` | 5 | none |
| `am_custorder` | 22 | none |
| `am_ordertype` | 1 | none |
| `am_Plants` | 2 | none |
| `am_salesperson` | 4 | none |
| `code_costcenters` | 4 | none |
| `code_dispositions` | 4 | none |
| `code_emailsetup` | 3 | none |
| `code_empemail` | 2 | none |
| `code_employees` | 16 | none |
| `code_employees_bu` | 16 | none |
| `code_empmerge` | 2 | none |
| `code_emp-sign-out` | 10 | none |
| `code_emp-sign-out-listx` | 5 | none |
| `code_expenseto` | 4 | none |
| `code_holidays` | 2 | none |
| `code_matlgroups` | 5 | none |
| `code_ocnotes` | 3 | none |
| `code_reasons` | 4 | none |
| `ERS_Department` | 7 | none |
| `ERS_Editors` | 5 | none |
| `ERS_Maint` | 3 | none |
| `hopperdb` | 11 | none |
| `hopperlist` | 2 | none |
| `hopperlog` | 6 | none |
| `InternetLog` | 15 | none |
| `ncm_cmalog` | 4 | none |
| `ncm_locations` | 3 | none |
| `ncmdata` | 24 | none |
| `ra_admin` | 1 | none |
| `radata` | 16 | none |
| `ralines` | 17 | none |
| `ralog` | 5 | none |
| `short_cmalog` | 4 | none |
| `short_notify` | 2 | none |
| `shortages` | 22 | none |
| `tblSecurity` | 8 | none |
| `temp_code_emp-sign-out` | 10 | none |
| `wwo_cmalog` | 4 | none |
| `wwo_cust_temp` | 2 | none |
| `wwo_custorder` | 42 | scheduler-status |
| `wwo_defaults` | 2 | none |
| `wwo_departments` | 3 | none |
| `wwo_hold_codes` | 3 | none |
| `wwo_issues` | 14 | production-engineering-schedule |
| `wwo_oelist` | 4 | none |
| `wwo_orderlines` | 6 | none |
| `wwo_ordertype` | 2 | none |
| `wwo_preorders` | 17 | none |
| `wwo_schedulers` | 4 | none |

## `AD User XREF`

`New User`, `Old User`

## `am_admins`

`pacid`, `uname`

## `am_cmalog`

`mydatetime`, `myevent`, `myname`, `refno`, `recid`

## `am_custorder`

`recid`, `plant`, `quoteno`, `orderno`, `pono`, `ordertype`, `stat`, `review`, `creator`, `totaldollars`, `SalesPerson`, `oe`, `urgency`, `custname`, `numlines`, `expectdate`, `pordate`, `custnum`, `ordnotes`, `edit_lock`, `lock_date`, `createdate`

## `am_ordertype`

`typedesc`

## `am_Plants`

`indx`, `plant`

## `am_salesperson`

`uname`, `loginid`, `oe`, `oeid`

## `code_costcenters`

`cc`, `ccname`, `ccmgr`, `ccdir`

## `code_dispositions`

`plant`, `code`, `descr`, `funct`

## `code_emailsetup`

`targeturl`, `defuser`, `defpw`

## `code_empemail`

`loginid`, `spgemail`

## `code_employees`

`recid`, `clockID`, `usertype`, `cc`, `dept`, `deptval`, `deptname`, `loginID`, `empname`, `funct`, `initials`, `location`, `manager`, `extension`, `title`, `dateadded`

## `code_employees_bu`

`recid`, `clockID`, `usertype`, `cc`, `dept`, `deptval`, `deptname`, `loginID`, `empname`, `funct`, `initials`, `location`, `manager`, `extension`, `title`, `dateadded`

## `code_empmerge`

`bywhom`, `mystring`

## `code_emp-sign-out`

`recid`, `dDate`, `loginid`, `purpose`, `period`, `notes`, `ploc`, `dept`, `empname`, `ptype`

## `code_emp-sign-out-listx`

`loginID`, `empname`, `title`, `location`, `dateadded`

## `code_expenseto`

`plant`, `code`, `descr`, `funct`

## `code_holidays`

`sDate`, `descr`

## `code_matlgroups`

`mgroup`, `id`, `parent`, `desc1`, `desc2`

## `code_ocnotes`

`clockid`, `noteexpires`, `notes`

## `code_reasons`

`plant`, `code`, `descr`, `funct`

## `ERS_Department`

`Department`, `Owner`, `login`, `initials`, `domain`, `Level`, `emailaddr`

## `ERS_Editors`

`login`, `initials`, `Name`, `PAC_#`, `active`

## `ERS_Maint`

`login`, `Name`, `initials`

## `hopperdb`

`orderno`, `workorder`, `needed`, `done`, `rush`, `inspection`, `partno`, `linenum`, `latestfin`, `compdate`, `shipdate`

## `hopperlist`

`partno`, `partdesc`

## `hopperlog`

`loginid`, `mydatetime`, `orderno`, `partno`, `linenum`, `myevent`

## `InternetLog`

`ClientHost`, `username`, `LogTime`, `service`, `machine`, `serverip`, `processingtime`, `bytesrecvd`, `bytessent`, `servicestatus`, `win32status`, `operation`, `target`, `parameters`, `ID`

## `ncm_cmalog`

`mydatetime`, `myevent`, `myname`, `ncmno`

## `ncm_locations`

`location`, `locdesc`, `seq`

## `ncmdata`

`recid`, `NcmNo`, `OpenDate`, `creator`, `location`, `stat`, `item`, `itemdesc`, `venditem`, `qty`, `vendno`, `vendname`, `reasoncode`, `dispcode`, `expcode`, `jobno`, `fixjob`, `pono`, `unitcost`, `addtcharges`, `chargereason`, `edit_lock`, `notes`, `vendnotes`

## `ra_admin`

`loginid`

## `radata`

`ctype`, `rano`, `stat`, `creator`, `custname`, `contactname`, `contactnum`, `email`, `createdate`, `origorder`, `replorder`, `ret_cred`, `wrong_sent`, `warranty`, `dup_ship`, `edit_lock`

## `ralines`

`rano`, `linenum`, `partno`, `qty`, `descrip`, `rcvddate`, `rcvdby`, `notes`, `dcode`, `rcode`, `ecode`, `eval_txt`, `final_disp`, `dollar`, `complete_date`, `comp_by`, `restock_fee`

## `ralog`

`mydatetime`, `myevent`, `myname`, `rano`, `linenum`

## `short_cmalog`

`msnum`, `event`, `msuser`, `eventdate`

## `short_notify`

`inits`, `ctype`

## `shortages`

`MSNum`, `MSDate`, `creator`, `stat`, `item`, `itemdesc`, `qty`, `jobno`, `orderno`, `linenum`, `custname`, `shipdate`, `duedate`, `closedate`, `opnum`, `reasoncode`, `respcode`, `delivto`, `edit_lock`, `notes`, `comevia`, `location`

## `tblSecurity`

`ID`, `UserName`, `FullName`, `DepartmentID`, `SecurityLevel`, `CommPass`, `PassChg`, `LastLogon`

## `temp_code_emp-sign-out`

`recid`, `dDate`, `loginid`, `purpose`, `period`, `notes`, `ploc`, `dept`, `empname`, `ptype`

## `wwo_cmalog`

`mydatetime`, `myevent`, `myname`, `orderno`

## `wwo_cust_temp`

`cnum`, `cname`

## `wwo_custorder`

`orderno`, `custnum`, `custname`, `ordertype`, `creator`, `region`, `stat_booked`, `stat_reviewed`, `stat_credappvd`, `stat_prerel`, `stat_prodeng`, `stat_scheduled`, `stat_acked`, `stat_chg_init`, `stat_chg_scheduled`, `stat_chg_credappvd`, `stat_chg_acked`, `hold_code`, `insurance1`, `insurance2`, `insurance3`, `insurance0`, `saletype`, `EquipLevel`, `wantdate`, `poRecDate`, `bookdate`, `reviewdate`, `ackdate`, `cpeneeded`, `cpeduedate`, `cpercvddate`, `revreason`, `edit_lock`, `lock_date`, `cpeeneeded`, `cpeeduedate`, `cpeercvddate`, `rush`, `scheduler`, `spareoe`, `firmcomm`

## `wwo_defaults`

`minnum`, `maxnum`

## `wwo_departments`

`dname`, `owner`, `userid`

## `wwo_hold_codes`

`hold_code`, `hold_desc`, `inactive`

## `wwo_issues`

`recid`, `orderno`, `linenum`, `creator`, `enterby`, `idesc`, `founddate`, `resolveddate`, `delay`, `addedtime`, `cause`, `refno`, `dept`, `completed`

## `wwo_oelist`

`oename`, `loginid`, `level`, `regioncode`

## `wwo_orderlines`

`orderno`, `lineid`, `linenum`, `duedate`, `commitdate`, `shipdate`

## `wwo_ordertype`

`ordertype`, `typedesc`

## `wwo_preorders`

`recid`, `quoteno`, `orderno`, `custnum`, `custname`, `ordertype`, `region`, `creator`, `totaldollars`, `submitdate`, `wantdate`, `stat`, `needordrev`, `oeassigned`, `edit_lock`, `lock_date`, `paclogin`

## `wwo_schedulers`

`sname`, `sval`, `stype`, `recid`
