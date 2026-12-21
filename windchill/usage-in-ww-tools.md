# How ww-tools uses Windchill

Read this before changing any VBA that talks to Windchill. Facts were checked
against `swagger.json`, the OData metadata, and live calls on 2026-12-21.

## The code

All Windchill access lives in one class:
`ww-tools/production-engineering-schedule/WindchillObject.cls`. The only other
code that touches it is `download_release_forms` in `WW_Tools_Lib.bas` (a thin
wrapper) and `GetFolderUrlByOrderNumber` in `prodeng-order-entry.bas`.
`Windchill_Tests.bas` has two manual test Subs (read-only, and a round trip that
changes Windchill after asking).

It uses **both** Windchill APIs, each for what it can do:

| API | Used for | Why |
|---|---|---|
| REST `/servlet/rest` | name search (`/search/objects`), file download (`/files/downloadDoc`) | simplest way to find an OID by name and fetch a file |
| OData `/servlet/odata/v7/DocMgmt` and `/v5/PTC` | CSRF token, check out, upload, check in, undo check out | the REST API has no check-out/check-in endpoints |

(The REST search takes an OData-style `$filter` string; that is not the OData API.)

### Public surface of `WindchillObject`

Every action returns `True` on success; on `False` read `last_error`.

- `get_windchill_data(order_number, eng_type)`: finds both release documents.
  Returns True only if both exist; each action below still works when only its own
  document was found.
- For each release (`customer` = E/M, `production` = ER/MR):
  `check_out_<kind>_release([note])`,
  `download_<kind>_release(target_directory)`,
  `check_in_<kind>_release([local_file], [keep_checked_out], [note])`,
  `undo_check_out_<kind>_release()`.
- `check_in_*` checks the document out first if needed, replaces its file when
  `local_file` is given, then checks in. `keep_checked_out:=True` saves a new
  version and keeps it checked out (call it again, or with `False`, to finish).
- `GetFolderUrlByOrderNumber`, `BuildWindchillInfoPageUrl`, and the properties
  `order_number`, `customer_release_name`, `production_release_name`,
  `customer_release_OID`, `production_release_OID`, `last_error`.

State is held per object: the working-copy OID from a check-out lives only in
the object that did it. If Excel closes mid-checkout, undo the check-out in Windchill.

## Naming convention the code relies on

For order number `N`: PC engineering customer release `N`+`E`, production release
`N`+`ER`; ME engineering `N`+`M` and `N`+`MR`. Documents are found by `name`
(the document `number` is a different value). The primary file of each is
`<name>.xlsm`. Only `.xlsm` is accepted for release forms. Drawings (`.dwg`,
`wt.epm.EPMDocument`) are not handled by the class yet; use the searches and the
procedure below as the starting point.

## Auth and network (verified 2026-12-21)

The server answers 401 with `WWW-Authenticate: Basic realm="Windchill"`: plain
HTTP Basic (the browser popup). The VBA sends no credentials itself, so it relies
on whatever `MSXML2.XMLHTTP` (WinINet) supplies: a prompt or cached credentials.
That behavior is unchanged from before the rewrite. **The write calls
(check-out etc.) have not been run through the VBA yet**; only the same flow in
Python was verified live. Windchill is only reachable from the company network;
cloud sessions cannot reach it.

## What the 2026-12-21 rewrite fixed

- Downloads never checked the HTTP status, so a 401/404 page was saved as
  `<order>ER.xlsm` and reported "Success", and an empty OID produced the same.
  Now it needs HTTP 200 and a file that starts with `PK` (a real workbook).
- Failures returned an empty string with no reason. Now `last_error` says what failed.
- The DocMgmt URL was `v5` with a double slash; now `v7` (from `odata.json`). Seven unused
  properties and the unused `get_CSRF_nonce` were removed.
- Search values are URL-encoded (`url_encode`), and a quote in a name is escaped.
- An unknown engineer type used to search for an empty name; now it is reported.
- GETs send no-cache headers: `MSXML2.XMLHTTP` can serve a cached answer, which would
  return a stale OID after a check-in (every check-in changes the OID).
- `download_windchill_file` (global `download_directory` plumbing) was removed;
  `download_release_forms` keeps its signature and still sets `download_directory`
  because the other `download_*` subs in `WW_Tools_Lib` read it.

## Still true / worth knowing

- The search takes the **first** match and does not set `queryLimit`. Nothing guarantees
  a name is unique across containers.
- `check_in_*` with a file removes the working copy's old primary file first (Windchill
  refuses a second primary). If a later step fails the check-out is undone automatically,
  so a document is never checked in without its file. `UndoCheckOut` itself has not been
  tested live.
- A document that is not plainly "Checked in" (for example checked out by someone else)
  is refused by `check_out_*` with Windchill's state in the message.

## Verified live responses (2026-12-21, run from the user's computer)

`GET /search/objects` with `$filter=name eq '20486271-01.dwg'` and
`typeId=wt.epm.EPMDocument` (a CAD drawing) returned exactly one item.

- Default response has only `id` and `typeId`:
  `{"items":[{"id":"OR:wt.epm.EPMDocument:995511516","typeId":"WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument"}]}`
  This matches what the VBA reads (`items(1).id`).
- Adding `$select=name,number,version,state` adds an `attributes` object:
  `number "20486271-01.DWG"`, `name "20486271-01.dwg"`, `state "In Work"`, `version "A.1"`.
- Use the right `typeId` for what you search: release forms are
  `wt.doc.WTDocument`; drawings and other CAD files are `wt.epm.EPMDocument`.
  A WTDocument search will not find a drawing.
- The `number` is upper-case (`.DWG`) while `name` is lower-case (`.dwg`).
  Only the `name` filter was tested. Do not assume `number` matching is
  case-insensitive.
- The `id` (`OR:wt.epm.EPMDocument:<n>`) is the value `/files/downloadDoc/{oid}/{filename}`
  and `BuildWindchillInfoPageUrl` expect.

### Downloads (verified 2026-12-21)

`GET /files/downloadDoc/{oid}/{filename}` with the OID passed raw (colons not
encoded, exactly as the VBA does) and `curl -L`, authenticated:

| Item | Search | Download result |
|---|---|---|
| Drawing `20486271-01.dwg` | `typeId=wt.epm.EPMDocument`, id `OR:wt.epm.EPMDocument:995511516` | 200, 3,057,860 bytes, `image/vnd.dwg`, file header `AC1015` (AutoCAD 2000 DWG) |
| Production release `1100102863ER` | `typeId=wt.doc.WTDocument`, id `OR:wt.doc.WTDocument:996512904` | 200, 135,999 bytes, `application/vnd.ms-excel.sheet.macroenabled.12`, zip header `PK` |

- The release sheet document is a custom type
  (`...LOCAL.CUSTOM.KnowDocument|local.spg.PAC5.EngKnowDoc`), number `20485718`,
  name `1100102863ER`, state `In Draft`, version `A.2`. The `.xlsm` file name in the
  URL (`<name>.xlsm`, as `WW_Tools_Lib.bas` builds it) worked. Note the document
  `number` (20485718) is not the order number; the order number is in the `name`.
- Not tested: whether a wrong `filename` still downloads (the spec says the
  filename only matters through the content proxy), documents with several
  attachments, or any write call.

## Check-out, replace file, check-in (verified 2026-12-21)

Done on a real document (`1100601119E`, A.1) from the user's computer with
`examples/wc_doc_checkout_checkin.py`. This is **OData** (`/servlet/odata/v7/DocMgmt`),
not the `/servlet/rest` API: the REST swagger has no check-out or check-in
endpoints. Use `odata.json` for the version of each domain (DocMgmt is `v7`;
`WindchillObject.cls` hard-codes `v5`, which was not tested).

Sequence that worked, all POST unless noted, every write sends the CSRF header
from `GET .../v5/PTC/GetCSRFToken()` on the same cookie session:

1. `Documents('<oid>')/PTC.DocMgmt.CheckOut` body `{"CheckOutNote": "..."}`.
   Returns a **new working-copy OID**; use it for everything that follows. State
   becomes "Working copy, checked-out to you".
2. `DELETE Documents('<working oid>')/PrimaryContent` (204). Needed to replace a file:
   upload stage 3 with `PrimaryContent: true` on a document that already has one
   fails with `400 Can not add more than one primary content to the object`.
   This touches only the working copy; `UndoCheckOut` discards it.
3. Upload, three stages (PTC's documented protocol; verified):
   - `.../PTC.DocMgmt.UploadStage1Action` `{"NoOfFiles":1}` -> `StreamIds`, `FileNames`, `MasterUrl`, `ReplicaUrl`.
   - POST multipart to `ReplicaUrl` (same host, `/servlet/WindchillGW/...`): parts in order
     `Master_URL`, `CacheDescriptor_array` = `<streamId>:<FileNames[0]>:<streamId>;`, then the
     file part named by the stream ID. Returns `contentInfos[]` (`streamId`, `fileSize`, `encodedInfo`).
   - `.../PTC.DocMgmt.UploadStage3Action` `{"ContentInfo":[{StreamId, EncodedInfo, FileName, PrimaryContent:true, MimeType, FileSize}]}` -> 201.
4. `.../PTC.DocMgmt.CheckIn` `{"CheckInNote": "...", "KeepCheckedOut": true}` -> 200, new
   iteration **A.2** saved, **still checked out**, and a **new working-copy OID** is returned.
5. Final `.../PTC.DocMgmt.CheckIn` with `"KeepCheckedOut": false` on that new OID ->
   "Checked in", version **A.3**.

Results and gotchas:
- `KeepCheckedOut` **is supported** through the API. Each check-in makes an iteration, so
  keep-then-final produced two (A.2 and A.3) with identical content.
- Content verified by SHA-256: the server copy equals the local file byte for byte, and
  differs from the old A.1.
- The checked-in OID changes on every check-out/check-in. Re-run the name search to get the current one.
- Metadata changes too: "last modified by" became the user who checked in, not the previous editor.
- Never tested: `UndoCheckOut`, checking out a document someone else holds, lifecycle-state
  restrictions on check-in, multi-file documents, and `$batch` (a PTC Community post shows
  CheckOut, content and CheckIn in one changeset).
