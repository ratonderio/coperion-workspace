# How ww-tools uses Windchill

Read this before changing any VBA that talks to Windchill. Facts below were
checked against `swagger.json` and the code on 2026-12-21.

## Short answer: it uses the REST API only

`ww-tools/production-engineering-schedule/WindchillObject.cls` declares OData
constants (`M_URL_WINDCHILL_ODATA`, `M_URL_WINDCHILL_DOCMGMT`) but **no code
calls them**. Every request goes to the REST base `.../Windchill/servlet/rest`
(see `reference/REST.md`). The "mix" is only a naming one: the REST
`/search/objects` endpoint takes an OData-style `$filter` string.

Known defect: `M_URL_WINDCHILL_DOCMGMT` builds `.../odata//v5/DocMgmt` (double
slash) because the base already ends in `/`. Harmless today since it is unused.
The real DocMgmt URL is in `odata.json`.

## Calls made

| VBA | HTTP | Endpoint | Notes |
|---|---|---|---|
| `get_OID` (via `get_windchill_data`) | GET | `/search/objects?$filter=name eq '<doc>'&typeId=wt.doc.WTDocument` | `$filter` and `typeId` are both required by the spec. Reads `items(1).id` from the JSON |
| `SearchObjects` / `GetFolderUrlByOrderNumber` | GET | `/search/objects?$filter=name eq '<order>'&typeId=wt.folder.SubFolder` | Returns first match's `id`, then builds a Windchill UI info-page URL |
| `WW_Tools_Lib.bas` download | GET | `/files/downloadDoc/{oid}/{filename}` | OID comes from the search above |
| `get_CSRF_nonce` | GET | `/security/csrf` | Unused ("Future use"). Needed only if POST/PUT/DELETE calls are added |

All calls are synchronous `MSXML2.XMLHTTP` GETs and the code sets no auth header.

**Auth (verified 2026-12-21):** the server answers 401 with
`WWW-Authenticate: Basic realm="Windchill"`, so it is plain HTTP Basic (the
browser popup). An authenticated GET to `/security/csrf` returned 200. The VBA
sends no credentials itself, so it must be getting them from Windows (cached
credentials or the user's session); that part is still not visible in the repo.
Windchill is only reachable from the company network; cloud sessions cannot
reach it, so live checks have to run on the user's computer.

## Naming convention the code relies on

For order number `N`: PC engineering customer release `N`+`E`, production release
`N`+`ER`; ME engineering `N`+`M` and `N`+`MR`. Files downloaded are
`<name>.xlsm`. Documents are found by `name`, so a missing or renamed document
returns an empty OID silently (there is a `TODO: Deal with no items found`).

## Things to know before editing

- `/search/objects` supports `$filter` on `number` or `name`, plus `$select`,
  `navigationCriteria`, and `queryLimit`. `queryLimit` is not used, so the full
  match list comes back although only item 1 is read. Nothing in
  the code guarantees the name is unique (for example across containers), so
  "first item" is not guaranteed to be the one you want. Without
  `navigationCriteria` the spec says the latest version is returned.
- The `$filter` value is not URL-encoded by the VBA. Order numbers are safe;
  names containing `&`, `#`, `+` or spaces would break the query.
- `UrlEncodeForOid` only escapes `%`, `:` and space.
- Callers: `production-engineering-schedule/WW_Tools_Lib.bas` (download of release
  files) and `production-order-entry/prodeng-order-entry.bas` (folder link).
  Note the class lives in the schedule tool but is also instantiated from order-entry.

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
