# Windchill REST / OData reference

Reference material for the Windchill REST Services (WRS) API at
`https://windchill.fcpm.biz/Windchill/`. Written so a future AI session (or a
person) can answer "what can I query, what is it called, and what does it
return" without calling the server.

## Read this first (for AI sessions)

1. **Do not read the raw `*.xml` files whole.** `ChangeMgmt.xml` alone is 14 MB.
   Use `reference/` instead.
2. Open `usage-in-ww-tools.md` if the task touches our VBA. Open `reference/INDEX.md` (OData) or `reference/REST.md` (REST), pick the domain, then open only that one file
   (`reference/<Domain>.md`, 1 to 85 KB each; all 21 total about 270 KB).
3. Use `grep` across `reference/` to find things by name, for example
   `grep -rn "LOCALCUSTOM" windchill/reference`.
4. Only go to the raw XML when you need something the condensed form omits
   (see "What is left out" below).

## Layout

| Path | What it is |
|---|---|
| `swagger.json` | Raw OpenAPI spec for the `/servlet/rest` API. Source of truth |
| `usage-in-ww-tools.md` | **How our VBA calls Windchill**: read before editing any Windchill VBA |
| `wrs-customization-hooks.js` | PTC server-side hook jsdoc (rarely needed) |
| `build_rest_reference.py` | Regenerates `reference/REST.md` from `swagger.json` |
| `odata.json` | Service catalog: domain id, name, description, **service root URL and version** |
| `<Domain>.xml` | Raw OData `$metadata` for each domain. Source of truth, large |
| `reference/INDEX.md` | One-row-per-domain summary with counts |
| `reference/<Domain>.md` | Condensed, grep-friendly markdown generated from the XML |
| `build_reference.py` | Regenerates the OData `reference/*.md` from the XML (stdlib only) |

## How the API is organized

- Each domain is its own OData v4 service at
  `https://windchill.fcpm.biz/Windchill/servlet/odata/<version>/<Domain>/`.
  The version differs per domain (for example `v8/ChangeMgmt`, `v7/ProdMgmt`,
  `v5/PDM`); `odata.json` has the exact URL for each.
- `PDM` is the conglomerate domain: Parts, Documents, CAD documents, BOMs and
  this site's custom types and attributes. It is the one most queries start in.
- `PTC` holds shared base types. Every Windchill entity derives from
  `PTC.WindchillEntity` and has `ID` (the key), `CreatedOn` and `LastModified`.
- Site-specific customizations show up as types and properties prefixed
  `LOCAL...` (for example `LOCALCUSTOMPart` and `LOCALCUSTOMPartAtr*` in `PDM`).
  They are specific to this Windchill instance, so PTC's public docs will not cover them.
- Writes need a CSRF nonce. `PTC` defines the function `GetCSRFToken()` which
  returns `NonceKey` and `NonceValue`; send them back as a request header on
  POST/PATCH/DELETE.

## Reading the condensed files

Per entity type: `#### Name : BaseType`, then description and
`[ops=...; capabilities=...; key=...]`, then `props`, `nav` (navigation
properties, followed with `$expand`), and the actions/functions bound to it.

Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req`
non-nullable, `viaAction` changed only through an action, `unit=` unit of
measure, `db=Table.column` the Windchill persistence mapping (mostly in
`Reporting`). Types drop the `PTC.` prefix and the domain's own namespace;
`X[]` means a collection.

## What is left out

- `NavigationPropertyBinding` elements. They make up about 99% of
  `ChangeMgmt.xml` and are auto-expanded paths derivable from `nav`.
- Container-level annotations other than the operations allowed on each entity set
  (sort and filter restriction lists, schema-change records).
- Anything the server only shows on its Swagger/REST docs page and not in `$metadata`:
  worked request/response examples and endpoint prose. If you want those too, see below.

## Refreshing

If Windchill is upgraded or types are added, re-download each domain's
`<service root>/$metadata` into `windchill/<Domain>.xml` (and refresh
`odata.json` from the server's catalog), then run:

```bash
python3 windchill/build_reference.py
```

Output is deterministic, so `git diff windchill/reference` shows exactly what
changed in the API.

## The second API: Windchill REST endpoints (Swagger)

Windchill exposes two separate APIs, and this folder covers both:

| API | Base URL | Docs here |
|---|---|---|
| OData (WRS) | `/Windchill/servlet/odata/<ver>/<Domain>/` | `reference/<Domain>.md`, raw `*.xml` |
| Older REST endpoints (OAS 2.0) | `/Windchill/servlet/rest` | `reference/REST.md`, raw `swagger.json` |

The Swagger UI at `/Windchill/netmarkets/jsp/restapi/index.html` documents the
second one only. It is not a view of the OData model. It includes site-specific
endpoints (the `Felco Web Services` group, `/fsi/apps/...`). `swagger.json` has 42
operations; regenerate `reference/REST.md` with `python3 windchill/build_rest_reference.py`.

**Which one does our code use?** See `usage-in-ww-tools.md`. Currently the VBA
uses only the REST API.

## Other files

- `wrs-customization-hooks.js`: PTC's jsdoc for server-side WRS customization
  hooks, cleaned of HTML. Only relevant for server-side extensions; grep, do not read whole.
