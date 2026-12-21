# Windchill REST endpoints (Swagger, OAS 2.0)

Separate from the OData services. Base URL: `https://windchill.fcpm.biz/Windchill/servlet/rest`
Spec: `https://windchill.fcpm.biz/Windchill/servlet/rest/swagger.json` (not yet saved in this repo).
UI: `https://windchill.fcpm.biz/Windchill/netmarkets/jsp/restapi/index.html`.
Title "Windchill REST Endpoints", described only as "Windchill REST endpoint documentation".

Everything below came from a saved copy of the Swagger UI page, which only
renders the two tags that were expanded. The other tags are listed with no
operations because the page had them collapsed and the spec was not loaded.

## Tags (API groups)

Felco Web Services, Content Web Service, Contexts, CSRF Protection, Delivery
Records, Drawings, Files Web Service, First Stage Content upload, Folders,
Information, Objects, Saved Search, Search, Structure Navigation, TableView,
Type Descendants, Utilities, Version to version graph, Viewables.

## Operations seen so far

| Tag | Method | Path | Summary |
|---|---|---|---|
| Felco Web Services | GET | `/fsi/apps/install` | Installs Felco Extensions/Apps. Assumes the app folder is already extracted at `FELCO_HOME` |
| Felco Web Services | GET | `/fsi/apps/uninstall` | Uninstalls Felco Windchill Apps |
| Content Web Service | GET | `/content/{objectId}/getSecondaryContentForDocument` | Secondary attachments of a WTDocument, by OID string |
| Content Web Service | POST | `/content/designFiles` | DesignFiles for a list of object ids |

The Felco tag is site-specific and does not exist in stock Windchill.
