# SavedSearch

- **Name:** PTC Saved Search Domain
- **Description:** PTC Saved Search Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v6/SavedSearch`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v6/SavedSearch/$metadata`  (raw copy: `windchill/SavedSearch.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.SavedSearch`
PTC Saved Search Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| SavedQueries | SavedQuery | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### SavedQuery
_SavedQueries_ [ops=READ; key=ID]
- props: `CreatedBy`:CreatedBy (ro); `CreatedOn`:DateTimeOffset (ro); `GlobalSavedSearchVisibility`:Scope (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Name`:String (req); `OwningClient`:String (req)
- function `GetSelectedTypesFromSavedSearch()` -> String[] - Function to fetch selected types from saved search using saved search ID
- function `ExecuteSavedSearch(Keyword:String?)` -> WindchillEntity[] - Function to execute saved search and get the windchill objects using saved search ID

### Complex types

#### CreatedBy
_Used for Windchill Saved search CreatedBy attribute which will give the information of User who creates the Object._
- props: `UserID`:String; `Name`:String

#### Scope
_Used for Windchill Saved Search Scope attribute to show information of Global scope_
- props: `ContainerID`:String; `Name`:String; `Description`:String

