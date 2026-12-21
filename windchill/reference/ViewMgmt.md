# ViewMgmt

- **Name:** PTC View Management Domain
- **Description:** PTC View Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v3/ViewMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v3/ViewMgmt/$metadata`  (raw copy: `windchill/ViewMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.ViewMgmt`
PTC View Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Views | View | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### View : WindchillEntity
_Views_ [ops=READ]
- props: `Level`:Int32 (nosort); `Name`:String; `ParentName`:String (nosort)

