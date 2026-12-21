# SupplierMgmt

- **Name:** PTC Supplier Management Domain
- **Description:** PTC Supplier Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/SupplierMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/SupplierMgmt/$metadata`  (raw copy: `windchill/SupplierMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.SupplierMgmt`
PTC Supplier Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Vendors | Vendors | READ |
| Manufacturers | Manufacturers | READ |
| SourcingContexts | SourcingContext | READ |
| Suppliers | Suppliers | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### Manufacturers : Suppliers
_List of Manufacturer Organization_ [ops=READ]

#### SourcingContext : WindchillEntity
_Sourcing Contexts_ [ops=READ]
- props: `Description`:String (ro); `Name`:String
- nav: `Organization`->PrincipalMgmt.Organization

#### Vendors : Suppliers
_List of Vendor Organization_ [ops=READ]

#### Suppliers : WindchillEntity
_Suppliers_ [ops=READ]
- props: `Description`:String (ro); `Name`:String
- nav: `Organization`->PrincipalMgmt.Organization

### Complex types

#### SourcingStatus
_This is complex type used to hold Sourcing status information_
- props: `Value`:String (ro); `Display`:String (ro,nosort)

#### SourcingContextType
_This is complex type used in other complex type named PreferenceData. this is used to hold Sourcing context information_
- props: `SourcingContextId`:String (ro); `Name`:String (ro); `Organization`:String (ro)

#### PreferenceData
_Used only to configure OEMPartSourcingStatus property on Part entity. This hold the data in which sourcing context what is the sourcing status of the OEMPart object_
- props: `SourcingContext`:SourcingContextType; `SourcingStatus`:SourcingStatus (ro,nosort)

