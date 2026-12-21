# EffectivityMgmt

- **Name:** PTC Effectivity Management Domain
- **Description:** PTC Effectivity Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/EffectivityMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/EffectivityMgmt/$metadata`  (raw copy: `windchill/EffectivityMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.EffectivityMgmt`
PTC Effectivity Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| PartEffectivityContexts | PartEffectivityContext | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### EffectivityManagedEntity
_The type that represents the EffectivityManagedEntity_ [ops=READ; key=ID]
- props: `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `Identity`:String; `LastModified`:DateTimeOffset (ro); `ModifiedBy`:String (ro)
- nav: `Effectivities`->Effectivity[] (contained); `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### UnitEffectivity : Effectivity
_Unit Effectivity_ [ops=READ,CREATE]
- props: `UnitRange`:UnitRange

#### SerialNumberEffectivity : UnitEffectivity
_Serial Number Effectivity_ [ops=READ,CREATE]

#### BlockEffectivity : UnitEffectivity
_Block Effectivity_ [ops=READ,CREATE]

#### Effectivity : WindchillEntity
_Effectivity is the planned date, lot, or serial number at which old versions of the object are replaced with new versions in production._ [ops=READ]
- props: `EffectivityQualifier`:EnumType
- nav: `EffectivityContext`->PartEffectivityContext

#### MSNEffectivity : UnitEffectivity
_Manufacturing Sequence Number Effectivity_ [ops=READ]

#### DateEffectivity : Effectivity
_Date Effectivity_ [ops=READ,CREATE]
- props: `DateRange`:DateRange

#### LotEffectivity : UnitEffectivity
_Serial or Lot Effectivity_ [ops=READ,CREATE]

#### PartEffectivityContext : WindchillEntity
_General information about the Part selected for the context of an Effectivity_ [ops=READ]
- props: `AltReplacementType`:String (ro); `ConfigurableModule`:EnumType; `DefaultTraceCode`:EnumType (req); `DefaultUnit`:EnumType (req); `EndItem`:Boolean (req); `Identity`:String (ro); `Name`:String (req); `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `SubReplacementType`:String (ro); `TypeIcon`:Icon (ro)
- nav: `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization

### Complex types

#### DateRange
_Range of the Date Effectivity_
- props: `StartDate`:DateTimeOffset; `EndDate`:DateTimeOffset

#### UnitRange
_Range of the Unit Effectivity_
- props: `RangeStart`:String; `RangeEnd`:String

#### EffectivityManagedListItem
_Complex type list item which represents Effectivity Managed object and associated Effectivities._
- props: `EffectivityManagedId`:String
- nav: `Effectivities`->Effectivity[]; `EffectivityManaged`->EffectivityManagedEntity

### Unbound operations

- action `GetEffectivities(EffectivityManagables:EffectivityManagedEntity[])` -> EffectivityManagedListItem[] - Execute GetEffectivities
- action `SetEffectivities(EffectivityManaged:EffectivityManagedEntity[], Effectivities:Effectivity[])` -> EffectivityManagedListItem[] - Execute SetEffectivities

