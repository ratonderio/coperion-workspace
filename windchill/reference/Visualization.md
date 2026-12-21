# Visualization

- **Name:** PTC Visualization Domain
- **Description:** PTC Visualization Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/Visualization`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/Visualization/$metadata`  (raw copy: `windchill/Visualization.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.Visualization`
PTC Visualization Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Representations | Representation | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### Representation
_Representations_ [ops=READ; key=ID]
- props: `AdditionalFiles`:RepresentationHyperlink[] (ro); `BoundingBox`:Double[]; `CreatedOn`:DateTimeOffset (ro); `CreoViewURL`:Hyperlink (ro); `DefaultRepresentation`:Boolean; `Description`:String; `FormatName`:String; `HasBoundingBox`:Boolean; `HasOctree`:Boolean; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Name`:String; `OutOfDate`:Boolean; `ThreeDThumbnailURL`:RepresentationHyperlink (ro); `TwoDThumbnailURL`:RepresentationHyperlink (ro)
- nav: `AdditionalFilesData`->ApplicationData[]
- function `GetPVZ(IncludeAnnotations:Boolean)` -> Stream - A bound function to download the .zip file (pvz file) that can be opened by CreoView.
- function `GetDynamicStructureRepresentation()` -> Hyperlink - A bound function to get download URL for CreoView Dynamic Structure Representation
- function `GetPVZ(IncludeAnnotations:Boolean, Fidelity:String)` -> Stream - A bound function to download the .zip file for a specific fidelity(pvz file) that can be opened by CreoView.
- function `GetFidelities()` -> EnumType[] - A bound function to return available Fidelities.
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String)` -> Hyperlink - A bound function to get download URL for CreoView Dynamic Structure Representation

### Complex types

#### WVSFeature
_Used to for WVS feature._
- props: `FeatureName`:String; `FeatureValues`:String[]

#### RepresentationHyperlink
_Used to for Windchill Representation Hyperlink._
- props: `URL`:String; `Label`:String; `FileSize`:Double; `MimeType`:String; `Format`:String; `ID`:String; `FileName`:String; `LastModified`:DateTimeOffset; `CreatedOn`:DateTimeOffset; `Description`:String; `Comments`:String

### Unbound operations

- function `GetWVSFeatures()` -> WVSFeature[] - function to get supported WVS features

