# BACMgmt

- **Name:** PTC BAC Management Domain
- **Description:** PTC Business Administrative Change Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/BACMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/BACMgmt/$metadata`  (raw copy: `windchill/BACMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.BACMgmt`
PTC Business Administrative Change Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| BACReceivedDeliveries | BACReceivedDelivery | READ,DELETE |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### BACReceivedDelivery
_BACReceivedDelivery_ [ops=READ,DELETE; key=ID]
- props: `Actions`:ReceivedDeliveryAction; `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `ImportStatus`:EnumType; `LastModified`:DateTimeOffset (ro); `LocalizedModifiedDate`:String; `PackageName`:String; `RDNumber`:String

### Complex types

#### Delta
_Calculated WTObject Delta_
- props: `oid`:String (ro); `type`:String (ro); `localizedType`:String (ro); `context`:String (ro); `name`:String (ro); `description`:String (ro); `details`:Detail[] (ro); `modifiedDate`:DateTimeOffset (ro); `localizedModifiedDate`:String (ro); `modifiedBy`:String (ro); `action`:String (ro)

#### TargetAttrValue
_Complex type for BAC Import Mapping Preference Target Attribute Value field_
- props: `Name`:String (ro) - name of the target WTContainer/WTUser/WTGroup; `OID`:String (ro) - String OID of the target WTContainer/WTUser/WTGroup

#### Detail
_WTObject Details_
- props: `key`:String (ro); `value`:String (ro)

#### ImportMapping
_Complex type for BAC Import Mapping Preference UI_
- props: `SourceAttrValue`:String (ro) - name of the source WTContainer/WTUser/WTGroup; `ObjectType`:String (ro) - Object type string representation can be Context/User/Group; `TargetAttrValue`:TargetAttrValue (ro) - Target WTContainer/WTUser/WTGroup value

#### ImportResponse
_Complex type for response from Import_
- props: `Message`:String (ro); `ReportDownloadUrl`:Hyperlink (ro); `ImportSuccessful`:Boolean (ro)

#### ReceivedDeliveryAction
_Complex type for Import Report and Zip file Download Links_
- props: `ReportDownloadUrl`:Hyperlink (ro); `PackageDownloadUrl`:Hyperlink (ro); `EventMgmtUrl`:Hyperlink (ro)

#### BACItem
_BAC Item Record_
- props: `identifier`:String (ro); `type`:String (ro)

#### IXPermission
_Complex type showing operations permissible for a logged in user for BAC Import Export._
- props: `ImportAllowed`:Boolean (ro); `ExportAllowed`:Boolean (ro)

### Unbound operations

- action `Preview(types:String[], startDate:DateTimeOffset, endDate:DateTimeOffset)` -> Delta[] - Generates a preview of the business administrative data changes that meet the specified criteria.
- action `Export(name:String, description:String?, types:String[], objects:BACItem[], startDate:DateTimeOffset, endDate:DateTimeOffset)` -> String - Creates a package of the business administrative data changes that meet the specified criteria.
- action `ImportStage1Action()` -> CacheDescriptor[] - Stage1, Returns Content upload URL with other information required to upload a ZIP package. The url returned here becomes Stage2
- action `ImportStage3Action(ContentInfo:DocMgmt.ContentInfo[], UseBundledMappings:Boolean, UseBundledResolutions:Boolean)` -> ImportResponse - Stage3, Attaches the content uploaded in stage2 to Site Context's inbox contentholder
- action `SaveImportMappings(ImportMappings:ImportMapping[])` -> Boolean - Action to Save BAC RD Import Mappings.
- action `DeleteBACReceivedDeliveries(BACReceivedDeliveries:BACReceivedDelivery[])`
- function `GetIXPermissions()` -> IXPermission - Returns the IXPermission object for logged in user that shows permitted actions for the user.
- function `GetImportMappings()` -> ImportMapping[] - Function to Get BAC RD Import Mappings.

