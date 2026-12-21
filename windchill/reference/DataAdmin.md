# DataAdmin

- **Name:** PTC Data Administration Domain
- **Description:** PTC Data Administration domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v7/DataAdmin`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v7/DataAdmin/$metadata`  (raw copy: `windchill/DataAdmin.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.DataAdmin`
PTC Data Administration domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Containers | Container | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### ProjectContainer : Container
_This Project extends Container entity_ [ops=READ; capabilities=Notifiable]

#### Container : WindchillEntity
_A container_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String; `Description`:String; `Name`:String; `OrganizationID`:PrincipalMgmt.OrgId; `OrganizationName`:String (ro); `PrivateAccess`:Boolean
- nav: `Folders`->Folder[] (contained); `Creator`->PrincipalMgmt.User; `Organization`->PrincipalMgmt.Organization
- function `GetDriverProperties(EntityName:String)` -> PropertyList - Function to find the Driver Attributes for a Windchill type
- function `GetConstraints(EntityName:String, DriverProperties:PropertyList?)` -> PropertyDetail[] - Function to find all the constraints on all properties for a Windchill type
- function `GetDriverProperties(EntityName:String, EntityVersion:String)` -> PropertyList - Function to find the Driver Attributes for a given entity name and version
- function `GetPregeneratedValue(EntityName:String, EntityVersion:String, PropertyName:String, DriverProperties:PropertyList?)` -> String - Function to get a pregenerated value (like Number) before an entity is created
- function `GetConstraints(EntityName:String, EntityVersion:String, DriverProperties:PropertyList?)` -> PropertyDetail[] - Function to find all the constraints on all properties for a given entity name and version
- function `GetPregeneratedValue(EntityName:String, PropertyName:String, DriverProperties:PropertyList?)` -> String - Function to get a pregenerated value (like Number) before an entity is created
- function `GetConstraints(EntityName:String, EntityVersion:String, PropertyName:String, DriverProperties:PropertyList?)` -> PropertyDetail - Function to find all the constraints for a property on a given entity name and version
- function `GetConstraints(EntityName:String, PropertyName:String, DriverProperties:PropertyList?)` -> PropertyDetail - Function to find all the constraints for a property on a Windchill type

#### LibraryContainer : Container
_This library extends Container entity_ [ops=READ; capabilities=Notifiable]
- nav: `AssignedOptionSet`->ProdPlatformMgmt.OptionSet; `OptionPoolAliases`->ProdPlatformMgmt.ExpressionAlias[]; `OptionPool`->ProdPlatformMgmt.OptionPoolItem[]

#### FolderContent : WindchillEntity
_Folder Contents_ [ops=READ]
- props: `Description`:String; `Name`:String

#### ProductContainer : Container
_This product extends Container entity_ [ops=READ; capabilities=Notifiable]
- nav: `AssignedOptionSet`->ProdPlatformMgmt.OptionSet; `OptionPoolAliases`->ProdPlatformMgmt.ExpressionAlias[]; `OptionPool`->ProdPlatformMgmt.OptionPoolItem[]

#### Folder
_Folders_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Location`:String; `Name`:String
- nav: `Folders`->Folder[] (contained); `Contents`->FolderContent[] (contained); `FolderContents`->WindchillEntity[] (contained)

#### Site : Container
_This site extends Container entity_ [ops=READ; capabilities=Notifiable]

#### OrganizationContainer : Container
_This organization extends Container entity_ [ops=READ; capabilities=Notifiable]

### Complex types

#### PropertyDetail
_Property details for constraint list_
- props: `Container`:String (ro); `Entity`:String (ro); `Property`:String (ro); `DefaultValue`:String (ro); `LegalValues`:EnumType[] (ro); `Constraints`:Constraint[] (ro); `Visibility`:VisibilityItem (ro); `DefaultUnits`:String (ro)

#### Constraint
_Constraint type applied to this property_
- props: `Type`:String (ro); `Value`:String (ro); `ValueTwo`:String (ro)

#### VisibilityItem
_Describes the visibility for a property_
- props: `Create`:String; `Edit`:String; `EPMUpload`:String

#### PropertyItem
_Describes a single Property for constraints_
- props: `Name`:String; `Type`:String; `Value`:String

#### PropertyList
_A list of PropertyItems for constraints_
- props: `Items`:PropertyItem[]

