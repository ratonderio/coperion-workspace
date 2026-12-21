# PTC

- **Name:** PTC Common Domain
- **Description:** PTC Common Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/PTC`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/PTC/$metadata`  (raw copy: `windchill/PTC.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC`
PTC Common Domain

### Enums

- **AttributeTypeEnum**: ModelBased, InstanceBased, ServerCalculated, NonPersisted, Unknown

### Entity types

#### ExternalStoredData : ContentItem
_External Stored Data_ [ops=READ,CREATE,UPDATE,DELETE; has-content-stream]
- props: `DisplayName`:String (req); `ExternalLocation`:String

#### ContentInfo
_Content Info for stage 3 upload_ [ops=READ]
- props: `StreamId`:Int32; `FileSize`:Int32; `EncodedInfo`:String; `FileName`:String; `MimeType`:String; `PrimaryContent`:Boolean; `Category`:String; `Role`:String

#### ContentItem
_Content Items_ [ops=READ,CREATE,UPDATE,DELETE; has-content-stream; key=ID]
- props: `Category`:String (immutable); `Comments`:String; `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `Description`:String; `FormatIcon`:Icon (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ModifiedBy`:String (ro)
- nav: `Creator`->UserRef; `Modifier`->UserRef

#### URLData : ContentItem
_URL Data_ [ops=READ,CREATE,UPDATE,DELETE; has-content-stream]
- props: `DisplayName`:String (req); `UrlLocation`:String

#### ApplicationData : ContentItem
_Application Data_ [ops=READ,CREATE,UPDATE,DELETE; has-content-stream]
- props: `Content`:Hyperlink (ro); `FileName`:String; `FileSize`:Double; `Format`:String; `MimeType`:String

#### WindchillEntity
_Base type for Windchill entities_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro)

#### UserRef : WindchillEntity
_WTUser representation used in ContentItem. Full representation available via Core Links._ [ops=READ]
- props: `DistinguishedName`:String (ro); `EMail`:String; `FullName`:String; `Identity`:String (ro); `LastName`:String; `MobilePhoneNumber`:String; `Name`:String; `Status`:EnumType (ro); `UserDomain`:String

#### CacheDescriptor
_Cache Descriptor_ [ops=READ; key=ID]
- props: `FileNames`:String[]; `FolderId`:Int64; `ID`:String (ro); `MasterUrl`:String; `ReplicaUrl`:String; `StreamIds`:Int64[]; `VaultId`:Int64

#### ObjectReferenceable
_ObjectReferencables_ [ops=READ,UPDATE,DELETE; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `Identity`:String (ro); `LastModified`:DateTimeOffset (ro)

### Complex types

#### ClassificationInfo
_Used to configure attribute which is type of String having classification constraint._
- props: `ClfNodeInternalName`:String; `ClfNodeDisplayName`:String; `ClfNodeHierarchyDisplayName`:String; `ClassificationAttributes`:ClassificationAttribute[]

#### EnumTypeList
_A list of enum types_
- props: `Items`:EnumType[]

#### CSRFToken
_A complex type to help acquire a nonce through the use of the /PTC/GetCSRFToken()_
- props: `NonceKey`:String (ro); `NonceValue`:String (ro)

#### DomainDependencyInfo
_Information about dependencies between domains_
- props: `DomainName`:String; `DomainVersion`:String; `CircularDependency`:Boolean (nosort); `ConflictingVersion`:Boolean (nosort); `DependentDomains`:DomainDependencyInfo[] (nosort)

#### PropertyMetaInfo
_Locale dependent metadata for a property._
- props: `PropertyName`:String (nosort); `DisplayName`:String (nosort); `InternalName`:String (nosort); `IsRichText`:Boolean (nosort); `DataType`:String (nosort); `ReadOnly`:Boolean (nosort); `Common`:Boolean (nosort); `Required`:Boolean (nosort); `PropertyType`:AttributeTypeEnum (nosort); `GlobalName`:String (nosort); `Mapping`:String (nosort); `Formula`:String (nosort); `DateFormat`:String (nosort); `Currency`:Boolean (nosort); `Percent`:Boolean (nosort)

#### ServiceLevelDomainInfo
_Basic info about a domain_
- props: `path`:String; `name`:String; `description`:String; `id`:String; `htmlInfoFileName`:String; `deprecated`:String

#### NavigationPropertyMetaInfo
_Locale dependent metadata for a navigation property._
- props: `PropertyName`:String (nosort); `DisplayName`:String (nosort); `DataType`:String (nosort); `GlobalName`:String (nosort)

#### EntityMetaInfo
_Locale dependent metadata for an entity type._
- props: `EntityType`:String (nosort); `IsEntityTypeComplex`:Boolean (nosort); `BaseType`:String (nosort); `HasWindchillType`:Boolean (nosort); `IsInstantiable`:Boolean (nosort); `DisplayName`:String (nosort); `InternalName`:String (nosort); `PropertyInfo`:PropertyMetaInfo[] (nosort); `NavigationPropertyInfo`:NavigationPropertyMetaInfo[] (nosort)

#### EnumTypeConstraint
_Enumerated type constraint_
- props: `DefaultValue`:String (ro); `LegalValues`:EnumType[] (ro)

#### EnumType
_Used to for Windchill enumerated types. To get the valid legal values call the GetEnumTypeConstraint import function in the entity domain._
- props: `Value`:String; `Display`:String (ro,nosort)

#### Icon
_icon type_
- props: `Path`:String; `Tooltip`:String

#### QuantityOfMeasureType
_Used to for Windchill Quantity Of Measure types._
- props: `Value`:Double; `Unit`:String (nosort); `Precision`:Int64 (nosort); `Display`:String (ro,nosort)

#### Location
_A generic property that represents a location in space_
- props: `PointX`:Double; `PointY`:Double; `PointZ`:Double; `PointUnit`:String; `AngleX`:Double; `AngleY`:Double; `AngleZ`:Double; `AngleUnit`:String

#### Hyperlink
_Used to for Windchill Hyperlink types._
- props: `URL`:String; `Label`:String (nosort)

#### DomainDependencyInfoFlat
_Information about dependencies between domains_
- props: `ParentDomainName`:String; `ParentDomainVersion`:String; `ChildDomainName`:String; `ChildDomainVersion`:String; `CircularDependency`:Boolean; `ConflictingVersion`:Boolean; `DirectDependency`:Boolean

#### AssemblyInfo
_Object that represents an installed windchill assembly_
- props: `AssemblyId`:String; `AssemblyVersion`:String; `AssemblyName`:String

#### WorkInProgressType
_Used for Windchill work in progress state enumerated type._
- props: `Value`:String; `Display`:String (ro,nosort)

#### LifeCycleTemplate
_Represents a lifecycle template_
- props: `Name`:String; `States`:EnumType[]

#### ClassificationAttribute
_Used to configure classification attribute._
- props: `InternalName`:String; `DisplayName`:String; `Value`:String; `DisplayValue`:String

#### DownloadContentInfo
_A complex type to define content input parameter_
- props: `EntityVersion`:Int32; `ContentNavigationProperty`:String[] (req); `ContentFormatFilter`:String[]; `ContentNameSuffix`:String
- nav: `ContentHolder`->WindchillEntity

### Unbound operations

- action `DownloadContentAsZip(DownloadContentInfos:DownloadContentInfo[])` -> Stream - Downloads content as zip
- function `GetEnumTypeConstraint(entityName:String, propertyName:String)` -> EnumTypeConstraint - Function to find valid Windchill enumerated value pairs. See PTC.EnumType.
- function `GetCSRFToken()` -> CSRFToken - This will return a CSRF Token (nonce) for this particular Windchill session.
- function `IsAssemblyInstalled(assemblyName:String)` -> Boolean - This will check if particular assembly is installed or not.
- function `GetAllStates()` -> EnumTypeList - Function to get a list of all valid lifecycle states in Windchill.
- function `GetWindchillMetaInfo()` -> EntityMetaInfo[] - Function to get locale dependent Windchill metadata for entities and complex types present in a given domain.
- function `GetWindchillMetaInfo(IncludeAncestorProperty:Boolean)` -> EntityMetaInfo[] - Function to get locale dependent Windchill metadata for entities and complex types present in a given domain with option to include inherited properties for the entities and complex types.
- function `GetWindchillMetaInfo(EntityName:String)` -> EntityMetaInfo - Function to get locale dependent Windchill metadata for a given entity or complex type name.
- function `GetWindchillMetaInfo(EntityName:String, IncludeAncestorProperty:Boolean)` -> EntityMetaInfo - Function to get locale dependent Windchill metadata for a given entity or complex type name with option to include inherited properties for the entity or complex type.
- function `GetWindchillMetaInfo(EntityName:String, IncludeDescendants:Boolean)` -> EntityMetaInfo[] - Function to get locale dependent Windchill metadata for a given entity or complex type name with option to include inherited properties for the entity or complex type.
- function `GetDocumentedDomains()` -> ServiceLevelDomainInfo[] - Returns a list of Domains that are included in the documentation tool
- function `GetJWTFormRendererUrl()` -> String - Return the URL for JWT Form renderer servlet.
- function `GetDependencyGraphFlat()` -> DomainDependencyInfoFlat[] - Get all domain dependencies as a flat list
- function `GetDependencyGraphFlat(DomainName:String, DomainVersion:String?)` -> DomainDependencyInfoFlat[] - Get all domain dependencies as a flat list
- function `GetDependentDomains(DomainName:String, DomainVersion:String?, Depth:Int16?)` -> DomainDependencyInfo[] - Get domains imported by a domain passed as a parameter
- function `GetDependentDomains(DomainName:String, Depth:Int16?)` -> DomainDependencyInfo[] - Get domains imported by a domain passed as a parameter
- function `GetWindchillVersion()` -> AssemblyInfo[] - This function returns a list of ComplexType, each complex type representing an installed module with its version.

