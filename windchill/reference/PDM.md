# PDM

- **Name:** Windchill Domain
- **Description:** Conglomerate of all PDM domains
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/PDM`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/PDM/$metadata`  (raw copy: `windchill/PDM.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.PDM`
Conglomerate of all PDM domains

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| VendorParts | ProdMgmt.VendorPart | READ |
| ChangeNotices | ChangeMgmt.ChangeNotice | READ |
| Parts | ProdMgmt.Part | READ |
| Variances | ChangeMgmt.Variance | READ |
| Manufacturers | SupplierMgmt.Manufacturers | READ |
| Choices | ProdPlatformMgmt.Choice | READ |
| NavigationCriterias | NavCriteria.NavigationCriteria | READ |
| Groups | PrincipalMgmt.Group | READ |
| SupplierParts | ProdMgmt.SupplierPart | READ |
| Containers | DataAdmin.Container | READ |
| LicenseGroups | PrincipalMgmt.LicenseGroup | READ |
| ManufacturerParts | ProdMgmt.ManufacturerPart | READ |
| Notes | DynamicDocMgmt.Note | READ |
| Changeables | ChangeMgmt.Changeable | READ |
| ChangeTasks | ChangeMgmt.ChangeTask | READ |
| Documents | DocMgmt.Document | READ |
| ChangeRequests | ChangeMgmt.ChangeRequest | READ |
| BurstConfigurations | DynamicDocMgmt.BurstConfiguration | READ |
| Users | PrincipalMgmt.User | READ |
| CADDocuments | CADDocumentMgmt.CADDocument | READ |
| SourcingContexts | SupplierMgmt.SourcingContext | READ |
| VariantSpecifications | ProdPlatformMgmt.VariantSpecification | READ |
| Options | ProdPlatformMgmt.Option | READ |
| Vendors | SupplierMgmt.Vendors | READ |
| PartEffectivityContexts | EffectivityMgmt.PartEffectivityContext | READ |
| Suppliers | SupplierMgmt.Suppliers | READ |
| OptionSets | ProdPlatformMgmt.OptionSet | READ |
| Principals | PrincipalMgmt.Principal | READ |
| Representations | Visualization.Representation | READ |
| CachedNavigationCriterias | NavCriteria.CachedNavigationCriteria |  |
| DynamicDocuments | DynamicDocMgmt.DynamicDocument | READ |
| ProblemReports | ChangeMgmt.ProblemReport | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

## Schema `PTC.DocMgmt`
PTC Document Management Domain

### Entity types

#### EPLANPDF : PAC5CADDocument
_Generated from type LOCAL.DEFAULT.EPLANPDF_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5Calculations : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Calculations_ [ops=READ; capabilities=Notifiable,Workable]

#### ArtworkSpec : GovDocument
_Generated from type local.spg.PAC5.ArtworkSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### DocumentUsageLink
_Document usage link_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `StructureOrder`:Int64 (ro)
- nav: `DocUsedBy`->Document; `DocUses`->Document

#### InterCommData : Document
_Generated from type com.ptc.InterCommData_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5Manual : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Manual_ [ops=READ; capabilities=Notifiable,Workable]
- props: `HISTORICNAME`:String

#### General : Document
_Generated from type LOCAL.DEFAULT.General_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5Certifications : PAC5ReferenceDocument
_Generated from type LOCAL.DEFAULT.PAC5Certifications_ [ops=READ; capabilities=Notifiable,Workable]
- props: `VALIDPERIODEND`:Date; `VALIDPERIODSTART`:Date

#### ContentInfo
_Content Info for stage 3 upload_ [ops=READ]
- props: `StreamId`:Int64; `FileSize`:Int64; `EncodedInfo`:String; `FileName`:String; `MimeType`:String; `PrimaryContent`:Boolean

#### PerformanceSpec : GovDocument
_Generated from type local.spg.PAC5.PerformanceSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5CADDocument : Document
_Generated from type LOCAL.DEFAULT.PAC5CADDocument_ [ops=READ; capabilities=Notifiable,Workable]
- props: `CUSTOMER`:String; `DESCRIPTION`:String; `DOCUMENTCLASSIFICATION`:String; `LINEITEM`:String; `MODELEDBY`:String; `PARTNUMBER`:String; `PROJECTNUMBER`:String

#### SurfaceSpec : GovDocument
_Generated from type local.spg.PAC5.SurfaceSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### Cert : KnowDocument
_Generated from type local.spg.PAC5.Cert_ [ops=READ; capabilities=Notifiable,Workable]

#### ProcessSpec : GovDocument
_Generated from type local.spg.PAC5.ProcessSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### Calc : KnowDocument
_Generated from type local.spg.PAC5.Calc_ [ops=READ; capabilities=Notifiable,Workable]

#### NonNativeDrawing : GovDocument
_Generated from type local.spg.PAC5.NonNativeDrawing_ [ops=READ; capabilities=Notifiable,Workable]

#### ReferenceDocument : Document
_Generated from type com.ptc.ReferenceDocument_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5Microstation : PAC5CADDocument
_Generated from type LOCAL.DEFAULT.PAC5Microstation_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5ChangeManagement : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5ChangeManagement_ [ops=READ; capabilities=Notifiable,Workable]

#### FinishSpec : GovDocument
_Generated from type local.spg.PAC5.FinishSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### DocStructure
_Doc Structure_ [ops=READ]
- props: `DocumentID`:String; `DocumentUseID`:String; `HasChildren`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `TreeId`:String
- nav: `Document`->Document; `DocumentUse`->DocumentUse; `Structure`->DocStructure[] (contained)

#### PAC5Quality : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Quality_ [ops=READ; capabilities=Notifiable,Workable]

#### ColorSpec : GovDocument
_Generated from type local.spg.PAC5.ColorSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### DocumentUse : WindchillEntity
_Document usage link_ [ops=READ]
- props: `ObjectType`:String (ro); `StructureOrder`:Int64 (ro)

#### KnowDocument : ReferenceDocument
_Generated from type LOCAL.CUSTOM.KnowDocument_ [ops=READ; capabilities=Notifiable,Workable]

#### Minutes : Document
_Generated from type LOCAL.DEFAULT.Minutes_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5Manufacturing : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Manufacturing_ [ops=READ; capabilities=Notifiable,Workable]

#### EngKnowDoc : KnowDocument
_Generated from type local.spg.PAC5.EngKnowDoc_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5DataSheet : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5DataSheet_ [ops=READ; capabilities=Notifiable,Workable]

#### GovDocument : Document
_Generated from type LOCAL.CUSTOM.GovDocument_ [ops=READ; capabilities=Notifiable,Workable]

#### DataSheet : KnowDocument
_Generated from type local.spg.PAC5.DataSheet_ [ops=READ; capabilities=Notifiable,Workable]

#### MfgKnowDoc : KnowDocument
_Generated from type local.spg.PAC5.MfgKnowDoc_ [ops=READ; capabilities=Notifiable,Workable]

#### Agenda : Document
_Generated from type LOCAL.DEFAULT.Agenda_ [ops=READ; capabilities=Notifiable,Workable]

#### Plan : Document
_Generated from type LOCAL.DEFAULT.Plan_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5ReferenceDocument : ReferenceDocument
_Generated from type LOCAL.DEFAULT.PAC5ReferenceDocument_ [ops=READ; capabilities=Notifiable,Workable]
- props: `DESCRIPTION`:String; `DOCUMENTCLASSIFICATION`:String; `PROJECTNUMBER`:String

#### Presentation : Document
_Generated from type LOCAL.DEFAULT.Presentation_ [ops=READ; capabilities=Notifiable,Workable]

#### ISO_DOCUMENTS : Document
_Generated from type LOCAL.DEFAULT.ISO_DOCUMENTS_ [ops=READ; capabilities=Notifiable,Workable]
- props: `DESCRIPTION`:String; `ISO_DOC_CAT`:EnumType (ro); `ISO_DOC_SUBCAT`:EnumType (ro); `ISO_LOCATION`:EnumType (ro)

#### PAC5Engineering : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Engineering_ [ops=READ; capabilities=Notifiable,Workable]

#### TranslationDocument : Document
_Generated from type com.ptc.tml.TranslationDocument_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5ELECTRICAL : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5ELECTRICAL_ [ops=READ; capabilities=Notifiable,Workable]

#### Manual : KnowDocument
_Generated from type local.spg.PAC5.Manual_ [ops=READ; capabilities=Notifiable,Workable]

#### MaterialSpec : GovDocument
_Generated from type local.spg.PAC5.MaterialSpec_ [ops=READ; capabilities=Notifiable,Workable]

#### ShippingArt : KnowDocument
_Generated from type local.spg.PAC5.ShippingArt_ [ops=READ; capabilities=Notifiable,Workable]

#### GeneralCADDocument : PAC5CADDocument
_Generated from type LOCAL.DEFAULT.GeneralCADDocument_ [ops=READ; capabilities=Notifiable,Workable]

#### PAC5Document : Document
_Generated from type LOCAL.DEFAULT.PAC5Document_ [ops=READ; capabilities=Notifiable,Workable]
- props: `DESCRIPTION`:String; `DOCUMENTCLASSIFICATION`:String; `PROJECTNUMBER`:String

#### Document : WindchillEntity
_Documents_ [ops=READ; capabilities=Notifiable,Workable]
- props: `CabinetName`:String (ro); `ChangeStatus`:Icon (ro); `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `Description`:String; `DocTypeName`:String (ro); `FolderLocation`:String (ro); `FolderName`:String (ro); `GeneralStatus`:Icon (ro); `Identity`:String (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `Revision`:String (ro); `ShareStatus`:Icon (ro); `State`:EnumType (ro); `Title`:String; `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `DocUsageLinks`->DocumentUsageLink[] (contained); `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `Versions`->Document[]; `PrimaryContent`->ContentItem (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Folder`->DataAdmin.Folder; `Revisions`->Document[]; `Attachments`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> Document

## Schema `PTC`
PTC Common Domain

### Enums

- **AttributeTypeEnum**: ModelBased, InstanceBased, ServerCalculated, NonPersisted, Unknown

### Entity types

#### ContentInfo
_Content Info for stage 3 upload_ [ops=READ]
- props: `StreamId`:Int32; `FileSize`:Int32; `EncodedInfo`:String; `FileName`:String; `MimeType`:String; `PrimaryContent`:Boolean; `Category`:String; `Role`:String

#### ObjectReferenceable
_ObjectReferencables_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `Identity`:String (ro); `LastModified`:DateTimeOffset (ro)

#### CacheDescriptor
_Cache Descriptor_ [ops=READ; key=ID]
- props: `FileNames`:String[]; `FolderId`:Int64; `ID`:String (ro); `MasterUrl`:String; `ReplicaUrl`:String; `StreamIds`:Int64[]; `VaultId`:Int64

#### URLData : ContentItem
_URL Data_ [ops=READ; has-content-stream]
- props: `DisplayName`:String (req); `UrlLocation`:String

#### UserRef : WindchillEntity
_WTUser representation used in ContentItem. Full representation available via Core Links._ [ops=READ]
- props: `DistinguishedName`:String (ro); `EMail`:String; `FullName`:String; `Identity`:String (ro); `LastName`:String; `MobilePhoneNumber`:String; `Name`:String; `Status`:EnumType (ro); `UserDomain`:String

#### ExternalStoredData : ContentItem
_External Stored Data_ [ops=READ; has-content-stream]
- props: `DisplayName`:String (req); `ExternalLocation`:String

#### WindchillEntity
_Base type for Windchill entities_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro)

#### ApplicationData : ContentItem
_Application Data_ [ops=READ; has-content-stream]
- props: `Content`:Hyperlink (ro); `FileName`:String; `FileSize`:Double; `Format`:String; `MimeType`:String

#### ContentItem
_Content Items_ [ops=READ; has-content-stream; key=ID]
- props: `Category`:String (immutable); `Comments`:String; `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `Description`:String; `FormatIcon`:Icon (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ModifiedBy`:String (ro)
- nav: `Creator`->UserRef; `Modifier`->UserRef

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

## Schema `PTC.DataAdmin`
PTC Data Administration domain

### Entity types

#### LibraryContainer : Container
_This library extends Container entity_ [ops=READ; capabilities=Notifiable]
- nav: `AssignedOptionSet`->ProdPlatformMgmt.OptionSet; `OptionPoolAliases`->ProdPlatformMgmt.ExpressionAlias[]; `OptionPool`->ProdPlatformMgmt.OptionPoolItem[]

#### OrganizationContainer : Container
_This organization extends Container entity_ [ops=READ; capabilities=Notifiable]

#### Folder
_Folders_ [ops=READ; capabilities=Notifiable; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Location`:String; `Name`:String
- nav: `Folders`->Folder[] (contained); `Contents`->FolderContent[] (contained); `FolderContents`->WindchillEntity[] (contained)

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

#### FolderContent : WindchillEntity
_Folder Contents_ [ops=READ]
- props: `Description`:String; `Name`:String

#### ProductContainer : Container
_This product extends Container entity_ [ops=READ; capabilities=Notifiable]
- nav: `AssignedOptionSet`->ProdPlatformMgmt.OptionSet; `OptionPoolAliases`->ProdPlatformMgmt.ExpressionAlias[]; `OptionPool`->ProdPlatformMgmt.OptionPoolItem[]

#### Site : Container
_This site extends Container entity_ [ops=READ; capabilities=Notifiable]

#### ProjectContainer : Container
_This Project extends Container entity_ [ops=READ; capabilities=Notifiable]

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

## Schema `PTC.PrincipalMgmt`
PTC Principal Management Domain

### Entity types

#### LicenseGroup : Group
_LicenseGroups_ [ops=READ]

#### Principal : WindchillEntity
_Principals_ [ops=READ]
- props: `DistinguishedName`:String (ro); `Identity`:String (ro); `Name`:String; `Status`:EnumType (ro)

#### User : Principal
_Users_ [ops=READ]
- props: `AllowLDAPSynchronization`:Boolean; `AlternateUserName1`:String; `AlternateUserName2`:String; `AlternateUserName3`:String; `AlternateUserName4`:String; `EMail`:String; `FaxNumber`:String; `FullName`:String; `LastName`:String; `MobilePhoneNumber`:String; `OrganizationName`:String; `PersonalCabinetDomain`:String; `PostalAddress`:String; `TelephoneNumber`:String; `UserDomain`:String; `UserPreferredLanguage`:String; `WebSite`:String
- nav: `Groups`->Group[]; `LicenseGroups`->LicenseGroup[]

#### Group : Principal
_Groups_ [ops=READ]
- props: `Description`:String (ro); `DomainName`:String (ro)
- nav: `Users`->User[]

#### Organization : Group
_Organizations_ [ops=READ]
- props: `BusinessClassification`:String (ro); `ConferencingID`:String (ro); `ConferencingURL`:String (ro); `InternetDomain`:String (ro); `OrganizationID`:OrgId (ro); `PostalAddress`:String (ro); `WebSite`:String (ro)

### Complex types

#### OrgId
_Organization identifier_
- props: `CodingSystem`:String; `UniqueIdentifier`:String

## Schema `PTC.ProdPlatformMgmt`
Provides basic Options and Variants capabilities

### Entity types

#### IndependentAssignedExpression : WindchillEntity
_An independent assigned expression_ [ops=READ; capabilities=Workable]
- props: `AssignmentType`:EnumType; `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `Definition`:String (ro); `ExpressionItems`:AssignedExpressionItem[] (ro); `IsBasic`:Boolean; `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String; `Number`:String (req); `Revision`:String (ro); `State`:EnumType (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `Context`->DataAdmin.Container; `Versions`->IndependentAssignedExpression[]; `Effectivities`->EffectivityMgmt.Effectivity[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->IndependentAssignedExpression[]; `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> IndependentAssignedExpression

#### ExpressionAlias : WindchillEntity
_The base type for ExpressionAliases_ [ops=READ]
- props: `CreatedBy`:String (ro); `Definition`:String (ro); `Description`:String (ro); `ExpressionItems`:AssignedExpressionItem[] (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String (req); `Revision`:String (ro); `State`:EnumType (ro); `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `AssignedTo`->WindchillEntity; `UsedIn`->ExpressionAlias; `Context`->DataAdmin.Container; `Versions`->ExpressionAlias[]; `Creator`->PrincipalMgmt.User; `Revisions`->ExpressionAlias[]; `Modifier`->PrincipalMgmt.User
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### VariantSpecification : WindchillEntity
_Type for Variant Specification objects._ [ops=READ; capabilities=Workable]
- props: `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `Description`:String; `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ManagedAs`:EnumType (ro); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String (req); `ObjectType`:String (ro); `Revision`:String (ro); `State`:EnumType (ro); `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `NavigationCriteria`->NavCriteria.NavigationCriteria; `ConfigurableModule`->ProdMgmt.Part; `OptionSet`->OptionSet; `Context`->DataAdmin.Container; `ModuleVariantInformationLinks`->ModuleVariantInformationLink[]; `Versions`->VariantSpecification[]; `PrimaryContent`->ContentItem (contained); `Creator`->PrincipalMgmt.User; `Revisions`->VariantSpecification[]; `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> VariantSpecification

#### SalesChoice : Choice
_A type for Sales Choices_ [ops=READ]
- nav: `SalesOption`->SalesOption

#### SalesOption : Option
_A type for Sales Options_ [ops=READ]
- nav: `SalesChoices`->SalesChoice[]

#### OptionGroup : OptionPoolItem
_A group of options_ [ops=READ]
- props: `Name`:String (req)
- nav: `Options`->Option[]

#### ModuleVariantInformationLink : WindchillEntity
_Module Variant Information Link._ [ops=READ]
- props: `ObjectType`:String (ro)
- nav: `LinkedTo`->VariantSpecification; `LinkedFrom`->ProdMgmt.Part

#### DesignOption : Option
_A type for Design Options_ [ops=READ]
- nav: `DesignChoices`->DesignChoice[]

#### OptionSetAssignableEntity
_The type that represents the OptionSetAssignableEntity_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `Identity`:String; `LastModified`:DateTimeOffset (ro)
- nav: `AssignedOptionSet`->OptionSet

#### OptionPoolItem
_An abstract base type representing items that can be contained in an option pool._ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `Identity`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `Context`->DataAdmin.Container

#### OptionSet
_The type that represents the OptionSet_ [ops=READ; key=ID]
- props: `AllowDateEffectivityForChoices`:Boolean (req); `AllowExcludeChoices`:Boolean (req); `AllowExpressionsToNonConfigurableItems`:Boolean (req); `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ManageLocalRuleChangesIndependentOfOptionSet`:Boolean (req); `Merged`:Boolean; `ModifiedBy`:String (ro); `Name`:String (req); `ReferenceOptionPoolRulesAutomatically`:Boolean (req); `Revision`:String (ro); `State`:EnumType (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `Options`->Option[]; `Context`->DataAdmin.Container; `Versions`->OptionSet[]; `Creator`->PrincipalMgmt.User; `Revisions`->OptionSet[]; `Modifier`->PrincipalMgmt.User
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetAllVariantSpecifications()` -> VariantSpecification[]

#### Choice
_The abstract base type for Choices_ [ops=READ; key=ID]
- props: `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `Description`:String; `DisplayName`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String; `State`:EnumType (ro)
- nav: `Option`->Option; `Context`->DataAdmin.Container; `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### DesignChoice : Choice
_A type for Design Choices_ [ops=READ]
- nav: `DesignOption`->DesignOption

#### Option : OptionPoolItem
_The abstract base type for Options_ [ops=READ]
- props: `AllowFalseChoices`:Boolean; `CreatedBy`:String (ro); `ModifiedBy`:String (ro); `Name`:String (req); `Required`:Boolean (req); `SingleChoiceSelection`:Boolean (req)
- nav: `OptionGroup`->OptionGroup; `Choices`->Choice[]; `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

### Complex types

#### OptionSetAssignableListItem
_Complex type list item which represents OptionSet Assignable object and associated OptionSets._
- props: `OptionSetAssignableId`:String
- nav: `AssignedOptionSet`->OptionSet; `OptionSetAssignable`->OptionSetAssignableEntity

#### PartsToVariantSpecificationsListItem
_Complex type item which represents Parts and associated VariantSpecifications._
- props: `PartId`:String
- nav: `VariantSpecifications`->VariantSpecification[] (contained)

#### AssignedExpression
_Assigned expresion data (both composite definition and individual expression items)_
- props: `ExpressionAssignableID`:String (ro); `Definition`:String (ro); `DetailItems`:AssignedExpressionItem[]

#### AssignedExpressionItem
_Individual expression assignment item_
- props: `Expression`:String; `Description`:String

## Schema `PTC.ProdMgmt`
PTC Product Management Domain

### Entity types

#### FlowItem : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.FlowItem_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustPO`:String[] (ro); `LOCALCUSTOMPartAtrCustShipTo`:String[] (ro); `LOCALCUSTOMPartAtrCustSoldTo`:String[] (ro); `LOCALCUSTOMPartAtrCustTagNum`:String; `LOCALCUSTOMPartAtrDescription`:String; `LOCALCUSTOMPartAtrEndCust`:String[] (ro)

#### LOCALCUSTOMPart : Part
_Generated from type LOCAL.CUSTOM.Part_ [ops=READ; capabilities=Notifiable,Workable]

#### BOM
_Bill Of Materials_ [ops=READ]
- props: `PartId`:String; `PartUseId`:String; `PartName`:String; `PartNumber`:String
- nav: `Part`->Part; `PartUse`->PartUse (contained); `Occurrences`->UsageOccurrence[] (contained); `Components`->BOM[] (contained)

#### ReplacementPart : WindchillEntity
_General information about the Part selected for the replacement_ [ops=READ]
- props: `AltReplacementType`:String (ro); `ConfigurableModule`:EnumType; `DefaultTraceCode`:EnumType (req); `DefaultUnit`:EnumType (req); `EndItem`:Boolean (req); `Identity`:String (ro); `Name`:String (req); `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `ReferenceDesignatorRange`:String (ro); `SubReplacementType`:String (ro); `TypeIcon`:Icon (ro)
- nav: `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization

#### PartAlternateLink : WindchillEntity
_Part alternate link_ [ops=READ]
- props: `ObjectType`:String (ro); `ReplacementType`:EnumType (ro); `TwoWay`:Boolean (req); `TypeIcon`:Icon (ro)
- nav: `AlternatePart`->Part; `Alternate`->ReplacementPart (contained); `AlternateFor`->ReplacementPart (contained)

#### BuyOut : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.BuyOut_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustTagNum`:String; `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### ElectricalPart : Part
_This electrical part extends Parts entity_ [ops=READ; capabilities=Notifiable,Workable]

#### SupplierPart : Part
_SupplierParts_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMProdAtrTemplateType`:String[] (ro)
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> SupplierPart
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]

#### PartSubstituteLink : WindchillEntity
_Part substitute link_ [ops=READ]
- props: `ObjectType`:String (ro); `Quantity`:Double; `ReferenceDesignator`:String; `ReplacementType`:EnumType (ro); `TypeIcon`:Icon (ro); `Unit`:EnumType
- nav: `SubstitutePart`->Part; `Substitute`->ReplacementPart (contained); `SubstituteFor`->PartUse (contained)

#### System : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.System_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustShipTo`:String[] (ro); `LOCALCUSTOMPartAtrCustSoldTo`:String[] (ro); `LOCALCUSTOMPartAtrDescription`:String; `LOCALCUSTOMPartAtrEndCust`:String[] (ro); `LOCALCUSTOMProdAtrCustPO`:String[] (ro)

#### Part : WindchillEntity
_Parts_ [ops=READ; capabilities=Notifiable,Workable]
- props: `AlternateNumber`:EnumType (ro); `AssemblyMode`:EnumType (req); `BOMType`:EnumType (ro); `CabinetName`:String (ro); `ChangeStatus`:Icon (ro); `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `ConfigurableModule`:EnumType; `CreatedBy`:String (ro); `DefaultTraceCode`:EnumType (req); `DefaultUnit`:EnumType (req); `EndItem`:Boolean (req); `FolderLocation`:String (ro); `FolderName`:String (ro); `GatheringPart`:Boolean (req); `GeneralStatus`:Icon (ro); `Identity`:String (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String; `OEMPartSourcingStatus`:SupplierMgmt.PreferenceData[] (ro); `ObjectType`:String (ro); `OrganizationName`:String (ro); `PhantomManufacturingPart`:Boolean (req); `Revision`:String (ro); `ShareStatus`:Icon (ro); `Source`:EnumType (req); `State`:EnumType (ro); `Supersedes`:Icon (ro); `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro); `View`:String; `WorkInProgressState`:WorkInProgressType (ro)
- nav: `Uses`->PartUse[] (contained); `UsedBy`->Part[]; `DescribedBy`->PartDescribeLink[] (contained); `References`->PartReferenceLink[] (contained); `Alternates`->PartAlternateLink[] (contained); `Substitutes`->PartSubstituteLink[] (contained); `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `AssignedOptionSet`->ProdPlatformMgmt.OptionSet; `PartDocAssociations`->CADDocumentMgmt.PartDocAssociation[] (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->Part[]; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained); `ModuleVariantInformationLinks`->ProdPlatformMgmt.ModuleVariantInformationLink[]; `Versions`->Part[]; `Effectivities`->EffectivityMgmt.Effectivity[] (contained); `AXLEntries`->AXLEntry[] (contained); `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetDynamicStructureRepresentation(EnableQuickView:Boolean)` -> Hyperlink
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String?, EnableQuickView:Boolean)` -> Hyperlink
- function `GetDynamicStructureRepresentation()` -> Hyperlink
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String?)` -> Hyperlink
- function `GetDynamicStructureRepresentationPVZ(IncludeAnnotations:Boolean)` -> Stream
- function `GetDynamicStructureRepresentationPVZ(NavigationCriteriaId:String?, IncludeAnnotations:Boolean)` -> Stream
- function `IsCheckoutAllowed()` -> Part
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]
- function `GetAssignedExpression()` -> ProdPlatformMgmt.AssignedExpression

#### RawMaterial : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.RawMaterial_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### LineItem : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.LineItem_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustTagNum`:String; `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### Software : LOCALCUSTOMPart
_Generated from type local.spg.PAC5.Software_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro)

#### VendorReplacementPart : ReplacementPart
_General information about the Vendor Part selected for the replacement_ [ops=READ]

#### PartContent : DataAdmin.FolderContent
_This extends FolderContent entity_ [ops=READ]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `Part`->Part; `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### VendorPart : SupplierPart
_VendorParts_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg); `VendorName`:String[] (ro)
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> VendorPart
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]

#### UsageOccurrence : WindchillEntity
_Part usage occurrence_ [ops=READ]
- props: `BuildStatus`:EnumType; `ComponentID`:Int64; `Location`:OccurrenceLocation; `ReferenceDesignator`:String
- function `GetAssignedExpression()` -> ProdPlatformMgmt.AssignedExpression

#### PartStructureItem
_Part Structure Item_ [ops=READ]
- props: `PartId`:String; `HasChildren`:Boolean; `PartUseId`:String; `PartName`:String; `PartNumber`:String; `PathId`:String; `Resolved`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `PVTreeId`:String; `PVParentTreeId`:String
- nav: `Part`->Part; `PartUse`->PartUse (contained); `Occurrence`->UsageOccurrence (contained); `Components`->PartStructureItem[] (contained); `Alternates`->PartAlternateLink[] (contained); `Substitutes`->PartSubstituteLink[] (contained)

#### PartUse : WindchillEntity
_Part usage link_ [ops=READ]
- props: `FindNumber`:String; `LineNumber`:Int64; `ObjectType`:String (ro); `PartOccurrenceAssignedExpression`:String[] (ro); `Quantity`:Double (req); `ReferenceDesignatorRange`:String (ro); `TraceCode`:EnumType (req); `Unit`:EnumType (req)
- nav: `Uses`->Part; `UsedBy`->Part; `Occurrences`->UsageOccurrence[] (contained)
- function `GetAssignedExpression()` -> ProdPlatformMgmt.AssignedExpression

#### SemiFinished : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.SemiFinished_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### ManufacturerReplacementPart : ReplacementPart
_General information about the Manufacturer Part selected for the replacement_ [ops=READ]

#### AXLEntry : WindchillEntity
_AML / AVL Entries_ [ops=READ]
- props: `ManufacturerPartSourcingStatus`:SupplierMgmt.SourcingStatus; `ObjectType`:String (ro); `VendorPartSourcingStatus`:SupplierMgmt.SourcingStatus
- nav: `SourcingContext`->SupplierMgmt.SourcingContext; `ManufacturerPartReference`->ManufacturerPart; `VendorPartReference`->VendorPart; `OEMPartReference`->Part

#### SupplierReplacementPart : ReplacementPart
_General information about the Supplier Part selected for the replacement_ [ops=READ]

#### PartDescribeLink : WindchillEntity
_Part describe link_ [ops=READ]
- props: `ObjectType`:String (ro)
- nav: `Describes`->Part; `DescribedBy`->DocMgmt.Document

#### ManufacturerPart : SupplierPart
_ManufacturerParts_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg); `ManufacturerName`:String[] (ro)
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> ManufacturerPart
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]

#### SalesOrder : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.SalesOrder_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustPO`:String[] (ro); `LOCALCUSTOMPartAtrCustShipTo`:String[] (ro); `LOCALCUSTOMPartAtrCustSoldTo`:String[] (ro); `LOCALCUSTOMPartAtrEndCust`:String[] (ro); `LOCALCUSTOMPartAtrProjectManagement`:String[] (ro)

#### PartReferenceLink
_Part reference link_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `ReferencedBy`->Part; `References`->DocMgmt.Document

#### PartsReportListItem
_Parts List Report_ [ops=READ]
- props: `ID`:String; `Name`:String; `Number`:String; `HasChildren`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `Resolved`:Boolean; `Quantity`:Double (req); `Unit`:EnumType
- nav: `Part`->Part

#### LocalPart : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.LocalPart_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

### Complex types

#### OccurrenceLocation : Location
_Property for Uses Occurrence Location_

#### PartsListItem
_Item of a parts list with an aggregate quantity of a part in a BOM._
- props: `Quantity`:Double (req); `Unit`:EnumType
- nav: `Part`->Part; `PartUses`->PartUse[] (contained)

## Schema `PTC.NavCriteria`
PTC NavigationCriteria

### Entity types

#### CachedNavigationCriteria
_Cached Navigation Criteria that is cached in a server-side cache manager_ [ops=READ; key=ID]
- props: `ID`:String; `Name`:String; `ApplyToTopLevelObject`:Boolean; `UseDefaultForUnresolved`:Boolean; `SharedToAll`:Boolean; `ApplicableType`:String (req); `Centricity`:Boolean; `HideUnresolvedDependents`:Boolean; `Filters`:Filter[]; `ConfigSpecs`:ConfigSpec[]; `ApplicationName`:String

#### NavigationCriteria
_NavigationCriterias_ [ops=READ; key=ID]
- props: `ApplicableType`:String (req); `ApplicationName`:String; `ApplyToTopLevelObject`:Boolean; `Centricity`:Boolean; `ConfigSpecs`:ConfigSpec[]; `CreatedOn`:DateTimeOffset (ro); `Filters`:Filter[]; `HideUnresolvedDependents`:Boolean; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Name`:String; `SharedToAll`:Boolean; `UseDefaultForUnresolved`:Boolean

### Complex types

#### PlantAttributeStructFilterRule
_PlantAttributeStructFilterRule_
- props: `RuleOrder`:Int32; `ObjectTypeIdentifier`:String (req); `LinkTypeIdentifier`:String (req); `Expressions`:PlantAttributeStructFilterRuleExpression[]

#### OccurrencePathFilter : PathFilter
_OccurrencePathFilter_

#### SelectedChoice
_Provides information about what choices are selected in an Option Filter_
- props: `ID`:String; `Name`:String

#### EPMDocPromotionNoticeConfigSpec : PromotionNoticeConfigSpec
_EPMDocPromotionNoticeConfigSpec. Maps to Promotion Request in MSR_

#### PathFilterTableRowItem
_Property for PathReference_
- props: `SelectedNodeIdentifier`:String; `DisplayPath`:String; `InternalPath`:String; `Selected`:Boolean

#### BoxSpatialFilter : SpatialFilter
_BoxSpatialFilter_
- props: `XMin`:Double; `XMax`:Double; `YMin`:Double; `YMax`:Double; `ZMin`:Double; `ZMax`:Double; `Unit`:String

#### ConfigSpec
_ConfigSpec_

#### EPMDocStandardConfigSpec : ConfigSpec
_EPMDocStandardConfigSpec. Maps to Latest in MSR_
- props: `WorkingIncluded`:Boolean; `LifeCycleState`:EnumType

#### OptionFilterConfigSpec : ConfigSpec
_OptionFilterConfigSpec to represent the ATORuleConfigSpec_
- props: `LifeCycleState`:EnumType; `LatestActive`:Boolean; `LifeCycleActive`:Boolean; `EffActive`:Boolean; `EffectiveDate`:DateTimeOffset

#### WTPartEffectivityDateConfigSpec : ConfigSpec
_WTPartEffectivityDateConfigSpec_
- props: `EffectiveDate`:DateTimeOffset (req); `EffectiveContext`:String; `View`:String; `Variation1`:EnumType; `Variation2`:EnumType

#### OptionFilter : Filter
_A filter for a structure which changes as a result of making configuration selections._
- props: `DisableRuleChecking`:Boolean (ro); `OverrideOptionSetRevision`:String; `OptionFilterConfigSpecs`:ConfigSpec[]; `FilterMode`:OptionFilterMode; `ChoiceValues`:SelectedChoice[]

#### Filter
_Filters_

#### AttributeFilter : Filter
_AttributeStructFilter_
- props: `Rules`:AttributeStructFilterRule[]

#### WTPartStandardConfigSpec : ConfigSpec
_WTPartStandardConfigSpec_
- props: `WorkingIncluded`:Boolean; `View`:String; `LifeCycleState`:EnumType; `Variation1`:EnumType; `Variation2`:EnumType

#### PromotionNoticeConfigSpec : ConfigSpec
_PromotionNoticeConfigSpec_
- props: `PromotionNotice`:String (req)

#### EPMDocBaselineConfigSpec : BaselineConfigSpec
_EPMDocBaselineConfigSpec. Maps to Baseline in MSR_

#### BaselineConfigSpec : ConfigSpec
_BaselineConfigSpec_
- props: `Baseline`:String (req)

#### UsesPathFilter : PathFilter
_UsesPathFilter is a type of filter that can be used to provide a path filter on a CAD Document structure._

#### PathFilter : Filter
_PathFilter_
- props: `RootIdentifier`:String; `Paths`:PathFilterTableRowItem[]

#### PlantAttributeStructFilterRuleExpression
_PlantAttributeStructFilterRuleExpression_
- props: `Attribute`:String; `Value`:String; `ExpressionOrder`:Int32; `Comparison`:EnumType

#### PlantFilter : Filter
_PlantFilter_
- props: `IsIncludeNonVSEDObjs`:Boolean; `Rules`:PlantAttributeStructFilterRule[]

#### PlantEffectivityUnitConfigSpec : ConfigSpec
_PlantEffectivityUnitConfigSpec_
- props: `EffectivityType`:EnumType (req); `EffectiveContext`:String (req); `EffectiveUnit`:String (req); `View`:String (req)

#### AttributeStructFilterRule
_AttributeStructFilterRule_
- props: `RuleOrder`:Int32; `ObjectTypeIdentifier`:String (req); `LinkTypeIdentifier`:String (req); `Expressions`:AttributeStructFilterRuleExpression[]

#### ProximitySpatialFilter : SpatialFilter
_ProximitySpatialFilter_
- props: `Clearance`:Double; `PathReference`:PathReference; `Unit`:String

#### WTPartAsMaturedConfigSpec : ConfigSpec
_WTPartAsMaturedConfigSpec_
- props: `AsMaturedDate`:DateTimeOffset; `View`:String; `Variation1`:EnumType; `Variation2`:EnumType

#### PlantStandardConfigSpec : ConfigSpec
_PlantStandardConfigSpec_
- props: `WorkingIncluded`:Boolean; `View`:String (req); `LifeCycleState`:EnumType

#### UsagePathFilter : PathFilter
_UsagePathFilter_

#### OptionFilterMode
_A mode for option filtering._
- props: `InternalCode`:Int32; `Name`:String

#### WTPartEffectivityUnitConfigSpec : ConfigSpec
_WTPartEffectivityUnitConfigSpec_
- props: `EffectiveUnit`:String (req); `EffectivityType`:EnumType (req); `EffectiveContext`:String (req); `View`:String; `Variation1`:EnumType; `Variation2`:EnumType

#### EPMDocAsStoredConfigSpec : ConfigSpec
_EPMDocAsStoredConfigSpec. Maps to AsStored in MSR_

#### WTPartPromotionNoticeConfigSpec : ConfigSpec
_WTPartPromotionNoticeConfigSpec_
- props: `PromotionNotice`:String

#### PlantEffectivityDateConfigSpec : ConfigSpec
_PlantEffectivityDateConfigSpec_
- props: `EffectiveDate`:DateTimeOffset (req); `EffectiveContext`:String; `View`:String (req)

#### SpatialFilter : Filter
_SpatialFilter_
- props: `SpatialMethod`:EnumType

#### PathReference
_Property for PathReference_
- props: `OccurrenceIdSequence`:String[]; `Context`:String

#### AttributeStructFilterRuleExpression
_Property for AttributeStructFilterRuleExpression_
- props: `Attribute`:String; `Value`:String; `ExpressionOrder`:Int32; `Comparison`:EnumType

#### SphereSpatialFilter : SpatialFilter
_SphereSpatialFilter_
- props: `XCenter`:Double; `YCenter`:Double; `ZCenter`:Double; `Radius`:Double; `Unit`:String

#### WTPartBaselineConfigSpec : ConfigSpec
_WTPartBaselineConfigSpec_
- props: `Baseline`:String

## Schema `PTC.CADDocumentMgmt`
PTC CAD Document Management Domain

### Enums

- **AssociationTypeEnum**: CALCULATED, CONTENT, CONTRIBUTING_CONTENT, CONTRIBUTING_IMAGE, IMAGE, OWNER

### Entity types

#### CADDocumentsListReportItem
_Parts List Report_ [ops=READ]
- props: `ID`:String; `Name`:String; `Number`:String; `HasChildren`:Boolean; `Resolved`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `Quantity`:Double (req); `Unit`:EnumType
- nav: `CADDocument`->CADDocument

#### Nwf : CADDocument
_Generated from type com.sstdomain.nwf_ [ops=READ; capabilities=Notifiable]

#### PartDocAssociation
_CAD Document Related Parts link_ [ops=READ; key=ID]
- props: `ID`:String (ro); `AssociationType`:AssociationTypeInfo (req)
- nav: `RelatedPart`->ProdMgmt.Part; `RelatedCADDoc`->CADDocument

#### ECADDefinition : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADDefinition_ [ops=READ; capabilities=Notifiable]

#### DerivedSource : WindchillEntity
_Link from the given image CAD Document to the synchronized version of the source_ [ops=READ]
- props: `Direct`:Boolean
- nav: `SourceCADDocuments`->CADDocument

#### ElectricalSchematic : ECADDocument
_Generated from type LOCAL.DEFAULT.ElectricalSchematic_ [ops=READ; capabilities=Notifiable]

#### CADDocument : WindchillEntity
_Entity representing the CAD Document_ [ops=READ; capabilities=Notifiable]
- props: `AuthAppVersion`:Int32; `AuthoringApplication`:EnumType; `CUSTOMER`:String; `CabinetName`:String (ro); `Category`:EnumType (req); `ChangeStatus`:Icon (ro); `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `DESCRIPTION`:String; `DRAWINGNUMBER`:String; `Derived`:Boolean; `FamilyTableStatus`:Int32 (ro); `FileName`:String (req); `FolderLocation`:String (ro); `FolderName`:String (ro); `GeneralStatus`:Icon (ro); `Generic`:Boolean (ro); `Identity`:String (ro); `Instance`:Boolean (ro); `LINEITEM`:String; `LOCALCUSTOMProdAtrTemplateType`:String[] (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `MATERIAL`:String; `MATERIALDESCRIPTION`:String; `MATERIALNUMBER`:String; `MC_CONFIG`:String; `MC_ERRORS`:Int64; `MC_MODE`:String; `MC_VERIFIED`:Boolean; `MODELEDBY`:String; `MODELEDDATE`:String; `MODELWEIGHT`:Double; `MODEL_CHECK`:String; `MissingDependents`:Boolean; `ModifiedBy`:String (ro); `NDVersion`:String; `Name`:String; `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `OwnerApplication`:EnumType (ro); `PARTNUMBER`:String; `PROJECTNUMBER`:String; `Revision`:String (ro); `ShareStatus`:Icon (ro); `State`:EnumType (ro); `SubCategory`:EnumType; `TypeDisplayName`:String (ro); `TypeIcon`:Icon (ro); `VENDOR`:String; `VENDORNUMBER`:String; `Verified`:Boolean; `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `Uses`->CADDocumentUse[] (contained); `References`->CADDocumentReference[] (contained); `DerivedSources`->DerivedSource[] (contained); `Drawings`->CADDocument[]; `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `AllPrimaryContents`->ContentItem[] (contained); `PartDocAssociations`->PartDocAssociation[] (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->CADDocument[]; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained); `Versions`->CADDocument[]; `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetDynamicStructureRepresentation(EnableQuickView:Boolean)` -> Hyperlink
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String?, EnableQuickView:Boolean)` -> Hyperlink
- function `GetDynamicStructureRepresentation()` -> Hyperlink
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String?)` -> Hyperlink
- function `GetDynamicStructureRepresentationPVZ(IncludeAnnotations:Boolean)` -> Stream
- function `GetDynamicStructureRepresentationPVZ(NavigationCriteriaId:String?, IncludeAnnotations:Boolean)` -> Stream

#### ECADBoard : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADBoard_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String[]; `ECAD_NEUTRAL_FORMAT_FILE`:String[]

#### CADDocumentUse : WindchillEntity
_CAD Document Uses Link_ [ops=READ]
- props: `ComponentName`:String; `DepType`:DepTypeInfo; `FeatureID`:Int32; `FeatureNumber`:Int32; `HasFixedConstraint`:Boolean; `LayerID`:Int32; `Location`:TransformLocation; `ObjectType`:String (ro); `Placed`:Boolean; `Quantity`:Double; `Required`:Boolean; `Suppressed`:Boolean; `Unit`:EnumType; `UseInfo`:CADDocumentDependencyMaster

#### Nwd : CADDocument
_Generated from type com.sstdomain.nwd_ [ops=READ; capabilities=Notifiable]

#### ECADDocument : CADDocument
_Generated from type LOCAL.DEFAULT.ECADDocument_ [ops=READ; capabilities=Notifiable]
- props: `ADWBlockLibPath`:String; `ADWFlowType`:String; `ADWMetadataVersion`:String; `ADWRootDesign`:String; `ADWType`:String; `PTC_ECAD_ADW_MANAGED_DESIGN`:Boolean; `PTC_ECAD_ASSEMBLY_PART_NAME`:String; `PTC_ECAD_ASSEMBLY_PART_NUMBER`:String; `PTC_ECAD_BOARD_PART_NAME`:String; `PTC_ECAD_BOARD_PART_NUMBER`:String

#### ECADDocumentation : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADDocumentation_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String

#### ECADSchematic : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADSchematic_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String[]; `ECAD_NEUTRAL_FORMAT_FILE`:String[]

#### CADStructure
_CAD Structure_ [ops=READ]
- props: `CADDocumentID`:String; `HasChildren`:Boolean; `CADDocumentUseID`:String; `CADDocumentName`:String; `CADDocumentNumber`:String; `CADDocumentFileName`:String; `Resolved`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `PVTreeId`:String; `PVParentTreeId`:String
- nav: `CADDocument`->CADDocument; `CADDocumentUse`->CADDocumentUse; `Components`->CADStructure[] (contained)

#### CADDocumentReference : WindchillEntity
_CAD Document References Link_ [ops=READ]
- props: `DepType`:DepTypeInfo; `ECADHookEnabled`:Boolean[]; `MergeContent`:Boolean[]; `MergeRefDes`:Boolean[]; `ObjectType`:String (ro); `PartNumberRule`:Int64[]; `ReferenceInfo`:CADDocumentDependencyMaster; `Required`:Boolean; `RetrieveVariants`:Boolean[]; `ReviewUndefined`:Boolean[]

#### ECADDerived : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADDerived_ [ops=READ; capabilities=Notifiable]
- props: `ECADAssemblies`:String[]

#### ECADManufacturing : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADManufacturing_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String

### Complex types

#### CADDocumentDependencyMaster
_CAD Document Dependency master_
- props: `FileName`:String; `Category`:EnumType; `SubCategory`:EnumType; `AuthoringApplication`:EnumType

#### CADDocumentUsesInfo
_CAD Document Uses Info_
- props: `CADDocumentUseID`:String; `PVTreeID`:String[]; `Quantity`:Double

#### DepTypeInfo
_CAD Document Dependency Type_
- props: `Value`:Int32; `Display`:String

#### CADDocumentMergedUses
_CAD Document merged Uses Info_
- props: `NonSuppressed`:DepTypeUsesInfo; `Suppressed`:DepTypeUsesInfo; `PVParentTreeId`:String[]

#### AssociationTypeInfo
_CAD Document Association Type_
- props: `Value`:AssociationTypeEnum; `Display`:String (ro)

#### TransformLocation : Location
_Property for Uses Transform Location_

#### DepTypeUsesInfo
_CAD Document DependencyType Uses Info_
- props: `MergedQty`:Double; `MergedQtyUnit`:EnumType; `CADDocumentUsesInfo`:CADDocumentUsesInfo[]

## Schema `PTC.Visualization`
PTC Visualization Domain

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

## Schema `PTC.SupplierMgmt`
PTC Supplier Management Domain

### Entity types

#### SourcingContext : WindchillEntity
_Sourcing Contexts_ [ops=READ]
- props: `Description`:String (ro); `Name`:String
- nav: `Organization`->PrincipalMgmt.Organization

#### Suppliers : WindchillEntity
_Suppliers_ [ops=READ]
- props: `Description`:String (ro); `Name`:String
- nav: `Organization`->PrincipalMgmt.Organization

#### Manufacturers : Suppliers
_List of Manufacturer Organization_ [ops=READ]

#### Vendors : Suppliers
_List of Vendor Organization_ [ops=READ]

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

## Schema `PTC.EffectivityMgmt`
PTC Effectivity Management Domain

### Entity types

#### DateEffectivity : Effectivity
_Date Effectivity_ [ops=READ]
- props: `DateRange`:DateRange

#### Effectivity : WindchillEntity
_Effectivity is the planned date, lot, or serial number at which old versions of the object are replaced with new versions in production._ [ops=READ]
- props: `EffectivityQualifier`:EnumType
- nav: `EffectivityContext`->PartEffectivityContext

#### PartEffectivityContext : WindchillEntity
_General information about the Part selected for the context of an Effectivity_ [ops=READ]
- props: `AltReplacementType`:String (ro); `ConfigurableModule`:EnumType; `DefaultTraceCode`:EnumType (req); `DefaultUnit`:EnumType (req); `EndItem`:Boolean (req); `Identity`:String (ro); `Name`:String (req); `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `SubReplacementType`:String (ro); `TypeIcon`:Icon (ro)
- nav: `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization

#### BlockEffectivity : UnitEffectivity
_Block Effectivity_ [ops=READ]

#### LotEffectivity : UnitEffectivity
_Serial or Lot Effectivity_ [ops=READ]

#### MSNEffectivity : UnitEffectivity
_Manufacturing Sequence Number Effectivity_ [ops=READ]

#### SerialNumberEffectivity : UnitEffectivity
_Serial Number Effectivity_ [ops=READ]

#### UnitEffectivity : Effectivity
_Unit Effectivity_ [ops=READ]
- props: `UnitRange`:UnitRange

#### EffectivityManagedEntity
_The type that represents the EffectivityManagedEntity_ [ops=READ; key=ID]
- props: `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `Identity`:String; `LastModified`:DateTimeOffset (ro); `ModifiedBy`:String (ro)
- nav: `Effectivities`->Effectivity[] (contained); `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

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

## Schema `PTC.DynamicDocMgmt`
PTC Dynamic Document Management Domain

### Entity types

#### DynamicDocumentReference : WindchillEntity
_Dynamic Document References Link_ [ops=READ]
- props: `AsStoredChildName`:String; `DepType`:DynamicDocDepTypeInfo; `ObjectType`:String (ro); `ReferenceType`:EnumType; `Required`:Boolean
- nav: `References`->DynamicDocument; `ReferencedBy`->DynamicDocument

#### DynamicDocument : WindchillEntity
_DynamicDocuments_ [ops=READ; capabilities=Notifiable]
- props: `AuthoringApplication`:EnumType; `AuthoringLanguage`:String; `CADName`:String (req); `CabinetName`:String (ro); `Category`:EnumType (req); `CheckOutStatus`:String (ro); `CheckoutInfo`:String; `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `FolderLocation`:String (ro); `FolderName`:String (ro); `InformationType`:String; `IsTranslatable`:String; `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `OwnerApplication`:EnumType; `PTCDDEXTENDEDDOCTYPE`:String; `PTC_DD_LANGUAGE`:String; `PTC_DD_TRANSLATE`:String; `Revision`:String (ro); `State`:EnumType (ro); `TypeDisplayName`:String (ro); `URI`:String (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `MemberLinks`->DynamicDocumentMember[] (contained); `UsedBy`->DynamicDocument[]; `ReferenceLinks`->DynamicDocumentReference[] (contained); `ReferencedBy`->DynamicDocument[]; `Translations`->DynamicDocument[]; `Xliff`->DynamicDocument[]; `Context`->DataAdmin.Container; `Versions`->DynamicDocument[]; `Organization`->PrincipalMgmt.Organization; `PrimaryContent`->ContentItem (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Revisions`->DynamicDocument[]; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `IsCheckoutAllowed()` -> DynamicDocument

#### BurstConfiguration : DynamicDocument
_Burst Configuration_ [ops=READ; capabilities=Notifiable]
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> BurstConfiguration

#### ContentInfo
_Content Info for stage 3 upload_ [ops=READ]
- props: `StreamId`:Int64; `FileSize`:Int64; `EncodedInfo`:String; `FileName`:String; `MimeType`:String; `PrimaryContent`:Boolean

#### DynamicDocumentMember : WindchillEntity
_Dynamic Document Member Link_ [ops=READ]
- props: `AsStoredChildName`:String; `ComponentName`:String; `DepType`:DynamicDocDepTypeInfo; `FeatureID`:Int32; `FeatureNumber`:Int64; `HasFixedConstraint`:Boolean; `LayerID`:Int64; `ObjectType`:String (ro); `Placed`:Boolean; `Quantity`:Double; `Required`:Boolean; `Suppressed`:Boolean; `Unit`:EnumType
- nav: `Uses`->DynamicDocument; `UsedBy`->DynamicDocument

#### Note : DynamicDocument
_Note_ [ops=READ; capabilities=Notifiable]
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `IsCheckoutAllowed()` -> Note

### Complex types

#### XliffPreference
_Describes a single preference for a xliff document._
- props: `Name`:String; `Value`:String

#### XliffPreferenceList
_A list of XliffPreferences for xliff document creation._
- props: `Preferences`:XliffPreference[]

#### DynamicDocDepTypeInfo
_Dynamic Document Dependency Type_
- props: `Value`:Int64; `Display`:String

### Unbound operations

- function `XliffPreferences(oidForC3diDocument:String, sourceLanguage:String)` -> XliffPreferenceList - Function to get preferences for xliff document creation

## Schema `PTC.ChangeMgmt`
PTC Change Management Domain

### Entity types

#### TSWTChangeIssue : ProblemReport
_Generated from type LOCAL.DEFAULT.TSWTChangeIssue_ [ops=READ; capabilities=Notifiable,Reservable]

#### PendingDateEffectivity : PendingEffectivity
_Pending Date Effectivity_ [ops=READ]
- props: `PendingDateRange`:EffectivityMgmt.DateRange (req)

#### ChangeTask : ChangeItem
_ChangeTask_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `ChangeNoticeReference`:ChangeNoticeReference (ro); `CreatedBy`:String (ro); `DAYS_REWORKED`:Int64; `ModifiedBy`:String (ro); `ObjectType`:String (ro); `REWORK_COUNT`:Int64; `ReservedBy`:String (ro); `Sequence`:String; `TeamTemplateName`:String (ro)
- nav: `ChangeNotice`->ChangeNotice; `Assignee`->PrincipalMgmt.User[]; `Reviewer`->PrincipalMgmt.User[]; `Context`->DataAdmin.Container; `ResultingObjects`->Changeable[]; `UnincorporatedLinks`->UnincorporatedLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `CNAffectLinks`->AffectedActivityDataLinkItem[] (contained); `ResultingLinks`->ResultingLinkItem[] (contained); `Attachments`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- function `IsReservedByMe()` -> Boolean
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### TSEPMNoteWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSEPMNoteWTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]

#### TSRefDocWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSRefDocWTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]

#### RelevantRequestDataLinkItem
_Captures change request affected links information._ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `Changeable`->Changeable; `AffectedObjects`->Changeable[]

#### AffectsLinkItem
_AffectsLink_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `AffectedByObjects`->ChangeItem[] (contained); `AffectedObjects`->Changeable[]; `AffectedByChangeObjects`->ChangeItem[] (contained)

#### PAC5WTChangeRequest2 : ChangeRequest
_Generated from type LOCAL.DEFAULT.PAC5WTChangeRequest2_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### GenericChangeRequest : ChangeItem
_GenericChangeRequests_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `ProcessLinks`->ProcessLinkItem[] (contained); `ReferenceLinks`->ReferenceLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### Deviation : Variance
_Generated from type com.ptc.Deviation_ [ops=READ; capabilities=Notifiable,Reservable]

#### Waiver : Variance
_Generated from type com.ptc.Waiver_ [ops=READ; capabilities=Notifiable,Reservable]

#### ReportedAgainstLinkItem
_Affected object link between Change Issue and Changeable_ [ops=READ; key=ID]
- props: `ApprovedQuantity`:Double; `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `Changeable`->Changeable; `AffectedObjects`->Changeable[]

#### TSObsWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSObsWTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]

#### PendingLotEffectivity : PendingUnitEffectivity
_Pending Lot Effectivity_ [ops=READ]

#### ReferenceLinkItem
_ReferenceLinkItems_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `ReferenceObjects`->ChangeItem[] (contained)

#### Changeable
_Changeable_ [ops=READ; key=ID]
- props: `ChangeStatus`:Icon (ro); `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `HasHangingChange`:Boolean; `HasPendingChange`:Boolean; `HasResultingChange`:Boolean; `HasVariance`:Boolean; `ID`:String (ro); `Identity`:String; `LastModified`:DateTimeOffset (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (ro); `Location`:String; `ModifiedBy`:String (ro); `Name`:String; `Number`:String; `ObjectType`:String (ro); `Revision`:String (ro); `State`:EnumType; `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `UnincorporatedByObjects`->ChangeItem[] (contained); `UnincorporatedByChangeObjects`->ChangeItem[] (contained); `AffectedByObjects`->ChangeItem[] (contained); `ResultingByLinks`->ResultingLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->Changeable[]; `AffectedByLinks`->AffectsLinkItem[] (contained); `ResultedByObjects`->ChangeItem[] (contained); `Versions`->Changeable[]; `AffectedByTasks`->ChangeItem[] (contained); `ResultedByChangeObjects`->ChangeItem[] (contained); `UnincorporatedByLinks`->UnincorporatedLinkItem[] (contained); `Modifier`->PrincipalMgmt.User; `AffectedByChangeObjects`->ChangeItem[] (contained)
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### TSFlowItemWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSFlowItemWTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]

#### PendingUnitEffectivity : PendingEffectivity
_Pending Unit Effectivity_ [ops=READ]
- props: `PendingUnitRange`:EffectivityMgmt.UnitRange (req)

#### PAC5WTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.PAC5WTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### ChangeItem
_ChangeItem_ [ops=READ; key=ID]
- props: `Category`:EnumType; `CreatedOn`:DateTimeOffset (ro); `Description`:String; `DescriptionSummary`:String; `ID`:String (ro); `Identity`:String (ro); `IsRemote`:Boolean (ro); `LastModified`:DateTimeOffset (ro); `Latest`:Boolean (ro); `LatestRevision`:Boolean (ro); `LifeCycleTemplateName`:String (ro); `Name`:String (req); `NeedDate`:DateTimeOffset; `Number`:String; `ResolutionDate`:DateTimeOffset (ro); `Revision`:String (ro); `State`:EnumType (ro); `TypeIcon`:Icon (ro); `Uri`:String (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `ReferenceObjects`->ChangeItem[] (contained); `Versions`->ChangeItem[]; `Organization`->PrincipalMgmt.Organization; `AffectedObjects`->Changeable[]; `AffectsLinks`->AffectsLinkItem[] (contained); `Revisions`->ChangeItem[]; `ProcessObjects`->ChangeItem[] (contained)
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### ProblemReport : ChangeIssue
_ProblemReport_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[] (ro); `FolderLocation`:String (ro); `FolderName`:String (ro); `IssuePriority`:EnumType; `ObjectType`:String (ro); `Requester`:String; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro)
- nav: `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- function `IsReservedByMe()` -> Boolean
- function `IsSubmitted()` -> Boolean
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### ProcessLinkItem
_Process Links_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `ProcessObjects`->ChangeItem[] (contained)

#### AffectedActivityDataLinkItem
_Affected object link between Change Task and Changeable_ [ops=READ; key=ID]
- props: `ChangeIntent`:EnumType; `CreatedOn`:DateTimeOffset (ro); `Description`:String; `DispositionComments`:EnumType; `FinishedDisposition`:EnumType; `ID`:String (ro); `InventoryDisposition`:EnumType; `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `OnOrderDisposition`:EnumType
- nav: `Changeable`->Changeable; `AffectedObjects`->Changeable[]

#### PendingMSNEffectivity : PendingUnitEffectivity
_Pending MSN Effectivity_ [ops=READ]

#### ChangeOrder : ChangeItem
_ChangeOrder_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `ProcessLinks`->ProcessLinkItem[] (contained); `ResultingObjects`->Changeable[]; `UnincorporatedLinks`->UnincorporatedLinkItem[] (contained); `ReferenceLinks`->ReferenceLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `CNAffectLinks`->AffectedActivityDataLinkItem[] (contained); `ResultingLinks`->ResultingLinkItem[] (contained); `Modifier`->PrincipalMgmt.User

#### TSSysSOrdWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSSysSOrdWTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]

#### PAC5Waiver : Waiver
_Generated from type LOCAL.DEFAULT.PAC5Waiver_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### TSWTChangeRequest2 : ChangeRequest
_Generated from type LOCAL.DEFAULT.TSWTChangeRequest2_ [ops=READ; capabilities=Notifiable,Reservable]

#### PAC5WTChangeIssue : ProblemReport
_Generated from type LOCAL.DEFAULT.PAC5WTChangeIssue_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `MODEL`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String[]

#### ChangeRequest : GenericChangeRequest
_ChangeRequest_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[]; `Complexity`:EnumType; `FolderLocation`:String (ro); `FolderName`:String (ro); `NonRecurringCost`:String; `ObjectType`:String (ro); `ProposedSolution`:String; `ProposedSolutionSummary`:String; `RecurringCost`:String; `RequestPriority`:EnumType; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro)
- nav: `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `Context`->DataAdmin.Container; `CRAffectLinks`->RelevantRequestDataLinkItem[] (contained); `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- function `IsSubmitted()` -> Boolean
- function `IsReservedByMe()` -> Boolean
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### ChangeNotice : ChangeOrder
_ChangeNotice_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `ActualStartDate`:DateTimeOffset; `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[]; `ChangeAdminII`:ChangeAdmin[]; `ChangeNoticeComplexity`:EnumType (req); `DATE_REWORK_STARTED`:DateTimeOffset; `ECN_HAS_REWORK_IN_TASKS`:Boolean; `EstimatedStartDate`:DateTimeOffset; `FolderLocation`:String (ro); `FolderName`:String (ro); `ObjectType`:String (ro); `REWORK_COMMENTS`:String; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro)
- nav: `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `ChangeAdministratorII`->PrincipalMgmt.Principal[]; `ImplementationPlan`->ChangeTask[]; `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- function `IsSubmitted()` -> Boolean
- function `IsReservedByMe()` -> Boolean
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### PAC5Deviation : Deviation
_Generated from type LOCAL.DEFAULT.PAC5Deviation_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### PendingEffectivity
_pending eff_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `EffectivityQualifier`:EnumType; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `EffectivityContext`->EffectivityMgmt.PartEffectivityContext

#### NoImplWorkTask : ChangeTask
_Generated from type LOCAL.DEFAULT.NoImplWorkTask_ [ops=READ; capabilities=Notifiable,Reservable]

#### ChangeIssue : ChangeItem
_ChangeIssue_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `ProcessLinks`->ProcessLinkItem[] (contained); `CIAffectLinks`->ReportedAgainstLinkItem[] (contained); `ReferenceLinks`->ReferenceLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### UnincorporatedLinkItem
_UnincorporatedLink_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `IncorporationStatus`:String; `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `ResultedByObjects`->ChangeItem[] (contained); `ResultingObjects`->Changeable[]; `UnincorporatedByObjects`->ChangeItem[] (contained); `UnincorporatedByChangeObjects`->ChangeItem[] (contained)

#### TSWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSWTChangeOrder2_ [ops=READ; capabilities=Notifiable,Reservable]

#### PendingBlockEffectivity : PendingUnitEffectivity
_Pending Block Effectivity_ [ops=READ]

#### PendingSerialNumberEffectivity : PendingUnitEffectivity
_Pending SerialNumber Effectivity_ [ops=READ]

#### ResultingLinkItem
_ResultingLink_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `ImpactIntent`:EnumType; `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `TargetTransition`:EnumType
- nav: `Changeable`->Changeable; `PendingEffectivities`->PendingEffectivity[] (contained); `ResultedByObjects`->ChangeItem[] (contained); `ResultingObjects`->Changeable[]; `ResultedByChangeObjects`->ChangeItem[] (contained)

#### Variance : ChangeIssue
_Variance_ [ops=READ; capabilities=Notifiable,Reservable]
- props: `ApprovedQuantity`:Double; `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[] (ro); `CorrectiveAction`:String; `EffectOnCost`:String; `EffectOnSchedule`:String; `EffectOnSupport`:String; `FolderLocation`:String (ro); `FolderName`:String (ro); `ObjectType`:String (ro); `Reason`:String; `ReasonSummary`:String; `Recurring`:Boolean; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro); `VarianceCategory`:EnumType
- nav: `VarianceOwners`->PrincipalMgmt.User; `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `IsSubmitted()` -> Boolean
- function `IsReservedByMe()` -> Boolean

#### PAC5WTChangeActivity2MinorChange : PAC5WTChangeActivity2
_Generated from type LOCAL.DEFAULT.PAC5WTChangeActivity2MinorChange_ [ops=READ; capabilities=Notifiable,Reservable]

#### PAC5WTChangeActivity2 : ChangeTask
_Generated from type LOCAL.DEFAULT.PAC5WTChangeActivity2_ [ops=READ; capabilities=Notifiable,Reservable]

#### KnowledgeWorkTask : ChangeTask
_Generated from type LOCAL.DEFAULT.KnowledgeWorkTask_ [ops=READ; capabilities=Notifiable,Reservable]

#### TSWTChangeActivity2 : ChangeTask
_Generated from type LOCAL.DEFAULT.TSWTChangeActivity2_ [ops=READ; capabilities=Notifiable,Reservable]

### Complex types

#### LongDescription
_Rich text description_
- props: `Value`:String

#### PendingEffectivityManagedListItem
_Complex type list item which represents Pending Effectivity Managed object and associated Pending Effectivities._
- props: `EffectivityContextId`:String
- nav: `PendingEffectivities`->PendingEffectivity[]; `ResultingLinkItem`->ResultingLinkItem

#### ChangeNoticeReference
_Change Notice Navigation_
- props: `Name`:String; `Identity`:String; `ResourceID`:String

#### ChangeAdmin
_Change Administrator_
- props: `DisplayName`:String; `PrincipalID`:String

### Unbound operations

- function `GetChangeLinkType(LinkBaseType:String, ChangeObjectType:String, Container:String)` -> String - Gets the valid change link entity type name for affected or resulting or hanging links as per relationship constraint.

