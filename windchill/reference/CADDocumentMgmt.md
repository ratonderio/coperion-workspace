# CADDocumentMgmt

- **Name:** PTC CAD Document Management Domain
- **Description:** PTC CAD Document Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/CADDocumentMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/CADDocumentMgmt/$metadata`  (raw copy: `windchill/CADDocumentMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.CADDocumentMgmt`
PTC CAD Document Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| CADDocuments | CADDocument | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Enums

- **AssociationTypeEnum**: CALCULATED, CONTENT, CONTRIBUTING_CONTENT, CONTRIBUTING_IMAGE, IMAGE, OWNER

### Entity types

#### ECADSchematic : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADSchematic_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String[]; `ECAD_NEUTRAL_FORMAT_FILE`:String[]

#### CADDocumentReference : WindchillEntity
_CAD Document References Link_ [ops=READ]
- props: `DepType`:DepTypeInfo; `ECADHookEnabled`:Boolean[]; `MergeContent`:Boolean[]; `MergeRefDes`:Boolean[]; `ObjectType`:String (ro); `PartNumberRule`:Int64[]; `ReferenceInfo`:CADDocumentDependencyMaster; `Required`:Boolean; `RetrieveVariants`:Boolean[]; `ReviewUndefined`:Boolean[]

#### PartDocAssociation
_CAD Document Related Parts link_ [ops=READ; key=ID]
- props: `ID`:String (ro); `AssociationType`:AssociationTypeInfo (req)
- nav: `RelatedPart`->ProdMgmt.Part; `RelatedCADDoc`->CADDocument

#### Nwf : CADDocument
_Generated from type com.sstdomain.nwf_ [ops=READ; capabilities=Notifiable]

#### CADDocumentsListReportItem
_Parts List Report_ [ops=READ]
- props: `ID`:String; `Name`:String; `Number`:String; `HasChildren`:Boolean; `Resolved`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `Quantity`:Double (req); `Unit`:EnumType
- nav: `CADDocument`->CADDocument

#### ECADDefinition : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADDefinition_ [ops=READ; capabilities=Notifiable]

#### ECADDocument : CADDocument
_Generated from type LOCAL.DEFAULT.ECADDocument_ [ops=READ; capabilities=Notifiable]
- props: `ADWBlockLibPath`:String; `ADWFlowType`:String; `ADWMetadataVersion`:String; `ADWRootDesign`:String; `ADWType`:String; `PTC_ECAD_ADW_MANAGED_DESIGN`:Boolean; `PTC_ECAD_ASSEMBLY_PART_NAME`:String; `PTC_ECAD_ASSEMBLY_PART_NUMBER`:String; `PTC_ECAD_BOARD_PART_NAME`:String; `PTC_ECAD_BOARD_PART_NUMBER`:String

#### Nwd : CADDocument
_Generated from type com.sstdomain.nwd_ [ops=READ; capabilities=Notifiable]

#### ECADManufacturing : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADManufacturing_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String

#### ElectricalSchematic : ECADDocument
_Generated from type LOCAL.DEFAULT.ElectricalSchematic_ [ops=READ; capabilities=Notifiable]

#### ECADDerived : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADDerived_ [ops=READ; capabilities=Notifiable]
- props: `ECADAssemblies`:String[]

#### DerivedSource : WindchillEntity
_Link from the given image CAD Document to the synchronized version of the source_ [ops=READ]
- props: `Direct`:Boolean
- nav: `SourceCADDocuments`->CADDocument

#### ECADBoard : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADBoard_ [ops=READ; capabilities=Notifiable]
- props: `ECAD_DESIGN_ITEM`:String[]; `ECAD_NEUTRAL_FORMAT_FILE`:String[]

#### CADStructure
_CAD Structure_ [ops=READ]
- props: `CADDocumentID`:String; `HasChildren`:Boolean; `CADDocumentUseID`:String; `CADDocumentName`:String; `CADDocumentNumber`:String; `CADDocumentFileName`:String; `Resolved`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `PVTreeId`:String; `PVParentTreeId`:String
- nav: `CADDocument`->CADDocument; `CADDocumentUse`->CADDocumentUse; `Components`->CADStructure[] (contained)

#### CADDocumentUse : WindchillEntity
_CAD Document Uses Link_ [ops=READ]
- props: `ComponentName`:String; `DepType`:DepTypeInfo; `FeatureID`:Int32; `FeatureNumber`:Int32; `HasFixedConstraint`:Boolean; `LayerID`:Int32; `Location`:TransformLocation; `ObjectType`:String (ro); `Placed`:Boolean; `Quantity`:Double; `Required`:Boolean; `Suppressed`:Boolean; `Unit`:EnumType; `UseInfo`:CADDocumentDependencyMaster

#### CADDocument : WindchillEntity
_Entity representing the CAD Document_ [ops=READ; capabilities=Notifiable]
- props: `AuthAppVersion`:Int32; `AuthoringApplication`:EnumType; `CUSTOMER`:String; `CabinetName`:String (ro); `Category`:EnumType (req); `ChangeStatus`:Icon (ro); `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `DESCRIPTION`:String; `DRAWINGNUMBER`:String; `Derived`:Boolean; `FamilyTableStatus`:Int32 (ro); `FileName`:String (req); `FolderLocation`:String (ro); `FolderName`:String (ro); `GeneralStatus`:Icon (ro); `Generic`:Boolean (ro); `Identity`:String (ro); `Instance`:Boolean (ro); `LINEITEM`:String; `LOCALCUSTOMProdAtrTemplateType`:String[] (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `MATERIAL`:String; `MATERIALDESCRIPTION`:String; `MATERIALNUMBER`:String; `MC_CONFIG`:String; `MC_ERRORS`:Int64; `MC_MODE`:String; `MC_VERIFIED`:Boolean; `MODELEDBY`:String; `MODELEDDATE`:String; `MODELWEIGHT`:Double; `MODEL_CHECK`:String; `MissingDependents`:Boolean; `ModifiedBy`:String (ro); `NDVersion`:String; `Name`:String; `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `OwnerApplication`:EnumType (ro); `PARTNUMBER`:String; `PROJECTNUMBER`:String; `Revision`:String (ro); `ShareStatus`:Icon (ro); `State`:EnumType (ro); `SubCategory`:EnumType; `TypeDisplayName`:String (ro); `TypeIcon`:Icon (ro); `VENDOR`:String; `VENDORNUMBER`:String; `Verified`:Boolean; `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `Uses`->CADDocumentUse[] (contained); `References`->CADDocumentReference[] (contained); `DerivedSources`->DerivedSource[] (contained); `Drawings`->CADDocument[]; `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `AllPrimaryContents`->ContentItem[] (contained); `PartDocAssociations`->PartDocAssociation[] (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->CADDocument[]; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained); `Versions`->CADDocument[]; `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- action `GetStructure(BOMMembersOnly:Boolean?, NavigationCriteria:NavCriteria.NavigationCriteria?, PathFilterWithSiblings:Boolean?)` -> CADStructure - Get Structure of the CAD Document.If BOMMembersOnly is passed as true, then only BOM members will be shown in the structure.Relevant filters can be applied by providing the NavigationCriteria.
- action `GetMultiLevelComponentsReport(NavigationCriteria:NavCriteria.NavigationCriteria?, BOMMembersOnly:Boolean?, ShowSingleLevelReport:Boolean?)` -> CADDocumentsListReportItem[] - Returns Multi-Level CAD Parts List and Single-Level Consolidated Part and Assembly List, using Navigation criteria passed in navigationCriteria in the body.
- action `SetState(State:EnumType)` -> CADDocument
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetDynamicStructureRepresentation(EnableQuickView:Boolean)` -> Hyperlink
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String?, EnableQuickView:Boolean)` -> Hyperlink
- function `GetDynamicStructureRepresentation()` -> Hyperlink
- function `GetDynamicStructureRepresentation(NavigationCriteriaId:String?)` -> Hyperlink
- function `GetDynamicStructureRepresentationPVZ(IncludeAnnotations:Boolean)` -> Stream
- function `GetDynamicStructureRepresentationPVZ(NavigationCriteriaId:String?, IncludeAnnotations:Boolean)` -> Stream

#### ECADDocumentation : ECADDocument
_Generated from type LOCAL.DEFAULT.ECADDocumentation_ [ops=READ; capabilities=Notifiable]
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

### Unbound operations

- action `SetStateCADDocuments(CADDocuments:CADDocument[], State:EnumType)` -> CADDocument[]
- action `EditCADDocumentsSecurityLabels(CADDocuments:CADDocument[])` -> CADDocument[]

