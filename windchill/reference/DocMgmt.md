# DocMgmt

- **Name:** PTC Document Management Domain
- **Description:** PTC Document Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v7/DocMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v7/DocMgmt/$metadata`  (raw copy: `windchill/DocMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.DocMgmt`
PTC Document Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Documents | Document | READ,CREATE,UPDATE,DELETE |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### EngKnowDoc : KnowDocument
_Generated from type local.spg.PAC5.EngKnowDoc_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5Calculations : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Calculations_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Calc : KnowDocument
_Generated from type local.spg.PAC5.Calc_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Agenda : Document
_Generated from type LOCAL.DEFAULT.Agenda_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Minutes : Document
_Generated from type LOCAL.DEFAULT.Minutes_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5CADDocument : Document
_Generated from type LOCAL.DEFAULT.PAC5CADDocument_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `CUSTOMER`:String; `DESCRIPTION`:String; `DOCUMENTCLASSIFICATION`:String; `LINEITEM`:String; `MODELEDBY`:String; `PARTNUMBER`:String; `PROJECTNUMBER`:String

#### ReferenceDocument : Document
_Generated from type com.ptc.ReferenceDocument_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PerformanceSpec : GovDocument
_Generated from type local.spg.PAC5.PerformanceSpec_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### ShippingArt : KnowDocument
_Generated from type local.spg.PAC5.ShippingArt_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Plan : Document
_Generated from type LOCAL.DEFAULT.Plan_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### General : Document
_Generated from type LOCAL.DEFAULT.General_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Presentation : Document
_Generated from type LOCAL.DEFAULT.Presentation_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5ReferenceDocument : ReferenceDocument
_Generated from type LOCAL.DEFAULT.PAC5ReferenceDocument_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `DESCRIPTION`:String; `DOCUMENTCLASSIFICATION`:String; `PROJECTNUMBER`:String

#### ProcessSpec : GovDocument
_Generated from type local.spg.PAC5.ProcessSpec_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Document : WindchillEntity
_Documents_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `CabinetName`:String (ro); `ChangeStatus`:Icon (ro); `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `Description`:String; `DocTypeName`:String (ro); `FolderLocation`:String (ro); `FolderName`:String (ro); `GeneralStatus`:Icon (ro); `Identity`:String (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (viaAction,req); `Number`:String (viaAction); `ObjectType`:String (ro); `OrganizationName`:String (ro); `Revision`:String (ro); `ShareStatus`:Icon (ro); `State`:EnumType (ro); `Title`:String; `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `DocUsageLinks`->DocumentUsageLink[] (contained); `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `Versions`->Document[]; `PrimaryContent`->ContentItem (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Folder`->DataAdmin.Folder; `Revisions`->Document[]; `Attachments`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- action `GetDocStructure()` -> DocStructure - Get Structure of the Document.
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- action `Revise(VersionId:String?)` -> Document
- action `SetState(State:EnumType)` -> Document
- action `CheckIn(CheckInNote:String?, CheckOutNote:String?, KeepCheckedOut:Boolean?)` -> Document
- action `CheckOut(CheckOutNote:String?)` -> Document
- action `UndoCheckOut()` -> Document
- action `UpdateCommonProperties(Updates:Document)` -> Document
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> Document

#### DocumentUsageLink
_Document usage link_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `StructureOrder`:Int64 (ro)
- nav: `DocUsedBy`->Document; `DocUses`->Document

#### InterCommData : Document
_Generated from type com.ptc.InterCommData_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### MaterialSpec : GovDocument
_Generated from type local.spg.PAC5.MaterialSpec_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### DataSheet : KnowDocument
_Generated from type local.spg.PAC5.DataSheet_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### GovDocument : Document
_Generated from type LOCAL.CUSTOM.GovDocument_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5Engineering : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Engineering_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### DocStructure
_Doc Structure_ [ops=READ]
- props: `DocumentID`:String; `DocumentUseID`:String; `HasChildren`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `TreeId`:String
- nav: `Document`->Document; `DocumentUse`->DocumentUse; `Structure`->DocStructure[] (contained)

#### EPLANPDF : PAC5CADDocument
_Generated from type LOCAL.DEFAULT.EPLANPDF_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### ColorSpec : GovDocument
_Generated from type local.spg.PAC5.ColorSpec_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### NonNativeDrawing : GovDocument
_Generated from type local.spg.PAC5.NonNativeDrawing_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5Manual : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Manual_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `HISTORICNAME`:String

#### PAC5Document : Document
_Generated from type LOCAL.DEFAULT.PAC5Document_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `DESCRIPTION`:String; `DOCUMENTCLASSIFICATION`:String; `PROJECTNUMBER`:String

#### MfgKnowDoc : KnowDocument
_Generated from type local.spg.PAC5.MfgKnowDoc_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Cert : KnowDocument
_Generated from type local.spg.PAC5.Cert_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5Microstation : PAC5CADDocument
_Generated from type LOCAL.DEFAULT.PAC5Microstation_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### SurfaceSpec : GovDocument
_Generated from type local.spg.PAC5.SurfaceSpec_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5ELECTRICAL : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5ELECTRICAL_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5Certifications : PAC5ReferenceDocument
_Generated from type LOCAL.DEFAULT.PAC5Certifications_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `VALIDPERIODEND`:Date; `VALIDPERIODSTART`:Date

#### GeneralCADDocument : PAC5CADDocument
_Generated from type LOCAL.DEFAULT.GeneralCADDocument_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### FinishSpec : GovDocument
_Generated from type local.spg.PAC5.FinishSpec_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### KnowDocument : ReferenceDocument
_Generated from type LOCAL.CUSTOM.KnowDocument_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### TranslationDocument : Document
_Generated from type com.ptc.tml.TranslationDocument_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### ArtworkSpec : GovDocument
_Generated from type local.spg.PAC5.ArtworkSpec_ [ops=READ,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### DocumentUse : WindchillEntity
_Document usage link_ [ops=READ]
- props: `ObjectType`:String (ro); `StructureOrder`:Int64 (ro)

#### PAC5ChangeManagement : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5ChangeManagement_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### ISO_DOCUMENTS : Document
_Generated from type LOCAL.DEFAULT.ISO_DOCUMENTS_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `DESCRIPTION`:String; `ISO_DOC_CAT`:EnumType (ro); `ISO_DOC_SUBCAT`:EnumType (ro); `ISO_LOCATION`:EnumType (ro)

#### PAC5Manufacturing : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Manufacturing_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### Manual : KnowDocument
_Generated from type local.spg.PAC5.Manual_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5Quality : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5Quality_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### PAC5DataSheet : PAC5Document
_Generated from type LOCAL.DEFAULT.PAC5DataSheet_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### ContentInfo
_Content Info for stage 3 upload_ [ops=READ]
- props: `StreamId`:Int64; `FileSize`:Int64; `EncodedInfo`:String; `FileName`:String; `MimeType`:String; `PrimaryContent`:Boolean

### Unbound operations

- action `ReviseDocuments(Documents:Document[])` -> Document[]
- action `SetStateDocuments(Documents:Document[], State:EnumType)` -> Document[]
- action `CheckOutDocuments(Workables:Document[], CheckOutNote:String?)` -> Document[]
- action `CheckInDocuments(Workables:Document[], CheckInNote:String?)` -> Document[]
- action `UndoCheckOutDocuments(Workables:Document[])` -> Document[]
- action `EditDocumentsSecurityLabels(Documents:Document[])` -> Document[]
- action `DeleteDocuments(Documents:Document[])`
- action `CreateDocuments(Documents:Document[])` -> Document[]
- action `UpdateDocuments(Documents:Document[])` -> Document[]

