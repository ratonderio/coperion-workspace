# DynamicDocMgmt

- **Name:** PTC Dynamic Document Management Domain
- **Description:** PTC Dynamic Document Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v6/DynamicDocMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v6/DynamicDocMgmt/$metadata`  (raw copy: `windchill/DynamicDocMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.DynamicDocMgmt`
PTC Dynamic Document Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Notes | Note | READ,UPDATE |
| DynamicDocuments | DynamicDocument | READ,CREATE,UPDATE |
| BurstConfigurations | BurstConfiguration | READ,UPDATE |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### DynamicDocument : WindchillEntity
_DynamicDocuments_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable]
- props: `AuthoringApplication`:EnumType; `AuthoringLanguage`:String; `CADName`:String (req); `CabinetName`:String (ro); `Category`:EnumType (req); `CheckOutStatus`:String (ro); `CheckoutInfo`:String; `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `FolderLocation`:String (ro); `FolderName`:String (ro); `InformationType`:String; `IsTranslatable`:String; `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (viaAction,req); `Number`:String (viaAction); `ObjectType`:String (ro); `OrganizationName`:String (ro); `OwnerApplication`:EnumType; `PTCDDEXTENDEDDOCTYPE`:String; `PTC_DD_LANGUAGE`:String; `PTC_DD_TRANSLATE`:String; `Revision`:String (ro); `State`:EnumType (ro); `TypeDisplayName`:String (ro); `URI`:String (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `MemberLinks`->DynamicDocumentMember[] (contained); `UsedBy`->DynamicDocument[]; `ReferenceLinks`->DynamicDocumentReference[] (contained); `ReferencedBy`->DynamicDocument[]; `Translations`->DynamicDocument[]; `Xliff`->DynamicDocument[]; `Context`->DataAdmin.Container; `Versions`->DynamicDocument[]; `Organization`->PrincipalMgmt.Organization; `PrimaryContent`->ContentItem (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Revisions`->DynamicDocument[]; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- action `SetState(State:EnumType)` -> DynamicDocument
- action `Revise(VersionId:String?)` -> DynamicDocument
- action `CheckOut()` -> DynamicDocument[]
- action `UndoCheckOut()` -> DynamicDocument[]
- action `CheckIn(CheckInNote:String?, KeepCheckedOut:Boolean?)` -> DynamicDocument[]
- action `UpdateCommonProperties(Updates:DynamicDocument)` -> DynamicDocument
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `IsCheckoutAllowed()` -> DynamicDocument

#### DynamicDocumentMember : WindchillEntity
_Dynamic Document Member Link_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `AsStoredChildName`:String; `ComponentName`:String; `DepType`:DynamicDocDepTypeInfo; `FeatureID`:Int32; `FeatureNumber`:Int64; `HasFixedConstraint`:Boolean; `LayerID`:Int64; `ObjectType`:String (ro); `Placed`:Boolean; `Quantity`:Double; `Required`:Boolean; `Suppressed`:Boolean; `Unit`:EnumType
- nav: `Uses`->DynamicDocument; `UsedBy`->DynamicDocument

#### ContentInfo
_Content Info for stage 3 upload_ [ops=READ]
- props: `StreamId`:Int64; `FileSize`:Int64; `EncodedInfo`:String; `FileName`:String; `MimeType`:String; `PrimaryContent`:Boolean

#### Note : DynamicDocument
_Note_ [ops=READ,UPDATE; capabilities=Notifiable]
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- action `SetState(State:EnumType)` -> Note
- action `Revise(VersionId:String?)` -> Note
- action `CheckOut()` -> Note[]
- action `UndoCheckOut()` -> Note[]
- action `CheckIn(CheckInNote:String?, KeepCheckedOut:Boolean?)` -> Note[]
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `IsCheckoutAllowed()` -> Note

#### DynamicDocumentReference : WindchillEntity
_Dynamic Document References Link_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `AsStoredChildName`:String; `DepType`:DynamicDocDepTypeInfo; `ObjectType`:String (ro); `ReferenceType`:EnumType; `Required`:Boolean
- nav: `References`->DynamicDocument; `ReferencedBy`->DynamicDocument

#### BurstConfiguration : DynamicDocument
_Burst Configuration_ [ops=READ,UPDATE; capabilities=Notifiable]
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `SetState(State:EnumType)` -> BurstConfiguration
- action `Revise(VersionId:String?)` -> BurstConfiguration
- action `CheckOut()` -> BurstConfiguration[]
- action `UndoCheckOut()` -> BurstConfiguration[]
- action `CheckIn(CheckInNote:String?, KeepCheckedOut:Boolean?)` -> BurstConfiguration[]
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> BurstConfiguration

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

- action `CreateXliffLink(oidForC3diDocument:String, oidForXliffDocument:String)` -> String - Action to create Xliff link.
- action `SetStateBurstConfigurations(BurstConfigurations:BurstConfiguration[], State:EnumType)` -> BurstConfiguration[]
- action `ReviseBurstConfigurations(BurstConfigurations:BurstConfiguration[])` -> BurstConfiguration[]
- action `SetStateNotes(Notes:Note[], State:EnumType)` -> Note[]
- action `ReviseNotes(Notes:Note[])` -> Note[]
- action `SetStateDynamicDocuments(DynamicDocuments:DynamicDocument[], State:EnumType)` -> DynamicDocument[]
- action `ReviseDynamicDocuments(DynamicDocuments:DynamicDocument[])` -> DynamicDocument[]
- action `EditDynamicDocumentsSecurityLabels(DynamicDocuments:DynamicDocument[])` -> DynamicDocument[]
- action `CreateDynamicDocuments(DynamicDocuments:DynamicDocument[])` -> DynamicDocument[]
- action `UpdateDynamicDocuments(DynamicDocuments:DynamicDocument[])` -> DynamicDocument[]
- function `XliffPreferences(oidForC3diDocument:String, sourceLanguage:String)` -> XliffPreferenceList - Function to get preferences for xliff document creation

