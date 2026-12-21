# ChangeMgmt

- **Name:** PTC Change Management Domain
- **Description:** PTC Change Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v8/ChangeMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v8/ChangeMgmt/$metadata`  (raw copy: `windchill/ChangeMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.ChangeMgmt`
PTC Change Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| ProblemReports | ProblemReport | READ,CREATE,UPDATE |
| ChangeTasks | ChangeTask | READ,CREATE,UPDATE |
| ChangeNotices | ChangeNotice | READ,CREATE,UPDATE |
| Variances | Variance | READ,CREATE,UPDATE |
| Changeables | Changeable | READ |
| ChangeRequests | ChangeRequest | READ,CREATE,UPDATE |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### PAC5WTChangeActivity2MinorChange : PAC5WTChangeActivity2
_Generated from type LOCAL.DEFAULT.PAC5WTChangeActivity2MinorChange_ [ops=READ,UPDATE; capabilities=Notifiable,Reservable]

#### PendingMSNEffectivity : PendingUnitEffectivity
_Pending MSN Effectivity_ [ops=READ,CREATE]

#### ChangeTask : ChangeItem
_ChangeTask_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `ChangeNoticeReference`:ChangeNoticeReference (ro); `CreatedBy`:String (ro); `DAYS_REWORKED`:Int64; `ModifiedBy`:String (ro); `ObjectType`:String (ro); `REWORK_COUNT`:Int64; `ReservedBy`:String (ro); `Sequence`:String; `TeamTemplateName`:String (ro)
- nav: `ChangeNotice`->ChangeNotice; `Assignee`->PrincipalMgmt.User[]; `Reviewer`->PrincipalMgmt.User[]; `Context`->DataAdmin.Container; `ResultingObjects`->Changeable[]; `UnincorporatedLinks`->UnincorporatedLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `CNAffectLinks`->AffectedActivityDataLinkItem[] (contained); `ResultingLinks`->ResultingLinkItem[] (contained); `Attachments`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- action `UndoReservation()` -> ChangeTask
- action `Reserve(Duration:Int32?)` -> ChangeTask
- action `Revise(VersionId:String?)` -> ChangeTask
- action `SetState(State:EnumType)` -> ChangeTask
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- function `IsReservedByMe()` -> Boolean
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### PAC5WTChangeActivity2 : ChangeTask
_Generated from type LOCAL.DEFAULT.PAC5WTChangeActivity2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### TSWTChangeIssue : ProblemReport
_Generated from type LOCAL.DEFAULT.TSWTChangeIssue_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### PendingLotEffectivity : PendingUnitEffectivity
_Pending Lot Effectivity_ [ops=READ,CREATE]

#### AffectedActivityDataLinkItem
_Affected object link between Change Task and Changeable_ [ops=READ,CREATE,UPDATE; key=ID]
- props: `ChangeIntent`:EnumType; `CreatedOn`:DateTimeOffset (ro); `Description`:String; `DispositionComments`:EnumType; `FinishedDisposition`:EnumType; `ID`:String (ro); `InventoryDisposition`:EnumType; `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `OnOrderDisposition`:EnumType
- nav: `Changeable`->Changeable; `AffectedObjects`->Changeable[]

#### GenericChangeRequest : ChangeItem
_GenericChangeRequests_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `ProcessLinks`->ProcessLinkItem[] (contained); `ReferenceLinks`->ReferenceLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### PendingDateEffectivity : PendingEffectivity
_Pending Date Effectivity_ [ops=READ,CREATE]
- props: `PendingDateRange`:EffectivityMgmt.DateRange (req)

#### AffectsLinkItem
_AffectsLink_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `AffectedByObjects`->ChangeItem[] (contained); `AffectedObjects`->Changeable[]; `AffectedByChangeObjects`->ChangeItem[] (contained)

#### TSWTChangeActivity2 : ChangeTask
_Generated from type LOCAL.DEFAULT.TSWTChangeActivity2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### Waiver : Variance
_Generated from type com.ptc.Waiver_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### PAC5WTChangeIssue : ProblemReport
_Generated from type LOCAL.DEFAULT.PAC5WTChangeIssue_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `MODEL`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String[]

#### ProblemReport : ChangeIssue
_ProblemReport_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[] (ro); `FolderLocation`:String (ro); `FolderName`:String (ro); `IssuePriority`:EnumType; `ObjectType`:String (ro); `Requester`:String; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro)
- nav: `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- action `Reserve(Duration:Int32?)` -> ProblemReport
- action `UndoReservation()` -> ProblemReport
- action `Revise(VersionId:String?)` -> ProblemReport
- action `Submit()` -> ProblemReport
- action `SetState(State:EnumType)` -> ProblemReport
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- function `IsReservedByMe()` -> Boolean
- function `IsSubmitted()` -> Boolean
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### PendingSerialNumberEffectivity : PendingUnitEffectivity
_Pending SerialNumber Effectivity_ [ops=READ,CREATE]

#### ReferenceLinkItem
_ReferenceLinkItems_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `ReferenceObjects`->ChangeItem[] (contained)

#### ChangeRequest : GenericChangeRequest
_ChangeRequest_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[]; `Complexity`:EnumType; `FolderLocation`:String (ro); `FolderName`:String (ro); `NonRecurringCost`:String; `ObjectType`:String (ro); `ProposedSolution`:String; `ProposedSolutionSummary`:String; `RecurringCost`:String; `RequestPriority`:EnumType; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro)
- nav: `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `Context`->DataAdmin.Container; `CRAffectLinks`->RelevantRequestDataLinkItem[] (contained); `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- action `Submit()` -> ChangeRequest
- action `Revise(VersionId:String?)` -> ChangeRequest
- action `UndoReservation()` -> ChangeRequest
- action `Reserve(Duration:Int32?)` -> ChangeRequest
- action `SetState(State:EnumType)` -> ChangeRequest
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- function `IsSubmitted()` -> Boolean
- function `IsReservedByMe()` -> Boolean
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### KnowledgeWorkTask : ChangeTask
_Generated from type LOCAL.DEFAULT.KnowledgeWorkTask_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### TSEPMNoteWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSEPMNoteWTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### PendingUnitEffectivity : PendingEffectivity
_Pending Unit Effectivity_ [ops=READ,CREATE]
- props: `PendingUnitRange`:EffectivityMgmt.UnitRange (req)

#### PendingEffectivity
_pending eff_ [ops=READ,CREATE,UPDATE,DELETE; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `EffectivityQualifier`:EnumType; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `EffectivityContext`->EffectivityMgmt.PartEffectivityContext

#### ChangeIssue : ChangeItem
_ChangeIssue_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `ProcessLinks`->ProcessLinkItem[] (contained); `CIAffectLinks`->ReportedAgainstLinkItem[] (contained); `ReferenceLinks`->ReferenceLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### PAC5WTChangeRequest2 : ChangeRequest
_Generated from type LOCAL.DEFAULT.PAC5WTChangeRequest2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### ChangeNotice : ChangeOrder
_ChangeNotice_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `ActualStartDate`:DateTimeOffset; `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[]; `ChangeAdminII`:ChangeAdmin[]; `ChangeNoticeComplexity`:EnumType (req); `DATE_REWORK_STARTED`:DateTimeOffset; `ECN_HAS_REWORK_IN_TASKS`:Boolean; `EstimatedStartDate`:DateTimeOffset; `FolderLocation`:String (ro); `FolderName`:String (ro); `ObjectType`:String (ro); `REWORK_COMMENTS`:String; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro)
- nav: `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `ChangeAdministratorII`->PrincipalMgmt.Principal[]; `ImplementationPlan`->ChangeTask[]; `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- action `Revise(VersionId:String?)` -> ChangeNotice
- action `Submit()` -> ChangeNotice
- action `Reserve(Duration:Int32?)` -> ChangeNotice
- action `UndoReservation()` -> ChangeNotice
- action `SetState(State:EnumType)` -> ChangeNotice
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- function `IsSubmitted()` -> Boolean
- function `IsReservedByMe()` -> Boolean
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### ResultingLinkItem
_ResultingLink_ [ops=READ,CREATE,UPDATE; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `ImpactIntent`:EnumType; `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `TargetTransition`:EnumType
- nav: `Changeable`->Changeable; `PendingEffectivities`->PendingEffectivity[] (contained); `ResultedByObjects`->ChangeItem[] (contained); `ResultingObjects`->Changeable[]; `ResultedByChangeObjects`->ChangeItem[] (contained)
- action `ModifyPendingEffectivities(PendingEffectivities:PendingEffectivity[])` -> PendingEffectivity[]
- action `RemovePendingEffectivities(PendingEffectivities:PendingEffectivity[])`

#### TSFlowItemWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSFlowItemWTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### ReportedAgainstLinkItem
_Affected object link between Change Issue and Changeable_ [ops=READ,CREATE,UPDATE; key=ID]
- props: `ApprovedQuantity`:Double; `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `Changeable`->Changeable; `AffectedObjects`->Changeable[]

#### TSWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSWTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### RelevantRequestDataLinkItem
_Captures change request affected links information._ [ops=READ,CREATE,UPDATE; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `Changeable`->Changeable; `AffectedObjects`->Changeable[]

#### ChangeOrder : ChangeItem
_ChangeOrder_ [ops=READ; capabilities=Notifiable]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `ProcessLinks`->ProcessLinkItem[] (contained); `ResultingObjects`->Changeable[]; `UnincorporatedLinks`->UnincorporatedLinkItem[] (contained); `ReferenceLinks`->ReferenceLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `CNAffectLinks`->AffectedActivityDataLinkItem[] (contained); `ResultingLinks`->ResultingLinkItem[] (contained); `Modifier`->PrincipalMgmt.User

#### ChangeItem
_ChangeItem_ [ops=READ; key=ID]
- props: `Category`:EnumType; `CreatedOn`:DateTimeOffset (ro); `Description`:String; `DescriptionSummary`:String; `ID`:String (ro); `Identity`:String (ro); `IsRemote`:Boolean (ro); `LastModified`:DateTimeOffset (ro); `Latest`:Boolean (ro); `LatestRevision`:Boolean (ro); `LifeCycleTemplateName`:String (ro); `Name`:String (req); `NeedDate`:DateTimeOffset; `Number`:String; `ResolutionDate`:DateTimeOffset (ro); `Revision`:String (ro); `State`:EnumType (ro); `TypeIcon`:Icon (ro); `Uri`:String (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `ReferenceObjects`->ChangeItem[] (contained); `Versions`->ChangeItem[]; `Organization`->PrincipalMgmt.Organization; `AffectedObjects`->Changeable[]; `AffectsLinks`->AffectsLinkItem[] (contained); `Revisions`->ChangeItem[]; `ProcessObjects`->ChangeItem[] (contained)
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### TSSysSOrdWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSSysSOrdWTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### NoImplWorkTask : ChangeTask
_Generated from type LOCAL.DEFAULT.NoImplWorkTask_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### PAC5WTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.PAC5WTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### ProcessLinkItem
_Process Links_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `ProcessObjects`->ChangeItem[] (contained)

#### Deviation : Variance
_Generated from type com.ptc.Deviation_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### TSRefDocWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSRefDocWTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### PAC5Waiver : Waiver
_Generated from type LOCAL.DEFAULT.PAC5Waiver_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### UnincorporatedLinkItem
_UnincorporatedLink_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `IncorporationStatus`:String; `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `ResultedByObjects`->ChangeItem[] (contained); `ResultingObjects`->Changeable[]; `UnincorporatedByObjects`->ChangeItem[] (contained); `UnincorporatedByChangeObjects`->ChangeItem[] (contained)

#### TSWTChangeRequest2 : ChangeRequest
_Generated from type LOCAL.DEFAULT.TSWTChangeRequest2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### Changeable
_Changeable_ [ops=READ; key=ID]
- props: `ChangeStatus`:Icon (ro); `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `HasHangingChange`:Boolean; `HasPendingChange`:Boolean; `HasResultingChange`:Boolean; `HasVariance`:Boolean; `ID`:String (ro); `Identity`:String; `LastModified`:DateTimeOffset (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (ro); `Location`:String; `ModifiedBy`:String (ro); `Name`:String; `Number`:String; `ObjectType`:String (ro); `Revision`:String (ro); `State`:EnumType; `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `UnincorporatedByObjects`->ChangeItem[] (contained); `UnincorporatedByChangeObjects`->ChangeItem[] (contained); `AffectedByObjects`->ChangeItem[] (contained); `ResultingByLinks`->ResultingLinkItem[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->Changeable[]; `AffectedByLinks`->AffectsLinkItem[] (contained); `ResultedByObjects`->ChangeItem[] (contained); `Versions`->Changeable[]; `AffectedByTasks`->ChangeItem[] (contained); `ResultedByChangeObjects`->ChangeItem[] (contained); `UnincorporatedByLinks`->UnincorporatedLinkItem[] (contained); `Modifier`->PrincipalMgmt.User; `AffectedByChangeObjects`->ChangeItem[] (contained)
- action `SetState(State:EnumType)` -> Changeable
- action `Revise(VersionId:String?)` -> Changeable
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### TSObsWTChangeOrder2 : ChangeNotice
_Generated from type LOCAL.DEFAULT.TSObsWTChangeOrder2_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]

#### Variance : ChangeIssue
_Variance_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `ApprovedQuantity`:Double; `CabinetName`:String (ro); `ChangeAdminI`:ChangeAdmin[] (ro); `CorrectiveAction`:String; `EffectOnCost`:String; `EffectOnSchedule`:String; `EffectOnSupport`:String; `FolderLocation`:String (ro); `FolderName`:String (ro); `ObjectType`:String (ro); `Reason`:String; `ReasonSummary`:String; `Recurring`:Boolean; `ReservedBy`:String (ro); `TeamTemplateName`:String (ro); `VarianceCategory`:EnumType
- nav: `VarianceOwners`->PrincipalMgmt.User; `ChangeAdministratorI`->PrincipalMgmt.Principal[]; `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained)
- action `SetState(State:EnumType)` -> Variance
- action `Submit()` -> Variance
- action `Revise(VersionId:String?)` -> Variance
- action `Reserve(Duration:Int32?)` -> Variance
- action `UndoReservation()` -> Variance
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `IsSubmitted()` -> Boolean
- function `IsReservedByMe()` -> Boolean

#### PAC5Deviation : Deviation
_Generated from type LOCAL.DEFAULT.PAC5Deviation_ [ops=READ,CREATE,UPDATE; capabilities=Notifiable,Reservable]
- props: `LINEITEM`:String; `PRODUCTLINE`:String; `PROJECTNUMBER`:String

#### PendingBlockEffectivity : PendingUnitEffectivity
_Pending Block Effectivity_ [ops=READ,CREATE]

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

- action `CreateChangeNoticeHierarchy(ChangeNotice:ChangeNotice, ChangeTask:ChangeTask[])` -> ChangeNotice - Create hierarchy of ChangeNotice with ChangeTasks
- action `SetPendingEffectivities(ResultingLinkItem:ResultingLinkItem[], PendingEffectivities:PendingEffectivity[])` -> PendingEffectivityManagedListItem[] - Execute SetPendingEffectivities
- action `ReviseChangeNotices(ChangeNotices:ChangeNotice[])` -> ChangeNotice[]
- action `SetStateChangeNotices(ChangeNotices:ChangeNotice[], State:EnumType)` -> ChangeNotice[]
- action `EditChangeNoticesSecurityLabels(ChangeNotices:ChangeNotice[])` -> ChangeNotice[]
- action `SetStateChangeables(Changeables:Changeable[], State:EnumType)` -> Changeable[]
- action `ReviseChangeables(Changeables:Changeable[])` -> Changeable[]
- action `ReviseProblemReports(ProblemReports:ProblemReport[])` -> ProblemReport[]
- action `SetStateProblemReports(ProblemReports:ProblemReport[], State:EnumType)` -> ProblemReport[]
- action `EditProblemReportsSecurityLabels(ProblemReports:ProblemReport[])` -> ProblemReport[]
- action `SetStateVariances(Variances:Variance[], State:EnumType)` -> Variance[]
- action `ReviseVariances(Variances:Variance[])` -> Variance[]
- action `EditVariancesSecurityLabels(Variances:Variance[])` -> Variance[]
- action `ReviseChangeRequests(ChangeRequests:ChangeRequest[])` -> ChangeRequest[]
- action `SetStateChangeRequests(ChangeRequests:ChangeRequest[], State:EnumType)` -> ChangeRequest[]
- action `EditChangeRequestsSecurityLabels(ChangeRequests:ChangeRequest[])` -> ChangeRequest[]
- action `ReviseChangeTasks(ChangeTasks:ChangeTask[])` -> ChangeTask[]
- action `SetStateChangeTasks(ChangeTasks:ChangeTask[], State:EnumType)` -> ChangeTask[]
- action `EditChangeTasksSecurityLabels(ChangeTasks:ChangeTask[])` -> ChangeTask[]
- function `GetChangeLinkType(LinkBaseType:String, ChangeObjectType:String, Container:String)` -> String - Gets the valid change link entity type name for affected or resulting or hanging links as per relationship constraint.

