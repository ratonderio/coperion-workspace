# Workflow

- **Name:** PTC Workflow Domain
- **Description:** PTC Workflow Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/Workflow`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/Workflow/$metadata`  (raw copy: `windchill/Workflow.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.Workflow`
PTC Workflow Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| WorkItems | WorkItem | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### ProjectWorkItem : WorkItem
_Generated from type wt.projmgmt.execution.ProjectWorkItem_ [ops=READ]

#### WorkItemProcessTemplate
_Entity for WorkItem's ProcessTemplate, access control is disabled to get below attributes._ [ops=READ; key=ID]
- props: `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ModifiedBy`:String (ro); `Name`:String (req)
- nav: `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### VotingEventAudit : WfEventAudit
_WfVotingEvent audit info entity_ [ops=READ]
- props: `Comment`:String; `Decision`:VotingEventDecision; `Required`:Boolean; `Role`:EnumType; `Signed`:Boolean
- nav: `Assignee`->PrincipalMgmt.User

#### WfEventAudit
_NoN Persistable Parent Entity for VotingEventAudit, use it in entities as : 'parent':{'name':'WfEventAudits' },_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `TripCount`:Int32
- nav: `CompletedBy`->PrincipalMgmt.User

#### WfActivity
_Non persistable abstract class entity WfActivity, which is parent of WfAssignedActivity i.e. Activity.json_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `TripCount`:Int32

#### Subject : WindchillEntity
_Primary Business Object_ [ops=READ]
- props: `Icon`:Icon; `LifeCycleTemplateName`:String (immutable); `State`:EnumType (ro); `SubjectName`:String; `Type`:String
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### WorkItem
_WorkItem_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro); `OpenAssignments`:Boolean - additional calculated attributed for 'Status!=Completed'; `Priority`:String; `ProcessData`:ProcessData; `Reassigned`:Boolean; `Required`:Boolean; `Role`:EnumType (req); `SigningRequired`:Boolean; `Status`:EnumType (req); `TaskName`:String
- nav: `Owner`->PrincipalMgmt.User; `Activity`->Activity; `Subject`->Subject; `OriginalOwner`->PrincipalMgmt.User; `ProcessTemplate`->WorkItemProcessTemplate; `CompletedBy`->PrincipalMgmt.User
- action `CompleteWorkitem(UserEventList:String[], WorkitemComment:String, VoteAction:String, AutomateFastTrack:Boolean, Variables:Variable[], SignatureToken:String?, SubjectName:String?, ActivityName:String?)` -> WorkItem - Complete workitem.
- action `SaveWorkitem(UserEventList:String[], WorkitemComment:String, VoteAction:String, AutomateFastTrack:Boolean, Variables:Variable[])` -> WorkItem - Complete workitem.

#### Activity : WfActivity
_WorkItem Source_ [ops=READ]
- props: `Deadline`:DateTimeOffset; `Instructions`:String; `IsOverdue`:Boolean - An overdue execution object is one such that its deadline(if present) has passed.; `Name`:String (req); `ProcessData`:ProcessData; `UserEventList`:String[]; `ValidVotes`:String[]
- nav: `WorkItems`->WorkItem[]; `VotingEventAudits`->VotingEventAudit[] (contained); `Context`->DataAdmin.Container

### Complex types

#### VotingEventDecision
_Type for Decision taken while completing a WorkItem Task._
- props: `RoutingEvents`:String[] (ro) - RoutingEvent decisions while completing the WorkItem task.; `Vote`:String (ro) - VotingEvent decision while completing the WorkItem task.

#### Variable
_Used to for displaying process/activity variables_
- props: `Name`:String (nosort); `Value`:String (nosort); `TypeName`:String (nosort); `DisplayName`:String (nosort)

#### ProcessData
_WorkItem Context_
- props: `WorkitemComment`:String; `WorkitemRoutingChoices`:String[]; `WorkitemVotingOptions`:String; `Variables`:Variable[]

### Unbound operations

- action `ReassignWorkItems(WorkItems:WorkItem[], User:PrincipalMgmt.User, Comment:String?, RestrictReassignToRole:Boolean?)` -> WorkItem[] - Reassign the passed in list of workitems to passed in userName
- function `GetWorkItemReassignUserList(WorkItems:String[])` -> PrincipalMgmt.User[] - Gets list of Users which are in container team of passed workitem OIDs
- function `GetWorkItemReassignUserList(WorkItems:String[], RestrictReassignToRole:Boolean?)` -> PrincipalMgmt.User[] - Gets list of Users which are in container team of passed workitem OIDs

