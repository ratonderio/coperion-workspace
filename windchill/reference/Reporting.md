# Reporting

- **Name:** PTC Reporting Domain
- **Description:** PTC Reporting Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/Reporting`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v4/Reporting/$metadata`  (raw copy: `windchill/Reporting.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.Reporting`
PTC Reporting Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| ProjectMonitorItemss | ProjectMonitorItems |  |
| ProjectMonitors | ProjectMonitor |  |
| ReportTemplates | ReportTemplate | READ |
| AutoCADMigrationAttributess | AutoCADMigrationAttributes |  |
| ProcessesInitiatedByCurrentUsers | ProcessesInitiatedByCurrentUser |  |
| AllAverageChangeNoticeCompletionTimes | AllAverageChangeNoticeCompletionTime |  |
| MicroStationMigrationAttributess | MicroStationMigrationAttributes |  |
| OpenProblemReportss | OpenProblemReports |  |
| LegacyReportPostingss | LegacyReportPostings |  |
| TEST_CAD_SAVE_ASs | TEST_CAD_SAVE_AS |  |
| CADDocumentsUploadeds | CADDocumentsUploaded |  |
| ChangeNoticeInfluxAndResolutions | ChangeNoticeInfluxAndResolution |  |
| LegacyReportWorkItemss | LegacyReportWorkItems |  |
| OpenTasksbyParticipants | OpenTasksbyParticipant |  |
| WorkspaceNewObjectss | WorkspaceNewObjects |  |
| LegacyReportActionItemss | LegacyReportActionItems |  |
| CheckedOutDocumentsbyParticipants | CheckedOutDocumentsbyParticipant |  |
| CheckedOutManagedCollectionsbyParticipants | CheckedOutManagedCollectionsbyParticipant |  |
| ACTIVEUSERLISTs | ACTIVEUSERLIST |  |
| AllProblemReportInfluxAndResolutions | AllProblemReportInfluxAndResolution |  |
| LegacyReportUnassignActivitiesEpps | LegacyReportUnassignActivitiesEpp |  |
| LegacyReportPartss | LegacyReportParts |  |
| WTDocumentLatestVersionOfParticularStates | WTDocumentLatestVersionOfParticularState |  |
| ContextsOwnedQuerys | ContextsOwnedQuery |  |
| LegacyReportDocumentss | LegacyReportDocuments |  |
| AverageProblemReportCompletionTimes | AverageProblemReportCompletionTime |  |
| AllChangeNoticeInfluxAndResolutions | AllChangeNoticeInfluxAndResolution |  |
| AdminCheckedOutCADDocumentsReports | AdminCheckedOutCADDocumentsReport |  |
| ActiveUsersLastLoginByRepositorys | ActiveUsersLastLoginByRepository |  |
| BaselineMemberss | BaselineMembers |  |
| USERSs | USERS |  |
| ChangeRequestInfluxAndResolutions | ChangeRequestInfluxAndResolution |  |
| ActiveUsersLastLogins | ActiveUsersLastLogin |  |
| AllAverageChangeRequestCompletionTimes | AllAverageChangeRequestCompletionTime |  |
| PlanStatusEpps | PlanStatusEpp |  |
| CheckedOutMicrostationDocumentss | CheckedOutMicrostationDocuments |  |
| Baselines | Baseline |  |
| WorkspacesIncludingCADDocss | WorkspacesIncludingCADDocs |  |
| LegacyReportDeliverablesEpps | LegacyReportDeliverablesEpp |  |
| ContextPlanResourceAssignmentss | ContextPlanResourceAssignments |  |
| JoinModelRepresentationss | JoinModelRepresentations |  |
| AverageChangeNoticeCompletionTimes | AverageChangeNoticeCompletionTime |  |
| ListAllWorkspacesbyParticipants | ListAllWorkspacesbyParticipant |  |
| Exported_QML_File_Vault_Reports | Exported_QML_File_Vault_Report |  |
| CheckedOutPartsbyParticipants | CheckedOutPartsbyParticipant |  |
| OpenChangeRequestss | OpenChangeRequests |  |
| AverageChangeRequestCompletionTimes | AverageChangeRequestCompletionTime |  |
| WhereUseds | WhereUsed |  |
| AllChangeRequestInfluxAndResolutions | AllChangeRequestInfluxAndResolution |  |
| ContextsCreatedQuerys | ContextsCreatedQuery |  |
| SaveAsHistory_PTCs | SaveAsHistory_PTC |  |
| DomainReportss | DomainReports |  |
| WorkflowLCTHistorys | WorkflowLCTHistory |  |
| LegacyReportActivitiesEpps | LegacyReportActivitiesEpp |  |
| ContextPlanActivitiess | ContextPlanActivities |  |
| CheckedOutCADDocumentsbyParticipants | CheckedOutCADDocumentsbyParticipant |  |
| GROUPs | GROUP |  |
| WVSAdditionalFilesContents | WVSAdditionalFilesContent |  |
| UnlicensedUserss | UnlicensedUsers |  |
| MyPartRequestsReports | MyPartRequestsReport |  |
| AllAverageProblemReportCompletionTimes | AllAverageProblemReportCompletionTime |  |
| OverdueRunningProcessess | OverdueRunningProcesses |  |
| ProblemReportInfluxAndResolutions | ProblemReportInfluxAndResolution |  |
| LegacyReportCadDynamicDocumentss | LegacyReportCadDynamicDocuments |  |
| CheckedoutDocumentss | CheckedoutDocuments |  |
| AllOpenChangeRequestss | AllOpenChangeRequests |  |
| ActivePartRequestsReports | ActivePartRequestsReport |  |
| ContextPlanActionItemss | ContextPlanActionItems |  |
| ChangeRequestTrackBreakdowns | ChangeRequestTrackBreakdown |  |
| AllUserTaskss | AllUserTasks |  |
| OpenChangeNoticess | OpenChangeNotices |  |
| CheckedOutCADDocumentss | CheckedOutCADDocuments |  |
| AllOpenProblemReportss | AllOpenProblemReports |  |
| ContextPlanDeliverabless | ContextPlanDeliverables |  |
| CADDocumentReferencedLifeCycleTemplates1s | CADDocumentReferencedLifeCycleTemplates1 |  |
| AllOpenChangeNoticess | AllOpenChangeNotices |  |
| CADDocumentsReassignLifeCycleTemplates | CADDocumentsReassignLifeCycleTemplate |  |
| ContextPlanSubplanActivitiess | ContextPlanSubplanActivities |  |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### ContextsOwnedQuery : ReportResult
__ [ops=READ]
- props: `ProjectOid`:String (db=wt.inf.container.WTContainer.thePersistInfo.theObjectIdentifier.id); `PersistInfoObjectIdentifierClassname`:String (db=wt.inf.container.WTContainer.thePersistInfo.theObjectIdentifier.classname); `OwnerOid`:String

#### LegacyReportUnassignActivitiesEpp : ReportResult
__ [ops=READ]
- props: `Status`:String (db=com.ptc.projectmanagement.plan.PlanActivity.healthStatusType); `Context`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `RiskLevel`:String (db=com.ptc.projectmanagement.plan.PlanActivity.riskType); `Done`:String (db=com.ptc.projectmanagement.plan.PlanActivity.percentWorkComplete); `Owner`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `LastModified`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.thePersistInfo.modifyStamp); `ObjectID`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `MS`:String; `Deadline`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.deadline); `OWPercentDone`:String; `HealthStatusRED`:String; `SA`:String; `Name`:String (db=com.ptc.projectmanagement.plan.PlanActivity.name); `RiskVERYHIGH`:String; `HealthStatusYELLOW`:String; `Type`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `RWPercentDone`:String; `ContainerReference`:String; `CWPercentDone`:String; `RiskHIGH`:String

#### SaveAsHistory_PTC : ReportResult
__ [ops=READ]
- props: `CopyVersionIdentifierVersionSortId`:String (db=wt.enterprise.MadeFromLink.?); `Number`:String (db=wt.epm.EPMDocument.master>number); `OriginalName`:String (db=wt.enterprise.MadeFromLink.?); `ContextContextcontainerName`:String (db=wt.epm.EPMDocument.?); `OriginalVersionIdentifierVersionSortId`:String (db=wt.enterprise.MadeFromLink.?); `SavedName`:String (db=wt.enterprise.MadeFromLink.?); `Name`:String (db=wt.epm.EPMDocument.master>name)

#### CheckedOutMicrostationDocuments : ReportResult
__ [ops=READ]
- props: `ContextcontainerName`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.?); `ContextContextcontainerName`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.?); `CheckedOutByName`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.?); `CheckedOutByEMail`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.?); `Name`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.master>name)

#### AllUserTasks : ReportResult
__ [ops=READ]
- props: `Status`:String (db=wt.workflow.work.WorkItem.status); `Role`:String (db=wt.workflow.work.WorkItem.role); `Task`:String (db=wt.workflow.work.WorkItem.?); `Description`:String (db=wt.workflow.work.WorkItem.description); `CompletedBy`:String (db=wt.workflow.work.WorkItem.completedBy); `Created`:Date (db=wt.workflow.work.WorkItem.thePersistInfo.createStamp); `WorkItemRole`:String (db=wt.workflow.work.WorkItem.role); `ActionPerformed`:String (db=wt.workflow.work.WorkItem.actionPerformed); `Name`:String (db=wt.org.WTUser.name)

#### Baseline : ReportResult
__ [ops=READ]
- props: `UserName`:String (db=wt.org.WTUser.?); `ObjectType`:String (db=wt.vc.baseline.BaselineMember.?); `ContextName`:String (db=wt.epm.workspaces.EPMWorkspace.?); `WorkspaceName`:String (db=wt.epm.workspaces.EPMWorkspace.name); `Object`:String (db=wt.vc.baseline.BaselineMember.?); `AddedDate`:Date (db=wt.vc.baseline.BaselineMember.thePersistInfo.createStamp)

#### WorkspacesIncludingCADDocs : ReportResult
__ [ops=READ]
- props: `CADDocNumber`:String (db=wt.epm.EPMDocumentMaster.number); `CADDocName`:String (db=wt.epm.EPMDocument.master>name); `WorkspaceName`:String (db=wt.epm.workspaces.EPMWorkspace.name)

#### CADDocumentsReassignLifeCycleTemplate : ReportResult
__ [ops=READ]
- props: `IterationInfoIdentifierIterationId`:String (db=wt.lifecycle.LifeCycleTemplate.iterationInfo.identifier.iterationId); `Number`:String (db=wt.epm.EPMDocument.master>number); `LifeCycleTemplateName`:String (db=wt.lifecycle.LifeCycleTemplate.master>name); `ContextName`:String (db=wt.inf.container.WTContainer.containerInfo.name); `Name`:String (db=wt.epm.EPMDocument.master>name)

#### AverageChangeNoticeCompletionTime : ReportResult
__ [ops=READ]
- props: `AverageDays`:Decimal; `Containers`:String; `Count`:Decimal; `BeginDateEndDate`:Date (db=wt.change2.WTChangeOrder2Master.thePersistInfo.createStamp)

#### ACTIVEUSERLIST : ReportResult
__ [ops=READ]
- props: `Email`:String (db=wt.org.WTUser.?); `Organization`:String (db=wt.org.WTUser.?); `FullName`:String (db=wt.org.WTUser.?); `Name`:String (db=wt.org.WTUser.name)

#### WTDocumentLatestVersionOfParticularState : ReportResult
__ [ops=READ]
- props: `Typetype`:String (db=wt.doc.WTDocument.?); `DocState`:String (db=wt.doc.WTDocument.state.state); `LatestVersion`:String (db=wt.doc.WTDocument.?); `DocNumber`:String (db=wt.doc.WTDocument.master>number); `DocName`:String (db=wt.doc.WTDocument.master>name); `LibraryName`:String (db=wt.inf.library.WTLibrary.containerInfo.name)

#### AverageChangeRequestCompletionTime : ReportResult
__ [ops=READ]
- props: `AverageDays`:Decimal; `Total`:Decimal; `Containers`:String; `BeginDateEndDate`:Date (db=wt.change2.WTChangeRequest2Master.thePersistInfo.createStamp)

#### CheckedOutDocumentsbyParticipant : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `ContextcontainerName`:String (db=wt.doc.WTDocument.?); `Number`:String (db=wt.doc.WTDocument.master>number); `Username`:String (db=wt.org.WTUser.name); `FullName`:String (db=wt.org.WTUser.fullName); `Disabled`:String (db=wt.org.WTUser.disabled); `Name`:String (db=wt.doc.WTDocument.master>name)

#### UnlicensedUsers : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `UniqueDisplayIdentifier`:String (db=wt.org.WTUser.?); `Disabled`:String (db=wt.org.WTUser.disabled); `Name`:String (db=wt.org.WTUser.name)

#### ReportTemplate : WindchillEntity
_A report template is the saved query used to generate a report_ [ops=READ]
- props: `BypassAccessControl`:Boolean; `CabinetName`:String (ro); `CustomActionModel`:String; `Description`:String; `ExposeAsReport`:Boolean; `FolderLocation`:String (ro); `FolderName`:String (ro); `InputPage`:String; `Name`:String; `ResourceBundle`:String; `ResultSetName`:String; `XSLSpec`:String
- nav: `Context`->DataAdmin.Container; `Folder`->DataAdmin.Folder
- action `ExecuteReportTemplate(Criteria:Criteria[]?)` -> ReportResult[] - Executes ReportTemplate and provides XML output,It takes ReportTemplate Object reference ID as a parameter

#### LegacyReportDocuments : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.doc.WTDocument.?); `Status`:String; `RiskLevel`:String; `LastModified`:Date (db=wt.doc.WTDocument.thePersistInfo.modifyStamp); `Done`:String; `StateCheckoutInfo`:String; `ObjectID`:String (db=wt.doc.WTDocument.?); `Comments`:String (db=wt.doc.WTDocument.iterationInfo.note); `Creator`:String (db=wt.doc.WTDocument.?); `Name`:String (db=wt.doc.WTDocument.master>name); `ModifiedBy`:String (db=wt.doc.WTDocument.?); `LatestIteration`:String; `IterationInfoCreatorKey`:String; `Type`:String (db=wt.doc.WTDocument.?); `ContainerReference`:String; `Version`:String (db=wt.doc.WTDocument.?); `State`:String (db=wt.doc.WTDocument.state.state); `IterationInfoModifierKey`:String

#### AllOpenChangeRequests : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.change2.WTChangeRequest2.?); `CreationDate`:Date (db=wt.change2.WTChangeRequest2.thePersistInfo.createStamp); `State`:String (db=wt.change2.WTChangeRequest2.state.state); `ChangeRequest`:String (db=wt.change2.WTChangeRequest2.?); `Creator`:String (db=wt.change2.WTChangeRequest2.?)

#### AllAverageChangeNoticeCompletionTime : ReportResult
__ [ops=READ]
- props: `AverageDays`:Decimal; `Count`:Decimal; `BeginDateEndDate`:Date (db=wt.change2.WTChangeOrder2Master.thePersistInfo.createStamp)

#### CADDocumentsUploaded : ReportResult
__ [ops=READ]
- props: `CheckedOutByObjectIdClassname`:String (db=wt.epm.EPMDocument.lock.locker.key.classname); `CreatedOn`:Date (db=wt.epm.EPMDocument.thePersistInfo.createStamp); `StatusStatus`:String (db=wt.epm.EPMDocument.checkoutInfo.state); `ModifierUserName`:String (db=wt.epm.EPMDocument.?); `ModifiedOn`:Date (db=wt.epm.EPMDocument.thePersistInfo.modifyStamp); `ContextName`:String (db=wt.epm.EPMDocument.?); `CreatorFullName`:String (db=wt.epm.EPMDocument.?); `CADDocNumber`:String (db=wt.epm.EPMDocumentMaster.number); `CADDocName`:String (db=wt.epm.EPMDocument.master>name); `WorkspaceName`:String (db=wt.epm.workspaces.EPMWorkspace.name); `FileName`:String (db=wt.epm.EPMDocumentMaster.CADName); `CheckedOutByObjectIdId`:String (db=wt.epm.EPMDocument.lock.locker.key.id); `ModifierFullName`:String (db=wt.epm.EPMDocument.?)

#### LegacyReportDeliverablesEpp : ReportResult
__ [ops=READ]
- props: `Context`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `Status`:String; `RiskLevel`:String; `CurrentUser`:String; `Owner`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `LastModified`:Date (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.thePersistInfo.modifyStamp); `Done`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.percentComplete); `ObjectID`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `Deadline`:Date (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.deadline); `OWPercentDone`:String; `Name`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.name); `Type`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `ContainerReference`:String; `RWPercentDone`:String; `CWPercentDone`:String

#### ContextPlanDeliverables : ReportResult
__ [ops=READ]
- props: `PP`:String; `Context`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `Owner`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `EstimatedFinishDate`:Date (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.finishDate); `ObjectId`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `Deadline`:Date (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.deadline); `EstimatedStartDate`:Date (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.startDate); `Users`:String; `OwnerOrganization`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `Name`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.name); `PercentComplete`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.percentComplete); `Type`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `PlanName`:String (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.?); `AssignmentDate`:Date (db=com.ptc.projectmanagement.deliverable.PlanDeliverable.thePersistInfo.createStamp)

#### LegacyReportPostings : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.workflow.forum.DiscussionPosting.?); `Status`:String; `RiskLevel`:String; `CurrentUser`:String; `Type`:String (db=wt.workflow.forum.DiscussionPosting.?); `Owner`:String (db=wt.workflow.forum.DiscussionPosting.?); `LastModified`:Date (db=wt.workflow.forum.DiscussionPosting.thePersistInfo.modifyStamp); `Done`:String; `ContainerReference`:String; `ObjectID`:String (db=wt.workflow.forum.DiscussionPosting.?); `Name`:String (db=wt.workflow.forum.DiscussionPosting.subject)

#### DomainReports : ReportResult
__ [ops=READ]
- props: `Report`:String (db=wt.query.template.ReportTemplate.name); `Domain`:String

#### AllAverageChangeRequestCompletionTime : ReportResult
__ [ops=READ]
- props: `AverageDays`:Decimal; `Total`:Decimal; `BeginDateEndDate`:Date (db=wt.change2.WTChangeRequest2Master.thePersistInfo.createStamp)

#### GROUP : ReportResult
__ [ops=READ]
- props: `Email`:String (db=wt.org.WTUser.eMail); `GroupName`:String (db=wt.org.WTGroup.name); `Identity`:String (db=com.ptc.core.lwc.server.LWCGroupMember.?); `Name1`:String (db=wt.org.WTUser.name)

#### OpenChangeNotices : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.change2.WTChangeOrder2.?); `CreationDate`:Date (db=wt.change2.WTChangeOrder2.thePersistInfo.createStamp); `State`:String (db=wt.change2.WTChangeOrder2.state.state); `ChangeNotice`:String (db=wt.change2.WTChangeOrder2.?); `Containers`:String; `Creator`:String (db=wt.change2.WTChangeOrder2.?)

#### LegacyReportParts : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.part.WTPart.?); `Status`:String; `RiskLevel`:String; `LastModified`:Date (db=wt.part.WTPart.thePersistInfo.modifyStamp); `Done`:String; `StateCheckoutInfo`:String; `ObjectID`:String (db=wt.part.WTPart.?); `Comments`:String (db=wt.part.WTPart.iterationInfo.note); `Creator`:String (db=wt.part.WTPart.?); `Name`:String (db=wt.part.WTPart.master>name); `ModifiedBy`:String (db=wt.part.WTPart.?); `LatestIteration`:String; `IterationInfoCreatorKey`:String; `Type`:String (db=wt.part.WTPart.?); `ContainerReference`:String; `Version`:String (db=wt.part.WTPart.?); `State`:String (db=wt.part.WTPart.?); `IterationInfoModifierKey`:String

#### TEST_CAD_SAVE_AS : ReportResult
__ [ops=READ]
- props: `SavedToDESCRIPTION`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DESCRIPTION); `SavedToNAME`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.master>name); `SavedFromNAME`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.master>name); `SavedFromDESCRIPTION`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DESCRIPTION); `SavedToVERSION`:String; `SavedFromVERSION`:String

#### ContextPlanResourceAssignments : ReportResult
__ [ops=READ]
- props: `PP`:String; `Owner`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `RV`:String; `EstimatedFinishDate`:Date (db=com.ptc.projectmanagement.assignment.ResourceAssignment.finishDate); `Risk`:String (db=com.ptc.projectmanagement.assignment.ResourceAssignment.riskType); `Users`:String; `HS`:String; `SA`:String; `EstimatedActualDuration`:Decimal; `Name`:String (db=com.ptc.projectmanagement.plan.PlanActivity.name); `PercentComplete`:String (db=com.ptc.projectmanagement.assignment.ResourceAssignment.percentWorkComplete); `PlanName`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `CSM`:String; `CSL`:String; `ActualStartDate`:Date (db=com.ptc.projectmanagement.assignment.ResourceAssignment.actualStartDate); `Context`:String (db=com.ptc.projectmanagement.assignment.ResourceAssignment.?); `ObjectId`:String (db=com.ptc.projectmanagement.assignment.ResourceAssignment.?); `MS`:String; `Deadline`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.deadline); `EstimatedStartDate`:Date (db=com.ptc.projectmanagement.assignment.ResourceAssignment.startDate); `OwnerOrganization`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `Type`:String (db=com.ptc.projectmanagement.assignment.ResourceAssignment.?); `ActualFinishDate`:Date (db=com.ptc.projectmanagement.assignment.ResourceAssignment.actualFinishDate); `HealthStatus`:String (db=com.ptc.projectmanagement.assignment.ResourceAssignment.healthStatusType); `AssignmentDate`:Date (db=com.ptc.projectmanagement.assignment.ResourceAssignment.thePersistInfo.createStamp)

#### AverageProblemReportCompletionTime : ReportResult
__ [ops=READ]
- props: `AverageDays`:Decimal; `Total`:Decimal; `Containers`:String; `BeginDateEndDate`:Date (db=wt.change2.WTChangeIssueMaster.thePersistInfo.createStamp)

#### ContextPlanSubplanActivities : ReportResult
__ [ops=READ]
- props: `PP`:String; `Owner`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.?); `RV`:String; `EstimatedFinishDate`:Date (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.finishDate); `Risk`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.riskType); `Users`:String; `HS`:String; `SA`:String; `EstimatedActualDuration`:Decimal; `Name`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.name); `PercentComplete`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.percentWorkComplete); `PlanName`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.?); `CSM`:String; `CSL`:String; `ActualStartDate`:Date (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.actualStartDate); `Context`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.?); `ObjectId`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.?); `MS`:String; `Deadline`:Date (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.deadline); `EstimatedStartDate`:Date (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.startDate); `OwnerOrganization`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.?); `Type`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.?); `State`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.plannableState); `ActualFinishDate`:Date (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.actualFinishDate); `HealthStatus`:String (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.healthStatusType); `AssignmentDate`:Date (db=com.ptc.projectmanagement.plannable.proxy.PlannableProxy.thePersistInfo.createStamp)

#### ProjectMonitor : ReportResult
__ [ops=READ]
- props: `IsMilestone`:Decimal; `HealthStatus`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.healthStatusType); `ProjectId`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.containerReference.key.id); `ObjectId`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.thePersistInfo.theObjectIdentifier.id); `RiskType`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.riskType); `Name`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.name)

#### WVSAdditionalFilesContent : ReportResult
__ [ops=READ]
- props: `ApplicationDatadescriptiveIdentity`:String (db=wt.content.ApplicationData.?); `FvItemidA2A2`:String (db=wt.fv.FvItem.?); `LastModified`:Date (db=wt.fv.FvItem.thePersistInfo.modifyStamp); `FileSize`:String (db=wt.content.ApplicationData.fileSize); `VaultFileName`:String (db=wt.fv.FvItem.?); `FileName`:String (db=wt.content.ApplicationData.fileName); `ApplicationDataidA2A2`:String (db=wt.content.ApplicationData.?)

#### ProblemReportInfluxAndResolution : ReportResult
__ [ops=READ]
- props: `Month`:Decimal; `Type`:String; `Year`:Decimal; `EndDate`:Date; `Containers`:String; `Count`:Decimal; `BeginDate`:Date

#### ActiveUsersLastLoginByRepository : ReportResult
__ [ops=READ]
- props: `Maximum`:Date; `Username`:String (db=wt.org.WTUser.name); `LastKnownDomain`:String (db=wt.ufid.Repository.lastKnownDomain); `Days`:Decimal; `EventLabel`:String (db=wt.audit.AuditRecord.eventLabel); `FullName`:String (db=wt.audit.AuditRecord.userName)

#### AllOpenProblemReports : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.change2.WTChangeIssue.?); `CreationDate`:Date (db=wt.change2.WTChangeIssue.thePersistInfo.createStamp); `State`:String (db=wt.change2.WTChangeIssue.state.state); `ProblemReport`:String (db=wt.change2.WTChangeIssue.?); `Creator`:String (db=wt.change2.WTChangeIssue.?)

#### WorkspaceNewObjects : ReportResult
__ [ops=READ]
- props: `UserName`:String (db=wt.org.WTUser.name); `FileName`:String (db=WCTYPE|wt.epm.EPMDocumentMaster.CADName); `Name`:String (db=WCTYPE|wt.epm.EPMDocumentMaster.name); `ParentFolderName`:String (db=WCTYPE|wt.epm.EPMDocument.?)

#### ReportResult
__ [ops=READ]

#### WorkflowLCTHistory : ReportResult
__ [ops=READ]
- props: `PhaseName`:String (db=wt.lifecycle.LifeCycleHistory.phaseName); `LCTID`:String; `ClassName`:String; `FromTo`:Date (db=wt.lifecycle.LifeCycleHistory.thePersistInfo.createStamp); `PhaseCount`:Decimal

#### USERS : ReportResult
__ [ops=READ]
- props: `Email`:String (db=wt.org.WTUser.?); `Organization`:String (db=wt.org.WTUser.?); `FullName`:String (db=wt.org.WTUser.?); `Name`:String (db=wt.org.WTUser.name)

#### AllChangeNoticeInfluxAndResolution : ReportResult
__ [ops=READ]
- props: `Month`:Decimal; `Type`:String; `Year`:Decimal; `EndDate`:Date; `Count`:Decimal; `BeginDate`:Date

#### CheckedOutPartsbyParticipant : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `Contextcontainer`:String (db=wt.part.WTPart.?); `Number`:String (db=wt.part.WTPart.master>number); `Username`:String (db=wt.org.WTUser.name); `FullName`:String (db=wt.org.WTUser.fullName); `Disabled`:String (db=wt.org.WTUser.disabled); `Name`:String (db=wt.part.WTPart.master>name)

#### LegacyReportWorkItems : ReportResult
__ [ops=READ]
- props: `DomainRef`:String; `Type`:String (db=wt.workflow.work.WorkItem.?); `Owner`:String (db=wt.workflow.work.WorkItem.?); `LastModified`:Date (db=wt.workflow.work.WorkItem.thePersistInfo.modifyStamp); `ObjectID`:String (db=wt.workflow.work.WorkItem.?); `OwnerIDs`:String

#### AllAverageProblemReportCompletionTime : ReportResult
__ [ops=READ]
- props: `AverageDays`:Decimal; `Total`:Decimal; `BeginDateEndDate`:Date (db=wt.change2.WTChangeIssueMaster.thePersistInfo.createStamp)

#### ActivePartRequestsReport : ReportResult
__ [ops=READ]
- props: `Context`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.?); `CreatedOn`:Date (db=com.ptc.windchill.suma.npi.WTPartRequest.thePersistInfo.createStamp); `Number`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.master>number); `State`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.?); `Creator`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.?)

#### ProjectMonitorItems : ReportResult
__ [ops=READ]
- props: `Context`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.?); `Owner`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.?); `Type`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.?); `Health`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.healthStatusType); `ObjectId`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.?); `IsMilestone`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.milestone); `ProjectId`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.containerReference.key.id); `Risk`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.riskType); `AssignmentDate`:Date (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.thePersistInfo.createStamp); `PercentDone`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.percentWorkComplete); `Name`:String (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.name); `DueDate`:Date (db=com.ptc.projectmanagement.plan.AbstractPlanActivity.finishDate)

#### CheckedOutCADDocumentsbyParticipant : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `ContextcontainerName`:String (db=wt.epm.EPMDocument.?); `AuthoringApplication`:String (db=wt.epm.EPMDocument.master>authoringApplication); `VersionValue`:String (db=wt.epm.EPMDocument.?); `CheckedOutByFullName`:String (db=wt.epm.EPMDocument.?); `Username`:String (db=wt.org.WTUser.name); `State`:String (db=wt.epm.EPMDocument.state.state); `CheckedOutByEMail`:String (db=wt.epm.EPMDocument.?); `FileName`:String (db=wt.epm.EPMDocument.master>CADName); `Disabled`:String (db=wt.org.WTUser.disabled); `Name`:String (db=wt.epm.EPMDocument.master>name)

#### CheckedoutDocuments : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `ContextcontainerName`:String (db=wt.doc.WTDocument.?); `Number`:String (db=wt.doc.WTDocument.master>number); `Username`:String (db=wt.org.WTUser.name); `FullName`:String (db=wt.org.WTUser.fullName); `Disabled`:String (db=wt.org.WTUser.disabled); `Name`:String (db=wt.doc.WTDocument.master>name)

#### MyPartRequestsReport : ReportResult
__ [ops=READ]
- props: `Context`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.?); `CreatedOn`:Date (db=com.ptc.windchill.suma.npi.WTPartRequest.thePersistInfo.createStamp); `Number`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.master>number); `State`:String (db=com.ptc.windchill.suma.npi.WTPartRequest.?)

#### LegacyReportCadDynamicDocuments : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.epm.EPMDocument.?); `Status`:String; `RiskLevel`:String; `LastModified`:Date (db=wt.epm.EPMDocument.thePersistInfo.modifyStamp); `Done`:String; `StateCheckoutInfo`:String; `ObjectID`:String (db=wt.epm.EPMDocument.?); `Comments`:String (db=wt.epm.EPMDocument.iterationInfo.note); `Creator`:String (db=wt.epm.EPMDocument.?); `Name`:String (db=wt.epm.EPMDocument.master>name); `ModifiedBy`:String (db=wt.epm.EPMDocument.?); `LatestIteration`:String; `IterationInfoCreatorKey`:String; `Type`:String (db=wt.epm.EPMDocument.?); `ContainerReference`:String; `Version`:String (db=wt.epm.EPMDocument.?); `CADDocArbotext`:String; `State`:String (db=wt.epm.EPMDocument.state.state); `DynamicCADDocArbotext`:String; `IterationInfoModifierKey`:String

#### OpenTasksbyParticipant : ReportResult
__ [ops=READ]
- props: `TASKForRole`:String (db=wt.workflow.work.WorkItem.role); `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `TaskSubject`:String (db=wt.workflow.work.WorkItem.?); `Username`:String (db=wt.org.WTUser.name); `FullName`:String (db=wt.org.WTUser.fullName); `TaskNumber`:String (db=wt.workflow.work.WorkItem.?); `WorkflowName`:String (db=wt.workflow.definer.WfProcessTemplate.master>name); `TaskName`:String (db=wt.workflow.work.WfAssignedActivity.name); `Disabled`:String (db=wt.org.WTUser.disabled)

#### ChangeRequestTrackBreakdown : ReportResult
__ [ops=READ]
- props: `Containers`:String; `Count`:Decimal; `BeginDateEndDate`:Date (db=wt.change2.WTChangeRequest2.thePersistInfo.createStamp); `Complexity`:String (db=wt.change2.WTChangeRequest2.theComplexity)

#### OpenChangeRequests : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.change2.WTChangeRequest2.?); `CreationDate`:Date (db=wt.change2.WTChangeRequest2.thePersistInfo.createStamp); `State`:String (db=wt.change2.WTChangeRequest2.state.state); `Containers`:String; `ChangeRequest`:String (db=wt.change2.WTChangeRequest2.?); `Creator`:String (db=wt.change2.WTChangeRequest2.?)

#### AllChangeRequestInfluxAndResolution : ReportResult
__ [ops=READ]
- props: `Month`:Decimal; `Type`:String; `Year`:Decimal; `EndDate`:Date; `Count`:Decimal; `BeginDate`:Date

#### PlanStatusEpp : ReportResult
__ [ops=READ]
- props: `PP`:String; `ActualStart`:Date (db=com.ptc.projectmanagement.plan.Plan.actualStartDate); `Context`:String (db=wt.inf.container.WTContainer.containerInfo.name); `Status`:String (db=com.ptc.projectmanagement.plan.Plan.healthStatusType); `ExS`:String; `Owner`:String (db=com.ptc.projectmanagement.plan.Plan.?); `RV`:String; `ObjectId`:String (db=com.ptc.projectmanagement.plan.Plan.?); `Effort`:Decimal; `ActualFinish`:Date (db=com.ptc.projectmanagement.plan.Plan.actualFinishDate); `Risk`:String (db=com.ptc.projectmanagement.plan.Plan.riskType); `Duration`:Decimal; `EstimatedFinish`:Date (db=com.ptc.projectmanagement.plan.Plan.finishDate); `HS`:String; `Cost`:String (db=com.ptc.projectmanagement.plan.Plan.totalCost); `ActualAccruedCost`:Decimal; `Name`:String (db=com.ptc.projectmanagement.plan.Plan.name); `ActualAccruedEffort`:Decimal; `Type`:String (db=com.ptc.projectmanagement.plan.Plan.?); `PD`:String (db=com.ptc.projectmanagement.plan.Plan.percentWorkComplete); `State`:String (db=com.ptc.projectmanagement.plan.Plan.plannableState); `WorkComplete`:String (db=com.ptc.projectmanagement.plan.Plan.percentWorkComplete); `EstimatedStart`:Date (db=com.ptc.projectmanagement.plan.Plan.startDate)

#### MicroStationMigrationAttributes : ReportResult
__ [ops=READ]
- props: `PACKETFEATURE`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|PACKETFEATURE); `TypeDefinitionReferenceKeyBranchId`:String (db=wt.doc.WTDocument.typeDefinitionReference.key.branchId); `LastModified`:Date (db=wt.doc.WTDocument.thePersistInfo.modifyStamp); `LINEITEM`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|LINEITEM); `Name`:String (db=wt.doc.WTDocument.master>name); `DOCUMENTCLASSIFICATION`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|DOCUMENTCLASSIFICATION); `Contextcontainer`:String (db=wt.doc.WTDocument.?); `Number`:String (db=wt.doc.WTDocument.master>number); `Version`:String (db=wt.doc.WTDocument.?); `DESCRIPTION`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|DESCRIPTION); `State`:String (db=wt.doc.WTDocument.state.state); `PARTNUMBER`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|PARTNUMBER); `MODELEDBY`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|MODELEDBY); `CUSTOMER`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|CUSTOMER); `FileName`:String (db=wt.content.ApplicationData.fileName); `PROJECTNUMBER`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|PROJECTNUMBER); `Locationlocation`:String (db=wt.doc.WTDocument.?); `DRAWINGCODE`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|DRAWINGCODE); `PACKET`:String (db=wt.doc.WTDocument.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument~IBA|PACKET)

#### OverdueRunningProcesses : ReportResult
__ [ops=READ]
- props: `Name`:String (db=wt.workflow.engine.WfProcess.name)

#### ChangeNoticeInfluxAndResolution : ReportResult
__ [ops=READ]
- props: `Month`:Decimal; `Type`:String; `Year`:Decimal; `EndDate`:Date; `Containers`:String; `Count`:Decimal; `BeginDate`:Date

#### AllOpenChangeNotices : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.change2.WTChangeOrder2.?); `CreationDate`:Date (db=wt.change2.WTChangeOrder2.thePersistInfo.createStamp); `State`:String (db=wt.change2.WTChangeOrder2.state.state); `ChangeNotice`:String (db=wt.change2.WTChangeOrder2.?); `Creator`:String (db=wt.change2.WTChangeOrder2.?)

#### LegacyReportActivitiesEpp : ReportResult
__ [ops=READ]
- props: `Status`:String (db=com.ptc.projectmanagement.plan.PlanActivity.healthStatusType); `Context`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `RiskLevel`:String (db=com.ptc.projectmanagement.plan.PlanActivity.riskType); `CurrentUser`:String; `Done`:String (db=com.ptc.projectmanagement.plan.PlanActivity.percentWorkComplete); `Owner`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `LastModified`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.thePersistInfo.modifyStamp); `ObjectID`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `MS`:String; `Deadline`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.deadline); `OWPercentDone`:String; `HealthStatusRED`:String; `SA`:String; `Name`:String (db=com.ptc.projectmanagement.plan.PlanActivity.name); `RiskVERYHIGH`:String; `HealthStatusYELLOW`:String; `Type`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `RWPercentDone`:String; `ContainerReference`:String; `CWPercentDone`:String; `RiskHIGH`:String

#### AdminCheckedOutCADDocumentsReport : ReportResult
__ [ops=READ]
- props: `Typetype`:String (db=wt.epm.EPMDocumentMaster.docType); `OrganizationName`:String (db=wt.epm.EPMDocument.?); `CreatedByEMail`:String (db=wt.epm.workspaces.EPMCheckpoint.?); `EPMWorkspaceWorkspaceName`:String (db=wt.epm.workspaces.EPMWorkspace.name); `WorkspaceName`:String (db=wt.epm.workspaces.EPMCheckpoint.?); `CreatedByName`:String (db=wt.epm.workspaces.EPMCheckpoint.?); `FileName`:String (db=wt.epm.EPMDocument.master>CADName); `EPMDocumentName`:String (db=wt.epm.EPMDocument.master>name); `ContainerContextName`:String (db=wt.epm.workspaces.EPMWorkspace.?); `CheckedOutBy`:String (db=wt.epm.workspaces.EPMCheckpoint.?)

#### CADDocumentReferencedLifeCycleTemplates1 : ReportResult
__ [ops=READ]
- props: `IterationInfoIdentifierIterationId`:String (db=wt.lifecycle.LifeCycleTemplate.iterationInfo.identifier.iterationId); `IterationDisplayIdentifier`:String (db=wt.epm.EPMDocument.?); `Number`:String (db=wt.epm.EPMDocument.master>number); `LifeCycleTemplateName`:String (db=wt.lifecycle.LifeCycleTemplate.master>name); `ContextName`:String (db=wt.inf.container.WTContainer.containerInfo.name); `Name`:String (db=wt.epm.EPMDocument.master>name)

#### JoinModelRepresentations : ReportResult
__ [ops=READ]
- props: `Description`:String (db=wt.content.ApplicationData.description); `Identifier`:String (db=wt.content.ApplicationData.?); `StreamDataObjectIdId`:String (db=wt.content.ApplicationData.streamData.key.id); `FileName`:String (db=wt.content.ApplicationData.fileName); `FileSizeKB`:String (db=wt.content.ApplicationData.?)

#### CheckedOutManagedCollectionsbyParticipant : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `LastModified`:Date (db=com.ptc.core.managedcollection.ManagedCollectionImpl.thePersistInfo.modifyStamp); `Number`:String (db=com.ptc.core.managedcollection.ManagedCollectionImpl.number); `Username`:String (db=wt.org.WTUser.name); `PersistInfoObjectIdentifierId`:String (db=com.ptc.core.managedcollection.ManagedCollectionImpl.thePersistInfo.theObjectIdentifier.id); `CollectionInfoState`:String (db=com.ptc.core.managedcollection.ManagedCollectionImpl.collectionInfo.state); `OwnershipOwnerFullName`:String (db=com.ptc.core.managedcollection.ManagedCollectionImpl.?); `FolderPath`:String (db=com.ptc.core.managedcollection.ManagedCollectionImpl.?); `Disabled`:String (db=wt.org.WTUser.disabled)

#### CheckedOutCADDocuments : ReportResult
__ [ops=READ]
- props: `ContextcontainerName`:String (db=wt.epm.EPMDocument.?); `AuthoringApplication`:String (db=wt.epm.EPMDocument.master>authoringApplication); `VersionValue`:String (db=wt.epm.EPMDocument.?); `CheckedOutByFullName`:String (db=wt.epm.EPMDocument.?); `State`:String (db=wt.epm.EPMDocument.state.state); `CheckedOutByEMail`:String (db=wt.epm.EPMDocument.?); `FileName`:String (db=wt.epm.EPMDocument.master>CADName); `Name`:String (db=wt.epm.EPMDocument.master>name)

#### ProcessesInitiatedByCurrentUser : ReportResult
__ [ops=READ]
- props: `Name`:String (db=wt.workflow.engine.WfProcess.name)

#### WhereUsed : ReportResult
__ [ops=READ]
- props: `AssociatedIteration`:String (db=wt.epm.EPMDocument.iterationInfo.identifier.iterationId); `AssociatedRevision`:String (db=wt.epm.EPMDocument.versionInfo.identifier.versionId); `Number`:String (db=wt.epm.EPMDocumentMaster.number); `Revision`:String (db=wt.epm.EPMDocument.versionInfo.identifier.versionId); `AssociatedNumber`:String (db=wt.epm.EPMDocumentMaster.number); `AssociatedName`:String (db=wt.epm.EPMDocumentMaster.name); `ContextName`:String (db=wt.epm.EPMDocumentMaster.?); `Iteration`:String (db=wt.epm.EPMDocument.iterationInfo.identifier.iterationId); `Name`:String (db=wt.epm.EPMDocumentMaster.name)

#### ActiveUsersLastLogin : ReportResult
__ [ops=READ]
- props: `Maximum`:Date; `UserName`:String (db=wt.audit.AuditRecord.userName); `Days`:Decimal; `EventLabel`:String (db=wt.audit.AuditRecord.eventLabel)

#### ContextPlanActivities : ReportResult
__ [ops=READ]
- props: `PP`:String; `Owner`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `RV`:String; `EstimatedFinishDate`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.finishDate); `Risk`:String (db=com.ptc.projectmanagement.plan.PlanActivity.riskType); `Users`:String; `HS`:String; `SA`:String; `EstimatedActualDuration`:Decimal; `Name`:String (db=com.ptc.projectmanagement.plan.PlanActivity.name); `PercentComplete`:String (db=com.ptc.projectmanagement.plan.PlanActivity.percentWorkComplete); `PlanName`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `CSM`:String; `CSL`:String; `ActualStartDate`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.actualStartDate); `Context`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `ObjectId`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `MS`:String; `Deadline`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.deadline); `EstimatedStartDate`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.startDate); `OwnerOrganization`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `Type`:String (db=com.ptc.projectmanagement.plan.PlanActivity.?); `State`:String (db=com.ptc.projectmanagement.plan.PlanActivity.plannableState); `ActualFinishDate`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.actualFinishDate); `HealthStatus`:String (db=com.ptc.projectmanagement.plan.PlanActivity.healthStatusType); `AssignmentDate`:Date (db=com.ptc.projectmanagement.plan.PlanActivity.thePersistInfo.createStamp)

#### ListAllWorkspacesbyParticipant : ReportResult
__ [ops=READ]
- props: `RepairNeeded`:String (db=wt.org.WTUser.repairNeeded); `LastModified`:Date (db=wt.epm.workspaces.EPMWorkspace.thePersistInfo.modifyStamp); `Description`:String (db=wt.epm.workspaces.EPMWorkspace.description); `ActiveClientCache`:String (db=wt.epm.workspaces.EPMWorkspace.activeClientCache); `PrincipalReferenceFullName`:String (db=wt.epm.workspaces.EPMWorkspace.?); `Transparent`:String (db=wt.epm.workspaces.EPMWorkspace.transparent); `ContextName`:String (db=wt.epm.workspaces.EPMWorkspace.?); `WorkspaceName`:String (db=wt.epm.workspaces.EPMWorkspace.name); `CheckpointCreatorName`:String (db=wt.epm.workspaces.EPMWorkspace.?); `Disabled`:String (db=wt.org.WTUser.disabled); `Created`:Date (db=wt.epm.workspaces.EPMWorkspace.thePersistInfo.createStamp); `Directory`:String (db=wt.epm.workspaces.EPMWorkspace.directory)

#### OpenProblemReports : ReportResult
__ [ops=READ]
- props: `Context`:String (db=wt.change2.WTChangeIssue.?); `CreationDate`:Date (db=wt.change2.WTChangeIssue.thePersistInfo.createStamp); `State`:String (db=wt.change2.WTChangeIssue.state.state); `Containers`:String; `ProblemReport`:String (db=wt.change2.WTChangeIssue.?); `Creator`:String (db=wt.change2.WTChangeIssue.?)

#### AllProblemReportInfluxAndResolution : ReportResult
__ [ops=READ]
- props: `Month`:Decimal; `Type`:String; `Year`:Decimal; `EndDate`:Date; `Count`:Decimal; `BeginDate`:Date

#### ChangeRequestInfluxAndResolution : ReportResult
__ [ops=READ]
- props: `Month`:Decimal; `Type`:String; `Year`:Decimal; `EndDate`:Date; `Containers`:String; `Count`:Decimal; `BeginDate`:Date

#### ContextsCreatedQuery : ReportResult
__ [ops=READ]
- props: `CreatorOid`:String; `ProjectOid`:String (db=wt.inf.container.WTContainer.thePersistInfo.theObjectIdentifier.id)

#### LegacyReportActionItems : ReportResult
__ [ops=READ]
- props: `Status`:String (db=wt.meeting.actionitem.DiscreteActionItem.healthStatus); `Context`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `RiskLevel`:String (db=wt.meeting.actionitem.DiscreteActionItem.riskValue); `CurrentUser`:String; `Done`:String (db=wt.meeting.actionitem.DiscreteActionItem.percentComplete); `LastModified`:Date (db=wt.meeting.actionitem.DiscreteActionItem.thePersistInfo.modifyStamp); `ObjectID`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `ExecutionState`:String; `Deadline`:Date (db=wt.meeting.actionitem.DiscreteActionItem.itemDueDate); `OWPercentDone`:String; `HealthStatusRED`:String; `Name`:String (db=wt.meeting.actionitem.DiscreteActionItem.itemName); `HealthStatusYELLOW`:String; `Type`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `ContainerReference`:String; `RWPercentDone`:String; `CWPercentDone`:String

#### ContextPlanActionItems : ReportResult
__ [ops=READ]
- props: `PP`:String; `Context`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `Owner`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `RV`:String; `EstimatedFinishDate`:Date (db=wt.meeting.actionitem.DiscreteActionItem.estimatedFinish); `ObjectId`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `Deadline`:Date (db=wt.meeting.actionitem.DiscreteActionItem.itemDueDate); `Risk`:String (db=wt.meeting.actionitem.DiscreteActionItem.riskValue); `EstimatedStartDate`:Date (db=wt.meeting.actionitem.DiscreteActionItem.estimatedStart); `DaysOverdue`:Int64 (db=wt.meeting.actionitem.DiscreteActionItem.?); `Users`:String; `OwnerOrganization`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `EstimatedActualDuration`:Int64 (db=wt.meeting.actionitem.DiscreteActionItem.?); `Name`:String (db=wt.meeting.actionitem.DiscreteActionItem.itemName); `PercentComplete`:String (db=wt.meeting.actionitem.DiscreteActionItem.percentComplete); `Type`:String (db=wt.meeting.actionitem.DiscreteActionItem.?); `State`:String (db=wt.meeting.actionitem.DiscreteActionItem.state.state); `ActualFinishDate`:Date (db=wt.meeting.actionitem.DiscreteActionItem.resolutionDate); `CSM`:String; `HealthStatus`:String (db=wt.meeting.actionitem.DiscreteActionItem.healthStatus); `CSL`:String; `AssignmentDate`:Date (db=wt.meeting.actionitem.DiscreteActionItem.thePersistInfo.createStamp); `ActualStartDate`:Date (db=wt.meeting.actionitem.DiscreteActionItem.actualStart)

#### Exported_QML_File_Vault_Report : ReportResult
__ [ops=READ]
- props: `LastModified`:Date (db=wt.fv.FvItem.thePersistInfo.modifyStamp); `FileSize`:String (db=wt.content.ApplicationData.fileSize); `VaultFileName`:String (db=wt.fv.FvItem.?); `FileName`:String (db=wt.content.ApplicationData.fileName)

#### BaselineMembers : ReportResult
__ [ops=READ]
- props: `VersionversionDisplayIdentifier`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.?); `DRAWINGCODEMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation~IBA|DRAWINGCODE); `PARTNUMBER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|PARTNUMBER); `LINEITEMMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation~IBA|LINEITEM); `DRAWINGNUMBER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DRAWINGNUMBER); `STATECADDOCUMENT`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.state.state); `STATEMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.state.state); `DESCRIPTION`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DESCRIPTION); `CUSTOMER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|CUSTOMER); `REVISIONMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.?); `RoleAObjectRef`:String (db=wt.vc.baseline.BaselineMember.?); `MATERIAL`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|MATERIAL); `MODELEDBY`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|MODELEDBY); `MODELEDBYMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation~IBA|MODELEDBY); `DESCRIPTIONMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation~IBA|DESCRIPTION); `MATERIALNUMBER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|MATERIALNUMBER); `MICROSTATIONNAME`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.master>name); `DRAWINGCODE`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DRAWINGCODE); `CADDOCUMENTNAME`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.master>name); `LINEITEMCADDOCUMENT`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|LINEITEM); `MATERIALDESCRIPTION`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|MATERIALDESCRIPTION); `PROJECTNUMBERCADDOCUMENT`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|PROJECTNUMBER); `RoleAObjectId`:String (db=wt.vc.baseline.BaselineMember.?); `PROJECTNUMBERMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation~IBA|PROJECTNUMBER); `CUSTOMERMICROSTATION`:String (db=WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation.WCTYPE|wt.doc.WTDocument|LOCAL.DEFAULT.PAC5CADDocument|LOCAL.DEFAULT.PAC5Microstation~IBA|CUSTOMER)

#### AutoCADMigrationAttributes : ReportResult
__ [ops=READ]
- props: `PACKETFEATURE`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|PACKETFEATURE); `TypeDefinitionReferenceKeyBranchId`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.typeDefinitionReference.key.branchId); `LastModified`:Date (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.thePersistInfo.modifyStamp); `LINEITEM`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|LINEITEM); `Name`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.master>name); `Contextcontainer`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.?); `Number`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.master>number); `Version`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.?); `DESCRIPTION`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DESCRIPTION); `State`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.state.state); `PARTNUMBER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|PARTNUMBER); `MODELEDBY`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|MODELEDBY); `CUSTOMER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|CUSTOMER); `FileName`:String (db=wt.content.ApplicationData.fileName); `PROJECTNUMBER`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|PROJECTNUMBER); `Locationlocation`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.?); `DRAWINGCODE`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|DRAWINGCODE); `PACKET`:String (db=WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument.WCTYPE|wt.epm.EPMDocument|LOCAL.DEFAULT.DefaultEPMDocument~IBA|PACKET)

### Complex types

#### Criteria
_Atribute of each Column in Report Result row_
- props: `Column`:String; `Operator`:String; `Value`:String[]

### Unbound operations

- action `ExecuteReportTemplate(Name:String?, ContainerPath:String?, Criteria:Criteria[]?)` -> ReportResult[] - Executes ReportTemplate and provides XML output,It takes ReportTemplate Object reference ID as a parameter

