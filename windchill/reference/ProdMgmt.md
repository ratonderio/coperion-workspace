# ProdMgmt

- **Name:** PTC Product Management Domain
- **Description:** PTC Product Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v7/ProdMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v7/ProdMgmt/$metadata`  (raw copy: `windchill/ProdMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.ProdMgmt`
PTC Product Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| VendorParts | VendorPart | READ,CREATE,UPDATE,DELETE |
| Parts | Part | READ,CREATE,UPDATE,DELETE |
| ManufacturerParts | ManufacturerPart | READ,CREATE,UPDATE,DELETE |
| SupplierParts | SupplierPart | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### SalesOrder : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.SalesOrder_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustPO`:String[] (ro); `LOCALCUSTOMPartAtrCustShipTo`:String[] (ro); `LOCALCUSTOMPartAtrCustSoldTo`:String[] (ro); `LOCALCUSTOMPartAtrEndCust`:String[] (ro); `LOCALCUSTOMPartAtrProjectManagement`:String[] (ro)

#### LOCALCUSTOMPart : Part
_Generated from type LOCAL.CUSTOM.Part_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]

#### BOM
_Bill Of Materials_ [ops=READ]
- props: `PartId`:String; `PartUseId`:String; `PartName`:String; `PartNumber`:String
- nav: `Part`->Part; `PartUse`->PartUse (contained); `Occurrences`->UsageOccurrence[] (contained); `Components`->BOM[] (contained)

#### UsageOccurrence : WindchillEntity
_Part usage occurrence_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `BuildStatus`:EnumType; `ComponentID`:Int64; `Location`:OccurrenceLocation; `ReferenceDesignator`:String
- function `GetAssignedExpression()` -> ProdPlatformMgmt.AssignedExpression

#### PartSubstituteLink : WindchillEntity
_Part substitute link_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `ObjectType`:String (ro); `Quantity`:Double; `ReferenceDesignator`:String; `ReplacementType`:EnumType (ro); `TypeIcon`:Icon (ro); `Unit`:EnumType
- nav: `SubstitutePart`->Part; `Substitute`->ReplacementPart (contained); `SubstituteFor`->PartUse (contained)

#### ManufacturerPart : SupplierPart
_ManufacturerParts_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg); `ManufacturerName`:String[] (ro)
- action `CreateUses(PartUses:PartUse[])` -> PartUse[] - Creates multiple usage links with/without occurrences
- action `GetMultiLevelComponentsReport(NavigationCriteria:NavCriteria.NavigationCriteria?, ShowSingleLevelReport:Boolean?)` -> PartsReportListItem[] - Returns same results as PartStructure's Reports for Multi-Level Components List and Single-Level Consolidated BOM, using Navigation criteria passed in navigationCriteria in the body.
- action `GetPartStructure(NavigationCriteria:NavCriteria.NavigationCriteria?, PathFilterWithSiblings:Boolean?)` -> PartStructureItem - Get Part Structure with Path Info, using the Navigation Criteria passed in the navigationCriteria parameter.
- action `Revise(VersionId:String?)` -> ManufacturerPart
- action `RemoveEffectivities(Effectivities:EffectivityMgmt.Effectivity[])`
- action `ModifyEffectivities(Effectivities:EffectivityMgmt.Effectivity[])` -> EffectivityMgmt.Effectivity[]
- action `SetState(State:EnumType)` -> ManufacturerPart
- action `CheckIn(CheckInNote:String?, CheckOutNote:String?, KeepCheckedOut:Boolean?)` -> ManufacturerPart
- action `CheckOut(CheckOutNote:String?)` -> ManufacturerPart
- action `UndoCheckOut()` -> ManufacturerPart
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> ManufacturerPart
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]

#### Part : WindchillEntity
_Parts_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `AlternateNumber`:EnumType (ro); `AssemblyMode`:EnumType (req); `BOMType`:EnumType (ro); `CabinetName`:String (ro); `ChangeStatus`:Icon (ro); `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `ConfigurableModule`:EnumType (viaAction); `CreatedBy`:String (ro); `DefaultTraceCode`:EnumType (viaAction,req); `DefaultUnit`:EnumType (viaAction,req); `EndItem`:Boolean (viaAction,req); `FolderLocation`:String (ro); `FolderName`:String (ro); `GatheringPart`:Boolean (viaAction,req); `GeneralStatus`:Icon (ro); `Identity`:String (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (viaAction,req); `Number`:String (viaAction); `OEMPartSourcingStatus`:SupplierMgmt.PreferenceData[] (ro); `ObjectType`:String (ro); `OrganizationName`:String (ro); `PhantomManufacturingPart`:Boolean (viaAction,req); `Revision`:String (ro); `ShareStatus`:Icon (ro); `Source`:EnumType (req); `State`:EnumType (ro); `Supersedes`:Icon (ro); `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro); `View`:String; `WorkInProgressState`:WorkInProgressType (ro)
- nav: `Uses`->PartUse[] (contained); `UsedBy`->Part[]; `DescribedBy`->PartDescribeLink[] (contained); `References`->PartReferenceLink[] (contained); `Alternates`->PartAlternateLink[] (contained); `Substitutes`->PartSubstituteLink[] (contained); `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization; `AssignedOptionSet`->ProdPlatformMgmt.OptionSet; `PartDocAssociations`->CADDocumentMgmt.PartDocAssociation[] (contained); `Thumbnails`->ContentItem[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->Part[]; `Folder`->DataAdmin.Folder; `Attachments`->ContentItem[] (contained); `ModuleVariantInformationLinks`->ProdPlatformMgmt.ModuleVariantInformationLink[]; `Versions`->Part[]; `Effectivities`->EffectivityMgmt.Effectivity[] (contained); `AXLEntries`->AXLEntry[] (contained); `Representations`->Visualization.Representation[]; `SmallThumbnails`->ContentItem[] (contained); `Modifier`->PrincipalMgmt.User
- action `GetPartStructure(NavigationCriteria:NavCriteria.NavigationCriteria?, PathFilterWithSiblings:Boolean?)` -> PartStructureItem - Get Part Structure with Path Info, using the Navigation Criteria passed in the navigationCriteria parameter.
- action `CreateUses(PartUses:PartUse[])` -> PartUse[] - Creates multiple usage links with/without occurrences
- action `GetMultiLevelComponentsReport(NavigationCriteria:NavCriteria.NavigationCriteria?, ShowSingleLevelReport:Boolean?)` -> PartsReportListItem[] - Returns same results as PartStructure's Reports for Multi-Level Components List and Single-Level Consolidated BOM, using Navigation criteria passed in navigationCriteria in the body.
- action `RemoveEffectivities(Effectivities:EffectivityMgmt.Effectivity[])`
- action `ModifyEffectivities(Effectivities:EffectivityMgmt.Effectivity[])` -> EffectivityMgmt.Effectivity[]
- action `Revise(VersionId:String?)` -> Part
- action `SetState(State:EnumType)` -> Part
- action `UploadStage1Action(NoOfFiles:Int32, DelegateName:String?)` -> CacheDescriptor[] - upload stage 1 bound action
- action `UploadStage3Action(ContentInfo:ContentInfo[])` -> ApplicationData[] - upload stage 3 bound action
- action `CheckIn(CheckInNote:String?, CheckOutNote:String?, KeepCheckedOut:Boolean?)` -> Part
- action `CheckOut(CheckOutNote:String?)` -> Part
- action `UndoCheckOut()` -> Part
- action `UpdateCommonProperties(Updates:Part)` -> Part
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

#### ManufacturerReplacementPart : ReplacementPart
_General information about the Manufacturer Part selected for the replacement_ [ops=READ]

#### System : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.System_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustShipTo`:String[] (ro); `LOCALCUSTOMPartAtrCustSoldTo`:String[] (ro); `LOCALCUSTOMPartAtrDescription`:String; `LOCALCUSTOMPartAtrEndCust`:String[] (ro); `LOCALCUSTOMProdAtrCustPO`:String[] (ro)

#### PartsReportListItem
_Parts List Report_ [ops=READ]
- props: `ID`:String; `Name`:String; `Number`:String; `HasChildren`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `Resolved`:Boolean; `Quantity`:Double (req); `Unit`:EnumType
- nav: `Part`->Part

#### RawMaterial : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.RawMaterial_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### VendorReplacementPart : ReplacementPart
_General information about the Vendor Part selected for the replacement_ [ops=READ]

#### ElectricalPart : Part
_This electrical part extends Parts entity_ [ops=READ; capabilities=Notifiable,Workable]

#### SupplierReplacementPart : ReplacementPart
_General information about the Supplier Part selected for the replacement_ [ops=READ]

#### SemiFinished : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.SemiFinished_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### ReplacementPart : WindchillEntity
_General information about the Part selected for the replacement_ [ops=READ]
- props: `AltReplacementType`:String (ro); `ConfigurableModule`:EnumType; `DefaultTraceCode`:EnumType (req); `DefaultUnit`:EnumType (req); `EndItem`:Boolean (req); `Identity`:String (ro); `Name`:String (req); `Number`:String; `ObjectType`:String (ro); `OrganizationName`:String (ro); `ReferenceDesignatorRange`:String (ro); `SubReplacementType`:String (ro); `TypeIcon`:Icon (ro)
- nav: `Context`->DataAdmin.Container; `Organization`->PrincipalMgmt.Organization

#### PartStructureItem
_Part Structure Item_ [ops=READ]
- props: `PartId`:String; `HasChildren`:Boolean; `PartUseId`:String; `PartName`:String; `PartNumber`:String; `PathId`:String; `Resolved`:Boolean; `HasUnresolvedObjectsByAccessRights`:Boolean; `PVTreeId`:String; `PVParentTreeId`:String
- nav: `Part`->Part; `PartUse`->PartUse (contained); `Occurrence`->UsageOccurrence (contained); `Components`->PartStructureItem[] (contained); `Alternates`->PartAlternateLink[] (contained); `Substitutes`->PartSubstituteLink[] (contained)

#### PartContent : DataAdmin.FolderContent
_This extends FolderContent entity_ [ops=READ]
- props: `CreatedBy`:String (ro); `ModifiedBy`:String (ro)
- nav: `Part`->Part; `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User

#### PartDescribeLink : WindchillEntity
_Part describe link_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `ObjectType`:String (ro)
- nav: `Describes`->Part; `DescribedBy`->DocMgmt.Document

#### VendorPart : SupplierPart
_VendorParts_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg); `VendorName`:String[] (ro)
- action `CreateUses(PartUses:PartUse[])` -> PartUse[] - Creates multiple usage links with/without occurrences
- action `GetPartStructure(NavigationCriteria:NavCriteria.NavigationCriteria?, PathFilterWithSiblings:Boolean?)` -> PartStructureItem - Get Part Structure with Path Info, using the Navigation Criteria passed in the navigationCriteria parameter.
- action `GetMultiLevelComponentsReport(NavigationCriteria:NavCriteria.NavigationCriteria?, ShowSingleLevelReport:Boolean?)` -> PartsReportListItem[] - Returns same results as PartStructure's Reports for Multi-Level Components List and Single-Level Consolidated BOM, using Navigation criteria passed in navigationCriteria in the body.
- action `SetState(State:EnumType)` -> VendorPart
- action `Revise(VersionId:String?)` -> VendorPart
- action `RemoveEffectivities(Effectivities:EffectivityMgmt.Effectivity[])`
- action `ModifyEffectivities(Effectivities:EffectivityMgmt.Effectivity[])` -> EffectivityMgmt.Effectivity[]
- action `CheckIn(CheckInNote:String?, CheckOutNote:String?, KeepCheckedOut:Boolean?)` -> VendorPart
- action `CheckOut(CheckOutNote:String?)` -> VendorPart
- action `UndoCheckOut()` -> VendorPart
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> VendorPart
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]

#### SupplierPart : Part
_SupplierParts_ [ops=READ; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMProdAtrTemplateType`:String[] (ro)
- action `CreateUses(PartUses:PartUse[])` -> PartUse[] - Creates multiple usage links with/without occurrences
- action `GetPartStructure(NavigationCriteria:NavCriteria.NavigationCriteria?, PathFilterWithSiblings:Boolean?)` -> PartStructureItem - Get Part Structure with Path Info, using the Navigation Criteria passed in the navigationCriteria parameter.
- action `GetMultiLevelComponentsReport(NavigationCriteria:NavCriteria.NavigationCriteria?, ShowSingleLevelReport:Boolean?)` -> PartsReportListItem[] - Returns same results as PartStructure's Reports for Multi-Level Components List and Single-Level Consolidated BOM, using Navigation criteria passed in navigationCriteria in the body.
- action `RemoveEffectivities(Effectivities:EffectivityMgmt.Effectivity[])`
- action `ModifyEffectivities(Effectivities:EffectivityMgmt.Effectivity[])` -> EffectivityMgmt.Effectivity[]
- action `SetState(State:EnumType)` -> SupplierPart
- action `Revise(VersionId:String?)` -> SupplierPart
- action `CheckIn(CheckInNote:String?, CheckOutNote:String?, KeepCheckedOut:Boolean?)` -> SupplierPart
- action `CheckOut(CheckOutNote:String?)` -> SupplierPart
- action `UndoCheckOut()` -> SupplierPart
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> SupplierPart
- function `GetAllVariantSpecifications()` -> ProdPlatformMgmt.VariantSpecification[]

#### Software : LOCALCUSTOMPart
_Generated from type local.spg.PAC5.Software_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro)

#### BuyOut : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.BuyOut_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustTagNum`:String; `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### PartAlternateLink : WindchillEntity
_Part alternate link_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `ObjectType`:String (ro); `ReplacementType`:EnumType (ro); `TwoWay`:Boolean (req); `TypeIcon`:Icon (ro)
- nav: `AlternatePart`->Part; `Alternate`->ReplacementPart (contained); `AlternateFor`->ReplacementPart (contained)

#### PartUse : WindchillEntity
_Part usage link_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `FindNumber`:String; `LineNumber`:Int64; `ObjectType`:String (ro); `PartOccurrenceAssignedExpression`:String[] (ro); `Quantity`:Double (req); `ReferenceDesignatorRange`:String (ro); `TraceCode`:EnumType (req); `Unit`:EnumType (req)
- nav: `Uses`->Part; `UsedBy`->Part; `Occurrences`->UsageOccurrence[] (contained)
- function `GetAssignedExpression()` -> ProdPlatformMgmt.AssignedExpression

#### PartReferenceLink
_Part reference link_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `ObjectType`:String (ro)
- nav: `ReferencedBy`->Part; `References`->DocMgmt.Document

#### FlowItem : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.FlowItem_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustPO`:String[] (ro); `LOCALCUSTOMPartAtrCustShipTo`:String[] (ro); `LOCALCUSTOMPartAtrCustSoldTo`:String[] (ro); `LOCALCUSTOMPartAtrCustTagNum`:String; `LOCALCUSTOMPartAtrDescription`:String; `LOCALCUSTOMPartAtrEndCust`:String[] (ro)

#### LocalPart : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.LocalPart_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrERPNum`:String; `LOCALCUSTOMPartAtrERPShrtDesc`:String; `LOCALCUSTOMPartAtrMtlConst`:EnumType; `LOCALCUSTOMPartAtrPOText`:String; `LOCALCUSTOMPartAtrPreOrder`:Boolean; `LOCALCUSTOMPartAtrSparePart`:Boolean; `LOCALCUSTOMPartAtrTemplateType`:String[] (ro); `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### LineItem : LOCALCUSTOMPart
_Generated from type LOCAL.CUSTOM.Part.LineItem_ [ops=READ,CREATE,UPDATE,DELETE; capabilities=Notifiable,Workable]
- props: `LOCALCUSTOMPartAtrCustTagNum`:String; `LOCALCUSTOMPartAtrWeight`:QuantityOfMeasureType (unit=kg)

#### AXLEntry : WindchillEntity
_AML / AVL Entries_ [ops=READ,CREATE,UPDATE,DELETE]
- props: `ManufacturerPartSourcingStatus`:SupplierMgmt.SourcingStatus; `ObjectType`:String (ro); `VendorPartSourcingStatus`:SupplierMgmt.SourcingStatus
- nav: `SourcingContext`->SupplierMgmt.SourcingContext; `ManufacturerPartReference`->ManufacturerPart; `VendorPartReference`->VendorPart; `OEMPartReference`->Part

### Complex types

#### OccurrenceLocation : Location
_Property for Uses Occurrence Location_

#### PartsListItem
_Item of a parts list with an aggregate quantity of a part in a BOM._
- props: `Quantity`:Double (req); `Unit`:EnumType
- nav: `Part`->Part; `PartUses`->PartUse[] (contained)

### Unbound operations

- action `CreateAssociations(PartDocAssociations:CADDocumentMgmt.PartDocAssociation[])` -> CADDocumentMgmt.PartDocAssociation[] - Create Single or Multiple Associations between Parts and CAD documents.
- action `DeleteAssociations(PartDocAssociations:CADDocumentMgmt.PartDocAssociation[])` - Delete Single or Multiple Associations between Parts and CAD documents.
- action `SetStateSupplierParts(SupplierParts:SupplierPart[], State:EnumType)` -> SupplierPart[]
- action `ReviseSupplierParts(SupplierParts:SupplierPart[])` -> SupplierPart[]
- action `ReviseParts(Parts:Part[])` -> Part[]
- action `SetStateParts(Parts:Part[], State:EnumType)` -> Part[]
- action `EditPartsSecurityLabels(Parts:Part[])` -> Part[]
- action `CheckOutParts(Workables:Part[], CheckOutNote:String?)` -> Part[]
- action `CheckInParts(Workables:Part[], CheckInNote:String?)` -> Part[]
- action `UndoCheckOutParts(Workables:Part[])` -> Part[]
- action `DeleteParts(Parts:Part[])`
- action `CreateParts(Parts:Part[])` -> Part[]
- action `UpdateParts(Parts:Part[])` -> Part[]
- action `ReviseManufacturerParts(ManufacturerParts:ManufacturerPart[])` -> ManufacturerPart[]
- action `SetStateManufacturerParts(ManufacturerParts:ManufacturerPart[], State:EnumType)` -> ManufacturerPart[]
- action `SetStateVendorParts(VendorParts:VendorPart[], State:EnumType)` -> VendorPart[]
- action `ReviseVendorParts(VendorParts:VendorPart[])` -> VendorPart[]

