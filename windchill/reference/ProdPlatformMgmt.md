# ProdPlatformMgmt

- **Name:** PTC Product Platform Domain
- **Description:** Provides basic Options and Variants capabilities
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/ProdPlatformMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/ProdPlatformMgmt/$metadata`  (raw copy: `windchill/ProdPlatformMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.ProdPlatformMgmt`
Provides basic Options and Variants capabilities

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| OptionSets | OptionSet | READ |
| VariantSpecifications | VariantSpecification | READ |
| Choices | Choice | READ |
| Options | Option | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### ExpressionAlias : WindchillEntity
_The base type for ExpressionAliases_ [ops=READ]
- props: `CreatedBy`:String (ro); `Definition`:String (ro); `Description`:String (ro); `ExpressionItems`:AssignedExpressionItem[] (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String (req); `Revision`:String (ro); `State`:EnumType (ro); `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `AssignedTo`->WindchillEntity; `UsedIn`->ExpressionAlias; `Context`->DataAdmin.Container; `Versions`->ExpressionAlias[]; `Creator`->PrincipalMgmt.User; `Revisions`->ExpressionAlias[]; `Modifier`->PrincipalMgmt.User
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate

#### OptionGroup : OptionPoolItem
_A group of options_ [ops=READ]
- props: `Name`:String (req)
- nav: `Options`->Option[]

#### SalesChoice : Choice
_A type for Sales Choices_ [ops=READ]
- nav: `SalesOption`->SalesOption

#### IndependentAssignedExpression : WindchillEntity
_An independent assigned expression_ [ops=READ; capabilities=Workable]
- props: `AssignmentType`:EnumType; `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `Definition`:String (ro); `ExpressionItems`:AssignedExpressionItem[] (ro); `IsBasic`:Boolean; `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String; `Number`:String (req); `Revision`:String (ro); `State`:EnumType (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `Context`->DataAdmin.Container; `Versions`->IndependentAssignedExpression[]; `Effectivities`->EffectivityMgmt.Effectivity[] (contained); `Creator`->PrincipalMgmt.User; `Revisions`->IndependentAssignedExpression[]; `Modifier`->PrincipalMgmt.User
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> IndependentAssignedExpression

#### SalesOption : Option
_A type for Sales Options_ [ops=READ]
- nav: `SalesChoices`->SalesChoice[]

#### VariantSpecification : WindchillEntity
_Type for Variant Specification objects._ [ops=READ; capabilities=Workable]
- props: `CheckOutStatus`:String (ro); `CheckoutState`:String (ro); `Comments`:String (ro); `CreatedBy`:String (ro); `Description`:String; `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ManagedAs`:EnumType (ro); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String (req); `ObjectType`:String (ro); `Revision`:String (ro); `State`:EnumType (ro); `TypeIcon`:Icon (ro); `Version`:String (ro); `VersionID`:String (ro); `WorkInProgressState`:WorkInProgressType (ro)
- nav: `NavigationCriteria`->NavCriteria.NavigationCriteria; `ConfigurableModule`->ProdMgmt.Part; `OptionSet`->OptionSet; `Context`->DataAdmin.Container; `ModuleVariantInformationLinks`->ModuleVariantInformationLink[]; `Versions`->VariantSpecification[]; `PrimaryContent`->ContentItem (contained); `Creator`->PrincipalMgmt.User; `Revisions`->VariantSpecification[]; `Modifier`->PrincipalMgmt.User
- action `SetState(State:EnumType)` -> VariantSpecification
- action `Revise(VersionId:String?)` -> VariantSpecification
- action `CheckIn(CheckInNote:String?, CheckOutNote:String?, KeepCheckedOut:Boolean?)` -> VariantSpecification
- action `CheckOut(CheckOutNote:String?)` -> VariantSpecification
- action `UndoCheckOut()` -> VariantSpecification
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList
- function `IsCheckoutAllowed()` -> VariantSpecification

#### DesignOption : Option
_A type for Design Options_ [ops=READ]
- nav: `DesignChoices`->DesignChoice[]

#### OptionSet
_The type that represents the OptionSet_ [ops=READ; key=ID]
- props: `AllowDateEffectivityForChoices`:Boolean (req); `AllowExcludeChoices`:Boolean (req); `AllowExpressionsToNonConfigurableItems`:Boolean (req); `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Latest`:Boolean (ro); `LifeCycleTemplateName`:String (immutable); `ManageLocalRuleChangesIndependentOfOptionSet`:Boolean (req); `Merged`:Boolean; `ModifiedBy`:String (ro); `Name`:String (req); `ReferenceOptionPoolRulesAutomatically`:Boolean (req); `Revision`:String (ro); `State`:EnumType (ro); `Version`:String (ro); `VersionID`:String (ro)
- nav: `Options`->Option[]; `Context`->DataAdmin.Container; `Versions`->OptionSet[]; `Creator`->PrincipalMgmt.User; `Revisions`->OptionSet[]; `Modifier`->PrincipalMgmt.User
- action `SetState(State:EnumType)` -> OptionSet
- action `Revise(VersionId:String?)` -> OptionSet
- function `GetValidStateTransitions()` -> EnumTypeList
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetAllVariantSpecifications()` -> VariantSpecification[]

#### OptionSetAssignableEntity
_The type that represents the OptionSetAssignableEntity_ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `ID`:String (ro); `Identity`:String; `LastModified`:DateTimeOffset (ro)
- nav: `AssignedOptionSet`->OptionSet

#### Choice
_The abstract base type for Choices_ [ops=READ; key=ID]
- props: `CreatedBy`:String (ro); `CreatedOn`:DateTimeOffset (ro); `Description`:String; `DisplayName`:String; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `LifeCycleTemplateName`:String (immutable); `ModifiedBy`:String (ro); `Name`:String (req); `Number`:String; `State`:EnumType (ro)
- nav: `Option`->Option; `Context`->DataAdmin.Container; `Creator`->PrincipalMgmt.User; `Modifier`->PrincipalMgmt.User
- action `SetState(State:EnumType)` -> Choice
- function `GetLifeCycleTemplate()` -> LifeCycleTemplate
- function `GetValidStateTransitions()` -> EnumTypeList

#### DesignChoice : Choice
_A type for Design Choices_ [ops=READ]
- nav: `DesignOption`->DesignOption

#### ModuleVariantInformationLink : WindchillEntity
_Module Variant Information Link._ [ops=READ]
- props: `ObjectType`:String (ro)
- nav: `LinkedTo`->VariantSpecification; `LinkedFrom`->ProdMgmt.Part

#### OptionPoolItem
_An abstract base type representing items that can be contained in an option pool._ [ops=READ; key=ID]
- props: `CreatedOn`:DateTimeOffset (ro); `Description`:String; `ID`:String (ro); `Identity`:String (ro); `LastModified`:DateTimeOffset (ro)
- nav: `Context`->DataAdmin.Container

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

### Unbound operations

- action `GetAssignedExpressions(ExpressionAssignables:WindchillEntity[])` -> AssignedExpression[] - Returns assigned expression data for a collection of ExpressionAssignable entities
- action `GetVariantSpecificationsLinkedFromMVIL(Parts:ProdMgmt.Part[])` -> PartsToVariantSpecificationsListItem[] - Get all VariantSpecifications linked from Module Variant Information Links for a given set of Parts.
- action `GetAssignedOptionSets(OptionSetAssignables:OptionSetAssignableEntity[])` -> OptionSetAssignableListItem[] - Execute GetAssignedOptionSets
- action `SetStateChoices(Choices:Choice[], State:EnumType)` -> Choice[]
- action `SetStateVariantSpecifications(VariantSpecifications:VariantSpecification[], State:EnumType)` -> VariantSpecification[]
- action `ReviseVariantSpecifications(VariantSpecifications:VariantSpecification[])` -> VariantSpecification[]
- action `CheckOutVariantSpecifications(Workables:VariantSpecification[], CheckOutNote:String?)` -> VariantSpecification[]
- action `CheckInVariantSpecifications(Workables:VariantSpecification[], CheckInNote:String?)` -> VariantSpecification[]
- action `UndoCheckOutVariantSpecifications(Workables:VariantSpecification[])` -> VariantSpecification[]
- action `SetStateOptionSets(OptionSets:OptionSet[], State:EnumType)` -> OptionSet[]
- action `ReviseOptionSets(OptionSets:OptionSet[])` -> OptionSet[]

