# NavCriteria

- **Name:** PTC Navigation Criteria
- **Description:** PTC NavigationCriteria
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/NavCriteria`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/NavCriteria/$metadata`  (raw copy: `windchill/NavCriteria.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.NavCriteria`
PTC NavigationCriteria

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| NavigationCriterias | NavigationCriteria | READ |
| CachedNavigationCriterias | CachedNavigationCriteria |  |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### NavigationCriteria
_NavigationCriterias_ [ops=READ; key=ID]
- props: `ApplicableType`:String (req); `ApplicationName`:String; `ApplyToTopLevelObject`:Boolean; `Centricity`:Boolean; `ConfigSpecs`:ConfigSpec[]; `CreatedOn`:DateTimeOffset (ro); `Filters`:Filter[]; `HideUnresolvedDependents`:Boolean; `ID`:String (ro); `LastModified`:DateTimeOffset (ro); `Name`:String; `SharedToAll`:Boolean; `UseDefaultForUnresolved`:Boolean

#### CachedNavigationCriteria
_Cached Navigation Criteria that is cached in a server-side cache manager_ [ops=READ,CREATE,UPDATE,DELETE; key=ID]
- props: `ID`:String; `Name`:String; `ApplyToTopLevelObject`:Boolean; `UseDefaultForUnresolved`:Boolean; `SharedToAll`:Boolean; `ApplicableType`:String (req); `Centricity`:Boolean; `HideUnresolvedDependents`:Boolean; `Filters`:Filter[]; `ConfigSpecs`:ConfigSpec[]; `ApplicationName`:String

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

