# EventMgmt

- **Name:** PTC Event Management Domain
- **Description:** PTC Event Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/EventMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v5/EventMgmt/$metadata`  (raw copy: `windchill/EventMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.EventMgmt`
PTC Event Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Events | Event |  |
| EventSubscriptions | EventSubscription | READ,DELETE |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### EntityTypeInFolderEventSubscription : EventSubscription
_Entity event subscription for a given type and folder_ [ops=READ,CREATE]
- props: `SubscribedOnEntityType`:String (req)
- nav: `SubscribedOnFolder`->DataAdmin.Folder

#### EntityTypeInContainerEventSubscription : EventSubscription
_Entity event subscription for a given type and container_ [ops=READ,CREATE]
- props: `SubscribedOnEntityType`:String (req)
- nav: `SubscribedOnContext`->DataAdmin.Container

#### EventSubscription
_Event subscription with external URL to which Windchill POSTs when event occurs._ [ops=READ,DELETE; key=ID]
- props: `CallbackURL`:String (req); `CreatedOn`:DateTimeOffset (ro); `ExpirationDate`:DateTimeOffset; `ID`:String; `LastModified`:DateTimeOffset (ro); `LifeCycleState`:EnumType; `Name`:String (req)
- nav: `SubscribedEvent`->Event

#### Event
_Event to which a user can subscribe via the EventSubscription entity type_ [ops=READ; key=ID]
- props: `ID`:String (req); `Name`:String (req); `Description`:String

#### EntityEventSubscription : EventSubscription
_Entity event subscription_ [ops=READ,CREATE]
- props: `SubscribeAllVersions`:Boolean
- nav: `SubscribedOnEntity`->WindchillEntity

### Unbound operations

- function `GetApplicableEvents(EntityName:String)` -> Event[] - Function to get a list of all events for a given entity type.

