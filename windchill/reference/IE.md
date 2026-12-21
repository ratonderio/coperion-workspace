# IE

- **Name:** PTC IE Domain
- **Description:** PTC Info*Engine System Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v1/IE`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v1/IE/$metadata`  (raw copy: `windchill/IE.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.IE`
PTC Info*Engine System Domain

### Entity types

#### Group
_An IE Group_ [ops=READ]
- props: `GroupName`:String; `Elements`:Element[]

### Complex types

#### Attribute
_An IE Attribute_
- props: `Name`:String; `Value`:String[]

#### Element
_An IE Element_
- props: `Attributes`:Attribute[]

#### NameValuePair
_Simple Name Value Pair for parameters_
- props: `Name`:String; `Value`:String; `ValueSet`:String[]

### Unbound operations

- action `InvokeIETask(Task:String, Params:NameValuePair[]?)` -> Group[] - Function to invoke IE task

