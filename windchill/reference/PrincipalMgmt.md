# PrincipalMgmt

- **Name:** PTC Principal Management Domain
- **Description:** PTC Principal Management Domain
- **Service root:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v6/PrincipalMgmt`
- **Metadata:** `https://windchill.fcpm.biz/Windchill/servlet/odata/v6/PrincipalMgmt/$metadata`  (raw copy: `windchill/PrincipalMgmt.xml`)
- Generated from the raw XML by `windchill/build_reference.py`. Do not edit by hand.
- Type names drop the `PTC.` prefix and this domain's own namespace. Property flags: `ro` read-only, `nosort` not sortable, `immutable`, `req` non-nullable, `viaAction` updated only through an action, `unit=` unit of measure, `db=Table.column` Windchill persistence mapping.

## Schema `PTC.PrincipalMgmt`
PTC Principal Management Domain

### Entity sets (queryable collections)

| EntitySet | EntityType | Operations |
|---|---|---|
| Principals | Principal | READ |
| Users | User | READ |
| LicenseGroups | LicenseGroup | READ |
| Groups | Group | READ |

_Navigation property bindings omitted: they are derived from the navigation properties below. See the raw XML if you need the expanded paths._

### Entity types

#### Organization : Group
_Organizations_ [ops=READ]
- props: `BusinessClassification`:String (ro); `ConferencingID`:String (ro); `ConferencingURL`:String (ro); `InternetDomain`:String (ro); `OrganizationID`:OrgId (ro); `PostalAddress`:String (ro); `WebSite`:String (ro)

#### LicenseGroup : Group
_LicenseGroups_ [ops=READ]

#### User : Principal
_Users_ [ops=READ]
- props: `AllowLDAPSynchronization`:Boolean; `AlternateUserName1`:String; `AlternateUserName2`:String; `AlternateUserName3`:String; `AlternateUserName4`:String; `EMail`:String; `FaxNumber`:String; `FullName`:String; `LastName`:String; `MobilePhoneNumber`:String; `OrganizationName`:String; `PersonalCabinetDomain`:String; `PostalAddress`:String; `TelephoneNumber`:String; `UserDomain`:String; `UserPreferredLanguage`:String; `WebSite`:String
- nav: `Groups`->Group[]; `LicenseGroups`->LicenseGroup[]

#### Principal : WindchillEntity
_Principals_ [ops=READ]
- props: `DistinguishedName`:String (ro); `Identity`:String (ro); `Name`:String; `Status`:EnumType (ro)

#### Group : Principal
_Groups_ [ops=READ]
- props: `Description`:String (ro); `DomainName`:String (ro)
- nav: `Users`->User[]

### Complex types

#### OrgId
_Organization identifier_
- props: `CodingSystem`:String; `UniqueIdentifier`:String

