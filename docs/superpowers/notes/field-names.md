# Verified internal field names (Task 3) — confirmed against live list 2026-07-16

Calendar list ("Licenses and Certifications Calendar", URL `/Lists/Global Calendar`):

| Display name | Internal name | Notes |
|---|---|---|
| CertificateName | `CertificateName` | matches |
| Document Reference Number | `DocumentRefrenceNumber` | **keeps SharePoint's misspelling "Refrence"; no `_x0020_`** |
| Owner | `Owner` | Person |
| CC | `CC` | Person (multi) |
| ExpiryDate | `ExpiryDate` | DateTime |
| CreatedDate | `CreatedDate` | DateTime |
| Department | `Department` | Lookup → CC Departments1 |
| Section | `Section0` | Lookup → CC Sections; **internal name has `0` collision suffix** |
| Description | `Description` | assumed standard (not explicitly re-verified) |

Master lists — referenced by **server-relative URL**, not display title (titles differ from URL segments):
- Departments: `/sites/DigitalHUBSupportSite/Lists/CC Departments1`, name field `DepartmentName`
- Sections: `/sites/DigitalHUBSupportSite/Lists/CC Sections`, name field `SectionName` (combined "Dept - Section")

Lesson: never derive internal names from display names for this list — always verify. `getByTitle` failed on the master lists (title ≠ URL segment); use `web.getList(serverRelativeUrl)`.
