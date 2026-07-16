// Internal SharePoint field names. VERIFY against docs/superpowers/notes/field-names.md (Task 3).
// These are best-guess internal names (correct for columns created without a later rename).
// Verified against the live list (2026-07-16). NOTE: two internal names differ from
// display names — `DocumentRefrenceNumber` keeps SharePoint's original misspelling,
// and Section's internal name is `Section0` (collision suffix). Do not "correct" them.
export const FIELDS = {
  certificateName: 'CertificateName',
  documentRef: 'DocumentRefrenceNumber',
  owner: 'Owner',
  cc: 'CC',
  expiryDate: 'ExpiryDate',
  createdDate: 'CreatedDate',
  department: 'Department', // lookup -> CC Departments1
  section: 'Section0',      // lookup -> CC Sections
  description: 'Description'
} as const;

// Calendar list (referenced by stable server-relative URL, not display name).
export const LIST_SERVER_RELATIVE_URL = '/sites/DigitalHUBSupportSite/Lists/Global Calendar';

// Master lists for the cascading dropdowns — referenced by stable server-relative URL
// (the list display names differ from the URL segments, e.g. URL "CC Departments1").
export const DEPARTMENTS_LIST_URL = '/sites/DigitalHUBSupportSite/Lists/CC Departments1';
export const SECTIONS_LIST_URL = '/sites/DigitalHUBSupportSite/Lists/CC Sections';
export const DEPARTMENT_NAME_FIELD = 'DepartmentName'; // in CC Departments1
export const SECTION_NAME_FIELD = 'SectionName';       // in CC Sections (combined "Dept - Section")
export const DEPT_SECTION_SEPARATOR = ' - ';           // split SectionName on FIRST occurrence
