// Internal SharePoint field names. VERIFY against docs/superpowers/notes/field-names.md (Task 3).
// These are best-guess internal names (correct for columns created without a later rename).
export const FIELDS = {
  certificateName: 'CertificateName',
  documentRef: 'Document_x0020_Reference_x0020_Number',
  owner: 'Owner',
  cc: 'CC',
  expiryDate: 'ExpiryDate',
  createdDate: 'CreatedDate',
  department: 'Department', // lookup -> CC Departments1
  section: 'Section',       // lookup -> CC Sections
  description: 'Description'
} as const;

// Calendar list (referenced by stable server-relative URL, not display name).
export const LIST_SERVER_RELATIVE_URL = '/sites/DigitalHUBSupportSite/Lists/Global Calendar';

// Master lists for the cascading dropdowns (by display title; verify in Task 3).
export const DEPARTMENTS_LIST_TITLE = 'CC Departments1';
export const SECTIONS_LIST_TITLE = 'CC Sections';
export const DEPARTMENT_NAME_FIELD = 'DepartmentName'; // in CC Departments1
export const SECTION_NAME_FIELD = 'SectionName';       // in CC Sections (combined "Dept - Section")
export const DEPT_SECTION_SEPARATOR = ' - ';           // split SectionName on FIRST occurrence
