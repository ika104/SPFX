export interface IPersonRef { id: number; title: string; email: string; }
export interface ILookupRef { id: number; title: string; }

export interface ICertificate {
  id: number;
  certificateName: string;
  documentRef: string;
  owner: IPersonRef | undefined;
  cc: IPersonRef[];
  expiryDate: Date | undefined;
  createdDate: Date | undefined;
  department: ILookupRef | undefined; // -> CC Departments1
  section: ILookupRef | undefined;    // -> CC Sections (title = combined "Dept - Section")
  description: string;
  authorId: number; // SharePoint Author (Created By) user id, for permission checks
}

// Shape the form produces; service maps it to SharePoint payload.
export interface ICertificateInput {
  certificateName: string;
  documentRef: string;
  ownerId: number | undefined;
  ccIds: number[];
  expiryDate: Date | undefined;
  createdDate: Date | undefined;
  departmentId: number | undefined; // CC Departments1 item id
  sectionId: number | undefined;    // CC Sections item id
  description: string;
}

// Master-list option rows for the cascading dropdowns.
export interface IDepartmentOption { id: number; name: string; }               // name = DepartmentName
export interface ISectionOption { id: number; combined: string; departmentName: string; section: string; } // parsed from SectionName
