/* eslint-disable @typescript-eslint/no-explicit-any */
// Raw SharePoint list items are dynamically shaped (expanded person/lookup fields),
// so `any` is used deliberately at the PnPjs boundary; typed models are produced by the mappers.
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { spfi, SPFI, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/attachments';
import '@pnp/sp/site-users/web';
import {
  FIELDS, LIST_SERVER_RELATIVE_URL,
  DEPARTMENTS_LIST_URL, SECTIONS_LIST_URL,
  DEPARTMENT_NAME_FIELD, SECTION_NAME_FIELD, DEPT_SECTION_SEPARATOR
} from '../models/fields';
import { ICertificate, ICertificateInput, IDepartmentOption, ISectionOption } from '../models/ICertificate';

function toPerson(raw: any): ICertificate['owner'] {
  if (!raw || raw.Id === undefined || raw.Id === null) { return undefined; }
  return { id: raw.Id, title: raw.Title ?? '', email: raw.EMail ?? '' };
}
// Lookup value: the display name lives in a custom field (DepartmentName / SectionName),
// not the source list's Title column — so read that, falling back to Title.
function toNamedLookup(raw: any, nameField: string): ICertificate['department'] {
  if (!raw || raw.Id === undefined || raw.Id === null) { return undefined; }
  return { id: raw.Id, title: raw[nameField] ?? raw.Title ?? '' };
}
function toDate(raw: any): Date | undefined {
  return raw ? new Date(raw) : undefined;
}

// Pure: split a combined "Department - Section" on the FIRST separator.
export function parseSectionName(combined: string): { departmentName: string; section: string } {
  const idx = combined.indexOf(DEPT_SECTION_SEPARATOR);
  if (idx < 0) { return { departmentName: combined.trim(), section: '' }; }
  return {
    departmentName: combined.slice(0, idx).trim(),
    section: combined.slice(idx + DEPT_SECTION_SEPARATOR.length).trim()
  };
}

export function mapItemToCertificate(raw: any): ICertificate {
  const ccRaw: any[] = Array.isArray(raw[FIELDS.cc]) ? raw[FIELDS.cc] : [];
  return {
    id: raw.Id,
    certificateName: raw[FIELDS.certificateName] ?? '',
    documentRef: raw[FIELDS.documentRef] ?? '',
    owner: toPerson(raw[FIELDS.owner]),
    cc: ccRaw.map(p => ({ id: p.Id, title: p.Title ?? '', email: p.EMail ?? '' })),
    expiryDate: toDate(raw[FIELDS.expiryDate]),
    createdDate: toDate(raw[FIELDS.createdDate]),
    department: toNamedLookup(raw[FIELDS.department], DEPARTMENT_NAME_FIELD),
    section: toNamedLookup(raw[FIELDS.section], SECTION_NAME_FIELD),
    description: raw[FIELDS.description] ?? '',
    authorId: raw.AuthorId
  };
}

export function mapInputToPayload(input: ICertificateInput): Record<string, unknown> {
  const payload: Record<string, unknown> = {
    [FIELDS.certificateName]: input.certificateName,
    [FIELDS.documentRef]: input.documentRef,
    [FIELDS.description]: input.description,
    // Multi-value person field: PnPjs v4 / modern REST expects a plain array of ids.
    [`${FIELDS.cc}Id`]: input.ccIds
  };
  if (input.ownerId !== undefined) { payload[`${FIELDS.owner}Id`] = input.ownerId; }
  if (input.departmentId !== undefined) { payload[`${FIELDS.department}Id`] = input.departmentId; }
  if (input.sectionId !== undefined) { payload[`${FIELDS.section}Id`] = input.sectionId; }
  if (input.expiryDate) { payload[FIELDS.expiryDate] = input.expiryDate.toISOString(); }
  if (input.createdDate) { payload[FIELDS.createdDate] = input.createdDate.toISOString(); }
  return payload;
}

export class CertificateService {
  private sp: SPFI;
  constructor(context: WebPartContext) {
    this.sp = spfi().using(SPFx(context));
  }
  private list(): ReturnType<SPFI['web']['getList']> {
    return this.sp.web.getList(LIST_SERVER_RELATIVE_URL);
  }
  public async getCurrentUserId(): Promise<number> {
    const u = await this.sp.web.currentUser();
    return u.Id;
  }
  public async getAll(): Promise<ICertificate[]> {
    const items = await this.list().items
      .select(
        'Id', 'AuthorId',
        FIELDS.certificateName, FIELDS.documentRef, FIELDS.expiryDate, FIELDS.createdDate, FIELDS.description,
        `${FIELDS.owner}/Id`, `${FIELDS.owner}/Title`, `${FIELDS.owner}/EMail`,
        `${FIELDS.cc}/Id`, `${FIELDS.cc}/Title`, `${FIELDS.cc}/EMail`,
        `${FIELDS.department}/Id`, `${FIELDS.department}/${DEPARTMENT_NAME_FIELD}`,
        `${FIELDS.section}/Id`, `${FIELDS.section}/${SECTION_NAME_FIELD}`
      )
      .expand(FIELDS.owner, FIELDS.cc, FIELDS.department, FIELDS.section)
      .top(4999)();
    return items.map(mapItemToCertificate);
  }
  // Cascading source #1: all departments (id + DepartmentName).
  public async getDepartments(): Promise<IDepartmentOption[]> {
    const src = await this.sp.web.getList(DEPARTMENTS_LIST_URL).items
      .select('Id', DEPARTMENT_NAME_FIELD).top(4999)();
    return src
      .map((i: any) => ({ id: i.Id, name: (i[DEPARTMENT_NAME_FIELD] ?? '').toString().trim() }))
      .filter((d: IDepartmentOption) => d.name.length > 0)
      .sort((a: IDepartmentOption, b: IDepartmentOption) => a.name.localeCompare(b.name));
  }
  // Cascading source #2: all sections, parsed from the combined SectionName.
  public async getSections(): Promise<ISectionOption[]> {
    const src = await this.sp.web.getList(SECTIONS_LIST_URL).items
      .select('Id', SECTION_NAME_FIELD).top(4999)();
    return src.map((i: any) => {
      const combined = (i[SECTION_NAME_FIELD] ?? '').toString().trim();
      const parsed = parseSectionName(combined);
      return { id: i.Id, combined, departmentName: parsed.departmentName, section: parsed.section };
    });
  }
  public async create(input: ICertificateInput): Promise<number> {
    const res: any = await this.list().items.add(mapInputToPayload(input));
    return res?.Id ?? res?.data?.Id ?? res?.ID;
  }
  public async update(id: number, input: ICertificateInput): Promise<void> {
    await this.list().items.getById(id).update(mapInputToPayload(input));
  }
  public async delete(id: number): Promise<void> {
    await this.list().items.getById(id).delete();
  }

  // --- Attachments ---
  public async getAttachments(itemId: number): Promise<string[]> {
    const files: any[] = await this.list().items.getById(itemId).attachmentFiles();
    return files.map(f => f.FileName);
  }
  public async addAttachment(itemId: number, fileName: string, content: ArrayBuffer): Promise<void> {
    await this.list().items.getById(itemId).attachmentFiles.add(fileName, content);
  }
  public async deleteAttachment(itemId: number, fileName: string): Promise<void> {
    await this.list().items.getById(itemId).attachmentFiles.getByName(fileName).delete();
  }
}
