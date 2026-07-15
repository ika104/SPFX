import { mapItemToCertificate, mapInputToPayload, parseSectionName } from './CertificateService';
import { FIELDS } from '../models/fields';

describe('parseSectionName', () => {
  it('splits on the FIRST " - " into department and section', () => {
    expect(parseSectionName('Supply Chain - Procurement')).toEqual({ departmentName: 'Supply Chain', section: 'Procurement' });
  });
  it('keeps later dashes inside the section part', () => {
    expect(parseSectionName('Industrial - Health, Safety and Environment')).toEqual({ departmentName: 'Industrial', section: 'Health, Safety and Environment' });
  });
  it('handles department names that themselves contain no separator', () => {
    expect(parseSectionName('Financial & IT - IT')).toEqual({ departmentName: 'Financial & IT', section: 'IT' });
  });
  it('returns whole string as department and empty section when no separator', () => {
    expect(parseSectionName('Executive')).toEqual({ departmentName: 'Executive', section: '' });
  });
});

describe('mapItemToCertificate', () => {
  it('maps raw PnP item (with expanded person/lookups) to ICertificate', () => {
    const raw: any = {
      Id: 12,
      [FIELDS.certificateName]: 'ISO 9001',
      [FIELDS.documentRef]: 'DOC-1',
      [FIELDS.owner]: { Id: 5, Title: 'Alice', EMail: 'alice@x' },
      [FIELDS.cc]: [{ Id: 6, Title: 'Bob', EMail: 'bob@x' }],
      [FIELDS.expiryDate]: '2026-12-31T00:00:00Z',
      [FIELDS.createdDate]: '2026-01-01T00:00:00Z',
      [FIELDS.department]: { Id: 3, Title: 'Supply Chain' },
      [FIELDS.section]: { Id: 8, Title: 'Supply Chain - Procurement' },
      [FIELDS.description]: 'desc',
      AuthorId: 9
    };
    const c = mapItemToCertificate(raw);
    expect(c.id).toBe(12);
    expect(c.certificateName).toBe('ISO 9001');
    expect(c.owner).toEqual({ id: 5, title: 'Alice', email: 'alice@x' });
    expect(c.cc).toEqual([{ id: 6, title: 'Bob', email: 'bob@x' }]);
    expect(c.department).toEqual({ id: 3, title: 'Supply Chain' });
    expect(c.section).toEqual({ id: 8, title: 'Supply Chain - Procurement' });
    expect(c.expiryDate instanceof Date).toBe(true);
    expect(c.authorId).toBe(9);
  });

  it('tolerates missing optional person/lookup values', () => {
    const raw: any = {
      Id: 1, [FIELDS.certificateName]: 'x', [FIELDS.documentRef]: 'd',
      [FIELDS.owner]: null, [FIELDS.cc]: null,
      [FIELDS.expiryDate]: null, [FIELDS.createdDate]: null,
      [FIELDS.department]: null, [FIELDS.section]: null, [FIELDS.description]: null, AuthorId: 2
    };
    const c = mapItemToCertificate(raw);
    expect(c.owner).toBeUndefined();
    expect(c.cc).toEqual([]);
    expect(c.expiryDate).toBeUndefined();
    expect(c.department).toBeUndefined();
    expect(c.section).toBeUndefined();
    expect(c.description).toBe('');
  });
});

describe('mapInputToPayload', () => {
  it('writes person via <field>Id, multi via <field>Id: {results}, lookups via <field>Id', () => {
    const payload = mapInputToPayload({
      certificateName: 'ISO', documentRef: 'DOC-1',
      ownerId: 5, ccIds: [6, 7], expiryDate: new Date(Date.UTC(2026, 11, 31)),
      createdDate: new Date(Date.UTC(2026, 0, 1)), departmentId: 3, sectionId: 8, description: 'd'
    });
    expect(payload[FIELDS.certificateName]).toBe('ISO');
    expect(payload[`${FIELDS.owner}Id`]).toBe(5);
    expect(payload[`${FIELDS.cc}Id`]).toEqual({ results: [6, 7] });
    expect(payload[`${FIELDS.department}Id`]).toBe(3);
    expect(payload[`${FIELDS.section}Id`]).toBe(8);
    expect(typeof payload[FIELDS.expiryDate]).toBe('string'); // ISO string
  });

  it('omits person/lookup ids when undefined', () => {
    const payload = mapInputToPayload({
      certificateName: 'ISO', documentRef: 'DOC-1',
      ownerId: undefined, ccIds: [], expiryDate: undefined,
      createdDate: undefined, departmentId: undefined, sectionId: undefined, description: ''
    });
    expect(`${FIELDS.owner}Id` in payload).toBe(false);
    expect(payload[`${FIELDS.cc}Id`]).toEqual({ results: [] });
    expect(`${FIELDS.department}Id` in payload).toBe(false);
    expect(`${FIELDS.section}Id` in payload).toBe(false);
  });
});
