import { canModify } from './permissions';
import { ICertificate } from '../models/ICertificate';

function make(partial: Partial<ICertificate>): ICertificate {
  return {
    id: 1, certificateName: 'x', documentRef: 'x',
    owner: undefined, cc: [], expiryDate: undefined, createdDate: undefined,
    department: undefined, section: undefined, description: '', authorId: 0, ...partial
  };
}

describe('canModify', () => {
  it('true when current user is the Owner', () => {
    const item = make({ owner: { id: 5, title: 'A', email: 'a@x' }, authorId: 9 });
    expect(canModify(item, 5)).toBe(true);
  });
  it('true when current user is the creator (Author)', () => {
    const item = make({ owner: { id: 5, title: 'A', email: 'a@x' }, authorId: 7 });
    expect(canModify(item, 7)).toBe(true);
  });
  it('false when user is neither owner nor creator', () => {
    const item = make({ owner: { id: 5, title: 'A', email: 'a@x' }, authorId: 7 });
    expect(canModify(item, 3)).toBe(false);
  });
  it('false when owner is empty and user is not the creator', () => {
    const item = make({ owner: undefined, authorId: 7 });
    expect(canModify(item, 3)).toBe(false);
  });
});
