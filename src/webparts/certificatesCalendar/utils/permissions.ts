import { ICertificate } from '../models/ICertificate';

export function canModify(item: ICertificate, currentUserId: number): boolean {
  const isOwner = item.owner !== undefined && item.owner.id === currentUserId;
  const isCreator = item.authorId === currentUserId;
  return isOwner || isCreator;
}
