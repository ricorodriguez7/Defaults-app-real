import { ObjectId } from 'mongodb';

export type ListCursor = { snapshotAt: string; date: string; id: string; sort?: 'oldest' | 'newest' };

export function encodeListCursor(cursor: ListCursor) {
  return Buffer.from(JSON.stringify(cursor)).toString('base64url');
}

export function decodeListCursor(value: string) {
  try {
    const parsed = JSON.parse(Buffer.from(value, 'base64url').toString('utf8')) as Partial<ListCursor>;
    if (typeof parsed.snapshotAt !== 'string' || typeof parsed.date !== 'string' ||
      typeof parsed.id !== 'string' || !ObjectId.isValid(parsed.id) ||
      (parsed.sort !== undefined && parsed.sort !== 'oldest' && parsed.sort !== 'newest') ||
      Number.isNaN(Date.parse(parsed.snapshotAt))) return null;
    return parsed as ListCursor;
  } catch {
    return null;
  }
}

export function pageLimit(value: string | null, initial = 50) {
  const parsed = Number.parseInt(value ?? '', 10);
  return Math.min(200, Math.max(1, Number.isFinite(parsed) ? parsed : initial));
}
