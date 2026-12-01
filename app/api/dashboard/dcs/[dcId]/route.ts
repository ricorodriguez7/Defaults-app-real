import { NextResponse } from 'next/server';
import { ObjectId } from 'mongodb';
import { getAuthorizedEmail } from '@/lib/authorization';
import { getApiErrorMessage } from '@/lib/database-errors';
import { getDb } from '@/lib/mongodb';
import { pageLimit } from '@/lib/list-cursor';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';

type RouteContext = { params: { dcId: string } };

export async function GET(request: Request, { params }: RouteContext) {
  try {
    const email = await getAuthorizedEmail();
    if (!email) return NextResponse.json({ message: 'Sign in with an authorized account.' }, { status: 401 });
    const db = await getDb();
    const paramsQuery = new URL(request.url).searchParams;
    if (paramsQuery.has('limit')) {
      const limit = pageLimit(paramsQuery.get('limit'));
      const cursorValue = paramsQuery.get('cursor');
      let cursor: { snapshotAt: string; date: string; id: string } | null = null;
      if (cursorValue) {
        try {
          const parsed: { snapshotAt?: string; date?: string; id?: string } =
            JSON.parse(Buffer.from(cursorValue, 'base64url').toString('utf8'));
          if (typeof parsed.snapshotAt !== 'string' || typeof parsed.date !== 'string' ||
            typeof parsed.id !== 'string' || !ObjectId.isValid(parsed.id) ||
            Number.isNaN(Date.parse(parsed.snapshotAt))) throw new Error('Invalid DC list cursor.');
          cursor = parsed as { snapshotAt: string; date: string; id: string };
        } catch {
          return NextResponse.json({ error: 'Invalid DC list cursor.' }, { status: 400 });
        }
      }
      const isNoDateImport = params.dcId === 'imported:no-date';
      const snapshotAt = cursor?.snapshotAt ?? new Date().toISOString();
      const [dc, matchingStudents] = await Promise.all([
        db.collection('dcs').findOne({ id: params.dcId }, { projection: { _id: 0 } }),
        paramsQuery.get('batch') && ['junior', 'senior', 'not_set'].includes(paramsQuery.get('batch') ?? '')
          ? db.collection('students').find(
            paramsQuery.get('batch') === 'not_set'
              ? { $or: [{ batch: { $exists: false } }, { batch: '' }] }
              : { batch: paramsQuery.get('batch') },
          ).project({ _id: 0, rollNoNormalized: 1 }).toArray()
          : Promise.resolve([]),
      ]);
      if (paramsQuery.get('batch') && !['junior', 'senior', 'not_set'].includes(paramsQuery.get('batch') ?? '')) {
        return NextResponse.json({ error: 'Choose a valid student batch.' }, { status: 400 });
      }
      if (!dc && !isNoDateImport) return NextResponse.json({ message: 'DC not found.' }, { status: 404 });
      const baseQuery: Record<string, unknown> = {
        status: 'removed',
        $or: [{ removedInDcId: params.dcId }, { dcId: params.dcId }],
        createdAt: { $lte: new Date(snapshotAt) },
      };
      if (paramsQuery.get('batch')) {
        baseQuery.rollNoNormalized = { $in: matchingStudents.map((student) => student.rollNoNormalized) };
      }
      const query = { ...baseQuery };
      if (cursor) {
        query.$and = [{
          $or: [
            { date: { $gt: cursor.date } },
            { date: cursor.date, _id: { $gt: new ObjectId(cursor.id) } },
          ],
        }];
      }
      const [total, fetched] = await Promise.all([
        db.collection('defaults').countDocuments(baseQuery),
        db.collection('defaults').find(query, {
          projection: {
            _id: 1, id: 1, rollNo: 1, rollNoNormalized: 1, company: 1, typeId: 1, date: 1,
            removeReason: 1, removalReason: 1, notes: 1, createdAt: 1,
          },
        }).sort({ date: 1, _id: 1 }).limit(limit + 1).toArray(),
      ]);
      const hasMore = fetched.length > limit;
      const records = fetched.slice(0, limit);
      const rollNos = Array.from(new Set(records.map((record) => record.rollNo)));
      const typeIds = Array.from(new Set(records.map((record) => record.typeId)));
      const [students, types] = await Promise.all([
        rollNos.length ? db.collection('students').find({ rollNo: { $in: rollNos } }).project({ _id: 0, rollNo: 1, name: 1, batch: 1 }).toArray() : [],
        typeIds.length ? db.collection('default_types').find({ id: { $in: typeIds } }).project({ _id: 0, id: 1, name: 1 }).toArray() : [],
      ]);
      const studentByRollNo = new Map(students.map((student) => [student.rollNo.toUpperCase(), student]));
      const typeById = new Map(types.map((type) => [type.id, type.name]));
      const items = records.map((record) => {
        const student = studentByRollNo.get(String(record.rollNo).toUpperCase());
        const { _id, ...publicRecord } = record;
        return {
          ...publicRecord,
          studentName: student?.name ?? record.rollNo,
          batch: student?.batch,
          typeName: typeById.get(record.typeId) ?? record.typeId,
          removeReason: record.removeReason ?? record.removalReason ?? record.notes ?? '',
        };
      });
      const last = records[records.length - 1];
      const nextCursor = hasMore && last
        ? Buffer.from(JSON.stringify({
          snapshotAt,
          date: String(last.date ?? ''),
          id: String(last._id),
        })).toString('base64url')
        : null;
      return NextResponse.json({
        dc: dc ?? { id: params.dcId, date: '', status: 'Completed', source: 'import', imported: true },
        items,
        nextCursor,
        total,
        meta: { dc: dc ?? { id: params.dcId, date: '', status: 'Completed', source: 'import', imported: true } },
      });
    }

    const [dc, records] = await Promise.all([
      db.collection('dcs').findOne({ id: params.dcId }, { projection: { _id: 0 } }),
      db.collection('defaults').find({
        status: 'removed',
        $or: [{ removedInDcId: params.dcId }, { dcId: params.dcId }],
      }, { projection: { _id: 0, rollNoNormalized: 0 } }).sort({ date: 1, rollNo: 1 }).toArray(),
    ]);
    const isNoDateImport = params.dcId === 'imported:no-date';
    if (!dc && !isNoDateImport) return NextResponse.json({ message: 'DC not found.' }, { status: 404 });
    const rollNos = Array.from(new Set(records.map((record) => record.rollNo)));
    const typeIds = Array.from(new Set(records.map((record) => record.typeId)));
    const [students, types] = await Promise.all([
      db.collection('students').find({ rollNo: { $in: rollNos } }).project({ _id: 0, rollNo: 1, name: 1, batch: 1 }).toArray(),
      db.collection('default_types').find({ id: { $in: typeIds } }).project({ _id: 0, id: 1, name: 1 }).toArray(),
    ]);
    const studentByRollNo = new Map(students.map((student) => [student.rollNo.toUpperCase(), student]));
    const typeById = new Map(types.map((type) => [type.id, type.name]));
    return NextResponse.json({
      dc: dc ?? { id: params.dcId, date: '', status: 'Completed', source: 'import', imported: true },
      records: records.map((record) => {
        const student = studentByRollNo.get(String(record.rollNo).toUpperCase());
        return {
          ...record,
          studentName: student?.name ?? record.rollNo,
          batch: student?.batch,
          typeName: typeById.get(record.typeId) ?? record.typeId,
          removeReason: record.removeReason ?? record.removalReason ?? record.notes ?? '',
        };
      }),
    });
  } catch (error) {
    console.error('Unable to load removed defaults for dashboard DC.', error);
    return NextResponse.json({ message: getApiErrorMessage(error, 'Unable to load removed defaults for this DC.') }, { status: 500 });
  }
}
