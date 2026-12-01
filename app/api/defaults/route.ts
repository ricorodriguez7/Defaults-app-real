import { randomUUID } from 'node:crypto';
import { NextResponse } from 'next/server';
import { ObjectId } from 'mongodb';
import { getAuthorizedEmail } from '@/lib/authorization';
import { getApiErrorMessage } from '@/lib/database-errors';
import { syncCurrentDcAutoAdd } from '@/lib/dc-auto-add';
import { findActorMember, isPlacementTeam } from '@/lib/members';
import { getDb, withMongoTransaction } from '@/lib/mongodb';
import { decodeListCursor, encodeListCursor, pageLimit } from '@/lib/list-cursor';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';
export const maxDuration = 30;

function normalizeRollNo(value: unknown) {
  return String(value ?? '').trim().toUpperCase();
}

async function loadDefaults(db: Awaited<ReturnType<typeof getDb>>, includeRemoved: boolean) {
  const query = includeRemoved ? {} : { status: { $ne: 'removed' } };
  const [records, types, members, dcs] = await Promise.all([
    db.collection('defaults').find(query, { projection: { _id: 0, rollNoNormalized: 0 } }).sort({ date: -1, createdAt: -1 }).toArray(),
    db.collection('default_types').find({}, { projection: { _id: 0, id: 1, name: 1 } }).toArray(),
    db.collection('members').find({}, { projection: { _id: 0, memberId: 1, name: 1, team: 1 } }).toArray(),
    db.collection('dcs').find({}, { projection: { _id: 0, id: 1, date: 1 } }).toArray(),
  ]);
  const typeNames = new Map(types.map((type) => [type.id, type.name]));
  const memberById = new Map(members.map((member) => [member.memberId, member]));
  const dcDateById = new Map(dcs.map((dc) => [dc.id, dc.date]));
  return records.map((record) => {
    const loggedBy = memberById.get(record.loggedByMemberId);
    const lastUpdatedBy = memberById.get(record.updatedByMemberId);
    const discussion = record.discussion ? {
      ...record.discussion,
      raisedByName: memberById.get(record.discussion.raisedBy)?.name ?? 'Unknown member',
      notes: (record.discussion.notes ?? []).map((note: { by: string; at: Date; text: string }) => ({
        ...note,
        byName: memberById.get(note.by)?.name ?? 'Unknown member',
      })),
    } : undefined;
    const deferral = record.deferral ? {
      ...record.deferral,
      byName: memberById.get(record.deferral.by)?.name ?? 'Unknown member',
      history: (record.deferral.history ?? []).map((item: { by: string; until: string; reason: string; at: Date }) => ({
        ...item,
        byName: memberById.get(item.by)?.name ?? 'Unknown member',
      })),
    } : undefined;
    return {
      ...record,
      ...(discussion ? { discussion } : {}),
      ...(deferral ? { deferral } : {}),
      typeName: typeNames.get(record.typeId) ?? record.typeId,
      dcDate: dcDateById.get(record.dcId) ?? record.dcDate ?? '',
      loggedByName: loggedBy?.name ?? 'Imported',
      team: loggedBy?.team ?? 'Imported',
      updatedByName: lastUpdatedBy?.name ?? 'Imported',
    };
  });
}

function parseDate(value: unknown) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const date = new Date(`${value}T00:00:00.000Z`);
  return Number.isNaN(date.getTime()) || date.toISOString().slice(0, 10) !== value ? null : date;
}

export async function GET(request: Request) {
  try {
    const email = await getAuthorizedEmail();
    if (!email) return NextResponse.json({ message: 'Sign in with an authorized account.' }, { status: 401 });
    const params = new URL(request.url).searchParams;
    if (!params.has('limit')) {
      const includeRemoved = params.get('includeRemoved') === 'true';
      return NextResponse.json(await loadDefaults(await getDb(), includeRemoved));
    }

    const db = await getDb();
    const limit = pageLimit(params.get('limit'));
    const cursorValue = params.get('cursor');
    const cursor = cursorValue ? decodeListCursor(cursorValue) : null;
    if (cursorValue && !cursor) return NextResponse.json({ error: 'Invalid list cursor.' }, { status: 400 });
    const sort = params.get('sort') === 'oldest' ? 1 : -1;
    const sortName = sort === 1 ? 'oldest' : 'newest';
    if (cursor?.sort && cursor.sort !== sortName) return NextResponse.json({ error: 'The list sort changed; restart pagination.' }, { status: 400 });
    const snapshotAt = cursor?.snapshotAt ?? new Date().toISOString();
    const query: Record<string, unknown> = {};
    query.createdAt = { $lte: new Date(snapshotAt) };
    const andConditions: Record<string, unknown>[] = [];
    let cursorCondition: Record<string, unknown> | null = null;
    if (cursor) {
      cursorCondition = {
        $or: [
          { date: { [sort === -1 ? '$lt' : '$gt']: cursor.date } },
          { date: cursor.date, _id: { [sort === -1 ? '$lt' : '$gt']: new ObjectId(cursor.id) } },
        ],
      };
      andConditions.push(cursorCondition);
    }
    const status = params.get('status') ?? 'active';
    const statusConditions: Record<string, Record<string, unknown>> = {
      active: { status: { $ne: 'removed' } },
      logged: { status: 'logged', dcStatus: { $nin: ['To discuss', 'Deferred'] } },
      locked: { status: 'locked' },
      removed: { status: 'removed' },
      'awaiting team decision': { status: { $ne: 'removed' }, dcStatus: 'To discuss' },
      deferred: { status: { $ne: 'removed' }, dcStatus: 'Deferred' },
      all: {},
    };
    const statusQuery = statusConditions[status.toLowerCase()];
    if (!statusQuery) return NextResponse.json({ error: 'Choose a valid default status.' }, { status: 400 });
    Object.assign(query, statusQuery);
    const typeId = params.get('type');
    const memberId = params.get('member');
    const dcId = params.get('dc');
    const dateFrom = params.get('dateFrom');
    const dateTo = params.get('dateTo');
    for (const value of [dateFrom, dateTo]) {
      const parsed = value ? new Date(`${value}T00:00:00.000Z`) : null;
      if (value && (!/^\d{4}-\d{2}-\d{2}$/.test(value) || !parsed || Number.isNaN(parsed.getTime()) || parsed.toISOString().slice(0, 10) !== value)) {
        return NextResponse.json({ error: 'Date filters must use YYYY-MM-DD.' }, { status: 400 });
      }
    }
    if (typeId) query.typeId = typeId;
    if (memberId) query.loggedByMemberId = memberId;
    if (dcId) andConditions.push({ $or: [{ dcId }, { removedInDcId: dcId }] });
    if (dateFrom || dateTo) {
      const date: Record<string, string> = {};
      if (dateFrom) date.$gte = dateFrom;
      if (dateTo) date.$lte = dateTo;
      andConditions.push({ date });
    }
    const batch = params.get('batch');
    if (batch) {
      if (!['junior', 'senior', 'not_set'].includes(batch)) return NextResponse.json({ error: 'Choose a valid batch.' }, { status: 400 });
      const batchQuery = batch === 'not_set'
        ? { $or: [{ batch: { $exists: false } }, { batch: '' }] }
        : { batch };
      const matchingStudents = await db.collection('students').find(batchQuery).project({ _id: 0, rollNoNormalized: 1 }).toArray();
      query.rollNoNormalized = { $in: matchingStudents.map((student) => student.rollNoNormalized) };
    }
    const q = params.get('q')?.trim();
    if (q) {
      const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const [matchingStudents, matchingTypes, matchingMembers] = await Promise.all([
        db.collection('students').find({
          $or: [{ rollNo: { $regex: escaped, $options: 'i' } }, { name: { $regex: escaped, $options: 'i' } }],
        }).project({ _id: 0, rollNoNormalized: 1 }).toArray(),
        db.collection('default_types').find({ name: { $regex: escaped, $options: 'i' } }).project({ _id: 0, id: 1 }).toArray(),
        db.collection('members').find({ name: { $regex: escaped, $options: 'i' } }).project({ _id: 0, memberId: 1 }).toArray(),
      ]);
      const rollNos = matchingStudents.map((student) => student.rollNoNormalized);
      andConditions.push({
        $or: [
          { rollNo: { $regex: escaped, $options: 'i' } },
          { rollNoNormalized: { $in: rollNos } },
          { company: { $regex: escaped, $options: 'i' } },
          { typeId: { $in: matchingTypes.map((type) => type.id) } },
          { loggedByMemberId: { $in: matchingMembers.map((member) => member.memberId) } },
        ],
      });
    }
    if (andConditions.length) query.$and = andConditions;

    const collection = db.collection('defaults');
    const countQuery = { ...query };
    if (cursorCondition) {
      const countConditions = andConditions.filter((condition) => condition !== cursorCondition);
      if (countConditions.length) countQuery.$and = countConditions;
      else delete countQuery.$and;
    }
    const [total, fetched] = await Promise.all([
      collection.countDocuments(countQuery),
      collection.find(query, {
        projection: {
          _id: 1, id: 1, rollNo: 1, rollNoNormalized: 1, company: 1, typeId: 1, date: 1, status: 1,
          loggedByMemberId: 1, enteredByEmail: 1, createdAt: 1, updatedAt: 1, updatedByMemberId: 1,
          removedAt: 1, removeReason: 1, dcReference: 1, dcDate: 1, dcId: 1, removedInDcId: 1,
          dcStatus: 1, lockedAt: 1, discussion: 1, deferral: 1, notes: 1,
        },
      }).sort({ date: sort, _id: sort }).limit(limit + 1).toArray(),
    ]);
    const hasMore = fetched.length > limit;
    const page = fetched.slice(0, limit);
    const rollNos = Array.from(new Set(page.map((record) => String(record.rollNoNormalized ?? record.rollNo).toUpperCase())));
    const typeIds = Array.from(new Set(page.map((record) => record.typeId).filter(Boolean)));
    const memberIds = Array.from(new Set(page.flatMap((record) => [record.loggedByMemberId, record.updatedByMemberId]).filter(Boolean)));
    const dcIds = Array.from(new Set(page.map((record) => record.dcId).filter(Boolean)));
    const [types, members, pageStudents, dcs] = await Promise.all([
      typeIds.length ? db.collection('default_types').find({ id: { $in: typeIds } }).project({ _id: 0, id: 1, name: 1 }).toArray() : [],
      memberIds.length ? db.collection('members').find({ memberId: { $in: memberIds } }).project({ _id: 0, memberId: 1, name: 1, team: 1 }).toArray() : [],
      rollNos.length ? db.collection('students').find({ rollNoNormalized: { $in: rollNos } })
        .project({ _id: 0, rollNoNormalized: 1, name: 1, batch: 1 }).toArray() : [],
      dcIds.length ? db.collection('dcs').find({ id: { $in: dcIds } }).project({ _id: 0, id: 1, date: 1 }).toArray() : [],
    ]);
    const typeNames = new Map(types.map((type) => [type.id, type.name]));
    const memberById = new Map(members.map((member) => [member.memberId, member]));
    const studentByRollNo = new Map(pageStudents.map((student) => [student.rollNoNormalized, student]));
    const dcDates = new Map(dcs.map((dc) => [dc.id, dc.date]));
    const items = page.map((record) => {
      const member = memberById.get(record.loggedByMemberId);
      const updatedBy = memberById.get(record.updatedByMemberId);
      const student = studentByRollNo.get(String(record.rollNoNormalized ?? record.rollNo).toUpperCase());
      const { _id, ...publicRecord } = record;
      return {
        ...publicRecord,
        typeName: typeNames.get(record.typeId) ?? record.typeId,
        loggedByName: member?.name ?? 'Imported',
        team: member?.team ?? 'Imported',
        updatedByName: updatedBy?.name ?? 'Imported',
        studentName: student?.name ?? record.rollNo,
        batch: student?.batch,
        dcDate: dcDates.get(record.dcId) ?? record.dcDate ?? '',
      };
    });
    const nextCursor = hasMore && page.length
      ? encodeListCursor({
        snapshotAt,
        date: String(page[page.length - 1].date ?? ''),
        id: String(page[page.length - 1]._id),
        sort: sortName,
      })
      : null;
    return NextResponse.json({ items, nextCursor, total });
  } catch (error) {
    console.error('Unable to load defaults from MongoDB.', error);
    return NextResponse.json({ error: getApiErrorMessage(error, 'Unable to load defaults.') }, { status: 500 });
  }
}

export async function POST(request: Request) {
  try {
    const enteredByEmail = await getAuthorizedEmail();
    if (!enteredByEmail) return NextResponse.json({ message: 'Sign in with an authorized account.' }, { status: 401 });

    const payload = await request.json();
    const rollNo = String(payload?.rollNo ?? '').trim();
    const rollNoNormalized = normalizeRollNo(rollNo);
    const company = String(payload?.company ?? '').trim();
    const typeId = String(payload?.typeId ?? '').trim();
    const date = String(payload?.date ?? '').trim();
    const notes = String(payload?.notes ?? '').trim();
    const eventReason = String(payload?.reason ?? '').trim();

    if (!rollNoNormalized) return NextResponse.json({ message: 'Roll number is required.' }, { status: 400 });
    if (!company || !typeId || !date) {
      return NextResponse.json({ message: 'Company, type and date are required.' }, { status: 400 });
    }
    const parsedDate = parseDate(date);
    if (!parsedDate) return NextResponse.json({ message: 'Enter a valid date.' }, { status: 400 });

    const result = await withMongoTransaction(async (db, session) => {
      const [student, defaultType, actor] = await Promise.all([
        db.collection('students').findOne({ rollNoNormalized }, { session }),
        db.collection('default_types').findOne({ id: typeId, active: true }, { session }),
        findActorMember(db, enteredByEmail),
      ]);

      if (!student) throw new Error('Unknown roll number. Please use a valid student roll number.');
      if (!defaultType) throw new Error('Select an active default type.');
      if (!actor || !isPlacementTeam(actor.team)) throw new Error('Your account must be an active placement or summer internship member to log defaults.');

      const now = new Date();
      const record = {
        id: randomUUID(),
        rollNo: student.rollNo,
        rollNoNormalized,
        memberId: actor.memberId,
        loggedByMemberId: actor.memberId,
        enteredByEmail,
        typeId,
        company,
        date,
        status: 'logged',
        dcReference: '',
        dcId: null,
        dcStatus: 'Not scheduled',
        notes,
        source: 'manual',
        createdAt: now,
        updatedAt: now,
        updatedByMemberId: actor.memberId,
      };
      const event = {
        eventId: randomUUID(),
        defaultId: record.id,
        rollNo: record.rollNo,
        type: 'logged',
        memberId: actor.memberId,
        enteredByEmail,
        at: now,
        reason: eventReason,
        note: '',
        dcReference: '',
        changes: {},
      };

      await db.collection('defaults').insertOne(record, { session });
      await db.collection('default_events').insertOne(event, { session });
      const autoAdd = await syncCurrentDcAutoAdd(db, session, actor.memberId, enteredByEmail, now);
      return { created: record, autoAdd };
    });

    return NextResponse.json({ created: result.created, autoAdd: result.autoAdd });
  } catch (error) {
    const message = error instanceof Error ? error.message : '';
    if (
      message.startsWith('Unknown roll number') ||
      message.startsWith('Select an active') ||
      message.startsWith('Your account')
    ) {
      return NextResponse.json({ message }, { status: 400 });
    }
    console.error('Unable to save default and event to MongoDB.', error);
    return NextResponse.json({ message: getApiErrorMessage(error, 'Unable to save the default or sync it to the current DC. Try again, and contact an administrator if it continues.') }, { status: 500 });
  }
}
