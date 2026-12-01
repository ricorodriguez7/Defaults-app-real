import { NextResponse } from 'next/server';
import { getAuthorizedEmail } from '@/lib/authorization';
import { getApiErrorMessage } from '@/lib/database-errors';
import { getIndiaDate } from '@/lib/dc-auto-add';
import { getDb } from '@/lib/mongodb';
import { pageLimit } from '@/lib/list-cursor';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';
export const maxDuration = 30;

type PlannerCursor = { snapshotAt: string; rollNoNormalized: string };

export async function GET(request: Request) {
  try {
    const email = await getAuthorizedEmail();
    if (!email) return NextResponse.json({ error: 'Sign in with an authorized account.' }, { status: 401 });
    const params = new URL(request.url).searchParams;
    const status = params.get('status') ?? 'ready';
    if (!['ready', 'discussion', 'deferred', 'due'].includes(status)) {
      return NextResponse.json({ error: 'Choose a valid pending-list status.' }, { status: 400 });
    }
    const batch = params.get('batch') ?? '';
    if (batch && !['junior', 'senior', 'not_set'].includes(batch)) {
      return NextResponse.json({ error: 'Choose a valid student batch.' }, { status: 400 });
    }
    const cursorValue = params.get('cursor');
    let cursor: PlannerCursor | null = null;
    if (cursorValue) {
      try {
        const parsed = JSON.parse(Buffer.from(cursorValue, 'base64url').toString('utf8')) as Partial<PlannerCursor>;
        if (typeof parsed.snapshotAt !== 'string' || typeof parsed.rollNoNormalized !== 'string' ||
          Number.isNaN(Date.parse(parsed.snapshotAt))) throw new Error('Invalid planner cursor.');
        cursor = parsed as PlannerCursor;
      } catch {
        return NextResponse.json({ error: 'Invalid planner cursor.' }, { status: 400 });
      }
    }
    const snapshotAt = cursor?.snapshotAt ?? new Date().toISOString();
    const db = await getDb();
    const today = getIndiaDate(new Date());
    const todayStart = new Date(`${today}T00:00:00.000Z`);
    const tomorrowStart = new Date(todayStart);
    tomorrowStart.setUTCDate(tomorrowStart.getUTCDate() + 1);
    const match: Record<string, unknown> = {
      status: { $ne: 'removed' },
      createdAt: { $lte: new Date(snapshotAt) },
    };
    if (status === 'ready') {
      match.status = 'logged';
      match.$or = [{ dcStatus: 'Not scheduled' }, { dcStatus: { $exists: false } }];
    } else if (status === 'discussion') {
      match.dcStatus = 'To discuss';
    } else if (status === 'deferred') {
      match.dcStatus = 'Deferred';
    } else {
      const plannedDcs = await db.collection('dcs').find({ status: 'Planned' }, { projection: { _id: 0, date: 1 } }).toArray();
      const nextDcDue = plannedDcs.map((dc) => ({
        'deferral.until': 'next_dc',
        'deferral.at': { $lte: new Date(`${dc.date}T23:59:59.999Z`) },
      }));
      match.$or = [
        {
          dcStatus: 'Deferred',
          'deferral.until': { $type: 'string', $ne: 'next_dc', $lte: today },
        },
        ...nextDcDue,
        { dcStatus: 'Not scheduled', deferralDueAt: { $gte: todayStart, $lt: tomorrowStart } },
      ];
    }

    const q = params.get('q')?.trim();
    const escaped = q?.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const postLookupFilters: Record<string, unknown>[] = [];
    if (batch === 'junior' || batch === 'senior') postLookupFilters.push({ 'student.batch': batch });
    if (batch === 'not_set') {
      postLookupFilters.push({
        $or: [{ 'student.batch': { $exists: false } }, { 'student.batch': null }, { 'student.batch': '' }],
      });
    }
    if (escaped) postLookupFilters.push({
      $or: [
        { rollNo: { $regex: escaped, $options: 'i' } },
        { 'student.name': { $regex: escaped, $options: 'i' } },
      ],
    });

    const groupStages: Record<string, unknown>[] = [
      { $match: match },
    ];
    if (status === 'ready') {
      groupStages.push(
        { $lookup: { from: 'dc_entries', localField: 'rollNoNormalized', foreignField: 'openStudentRollNo', as: 'assignments' } },
        { $match: { assignments: { $eq: [] } } },
      );
    }
    groupStages.push(
      { $group: {
        _id: '$rollNoNormalized',
        rollNo: { $first: '$rollNo' },
        oldestDate: { $min: '$date' },
        defaults: { $push: {
          id: '$id',
          rollNo: '$rollNo',
          company: '$company',
          typeId: '$typeId',
          date: '$date',
          dcStatus: '$dcStatus',
          discussion: '$discussion',
          deferral: '$deferral',
        } },
      } },
      { $lookup: { from: 'students', localField: '_id', foreignField: 'rollNoNormalized', as: 'student' } },
      { $unwind: { path: '$student', preserveNullAndEmptyArrays: true } },
      { $project: {
        _id: 1,
        rollNo: 1,
        name: { $ifNull: ['$student.name', '$rollNo'] },
        batch: '$student.batch',
        oldestDate: 1,
        defaults: 1,
      } },
    );
    if (postLookupFilters.length) groupStages.push({ $match: { $and: postLookupFilters } });
    const cursorMatch = cursor ? [{ $match: { _id: { $gt: cursor.rollNoNormalized } } }] : [];
    const pageSize = pageLimit(params.get('limit'));
    const [result] = await db.collection('defaults').aggregate<{
      items: Array<{
        _id: string;
        rollNo: string;
        name: string;
        batch?: 'junior' | 'senior';
        oldestDate: string;
        defaults: Array<Record<string, unknown>>;
      }>;
      total: Array<{ count: number }>;
    }>([
      ...groupStages,
      { $facet: {
        items: [...cursorMatch, { $sort: { _id: 1 } }, { $limit: pageSize + 1 }],
        total: [{ $count: 'count' }],
      } },
    ]).toArray();
    const fetched = result?.items ?? [];
    const total = result?.total[0]?.count ?? 0;
    const hasMore = fetched.length > pageSize;
    const page = fetched.slice(0, pageSize);
    const typeIds = Array.from(new Set(page.flatMap((student) => student.defaults.map((record) => String(record.typeId ?? ''))).filter(Boolean)));
    const memberIds = Array.from(new Set(page.flatMap((student) => student.defaults.flatMap((record) => {
      const discussion = record.discussion as { raisedBy?: string; notes?: Array<{ by?: string }> } | undefined;
      const deferral = record.deferral as { by?: string; history?: Array<{ by?: string }> } | undefined;
      return [
        discussion?.raisedBy,
        ...(discussion?.notes ?? []).map((note) => note.by),
        deferral?.by,
        ...(deferral?.history ?? []).map((item) => item.by),
      ].filter((value): value is string => Boolean(value));
    }))));
    const [types, members] = await Promise.all([
      typeIds.length ? db.collection('default_types').find({ id: { $in: typeIds } }).project({ _id: 0, id: 1, name: 1 }).toArray() : [],
      memberIds.length ? db.collection('members').find({ memberId: { $in: memberIds } }).project({ _id: 0, memberId: 1, name: 1 }).toArray() : [],
    ]);
    const typeNames = new Map(types.map((type) => [type.id, type.name]));
    const memberNames = new Map(members.map((member) => [member.memberId, member.name]));
    const items = page.map((student) => {
      const defaults = student.defaults.map((record) => {
        const discussion = record.discussion as { raisedBy?: string; notes?: Array<{ by: string; at: Date; text: string }> } | undefined;
        const deferral = record.deferral as { by?: string; until?: string; reason?: string; history?: Array<{ by: string; until: string; reason: string; at: Date }> } | undefined;
        return {
          ...record,
          name: student.name,
          batch: student.batch,
          typeName: typeNames.get(String(record.typeId)) ?? String(record.typeId ?? ''),
          dcStatus: record.dcStatus ?? 'Not scheduled',
          ...(discussion ? { discussion: {
            ...discussion,
            raisedByName: memberNames.get(String(discussion.raisedBy)) ?? 'Unknown member',
            notes: (discussion.notes ?? []).map((note) => ({ ...note, byName: memberNames.get(note.by) ?? 'Unknown member' })),
          } } : {}),
          ...(deferral ? { deferral: {
            ...deferral,
            byName: memberNames.get(String(deferral.by)) ?? 'Unknown member',
            history: (deferral.history ?? []).map((item) => ({ ...item, byName: memberNames.get(item.by) ?? 'Unknown member' })),
          } } : {}),
        };
      });
      const oldest = student.oldestDate ? new Date(`${student.oldestDate}T00:00:00.000Z`) : new Date();
      const daysWaiting = Number.isNaN(oldest.getTime()) ? 0 : Math.max(0, Math.floor((Date.now() - oldest.getTime()) / 86_400_000));
      const rowStatus = status === 'ready' ? 'Ready' : status === 'discussion' ? 'To discuss' : status === 'deferred' ? 'Deferred' : 'Due now';
      return {
        rollNo: student.rollNo,
        name: student.name,
        batch: student.batch,
        defaults,
        defaultCount: defaults.length,
        daysWaiting,
        status: rowStatus,
      };
    });
    const last = page[page.length - 1];
    const nextCursor = hasMore && last
      ? Buffer.from(JSON.stringify({ snapshotAt, rollNoNormalized: last._id })).toString('base64url')
      : null;
    return NextResponse.json({ items, nextCursor, total });
  } catch (error) {
    console.error('Unable to load staged DC planner rows.', error);
    return NextResponse.json({ error: getApiErrorMessage(error, 'Unable to load DC planner rows.') }, { status: 500 });
  }
}
