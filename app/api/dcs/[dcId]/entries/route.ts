import { NextResponse } from 'next/server';
import { getAuthorizedEmail } from '@/lib/authorization';
import { findActorMember } from '@/lib/members';
import { getDb } from '@/lib/mongodb';
import { pageLimit } from '@/lib/list-cursor';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';
export const maxDuration = 30;

type RouteContext = { params: { dcId: string } };

export async function GET(request: Request, { params }: RouteContext) {
  try {
    const email = await getAuthorizedEmail();
    if (!email) return NextResponse.json({ error: 'Sign in with an authorized account.' }, { status: 401 });
    const db = await getDb();
    if (!await findActorMember(db, email)) {
      return NextResponse.json({ error: 'Your account must be in the active member directory.' }, { status: 403 });
    }

    const searchParams = new URL(request.url).searchParams;
    const limit = pageLimit(searchParams.get('limit'));
    const cursorValue = searchParams.get('cursor');
    let afterRollNo = '';
    if (cursorValue) {
      try {
        const parsed = JSON.parse(Buffer.from(cursorValue, 'base64url').toString('utf8')) as { rollNoNormalized?: unknown };
        if (typeof parsed.rollNoNormalized !== 'string' || !parsed.rollNoNormalized) throw new Error('Invalid entries cursor.');
        afterRollNo = parsed.rollNoNormalized;
      } catch {
        return NextResponse.json({ error: 'Invalid entries cursor.' }, { status: 400 });
      }
    }

    const attendance = searchParams.get('attendance') ?? '';
    if (attendance && !['Pending', 'Present', 'Absent'].includes(attendance)) {
      return NextResponse.json({ error: 'Choose a valid attendance filter.' }, { status: 400 });
    }
    const batch = searchParams.get('batch') ?? '';
    if (batch && !['junior', 'senior', 'not_set'].includes(batch)) {
      return NextResponse.json({ error: 'Choose a valid student batch.' }, { status: 400 });
    }
    const query: Record<string, unknown> = { dcId: params.dcId, removed: { $ne: true } };
    if (attendance) query.attendance = attendance;
    const studentQuery: Record<string, unknown> = {};
    if (batch === 'junior' || batch === 'senior') studentQuery.batch = batch;
    if (batch === 'not_set') studentQuery.$or = [{ batch: { $exists: false } }, { batch: '' }];
    const search = searchParams.get('q')?.trim();
    if (search) {
      const escaped = search.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      studentQuery.$and = [
        ...(Array.isArray(studentQuery.$and) ? studentQuery.$and as Record<string, unknown>[] : []),
        { $or: [{ rollNo: { $regex: escaped, $options: 'i' } }, { name: { $regex: escaped, $options: 'i' } }] },
      ];
    }
    if (batch || search) {
      const matchingStudents = await db.collection('students').find(studentQuery)
        .project({ _id: 0, rollNoNormalized: 1 }).toArray();
      query.rollNoNormalized = { $in: matchingStudents.map((student) => student.rollNoNormalized) };
    }
    const total = await db.collection('dc_entries').countDocuments(query);
    const pageQuery = { ...query };
    if (afterRollNo) pageQuery.rollNoNormalized = {
      ...(query.rollNoNormalized && typeof query.rollNoNormalized === 'object'
        ? query.rollNoNormalized as Record<string, unknown>
        : {}),
      $gt: afterRollNo,
    };

    const [dc, fetched, attendanceCounts, decisionsForCompletion] = await Promise.all([
      db.collection('dcs').findOne({ id: params.dcId }, { projection: { _id: 0 } }),
      db.collection('dc_entries').find(pageQuery, {
        projection: {
          _id: 0, dcId: 1, rollNo: 1, rollNoNormalized: 1, attendance: 1, absentReason: 1, remarks: 1, decisions: 1,
        },
      }).sort({ rollNoNormalized: 1 }).limit(limit + 1).toArray(),
      db.collection('dc_entries').aggregate<{
        _id: null;
        total: number;
        present: number;
        absent: number;
        pending: number;
      }>([
        { $match: { dcId: params.dcId, removed: { $ne: true } } },
        { $group: {
          _id: null,
          total: { $sum: 1 },
          present: { $sum: { $cond: [{ $eq: ['$attendance', 'Present'] }, 1, 0] } },
          absent: { $sum: { $cond: [{ $eq: ['$attendance', 'Absent'] }, 1, 0] } },
          pending: { $sum: { $cond: [{ $eq: ['$attendance', 'Pending'] }, 1, 0] } },
        } },
      ]).toArray(),
      db.collection('dc_entries').aggregate<{ _id: string; count: number }>([
        { $match: { dcId: params.dcId, removed: { $ne: true }, attendance: 'Present' } },
        { $unwind: '$decisions' },
        { $group: { _id: '$decisions.decision', count: { $sum: 1 } } },
      ]).toArray(),
    ]);
    if (!dc) return NextResponse.json({ error: 'DC not found.' }, { status: 404 });

    const hasMore = fetched.length > limit;
    const entries = fetched.slice(0, limit);
    const rollNos = entries.map((entry) => entry.rollNo);
    const rollNoNormalized = entries.map((entry) => entry.rollNoNormalized);
    const defaultIds = Array.from(new Set(entries.flatMap((entry) => (entry.decisions ?? []).map((item: { defaultId: string }) => item.defaultId))));
    const [students, defaults] = await Promise.all([
      rollNoNormalized.length
        ? db.collection('students').find({ rollNoNormalized: { $in: rollNoNormalized } })
          .project({ _id: 0, rollNoNormalized: 1, name: 1, batch: 1 }).toArray()
        : [],
      defaultIds.length
        ? db.collection('defaults').find({ id: { $in: defaultIds } }, {
          projection: { _id: 0, id: 1, rollNo: 1, company: 1, typeId: 1, date: 1, status: 1 },
        }).toArray()
        : [],
    ]);
    const typeIds = Array.from(new Set(defaults.map((record) => record.typeId)));
    const types = typeIds.length
      ? await db.collection('default_types').find({ id: { $in: typeIds } }).project({ _id: 0, id: 1, name: 1 }).toArray()
      : [];
    const studentByRollNo = new Map(students.map((student) => [student.rollNoNormalized, student]));
    const defaultById = new Map(defaults.map((record) => [record.id, record]));
    const typeById = new Map(types.map((type) => [type.id, type.name]));
    const items = entries.map((entry) => {
      const student = studentByRollNo.get(entry.rollNoNormalized);
      return {
        ...entry,
        studentName: student?.name ?? entry.rollNo,
        batch: student?.batch,
        defaults: (entry.decisions ?? []).map((decision: {
          defaultId: string;
          decision: string;
          reason?: string;
          until?: string;
          discussionDate?: string;
        }) => {
          const record = defaultById.get(decision.defaultId);
          if (!record) return null;
          return {
            ...record,
            typeName: typeById.get(record.typeId) ?? record.typeId,
            decision: decision.decision,
            reason: decision.reason ?? '',
            until: decision.until ?? '',
            discussionDate: decision.discussionDate ?? '',
          };
        }).filter(Boolean),
      };
    });
    const last = entries[entries.length - 1];
    const nextCursor = hasMore && last
      ? Buffer.from(JSON.stringify({ rollNoNormalized: last.rollNoNormalized })).toString('base64url')
      : null;
    const counts = attendanceCounts[0] ?? { total: 0, present: 0, absent: 0, pending: 0 };
    const decisionCounts = new Map(decisionsForCompletion.map((item) => [item._id, item.count]));
    return NextResponse.json({
      items,
      nextCursor,
      total,
      meta: {
        dc,
        attendanceCounts: { total: counts.total, present: counts.present, absent: counts.absent, pending: counts.pending },
        completionSummary: {
          present: counts.present,
          absent: counts.absent,
          remove: decisionCounts.get('Remove') ?? 0,
          keep: decisionCounts.get('Keep') ?? 0,
          undecided: decisionCounts.get('Undecided') ?? 0,
          discuss: decisionCounts.get('Discuss with team') ?? 0,
          defer: decisionCounts.get('Defer') ?? 0,
        },
      },
    });
  } catch (error) {
    console.error('Unable to load paged DC entries.', error);
    return NextResponse.json({ error: error instanceof Error ? error.message : 'Unable to load DC entries.' }, { status: 500 });
  }
}
