import { NextResponse } from 'next/server';
import { getAuthorizedEmail } from '@/lib/authorization';
import { getApiErrorMessage } from '@/lib/database-errors';
import { getDb } from '@/lib/mongodb';
import { pageLimit } from '@/lib/list-cursor';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';
export const maxDuration = 30;

export async function GET(request: Request) {
  try {
    const email = await getAuthorizedEmail();
    if (!email) return NextResponse.json({ message: 'Sign in with an authorized account.' }, { status: 401 });

    const params = new URL(request.url).searchParams;
    const query: Record<string, unknown> = {};
    const memberId = params.get('memberId');
    const eventType = params.get('type');
    const rollNo = params.get('rollNo')?.trim();
    const team = params.get('team');
    const from = params.get('from');
    const to = params.get('to');
    const category = params.get('category') || 'important';
    const batch = params.get('batch') || '';
    const skip = Math.max(0, Number.parseInt(params.get('skip') || '0', 10) || 0);
    const limit = pageLimit(params.get('limit'), 50);
    const staged = params.has('limit') && !params.has('skip');
    let cursor: { snapshotAt: string; at: string; eventId: string } | null = null;
    const cursorValue = params.get('cursor');
    if (cursorValue) {
      try {
        const parsed: { snapshotAt?: string; at?: string; eventId?: string } =
          JSON.parse(Buffer.from(cursorValue, 'base64url').toString('utf8'));
        if (typeof parsed.snapshotAt !== 'string' || typeof parsed.at !== 'string' ||
          typeof parsed.eventId !== 'string' || Number.isNaN(Date.parse(parsed.snapshotAt)) ||
          Number.isNaN(Date.parse(parsed.at))) throw new Error('Invalid activity cursor.');
        cursor = { snapshotAt: parsed.snapshotAt, at: parsed.at, eventId: parsed.eventId };
      } catch {
        return NextResponse.json({ error: 'Invalid activity cursor.' }, { status: 400 });
      }
    }

    if ((from && !/^\d{4}-\d{2}-\d{2}$/.test(from)) || (to && !/^\d{4}-\d{2}-\d{2}$/.test(to))) {
      return NextResponse.json({ message: 'Date filters must use YYYY-MM-DD.' }, { status: 400 });
    }
    if (memberId) query.memberId = memberId;
    if (eventType) query.type = eventType;
    if (rollNo) query.rollNo = { $regex: `^${rollNo.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, $options: 'i' };
    if (from || to) {
      const at: Record<string, Date> = {};
      if (from) {
        const start = new Date(`${from}T00:00:00.000Z`);
        if (Number.isNaN(start.getTime()) || start.toISOString().slice(0, 10) !== from) {
          return NextResponse.json({ message: 'Enter a valid start date.' }, { status: 400 });
        }
        at.$gte = start;
      }
      if (to) {
        const inclusiveEnd = new Date(`${to}T00:00:00.000Z`);
        if (Number.isNaN(inclusiveEnd.getTime()) || inclusiveEnd.toISOString().slice(0, 10) !== to) {
          return NextResponse.json({ message: 'Enter a valid end date.' }, { status: 400 });
        }
        inclusiveEnd.setUTCDate(inclusiveEnd.getUTCDate() + 1);
        at.$lt = inclusiveEnd;
      }
      query.at = at;
    }

    const db = await getDb();
    const additionalFilters: Record<string, unknown>[] = [];
    if (category !== 'all') {
      const categories: Record<string, string[]> = {
        important: ['logged', 'edited', 'locked', 'unlocked', 'removed', 'restored', 'discuss_flagged', 'discuss_note', 'deferral_due'],
        dc: ['dc_note', 'dc_scheduled', 'dc_unscheduled', 'dc_attendance', 'dc_decision', 'dc_rescheduled', 'dc_cancelled', 'dc_auto_added'],
        members: ['student_locked', 'student_unlocked', 'student_batch_updated'],
        imports: [],
      };
      if (!categories[category]) return NextResponse.json({ message: 'Choose a valid activity category.' }, { status: 400 });
      if (category === 'imports') {
        const legacyImports = await db.collection('defaults').find(
          { source: 'excel_import', importBatchId: { $exists: false } },
          { projection: { _id: 0, id: 1 } },
        ).toArray();
        additionalFilters.push({
          $or: [
            { importBatchId: { $exists: true } },
            { defaultId: { $in: legacyImports.map((record) => record.id) } },
          ],
        });
      } else additionalFilters.push({ type: { $in: categories[category] } });
      if (category === 'important') {
        const legacyImports = await db.collection('defaults').find(
          { source: 'excel_import', importBatchId: { $exists: false } },
          { projection: { _id: 0, id: 1 } },
        ).toArray();
        additionalFilters.push({
          $nor: [
            { importBatchId: { $exists: true } },
            { defaultId: { $in: legacyImports.map((record) => record.id) } },
          ],
        });
      }
    }
    if (batch && !['junior', 'senior', 'not_set'].includes(batch)) {
      return NextResponse.json({ message: 'Choose a valid student batch.' }, { status: 400 });
    }
    const studentsForBatch = batch
      ? await db.collection('students').find(
        batch === 'not_set' ? { $or: [{ batch: { $exists: false } }, { batch: '' }] } : { batch },
        { projection: { _id: 0, rollNo: 1 } },
      ).toArray()
      : [];
    if (batch) {
      const batchRollNos = studentsForBatch.map((student) => new RegExp(`^${String(student.rollNo).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`, 'i'));
      if (query.rollNo) additionalFilters.push({ rollNo: query.rollNo }, { rollNo: { $in: batchRollNos } });
      else query.rollNo = { $in: batchRollNos };
    }
    const members = await db.collection('members').find(team ? { team } : {})
      .project({ _id: 0, memberId: 1, name: 1, team: 1 }).toArray();
    const memberById = new Map(members.map((member) => [member.memberId, member]));
    if (team) {
      const memberIds = members.map((member) => member.memberId);
      if (query.memberId) additionalFilters.push({ memberId: query.memberId }, { memberId: { $in: memberIds } });
      else query.memberId = { $in: memberIds };
    }
    const snapshotAt = cursor?.snapshotAt ?? new Date().toISOString();
    additionalFilters.push({ at: { $lte: new Date(snapshotAt) } });
    let cursorCondition: Record<string, unknown> | null = null;
    if (cursor) {
      cursorCondition = {
        $or: [
          { at: { $lt: new Date(cursor.at) } },
          { at: new Date(cursor.at), eventId: { $lt: cursor.eventId } },
        ],
      };
      additionalFilters.push(cursorCondition);
    }
    if (additionalFilters.length) query.$and = [...(Array.isArray(query.$and) ? query.$and as Record<string, unknown>[] : []), ...additionalFilters];

    const collection = db.collection('default_events');
    const totalQuery = { ...query };
    if (cursorCondition && Array.isArray(totalQuery.$and)) {
      const countConditions = (totalQuery.$and as Record<string, unknown>[]).filter((condition) => condition !== cursorCondition);
      if (countConditions.length) totalQuery.$and = countConditions;
      else delete totalQuery.$and;
    }
    const total = await collection.countDocuments(totalQuery);
    const fetched = await collection.find(query).sort({ at: -1, eventId: -1 })
      .skip(staged ? 0 : skip).limit(limit + (staged ? 1 : 0)).toArray();
    const hasMore = staged ? fetched.length > limit : skip + fetched.length < total;
    const events = staged ? fetched.slice(0, limit) : fetched;
    const rollNos = Array.from(new Set(events.map((event) => event.rollNo)));
    const defaultIds = Array.from(new Set(events.map((event) => event.defaultId).filter(Boolean)));
    const importedDefaults = defaultIds.length
      ? await db.collection('defaults').find({ id: { $in: defaultIds }, source: 'excel_import' })
        .project({ _id: 0, id: 1 }).toArray()
      : [];
    const importedDefaultIds = new Set(importedDefaults.map((record) => record.id));
    const students = await db.collection('students').find({ rollNo: { $in: rollNos } })
      .project({ _id: 0, rollNo: 1, name: 1, batch: 1 }).toArray();
    const studentByRollNo = new Map(students.map((student) => [student.rollNo.toUpperCase(), student]));
    const enrichedEvents = events.map((event) => {
      const changes = { ...(event.changes ?? {}) };
      const loggedByChange = changes.loggedByMemberId;
      if (loggedByChange) {
        const label = (id: unknown) => {
          const member = memberById.get(String(id));
          return member ? `${member.name} (${member.team})` : 'Imported';
        };
        changes.loggedByMemberId = { from: label(loggedByChange.from), to: label(loggedByChange.to) };
      }
      const eventCategory = event.importBatchId || importedDefaultIds.has(event.defaultId) ? 'imports' : String(event.type).startsWith('dc_') ? 'dc'
        : String(event.type).startsWith('student_') ? 'members' : 'important';
      return {
        ...event,
        changes,
        memberName: memberById.get(event.memberId)?.name ?? 'Imported',
        team: memberById.get(event.memberId)?.team ?? 'Imported',
        studentName: studentByRollNo.get(String(event.rollNo).toUpperCase())?.name ?? event.rollNo,
        studentBatch: studentByRollNo.get(String(event.rollNo).toUpperCase())?.batch,
        category: eventCategory,
        actor: event.type === 'dc_auto_added' || event.type === 'deferral_due' ? 'system' : 'member',
        actorLabel: event.type === 'dc_auto_added' || event.type === 'deferral_due' ? 'System' : memberById.get(event.memberId)?.name ?? 'Imported',
      };
    });
    const lastEvent = events[events.length - 1];
    const nextCursor = staged && hasMore && lastEvent
      ? Buffer.from(JSON.stringify({ snapshotAt, at: new Date(lastEvent.at).toISOString(), eventId: lastEvent.eventId })).toString('base64url')
      : null;
    return NextResponse.json({
      items: enrichedEvents,
      events: enrichedEvents,
      hasMore,
      nextSkip: skip + events.length,
      nextCursor,
      total,
    });
  } catch (error) {
    console.error('Unable to load activity feed from MongoDB.', error);
    return NextResponse.json({ message: getApiErrorMessage(error, 'Unable to load activity.') }, { status: 500 });
  }
}
