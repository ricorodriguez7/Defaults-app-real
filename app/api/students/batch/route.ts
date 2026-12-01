import { randomUUID } from 'node:crypto';
import { NextResponse } from 'next/server';
import { getAuthorizedEmail } from '@/lib/authorization';
import { getApiErrorMessage } from '@/lib/database-errors';
import { findActorMember } from '@/lib/members';
import { withMongoTransaction } from '@/lib/mongodb';

export const runtime = 'nodejs';
export const dynamic = 'force-dynamic';
export const maxDuration = 30;

export async function POST(request: Request) {
  try {
    const email = await getAuthorizedEmail();
    if (!email) return NextResponse.json({ message: 'Sign in with an active member account.' }, { status: 401 });
    const payload = await request.json();
    const batchInput = String(payload?.batch ?? '').trim().toLowerCase();
    const batch = batchInput === 'junior' || batchInput === 'junior batch'
      ? 'junior'
      : batchInput === 'senior' || batchInput === 'senior batch'
        ? 'senior'
        : batchInput === 'unset' ? '' : null;
    const rollNos = Array.isArray(payload?.rollNos)
      ? Array.from(new Set(payload.rollNos.map((value: unknown) => String(value).trim().toUpperCase()).filter(Boolean)))
      : [];
    const filters = payload?.filters && typeof payload.filters === 'object' ? payload.filters : null;
    if (batch === null) return NextResponse.json({ message: 'Choose Junior batch, Senior batch, or Not set.' }, { status: 400 });
    if ((!rollNos.length && !filters) || rollNos.length > 10000) {
      return NextResponse.json({ message: 'Select between 1 and 10,000 students.' }, { status: 400 });
    }

    const updated = await withMongoTransaction(async (db, session) => {
      const actor = await findActorMember(db, email);
      if (!actor) throw new Error('Your active member record could not be found.');
      const studentQuery: Record<string, unknown> = rollNos.length
        ? { rollNoNormalized: { $in: rollNos } }
        : {};
      if (filters) {
        const sourceBatch = String(filters.batch ?? '');
        if (sourceBatch && !['junior', 'senior', 'not_set'].includes(sourceBatch)) {
          throw new Error('Choose a valid source batch.');
        }
        if (sourceBatch) studentQuery.batch = sourceBatch === 'not_set' ? { $in: [null, ''] } : sourceBatch;
        const search = String(filters.q ?? '').trim();
        if (search) {
          const escaped = search.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          studentQuery.$or = [
            { rollNo: { $regex: escaped, $options: 'i' } },
            { name: { $regex: escaped, $options: 'i' } },
          ];
        }
      }
      const students = await db.collection('students').find(
        studentQuery,
        { session, projection: { _id: 1, rollNo: 1, batch: 1 } },
      ).toArray();
      if (!students.length || students.length > 10000) throw new Error('Select between 1 and 10,000 students.');
      const now = new Date();
      const changedStudents = students.filter((student) => (student.batch ?? '') !== batch);
      const oldBatchCounts = {
        junior: changedStudents.filter((student) => student.batch === 'junior').length,
        senior: changedStudents.filter((student) => student.batch === 'senior').length,
        notSet: changedStudents.filter((student) => !student.batch).length,
      };
      if (students.length) {
        await db.collection('students').bulkWrite(students.map((student) => ({
          updateOne: {
            filter: { _id: student._id },
            update: { $set: { batch, batchUpdatedAt: now, batchUpdatedByMemberId: actor.memberId } },
          },
        })), { session });
      }
      if (changedStudents.length) {
        await db.collection('default_events').insertMany(changedStudents.map((student) => ({
          eventId: randomUUID(),
          defaultId: null,
          rollNo: student.rollNo,
          type: 'student_batch_updated',
          memberId: actor.memberId,
          enteredByEmail: email,
          at: now,
          reason: '',
          note: '',
          dcReference: '',
          changes: { batch: { from: student.batch || 'Not set', to: batch || 'Not set' } },
        })), { session });
      }
      await db.collection('audit_log').insertOne({
        action: 'Student batches updated', collection: 'students', by: email, at: now,
        category: 'members', actor: actor.memberId,
        before: { students: changedStudents.length, batches: oldBatchCounts },
        after: { requested: students.length, updated: changedStudents.length, batch: batch || 'Not set', filters },
      }, { session });
      return { updated: changedStudents.length, notFound: rollNos.length ? rollNos.length - students.length : 0 };
    });
    return NextResponse.json({ ...updated, batch });
  } catch (error) {
    console.error('Unable to update student batches.', error);
    return NextResponse.json({ message: getApiErrorMessage(error, error instanceof Error ? error.message : 'Unable to update student batches.') }, { status: 500 });
  }
}
