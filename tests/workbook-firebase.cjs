// Uses synthetic users in the existing CODE LAB loopback demo emulators.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { randomUUID } = require('node:crypto');

const firestoreHost = process.env.FIRESTORE_EMULATOR_HOST || '';
const authHost = process.env.FIREBASE_AUTH_EMULATOR_HOST || '';
assert.match(firestoreHost, /^127\.0\.0\.1:\d{4,5}$/);
assert.match(authHost, /^127\.0\.0\.1:\d{4,5}$/);
const sdk = path.resolve(process.env.CODELAB_FIREBASE_TEST_SDK || path.join(__dirname, '../../CODE LAB/.local/firebase-sdk'));
const firebase = (module) => require(require.resolve(`firebase/${module}`, { paths: [sdk] }));
const { initializeApp, deleteApp } = firebase('app');
const { getAuth, connectAuthEmulator, createUserWithEmailAndPassword } = firebase('auth');
const firestore = firebase('firestore');
firestore.setLogLevel('silent');
const projectId = process.env.WORDLAB_TEST_PROJECT || 'demo-codelab-reaudit';
assert.ok(['demo-codelab-reaudit', 'demo-wordlab-ranges'].includes(projectId));
const base = `http://${firestoreHost}/v1/projects/${projectId}/databases/(default)/documents`;
const source = ['vocabulary.js', 'app.js', 'workbook.js'].map((file) => fs.readFileSync(path.join(__dirname, '../app', file), 'utf8')).join('\n');
const workbook = new Function('document', 'window', `${source}\nreturn {createWorkbookStore,buildWorkbookVersion};`)({ addEventListener() {} }, {});
const encode = (value) => Array.isArray(value)
  ? { arrayValue: { values: value.map(encode) } }
  : typeof value === 'boolean' ? { booleanValue: value } : { stringValue: value };
const apps = [];
const dbs = [];
async function account(profile) {
  const id = randomUUID();
  const app = initializeApp({ projectId, apiKey: 'emulator-only' }, id);
  apps.push(app);
  const auth = getAuth(app);
  connectAuthEmulator(auth, `http://${authHost}`, { disableWarnings: true });
  const { user } = await createUserWithEmailAndPassword(auth, `${id}@example.invalid`, randomUUID());
  const db = firestore.getFirestore(app);
  dbs.push(db);
  firestore.connectFirestoreEmulator(db, '127.0.0.1', Number(firestoreHost.split(':')[1]));
  const userRef = firestore.doc(db, 'users', user.uid);
  if (profile) {
    const seeded = await fetch(`${base}/users/${user.uid}`, {
      method: 'PATCH',
      headers: { Authorization: 'Bearer owner', 'Content-Type': 'application/json' },
      body: JSON.stringify({ fields: Object.fromEntries(Object.entries(profile).map(([key, value]) => [key, encode(value)])) }),
    });
    assert.equal(seeded.status, 200, await seeded.text());
  }
  return { db, user, userRef, store: profile ? workbook.createWorkbookStore({ ...firestore, db }, user, profile) : null };
}
const denied = (error) => error.code === 'permission-denied';
const date = '2030-12-16';

async function run() {
  const classId = 'class-m1-a';
  const teacher = await account({ role: 'admin', adminScope: 'assigned', classIds: [classId] });
  const assistant = await account({ role: 'student', wordLabAccess: 'all', classIds: [] });
  const teacherOther = await account({ role: 'admin', adminScope: 'assigned', classIds: ['class-m1-b'] });
  const learner = await account({ role: 'student', name: 'Synthetic Learner', classIds: [classId] });
  const learner2 = await account({ role: 'student', name: 'Synthetic Learner 2', classIds: [classId] });
  const signup = await account(null);
  await assert.rejects(firestore.setDoc(signup.userRef, { role: 'student', classIds: [], wordLabAccess: 'all' }), denied);
  const { students } = await teacher.store.roster();
  const student = students.find((row) => row.id === learner.user.uid);
  const student2 = students.find((row) => row.id === learner2.user.uid);
  assert.ok(student && student2);
  const exam = { title: 'Vocabulary quiz', classId, className: '중1A', date, students: [student],
    quizMode: 'mixed', meaningMode: 'single', questionCount: 5, passPercent: 90 };
  const firstVersion = workbook.buildWorkbookVersion('Lv.01 DAY 1', '', exam);
  await assert.rejects(teacher.store.saveExam({ ...exam, passPercent: 80 }, firstVersion), denied);
  const id = await teacher.store.saveExam(exam, firstVersion);
  const loaded = (await assistant.store.day(date, '', [])).exams.find((entry) => entry.id === id);
  assert.equal(loaded.revision, 1);
  assert.deepEqual((await assistant.store.getVersion(loaded)).first, Array.from(firstVersion.first));
  await assert.rejects(assistant.store.saveExam(loaded, firstVersion), denied);
  await assert.rejects(teacherOther.store.getVersion(loaded), denied);
  assert.equal((await teacherOther.store.day(date, 'class-m1-b', [])).exams.length, 0);
  await assert.rejects(firestore.getDocFromServer(firestore.doc(learner.db, 'wordLabExams', id)), denied);
  await assert.rejects(assistant.store.saveGrade(loaded, student, { score: 5, status: 'pass', manual: false }, 'second', null), /1차 결과/);
  await teacher.store.saveGrade(loaded, student, { score: 3, status: 'retest', manual: false }, 'first', null);
  await assert.rejects(assistant.store.saveGrade(loaded, student, { score: 4, status: 'pass', manual: false }, 'second', null), denied);
  await assistant.store.saveGrade(loaded, student, { score: 5, status: 'pass', manual: false }, 'second', null);
  const [score] = await assistant.store.history(student.id, []);
  assert.equal(score.first.score, 3);
  assert.equal(score.second.score, 5);
  await teacher.store.saveGrade(loaded, student, { score: 3, status: 'pass', manual: true }, 'first', score.first);
  const overridden = (await assistant.store.history(student.id, []))[0];
  assert.equal(overridden.first.status, 'pass');
  assert.equal(overridden.first.manual, true);
  assert.equal(overridden.second, null);
  await teacher.store.saveGrade(loaded, student, { score: 3, status: 'retest', manual: true }, 'first', overridden.first);
  await teacher.store.saveGrade(loaded, student, { score: 5, status: 'pass', manual: false }, 'second', null);
  const corrected = workbook.buildWorkbookVersion('Lv.01 DAY 2', '', exam);
  await teacher.store.saveExam(loaded, corrected);
  await assert.rejects(assistant.store.saveGrade(loaded, student, { score: 5, status: 'pass', manual: false }, 'first', score.first), /시험 범위가 바뀌었습니다/);
  const updated = (await teacher.store.day(date, classId, [])).exams.find((entry) => entry.id === id);
  assert.equal(updated.revision, 2);
  assert.deepEqual((await teacher.store.getVersion(updated, 1)).first, Array.from(firstVersion.first));
  assert.equal((await teacher.store.getVersion(updated)).scope, 'Lv.01 DAY 2');
  await assistant.store.saveGrade(updated, student, { score: 5, status: 'pass', manual: false }, 'first', null);
  const history = await teacher.store.history(student.id, [{ id: classId }]);
  assert.deepEqual(history.sort((a, b) => a.revision - b.revision).map((row) => [row.revision, row.first.score, row.second?.score]), [
    [1, 3, 5], [2, 5, undefined],
  ]);
  const newRange = workbook.buildWorkbookVersion('Lv.01 DAY 3', '', exam);
  await teacher.store.reviseStudents(updated, [{ studentIds: [student.id], version: newRange }]);
  const split = (await teacher.store.day(date, classId, [])).exams.find((entry) => entry.id === id);
  assert.equal(split.revision, 3);
  assert.equal(split.studentVersions[student.id], '3');
  assert.equal(split.baseVersionId, '2');
  assert.equal((await teacher.store.getVersion(split, 2)).scope, 'Lv.01 DAY 2');
  assert.equal((await teacher.store.getVersion(split, 3)).scope, 'Lv.01 DAY 3');
  await teacher.store.saveGrade(split, student, { score: 5, status: 'pass', manual: true }, 'first', null);
  await assert.rejects(assistant.store.deleteExam(split), denied);
  await assert.rejects(teacherOther.store.deleteExam(split), denied);
  await teacher.store.deleteExam(split);
  assert.equal((await teacher.store.day(date, classId, [])).exams.length, 0);
  assert.equal((await teacher.store.history(student.id, [{ id: classId }])).length, 0);
  const multiExam = { ...exam, students: [student, student2] };
  const multiId = await teacher.store.saveExam(multiExam, firstVersion);
  const multiLoaded = (await teacher.store.day(date, classId, [])).exams.find((entry) => entry.id === multiId);
  await teacher.store.saveGrade(multiLoaded, student, { score: 5, status: 'pass', manual: false }, 'first', null);
  await teacher.store.saveGrade(multiLoaded, student2, { score: 5, status: 'pass', manual: false }, 'first', null);
  await assert.rejects(assistant.store.removeStudentsFromExam(multiLoaded, [student.id]), denied);
  await assert.rejects(teacherOther.store.removeStudentsFromExam(multiLoaded, [student.id]), denied);
  await teacher.store.removeStudentsFromExam(multiLoaded, [student.id]);
  const afterOneRemoved = (await teacher.store.day(date, classId, [])).exams.find((entry) => entry.id === multiId);
  assert.deepEqual(afterOneRemoved.studentIds, [student2.id]);
  assert.equal((await teacher.store.history(student.id, [{ id: classId }])).length, 0);
  assert.equal((await teacher.store.history(student2.id, [{ id: classId }])).length, 1);
  await teacher.store.removeStudentsFromExam(afterOneRemoved, [student2.id]);
  assert.equal((await teacher.store.day(date, classId, [])).exams.length, 0);
  assert.equal((await teacher.store.history(student2.id, [{ id: classId }])).length, 0);
  console.log('Workbook emulator passed teacher and assistant permissions, grading, retests, scope corrections, individual/full deletion and permanent history');
}

const timer = setTimeout(() => process.exit(2), 60000);
run().catch((error) => { console.error(error); process.exitCode = 1; }).finally(async () => {
  await Promise.race([
    Promise.allSettled(dbs.map((db) => firestore.terminate(db))).then(() => Promise.allSettled(apps.map((app) => deleteApp(app)))),
    new Promise((resolve) => setTimeout(resolve, 3000)),
  ]);
  clearTimeout(timer);
  process.exit(process.exitCode || 0);
});
