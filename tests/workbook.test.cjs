const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function workbook() {
  const context = vm.createContext({ document: { addEventListener() {} }, window: {}, TextEncoder });
  for (const file of ['vocabulary.js', 'app.js', 'workbook.js']) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, '../app', file), 'utf8'), context);
  }
  return (code) => vm.runInContext(code, context);
}

test('workbook range freezes both exam forms and includes pasted words in the study list', () => {
  const run = workbook();
  const version = run(`buildWorkbookVersion('Lv.01 DAY 3-4, Lv.02 DAY 6', 'unique textbook phrase\\t새 교과서 표현',
    { className:'중1A', questionCount:50, quizMode:'mixed', meaningMode:'single' })`);
  assert.equal(version.words.length, 66);
  assert.equal(version.words.at(-1).word, 'unique textbook phrase');
  for (const attempt of [version.first, version.second]) {
    assert.equal(attempt.length, 50);
    assert.equal(new Set(attempt).size, 50);
    assert.ok(attempt.every((index) => index >= 0 && index < version.words.length));
  }
  assert.notDeepEqual(version.first, version.second);
  assert.throws(() => run(`parseWorkbookDays('Lv.06 DAY 29-31')`), /범위/);
  assert.throws(() => run(`buildWorkbookVersion('Lv.01 DAY 3', '', {className:'중1A',questionCount:50})`), /50문항/);
});

test('workbook records whole number scores and handles the retest queue independently of the score form', () => {
  const run = workbook();
  const exam = '{questionCount:37,passPercent:WORKBOOK_PASS_PERCENT}';
  assert.equal(run(`workbookGrade('33','',${exam}).status`), 'retest');
  assert.equal(run(`workbookGrade('34','',${exam}).status`), 'pass');
  assert.equal(run(`workbookGrade('','retest',${exam}).score`), null);
  assert.throws(() => run(`workbookGrade('38','',${exam})`), /0~37/);
  assert.equal(run(`workbookNeedsRetest({first:workbookGrade('29','',${exam})})`), true);
  assert.equal(run(`workbookNeedsRetest({first:workbookGrade('29','',${exam}),second:workbookGrade('33','',${exam})})`), true);
  const last = run(`({first:workbookGrade('29','',${exam}),second:workbookGrade('29','',${exam}),third:workbookGrade('29','',${exam}),fourth:workbookGrade('29','',${exam}),fifth:workbookGrade('29','',${exam})})`);
  assert.equal(run(`nextWorkbookRetest(${JSON.stringify(last)})`), null);
  assert.equal(run(`workbookAttemptOpen(${JSON.stringify(last)},'fifth')`), true);
  last.first = { score: 37, status: 'pass', manual: true };
  assert.equal(run(`workbookAttemptOpen(${JSON.stringify(last)},'second')`), false);
  assert.equal(run(`workbookAttemptOpen(${JSON.stringify(last)},'fifth')`), false);
  assert.equal(run("workbookGrade('45','',{questionCount:50,passPercent:WORKBOOK_PASS_PERCENT}).status"), "pass");
  assert.equal(run("workbookGrade('44','',{questionCount:50,passPercent:WORKBOOK_PASS_PERCENT}).status"), "retest");
});

test('five CODE LAB students can share two different DAY groups at their own levels', () => {
  const run = workbook();
  run(`
    globalThis.students = Array.from({length:5}, (_, index) => ({id:String(index+1),name:'학생 '+(index+1)}));
    globalThis.classData = {
      className:'중2B', quizMode:'word-to-meaning', rawText:'textbook-special\\t교과서 단어',
      studentPlan:{
        classId:'class-m2-b', sameDay:false, sharedDays:[4],
        students:students.map((student,index)=>({id:student.id,include:true,level:[1,2,3,3,3][index],days:[11]})),
        groups:[{id:'group-a',members:['1','2'],days:[1,2,3]},{id:'group-b',members:['3','4','5'],days:[5,6,7,8,9,10]}],
      },
    };
    globalThis.settings={questionCount:50,sessionCount:2,meaningMode:'single'};
    globalThis.models=buildOutputClassModels(classData,0,students);
  `);
  assert.equal(run('isStudentPlan(classData.studentPlan)'), true);
  const signatures = run('models.map(model=>getVocabularySelectionLabel(model.vocabularySelections))');
  assert.match(signatures[0], /^Lv\.01 DAY 01, .*DAY 03$/);
  assert.match(signatures[1], /^Lv\.02 DAY 01, .*DAY 03$/);
  assert.match(signatures[2], /^Lv\.03 DAY 05, .*DAY 10$/);
  assert.equal(signatures[2], signatures[4]);
  assert.equal(run('models.every(model=>model.parsed.entries.some(entry=>entry.word==="textbook-special"))'), true);
  assert.deepEqual(Array.from(run(`groupStudentExams(classData,students,settings,'2030-12-16').map(group=>group.exam.passPercent)`)), [90,90,90]);
  assert.equal(run('models[2].studentScope===models[4].studentScope'), true);
  assert.equal(run('models[0].studentScope===models[1].studentScope'), false);
  run('classData.studentPlan.sameDay=true');
  assert.equal(run('buildOutputClassModels(classData,0,students).every(model=>model.vocabularySelections[0].day===4)'), true);
  run('classData.studentPlan.students[1].level=6;classData.studentPlan.sharedDays=[31]');
  assert.match(run('buildOutputClassModels(classData,0,students)[1].studentConfigurationError'), /학생 2/);
});

test('compact workbook scope formatting collapses consecutive days per level and round-trips through parser', () => {
  const run = workbook();
  assert.equal(run(`formatCompactVocabularyRange([{level:1,day:1},{level:1,day:2},{level:1,day:3},{level:1,day:4}])`), 'Lv.01 DAY 01~04');
  assert.equal(run(`formatCompactVocabularyRange([{level:1,day:1},{level:1,day:2},{level:1,day:3},{level:1,day:5}])`), 'Lv.01 DAY 01~03, 05');
  assert.equal(run(`formatCompactVocabularyRange([{level:1,day:1},{level:1,day:2},{level:2,day:5},{level:2,day:6}])`), 'Lv.01 DAY 01~02, Lv.02 DAY 05~06');
  assert.equal(run(`compactWorkbookScopeLabel('Lv.01 DAY 01, Lv.01 DAY 02, Lv.01 DAY 03, Lv.01 DAY 04 · 붙여넣기 단어')`), 'Lv.01 DAY 01~04 · 붙여넣기 단어');
  assert.deepEqual(
    JSON.parse(run(`JSON.stringify(parseWorkbookDays('Lv.01 DAY 01~03, 05, Lv.02 DAY 04~05').map(({level,day})=>[level,day]))`)),
    [[1,1],[1,2],[1,3],[1,5],[2,4],[2,5]]
  );
});

test('batch duplex printing pads odd-page student sheets with a blank page except for single copies and the last student', () => {
  const run = workbook();
  assert.equal(run('needsDuplexBlankPage(1, 1, 1)'), false);
  assert.equal(run('needsDuplexBlankPage(1, 1, 3)'), true);
  assert.equal(run('needsDuplexBlankPage(2, 1, 3)'), false);
  assert.equal(run('needsDuplexBlankPage(3, 2, 3)'), true);
  assert.equal(run('needsDuplexBlankPage(1, 3, 3)'), false);
});
