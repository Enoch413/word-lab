const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { createHash } = require('node:crypto');

const helper = fs.readFileSync(path.join(__dirname, 'regressions.test.cjs'), 'utf8').split("test('O01")[0];
const { app, generationApp, snapshot } = new Function('require', '__dirname', helper + ';return {app,generationApp,snapshot};')(require, __dirname);
const catalog = fs.readFileSync(path.join(__dirname, '../app/vocabulary.js'), 'utf8');
const withCatalog = (instance = app()) => {
  vm.runInContext(catalog, instance.context);
  return instance;
};

test('all 330 DAYs match the ordered supplied texts, including the 46-word Lv.06 DAY 30', () => {
  const { run } = withCatalog();
  const expectedHashes = [
    'c20d89eb047aab8bcf3b789885dea52d6a559fe1ec755f3da0ff4edaa0f1a053',
    '34238641390f92f9b81e32f3044136765b792f974f986e1fa67a902fd19f7a0c',
    '051c9a96ceb648e133a591ee025c4063c99ab9781ff86248f492f324d4c85233',
    '3135572b41b8e28c19fe9ca445b4e9d3e25b8b0bf631e39e4d9b34c11be5505d',
    'b472c185e561eea2e4384208845b6ac1bef3d2d6bb25672da380c682c4efca75',
    '8e20670e3816d1ac1eacf98dd4ab8d044b3ba83d0b7d7f868a0043f92c58e3fc',
  ];
  [20, 25, 30, 35, 40, 57].forEach((size, index) => {
    const level = index + 1;
    const wordIds = new Set();
    const text = [];
    for (let day = 1; day <= (level === 6 ? 30 : 60); day++) {
      const entries = run(`parseClassVocabulary('',{level:${level},day:${day},limit:false}).entries`);
      assert.equal(entries.length, level === 6 && day === 30 ? 46 : size);
      assert.equal(new Set(entries.map(entry => entry.word.toLowerCase())).size, entries.length);
      for (const { id, word, meaning } of entries) {
        assert.ok(word && meaning && !wordIds.has(id));
        wordIds.add(id);
        text.push(word + '\t' + meaning);
      }
    }
    assert.equal(text.length, run(`window.WORD_LAB_VOCABULARY[${index}].length`));
    assert.equal(createHash('sha256').update(text.join('\n')).digest('hex'), expectedHashes[index]);
  });
});

test('v1 backup and autosave preserve DAY selection and manual draft, and reject an invalid DAY', () => {
  const { context, run } = app();
  context.original = snapshot();
  run(`
    original.presets['mon-wed'].classes[0].vocabulary={level:6,day:30,limit:true};
    original.presets['mon-wed'].classes[0].vocabularyLevel=3;
    original.presets['mon-wed'].classes[0].additionalVocabulary=[{level:3,day:8,limit:false},{level:6,day:29,limit:true}];
    state.presets=normalizeSnapshotImport(original).presets;
    captureActivePresetClassesFromDom=()=>{};
    getSettings=()=>original.settings;
    setCheckedValue=()=>{};
    globalThis.saved='';
    setStoredStateRaw=text=>{saved=text;return true};
    getStoredStateRaw=()=>saved;
    persistState();restoreState();
    globalThis.backup=buildSnapshotPayload();
  `);
  const restored = run("normalizeSnapshotImport(backup).presets['mon-wed'].classes[0]");
  assert.deepEqual({ ...restored.vocabulary }, { level: 6, day: 30, limit: true });
  assert.equal(restored.vocabularyLevel, 3);
  assert.deepEqual(Array.from(restored.additionalVocabulary, range => ({ ...range })), [
    { level: 3, day: 8, limit: false }, { level: 6, day: 29, limit: true },
  ]);
  assert.equal(restored.rawText, 'apple\t사과');
  run("backup.presets['mon-wed'].classes[0].vocabulary.day=31");
  assert.throws(() => run('normalizeSnapshotImport(backup)'), /형식/);
  run("backup.presets['mon-wed'].classes[0].vocabulary.day=30;backup.presets['mon-wed'].classes[0].additionalVocabulary[0].day=61");
  assert.throws(() => run('normalizeSnapshotImport(backup)'), /형식/);
});

test('an active level requires an explicit DAY and never prints the manual draft in its place', async () => {
  const { run } = withCatalog(generationApp());
  run(`state.presets['mon-wed'].classes[0].vocabularyLevel=1;`);
  await run('handleGenerate()');
  assert.equal(run('calls.targets'), 0);
  assert.match(run('calls.toasts[0]'), /출제 DAY를 하나 이상 선택/);
  run(`
    delete state.presets['mon-wed'].classes[0].vocabularyLevel;
    state.presets['mon-wed'].classes[0].additionalVocabulary=[{level:6,day:30,limit:false}];
    globalThis.words=[];
    buildSheetPages=({items})=>{words.push(...items.map(item=>item.word));return []};
  `);
  await run('handleGenerate()');
  assert.deepEqual(Array.from(run('words')), ['apple']);
});

test('one class combines selected days and randomly samples one shared quiz/key set', async () => {
  const { run } = withCatalog(generationApp());
  run(`
    getSettings=()=>({questionCount:50,sessionCount:1,meaningMode:'single'});
    const item=state.presets['mon-wed'].classes[0];
    item.vocabulary={level:1,day:3,limit:false};
    item.additionalVocabulary=[{level:3,day:8,limit:false},{level:1,day:5,limit:true}];
    globalThis.sheets=[];
    buildSheetPages=options=>{sheets.push(options);return []};
    buildAnswerSheetPages=options=>{sheets.push(options);return []};
  `);
  await run('handleGenerate()');
  const sheets = run('sheets');
  assert.deepEqual(Array.from(sheets, sheet => sheet.items.length), [50, 50]);
  assert.equal(sheets[0].className, 'Original');
  assert.equal(sheets[0].vocabularyLabel, 'Lv.01 DAY 03, Lv.03 DAY 08, Lv.01 DAY 05');
  assert.equal(sheets[1].vocabularyLabel, sheets[0].vocabularyLabel);
  assert.deepEqual(sheets[0].items, sheets[1].items);
  const sourceIds = ['parseClassVocabulary("",{level:1,day:3,limit:false}).entries',
    'parseClassVocabulary("",{level:3,day:8,limit:false}).entries',
    'parseClassVocabulary("",{level:1,day:5,limit:true}).entries'].flatMap(code => Array.from(run(code), entry => entry.id));
  assert.equal(new Set(sheets[0].items.map(item => item.id)).size, 50);
  assert.ok(sheets[0].items.every(item => sourceIds.includes(item.id)));
  const paths = Array.from(run('calls.zipEntries'), entry => entry.path).filter(name => name.endsWith('.pdf'));
  assert.deepEqual(paths, ['Teacher_2030-01-02/Original/Original_1차.pdf','Teacher_2030-01-02/Original/Original_1차_답지.pdf']);
  assert.equal(run("calls.snapshots[0].presets['mon-wed'].classes[0].additionalVocabulary.length"), 2);
});

test('pasted textbook words and one catalog DAY can share a 50-question exam and backup', async () => {
  const { run } = withCatalog(generationApp());
  run(`
    getSettings=()=>({questionCount:50,sessionCount:1,meaningMode:'single'});
    const item=state.presets['mon-wed'].classes[0];
    item.vocabulary={level:1,day:3,limit:false};
    const [overlap]=parseClassVocabulary('',item.vocabulary).entries;
    item.rawText=[overlap.word.toUpperCase()+'\\t교과서 뜻',
      ...Array.from({length:40},(_,index)=>'textbook-'+index+'\\t교과서 단어')].join('\\n');
    item.includePasted=true;
    globalThis.pool=buildClassModels(item,0)[0].parsed;
    globalThis.sheets=[];
    buildSheetPages=options=>{sheets.push(options);return []};
    buildAnswerSheetPages=options=>{sheets.push(options);return []};
  `);
  assert.equal(run('pool.entries.length'), 60);
  assert.equal(run('pool.mergedCount'), 1);
  assert.equal(run("pool.entries[0].meaning"), run("overlap.meaning+' / 교과서 뜻'"));
  await run('handleGenerate()');
  const [quiz, key] = run('sheets');
  assert.equal(quiz.items.length, 50);
  assert.equal(quiz.items, key.items);
  assert.ok(quiz.items.some(item => item.id.startsWith('voca-')));
  assert.ok(quiz.items.some(item => item.word.startsWith('textbook-')));
  assert.equal(run("normalizeSnapshotImport(calls.snapshots[0]).presets['mon-wed'].classes[0].includePasted"), true);
  run('delete item.includePasted;');
  assert.equal(run('buildClassModels(item,0)[0].parsed.entries.length'), 20);
});

test('duplicate DAYs block writes, but the same DAY may be used by two distinct classes', async () => {
  const { run } = withCatalog(generationApp());
  run(`
    const classes=state.presets['mon-wed'].classes;
    classes[0].vocabulary={level:1,day:3,limit:true};
    classes[0].additionalVocabulary=[{level:1,day:3,limit:false}];
  `);
  await run('handleGenerate()');
  assert.equal(run('calls.targets'), 0);
  assert.match(run('calls.toasts[0]'), /이미 선택/);
  run(`
    const [sameDay]=classes[0].additionalVocabulary.splice(0);
    classes.push({className:'Other',rawText:'',quizMode:'word-to-meaning',vocabulary:sameDay});
  `);
  await run('handleGenerate()');
  assert.equal(run('calls.targets'), 1);
  assert.equal(run('calls.zipEntries.filter(entry=>entry.path.endsWith(".pdf")).length'), 4);
});

test('mixed classes generate from their own source and share quiz/key items, with an optional count limit', async () => {
  const { run } = withCatalog(generationApp());
  run(`
    const classes=state.presets['mon-wed'].classes;
    classes[0].vocabulary={level:6,day:29,limit:false};
    classes.push({className:'Lv1',rawText:'ignored\\t무시',quizMode:'meaning-to-word',vocabulary:{level:1,day:2,limit:true}});
    classes.push({className:'Manual',rawText:'book\\t책',quizMode:'word-to-meaning'});
    globalThis.sheets=[];
    buildSheetPages=options=>{sheets.push(options);return []};
    buildAnswerSheetPages=options=>{sheets.push(options);return []};
  `);
  await run('handleGenerate()');
  const sheets = run('sheets');
  assert.deepEqual(Array.from(sheets, sheet => sheet.items.length), [57, 57, 5, 5, 1, 1]);
  assert.deepEqual(Array.from(sheets, sheet => sheet.vocabularyLabel), ['Lv.06 DAY 29', 'Lv.06 DAY 29', 'Lv.01 DAY 02', 'Lv.01 DAY 02', '', '']);
  for (let index = 0; index < sheets.length; index += 2) assert.equal(sheets[index].items, sheets[index + 1].items);
  assert.ok(sheets[2].items.every(item => run("parseClassVocabulary('',{level:1,day:2,limit:true}).entries").some(entry => entry.id === item.id)));
  assert.equal(sheets[4].items[0].word, 'book');
  assert.equal(run("calls.snapshots[0].presets['mon-wed'].classes[0].vocabulary.day"), 29);
});

test('a missing catalog blocks output without silently falling back to the pasted draft', async () => {
  const { run } = generationApp();
  run(`
    state.presets['mon-wed'].classes[0].vocabulary={level:6,day:30,limit:false};
    globalThis.permissionCalls=0;
    ensureWritableSaveRootHandle=async()=>{permissionCalls++;return true};
  `);
  await run('handleGenerate()');
  assert.equal(run('permissionCalls'), 0);
  assert.equal(run('calls.targets'), 0);
  assert.match(run('calls.toasts[0]'), /단어장/);
});
