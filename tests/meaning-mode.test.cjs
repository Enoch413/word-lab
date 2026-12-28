const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const path=require('node:path');
const helperSource=fs.readFileSync(path.join(__dirname,'regressions.test.cjs'),'utf8').split("test('O01")[0];
const {app,generationApp,snapshot}=new Function('require','__dirname',helperSource+';return {app,generationApp,snapshot};')(require,__dirname);

test('POS groups keep alternatives, merge repeated tags, and distinguish notes from POS markers',()=>{
  const {run}=app();
  assert.deepEqual(JSON.parse(run(`JSON.stringify(splitMeaningByPartOfSpeech('[형] 늦은; 지각한; [부] 늦게'))`)),[
    {part:'형',meaning:'늦은; 지각한'},{part:'부',meaning:'늦게'},
  ]);
  assert.deepEqual(JSON.parse(run(`JSON.stringify(splitMeaningByPartOfSpeech('[명] 일[업무]; [동] 일하다 / [명] 작품'))`)),[
    {part:'명',meaning:'일[업무]; 작품'},{part:'동',meaning:'일하다'},
  ]);
  assert.deepEqual(JSON.parse(run(`JSON.stringify(splitMeaningByPartOfSpeech('[전/부] 아래에; [접] ~한 후에'))`)),[
    {part:'전',meaning:'아래에'},{part:'부',meaning:'아래에'},{part:'접',meaning:'~한 후에'},
  ]);
  assert.equal(run(`splitMeaningByPartOfSpeech('발달[발전]하다').length`),0);
});

test('Korean A/B definitions survive example filtering, while separate English examples are excluded',()=>{
  const {run}=app();
  assert.equal(run(`parseVocabulary('accuse A of B\\t[동] A를 B의 혐의로 고발하다; A를 B에 대해 비난하다').entries[0].meaning`),'[동] A를 B의 혐의로 고발하다; A를 B에 대해 비난하다');
  assert.equal(run(`parseVocabulary('late\\t[형] 늦은\\tI am late.').entries[0].meaning`),'[형] 늦은');
});

test('all-POS quiz prints one labeled blank per POS without revealing any meanings',()=>{
  const {run}=app();
  run(`globalThis.items=[{word:'late',meaning:'[형] 늦은; [부] 늦게'}]`);
  const quiz=run(`renderSheetColumn(items,0,'word-to-meaning',{meaningMode:'all-pos'})`);
  assert.equal((quiz.match(/class="sheet-pos-blank"/g)||[]).length,2);
  assert.match(quiz,/\[형\]/);assert.match(quiz,/\[부\]/);
  assert.doesNotMatch(quiz,/늦은|늦게/);
  const key=run(`renderSheetColumn(items,0,'word-to-meaning',{meaningMode:'all-pos',answerKey:true})`);
  assert.match(key,/\[형\] 늦은; \[부\] 늦게/);
  assert.doesNotMatch(key,/sheet-pos-blank/);
});

test('legacy quiz, untagged meanings and reverse-direction questions retain their original markup',()=>{
  const {run}=app();
  run(`globalThis.items=[{word:'late',meaning:'[형] 늦은; [부] 늦게'}]`);
  const legacy=run(`renderSheetColumn(items,0,'word-to-meaning')`);
  assert.equal(legacy,run(`renderSheetColumn(items,0,'word-to-meaning',{meaningMode:'single'})`));
  assert.match(legacy,/sheet-answer-line/);assert.doesNotMatch(legacy,/\[형\]|\[부\]/);
  assert.equal(run(`renderSheetColumn([{word:'book',meaning:'책'}],0,'word-to-meaning')`),run(`renderSheetColumn([{word:'book',meaning:'책'}],0,'word-to-meaning',{meaningMode:'all-pos'})`));
  assert.equal(run(`renderSheetColumn(items,0,'meaning-to-word')`),run(`renderSheetColumn(items,0,'meaning-to-word',{meaningMode:'all-pos'})`));
});

test('POS labels and definitions are escaped and never interpreted as markup',()=>{
  const {run}=app();
  const key=run(`renderSheetColumn([{word:'<word>',meaning:'[명] <script>alert(1)</script>; [동] <img src=x>'}],0,'word-to-meaning',{meaningMode:'all-pos',answerKey:true})`);
  assert.doesNotMatch(key,/<script>|<img|<word>/);
  assert.match(key,/&lt;script&gt;/);
});

test('selected mode persists and round-trips through v1 backup, while older backups default to legacy',()=>{
  const {run,context}=app();
  run(`captureActivePresetClassesFromDom=()=>{};elements.questionCountInput.value='50';elements.sessionCountInput.value='3';`);
  context.savedSnapshot=snapshot();
  run(`applySettings({meaningMode:'all-pos'});`);
  assert.equal(run('getSettings().meaningMode'),'all-pos');
  assert.equal(run('buildSnapshotPayload().settings.meaningMode'),'all-pos');
  run(`globalThis.stored='';setStoredStateRaw=text=>{stored=text;return true};persistState();applySettings(DEFAULT_SETTINGS);getStoredStateRaw=()=>stored;setCheckedValue=()=>{};restoreState();`);
  assert.equal(run('getSettings().meaningMode'),'all-pos');
  run(`applySettings(normalizeSnapshotImport(savedSnapshot).settings)`);
  assert.equal(run('getSettings().meaningMode'),'single');
  run(`savedSnapshot.settings.meaningMode='all-pos';applySettings(normalizeSnapshotImport(savedSnapshot).settings)`);
  assert.equal(run('getSettings().meaningMode'),'all-pos');
  run(`savedSnapshot.settings.meaningMode='unexpected'`);
  assert.throws(()=>run('normalizeSnapshotImport(savedSnapshot)'),/설정|형식/);
});

test('generation snapshots the selected meaning mode for both PDF variants and recovery JSON',async()=>{
  const {run}=generationApp();
  run(`
    getSettings=()=>({questionCount:5,sessionCount:1,meaningMode:'all-pos'});
    globalThis.modes=[];
    buildSheetPages=options=>{modes.push(options.meaningMode);return []};
    buildAnswerSheetPages=options=>{modes.push(options.meaningMode);return []};
    renderPagesToPdfBuffer=async()=>{elements.meaningModeInput.value='single';return new ArrayBuffer(2)};
  `);
  await run('handleGenerate()');
  assert.deepEqual(Array.from(run('modes')),['all-pos','all-pos']);
  assert.equal(run('calls.snapshots[0].settings.meaningMode'),'all-pos');
});

test('new control persists on change and refreshes validation, using the existing control lifecycle',()=>{
  const {run,ids}=app();
  run(`bindGlobalEvents();globalThis.saves=0;globalThis.updates=0;persistState=()=>saves++;updateSummary=()=>updates++;`);
  const select=ids.get('meaning-mode');
  assert.ok(select?.handlers.get('change'));
  select.handlers.get('change')();
  assert.equal(run('saves'),1);assert.equal(run('updates'),1);
});

test('a tagged POS without a definition blocks all-POS generation before folder access',async()=>{
  const {run}=generationApp();
  run(`getSettings=()=>({questionCount:5,sessionCount:1,meaningMode:'all-pos'});collectClassModels=()=>[{className:'Original',quizMode:'word-to-meaning',parsed:parseVocabulary('late\\t[형] 늦은 [부]')}];state.presets['mon-wed'].classes[0].rawText='late\\t[형] 늦은 [부]';globalThis.permissionCalls=0;ensureWritableSaveRootHandle=async()=>{permissionCalls++;return true};`);
  await run('handleGenerate()');
  assert.equal(run('permissionCalls'),0);
  assert.equal(run('calls.targets'),0);
  assert.throws(()=>run(`renderSheetColumn([{word:'late',meaning:'[형] 늦은 [부]'}],0,'word-to-meaning',{meaningMode:'all-pos'})`),/부.*뜻|뜻.*부/);
});

test('mixed direction splits 50 and 57 questions across columns and pages by overall number', () => {
  const { run } = app();
  const prompts = html => Array.from(html.matchAll(/class="sheet-prompt">([^<]*)/g), match => match[1]);
  for (const count of [50, 57]) {
    const rendered = run(`
      (() => {
        const items=Array.from({length:${count}},(_,i)=>({word:'word'+(i+1),meaning:'뜻'+(i+1)}));
        const chunks=chunkItems(items,50);
        let offset=0;
        return chunks.flatMap(items=>splitIntoColumns(items,4).map(column=>{
          const options={totalItemCount:${count}};
          const quiz=renderSheetColumn(column,offset,'mixed',options);
          const key=renderSheetColumn(column,offset,'mixed',{...options,answerKey:true});
          offset+=column.length;
          return [quiz,key];
        }));
      })()
    `);
    const quiz = prompts(rendered.map(pair => pair[0]).join(''));
    const key = prompts(rendered.map(pair => pair[1]).join(''));
    const forward = Math.ceil(count / 2);
    assert.equal(quiz.length,count);
    assert.deepEqual(quiz,key);
    assert.ok(quiz.slice(0,forward).every((prompt,index) => prompt === 'word' + (index + 1)));
    assert.ok(quiz.slice(forward).every((prompt,index) => prompt === '뜻' + (forward + index + 1)));
  }
});

test('mixed direction displays POS blanks only for forward questions and survives v1 restore', () => {
  const { run, context } = app();
  context.savedSnapshot = snapshot();
  run(`
    savedSnapshot.presets['mon-wed'].classes[0].quizMode='mixed';
    globalThis.items=Array.from({length:5},(_,i)=>({word:'word'+i,meaning:'[형] 늦은; [부] 늦게'}));
  `);
  assert.equal(run("normalizeSnapshotImport(savedSnapshot).presets['mon-wed'].classes[0].quizMode"),'mixed');
  const quiz = run("renderSheetColumn(items,0,'mixed',{meaningMode:'all-pos'})");
  assert.equal((quiz.match(/class="sheet-pos-blank"/g)||[]).length,6);
  assert.equal((quiz.match(/class="sheet-answer-line"/g)||[]).length,2);
  const key = run("renderSheetColumn(items,0,'mixed',{meaningMode:'all-pos',answerKey:true})");
  assert.deepEqual(Array.from(key.matchAll(/class="sheet-answer-text">([^<]*)/g), match => match[1]),
    ['[형] 늦은; [부] 늦게','[형] 늦은; [부] 늦게','[형] 늦은; [부] 늦게','word3','word4']);
});
