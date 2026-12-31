const assert=require('node:assert/strict'), fs=require('node:fs'), path=require('node:path'), http=require('node:http');
const {randomUUID}=require('node:crypto'); const {chromium}=require('../../CODE LAB/tools/browser-tests/node_modules/playwright');
const firestoreHost=process.env.FIRESTORE_EMULATOR_HOST || '';
const authHost=process.env.FIREBASE_AUTH_EMULATOR_HOST || '';
assert.match(firestoreHost,/^127\.0\.0\.1:\d{4,5}$/);
assert.match(authHost,/^127\.0\.0\.1:\d{4,5}$/);
const root=path.resolve(__dirname,'..');
const sdk=path.resolve(process.env.CODELAB_FIREBASE_TEST_SDK || path.join(root,'../CODE LAB/.local/firebase-sdk'),'node_modules/firebase');
const project=process.env.WORDLAB_TEST_PROJECT || 'demo-codelab-reaudit', password=randomUUID();
assert.ok(['demo-codelab-reaudit','demo-wordlab-ranges'].includes(project));
const encode=v=>Array.isArray(v)?{arrayValue:{values:v.map(encode)}}:{stringValue:v};
async function seed(profile) {
  const email=randomUUID()+'@example.invalid';
  const created=await fetch('http://'+authHost+'/identitytoolkit.googleapis.com/v1/accounts:signUp?key=emulator-only',{
    method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({email,password,returnSecureToken:true})
  });
  assert.equal(created.status,200); const uid=(await created.json()).localId;
  const saved=await fetch('http://'+firestoreHost+'/v1/projects/'+project+'/databases/(default)/documents/users/'+uid,{
    method:'PATCH',headers:{Authorization:'Bearer owner','Content-Type':'application/json'},
    body:JSON.stringify({fields:Object.fromEntries(Object.entries(profile).map(([k,v])=>[k,encode(v)]))})
  });
  assert.equal(saved.status,200,await saved.text());
  return {email,uid};
}
const inject=`
firebase.initializeApp({projectId:${JSON.stringify(project)},apiKey:'emulator-only',authDomain:'localhost'});
const wbAuth=firebase.auth(),wbDb=firebase.firestore();
wbAuth.useEmulator(${JSON.stringify("http://"+authHost)},{disableWarnings:true});
wbDb.useEmulator('127.0.0.1',${Number(firestoreHost.split(':')[1])});
window.__WORD_LAB_FIREBASE__={
  auth:wbAuth,db:wbDb,onAuthStateChanged:(auth,next,error)=>auth.onAuthStateChanged(next,error),
  doc:(source,...segments)=>source.doc(...(segments.length?[segments.join('/')]:[])),
  collection:(db,name)=>db.collection(name),getDoc:ref=>ref.get(),
  getDocFromServer:ref=>ref.get({source:'server'}),getDocsFromServer:ref=>ref.get({source:'server'}),
  where:(...spec)=>spec,query:(ref,...filters)=>filters.reduce((query,filter)=>query.where(...filter),ref),
  runTransaction:(db,callback)=>db.runTransaction(callback),serverTimestamp:()=>firebase.firestore.FieldValue.serverTimestamp()
};`;
const allowed=new Set(['index.html','styles.css','app.js','workbook.js','vocabulary.js','firebase-config.js','vendor/html2canvas.min.js','vendor/jspdf.umd.min.js']);
const server=http.createServer((req,res)=>{
  const rel=new URL(req.url,'http://127.0.0.1').pathname.slice(5);
  if(['firebase-app-compat.js','firebase-auth-compat.js','firebase-firestore-compat.js'].includes(rel)){
    res.setHeader('Content-Type','text/javascript');return res.end(fs.readFileSync(path.join(sdk,rel)));
  }
  if(!allowed.has(rel)){res.writeHead(404);return res.end();}
  if(rel==='firebase-config.js'){res.setHeader('Content-Type','text/javascript');return res.end(inject);}
  const raw=fs.readFileSync(path.join(root,'app',rel));
  const mime=rel.endsWith('.html')?'text/html':rel.endsWith('.css')?'text/css':'text/javascript';
  res.setHeader('Content-Type',mime+'; charset=utf-8');
  return res.end(rel==='index.html'?raw.toString().replace('<script src="./firebase-config.js"></script>',
    ['firebase-app-compat.js','firebase-auth-compat.js','firebase-firestore-compat.js','firebase-config.js'].map(name=>'<script src="./'+name+'"></script>').join('')):raw);
});
let browser;
(async()=>{
  const teacher=await seed({role:'admin',adminScope:'assigned',classIds:['class-m2-b','class-m3-b']});
  await seed({role:'student',name:'테스트 민지',classIds:['class-m2-b']});
  await seed({role:'student',name:'테스트 준호',classIds:['class-m2-b']});
  for (let index=1;index<=5;index++) await seed({role:'student',name:'묶음 학생 '+index,classIds:['class-m3-b']});
  await new Promise(ok=>server.listen(0,'127.0.0.1',ok));
  const p=String(server.address().port);
  browser=await chromium.launch({headless:true,...(process.platform==='win32'?{channel:'msedge'}:{})});
  const context=await browser.newContext({acceptDownloads:true});
  await context.route('**/*',route=>{
    const url=new URL(route.request().url());
    return url.hostname==='127.0.0.1'&&[p,firestoreHost.split(':')[1],authHost.split(':')[1]].includes(url.port)?route.continue():route.abort();
  });
  const page=await context.newPage();
  const errors=[]; page.on('pageerror',error=>errors.push(error.message));
  await page.goto('http://127.0.0.1:'+p+'/app/index.html');
  await page.evaluate(async ({email,password})=>{await firebase.auth().signInWithEmailAndPassword(email,password);},{...teacher,password});
  await page.getByRole('button',{name:'시험지 보관함',exact:true}).click();
  await page.locator('#workbook-class').selectOption('class-m2-b');
  await page.locator('#workbook-registration-options summary').click();
  await page.locator('#workbook-new').click();
  await page.locator('#workbook-range').fill('Lv.01 DAY 1');
  await page.locator('#workbook-count').fill('5');
  await page.locator('#workbook-save').click();
  await page.locator('#workbook-editor').waitFor({state:'hidden'});
  await page.locator('.workbook-exam').first().waitFor();
  const printTab=page.getByRole('tab',{name:'시험지 출력',exact:true});
  const gradeTab=page.getByRole('tab',{name:'채점',exact:true});
  assert.equal(await printTab.getAttribute('aria-selected'),'true');
  assert.equal(await page.locator('[data-attempt]').count(),0);
  await page.waitForFunction(()=>!document.getElementById('workbook-controls').disabled);
  await printTab.press('ArrowRight');
  assert.equal(await gradeTab.getAttribute('aria-selected'),'true');
  assert.equal(await page.getByRole('button',{name:'1차 인쇄',exact:true}).count(),0);
  assert.equal(await page.locator('#workbook-class').inputValue(),'class-m2-b');
  const student=(name)=>page.getByRole('row').filter({hasText:name});
  const first=student('테스트 민지').locator('[data-attempt="first"]');
  const other=student('테스트 준호').locator('[data-attempt="first"]');
  await first.locator('input').fill('3');
  await other.locator('input').fill('5');
  await printTab.click();
  await gradeTab.click();
  assert.equal(await first.locator('input').inputValue(),'3');
  assert.equal(await other.locator('input').inputValue(),'5');
  await first.getByRole('button',{name:'저장'}).click();
  await first.locator('.workbook-result[data-status=retest]').waitFor({timeout:8000}).catch(async e=>{throw Error((await page.locator('#workbook-status').innerText())+' '+e.message)});
  assert.equal(await other.locator('input').inputValue(),'5');
  await other.getByRole('button',{name:'저장'}).click();
  await printTab.click();
  assert.equal(await page.locator('.workbook-exam').count(),1);
  await page.locator('[data-print-class] > summary').click();
  assert.match(await student('테스트 민지').innerText(),/Lv.01 DAY 01/);
  assert.match(await student('테스트 민지').innerText(),/출력 기록 없음/);
  await page.evaluate(() => {
    window.lastPrintedPdfPages = [];
    const OriginalJsPdf = window.jspdf.jsPDF;
    window.jspdf.jsPDF = function (...args) {
      const instance = new OriginalJsPdf(...args);
      const originalOutput = instance.output.bind(instance);
      instance.output = (...outArgs) => {
        window.lastPrintedPdfPages.push(instance.getNumberOfPages());
        return originalOutput(...outArgs);
      };
      return instance;
    };
  });
  await student('테스트 민지').getByText('학생별 자료',{exact:true}).click();
  const [preview]=await Promise.all([page.waitForEvent('popup'),student('테스트 민지').getByRole('button',{name:'1차 인쇄',exact:true}).click()]);
  await page.getByText('PDF 준비 완료',{exact:true}).waitFor();
  await preview.waitForURL(url=>url.protocol==='blob:');
  await preview.close();
  assert.equal(await page.evaluate(() => window.lastPrintedPdfPages.at(-1)), 1);
  await student('테스트 민지').getByText('출력 요청',{exact:false}).waitFor();
  await gradeTab.click();
  const second=student('테스트 민지').locator('[data-attempt="second"]');
  await second.locator('input').fill('3');
  await second.getByRole('button',{name:'저장'}).click();
  await student('테스트 민지').locator('[data-attempt="third"] input').fill('3');
  await student('테스트 민지').locator('[data-attempt="third"] button').click();
  await student('테스트 민지').locator('[data-attempt="fourth"] input').fill('3');
  await student('테스트 민지').locator('[data-attempt="fourth"] button').click();
  await student('테스트 민지').locator('[data-attempt="fifth"] input').fill('5');
  await student('테스트 민지').locator('[data-attempt="fifth"] button').click();
  assert.equal(await student('테스트 민지').locator('[data-attempt]').count(),5);
  const firstAfterOverride=student('테스트 민지').locator('[data-attempt="first"]');
  await firstAfterOverride.locator('select').selectOption('pass');
  await firstAfterOverride.getByRole('button',{name:'저장'}).click();
  await firstAfterOverride.locator('.workbook-result[data-status=pass]').waitFor();
  assert.equal(await student('테스트 민지').locator('[data-attempt="second"]').count(),0);
  await student('테스트 민지').getByRole('button',{name:'점수 이력',exact:true}).click();
  await page.locator('.workbook-chart-row').first().waitFor();
  assert.match(await page.locator('#workbook-history').innerText(),/1차[\s\S]*통과/);
  assert.doesNotMatch(await page.locator('#workbook-history').innerText(),/2차/);
  await page.getByRole('button',{name:'닫기',exact:true}).click();
  await printTab.click();
  await page.getByRole('button',{name:'선택 날짜 재시험 전체 인쇄 (0명)',exact:true}).waitFor();
  const [classHeight, refreshHeight] = await Promise.all([
    page.locator('#workbook-class').evaluate((el) => el.getBoundingClientRect().height),
    page.locator('#workbook-refresh').evaluate((el) => el.getBoundingClientRect().height),
  ]);
  assert.ok(Math.abs(classHeight - refreshHeight) < 1, `Expected equal filter heights, got ${classHeight} vs ${refreshHeight}`);
  await page.getByRole('button',{name:'범위 수정',exact:true}).click();
  await page.locator('[data-range-student]').first().waitFor();
  assert.equal(await page.locator('[data-range-student]').count(), 1);
  await page.locator('[data-range-split]').click();
  const rangeRow=page.locator('[data-range-student]').filter({hasText:'테스트 민지'});
  await rangeRow.getByLabel('테스트 민지 보카코드 레벨').selectOption('1');
  await rangeRow.locator('details summary').click();
  await rangeRow.getByRole('button',{name:'DAY 02',exact:true}).click();
  await page.getByRole('button',{name:'변경한 범위 저장',exact:true}).click();
  await page.getByText('학생 시험 1건의 범위를 수정했습니다.').waitFor();
  await gradeTab.click();
  assert.equal(await first.locator('input').inputValue(),'');
  await student('테스트 민지').getByRole('button',{name:'점수 이력',exact:true}).click();
  await page.locator('#workbook-history meter').first().waitFor();
  assert.deepEqual(await page.locator('#workbook-history meter').evaluateAll(nodes=>nodes.map(n=>n.value)),[60]);
  await page.getByRole('button',{name:'닫기',exact:true}).click();
  await page.locator('#workbook-close').click();
  const card=page.locator('.class-card').first();
  await card.getByRole('button',{name:'CODE LAB 연동',exact:true}).click();
  await card.locator('.student-link-class').selectOption('class-m3-b');
  for (const [index,level] of [1,2,3,3,3].entries()) {
    await card.getByLabel('묶음 학생 '+(index+1)+' 보카코드 레벨').selectOption(String(level));
  }
  await card.getByRole('button',{name:'DAY 동일',exact:true}).click();
  await card.locator('.student-shared-days summary').click();
  await card.locator('.student-shared-days').getByRole('button',{name:'DAY 04',exact:true}).click();
  assert.equal(await card.locator('[data-shared-label]').count(),5);
  await card.getByRole('button',{name:'DAY 동일',exact:true}).click();
  for (const [members,days] of [[[1,2],[1,2,3]],[[3,4,5],[5,6,7,8,9,10]]]) {
    await card.getByRole('button',{name:'DAY 묶음',exact:true}).click();
    for (const index of members) await card.getByLabel('묶음 학생 '+index+' DAY 묶기에 선택').check();
    await card.getByRole('button',{name:'선택 학생 묶기',exact:true}).click();
    const group=card.locator('[data-day-group]').last();
    for (const day of days) await group.getByRole('button',{name:'DAY '+String(day).padStart(2,'0'),exact:true}).click();
  }
  await card.locator('.paste-area').fill('textbookphrase\t공통 단어');
  await page.locator('#question-count').fill('10');
  await page.evaluate(()=>{
    window.pdfRenderCalls=0;
    const render=window.appendPrintablePages;
    window.appendPrintablePages=(...args)=>{window.pdfRenderCalls++;return render(...args)};
  });
  await card.getByRole('button',{name:'보관함에 저장',exact:true}).click();
  await card.locator('.student-link-status').getByText(/학생 5명의 시험 3개를 등록했습니다/).waitFor();
  assert.equal(await page.evaluate(()=>window.pdfRenderCalls),0);
  await page.evaluate(()=>{
    setSessionCount(1);
    window.linkedQuizItems={};
    const build=window.buildSheetPages;
    window.buildSheetPages=(options)=>{
      window.linkedQuizItems[options.studentName]=options.items.map(item=>item.word);
      return build(options);
    };
  });
  const [zip]=await Promise.all([page.waitForEvent('download'),page.getByRole('button',{name:'ZIP 바로 다운로드'}).click()]);
  assert.equal(await zip.failure(),null);
  const zipBytes=fs.readFileSync(await zip.path());
  assert.equal(zipBytes.subarray(0,2).toString(),'PK');
  for (let index=1;index<=5;index++) {
    assert.ok(zipBytes.includes(Buffer.from('중3B_묶음 학생 '+index+'_1차.pdf')));
    assert.ok(zipBytes.includes(Buffer.from('중3B_묶음 학생 '+index+'_1차_답지.pdf')));
  }
  const assigned=await page.evaluate(()=>window.linkedQuizItems);
  assert.deepEqual(assigned['묶음 학생 3'],assigned['묶음 학생 5']);
  assert.equal(await page.evaluate(()=>window.pdfRenderCalls),10);
  await page.evaluate(()=>{window.pdfRenderCalls=0});
  await page.getByRole('button',{name:'시험지 보관함',exact:true}).click();
  await page.locator('#workbook-class').selectOption('class-m3-b');
  await page.getByRole('button',{name:'선택 날짜 1차 전체 인쇄',exact:true}).waitFor();
  const exams=page.locator('[data-exam]');
  assert.equal(await exams.count(),3);
  await page.locator('[data-print-class] > summary').click();
  assert.equal(await page.locator('[data-print-class] h4').count(), 0);
  const firstArchiveRow=page.getByRole('row').filter({hasText:'묶음 학생 1'});
  const thirdArchiveRow=page.getByRole('row').filter({hasText:'묶음 학생 3'});
  assert.match(await firstArchiveRow.innerText(), /Lv\.01 DAY 01~03/);
  assert.match(await thirdArchiveRow.innerText(), /Lv\.03 DAY 05~10/);
  await firstArchiveRow.getByText('학생별 자료',{exact:true}).click();
  assert.equal(await firstArchiveRow.getByRole('button',{name:'단어장 PDF',exact:true}).count(), 0);
  const [firstPdf]=await Promise.all([page.waitForEvent('download'),firstArchiveRow.getByRole('button',{name:'1차 PDF',exact:true}).click()]);
  assert.equal(await firstPdf.failure(),null);
  assert.equal(await page.evaluate(()=>window.pdfRenderCalls),1);
  await page.getByRole('button',{name:'범위 수정',exact:true}).click();
  await page.locator('[data-range-student]').first().waitFor();
  assert.equal(await page.locator('[data-range-student]').count(), 2);
  const groupedDaysRow=page.locator('[data-range-student]').filter({hasText:'묶음 학생 1'});
  assert.match(await groupedDaysRow.innerText(), /묶음 학생 2/);
  await groupedDaysRow.locator('details summary').click();
  await groupedDaysRow.getByRole('button',{name:'DAY 04',exact:true}).click();
  await page.getByRole('button',{name:'변경한 범위 저장',exact:true}).click();
  await page.getByText('학생 시험 2건의 범위를 수정했습니다.').waitFor();
  assert.match(await page.getByRole('row').filter({hasText:'묶음 학생 1'}).innerText(), /Lv\.01 DAY 01~04/);
  assert.match(await page.getByRole('row').filter({hasText:'묶음 학생 2'}).innerText(), /Lv\.02 DAY 01~04/);
  const [classPrint] = await Promise.all([
    page.waitForEvent('popup'),
    page.getByRole('button',{name:'이 반 1차 전체 인쇄',exact:true}).click(),
  ]);
  await page.getByText('PDF 준비 완료',{exact:true}).waitFor();
  await classPrint.waitForURL(url=>url.protocol==='blob:');
  await classPrint.close();
  assert.equal(await page.evaluate(() => window.lastPrintedPdfPages.at(-1)), 9);
  await page.getByRole('row').filter({hasText:'묶음 학생 5'}).getByText('출력 요청',{exact:false}).waitFor();
  page.once('dialog', dialog => dialog.accept());
  const thirdRowForDelete = page.getByRole('row').filter({hasText:'묶음 학생 3'});
  await thirdRowForDelete.getByText('학생별 자료',{exact:true}).click();
  await thirdRowForDelete.getByRole('button',{name:'이 시험 삭제',exact:true}).click();
  await page.getByText('묶음 학생 3 학생의 시험을 보관함에서 삭제했습니다.').waitFor();
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 3'}).count(), 0);
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 4'}).count(), 1);
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 5'}).count(), 1);
  await page.getByRole('button',{name:'시험 삭제',exact:true}).click();
  await page.locator('#workbook-delete-dialog').waitFor({state:'visible'});
  const deleteChecks = page.locator('#workbook-delete-list input[type="checkbox"]');
  assert.equal(await deleteChecks.count(), 4);
  for (let i = 0; i < 4; i++) {
    const labelText = await page.locator('.workbook-delete-item').nth(i).innerText();
    if (labelText.includes('묶음 학생 1') || labelText.includes('묶음 학생 4')) await deleteChecks.nth(i).check();
  }
  await page.getByRole('button',{name:'선택 항목 삭제',exact:true}).click();
  await page.getByText('보관함에서 학생 시험 2건을 삭제했습니다.').waitFor();
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 1'}).count(), 0);
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 4'}).count(), 0);
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 2'}).count(), 1);
  assert.equal(await page.getByRole('row').filter({hasText:'묶음 학생 5'}).count(), 1);
  await page.getByRole('button',{name:'시험 삭제',exact:true}).click();
  await page.locator('#workbook-delete-dialog').waitFor({state:'visible'});
  await page.getByRole('button',{name:'전체 선택',exact:true}).click();
  await page.getByRole('button',{name:'선택 항목 삭제',exact:true}).click();
  await page.locator('#workbook-delete-dialog').waitFor({state:'hidden'});
  await page.getByText('보관함에서 학생 시험 2건을 삭제했습니다.').waitFor();
  assert.equal(await page.locator('[data-exam]').count(), 0);
  assert.deepEqual(errors,[]);
  console.log('Browser and emulators verified: grading, retests, revisions, history, individual levels, two DAY groups and saving without PDF rendering');
})().catch(e=>{console.error(e);process.exitCode=1}).finally(async()=>{await browser?.close();server.close()});
