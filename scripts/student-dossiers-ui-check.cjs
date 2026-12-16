const {app,BrowserWindow,ipcMain,dialog}=require('electron');
if(!app){const env={...process.env};delete env.ELECTRON_RUN_AS_NODE;const run=require('node:child_process').spawnSync(require('electron'),[__filename],{env,stdio:'inherit',windowsHide:true});process.exit(run.status??1);}
const fs=require('node:fs'),os=require('node:os'),path=require('node:path'),assert=require('node:assert/strict'),Excel=require('exceljs');
const profile=fs.mkdtempSync(path.join(os.tmpdir(),'repetierer-dossiers-ui-')),output=path.join(__dirname,'../.ui-polish-smoke/dossiers-'+Date.now());fs.mkdirSync(output,{recursive:true});app.setPath('userData',profile);
const pause=ms=>new Promise(r=>setTimeout(r,ms));let win;const errors=[],mails=[];let rejectRecipient='';
const evaluate=async code=>{try{return await win.webContents.executeJavaScript(code,true);}catch(error){console.error("Renderer evaluation failed:",code);throw error;}};
async function until(code,attempts=220){for(let i=0;i<attempts;i++){if(await evaluate(code))return;await pause(35);}throw new Error('Timeout: '+code);}
async function settle(){await until(`!document.getElementById('content').dataset.pageMotion`);await pause(230);}
async function click(selector){await evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({block:'center'})`);await pause(130);const point=await evaluate(`(()=>{const r=document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect();return {x:Math.round(r.x+r.width/2),y:Math.round(r.y+r.height/2)}})()`);win.webContents.sendInputEvent({type:'mouseDown',button:'left',clickCount:1,...point});win.webContents.sendInputEvent({type:'mouseUp',button:'left',clickCount:1,...point});}
async function shot(name){win.webContents.invalidate();await pause(180);fs.writeFileSync(path.join(output,name+'.png'),(await win.webContents.capturePage()).toPNG());}
async function openEmail(address){
  await click('#dossier-email-edit');
  await until(`document.activeElement.id==='dossier-email-input' && !!document.querySelector('#dossier-email-modal.modal-open[role="dialog"][aria-modal="true"] input[type="email"]')`);
  await pause(460);
  assert.equal(await evaluate(`document.getElementById('dossier-email-input').value`),address);
  assert.ok(await evaluate(`(()=>{const r=document.querySelector('#dossier-email-modal .modal-content').getBoundingClientRect();return Math.abs(r.left+r.width/2-innerWidth/2)<1&&Math.abs(r.top+r.height/2-innerHeight/2)<1})()`),'Centred modal');
}
async function emailClosed(address){
  await until(`document.getElementById('dossier-email-modal').style.display==='none' && document.activeElement.id==='dossier-email-edit'`);
  assert.equal(await evaluate(`document.getElementById('dossier-current-email').textContent`),address);
}
function key(keyCode,modifiers=[]){
  for(const type of ['keyDown','keyUp'])win.webContents.sendInputEvent({type,keyCode,modifiers});
}
async function showExport(expected=['all','class','student']){
  await click('#dossiers-export-btn');await until(`document.getElementById('dossiers-export-modal').classList.contains('modal-open')`);await pause(450);
  assert.deepEqual(await evaluate(`[...document.querySelectorAll('#dossiers-export-options button')].map(b=>b.dataset.dossierExport)`),expected,'Only appropriate export options exist');
}
async function chooseExport(scope){await showExport();await click(`[data-dossier-export="${scope}"]`);await until(`document.getElementById('dossiers-export-modal').style.display==='none'`);}
async function checkSelection(){
  assert.equal(await evaluate(`document.querySelectorAll('#dossiers-body .dossier-footnote').length`),0,'No session footer on selection pages');
  assert.ok(await evaluate(`(()=>{const hint=document.querySelector('.dossier-selection-hint').getBoundingClientRect(),list=document.querySelector('.dossier-classes,.dossier-students').getBoundingClientRect();return list.top-hint.bottom})()` )>=24,'Breathing room between hint and pills');
}
async function main(){
  await app.whenReady();require('../src/mainProcess');const storage=require('../src/storage'),paths=storage.getPaths(),file=path.join(profile,'fixture.xlsx'),book=new Excel.Workbook();
  for(const name of ['Klasse A','Klasse B']){
    const s=book.addWorksheet(name);s.getCell('A1').value='repetierer';s.getCell('A6').value='Anna Beispiel';s.getCell('A7').value='Max Beispiel';s.getCell('B6').value=4;s.getCell('K6').value='10.11.2026';s.getCell('H6').value=1;s.getCell('H7').value=1;require('../src/jokerDates').migrateWorksheet(s);require('../src/homework').migrateWorksheet(s);
  }
  const sheet=book.getWorksheet('Klasse A');require('../src/jokerDates').append(sheet,6,'11.11.2026');require('../src/homework').append(sheet,6,{id:'fixture-homework',grade:5.5,weight:1.2,date:'12.11.2026',voluntary:true});await book.xlsx.writeFile(file);storage.saveExcelFilePath(file);const original=fs.readFileSync(file);
  const persons=[{id:0,name:'Anna Beispiel'},{id:1,name:'Max Beispiel'}],sessions=require('../src/teachingSessions').createTeachingSessionStore(paths.teachingSessionsPath);
  const active=sessions.startSession('Klasse A',persons,[1],file);sessions.addParticipation(active.session.id,0,5);const fixtureSessions=sessions.readData();fixtureSessions.sessions.push({id:'legacy',className:'Klasse A',startedAt:'2026-11-01',endedAt:'2026-11-01',presentStudents:persons,absentStudents:[],participationEntries:[]});fs.writeFileSync(paths.teachingSessionsPath,JSON.stringify(fixtureSessions));const sessionBefore=fs.readFileSync(paths.teachingSessionsPath);
  const Store=require('../src/assessment/assessmentStore').AssessmentStore,store=new Store(paths.assessmentPath);
  const round=store.createRound(file,'Klasse A',persons,{title:'November – Mündliche Mitarbeit',deadline:'2026-11-20'}),student=store.getClassContext(file,'Klasse A',persons).students[0];
  store.setCloudStatus(file,'Klasse A',persons,round.id,'archived');
  const answers=Object.fromEntries(round.criteria.map(c=>[c.id,4]));store.saveTeacherAssessment(file,'Klasse A',persons,round.id,student.id,answers,'Du bringst eigene Gedanken ein. '+('Ein längerer Kommentar bleibt vollständig lesbar. '.repeat(90)),{participation_frequency:'Gute Beteiligung im Plenum.'},5.2);
  const a=store.getRound(file,'Klasse A',persons,round.id).round.assessments[student.id];
  const raw=Object.values(Object.values(store.data.workbooks)[0].classes)[0].rounds[0].assessments[student.id];Object.assign(raw,{studentAnswers:answers,studentComment:'Ich möchte häufiger meine Ideen einbringen.',studentAdditionalQuality:'Ich unterstütze die Gruppenarbeit.',submittedAt:'2026-11-15T10:00:00Z'});store.save();
  for(const cls of ['Klasse A','Klasse B'])for(const person of persons)store.setStudentEmail(file,cls,persons,person.id,person.name,`${person.id===0?'anna':'max'}-${cls.endsWith('A')?'a':'b'}@example.ch`,store.getClassContext(file,cls,persons).students.find(p=>p.sourceId===person.id).email||'');
  fs.writeFileSync(paths.integrationEnvPath,'BREVO_SMTP_HOST=smtp-relay.brevo.com\nBREVO_SMTP_PORT=587\nBREVO_SMTP_USER=fixture-user\nBREVO_SMTP_PASSWORD=fixture-password\nBREVO_FROM_EMAIL=no-reply@akzuwo.ch\nBREVO_FROM_NAME=Repetierer\n');
  require('../src/assessment/smtpMailer').createSmtpMailer=()=>({send:async message=>{if(message.to===rejectRecipient)throw Object.assign(new Error('fixture secret'),{code:'EAUTH'});mails.push(message);if(message.to!=='support@akzuwo.ch'){assert.equal(message.cc,undefined);assert.equal(message.bcc,undefined);assert.equal(message.attachments.length,1);assert.equal(message.attachments[0].content.subarray(0,4).toString(),'%PDF');fs.writeFileSync(path.join(output,`mail-${mails.length}-${message.to}.pdf`),message.attachments[0].content);}return {accepted:[message.to]};}});
  const previous=require('../src/crashJournal').createCrashJournal(path.join(profile,'crashlogs'));previous.begin('7.0.0');previous.incident(previous.run.id,'fixture-crash','password=fixture-password token=hidden anna@example.ch');
  const crash=require('../src/crashHandler').installCrashHandler({app,ipcMain,dialog:{showMessageBox:async()=>({response:1})}});
  const single=path.join(output,'Anna Einzelakte.pdf');let cancel=false,saveDialogs=0;
  dialog.showSaveDialog=async()=>{saveDialogs++;return cancel?{canceled:true}:{canceled:false,filePath:single};};dialog.showOpenDialog=async()=>({canceled:false,filePaths:[output]});
  win=new BrowserWindow({width:1100,height:800,show:true,frame:false,webPreferences:{nodeIntegration:true,contextIsolation:false,offscreen:true,backgroundThrottling:false}});crash.attach(win);
  win.webContents.on('console-message',e=>{if(e.level==='error')errors.push(e.message);});await win.loadFile(path.join(__dirname,'../public/index.html'));
  await until(`document.querySelectorAll('#class-list button').length===2`);await until(`!document.getElementById('participation-view').classList.contains('update-hidden')`);await settle();
  await until(`notify.getActive().some(n=>n.key==='previous-crash')`);assert.equal(mails.length,1);assert.doesNotMatch(mails[0].attachments[0].content.toString(),/fixture-password|hidden|anna@example/);
  await evaluate(`notify.clear()`);await click('#session-repetition-tab');await settle();
  await click('#drawer-toggle');await pause(650);assert.match(await evaluate(`document.getElementById('repetition-nav-btn').textContent`),/Session/);assert.match(await evaluate(`document.getElementById('assessment-nav-btn').textContent`),/Mündliche Mitarbeit/);await click('#dossiers-nav-btn');await until(`document.querySelectorAll('[data-dossier-class]').length===2`);await settle();await checkSelection();await shot('classes');
  await showExport(['all']);await shot('export-classes');
  key('Tab',['shift']);await until(`document.activeElement.id==='dossiers-export-cancel'`);
  key('Escape');await until(`document.getElementById('dossiers-export-modal').style.display==='none' && document.activeElement.id==='dossiers-export-btn'`);
  await click('[data-dossier-class="Klasse A"]');await settle();assert.equal(await evaluate(`document.querySelectorAll('[data-dossier-student]').length`),2,'Absent pupils are also selectable');await checkSelection();
  assert.equal(await evaluate(`document.getElementById('dossiers-back').hasAttribute('data-glass')`),false);
  assert.ok(await evaluate(`(()=>{const title=document.getElementById('dossiers-heading').getBoundingClientRect(),text=document.querySelector('#dossiers-back span').getBoundingClientRect(),arrow=document.querySelector('#dossiers-back svg').getBoundingClientRect();return Math.abs(title.left-text.left)<1 && arrow.right<text.left && getComputedStyle(document.getElementById('dossiers-back')).backgroundColor==='rgba(0, 0, 0, 0)'})()`),'Back label aligns with title; arrow hangs left and control has no pill');
  await shot('students');await showExport(['all','class']);await shot('export-class');await click('#dossiers-export-cancel');await until(`document.getElementById('dossiers-export-modal').style.display==='none'`);
  await click('[data-dossier-student="0"]');await settle();assert.match(await evaluate(`document.getElementById('dossiers-body').textContent`),/5\.2/);assert.equal(await evaluate(`document.querySelectorAll('.dossier-record input,.dossier-record textarea').length`),0);
  await shot('record-top');
  const fixedExport=await evaluate(`(()=>{const r=document.getElementById('dossiers-export-btn').getBoundingClientRect();return {x:r.x,y:r.y}})()`);
  await click('.dossier-assessment summary');await until(`document.querySelector('.dossier-assessment').open && !document.querySelector('.dossier-assessment').dataset.disclosureAnimating`);
  assert.equal(await evaluate(`document.querySelector('.dossier-disclosure-arrow').getBoundingClientRect().width`),20);await shot('record-assessment');
  const scrolledExport=await evaluate(`(()=>{const r=document.getElementById('dossiers-export-btn').getBoundingClientRect();return {x:r.x,y:r.y}})()`);assert.deepEqual(scrolledExport,fixedExport,'Export remains fixed while record content scrolls');
  await evaluate(`document.querySelector('.dossier-assessment summary').focus({preventScroll:true})`);
  function enter(){win.webContents.sendInputEvent({type:'keyDown',keyCode:'Enter'});win.webContents.sendInputEvent({type:'char',keyCode:'\r'});win.webContents.sendInputEvent({type:'keyUp',keyCode:'Enter'});}
  enter();await until(`!document.querySelector('.dossier-assessment').open && !document.querySelector('.dossier-assessment').dataset.disclosureAnimating`);
  enter();await pause(70);enter();await until(`!document.querySelector('.dossier-assessment').open && !document.querySelector('.dossier-assessment').dataset.disclosureAnimating`);
  win.webContents.debugger.attach('1.3');await win.webContents.debugger.sendCommand('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'reduce'}]});await until(`matchMedia('(prefers-reduced-motion: reduce)').matches`);
  enter();await until(`document.querySelector('.dossier-assessment').open && !document.querySelector('.dossier-assessment').dataset.disclosureAnimating`);assert.equal(await evaluate(`document.querySelector('.disclosure-content').style.height`),'','Reduced motion leaves no frozen panel height');
  await win.webContents.debugger.sendCommand('Emulation.setEmulatedMedia',{features:[]});await until(`!matchMedia('(prefers-reduced-motion: reduce)').matches`);win.webContents.debugger.detach();
  assert.equal(await evaluate(`document.getElementById('dossiers-body').scrollTop>0`),true,'The fixed export check runs against a genuinely scrolled record');await showExport();await shot('export-student');await click('#dossiers-export-cancel');await until(`document.getElementById('dossiers-export-modal').style.display==='none'`);
  assert.equal(await evaluate(`document.getElementById('dossiers-body').scrollHeight>document.getElementById('dossiers-body').clientHeight`),true);
  await evaluate(`notify.clear()`);await chooseExport('student');await until(`notify.getActive().some(n=>n.text.startsWith('1 Schülerakte'))`);assert.equal(fs.readFileSync(single).subarray(0,4).toString(),'%PDF');
  cancel=true;const before=fs.statSync(single).mtimeMs;await chooseExport('student');for(let i=0;i<100&&saveDialogs<2;i++)await pause(30);assert.equal(saveDialogs,2);await until(`document.getElementById('dossiers-view').getAttribute('aria-busy')==='false'`);assert.equal(fs.statSync(single).mtimeMs,before,'Cancel does not overwrite output');cancel=false;
  await evaluate(`notify.clear()`);await chooseExport('class');await until(`notify.getActive().some(n=>n.text.startsWith('2 Schülerakte'))`,1600);
  await evaluate(`notify.clear()`);await chooseExport('all');await until(`notify.getActive().some(n=>n.text.startsWith('4 Schülerakte'))`,1600);
  const folders=fs.readdirSync(output,{withFileTypes:true}).filter(e=>e.isDirectory()).map(e=>path.join(output,e.name));assert.equal(folders.length,2);assert.ok(folders.some(dir=>fs.readdirSync(dir).filter(f=>f.endsWith('.pdf')).length===2));assert.ok(folders.every(dir=>fs.readdirSync(dir).filter(f=>f.endsWith('.pdf')).length===2));assert.equal(fs.readdirSync(output).filter(f=>f.endsWith('.pdf')).length,3,'Class PDFs are written directly into the selected folder');
  for(const size of [[1100,800],[1440,900]]){win.setSize(...size);await pause(180);await evaluate(`document.getElementById('dossiers-body').scrollTop=0`);await evaluate(`notify.clear()`);await shot('record-'+size[0]);assert.equal(await evaluate(`(()=>{const p=document.getElementById('dossiers-view').getBoundingClientRect();return p.left>=0&&p.right<=innerWidth&&p.bottom<=innerHeight})()`),true);assert.equal(await evaluate(`document.getElementById('dossiers-export-btn').checkVisibility({checkOpacity:true,checkVisibilityCSS:true}) && document.querySelector('.dossiers-header').checkVisibility({checkOpacity:true,checkVisibilityCSS:true})`),true,'Header and export remain visibly available after exporting');}
  // Contact edits use native inputs; all writes remain in the temporary app profile.
  assert.equal(await evaluate(`document.getElementById('dossier-current-email').textContent`),'anna-a@example.ch');
  assert.ok(await evaluate(`(()=>{const edit=document.getElementById('dossier-email-edit'),s=getComputedStyle(edit);return !edit.dataset.glass&&s.backgroundColor==='rgba(0, 0, 0, 0)'&&s.boxShadow==='none'&&s.borderRadius==='0px'&&!document.querySelector('#dossiers-body input[type="email"]')})()`),'Plain edit action, no inline form');
  const originalContacts=fs.readFileSync(paths.assessmentPath);
  await openEmail('anna-a@example.ch');await shot('email-modal-1440');
  key('Tab',['shift']);await until(`document.activeElement.id==='dossier-email-save'`);
  key('Tab');await until(`document.activeElement.id==='dossier-email-input'`);
  key('Escape');await emailClosed('anna-a@example.ch');
  win.setSize(1100,800);await pause(200);
  await openEmail('anna-a@example.ch');await shot('email-modal-1100');
  await win.webContents.insertText('entwurf@example.ch');win.webContents.send('assessment:auto-synced',{});await pause(250);
  assert.equal(await evaluate('document.activeElement.value'),'entwurf@example.ch','Background sync keeps the focused draft');
  await click('#dossier-email-cancel');await emailClosed('anna-a@example.ch');
  await openEmail('anna-a@example.ch');
  for(const type of ['mouseDown','mouseUp'])win.webContents.sendInputEvent({type,button:'left',clickCount:1,x:90,y:140});
  await emailClosed('anna-a@example.ch');
  assert.deepEqual(fs.readFileSync(paths.assessmentPath),originalContacts,'No write on dismiss');
  await openEmail('anna-a@example.ch');await win.webContents.insertText('ungültig');await click('#dossier-email-save');await pause(160);
  assert.equal(await evaluate(`document.querySelector('#dossier-email-modal.modal-open input').validity.valid`),false);
  await evaluate(`document.getElementById('dossier-email-input').select()`);await win.webContents.insertText('manuell@example.ch');await click('#dossier-email-save');await emailClosed('manuell@example.ch');await shot('email-saved');
  const shared=require('../src/assessment/assessmentStore').getSharedAssessmentStore(paths.assessmentPath);shared.applyResponses(file,'Klasse A',persons,round.id,[{externalResponseId:'latest-email',name:student.name,email:'neu@example.ch',timestamp:'2026-11-17T12:00:00Z',answers,comment:'Neue Selbstbeurteilung'}]);win.webContents.send('assessment:auto-synced',{});await until(`document.getElementById('dossier-current-email')?.textContent==='neu@example.ch'`);
  const publicData=await evaluate(`require('electron').ipcRenderer.invoke('dossiers:get')`);assert.doesNotMatch(JSON.stringify(publicData),/manuell@example|anna-a@example|emailHistory/);assert.match(fs.readFileSync(paths.assessmentPath,'utf8'),/manuell@example/);
  async function prepareSend(scope){await showExport();await click('[data-dossier-mode="mail"]');await until(`!!document.querySelector('[data-dossier-mail="${scope}"]')`);await click(`[data-dossier-mail="${scope}"]`);await until(`document.getElementById('dossiers-export-heading').textContent==='Versand prüfen' && document.getElementById('dossiers-export-modal').classList.contains('modal-open')`);await pause(450);}
  async function confirmSend(){await click('#dossiers-mail-confirm');await until(`document.getElementById('dossiers-export-heading').textContent==='Versandergebnis' && document.getElementById('dossiers-export-modal').classList.contains('modal-open')`,1600);await pause(450);}
  async function cancelPanel(){await click('#dossiers-export-cancel');await until(`document.getElementById('dossiers-export-modal').style.display==='none'`);}
  const beforeMail=mails.length;await prepareSend('student');assert.match(await evaluate(`document.querySelector('.dossier-mail-recipients').textContent`),/neu@example.ch/);await shot('mail-preview');await cancelPanel();assert.equal(mails.length,beforeMail,'Cancel never sends');
  await prepareSend('student');await confirmSend();assert.equal(mails.length,beforeMail+1);assert.equal(mails.at(-1).to,'neu@example.ch');await cancelPanel();
  rejectRecipient='max-a@example.ch';await prepareSend('class');await confirmSend();assert.equal(mails.length,beforeMail+2);assert.match(await evaluate(`document.getElementById('dossiers-options-description').textContent`),/1 nicht gesendet/);await shot('mail-partial-error');
  rejectRecipient='';await click('#dossiers-mail-retry');await until(`document.getElementById('dossiers-export-heading').textContent==='Versand prüfen' && document.getElementById('dossiers-mail-confirm')`);await pause(450);assert.equal(await evaluate(`document.querySelectorAll('.dossier-mail-recipients li').length`),1);await confirmSend();assert.equal(mails.at(-1).to,'max-a@example.ch');assert.equal(mails.length,beforeMail+3);await cancelPanel();
  await prepareSend('all');await confirmSend();assert.equal(mails.length,beforeMail+7);await cancelPanel();
  const missing=shared.data.workbooks[require('../src/assessment/assessmentStore').hashPath(file)];const missingClass=Object.values(missing.classes).find(c=>c.name==='Klasse B');missingClass.students.find(p=>p.sourceId===1).email='';shared.save();
  await prepareSend('all');assert.equal(await evaluate(`!!document.getElementById('dossiers-mail-confirm')`),false);assert.match(await evaluate(`document.getElementById('dossiers-options-description').textContent`),/Versand gesperrt/);await shot('mail-missing-address');await cancelPanel();assert.equal(mails.length,beforeMail+7);
  await click('#drawer-toggle');await pause(650);await click('#repetition-nav-btn');await settle();assert.equal(await evaluate(`document.getElementById('repetition').checkVisibility()`),true,'Session navigation restores the current session area');
  assert.deepEqual(fs.readFileSync(file),original);assert.deepEqual(fs.readFileSync(paths.teachingSessionsPath),sessionBefore,'Archive navigation does not change session data');
  await click('#drawer-toggle');await pause(650);await click('#drawer-data-view-btn');await pause(400);await click('#excel-editor-btn');await until(`document.querySelectorAll('#excel-editor-list input').length>0`);await settle();
  await evaluate(`document.querySelector('#excel-editor-list input').focus();document.querySelector('#excel-editor-list input').select()`);await win.webContents.insertText('Ungespeicherter Entwurf');
  async function openArchiveFromEditor(){await click('#drawer-toggle');await pause(650);if(await evaluate(`!document.getElementById('drawer-back-btn').classList.contains('update-hidden')`)){await click('#drawer-back-btn');await pause(400);}await click('#dossiers-nav-btn');await until(`!document.getElementById('excel-editor-discard').classList.contains('update-hidden')`);}
  await openArchiveFromEditor();assert.equal(await evaluate(`document.getElementById('dossiers-view').checkVisibility()`),false,'Dirty editor blocks archive navigation');await click('#excel-editor-keep-btn');assert.equal(await evaluate(`document.querySelector('#excel-editor-list input').value`),'Ungespeicherter Entwurf');
  await openArchiveFromEditor();await click('#excel-editor-discard-btn');await until(`document.querySelectorAll('[data-dossier-class]').length===2 && document.getElementById('dossiers-view').checkVisibility()`);await settle();assert.deepEqual(fs.readFileSync(file),original);
  await click('[data-dossier-class="Klasse B"]');await settle();await click('[data-dossier-student="1"]');await settle();
  assert.equal(await evaluate(`document.getElementById('dossier-current-email').textContent`),'Noch keine E-Mail-Adresse erfasst.');
  await evaluate('notify.clear()');await shot('email-missing');await openEmail('');
  assert.equal(await evaluate(`document.getElementById('dossier-email-name').textContent`),'Max Beispiel');
  await win.webContents.insertText('max@beispiel');enter();
  await until(`notify.getActive().some(n=>n.text.includes('gültige einzelne E-Mail-Adresse'))&&document.activeElement.id==='dossier-email-input'`);
  assert.equal(await evaluate('document.activeElement.value'),'max@beispiel','Server validation leaves the address editable');
  await evaluate('document.activeElement.select()');await win.webContents.insertText('max-neu@example.ch');enter();
  await emailClosed('max-neu@example.ch');
  assert.equal(mails.length,beforeMail+7,'Editing an address never sends mail');
  await click('#drawer-toggle');await pause(650);await click('#assessment-nav-btn');
  await until(`document.querySelector('[data-assessment-class="Klasse A"]')?.checkVisibility()`);await settle();
  await click('[data-assessment-class="Klasse A"]');await until(`document.querySelector('[data-round-id]')?.checkVisibility() && document.getElementById('assessment-view').checkVisibility()`);await settle();
  await click('[data-round-id]');await until(`document.querySelector('[data-teacher-index="0"]')?.checkVisibility()`);await settle();await click('[data-teacher-index="0"]');await until(`!!document.getElementById('teacher-participation')`);await settle();
  assert.match(await evaluate(`document.getElementById('teacher-participation').textContent`),/Erfasste Beiträge1/);assert.match(await evaluate(`document.getElementById('teacher-participation').textContent`),/Ø Beitragsbewertung.*5/);assert.equal(await evaluate(`document.getElementById('teacher-participation').getBoundingClientRect().top < document.querySelector('.teacher-grid-heading').getBoundingClientRect().top`),true);
  await shot('teacher-participation');await evaluate(`document.getElementById('teacher-grade').scrollIntoView({block:'center'})`);await shot('teacher-grade');assert.equal(await evaluate(`document.getElementById('teacher-grade').value`),'5.2');
  // Exercise real renderer error IPC and actual renderer process loss + recovery.
  await evaluate(`dispatchEvent(new ErrorEvent('error',{message:'Fixture renderer error token=hidden'}))`);await pause(100);assert.match(fs.readFileSync(path.join(crash.journal.dir,crash.journal.run.id+'.log'),'utf8'),/Fixture renderer error/);
  win.webContents.forcefullyCrashRenderer();await pause(600);await until(`!!document.getElementById('repetition-nav-btn')`);await settle();assert.ok(crash.journal.pending().some(i=>i.kind==='renderer-crashed'));
  assert.deepEqual(errors,[]);console.log('STUDENT_DOSSIERS_UI_PASS: native navigation, spaced selections, aligned plain back, fixed export/modal scopes/focus, animated and keyboard/reduced-motion disclosures, all PDF scopes/cancel, native email editing/latest response/privacy, all mail scopes/preview/cancel/partial failure/retry/missing address, preserved workbook/session, sanitized support delivery, renderer crash/reload');console.log('Evidence: '+output);
  crash.journal.clean();
}
const timeout=setTimeout(()=>{console.error('Dossier UI timeout');app.exit(1);},220000);
main().then(()=>{clearTimeout(timeout);app.quit();}).catch(async error=>{console.error(error);try{console.error(await evaluate(`({active:document.activeElement?.outerHTML.slice(0,250),open:document.querySelector('.dossier-assessment')?.open,animation:document.querySelector('.dossier-assessment')?.dataset.disclosureAnimating,overlay:document.documentElement.dataset.crystalOverlay,modals:[...document.querySelectorAll('.modal-open,.modal-closing')].map(e=>({id:e.id,classes:e.className})),exportVisibility:document.getElementById('dossiers-export-btn')&&getComputedStyle(document.getElementById('dossiers-export-btn')).visibility})`));}catch{}clearTimeout(timeout);app.exit(1);});
