const {app,BrowserWindow,net,safeStorage,clipboard}=require('electron');
if(!app){const env={...process.env};delete env.ELECTRON_RUN_AS_NODE;const run=require('node:child_process').spawnSync(require('electron'),[__filename],{env,stdio:'inherit',windowsHide:true});process.exit(run.status??1);}
const fs=require('node:fs'),os=require('node:os'),path=require('node:path'),assert=require('node:assert/strict'),crypto=require('node:crypto'),Excel=require('exceljs');
const profile=fs.mkdtempSync(path.join(os.tmpdir(),'repetierer-assessment-workflow-'));app.setPath('userData',profile);
const online=new Map();let win,failReopen=false,holdSync=false,releaseSync;const errors=[];
let releaseCreate;
const pendingCreate=new Promise(resolve=>{releaseCreate=resolve;});
// The HTTPS transport is isolated; production IPC, Excel and AssessmentStore run unchanged.
net.fetch=async(url,options={})=>{
 const resource=new URL(url).pathname.split('/teacher/')[1],method=options.method||'GET';
 const ok=data=>new Response(JSON.stringify({success:true,...data}));
 if(resource==='me')return ok({teacherId:'fixture'});
 const match=resource?.match(/^rounds\/([^/]+)(?:\/(responses|close|reopen))?$/);assert.ok(match,'Unexpected API request');
 const [,id,action]=match,body=options.body?JSON.parse(options.body):{};
 if(method==='PUT'){await pendingCreate;online.set(id,{...body,id,closed:false,responses:[]});return ok({roundId:id});}
 const round=online.get(id);assert.ok(round);
 if(action==='responses'){if(holdSync)await new Promise(resolve=>releaseSync=resolve);return ok({responses:round.responses,closed:round.closed,nextCursor:null});}
 if(action==='close'){round.closed=true;return ok({closed:true});}
 if(action==='reopen'){
  if(failReopen)return new Response(JSON.stringify({success:false,error:'not_found'}),{status:404});
  round.closed=false;round.deadline=body.deadline;return ok({closed:false});
 }
 throw new Error('Unexpected API operation');
};
const pause=ms=>new Promise(resolve=>setTimeout(resolve,ms)),evaluate=code=>win.webContents.executeJavaScript(code,true);
async function until(code){for(let i=0;i<220;i++){if(await evaluate(code))return;await pause(35);}console.error(errors);throw new Error('Timeout: '+code);}
async function settle(){await until(`!document.getElementById('content').dataset.pageMotion && document.getElementById('assessment-body').getAttribute('aria-busy')!=='true'`);await pause(250);}
function pointer(point,clickCount=1){
 for(const type of ['mouseDown','mouseUp'])win.webContents.sendInputEvent({type,button:'left',clickCount,...point});
}
async function click(selector,double=false){
 await evaluate(`document.querySelector(${JSON.stringify(selector)}).scrollIntoView({block:'center'})`);await pause(180);
 const point=await evaluate(`(()=>{const r=document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect();return {x:Math.round(r.x+r.width/2),y:Math.round(r.y+r.height/2)}})()`);
 pointer(point);if(double)pointer(point,2);
}
function key(keyCode,modifiers=[]){
 for(const type of ['keyDown','keyUp'])win.webContents.sendInputEvent({type,keyCode,modifiers});
}
const visible=selector=>`!!document.querySelector(${JSON.stringify(selector)})?.checkVisibility({checkVisibilityCSS:true,checkOpacity:true})`;
const classButton='#assessment-class-list > div > button[data-assessment-class]',addButton='#assessment-add-round-btn';
async function classLayouts(id){
 const layouts=[];
 for(const size of [[1440,900],[1100,800]]){
  win.setSize(...size);await pause(300);
  const layout=await evaluate(`(()=>{
   const list=document.getElementById('${id}'),grid=getComputedStyle(list.firstElementChild),buttons=[...list.querySelectorAll('button')];
   const style=getComputedStyle(buttons[0]),source=list.closest('.session-empty-view').querySelector('.session-source');
   return {columns:grid.gridTemplateColumns,gap:grid.gap,scrollbar:getComputedStyle(list).scrollbarWidth,labels:buttons.map(b=>b.textContent),
    source:source.innerText,sourceVisible:source.checkVisibility(),
    rowOffset:buttons[3].offsetTop-buttons[0].offsetTop,
    width:style.width,height:style.height,radius:style.borderRadius,padding:style.padding,fontSize:style.fontSize,glass:buttons[0].dataset.glass};
  })()`);
  assert.equal(layout.columns.split(' ').length,3);assert.ok(layout.rowOffset>0);assert.equal(layout.glass,'pill');
  assert.ok(layout.sourceVisible);assert.equal(layout.source,'4 Klassen · fixture.xlsx');
  layouts.push(layout);
  if(id==='assessment-class-list')await shot('assessment-classes-'+size[0]);
 }
 return layouts;
}
async function showClasses(){
 await click('#drawer-toggle');await pause(650);await click('#assessment-nav-btn');
 await until(visible(classButton));await settle();
 assert.equal(await evaluate(visible(addButton)),false,'No round action on class selection');
}
async function chooseClass(name,keyboard=false){
 const selector=`#assessment-class-list button[data-assessment-class="${name}"]`;
 await until(visible(selector));
 if(keyboard){await evaluate(`document.querySelector('${selector}').focus()`);key('Space');}
 else await click(selector);
 await until(visible(addButton));await settle();
 assert.equal(await evaluate(visible(classButton)),false);
 assert.equal(await evaluate(visible('#assessment-round-title')),false,'No inline form');
 assert.ok(await evaluate(`(()=>{const b=document.querySelector('${addButton}'),r=b.getBoundingClientRect();
  return !b.disabled&&!document.getElementById('assessment-body').contains(b)&&r.left>innerWidth*.7&&r.top>innerHeight*.75&&r.right<=innerWidth&&r.bottom<=innerHeight;
 })()`),'Plus remains at bottom right outside the scrolling list');
}
async function backTo(selector){
 await click('#assessment-back-btn');await until(visible(selector));await settle();
}
async function openCreate(){
 await click(addButton);
 await until(`!!document.querySelector('#assessment-create-modal.modal-open[role="dialog"][aria-modal="true"]') && document.activeElement.id==='assessment-round-title'`);
 await pause(470);
 assert.deepEqual(await evaluate(`['assessment-round-title','assessment-round-deadline'].map(id=>document.getElementById(id).value)`),['',''],'New modal has no previous draft');
}
async function cancelled(){
 await until(`!${visible('#assessment-create-modal')} && document.activeElement.id==='assessment-add-round-btn'`);
}
async function checkCreate(){
 await shot('assessment-empty-overview');
 await openCreate();
 assert.match(await evaluate(`document.getElementById('assessment-create-class').textContent`),/Klasse A/);
 assert.ok(await evaluate(`(()=>{const r=document.querySelector('#assessment-create-modal .modal-content').getBoundingClientRect();
  return Math.abs(r.left+r.width/2-innerWidth/2)<1&&Math.abs(r.top+r.height/2-innerHeight/2)<1&&r.top>=0&&r.bottom<=innerHeight;
 })()`),'Centred creation form');
 await shot('assessment-create-modal');
 key('Tab',['shift']);await until(`document.activeElement.matches('#assessment-create-modal button')`);
 key('Tab');await until(`document.activeElement.id==='assessment-round-title'`);
 await win.webContents.insertText('Abbrechen');key('Escape');await cancelled();
 await openCreate();pointer({x:90,y:140});await cancelled();
 await openCreate();await click('#assessment-create-cancel');await cancelled();
 assert.equal(online.size,0,'Dismissal never creates a round');
 await openCreate();await win.webContents.insertText('Runde A');
 const bounds=require('../src/assessment/deadlinePolicy').deadlineBounds();
 assert.deepEqual(await evaluate(`(()=>{const d=document.getElementById('assessment-round-deadline');return {min:d.min,max:d.max}})()`),bounds);
 await evaluate(`document.getElementById('assessment-round-deadline').value='2099-01-01'`);
 await click('#assessment-create-round-btn');
 await until(`notify.getActive().some(n=>n.text.includes('90'))`);
 assert.equal(await evaluate(`document.getElementById('assessment-round-title').value`),'Runde A');
 assert.equal(online.size,0,'Invalid deadline cannot create a round');
 await evaluate(`notify.clear();document.getElementById('assessment-round-deadline').value=''`);
 await click('#assessment-create-round-btn',true);
 await until(`document.getElementById('assessment-create-round-btn').disabled`);
 key('Escape');await pause(300);
 assert.ok(await evaluate(visible('#assessment-create-modal')),'Cannot dismiss a pending write');
 releaseCreate();
 await until(`${visible('[data-round-id]')} && !${visible('#assessment-create-modal')}`);await settle();
 assert.equal(await evaluate(`document.querySelectorAll('[data-round-id]').length`),1,'Double click creates one round');
 assert.match(await evaluate(`document.querySelector('[data-round-id] small').textContent`),/30 Tage/,'Online rounds without an explicit date show the default deadline');
 await shot('assessment-rounds');
 // The existing store rejects duplicate titles. Keep both fields available for correction.
 await openCreate();await win.webContents.insertText('Runde A');
 await evaluate(`document.getElementById('assessment-round-deadline').value='${bounds.max}'`);
 await click('#assessment-create-round-btn');await until(`notify.getActive().some(n=>n.text.includes('existiert bereits'))`);
 assert.deepEqual(await evaluate(`['assessment-round-title','assessment-round-deadline'].map(id=>document.getElementById(id).value)`),['Runde A',bounds.max]);
 await click('#assessment-create-cancel');await cancelled();await evaluate('notify.clear()');
}
async function shot(name){win.webContents.invalidate();await pause(150);const out=path.join(__dirname,'../.ui-polish-smoke');fs.mkdirSync(out,{recursive:true});fs.writeFileSync(path.join(out,name+'.png'),(await win.webContents.capturePage()).toPNG());}
async function main(){
 await app.whenReady();require('../src/mainProcess');
 const storage=require('../src/storage'),book=new Excel.Workbook(),file=path.join(profile,'fixture.xlsx');
 for(const name of ['Klasse A','Klasse B','Klasse C','Klasse D']){const sheet=book.addWorksheet(name);sheet.getCell('A1').value='repetierer';sheet.getCell('A6').value='Anna Beispiel';sheet.getCell('A7').value='Max Beispiel';sheet.getCell('H6').value=1;sheet.getCell('H7').value=1;require('../src/jokerDates').migrateWorksheet(sheet);}
 await book.xlsx.writeFile(file);const workbookBytes=fs.readFileSync(file);storage.saveExcelFilePath(file);
 const token=require('../src/assessment/teacherCredentials').protectTeacherToken('rt_'+'a'.repeat(43),safeStorage);
 fs.writeFileSync(storage.getPaths().integrationEnvPath,`ASSESSMENT_API_URL=https://assessment-ui.invalid/app/services/repetierer/api\nASSESSMENT_TEACHER_TOKEN=${token}\n`);
 win=new BrowserWindow({width:1100,height:800,show:true,frame:false,webPreferences:{nodeIntegration:true,contextIsolation:false,offscreen:true,backgroundThrottling:false}});
 win.webContents.on('console-message',e=>{if(e.level==='error')errors.push(e.message);});
 await win.loadFile(path.join(__dirname,'../public/index.html'));await until(`document.querySelectorAll('#class-list button').length===4`);await pause(650);
 const sessionLayouts=await classLayouts('class-list');
 await showClasses();
 assert.deepEqual(await classLayouts('assessment-class-list'),sessionLayouts,'Assessment and session class choices use the same desktop geometry');
 await chooseClass('Klasse A');await checkCreate();
 assert.equal(online.size,1);const remote=[...online.values()][0];
 await click('[data-round-id]');await until(`!!document.getElementById('assessment-invitation-btn')`);await settle();
 assert.equal(await evaluate(visible(addButton)),false,'The plus is only available in the overview');
 await click('#assessment-invitation-btn');await until(`notify.getActive().some(n=>n.text==='Einladungslink kopiert.')`);const link=`https://assessment-ui.invalid/app/services/repetierer/?round=${remote.id}`;
 assert.equal(await clipboard.readText(),link,'Clipboard contains only the invitation URL');
 const logCopy=await evaluate(`require('electron').ipcRenderer.invoke('copy-log-text','Fixture log')`);assert.equal(logCopy.copied,true);assert.equal(await clipboard.readText(),'Fixture log','Log copying also uses the supported main-process clipboard');
assert.equal(await evaluate(`!!document.querySelector('[data-copy],.assessment-invitation textarea')`),false);
 await evaluate(`notify.clear()`);await click('[data-teacher-index="1"]');await until(`!!document.querySelector('.teacher-assessment')`);await settle();
 assert.match(await evaluate(`document.getElementById('assessment-heading').textContent`),/Max Beispiel/);
 await click('#teacher-previous-btn');await settle();assert.match(await evaluate(`document.getElementById('assessment-heading').textContent`),/Anna Beispiel/);
 await evaluate(`const first=document.querySelector('[data-teacher-criterion]');first.scrollIntoView({block:'center'});first.focus()`);win.webContents.sendInputEvent({type:'keyDown',keyCode:'End'});win.webContents.sendInputEvent({type:'keyUp',keyCode:'End'});
 await until(`document.querySelector('[data-teacher-criterion]').dataset.rated==='true'`);
 await click('.teacher-criterion-comment summary');await until(`document.querySelector('.teacher-criterion-comment').open`);await evaluate(`document.querySelector('[data-teacher-comment]').focus()`);await win.webContents.insertText('Entwurf bleibt erhalten');await until(`document.querySelector('[data-teacher-comment]').value==='Entwurf bleibt erhalten'`);
 await backTo('[data-teacher-index="0"]');await backTo(addButton);await backTo(classButton);
 await chooseClass('Klasse A');await click('[data-round-id]');await until(visible('[data-teacher-index="0"]'));await settle();
 await click('[data-teacher-index="0"]');await until(visible('.teacher-assessment'));await settle();
 assert.equal(await evaluate(`document.querySelector('[data-teacher-criterion]').value`),'5');assert.equal(await evaluate(`document.querySelector('[data-teacher-comment]').value`),'Entwurf bleibt erhalten','Back/overview navigation preserves drafts');
 const count=await evaluate(`document.querySelectorAll('[data-teacher-criterion]').length`);
 for(let i=1;i<count;i++){await evaluate(`(()=>{const e=document.querySelectorAll('[data-teacher-criterion]')[${i}];e.scrollIntoView({block:'center'});e.focus()})()`);await pause(60);win.webContents.sendInputEvent({type:'keyDown',keyCode:'End'});win.webContents.sendInputEvent({type:'keyUp',keyCode:'End'});}
 await until(`[...document.querySelectorAll('[data-teacher-criterion]')].every(e=>e.dataset.rated==='true')`);
 assert.match(await evaluate(`document.getElementById('teacher-grade-suggestion').textContent`),/4\.6/,'Negative criteria count in reverse');
 await evaluate(`document.getElementById('teacher-grade').focus();document.getElementById('teacher-grade').select()`);await win.webContents.insertText('5.2');
 await click('#teacher-save-btn');await settle();await until(`notify.getActive().some(n=>n.text.includes('gespeichert'))`);await click('#assessment-back-btn');await settle();
 const persisted=()=>Object.values(Object.values(JSON.parse(fs.readFileSync(storage.getPaths().assessmentPath,'utf8')).workbooks)[0].classes).find(c=>c.name==='Klasse A').rounds[0];
 assert.equal(Object.values(persisted().assessments).filter(a=>a.teacherAnswers).length,1);assert.equal(Object.values(persisted().assessments).find(a=>a.teacherAnswers).teacherGrade,5.2,'Manual grade survives real IPC/store');
 const response=name=>({responseId:crypto.randomUUID(),roundId:remote.id,timestamp:new Date().toISOString(),name,email:name.startsWith('Anna')?'anna@example.ch':'max@example.ch',answers:Object.fromEntries(remote.criteria.map(c=>[c.id,4]))});
 remote.responses.push(response('Anna Beispiel'));await evaluate(`notify.clear()`);await click('#assessment-sync-btn');await settle();assert.equal(persisted().externalResponses.length,1);
 await click('#assessment-close-round-btn');await until(`!!document.getElementById('assessment-reopen-round-btn')`);await settle();assert.equal(remote.closed,true);
 failReopen=true;await click('#assessment-reopen-round-btn');await until(`notify.getActive().some(n=>n.text.includes('unterstützt'))`);assert.equal(await evaluate(`document.getElementById('assessment-body').inert`),false,'API failures leave the page usable');assert.equal(remote.closed,true);
 failReopen=false;await evaluate(`notify.clear()`);await click('#assessment-reopen-round-btn');await until(`!!document.getElementById('assessment-close-round-btn')`);await settle();assert.equal(remote.closed,false);assert.equal(persisted().externalResponses.length,1);
 remote.responses.push(response('Max Beispiel'));await click('#assessment-sync-btn');await settle();assert.equal(persisted().externalResponses.length,2);
 await evaluate(`notify.clear()`);await click('#assessment-invitation-btn');await until(`notify.getActive().some(n=>n.text==='Einladungslink kopiert.')`);assert.equal(await clipboard.readText(),link,'Reopening keeps the same invitation URL');
 holdSync=true;await click('#assessment-sync-btn');await until(`document.getElementById('assessment-body').inert`);
 await click('#drawer-toggle');await pause(650);await click('#repetition-nav-btn');await until(`document.getElementById('assessment-view').classList.contains('update-hidden') && !document.getElementById('content').dataset.pageMotion`);
 assert.equal(typeof releaseSync,'function');holdSync=false;releaseSync();await pause(600);
 assert.equal(await evaluate(`document.getElementById('session-empty-view').checkVisibility()`),true,'A late sync result cannot replace the page after navigation');
 await showClasses();await chooseClass('Klasse A');
 await click('[data-round-id]');await settle();
 await evaluate(`notify.clear()`);
 for(const size of [[1100,800],[1440,900]]){win.setSize(...size);await pause(250);await evaluate(`document.getElementById('assessment-body').scrollTop=0`);await pause(180);assert.equal(await evaluate(`[...document.querySelectorAll('.assessment-metric')].every(e=>e.textContent.trim().length>0&&getComputedStyle(e).opacity!=='0')`),true,'Metrics remain readable');await shot('assessment-workflow-'+size[0]);}
 await backTo(addButton);await backTo(classButton);
 await chooseClass('Klasse B',true);assert.equal(await evaluate(`document.querySelectorAll('[data-round-id]').length`),0,'Rounds do not leak into another class');
 await backTo(classButton);await chooseClass('Klasse A');await click('[data-round-id]');await settle();assert.equal(await evaluate(`document.querySelectorAll('[data-teacher-index]').length`),2);
 assert.deepEqual(fs.readFileSync(file),workbookBytes,'Assessments do not modify Excel');assert.deepEqual(errors,[]);
 console.log('ASSESSMENT_WORKFLOW_UI_PASS: production IPC/store, session grid, keyboard class selection, bottom-right plus, modal focus/cancel/validation, single creation, URL-only clipboard, direct student navigation, class navigation draft/save, sync, close/reopen/error recovery, late response and desktop metrics');
}
const watchdog=setTimeout(()=>{console.error('Assessment workflow timeout');app.exit(1);},150000);
main().then(()=>{clearTimeout(watchdog);app.exit(0);}).catch(error=>{console.error(error);clearTimeout(watchdog);app.exit(1);});
