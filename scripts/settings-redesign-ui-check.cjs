const assert=require('node:assert/strict');
module.exports=async({win,evaluate,waitFor,shot,pause})=>{
 win.show();win.focus();await evaluate(`document.getElementById('settings-btn').click()`);await waitFor(`!document.getElementById('settings-view').classList.contains('update-hidden')&&!document.getElementById('content').dataset.pageMotion`);
 if(process.argv.includes('--empty-only')){
  win.webContents.send('settings-data',{probabilityDecreaseFactor:3,neverSelectedBoostFactor:3,wiggersRuleDurationMinutes:30},{},{},{filePath:'fixture.xlsx',className:'',classes:['Demo']});await pause(500);
  await evaluate(`document.getElementById('settings-class-tab').click();notify.clear();document.activeElement.blur()`);await pause(500);
  assert.equal(await evaluate(`document.getElementById('settings-class-rules').checkVisibility()`),false);
  assert.equal(await evaluate(`document.getElementById('settings-class-hint').checkVisibility()`),true);
  await shot('settings-redesign-no-class');console.log('SETTINGS_EMPTY_PASS');return;
 }
 const click=async cat=>{await evaluate(`document.querySelector('[data-category="${cat}"]').click()`);await pause(500);};
 // A primary action stays light in both themes (theme tokens must not shadow it).
 for(const theme of ['classic','midnight']){
  await evaluate(`document.documentElement.dataset.theme='${theme}'`);
  assert.ok(await evaluate(`(()=>{const ctx=document.createElement('canvas').getContext('2d');ctx.fillStyle=getComputedStyle(document.getElementById('ai-setup-btn')).backgroundColor;ctx.fillRect(0,0,1,1);return [...ctx.getImageData(0,0,1,1).data].slice(0,3).every(v=>v>210);})()`),'Primary is light in '+theme);
 }
 for(const size of [[1100,800],[1440,900],[960,720]]){
  win.setSize(...size);await pause(250);
  for(const theme of ['midnight','classic']){
   await evaluate(`document.documentElement.dataset.theme='${theme}'`);
   for(const cat of ['appearance','ai','integrations','cloud','repetition','homework']){
    await click(cat);
    const layout=await evaluate(`(()=>{const nav=document.getElementById('settings-navdock').getBoundingClientRect(),area=document.querySelector('.settings-scroll-area').getBoundingClientRect(),panel=document.querySelector('[data-settings-category="${cat}"]');return {nav:[nav.x,nav.y,nav.width,nav.height],right:area.right,bottom:area.bottom,overlap:nav.right>area.left,visible:panel.checkVisibility(),selected:document.querySelectorAll('[data-category][aria-selected=true]').length,className:document.getElementById('settings-class-select').value,matte:[...document.querySelectorAll('.action-button')].every(b=>!b.hasAttribute('data-glass'))};})()`);
    assert.equal(layout.visible,true);assert.equal(layout.overlap,false);assert.equal(layout.selected,1);assert.equal(layout.className,'Demo');assert.equal(layout.matte,true);
    assert.ok(await evaluate(`(()=>{const nav=document.getElementById('settings-navdock'),marker=nav.querySelector('.nav-selection').getBoundingClientRect(),b=nav.querySelector('[aria-selected=true]').getBoundingClientRect();return Math.abs(marker.y-b.y)<1&&Math.abs(marker.width-b.width)<1;})()`),'Marker aligns with selected navigation entry');assert.ok(layout.right<=size[0]&&layout.bottom<=size[1]);
    await shot(`settings-redesign-${cat}-${theme}-${size[0]}`);
   }
  }
 }
 await evaluate(`document.getElementById('settings-class-select').value='Demo B';document.getElementById('settings-class-select').dispatchEvent(new Event('change'))`);await waitFor(`getSettingsScopeContext().className==='Demo B'`);
 for(const cat of ['appearance','homework','cloud','repetition'])await click(cat);
 assert.equal(await evaluate(`document.getElementById('settings-class-select').value`),'Demo B');
 await evaluate(`document.getElementById('settings-class-select').value='Demo';document.getElementById('settings-class-select').dispatchEvent(new Event('change'))`);await waitFor(`getSettingsScopeContext().className==='Demo'`);
 await click('integrations');await evaluate(`document.getElementById('local-api-copy-btn').click()`);await waitFor(`notify.getActive().some(n=>n.text.includes('kopiert'))`);
 await click('cloud');await evaluate(`document.getElementById('integration-package-import-btn').click()`);await waitFor(`notify.getActive().some(n=>n.text.includes('importiert'))&&!document.getElementById('integration-package-export-btn').disabled`);
 await evaluate(`document.getElementById('integration-package-export-btn').click()`);await waitFor(`notify.getActive().some(n=>n.text.includes('gespeichert'))`);
 // Real native keyboard edits continue to send the same scoped live payload.
 const {ipcMain}=require('electron');const writes=[];const saved=(_e,p)=>writes.push(p);ipcMain.on('save-settings',saved);
 await click('repetition');await evaluate(`document.getElementById('probability-factor-setting').focus()`);
 win.webContents.sendInputEvent({type:'keyDown',keyCode:'Right'});win.webContents.sendInputEvent({type:'keyUp',keyCode:'Right'});await pause(150);
 assert.ok(writes.some(p=>p.className==='Demo'&&p.live&&p.probabilityDecreaseFactor===1.9));
 for(const cat of ['appearance','integrations','repetition','homework']){
  await click(cat);
  const id={appearance:'visual-effects-setting',integrations:'local-api-setting',repetition:'extra-joker-setting',homework:'homework-enabled-setting'}[cat];
  await evaluate(`document.getElementById('${id}').click()`);await pause(60);
 }
 assert.ok(writes.length>=5);ipcMain.removeListener('save-settings',saved);
 await click('cloud');await evaluate(`document.getElementById('smtp-mail-limit-setting').scrollIntoView({block:'center'});document.getElementById('smtp-mail-limit-setting').focus()`);
 win.webContents.sendInputEvent({type:'keyDown',keyCode:'Right'});win.webContents.sendInputEvent({type:'keyUp',keyCode:'Right'});await pause(100);
 let configured=true,local=true,removed=0;
 ipcMain.removeHandler('assessment:config-status');ipcMain.handle('assessment:config-status',()=>({ok:true,data:{configured}}));
 ipcMain.removeHandler('assessment:brevo-status');ipcMain.handle('assessment:brevo-status',()=>({ok:true,data:{configured:local,localConfigured:local,mode:'smtp'}}));
 ipcMain.handle('assessment:config-remove',()=>{configured=false;removed++;return {ok:true,data:{removed:true}};});
 ipcMain.handle('assessment:brevo-remove',()=>{local=false;removed++;return {ok:true,data:{removed:true}};});
 await evaluate(`document.getElementById('settings-btn').click()`);await waitFor(`document.getElementById('assessment-config-remove-btn').checkVisibility()`);
 await evaluate(`document.querySelector('.settings-scroll-area').scrollTop=1000`);await pause(200);await shot('settings-redesign-cloud-configured');
 for(const id of ['assessment-config-remove-btn','brevo-remove-btn']){await evaluate(`document.getElementById('${id}').click()`);await waitFor(`!document.getElementById('${id}').checkVisibility()`);}
 assert.equal(removed,2);
 await click('repetition');await evaluate(`document.querySelector('.settings-scroll-area').scrollTop=180`);await pause(200);
 const fixed=await evaluate(`(()=>{const r=document.getElementById('settings-navdock').getBoundingClientRect();return [r.x,r.y];})()`);
 await evaluate(`document.querySelector('.settings-scroll-area').scrollTop=0`);await pause(200);
 assert.deepEqual(await evaluate(`(()=>{const r=document.getElementById('settings-navdock').getBoundingClientRect();return [r.x,r.y];})()`),fixed);
 win.webContents.send('settings-data',{probabilityDecreaseFactor:3,neverSelectedBoostFactor:3,wiggersRuleDurationMinutes:30},{},{},{filePath:'fixture.xlsx',className:'',classes:['Demo']});await pause(200);
 assert.equal(await evaluate(`document.getElementById('settings-class-rules').checkVisibility()`),false);await evaluate(`notify.clear();document.activeElement.blur()`);await shot('settings-redesign-no-class');
 await evaluate(`document.getElementById('settings-back-btn').click()`);await waitFor(`!document.getElementById('content').dataset.pageMotion`);
 win.setSize(1100,800);
 for(const [name,title,content,buttons,danger] of [
 ['session','Session beenden?','Es wurde noch keine Repetition abgeschlossen.',['Fortsetzen','Beenden'],2],
 ['remove','KI-Integration entfernen?','Ollama, Modelle und deine Daten bleiben auf diesem Gerät erhalten.',['Abbrechen','Entfernen'],2],
 ['primary','Änderungen übernehmen?','Die Einstellungen werden für diese Klasse übernommen.',['Abbrechen','Übernehmen'],null],
 ['long','Noch eine Note speichern?','Die Note für Alexandra wurde noch nicht gespeichert.',['Note erfassen','Ohne Note beenden'],2]]){
  await evaluate(`window.testQuestion=window.askQuestion(${JSON.stringify({title,content,buttons,destructive:danger,highlight:2})});undefined`);await pause(500);
  assert.ok(await evaluate(`(()=>{const c=document.querySelector('#question-modal .modal-content'),b=document.getElementById('question-button1'),s=getComputedStyle(b),r=c.getBoundingClientRect();return Math.abs(r.width-390)<1&&parseFloat(s.minHeight)===42&&!b.dataset.glass&&getComputedStyle(c).padding==='26px';})()`));
  await shot('modal-redesign-'+name);
  win.webContents.sendInputEvent({type:'keyDown',keyCode:'Escape'});win.webContents.sendInputEvent({type:'keyUp',keyCode:'Escape'});assert.equal((await evaluate('testQuestion')).action,'cancel');
 }
 await win.webContents.debugger.sendCommand('Emulation.setEmulatedMedia',{features:[{name:'prefers-reduced-motion',value:'reduce'}]});
 await evaluate(`document.getElementById('settings-btn').click()`);await pause(250);await click('cloud');assert.equal(await evaluate(`repetiererKristall.clock.active.size`),0);
 console.log('SETTINGS_REDESIGN_PASS: 6 categories, 3 desktop sizes, 2 themes, native edits, preserved class, fixed dock, empty state, 4 modals, reduced motion');
};
