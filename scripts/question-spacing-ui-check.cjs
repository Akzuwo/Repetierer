const assert=require('node:assert/strict');
module.exports=async({win,evaluate,waitFor,shot,pause})=>{
 win.showInactive();
 for(const size of [[1100,800],[1440,900]]){
  win.setSize(...size);await pause(100);
  await evaluate(`window.spacingQuestion=window.askQuestion({title:'Session beenden?',content:'Es wurde noch keine Repetition abgeschlossen.',buttons:['Fortsetzen','Beenden'],highlight:1,destructive:2});undefined`);
  await waitFor(`document.getElementById('question-modal').classList.contains('modal-open')`);await pause(500);
  const spacing=await evaluate(`(()=>{const card=document.querySelector('#question-modal .modal-content'),title=document.getElementById('question-title'),text=document.getElementById('question-content'),a=document.getElementById('question-button1'),b=document.getElementById('question-button2'),r=card.getBoundingClientRect(),t=title.getBoundingClientRect(),p=text.getBoundingClientRect(),x=a.getBoundingClientRect();return {width:r.width,padding:getComputedStyle(card).padding,titleGap:p.top-t.bottom,actionGap:x.top-p.bottom,height:x.height,radius:parseFloat(getComputedStyle(a).borderRadius),glass:card.dataset.glass,matte:![a,b].some(e=>e.dataset.glass),primary:getComputedStyle(a).backgroundColor,danger:getComputedStyle(b).backgroundColor,filter:getComputedStyle(a).backdropFilter};})()`);
  assert.equal(spacing.width,390);assert.equal(spacing.padding,'26px');assert.ok(Math.abs(spacing.titleGap-10)<1);assert.ok(Math.abs(spacing.actionGap-34)<1);assert.equal(spacing.height,42);assert.equal(spacing.radius,10);assert.equal(spacing.glass,'panel');assert.ok(spacing.matte);assert.notEqual(spacing.primary,spacing.danger);assert.equal(spacing.filter,'none');
  await shot('question-spacing-'+size[0]);
  const point=await evaluate(`(()=>{const r=document.getElementById('question-button1').getBoundingClientRect();return {x:Math.round(r.x+r.width/2),y:Math.round(r.y+r.height/2)}})()`);
  win.webContents.sendInputEvent({type:'mouseDown',button:'left',clickCount:1,...point});win.webContents.sendInputEvent({type:'mouseUp',button:'left',clickCount:1,...point});assert.equal((await evaluate('spacingQuestion')).action,'button1');await pause(100);
 }
 await evaluate(`window.fallbackQuestion=window.askQuestion({title:'Änderungen verwerfen?',content:'Die Eingaben wurden noch nicht gespeichert.',buttons:['Zurück','Verwerfen'],highlight:1,destructive:2});undefined`);await pause(500);
 await evaluate(`window.repetiererKristall.renderer.gl.getExtension('WEBGL_lose_context').loseContext()`);await waitFor(`document.documentElement.dataset.renderer==='css'`);await pause(200);await shot('question-buttons-fallback');
 assert.ok(await evaluate(`getComputedStyle(document.getElementById('question-button1')).backgroundColor!=='rgba(0, 0, 0, 0)'`));
 await evaluate(`document.getElementById('question-button1').click()`);await evaluate('fallbackQuestion');
 console.log('QUESTION_GLASS_PASS: compact geometry, shared glass container, matte semantic actions, native activation, CSS fallback');
};
