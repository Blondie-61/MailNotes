const fs=require('fs'),os=require('os'),path=require('path'),ts=require('typescript'),{pathToFileURL}=require('url');
const root=path.resolve(__dirname,'..');
(async()=>{const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mn-auto-lock-'));try{
 const source=fs.readFileSync(root+'/src/taskpane/noteAutoLock.ts','utf8').replace(/^import .*from "\.\.\/i18n";\r?\n/m, "").replace(/\bexport /g,'');
 const outlook=fs.readFileSync(root+'/src/taskpane/outlook.ts','utf8'),ast=ts.createSourceFile('outlook.ts',outlook,ts.ScriptTarget.Latest,true);
 const functions=ast.statements.filter(n=>ts.isFunctionDeclaration(n)&&['saveAndAutoLock','createNoteSaveSnapshot','isNoteEditActionTarget'].includes(n.name?.text)).map(n=>n.getText(ast)).join('\n');
 const tests=`
 const nativeEditorToken='';
 const assert=(v,m)=>{if(!v)throw Error(m)};const wait=()=>new Promise(r=>setTimeout(r,25));
 let enabled=false,saveOK=true,settingFail=false,held=false,release,holdSetting=false,releaseSetting,calls=[],saves=[],notices=[];
 let autoLockSaveRequested=false,autosaveRevision=0,autosavePendingSnapshot=null,autosaveSuppressed=false;
 let currentMailNotesId='A',loadedNoteIdentity={messageId:'mail-A'},itemChangeSequence=1,noteImageState={revision:1};
 let noteLock={locked:false,busy:false,paint:()=>{}};const noteHistory={sessionId:'s1'};
 let currentReminderUTC='',currentCompletedUTC='';const getEditorText=id=>id==='note-content'?'Changed text':'[]';
 let reentrantFinish;
 async function requestAutosave(){
   reentrantFinish=auto.finish();
   saves.push({snapshot:autosavePendingSnapshot,busy:noteLock.busy,flag:autoLockSaveRequested});
   if(held){held=false;await new Promise(r=>release=r);}
   if(saveOK)noteLock.locked=true;return saveOK;
 }
 window.fetch=async(url,options={})=>{
   calls.push({url,options});if(holdSetting&&!options.method){holdSetting=false;const old=enabled;await new Promise(r=>releaseSetting=r);return new Response(JSON.stringify({enabled:old}));}
   if(settingFail)return new Response('{}',{status:500});
   if(options.method==='POST')enabled=options.body.get('enabled')==='1';
   return new Response(JSON.stringify({enabled}));
 };
 let contextKey='A:1';const auto=new NoteAutoLockClient({url:'https://localhost:48571',context:()=>({key:contextKey,locked:noteLock.locked}),saveAndLock:()=>saveAndAutoLock(),notice:m=>notices.push(m)});
 (async()=>{try{
 assert(isNoteEditActionTarget(document.getElementById('note-action'))&&!isNoteEditActionTarget(document.getElementById('outside-note')),'note actions stay usable while leaving note finishes edit');
 auto.initialize();assert(document.getElementById('auto-lock-settings').hidden,'old agent hides opt-in');
 auto.setSupported(true);await wait();const input=document.getElementById('auto-lock-enabled');assert(!input.checked,'default off');
 auto.changed();await auto.finish();assert(saves.length===0,'disabled option never locks');
 holdSetting=true;const stale=auto.refresh();await wait();input.checked=true;input.dispatchEvent(new Event('change'));await wait();releaseSetting();await stale;
 assert(input.checked&&enabled,'opt-in persists and stale GET cannot undo it');
 const post=calls.find(c=>c.options.method==='POST');assert(post.options.headers['X-MailNotes-Lock']==='1','guarded settings POST');
 await auto.finish();assert(saves.length===0,'opening/enabling alone never locks');
 auto.changed();held=true;const first=auto.finish(),second=auto.finish();assert(first===second&&first===reentrantFinish,'blur/mail change and synchronous focus loss share one finish');await wait();
 assert(saves.length===1&&saves[0].busy&&saves[0].flag&&saves[0].snapshot.lockAfterSave===true&&saves[0].snapshot.content==='Changed text','final snapshot locks atomically with content and freezes editing');
 release();assert(await first,'final save confirmed');assert(noteLock.locked&&!noteLock.busy&&!autoLockSaveRequested,'successful save locks and releases busy flag');
 noteLock.locked=false;auto.unlocked();await auto.finish();assert(saves.length===2&&noteLock.locked,'explicit unlock relocks on leaving without text change');noteLock.locked=false;
 auto.open();auto.changed();saveOK=false;assert(!await auto.finish(),'failed save does not claim lock');assert(!noteLock.locked&&!noteLock.busy&&!autoLockSaveRequested,'failed save leaves editable');
 saveOK=true;await auto.finish();assert(noteLock.locked,'dirty failed save is retried on next finish');
 noteLock.locked=false;auto.open();auto.changed();contextKey='B:2';auto.open();await auto.finish();assert(!noteLock.locked,'mail switch does not inherit dirty intent');
 settingFail=true;input.checked=false;input.dispatchEvent(new Event('change'));await wait();assert(input.checked&&document.getElementById('auto-lock-status').textContent.includes('nicht gespeichert'),'failed setting change retains confirmed opt-in');
 settingFail=false;enabled=false;await auto.refresh();auto.changed();await auto.finish();assert(!noteLock.locked,'external INI opt-out respected');
 enabled=true;await auto.refresh();auto.open();auto.changed();window.dispatchEvent(new Event('pagehide'));await wait();assert(noteLock.locked,'pagehide final save carries automatic lock intent');
 document.getElementById('result').textContent='PASS automatic lock: opt-in persistence/stale replies, no-edit/unlock, atomic final snapshot, shared finish, failure/retry, mail change, external opt-out and pagehide';
 }catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();`;
 const js=ts.transpileModule(require("./i18n-test-source.cjs")+source+'\n'+functions+'\n'+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
 const file=path.join(temp,'test.html');fs.writeFileSync(file,'<!doctype html><meta charset="utf-8"><div id="auto-lock-settings" hidden><input type="checkbox" id="auto-lock-enabled"><div id="auto-lock-status"></div></div><section id="note-card"><button id="note-action">WVL</button></section><input id="outside-note"><pre id="result">RUNNING</pre><script>'+js+'</script>');
 console.log(await require(root+'/scripts/run-browser-fixture.cjs')({chrome:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',url:pathToFileURL(file).href,profile:path.join(temp,'profile'),complete:'PASS automatic lock'}));
}finally{fs.rmSync(temp,{recursive:true,force:true});}})().catch(e=>{console.error(e);process.exitCode=1;});
