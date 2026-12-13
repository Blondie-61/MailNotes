const fs=require('fs'),os=require('os'),path=require('path'),ts=require('typescript'),{pathToFileURL}=require('url');
const run=require('./run-browser-fixture.cjs');
(async()=>{const root=path.resolve(__dirname,'..'),temp=fs.mkdtempSync(path.join(os.tmpdir(),'mn-note-lock-'));
try {
 const source=fs.readFileSync(root+'/src/taskpane/noteLock.ts','utf8').replace(/^import .*from "\.\.\/i18n";\r?\n/m, "").replace(/\bexport /g,'');
 const outlook=fs.readFileSync(root+'/src/taskpane/outlook.ts','utf8'),ast=ts.createSourceFile('outlook.ts',outlook,ts.ScriptTarget.Latest,true);
 const paint=ast.statements.find(n=>ts.isFunctionDeclaration(n)&&n.name?.text==='paintNoteLock').getText(ast);
 const status=ast.statements.find(n=>ts.isFunctionDeclaration(n)&&n.name?.text==='setAutosaveStatus').getText(ast);
 const tests=`
 const assert=(v,m)=>{if(!v)throw Error(m)};
 const wait=()=>new Promise(r=>setTimeout(r,25));
 let context={mailNotesId:'A',revision:1,key:'A:1'},flushOK=true,fail=false,hold=false,release,posts=[],notices=[],applied=0;
 let noteMarkdownEditing=false,autosaveStatusClearTimer;const setText=(id,text)=>{document.getElementById(id).textContent=text};
 const closeNoteAutocomplete=()=>{},updateFavoriteButton=()=>{},updateNoteWorkflowUI=()=>{},renderNoteMarkdownView=()=>{},showNoteMarkdownView=()=>{noteMarkdownEditing=false};
 localStorage.removeItem('mailnotes-edit-lock-notice-v1');
 window.fetch=async(url,options)=>{
   const values=Object.fromEntries(options.body);posts.push(values);
   if(hold){hold=false;await new Promise(r=>release=r);}
   if(fail)return new Response('{}',{status:409});
   return new Response(JSON.stringify({locked:values.locked==='true',revision:Number(values.expectedRevision)+1}));
 };
 const noteLock=new NoteLockClient({url:'https://localhost:48571',context:()=>context,
   flush:async()=>{if(flushOK)context.revision++;return flushOK},paint:()=>paintNoteLock(),
   apply:(locked,revision)=>{context.revision=revision;applied++},notice:m=>notices.push(m)});
 (async()=>{try{
 noteLock.initialize();const button=document.getElementById('btn-note-lock');assert(button.hidden,'old agent hides lock');
 noteLock.setSupported(true);assert(!button.hidden&&!button.disabled,'capability shows unlocked action');
 button.click();await wait();assert(document.querySelector('dialog')?.textContent.includes('nicht verschlüsselt'),'first lock explains limits');
 document.querySelector('dialog button').click();await wait();assert(!noteLock.locked&&!noteLock.busy&&!posts.length,'cancel does not lock or send');
 button.click();await wait();document.querySelectorAll('dialog button')[1].click();await wait();
 assert(noteLock.locked&&context.revision===3&&posts[0].expectedRevision==='2','flush completes before locking at new revision');
 assert(button.getAttribute('aria-pressed')==='true'&&button.title==='Notiz entsperren','closed state accessible');
 assert(document.getElementById('note-content').contentEditable==='false'&&document.getElementById('note-links').readOnly&&document.getElementById('btn-add-link').disabled,'editing and link input frozen');
 assert(document.getElementById('remove-link').disabled&&!document.getElementById('copy-link').disabled,'link removal disabled; copy remains available');
 button.click();await wait();assert(!noteLock.locked&&!document.getElementById('btn-add-link').disabled,'unlock enables editing');
 flushOK=false;button.click();await wait();assert(!noteLock.locked&&!noteLock.busy&&posts.length===2&&!document.querySelector('dialog'),'failed flush never locks; acknowledged hint shown once');
 flushOK=true;fail=true;button.click();await wait();assert(!noteLock.locked&&!noteLock.busy&&notices.at(-1).includes('inzwischen'),'conflict leaves unlocked editor and explains');
 fail=false;hold=true;button.click();await wait();const before=applied;context={mailNotesId:'B',revision:7,key:'B:2'};release();await wait();assert(applied===before&&!noteLock.locked,'late lock response cannot lock different displayed note');
 noteLock.setLocked(true);noteMarkdownEditing=true;noteLock.paint();assert(!noteMarkdownEditing,'locked note returns to preview');
 setAutosaveStatus('Notiz entsperrt',20);await new Promise(r=>setTimeout(r,45));assert(document.getElementById('autosave-status').textContent==='','success status fades');setAutosaveStatus('Notiz gesperrt',20);setAutosaveStatus('Speichern fehlgeschlagen');await new Promise(r=>setTimeout(r,45));assert(document.getElementById('autosave-status').textContent==='Speichern fehlgeschlagen','old success timer cannot clear newer error');
 document.getElementById('result').textContent='PASS note lock: first-use notice/cancel, flushed revision, readonly/copy, unlock, failed flush, conflict and mail-switch race';
 }catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();`;
 const js=ts.transpileModule(require("./i18n-test-source.cjs")+source+'\n'+paint+'\n'+status+'\n'+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
 const file=path.join(temp,'test.html');fs.writeFileSync(file,'<!doctype html><meta charset="utf-8"><button id="btn-note-lock" hidden></button><div id="note-content" contenteditable="true"></div><textarea id="note-links"></textarea><input id="link-input"><button id="btn-add-link"></button><div id="links-list"><button class="link-action" id="remove-link"><span class="icon-delete">×</span></button><button class="link-action" id="copy-link">Copy</button></div><div id="note-format-toolbar"></div><div id="autosave-status"></div><pre id="result">RUNNING</pre><script>'+js+'</script>');
 console.log(await run({chrome:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',url:pathToFileURL(file).href,profile:path.join(temp,'profile'),complete:'PASS note lock'}));
} finally {fs.rmSync(temp,{recursive:true,force:true})}
})().catch(e=>{console.error(e);process.exitCode=1});
