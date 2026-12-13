const fs=require('fs'),path=require('path'),os=require('os'),http=require('http');
const root=path.resolve(__dirname,'..');
(async()=>{const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mn-native-editor-'));let server;
try {
 let copies=[];let ready=false,closed=false,failSave=false,filesRevision=0,files=[],saves=[],revision=1,content='**Basis**',locked=false,mailRequests=[];
 const identity={mailNotesId:'note-A',messageId:'<native@example.invalid>',itemId:'stored-item',conversationId:'conv',mailboxAddress:'test@example.invalid',subject:'Editor-Test',senderName:'Test',senderAddress:'sender@example.invalid',mailDate:'2026-12-08T08:00:00Z'};
 const test=`
 localStorage.setItem("mailnotes-sticky-color","cream");
 const assert=(v,m)=>{if(!v)throw Error(m)};const pause=ms=>new Promise(r=>setTimeout(r,ms));
 const until=async(fn,label)=>{for(let i=0;i<100;i++){if(await fn())return;await pause(50)}throw Error(label)};
 window.addEventListener('load',async()=>{try{
 await until(async()=>{const r=await fetch('/test/state');return(await r.json()).ready},'native editor not ready');
 assert(!window.Office.context.requirements.isSetSupported('Mailbox','1.8'),'native mode uses adapter, not Office.js');
 const dialogOverlay=document.getElementById('cross-mailbox-open-confirm'),dialog=dialogOverlay.querySelector('.confirm-dialog');dialogOverlay.hidden=false;for(const width of [250,320]){dialog.style.width=width+'px';await pause(20);for(const button of dialog.querySelectorAll('button'))assert(button.scrollWidth<=button.clientWidth,'dialog button label overflows at '+width+'px');}dialog.style.width='';dialogOverlay.hidden=true;
 document.getElementById('note-markdown-view');
 assert(getComputedStyle(document.querySelector('.app-header')).display==='none','large mode hides taskpane navigation');
 assert(document.getElementById('note-markdown-view').querySelector('strong')?.textContent==='Basis','same rich preview renders saved text');
 assert(getComputedStyle(document.getElementById('native-editor-footer')).display==='none','empty Outlook editor footer must be removed');
 document.querySelector('#links-list a.link-open').click();await until(async()=>{const s=await(await fetch('/test/state')).json();return s.mailRequests.length===1},'native mail link not queued');const mailState=await(await fetch('/test/state')).json();assert(mailState.mailRequests[0]==='mailnotes:51cab944-0920-4f5e-a5e7-34672f3a01d1','native link preserves original target for Outlook');
 await until(()=>getComputedStyle(document.getElementById('native-editor-footer')).display==='none','handoff confirmation must time out and hide the footer');
 const closeAction=document.getElementById('btn-note-editor');
 assert(closeAction.parentElement.lastElementChild===closeAction,'large editor close must be rightmost');
 assert(closeAction.previousElementSibling.classList.contains('sticky-color-wrap'),'large editor color must be directly left of close');
 Array.from(document.querySelectorAll('.sticky-actions button')).find(b=>b.textContent==='Als Haftnotiz kopieren').click();await until(async()=>{return(await(await fetch('/test/state')).json()).copies.length===1},'copy button missing');const copyState=await(await fetch('/test/state')).json();assert(copyState.copies[0].color==='white','new copies must default to white');assert(copyState.copies[0].mailNotesId==='note-A'&&copyState.copies[0].editorSession==='session-token','copy must use saved source and native owner');
 const view=document.getElementById('note-markdown-view'),editor=document.getElementById('note-content');
 view.dispatchEvent(new MouseEvent('click',{bubbles:true,detail:1}));await pause(50);
 assert(!editor.hidden&&editor.contentEditable==='true','click opens inherited editor');
 editor.textContent='A  B';const spaces=document.createRange();spaces.setStart(editor.firstChild,1);spaces.setEnd(editor.firstChild,3);const selection=window.getSelection();selection.removeAllRanges();selection.addRange(spaces);document.dispatchEvent(new Event('selectionchange'));await until(()=>!document.getElementById('note-format-toolbar').hidden,'toolbar must show for selected spaces');selection.collapseToEnd();document.dispatchEvent(new Event('selectionchange'));await until(()=>document.getElementById('note-format-toolbar').hidden,'toolbar must hide for collapsed selection');
 editor.replaceChildren(document.createTextNode('A'),document.createTextNode(' '),document.createTextNode(' '),document.createTextNode('B'));const across=document.createRange();across.setStart(editor.childNodes[1],0);across.setEnd(editor.childNodes[2],1);selection.removeAllRanges();selection.addRange(across);document.dispatchEvent(new Event('selectionchange'));await until(()=>!document.getElementById('note-format-toolbar').hidden,'toolbar for spaces across nodes');document.querySelector('[data-md-block=rule]').click();assert(editor.textContent.includes('---')&&editor.textContent.includes('A  B'),'rule preserves text and works across DOM nodes');
 const nl=String.fromCharCode(10);editor.textContent=['A','  ','B'].join(nl);const blankLine=document.createRange();blankLine.setStart(editor.firstChild,2);blankLine.setEnd(editor.firstChild,4);selection.removeAllRanges();selection.addRange(blankLine);document.dispatchEvent(new Event('selectionchange'));await until(()=>!document.getElementById('note-format-toolbar').hidden,'toolbar for blank line');document.querySelector('[data-md-block=rule]').click();assert(editor.textContent===['A','','---','','B'].join(nl),'blank line becomes standalone rule without losing adjacent text');
 let editableMutations=0;const observer=new MutationObserver(records=>{editableMutations+=records.filter(r=>r.attributeName==='contenteditable').length});observer.observe(editor,{attributes:true});
 editor.textContent='Changed **text**';editor.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText'}));
 await until(async()=>{const s=await(await fetch('/test/state')).json();return s.saves.length>0},'autosave missing');
 let state=await(await fetch('/test/state')).json();assert(state.saves[0].editorSession==='session-token'&&state.content==='Changed **text**','save uses pinned native session');assert(!state.locked,'ordinary autosave stays open');await pause(100);assert(editableMutations===0,'ordinary autosave must not reset contenteditable during typing');observer.disconnect();
 await fetch('/test/drop',{method:'POST'});
 await until(()=>document.getElementById('file-links-list').textContent.includes('reference.pdf'),'native drop result missing');
 assert(editor.textContent==='Changed **text**','file refresh cannot overwrite unsaved editor text');
 await fetch('/test/fail',{method:'POST'});editor.textContent='Final text';editor.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText'}));
 document.getElementById('btn-note-editor').click();
 await until(()=>!document.getElementById('native-editor-discard').hidden,'failed close should offer retry/discard');
 state=await(await fetch('/test/state')).json();assert(!state.closed&&!state.locked,'failed close keeps window and note open');
 await fetch('/test/recover',{method:'POST'});document.getElementById('btn-note-editor').click();
 await until(async()=>{const s=await(await fetch('/test/state')).json();return s.closed},'successful close not acknowledged');
 state=await(await fetch('/test/state')).json();assert(state.content==='Final text'&&state.locked&&state.saves.some(s=>s.lockAfterSave===true),'final save inherits automatic lock before native close');
 document.getElementById('result').textContent='PASS real native editor page: Office-free bootstrap, rich preview/edit, pinned autosave, native file refresh, failed close and successful atomic auto-lock/close';
 }catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}});`;
 server=http.createServer(async(req,res)=>{
  const url=new URL(req.url,'http://localhost');let body='';for await(const chunk of req)body+=chunk;
  let input={};try{input=req.headers['content-type']?.includes('application/json')?JSON.parse(body||'{}'):Object.fromEntries(new URLSearchParams(body))}catch{}
  const reply=(data,status=200)=>{res.writeHead(status,{'Content-Type':'application/json'});res.end(JSON.stringify(data))};
  if(url.pathname==='/test/state')return reply({ready,closed,saves,content,locked,mailRequests,copies});
  if(url.pathname==='/test/drop'){filesRevision++;files=[{id:'f1',name:'reference.pdf',path:'/tmp/reference.pdf',platform:'macos',local:true}];return reply({ok:true})}
  if(url.pathname==='/test/fail'){failSave=true;return reply({ok:true})}if(url.pathname==='/test/recover'){failSave=false;return reply({ok:true})}
  if(url.pathname==='/editor/session')return reply({state:closed?'closed':'open',identity,filesRevision,ready,closeRequested:false,closeRevision:0,feedback:files.length?'1 Datei verknüpft.':'',editedBeforeOpen:false});
  if(url.pathname==='/editor/mail-link'){mailRequests.push(input.url);return reply({ok:true})}
  if(url.pathname==='/editor/ready'){ready=true;return reply({ok:true})}if(url.pathname==='/editor/close'){closed=true;return reply({ok:true})}
  if(url.pathname==='/sticky/create'){copies.push(input);return reply({ok:true,id:'new-copy'})}
  if(url.pathname==='/resolve')return reply({found:true,type:'mail',title:'Verknüpfte Testmail',itemId:'target-item',mailboxAddress:'test@example.invalid'});
  if(url.pathname==='/version')return reply({version:'1.4.2.0',debugEnabled:false,capabilities:{noteImages:true,noteWorkflow:true,fileLinks:true,noteVersions:true,iconAppearance:true,noteLock:true,noteAutoLock:true,nativeEditor:true,stickyNotes:true}});
  if(url.pathname==='/note'&&req.method==='POST'){
   if(req.headers['x-mailnotes-editor-session']!=='session-token')return reply({error:'missing_native_owner_header'},423);
   saves.push(input);if(failSave)return reply({error:'test_failure'},500);
   if(input.expectedRevision!==revision)return reply({error:'revision_conflict'},409);
   revision++;content=input.content;locked=input.lockAfterSave===true;return reply({saved:true,revision,mailNotesId:'note-A',isLocked:locked});
  }
  if(url.pathname==='/note')return reply({found:true,mailNotesId:'note-A',revision,content,links:'mailnotes:51cab944-0920-4f5e-a5e7-34672f3a01d1',isLocked:locked,isFavorite:false,images:[],reminderUtc:'',completedUtc:'',createdAt:'2026-12-08T08:00:00Z',modifiedAt:'2026-12-08T08:00:00Z'});
  if(url.pathname==='/note/lock/settings')return reply({enabled:true});
  if(url.pathname==='/appearance')return reply({iconStyle:'monochrome',updateAvailable:false});
  if(url.pathname==='/versioning')return reply({enabled:false,maxVersionsPerNote:50,retentionDays:365});
  if(url.pathname==='/filelinks')return reply({ok:true,files});if(url.pathname==='/filelinks/check')return reply({ok:true,available:true});
  if(['/note/tags','/note/persons','/tags','/persons','/backlinks'].includes(url.pathname))return reply([]);
  if(url.pathname==='/pendingopen')return reply({found:false});
  if(url.pathname==='/repairqueue/count')return reply({count:0});
  if(url.pathname==='/stats')return reply({notes:1,favorites:0,tags:0,persons:0,version:'1.4.2.0'});
  if(url.pathname==='/reminders/count')return reply({active:0,due:0,future:0,completed:0});
  if(url.pathname==='/mail/refresh')return reply({ok:true,mailNotesId:'note-A'});
  const file=path.resolve(root+'/dist','.'+url.pathname);
  if(file.startsWith(root+'/dist/')&&fs.existsSync(file)&&fs.statSync(file).isFile()){
   const type=file.endsWith('.html')?'text/html':file.endsWith('.js')?'application/javascript':file.endsWith('.css')?'text/css':'image/png';res.writeHead(200,{'Content-Type':type});
   let data=fs.readFileSync(file);if(file.endsWith('editor.html'))data=Buffer.from(data.toString().replace('</body>','<pre id="result">RUNNING</pre><script>'+test+'</script></body>'));
   return res.end(data);
  }
  reply({ok:true});
 });
 await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
 console.log(await require(root+'/scripts/run-browser-fixture.cjs')({chrome:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',url:'http://127.0.0.1:'+server.address().port+'/editor.html?nativeEditor=session-token',profile:path.join(temp,'profile'),complete:'PASS real native editor page',timeout:25000,screenshot:path.join(temp,'Native-Editor-Test.png')}));
} finally {if(server)await new Promise(r=>server.close(r));fs.rmSync(temp,{recursive:true,force:true})}
})().catch(e=>{console.error(e);process.exitCode=1});
