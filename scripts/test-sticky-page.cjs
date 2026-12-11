const fs=require('fs'),path=require('path'),os=require('os'),http=require('http');
const root=path.resolve(__dirname,'..');
(async()=>{const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mn-native-editor-'));let server;
try {
 let opacity=100,ghost=false,appearanceWhileExpanded=false;let popupExpanded=false,popupCalls=[];let images=new Map(),imagePickerCalls=0;let inventoryClosed=false,titleAccess=true;let policy={context:{enabled:false,foregroundOnly:true,appId:'',appName:'',titleContains:''},reminderUtc:'',reminderNotifiedUtc:''};let deleted=false,collapsed=false,drags=0,color='mint',topmost=false,originalWrites=0;let ready=false,closed=false,failSave=false,filesRevision=0,files=[],saves=[],revision=1,content='**Basis**',locked=false,mailRequests=[];
 const identity={mailNotesId:'note-A',messageId:'<native@example.invalid>',itemId:'stored-item',conversationId:'conv',mailboxAddress:'test@example.invalid',subject:'Editor-Test',senderName:'Test',senderAddress:'sender@example.invalid',mailDate:'2026-12-08T08:00:00Z'};
 const test=`
 const appearanceMode=${Boolean(process.env.MN_STICKY_APPEARANCE_TEST)};
 const imageMode=${Boolean(process.env.MN_STICKY_IMAGES_TEST)};
 const policyMode=${Boolean(process.env.MN_STICKY_POLICIES_TEST)};
 const deleteMode=${Boolean(process.env.MN_STICKY_DELETE_TEST)};
 const assert=(v,m)=>{if(!v)throw Error(m)};const pause=ms=>new Promise(r=>setTimeout(r,ms));
 const until=async(fn,label)=>{for(let i=0;i<120;i++){if(await fn())return;await pause(50)}throw Error(label)};
 window.addEventListener('load',async()=>{try{
 await until(async()=>{return(await(await fetch('/test/state')).json()).ready},'sticky not ready');
 assert(document.documentElement.classList.contains('desktop-sticky'),'sticky appearance missing');
 await until(()=>document.getElementById('file-links-list').textContent.includes('Reference.pdf'),'copied file link not displayed');
 const header=document.querySelector('.note-title-row'),actions=document.querySelector('.sticky-actions');
 // A wake starts with an empty footer; autosave must not shrink the paper later.
 const footer=document.getElementById('native-editor-footer'),saveStatus=document.getElementById('autosave-status'),feedback=document.getElementById('native-editor-feedback');
 saveStatus.textContent='';feedback.textContent='';await pause(30);
 const paper=document.querySelector('.note-editor-wrap'),paperBefore=paper.getBoundingClientRect();
 saveStatus.textContent='Gespeichert';await pause(30);
 assert(Math.abs(paper.getBoundingClientRect().height-paperBefore.height)<0.5,'autosave status must not shrink the note after wake');
 assert(Math.abs(paper.getBoundingClientRect().width-paperBefore.width)<0.5,'autosave status must not reflow note width');
 saveStatus.textContent='';feedback.textContent='An Outlook übergeben.';await pause(30);
 assert(Math.abs(paper.getBoundingClientRect().height-paperBefore.height)<0.5,'single-line native feedback must not resize the note');
 feedback.textContent='';

 if(appearanceMode){
   const current=async()=>await(await fetch('/test/state')).json();
   const open=()=>document.querySelector('[aria-label="Deckkraft & Ghostmode"]').click();
   open();await until(()=>document.querySelector('[data-appearance=opacity]'),'appearance dialog missing');
   assert(document.querySelector('[data-appearance=opacity]').value==='100','default opacity must be 100');
   assert(document.querySelector('[data-appearance=opacity]').options.length===10,'ten opacity steps required');
   document.querySelector('[data-appearance=opacity]').value='40';document.querySelector('[data-appearance=ghost]').checked=true;
   Array.from(document.querySelectorAll('dialog button')).find(b=>b.textContent==='Übernehmen').click();
   await until(async()=>{const s=await current();return s.opacity===40&&s.ghost},'appearance not saved');
   assert(!(await current()).appearanceWhileExpanded,'ghost must activate only after popup size is restored');
   assert(!(await current()).originalWrites,'appearance must never change original note');
   await fetch('/test/ghost-recover',{method:'POST'});open();await until(()=>document.querySelector('[data-appearance=opacity]'),'reopened appearance missing');
   assert(document.querySelector('[data-appearance=opacity]').value==='40','menu recovery must retain opacity');
   assert(!document.querySelector('[data-appearance=ghost]').checked,'recovered note must be interactive');
   document.querySelector('[data-appearance=opacity]').value='10';Array.from(document.querySelectorAll('dialog button')).find(b=>b.textContent==='Abbrechen').click();
   await until(()=>!document.querySelector('dialog[open]'),'cancel must close');assert((await current()).opacity===40,'cancel must not change opacity');
   if (${Boolean(process.env.MN_APPEARANCE_PREVIEW)}) { await until(()=>!document.querySelector('[aria-label="Deckkraft & Ghostmode"]').disabled,'appearance button still busy');open();await until(()=>document.querySelector('[data-appearance=opacity]'),'preview missing'); }
   document.getElementById('result').textContent='PASS sticky appearance: defaults, ten steps, save/cancel and restored popup before ghost';return;
 }
 if(imageMode){
   const canvas=document.createElement('canvas');canvas.width=2;canvas.height=2;const data64=canvas.toDataURL('image/png').split(',')[1];
   const file=()=>new File([Uint8Array.from(atob(data64),c=>c.charCodeAt(0))],'test.png',{type:'image/png'});
   const current=async()=>await(await fetch('/test/state')).json();
   const waitImages=async count=>until(async()=>Object.keys((await current()).images).length===count,'image not saved: '+count);
   const editor=document.getElementById('note-content');
   const clip=new DataTransfer();clip.items.add(file());document.getElementById('note-markdown-view').dispatchEvent(new ClipboardEvent('paste',{clipboardData:clip,bubbles:true,cancelable:true}));
   await waitImages(1);
   const drop=new DataTransfer();drop.items.add(file());editor.dispatchEvent(new DragEvent('drop',{dataTransfer:drop,bubbles:true,cancelable:true}));await waitImages(2);
   const insertion=document.createTextNode(' ');editor.appendChild(insertion);editor.dispatchEvent(new Event('input',{bubbles:true}));
   const range=document.createRange();range.selectNodeContents(insertion);const sel=getSelection();sel.removeAllRanges();sel.addRange(range);document.dispatchEvent(new Event('selectionchange'));
   await pause(80);document.querySelector('[data-md-image]').click();await until(()=>document.getElementById('note-image-dialog'),'image dialog missing');
   Array.from(document.querySelectorAll('#note-image-dialog button')).find(b=>b.textContent.includes('Bilddatei')).click();
   await until(async()=>(await current()).imagePickerCalls===1,'native file picker must be requested');
   sel.removeAllRanges();
   document.dispatchEvent(new CustomEvent('mailnotes-native-image',{detail:{mediaType:'image/png',name:'selected.png',dataBase64:data64}}));
   await until(()=>!document.getElementById('note-image-dialog'),'selected image must finish dialog');await waitImages(3);
   // Native clipboard/drop delivery uses the same independent insertion path.
   document.dispatchEvent(new CustomEvent('mailnotes-native-image',{detail:{mediaType:'image/png',name:'clipboard.png',dataBase64:data64}}));await waitImages(4);
   editor.blur();await pause(150);
   await until(()=>document.querySelectorAll('#note-markdown-view img').length===4 && Array.from(document.querySelectorAll('#note-markdown-view img')).every(img=>img.complete&&img.naturalWidth>0),'saved sticky image previews must load from independent image endpoint');
   const refs=(await current()).content.match(/mailnotes-image:/g)||[];assert(refs.length===4,'all inserted image references must persist');
   assert((await current()).originalWrites===0,'desktop image save must not touch source note');
   document.getElementById('result').textContent='PASS sticky images: paste, drop, native picker and clipboard independently saved';return;
 }

 if(policyMode){
   await fetch('/test/deny-access',{method:'POST'});
   document.querySelector('[aria-label="An ein Fenster koppeln"]').click();
   await until(()=>document.querySelector('.sticky-policy-dialog'),'context dialog missing');
   await until(()=>!document.querySelector('.sticky-policy-permission').hidden,'permission panel missing');
   Array.from(document.querySelectorAll('.sticky-policy-dialog button')).find(b=>b.textContent==='Freigeben').click();
   await until(()=>document.querySelector('.sticky-policy-error')?.textContent.includes('Gerätesteuerung'),'permission guidance missing');
   await fetch('/test/grant-access',{method:'POST'});
   Array.from(document.querySelectorAll('.sticky-policy-dialog button')).find(b=>b.textContent==='Aktualisieren').click();
   await until(()=>document.querySelector('.sticky-policy-permission').hidden && document.querySelector('.sticky-policy-error').hidden,'permission guidance must disappear after access succeeds');
   const picker=document.querySelector('.sticky-window-dialog'),windowList=document.querySelector('.sticky-window-list');
   const naturalHeight=windowList.getBoundingClientRect().height;
   assert(Math.abs(picker.getBoundingClientRect().height-(innerHeight-24))<2,'picker must fill available host height');
   picker.style.maxHeight='none';picker.style.height='1100px';picker.style.width='640px';await pause(50);
   assert(windowList.getBoundingClientRect().height>naturalHeight+250 && windowList.getBoundingClientRect().height>330,'window list must grow beyond former fixed cap');
   const largeWidth=windowList.getBoundingClientRect().width;picker.style.width='400px';picker.style.height='700px';await pause(50);
   assert(windowList.getBoundingClientRect().width<largeWidth-150,'window list must follow host width');
   assert(document.querySelector('.sticky-policy-actions').getBoundingClientRect().bottom<picker.getBoundingClientRect().bottom,'actions must stay inside resized picker');
   picker.style.maxHeight='';picker.style.height='';picker.style.width='';
   document.querySelector('[data-policy=enabled]').checked=true;
   await until(()=>document.querySelectorAll('[data-window-key]').length>=3,'window inventory missing');
   assert(document.querySelectorAll('.sticky-window-group').length===2,'inventory must group windows by app');
   const choices=Array.from(document.querySelectorAll('[data-window-key]'));
   choices.find(b=>b.closest('label').textContent.includes('/Projects/One')).click();
   choices.find(b=>b.closest('label').textContent.includes('Other document')).click();
   assert(document.querySelector('.sticky-window-status').textContent.includes('2 ausgewählt'),'multi-selection count');
   document.querySelector('[data-policy=foreground]').checked=false;
   Array.from(document.querySelectorAll('.sticky-policy-dialog button')).find(b=>b.textContent==='Speichern').click();
   await until(()=>!document.querySelector('.sticky-policy-dialog'),'context save did not close dialog');
   await until(async()=>!(await(await fetch('/test/state')).json()).popupExpanded,'dialog close must restore original window size');
   let p=(await(await fetch('/test/state')).json()).policy;
   assert(p.context.enabled&&p.context.targets.length===2&&!p.context.foregroundOnly,'multi-target background rule not saved');
   assert(p.context.targets.some(t=>t.path==='/Projects/One')&&p.context.targets.some(t=>t.title==='Other document'),'path and title targets must persist');
   await fetch('/test/window-closed',{method:'POST'});
   document.querySelector('[aria-label="Fensterzuordnung ändern"]').click();
   await until(()=>document.querySelector('.sticky-window-unavailable'),'closed target must remain listed');
   assert(document.querySelectorAll('[data-window-key]:checked').length===2,'closed target must retain selection');
   document.querySelector('input[aria-label="Fenster suchen"]').value='Other';document.querySelector('input[aria-label="Fenster suchen"]').dispatchEvent(new Event('input'));
   assert(document.querySelectorAll('.sticky-window-item').length===1,'search must filter window inventory');
   Array.from(document.querySelectorAll('.sticky-policy-dialog button')).find(b=>b.textContent==='Abbrechen').click();
   await until(()=>!document.querySelector('.sticky-policy-dialog'),'window picker cancel');
   await until(()=>!document.querySelector('[aria-label="Fensterzuordnung ändern"]').disabled,'window picker must release action');
   document.querySelector('[aria-label="Erinnerung einstellen"]').click();
   await until(()=>document.querySelector('[data-snooze]'),'reminder dialog missing');
   assert(document.querySelectorAll('[data-snooze]').length===3,'INI presets must be used instead of hardcoded defaults');
   document.querySelector('[data-snooze="15"]').click();
   await until(()=>!document.querySelector('.sticky-policy-dialog'),'snooze save did not close dialog');
   p=(await(await fetch('/test/state')).json()).policy;
   assert(Date.parse(p.reminderUtc)>Date.now()+14*60000,'15-minute snooze not saved relative to now');
   assert(!document.querySelector('.sticky-policy-status').hidden,'scheduled reminder status missing');
   document.querySelector('[aria-label="Erinnerung ändern"]').click();
   await until(()=>document.querySelector('[data-policy=date]'),'reminder edit missing');
   await fetch('/test/change-policy',{method:'POST'});
   document.querySelector('[data-snooze="5"]').click();
   await until(()=>document.querySelector('.sticky-policy-error')?.textContent.includes('changed'),'stale reminder save not rejected');
   assert(document.querySelector('.sticky-policy-dialog'),'failed save must keep dialog');
   document.querySelector('.sticky-policy-dialog').dispatchEvent(new Event('cancel',{cancelable:true}));
   await until(()=>!document.querySelector('.sticky-policy-clock').disabled,'cancelled reminder must release action');
   document.querySelector('.sticky-policy-clock').click();await until(()=>document.querySelector('[data-policy=date]'),'reopen reminder');
   Array.from(document.querySelectorAll('.sticky-policy-dialog button')).find(b=>b.textContent==='Entfernen').click();
   await until(()=>!document.querySelector('.sticky-policy-dialog'),'reminder removal did not finish');
   assert((await(await fetch('/test/state')).json()).policy.reminderUtc==='','reminder removal missing');
   await until(()=>!document.querySelector('.sticky-policy-clock').disabled,'removed reminder must release action');
   document.querySelector('.sticky-policy-clock').click();await until(()=>document.querySelector('[data-policy=date]'),'date reminder dialog');
   const typedDate=document.querySelector('[data-policy=date]');const futureDate=new Date(Date.now()+30*60000);
   typedDate.value=new Date(futureDate.getTime()-futureDate.getTimezoneOffset()*60000).toISOString().slice(0,16);
   const expectedDate=new Date(typedDate.value).toISOString();
   typedDate.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
   await until(()=>!document.querySelector('.sticky-policy-dialog'),'ENTER must save and finish date reminder');
   assert((await(await fetch('/test/state')).json()).policy.reminderUtc===expectedDate,'ENTER must submit the keyboard-entered date and time');

 }

 assert(header.contains(actions),'actions must share subject row');
 assert(getComputedStyle(document.body).overflowY==='hidden','outer scrollbar must be absent');
 assert(document.getElementById('note-markdown-view').getBoundingClientRect().height>100,'scrolling note content has no space');
 assert(actions.querySelector('button[aria-label="Mail öffnen"]').querySelector('svg'),'mail action must be an icon with hint');
 assert(actions.lastElementChild.classList.contains('sticky-color-wrap'),'color must be at far right');
 assert(document.getElementById('file-links-list').getBoundingClientRect().bottom<=document.getElementById('native-editor-footer').getBoundingClientRect().top+1,'footer overlaps copied file link');

 assert(document.getElementById('note-markdown-view').querySelector('strong')?.textContent==='Basis','copied rich text missing');
 assert(!actions.querySelector('[aria-label*=Löschen]'),'permanent deletion must not be in note header');
 const preview=document.getElementById('note-markdown-view');
 document.dispatchEvent(new Event('mailnotes-select-all'));
 assert(window.getSelection().toString()==='Basis','Cmd+A must select note text only');window.getSelection().removeAllRanges();
 header.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,button:0,pointerId:7,clientX:10,clientY:10}));
 document.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,pointerId:7}));await pause(100);
 assert((await(await fetch('/test/state')).json()).drags===0,'click must not begin native drag');
 header.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 await until(async()=>{return(await(await fetch('/test/state')).json()).collapsed},'header doubleclick must fold');
 assert(document.documentElement.classList.contains('sticky-collapsed'),'folded appearance');await pause(1200);
 header.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 await until(async()=>{return !(await(await fetch('/test/state')).json()).collapsed},'second doubleclick must expand');

 await pause(700);header.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 await until(async()=>{return(await(await fetch('/test/state')).json()).collapsed},'fold for color selection');
 document.querySelector('.sticky-color-button').click();
 await until(()=>!document.querySelector('.sticky-palette').hidden,'folded color palette must become accessible');
 assert(!(await(await fetch('/test/state')).json()).collapsed,'paper must expand for palette');
 document.querySelector('[data-color=violet]')?.click();document.querySelector('[data-color=lavender]').click();
 await until(async()=>{const s=await(await fetch('/test/state')).json();return s.color==='lavender'&&s.collapsed&&document.querySelector('.sticky-palette').hidden},'color choice must restore folded paper');
 document.querySelector('.sticky-color-button').click();await until(()=>!document.querySelector('.sticky-palette').hidden,'reopen folded palette');
 document.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
 await until(async()=>{return(await(await fetch('/test/state')).json()).collapsed&&document.querySelector('.sticky-palette').hidden},'Escape must restore folded paper');assert(!(await(await fetch('/test/state')).json()).closed,'Escape must close only the palette');
 await pause(700);header.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
 await until(async()=>{return !(await(await fetch('/test/state')).json()).collapsed},'expand after color test');
 header.dispatchEvent(new PointerEvent('pointerdown',{bubbles:true,button:0,pointerId:8,clientX:10,clientY:10}));
 document.dispatchEvent(new PointerEvent('pointermove',{bubbles:true,pointerId:8,clientX:20,clientY:20}));
 document.dispatchEvent(new PointerEvent('pointerup',{bubbles:true,pointerId:8}));
 await until(async()=>{return(await(await fetch('/test/state')).json()).drags===1},'moving header must drag');

 document.querySelector('.sticky-color-button').click();document.querySelector('[data-color=blue]').click();
 await until(async()=>{return(await(await fetch('/test/state')).json()).color==='blue'},'color not persisted');
 document.querySelector('[aria-label="Immer im Vordergrund"]').click();
 await until(async()=>{return(await(await fetch('/test/state')).json()).topmost},'pin not persisted');
 assert(getComputedStyle(document.querySelector('.sticky-pin svg path')).fill===getComputedStyle(document.querySelector('.sticky-pin')).color,'active pin must be filled');
 document.getElementById('note-markdown-view').dispatchEvent(new MouseEvent('click',{bubbles:true,detail:1}));
 const editor=document.getElementById('note-content');editor.textContent=Array.from({length:80},(_,i)=>'Zeile '+i).join(String.fromCharCode(10));editor.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText'}));await until(async()=>{return(await(await fetch('/test/state')).json()).content.startsWith('Zeile 0')},'long note autosave missing');assert(editor.scrollHeight>editor.clientHeight,'long note must remain scrollable');editor.scrollTop=editor.scrollHeight;assert(editor.scrollTop>0,'hidden scrollbar must not prevent scrolling');editor.textContent='Independent **copy**';editor.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText'}));
 await until(async()=>{return(await(await fetch('/test/state')).json()).content==='Independent **copy**'},'independent autosave missing');
 const state=await(await fetch('/test/state')).json();assert(!state.originalWrites,'sticky save touched original endpoint');
 assert(!state.locked,'sticky inherits no workflow lock');
 document.querySelector('[aria-label="Mail öffnen"]').click();
 await until(async()=>{return(await(await fetch('/test/state')).json()).mailRequests.length===1},'source mail relay missing');
 const close=document.querySelector('.sticky-actions button[aria-label^="Schließen"]');
 close.dispatchEvent(new MouseEvent('click',{bubbles:true,ctrlKey:true}));
 await until(()=>!document.getElementById('note-delete-confirm').hidden,'Ctrl+click needs confirmation');
 assert(!(await(await fetch('/test/state')).json()).deleted,'confirmation must precede deletion');
 document.getElementById('btn-note-delete-cancel').click();await until(()=>!close.disabled,'cancel releases close button');
 assert(!(await(await fetch('/test/state')).json()).closed,'cancel must not close note');
 if(deleteMode){
   header.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
   await until(async()=>{return(await(await fetch('/test/state')).json()).collapsed},'fold before delete');
   const event=new MouseEvent('contextmenu',{bubbles:true,cancelable:true,ctrlKey:true});close.dispatchEvent(event);
   assert(event.defaultPrevented,'Mac Control-click must suppress context menu');
   await until(()=>!document.getElementById('note-delete-confirm').hidden,'Mac Control-click needs confirmation');
   assert(!document.documentElement.classList.contains('sticky-collapsed'),'folded paper must expand for confirmation');
   document.getElementById('btn-note-delete-confirm').click();
   await until(async()=>{return(await(await fetch('/test/state')).json()).deleted},'confirmed Control-click must delete copy');
 }else{
   close.click();await until(async()=>{return(await(await fetch('/test/state')).json()).closed},'hide did not flush and close');
   assert(!(await(await fetch('/test/state')).json()).deleted,'normal click must never delete');
 }
 document.getElementById('result').textContent='PASS sticky page: inherited rich editor, isolated autosave, palette/pin persistence, source mail and safe hide';
 }catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}});`;
 server=http.createServer(async(req,res)=>{
  const url=new URL(req.url,'http://localhost');let body='';for await(const chunk of req)body+=chunk;
  let input={};try{input=req.headers['content-type']?.includes('application/json')?JSON.parse(body||'{}'):Object.fromEntries(new URLSearchParams(body))}catch{}
  const reply=(data,status=200)=>{res.writeHead(status,{'Content-Type':'application/json'});res.end(JSON.stringify(data))};
  if(url.pathname==='/test/state')return reply({ready,closed,saves,content,locked,mailRequests,color,topmost,originalWrites,collapsed,drags,deleted,policy,popupExpanded,popupCalls,images:Object.fromEntries(images),imagePickerCalls,opacity,ghost,appearanceWhileExpanded});
  if(url.pathname==='/test/ghost-recover'){ghost=false;return reply({ok:true})}
  if(url.pathname==='/test/drop'){filesRevision++;files=[{id:'f1',name:'reference.pdf',path:'/tmp/reference.pdf',platform:'macos',local:true}];return reply({ok:true})}
  if(url.pathname==='/test/fail'){failSave=true;return reply({ok:true})}if(url.pathname==='/test/recover'){failSave=false;return reply({ok:true})}
  if(url.pathname==='/sticky/delete'){deleted=true;return reply({ok:true})}
  if(url.pathname==='/test/change-policy'){policy.reminderUtc=new Date(Date.now()+3600000).toISOString();return reply({ok:true})}
  if(url.pathname==='/sticky/policy')return reply({...policy,snoozeMinutes:[5,15,120]});
  if(url.pathname==='/test/deny-access'){titleAccess=false;return reply({ok:true})}
  if(url.pathname==='/test/grant-access'){titleAccess=true;return reply({ok:true})}
  if(url.pathname==='/test/window-closed'){inventoryClosed=true;return reply({ok:true})}
  if(url.pathname==='/sticky/context/windows')return reply({apps:[{id:'files',name:'Files'},{id:'editor',name:'Editor'}],windows:[...(!inventoryClosed?[{appId:'files',title:'Projects',path:'/Projects/One',windowId:'w1'}]:[]),{appId:'editor',title:'Other document',path:'',windowId:'w2'},{appId:'files',title:'',path:'',windowId:'untitled'}],titleAccess,windowsReady:true});
  if(url.pathname==='/sticky/context/apps')return reply({apps:[{id:'files',name:'Files'}],titleAccess:true});
  if(url.pathname==='/sticky/context'){policy.context=JSON.parse(input.context);return reply({...policy,snoozeMinutes:[5,15,120]})}
  if(url.pathname==='/sticky/reminder'){
   if(input.expected!==policy.reminderUtc)return reply({message:'changed' },409);
   policy.reminderUtc=input.minutes?new Date(Date.now()+Number(input.minutes)*60000).toISOString():input.reminderUtc;
   policy.reminderNotifiedUtc='';return reply({...policy,snoozeMinutes:[5,15,120]});
  }
  if(url.pathname==='/sticky/drag'){drags++;return reply({ok:true})}
  if(url.pathname==='/sticky/collapse'){collapsed=input.collapsed==='1';return reply({ok:true})}
  if(url.pathname==='/sticky/popup'){popupExpanded=input.expanded==='1';popupCalls.push(popupExpanded);return reply({ok:true})}
  if(url.pathname==='/sticky/session')return reply({supportsAppearance:true,opacity,ghost,supportsNativeImages:true,supportsPopup:true,popupExpanded,windowWidth:popupExpanded?360:260,windowHeight:popupExpanded?420:120,supportsPolicies:Boolean(process.env.MN_STICKY_POLICIES_TEST),policy,supportsCollapse:true,borderless:true,collapsed,state:closed?'closed':'open',identity,filesRevision,ready,closeRequested:false,closeRevision:0,color,topmost,sourceMailId:'source-id'});
  if(url.pathname==='/sticky/files')return reply({ok:true,files:[{id:'copy-file',name:'Reference.pdf',path:'/tmp/Reference.pdf',local:true}]});
  if(url.pathname==='/sticky/files/check')return reply({ok:true,available:true});
  if(url.pathname==='/sticky/mail'){mailRequests.push('source-id');return reply({ok:true})}
  if(url.pathname==='/sticky/options'){if(input.opacity!==undefined){opacity=Number(input.opacity);ghost=input.ghost==='1';appearanceWhileExpanded=popupExpanded;}if(input.color)color=input.color;if(input.topmost!==undefined)topmost=input.topmost==='1';return reply({ok:true})}
  if(url.pathname==='/sticky/image-picker'){imagePickerCalls++;return reply({ok:true})}
  if(url.pathname==='/sticky/image'){const image=images.get(url.searchParams.get('imageId'));if(!image)return reply({error:'missing'},404);res.writeHead(200,{'Content-Type':image.mediaType});return res.end(Buffer.from(image.dataBase64,'base64'))}
  if(url.pathname==='/sticky/ready'){ready=true;return reply({ok:true})}if(url.pathname==='/sticky/close'){closed=true;return reply({ok:true})}
  if(url.pathname==='/resolve')return reply({found:true,type:'mail',title:'Verknüpfte Testmail',itemId:'target-item',mailboxAddress:'test@example.invalid'});
  if(url.pathname==='/version')return reply({version:'1.4.2.0',debugEnabled:false,capabilities:{noteImages:true,noteWorkflow:true,fileLinks:true,noteVersions:true,iconAppearance:true,noteLock:true,noteAutoLock:true,nativeEditor:true,stickyNotes:true,stickyFileLinks:true}});
  if(url.pathname==='/note'&&req.method==='POST'){originalWrites++;return reply({error:'original_must_not_change'},500)}
  if(url.pathname==='/sticky/note'&&req.method==='POST'){
   if(req.headers['x-mailnotes-editor-session']!=='session-token')return reply({error:'missing_native_owner_header'},423);
   saves.push(input);if(failSave)return reply({error:'test_failure'},500);
   if(input.expectedRevision!==revision)return reply({error:'revision_conflict'},409);
   for(const image of input.imageUploads||[])images.set(image.imageId,image);
   revision++;content=input.content;locked=input.lockAfterSave===true;return reply({saved:true,revision,mailNotesId:'note-A',isLocked:locked});
  }
  if(url.pathname==='/sticky/note')return reply({found:true,mailNotesId:'note-A',revision,content,links:'mailnotes:51cab944-0920-4f5e-a5e7-34672f3a01d1',isLocked:locked,isFavorite:false,images:Array.from(images.values()).map(({imageId,mediaType})=>({imageId,mediaType})),reminderUtc:'',completedUtc:'',createdAt:'2026-12-08T08:00:00Z',modifiedAt:'2026-12-08T08:00:00Z'});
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
 console.log(await require(root+'/scripts/run-browser-fixture.cjs')({chrome:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',url:'http://127.0.0.1:'+server.address().port+'/editor.html?nativeEditor=session-token&sticky=test-sticky',profile:path.join(temp,'profile'),complete:process.env.MN_STICKY_APPEARANCE_TEST?'PASS sticky appearance':process.env.MN_STICKY_IMAGES_TEST?'PASS sticky images':'PASS sticky page',timeout:25000,screenshot:path.join(temp,'Native-Editor-Test.png')}));
} finally {if(server)await new Promise(r=>server.close(r));if(process.env.MN_KEEP_ARTIFACTS)console.log('Fixture artifacts: '+temp);else fs.rmSync(temp,{recursive:true,force:true})}
})().catch(e=>{console.error(e);process.exitCode=1});
