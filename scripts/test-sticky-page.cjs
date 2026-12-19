const fs=require('fs'),path=require('path'),os=require('os'),http=require('http');
const root=path.resolve(__dirname,'..');
(async()=>{const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mn-native-editor-'));let server;
try {
 let language=process.env.MN_LANGUAGE || 'de';let languageWrites=0;let languageRestarts=0;let externalRequests=[];
 let savedTitle='Neue Haftnotiz',savedTitleMarkup='', filePickerCalls=0;
 const receivedMode=process.env.MN_STICKY_RECEIVED_REMINDER_TEST==='1';
 const layoutMode=process.env.MN_STICKY_LINK_LAYOUT_TEST==='1';
 const exchangeMode=process.env.MN_STICKY_EXCHANGE_TEST==='1';let sentPacket=null;
 const noteLinksMode=process.env.MN_STICKY_NOTE_LINKS_TEST==='1';
 const backlinkMode=process.env.MN_STICKY_BACKLINKS_TEST==='1';let backlinksRevision=0,backlinkItems=[],backlinkRequests=0;
 const noteTarget='51cab944-0920-4f5e-a5e7-34672f3a01d1',noteURL='mailnotes-sticky:'+noteTarget;
 let rememberedNote='',noteTargetTitle='Project <b>One</b>',noteTargetExists=true,noteLinkCalls=[];
 let attentionRevision=0;
 let modifiedAt='2026-12-08T08:00:00Z';
 let opacity=100,ghost=false,appearanceWhileExpanded=false;let popupExpanded=false,popupCalls=[];let images=new Map(),imagePickerCalls=0;let inventoryClosed=false,titleAccess=true;let policy={context:{enabled:false,foregroundOnly:true,appId:'',appName:'',titleContains:''},reminderUtc:'',reminderNotifiedUtc:''};let deleted=false,collapsed=false,drags=0,color='mint',topmost=false,originalWrites=0;let ready=false,closed=false,failSave=false,filesRevision=0,files=[],saves=[],revision=1,content='**Basis**',locked=false,mailRequests=[];
 if(process.env.MN_STICKY_LOCKED_DELETE_TEST==='1')locked=true;
 if(receivedMode)policy.reminderUtc='2020-01-02T15:00:00Z';
 const sourceTitleTest=process.env.MN_STICKY_SOURCE_TITLE_TEST==='1';
 const standalone=process.env.MN_STICKY_STANDALONE_TEST==='1';
 let toolsPinned=process.env.MN_STICKY_TOOLBAR_DEFAULT_TEST==='1'?undefined:false;let deleteEffect=false,deleteAttempts=0;
 const puffMode=process.env.MN_STICKY_PUFF_TEST==='1';
 const toolbarMode=process.env.MN_STICKY_TOOLBAR_TEST==='1';
 const initialTitle='Ihre Testversion wird am 28. Februar ablaufen';
 if(standalone || sourceTitleTest)content='#***Eins***\n## **Zwei**\n### Drei';
 const identity={mailNotesId:'note-A',messageId:'<native@example.invalid>',itemId:'stored-item',conversationId:'conv',mailboxAddress:'test@example.invalid',subject:'Editor-Test',senderName:'Test',senderAddress:'sender@example.invalid',mailDate:'2026-12-08T08:00:00Z'};
 if(sourceTitleTest){identity.subject=initialTitle;policy.reminderUtc='2026-12-09T08:00:00Z';}
 if(standalone)Object.assign(identity,{messageId:'sticky:note-A',itemId:'',conversationId:'',mailboxAddress:'',subject:initialTitle,senderName:'',senderAddress:''});
 if(process.env.MN_LANGUAGE){identity.subject='Notiz';content='**Notiz** #Software @Steffen Krause';}
 if(process.env.MN_STICKY_LINKS_TEST)content='[2x10:](https://example.invalid/zigarettenbox?a=1&b=2) [Mail](mailto:test@example.invalid)';
 const test=`
 const languageMode=${Boolean(process.env.MN_LANGUAGE)};
 const language=${JSON.stringify(process.env.MN_LANGUAGE||"de")};
 const standalone=${standalone};
 const sourceTitleTest=${sourceTitleTest};
 const initialTitle=${JSON.stringify(initialTitle)};
 const appearanceMode=${Boolean(process.env.MN_STICKY_APPEARANCE_TEST)};
 const imageMode=${Boolean(process.env.MN_STICKY_IMAGES_TEST)};
 const attentionMode=${process.env.MN_STICKY_ATTENTION_TEST==='1'};
 const policyMode=${Boolean(process.env.MN_STICKY_POLICIES_TEST)};
 const deleteMode=${Boolean(process.env.MN_STICKY_DELETE_TEST)};
 const assert=(v,m)=>{if(!v)throw Error(m)};const pause=ms=>new Promise(r=>setTimeout(r,ms));
 const until=async(fn,label)=>{for(let i=0;i<120;i++){if(await fn())return;await pause(50)}throw Error(label)};
 window.addEventListener('load',async()=>{try{
 await until(async()=>{return(await(await fetch('/test/state')).json()).ready},'sticky not ready');
 assert(document.documentElement.classList.contains('desktop-sticky'),'sticky appearance missing');
 if(${process.env.MN_STICKY_TOOLBAR_DEFAULT_TEST==='1'}){
   const row=document.querySelector('.sticky-actions'),toggle=row.querySelector('.sticky-tools-toggle');
   const prefs=[{id:'context',more:true}];
   localStorage.setItem('mailnotes-desktop-toolbar-preferences',JSON.stringify(prefs));
   window.dispatchEvent(new StorageEvent('storage',{key:'mailnotes-desktop-toolbar-preferences'}));
   assert(toggle.getAttribute('aria-pressed')==='true'&&row.dataset.actionsHidden==='false','notes with no preference default to pinned');
   assert(row.querySelector('.sticky-tools-more'),'default pinned toolbar applies More preferences');
   toggle.click();
   await until(async()=>localStorage.getItem('mailnotes-sticky-toolbar:test-sticky')==='auto'&&
     (await(await fetch('/test/state')).json()).toolsPinned===false,'explicit automatic mode is saved');
   document.getElementById('result').textContent='PASS sticky toolbar default and explicit override';return;
 }
 if(${process.env.MN_STICKY_TOOLBAR_TEST==='1'}){
   const heading=document.querySelector('.note-title-row'),row=document.querySelector('.sticky-actions');
   const toggle=heading.querySelector('.sticky-tools-toggle');
   const select=()=>{
     if (!${process.env.MN_NATIVE_TOOLBAR_CLICK==='1'}) {toggle.click();return;}
     const rect=toggle.getBoundingClientRect();
     window.nativeToolbarClick=[rect.left+rect.width/2,rect.top+rect.height/2];
   };
   assert(row.firstElementChild===toggle&&(row.dataset.actionsHidden==='true'),'triangle is first and actions start hidden');
   assert(toggle.querySelector('path').getAttribute('d')==='m10 3-5 5 5 5z'&&getComputedStyle(toggle.querySelector('svg')).transform==='none','triangle points left when hidden');
   const originalHeight=heading.getBoundingClientRect().height;
   toggle.dispatchEvent(new MouseEvent('mouseover',{bubbles:true}));
   await until(()=>row.dataset.actionsHidden==='false','hovering only the triangle opens the hidden actions');
   heading.dispatchEvent(new MouseEvent('mouseleave'));
   await until(()=>row.dataset.actionsHidden==='true','leaving the triangle hides the actions again');
   heading.dispatchEvent(new MouseEvent('mouseenter'));await until(()=>!(row.dataset.actionsHidden==='true'),'hover opens actions');
   const header=heading.getBoundingClientRect(),actions=row.getBoundingClientRect();
   assert(Math.abs(actions.top-header.top)<3,'actions remain in the title row');
   if (innerWidth<=260) {
     assert(heading.classList.contains('sticky-tools-over-title'),'narrow hover overlays title');
     assert(Math.abs(header.height-originalHeight)<5,'overlay does not add a title row');
   }
   const disabledAction=row.querySelector('button:not(.sticky-tools-toggle)');
   disabledAction.disabled=true;
   heading.dispatchEvent(new MouseEvent('mouseleave'));await until(()=>(row.dataset.actionsHidden==='true'),'leaving hides actions even when a command is disabled');
   disabledAction.disabled=false;
   if (!${process.env.MN_NATIVE_TOOLBAR_CLICK==='1'||process.env.MN_STICKY_TOOLBAR_PREFERENCES_TEST==='1'}) {
     toggle.focus();
     toggle.dispatchEvent(new KeyboardEvent('keydown',{key:'ArrowDown',bubbles:true,cancelable:true}));
     assert(row.contains(document.activeElement),'arrow down enters actions');
     document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
     assert((row.dataset.actionsHidden==='true')&&document.activeElement===toggle,'escape returns to triangle and hides');
   }
   heading.dispatchEvent(new MouseEvent('mouseenter'));
   await until(()=>row.dataset.actionsHidden==='false','hover is already open before pinning');
   select();await until(()=>toggle.getAttribute('aria-pressed')==='true','click while open on hover pins the actions');
   assert(getComputedStyle(toggle.querySelector('svg')).transform==='matrix(-1, 0, 0, -1, 0, 0)','triangle points right when shown');
   document.activeElement.blur();heading.dispatchEvent(new MouseEvent('mouseleave'));await pause(250);assert(!(row.dataset.actionsHidden==='true'),'pinned actions remain');
   assert((await(await fetch('/test/state')).json()).toolsPinned,'preference saved to agent');
   select();await until(()=>(row.dataset.actionsHidden==='true'),'second triangle click hides');
   await until(async()=>!(await(await fetch('/test/state')).json()).toolsPinned,'auto mode saved');
   if (${process.env.MN_STICKY_TOOLBAR_PREFERENCES_TEST==='1'}) {
     const manager=document.createElement('iframe');
     manager.src='/sticky-manager.html?token=session-token&settings=toolbar';
     manager.style.width='min(100%, 400px)';
     manager.style.height='420px';
     document.body.append(manager);
     const dialog=()=>manager.contentDocument.querySelector('.sticky-toolbar-preferences[open]');
     await until(dialog,'native settings URL opens toolbar preferences');
     const footer=dialog().querySelector('.sticky-toolbar-preference-actions');
     const buttons=Array.from(footer.querySelectorAll('button')).map(button=>button.getBoundingClientRect());
     assert(buttons.every(button=>Math.abs(button.top-buttons[0].top)<1&&Math.abs(button.width-buttons[0].width)<1&&Math.abs(button.height-buttons[0].height)<1),'equal footer buttons in one row');
     assert(buttons[2].bottom <= manager.contentWindow.innerHeight,'Save is visible without scrolling');
     const preference=action=>Array.from(dialog().querySelectorAll('li')).find(li=>li.firstChild.textContent===action);
     preference('Erinnerung').querySelector('button').click();
     preference('Fensterzuordnung').querySelector('input').click();
     Array.from(dialog().querySelectorAll('button')).find(b=>b.textContent==='Speichern').click();
     heading.dispatchEvent(new MouseEvent('mouseenter'));
     assert(!row.querySelector('.sticky-tools-more')&&row.querySelector('[data-sticky-action=context]'),'temporary toolbar shows all actions directly');
     toggle.click();
     await until(()=>row.querySelector('.sticky-tools-more'),'pinning uses the global More preference');
     const more=row.querySelector('.sticky-tools-more');
     const saved=JSON.parse(localStorage.getItem('mailnotes-desktop-toolbar-preferences'));
     assert(saved[1].id==='reminder'&&saved[2].id==='context'&&saved[2].more,'global order and More selection are saved');
     const visible=Array.from(row.querySelectorAll('[data-sticky-action]')).map(b=>b.dataset.stickyAction);
     assert(visible[0]==='pin'&&visible[1]==='reminder'&&!visible.includes('context'),'actions rearranged without losing direct access to close');
     heading.dispatchEvent(new MouseEvent('mouseenter'));
     more.click();
     const panel=heading.querySelector('.sticky-tools-more-panel');
     assert(!panel.hidden&&panel.querySelector('[data-sticky-action=context]'),'More contains the chosen action');
     assert(row.lastElementChild.getAttribute('aria-label').startsWith('Schließen'),'close stays outside More');
     await until(()=>localStorage.getItem('mailnotes-sticky-toolbar:test-sticky')==='open','pin has finished saving');
     toggle.click();
     await until(()=>row.dataset.actionsHidden==='true'&&!row.querySelector('.sticky-tools-more'),'unpinning removes the More menu');
     heading.dispatchEvent(new MouseEvent('mouseenter'));
     assert(row.dataset.actionsHidden==='false'&&row.querySelector('[data-sticky-action=context]'),'the next hover shows the complete toolbar again');
     manager.remove();
   }
   document.getElementById('result').textContent='PASS sticky toolbar: hover, keyboard, title width, wrap and saved preference';return;
 }
 if(!${layoutMode}) document.querySelector('.note-title-row').dispatchEvent(new MouseEvent('mouseenter'));

 if(${process.env.MN_STICKY_LOCKED_DELETE_TEST==='1'}){
   const lock=document.getElementById('btn-note-lock');assert(lock.getAttribute('aria-pressed')==='true','start locked');
   const close=document.querySelector('.sticky-actions').lastElementChild;
   close.dispatchEvent(new MouseEvent('click',{ctrlKey:true,bubbles:true}));
   await until(()=>!document.getElementById('note-delete-confirm').hidden,'locked delete must confirm');
   document.getElementById('btn-note-delete-cancel').click();await until(()=>!close.disabled,'cancel completes');
   let state=await(await fetch('/test/state')).json();assert(state.locked&&!state.deleted,'cancel keeps locked note');
   close.dispatchEvent(new MouseEvent('click',{ctrlKey:true,bubbles:true}));
   await until(()=>!document.getElementById('note-delete-confirm').hidden,'confirm again');
   document.getElementById('btn-note-delete-confirm').click();
   await until(async()=>{return(await(await fetch('/test/state')).json()).deleted},'locked note must delete');
   state=await(await fetch('/test/state')).json();assert(state.locked,'deleting must not unlock first');
   document.getElementById('result').textContent='PASS locked desktop deletion: confirmation, cancel preserves lock, delete without unlocking';return;
 }

 if(${process.env.MN_STICKY_LOCK_TEST==='1'}){
   const lock=document.getElementById('btn-note-lock');
   assert(lock&&!lock.hidden&&getComputedStyle(lock).display!=='none','lock must be visible');
   const close=document.querySelector('.sticky-actions').lastElementChild;
   assert(close.previousElementSibling===lock,'lock must precede close');
   assert(lock.previousElementSibling.classList.contains('sticky-color-wrap'),'color must precede lock');
   lock.click();await until(()=>document.querySelector('.note-lock-dialog[open]'),'first lock notice');
   document.querySelector('.note-lock-dialog .confirm-button-primary').click();
   await until(()=>lock.getAttribute('aria-pressed')==='true'&&!lock.disabled,'lock state');
   assert(document.getElementById('note-content').contentEditable==='false','locked content must be read only');
   lock.click();await until(()=>lock.getAttribute('aria-pressed')==='false'&&!lock.disabled,'unlock');
   close.click();await until(async()=>{return(await(await fetch('/test/state')).json()).closed},'close after reading');
   const state=await(await fetch('/test/state')).json();assert(state.locked,'unlock and read must relock on close');
   document.getElementById('result').textContent='PASS sticky desktop lock placement, read-only, unlock and global auto-lock';return;
 }

 if(${receivedMode}){
   await until(()=>document.querySelector('.sticky-policy-clock.due'),'received reminder has no due icon');
   assert(getComputedStyle(document.querySelector('.sticky-policy-clock')).color==='rgb(184, 71, 71)','received due reminder must be red');
   assert(!document.querySelector('.sticky-policy-status').hidden,'received reminder date missing');
 }
 if(${layoutMode}){
   await fetch('/test/backlinks-add',{method:'POST'});
   await until(()=>document.querySelectorAll('#backlinks-list .link-row').length===2,'backlinks missing');
   const footer=document.getElementById('sticky-link-sections');assert(footer,'shared footer missing');
   assert(footer.clientHeight>=22,'footer must leave room for an entire action');
   assert(footer.getBoundingClientRect().bottom<=innerHeight+1,'footer outside note viewport');
   if(innerHeight<300)assert(footer.scrollHeight>footer.clientHeight,'short note must scroll all link sections together');
   for(const action of footer.querySelectorAll('.link-action')){
     action.scrollIntoView({block:'nearest',inline:'nearest'});await pause(50);
     const a=action.getBoundingClientRect(),f=footer.getBoundingClientRect();
     assert(a.left>=f.left-1&&a.right<=f.right+1,'link action clipped horizontally');
     assert(a.top>=f.top-1&&a.bottom<=f.bottom+1,'link action must be fully reachable by scrolling');
     const copy=action.querySelector('.icon-copy');if(copy){const c=copy.getBoundingClientRect();assert(c.left+14<=a.right+0.5,'copy glyph exceeds button');assert(c.top+19<=a.bottom+0.5,'copy glyph clipped below');}
   }
   assert(document.documentElement.scrollWidth<=innerWidth+1,'page overflows horizontally');
   footer.scrollTop=footer.scrollHeight;const last=footer.querySelector('#backlinks-list .link-row:last-child .link-action');assert(last,'last backlink action missing');
   const rect=last.getBoundingClientRect(),bounds=footer.getBoundingClientRect();assert(rect.top>=bounds.top-1&&rect.bottom<=bounds.bottom+1,'last backlink unreachable');
   document.documentElement.classList.add('sticky-collapsed');assert(getComputedStyle(footer).display==='none','collapsed note must not reserve link space');
   document.documentElement.classList.remove('sticky-collapsed');
   document.getElementById('result').textContent='PASS sticky link layout: shared scrolling, complete copy glyphs and reachable final backlinks at '+innerWidth+'x'+innerHeight;return;
 }
 if(${exchangeMode}){
   const send=document.querySelector('[data-sticky-send]');assert(send,'send action missing');send.click();
   await until(()=>document.querySelector('.exchange-field select')?.options.length===1,'recipient missing');
   const files=document.querySelectorAll('.exchange-document input');await until(()=>document.querySelectorAll('.exchange-document input').length===1,'document selection missing');
   assert(!document.querySelector('.exchange-document input').checked,'documents must be opt-in');
   document.querySelector('.exchange-document input').checked=true;
   const action=()=>Array.from(document.querySelectorAll('dialog[open] .sticky-policy-actions button')).find(b=>['Notiz senden','Send note','Notitie verzenden'].includes(b.textContent));
   action().click();action()?.click();
   await until(async()=>!!(await(await fetch('/test/state')).json()).sentPacket,'send did not queue');
   const state=await(await fetch('/test/state')).json();assert(state.sentPacket.contact==='recipient-test','wrong recipient');assert(state.sentPacket.documents==='copy-file','only selected stored document IDs may be sent');assert(state.sentPacket.id==='test-sticky','sender note identity');
   await until(()=>!document.querySelector('dialog[open]'),'send dialog did not close');
   await until(async()=>!(await(await fetch('/test/state')).json()).popupExpanded,'popup must restore original window size');
   document.getElementById('result').textContent='PASS desktop exchange: recipient, optional documents, queue and popup restoration';return;
 }
 if(${backlinkMode}){
   const section=document.getElementById('backlinks-section');
   await until(async()=>(await(await fetch('/test/state')).json()).backlinkRequests>0,'initial backlinks request missing');
   assert(section.hidden,'empty backlinks must not occupy space');
   await pause(700);const initial=(await(await fetch('/test/state')).json()).backlinkRequests;
   await pause(1400);assert((await(await fetch('/test/state')).json()).backlinkRequests===initial,'unchanged session polling must not rescan backlinks');
   await fetch('/test/backlinks-add',{method:'POST'});
   await until(()=>!section.hidden&&document.querySelectorAll('#backlinks-list a').length===2,'new references must appear without refocusing');
   assert(section.querySelector('.backlinks-title').textContent.includes('(2)'),'backlink count missing');
   const heading=document.querySelector('#note-card .note-title-row');heading.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
   await until(()=>document.documentElement.classList.contains('sticky-collapsed')&&getComputedStyle(section).display==='none','folded note must hide entire backlink section');
   await pause(800);heading.dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));
   await until(()=>!document.documentElement.classList.contains('sticky-collapsed'),'unfold note');
   const link=document.querySelector('#backlinks-list a');assert(link.textContent.includes('Overview <img>'),'backlink title must remain literal');assert(!link.querySelector('img'),'backlink title must not inject markup');
   assert(link.querySelector('.note-link-icon'),'backlink needs monochrome note icon');
   let copied='';Object.defineProperty(navigator,'clipboard',{configurable:true,value:{writeText:async value=>{copied=value}}});
   document.querySelector('#backlinks-list .link-action').click();await until(()=>copied==='mailnotes-sticky:11111111-1111-1111-1111-111111111111','copy backlink must use source note identity');
   assert(document.querySelectorAll('#backlinks-list .link-actions button').length===2,'backlinks must not expose destructive source edits');
   link.click();await until(async()=>(await(await fetch('/test/state')).json()).noteLinkCalls.some(c=>c.kind==='open'&&c.url===copied),'backlink opens source through native note route');
   await fetch('/test/backlinks-rename',{method:'POST'});await until(()=>document.querySelector('#backlinks-list').textContent.includes('Renamed overview'),'source rename must refresh automatically');
   await fetch('/test/backlinks-remove-one',{method:'POST'});await until(()=>document.querySelectorAll('#backlinks-list a').length===1,'unlink/delete must remove source automatically');
   await fetch('/test/backlinks-clear',{method:'POST'});await until(()=>section.hidden,'last removal must hide empty section');
   const state=await(await fetch('/test/state')).json();assert(state.saves.length===0&&state.originalWrites===0,'backlinks must not edit source or target notes');
   assert(state.mailRequests.length===0&&state.externalRequests.length===0,'backlinks must not open Outlook or web browser');
   document.getElementById('result').textContent='PASS desktop backlinks: automatic refresh/count, safe titles, note icon, native source opening/copy, unlink/delete, empty state and no typing rescans';return;
 }
 if(${noteLinksMode}){
   const action=document.querySelector('[data-sticky-note-links]');assert(action,'desktop note-link action missing');
   const show=async()=>{await until(()=>!action.disabled,'note-link action still finishing');action.click();await until(()=>document.querySelector('[data-note-link-action=remember]'),'note-link dialog missing')};
   await show();document.querySelector('[data-note-link-action=remember]').click();
   await until(async()=>(await(await fetch('/test/state')).json()).noteLinkCalls.some(c=>c.kind==='remember'),'remember must reach native buffer');
   await until(()=>!document.querySelector('[data-note-link-action=remember]'),'remember closes dialog');
   await fetch('/test/note-link-buffer',{method:'POST'});
   await show();document.querySelector('[data-note-link-action=insert]').click();
   await until(()=>document.querySelector('#links-list .note-link-icon'),'inserted desktop link renders monochrome note icon');
   await until(async()=>(await(await fetch('/test/state')).json()).saves.some(save=>save.links?.includes('mailnotes-sticky:51cab944-0920-4f5e-a5e7-34672f3a01d1')),'inserted link is autosaved');
   const link=document.querySelector('#links-list .note-link-icon').closest('a');assert(link.textContent.includes('Project <b>One</b>'),'target title must remain literal');assert(!link.querySelector('b'),'title must not inject HTML');
   link.click();await until(async()=>(await(await fetch('/test/state')).json()).noteLinkCalls.some(c=>c.kind==='open'),'click must reveal target through native route');
   await fetch('/test/note-link-rename',{method:'POST'});window.dispatchEvent(new FocusEvent('focus'));
   await until(()=>document.querySelector('#links-list .note-link-icon').closest('a').textContent.includes('Renamed project'),'returning to source refreshes target title');
   await show();document.querySelector('[data-note-link-action=insert]').click();await until(()=>!document.querySelector('.sticky-policy-error').hidden,'duplicate link must show feedback');
   assert(document.querySelectorAll('#links-list a').length===2,'duplicate insertion must not duplicate link');
   Array.from(document.querySelectorAll('dialog .sticky-policy-actions button')).find(b=>!b.disabled).click();
   await fetch('/test/note-link-delete',{method:'POST'});window.dispatchEvent(new FocusEvent('focus'));
   await until(()=>document.querySelector('#links-list .file-link-unavailable'),'deleted target must remain listed with missing indicator');
   document.querySelector('#links-list .note-link-icon').closest('a').click();await until(()=>document.getElementById('native-editor-feedback').textContent.includes('no longer exists'),'deleted target must produce short feedback');
   const state=await(await fetch('/test/state')).json();assert(state.externalRequests.length===0&&state.mailRequests.length===0,'note links must not open browser or Outlook');
   assert(state.noteLinkCalls.every(c=>c.id==='test-sticky'&&c.token==='session-token'),'source identity/session must be retained for all note-link operations');
   assert(state.saves.every(save=>save.content===${JSON.stringify(content)}),'link operations must preserve source text');
   document.getElementById('result').textContent='PASS desktop note links: remember/insert, autosave, distinct icon, safe title, native reveal, rename, duplicate and deleted target';return;
 }
 if(${Boolean(process.env.MN_STICKY_LINKS_TEST)}){
   const view=document.getElementById('note-markdown-view');
   const links=view.querySelectorAll('a.note-markdown-link');assert(links.length===2,'web and mailto Markdown links must render');
   assert(links[0].textContent==='2x10:','punctuation in link label must be preserved');
   const handled=links[0].dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true}));
   assert(!handled,'native preview must intercept target=_blank links before the WebView popup path');
   await until(async()=>(await(await fetch('/test/state')).json()).externalRequests.length===1,'web link must use native host API');
   links[1].click();await until(async()=>(await(await fetch('/test/state')).json()).externalRequests.length===2,'mailto must use native host API');
   const state=await(await fetch('/test/state')).json();assert(state.externalRequests[0].url==='https://example.invalid/zigarettenbox?a=1&b=2','URL query must be preserved');
   assert(state.externalRequests[1].url==='mailto:test@example.invalid','mailto target preserved');
   assert(state.externalRequests.every(r=>r.id==='test-sticky'&&r.token==='session-token'),'native identity/session must be preserved');
   assert(!view.hidden&&document.getElementById('note-content').hidden,'opening links must keep preview mode');assert(state.saves.length===0,'opening links must not edit the note');
   document.getElementById('result').textContent='PASS sticky links: web/mailto, native host handoff, identity, unchanged preview and note';return;
 }
 if(languageMode){
   const expected={de:{note:'Notiz',bold:'Fett',ghost:'Deckkraft & Ghostmode',opacity:'Deckkraft',cancel:'Abbrechen'},en:{note:'Note',bold:'Bold',ghost:'Opacity & Ghostmode',opacity:'Opacity',cancel:'Cancel'},nl:{note:'Notitie',bold:'Vet',ghost:'Dekking & spookmodus',opacity:'Dekking',cancel:'Annuleren'}}[language];
   assert(document.documentElement.lang===language,'HTML language must follow agent');
   assert(document.querySelector('[data-md-format="**"]').getAttribute('aria-label')===expected.bold,'static toolbar must be translated');
   assert(document.getElementById('note-markdown-view').textContent.includes('Notiz'),'user note content must not be translated');
   assert(document.querySelector('#note-card .section-title').textContent==='Notiz','a user title equal to a UI label must not be translated');
   const ghost=document.querySelector('[aria-label="'+expected.ghost+'"]');assert(ghost,'dynamic ghost action must be translated');ghost.click();
   await until(()=>document.querySelector('[data-appearance=opacity]'),'translated appearance dialog missing');
   assert(document.querySelector('dialog').textContent.includes(expected.opacity),'dialog labels must be translated');
   assert(Array.from(document.querySelectorAll('dialog button')).some(b=>b.textContent===expected.cancel),'cancel must be translated');
   Array.from(document.querySelectorAll('dialog button')).find(b=>b.textContent===expected.cancel).click();
   const languageSelect=document.getElementById('interface-language');
   assert(languageSelect,'shared language setting must be initialized');
   assert(languageSelect.options.length===4,'system and three explicit languages');
   const target=language==='en'?'nl':'en';languageSelect.value=target;languageSelect.dispatchEvent(new Event('change'));
   await until(async()=>{const state=await(await fetch('/test/state')).json();return state.languageWrites===1&&state.language===target},'language selection must persist through guarded request');
   await until(()=>document.getElementById('language-restart-dialog'),'restart dialog must appear');
   assert(document.getElementById('language-restart-dialog').textContent.includes(target==='nl'?'Taal gewijzigd':'Language changed'),'restart prompt must use NEW language');
   document.getElementById('language-restart-later').click();
   assert(!document.getElementById('language-restart-dialog'),'later must dismiss restart prompt');
   assert((await(await fetch('/test/state')).json()).languageRestarts===0,'later cannot request restart');
   languageSelect.value=language;languageSelect.dispatchEvent(new Event('change'));
   await until(()=>document.getElementById('language-restart-dialog'),'second restart dialog');
   document.getElementById('language-restart-now').click();
   await until(async()=>(await(await fetch('/test/state')).json()).languageRestarts===1,'yes must request guarded native restart');
   assert(document.getElementById('note-markdown-view').textContent.includes('Notiz'),'saving language must preserve note');
   document.getElementById('result').textContent='PASS language '+language+': static template, runtime messages, dialog, shared preference and untouched content/title';return;
 }

 if(attentionMode){
   const app=document.getElementById('app');
   const animate=app.animate.bind(app);
   let shakes=0;
   app.animate=(frames,options)=>{
     assert(options.iterations===3,'attention must run three shake cycles');
     shakes++;return animate(frames,options);
   };
   await fetch('/test/attention');
   if(window.matchMedia('(prefers-reduced-motion: reduce)').matches){
     await pause(1400);assert(shakes===0,'reduced motion suppresses the shake');
   }else{
     await until(()=>shakes===1,'new attention event must shake the note');
     await pause(1400);assert(shakes===1,'polling must not replay the same event');
     await fetch('/test/attention');
     await until(()=>shakes===2,'second attention event must shake again');
   }
   document.getElementById('result').textContent='PASS sticky attention';return;
 }
 const headerActions=document.querySelector('.sticky-actions');
 const closeAction=headerActions.querySelector('button[aria-label^="Schließen"]');
 assert(headerActions.lastElementChild===closeAction,'close must be rightmost');
 assert(closeAction.previousElementSibling.id==='btn-note-lock','lock must be directly left of close');
 assert(closeAction.previousElementSibling.previousElementSibling.classList.contains('sticky-color-wrap'),'color must be directly left of lock');
 const modifiedRow=document.querySelector('.sticky-modified');
 const expectedModified=new Date('2026-12-08T08:00:00Z').toLocaleString('de-DE',{year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit'}).replace(',','');
 assert(modifiedRow&&modifiedRow.querySelector('#note-modified').textContent===expectedModified,'last change is shown in local time');
 if(sourceTitleTest){
   const reminder=document.querySelector('.sticky-policy-status');
   const row=modifiedRow.parentElement;
   assert(reminder&&!reminder.hidden&&reminder.parentElement===row,'both dates share one row');
   assert(modifiedRow.querySelector('[aria-label="Geändert"] svg'),'last change uses its own labeled icon');
   const left=modifiedRow.getBoundingClientRect(),right=reminder.getBoundingClientRect();
   assert(Math.abs((left.top+left.bottom)-(right.top+right.bottom))<1,'dates have the same vertical center');
   assert(Math.abs(right.right-row.getBoundingClientRect().right)<1,'reminder aligns with the right edge');
 }

 if(standalone || sourceTitleTest){
   const titleButton=document.querySelector('.sticky-title-button');
   const fullTitle=titleButton.querySelector('.sticky-title-full');
   const titleHeading=titleButton.closest('.note-title-row');
   const titleEdit=titleHeading.querySelector('.sticky-title-edit');
   const titleChoice=titleEdit.querySelector('.sticky-title-toggle');
   const titleInput=titleEdit.querySelector('input');
   assert(titleEdit.hidden,'wrap icon must be hidden in reading mode');
   titleHeading.style.width='260px';
   const titleLine=titleButton.querySelector('.sticky-title-second');
   assert(getComputedStyle(titleLine).display==='none','one line must be the default');
   assert(getComputedStyle(titleButton).fontSize==='13px','title must retain the compact 13px size');
   const nativeMenu=new MouseEvent('contextmenu',{bubbles:true,cancelable:true});
   titleButton.dispatchEvent(nativeMenu);
   assert(!nativeMenu.defaultPrevented,'right click must keep the system context menu');
   titleButton.click();
   assert(!titleEdit.hidden&&titleChoice.getAttribute('aria-pressed')==='false','wrap icon must appear inactive in edit mode');
   assert(getComputedStyle(titleInput).fontSize==='13px','editing must use the same title font size');
   titleChoice.click();
   titleInput.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
   await until(()=>!titleLine.hidden&&titleLine.getBoundingClientRect().width>0,'explicit wrapping must show the second line');
   assert(Math.abs(titleLine.getBoundingClientRect().width-titleHeading.getBoundingClientRect().width)<1,'second line must use the whole header width');
   assert(getComputedStyle(titleLine).textOverflow==='ellipsis'&&getComputedStyle(titleLine).whiteSpace==='nowrap','overflow must be limited to two title lines');
   assert(localStorage.getItem('mailnotes-title-two-lines:test-sticky')==='1','two-line preference must be stored per note');
   titleButton.click();
   titleChoice.click();
   titleInput.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
   assert(titleEdit.hidden&&getComputedStyle(titleLine).display==='none','switching back restores one line');
   assert(localStorage.getItem('mailnotes-title-two-lines:test-sticky')===null,'one line restores the default preference');
   titleHeading.style.width='';

   const originalTitle = fullTitle.textContent;
   const enterTitle = value => {
     titleButton.click();
     titleInput.value = value;
     titleInput.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
   };
   const headingSource = '## Mail [size=small]1[/size] [size=tiny]Test[/size]';
   enterTitle(headingSource);
   await until(()=>titleEdit.hidden && fullTitle.textContent === 'Mail 1 Test','heading title strips markup in reading mode');
   const preview = document.getElementById('note-markdown-view');
   const bodyHeadings = [1, 2, 3].map(level => preview.querySelector('.note-markdown-h'+level));
   assert(bodyHeadings.every(Boolean),'the note body renders all three heading levels');
   assert(bodyHeadings[0].querySelector('strong em')?.textContent === 'Eins','compact heading preserves bold and italic in the body');
   assert(bodyHeadings[1].querySelector('strong')?.textContent === 'Zwei','spaced heading preserves bold in the body');
   const choices = [...document.querySelectorAll('#note-format-heading-menu button')];
   assert(choices.map(button=>button.dataset.mdSize || button.dataset.mdBlock).join() === 'tiny,small,default,h3,h2,h1','size menu runs from smallest to largest');
   const sizes = bodyHeadings.map(element => parseFloat(getComputedStyle(element).fontSize));
   assert(sizes[0]-sizes[1] === 3 && sizes[1]-sizes[2] === 3 && sizes[2] > parseFloat(getComputedStyle(preview).fontSize),'heading levels differ by three pixels');
   assert(parseFloat(getComputedStyle(fullTitle).fontSize) === sizes[1],'title H2 matches body H2');
   assert(getComputedStyle(fullTitle.querySelector('[data-note-size=small]')).fontSize === '12px','small title text uses body size');
   assert(getComputedStyle(fullTitle.querySelector('[data-note-size=tiny]')).fontSize === '10px','tiny title text uses body size');
   const headingState = await(await fetch('/test/state')).json();
   assert(headingState.savedTitle === 'Mail 1 Test' && headingState.savedTitleMarkup === headingSource,'heading syntax is persisted separately from the menu title');
   const icon = document.querySelector('.sticky-tools-toggle');
   const iconHeight = icon.getBoundingClientRect().height;
   for (const [prefix, level] of [['###', 3], ['#', 1]]) {
     const label = 'Überschrift ' + level;
     enterTitle(level === 1 ? prefix + '***' + label + '***' : prefix + ' ' + label);
     await until(()=>titleEdit.hidden && fullTitle.textContent === label,'heading H'+level+' renders without markers');
     assert(parseFloat(getComputedStyle(fullTitle).fontSize) === sizes[level-1],'title heading matches body H'+level);
     assert(fullTitle.getBoundingClientRect().height >= parseFloat(getComputedStyle(fullTitle).lineHeight) - .5,'title row fits the full heading line');
   }
   assert(fullTitle.querySelector('strong em')?.textContent === 'Überschrift 1','compact heading preserves bold and italic in the title');
   assert(icon.getBoundingClientRect().height === iconHeight,'heading height must not resize toolbar icons');
   enterTitle(originalTitle);
   await until(()=>titleEdit.hidden && fullTitle.textContent === originalTitle,'original title is restored');
   assert(getComputedStyle(fullTitle).fontSize === getComputedStyle(titleButton).fontSize,'plain title restores normal size');

   if(sourceTitleTest){
     assert(document.querySelector('[aria-label="Mail öffnen"]'),'mail action must remain visible for mail-linked notes');
     document.getElementById('result').textContent='PASS title layout on mail-linked sticky';
     return;
   }
 }
 if(standalone){
   assert(!document.querySelector('[aria-label="Mail öffnen"]'),'free sticky must not offer source mail');
   const preview=document.getElementById('note-markdown-view');
   preview.focus();
   const pasteKey=new KeyboardEvent('keydown',{key:'v',ctrlKey:true,bubbles:true,cancelable:true});
   preview.dispatchEvent(pasteKey);
   assert(document.activeElement.id==='note-content'&&!pasteKey.defaultPrevented,'Ctrl+V from preview must focus editing and leave paste to the host');
   const originalCommand=document.execCommand;
   const commands=[];
   document.execCommand=command=>{commands.push(command);return true;};
   try {
     for(const [key, modifiers] of [['x',{ctrlKey:true}], ['c',{metaKey:true}], ['z',{ctrlKey:true}]]){
       const event=new KeyboardEvent('keydown',{key,...modifiers,bubbles:true,cancelable:true});
       document.activeElement.dispatchEvent(event);
       assert(event.defaultPrevented,'handled command must not also run in the host');
     }
   } finally { document.execCommand=originalCommand; }
   assert(commands.join(',')==='cut,copy,undo','text-editing shortcuts must reach the editor');
   assert(document.execCommand('insertText',false,'Rückgängig-Test'),'must insert an undoable edit');
   const undoKey=new KeyboardEvent('keydown',{key:'z',ctrlKey:true,bubbles:true,cancelable:true});
   document.activeElement.dispatchEvent(undoKey);
   assert(undoKey.defaultPrevented&&!document.activeElement.textContent.includes('Rückgängig-Test'),'Ctrl+Z must undo text entry');


   document.querySelector('[aria-label="Dateien verknüpfen"]').click();
   await until(()=>document.getElementById('file-links-list').textContent.includes('Referenz.pdf'),'selected file must appear in the free sticky');
   const titleButton=document.querySelector('.sticky-title-button');
   const fullTitle=titleButton.querySelector('.sticky-title-full');
   titleButton.click();
   const titleInput=document.querySelector('.sticky-title-input');
   assert(getComputedStyle(titleInput).backgroundColor==='rgba(0, 0, 0, 0)','title input must be transparent');
   titleInput.value='Verworfen';
   titleInput.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
   assert(fullTitle.textContent===initialTitle&&titleInput.closest('.sticky-title-edit').hidden,'Escape must cancel title editing');
   titleButton.click();
   titleInput.value='  Wochenplan  ';
   document.getElementById('note-markdown-view').focus();
   await until(()=>fullTitle.textContent==='Wochenplan'&&titleInput.closest('.sticky-title-edit').hidden,'leaving the title must save it');
   assert((await(await fetch('/test/state')).json()).savedTitle==='Wochenplan','new title was not written to the agent');
   titleButton.click();
   titleInput.value='**Fett** und *kursiv* [color=blue]blau[/color]';
   titleInput.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
   await until(()=>fullTitle.querySelector('strong')?.textContent==='Fett','title renders bold markup');
   assert(fullTitle.querySelector('em')?.textContent==='kursiv' && fullTitle.querySelector('[data-note-color=blue]')?.textContent==='blau','title renders italic and color with the note parser');
   const formattedState=await(await fetch('/test/state')).json();
   assert(formattedState.savedTitle==='Fett und kursiv blau'&&formattedState.savedTitleMarkup.includes('**Fett**'),'plain menu title and markup are persisted separately');
   titleButton.click();
   assert(titleInput.value===formattedState.savedTitleMarkup,'editing reopens the markup');
   titleInput.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));

   document.getElementById('note-markdown-view').dispatchEvent(new MouseEvent('click',{bubbles:true,detail:1}));
   const editor=document.getElementById('note-content');
   editor.textContent='Meine freie Notiz';
   editor.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText'}));
   await until(async()=>{const state=await(await fetch('/test/state')).json();return state.content==='Meine freie Notiz'&&!state.originalWrites&&!state.mailRequests.length},'free sticky did not save locally');
   await until(()=>document.getElementById('note-modified').textContent.includes('10.12.2026'),'last change updates after save');
   const saveStatus=document.getElementById('autosave-status');
   const nativeFooter=document.getElementById('native-editor-footer');
   await until(()=>saveStatus.textContent==='Gespeichert','save confirmation is visible after save');
   await pause(2600);
   assert(saveStatus.textContent==='Gespeichert','save confirmation should remain for three seconds');
   await until(()=>!saveStatus.textContent&&getComputedStyle(nativeFooter).display==='none','three-second confirmation must release the footer');

   titleButton.click();
   titleInput.value='Titel beim Ausblenden';
   document.querySelector('.sticky-actions button[aria-label^="Schließen"]').click();
   await until(async()=>{return(await(await fetch('/test/state')).json()).closed},'free sticky did not close');
   assert((await(await fetch('/test/state')).json()).savedTitle==='Titel beim Ausblenden','hide must save the pending title before closing');
   document.getElementById('result').textContent='PASS standalone sticky without Outlook';
   return;
 }
 await until(()=>document.getElementById('file-links-list').textContent.includes('Reference.pdf'),'copied file link not displayed');
 const header=document.querySelector('.note-title-row'),actions=document.querySelector('.sticky-actions');

 // The status bar only uses space while a message is present.
 const footer=document.getElementById('native-editor-footer'),saveStatus=document.getElementById('autosave-status'),feedback=document.getElementById('native-editor-feedback');
 assert(getComputedStyle(footer).display==='none'&&footer.getBoundingClientRect().height===0,'an idle sticky must give up the entire footer space');
 const paper=document.querySelector('.note-editor-wrap'),paperBefore=paper.getBoundingClientRect();
 saveStatus.textContent='Gespeichert';
 assert(footer.getBoundingClientRect().height>0&&paper.getBoundingClientRect().height<paperBefore.height,'save status may temporarily use space');
 saveStatus.textContent='';feedback.textContent='An Outlook übergeben.';
 assert(footer.getBoundingClientRect().height>0,'native feedback must make the footer visible');
 feedback.textContent='';
 assert(footer.getBoundingClientRect().height===0&&Math.abs(paper.getBoundingClientRect().height-paperBefore.height)<0.5,'editor must regain all footer space');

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
 assert(footer.getBoundingClientRect().height===0,'completed file-link reads must leave the footer hidden');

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
   if(${process.env.MN_STICKY_PUFF_FAILURE==='1'}){
     await until(()=>document.getElementById('native-editor-feedback').textContent.includes('Test delete failure'),'failure must be visible');
     await until(()=>!close.disabled,'delete button restored');
     assert(!document.documentElement.classList.contains('sticky-delete-effect'),'paper restored after failure');
     assert(!document.querySelector('.sticky-delete-smoke'),'smoke removed after failure');
     assert(!(await(await fetch('/test/state')).json()).deleteEffect,'native opacity restored');
     close.dispatchEvent(new MouseEvent('click',{ctrlKey:true,bubbles:true}));
     await until(()=>!document.getElementById('note-delete-confirm').hidden,'second confirmation');
     document.getElementById('btn-note-delete-confirm').click();
   }
   await until(async()=>{return(await(await fetch('/test/state')).json()).deleted},'confirmed Control-click must delete copy');
 }else{
   close.click();await until(async()=>{return(await(await fetch('/test/state')).json()).closed},'hide did not flush and close');
   assert(!(await(await fetch('/test/state')).json()).deleted,'normal click must never delete');
 }
 document.getElementById('result').textContent='PASS sticky page: inherited rich editor, isolated autosave, palette/pin persistence, source mail and safe hide';
 }catch(e){document.getElementById('result').textContent='FAIL '+e.message+' '+e.stack;}});`;
 server=http.createServer(async(req,res)=>{
  const url=new URL(req.url,'http://localhost');let body='';for await(const chunk of req)body+=chunk;
  let input={};try{input=req.headers['content-type']?.includes('application/json')?JSON.parse(body||'{}'):Object.fromEntries(new URLSearchParams(body))}catch{}
  const reply=(data,status=200)=>{res.writeHead(status,{'Content-Type':'application/json'});res.end(JSON.stringify(data))};
  if(url.pathname==='/test/attention'){attentionRevision++;return reply({ok:true})}
  if(url.pathname==='/language/restart'){if(req.method!=='POST'||req.headers['x-mailnotes-language']!=='1')return reply({error:'missing_header'},403);languageRestarts++;return reply({ok:true});}
  if(url.pathname==='/language'){if(req.method==='POST'){if(req.headers['x-mailnotes-language']!=='1')return reply({error:'missing_header'},403);if(!['auto','de','en','nl'].includes(input.language))return reply({error:'invalid_language'},400);language=input.language;languageWrites++;}return reply({selected:language,language,activeLanguage:language,restartRequired:false});}
  if(url.pathname==='/sticky/external-open'){if(req.method!=='POST'||req.headers['x-mailnotes-editor-session']!=='session-token'||req.headers['x-mailnotes-sticky']!=='1')return reply({error:'missing_native_owner_header'},403);externalRequests.push(input);return reply({ok:true});}
  if(url.pathname==='/sticky/exchange/state')return reply({contacts:[{id:'recipient-test',name:'Receiver <b>One</b>'}]});
  if(url.pathname==='/sticky/exchange/send'){if(sentPacket)return reply({error:'duplicate'},400);sentPacket=input;return reply({id:'transfer-test'})}
  if(url.pathname==='/test/state')return reply({toolsPinned,deleteEffect,deleteAttempts,sentPacket,backlinkRequests,noteLinkCalls,rememberedNote,externalRequests,language,languageWrites,languageRestarts,savedTitle,savedTitleMarkup,ready,closed,saves,content,locked,mailRequests,color,topmost,originalWrites,collapsed,drags,deleted,policy,popupExpanded,popupCalls,images:Object.fromEntries(images),imagePickerCalls,opacity,ghost,appearanceWhileExpanded});
  if(url.pathname==='/test/backlinks-add'){backlinkItems=[{id:'11111111-1111-1111-1111-111111111111',url:'mailnotes-sticky:11111111-1111-1111-1111-111111111111',title:'Overview <img>'},{id:'22222222-2222-2222-2222-222222222222',url:'mailnotes-sticky:22222222-2222-2222-2222-222222222222',title:'Second source'}];backlinksRevision++;return reply({ok:true})}
  if(url.pathname==='/test/backlinks-rename'){backlinkItems[0].title='Renamed overview';backlinksRevision++;return reply({ok:true})}
  if(url.pathname==='/test/backlinks-remove-one'){backlinkItems.shift();backlinksRevision++;return reply({ok:true})}
  if(url.pathname==='/test/backlinks-clear'){backlinkItems=[];backlinksRevision++;return reply({ok:true})}
  if(url.pathname==='/test/note-link-buffer'){rememberedNote=noteURL;return reply({ok:true})}
  if(url.pathname==='/test/note-link-rename'){noteTargetTitle='Renamed project';return reply({ok:true})}
  if(url.pathname==='/test/note-link-delete'){noteTargetExists=false;return reply({ok:true})}
  if(url.pathname.startsWith('/sticky/note-link/')){
   const values=req.method==='GET'?Object.fromEntries(url.searchParams):input;
   if(req.headers['x-mailnotes-sticky']!=='1'||values.token!=='session-token'||values.id!=='test-sticky')return reply({message:'Session missing'},403);
   const kind=url.pathname.split('/').pop();noteLinkCalls.push({kind,...values});
   if(kind==='backlinks'){backlinkRequests++;return reply({revision:backlinksRevision,items:backlinkItems})}
   if(kind==='remember'){rememberedNote='mailnotes-sticky:11111111-1111-1111-1111-111111111111';return reply({ok:true,url:rememberedNote})}
   if(kind==='buffer')return reply({found:!!rememberedNote,url:rememberedNote,type:'sticky'});
   if(kind==='resolve')return reply({found:noteTargetExists,type:'sticky',title:noteTargetTitle,url:values.url});
   if(kind==='open')return reply(noteTargetExists?{ok:true}:{message:'The linked desktop note no longer exists.'},noteTargetExists?200:409);
  }
  if(url.pathname==='/test/ghost-recover'){ghost=false;return reply({ok:true})}
  if(url.pathname==='/test/drop'){filesRevision++;files=[{id:'f1',name:'reference.pdf',path:'/tmp/reference.pdf',platform:'macos',local:true}];return reply({ok:true})}
  if(url.pathname==='/test/fail'){failSave=true;return reply({ok:true})}if(url.pathname==='/test/recover'){failSave=false;return reply({ok:true})}
  if(url.pathname==='/sticky/delete-effect'){deleteEffect=input.enabled==='1';return reply({ok:true})}
  if(url.pathname==='/sticky/delete'){deleteAttempts++;if(process.env.MN_STICKY_PUFF_FAILURE==='1'&&deleteAttempts===1)return reply({message:'Test delete failure'},500);deleted=true;return reply({ok:true})}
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
  if(url.pathname==='/sticky/title'){savedTitle=input.title;savedTitleMarkup=input.titleMarkup||'';return reply({title:savedTitle,titleMarkup:savedTitleMarkup});}
  if(url.pathname==='/sticky/file-picker'){filePickerCalls++;filesRevision++;return reply({ok:true});}
  if(url.pathname==='/sticky/session')return reply({supportsToolbarPreference:true,toolsPinned,supportsDeleteEffect:puffMode,deleteEffect,supportsExchange:exchangeMode||toolbarMode,supportsFileLinkPicker:standalone||toolbarMode,supportsNoteLinks:noteLinksMode||toolbarMode,supportsNoteBacklinks:backlinkMode||layoutMode,backlinksRevision,supportsTitleEditing:standalone||sourceTitleTest,supportsTitleMarkup:true,titleMarkup:savedTitleMarkup,supportsAppearance:true,opacity,ghost,supportsNativeImages:true,supportsPopup:true,popupExpanded,windowWidth:popupExpanded?360:260,windowHeight:popupExpanded?420:120,supportsPolicies:toolbarMode||process.env.MN_STICKY_TOOLBAR_DEFAULT_TEST==='1'||receivedMode||sourceTitleTest||Boolean(process.env.MN_STICKY_POLICIES_TEST),policy,supportsCollapse:true,borderless:true,collapsed,state:closed?'closed':'open',identity,filesRevision,modifiedAt,attentionRevision,ready,closeRequested:false,closeRevision:0,color,topmost,sourceMailId:standalone?'':'source-id'});
  if(url.pathname==='/sticky/files')return reply({ok:true,files:standalone
   ? (filePickerCalls ? [{id:'free-file',name:'Referenz.pdf',path:'/tmp/Referenz.pdf',local:true}] : [])
   : [{id:'copy-file',name:'Reference.pdf',path:'/tmp/Reference.pdf',local:true}]});
  if(url.pathname==='/sticky/files/check')return reply({ok:true,available:true});
  if(url.pathname==='/sticky/mail'){mailRequests.push('source-id');return reply({ok:true})}
  if(url.pathname==='/sticky/options'){if(input.toolsPinned!==undefined)toolsPinned=input.toolsPinned==='1';if(input.opacity!==undefined){opacity=Number(input.opacity);ghost=input.ghost==='1';appearanceWhileExpanded=popupExpanded;}if(input.color)color=input.color;if(input.topmost!==undefined)topmost=input.topmost==='1';return reply({ok:true})}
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
   revision++;content=input.content;locked=input.lockAfterSave===true;modifiedAt='2026-12-10T12:00:00Z';return reply({saved:true,revision,mailNotesId:'note-A',isLocked:locked,modifiedAt});
  }
  if(url.pathname==='/sticky/note')return reply({found:true,mailNotesId:'note-A',revision,content,links:standalone?'':'mailnotes:51cab944-0920-4f5e-a5e7-34672f3a01d1',isLocked:locked,isFavorite:false,images:Array.from(images.values()).map(({imageId,mediaType})=>({imageId,mediaType})),reminderUtc:'',completedUtc:'',createdAt:'2026-12-08T08:00:00Z',modifiedAt});
  if(url.pathname==='/note/lock/settings')return reply({enabled:process.env.MN_STICKY_LOCK_TEST==='1'});
  if(url.pathname==='/sticky/lock'){const p=new URLSearchParams(body);if(Number(p.get('expectedRevision'))!==revision)return reply({error:'conflict'},409);locked=p.get('locked')==='true';revision++;return reply({locked,revision});}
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
   let data=fs.readFileSync(file);if(file.endsWith('editor.html'))data=Buffer.from(data.toString().replace('</body>','<pre id="result" style="display:none">RUNNING</pre><script>'+test+'</script></body>'));
   return res.end(data);
  }
  reply({ok:true});
 });
 await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
 const url='http://127.0.0.1:'+server.address().port+'/editor.html?nativeEditor=session-token&sticky=test-sticky';
 const complete=process.env.MN_STICKY_TOOLBAR_DEFAULT_TEST==='1'?'PASS sticky toolbar default':process.env.MN_STICKY_TOOLBAR_TEST==='1'?'PASS sticky toolbar':process.env.MN_STICKY_LOCKED_DELETE_TEST==='1'?'PASS locked desktop deletion':process.env.MN_STICKY_LOCK_TEST==='1'?'PASS sticky desktop lock':layoutMode?'PASS sticky link layout':exchangeMode?'PASS desktop exchange':backlinkMode?'PASS desktop backlinks':noteLinksMode?'PASS desktop note links':process.env.MN_STICKY_LINKS_TEST?'PASS sticky links':process.env.MN_LANGUAGE?'PASS language '+process.env.MN_LANGUAGE:process.env.MN_STICKY_ATTENTION_TEST==='1'?'PASS sticky attention':sourceTitleTest?'PASS title layout':standalone?'PASS standalone sticky':process.env.MN_STICKY_APPEARANCE_TEST?'PASS sticky appearance':process.env.MN_STICKY_IMAGES_TEST?'PASS sticky images':'PASS sticky page';
 if(process.env.MN_WEBKIT_FIXTURE){
   const execFile=require('util').promisify(require('child_process').execFile);
   try { console.log((await execFile(process.env.MN_WEBKIT_FIXTURE,[url,complete,...(layoutMode?[process.env.MN_VIEWPORT_WIDTH||'420',process.env.MN_VIEWPORT_HEIGHT||'640']:[])],{timeout:35000})).stdout.trim()); }
   catch(error) { throw new Error(error.stdout || error.message); }
 }else console.log(await require(root+'/scripts/run-browser-fixture.cjs')({chrome:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',url,profile:path.join(temp,'profile'),complete,timeout:25000,viewport:{width:Number(process.env.MN_VIEWPORT_WIDTH||420),height:Number(process.env.MN_VIEWPORT_HEIGHT||640)},screenshot:path.join(temp,'Native-Editor-Test.png')}));
} finally {if(server)await new Promise(r=>server.close(r));if(process.env.MN_KEEP_ARTIFACTS)console.log('Fixture artifacts: '+temp);else fs.rmSync(temp,{recursive:true,force:true})}
})().catch(e=>{console.error(e);process.exitCode=1});
