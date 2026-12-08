const PERSON_NAME_LETTER = new RegExp('^\\p{L}$', 'u');
const AgentUrl='https://localhost:48571';
let holdComparison=false,releaseComparison,failComparison=false,currentFound=true;
const firstHistoricalSnapshot={content:'**Früher** [color=red]*kursiv*[/color] <img src=x onerror=alert(1)>\n- [x] Testaufgabe\n![Bild](mailnotes-image:51cab944-0920-4f5e-a5e7-34672f3a01d1)',links:'["https://example.com"]',images:[{imageId:'51cab944-0920-4f5e-a5e7-34672f3a01d1'}],fileLinks:[{path:'/alter/pfad.pdf',platform:'macos'}]};
let historicalSnapshot=firstHistoricalSnapshot,comparisonState={...firstHistoricalSnapshot,content:'**Aktuell** neuer Text',fileLinks:[{path:'/neuer/pfad.pdf',platform:'macos'}]};
let calls=[],serverEnabled=false,flushOK=true,reloads=0,conflict=false,failClose=false,context={mailNotesId:'m1',revision:7,key:'mail1:0'},interval;
window.setInterval=fn=>{interval=fn;return 1;};
function log(){}function getEditorText(){return document.getElementById('note-content').textContent;}
let loadedNoteIdentity={messageId:'old-mail',itemId:'old-item'},currentMailNotesId='old-note',itemChangeSequence=1,noteImageState={revision:4,uploads:new Map(),conflict:false},currentReminderUTC='',currentCompletedUTC='';
function getCurrentMailSnapshot(){throw Error('Autosave must use loaded identity, not current Outlook selection');}
async function fetch(url,options={}){
 const parsed=new URL(url),params=options.body instanceof URLSearchParams?Object.fromEntries(options.body):typeof options.body==='string'?JSON.parse(options.body):{};
 calls.push({path:parsed.pathname,method:options.method||'GET',params,query:Object.fromEntries(parsed.searchParams),keepalive:options.keepalive,headers:options.headers});
 let status=200,data={ok:true};
 if(parsed.pathname==='/versioning'){if(options.method==='POST')serverEnabled=params.enabled==='1';data={enabled:serverEnabled,maxVersionsPerNote:50,retentionDays:365};}
 if(parsed.pathname==='/note/versions/current')data={number:4,finalizedUtc:'2026-01-01T15:00:00Z',pending:false};
 if(parsed.pathname==='/note/versions/close'&&failClose)status=500;
 if(parsed.pathname==='/note/versions')data={versions:[{id:'v1',number:3,finalizedUtc:'2026-12-02T14:15:00Z',createdUtc:'2026-12-03T08:00:00Z',provisional:false},{id:'42:delete:example',createdUtc:'2026-12-08T07:04:00Z',provisional:false}]};
 if(parsed.pathname==='/note/versions/item') {
  const baseline=(parsed.searchParams.get('versionId')||'').startsWith('B:');
  if(baseline&&holdComparison)await new Promise(resolve=>{releaseComparison=resolve;});
  if(baseline&&failComparison)status=500;
  if(baseline&&!currentFound){status=400;data={error:"version_not_found"};}
  else data={snapshot:baseline?comparisonState:historicalSnapshot};
 }
 if(parsed.pathname==='/filelinks')data={ok:true,files:comparisonState.fileLinks};
 if(parsed.pathname==='/note/versions/restore'&&conflict)status=409;
 if(parsed.pathname==='/note')data=options.method==='POST'?{saved:true,revision:9}:{found:currentFound,revision:context.revision,...comparisonState};
 return new Response(JSON.stringify(data),{status,headers:{'Content-Type':'application/json'}});
}
function assert(value,message){if(!value)throw Error(message);}
const wait=()=>new Promise(r=>setTimeout(r,20));
let locked=false;
const noteHistory=new NoteHistoryClient({url:AgentUrl,locked:()=>locked,context:()=>context,flush:async()=>flushOK,reload:async()=>{reloads++;},render:(target,source,imageUrl)=>renderNoteMarkdownInto(target,source,{readOnly:true,imageUrl})});
(async()=>{try{
 runNoteHistoryDiffTests();
 noteHistory.initialize();noteHistory.setSupported(true);await wait();await noteHistory.open('m1');
 const toggle=document.getElementById('versioning-enabled');assert(!toggle.checked&&!document.getElementById('versioning-settings').hidden,'opt-in is off and available');
 assert(!calls.some(c=>c.path.endsWith('/begin')),'disabled feature must not start recording');
 noteHistory.setSavedAt('2026-12-04T11:30:00Z');
 assert(!document.getElementById('note-version-label').hidden&&document.getElementById('note-version-label').textContent.includes('Gespeichert:')&&document.getElementById('note-version-label').textContent.includes('Uhr'),'disabled recording shows saved timestamp');
 noteHistory.setSavedAt('');assert(document.getElementById('note-version-label').hidden,'empty note clears saved timestamp');
 noteHistory.setSavedAt('invalid');assert(document.getElementById('note-version-label').hidden,'invalid timestamp stays hidden');
 noteHistory.setSavedAt('2026-12-04T11:31:00Z');

 toggle.checked=true;toggle.dispatchEvent(new Event('change'));await wait();assert(toggle.checked&&serverEnabled,'toggle persists agent setting');
 assert(calls.some(c=>c.path.endsWith('/begin')&&c.params.mailNotesId==='m1'),'enable captures current baseline');
 const label=document.getElementById('note-version-label');assert(!label.hidden&&label.textContent.includes('Version 4')&&label.textContent.includes('Uhr'),'finalized version shows number/date');
 noteHistory.changed();assert(label.textContent==='Version 5','first change increments number without date');noteHistory.changed();assert(label.textContent==='Version 5','multiple edits keep draft number');
 let session=noteHistory.sessionId;context={mailNotesId:'m2',revision:0,key:'mail2:1'};await noteHistory.open('m2');assert(noteHistory.sessionId!==session,'new edit token per mail');
 assert(calls.some(c=>c.path.endsWith('/close')&&c.params.sessionId===session),'mail change closes previous edit');
 session=noteHistory.sessionId;failClose=true;context={mailNotesId:'m3',revision:1,key:'mail3:2'};await noteHistory.open('m3');failClose=false;assert(noteHistory.sessionId!==session,'failed close must not reuse token for another note');
 flushOK=false;const configWrites=calls.filter(c=>c.path==='/versioning'&&c.method==='POST').length;toggle.checked=false;toggle.dispatchEvent(new Event('change'));await wait();assert(toggle.checked&&calls.filter(c=>c.path==='/versioning'&&c.method==='POST').length===configWrites,'failed save must block disabling');flushOK=true;
 await noteHistory.show();await wait();let dialog=document.getElementById('note-history-dialog');assert(calls.some(c=>c.path==='/note/versions/item'),'historical payload loaded lazily');assert(dialog&&dialog.querySelector('.note-history-preview').textContent.includes('<img'),'readonly historical text');assert(dialog.querySelectorAll('img').length===1,'historical content must not execute HTML');assert(dialog.querySelector('strong').textContent==='Früher'&&dialog.querySelector('em')&&dialog.querySelector('[data-note-color=red]'),'preview uses normal formatting');assert(dialog.querySelector('select').textContent.includes('Version 3'),'historical number shown');assert(dialog.querySelectorAll('select option')[1].textContent.startsWith('Stand vor dem Löschen · '),'deletion snapshot clearly labelled');const historicalImage=dialog.querySelector('img');assert(historicalImage.src.includes('/note/versions/image?')&&historicalImage.src.includes('versionId=v1'),'preview loads historical image only');const historicalTask=dialog.querySelector('[role=checkbox]');assert(historicalTask.getAttribute('aria-disabled')==='true'&&!historicalTask.hasAttribute('tabindex'),'historical tasks cannot be edited');assert(dialog.textContent.includes('/alter/pfad.pdf'),'historical file links visible');
 const modes=dialog.querySelectorAll('.note-history-modes button');const writesBeforeCompare=calls.filter(c=>c.method!=='GET').length;
 holdComparison=true;modes[1].click();await wait();assert(typeof releaseComparison==='function','comparison opening state loads lazily');modes[0].click();await wait();releaseComparison();holdComparison=false;await wait();assert(!dialog.querySelector('.note-history-diff')&&dialog.querySelector('strong').textContent==='Früher','late comparison response never replaces preview');
 modes[1].click();await wait();assert(dialog.querySelector('del').textContent.includes('Früher')&&dialog.querySelector('ins').textContent.includes('Aktuell'),'comparison shows previous removals and current additions');assert(dialog.textContent.includes('/alter/pfad.pdf')&&dialog.textContent.includes('/neuer/pfad.pdf'),'comparison covers historical and current file links');assert(calls.filter(c=>c.method!=='GET').length===writesBeforeCompare,'comparison makes no save, restore or history mutation requests');assert(calls.filter(c=>c.path==='/note/versions/item'&&(c.query.versionId||'').startsWith('B:')).length===1,'opening snapshot is reused while switching modes');
 modes[0].click();await wait();assert(dialog.querySelector('strong').textContent==='Früher'&&!dialog.querySelector('ins,del'),'formatted preview still available after comparison');
 conflict=true;dialog.querySelector('.note-image-actions button').click();await wait();assert(dialog.isConnected&&dialog.textContent.includes('geändert')&&reloads===0,'restore conflict keeps preview and live state');
 conflict=false;dialog.querySelector('.note-image-actions button').click();await wait();assert(!dialog.isConnected&&reloads===1,'successful restore reloads note');
 const restore=calls.filter(c=>c.path.endsWith('/restore')).pop();assert(restore.params.expectedRevision==='1'&&restore.params.mailNotesId==='m3','restore targets selected note/revision');
 await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');context={mailNotesId:'m4',revision:2,key:'mail4:3'};const beforeRestores=calls.filter(c=>c.path.endsWith('/restore')).length;dialog.querySelector('.note-image-actions button').click();await wait();assert(calls.filter(c=>c.path.endsWith('/restore')).length===beforeRestores&&dialog.textContent.includes('gewechselt'),'mail change blocks stale restore');dialog.querySelector('.note-image-actions button:last-child').click();
 await noteHistory.open('m4');await interval();await wait();assert(calls.some(c=>c.path.endsWith('/touch')&&c.params.mailNotesId==='m4'),'heartbeat keeps idle edit alive');
 serverEnabled=false;await interval();await wait();assert(!toggle.checked,'setting changes from other panes become visible');assert(label.textContent.includes('Gespeichert:')&&!label.hidden,'disabling returns to saved timestamp');
 serverEnabled=true;await noteHistory.refresh();session=noteHistory.sessionId;window.dispatchEvent(new Event('pagehide'));await wait();assert(calls.some(c=>c.path.endsWith('/close')&&c.params.sessionId===session&&c.keepalive),'pagehide sends durable closing intent');
 document.getElementById('note-content').textContent='Notiz der alten Mail';const snapshot=createNoteSaveSnapshot(3);assert(snapshot.messageId==='old-mail'&&snapshot.mailNotesId==='old-note','autosave identity belongs to loaded note');assert(snapshot.historySessionId===noteHistory.sessionId,'autosave carries session token');
 await saveNoteWithImages(snapshot,noteImageState);assert(calls.filter(c=>c.path==='/note').pop().params.historySessionId===session,'JSON autosave includes history session');snapshot.imageState=null;await saveNoteSnapshot(snapshot);assert(calls.filter(c=>c.path==='/note').pop().params.historySessionId===session,'legacy form autosave includes history session');
 serverEnabled=false;await noteHistory.refresh();await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');dialog.querySelectorAll('.note-history-modes button')[1].click();await wait();assert(calls.some(c=>c.path==='/filelinks'&&c.headers?.['X-MailNotes-FileLinks']==='1'),'disabled recording comparison reads existing note and file links safely');assert(dialog.querySelector('ins'),'comparison stays available with recording disabled');dialog.querySelector('.note-image-actions button:last-child').click();
 currentFound=false;await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');dialog.querySelectorAll('.note-history-modes button')[1].click();await wait();assert(dialog.querySelector('del')&&!dialog.querySelector('ins'),'missing current note compares against an empty note');dialog.querySelector('.note-image-actions button:last-child').click();currentFound=true;
 serverEnabled=true;await noteHistory.refresh();currentFound=false;await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');dialog.querySelectorAll('.note-history-modes button')[1].click();await wait();assert(dialog.querySelector('del')&&!dialog.querySelector('ins')&&!dialog.textContent.includes('HTTP 400'),'deleted note baseline falls back safely with recording enabled');dialog.querySelector('.note-image-actions button:last-child').click();currentFound=true;
 failComparison=true;await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');dialog.querySelectorAll('.note-history-modes button')[1].click();await wait();assert(dialog.textContent.includes('500')&&dialog.querySelector('.note-image-actions button').disabled,'comparison fetch failure does not enable restore');dialog.querySelectorAll('.note-history-modes button')[0].click();await wait();assert(dialog.querySelector('strong').textContent==='Früher'&&!dialog.querySelector('.note-image-actions button').disabled,'preview remains usable after comparison failure');dialog.querySelector('.note-image-actions button:last-child').click();failComparison=false;
 await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');holdComparison=true;dialog.querySelectorAll('.note-history-modes button')[1].click();await wait();context={mailNotesId:'m5',revision:2,key:'mail5:4'};releaseComparison();holdComparison=false;await wait();assert(!dialog.querySelector('ins,del')&&dialog.querySelector('.note-image-actions button').disabled,'mail change blocks a stale comparison result');dialog.querySelector('.note-image-actions button:last-child').click();
 locked=true;await noteHistory.show();await wait();dialog=document.getElementById('note-history-dialog');assert(dialog.querySelector('.note-history-preview').textContent&&dialog.querySelector('.note-image-actions button').disabled,'locked note keeps preview and disables restore');const beforeLockedRestore=calls.filter(c=>c.path.endsWith('/restore')).length;dialog.querySelector('.note-image-actions button').disabled=false;dialog.querySelector('.note-image-actions button').click();await wait();assert(calls.filter(c=>c.path.endsWith('/restore')).length===beforeLockedRestore&&dialog.textContent.includes('entsperren'),'stale restore action remains guarded');dialog.querySelector('.note-image-actions button:last-child').click();locked=false;
 noteHistory.setSupported(false);assert(document.getElementById('versioning-settings').hidden&&document.getElementById('btn-note-history').hidden,'older agents degrade gracefully');
 if (historyDiffDemo) {
  historicalSnapshot={content:'## Vertragsnotiz\n\nBitte **bis Montag** prüfen.\n- [ ] Rückruf bei @Steffen Krause\n\n#Vertrag',links:'[]',images:[],fileLinks:[{path:'/Verträge/Entwurf.pdf'}]};
  comparisonState={content:'## Vertragsnotiz\n\nBitte **bis Dienstag** prüfen und freigeben.\n- [x] Rückruf bei @Steffen Krause\n\n#Vertrag #Freigabe',links:'[]',images:[],fileLinks:[{path:'/Verträge/Vertrag.pdf'}]};
  serverEnabled=true;noteHistory.setSupported(true);context={mailNotesId:'demo',revision:4,key:'demo:5'};await noteHistory.open('demo');await noteHistory.show();await wait();document.querySelectorAll('#note-history-dialog .note-history-modes button')[1].click();await wait();
 }
 document.getElementById('result').textContent='PASS version history client: bounded rich-text comparison, readonly tasks/images/links, immutable opening state, stale requests, disabled recording, preview/restore regression, opt-in persistence, session boundaries, failed close/save, readonly preview, restore conflicts/mail changes, heartbeat, pagehide and correct autosave identity/session payloads';
}catch(e){document.getElementById('result').textContent='FAIL version history client '+e.stack;}})();
