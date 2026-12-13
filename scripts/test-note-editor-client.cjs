const fs=require('fs'),vm=require('vm'),ts=require('typescript');
const assert=require('assert/strict');
(async()=>{
const button={hidden:true,disabled:false,title:'',listeners:{},addEventListener(t,f){this.listeners[t]=f},setAttribute(){}};
const status={hidden:true};let context={key:'A',mailNotesId:'A'},external=false,opening=false,externalPaints=0,prepared=0,left=0,transferred=0,reloaded=0,requests=[],serverState='open',mailLinkPending=false,openedLinks=[];
const i18n=vm.runInNewContext(ts.transpileModule(require("./i18n-test-source.cjs")+'\n;({uiText,uiLocale});',{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText);
const sandbox={require:id=>{if(id!=="../i18n")throw Error("Unexpected module: "+id);return i18n;},exports:{},AbortController,URLSearchParams,console,document:{getElementById:id=>id==='btn-note-editor'?button:status},window:{setInterval(){},setTimeout,clearTimeout},fetch:async(url,init)=>{requests.push([url,init]);return{ok:true,json:async()=>url.includes('/editor/open')?{token:'tokenA'}:url.includes('/editor/state')?{externallyEdited:serverState==='open'}:url.includes('/editor/session')?{state:serverState,mailLinkPending}:url.endsWith('/editor/mail-link/take')?(mailLinkPending=false,{url:'mailnotes:target-A'}):{ok:true}}}};
vm.runInNewContext(ts.transpileModule(fs.readFileSync(require('path').join(__dirname,'../src/taskpane/noteEditorClient.ts'),'utf8'),{compilerOptions:{module:ts.ModuleKind.CommonJS,target:ts.ScriptTarget.ES2020}}).outputText,sandbox);
const C=sandbox.exports.NoteEditorClient;const client=new C({url:'https://localhost:48571',context:()=>context,prepare:async()=>{prepared++;assert(opening);return true},beforeOpen:async()=>{left++},hasChanges:()=>true,openMailLink:async url=>{openedLinks.push(url)},transferred:()=>{transferred++},external:(a,b)=>{externalPaints++;external=a;opening=b},reload:async()=>{reloaded++},notice:m=>{throw Error(m)}});
client.initialize();client.setSupported(true);assert(!button.hidden);await client.toggle();assert.equal(prepared,1);assert.equal(left,1);assert.equal(transferred,1);assert(external);assert(!opening);assert(!status.hidden);assert.equal(new URLSearchParams(requests[0][1].body).get('edited'),'1');
let observedReadonly=false,observerReloads=0;const observer=new C({...client.options,external:(a)=>{observedReadonly=a},reload:async()=>{observerReloads++},hasChanges:()=>false,notice:()=>{}});observer.setSupported(true);observer.observe('A',true);assert(observedReadonly,'new window starts readonly from note response');await observer.poll();assert(observedReadonly);serverState='closed';await observer.poll();assert(!observedReadonly);assert.equal(observerReloads,1);serverState='open';await observer.poll();observer.options.hasChanges=()=>true;serverState='closed';await observer.poll();assert.equal(observerReloads,1,'local draft must not be discarded on external close');serverState='open';
mailLinkPending=true;await client.poll();await client.poll();assert.deepEqual(openedLinks,['mailnotes:target-A'],'native mail link delivered to Outlook once');
const paintsBeforePoll=externalPaints;await client.poll();await client.poll();assert.equal(externalPaints,paintsBeforePoll,'unchanged polling must not repaint editor state');
context={key:'B',mailNotesId:'B'};client.refresh();assert(!external);assert(status.hidden);context={key:'A',mailNotesId:'A'};client.refresh();assert(external);
await client.toggle();assert(requests.some(r=>r[0].endsWith('/editor/close-request')));serverState='closed';await client.poll();assert(!external);assert.equal(reloaded,1);
let release;client.options.prepare=()=>new Promise(r=>release=r);const pending=client.toggle();context={key:'B',mailNotesId:'B'};release(true);await pending;assert(!external);assert(!opening);assert.equal(requests.filter(r=>r[0].endsWith('/editor/open')).length,1);
client.token='obsolete';client.mailId=context.mailNotesId;client.paint();sandbox.fetch=async()=>({ok:false,status:409,json:async()=>({error:'editor_session_invalid',message:'Sitzung ungueltig'})});client.options.notice=()=>{};await client.poll();assert(!external);assert.equal(reloaded,2);
requests=[];context={key:'A',mailNotesId:'A'};let notices=[];client.options.notice=m=>notices.push(m);client.options.prepare=async()=>true;
sandbox.fetch=async(url,init)=>{requests.push([url,init]);return {ok:true,json:async()=>({ok:true,id:'copy-A'})}};
client.setStickySupported(true);const oldLeft=left,oldTransfer=transferred;
await client.toggle(true);assert.equal(requests.length,1);assert(requests[0][0].endsWith('/sticky/create-direct'));assert.equal(requests[0][1].headers['X-MailNotes-Sticky'],'1');assert.equal(new URLSearchParams(requests[0][1].body).get('color'),'white');assert.equal(left,oldLeft);assert.equal(transferred,oldTransfer);assert(!external);assert(!opening);assert(notices.at(-1).includes('Haftnotiz'));
client.observe('A',true);requests=[];await client.toggle(true);assert.equal(requests.length,0,'never copy stale source while large editor owns note');assert(notices.at(-1).includes('zuerst schließen'));client.observe('A',false);
let cancelledMenu=false;await button.listeners.contextmenu({ctrlKey:true,preventDefault:()=>cancelledMenu=true});await new Promise(r=>setTimeout(r,0));assert(cancelledMenu);assert(requests.some(r=>r[0].endsWith('/sticky/create-direct')));
// A fast response must not allow the second event of the same macOS gesture
// to create another independent desktop copy. Exercise both browser orders.
const settle=()=>new Promise(r=>setTimeout(r,0));
for(const order of [['click','contextmenu'],['contextmenu','click']]){
  requests=[];button.listeners.pointerdown({});button.listeners.mousedown({});
  button.listeners[order[0]]({ctrlKey:true,preventDefault(){}});await settle();
  assert.equal(opening,false,'first copy has already completed');
  button.listeners[order[1]]({ctrlKey:true,preventDefault(){}});await settle();
  assert.equal(requests.filter(r=>r[0].endsWith('/sticky/create-direct')).length,1,'one Control-click must create exactly one desktop copy: '+order.join('/'));
  button.listeners.pointerdown({});button.listeners.mousedown({});
  button.listeners[order[0]]({ctrlKey:true,preventDefault(){}});await settle();
  assert.equal(requests.filter(r=>r[0].endsWith('/sticky/create-direct')).length,2,'a fresh physical gesture must still create a new copy');
}
requests=[];button.listeners.keydown({key:'Enter'});button.listeners.click({ctrlKey:false});await settle();
assert(requests.some(r=>r[0].endsWith('/editor/open')),'ordinary click must still open the large editor');
client.token='';client.mailId='';client.paint();
console.log('PASS Control-click desktop copy: both click/contextmenu orders deduplicated after fast response, next gesture preserved');
requests=[];client.options.prepare=async()=>false;await client.toggle(true);assert.equal(requests.length,0,'failed save prevents direct copy');
client.options.prepare=()=>new Promise(r=>release=r);context={key:'A',mailNotesId:'A'};const copying=client.toggle(true);context={key:'B',mailNotesId:'B'};release(true);await copying;assert.equal(requests.length,0,'mail switch cannot copy a different note');
console.log('PASS source editor handoff: flush/history, dirty transfer, current-note readonly, other-note editing, close/reload and mail-switch race');
})().catch(e=>{console.error(e);process.exitCode=1});
