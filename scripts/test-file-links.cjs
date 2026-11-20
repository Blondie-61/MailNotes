const fs = require('fs'), path = require('path'), os = require('os'), ts = require('typescript');
const { execFileSync } = require('child_process');
const { pathToFileURL } = require('url');
const root = process.cwd();
const temp = fs.mkdtempSync(path.join(os.tmpdir(), 'mailnotes-files-test-'));
const source = fs.readFileSync(path.join(root, 'src/taskpane/outlook.ts'), 'utf8');
const section = source.slice(source.indexOf('type StoredFileLink ='), source.indexOf('async function renderLinks('));
const setup = `
const AgentUrl='https://localhost:48571'; let itemChangeSequence=1,currentMailNotesId='original',currentNoteExists=true,autosaveSuppressed=false,autosaveRevision=0;
let saved=0,posts=[],listResolver=null,mode='selection',sessionStates=[],fileListReads=0;
function getCurrentMailSnapshot(){return {};}
async function requestAutosave(){saved++;return true;}
function createCopyButton(path,title){const b=document.createElement('button');b.title=title;return b;}
function assert(v,m){if(!v)throw Error(m);}
async function fetch(url, options){
const u=new URL(url); assert(options.headers['X-MailNotes-FileLinks']==='1','explicit header absent');
if(u.pathname==='/filelinks/window'){posts.push(u.searchParams.get('mailNotesId'));if(mode!=='progress'){currentMailNotesId='other';itemChangeSequence++;}return {ok:true,json:async()=>({ok:true,token:'t'})};}
if(u.pathname==='/filelinks/session') {assert(fileLinkWindowActive,'window session ended before user close'); return {ok:true,json:async()=>({ok:true,...(sessionStates.shift()||{state:'done',revision:0})})};}
if(u.pathname==='/filelinks' && mode==='stale'){return new Promise(resolve=>{listResolver=()=>resolve({ok:true,json:async()=>({ok:true,files:[{id:'stale',name:'wrong-note',path:'/secret',local:false}]})});});}
if(u.pathname==='/filelinks' && options.method==='DELETE'){posts.push('remove:'+u.searchParams.get('mailNotesId'));return {ok:true,json:async()=>({ok:true})};}
if(u.pathname==='/filelinks'){fileListReads++;return {ok:true,json:async()=>({ok:true,files:[{id:'a',name:'<img src=x onerror=alert(1)>',path:'/tmp/one',local:true},{id:'b',name:'foreign',path:'C:/test',local:false}]})};}
if(u.pathname==='/filelinks/check')return {ok:true,json:async()=>({ok:true,available:true})};
if(u.pathname==='/filelinks/open'){posts.push('open:'+u.searchParams.get('mailNotesId'));return {ok:true,json:async()=>({ok:true})};}
throw Error('unexpected '+u.pathname);
}
`;
const tests = `
(async()=>{try{
fileLinksSupported=true;
await openFileLinkWindow(); assert(saved===1&&posts[0]==='original','selection must bind to mail saved before opening');assert(document.getElementById('file-links-list').children.length===0,'switched mail must not be overwritten after selection');
mode='progress';currentMailNotesId='progress-mail';itemChangeSequence++;fileListReads=0;sessionStates=[{state:'waiting',revision:1},{state:'waiting',revision:2},{state:'done',revision:2}];await openFileLinkWindow();assert(fileListReads>=3,'saved batches must update links before and on user close');
mode='stale';const pending=renderFileLinks(itemChangeSequence);currentMailNotesId='third';itemChangeSequence++;listResolver();await pending;assert(!document.getElementById('file-links-list').textContent.includes('wrong-note'),'stale list rendered on another mail');
mode='list';await renderFileLinks(itemChangeSequence);assert(document.querySelectorAll('.file-link-row').length===2,'file rows missing');assert(!document.querySelector('img'),'filename parsed as HTML');assert(document.getElementById('file-links-warning').textContent.includes('1 Datei'),'foreign-platform link warning missing');
document.querySelector('.file-link-row a').click();await Promise.resolve();assert(posts.includes('open:third'),'open lost originating note');
document.getElementById('result').textContent='PASS persistent window, incremental save updates, originating mail binding, selection after mail switch, stale responses, safe filenames, availability and native open request';
}catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();`;
try {
 const script=ts.transpileModule(setup+section+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
 const file=path.join(temp,'test.html');fs.writeFileSync(file,'<!doctype html><div id="file-links-feedback" hidden></div><div id="file-links-warning" hidden></div><div id="file-links-list"></div><pre id="result">RUNNING</pre><script>'+script+'</script>');
 const chrome=process.env.MAILNOTES_TEST_CHROME || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';
 const dom=execFileSync(chrome,['--headless','--user-data-dir='+path.join(temp,'profile'),'--virtual-time-budget=10000','--dump-dom',pathToFileURL(file).href],{encoding:'utf8',timeout:20000,stdio:['ignore','pipe','pipe']});
 const result=dom.match(/<pre id="result">([\s\S]*?)<\/pre>/)?.[1];if(!result?.startsWith('PASS '))throw Error(result||'Browser test did not finish');console.log(result);
}finally{fs.rmSync(temp,{recursive:true,force:true});}
