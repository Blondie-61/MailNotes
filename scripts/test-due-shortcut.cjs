const fs = require('fs'), os = require('os'), path = require('path'), ts = require('typescript');
const {execFileSync} = require('child_process');
const {pathToFileURL} = require('url');
const project = path.resolve(__dirname, '..');
const source = fs.readFileSync(path.join(project, 'src/taskpane/outlook.ts'), 'utf8');
const ast = ts.createSourceFile('outlook.ts', source, ts.ScriptTarget.Latest, true);
const names = ['setFavoritesFilterActive','setActiveTags','setActivePersons','closeTagPanel','closePersonPanel','clearSearchResults','clearSearch','selectReminderFilter','showAllDueReminders','refreshSearchForCurrentState','searchNotes','refreshDueCount','updateNoteWorkflowUI','renderReminderFilterCount'];
const functions = names.map(name => {
 const node=ast.statements.find(n=>ts.isFunctionDeclaration(n)&&n.name?.text===name);
 if(!node) throw Error('Function missing: '+name);
 return node.getText(ast);
}).join('\n');
const html = fs.readFileSync(path.join(project,'src/taskpane/taskpane.html'),'utf8');
const section = html.match(/<section class="card search-card">[\s\S]*?<\/section>/)[0];
const setup = `
const AgentUrl='https://localhost:48571';
let favoritesFilterActive=false,dueFilterActive=false,reminderFilterState='off',activeTags=[],activePersons=[],searchTimer,searchSequence=0;
let tagPanelOpen=false,personPanelOpen=false,noteWorkflowSupported=true,currentCompletedUTC='',currentReminderUTC='',autosaveSuppressed=false,noteLoadSequence=null,itemChangeSequence=0;
let dueCountRequestSequence=0,dueCount=0,overdueReminderCount=0,futureReminderCount=0,completedReminderCount=null,count=2,counts=null,requests=[],painted=[],resolveOld;
function assert(ok,text){if(!ok)throw Error(text);}
function getCurrentMailSnapshot(){return {};}
function setText(id,text){const n=document.getElementById(id);if(n)n.textContent=text;}
function setInfoText(id,text){setText(id,text);}
function renderSearchResults(items){painted.push(items.map(x=>x.subject).join(','));}
async function fetch(url){
 if(url.endsWith('/reminders/count'))return {ok:true,json:async()=>counts||({count,dueCount:count})};
 requests.push(url);
 if(new URL(url).searchParams.get('q')==='old')return new Promise(resolve=>{resolveOld=()=>resolve({ok:true,json:async()=>({items:[{subject:'OLD'}]})});});
 return {ok:true,json:async()=>({items:[{subject:'DUE'}]})};
}
`;
const tests = `
(async()=>{try{
 const action=document.getElementById('reminder-due-action');action.addEventListener('click',showAllDueReminders);
 await refreshDueCount();assert(action.textContent==='↺ 2 fällig','initial due label');
 count=3;await refreshDueCount();assert(document.getElementById('reminder-due-action')===action&&action.textContent==='↺ 3 fällig','count refresh must preserve clickable button');
 setFavoritesFilterActive(true);setActiveTags([{name:'Tag',normalizedName:'tag'}]);setActivePersons([{name:'Person',normalizedName:'person'}]);
 dueFilterActive=true;reminderFilterState='completed';tagPanelOpen=personPanelOpen=true;
 for(const id of ['tag-filter-panel','person-filter-panel','reminder-filter-panel'])document.getElementById(id).hidden=false;
 document.getElementById('search-input').value='old';
 const old=searchNotes('old',true,['tag'],['person']);
 searchTimer=window.setTimeout(()=>searchNotes('obsolete'),50);
 action.click();await Promise.resolve();await new Promise(r=>setTimeout(r,80));resolveOld();await old;
 assert(!favoritesFilterActive&&!activeTags.length&&!activePersons.length,'other filters not reset');
 assert(document.getElementById('search-input').value==='','query not reset');
 assert(dueFilterActive&&reminderFilterState==='due','due filter not active');
 assert(document.getElementById('btn-due').getAttribute('aria-pressed')==='true','due filter button not active');
 assert(document.querySelector('[data-reminder-filter="due"]').getAttribute('aria-checked')==='true','menu state not synchronized');
 assert(document.getElementById('reminder-filter-summary').textContent.includes('Fällig'),'filter summary missing');
 for(const id of ['tag-filter-panel','person-filter-panel','reminder-filter-panel'])assert(document.getElementById(id).hidden,'panel remained open');
 const latest=new URL(requests[requests.length-1]);
 assert(latest.searchParams.get('q')===''&&latest.searchParams.get('reminderState')==='due','incorrect search query');
 assert(!latest.searchParams.has('favorite')&&!latest.searchParams.has('tags')&&!latest.searchParams.has('persons'),'residual filters in request');
 assert(!requests.some(url=>new URL(url).searchParams.get('q')==='obsolete'),'debounced old search still ran');
 assert(!painted.includes('OLD')&&painted.includes('DUE'),'stale results replaced due results');
 assert(document.getElementById('reminder-due-notice').hidden,'duplicate notice remains under active filter');
 clearSearch();setFavoritesFilterActive(true);selectReminderFilter('future');
 assert(favoritesFilterActive&&new URL(requests[requests.length-1]).searchParams.get('favorite')==='1','normal menu must retain combined filters');
 clearSearch();count=0;await refreshDueCount();assert(document.getElementById('reminder-due-notice').hidden,'zero-count notice must hide');
 counts={count:3,dueCount:2,futureCount:1,completedCount:4};clearSearch();await refreshDueCount();
 const displayed=()=>document.getElementById('due-count').textContent;
 const menuCount=state=>document.querySelector('[data-reminder-count="'+state+'"]').textContent;
 assert(menuCount('active')==='(3)'&&menuCount('future')==='(1)'&&menuCount('due')==='(2)'&&menuCount('completed')==='(4)','menu counters must show all state totals');
 assert(!document.querySelector('[data-reminder-filter="off"] [data-reminder-count]'),'no counter for off');
 assert(displayed()==='3','off state must count all open reminders');
 selectReminderFilter('due');assert(displayed()==='2'&&document.getElementById('btn-due').title.includes('2 fällige'),'due count/label');assert(document.getElementById('reminder-filter-summary').textContent==='↺ Fällig','summary must not duplicate menu count');
 selectReminderFilter('future');assert(displayed()==='1','future count');
 selectReminderFilter('completed');assert(displayed()==='4'&&!document.getElementById('btn-due').classList.contains('has-due'),'completed count must be gray');
 counts.completedCount=5;await refreshDueCount();assert(displayed()==='5'&&menuCount('completed')==='(5)','completed count and menu must refresh');
 selectReminderFilter('active');assert(displayed()==='3','all-open count');
 selectReminderFilter('future');counts={count:3,dueCount:3,futureCount:0,completedCount:5};await refreshDueCount();assert(displayed()==='0'&&menuCount('future')==='(0)'&&menuCount('due')==='(3)','future and due menu counts must follow due time');
 selectReminderFilter('due');assert(displayed()==='3','due count must increase without changing total');
 counts={count:3,dueCount:2};await refreshDueCount();selectReminderFilter('future');assert(displayed()==='1','older agent future fallback');
 selectReminderFilter('completed');assert(displayed()==='–'&&document.getElementById('btn-due').title.includes('Agent aktualisieren'),'older agent must not show open count as completed');assert(menuCount('completed')==='(–)','older agent menu placeholder');
 counts={count:3,dueCount:2,futureCount:1,completedCount:0};await refreshDueCount();assert(displayed()==='0','zero completed count');
 clearSearch();assert(displayed()==='3','clear filters restores total');
 document.getElementById('result').textContent='PASS menu counts, compact summary, state-specific reminder counts, older-agent fallback, due shortcut, filter/query reset, synchronized menu, count updates, cancelled debounce, stale responses and normal combined filters';
}catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();
`;
const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mailnotes-due-test-'));
try {
 const js=ts.transpileModule(setup+functions+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
 const file=path.join(temp,'test.html');fs.writeFileSync(file,'<!doctype html>'+section+'<pre id="result">RUNNING</pre><script>'+js+'</script>');
 const chrome=process.env.MAILNOTES_TEST_CHROME || (process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':process.platform==='win32'?path.join(process.env.PROGRAMFILES||'C:/Program Files','Google/Chrome/Application/chrome.exe'):'google-chrome');
 const dom=execFileSync(chrome,['--headless','--user-data-dir='+path.join(temp,'profile'),'--virtual-time-budget=3000','--dump-dom',pathToFileURL(file).href],{encoding:'utf8',timeout:20000,stdio:['ignore','pipe','pipe']});
 const result=dom.match(/<pre id="result">([\s\S]*?)<\/pre>/)?.[1];
 if(!result?.startsWith('PASS '))throw Error(result||'Browser test did not finish');
 console.log(result);
}finally{fs.rmSync(temp,{recursive:true,force:true});}
