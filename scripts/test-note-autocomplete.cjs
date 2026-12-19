const fs=require('fs'),os=require('os'),path=require('path'),ts=require('typescript');
const {execFileSync}=require('child_process');const {pathToFileURL}=require('url');
const root=path.resolve(__dirname,'..'),source=fs.readFileSync(path.join(root,'src/taskpane/outlook.ts'),'utf8');
const ast=ts.createSourceFile('outlook.ts',source,ts.ScriptTarget.Latest,true);
const names=['getEditorText','showNoteMarkdownView','showNoteMarkdownEditor','setEditorText','getNoteEditorSelection','setNoteEditorCaret','replaceNoteEditorRange','replaceNoteEditorRangeInDom','isPersonNameLetter','findNotePersons','findNoteTags','findNoteSemanticTokens','appendNoteSemanticText','renderNotePersonHighlights','syncNotePersonHighlights','getNoteAutocompleteContext','getLiveAutocompleteRange','closeNoteAutocomplete','invalidateNoteAutocompleteCache','loadNoteAutocompleteItems','rankNoteAutocompleteItems','updateNoteAutocomplete','renderNoteAutocomplete','applyNoteAutocompleteSelection','insertPersonTerminator','insertTagTerminator','handleNoteAutocompleteKeyDown','warmNoteAutocomplete','getNoteAutocompleteSnapshot','getNoteEditorPrefix','insertNoteAutocompleteTerminator','queueNoteAutocompleteSelection','completeNoteAutocompleteKey'];
names.push('findNoteMarkdownMarkers','updateNoteMarkdownHighlights','noteMarkdownFormatSpans','noteColorSpans','noteFormatRanges','noteMarkdownHeading','noteMarkdownStructuralPrefix','isNoteMarkdownEscaped','noteMarkdownMarkerEnd','noteMarkdownAtomEnd','noteMarkdownMarkerAt','noteTextStartsAt','mnSafeNoteLinkUrl');
const imagePattern=ast.statements.filter(n=>ts.isVariableStatement(n)&&n.declarationList.declarations.some(d=>d.name.getText(ast)==='NOTE_IMAGE_REFERENCE')).map(n=>n.getText(ast)).join('\n');
const functions=ast.statements.filter(n=>ts.isFunctionDeclaration(n)&&names.includes(n.name?.text)).map(n=>n.getText(ast)).join('\n');
const setup=`
let noteAutocompleteKind=null,noteAutocompleteItems=[],noteAutocompleteSelectedIndex=0,noteAutocompleteContext=null;
let noteAutocompleteTags=null,noteAutocompletePersons=null,noteAutocompleteRequestSequence=0;
let noteAutocompleteCacheGeneration=0,noteAutocompleteTagRequest=null,noteAutocompletePersonRequest=null;
const pendingNoteAutocomplete=new Set();
let itemChangeSequence=1,noteMarkdownEditing=true,diagnosticsEnabled=false;
const PERSON_NAME_LETTER=new RegExp('^\\\\p{L}$','u');
const tags=[{name:'Software',normalizedName:'software',count:5},{name:'Support',normalizedName:'support',count:100}];
const people=[{name:'Steffen Krause',normalizedName:'steffen krause',count:1}];
let requests={tag:0,person:0},fetchDelay=180,requestFailure=false;
function mnAutocompleteDiag(){}function scheduleAutosave(){}async function refreshCurrentNotePersons(){}function renderNoteMarkdownView(text){document.getElementById('note-markdown-view').textContent=text;}
async function fetchAgentWithStartupRetry(url){const kind=url==='/tags'?'tag':'person';requests[kind]++;await new Promise(r=>setTimeout(r,fetchDelay));if(requestFailure)throw Error('Test outage');return {ok:true,status:200,json:async()=>({items:kind==='tag'?tags:people})};}
function assert(v,m){if(!v)throw Error(m);}
const editor=document.getElementById('note-content');let timer;
function text(){return editor.innerText.replace(/\\u00a0/g,' ');}
function type(value){editor.focus();document.execCommand('insertText',false,value);if(value.includes('#')||value.includes('@'))syncNotePersonHighlights(editor);if(timer)clearTimeout(timer);timer=setTimeout(()=>void updateNoteAutocomplete(editor),60);}
function key(name,options={}){const e=new KeyboardEvent('keydown',{key:name,bubbles:true,cancelable:true,...options});handleNoteAutocompleteKeyDown(editor,e);return e.defaultPrevented;}
function reset(value=''){noteMarkdownEditing=true;editor.hidden=false;document.getElementById('note-markdown-view').hidden=true;closeNoteAutocomplete();invalidateNoteAutocompleteCache();editor.textContent=value;editor.focus();setNoteEditorCaret(editor,value.length);}
const wait=ms=>new Promise(r=>setTimeout(r,ms));
`;
const tests=`
(async()=>{try{
 reset();if(typeof warmNoteAutocomplete==='function')warmNoteAutocomplete();
 type('#sof');assert(key('Tab'),'cold tag Tab must be consumed');type('@ste');key('Tab');type('#sof');key('Tab');
 await wait(450);assert(text()==='#Software @Steffen Krause\\t#Software ','cold chained input: '+JSON.stringify(text()));assert(editor.querySelector('.note-person-token')?.dataset.personName==='Steffen Krause','person highlighting after pending jobs');type('Ende');assert(text().endsWith('#Software Ende'),'caret must stay after chained completions');
 assert(requests.tag===1&&requests.person===1,'initial requests must be shared');
 reset();noteAutocompleteTags=tags;type('#s');await updateNoteAutocomplete(editor);type('of');key('Tab');assert(text()==='#Software ','stale panel must complete current prefix');
 reset();noteAutocompleteTags=tags;type('#s');await updateNoteAutocomplete(editor);key('ArrowDown');key('Tab');assert(text()==='#Software ','arrow selection must remain valid');
 reset();type('#sof');key('Enter');await wait(300);assert(text()==='#Software ','cold Enter completion');
 reset();type('#unknown');key('Enter');await wait(300);assert(text().replace(/\\n$/,'')==='#unknown','unknown Enter must retain input');
 reset();noteAutocompleteTags=tags;editor.innerHTML='Vorher<div>#sof</div>';editor.focus();setNoteEditorCaret(editor,999);key('Tab');assert(text().includes('#Software'),'completion after native block break');
 reset();type('#sof');key('Tab');itemChangeSequence++;editor.textContent='Andere Notiz';await wait(300);assert(text()==='Andere Notiz','late completion must not alter another mail');
 reset();type('#sof');key('Tab');const pending=editor.querySelector('[data-note-autocomplete-pending]');if(pending)pending.textContent='#sox';await wait(300);assert(text().includes('#sox')&&!text().includes('#Software'),'edited pending token must survive');assert(!editor.querySelector('[data-note-autocomplete-pending]'),'pending marker cleanup');
 reset();requestFailure=true;type('#sof');key('Tab');await wait(300);assert(text()==='#sof '&&!editor.querySelector('[data-note-autocomplete-pending]'),'failed lookup must preserve input and clean pending marker');requestFailure=false;
 reset();noteAutocompletePersons=people;editor.innerHTML='Intro<div>@ste</div>';editor.focus();setNoteEditorCaret(editor,999);key('Tab');type('#sof');key('Tab');await wait(300);assert(text()==='Intro\\n@Steffen Krause\\t#Software ','native multiline person/tag chain: '+JSON.stringify(text()));
 reset();editor.innerHTML='Intro<div>#sof</div>';editor.focus();setNoteEditorCaret(editor,999);key('Tab');editor.blur();showNoteMarkdownView();await wait(300);assert(getEditorText('note-content')==='Intro\\n#Software '&&document.getElementById('note-markdown-view').textContent==='Intro\\n#Software ','focus switch must preserve pending completion and line breaks');
 reset();type('#sof');assert(!key('Tab',{shiftKey:true}),'Shift+Tab must retain navigation');assert(!key('Enter',{isComposing:true}),'IME must retain Enter');
 document.getElementById('result').textContent='PASS cold/fast Tab chain, shared fetches, stale panel, arrow selection, Enter, block breaks, mail switch, pending edits, keyboard navigation and IME';
}catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();`;
const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mailnotes-autocomplete-'));
try{
 const js=ts.transpileModule(require("./i18n-test-source.cjs")+setup+imagePattern+functions+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
 new (require('vm').Script)(js);
 const file=path.join(temp,'test.html');fs.writeFileSync(file,'<!doctype html><style>#note-content{white-space:pre-wrap}</style><div id="note-content" contenteditable="true"></div><div id="note-markdown-view" hidden></div><div id="note-autocomplete" hidden></div><pre id="result">RUNNING</pre><script>'+js+'</script>');
 const chrome=process.env.MAILNOTES_TEST_CHROME||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':process.platform==='win32'?path.join(process.env.PROGRAMFILES||'C:/Program Files','Google/Chrome/Application/chrome.exe'):'google-chrome');
 const dom=execFileSync(chrome,['--headless','--user-data-dir='+path.join(temp,'profile'),'--virtual-time-budget=7000','--dump-dom',pathToFileURL(file).href],{encoding:'utf8',timeout:20000,stdio:['ignore','pipe','pipe']});
 const result=dom.match(/<pre id="result">([\s\S]*?)<\/pre>/)?.[1];if(!result?.startsWith('PASS '))throw Error(result||'Test did not finish');console.log(result);
}finally{fs.rmSync(temp,{recursive:true,force:true});}
