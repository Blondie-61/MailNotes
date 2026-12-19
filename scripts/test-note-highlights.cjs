const fs=require('fs'),os=require('os'),path=require('path'),ts=require('typescript');
const {pathToFileURL}=require('url');
const runBrowserFixture=require('./run-browser-fixture.cjs');
const root=path.resolve(__dirname,'..'),source=fs.readFileSync(path.join(root,'src/taskpane/outlook.ts'),'utf8');
const ast=ts.createSourceFile('outlook.ts',source,ts.ScriptTarget.Latest,true);
const names=['findNoteMarkdownMarkers','updateNoteMarkdownHighlights','handleNoteListKey','renumberNoteLists','applyNoteListStyle','applyNoteMarkdownList','applyNoteMarkdownBlock','setNoteToolSelection','applyNoteTaskList','applyNoteMarkdownEscape','captureNoteImageTarget','noteClipboardImage','insertNoteImageFile','pasteNoteImage','openNoteImageDialog','noteTextStartsAt','noteMarkdownMarkerAt','noteMarkdownAtomEnd','noteMarkdownFormatSpans','noteMarkdownHeading','noteMarkdownStructuralPrefix','noteFormatRanges','noteMarkdownMarkerEnd','noteTextColors','isNoteMarkdownEscaped','unescapeNoteMarkdown','noteColorSpans','applyNoteTextColor','setupNoteFormatToolbar','readableSearchSnippet','toggleNoteCheckboxAtPoint','setupNoteMarkdownViewEvents','setupNoteImageDrop','dropNoteImage','createNoteTaskCheckbox','toggleNotePreviewCheckbox','applyNoteMarkdownFormat','getEditorText','setEditorText','getNoteEditorSelection','setNoteEditorCaret','isPersonNameLetter','findNotePersons','findNoteTags','findNoteSemanticTokens','appendNoteSemanticText','renderNotePersonHighlights','syncNotePersonHighlights','getNoteEditorPrefix','mnSafeNoteLinkUrl','appendNoteMarkdown','renderNoteMarkdownInto','renderNoteMarkdownView','showNoteMarkdownEditor','showNoteMarkdownView'];
const imagePattern=ast.statements.filter(n=>ts.isVariableStatement(n)&&n.declarationList.declarations.some(d=>['NOTE_IMAGE_REFERENCE','NOTE_IMAGE_LIMIT'].includes(d.name.getText(ast)))).map(n=>n.getText(ast)).join('\n');
const functions=ast.statements.filter(n=>ts.isFunctionDeclaration(n)&&names.includes(n.name?.text)).map(n=>n.getText(ast)).join('\n');
// Office.js can load MicrosoftAjax, whose legacy startsWith ignores offsets.
// Reproduce that host behavior only inside the isolated browser test.
const officeAjax=(process.env.MAILNOTES_TEST_OFFICE_AJAX==='1'||process.argv.includes('--office-ajax')) ? `String.prototype.startsWith=function(prefix){return this.substr(0,prefix.length)===prefix;};` : '';
const setup=`
const AgentUrl='https://localhost:48571';const nativeEditorMode=false;const noteLock={readOnly:false,locked:false};
const PERSON_NAME_LETTER=new RegExp('^\\\\p{L}$','u');const pendingNoteAutocomplete=new Set();let itemChangeSequence=1,autosaveSuppressed=false,noteMarkdownImageDialogOpen=false,noteMarkdownEditing=false,noteImageState=null,currentMailNotesId='';
let toolStatus="";function setAutosaveStatus(value){toolStatus=value;}function mnMarkdownDiag(){}let savedTaskText="",taskSaves=0;function scheduleAutosave(){taskSaves++;savedTaskText=getEditorText("note-content");}function traceNoteMarkdownRender(){}function assert(v,m){if(!v)throw Error(m);}
`;
const tests=`
try{
 const editor=document.getElementById('note-content'),view=document.getElementById('note-markdown-view');

 for(const marker of ['**','*','++','~~']){
   for(const native of [false,true]){
     noteMarkdownEditing=true;editor.hidden=false;editor.focus();
     if(native)editor.innerHTML='Erste Zeile<div>Zweite Zeile</div><div><br></div><div>Letzte Zeile</div>';
     else setEditorText('note-content','Erste Zeile\\nZweite Zeile\\n\\nLetzte Zeile');
     const before=getEditorText('note-content');
     const range=document.createRange();range.selectNodeContents(editor);const sel=window.getSelection();sel.removeAllRanges();sel.addRange(range);
     applyNoteMarkdownFormat(marker);
     const expected=before.split(/(\\n[ \\t]*\\n+)/).map(part=>part.trim()?marker+part+marker:part).join('');
     assert(getEditorText('note-content')===expected,'multiline '+marker+' native='+native+' got '+JSON.stringify(getEditorText('note-content')));
     showNoteMarkdownView();assert(view.querySelectorAll(marker==='**'?'strong':marker==='*'?'em':marker==='++'?'u':'del').length===2,'paragraph preview');
     showNoteMarkdownEditor();range.selectNodeContents(editor);sel.removeAllRanges();sel.addRange(range);applyNoteMarkdownFormat(marker);
     assert(getEditorText('note-content')===before,'multiline toggle must restore original');
   }
 }

 noteMarkdownEditing=true;editor.hidden=false;setEditorText('note-content','VOR eins\\n\\n  zwei NACH');editor.focus();
 setNoteEditorCaret(editor,4);const partial=window.getSelection().getRangeAt(0).cloneRange();setNoteEditorCaret(editor,16);const end=window.getSelection().getRangeAt(0);partial.setEnd(end.startContainer,end.startOffset);window.getSelection().removeAllRanges();window.getSelection().addRange(partial);
 applyNoteMarkdownFormat('**');assert(getEditorText('note-content')==='VOR **eins**\\n\\n  **zwei** NACH','partial multiline must preserve outside text, spaces and blank lines');

 const regression='**Teamviewer**-Abo (Mobile\\nDevices). *Hätte eigentlich nichts*\\n*kosten dürfen, da 30-tägige*\\n*Testversion. Läuft am 30.12.2026 ab,*\\n*laut dieser Mail aber erst am 28.2.2027*';
 setEditorText('note-content',regression);showNoteMarkdownView();
 assert(view.querySelectorAll('em').length===4,'reported italic lines');
 assert(view.textContent.replace(/\\n/g,'')==='Teamviewer-Abo (MobileDevices). Hätte eigentlich nichtskosten dürfen, da 30-tägigeTestversion. Läuft am 30.12.2026 ab,laut dieser Mail aber erst am 28.2.2027','reported preview lost letters: '+view.textContent);

 setupNoteMarkdownViewEvents(editor,view);
 const tasks='- [ ] **Erste Aufgabe** #Software\\n- [x] Zweite @Steffen Krause\\n+ [X] Dritte\\n1. [ ] Vierte\\n□ Alt ☑\\n\\x60\\x60\\x60\\n- [ ] Kein Schalter im Code □\\n\\x60\\x60\\x60\\n[Link □](https://example.com)\\n☑ Ende';
 setEditorText('note-content',tasks);showNoteMarkdownView();
 assert(view.querySelectorAll('.note-markdown-task-checkbox').length===4,'task list markers must render as four checkboxes');
 assert(view.querySelector('.note-markdown-task-checkbox').getAttribute('aria-checked')==='false','open task aria');
 const beforeSaves=taskSaves;view.querySelector('.note-markdown-task-checkbox').click();
 assert(savedTaskText===tasks.replace('- [ ] **Erste','- [x] **Erste')&&taskSaves===beforeSaves+1,'click must save only checkbox state');
 assert(!noteMarkdownEditing,'task click must stay in preview');
 // Simulate reopening the unchanged saved payload, without touching the live DB.
 setEditorText('note-content',savedTaskText);showNoteMarkdownView();assert(view.querySelector('.note-markdown-task-checkbox').getAttribute('aria-checked')==='true','saved task must reopen checked');
 const taskButton=view.querySelector('.note-markdown-task-checkbox');taskButton.dispatchEvent(new KeyboardEvent('keydown',{key:' ',bubbles:true,cancelable:true}));
 assert(savedTaskText===tasks,'space must reopen task without changing note text');
 view.querySelectorAll('.note-markdown-task-checkbox')[1].dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));
 assert(savedTaskText===tasks.replace('- [x] Zweite','- [ ] Zweite'),'Enter must reopen checked task');
 const legacy=view.querySelector('[data-checkbox-index="4"]');
 assert(legacy?.textContent==='☑','legacy ordinals must include code/link characters');
 legacy.dispatchEvent(new MouseEvent('dblclick',{bubbles:true,cancelable:true}));assert(savedTaskText.endsWith('□ Ende'),'legacy checkbox must toggle correct source after task/code/link markers');
 const stale=view.querySelector('.note-markdown-task-checkbox');itemChangeSequence++;assert(!toggleNotePreviewCheckbox(stale),'stale checkbox must not affect another mail');
 setEditorText('note-content','- [ ]');showNoteMarkdownView();assert(view.querySelector('.note-markdown-task-checkbox'),'empty task label must render');

 showNoteMarkdownEditor();setEditorText('note-content','- [ ] Aufgabe @Steffen Krause');
 const nativeHit=document.caretRangeFromPoint;document.caretRangeFromPoint=()=>{const r=document.createRange();r.setStart(editor.firstChild,3);r.collapse(true);return r;};
 assert(toggleNoteCheckboxAtPoint(editor,new MouseEvent('dblclick')),'editor task toggle');assert(getEditorText('note-content')==='- [x] Aufgabe @Steffen Krause','editor toggle must preserve text/person spans');
 document.caretRangeFromPoint=nativeHit;showNoteMarkdownView();
 const raw='Beispiel **Fettdruck**-Text\\n\\n@Steffen Krause\\t#Software #Überblick_2026';
 setEditorText('note-content',raw);showNoteMarkdownEditor();
 assert(editor.querySelectorAll('.note-person-token').length===1,'editor person token');
 assert(editor.querySelectorAll('.note-tag-token').length===2,'editor Unicode hashtags');
 assert(getComputedStyle(editor.querySelector('.note-tag-token')).backgroundColor===getComputedStyle(document.getElementById('tag-chip')).backgroundColor,'tag background must match lower chip');
 const blue=getComputedStyle(editor.querySelector('.note-person-token')).backgroundColor;
 for(let i=0;i<3;i++){
   showNoteMarkdownView();assert(view.querySelectorAll('.note-person-token').length===1&&view.querySelectorAll('.note-tag-token').length===2,'preview token highlights missing/duplicated');
   assert(getComputedStyle(view.querySelector('.note-person-token')).backgroundColor===blue,'person color changed after blur');
   assert(view.querySelector('strong')?.textContent==='Fettdruck','bold formatting lost');
   assert(getEditorText('note-content')===raw,'stored raw text changed after blur');
   showNoteMarkdownEditor();assert(getEditorText('note-content')===raw,'raw text changed after focus');
 }
 setEditorText('note-content','#Soft');showNoteMarkdownEditor();setNoteEditorCaret(editor,5);document.execCommand('insertText',false,'ware');syncNotePersonHighlights(editor);
 assert(editor.querySelector('.note-tag-token')?.textContent==='#Software','live tag span did not extend');
 document.execCommand('insertText',false,' ');syncNotePersonHighlights(editor);assert(editor.querySelector('.note-tag-token')?.textContent==='#Software','space must be outside tag highlight');
 const plain='mail@example.com https://example.com/#fragment';setEditorText('note-content',plain);showNoteMarkdownView();assert(!view.querySelector('.note-tag-token,.note-person-token'),'email or URL fragment highlighted');
 setEditorText('note-content','\\x60#Software @Steffen Krause\\x60\\n\\x60\\x60\\x60\\n#Software @Steffen Krause\\n\\x60\\x60\\x60\\n[Link](https://example.com/#Software)');showNoteMarkdownView();
 assert(!view.querySelector('code .note-tag-token,code .note-person-token,a .note-tag-token'),'code/link contents highlighted');assert(view.querySelectorAll('code').length===2&&view.querySelector('a')?.href==='https://example.com/#Software','code/link rendering lost');
 setEditorText('note-content','#Software <img src=x onerror=alert(1)> @Steffen Krause');showNoteMarkdownView();assert(!view.querySelector('img')&&view.textContent.includes('<img'),'note text parsed as HTML');
 document.getElementById('result').textContent='PASS Markdown task clicks, keyboard, save/reopen, legacy/code/link mapping, multiline formatting/toggle, native block breaks, partial selection, editor/preview colors, repeated focus changes, raw-text preservation, Unicode/live tags, Markdown formatting, code/link exclusions and safe text rendering';
}catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}
`;
const template=require("./localize-html.cjs")(fs.readFileSync(path.join(root,'src/taskpane/taskpane.html'),'utf8'));const toolbar=template.slice(template.indexOf('<div id="note-format-toolbar"'),template.indexOf('<div id="note-markdown-view"'));
async function main(){
const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mailnotes-highlights-'));
try{
 const extra=fs.readFileSync(path.join(root,'scripts/test-note-colors-escapes.browser.js'),'utf8')+';'+fs.readFileSync(path.join(root,'scripts/test-note-paragraphs.browser.js'),'utf8')+';'+fs.readFileSync(path.join(root,'scripts/test-note-toolbar.browser.js'),'utf8')+';'+fs.readFileSync(path.join(root,'scripts/test-note-lists.browser.js'),'utf8');
 const visual=process.env.MAILNOTES_TEST_SCREENSHOT ? `document.getElementById('result').style.display='none';document.body.style.padding='18px';const sample=document.getElementById('note-content');noteMarkdownEditing=true;sample.hidden=false;document.getElementById('note-markdown-view').hidden=true;setEditorText('note-content','Text markieren und eine Farbe wählen.');sample.focus();setNoteEditorCaret(sample,0);const r=window.getSelection().getRangeAt(0).cloneRange();setNoteEditorCaret(sample,14);const end=window.getSelection().getRangeAt(0);r.setEnd(end.startContainer,end.startOffset);window.getSelection().removeAllRanges();window.getSelection().addRange(r);setTimeout(()=>{if(${process.env.MAILNOTES_TEST_DIALOG==='1'}){noteImageState={revision:0,uploads:new Map(),conflict:false};openNoteImageDialog(sample);}else document.getElementById(${JSON.stringify(process.env.MAILNOTES_TEST_MENU==='list'?'note-format-list-toggle':'note-format-color-toggle')}).click();},60);` : '';
 const syntaxVisual=process.env.MAILNOTES_TEST_MENU==='syntax' ? `setTimeout(()=>{setEditorText('note-content','**Fettdruck** und [size=tiny]sehr kleiner Text[/size]\\n[color=blue]*Ein farbiger Hinweis*[/color]\\n\\n#Software @Steffen Krause');setNoteEditorCaret(document.getElementById('note-content'),getEditorText('note-content').length);document.getElementById('note-format-toolbar').hidden=true;},80);` : '';
 const listKeysOnly=process.env.MN_LIST_KEYS_ONLY==='1';
 const listSource=fs.readFileSync(path.join(root,'scripts/test-note-lists.browser.js'),'utf8');
 const listKeys=listSource.slice(listSource.indexOf('    const editor='),listSource.indexOf('    for (const kind'))
   + 'setupNoteFormatToolbar(editor);'
   + listSource.slice(listSource.indexOf('    const key='),listSource.indexOf("    document.getElementById('result').textContent+="));
 const fixture=listKeysOnly
   ? "try{"+listKeys+";document.getElementById('result').textContent='PASS multiline lists keyboard';}catch(error){document.getElementById('result').textContent='FAIL '+error.message;}"
   : tests+';'+extra;
 const js=ts.transpileModule(require("./i18n-test-source.cjs")+officeAjax+setup+imagePattern+functions+fixture+';if(window.__mnListTestsDone)window.__mnListTestsDone.then(()=>{'+visual+syntaxVisual+'});',{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;new(require('vm').Script)(js);
 const file=path.join(temp,'test.html'),css=fs.readFileSync(path.join(root,'src/taskpane/taskpane.css'),'utf8');
 fs.writeFileSync(file,'<!doctype html><style>'+css+'</style>'+toolbar+'<div id="note-content" class="note-editor" contenteditable="true"></div><div id="note-markdown-view" class="note-markdown-view"></div><button id="tag-chip" class="note-tag">#Software</button><pre id="result">RUNNING</pre><script>'+js+'</script>');
 const chrome=process.env.MAILNOTES_TEST_CHROME||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':process.platform==='win32'?path.join(process.env.PROGRAMFILES||'C:/Program Files','Google/Chrome/Application/chrome.exe'):'google-chrome');
 const url=pathToFileURL(file).href, complete='PASS multiline lists';
 let result;
 if(process.env.MN_WEBKIT_FIXTURE){
   const execFile=require('util').promisify(require('child_process').execFile);
   try { result=(await execFile(process.env.MN_WEBKIT_FIXTURE,[url,complete],{timeout:35000})).stdout.trim(); }
   catch(error) { throw new Error(error.stdout || error.message); }
 }else result=await runBrowserFixture({chrome,url,profile:path.join(temp,'profile'),screenshot:process.env.MAILNOTES_TEST_SCREENSHOT,complete});
 console.log(result);
}finally{fs.rmSync(temp,{recursive:true,force:true});}

}
main().catch(error=>{console.error(error);process.exitCode=1;});
