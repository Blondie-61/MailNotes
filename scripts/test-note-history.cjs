const fs=require('fs'),os=require('os'),path=require('path'),ts=require('typescript'),{pathToFileURL}=require('url');
const runBrowser=require('./run-browser-fixture.cjs');
const root=path.resolve(__dirname,'..');
async function main(){
 const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mailnotes-history-'));
 try {
  const diff=fs.readFileSync(path.join(root,'src/taskpane/noteHistoryDiff.ts'),'utf8').replace(/^import .*from "\.\.\/i18n";\r?\n/m, "").replace(/\bexport /g,'');
  const client=fs.readFileSync(path.join(root,'src/taskpane/noteHistory.ts'),'utf8').replace(/^import .*noteHistoryDiff.*;\r?\n/m,'').replace(/^import .*from "\.\.\/i18n";\r?\n/m, "").replace(/\bexport /g,'');
  const outlook=fs.readFileSync(path.join(root,'src/taskpane/outlook.ts'),'utf8'),ast=ts.createSourceFile('outlook.ts',outlook,ts.ScriptTarget.Latest,true);
  const functions=ast.statements.filter(n=>ts.isFunctionDeclaration(n)&&['createNoteSaveSnapshot','saveNoteSnapshot','saveNoteWithImages','renderNoteMarkdownInto','appendNoteMarkdown','createNoteTaskCheckbox','noteTextStartsAt','noteMarkdownMarkerAt','noteMarkdownAtomEnd','noteMarkdownFormatSpans','noteMarkdownMarkerEnd','noteFormatRanges','noteMarkdownHeading','noteMarkdownStructuralPrefix','noteColorSpans','noteTextColors','isNoteMarkdownEscaped','unescapeNoteMarkdown','mnSafeNoteLinkUrl','appendNoteSemanticText','findNoteSemanticTokens','findNoteTags','findNotePersons','isPersonNameLetter'].includes(n.name?.text)).map(n=>n.getText(ast)).join('\n');
  const constants=ast.statements.filter(n=>ts.isVariableStatement(n)&&n.declarationList.declarations.some(d=>['NOTE_IMAGE_REFERENCE','NOTE_JSON_LIMIT','NOTE_CONFLICT_STATUS'].includes(d.name.getText(ast)))).map(n=>n.getText(ast)).join('\n');
  const diffTests=fs.readFileSync(path.join(root,'scripts/test-note-history-diff.browser.js'),'utf8');
  const tests=fs.readFileSync(path.join(root,'scripts/test-note-history.browser.js'),'utf8');
  const js=ts.transpileModule(require("./i18n-test-source.cjs")+'const nativeEditorToken="";let autoLockSaveRequested=false;const historyDiffDemo='+JSON.stringify(process.env.MAILNOTES_HISTORY_DIFF_DEMO==='1')+';\n'+diff+'\n'+client+'\n'+constants+'\n'+functions+'\n'+diffTests+'\n'+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
  const css=fs.readFileSync(path.join(root,'src/taskpane/taskpane.css'),'utf8');const file=path.join(temp,'test.html');
  fs.writeFileSync(file,'<!doctype html><meta charset="utf-8"><style>'+css+'</style><div id="versioning-settings" hidden><input type="checkbox" id="versioning-enabled"><div id="versioning-status"></div></div><button id="btn-note-history" hidden>Verlauf</button><span id="note-version-label" hidden></span><div id="note-content"></div><pre id="result">RUNNING</pre><script>'+js+'</script>');
  const chrome=process.env.MAILNOTES_TEST_CHROME||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':process.platform==='win32'?path.join(process.env.PROGRAMFILES||'C:/Program Files','Google/Chrome/Application/chrome.exe'):'google-chrome');
  console.log(await runBrowser({chrome,url:pathToFileURL(file).href,profile:path.join(temp,'profile'),complete:'PASS version history client',screenshot:process.env.MAILNOTES_HISTORY_DIFF_SCREENSHOT}));
 }finally{fs.rmSync(temp,{recursive:true,force:true});}
}
main().catch(e=>{console.error(e);process.exitCode=1;});
