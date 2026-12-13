const fs=require('fs'),os=require('os'),path=require('path'),ts=require('typescript'),{pathToFileURL}=require('url');
const run=require('./run-browser-fixture.cjs');
(async()=>{
const root=path.resolve(__dirname,'..'),temp=fs.mkdtempSync(path.join(os.tmpdir(),'mn-appearance-'));
try{
 const source=fs.readFileSync(path.join(root,'src/taskpane/iconAppearance.ts'),'utf8').replace(/^import .*from "\.\.\/i18n";\r?\n/m, "").replace(/\bexport /g,'');
 const tests=`
 const assert=(v,m)=>{if(!v)throw Error(m)};
 const wait=()=>new Promise(r=>setTimeout(r,20));
 let updateAvailable=false;
 let style='monochrome',fail=false,hold=false,release,calls=[];
 window.fetch=async(url,options={})=>{
   calls.push({url,options});
   if(hold&&!options.method){hold=false;const old=style;await new Promise(r=>release=r);return new Response(JSON.stringify({iconStyle:old}));}
   if(fail)return new Response('{}',{status:500});
   if(options.method==='POST')style=options.body.get('iconStyle');
   return new Response(JSON.stringify({iconStyle:style,updateAvailable}));
 };
 (async()=>{try{
 const client=new IconAppearanceClient('https://localhost:48571');client.initialize();
 const group=document.getElementById('appearance-settings'),select=document.getElementById('icon-style'),logo=document.getElementById('mailnotes-logo');
 assert(group.hidden&&select.disabled&&logo.src.includes('logo-color'),'old agents keep default and hide unsupported setting');
 client.setSupported(true);await wait();assert(!group.hidden&&!select.disabled&&select.value==='monochrome','supported default');
 hold=true;const pending=client.refresh();await wait();
 select.value='color';select.dispatchEvent(new Event('change'));await wait();
 assert(style==='color'&&logo.src.includes('logo-color'),'save applies server-selected color');
 const post=calls.find(c=>c.options.method==='POST');assert(post.options.headers['X-MailNotes-Appearance']==='1'&&post.options.body.get('iconStyle')==='color','guard header and encoded body');
 release();await pending;assert(select.value==='color','late refresh cannot overwrite newer save');
 fail=true;select.value='monochrome';select.dispatchEvent(new Event('change'));await wait();
 assert(select.value==='color'&&!select.disabled&&logo.src.includes('logo-color')&&document.getElementById('icon-style-status').textContent.includes('nicht gespeichert'),'failed save restores confirmed choice and recovers controls');
 fail=false;style='monochrome';await client.refresh();assert(select.value==='monochrome'&&logo.src.includes('logo-color'),'external INI choice reflected on refresh');
 updateAvailable=true;await client.refresh();assert(!document.getElementById('mailnotes-update-badge').hidden,'available update shows badge');
 updateAvailable=false;await client.refresh();assert(document.getElementById('mailnotes-update-badge').hidden,'no update hides badge');
 client.setSupported(false);const count=calls.length;await client.refresh();assert(group.hidden&&calls.length===count,'unsupported backend does not receive preference requests');
 document.getElementById('result').textContent='PASS appearance client: default/old agent, persisted style, guarded POST, stale refresh, save failure, external setting and header logo';
 }catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();`;
 const js=ts.transpileModule(require("./i18n-test-source.cjs")+source+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;
 const file=path.join(temp,'test.html');fs.writeFileSync(file,'<!doctype html><meta charset="utf-8"><div id="appearance-settings" hidden><select id="icon-style"><option value="monochrome">Schwarz-Weiß</option><option value="color">Farbe</option></select><div id="icon-style-status"></div></div><img id="mailnotes-logo" src="assets/logo-color.png"><span id="mailnotes-update-badge" hidden title="Ein Update ist verfügbar"></span><pre id="result">RUNNING</pre><script>'+js+'</script>');
 console.log(await run({chrome:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',url:pathToFileURL(file).href,profile:path.join(temp,'profile'),complete:'PASS appearance client'}));
}finally{fs.rmSync(temp,{recursive:true,force:true});}
})().catch(e=>{console.error(e);process.exitCode=1;});
