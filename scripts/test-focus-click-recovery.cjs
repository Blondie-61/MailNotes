const fs=require('fs'),ts=require('typescript'),path=require('path'),os=require('os');
const {execFileSync}=require('child_process');
const {pathToFileURL}=require('url');
const project=path.resolve(__dirname,'..');
const temp=fs.mkdtempSync(path.join(os.tmpdir(),'mailnotes-focus-test-'));
const fixture=path.join(temp,'test.html');
const source=fs.readFileSync(path.join(project,'src/taskpane/focusClickRecovery.ts'),'utf8').replace('export function','function');
const tests=`(async()=>{try{let focused=false,count=0,stages=[];Object.defineProperty(document,'hasFocus',{value:()=>focused});const b=document.getElementById('test-button'),child=b.firstElementChild;b.addEventListener('click',()=>count++);installFocusClickRecovery(document,(s)=>stages.push(s));installFocusClickRecovery(document,()=>{throw Error('installed twice')});const wait=()=>new Promise(r=>setTimeout(r,10));const rect=b.getBoundingClientRect(),x=rect.x+rect.width/2,y=rect.y+rect.height/2;const p=(type,extra={})=>child.dispatchEvent(new PointerEvent(type,{bubbles:true,cancelable:true,pointerId:1,pointerType:'mouse',button:0,clientX:x,clientY:y,...extra}));const click=()=>child.dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true,detail:1}));
p('pointerdown');focused=true;p('pointerup');await wait();if(count!==1)throw Error('Lost click not recovered');click();if(count!==1)throw Error('Delayed native click ran twice');
focused=false;p('pointerdown');p('pointerup');click();await wait();if(count!==2)throw Error('Native click repeated');
focused=true;p('pointerdown');p('pointerup');await wait();if(count!==2)throw Error('Focused click synthesized');click();if(count!==3)throw Error('Focused native click blocked');
focused=false;p('pointerdown');p('pointerup');await wait();b.click();if(count!==5)throw Error('Keyboard/programmatic click blocked');p('pointerdown');p('pointerup');click();await wait();if(count!==6)throw Error('New intentional click blocked');
focused=false;p('pointerdown');p('pointerup',{clientX:x+50});await wait();if(count!==6)throw Error('Drag activated');p('pointerdown');p('pointercancel');p('pointerup');await wait();if(count!==6)throw Error('Cancelled pointer activated');
b.disabled=true;p('pointerdown');p('pointerup');await wait();if(count!==6)throw Error('Disabled activated');b.disabled=false;p('pointerdown');p('pointerup');b.remove();await wait();if(count!==6)throw Error('Detached control activated');document.body.insertBefore(b,document.getElementById('result'));
focused=false;p('pointerdown');child.dispatchEvent(new MouseEvent('mouseup',{bubbles:true,cancelable:true,button:0,clientX:x,clientY:y}));await wait();if(count!==7)throw Error('Mouseup fallback failed');
let modified=false;b.addEventListener('click',event=>{modified=event.ctrlKey&&event.shiftKey});focused=false;p('pointerdown',{ctrlKey:true,shiftKey:true});p('pointerup',{ctrlKey:true,shiftKey:true});await wait();if(count!==8||!modified)throw Error('Recovered click lost modifier keys');
document.getElementById('result').textContent='PASS missing activation click, native/delayed/keyboard clicks, no duplicates, drag/cancel/disabled/detached controls';}catch(e){document.getElementById('result').textContent='FAIL '+e.stack;}})();`;
const script=ts.transpileModule(source+tests,{compilerOptions:{target:ts.ScriptTarget.ES2020}}).outputText;fs.writeFileSync(fixture,'<!doctype html><button id="test-button"><span>Test</span></button><pre id="result">RUNNING</pre><script>'+script+'</script>');

const chrome=process.env.MAILNOTES_TEST_CHROME || (process.platform==='darwin' ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' : process.platform==='win32' ? path.join(process.env.PROGRAMFILES || 'C:/Program Files','Google/Chrome/Application/chrome.exe') : 'google-chrome');
try {
  const dom=execFileSync(chrome,['--headless','--user-data-dir='+path.join(temp,'profile'),'--virtual-time-budget=2000','--dump-dom',pathToFileURL(fixture).href],{encoding:'utf8',timeout:20000,stdio:['ignore','pipe','pipe']});
  const result=dom.match(/<pre id="result">([\s\S]*?)<\/pre>/)?.[1];
  if(!result?.startsWith('PASS ')) throw new Error(result || 'Browser test did not finish');
  console.log(result);
} finally { fs.rmSync(temp,{recursive:true,force:true}); }
