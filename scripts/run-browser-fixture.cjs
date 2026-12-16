const fs=require('fs'),path=require('path'),{spawn}=require('child_process'),WebSocket=require('ws');
const wait=ms=>new Promise(resolve=>setTimeout(resolve,ms));
// Poll actual browser completion. Virtual-time dump-dom can exit before a
// FileReader finishes, producing intermittent false failures in image tests.
module.exports=async function runBrowserFixture({chrome,url,profile,screenshot,complete,timeout=15000,viewport={width:420,height:640}}) {
  const child=spawn(chrome,['--headless','--remote-debugging-address=127.0.0.1','--remote-debugging-port=0','--disable-background-timer-throttling','--user-data-dir='+profile,url],{stdio:'ignore'});
  let socket,call,spawnError;child.on('error',error=>{spawnError=error;});
  const deadline=Date.now()+timeout;
  try {
    const portFile=path.join(profile,'DevToolsActivePort');
    while(!fs.existsSync(portFile)){if(spawnError)throw spawnError;if(child.exitCode!==null||Date.now()>deadline)throw Error('Browser did not start');await wait(25);}
    const port=Number(fs.readFileSync(portFile,'utf8').split('\n')[0]);
    let page;
    while(!page){page=(await(await fetch('http://127.0.0.1:'+port+'/json/list')).json()).find(p=>p.type==='page');if(Date.now()>deadline)throw Error('Test page did not open');if(!page)await wait(25);}
    socket=new WebSocket(page.webSocketDebuggerUrl);
    await new Promise((resolve,reject)=>{socket.once('open',resolve);socket.once('error',reject);});
    let sequence=0;const pending=new Map();
    socket.on('message',buffer=>{const message=JSON.parse(String(buffer));const handler=pending.get(message.id);if(!handler)return;pending.delete(message.id);clearTimeout(handler.timer);if(message.error)handler.reject(Error(message.error.message));else handler.resolve(message.result);});
    socket.on('close',()=>{for(const handler of pending.values()){clearTimeout(handler.timer);handler.reject(Error('Browser connection closed'));}pending.clear();});
    call=(method,params={})=>new Promise((resolve,reject)=>{const id=++sequence;const timer=setTimeout(()=>{pending.delete(id);reject(Error('Browser command timed out: '+method));},Math.max(1000,deadline-Date.now()));pending.set(id,{resolve,reject,timer});socket.send(JSON.stringify({id,method,params}));});
    await call('Emulation.setDeviceMetricsOverride',{...viewport,deviceScaleFactor:1,mobile:false});
    let result='';
    while(Date.now()<deadline){const response=await call('Runtime.evaluate',{expression:'document.getElementById("result")?.textContent',returnByValue:true});result=response.result?.value||'';if(result.startsWith('FAIL'))throw Error(result);if(result.startsWith('PASS ')&&result.includes(complete)){
      if(screenshot){await wait(150);const capture=await call('Page.captureScreenshot',{format:'png'});fs.writeFileSync(screenshot,Buffer.from(capture.data,'base64'));}
      return result;
    }await wait(20);}
    throw Error('Browser tests did not finish: '+result);
  } finally {
    if(call&&socket?.readyState===WebSocket.OPEN){try{await call('Browser.close');}catch{}}
    socket?.terminate();
    if(child.exitCode===null){child.kill();await new Promise(resolve=>{child.once('exit',resolve);setTimeout(resolve,500);});}
  }
};
