function runNoteHistoryDiffTests() {
 const oldUrl=id=>AgentUrl+'/note/versions/image?'+new URLSearchParams({mailNotesId:'m1',versionId:'v1',imageId:id});
 const newUrl=id=>AgentUrl+'/note/versions/image?'+new URLSearchParams({mailNotesId:'m1',versionId:'B:session',imageId:id});
 const render=(target,source,imageUrl)=>renderNoteMarkdownInto(target,source,{readOnly:true,imageUrl});
 const snapshot=(content,extra={})=>({content,links:'[]',images:[],fileLinks:[],...extra});
 const compare=(a,b)=>{const target=document.createElement('div');target.className='note-markdown-view note-history-diff';return {target,result:renderHistoryComparison(target,a,b,render,oldUrl,newUrl)};};
 let seed=73;const rnd=()=>{seed=(seed*1664525+1013904223)>>>0;return seed;};
 for(let t=0;t<200;t++) {
  const a=Array.from({length:rnd()%18},()=>['A','B',' ','ä','😀','\n'][rnd()%6]),b=Array.from({length:rnd()%18},()=>['A','B',' ','ä','😀','\n'][rnd()%6]);
  const aa=JSON.stringify(a),bb=JSON.stringify(b);const diff=diffHistorySequence(a,b,x=>x);
  assert(JSON.stringify(diff.parts.filter(p=>p.change!=='add').flatMap(p=>p.values))===aa,'diff reconstructs previous content');
  assert(JSON.stringify(diff.parts.filter(p=>p.change!=='remove').flatMap(p=>p.values))===bb,'diff reconstructs current content');
  assert(JSON.stringify(a)===aa&&JSON.stringify(b)===bb,'diff never changes input');
 }
 const coarse=diffHistorySequence(Array(2000).fill('a'),Array(2000).fill('b'),x=>x,100);
 assert(coarse.coarse&&coarse.parts[0].values.length===2000&&coarse.parts[1].values.length===2000,'large changed middle is bounded and complete');
 let d=compare(snapshot('Hallo **alte** Welt.'),snapshot('Hallo **neue** Welt.'));
 assert(d.result.changed&&d.target.querySelector('del strong').textContent==='alte'&&d.target.querySelector('ins strong').textContent==='neue','word replacement retains bold formatting');
 assert(d.target.textContent.includes('Hallo ')&&d.target.textContent.includes(' Welt.'),'unchanged context visible');
 d=compare(snapshot('**Fett**'),snapshot('Fett'));assert(d.target.querySelector('del strong')&&d.target.querySelector('ins').textContent==='Fett','format-only edits are detected');
 d=compare(snapshot('[color=red]*Text*[/color]'),snapshot('[color=blue]*Text*[/color]'));assert(d.target.querySelector('del em')&&d.target.querySelector('ins em'),'colors and nested formatting compared');
 d=compare(snapshot('- [ ] Aufgabe'),snapshot('- [x] Aufgabe'));assert(d.target.querySelector('del [aria-checked=false]')&&d.target.querySelector('ins [aria-checked=true]'),'task status changes compared');assert(!d.target.querySelector('[tabindex="0"],.note-markdown-task-checkbox'),'comparison tasks remain readonly');
 d=compare(snapshot('Grüße 👩‍💻\n\n@Steffen Krause #Software'),snapshot('Grüße 😀\n\n@Steffen Krause #Software'));
 assert(d.target.textContent.includes('Grüße ')&&d.target.textContent.includes('👩‍💻')&&d.target.textContent.includes('😀'),'Unicode and emoji never truncated');assert(d.target.querySelector('.note-person-token')&&d.target.querySelector('.note-tag-token'),'semantic highlights preserved');
 d=compare(snapshot('1. Alt\n2. Gleich\n\n```\na < b\n```'),snapshot('1. Neu\n2. Gleich\n\n```\na <= b\n```'));
 assert(d.target.querySelector('.note-markdown-list')&&d.target.querySelector('pre code')&&d.target.textContent.includes('Gleich'),'lists and code stay readable');
 const id='51cab944-0920-4f5e-a5e7-34672f3a01d1',content='![Bild](mailnotes-image:'+id+')';
 d=compare(snapshot(content,{images:[{imageId:id,hash:'same'}]}),snapshot(content,{images:[{imageId:id,hash:'same'}]}));
 assert(!d.result.changed&&d.target.querySelectorAll('img').length===1,'same image is not changed by different historical URL');
 d=compare(snapshot(content,{images:[{imageId:id,hash:'old'}]}),snapshot(content,{images:[{imageId:id,hash:'new'}]}));
 assert(d.target.querySelector('del img').src.includes('versionId=v1')&&d.target.querySelector('ins img').src.includes('versionId=B%3Asession'),'image changes use correct isolated snapshot URLs');
 d=compare(snapshot(content,{images:[{imageId:id}]}),snapshot(''));assert(d.target.querySelector('del img')&&!d.target.querySelector('ins'),'removed images remain visible from historical source');
 d=compare(snapshot(''),snapshot('Neu'));assert(d.target.querySelector('ins').textContent==='Neu'&&!d.target.textContent.includes('existiert'),'new text against empty note');
 d=compare(snapshot('Alt'),snapshot(''));assert(d.target.querySelector('del').textContent==='Alt'&&!d.target.querySelector('ins'),'deleted current note marks old content removed');
 d=compare(snapshot('Gleich'),snapshot('Gleich'));assert(!d.result.changed&&!d.target.querySelector('ins,del'),'identical notes show no changes');
 d=compare(snapshot('',{links:'https://alt.example\nhttps://gleich.example',fileLinks:[{path:'/alter/pfad.pdf'}]}),snapshot('',{links:'["https://neu.example","https://gleich.example"]',fileLinks:[{path:'/neuer/pfad.pdf'}]}));
 assert(d.result.changed&&d.target.querySelectorAll('h4').length===2&&d.target.querySelector('del').textContent==='https://alt.example','URL and file link differences included');assert(d.target.textContent.includes('/alter/pfad.pdf')&&d.target.textContent.includes('/neuer/pfad.pdf'),'old and new paths visible');
 d=compare(snapshot('',{links:'["A","B"]'}),snapshot('',{links:'["B","A"]'}));assert(d.result.changed,'URL reordering detected');
 d=compare(snapshot('',{fileLinks:[{path:'B'},{path:'A'}]}),snapshot('',{fileLinks:[{path:'A'},{path:'B'}]}));assert(!d.result.changed,'file API ordering does not invent changes');
 d=compare(snapshot('<img src=x onerror=alert(1)> [x](javascript:alert(1))',{fileLinks:[{path:'<svg onload=alert(1)>'}]}),snapshot('<img src=x onerror=alert(2)>'));
 assert(!d.target.querySelector('img,svg,script,[onerror],[onload],a[href^="javascript:"]')&&d.target.textContent.includes('<img'),'comparison never parses raw note or path HTML');
 const largeA='A '.repeat(65000),largeB='B '.repeat(65000);d=compare(snapshot(largeA),snapshot(largeB));
 assert(d.result.coarse&&d.target.querySelector('del').textContent===largeA&&d.target.querySelector('ins').textContent===largeB,'exceptionally large notes remain complete without an unbounded word diff');
}
