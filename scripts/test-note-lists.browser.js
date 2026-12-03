window.__mnListTestsDone=(async()=>{await window.__mnToolbarTestDone;try {
    const editor=document.getElementById('note-content'),view=document.getElementById('note-markdown-view');
    const text=()=>getEditorText('note-content');
    const edit=(raw,start=0,end=raw.length)=>{noteMarkdownEditing=true;editor.hidden=false;view.hidden=true;setEditorText('note-content',raw);setNoteToolSelection(editor,start,end);editor.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));};
    const choose=(kind)=>document.querySelector('[data-md-block="'+kind+'"]').click();
    for (const kind of ['ul','ol']) {
        const raw='VOR\nLäuft am 30.12.2026 ab,\nlaut dieser Mail aber erst am\n28.2.2027.\nNACH';
        edit(raw,raw.indexOf('30.12'),raw.indexOf('28.2.2027.')+'28.2.2027'.length);
        choose(kind);
        const flow='Läuft am 30.12.2026 ab, laut dieser Mail aber erst am 28.2.2027.';
        const expected='VOR\n'+(kind==='ul'?'- ':'1. ')+flow+'\nNACH';
        assert(text()===expected,'selected physical lines become list: '+kind+' '+text());
        showNoteMarkdownView();assert(view.querySelectorAll('.note-markdown-list').length===1,'list preview entries: '+kind);
        showNoteMarkdownEditor();setNoteToolSelection(editor,4,text().lastIndexOf('\nNACH'));choose(kind);assert(text()==='VOR\n'+flow+'\nNACH','list toggle removes prefixes: '+kind+' '+text());
    }
    edit('Erste\n@Steffen Krause #Software\nDritte');choose('ol');assert(text()==='1. Erste @Steffen Krause #Software Dritte','list across person/tag DOM spans');showNoteMarkdownView();assert(view.querySelector('.note-person-token')&&view.querySelector('.note-tag-token'),'list token highlights preserved');
    edit('- eins\n\nzwei');choose('ul');assert(text()==='- eins\n\n- zwei','mixed selection must become uniform list');
    edit('eins\n\nzwei\n```\nCode\n```\ndrei');choose('ol');assert(text()==='1. eins\n\n2. zwei\n```\nCode\n```\n3. drei','blank lines/code preserved, numbers consecutive');
    edit('eins\nzwei\ndrei',0,5);choose('ul');assert(text()==='- eins\nzwei\ndrei','selection ending at next line start excludes next line');
    edit('eins\n\nzwei');choose('ul');choose('ol');assert(text()==='1. eins\n\n2. zwei','switch bullet to numbered');choose('ul');assert(text()==='- eins\n\n- zwei','switch numbered to bullet');
    const colored='[color=gray]*Vorher\nLäuft am 30.12.2026 ab,\nlaut dieser Mail aber erst am\n28.2.2027.\nNachher*[/color]';
    edit(colored,colored.indexOf('Läuft'),colored.indexOf('28.2.2027.')+10);choose('ul');showNoteMarkdownView();
    assert(view.querySelectorAll('.note-markdown-list').length===1,'rich paragraph converted to list');
    assert(view.querySelectorAll('.note-text-color em').length===3,'color/italic preserved on list and outside paragraphs');
    assert(!view.textContent.includes('[color=')&&!view.textContent.includes('*'),'rich list must not leak markers: '+view.textContent);
    assert(view.textContent.includes('Vorher')&&view.textContent.includes('Nachher')&&view.textContent.includes('Läuft am 30.12.2026 ab,'),'rich list text unchanged');
    const saved=text();setEditorText('note-content',saved);showNoteMarkdownView();assert(view.querySelectorAll('.note-markdown-list').length===1,'rich list survives reopen');
    edit('**eins\nzwei\ndrei**');choose('ol');showNoteMarkdownView();assert(view.querySelectorAll('.note-markdown-list strong').length===1,'bold paragraph remains one item');
    noteMarkdownEditing=true;editor.hidden=false;editor.innerHTML='Erste<div>Zweite</div><div>@Steffen Krause #Software</div>';editor.focus();const range=document.createRange();range.selectNodeContents(editor);const sel=window.getSelection();sel.removeAllRanges();sel.addRange(range);choose('ul');assert(text()==='- Erste Zweite @Steffen Krause #Software','native DIV line breaks and DOM nodes');
    for (const kind of ['ul','ol','open','done']) {
        const button=kind==='ul'||kind==='ol'?'[data-md-block="'+kind+'"]':'[data-md-task="'+kind+'"]';
        const prefix=kind==='ul'?'- ':kind==='ol'?'1. ':kind==='open'?'- [ ] ':'- [x] ';
        edit('Ein Absatz\nmit weichem Umbruch.');document.querySelector(button).click();assert(text()===prefix+'Ein Absatz mit weichem Umbruch.','one flowing paragraph for '+kind);
        edit('Absatz eins\nFortsetzung\n\nAbsatz zwei\nFortsetzung');document.querySelector(button).click();const second=kind==='ol'?'2. ':prefix;assert(text()===prefix+'Absatz eins Fortsetzung\n\n'+second+'Absatz zwei Fortsetzung','two real paragraphs for '+kind);
        edit('eins\n---\nzwei');document.querySelector(button).click();assert(text()===prefix+'eins\n---\n'+second+'zwei','horizontal rule separates paragraphs for '+kind);
        edit('Ein durch Feldbreite automatisch umgebrochener langer Satz ohne gespeicherten Zeilenumbruch.');document.querySelector(button).click();assert(text()===prefix+'Ein durch Feldbreite automatisch umgebrochener langer Satz ohne gespeicherten Zeilenumbruch.','visual wrapping must not add entries for '+kind);
    }
    edit('1. eins\n2. zwei');choose('ol');assert(text()==='eins\n\nzwei','removing explicit entries preserves paragraph boundaries');choose('ol');assert(text()==='1. eins\n\n2. zwei','reapplying explicit entries preserves count');
    edit('- [ ] erste\n- [x] zweite');document.querySelector('[data-md-task="done"]').click();assert(text()==='- [x] erste\n- [x] zweite','explicit adjacent tasks remain separate');
    edit('- [ ] erste\nFortsetzung');document.querySelector('[data-md-task="done"]').click();assert(text()==='- [x] erste Fortsetzung','task continuation remains one entry');
    document.getElementById('result').textContent+='; PASS multiline lists: all four paragraph-based styles, soft/visual wrapping, explicit entries, partial lines, native DOM breaks, highlights, toggle, code and rich paragraphs';
}catch(e){document.getElementById('result').textContent='FAIL multiline lists '+e.stack;}})();
