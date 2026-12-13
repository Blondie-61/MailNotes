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
        const expected=kind==='ul'?'VOR\n- '+flow+'\nNACH':'VOR\n1. Läuft am 30.12.2026 ab,\n2. laut dieser Mail aber erst am\n3. 28.2.2027.\nNACH';
        assert(text()===expected,'selected physical lines become list: '+kind+' '+text());
        showNoteMarkdownView();assert(view.querySelectorAll('.note-markdown-list').length===(kind==='ul'?1:3),'list preview entries: '+kind);
        showNoteMarkdownEditor();setNoteToolSelection(editor,4,text().lastIndexOf('\nNACH'));choose(kind);
        const withoutMarkers=kind==='ul'?flow:'Läuft am 30.12.2026 ab,\n\nlaut dieser Mail aber erst am\n\n28.2.2027.';
        assert(text()==='VOR\n'+withoutMarkers+'\nNACH','list toggle removes prefixes: '+kind+' '+text());
    }
    edit('Erste\n@Steffen Krause #Software\nDritte');choose('ol');assert(text()==='1. Erste\n2. @Steffen Krause #Software\n3. Dritte','list across person/tag DOM spans');showNoteMarkdownView();assert(view.querySelector('.note-person-token')&&view.querySelector('.note-tag-token'),'list token highlights preserved');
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
    edit('**eins\nzwei\ndrei**');choose('ol');showNoteMarkdownView();assert(view.querySelectorAll('.note-markdown-list strong').length===3,'bold formatting survives at each numbered line');
    noteMarkdownEditing=true;editor.hidden=false;editor.innerHTML='Erste<div>Zweite</div><div>@Steffen Krause #Software</div>';editor.focus();const range=document.createRange();range.selectNodeContents(editor);const sel=window.getSelection();sel.removeAllRanges();sel.addRange(range);choose('ul');assert(text()==='- Erste Zweite @Steffen Krause #Software','native DIV line breaks and DOM nodes');
    for (const kind of ['ul','ol','open','done']) {
        const button=kind==='ul'||kind==='ol'?'[data-md-block="'+kind+'"]':'[data-md-task="'+kind+'"]';
        const prefix=kind==='ul'?'- ':kind==='ol'?'1. ':kind==='open'?'- [ ] ':'- [x] ';
        edit('Ein Absatz\nmit weichem Umbruch.');document.querySelector(button).click();assert(text()===(kind==='ol'?'1. Ein Absatz\n2. mit weichem Umbruch.':prefix+'Ein Absatz mit weichem Umbruch.'),'explicit line break behavior for '+kind);
        edit('Absatz eins\nFortsetzung\n\nAbsatz zwei\nFortsetzung');document.querySelector(button).click();const second=kind==='ol'?'2. ':prefix;assert(text()===(kind==='ol'?'1. Absatz eins\n2. Fortsetzung\n\n3. Absatz zwei\n4. Fortsetzung':prefix+'Absatz eins Fortsetzung\n\n'+second+'Absatz zwei Fortsetzung'),'paragraph boundaries for '+kind);
        edit('eins\n---\nzwei');document.querySelector(button).click();assert(text()===prefix+'eins\n---\n'+second+'zwei','horizontal rule separates paragraphs for '+kind);
        edit('Ein durch Feldbreite automatisch umgebrochener langer Satz ohne gespeicherten Zeilenumbruch.');document.querySelector(button).click();assert(text()===prefix+'Ein durch Feldbreite automatisch umgebrochener langer Satz ohne gespeicherten Zeilenumbruch.','visual wrapping must not add entries for '+kind);
    }
    edit('1. eins\n2. zwei');choose('ol');assert(text()==='eins\n\nzwei','removing explicit entries preserves paragraph boundaries');choose('ol');assert(text()==='1. eins\n\n2. zwei','reapplying explicit entries preserves count');
    edit('- [ ] erste\n- [x] zweite');document.querySelector('[data-md-task="done"]').click();assert(text()==='- [x] erste\n- [x] zweite','explicit adjacent tasks remain separate');
    edit('- [ ] erste\nFortsetzung');document.querySelector('[data-md-task="done"]').click();assert(text()==='- [x] erste Fortsetzung','task continuation remains one entry');
    const key=(name, shiftKey=false)=>handleNoteListKey(editor,new KeyboardEvent('keydown',{key:name,shiftKey,cancelable:true}));
    const reportedLines=[
        'Nummerierung überprüfen. Zwei mit Enter getrennte Absätze ergeben einen Punkt.',
        'Statusleiste entfernen, wenn keine Meldung angezeigt wird.',
        'Kann die Notiz beim Aufwachen ein paar Mal wackeln?',
        'Löschen einer Notiz aus dem Menü Haftnotizen.',
        'Multilingual',
        'Anleitung'
    ];
    edit(reportedLines.join('\n'));choose('ol');
    assert(text()===reportedLines.map((line,index)=>(index+1)+'. '+line).join('\n'),'six legacy lines must yield six numbered points');
    showNoteMarkdownView();
    assert(view.querySelectorAll('.note-markdown-list-marker').length===6,'all six markers must also appear in preview');
    edit('Erster',6,6);assert(key('Enter'),'Enter creates a paragraph');
    document.execCommand('insertText',false,'Zweiter');
    assert(text()==='Erster\n\nZweiter','Enter must preserve a paragraph boundary: '+JSON.stringify(text()));
    setNoteToolSelection(editor,0,text().length);choose('ol');
    assert(text()==='1. Erster\n\n2. Zweiter','number both paragraphs');
    edit('1. Erster',9,9);assert(key('Enter'),'continue existing list');
    document.execCommand('insertText',false,'Zweiter');
    assert(text()==='1. Erster\n2. Zweiter','Enter continues numbering: '+JSON.stringify(text()));
    edit('1. Eins\n2. Drei\n3. Vier',7,7);assert(key('Enter'),'insert inside numbered series');
    document.execCommand('insertText',false,'Zwei');
    assert(text()==='1. Eins\n2. Zwei\n3. Drei\n4. Vier','following items must be renumbered after insertion: '+JSON.stringify(text()));
    edit(text(),8,16);document.execCommand('delete');renumberNoteLists(editor);
    assert(text()==='1. Eins\n2. Drei\n3. Vier','deleting an item closes the numbering gap: '+JSON.stringify(text()));
    edit('2. Drei\n3. Vier\n\nAbsatz\n1. Andere\n```\n9. Code\n```',0,0);
    renumberNoteLists(editor);
    assert(text()==='1. Drei\n2. Vier\n\nAbsatz\n1. Andere\n```\n9. Code\n```','deleting the first item restarts numbering and preserves fenced code');
    edit('1. Erster\n2. Zweiter\n3. Dritter',16,16);
    assert(key('Tab'),'Tab handled inside numbered list');
    assert(text()==='1. Erster\n  2. Zweiter\n3. Dritter','Tab indents only the caret line and marker');
    showNoteMarkdownView();
    const [first,second,third]=view.querySelectorAll('.note-markdown-list');
    assert(!first.style.marginInlineStart&&second.style.marginInlineStart==='1.5em'&&!third.style.marginInlineStart,'preview indents only the target item');
    showNoteMarkdownEditor();setNoteToolSelection(editor,18);
    assert(key('Tab',true)&&text()==='1. Erster\n2. Zweiter\n3. Dritter','Shift+Tab outdents only the caret line');
    document.getElementById('result').textContent+='; PASS multiline lists: all four paragraph-based styles, soft/visual wrapping, explicit entries, partial lines, native DOM breaks, highlights, toggle, code and rich paragraphs';
}catch(e){document.getElementById('result').textContent='FAIL multiline lists '+e.stack;}})();
