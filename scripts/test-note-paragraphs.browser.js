// Paragraph behavior uses the production renderer and format commands.
try {
    const editor=document.getElementById('note-content'),view=document.getElementById('note-markdown-view');
    const text=()=>getEditorText('note-content');
    const select=(start,end)=>{
        showNoteMarkdownEditor();setNoteEditorCaret(editor,start);
        const r=window.getSelection().getRangeAt(0).cloneRange();setNoteEditorCaret(editor,end);
        const last=window.getSelection().getRangeAt(0);r.setEnd(last.startContainer,last.startOffset);
        window.getSelection().removeAllRanges();window.getSelection().addRange(r);
    };
    const edit=raw=>{noteMarkdownEditing=true;editor.hidden=false;setEditorText('note-content',raw);select(0,raw.length);};
    const raw='Hätte eigentlich nichts\nkosten dürfen, da 30-tägige\nTestversion. Läuft am 30.12.2026 ab,\nlaut dieser Mail aber erst am 28.2.2027.';
    for(const marker of ['*','**','++','~~']) {
        edit(raw);applyNoteMarkdownFormat(marker);
        assert(text()===marker+raw+marker,'one pair per paragraph: '+marker+' '+text());
        const stored=text();showNoteMarkdownView();
        const tag=marker==='*'?'em':marker==='**'?'strong':marker==='++'?'u':'del';
        assert(view.querySelectorAll(tag).length===1&&view.querySelector(tag).textContent===raw,'multiline preview '+marker);
        setEditorText('note-content',stored);showNoteMarkdownView();assert(text()===stored,'reopen must preserve paragraph markup');
        select(marker.length,marker.length+raw.length);applyNoteMarkdownFormat(marker);assert(text()===raw,'toggle paragraph off '+marker);
    }
    edit(raw);applyNoteMarkdownFormat('**');applyNoteMarkdownFormat('*');
    assert(text()==='***'+raw+'***','nested multiline bold/italic');showNoteMarkdownView();assert(view.querySelector('strong em,em strong')?.textContent===raw,'nested multiline preview');
    select(3,3+raw.length);applyNoteMarkdownFormat('*');assert(text()==='**'+raw+'**','remove only italic');
    select(2,2+raw.length);applyNoteMarkdownFormat('**');assert(text()===raw,'remove remaining bold');
    edit(raw);applyNoteTextColor('blue');assert(text()==='[color=blue]'+raw+'[/color]','one color wrapper per paragraph');
    const colored=text();showNoteMarkdownView();assert(view.querySelectorAll('.note-text-color').length===1&&view.querySelector('.note-text-color').textContent===raw,'multiline color preview');
    setEditorText('note-content',colored);showNoteMarkdownView();assert(text()===colored,'reopen color raw');
    select(12,12+raw.length);applyNoteTextColor('default');assert(text()===raw,'remove multiline color');
    edit('[color=blue]*'+raw+'*[/color]');showNoteMarkdownView();assert(view.querySelector('.note-text-color em')?.textContent===raw,'multiline color and italic');
    const old='*eins*\n*zwei*\n*drei*';edit(old);showNoteMarkdownView();assert(view.querySelectorAll('em').length===3&&text()===old,'legacy linewise markup must remain readable/unchanged');
    select(0,old.length);applyNoteMarkdownFormat('*');assert(text()==='eins\nzwei\ndrei','legacy linewise toggle off');
    const oldColor='[color=red]eins[/color]\n[color=red]zwei[/color]';edit(oldColor);applyNoteTextColor('blue');assert(text()==='[color=blue]eins\nzwei[/color]','recolor legacy wrappers as one paragraph');
    edit('VOR eins\nzwei NACH');select(4,13);applyNoteMarkdownFormat('*');assert(text()==='VOR *eins\nzwei* NACH','partial paragraph must preserve outside text');
    edit('eins\nzwei\n\ndrei\nvier');applyNoteTextColor('green');assert(text()==='[color=green]eins\nzwei[/color]\n\n[color=green]drei\nvier[/color]','blank line separates color wrappers');
    edit('eins\nzwei\n\ndrei\nvier');applyNoteMarkdownFormat('**');applyNoteMarkdownFormat('**');assert(text()==='eins\nzwei\n\ndrei\nvier','immediate toggle across two paragraphs');
    edit('eins\nzwei\n\ndrei\nvier');applyNoteMarkdownFormat('**');applyNoteMarkdownFormat('*');applyNoteMarkdownFormat('*');applyNoteMarkdownFormat('**');assert(text()==='eins\nzwei\n\ndrei\nvier','nested immediate toggles across two paragraphs');
    const blocks='# Titel\n- [ ] Aufgabe\nNormal\nweiter\n```\nCode\n```\n> Zitat';edit(blocks);applyNoteMarkdownFormat('**');
    assert(text()==='# **Titel**\n- [ ] **Aufgabe**\n**Normal\nweiter**\n```\nCode\n```\n> **Zitat**','formatting must preserve block markers and code: '+text());
    showNoteMarkdownView();assert(view.querySelector('.note-markdown-task-checkbox')&&view.querySelector('code').textContent==='Code','blocks after formatting');
    const previewText=view.textContent;view.querySelector('.note-markdown-task-checkbox').click();assert(text().includes('- [x] **Aufgabe**'),'task offset after paragraph formatting: '+JSON.stringify(text()));
    edit('*unvollständig\n\nspäter*');showNoteMarkdownView();assert(!view.querySelector('em'),'inline format must not cross blank paragraph boundary');
    edit('[color=red]unvollständig\n\nspäter[/color]');showNoteMarkdownView();assert(!view.querySelector('.note-text-color'),'color must not cross blank paragraph boundary');
    edit('- [ ]');applyNoteTextColor('red');assert(text()==='- [ ]','empty task marker must remain unchanged');
    const header='**[color=red]Teamviewer[/color]**-Abo (Mobile\nDevices). ';
    const legacyItalic='*Hätte eigentlich nichts*\n*kosten dürfen, da 30-tägige*\n*Testversion. Läuft am 30.12.2026 ab,*\n*laut dieser Mail aber erst am 28.2.2027.*';
    const plainItalic='Hätte eigentlich nichts\nkosten dürfen, da 30-tägige\nTestversion. Läuft am 30.12.2026 ab,\nlaut dieser Mail aber erst am 28.2.2027.';
    for (const includeMarkers of [false,true]) {
      edit(header+legacyItalic);
      select(header.length+(includeMarkers?0:1),text().length-(includeMarkers?0:1));
      applyNoteTextColor('blue');applyNoteTextColor('default');applyNoteMarkdownFormat('*');
      assert(text()===header+plainItalic,'reported blue/default/italic-off sequence left stale markers, includeMarkers='+includeMarkers+' '+text());
    }
    edit('*ABCDEF*');select(3,5);applyNoteMarkdownFormat('*');assert(text()==='*AB*CD*EF*','partial italic removal must preserve outside text');applyNoteMarkdownFormat('*');assert(text()==='*ABCDEF*','partial italic reapply must merge adjoining spans');
    edit('***ABCDEF***');select(5,7);applyNoteMarkdownFormat('**');showNoteMarkdownView();assert(view.querySelectorAll('strong').length===2&&view.querySelector('em').textContent==='ABCDEF','partial bold removal must preserve italic');
    edit('**eins** zwei');applyNoteMarkdownFormat('**');assert(text()==='**eins zwei**','mixed text must become uniformly bold');
    edit('**eins**\n\nzwei');applyNoteMarkdownFormat('**');assert(text()==='**eins**\n\n**zwei**','mixed paragraphs must use one common toggle decision');
    edit('[color=blue]*eins*\n*zwei*[/color]');applyNoteMarkdownFormat('*');assert(text()==='[color=blue]eins\nzwei[/color]','remove separate italic spans inside color');
    edit('*[color=blue]eins\nzwei[/color]*');applyNoteMarkdownFormat('*');assert(text()==='[color=blue]eins\nzwei[/color]','remove italic around color');
    edit('***[color=blue]eins\nzwei[/color]***');applyNoteMarkdownFormat('**');assert(text()==='*[color=blue]eins\nzwei[/color]*','remove bold must preserve nested color and italic');
    edit('*eins `*` zwei*');showNoteMarkdownView();assert(view.querySelector('em').textContent==='eins * zwei'&&view.querySelector('code').textContent==='*','inline code star must not close italic');select(0,text().length);applyNoteMarkdownFormat('*');assert(text()==='eins `*` zwei','code star must not be deleted on italic removal');
    edit('*[Link](https://example.com/a*b) Text*');showNoteMarkdownView();assert(view.querySelector('em a')?.textContent==='Link','URL star must not close italic');select(0,text().length);applyNoteMarkdownFormat('*');assert(text()==='[Link](https://example.com/a*b) Text','URL star must remain on italic removal');
    for (const includeMarkers of [false,true]) {
      edit(header+'*'+plainItalic+'*');select(header.length+(includeMarkers?0:1),text().length-(includeMarkers?0:1));applyNoteTextColor('blue');applyNoteTextColor('default');applyNoteMarkdownFormat('*');assert(text()===header+plainItalic,'compact italic blue/default/off regression');
    }
    const grayReport='**[color=red]Teamviewer[/color]**-Abo (Mobile\nDevices). [color=gray]*Hätte eigentlich nichts\nkosten dürfen, da 30-tägige\nTestversion. Läuft am 30.12.2026 ab,\nlaut dieser Mail aber erst am 28.2.2027.*[/color]\n\n@Steffen Krause #Software #PayPal';
    edit(grayReport);showNoteMarkdownView();assert(view.querySelector('strong .note-text-color')?.textContent==='Teamviewer','reported red bold not rendered: '+view.innerHTML);assert(view.querySelector('.note-text-color em')?.textContent===plainItalic,'reported gray italic not rendered: '+view.innerHTML);assert(!view.textContent.includes('*'),'reported literal stars left in preview');
    document.getElementById('result').textContent+='; PASS paragraph-wide markers/colors, nested toggles, legacy markup, partial selection, block/code boundaries, reopen, task offsets and reported blue/default/italic-off regression';
} catch(e) {document.getElementById('result').textContent='FAIL paragraphs '+e.stack;}
