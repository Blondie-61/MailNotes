// Isolated browser cases; loaded by test-note-highlights.cjs.
try {
    const editor = document.getElementById('note-content');
    const view = document.getElementById('note-markdown-view');
    const choose = (start, end) => {
        showNoteMarkdownEditor();
        setNoteEditorCaret(editor, start);
        const range = window.getSelection().getRangeAt(0).cloneRange();
        setNoteEditorCaret(editor, end);
        const last = window.getSelection().getRangeAt(0);
        range.setEnd(last.startContainer, last.startOffset);
        window.getSelection().removeAllRanges();
        window.getSelection().addRange(range);
    };
    const text = () => getEditorText('note-content');
    setupNoteFormatToolbar(editor);
    assert(document.querySelectorAll('[data-md-color]').length === 8, 'palette must have eight choices');
    for (const key of Object.keys(noteTextColors())) {
        noteMarkdownEditing = true;
        editor.hidden = false;
        setEditorText('note-content', 'Text');
        choose(0, 4);
        document.getElementById('note-format-color-toggle').click();
        assert(!document.getElementById('note-format-color-menu').hidden, 'palette opens');
        document.querySelector('[data-md-color="' + key + '"]').click();
        assert(text() === '[color=' + key + ']Text[/color]', 'color saved as allowed markup: ' + key + ' ' + text());
        showNoteMarkdownView();
        assert(view.querySelector('.note-text-color')?.dataset.noteColor === key, 'preview color ' + key);
        assert(view.textContent === 'Text', 'color markers leaked into preview');
        const saved = text();
        setEditorText('note-content', saved);
        showNoteMarkdownView();
        assert(view.querySelector('.note-text-color'), 'color lost on reopen');
    }
    noteMarkdownEditing = true;
    editor.hidden = false;
    setEditorText('note-content', 'Text');
    choose(0, 4);
    applyNoteTextColor('red');
    let content = text();
    choose(content.indexOf('Text'), content.indexOf('Text') + 4);
    applyNoteTextColor('blue');
    assert(text() === '[color=blue]Text[/color]', 'recolor entire text must replace old wrappers: ' + text());
    content = text();
    choose(content.indexOf('Text'), content.indexOf('Text') + 4);
    document.querySelector('[data-md-color="default"]').click();
    assert(text() === 'Text', 'default must remove color wrappers: ' + text());
    setEditorText('note-content', '[color=red]ABCDEF[/color]');
    choose(13, 15);
    applyNoteTextColor('default');
    assert(text() === '[color=red]AB[/color]CD[color=red]EF[/color]', 'partial reset preserves outside color: ' + text());
    setEditorText('note-content', '[color=red]ABCDEF[/color]');
    choose(13, 15);
    applyNoteTextColor('green');
    showNoteMarkdownView();
    assert(view.textContent === 'ABCDEF' && view.querySelectorAll('.note-text-color').length === 3, 'partial recolor preserves all text');
    noteMarkdownEditing = true;
    editor.hidden = false;
    setEditorText('note-content', '- [ ] **Aufgabe** @Steffen Krause #Software\n\nZweite Zeile');
    choose(0, text().length);
    applyNoteTextColor('violet');
    const saved = text();
    showNoteMarkdownView();
    assert(view.querySelector('.note-markdown-task-checkbox') && view.querySelector('strong') && view.querySelector('.note-person-token') && view.querySelector('.note-tag-token'), 'colored task formatting/highlights lost');
    assert(view.querySelectorAll('.note-text-color').length === 2, 'task and following paragraph have separate color wrappers');
    view.querySelector('.note-markdown-task-checkbox').click();
    assert(text() === saved.replace('- [ ]', '- [x]'), 'colored task toggle changed color/text');
    setEditorText('note-content', '[color=red]**Fett** *kursiv* ++unterstrichen++[/color]');
    showNoteMarkdownView();
    assert(view.querySelector('.note-text-color strong') && view.querySelector('.note-text-color em') && view.querySelector('.note-text-color u'), 'color must combine with markdown');
    setEditorText('note-content', '**[color=blue]Fett[/color]**');
    showNoteMarkdownView();
    assert(view.querySelector('strong .note-text-color'), 'color inside bold');
    setEditorText('note-content', '[color=red][color=blue]Text[/color][/color]');
    showNoteMarkdownView();
    assert(view.querySelectorAll('.note-text-color').length === 2 && view.textContent === 'Text', 'nested colors');
    setEditorText('note-content', '[color=javascript:alert(1)]<img src=x onerror=alert(1)>[/color]');
    showNoteMarkdownView();
    assert(!view.querySelector('img,.note-text-color'), 'unapproved colors/HTML parsed');
    assert(readableSearchSnippet('[color=red]**Text**[/color]') === 'Text', 'color controls leaked into search');
    noteMarkdownEditing = true;
    editor.hidden = false;
    setEditorText('note-content', 'Wort');
    choose(0, 4);
    applyNoteTextColor('red');
    applyNoteTextColor('blue');
    applyNoteTextColor('default');
    assert(text() === 'Wort', 'repeat palette changes must keep selection and remove previous color');
    assert(readableSearchSnippet(String.raw `\[Text\]`) === '[Text]', 'escaped brackets lost in snippet');
    setEditorText('note-content', String.raw `\[Link](https://example.com)`);
    showNoteMarkdownView();
    assert(!view.querySelector('a'), 'escaped link opened');
    noteImageState={revision:1,uploads:new Map([['51cab944-0920-4f5e-a5e7-34672f3a01d1',{mediaType:'image/png',dataBase64:'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Wl6VU0AAAAASUVORK5CYII='}]])};
    const image='![Bild](mailnotes-image:51cab944-0920-4f5e-a5e7-34672f3a01d1)';setEditorText('note-content','[color=blue]'+image+'[/color]');showNoteMarkdownView();assert(view.querySelector('.note-text-color img'),'color wrapper lost image');
    setEditorText('note-content','\\'+image);showNoteMarkdownView();assert(!view.querySelector('img')&&view.textContent===image,'escaped image reference rendered image');noteImageState=null;
    const escaped = String.raw `\*Sterne\* \[Klammern\] \#Software \@Steffen Krause \+Plus\+ \~Tilde\~ \\ Pfad\Name`;
    setEditorText('note-content', escaped);
    showNoteMarkdownView();
    assert(view.textContent === '*Sterne* [Klammern] #Software @Steffen Krause +Plus+ ~Tilde~ \\ Pfad\\Name', 'escapes display incorrect: ' + view.textContent);
    assert(!view.querySelector('em,strong,.note-person-token,.note-tag-token'), 'escaped tokens must stay literal');
    assert(text() === escaped, 'escapes changed stored raw text');
    const punct = '!"#$%&\'()*+,-./:;<=>?@[\\]^_`{|}~';
    for (const character of punct) {
        setEditorText('note-content', '\\' + character);
        showNoteMarkdownView();
        assert(view.textContent === character, 'punctuation escape: ' + character + ' ' + view.textContent);
    }
    setEditorText('note-content', String.raw `**Fett \*mit Stern\***`);
    showNoteMarkdownView();
    assert(view.querySelector('strong')?.textContent === 'Fett *mit Stern*', 'escaped closing markers consumed text: ' + view.textContent);
    setEditorText('note-content', String.raw `\# Überschrift
\- [ ] Keine Aufgabe
\> Kein Zitat
\---
\[color=red]Keine Farbe\[/color]`);
    showNoteMarkdownView();
    assert(!view.querySelector('h1,hr,.note-markdown-heading,.note-markdown-task-checkbox,.note-markdown-quote,.note-text-color'), 'escaped block/color syntax interpreted');
    const code = '`\\*Code\\* [color=red]Text[/color]`\n```\n\\#Code\n- [ ] Code\n[color=red]Code[/color]\n```';
    setEditorText('note-content', code);
    showNoteMarkdownView();
    assert(view.querySelectorAll('code').length === 2 && !view.querySelector('.note-text-color,.note-markdown-task-checkbox'), 'code must not parse colors/escapes/tasks');
    assert(view.querySelector('code')?.textContent === '\\*Code\\* [color=red]Text[/color]', 'backslash changed inside code');
    noteMarkdownEditing = true;
    editor.hidden = false;
    setEditorText('note-content', code);
    choose(0, text().length);
    applyNoteTextColor('green');
    assert(text().includes('```\n\\#Code\n- [ ] Code\n[color=red]Code[/color]\n```'), 'color command changed code block');
    document.getElementById('result').textContent += '; PASS eight-color palette, recolor/reset, partial/multiline selection, task/highlight/format composition, safe color markup, search text, Markdown escapes and literal code';
}
catch (e) {
    document.getElementById('result').textContent = 'FAIL colors/escapes ' + e.stack;
}
