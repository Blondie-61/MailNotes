const fs = require('fs'), path = require('path'), assert = require('assert'), vm = require('vm'), ts = require('typescript');
const root = path.resolve(__dirname, '../src/i18n');
const catalogs = {};
for (const kind of ['messages', 'templates']) {
  const de = JSON.parse(fs.readFileSync(path.join(root, 'de.' + kind + '.json')));
  for (const language of ['de', 'en', 'nl']) {
    const name = language + '.' + kind + '.json', dictionary = JSON.parse(fs.readFileSync(path.join(root, name)));
    catalogs['./' + name] = dictionary;
    assert.deepStrictEqual(Object.keys(dictionary).sort(), Object.keys(de).sort(), name + ': complete keys');
    for (const key of Object.keys(de)) {
      assert.deepStrictEqual((dictionary[key].match(/\{[a-zA-Z]\w*\}/g) || []).sort(), (de[key].match(/\{[a-zA-Z]\w*\}/g) || []).sort(), name + ': ' + key);
    }
  }
}
const compiled = ts.transpileModule(fs.readFileSync(path.join(root, 'index.ts'), 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2020, esModuleInterop: true } });
const api = {};
vm.runInNewContext(compiled.outputText, { exports: api, require: name => { assert(name in catalogs);return catalogs[name]; } });
for (const [language, locale, note] of [['de', 'de-DE', 'Notiz'], ['en', 'en-GB', 'Note'], ['nl', 'nl-NL', 'Notitie']]) {
  api.selectLanguage(language);assert.strictEqual(api.uiLocale, locale);assert.strictEqual(api.uiText('outlook.notiz'), note);
  assert(api.uiText('stickyNotes.rename-tooltip', { title: '<Project> {unchanged}' }).includes('<Project> {unchanged}'), 'User values stay literal');
}
api.selectLanguage('en');assert.strictEqual(api.uiText('noteHistory.uhr'), '', 'Intentional empty translation stays empty');
const key = 'outlook.notiz', previous = catalogs['./en.messages.json'][key];delete catalogs['./en.messages.json'][key];
assert.strictEqual(api.uiText(key), 'Notiz', 'Missing translation falls back to German');catalogs['./en.messages.json'][key] = previous;
api.selectLanguage('fr');assert.strictEqual(api.uiLanguage, 'de', 'Unsupported language falls back to German');
console.log('PASS i18n: complete catalogs/placeholders, locales, German fallback, empty translations and literal user values');
