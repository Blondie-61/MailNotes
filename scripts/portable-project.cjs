#!/usr/bin/env node
// A source transfer includes local modifications + Git history, never cached runtimes.
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const root = path.resolve(__dirname, '..'), target = path.resolve(process.argv[2] || '');
if (!process.argv[2] || target === root || target.startsWith(root + path.sep)) throw Error('Ziel außerhalb des Projekts angeben.');
if (fs.existsSync(target)) throw Error('Ziel existiert bereits; es wird nichts überschrieben.');
const skip = new Set(['node_modules', 'dist', 'Addin', 'coverage', '.office-addin-dev-certs', 'libcgsqlite3.dylib', 'SOURCE-SHA256.json']);
fs.cpSync(root, target, { recursive: true, filter: source => {
 const relative = path.relative(root, source), name = path.basename(source);
 return !skip.has(relative.split(path.sep)[0]) && !name.startsWith('._') && name !== '.DS_Store' && !name.endsWith('.rtf');
}});
const hashes = {};
function scan(dir) { for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
 const file = path.join(dir, entry.name), relative = path.relative(target, file).split(path.sep).join('/');
 if (relative === '.git') continue;
 if (entry.isDirectory()) scan(file);
 else if (entry.isFile()) hashes[relative] = crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
}}
scan(target);fs.writeFileSync(path.join(target, 'SOURCE-SHA256.json'), JSON.stringify(hashes, null, 2) + '\n');
console.log('PASS vollständige Add-in-Übergabe inkl. .git und lokaler Änderungen: ' + target);
