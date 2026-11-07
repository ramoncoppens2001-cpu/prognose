// Controleert de JavaScript in alle <script>-blokken op syntaxfouten.
const fs = require('fs'), vm = require('vm');
const html = fs.readFileSync(process.argv[2] || 'index.html', 'utf8');
const blokken = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(m => m[1]);
let fout = 0;
blokken.forEach((code, i) => { try { new vm.Script(code, {filename: `script ${i + 1}`}); } catch (e) { fout++; console.error(`script ${i + 1}: ${e.message}`); } });
console.log(`${blokken.length} scriptblokken, ${fout} met fouten`);
process.exitCode = fout ? 1 : 0;
