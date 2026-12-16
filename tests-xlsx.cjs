const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const assert = require('node:assert/strict');

const root = __dirname;
const source = fs.readFileSync(path.join(root, 'src/main.js'), 'utf8');
const seedPath = process.env.SEED_FILE || path.join(root, '..', 'carteira_inicial_migracao.json');
if (!fs.existsSync(seedPath)) throw new Error(`Arquivo privado de migração não encontrado: ${seedPath}`);
const seed = JSON.parse(fs.readFileSync(seedPath, 'utf8'));
const outputPath = process.argv[2] || path.join(require('node:os').tmpdir(), 'meu-controle-acoes-relatorio-teste.xlsx');

function extractFunction(name) {
  const start = source.indexOf(`function ${name}(`);
  assert.notEqual(start, -1, `Função ausente: ${name}`);
  const brace = source.indexOf('{', start);
  let depth = 0, quote = null, escaped = false, lineComment = false, blockComment = false;
  for (let i = brace; i < source.length; i++) {
    const c = source[i], next = source[i + 1];
    if (lineComment) { if (c === '\n') lineComment = false; continue; }
    if (blockComment) { if (c === '*' && next === '/') { blockComment = false; i++; } continue; }
    if (quote) {
      if (escaped) { escaped = false; continue; }
      if (c === '\\') { escaped = true; continue; }
      if (c === quote) quote = null;
      continue;
    }
    if (c === '/' && next === '/') { lineComment = true; i++; continue; }
    if (c === '/' && next === '*') { blockComment = true; i++; continue; }
    if (c === '"' || c === "'" || c === '`') { quote = c; continue; }
    if (c === '{') depth++;
    if (c === '}' && --depth === 0) return source.slice(start, i + 1);
  }
  throw new Error(`Função não terminada: ${name}`);
}

let writePromise = null;
const ctx = {
  state: seed,
  MONTHS: ['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'],
  todayISO: () => '2026-12-15',
  $: id => ({ value: '2026' }),
  TextEncoder, Uint8Array, Blob,
  xmlEsc: s => String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;'),
  downloadBlob: async (name, blob) => { writePromise = blob.arrayBuffer().then(bytes => fs.writeFileSync(outputPath, Buffer.from(bytes))); },
};
vm.createContext(ctx);
const functions = ['txCost','sortTx','calcPositions','cutoffForYear','reportForYear','colName','crc32','makeZipStored','exportReportXlsx'];
vm.runInContext(functions.map(extractFunction).join('\n'), ctx);
ctx.exportReportXlsx();
writePromise.then(() => {
  assert.ok(fs.existsSync(outputPath), 'Arquivo XLSX não foi criado');
  assert.ok(fs.statSync(outputPath).size > 1000, 'Arquivo XLSX inesperadamente pequeno');
  console.log(`XLSX de teste criado: ${outputPath}`);
}).catch(err => { console.error(err); process.exitCode = 1; });
