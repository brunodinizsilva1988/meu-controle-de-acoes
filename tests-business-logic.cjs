const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const assert = require('node:assert/strict');

const projectRoot = __dirname;
const source = fs.readFileSync(`${projectRoot}/src/main.js`, 'utf8');
const seedPath = process.env.SEED_FILE || path.join(projectRoot, '..', 'carteira_inicial_migracao.json');
if (!fs.existsSync(seedPath)) throw new Error(`Arquivo privado de migração não encontrado: ${seedPath}. Baixe-o separadamente e coloque-o ao lado da pasta do projeto.`);
const seed = JSON.parse(fs.readFileSync(seedPath, 'utf8'));

function extractFunction(name) {
  const start = source.indexOf(`function ${name}(`);
  assert.notEqual(start, -1, `Função ausente: ${name}`);
  const brace = source.indexOf('{', start);
  let depth = 0;
  let quote = null;
  let escaped = false;
  let lineComment = false;
  let blockComment = false;
  for (let i = brace; i < source.length; i++) {
    const c = source[i];
    const next = source[i + 1];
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

const ctx = {
  state: seed,
  DEFAULT_SECTORS: {},
  DEFAULT_DIVIDEND_CALENDAR: {},
  MONTHS: ['Jan','Fev','Mar','Abr','Mai','Jun','Jul','Ago','Set','Out','Nov','Dez'],
  todayISO: () => '2026-12-15',
  fmtQty: n => String(n),
  fmtMoney: n => `R$ ${Number(n).toFixed(2)}`,
  esc: s => String(s),
  COLORS: ['#15916d','#397fb0','#d1a04b','#7c6bb0','#d36d72','#48a5a0','#8c9aaa','#c58b5a'],
};
vm.createContext(ctx);
const functions = [
  'txCost','sortTx','calcPositions','cutoffForYear','validateSale','reportForYear',
  'csvNumber','ensureCalendarTicker','allTickers','donutHTML','parseMoney','parseInterNote'
];
vm.runInContext(functions.map(extractFunction).join('\n'), ctx);

// Importação inicial e posições históricas.
let positions = ctx.calcPositions('2026-12-31');
assert.equal(seed.transactions.length, 42);
assert.equal(positions.reduce((sum, p) => sum + p.quantity, 0), 750);
assert.equal(Math.round(positions.reduce((sum, p) => sum + p.cost, 0) * 100), 1281100);
const taee = positions.find(p => p.ticker === 'TAEE4');
assert.equal(taee.quantity, 100);
assert.ok(Math.abs(taee.avg - 13.466) < 1e-9);

// Venda reduz quantidade e custo proporcional; média permanece igual.
ctx.state = {
  ...seed,
  transactions: [...seed.transactions, {
    id: 'test-sale', date: '2026-12-15', ticker: 'TAEE4', side: 'sell',
    quantity: 20, unitPrice: 20, fees: 0.03
  }]
};
positions = ctx.calcPositions('2026-12-31');
const afterSale = positions.find(p => p.ticker === 'TAEE4');
assert.equal(afterSale.quantity, 80);
assert.ok(Math.abs(afterSale.avg - 13.466) < 1e-8);

// Nova empresa é incluída no calendário sem meses pré-marcados.
ctx.state = {
  ...seed,
  transactions: [...seed.transactions, {
    id: 'test-petr', date: '2026-12-15', ticker: 'PETR4', side: 'buy',
    quantity: 10, unitPrice: 30, fees: 0.05
  }]
};
positions = ctx.calcPositions('2026-12-31');
const petr = positions.find(p => p.ticker === 'PETR4');
assert.equal(petr.quantity, 10);
assert.ok(Math.abs(petr.cost - 300.05) < 1e-8);
ctx.ensureCalendarTicker('PETR4');
assert.deepEqual(Array.from(ctx.state.dividendCalendar.PETR4), []);

// CSV no padrão brasileiro.
assert.equal(ctx.csvNumber(1234.567), '1234,57');

// Rótulos aparecem dentro do próprio gráfico de rosca.
const donut = ctx.donutHTML([{ label: 'BBAS3', value: 100 }, { label: 'KLBN4', value: 50 }], 'ações');
assert.ok(donut.includes('donut-label'));
assert.ok(donut.includes('BBAS3'));
assert.ok(donut.includes('67%'));

// Leitor da nota digital do Inter: data do pregão, liquidação, taxa e duplicidade.
ctx.state = seed;
const line = '1-Bovespa C VIS TAEE4F PN N2 @ 10 11,17 111,70 D';
const text = [
  'Data pregão: 13/08/2025 Nº Nota: 35731801', line,
  'Taxa de Liquidação / CCP (2) 0,02 D',
  'Taxa de Registro(3) 0,00 D Emolumentos 0,00 D',
  'Corretagem 0,00 D ISS 0,00 D Outras 0,00 D',
  'Liquido para 15/08/2025 -111,72 D'
].join('\n');
const ops = ctx.parseInterNote(text, [line]);
assert.equal(ops.length, 1);
assert.equal(ops[0].date, '2025-08-13');
assert.equal(ops[0].settlementDate, '2025-08-15');
assert.equal(ops[0].ticker, 'TAEE4');
assert.equal(ops[0].fees, 0.02);
assert.equal(ops[0].duplicate, true);
assert.equal(ops[0].selected, false);

console.log('Testes de lógica concluídos:', {
  importedOperations: seed.transactions.length,
  shares: 750,
  historicalCost: 12811,
  taee4Average: taee.avg,
  newTickerCalendar: 'PETR4 sem meses pré-marcados',
  csvBrazilianNumber: ctx.csvNumber(1234.567),
  interNoteDuplicateDetected: ops[0].duplicate,
});
