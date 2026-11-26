// node test.js
const assert = require('node:assert');
const { webcrypto } = require('node:crypto');
const { BLACK_TFLOW, buildEntries, parseWhen, randomIndex, drawOne } = require('./draw.js');

const at = '20/11/2026 10:00';
const rows = [
  ['usuario', 'comentario', 'data'],
  ['@ana', '@amigo1', at],                        // 2 vale
  ['', '', ''],                                   // 3 vazia
  ['@bia', 'quero muito', at],                    // 4 sem marcação
  ['ana', '@Amigo1 de novo', at],                 // 5 amigo repetido
  ['ana', '@amigo2', at],                         // 6 vale
  ['@caio', '@caio', at],                         // 7 marcou a si mesmo
  ['@caio', '@usetflow', at],                     // 8 marcou a marca
  ['tflow.campobom', '@amigo3', at],              // 9 a própria loja
  ['@duda', '@amigo4', '26/11/2026 10:00'],       // 10 depois do prazo
  ['@duda', '@amigo5', '18/11/2026 08:59'],       // 11 antes do início
  ['@edu', '@amigo6', '25/11/2026 23:59'],        // 12 vale (último minuto)
  ['@func', '@amigo7', at],                       // 13 perfil excluído
  ['@gil', '@amigo8', 'ontem']                    // 14 data ilegível
];
const options = { userCol: 0, textCol: 1, dateCol: 2, hasHeader: true };

const result = buildEntries(rows, { ...options, rules: { ...BLACK_TFLOW, excluded: ['@Func'] } });
assert.deepStrictEqual(result.entries.map((e) => e.row), [2, 6, 12], 'número da linha do Excel preservado');
assert.strictEqual(result.people, 2);
assert.deepStrictEqual(result.rejected.map((e) => [e.row, e.reason]), [
  [4, 'sem marcação de amigo'], [5, 'amigo já marcado antes'], [7, 'sem marcação de amigo'],
  [8, 'sem marcação de amigo'], [9, 'perfil não pode participar'], [10, 'fora do período'],
  [11, 'fora do período'], [13, 'perfil não pode participar'], [14, 'data não reconhecida']
]);

// Sem prazo e sem limite por amigo: só ficam de fora quem não marcou amigo e perfis impedidos.
const loose = buildEntries(rows, { ...options, rules: { ...BLACK_TFLOW, period: false, unique: false } });
assert.deepStrictEqual(loose.rejected.map((e) => e.row), [4, 7, 8, 9]);

const all = buildEntries(rows, { ...options, rules: null });
assert.strictEqual(all.entries.length, 12);

// Planilha do mais novo para o mais antigo: vale o comentário mais antigo.
const inverted = [['u', 'c', 'd'], ['ana', '@x', '21/11/2026 10:00'], ['ana', '@x', '20/11/2026 10:00']];
assert.deepStrictEqual(buildEntries(inverted, { ...options, rules: BLACK_TFLOW }).entries.map((e) => e.row), [3]);

// Mesma data em formatos diferentes.
const expected = Date.parse('2026-11-25T23:30:00-03:00');
for (const value of ['25/11/2026 23:30', '2026-11-25 23:30', '2026-11-26T02:30:00.000Z', '2026-11-25T23:30:00-0300',
  expected / 1000, String(expected / 1000), 46351 + 23.5 / 24]) {
  assert.strictEqual(parseWhen(value), expected, 'data: ' + value);
}

const { entries } = result;
assert.strictEqual(drawOne(entries, {}, () => 0).row, 2);
assert.strictEqual(drawOne(entries, { rows: new Set([2]) }, () => 0).row, 6, 'anula só o comentário');
assert.strictEqual(drawOne(entries, { keys: new Set(['ana']) }, () => 0).row, 12, 'anula a pessoa');
assert.strictEqual(drawOne(entries, { keys: new Set(['ana', 'edu']) }), null);

// Valores na faixa que geraria viés são descartados.
const values = [0xffffffff, 7];
assert.strictEqual(randomIndex(10, (buf) => { buf[0] = values.shift(); }), 7);
assert.strictEqual(values.length, 0);

const counts = new Array(10).fill(0);
for (let i = 0; i < 100000; i++) counts[randomIndex(10, (buf) => webcrypto.getRandomValues(buf))]++;
assert.ok(counts.every((c) => c > 9500 && c < 10500), 'distribuição: ' + counts);

console.log('Todos os testes passaram.');
