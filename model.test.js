'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function loadModel() {
  const normalize = value =>
    String(value ?? '')
      .trim()
      .normalize('NFD')
      .replace(/\p{Diacritic}/gu, '')
      .replace(/\s+/g, ' ')
      .toLowerCase();

  const context = vm.createContext({
    Workbook: { normalize },
    PropertyPhotos: [],
  });
  const source = fs.readFileSync('model.js', 'utf8');
  vm.runInContext(`${source}\nglobalThis.__model = InheritanceModel;`, context);
  return context.__model;
}

test('InheritanceModel merges proposals, detects conflicts, classifies off-average heirs, and builds chart breakdowns', () => {
  const InheritanceModel = loadModel();
  const heirs = ['Ana', 'Bruno', 'Carla', 'Diego', 'Elena'];
  const labels = ['Av 1', 'Av 2', 'Av 3'];
  const conditions = ['Excelente', 'Bom', 'Regular', 'Ruim', 'Crítico'];

  const makeRow = (key, row, address, interests, values, condition) => ({
    key,
    row,
    address,
    incumbent: '',
    interests,
    values,
    condition,
    depreciation: null,
    occupancy: 'A confirmar',
    previousWarnings: [],
    previousNotes: '',
  });

  const book1 = {
    sheets: [{
      source: 'A.xlsx',
      heirs,
      labels,
      conditions,
      rows: new Map([
        ['k1', makeRow('k1', 6, 'Rua A, 1', ['Ana'], [100000, 200000, null], 'Bom')],
        ['k2', makeRow('k2', 7, 'Rua B, 2', [], [300000, 300000, 300000], 'Regular')],
      ]),
    }],
  };

  const book2 = {
    sheets: [{
      source: 'B.xlsx',
      heirs,
      labels,
      conditions,
      rows: new Map([
        ['k1', makeRow('k1', 6, 'Rua A, 1', ['Bruno'], [100000, 220000, null], 'Bom')],
        ['k2', makeRow('k2', 7, 'Rua B, 2', [], [300000, 300000, 300000], 'Regular')],
      ]),
    }],
  };

  const merged = InheritanceModel.makeModel([book1, book2]);
  assert.equal(merged.rows.length, 2);
  assert.deepEqual(Array.from(merged.rows[0].interests), ['Ana', 'Bruno']);
  assert.deepEqual(Array.from(merged.rows[0].divergent), ['Av 2']);

  const summary = InheritanceModel.calculate(merged);
  assert.equal(summary.counters.all, 2);
  assert.equal(summary.counters.disputed, 1);
  assert.equal(summary.counters.unassigned, 1);
  assert.equal(summary.counters.divergent, 1);
  assert.equal(summary.gross, 45000000);
  assert.equal(summary.quota, 9000000);

  // Ana & Bruno are above average (135k vs 90k); Carla, Diego, Elena are below average (60k vs 90k)
  assert.deepEqual(Array.from(summary.balanceStates), ['above', 'above', 'below', 'below', 'below']);
  assert.equal(summary.offAverageCount, 5);
  assert.equal(summary.statusBreakdown.disputed.count, 1);
  assert.equal(summary.statusBreakdown.unassigned.count, 1);
  assert.equal(summary.conditionBreakdown.length, 2);

  // Tolerance check: within R$ 0,50 counts as balanced
  assert.equal(InheritanceModel.classifyBalance(0), 'balanced');
  assert.equal(InheritanceModel.classifyBalance(49), 'balanced');
  assert.equal(InheritanceModel.classifyBalance(-49), 'balanced');
  assert.equal(InheritanceModel.classifyBalance(51), 'above');
  assert.equal(InheritanceModel.classifyBalance(-51), 'below');

  // Resolving valuation divergence clears the warning
  InheritanceModel.assign(merged, 'k1', 210000, 'values', 1);
  assert.deepEqual(Array.from(merged.rows[0].divergent), []);
  const updated = InheritanceModel.calculate(merged);
  assert.equal(updated.counters.divergent, 0);

  // Sample properties and unlisted addresses resolve to valid local building photographs
  assert.equal(
    InheritanceModel.photoFor('Av. Conselheiro Rosa e Silva, 412', 0),
    'src/assets/images/imovel_rosa_silva_1796995179885.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua das Laranjeiras, 188', 1),
    'src/assets/images/imovel_laranjeiras_1796995180744.jpg'
  );
  assert.match(InheritanceModel.photoFor('Rua Desconhecida, 999', 2), /^src\/assets\/images\/imovel_.*\.jpg$/);
  assert.match(InheritanceModel.fallbackPhoto(7), /^src\/assets\/images\/imovel_.*\.jpg$/);
});
