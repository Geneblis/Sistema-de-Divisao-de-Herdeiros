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
    PropertyPhotos: [
      'Rua Afrânio Godoy, 559_.jpg',
      'Rua Cel Cornelio Soares, 195.jpg',
    ],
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
  assert.equal(summary.counters.unconditioned, 0);
  assert.equal(summary.gross, 45000000);
  assert.equal(summary.quota, 9000000);

  // Ana & Bruno are above average (135k vs 90k); Carla, Diego, Elena are below average (60k vs 90k)
  assert.deepEqual(Array.from(summary.balanceStates), ['above', 'above', 'below', 'below', 'below']);
  assert.equal(summary.offAverageCount, 5);
  assert.equal(summary.statusBreakdown.disputed.count, 1);
  assert.equal(summary.statusBreakdown.unassigned.count, 1);

  // conditionBreakdown always ends with fixed Sem condição entry (even when count is 0)
  assert.equal(summary.conditionBreakdown.length, 3);
  const fixedEmpty = summary.conditionBreakdown[summary.conditionBreakdown.length - 1];
  assert.equal(fixedEmpty.key, 'sem-condicao');
  assert.equal(fixedEmpty.label, 'Sem condição');
  assert.equal(fixedEmpty.count, 0);
  assert.equal(fixedEmpty.net, 0);

  // Tolerance check: within R$ 0,50 counts as balanced
  assert.equal(InheritanceModel.classifyBalance(0), 'balanced');
  assert.equal(InheritanceModel.classifyBalance(49), 'balanced');
  assert.equal(InheritanceModel.classifyBalance(-49), 'balanced');
  assert.equal(InheritanceModel.classifyBalance(51), 'above');
  assert.equal(InheritanceModel.classifyBalance(-51), 'below');

  // Clearing a property's condition increments unconditioned count and updates fixed Sem condição row
  InheritanceModel.assign(merged, 'k2', '', 'condition');
  const withMissingCond = InheritanceModel.calculate(merged);
  assert.equal(withMissingCond.counters.unconditioned, 1);
  const missingEntry = withMissingCond.conditionBreakdown[withMissingCond.conditionBreakdown.length - 1];
  assert.equal(missingEntry.key, 'sem-condicao');
  assert.equal(missingEntry.count, 1);
  assert.equal(missingEntry.net, 30000000);

  // Resolving valuation divergence clears the warning
  InheritanceModel.assign(merged, 'k1', 210000, 'values', 1);
  assert.deepEqual(Array.from(merged.rows[0].divergent), []);
  const updated = InheritanceModel.calculate(merged);
  assert.equal(updated.counters.divergent, 0);

  // Real catalog photos resolve to imagens/<encoded>, unknown addresses return empty string (no fake images)
  assert.equal(
    InheritanceModel.photoFor('Rua Afrânio Godoy, 559'),
    'imagens/Rua%20Afr%C3%A2nio%20Godoy%2C%20559_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Cel. Cornélio Soares, 195'),
    'imagens/Rua%20Cel%20Cornelio%20Soares%2C%20195.jpg'
  );
  assert.equal(InheritanceModel.photoFor('Rua Desconhecida, 999'), '');
});
