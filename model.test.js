'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function loadModel() {
  const wbSource = fs.readFileSync('workbook.js', 'utf8');
  const catalogSource = fs.readFileSync('imagens/catalogo.js', 'utf8');
  const context = vm.createContext({
    TextDecoder,
    TextEncoder,
    Uint32Array,
  });
  vm.runInContext(`${wbSource}\nglobalThis.Workbook = Workbook;`, context);
  vm.runInContext(`${catalogSource}\nglobalThis.PropertyPhotos = PropertyPhotos;`, context);
  const source = fs.readFileSync('model.js', 'utf8');
  vm.runInContext(`${source}\nglobalThis.__model = InheritanceModel;`, context);
  return {
    Workbook: context.Workbook,
    InheritanceModel: context.__model,
    PropertyPhotos: context.PropertyPhotos,
  };
}

test('InheritanceModel merges proposals, detects conflicts, classifies off-average heirs, and builds chart breakdowns', () => {
  const { InheritanceModel, PropertyPhotos } = loadModel();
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
  // Cross-file merge does NOT double Monte-mor: k1 = 150k, k2 = 300k -> gross = 450k (45000000 cents)
  assert.equal(summary.gross, 45000000);
  assert.equal(summary.quota, 9000000);

  // Cálculo por Escolha (only chosen k1 = 150k split between Ana & Bruno = 75k each; unassigned k2 = 0!)
  assert.deepEqual(Array.from(summary.choiceTotals), [7500000, 7500000, 0, 0, 0]);
  assert.equal(summary.choiceTotalSum, 15000000);
  // Cálculo por herdeiro (with 1/5 division of unassigned k2 = 60k each): Ana & Bruno = 135k, others = 60k
  assert.deepEqual(Array.from(summary.totals), [13500000, 13500000, 6000000, 6000000, 6000000]);

  // Ana & Bruno are above average (135k vs 90k); Carla, Diego, Elena are below average -> marked regular and ignored from offAverageCount!
  assert.deepEqual(Array.from(summary.balanceStates), ['above', 'above', 'regular', 'regular', 'regular']);
  assert.equal(summary.offAverageCount, 2);
  assert.equal(summary.statusBreakdown.disputed.count, 1);
  assert.equal(summary.statusBreakdown.unassigned.count, 1);
  assert.equal(summary.requirements.allConditionsFilled, true);
  assert.equal(summary.requirements.criticalChosen, false);

  // conditionBreakdown always ends with fixed Sem condição entry (even when count is 0)
  assert.equal(summary.conditionBreakdown.length, 3);
  const fixedEmpty = summary.conditionBreakdown[summary.conditionBreakdown.length - 1];
  assert.equal(fixedEmpty.key, 'sem-condicao');
  assert.equal(fixedEmpty.label, 'Sem condição');
  assert.equal(fixedEmpty.count, 0);
  assert.equal(fixedEmpty.net, 0);

  // Above-average only rule: <= tolerance (at or below average) is always 'regular'; > tolerance is 'above'
  assert.equal(InheritanceModel.classifyBalance(0), 'regular');
  assert.equal(InheritanceModel.classifyBalance(49), 'regular');
  assert.equal(InheritanceModel.classifyBalance(-49), 'regular');
  assert.equal(InheritanceModel.classifyBalance(-50000), 'regular');
  assert.equal(InheritanceModel.classifyBalance(51), 'above');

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
  assert.equal(PropertyPhotos.length, 37);
  for (const name of PropertyPhotos) {
    assert.equal(fs.existsSync(`imagens/${name}`), true, `Missing image file: imagens/${name}`);
  }
  assert.equal(
    InheritanceModel.photoFor('Rua Afrânio Godoy, 559'),
    'imagens/Rua%20Afr%C3%A2nio%20Godoy%2C%20559_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Cel. Cornélio Soares, 195'),
    'imagens/Rua%20Cel%20Cornelio%20Soares%2C%20195_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Travessa Francisco Gomes, n. 75'),
    'imagens/Travessa%20Francisco%20Gomes%2C%20n.75.png'
  );
  assert.equal(
    InheritanceModel.photoFor('Travessa José de Olavo Andrade, 495'),
    'imagens/Travessa%20Jos%C3%A9%20de%20Olavo%20Andrade%20n.%20495.png'
  );
  assert.equal(
    InheritanceModel.photoFor('Travessa Sebastião Inácio, 39'),
    'imagens/Travessa%20Sebasti%C3%A3o%20a%20In%C3%A1cio%2C%20n.39.png'
  );
  assert.equal(InheritanceModel.photoFor('Rua Desconhecida, 999'), '');
});

test('InheritanceModel unions heterogeneous multi-file batches, aligns reordered labels, and consolidates all extraFields', () => {
  const { InheritanceModel } = loadModel();

  const makeRow = (key, row, address, incumbent, interests, values, condition, extraFields = {}) => ({
    key,
    row,
    address,
    incumbent,
    interests,
    values,
    condition,
    depreciation: null,
    occupancy: incumbent ? 'Ocupado' : 'A confirmar',
    previousWarnings: [],
    previousNotes: '',
    extraFields,
  });

  // File 1: 2 properties, heirs Ana & Bruno, standard label order, extra columns Área & Matrícula
  const book1 = {
    sheets: [{
      source: 'Lote-Centro.xlsx',
      heirs: ['Ana', 'Bruno'],
      labels: ['Imobiliária A', 'Imobiliária B', 'Laudo'],
      conditions: ['Excelente', 'Bom', 'Regular'],
      extraHeaders: ['Área (m²)', 'Matrícula'],
      rows: new Map([
        ['k1', makeRow('k1', 6, 'Rua Afrânio Godoy, 559', 'Ana', ['Ana'], [400000, null, 420000], 'Bom', {'Área (m²)': '120', Matrícula: '1001'})],
        ['k2', makeRow('k2', 7, 'Rua Cel. Cornélio Soares, 195', '', [], [300000, 320000, null], '', {'Área (m²)': '95'})],
      ]),
    }],
  };

  // File 2: Overlapping address with blank incumbent + brand-new property + extra heir Carla + swapped label order + new extra column IPTU
  const book2 = {
    sheets: [{
      source: 'Lote-Bairro.xlsx',
      heirs: ['Bruno', 'Carla'],
      labels: ['Laudo', 'Imobiliária B', 'Imobiliária A'],
      conditions: ['Bom', 'Ruim'],
      extraHeaders: ['IPTU', 'Observações'],
      rows: new Map([
        ['k1b', makeRow('k1b', 6, 'Rua Afrânio Godoy, 559', '', ['Carla'], [420000, 410000, null], 'Bom', {IPTU: 'R$ 1.200', Observações: 'Comercial'})],
        ['k3', makeRow('k3', 7, 'Rua Enock Inácio de Oliveira, 482', 'Carla', ['Carla'], [510000, 500000, 490000], 'Ruim', {IPTU: 'R$ 850', Observações: 'Precisa pintura'})],
      ]),
    }],
  };

  const merged = InheritanceModel.makeModel([book1, book2]);

  // All 3 unique heirs unioned across files
  assert.deepEqual(Array.from(merged.heirs), ['Ana', 'Bruno', 'Carla']);
  // All 3 unique properties extracted (2 from book1 + 1 new from book2; Rua Afrânio Godoy 559 merged cleanly!)
  assert.equal(merged.rows.length, 3);
  // Sequential non-colliding export rows
  assert.deepEqual(Array.from(merged.rows.map(r => r.row)), [6, 7, 8]);
  // All 4 extra columns discovered across both files
  assert.deepEqual(Array.from(merged.extraColumns), ['Área (m²)', 'Matrícula', 'IPTU', 'Observações']);

  // Merged property 1 combines interests, reordered appraisals, and all extraFields while ignoring Herdeiro/incumbent
  const p1 = merged.rows[0];
  assert.equal(p1.address, 'Rua Afrânio Godoy, 559');
  assert.equal(p1.incumbent, '');
  assert.deepEqual(Array.from(p1.interests), ['Ana', 'Carla']);
  assert.deepEqual(Array.from(p1.values), [400000, 410000, 420000]);
  assert.equal(p1.extraFields['Área (m²)'], '120');
  assert.equal(p1.extraFields['Matrícula'], '1001');
  assert.equal(p1.extraFields['IPTU'], 'R$ 1.200');
  assert.equal(p1.extraFields['Observações'], 'Comercial');
  assert.deepEqual(Array.from(p1.sources), ['Lote-Centro.xlsx', 'Lote-Bairro.xlsx']);

  // New property from File 2 had its values aligned from [Laudo, Imob B, Imob A] -> [Imob A, Imob B, Laudo]
  const p3 = merged.rows[2];
  assert.equal(p3.address, 'Rua Enock Inácio de Oliveira, 482');
  assert.deepEqual(Array.from(p3.values), [490000, 500000, 510000]);
  assert.equal(p3.extraFields['Observações'], 'Precisa pintura');

  // Verify calculate() handles the 3-heir consolidated model cleanly
  const summary = InheritanceModel.calculate(merged);
  assert.equal(summary.counters.all, 3);
  assert.equal(summary.counters.unconditioned, 1);
  assert.equal(summary.totals.length, 3);
});

test('Workbook.parseNumeric parses Brazilian/US currency strings and ignores empty placeholders', () => {
  const ctx = vm.createContext({
    TextDecoder,
    TextEncoder,
    Uint32Array,
  });
  vm.runInContext(`${fs.readFileSync('workbook.js', 'utf8')}\nglobalThis.__wb = Workbook;`, ctx);
  const { parseNumeric } = ctx.__wb;
  assert.equal(parseNumeric('R$ 420.000,00'), 420000);
  assert.equal(parseNumeric('R$ 1.250.345,67'), 1250345.67);
  assert.equal(parseNumeric('420.000'), 420000);
  assert.equal(parseNumeric('420,000.50'), 420000.5);
  assert.equal(parseNumeric('185000,25'), 185000.25);
  assert.equal(parseNumeric(315000), 315000);
  assert.equal(parseNumeric('—'), null);
  assert.equal(parseNumeric('N/A'), null);
  assert.equal(parseNumeric(''), null);
});

test('Workbook.addressKey and photoFor unify abbreviations, accents, neighborhoods, logradouro variants, and s/n', () => {
  const { Workbook, InheritanceModel } = loadModel();
  assert.equal(
    Workbook.addressKey('Rua Cel. Cornélio Soares, 195'),
    Workbook.addressKey('R. Coronel Cornelio Soares, nº 195')
  );
  assert.equal(
    Workbook.addressKey('Travessa Francisco Gomes, n.75'),
    Workbook.addressKey('Trav. Francisco Gomes 75')
  );
  assert.equal(
    Workbook.addressKey('Av. Dep. Afrânio Ribeiro, s/nº'),
    Workbook.addressKey('Avenida Deputado Afranio Ribeiro, s_n')
  );
  assert.equal(
    Workbook.addressKey('Rua Joaquim Conrado de Lorena e Sá, 151'),
    Workbook.addressKey('r joaquim conrado lorena e sa 151')
  );
  assert.equal(
    Workbook.addressKey('Rua Travessa Domingos Rodrigues, 188'),
    Workbook.addressKey('Travessa Domingos Rodrigues, 188')
  );
  assert.equal(
    Workbook.addressKey('Rua Afrânio Godoy, 559 - Centro'),
    Workbook.addressKey('Rua Deputado Afrânio Ribeiro, 559')
  );
  // Sub-unit suffixes with numbers are preserved and do NOT collide
  assert.notEqual(
    Workbook.addressKey('Rua Afrânio Godoy, 559 - Loja 1'),
    Workbook.addressKey('Rua Afrânio Godoy, 559 - Loja 2')
  );

  // Real photos resolve cleanly across every abbreviation/title variant (regression for R. Coronel Cornelio Soares, nº 195)
  assert.equal(
    InheritanceModel.photoFor('R. Coronel Cornelio Soares, nº 195'),
    'imagens/Rua%20Cel%20Cornelio%20Soares%2C%20195_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Travessa Domingos Rodrigues, 188'),
    'imagens/Rua%20Travessa%20Domingos%20Rodrigues%2C%20188_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Deputado Afrânio Ribeiro, 559'),
    'imagens/Rua%20Afr%C3%A2nio%20Godoy%2C%20559_.jpg'
  );
  for (const num of [559, 561, 565, 571, 575]) {
    assert.equal(
      InheritanceModel.photoFor(`Rua Deputado Afrânio Ribeiro de Godoy, ${num}`),
      `imagens/Rua%20Afr%C3%A2nio%20Godoy%2C%20${num}_.jpg`
    );
  }
  assert.equal(
    InheritanceModel.photoFor('Rua Enoch Inácio de Oliveira, 482'),
    'imagens/Rua%20Enock%20In%C3%A1cio%20de%20Oliveira%2C%20482_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Agostinho Nunes, 193'),
    'imagens/Rua%20Agostinho%20Nunes%20de%20Magalh%C3%A3es%2C%20193_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Joaquim Conrado, 151'),
    'imagens/Rua%20Joaquim%20Conrado%20de%20Lorena%20e%20S%C3%A1%2C%20151_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Cel. Cornélio Soares, S/N'),
    'imagens/Rua%20Cel%20Cornelio%20Soares%2C%20s_n_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Joaquim Timóteo, 199'),
    'imagens/R.%20Joaquim%20Tim%C3%B3teo%20de%20Lima%2C%20199%20-%20Alto%20Bom%20Jesus.jpg'
  );
});

test('Workbook.detectHeaderRow ignores title rows and Imóvel/Imagem link columns and picks the real Endereço column', () => {
  const { Workbook } = loadModel();
  assert.equal(Workbook.isValidAddressValue('Imagem'), false);
  assert.equal(Workbook.isValidAddressValue('Ver foto'), false);
  assert.equal(Workbook.isValidAddressValue('Total Geral'), false);
  assert.equal(Workbook.isValidAddressValue('12345'), false);
  assert.equal(Workbook.isValidAddressValue('Rua Cel. Cornélio Soares, 195'), true);

  // Simulate a real messy spreadsheet:
  // Row 1 = sheet title "Imóveis do Espólio"
  // Row 5 = headers where Col A says "Imóvel" (with "Imagem" hyperlinks) and Col D says "Endereço"
  const byRow = new Map([
    [1, new Map([['A', 'Imóveis do Espólio']])],
    [2, new Map([['E', 'Ana'], ['F', 'Bruno']])],
    [5, new Map([
      ['A', 'Imóvel'],
      ['B', 'Interessado'],
      ['C', 'Herdeiro'],
      ['D', 'Endereço'],
      ['E', 'João'],
      ['F', 'Maria'],
      ['G', 'Pedro'],
      ['H', 'Valor Médio'],
      ['I', 'Conservação'],
    ])],
    [6, new Map([
      ['A', 'Imagem'], ['B', 'Ana'], ['C', 'Fulano'], ['D', 'Rua Cel. Cornélio Soares, 195'],
      ['E', 180000], ['F', 200000], ['G', 189309.91], ['H', 189769.97], ['I', 'Bom'],
    ])],
    [7, new Map([
      ['A', 'Imagem'], ['B', 'Bruno'], ['C', 'Beltrano'], ['D', 'Rua Afrânio Godoy, 559'],
      ['E', 240000], ['F', 280950.19], ['G', 181800], ['H', 234250.06], ['I', 'Regular'],
    ])],
  ]);
  const hyperlinks = new Map([
    ['A6', 'https://drive.google.com/file/1'],
    ['A7', 'https://drive.google.com/file/2'],
  ]);

  const detected = Workbook.detectHeaderRow(byRow, hyperlinks);
  assert.ok(detected, 'Expected header row to be detected');
  assert.equal(detected.headerRow, 5);
  assert.equal(detected.addressCol, 'D');
});

test('Intra-sheet 50% duplicate addresses remain separate rows aligned across files, keeping exact Escolhas and gross===net', () => {
  const { InheritanceModel } = loadModel();

  const makeRow = (key, row, address, interests, values, originalAverage, condition = 'Bom') => ({
    key,
    row,
    address,
    incumbent: '',
    interests,
    values,
    originalAverage,
    condition,
    depreciation: null,
    occupancy: 'A confirmar',
    previousWarnings: [],
    previousNotes: '',
    extraFields: {},
  });

  // Two 50% rows for Rua Afrânio Godoy, 559 inside Planilha 1 (Ana chooses Part 1 = 150k, Part 2 = 175k empty)
  // Plus a repeating-third property (420k + 445k + 430k) / 3 = 431666.6666... to verify gross === net exact cent parity
  const book1 = {
    sheets: [{
      source: 'Planilha-1.xlsx',
      heirs: ['Ana', 'Bruno', 'Carla', 'Diego'],
      labels: ['Imobiliária A', 'Imobiliária B', 'Laudo'],
      conditions: ['Excelente', 'Bom', 'Regular', 'Ruim', 'Crítico'],
      rows: new Map([
        ['a1', makeRow('a1', 6, 'Rua Afrânio Godoy, 559', ['Ana'], [150000, null, null], 150000, 'Bom')],
        ['a2', makeRow('a2', 7, 'Rua Afrânio Godoy, 559', [], [175000, null, null], 175000, 'Bom')],
        ['a3', makeRow('a3', 8, 'Rua Cel. Cornélio Soares, 195', ['Ana', 'Bruno', 'Carla', 'Diego'], [420000, 445000, 430000], null, 'Crítico')],
      ]),
    }],
  };

  // Second heir's spreadsheet has the SAME two 50% rows (Bruno chooses Part 2 = 175k)
  // Cross-file merging aligns Part 1 with Part 1 and Part 2 with Part 2 without doubling Monte-mor!
  const book2 = {
    sheets: [{
      source: 'Planilha-2.xlsx',
      heirs: ['Ana', 'Bruno', 'Carla', 'Diego'],
      labels: ['Imobiliária A', 'Imobiliária B', 'Laudo'],
      conditions: ['Excelente', 'Bom', 'Regular', 'Ruim', 'Crítico'],
      rows: new Map([
        ['b1', makeRow('b1', 6, 'R. Afranio Godoy, 559', [], [150000, null, null], 150000, 'Bom')],
        ['b2', makeRow('b2', 7, 'R. Afranio Godoy, 559', ['Bruno'], [175000, null, null], 175000, 'Bom')],
        ['b3', makeRow('b3', 8, 'R. Coronel Cornelio Soares, nº 195', ['Bruno'], [420000, 445000, 430000], null, 'Crítico')],
      ]),
    }],
  };

  const merged = InheritanceModel.makeModel([book1, book2]);
  // Both 50% rows are preserved as separate rows -> 3 rows total!
  assert.equal(merged.rows.length, 3);
  assert.equal(merged.rows[0].fractionIndex, 1);
  assert.equal(merged.rows[0].fractionCount, 2);
  assert.deepEqual(Array.from(merged.rows[0].interests), ['Ana']);
  assert.equal(merged.rows[1].fractionIndex, 2);
  assert.equal(merged.rows[1].fractionCount, 2);
  assert.deepEqual(Array.from(merged.rows[1].interests), ['Bruno']);

  const summary = InheritanceModel.calculate(merged);
  // Exact cent parity: Monte-mor bruto === Monte-mor líquido when depreciation is 0% (even with 431666.6666...)
  assert.equal(summary.gross, summary.net);
  assert.equal(summary.properties.get(merged.rows[0].key).gross, 15000000);
  assert.equal(summary.properties.get(merged.rows[1].key).gross, 17500000);
  assert.equal(summary.properties.get(merged.rows[2].key).gross, 43166667);
  assert.equal(summary.gross, 75666667);

  // 4-way dispute splits equally (25% each: 43166667 / 4 = 10791667, 10791667, 10791667, 10791666)
  const p3Calc = summary.properties.get(merged.rows[2].key);
  assert.deepEqual(Array.from(p3Calc.choiceParts), [10791667, 10791667, 10791667, 10791666]);

  // Escolhas totals give Ana ONLY Part 1 (150k) + 25% of p3, and Bruno ONLY Part 2 (175k) + 25% of p3!
  assert.equal(summary.choiceTotals[0], 15000000 + 10791667);
  assert.equal(summary.choiceTotals[1], 17500000 + 10791667);

  // Requirements: all conditions filled AND Crítico property chosen
  assert.equal(summary.requirements.allConditionsFilled, true);
  assert.equal(summary.requirements.criticalChosen, true);
  assert.equal(summary.requirements.criticalTotal, 1);
  assert.equal(summary.requirements.criticalChosenCount, 1);
  assert.equal(summary.requirements.allMet, true);

  // Real catalog photo still matches addresses containing "50%"
  assert.equal(
    InheritanceModel.photoFor('Rua Afrânio Godoy, 559 (50%)'),
    'imagens/Rua%20Afr%C3%A2nio%20Godoy%2C%20559_.jpg'
  );
  assert.equal(
    InheritanceModel.photoFor('Rua Afrânio Godoy, 559 - 50%'),
    'imagens/Rua%20Afr%C3%A2nio%20Godoy%2C%20559_.jpg'
  );
});

test('buildProposalDiffs computes side-by-side deltas, conflicts, and complementary fields', () => {
  const { InheritanceModel } = loadModel();
  const makeRow = (key, address, interests, values, condition, extraFields = {}) => ({
    key,
    rowNumber: 6,
    address,
    incumbent: '',
    interests,
    values,
    originalAverage: null,
    condition,
    depreciation: null,
    occupancy: 'A confirmar',
    previousWarnings: [],
    previousNotes: '',
    extraFields,
    extraOccurrences: [],
  });

  const bookA = {
    sheets: [{
      source: 'Planilha-Ana.xlsx',
      heirs: ['Ana', 'Bruno'],
      labels: ['Imobiliária A', 'Imobiliária B', 'Laudo'],
      conditions: ['Excelente', 'Bom', 'Regular', 'Ruim'],
      rows: new Map([
        ['k1', makeRow('k1', 'Rua Cel. Cornélio Soares, 195', ['Ana'], [310000, 325000, null], 'Bom', { Observacao: 'Frente norte', Bairro: 'Centro' })],
        ['k3', makeRow('k3', 'Rua Afrânio Godoy, 559', ['Ana'], [420000, 445000, 430000], 'Bom', { Bairro: 'Centro' })],
      ]),
    }],
  };
  const bookB = {
    sheets: [{
      source: 'Planilha-Bruno.xlsx',
      heirs: ['Ana', 'Bruno'],
      labels: ['Imobiliária A', 'Imobiliária B', 'Laudo'],
      conditions: ['Excelente', 'Bom', 'Regular', 'Ruim'],
      rows: new Map([
        ['k2', makeRow('k2', 'R. Coronel Cornelio Soares, nº 195', ['Bruno'], [310000, 340000, 315000], 'Regular', { Observacao: 'Reformado', Bairro: 'Centro' })],
        ['k4', makeRow('k4', 'R. Afranio Godoy, 559', ['Bruno'], [420000, 445000, 430000], 'Bom', { Bairro: 'Centro' })],
      ]),
    }],
  };

  const model = InheritanceModel.makeModel([bookA, bookB]);
  assert.equal(model.rows.length, 2);

  // Property 1: identical fields (Imobiliária A, Bairro), address spelling, and Desejo are omitted
  const prop1 = model.rows[0];
  const diff1 = InheritanceModel.buildProposalDiffs(model, prop1);

  assert.equal(diff1.sources.length, 2);
  assert.equal(diff1.sources[0].label, 'Planilha-Ana.xlsx');
  assert.equal(diff1.sources[1].label, 'Planilha-Bruno.xlsx');
  assert.equal(diff1.fields.find(f => f.id === 'address'), undefined);
  assert.equal(diff1.fields.find(f => f.id === 'interests'), undefined);
  assert.equal(diff1.fields.find(f => f.id === 'value-0'), undefined);
  assert.equal(diff1.fields.find(f => f.id === 'extra-Bairro'), undefined);

  const slot1 = diff1.fields.find(f => f.id === 'value-1');
  assert.equal(slot1.isConflict, true);
  assert.equal(slot1.delta, 15000);
  assert.deepEqual(Array.from(slot1.values), [325000, 340000]);

  const slot2 = diff1.fields.find(f => f.id === 'value-2');
  assert.equal(slot2.isConflict, false);
  assert.equal(slot2.isDiff, true);
  assert.equal(slot2.summary, 'Complementar');

  const condField = diff1.fields.find(f => f.id === 'condition');
  assert.equal(condField.isConflict, true);
  assert.equal(condField.summary, 'Bom ≠ Regular');

  const extraField = diff1.fields.find(f => f.id === 'extra-Observacao');
  assert.equal(extraField.isConflict, true);
  assert.deepEqual(Array.from(extraField.values), ['Frente norte', 'Reformado']);

  assert.equal(diff1.conflictCount, 3);

  // Property 2: identical values + only Desejo differs -> 0 diff fields, both heirs still joined in Desejo
  const prop2 = model.rows[1];
  assert.deepEqual(Array.from(prop2.interests), ['Ana', 'Bruno']);
  const diff2 = InheritanceModel.buildProposalDiffs(model, prop2);
  assert.equal(diff2.fields.length, 0);
  assert.equal(diff2.conflictCount, 0);
});

