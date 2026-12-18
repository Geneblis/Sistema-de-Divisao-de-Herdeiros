'use strict';

const InheritanceModel = (() => {
function makeModel(workbooks) {
  const sheets = workbooks.flatMap(book => book.sheets);
  if (!sheets.length) throw Error('Nenhuma planilha válida foi encontrada.');

  // 1. Union heirs across all sheets while preserving initial order
  const team = new Map();
  const heirs = [];
  const registerHeir = name => {
    const clean = String(name ?? '').trim();
    const norm = Workbook.normalize(clean);
    if (!norm || team.has(norm)) return;
    team.set(norm, clean);
    heirs.push(clean);
  };
  for (const sheet of sheets) {
    for (const name of sheet.heirs || []) registerHeir(name);
    for (const row of sheet.rows.values()) {
      for (const name of row.interests || []) registerHeir(name);
    }
  }
  if (!heirs.length) {
    for (let i = 1; i <= 5; i++) registerHeir('Herdeiro ' + i);
  }

  // 2. Determine canonical 3 evaluator labels across all sheets
  const defaultLabels = ['Avaliação 1', 'Avaliação 2', 'Avaliação 3'];
  const defaultLabelNorms = new Set(defaultLabels.map(label => Workbook.normalize(label)));
  const discoveredLabels = [];
  const discoveredNorms = new Set();
  for (const sheet of sheets) {
    for (let i = 0; i < 3; i++) {
      const candidate = String(sheet.labels?.[i] ?? '').trim();
      const norm = Workbook.normalize(candidate);
      if (!norm || defaultLabelNorms.has(norm) || discoveredNorms.has(norm)) continue;
      discoveredNorms.add(norm);
      discoveredLabels.push(candidate);
    }
  }
  const labels = [0, 1, 2].map(i => {
    if (discoveredLabels[i]) return discoveredLabels[i];
    return String(sheets[0].labels?.[i] ?? '').trim() || defaultLabels[i];
  });
  const baseLabelNorms = labels.map(label => Workbook.normalize(label));

  // Map a sheet's 3 value slots onto the canonical label order (by label match if reordered, else positionally)
  const alignValues = (sheetLabels, rawValues) => {
    const values = [null, null, null];
    const usedTargets = new Set();
    const sheetNorms = (sheetLabels || []).map(l => Workbook.normalize(l));
    rawValues.forEach((val, i) => {
      if (i >= 3) return;
      const targetIdx = sheetNorms[i] ? baseLabelNorms.indexOf(sheetNorms[i]) : -1;
      if (targetIdx !== -1 && !usedTargets.has(targetIdx)) {
        values[targetIdx] = val;
        usedTargets.add(targetIdx);
      } else if (!usedTargets.has(i)) {
        values[i] = val;
        usedTargets.add(i);
      }
    });
    return values;
  };

  // 3. Union conditions across all sheets and rows
  const conditionMap = new Map();
  const registerCondition = value => {
    const clean = String(value ?? '').trim();
    const norm = Workbook.normalize(clean);
    if (!norm || conditionMap.has(norm)) return;
    conditionMap.set(norm, clean);
  };
  for (const sheet of sheets) {
    for (const cond of sheet.conditions || []) registerCondition(cond);
    for (const row of sheet.rows.values()) {
      registerCondition(row.condition);
      for (const extra of row.extraOccurrences || []) registerCondition(extra.condition);
    }
  }
  const conditions = [...conditionMap.values()];

  // 4. Union ALL properties across ALL sheets/workbooks (merging strictly by canonical address)
  const grouped = new Map();
  const extraColumnMap = new Map();
  const registerExtraColumn = label => {
    const clean = String(label ?? '').trim();
    const norm = Workbook.normalize(clean);
    if (!norm || extraColumnMap.has(norm)) return extraColumnMap.get(norm) || clean;
    extraColumnMap.set(norm, clean);
    return clean;
  };

  const toAddressKey = address => (
    Workbook.addressKey ? Workbook.addressKey(address) : Workbook.normalize(address)
  );

  for (let sheetIndex = 0; sheetIndex < sheets.length; sheetIndex++) {
    const sheet = sheets[sheetIndex];
    for (const header of sheet.extraHeaders || []) registerExtraColumn(header);
    const orderedRows = [...sheet.rows.values()]
      .sort((a, b) => (a.row ?? 0) - (b.row ?? 0))
      .flatMap(item => [item, ...(item.extraOccurrences || [])]);

    // Track per-sheet occurrences so repeated addresses within the SAME sheet (e.g. 50% + 50%)
    // remain distinct rows and align occurrence #1 with #1, #2 with #2 across spreadsheets.
    const sheetOcc = new Map();
    for (const property of orderedRows) {
      const addrKey = toAddressKey(property.address);
      const baseKey = property.baseKey || addrKey || property.key || Workbook.normalize(property.address);
      const occ = (sheetOcc.get(baseKey) || 0) + 1;
      sheetOcc.set(baseKey, occ);
      const groupKey = occ === 1 ? baseKey : baseKey + '::' + occ;
      const alignedValues = alignValues(sheet.labels, property.values || [null, null, null]);
      const normalizedExtras = {};
      for (const [k, v] of Object.entries(property.extraFields || {})) {
        if (v == null || v === '') continue;
        const canonical = registerExtraColumn(k);
        normalizedExtras[canonical] = String(v);
      }
      const proposal = {
        ...property,
        baseKey,
        fractionIndex: occ,
        incumbent: '',
        values: alignedValues,
        originalAverage: Number.isFinite(property.originalAverage) ? property.originalAverage : null,
        extraFields: normalizedExtras,
        sheetIndex,
        source: sheet.source
      };
      delete proposal.extraOccurrences;

      if (!grouped.has(groupKey)) {
        grouped.set(groupKey, {base: proposal, baseKey, fractionIndex: occ, proposals: [proposal]});
      } else {
        const entry = grouped.get(groupKey);
        if (!entry.base.image && proposal.image) entry.base.image = proposal.image;
        entry.proposals.push(proposal);
      }
    }
  }

  const fractionCountByBase = new Map();
  for (const entry of grouped.values()) {
    fractionCountByBase.set(entry.baseKey, (fractionCountByBase.get(entry.baseKey) || 0) + 1);
  }

  const choose = (values, label, fallback, divergent) => {
    const distinct = [...new Set(values.filter(value => value != null && value !== ''))];
    if (distinct.length > 1 && !divergent.includes(label)) divergent.push(label);
    return distinct.length > 1 ? (fallback ?? distinct[0]) : (distinct[0] ?? fallback);
  };

  const averageOf = list => {
    const nums = (list || []).filter(Number.isFinite);
    return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
  };

  const usedKeys = new Set();
  const rows = [...grouped.values()].map(({base, baseKey, fractionIndex, proposals}, index) => {
    const interests = [...new Set(
      proposals.flatMap(item => item.interests || [])
        .map(name => team.get(Workbook.normalize(name)))
        .filter(Boolean)
    )];
    const divergent = [...new Set(proposals.flatMap(item => item.previousWarnings || []))];
    const values = [0, 1, 2].map(i => choose(
      proposals.map(item => item.values[i]),
      labels[i],
      base.values[i] ?? null,
      divergent
    ));
    const joinedAvg = averageOf(values);
    const primaryOriginal = proposals.find(item => Number.isFinite(item.originalAverage))?.originalAverage ?? null;
    // Preserve exact Avaliação Média from the input spreadsheet whenever present and differing from E/F/G average
    // (for example, 50% shares or rounded spreadsheet averages) so Escolhas matches the input spreadsheet cleanly.
    let lockedAverage = null;
    if (Number.isFinite(primaryOriginal)) {
      if (joinedAvg == null || Math.abs(primaryOriginal - joinedAvg) > 0.0001) {
        lockedAverage = primaryOriginal;
      }
    }

    const condition = choose(proposals.map(item => item.condition), 'Condição', base.condition || '', divergent);
    const depreciation = choose(proposals.map(item => item.depreciation), 'Depreciação', base.depreciation ?? null, divergent);
    const occupancyCandidates = proposals.map(item => item.occupancy).filter(v => v && v !== 'A confirmar');
    const occupancy = choose(
      occupancyCandidates.length ? occupancyCandidates : proposals.map(item => item.occupancy),
      'Ocupação',
      'A confirmar',
      divergent
    );
    const extraFields = {};
    const extraFieldHistory = {};
    for (const proposal of proposals) {
      for (const [fieldLabel, fieldValue] of Object.entries(proposal.extraFields || {})) {
        if (!extraFieldHistory[fieldLabel]) extraFieldHistory[fieldLabel] = [];
        extraFieldHistory[fieldLabel].push({source: proposal.source, value: fieldValue});
        if (!(fieldLabel in extraFields)) {
          extraFields[fieldLabel] = fieldValue;
        } else if (Workbook.normalize(extraFields[fieldLabel]) !== Workbook.normalize(fieldValue)) {
          if (!extraFields[fieldLabel].split(' | ').some(part => Workbook.normalize(part) === Workbook.normalize(fieldValue))) {
            extraFields[fieldLabel] = extraFields[fieldLabel] + ' | ' + fieldValue;
          }
        }
      }
    }
    const sources = [...new Set(proposals.map(item => item.source))];
    const fractionCount = Math.max(
      fractionCountByBase.get(baseKey) || 1,
      ...proposals.map(item => item.fractionCount || 1)
    );
    const rawKey = base.key || (fractionIndex > 1 ? baseKey + '::' + fractionIndex : baseKey);
    const key = usedKeys.has(rawKey) ? rawKey + '#' + index : rawKey;
    usedKeys.add(key);
    return {
      ...base,
      key,
      baseKey,
      fractionIndex,
      fractionCount,
      row: 6 + index,
      incumbent: '',
      interests,
      values,
      lockedAverage,
      summedAverages: null,
      condition,
      depreciation,
      occupancy,
      extraFields,
      extraFieldHistory,
      sources,
      proposals,
      divergent
    };
  });

  const extraColumns = [...extraColumnMap.values()];
  const sources = sheets.map(sheet => ({source: sheet.source, count: sheet.rows.size}));
  return {heirs, labels, conditions, extraColumns, sources, rows};
}

function classifyBalance(balance, tolerance = 50) {
  if (balance > tolerance) return 'above';
  return 'regular';
}

function conditionKey(value) {
  const normalized = Workbook.normalize(value || '');
  return normalized || 'sem-condicao';
}

function calculate(model) {
  let gross = 0;
  let net = 0;
  const totals = model.heirs.map(() => 0);
  const choiceTotals = model.heirs.map(() => 0);
  const counts = model.heirs.map(() => 0);
  const properties = new Map();
  const counters = {all:model.rows.length, disputed:0, unassigned:0, divergent:0, unconditioned:0};
  const statusBreakdown = {
    single: {count:0, net:0},
    disputed: {count:0, net:0},
    unassigned: {count:0, net:0}
  };
  const conditionMap = new Map();
  const unconditionedEntry = {label:'Sem condição', key:'sem-condicao', count:0, net:0};
  let criticalTotal = 0;
  let criticalChosenCount = 0;
  const criticalChosenHeirs = new Set();

  for (const property of model.rows) {
    const values = property.values.filter(Number.isFinite);
    const rawGross = Number.isFinite(property.lockedAverage)
      ? property.lockedAverage * 100
      : (values.length ? values.reduce((a,b) => a + b,0) * 100 / values.length : null);
    // Round each property's gross average to integer cents so Monte-mor bruto === Monte-mor líquido whenever depreciation is 0%.
    const grossValue = rawGross == null ? null : Math.round(rawGross + 1e-7);
    const depRate = Math.round((property.depreciation ?? 0) * 100);
    const liquid = grossValue == null ? null : (depRate === 0 ? grossValue : Math.round(grossValue * (10000 - depRate) / 10000 + 1e-7));
    const count = property.interests.length;
    const status = !count ? 'unassigned' : count > 1 ? 'disputed' : 'single';
    if (status !== 'single') counters[status]++;
    if (property.divergent.length) counters.divergent++;
    statusBreakdown[status].count++;
    statusBreakdown[status].net += liquid ?? 0;
    const condKey = conditionKey(property.condition);
    if (condKey === 'sem-condicao') {
      counters.unconditioned++;
      unconditionedEntry.count++;
      unconditionedEntry.net += liquid ?? 0;
    } else {
      const condLabel = property.condition.trim();
      const condEntry = conditionMap.get(condKey) ?? {label:condLabel, key:condKey, count:0, net:0};
      condEntry.count++;
      condEntry.net += liquid ?? 0;
      conditionMap.set(condKey, condEntry);
    }
    if (condKey === 'critico') {
      criticalTotal++;
      if (count > 0) {
        criticalChosenCount++;
        for (const heirName of property.interests) criticalChosenHeirs.add(heirName);
      }
    }
    const statusLabel = !count ? 'Sem destino' : count > 1 ? 'Em disputa' : 'Um interessado';
    const recipients = count ? model.heirs.filter(name => property.interests.includes(name)) : model.heirs;
    const portion = Math.floor((liquid ?? 0) / recipients.length);
    const remainder = (liquid ?? 0) % recipients.length;
    const parts = model.heirs.map((name, index) => {
      const place = recipients.indexOf(name);
      const amount = place === -1 ? 0 : portion + Number(place < remainder);
      if (property.interests.includes(name)) counts[index]++;
      totals[index] += amount;
      return amount;
    });
    const choiceParts = model.heirs.map((_, index) => {
      const amount = count ? parts[index] : 0;
      choiceTotals[index] += amount;
      return amount;
    });
    gross += grossValue ?? 0;
    net += liquid ?? 0;
    properties.set(property.key, {gross:grossValue, net:liquid, count, status, statusLabel, parts, choiceParts});
  }
  const quota = net / model.heirs.length;
  const grossQuota = gross / model.heirs.length;
  const balances = totals.map(total => total - quota);
  const balanceStates = balances.map(balance => classifyBalance(balance));
  const offAverageCount = balanceStates.filter(state => state === 'above').length;
  const choiceTotalSum = choiceTotals.reduce((a, b) => a + b, 0);
  const choiceBalances = choiceTotals.map(total => total - quota);
  const filledConditions = [...conditionMap.values()]
    .sort((a,b) => b.net - a.net || b.count - a.count)
    .map(item => ({...item, share: net > 0 ? item.net / net : 0}));
  const conditionBreakdown = [
    ...filledConditions,
    {...unconditionedEntry, share: net > 0 ? unconditionedEntry.net / net : 0}
  ];
  const requirements = {
    allConditionsFilled: counters.unconditioned === 0,
    missingConditionCount: counters.unconditioned,
    criticalChosen: criticalChosenCount > 0,
    criticalTotal,
    criticalChosenCount,
    criticalChosenHeirs: [...criticalChosenHeirs],
    allMet: counters.unconditioned === 0 && criticalChosenCount > 0
  };
  return {
    gross, net, quota, grossQuota, totals, choiceTotals, choiceTotalSum, choiceBalances,
    counts, counters, balances, balanceStates, offAverageCount, statusBreakdown, conditionBreakdown,
    requirements, properties
  };
}

const names = typeof PropertyPhotos === 'undefined' ? [] : PropertyPhotos;
function photoKey(value) {
  const stripped = String(value ?? '').replace(/\b\d{1,3}\s*%/g, ' ').replace(/\bparte\s+\d+\s*(?:\/\s*\d+)?/gi, ' ');
  return Workbook.addressKey ? Workbook.addressKey(stripped) : Workbook.normalize(stripped);
}
const catalog = new Map(names.map(name => [photoKey(name), name]));
if (catalog.size !== names.length) throw Error('O catálogo contém duas fotos com o mesmo endereço.');

function photoFor(address) {
  const name = catalog.get(photoKey(address));
  return name ? 'imagens/' + encodeURIComponent(name) : '';
}

function assign(model, key, value, field, index) {
  const property = model.rows.find(row => row.key === key);
  if (!property) return;
  if (field === 'interests') {
    property.interests = model.heirs.filter(name => value.includes(name));
    return;
  }
  if (field === 'values') {
    property.values[index] = value;
    property.lockedAverage = null;
    property.summedAverages = null;
  } else {
    property[field] = value;
  }
  const label = field === 'values' ? model.labels[index] : {condition:'Condição',depreciation:'Depreciação',occupancy:'Ocupação'}[field];
  property.divergent = property.divergent.filter(item => item !== label);
}

function buildProposalDiffs(model, property) {
  const proposals = property.proposals || [];
  const sources = proposals.map((item, idx) => ({
    index: idx,
    label: item.source || ('Planilha ' + (idx + 1)),
    address: item.address || property.address
  }));

  const fields = [];
  const numericAvg = item => {
    if (Number.isFinite(item.originalAverage)) return item.originalAverage;
    const nums = (item.values || []).filter(Number.isFinite);
    return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : null;
  };

  // Identical fields and Desejo-only differences are intentionally ignored here
  // (Desejo is already merged directly into the main table).

  // 1. The 3 appraisal slots (only when values differ or complement across sheets)
  for (let i = 0; i < 3; i++) {
    const slotValues = proposals.map(item => Number.isFinite(item.values?.[i]) ? item.values[i] : null);
    const finite = slotValues.filter(Number.isFinite);
    if (!finite.length) continue;
    const distinct = [...new Set(finite)];
    const isConflict = distinct.length > 1;
    const isComplementary = finite.length < proposals.length;
    if (!isConflict && !isComplementary) continue;
    const delta = isConflict ? Math.max(...finite) - Math.min(...finite) : 0;
    fields.push({
      id: 'value-' + i,
      field: 'values',
      slotIndex: i,
      label: model.labels[i] || ('Avaliação ' + (i + 1)),
      type: 'money',
      values: slotValues,
      currentValue: property.values[i],
      isDiff: true,
      isConflict,
      delta,
      summary: isConflict ? 'conflict' : 'Complementar'
    });
  }

  // 2. Average per spreadsheet (only when averages differ across sheets)
  const avgValues = proposals.map(numericAvg);
  const finiteAvgs = avgValues.filter(Number.isFinite);
  if (finiteAvgs.length) {
    const spread = Math.max(...finiteAvgs) - Math.min(...finiteAvgs);
    const hasMissing = finiteAvgs.length < proposals.length;
    const isDiff = spread > 0.005 || hasMissing;
    if (isDiff) {
      fields.push({
        id: 'average',
        label: 'Média da planilha',
        type: 'money',
        values: avgValues,
        isDiff: true,
        isConflict: false,
        delta: spread > 0.005 ? spread : 0,
        summary: Number.isFinite(property.lockedAverage) ? 'Mantida da base' : (spread > 0.005 ? 'average-diff' : 'Complementar')
      });
    }
  }

  // 3. Condition (only when differing or complementary)
  const condValues = proposals.map(item => String(item.condition || '').trim());
  const nonEmptyConds = [...new Set(condValues.filter(Boolean))];
  if (nonEmptyConds.length) {
    const isConflict = nonEmptyConds.length > 1;
    const isComplementary = condValues.some(v => !v);
    if (isConflict || isComplementary) {
      fields.push({
        id: 'condition',
        field: 'condition',
        label: 'Condição',
        type: 'text',
        values: condValues.map(v => v || '—'),
        rawValues: condValues,
        currentValue: property.condition,
        isDiff: true,
        isConflict,
        summary: isConflict ? nonEmptyConds.join(' ≠ ') : 'Complementar'
      });
    }
  }

  // 4. Depreciation (only when differing or complementary)
  const depValues = proposals.map(item => Number.isFinite(item.depreciation) ? item.depreciation : null);
  const finiteDeps = depValues.filter(Number.isFinite);
  if (finiteDeps.length) {
    const distinctDeps = [...new Set(finiteDeps)];
    const isConflict = distinctDeps.length > 1;
    const isComplementary = depValues.some(v => v == null);
    if (isConflict || isComplementary) {
      fields.push({
        id: 'depreciation',
        field: 'depreciation',
        label: 'Depreciação (%)',
        type: 'percent',
        values: depValues,
        currentValue: property.depreciation,
        isDiff: true,
        isConflict,
        delta: isConflict ? Math.max(...finiteDeps) - Math.min(...finiteDeps) : 0,
        summary: isConflict ? 'Valores diferentes' : 'Complementar'
      });
    }
  }

  // 5. Occupancy (only when differing or complementary)
  const occValues = proposals.map(item => String(item.occupancy || '').trim());
  const meaningfulOcc = [...new Set(occValues.filter(v => v && v !== 'A confirmar'))];
  if (meaningfulOcc.length) {
    const isConflict = meaningfulOcc.length > 1;
    const hasMissingOcc = occValues.some(v => !v || v === 'A confirmar');
    if (isConflict || hasMissingOcc) {
      fields.push({
        id: 'occupancy',
        field: 'occupancy',
        label: 'Ocupação',
        type: 'text',
        values: occValues.map(v => v || '—'),
        rawValues: occValues,
        currentValue: property.occupancy,
        isDiff: true,
        isConflict,
        summary: isConflict ? meaningfulOcc.join(' ≠ ') : 'Complementar'
      });
    }
  }

  // 6. Extra fields across proposals (only when differing or complementary)
  const extraKeys = [];
  const seenExtras = new Set();
  for (const item of proposals) {
    for (const k of Object.keys(item.extraFields || {})) {
      if (!seenExtras.has(k)) {
        seenExtras.add(k);
        extraKeys.push(k);
      }
    }
  }
  for (const k of extraKeys) {
    const vals = proposals.map(item => String(item.extraFields?.[k] ?? '').trim());
    const distinct = [...new Set(vals.map(v => Workbook.normalize(v)).filter(Boolean))];
    const isConflict = distinct.length > 1;
    const isComplementary = vals.some(v => !v);
    if (!isConflict && !isComplementary) continue;
    fields.push({
      id: 'extra-' + k,
      label: k,
      type: 'text',
      values: vals.map(v => v || '—'),
      isDiff: true,
      isConflict,
      summary: isConflict ? 'Dados diferentes' : 'Complementar'
    });
  }

  const conflictCount = fields.filter(f => f.isConflict).length;
  return {sources, fields, conflictCount};
}

return {makeModel, calculate, classifyBalance, conditionKey, photoFor, assign, buildProposalDiffs};
})();
