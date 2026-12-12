'use strict';

const InheritanceModel = (() => {
function makeModel(workbooks) {
  const sheets = workbooks.flatMap(book => book.sheets);
  const base = sheets[0];
  const team = new Map(base.heirs.map(name => [Workbook.normalize(name),name]));
  for (const sheet of sheets.slice(1)) {
    if (sheet.heirs.some(name => !team.has(Workbook.normalize(name)))) throw Error(sheet.source + ' tem uma lista diferente de herdeiros.');
    if (sheet.labels.some((label, i) => Workbook.normalize(label) !== Workbook.normalize(base.labels[i]))) {
      throw Error(sheet.source + ' usa uma ordem diferente de avaliadores.');
    }
    if (sheet.rows.size !== base.rows.size || [...sheet.rows.keys()].some(key => !base.rows.has(key))) {
      throw Error(sheet.source + ' tem imóveis diferentes do primeiro arquivo. Confira os endereços e os herdeiros originais.');
    }
  }
  const rows = [...base.rows.values()].sort((a,b) => a.row-b.row).map(property => {
    const proposals = sheets.map(sheet => ({...sheet.rows.get(property.key), source:sheet.source}));
    const interests = [...new Set(proposals.flatMap(item => item.interests).map(name => team.get(Workbook.normalize(name))))];
    const divergent = [...new Set(proposals.flatMap(item => item.previousWarnings))];
    const choose = (values, label, fallback) => {
      const distinct = [...new Set(values.filter(value => value != null && value !== ''))];
      if (distinct.length > 1 && !divergent.includes(label)) divergent.push(label);
      return distinct.length > 1 ? fallback : distinct[0] ?? fallback;
    };
    const values = property.values.map((value, i) => choose(proposals.map(item => item.values[i]), base.labels[i], value));
    const condition = choose(proposals.map(item => item.condition), 'Condição', property.condition);
    const depreciation = choose(proposals.map(item => item.depreciation), 'Depreciação', null);
    const occupancy = choose(proposals.map(item => item.occupancy), 'Ocupação', 'A confirmar');
    return {...property, interests, values, condition, depreciation, occupancy, proposals, divergent};
  });
  return {heirs:base.heirs, labels:base.labels, conditions:base.conditions, rows};
}

function classifyBalance(balance, tolerance = 50) {
  if (balance < -tolerance) return 'below';
  if (balance > tolerance) return 'above';
  return 'balanced';
}

function conditionKey(value) {
  const normalized = Workbook.normalize(value || '');
  return normalized || 'sem-condicao';
}

function calculate(model) {
  let gross = 0;
  let net = 0;
  const totals = model.heirs.map(() => 0);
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
  for (const property of model.rows) {
    const values = property.values.filter(Number.isFinite);
    const grossValue = values.length ? values.reduce((a,b) => a + b,0) * 100 / values.length : null;
    const liquid = grossValue == null ? null : Math.round(grossValue * (10000 - Math.round((property.depreciation ?? 0) * 100)) / 10000 + 1e-7);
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
    gross += grossValue ?? 0;
    net += liquid ?? 0;
    properties.set(property.key, {gross:grossValue, net:liquid, count, status, statusLabel, parts});
  }
  const quota = net / model.heirs.length;
  const grossQuota = gross / model.heirs.length;
  const balances = totals.map(total => total - quota);
  const balanceStates = balances.map(balance => classifyBalance(balance));
  const offAverageCount = balanceStates.filter(state => state !== 'balanced').length;
  const filledConditions = [...conditionMap.values()]
    .sort((a,b) => b.net - a.net || b.count - a.count)
    .map(item => ({...item, share: net > 0 ? item.net / net : 0}));
  const conditionBreakdown = [
    ...filledConditions,
    {...unconditionedEntry, share: net > 0 ? unconditionedEntry.net / net : 0}
  ];
  return {
    gross, net, quota, grossQuota, totals, counts, counters, balances,
    balanceStates, offAverageCount, statusBreakdown, conditionBreakdown, properties
  };
}

const names = typeof PropertyPhotos === 'undefined' ? [] : PropertyPhotos;
function photoKey(value) {
  return Workbook.normalize(value)
    .replace(/\.(?:jpeg|jpg)$/i, '')
    .replaceAll('_', ' ')
    .replace(/\bdeputado afranio ribeiro\b/g, 'afranio')
    .replace(/\bjoaquim conrado (?:de )?lorena e sa\b/g, 'joaquim conrado')
    .replace(/\bjoaquim timoteo (?:de )?lima\b/g, 'joaquim timoteo')
    .replace(/\balto bom jesus\b/g, '')
    .replace(/\bsebastiao a inacio\b/g, 'sebastiao inacio')
    .replace(/\bs[\s_\/]*n[º°o]?\b[º°]?/g, ' semnumero ')
    .replace(/\b(rua|r|travessa|de|da|do|das|dos|cel|n)\b/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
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
  if (field === 'values') property.values[index] = value;
  else property[field] = value;
  const label = field === 'values' ? model.labels[index] : {condition:'Condição',depreciation:'Depreciação',occupancy:'Ocupação'}[field];
  property.divergent = property.divergent.filter(item => item !== label);
}

return {makeModel, calculate, classifyBalance, conditionKey, photoFor, assign};
})();
