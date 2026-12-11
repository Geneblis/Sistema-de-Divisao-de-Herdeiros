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

function calculate(model) {
  let gross = 0;
  let net = 0;
  const totals = model.heirs.map(() => 0);
  const counts = model.heirs.map(() => 0);
  const properties = new Map();
  const counters = {all:model.rows.length, disputed:0, unassigned:0, divergent:0};
  const statusBreakdown = {
    single: {count:0, net:0},
    disputed: {count:0, net:0},
    unassigned: {count:0, net:0}
  };
  const conditionMap = new Map();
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
    const condLabel = property.condition || 'Sem condição';
    const condKey = Workbook.normalize(property.condition || 'sem-condicao') || 'sem-condicao';
    const condEntry = conditionMap.get(condKey) ?? {label:condLabel, key:condKey, count:0, net:0};
    condEntry.count++;
    condEntry.net += liquid ?? 0;
    conditionMap.set(condKey, condEntry);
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
  const conditionBreakdown = [...conditionMap.values()]
    .sort((a,b) => b.net - a.net || b.count - a.count)
    .map(item => ({...item, share: net > 0 ? item.net / net : 0}));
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

const FALLBACK_PHOTOS = [
  'src/assets/images/imovel_rosa_silva_1796995179885.jpg',
  'src/assets/images/imovel_laranjeiras_1796995180744.jpg',
  'src/assets/images/imovel_carapuceiro_1796995179597.jpg',
  'src/assets/images/imovel_itamaraca_1796995180284.jpg',
  'src/assets/images/imovel_espinheiro_1796995185199.jpg',
  'src/assets/images/imovel_marques_parana_1796995183530.jpg'
];

const SAMPLE_PHOTOS = new Map([
  [photoKey('Av. Conselheiro Rosa e Silva, 412'), FALLBACK_PHOTOS[0]],
  [photoKey('Rua das Laranjeiras, 188'), FALLBACK_PHOTOS[1]],
  [photoKey('Rua Padre Carapuceiro, 320'), FALLBACK_PHOTOS[2]],
  [photoKey('Rua Barão de Itamaracá, 95'), FALLBACK_PHOTOS[3]],
  [photoKey('Rua do Espinheiro, 640'), FALLBACK_PHOTOS[4]],
  [photoKey('Travessa Marquês do Paraná, 54'), FALLBACK_PHOTOS[5]]
]);

function fallbackPhoto(index = 0) {
  const safeIndex = Math.abs(Math.trunc(Number(index) || 0)) % FALLBACK_PHOTOS.length;
  return FALLBACK_PHOTOS[safeIndex];
}

function photoFor(address, rowIndex = 0) {
  const key = photoKey(address);
  if (SAMPLE_PHOTOS.has(key)) return SAMPLE_PHOTOS.get(key);
  const name = catalog.get(key);
  return name ? 'imagens/' + encodeURIComponent(name) : fallbackPhoto(rowIndex);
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

return {makeModel, calculate, classifyBalance, photoFor, fallbackPhoto, assign};
})();
