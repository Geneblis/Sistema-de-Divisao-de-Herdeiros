'use strict';

const Workbook = (() => {
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const nodes = (el, name) => Array.from(el.getElementsByTagNameNS('*', name));
  const child = (el, name) => Array.from(el?.children ?? []).find(node => node.localName === name);
  const xml = (bytes, name) => {
    if (!bytes) throw Error('Parte ausente do Excel: ' + name);
    const source = decoder.decode(bytes);
    if (/<!DOCTYPE/i.test(source)) throw Error('XML não permitido na planilha.');
    const doc = new DOMParser().parseFromString(source, 'application/xml');
    if (nodes(doc, 'parsererror').length) throw Error('XML inválido: ' + name);
    return doc;
  };
  const limit = 64 * 1024 * 1024;
  const crcTable = Uint32Array.from({length: 256}, (_, i) => {
    for (let bit = 0; bit < 8; bit++) i = (i >>> 1) ^ (i & 1 ? 0xedb88320 : 0);
    return i >>> 0;
  });
  function crc(bytes) {
    let value = 0xffffffff;
    for (const byte of bytes) value = (value >>> 8) ^ crcTable[(value ^ byte) & 255];
    return (value ^ 0xffffffff) >>> 0;
  }
  async function inflate(payload, length) {
    if (!globalThis.DecompressionStream) throw Error('Abra no Chrome, Edge, Firefox ou Safari atualizado para ler Excel.');
    const reader = new Blob([payload]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
    const bytes = new Uint8Array(length);
    let offset = 0;
    while (true) {
      const {done, value} = await reader.read();
      if (done) break;
      if (offset + value.length > length) {
        await reader.cancel();
        throw Error('Tamanho declarado inválido no Excel.');
      }
      bytes.set(value, offset);
      offset += value.length;
    }
    if (offset !== length) throw Error('Parte truncada no Excel.');
    return bytes;
  }
  async function unzip(file) {
    if (file.size > limit) throw Error('Limite de 64 MB por arquivo.');
    const data = new Uint8Array(await file.arrayBuffer());
    const view = new DataView(data.buffer);
    const u16 = offset => view.getUint16(offset, true);
    const u32 = offset => view.getUint32(offset, true);
    let end = data.length - 22;
    const start = Math.max(0, end - 65535);
    while (end >= start && (u32(end) !== 0x06054b50 || end + 22 + u16(end + 20) !== data.length)) end--;
    if (end < start || u16(end + 4) || u16(end + 6)) throw Error('Selecione um arquivo .xlsx íntegro.');
    const count = u16(end + 10);
    let offset = u32(end + 16);
    let total = 0;
    const entries = new Map();
    for (let index = 0; index < count; index++) {
      if (offset + 46 > end || u32(offset) !== 0x02014b50) throw Error('Índice inválido no Excel.');
      const flags = u16(offset + 8);
      const method = u16(offset + 10);
      const expected = u32(offset + 16);
      const size = u32(offset + 20);
      const length = u32(offset + 24);
      const nameLength = u16(offset + 28);
      const name = decoder.decode(data.subarray(offset + 46, offset + 46 + nameLength));
      const local = u32(offset + 42);
      offset += 46 + nameLength + u16(offset + 30) + u16(offset + 32);
      total += length;
      if (total > limit || entries.has(name) || flags & 1 || local + 30 > data.length || u32(local) !== 0x04034b50) {
        throw Error('O arquivo contém partes inválidas ou protegidas.');
      }
      const position = local + 30 + u16(local + 26) + u16(local + 28);
      if (position + size > data.length || ![0, 8].includes(method)) throw Error('Compactação inválida no Excel.');
      const payload = data.subarray(position, position + size);
      const bytes = method === 8 ? await inflate(payload, length) : payload;
      if (bytes.length !== length || crc(bytes) !== expected) throw Error('Uma parte do Excel está corrompida.');
      entries.set(name, bytes);
    }
    return entries;
  }
  function zip(entries) {
    const files = [];
    const index = [];
    let offset = 0;
    let centralSize = 0;
    for (const [name, bytes] of entries) {
      const label = encoder.encode(name);
      const head = new Uint8Array(30 + label.length);
      const local = new DataView(head.buffer);
      const record = new Uint8Array(46 + label.length);
      const central = new DataView(record.buffer);
      const checksum = crc(bytes);
      local.setUint32(0, 0x04034b50, true);
      local.setUint16(4, 20, true);
      local.setUint16(6, 0x800, true);
      local.setUint16(12, 33, true);
      local.setUint32(14, checksum, true);
      local.setUint32(18, bytes.length, true);
      local.setUint32(22, bytes.length, true);
      local.setUint16(26, label.length, true);
      head.set(label, 30);
      central.setUint32(0, 0x02014b50, true);
      central.setUint16(4, 20, true);
      central.setUint16(6, 20, true);
      central.setUint16(8, 0x800, true);
      central.setUint16(14, 33, true);
      central.setUint32(16, checksum, true);
      central.setUint32(20, bytes.length, true);
      central.setUint32(24, bytes.length, true);
      central.setUint16(28, label.length, true);
      central.setUint32(42, offset, true);
      record.set(label, 46);
      files.push(head, bytes);
      index.push(record);
      offset += head.length + bytes.length;
      centralSize += record.length;
    }
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, entries.size, true);
    end.setUint16(10, entries.size, true);
    end.setUint32(12, centralSize, true);
    end.setUint32(16, offset, true);
    return new Blob([...files, ...index, end.buffer], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  }
  function column(index) {
    let letters = '';
    for (let number = index + 1; number > 0; number = Math.floor((number - 1) / 26)) {
      letters = String.fromCharCode(65 + (number - 1) % 26) + letters;
    }
    return letters;
  }
  function cells(doc, strings) {
    const styles = new Map();
    const values = new Map(nodes(doc, 'c').map(cell => {
      const address = cell.getAttribute('r');
      if (cell.hasAttribute('s')) styles.set(address, Number(cell.getAttribute('s')));
      const value = child(cell, 'v')?.textContent ?? '';
      const type = cell.getAttribute('t');
      let result = value;
      if (type === 's') result = strings[Number(value)] ?? '';
      else if (type === 'inlineStr') result = nodes(child(cell, 'is') ?? cell, 't').map(t => t.textContent).join('');
      else if ((!type || type === 'n') && value !== '') result = Number(value);
      return [address, result];
    }));
    return {values, styles};
  }
  function percentageStyles(entries) {
    const path = 'xl/styles.xml';
    if (!entries.has(path)) return new Set();
    const root = xml(entries.get(path), path).documentElement;
    const formats = new Set([9, 10]);
    for (const format of child(root, 'numFmts')?.children ?? []) {
      const pattern = format.getAttribute('formatCode').replace(/"[^"]*"|\\./g, '');
      if (pattern.includes('%')) formats.add(Number(format.getAttribute('numFmtId')));
    }
    return new Set(Array.from(child(root, 'cellXfs')?.children ?? [], (style, index) => (
      formats.has(Number(style.getAttribute('numFmtId'))) ? index : -1
    )).filter(index => index !== -1));
  }
  const text = value => String(value ?? '').trim();
  const normalize = value => text(value).normalize('NFD').replace(/\p{Diacritic}/gu, '').replace(/\s+/g, ' ').toLowerCase();
  const propertyKey = (address, incumbent) => JSON.stringify([normalize(address), normalize(incumbent)]);
  const conditionsDefault = ['Excelente', 'Bom', 'Regular', 'Ruim', 'Crítico'];
  function listValues(doc, columnName) {
    const rule = nodes(doc, 'dataValidation').find(node => (node.getAttribute('sqref') ?? '').startsWith(columnName + '6'));
    const raw = child(rule, 'formula1')?.textContent ?? '';
    return /^".*"$/.test(raw) ? raw.slice(1, -1).split(',') : [];
  }
  function rate(value, isPercentNumber) {
    if (value === '' || value == null) return null;
    const cleaned = text(value).replace(/\s*%$/, '').replace(',', '.');
    const number = Number(cleaned);
    const percent = typeof value === 'number' && isPercentNumber ? number * 100 : number;
    if (!cleaned || !Number.isFinite(percent) || percent < 0 || percent > 100) throw Error('Depreciação fora do intervalo de 0 a 100%.');
    return Math.round(percent * 100) / 100;
  }
  function valueOrNull(value, row) {
    if (value === '' || value == null) return null;
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 1e10) throw Error('Avaliação inválida na linha ' + row + '.');
    return value;
  }
  async function read(file, keepTemplate = true) {
    const entries = await unzip(file);
    const workbookPath = 'xl/workbook.xml';
    const book = xml(entries.get(workbookPath), workbookPath);
    const relationships = xml(entries.get('xl/_rels/workbook.xml.rels'), 'relações');
    const targets = new Map(nodes(relationships, 'Relationship').map(item => [item.getAttribute('Id'), item.getAttribute('Target')]));
    const sheets = [];
    const stringPath = 'xl/sharedStrings.xml';
    const strings = entries.has(stringPath) ? nodes(xml(entries.get(stringPath), stringPath), 'si').map(si => nodes(si, 't').map(t => t.textContent).join('')) : [];
    const percentages = percentageStyles(entries);
    const sheetNodes = nodes(book, 'sheet');
    for (const sheet of sheetNodes) {
      const target = targets.get(sheet.getAttributeNS(rel, 'id'));
      if (!target) continue;
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
      const doc = xml(entries.get(path), path);
      const {values: table, styles} = cells(doc, strings);
      if (normalize(table.get('B5')) !== 'desejo' || normalize(table.get('D5')) !== 'endereco' || !normalize(table.get('H5')).startsWith('media')) continue;
      const heirs = Array.from({length: 5}, (_, i) => text(table.get(column(i + 4) + '2')));
      if (heirs.some(name => !name) || new Set(heirs.map(normalize)).size !== 5) throw Error('O cabeçalho precisa ter cinco herdeiros distintos em E2:I2.');
      const labels = [text(table.get('E5')), text(table.get('F5')), text(table.get('G5'))];
      const exported = normalize(table.get('O5')) === 'ocupacao declarada';
      const extra = Array.from(table.keys()).filter(key => /^\w+5$/.test(key));
      const depColumn = extra.find(key => normalize(table.get(key)).includes('depreciacao'))?.slice(0, -1);
      const conditionOptions = listValues(doc, 'I');
      const rows = new Map();
      const slash = path.lastIndexOf('/');
      const sheetRels = path.slice(0, slash + 1) + '_rels/' + path.slice(slash + 1) + '.rels';
      const links = new Map(entries.has(sheetRels) ? nodes(xml(entries.get(sheetRels), sheetRels), 'Relationship')
        .filter(item => item.getAttribute('TargetMode') === 'External' && /^https:\/\//i.test(item.getAttribute('Target') ?? ''))
        .map(item => [item.getAttribute('Id'), item.getAttribute('Target')]) : []);
      const hyperlinks = new Map(nodes(doc, 'hyperlink').map(item => [item.getAttribute('ref'), links.get(item.getAttributeNS(rel,'id'))]));
      for (const [addressCell, raw] of table) {
        if (!/^D\d+$/.test(addressCell)) continue;
        const row = Number(addressCell.slice(1));
        const address = text(raw);
        if (row < 6 || !address) continue;
        const incumbent = text(table.get('C' + row));
        const key = propertyKey(address, incumbent);
        if (rows.has(key)) throw Error('Imóvel repetido no mesmo arquivo na linha ' + row + '.');
        const wish = text(table.get('B' + row));
        const interests = exported
          ? heirs.filter((_, i) => Number(table.get(column(i + 9) + row)) === 1)
          : wish.split(/\s*;\s*/).filter(name => normalize(name) && normalize(name) !== 'vazio');
        if (interests.some(name => !heirs.some(heir => normalize(heir) === normalize(name)))) throw Error('Desejo não reconhecido na linha ' + row + '.');
        rows.set(key, {key, row, address, incumbent, image: hyperlinks.get('A' + row), interests,
          values: ['E', 'F', 'G'].map(letter => valueOrNull(table.get(letter + row), row)),
          condition: text(table.get('I' + row)),
          previousWarnings: exported ? text(table.get('Y' + row)).split(', ').filter(Boolean) : [],
          previousNotes: exported ? text(table.get('Z' + row)) : '',
          occupancy: exported ? text(table.get('O' + row)) : incumbent ? 'Ocupado' : 'A confirmar',
          depreciation: depColumn ? rate(table.get(depColumn + row), percentages.has(styles.get(depColumn + row))) : null});
      }
      if (!rows.size) throw Error('A planilha não contém imóveis.');
      sheets.push({doc: keepTemplate ? doc : undefined, path, heirs, labels, conditions: conditionOptions.length ? conditionOptions : conditionsDefault, rows,
        source: file.name + (sheetNodes.length > 1 ? ' · ' + sheet.getAttribute('name') : '')});
    }
    if (!sheets.length) throw Error('Nenhuma aba segue o modelo HERDEIROS.xlsx.');
    return keepTemplate ? {entries, book, sheets} : {sheets};
  }
  function add(parent, type, attrs = {}, content) {
    const item = parent.ownerDocument.createElementNS(main, type);
    for (const [key, value] of Object.entries(attrs)) item.setAttribute(key, value);
    if (content != null) item.textContent = String(content);
    parent.append(item);
    return item;
  }
  function save(template, model, summary) {
    const {book, entries, sheets: [sheet]} = template;
    const doc = sheet.doc.cloneNode(true);
    const root = doc.documentElement;
    const sheetData = child(root, 'sheetData');
    const rowMap = new Map(Array.from(sheetData.children, row => [Number(row.getAttribute('r')), row]));
    const cellMap = new Map(nodes(doc, 'c').map(cell => [cell.getAttribute('r'), cell]));
    function rowAt(number) {
      if (rowMap.has(number)) return rowMap.get(number);
      const later = Array.from(sheetData.children).find(row => Number(row.getAttribute('r')) > number);
      const row = add(sheetData, 'row', {r: number});
      if (later) sheetData.insertBefore(row, later);
      rowMap.set(number, row);
      return row;
    }
    function set(address, value, formula, style) {
      const number = Number(address.match(/\d+$/)[0]);
      let cell = cellMap.get(address);
      if (!cell) {
        const row = rowAt(number);
        cell = add(row, 'c', {r: address});
        const length = address.replace(/\d+$/, '').length;
        const later = Array.from(row.children).find(item => {
          const location = item.getAttribute('r') ?? '';
          const letters = location.replace(/\d+$/, '');
          return letters.length > length || (letters.length === length && location > address);
        });
        if (later && later !== cell) row.insertBefore(cell, later);
        cellMap.set(address, cell);
      }
      cell.replaceChildren();
      cell.removeAttribute('t');
      if (style != null) cell.setAttribute('s', style);
      if (formula) {
        if (typeof value === 'string') cell.setAttribute('t', 'str');
        add(cell, 'f', {}, formula);
        add(cell, 'v', {}, value ?? '');
      } else if (typeof value === 'number') add(cell, 'v', {}, value);
      else if (value != null && value !== '') {
        cell.setAttribute('t', 'inlineStr');
        add(add(cell, 'is'), 't', {}, value);
      }
    }
    const existing = (letter, row) => cellMap.get(letter + row)?.getAttribute('s');
    const moneyStyle = existing('H', model.rows[0].row);
    const headerStyle = existing('I', 5);
    const n = model.heirs.length;
    const first = Math.min(...model.rows.map(row => row.row));
    const last = Math.max(...model.rows.map(row => row.row));
    set('B3', summary.gross / 100, 'SUM(H' + first + ':H' + last + ')');
    set('C3', summary.grossQuota / 100, 'B3/' + n);
    set('D2', 'MONTE-MOR LÍQUIDO', null, headerStyle);
    set('D3', summary.net / 100, 'SUM(Q' + first + ':Q' + last + ')', moneyStyle);
    set('D4', 'Saldos usam a cota líquida de cada herdeiro.');
    for (let i = 0; i < n; i++) {
      const rollup = column(4 + i);
      const contribution = column(18 + i);
      set(rollup + '3', summary.totals[i] / 100, 'SUM(' + contribution + first + ':' + contribution + last + ')');
      set(rollup + '4', summary.balances[i] / 100, rollup + '3-($D$3/' + n + ')', moneyStyle);
      set(column(9 + i) + '5', model.heirs[i], null, headerStyle);
      set(contribution + '5', 'Parcela · ' + model.heirs[i], null, headerStyle);
    }
    ['Ocupação declarada', 'Depreciação (%)', 'Valor líquido', 'Nº de interessados'].forEach((label, i) => set(column(14 + i) + '5', label, null, headerStyle));
    set('X5', 'Situação', null, headerStyle);
    set('Y5', 'Dados divergentes', null, headerStyle);
    set('Z5', 'Propostas recebidas', null, headerStyle);
    for (const property of model.rows) {
      const row = property.row;
      const calc = summary.properties.get(property.key);
      property.values.forEach((value, i) => set(column(4 + i) + row, value));
      set('I' + row, property.condition);
      set('O' + row, property.occupancy);
      set('P' + row, property.depreciation, null, 0);
      for (let i = 0; i < n; i++) set(column(9 + i) + row, property.interests.includes(model.heirs[i]) ? 1 : 0, null, 0);
      const count = 'R' + row;
      const net = 'Q' + row;
      const average = 'H' + row;
      const wishes = model.heirs.map((_, i) => 'IF(' + column(i + 9) + row + '=1,' + column(i + 9) + '$5&"; ","")').join('&');
      const joined = property.interests.length ? model.heirs.filter(name => property.interests.includes(name)).join('; ') + '; ' : 'VAZIO';
      set('B' + row, joined, 'IF(' + count + '=0,"VAZIO",' + wishes + ')');
      set(average, calc.gross == null ? '' : calc.gross / 100, 'IF(COUNT(E' + row + ':G' + row + ')=0,"",AVERAGE(E' + row + ':G' + row + '))');
      set(net, calc.net == null ? '' : calc.net / 100, 'IF(ISNUMBER(' + average + '),ROUND(' + average + '*(1-P' + row + '/100),2),"")', moneyStyle);
      set(count, calc.count, 'COUNTIF(J' + row + ':N' + row + ',1)');
      for (let i = 0; i < n; i++) {
        const flag = column(i + 9) + row;
        const next = 'COUNTIF(J' + row + ':' + flag + ',1)';
        const cents = 'ROUND(' + net + '*100,0)';
        const portion = (divisor, order) => '(INT(' + cents + '/' + divisor + ')+IF(' + order + '<=MOD(' + cents + ',' + divisor + '),1,0))/100';
        const formula = 'IF(NOT(ISNUMBER(' + net + ')),0,IF(' + count + '=0,' + portion(n, i + 1) + ',IF(' + flag + '=1,' + portion(count, next) + ',0)))';
        set(column(18 + i) + row, calc.parts[i] / 100, formula, moneyStyle);
      }
      set('X' + row, calc.statusLabel, 'IF(' + count + '=0,"Sem destino",IF(' + count + '>1,"Em disputa","Um interessado"))');
      set('Y' + row, property.divergent.length ? property.divergent.join(', ') : '');
      const proposals = property.proposals.map(item => item.previousNotes || [item.source, item.interests.join(', ') || 'VAZIO', item.condition || 'sem condição',
        item.depreciation == null ? 'sem depreciação' : item.depreciation + '%', item.values.map(value => value ?? '—').join(' / ')].join(' · '));
      set('Z' + row, proposals.join('\n').slice(0, 32767));
    }
    const dimension = child(root, 'dimension');
    if (dimension) {
      const original = Number(dimension.getAttribute('ref').match(/(\d+)$/)?.[1] ?? last);
      dimension.setAttribute('ref', 'A1:Z' + Math.max(last, original));
    }
    const widths = child(root, 'cols');
    if (widths) {
      for (const range of Array.from(widths.children)) {
        if (Number(range.getAttribute('min')) >= 10) range.remove();
      }
      add(widths, 'col', {min: 10, max: 14, width: 23, customWidth: 1});
      add(widths, 'col', {min: 15, max: 25, width: 19, customWidth: 1});
      add(widths, 'col', {min: 26, max: 26, width: 60, customWidth: 1});
    }
    let validation = child(root, 'dataValidations');
    if (!validation) {
      validation = add(root, 'dataValidations');
      const later = Array.from(root.children).find(item => ['hyperlinks','printOptions','pageMargins','pageSetup','drawing','tableParts','extLst'].includes(item.localName));
      if (later) root.insertBefore(validation, later);
    }
    for (const rule of nodes(validation, 'dataValidation')) {
      const ranges = (rule.getAttribute('sqref') ?? '').split(/\s+/).filter(cell => !/^\$?B\$?\d+/i.test(cell));
      if (ranges.length) rule.setAttribute('sqref', ranges.join(' '));
      else rule.remove();
    }
    const flagRule = add(validation, 'dataValidation', {type:'whole', operator:'between', sqref:'J' + first + ':N' + last, showErrorMessage:1, error:'Use 0 ou 1.'});
    add(flagRule, 'formula1', {}, 0);
    add(flagRule, 'formula2', {}, 1);
    const occupiedRule = add(validation, 'dataValidation', {type:'list', sqref:'O' + first + ':O' + last, showErrorMessage:1});
    add(occupiedRule, 'formula1', {}, '"Ocupado,Desocupado,A confirmar"');
    const rateRule = add(validation, 'dataValidation', {type:'decimal', operator:'between', allowBlank:1, sqref:'P' + first + ':P' + last, showErrorMessage:1});
    add(rateRule, 'formula1', {}, 0);
    add(rateRule, 'formula2', {}, 100);
    validation.setAttribute('count', validation.children.length);
    const bookCopy = book.cloneNode(true);
    const calc = child(bookCopy.documentElement, 'calcPr');
    if (calc) { calc.setAttribute('fullCalcOnLoad', '1'); calc.setAttribute('calcMode', 'auto'); }
    const serializer = new XMLSerializer();
    const output = new Map(entries);
    output.set(sheet.path, encoder.encode(serializer.serializeToString(doc)));
    output.set('xl/workbook.xml', encoder.encode(serializer.serializeToString(bookCopy)));
    return zip(output);
  }
  return {read, save, normalize};
})();
