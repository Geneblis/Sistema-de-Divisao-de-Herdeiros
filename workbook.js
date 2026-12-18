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
      else if (type === 'b') result = value === '1' ? 'Sim' : 'Não';
      else if (type === 'e') result = '';
      else if (type === 'str') result = value;
      else if ((!type || type === 'n') && value !== '') {
        const numeric = Number(value);
        result = Number.isFinite(numeric) ? numeric : value;
      }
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
      const pattern = (format.getAttribute('formatCode') ?? '').replace(/"[^"]*"|\\./g, '');
      if (pattern.includes('%')) formats.add(Number(format.getAttribute('numFmtId')));
    }
    return new Set(Array.from(child(root, 'cellXfs')?.children ?? [], (style, index) => (
      formats.has(Number(style.getAttribute('numFmtId'))) ? index : -1
    )).filter(index => index !== -1));
  }
  const text = value => String(value ?? '').trim();
  const normalize = value => text(value).normalize('NFD').replace(/\p{Diacritic}/gu, '').replace(/\s+/g, ' ').toLowerCase();
  function addressKey(value) {
    return normalize(value)
      .replace(/\.(?:jpeg|jpg|png|webp)$/i, '')
      .replaceAll('_', ' ')
      .replace(/[º°]/g, ' ')
      .replace(/\b(?:s[\s\/.-]*n|sem\s+n(?:um(?:ero)?)?)\b/g, ' semnumero ')
      .replace(/((?:\d+|semnumero))\s*[-–—]\s*(?:bairro\s+)?[a-z\s\/,]+$/i, '$1')
      .replace(/\balto\s+bom\s+jesus\b/g, ' ')
      .replace(/[^\p{L}\p{N}]+/gu, ' ')
      .replace(/\b(?:n|no|num|numero)\s+(?=\d)/g, ' ')
      .replace(/\b(?:rua|r|avenida|av|travessa|trav|tv|estrada|est|rodovia|rod|alameda|al|praca|pca|largo)\b/g, ' ')
      .replace(/\b(?:coronel|cel|deputado|dep|doutor|doutora|dr|dra|professor|professora|prof|profa|monsenhor|mons|general|gen|capitao|cap|major|maj|senador|sen|governador|gov|prefeito|pref)\b/g, ' ')
      .replace(/\b(?:de|da|do|das|dos)\b/g, ' ')
      .replace(/\s+/g, ' ')
      .replace(/\bafranio\s+ribeiro(?:\s+godoy)?\b/g, 'afranio godoy')
      .replace(/\bjoaquim\s+conrado(?:\s+lorena)?(?:\s+e\s+sa)?\b/g, 'joaquim conrado')
      .replace(/\bjoaquim\s+timoteo\s+lima\b/g, 'joaquim timoteo')
      .replace(/\bagostinho\s+nunes\s+magalhaes\b/g, 'agostinho nunes')
      .replace(/\bsebastiao\s+a\s+inacio\b/g, 'sebastiao inacio')
      .replace(/\benoch\b/g, 'enock')
      .replace(/\s+/g, ' ')
      .trim();
  }
  const propertyKey = address => addressKey(address);
  const conditionsDefault = ['Excelente', 'Bom', 'Regular', 'Ruim', 'Crítico'];
  const EMPTY_WISH_TOKENS = new Set(['', 'vazio', 'nenhum', 'nenhuma', 'sem interesse', 'sem interessados', 'sem destino', '-', '—', '–', 'n/a', 'na', 'nd', 'n/d']);
  const EMPTY_NUM_TOKENS = new Set(['', '-', '—', '–', 'n/a', 'na', 'nd', 'n/d', 'sem avaliacao', 'a confirmar', 'pendente']);
  const INVALID_ADDRESS_TOKENS = new Set([
    '', 'imagem', 'imagens', 'foto', 'fotos', 'ver foto', 'ver imagem', 'link', 'clique aqui', 'abrir foto',
    'endereco', 'enderecos', 'imovel', 'imoveis', 'logradouro', 'propriedade', 'descricao', 'bem', 'bens',
    'total', 'subtotal', 'totais', 'monte-mor', 'monte mor', 'resumo', 'media', 'medias',
    'vazio', 'nenhum', 'nenhuma', '-', '—', '–', 'n/a', 'na', 'nd', 'n/d'
  ]);
  const IMAGE_PLACEHOLDER_TOKENS = new Set(['imagem', 'imagens', 'foto', 'fotos', 'ver foto', 'ver imagem', 'link', 'clique aqui', 'abrir foto', 'abrir']);

  function isValidAddressValue(raw) {
    const clean = text(raw);
    if (!clean) return false;
    const norm = normalize(clean);
    if (INVALID_ADDRESS_TOKENS.has(norm)) return false;
    if (/^(?:total|subtotal|monte[\s-]*mor|resumo|media\b|soma\b|observac|saldo\b|cota\b)/i.test(norm)) return false;
    if (!/[a-z]/i.test(norm)) return false;
    if (/^https?:\/\//i.test(clean)) return false;
    return true;
  }

  function colToIndex(letters) {
    let index = 0;
    for (const ch of letters.toUpperCase()) index = index * 26 + (ch.charCodeAt(0) - 64);
    return index - 1;
  }

  function parseCellRef(ref) {
    const match = /^([A-Z]+)(\d+)$/i.exec(ref);
    if (!match) return null;
    return {col: match[1].toUpperCase(), colIndex: colToIndex(match[1]), row: Number(match[2])};
  }

  function listValues(doc, columnName, startRow = 6) {
    const prefix = columnName + startRow;
    const rule = nodes(doc, 'dataValidation').find(node => {
      const sqref = node.getAttribute('sqref') ?? '';
      return sqref.split(/\s+/).some(range => range.startsWith(prefix) || range.startsWith(columnName + ':'));
    });
    const raw = child(rule, 'formula1')?.textContent ?? '';
    return /^".*"$/.test(raw) ? raw.slice(1, -1).split(',').map(item => item.trim()).filter(Boolean) : [];
  }

  function parseNumeric(value) {
    if (value === '' || value == null) return null;
    if (typeof value === 'number') return Number.isFinite(value) ? value : null;
    const raw = text(value);
    if (EMPTY_NUM_TOKENS.has(normalize(raw))) return null;
    let cleaned = raw.replace(/^r\$\s*/i, '').replace(/\s+/g, '').replace(/%$/, '');
    if (!cleaned) return null;
    const hasComma = cleaned.includes(',');
    const hasDot = cleaned.includes('.');
    if (hasComma && hasDot) {
      cleaned = cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')
        ? cleaned.replace(/\./g, '').replace(',', '.')
        : cleaned.replace(/,/g, '');
    } else if (hasComma) {
      cleaned = /^\d{1,3}(?:,\d{3})+$/.test(cleaned)
        ? cleaned.replace(/,/g, '')
        : cleaned.replace(',', '.');
    } else if (/^\d{1,3}(?:\.\d{3})+$/.test(cleaned)) {
      cleaned = cleaned.replace(/\./g, '');
    }
    const number = Number(cleaned);
    return Number.isFinite(number) ? number : NaN;
  }

  function rate(value, isPercentNumber) {
    if (value === '' || value == null) return null;
    const number = parseNumeric(value);
    if (number == null) return null;
    const percent = typeof value === 'number' && isPercentNumber ? number * 100 : number;
    if (!Number.isFinite(percent) || percent < 0 || percent > 100) throw Error('Depreciação fora do intervalo de 0 a 100%.');
    return Math.round(percent * 100) / 100;
  }

  function valueOrNull(value, row) {
    if (value === '' || value == null) return null;
    const parsed = parseNumeric(value);
    if (parsed == null) return null;
    if (!Number.isFinite(parsed) || parsed < 0 || parsed > 1e10) throw Error('Avaliação inválida na linha ' + row + '.');
    return parsed;
  }

  function formatExtraValue(raw, isPercentStyle) {
    if (raw === '' || raw == null) return '';
    if (typeof raw === 'number') {
      if (isPercentStyle) return (Math.round(raw * 10000) / 100).toLocaleString('pt-BR') + '%';
      return Number.isInteger(raw) ? String(raw) : raw.toLocaleString('pt-BR', {maximumFractionDigits: 2});
    }
    return text(raw);
  }

  function parseWishTokens(raw) {
    return text(raw)
      .split(/\s*[;,/|\n]+\s*/)
      .map(part => part.trim())
      .filter(part => !EMPTY_WISH_TOKENS.has(normalize(part)));
  }

  function resolveWishNames(tokens, heirs) {
    const resolved = [];
    const seen = new Set();
    for (const token of tokens) {
      const norm = normalize(token);
      if (EMPTY_WISH_TOKENS.has(norm)) continue;
      let match = heirs.find(heir => normalize(heir) === norm);
      if (!match) {
        const prefixMatches = heirs.filter(heir => {
          const hn = normalize(heir);
          return hn.startsWith(norm + ' ') || norm.startsWith(hn + ' ');
        });
        if (prefixMatches.length === 1) match = prefixMatches[0];
      }
      const finalName = match || token;
      const finalNorm = normalize(finalName);
      if (!match && !heirs.some(heir => normalize(heir) === finalNorm)) heirs.push(finalName);
      if (!seen.has(finalNorm)) {
        seen.add(finalNorm);
        resolved.push(finalName);
      }
    }
    return resolved;
  }

  function groupRows(table) {
    const byRow = new Map();
    for (const [ref, value] of table) {
      const parsed = parseCellRef(ref);
      if (!parsed) continue;
      if (!byRow.has(parsed.row)) byRow.set(parsed.row, new Map());
      byRow.get(parsed.row).set(parsed.col, value);
    }
    return byRow;
  }

  function isAppraisalHeader(norm) {
    if (!norm) return false;
    if (norm.startsWith('media') || norm.includes('valor medio') || norm.includes('liquido') || norm.includes('parcela')
      || norm.includes('depreciacao') || norm.includes('iptu') || norm.includes('aluguel')
      || norm.includes('condominio') || norm.includes('area') || norm.includes('metragem')
      || norm.includes('cota') || norm.includes('monte')) return false;
    return /(avaliac|imobiliari|laudo|valor|preco|estimativa|mercado|orcamento|corretor|perito|parecer)/.test(norm);
  }

  function isExcludedFromNumericAppraisal(norm) {
    if (!norm) return false;
    return /(media|liquido|parcela|depreciacao|iptu|aluguel|condominio|area|metragem|m2|m²|matricula|registro|inscricao|cep|telefone|fone|cpf|cnpj|ano|qtd|quantidade|interessado|numero|nº|codigo|cod\b|id\b|item|cota|monte|saldo)/.test(norm);
  }

  function profileColumn(byRow, dataRows, col, hyperlinks) {
    let nonEmpty = 0;
    let validAddresses = 0;
    let addressLike = 0;
    let imagePlaceholders = 0;
    let numericCount = 0;
    let largeNumericCount = 0;
    const distinctValid = new Set();

    for (const r of dataRows) {
      const val = byRow.get(r)?.get(col);
      if (val == null || text(val) === '') continue;
      nonEmpty++;
      const clean = text(val);
      const norm = normalize(clean);
      const hasLink = Boolean(hyperlinks?.get(col + r));
      if (IMAGE_PLACEHOLDER_TOKENS.has(norm) || /^https?:\/\//i.test(clean) || (hasLink && clean.length <= 14 && !/\d/.test(clean))) {
        imagePlaceholders++;
      }
      const num = parseNumeric(val);
      if (num != null && Number.isFinite(num)) {
        numericCount++;
        if (num >= 1000) largeNumericCount++;
      }
      if (isValidAddressValue(val)) {
        validAddresses++;
        distinctValid.add(norm);
        if (/\b(?:rua|r\.|av|avenida|travessa|trav|tv|estrada|rodovia|lote|sitio|fazenda|terreno|casa|apto|apartamento|loja|ponto|sala|galpao|chacara|quadra|praca|s\/n)\b/i.test(norm)
          || (/[a-z]{3,}/i.test(norm) && /\d/.test(norm))) {
          addressLike++;
        }
      }
    }
    return {
      nonEmpty,
      validAddresses,
      distinctValid: distinctValid.size,
      addressLike,
      imagePlaceholders,
      numericCount,
      largeNumericCount
    };
  }

  function detectHeaderRow(byRow, hyperlinks) {
    const allRowNumbers = [...byRow.keys()].sort((a, b) => a - b);
    const candidateRows = allRowNumbers.filter(r => r >= 1 && r <= 20);
    const strongAddrRe = /^(?:endereco|enderecos|logradouro)\b|\bendereco\b/;
    const secondaryAddrRe = /^(?:imovel|imoveis|propriedade|localizacao|local|bem|bens|descricao)\b/;
    const imageHeaderRe = /^(?:imagem|imagens|foto|fotos|link)\b/;
    const wishHeaderRe = /^(?:desejo|interessad|preferencia|escolha)/;
    const heirHeaderRe = /^(?:herdeiro|posse|possuidor|titular|proprietario)/;
    const condHeaderRe = /^(?:condicao|estado|conservacao|status)/;
    const mediaHeaderRe = /\bmedia\b|\bvalor\s+medio\b/;

    let best = null;
    for (const rowNum of candidateRows) {
      const cols = byRow.get(rowNum);
      const headerCols = [...cols.entries()]
        .map(([col, val]) => ({col, colIndex: colToIndex(col), label: text(val), norm: normalize(val)}))
        .filter(h => h.label)
        .sort((a, b) => a.colIndex - b.colIndex);
      if (headerCols.length < 2) continue;

      const dataRows = allRowNumbers.filter(r => r > rowNum).slice(0, 40);
      if (!dataRows.length) continue;

      let rowScore = 0;
      const profiles = new Map();
      const getProfile = col => {
        if (!profiles.has(col)) profiles.set(col, profileColumn(byRow, dataRows, col, hyperlinks));
        return profiles.get(col);
      };

      let strongAddrCandidates = [];
      let secondaryAddrCandidates = [];
      for (const h of headerCols) {
        if (strongAddrRe.test(h.norm)) {
          rowScore += 12;
          strongAddrCandidates.push(h);
        } else if (secondaryAddrRe.test(h.norm)) {
          rowScore += 3;
          secondaryAddrCandidates.push(h);
        } else if (wishHeaderRe.test(h.norm)) {
          rowScore += 5;
        } else if (heirHeaderRe.test(h.norm)) {
          rowScore += 3;
        } else if (mediaHeaderRe.test(h.norm) && !h.norm.includes('cota')) {
          rowScore += 5;
        } else if (condHeaderRe.test(h.norm)) {
          rowScore += 4;
        } else if (imageHeaderRe.test(h.norm)) {
          rowScore += 2;
        } else if (isAppraisalHeader(h.norm)) {
          rowScore += 4;
        }
      }

      if (rowScore < 6) continue;

      const isUsableAddressCol = col => {
        const p = getProfile(col);
        if (p.validAddresses === 0) return false;
        if (p.nonEmpty > 0 && p.imagePlaceholders / p.nonEmpty >= 0.5) return false;
        if (p.nonEmpty > 0 && p.numericCount / p.nonEmpty >= 0.8) return false;
        return true;
      };

      const pickBestCol = list => {
        let chosen = null;
        for (const h of list) {
          if (!isUsableAddressCol(h.col)) continue;
          const p = getProfile(h.col);
          const colScore = p.addressLike * 4 + p.distinctValid * 2 + p.validAddresses;
          if (!chosen || colScore > chosen.colScore) chosen = {col: h.col, colScore, profile: p};
        }
        return chosen;
      };

      let picked = pickBestCol(strongAddrCandidates) || pickBestCol(secondaryAddrCandidates);
      if (!picked && rowScore >= 9) {
        const fallbackCandidates = headerCols.filter(h =>
          !imageHeaderRe.test(h.norm) && !wishHeaderRe.test(h.norm) && !heirHeaderRe.test(h.norm)
          && !condHeaderRe.test(h.norm) && !(mediaHeaderRe.test(h.norm) && !h.norm.includes('cota')) && !isAppraisalHeader(h.norm)
        );
        const candidate = pickBestCol(fallbackCandidates);
        if (candidate && candidate.profile.addressLike > 0) picked = candidate;
      }

      if (!picked) continue;
      const totalScore = rowScore * 10 + Math.min(picked.colScore, 200);
      if (!best || totalScore > best.totalScore) {
        best = {headerRow: rowNum, addressCol: picked.col, headers: cols, totalScore};
      }
    }
    return best;
  }

  function buildStandardSheet(doc, path, table, styles, percentages, hyperlinks, fileName, sheetName, multiSheet, keepTemplate) {
    const headerCols = [];
    for (const [ref, val] of table) {
      const parsed = parseCellRef(ref);
      if (parsed && parsed.row === 5 && text(val)) headerCols.push({col: parsed.col, colIndex: parsed.colIndex, label: text(val)});
    }
    headerCols.sort((a, b) => a.colIndex - b.colIndex);

    const row2Heirs = [];
    for (let i = 0; i < 12; i++) {
      const colName = column(i + 4);
      const val = text(table.get(colName + '2'));
      if (i < 5) {
        if (val) row2Heirs.push(val);
      } else if (val && !normalize(val).startsWith('monte') && !normalize(val).startsWith('total')) {
        row2Heirs.push(val);
      }
    }
    const heirs = [];
    const seenHeirs = new Set();
    for (const name of row2Heirs) {
      const norm = normalize(name);
      if (!norm || seenHeirs.has(norm)) continue;
      seenHeirs.add(norm);
      heirs.push(name);
    }

    const labels = [
      text(table.get('E5')) || 'Avaliação 1',
      text(table.get('F5')) || 'Avaliação 2',
      text(table.get('G5')) || 'Avaliação 3'
    ];
    const heirCount = heirs.length || 5;
    const occHeader = headerCols.find(h => normalize(h.label).startsWith('ocupacao'));
    const exported = Boolean(occHeader) && headerCols.some(h => normalize(h.label) === 'nº de interessados' || normalize(h.label) === 'n de interessados' || normalize(h.label) === 'situacao');
    const depCol = headerCols.find(h => normalize(h.label).includes('depreciacao'))?.col;
    const occCol = occHeader?.col;
    const warnCol = headerCols.find(h => normalize(h.label).includes('divergent'))?.col || (exported ? 'Y' : null);
    const notesCol = headerCols.find(h => normalize(h.label).includes('propostas recebidas'))?.col || (exported ? 'Z' : null);
    const heirFlagCols = exported
      ? heirs.map(name => headerCols.find(h => h.colIndex >= 9 && normalize(h.label) === normalize(name))?.col).filter(Boolean)
      : [];
    const conditionOptions = listValues(doc, 'I', 6);

    const skipCols = new Set(['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']);
    if (depCol) skipCols.add(depCol);
    if (occCol) skipCols.add(occCol);
    if (warnCol) skipCols.add(warnCol);
    if (notesCol) skipCols.add(notesCol);
    for (const col of heirFlagCols) skipCols.add(col);
    for (const h of headerCols) {
      const norm = normalize(h.label);
      if (norm.startsWith('parcela') || norm === 'valor liquido' || norm.includes('interessados') || norm === 'situacao') {
        skipCols.add(h.col);
      }
    }
    const extraCols = headerCols.filter(h => !skipCols.has(h.col));

    const byRow = groupRows(table);
    const rowNumbers = [...byRow.keys()].filter(r => r >= 6).sort((a, b) => a - b);
    const rows = new Map();
    const occByBase = new Map();
    const recordsByBase = new Map();
    const extraHeaders = new Set();

    for (const row of rowNumbers) {
      const address = text(table.get('D' + row));
      if (!isValidAddressValue(address)) continue;
      const baseKey = propertyKey(address);
      const occ = (occByBase.get(baseKey) || 0) + 1;
      occByBase.set(baseKey, occ);
      const key = occ === 1 ? baseKey : baseKey + '::' + occ;
      const wish = text(table.get('B' + row));
      const rawInterests = exported && heirFlagCols.length === heirs.length && heirs.length > 0
        ? heirs.filter((_, i) => Number(table.get(heirFlagCols[i] + row)) === 1)
        : resolveWishNames(parseWishTokens(wish), heirs);
      const values = ['E', 'F', 'G'].map(letter => valueOrNull(table.get(letter + row), row));
      const originalAverage = valueOrNull(table.get('H' + row), row);
      const condition = text(table.get('I' + row));
      const depreciation = depCol ? rate(table.get(depCol + row), percentages.has(styles.get(depCol + row))) : null;
      const occupancy = occCol ? (text(table.get(occCol + row)) || 'A confirmar') : 'A confirmar';
      const previousWarnings = warnCol ? text(table.get(warnCol + row)).split(', ').filter(Boolean) : [];
      const previousNotes = notesCol ? text(table.get(notesCol + row)) : '';

      const extraFields = {};
      const rowCells = byRow.get(row);
      for (const h of extraCols) {
        const val = formatExtraValue(rowCells?.get(h.col), percentages.has(styles.get(h.col + row)));
        if (val !== '') {
          extraFields[h.label] = val;
          extraHeaders.add(h.label);
        }
      }
      // Also capture any populated columns beyond declared headers so zero data is missed
      if (rowCells) {
        const knownCols = new Set([...skipCols, ...extraCols.map(h => h.col)]);
        const extraRowCols = [...rowCells.keys()].filter(col => !knownCols.has(col)).sort((a, b) => colToIndex(a) - colToIndex(b));
        for (const col of extraRowCols) {
          const val = formatExtraValue(rowCells.get(col), percentages.has(styles.get(col + row)));
          if (val !== '') {
            const label = 'Coluna ' + col;
            extraFields[label] = val;
            extraHeaders.add(label);
          }
        }
      }

      const record = {
        key, baseKey, fractionIndex: occ, fractionCount: 1,
        row, address, incumbent: '', image: hyperlinks.get('A' + row) || hyperlinks.get('D' + row),
        interests: rawInterests, values, originalAverage, condition, previousWarnings, previousNotes,
        occupancy, depreciation, extraFields
      };
      rows.set(key, record);
      if (!recordsByBase.has(baseKey)) recordsByBase.set(baseKey, []);
      recordsByBase.get(baseKey).push(record);
    }

    for (const group of recordsByBase.values()) {
      if (group.length > 1) {
        for (const rec of group) rec.fractionCount = group.length;
      }
    }

    if (!rows.size) return null;
    return {
      doc: keepTemplate ? doc : undefined,
      isStandardTemplate: true,
      path,
      heirs,
      labels,
      conditions: conditionOptions.length ? conditionOptions : conditionsDefault,
      extraHeaders: [...extraHeaders],
      rows,
      source: fileName + (multiSheet ? ' · ' + sheetName : '')
    };
  }

  function buildFlexibleSheet(doc, path, table, styles, percentages, hyperlinks, fileName, sheetName, multiSheet) {
    const byRow = groupRows(table);
    const detected = detectHeaderRow(byRow, hyperlinks);
    if (!detected) return null;
    const {headerRow, addressCol, headers} = detected;
    const headerCols = [...headers.entries()]
      .map(([col, val]) => ({col, colIndex: colToIndex(col), label: text(val), norm: normalize(val)}))
      .filter(h => h.label)
      .sort((a, b) => a.colIndex - b.colIndex);

    const rowNumbers = [...byRow.keys()].filter(r => r > headerRow).sort((a, b) => a - b);
    const sampleRows = rowNumbers.slice(0, 40);

    const wishCol = headerCols.find(h => h.col !== addressCol && /^(desejo|interessad|preferencia|escolha)/.test(h.norm))?.col;
    const ignoredHeirCol = headerCols.find(h => h.col !== addressCol && h.col !== wishCol && /^(herdeiro|posse|possuidor|titular|proprietario)/.test(h.norm))?.col;
    const conditionCol = headerCols.find(h => h.col !== addressCol && /^(condicao|estado|conservacao|status)/.test(h.norm))?.col;
    const occupancyCol = headerCols.find(h => h.col !== addressCol && /^ocupac/.test(h.norm))?.col;
    const depCol = headerCols.find(h => h.col !== addressCol && h.norm.includes('depreciacao'))?.col;
    const allSampleCols = new Set(headerCols.map(h => h.col));
    for (const r of sampleRows) {
      for (const col of byRow.get(r)?.keys() || []) allSampleCols.add(col);
    }
    const imageCol = headerCols.find(h => h.col !== addressCol && /^(imagem|imagens|foto|fotos|link)\b/.test(h.norm))?.col
      || [...allSampleCols].find(col => {
        if (col === addressCol || col === wishCol || col === ignoredHeirCol) return false;
        const p = profileColumn(byRow, sampleRows, col, hyperlinks);
        return p.nonEmpty > 0 && p.imagePlaceholders / p.nonEmpty >= 0.5;
      });

    const usedCore = new Set([addressCol, wishCol, ignoredHeirCol, conditionCol, occupancyCol, depCol, imageCol].filter(Boolean));
    const mediaCol = headerCols.find(h => !usedCore.has(h.col) && !h.norm.includes('cota') && (/\bmedia\b|\bvalor\s+medio\b/.test(h.norm)))?.col;
    if (mediaCol) usedCore.add(mediaCol);

    const valueCols = headerCols.filter(h => !usedCore.has(h.col) && isAppraisalHeader(h.norm)).slice(0, 3);
    for (const vc of valueCols) usedCore.add(vc.col);

    // Fallback: detect real appraiser columns named after people/brokers (mostly large currency numbers >= 1000)
    if (valueCols.length < 3) {
      const numericCandidates = headerCols.filter(h => {
        if (usedCore.has(h.col) || isExcludedFromNumericAppraisal(h.norm)) return false;
        const p = profileColumn(byRow, sampleRows, h.col, hyperlinks);
        return p.nonEmpty > 0 && p.largeNumericCount >= Math.max(1, Math.ceil(p.nonEmpty * 0.6));
      });
      for (const nc of numericCandidates) {
        if (valueCols.length >= 3) break;
        valueCols.push(nc);
        usedCore.add(nc.col);
      }
      valueCols.sort((a, b) => a.colIndex - b.colIndex);
    }

    const extraCols = headerCols.filter(h => !usedCore.has(h.col));
    const labels = [0, 1, 2].map(i => valueCols[i]?.label || ('Avaliação ' + (i + 1)));

    const heirs = [];
    const seenHeirs = new Set();
    if (headerRow >= 4) {
      for (let i = 0; i < 12; i++) {
        const val = text(table.get(column(i + 4) + '2'));
        const norm = normalize(val);
        if (!norm || seenHeirs.has(norm) || norm.startsWith('monte') || norm.startsWith('total') || norm.startsWith('cota')) continue;
        if (i < 5) {
          seenHeirs.add(norm);
          heirs.push(val);
        }
      }
    }
    const conditionOptions = conditionCol ? listValues(doc, conditionCol, headerRow + 1) : [];
    const rows = new Map();
    const occByBase = new Map();
    const recordsByBase = new Map();
    const extraHeaders = new Set();

    for (const row of rowNumbers) {
      const rowCells = byRow.get(row);
      const address = text(rowCells?.get(addressCol));
      if (!isValidAddressValue(address)) continue;
      const baseKey = propertyKey(address);
      const occ = (occByBase.get(baseKey) || 0) + 1;
      occByBase.set(baseKey, occ);
      const key = occ === 1 ? baseKey : baseKey + '::' + occ;
      const wishRaw = wishCol ? rowCells?.get(wishCol) : '';
      const interests = wishCol ? resolveWishNames(parseWishTokens(wishRaw), heirs) : [];
      const values = [0, 1, 2].map(i => valueCols[i] ? valueOrNull(rowCells?.get(valueCols[i].col), row) : null);
      const originalAverage = mediaCol ? valueOrNull(rowCells?.get(mediaCol), row) : null;
      if (values.every(v => v == null) && originalAverage != null) {
        values[0] = originalAverage;
      }
      const condition = conditionCol ? text(rowCells?.get(conditionCol)) : '';
      const depreciation = depCol ? rate(rowCells?.get(depCol), percentages.has(styles.get(depCol + row))) : null;
      const occupancy = occupancyCol ? (text(rowCells?.get(occupancyCol)) || 'A confirmar') : 'A confirmar';

      const extraFields = {};
      for (const h of extraCols) {
        const val = formatExtraValue(rowCells?.get(h.col), percentages.has(styles.get(h.col + row)));
        if (val !== '') {
          extraFields[h.label] = val;
          extraHeaders.add(h.label);
        }
      }
      if (rowCells) {
        const knownCols = new Set([...usedCore, ...extraCols.map(h => h.col)]);
        const extraRowCols = [...rowCells.keys()].filter(col => !knownCols.has(col)).sort((a, b) => colToIndex(a) - colToIndex(b));
        for (const col of extraRowCols) {
          const val = formatExtraValue(rowCells.get(col), percentages.has(styles.get(col + row)));
          if (val !== '') {
            const label = 'Coluna ' + col;
            extraFields[label] = val;
            extraHeaders.add(label);
          }
        }
      }

      const image = (imageCol && hyperlinks.get(imageCol + row)) || hyperlinks.get(addressCol + row) || hyperlinks.get('A' + row);
      const record = {
        key, baseKey, fractionIndex: occ, fractionCount: 1,
        row, address, incumbent: '', image, interests, values, originalAverage, condition,
        previousWarnings: [], previousNotes: '', occupancy, depreciation, extraFields
      };
      rows.set(key, record);
      if (!recordsByBase.has(baseKey)) recordsByBase.set(baseKey, []);
      recordsByBase.get(baseKey).push(record);
    }

    for (const group of recordsByBase.values()) {
      if (group.length > 1) {
        for (const rec of group) rec.fractionCount = group.length;
      }
    }

    if (!rows.size) return null;
    return {
      doc: undefined,
      isStandardTemplate: false,
      path,
      heirs,
      labels,
      conditions: conditionOptions.length ? conditionOptions : conditionsDefault,
      extraHeaders: [...extraHeaders],
      rows,
      source: fileName + (multiSheet ? ' · ' + sheetName : '')
    };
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
    let keptTemplate = false;

    for (const sheet of sheetNodes) {
      const target = targets.get(sheet.getAttributeNS(rel, 'id'));
      if (!target) continue;
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
      if (!entries.has(path)) continue;
      const doc = xml(entries.get(path), path);
      const {values: table, styles} = cells(doc, strings);
      const slash = path.lastIndexOf('/');
      const sheetRels = path.slice(0, slash + 1) + '_rels/' + path.slice(slash + 1) + '.rels';
      const links = new Map(entries.has(sheetRels) ? nodes(xml(entries.get(sheetRels), sheetRels), 'Relationship')
        .filter(item => item.getAttribute('TargetMode') === 'External' && /^https:\/\//i.test(item.getAttribute('Target') ?? ''))
        .map(item => [item.getAttribute('Id'), item.getAttribute('Target')]) : []);
      const hyperlinks = new Map(nodes(doc, 'hyperlink').map(item => [item.getAttribute('ref'), links.get(item.getAttributeNS(rel, 'id'))]));
      const sheetName = sheet.getAttribute('name') || 'Aba';
      const multiSheet = sheetNodes.length > 1;

      const isStandard = normalize(table.get('B5')) === 'desejo'
        && normalize(table.get('D5')) === 'endereco'
        && /\bmedia\b/.test(normalize(table.get('H5')));

      const parsed = isStandard
        ? buildStandardSheet(doc, path, table, styles, percentages, hyperlinks, file.name, sheetName, multiSheet, keepTemplate && !keptTemplate)
        : buildFlexibleSheet(doc, path, table, styles, percentages, hyperlinks, file.name, sheetName, multiSheet);

      if (parsed) {
        if (parsed.doc) keptTemplate = true;
        sheets.push(parsed);
      }
    }

    if (!sheets.length) throw Error('Nenhuma aba com imóveis reconhecidos foi encontrada.');
    return keepTemplate && keptTemplate ? {entries, book, sheets} : {sheets};
  }

  function add(parent, type, attrs = {}, content) {
    const item = parent.ownerDocument.createElementNS(main, type);
    for (const [key, value] of Object.entries(attrs)) item.setAttribute(key, value);
    if (content != null) item.textContent = String(content);
    parent.append(item);
    return item;
  }

  function createFallbackTemplate() {
    const contentTypes = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>';
    const rootRels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    const workbookXml = '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Consolidado" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>';
    const wbRels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    const stylesXml = '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>';
    const sheetXml = '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:Z6"/><cols><col min="1" max="9" width="18" customWidth="1"/></cols><sheetData><row r="2"/><row r="5"/></sheetData></worksheet>';
    const entries = new Map([
      ['[Content_Types].xml', encoder.encode(contentTypes)],
      ['_rels/.rels', encoder.encode(rootRels)],
      ['xl/workbook.xml', encoder.encode(workbookXml)],
      ['xl/_rels/workbook.xml.rels', encoder.encode(wbRels)],
      ['xl/styles.xml', encoder.encode(stylesXml)],
      ['xl/worksheets/sheet1.xml', encoder.encode(sheetXml)],
    ]);
    return {
      entries,
      book: xml(entries.get('xl/workbook.xml'), 'xl/workbook.xml'),
      sheets: [{doc: xml(entries.get('xl/worksheets/sheet1.xml'), 'xl/worksheets/sheet1.xml'), path: 'xl/worksheets/sheet1.xml'}]
    };
  }

  function save(template, model, summary) {
    const baseTemplate = template?.book && template?.entries && template?.sheets?.some(s => s.doc)
      ? template
      : createFallbackTemplate();
    const {book, entries} = baseTemplate;
    const sheet = baseTemplate.sheets.find(s => s.doc) || baseTemplate.sheets[0];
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
    const moneyStyle = existing('H', model.rows[0]?.row ?? 6);
    const headerStyle = existing('I', 5);
    const n = model.heirs.length;
    const first = Math.min(...model.rows.map(row => row.row));
    const last = Math.max(...model.rows.map(row => row.row));

    const flagStart = 9; // Col J
    const occIndex = flagStart + n;
    const depIndex = occIndex + 1;
    const netIndex = depIndex + 1;
    const countIndex = netIndex + 1;
    const partStart = countIndex + 1;
    const statusIndex = partStart + n;
    const warnIndex = statusIndex + 1;
    const notesIndex = warnIndex + 1;
    const extraStart = notesIndex + 1;
    const extraColumns = model.extraColumns || [];

    const flagFirstCol = column(flagStart);
    const flagLastCol = column(flagStart + n - 1);
    const occCol = column(occIndex);
    const depCol = column(depIndex);
    const netCol = column(netIndex);
    const countCol = column(countIndex);
    const statusCol = column(statusIndex);
    const warnCol = column(warnIndex);
    const notesCol = column(notesIndex);
    const lastCol = column(extraStart + Math.max(extraColumns.length, 0) - 1);

    set('B2', 'MONTE-MOR BRUTO', null, headerStyle);
    set('C2', 'COTA BRUTA', null, headerStyle);
    set('B3', summary.gross / 100, 'SUM(H' + first + ':H' + last + ')');
    set('C3', summary.grossQuota / 100, 'B3/' + n);
    set('D2', 'MONTE-MOR LÍQUIDO', null, headerStyle);
    set('D3', summary.net / 100, 'SUM(' + netCol + first + ':' + netCol + last + ')', moneyStyle);
    set('D4', 'Saldos usam a cota líquida de cada herdeiro.');

    set('B5', 'Desejo', null, headerStyle);
    set('C5', 'Herdeiro', null, headerStyle);
    set('D5', 'Endereço', null, headerStyle);
    model.labels.forEach((label, i) => set(column(4 + i) + '5', label, null, headerStyle));
    set('H5', 'Média das avaliações', null, headerStyle);
    set('I5', 'Condição do imóvel', null, headerStyle);

    for (let i = 0; i < n; i++) {
      const rollup = column(4 + i);
      const contribution = column(partStart + i);
      set(rollup + '2', model.heirs[i], null, headerStyle);
      set(rollup + '3', summary.totals[i] / 100, 'SUM(' + contribution + first + ':' + contribution + last + ')');
      set(rollup + '4', summary.balances[i] / 100, rollup + '3-($D$3/' + n + ')', moneyStyle);
      set(column(flagStart + i) + '5', model.heirs[i], null, headerStyle);
      set(contribution + '5', 'Parcela · ' + model.heirs[i], null, headerStyle);
    }
    ['Ocupação declarada', 'Depreciação (%)', 'Valor líquido', 'Nº de interessados'].forEach((label, i) => set(column(occIndex + i) + '5', label, null, headerStyle));
    set(statusCol + '5', 'Situação', null, headerStyle);
    set(warnCol + '5', 'Dados divergentes', null, headerStyle);
    set(notesCol + '5', 'Propostas recebidas', null, headerStyle);
    extraColumns.forEach((label, i) => set(column(extraStart + i) + '5', label, null, headerStyle));

    for (const property of model.rows) {
      const row = property.row;
      const calc = summary.properties.get(property.key);
      set('C' + row, '');
      set('D' + row, property.address);
      property.values.forEach((value, i) => set(column(4 + i) + row, value));
      set('I' + row, property.condition);
      set(occCol + row, property.occupancy);
      set(depCol + row, property.depreciation, null, 0);
      for (let i = 0; i < n; i++) set(column(flagStart + i) + row, property.interests.includes(model.heirs[i]) ? 1 : 0, null, 0);
      const count = countCol + row;
      const net = netCol + row;
      const average = 'H' + row;
      const wishes = model.heirs.map((_, i) => 'IF(' + column(flagStart + i) + row + '=1,' + column(flagStart + i) + '$5&"; ","")').join('&');
      const joined = property.interests.length ? model.heirs.filter(name => property.interests.includes(name)).join('; ') + '; ' : 'VAZIO';
      set('B' + row, joined, 'IF(' + count + '=0,"VAZIO",' + wishes + ')');
      if (property.lockedAverage != null) {
        set(average, calc.gross == null ? '' : calc.gross / 100, null, moneyStyle);
      } else {
        set(average, calc.gross == null ? '' : calc.gross / 100, 'IF(COUNT(E' + row + ':G' + row + ')=0,"",AVERAGE(E' + row + ':G' + row + '))');
      }
      set(net, calc.net == null ? '' : calc.net / 100, 'IF(ISNUMBER(' + average + '),ROUND(' + average + '*(1-' + depCol + row + '/100),2),"")', moneyStyle);
      set(count, calc.count, 'COUNTIF(' + flagFirstCol + row + ':' + flagLastCol + row + ',1)');
      for (let i = 0; i < n; i++) {
        const flag = column(flagStart + i) + row;
        const next = 'COUNTIF(' + flagFirstCol + row + ':' + flag + ',1)';
        const cents = 'ROUND(' + net + '*100,0)';
        const portion = (divisor, order) => '(INT(' + cents + '/' + divisor + ')+IF(' + order + '<=MOD(' + cents + ',' + divisor + '),1,0))/100';
        const formula = 'IF(NOT(ISNUMBER(' + net + ')),0,IF(' + count + '=0,' + portion(n, i + 1) + ',IF(' + flag + '=1,' + portion(count, next) + ',0)))';
        set(column(partStart + i) + row, calc.parts[i] / 100, formula, moneyStyle);
      }
      set(statusCol + row, calc.statusLabel, 'IF(' + count + '=0,"Sem destino",IF(' + count + '>1,"Em disputa","Um interessado"))');
      set(warnCol + row, property.divergent.length ? property.divergent.join(', ') : '');
      const proposals = property.proposals.map(item => {
        if (item.previousNotes) return item.previousNotes;
        const extras = Object.entries(item.extraFields || {}).map(([k, v]) => k + ': ' + v).join(' · ');
        return [
          item.source,
          item.interests.join(', ') || 'VAZIO',
          item.condition || 'sem condição',
          item.depreciation == null ? 'sem depreciação' : item.depreciation + '%',
          item.values.map(value => value ?? '—').join(' / '),
          extras
        ].filter(Boolean).join(' · ');
      });
      set(notesCol + row, proposals.join('\n').slice(0, 32767));
      extraColumns.forEach((label, i) => set(column(extraStart + i) + row, property.extraFields?.[label] ?? ''));
    }

    const dimension = child(root, 'dimension');
    if (dimension) {
      const original = Number(dimension.getAttribute('ref').match(/(\d+)$/)?.[1] ?? last);
      dimension.setAttribute('ref', 'A1:' + lastCol + Math.max(last, original));
    }
    const widths = child(root, 'cols');
    if (widths) {
      for (const range of Array.from(widths.children)) {
        if (Number(range.getAttribute('min')) >= 10) range.remove();
      }
      add(widths, 'col', {min: flagStart + 1, max: flagStart + n, width: 20, customWidth: 1});
      add(widths, 'col', {min: occIndex + 1, max: warnIndex + 1, width: 19, customWidth: 1});
      add(widths, 'col', {min: notesIndex + 1, max: notesIndex + 1, width: 60, customWidth: 1});
      if (extraColumns.length) {
        add(widths, 'col', {min: extraStart + 1, max: extraStart + extraColumns.length, width: 24, customWidth: 1});
      }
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
    const flagRule = add(validation, 'dataValidation', {type:'whole', operator:'between', sqref:flagFirstCol + first + ':' + flagLastCol + last, showErrorMessage:1, error:'Use 0 ou 1.'});
    add(flagRule, 'formula1', {}, 0);
    add(flagRule, 'formula2', {}, 1);
    const occupiedRule = add(validation, 'dataValidation', {type:'list', sqref:occCol + first + ':' + occCol + last, showErrorMessage:1});
    add(occupiedRule, 'formula1', {}, '"Ocupado,Desocupado,A confirmar"');
    const rateRule = add(validation, 'dataValidation', {type:'decimal', operator:'between', allowBlank:1, sqref:depCol + first + ':' + depCol + last, showErrorMessage:1});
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
  return {read, save, normalize, addressKey, parseNumeric, isValidAddressValue, detectHeaderRow};
})();
