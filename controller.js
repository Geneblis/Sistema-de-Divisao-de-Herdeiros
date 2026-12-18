'use strict';

(() => {
  const view = InheritanceView;
  const {byId} = view;
  const model = InheritanceModel;
  const state = {files:[], template:null, data:null, summary:null, filter:'all', conditionFilter:'', query:'', busy:false};

  function syncImport() {
    byId('files').disabled = state.busy;
    byId('import').disabled = state.busy || !state.files.length;
    const demo = byId('demo');
    if (demo) demo.disabled = state.busy;
    const clear = byId('clear-files');
    if (clear) {
      clear.hidden = !state.files.length;
      clear.disabled = state.busy;
    }
  }

  function refresh(changedKey) {
    view.refresh(state.data,state.summary,state.filter,state.query,changedKey,state.conditionFilter);
  }

  function edit(key,field,value,index) {
    model.assign(state.data,key,value,field,index);
    state.summary = model.calculate(state.data);
    refresh(key);
  }

  function removeFile(index) {
    if (state.busy) return;
    state.files.splice(index, 1);
    view.chosen(state.files, removeFile);
    view.message('');
    syncImport();
  }

  function clearFiles() {
    if (state.busy) return;
    state.files = [];
    view.chosen(state.files, removeFile);
    view.message('');
    syncImport();
  }

  function selectFiles(files,append = true) {
    const incoming = Array.from(files || []);
    const valid = incoming.filter(file => /\.xlsx$/i.test(file.name) || file.type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    const ignored = incoming.filter(file => !valid.includes(file));
    const source = append ? [...state.files,...valid] : valid;
    state.files = Array.from(new Map(source.map(file => [JSON.stringify([file.name,file.size,file.lastModified]),file])).values());
    view.chosen(state.files, removeFile);
    if (ignored.length) {
      view.message('Apenas arquivos .xlsx são aceitos. Ignorado(s): ' + ignored.map(f => f.name).join(', '), true);
    } else {
      view.message('');
    }
    syncImport();
  }

  function makeSampleZip(entries) {
    const encoder = new TextEncoder();
    const crcTable = Uint32Array.from({length: 256}, (_, i) => {
      for (let bit = 0; bit < 8; bit++) i = (i >>> 1) ^ (i & 1 ? 0xedb88320 : 0);
      return i >>> 0;
    });
    const crc = bytes => {
      let value = 0xffffffff;
      for (const byte of bytes) value = (value >>> 8) ^ crcTable[(value ^ byte) & 255];
      return (value ^ 0xffffffff) >>> 0;
    };
    const files = [];
    const index = [];
    let offset = 0;
    let centralSize = 0;
    for (const [name, content] of entries) {
      const bytes = encoder.encode(content);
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
    end.setUint16(8, entries.length, true);
    end.setUint16(10, entries.length, true);
    end.setUint32(12, centralSize, true);
    end.setUint32(16, offset, true);
    return new Blob([...files, ...index, end.buffer], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  }

  function makeSampleWorkbookFile(fileName, rows) {
    const esc = text => String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    const strCell = (ref, text) => `<c r="${ref}" t="inlineStr"><is><t>${esc(text)}</t></is></c>`;
    const numCell = (ref, num) => num == null ? '' : `<c r="${ref}"><v>${num}</v></c>`;
    const contentTypes = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>';
    const rootRels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    const workbook = '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Inventário" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>';
    const wbRels = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
    const styles = '<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>';
    const bodyRows = rows.map((item, i) => {
      const r = 6 + i;
      return `<row r="${r}">${strCell('B' + r, item.wish)}${strCell('C' + r, '')}${strCell('D' + r, item.address)}${numCell('E' + r, item.v[0])}${numCell('F' + r, item.v[1])}${numCell('G' + r, item.v[2])}${numCell('H' + r, item.avg)}${strCell('I' + r, item.condition)}</row>`;
    }).join('');
    const sheet = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:I${5 + rows.length}"/><cols><col min="1" max="9" width="18" customWidth="1"/></cols><sheetData><row r="2">${strCell('E2', 'Ana Clara')}${strCell('F2', 'Bruno')}${strCell('G2', 'Carla')}${strCell('H2', 'Diego')}${strCell('I2', 'Eduardo')}</row><row r="5">${strCell('B5', 'Desejo')}${strCell('C5', 'Herdeiro')}${strCell('D5', 'Endereço')}${strCell('E5', 'Imobiliária A')}${strCell('F5', 'Imobiliária B')}${strCell('G5', 'Laudo Técnico')}${strCell('H5', 'Média das avaliações')}${strCell('I5', 'Condição do imóvel')}</row>${bodyRows}</sheetData></worksheet>`;
    const blob = makeSampleZip([
      ['[Content_Types].xml', contentTypes],
      ['_rels/.rels', rootRels],
      ['xl/workbook.xml', workbook],
      ['xl/_rels/workbook.xml.rels', wbRels],
      ['xl/styles.xml', styles],
      ['xl/worksheets/sheet1.xml', sheet]
    ]);
    return new File([blob], fileName, {type: blob.type});
  }

  function buildSampleFiles() {
    const baseRows = [
      {wish: 'Ana Clara', address: 'Rua Afrânio Godoy, 559', v: [210000, 222500, 215000], condition: 'Bom'},
      {wish: 'VAZIO', address: 'Rua Afrânio Godoy, 559', v: [210000, 222500, 215000], condition: 'Bom'},
      {wish: 'Ana Clara', address: 'Rua Cel. Cornélio Soares, 195', v: [310000, 325000, 315000], condition: 'Excelente'},
      {wish: 'Carla', address: 'Rua Enock Inácio de Oliveira, 482', v: [510000, 495000, 505000], condition: 'Bom'},
      {wish: 'VAZIO', address: 'Rua Joaquim Conrado de Lorena e Sá, 151', v: [185000, 195000, 190000], condition: 'Regular'},
      {wish: 'Diego', address: 'Rua José Alves da Silveira, 748', v: [360000, 375000, 368000], condition: 'Bom'},
      {wish: 'Eduardo', address: 'Rua Travessa Domingos Rodrigues, 188', v: [275000, 265000, 270000], condition: 'Crítico'}
    ];
    const secondRows = [
      {wish: 'VAZIO', address: 'R. Afranio Godoy, 559', v: [210000, 222500, 215000], condition: 'Bom'},
      {wish: 'Bruno', address: 'R. Afranio Godoy, 559', v: [210000, 222500, 215000], condition: 'Bom'},
      {wish: 'Bruno', address: 'R. Coronel Cornelio Soares, nº 195', v: [310000, 340000, 315000], condition: 'Excelente'},
      {wish: 'Carla', address: 'Rua Enock Inácio de Oliveira, 482', v: [510000, 495000, 505000], condition: 'Bom'},
      {wish: 'VAZIO', address: 'Rua Joaquim Conrado de Lorena e Sá, 151', v: [185000, 195000, 190000], condition: 'Regular'},
      {wish: 'Diego', address: 'Rua José Alves da Silveira, 748', v: [360000, 375000, 368000], condition: 'Bom'},
      {wish: 'Eduardo', address: 'Rua Travessa Domingos Rodrigues, 188', v: [275000, 265000, 270000], condition: 'Crítico'}
    ];
    return [
      makeSampleWorkbookFile('HERDEIROS-proposta-Ana.xlsx', baseRows),
      makeSampleWorkbookFile('HERDEIROS-proposta-Bruno.xlsx', secondRows)
    ];
  }

  function syncFilterButtons() {
    for (const option of byId('filters').querySelectorAll('[data-filter]')) {
      const pressed = !state.conditionFilter && option.dataset.filter === state.filter;
      option.setAttribute('aria-pressed', String(pressed));
    }
  }

  function applyFilter(nextFilter, scrollToInventory = false) {
    state.filter = nextFilter;
    state.conditionFilter = '';
    syncFilterButtons();
    view.filterRows(state.filter, state.query, state.conditionFilter);
    if (scrollToInventory) {
      document.querySelector('.inventory-section')?.scrollIntoView({behavior:'smooth', block:'nearest'});
    }
  }

  function applyConditionFilter(nextCondition, scrollToInventory = false) {
    if (nextCondition === 'sem-condicao') {
      if (state.filter === 'unconditioned' && !state.conditionFilter) {
        applyFilter('all');
      } else {
        applyFilter('unconditioned', scrollToInventory);
      }
      return;
    }
    state.filter = 'all';
    state.conditionFilter = state.conditionFilter === nextCondition ? '' : nextCondition;
    syncFilterButtons();
    view.filterRows(state.filter, state.query, state.conditionFilter);
    if (scrollToInventory && state.conditionFilter) {
      document.querySelector('.inventory-section')?.scrollIntoView({behavior:'smooth', block:'nearest'});
    }
  }

  async function runImport(label, customFiles = null) {
    const batch = customFiles || state.files;
    if (!batch.length) return;
    state.busy = true;
    syncImport();
    view.message('Lendo ' + batch.length + ' arquivo(s)…');
    try {
      const books = [];
      const errors = [];
      let keptTemplate = false;
      for (const file of batch) {
        try {
          const book = await Workbook.read(file, !keptTemplate);
          if (book.book && book.entries) keptTemplate = true;
          books.push(book);
        } catch (error) {
          errors.push(file.name + ' (' + error.message + ')');
        }
      }
      if (!books.length) {
        throw Error(errors.join(' · ') || 'Nenhum arquivo pôde ser lido.');
      }
      const result = model.makeModel(books);
      state.data = result;
      state.template = books.find(book => book.book && book.entries) || books[0];
      state.summary = model.calculate(result);
      state.filter = 'all';
      state.conditionFilter = '';
      state.query = '';
      byId('search').value = '';
      syncFilterButtons();
      document.body.classList.add('has-inventory');
      view.render(result,() => state.summary,edit,applyFilter,applyConditionFilter);
      refresh();
      const extraCount = result.extraColumns?.length || 0;
      const summaryParts = [
        books.length + (books.length === 1 ? ' arquivo importado' : ' arquivos importados'),
        result.sources.length > books.length ? result.sources.length + ' abas' : null,
        result.rows.length + (result.rows.length === 1 ? ' imóvel extraído' : ' imóveis extraídos'),
        extraCount ? extraCount + (extraCount === 1 ? ' coluna extra' : ' colunas extras') : null
      ].filter(Boolean).join(' · ') + '.';
      const notice = label || summaryParts;
      view.message(errors.length ? notice + ' Ignorado(s): ' + errors.join('; ') : notice, errors.length > 0);
    } catch (error) {
      view.message('Não foi possível importar. ' + error.message,true);
    } finally {
      state.busy = false;
      syncImport();
    }
  }

  byId('files').addEventListener('change',event => {
    if (event.target.files?.length) selectFiles(event.target.files, true);
    event.target.value = '';
  });

  byId('clear-files')?.addEventListener('click', () => clearFiles());

  const dropzone = byId('file-area');
  let dragDepth = 0;
  dropzone.addEventListener('dragenter',event => {
    event.preventDefault();
    if (state.busy) return;
    dragDepth++;
    dropzone.classList.add('is-dragging');
  });
  dropzone.addEventListener('dragover',event => event.preventDefault());
  dropzone.addEventListener('dragleave',() => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) dropzone.classList.remove('is-dragging');
  });
  dropzone.addEventListener('drop',event => {
    event.preventDefault();
    dragDepth = 0;
    dropzone.classList.remove('is-dragging');
    if (!state.busy) selectFiles(event.dataTransfer.files,true);
  });

  byId('import').addEventListener('click',() => runImport());

  byId('demo')?.addEventListener('click',() => {
    if (state.busy) return;
    state.files = [];
    view.chosen(state.files, removeFile);
    syncImport();
    runImport('Inventário de exemplo carregado (2 propostas simuladas).', buildSampleFiles());
  });

  byId('filters').addEventListener('click',event => {
    const button = event.target.closest('button[data-filter]');
    if (!button) return;
    applyFilter(button.dataset.filter);
  });

  byId('condition-filter-clear')?.addEventListener('click', () => {
    state.conditionFilter = '';
    syncFilterButtons();
    view.filterRows(state.filter, state.query, state.conditionFilter);
  });

  byId('search').addEventListener('input',event => {
    state.query = Workbook.normalize(event.target.value);
    view.filterRows(state.filter,state.query,state.conditionFilter);
  });

  byId('quota-alert').addEventListener('click',() => {
    const heirSection = byId('heir-calc-section');
    const target = heirSection && !heirSection.hidden ? heirSection : byId('choice-chart');
    target?.scrollIntoView({behavior:'smooth', block:'start'});
    target?.querySelector('button')?.focus({preventScroll:true});
  });

  byId('large').addEventListener('click',event => {
    const active = document.documentElement.classList.toggle('large');
    event.currentTarget.setAttribute('aria-pressed',String(active));
    event.currentTarget.textContent = active ? 'Restaurar texto' : 'Aumentar texto';
  });

  byId('export').addEventListener('click',() => {
    const invalid = document.querySelector('input:invalid');
    if (invalid) {
      view.message('Corrija os valores inválidos antes de exportar.',true);
      if (!invalid.closest('tr')?.hidden) invalid.reportValidity();
      return;
    }
    try {
      const blob = Workbook.save(state.template,state.data,state.summary);
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = 'HERDEIROS-consolidado.xlsx';
      link.click();
      setTimeout(() => URL.revokeObjectURL(url),10000);
    } catch (error) {
      view.message('Não foi possível exportar. ' + error.message,true);
    }
  });

  byId('print').addEventListener('click',() => {
    window.print();
  });
})();
