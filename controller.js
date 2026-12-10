'use strict';

(() => {
  const view = InheritanceView;
  const {byId} = view;
  const model = InheritanceModel;
  const state = {files:[], template:null, data:null, summary:null, filter:'all', query:'', busy:false};

  function syncImport() {
    byId('files').disabled = state.busy;
    byId('import').disabled = state.busy || !state.files.length;
  }

  function refresh(changedKey) {
    view.refresh(state.data,state.summary,state.filter,state.query,changedKey);
  }

  function edit(key,field,value,index) {
    model.assign(state.data,key,value,field,index);
    state.summary = model.calculate(state.data);
    refresh(key);
  }

  function selectFiles(files,append = false) {
    const source = append ? [...state.files,...files] : Array.from(files);
    state.files = Array.from(new Map(source.map(file => [JSON.stringify([file.name,file.size,file.lastModified]),file])).values());
    view.chosen(state.files);
    view.message('');
    syncImport();
  }

  byId('files').addEventListener('change',event => selectFiles(event.target.files));
  byId('file-area').addEventListener('dragover',event => event.preventDefault());
  byId('file-area').addEventListener('drop',event => {
    event.preventDefault();
    if (!state.busy) selectFiles(event.dataTransfer.files,true);
  });

  byId('import').addEventListener('click',async () => {
    state.busy = true;
    syncImport();
    view.message('Lendo os arquivos…');
    try {
      const books = [];
      for (const file of state.files) {
        try {
          books.push(await Workbook.read(file, books.length === 0));
        } catch (error) {
          throw Error(file.name + ' · ' + error.message);
        }
      }
      const result = model.makeModel(books);
      state.data = result;
      state.template = books[0];
      state.summary = model.calculate(result);
      state.filter = 'all';
      state.query = '';
      byId('search').value = '';
      for (const button of byId('filters').querySelectorAll('[data-filter]')) {
        button.setAttribute('aria-pressed',String(button.dataset.filter === 'all'));
      }
      view.render(result,() => state.summary,edit);
      refresh();
      view.message(state.files.length + ' arquivo(s) importado(s).');
    } catch (error) {
      view.message('Não foi possível importar. ' + error.message,true);
    } finally {
      state.busy = false;
      syncImport();
    }
  });

  byId('filters').addEventListener('click',event => {
    const button = event.target.closest('button[data-filter]');
    if (!button) return;
    state.filter = button.dataset.filter;
    for (const option of byId('filters').querySelectorAll('[data-filter]')) {
      option.setAttribute('aria-pressed',String(option === button));
    }
    view.filterRows(state.filter,state.query);
  });

  byId('search').addEventListener('input',event => {
    state.query = Workbook.normalize(event.target.value);
    view.filterRows(state.filter,state.query);
  });

  byId('quota-alert').addEventListener('click',() => {
    const details = byId('share-details');
    details.open = true;
    details.scrollIntoView({block:'nearest'});
    details.querySelector('summary').focus({preventScroll:true});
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
    const detail = byId('share-details');
    const wasOpen = detail.open;
    detail.open = true;
    window.print();
    detail.open = wasOpen;
  });
})();
