'use strict';

const InheritanceView = (() => {
  const byId = id => document.getElementById(id);
  const moneyFormatter = new Intl.NumberFormat('pt-BR', {style:'currency', currency:'BRL'});
  const decimalFormatter = new Intl.NumberFormat('pt-BR', {minimumFractionDigits:2, maximumFractionDigits:2});
  const money = cents => cents == null ? '—' : moneyFormatter.format(cents / 100);
  const make = (tag, value, className) => {
    const element = document.createElement(tag);
    if (value != null) element.textContent = value;
    if (className) element.className = className;
    return element;
  };
  const group = (address, label) => label + ' · ' + address;
  const node = (tag, value, classes, parent) => {
    const item = make(tag, value, classes);
    parent?.append(item);
    return item;
  };
  const cell = (parent, value, classes, tag = 'td') => node(tag,value,classes,parent);
  const action = (label, className, handler, parent) => {
    const item = node('button',label,className,parent);
    item.type = 'button';
    item.addEventListener('click',handler);
    return item;
  };
  const rowIndex = (parent, value) => {
    const item = cell(parent,value,'sheet-index','th');
    item.scope = 'row';
    return item;
  };
  const picture = (url, alt, className) => {
    const img = make('img',null,className);
    img.src = url;
    img.alt = alt;
    img.decoding = 'async';
    return img;
  };
  const tableHead = byId('head');
  const tableRows = byId('rows');
  const tooltip = byId('tip');
  const photoDialog = byId('photo-dialog');
  const detailDialog = byId('detail-dialog');
  const menu = make('div',null,'wish-menu');
  menu.id = 'interest-options';
  menu.setAttribute('popover','auto');
  menu.setAttribute('role','group');
  document.body.append(menu);
  const views = new Map();
  const headline = [];
  let visible = 0;
  let anchor;
  let zoom = 100;
  let hoverAnchor;
  let hideTimer;
  let activeKey;
  let renderCurrentDetails;

  function place(popup, source) {
    const target = source.getBoundingClientRect();
    const x = Math.max(8, Math.min(target.left, window.innerWidth - popup.offsetWidth - 8));
    const bottom = target.bottom + popup.offsetHeight + 5;
    const y = bottom <= window.innerHeight - 8 ? target.bottom + 4 : Math.max(8, target.top - popup.offsetHeight - 4);
    popup.style.left = x + 'px';
    popup.style.top = y + 'px';
  }

  function hideTip() {
    clearTimeout(hideTimer);
    if (hoverAnchor) hoverAnchor.removeAttribute('aria-describedby');
    hoverAnchor = undefined;
    tooltip.hidden = true;
  }
  function help(target, makeContent) {
    const show = () => {
      clearTimeout(hideTimer);
      if (photoDialog.open || detailDialog.open || menu.matches(':popover-open')) return;
      hideTip();
      hoverAnchor = target;
      tooltip.replaceChildren(...makeContent());
      tooltip.hidden = false;
      target.setAttribute('aria-describedby',tooltip.id);
      place(tooltip,target);
    };
    const delayHide = () => {
      clearTimeout(hideTimer);
      hideTimer = setTimeout(() => {
        if (!tooltip.matches(':hover') && !target.matches(':hover, :focus-visible')) hideTip();
      },140);
    };
    target.addEventListener('pointerenter',show);
    target.addEventListener('focusin',show);
    target.addEventListener('pointerleave',delayHide);
    target.addEventListener('focusout',delayHide);
  }
  tooltip.addEventListener('pointerenter',() => clearTimeout(hideTimer));
  tooltip.addEventListener('pointerleave',() => {
    if (!hoverAnchor?.matches(':hover, :focus-visible')) hideTip();
  });

  function showDetails(title, content) {
    hideTip();
    byId('detail-title').textContent = title;
    byId('detail-body').replaceChildren(...content);
    detailDialog.showModal();
  }

  function moneyButton(parent, label, explain, title) {
    const button = action('—','calc-button',() => showDetails(title,[make('p',explain(),'detail-values')]),parent);
    button.setAttribute('aria-label',label);
    help(button,() => [make('p',explain())]);
    return button;
  }
  function setMoney(button,value) {
    button.textContent = money(value);
  }

  function setZoom(value) {
    zoom = Math.min(300, Math.max(100, value));
    byId('photo-large').style.width = zoom + '%';
    byId('zoom-level').textContent = zoom + '%';
    byId('zoom-out').disabled = zoom <= 100;
    byId('zoom-in').disabled = zoom >= 300;
    byId('zoom-reset').disabled = zoom === 100;
  }
  byId('zoom-in').addEventListener('click',() => setZoom(zoom + 25));
  byId('zoom-out').addEventListener('click',() => setZoom(zoom - 25));
  byId('zoom-reset').addEventListener('click',() => setZoom(100));
  photoDialog.addEventListener('close',() => byId('photo-large').removeAttribute('src'));
  for (const dialog of [photoDialog,detailDialog]) {
    dialog.querySelector('[data-close]').addEventListener('click',() => dialog.close());
  }
  detailDialog.addEventListener('close',() => {activeKey = undefined;renderCurrentDetails = undefined;});
  function openPhoto(property,path) {
    hideTip();
    byId('photo-title').textContent = property.address;
    const img = byId('photo-large');
    img.alt = 'Foto do imóvel em ' + property.address;
    img.src = path;
    setZoom(100);
    photoDialog.showModal();
    photoDialog.querySelector('.photo-stage').scrollTo(0,0);
  }

  function numberField(value, title, max, update) {
    const input = make('input', null, 'field money');
    input.type = 'text';
    input.inputMode = 'decimal';
    input.setAttribute('aria-label',title);
    input.value = value == null ? '' : decimalFormatter.format(value);
    input.addEventListener('input', () => {
      const raw = input.value.trim().replace(/\s/g,'');
      const grouped = raw.includes(',') || /^\d{1,3}(?:\.\d{3})+$/.test(raw);
      const parsed = grouped ? raw.replace(/\./g,'').replace(',','.') : raw;
      const value = Number(parsed);
      if (raw === '') { input.setCustomValidity(''); update(null); return; }
      if (!/^\d+(?:\.\d{1,2})?$/.test(parsed) || value > max) {
        input.setCustomValidity(max === 100 ? 'Informe uma porcentagem entre 0 e 100.' : 'Informe um valor positivo com até dois centavos.');
        return;
      }
      input.setCustomValidity('');
      update(value);
    });
    return input;
  }
  function selectField(values, current, label, onChange, blank = false) {
    const select = make('select',null,'field');
    select.setAttribute('aria-label',label);
    if (blank) select.add(new Option('Selecionar condição',''));
    for (const value of new Set(current ? [...values,current] : values)) select.add(new Option(value,value));
    select.value = current;
    select.addEventListener('change',() => onChange(select.value));
    return select;
  }

  function renderWishes(button, property, people) {
    const selected = JSON.stringify(property.interests);
    if (button.dataset.selected === selected) return;
    button.dataset.selected = selected;
    button.replaceChildren();
    if (!property.interests.length) button.append(make('span','Selecionar','muted'));
    people.forEach((person,index) => {
      if (property.interests.includes(person)) button.append(make('span',person,'chip tone' + index));
    });
    button.setAttribute('aria-label',group(property.address,'Desejo') + ': ' + (property.interests.join(', ') || 'nenhum interessado'));
  }

  function openMenu(button, property, people, update) {
    if (menu.matches(':popover-open')) menu.hidePopover();
    hideTip();
    anchor?.setAttribute('aria-expanded','false');
    anchor = button;
    button.setAttribute('aria-expanded','true');
    menu.setAttribute('aria-label','Interessados em ' + property.address);
    menu.replaceChildren(make('strong','Marque quem quer este imóvel'));
    const boxes = [];
    people.forEach((person,index) => {
      const label = node('label',null,null,menu);
      const box = node('input',null,null,label);
      box.type = 'checkbox';
      box.checked = property.interests.includes(person);
      label.append(make('span',person,'chip tone' + index));
      boxes.push(box);
      box.addEventListener('change',() => update(people.filter((_,i) => boxes[i].checked)));
    });
    const controls = node('div',null,'menu-buttons',menu);
    action('Deixar vazio','',() => {
      boxes.forEach(box => {box.checked = false;});
      update([]);
    },controls);
    action('Concluir','primary',() => {
      menu.hidePopover();
      button.focus();
    },controls);
    menu.showPopover();
    place(menu,button);
    (boxes.find(box => box.checked) ?? boxes[0])?.focus({preventScroll:true});
  }
  menu.addEventListener('toggle',event => {
    if (event.newState === 'closed' && !menu.matches(':popover-open')) {
      anchor?.setAttribute('aria-expanded','false');
      anchor = undefined;
    }
  });
  document.addEventListener('keydown',event => {
    if (event.key !== 'Escape') return;
    hideTip();
    if (menu.matches(':popover-open')) {
      const source = anchor;
      menu.hidePopover();
      source?.focus();
    }
  });
  byId('sheet-scroll').addEventListener('scroll',() => {
    hideTip();
    if (anchor && menu.matches(':popover-open')) place(menu,anchor);
  });
  window.addEventListener('resize',() => {
    hideTip();
    if (anchor && menu.matches(':popover-open')) place(menu,anchor);
  });

  function rowDetail(property, calculation, edit) {
    const grid = make('div',null,'detail-grid');
    const occupancy = node('label','Ocupação do imóvel',null,grid);
    occupancy.append(selectField(['Ocupado','Desocupado','A confirmar'],property.occupancy,'Ocupação do imóvel',value => edit('occupancy',value)));
    const depreciation = node('label','Depreciação (%)',null,grid);
    depreciation.append(numberField(property.depreciation,'Depreciação (%)',100,value => edit('depreciation',value)));
    const valueBox = make('div',null,'detail-values');
    const details = make('details');
    details.append(make('summary','Ver propostas importadas'));
    for (const item of property.proposals) {
      const text = item.previousNotes || [
        item.interests.join(', ') || 'Sem interessados',
        item.condition || 'Sem condição',
        item.depreciation == null ? 'Sem depreciação' : item.depreciation + '%',
        item.values.map(value => value == null ? '—' : money(value * 100)).join(' / ')
      ].join(' · ');
      const paragraph = node('p',null,null,details);
      paragraph.append(make('strong',item.source + ' · '),document.createTextNode(text));
    }
    renderCurrentDetails = () => {
      const current = calculation();
      valueBox.replaceChildren(
        make('p','Média das avaliações: ' + money(current.gross)),
        make('p','Desconto por depreciação: ' + money(current.gross == null ? null : Math.round(current.gross) - current.net)),
        make('p','Valor líquido: ' + money(current.net)),
        ...current.parts.flatMap((amount,index) => amount ? [make('p',current.people[index] + ' recebe ' + money(amount))] : [])
      );
    };
    activeKey = property.key;
    renderCurrentDetails();
    showDetails(property.address,[grid,valueBox,details]);
  }

  function render(model, getSummary, edit) {
    if (menu.matches(':popover-open')) menu.hidePopover();
    headline.length = 0;
    views.clear();
    visible = 0;
    const letters = make('tr',null,'letters');
    rowIndex(letters,'');
    for (const letter of 'ABCDEFGHI') cell(letters,letter,'','th');
    const upper = make('tr',null,'summary-row');
    rowIndex(upper,1);
    cell(upper,'');
    cell(upper,'');
    cell(upper,'');
    cell(upper,'');
    cell(upper,'HERDEIROS','merged summary-start summary-top summary-end','th').colSpan = 5;
    const labels = make('tr',null,'summary-row');
    rowIndex(labels,2);
    cell(labels,'TOTAL','merged summary-start summary-top summary-bottom','th').rowSpan = 2;
    cell(labels,'MONTE-MOR','summary-label summary-top','th');
    cell(labels,'VALOR POR HERDEIRO','summary-label summary-top summary-end','th');
    cell(labels,'');
    model.heirs.forEach((name,index) => cell(labels,name,'summary-label tint tone' + index + (index === 0 ? ' summary-start' : index === 4 ? ' summary-end' : ''),'th'));
    const balances = make('tr',null,'summary-row');
    rowIndex(balances,3);
    headline.push(moneyButton(cell(balances,'','summary-cell summary-bottom'),'Como calcular o monte-mor',() => 'Soma das médias das avaliações de todos os imóveis. Total bruto: ' + money(getSummary().gross) + '.', 'Monte-mor'));
    headline.push(moneyButton(cell(balances,'','summary-cell summary-bottom summary-end'),'Como calcular o valor por herdeiro',() => money(getSummary().gross) + ' ÷ ' + model.heirs.length + ' = ' + money(getSummary().grossQuota) + '. A divisão simulada usa a cota líquida de ' + money(getSummary().quota) + '.', 'Valor por herdeiro'));
    cell(balances,'');
    model.heirs.forEach((name,index) => headline.push(moneyButton(cell(balances,'','summary-cell summary-bottom tint tone' + index + (index === 0 ? ' summary-start' : index === 4 ? ' summary-end' : '')),
      'Como calcular o total de ' + name,() => 'Soma das parcelas dos imóveis atribuídas a ' + name + ': ' + money(getSummary().totals[index]) + '. Saldo da cota líquida: ' + money(getSummary().balances[index]) + '.',name)));
    const line = make('tr',null,'summary-row');
    rowIndex(line,4);
    cell(line,'').colSpan = 9;
    const columns = make('tr',null,'columns');
    rowIndex(columns,5);
    ['Imóveis','Desejo','Herdeiro','Endereço',...model.labels,'Média das avaliações','Condição do imóvel'].forEach((name,index) => {
      cell(columns,name,index >= 4 && index <= 7 ? 'valuation-head' : '','th').scope = 'col';
    });
    tableHead.replaceChildren(letters,upper,labels,balances,line,columns);
    const fragment = document.createDocumentFragment();
    for (const property of model.rows) {
      const row = node('tr',null,null,fragment);
      const change = (field,value,index) => edit(property.key,field,value,index);
      rowIndex(row,property.row);
      const photoCell = cell(row,'','photo-cell');
      const path = InheritanceModel.photoFor(property.address);
      if (path) {
        const button = action('Imagem','photo-button',() => openPhoto(property,path),photoCell);
        button.setAttribute('aria-label',group(property.address,'Ampliar imagem'));
        const small = picture(path,'');
        small.loading = 'lazy';
        small.addEventListener('error',() => {
          hideTip();
          photoCell.replaceChildren(make('span','Foto indisponível','muted'));
        });
        button.prepend(small);
        help(button,() => [picture(path,'Foto de ' + property.address),make('p','Clique para ampliar')]);
      } else if (property.image) {
        const external = node('a','Abrir foto original','muted',photoCell);
        external.href = property.image;
        external.target = '_blank';
        external.rel = 'noopener noreferrer';
      } else {
        photoCell.append(make('span','Sem foto','muted'));
      }
      const wish = action(null,'wish-trigger',() => {
        if (anchor === wish && menu.matches(':popover-open')) menu.hidePopover();
        else openMenu(wish,property,model.heirs,value => change('interests',value));
      },cell(row,''));
      wish.setAttribute('aria-controls',menu.id);
      wish.setAttribute('aria-expanded','false');
      const owner = cell(row,property.incumbent || '—','owner');
      const ownerIndex = model.heirs.findIndex(name => Workbook.normalize(property.incumbent).includes(Workbook.normalize(name)));
      if (ownerIndex !== -1) owner.classList.add('tint','tone' + ownerIndex);
      const placeCell = cell(row,'');
      const current = () => ({...getSummary().properties.get(property.key), people:model.heirs});
      const address = action(property.address,'address-button',() => rowDetail(property,current,change),placeCell);
      address.setAttribute('aria-label',group(property.address,'Ver detalhes'));
      help(address,() => [make('p','Valor líquido: ' + money(current().net)), make('p','Ocupação: ' + property.occupancy),make('p','Clique para editar ou ver a divisão.')]);
      const status = node('span',null,'badge',placeCell);
      const divergent = node('p',null,'muted',placeCell);
      property.values.forEach((value,index) => cell(row,'').append(numberField(value,group(property.address,model.labels[index]),1e10,amount => change('values',amount,index))));
      const average = moneyButton(cell(row,''),group(property.address,'Como calcular a média'),() => {
        const values = property.values.filter(Number.isFinite);
        if (!values.length) return 'Informe ao menos uma avaliação para calcular a média.';
        return '(' + values.map(value => money(value * 100)).join(' + ') + ') ÷ ' + values.length + ' = ' + money(current().gross) + '.';
      },'Média das avaliações · ' + property.address);
      const condition = selectField(model.conditions,property.condition,group(property.address,'Condição do imóvel'),value => change('condition',value),true);
      cell(row,'').append(condition);
      const search = Workbook.normalize(property.address + ' ' + property.incumbent);
      views.set(property.key,{row,wish,status,divergent,average,condition,property,search});
    }
    tableRows.replaceChildren(fragment);
    byId('results').hidden = false;
    byId('export').hidden = false;
    byId('print').hidden = false;
  }

  function matches(view, filter, query) {
    return view.search.includes(query) && (filter === 'all' || filter === view.row.dataset.status
      || (filter === 'divergent' && view.property.divergent.length > 0));
  }

  function showCount() {
    const text = visible + ' de ' + views.size + ' imóveis.';
    const count = byId('row-count');
    if (count.textContent !== text) count.textContent = text;
  }

  function filterRows(filter, query) {
    visible = 0;
    for (const view of views.values()) {
      const shown = matches(view,filter,query);
      if (view.row.hidden === shown) view.row.hidden = !shown;
      visible += Number(shown);
    }
    showCount();
  }

  function refresh(model,summary,filter,query,changedKey) {
    [summary.gross,summary.grossQuota,...summary.totals].forEach((value,i) => setMoney(headline[i],value));
    const counters = {...summary.counters,below:0};
    const fresh = model.heirs.map((name,index) => {
      const row = make('tr');
      cell(row,name);
      cell(row,summary.counts[index] + ' imóvel(is)');
      cell(row,money(summary.totals[index]));
      const balance = summary.balances[index];
      const below = balance <= -0.5;
      if (below) counters.below++;
      const td = cell(row,'');
      td.append(make('span',money(balance) + (below ? ' · Abaixo da cota' : ''),below ? 'badge danger' : ''));
      return row;
    });
    byId('shares').replaceChildren(...fresh);
    const updateRow = view => {
      const property = view.property;
      const item = summary.properties.get(property.key);
      view.row.dataset.status = item.status;
      renderWishes(view.wish,property,model.heirs);
      view.status.textContent = item.status === 'disputed' ? item.count + ' interessados' : item.status === 'unassigned' ? 'Sem interessados' : '';
      view.status.className = 'badge ' + (item.status === 'disputed' ? 'danger' : 'warn');
      view.status.hidden = item.status === 'single';
      view.divergent.textContent = property.divergent.length ? 'Conferir: ' + property.divergent.join(', ') : '';
      setMoney(view.average,item.gross);
      view.condition.className = 'field condition-select condition-' + Workbook.normalize(property.condition);
    };
    if (changedKey) {
      const view = views.get(changedKey);
      updateRow(view);
      const show = matches(view,filter,query);
      if (view.row.hidden === show) {
        view.row.hidden = !show;
        visible += show ? 1 : -1;
      }
      showCount();
    } else {
      for (const view of views.values()) updateRow(view);
      filterRows(filter,query);
    }
    if (changedKey === activeKey) renderCurrentDetails?.();
    for (const [key,value] of Object.entries(counters)) byId(key).textContent = value;
    byId('distribution-note').textContent = 'Monte-mor líquido: ' + money(summary.net) + '. Cota líquida por herdeiro: ' + money(summary.quota) + '. '
      + 'Sem interessados, divida entre todos. Em disputa, a simulação divide entre os interessados.'
      + (counters.divergent ? ' Confira as divergências. Avaliações conflitantes usam o primeiro arquivo até revisão.' : '');
  }

  function message(text,error = false) {
    const paragraph = byId('message');
    paragraph.textContent = text;
    paragraph.hidden = !text;
    paragraph.classList.toggle('error',error);
  }

  function chosen(files) {
    byId('file-count').textContent = files.length ? files.length + ' arquivo(s) selecionado(s)' : 'Nenhum arquivo selecionado';
    byId('file-list').replaceChildren(...files.map(file => make('li',file.name)));
    byId('file-list').hidden = !files.length;
  }

  return {byId, render, refresh, filterRows, message, chosen};
})();
