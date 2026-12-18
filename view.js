'use strict';

const InheritanceView = (() => {
  const SVG_NS = 'http://www.w3.org/2000/svg';
  const byId = id => document.getElementById(id);
  const moneyFormatter = new Intl.NumberFormat('pt-BR', {style:'currency', currency:'BRL'});
  const compactFormatter = new Intl.NumberFormat('pt-BR', {maximumFractionDigits:1});
  const decimalFormatter = new Intl.NumberFormat('pt-BR', {minimumFractionDigits:2, maximumFractionDigits:2});
  const percentFormatter = new Intl.NumberFormat('pt-BR', {minimumFractionDigits:1, maximumFractionDigits:1});

  const money = cents => cents == null ? '—' : moneyFormatter.format(cents / 100);
  const signedMoney = cents => {
    if (cents == null) return '—';
    const abs = moneyFormatter.format(Math.abs(cents) / 100);
    return cents < 0 ? '−' + abs : '+' + abs;
  };
  const compactSigned = cents => {
    if (cents == null) return '—';
    const reais = Math.abs(cents) / 100;
    const sign = cents < 0 ? '−' : cents > 0 ? '+' : '';
    if (reais >= 1e6) return sign + 'R$ ' + compactFormatter.format(reais / 1e6) + 'M';
    if (reais >= 1e3) return sign + 'R$ ' + compactFormatter.format(reais / 1e3) + 'k';
    return sign + moneyFormatter.format(reais);
  };

  const make = (tag, value, className) => {
    const element = document.createElement(tag);
    if (value != null) element.textContent = value;
    if (className) element.className = className;
    return element;
  };
  const svgEl = (tag, attrs = {}) => {
    const element = document.createElementNS(SVG_NS, tag);
    for (const [key, value] of Object.entries(attrs)) element.setAttribute(key, String(value));
    return element;
  };
  const group = (address, label) => label + ' · ' + address;
  const node = (tag, value, classes, parent) => {
    const item = make(tag, value, classes);
    parent?.append(item);
    return item;
  };
  const action = (label, className, handler, parent) => {
    const item = node('button',label,className,parent);
    item.type = 'button';
    item.addEventListener('click',handler);
    return item;
  };
  const picture = (url, alt, className) => {
    const img = make('img',null,className);
    img.src = url;
    img.alt = alt;
    img.decoding = 'async';
    return img;
  };

  const CONDITION_COLORS = {
    excelente: '#1c6b45',
    bom: '#2b5f9e',
    regular: '#c28518',
    ruim: '#b53a46',
    critico: '#881927',
    'sem-condicao': '#8a9690'
  };

  const sheetScroll = byId('sheet-scroll');
  const head = byId('head');
  const tbody = byId('rows');
  const tooltip = byId('tip');
  const photoDialog = byId('photo-dialog');
  const detailDialog = byId('detail-dialog');

  const menu = make('div', null, 'wish-menu');
  menu.id = 'interest-options';
  menu.popover = 'auto';
  document.body.append(menu);

  const views = new Map();
  let visible = 0;
  let zoom = 100;
  let hoverAnchor;
  let hideTimer;
  let menuAnchor;
  let activeKey;
  let renderCurrentDetails;
  let activeGetSummary;
  let activeModel;
  let activeSelectFilter;
  let activeSelectCondition;
  let currentConditionFilter = '';
  let divisionHidden = false;

  function formatSharePercent(count) {
    if (!count || count <= 1) return '100%';
    const pct = 100 / count;
    if (Number.isInteger(pct)) return pct + '%';
    const rounded1 = Math.round(pct * 10) / 10;
    if (Math.abs(pct - rounded1) < 0.001) return rounded1.toLocaleString('pt-BR', {maximumFractionDigits: 1}) + '%';
    return pct.toLocaleString('pt-BR', {minimumFractionDigits: 1, maximumFractionDigits: 2}) + '%';
  }

  function syncDivisionVisibility() {
    const heirSection = byId('heir-calc-section');
    const devSection = byId('deviation-section');
    const chartsRow = byId('top-charts-row');
    const hideBtn = byId('toggle-heir-division');
    const showBtn = byId('show-heir-division');
    const divisor = activeModel?.heirs?.length || 5;
    if (heirSection) heirSection.hidden = divisionHidden;
    if (devSection) devSection.hidden = divisionHidden;
    if (chartsRow) chartsRow.classList.toggle('two-cols', divisionHidden);
    if (hideBtn) {
      hideBtn.setAttribute('aria-pressed', String(divisionHidden));
      hideBtn.textContent = 'Ocultar cálculo 1/' + divisor;
    }
    if (showBtn) {
      showBtn.hidden = !divisionHidden;
      showBtn.textContent = 'Mostrar cálculo 1/' + divisor;
    }
  }

  byId('toggle-heir-division')?.addEventListener('click', () => {
    divisionHidden = true;
    syncDivisionVisibility();
  });

  byId('show-heir-division')?.addEventListener('click', () => {
    divisionHidden = false;
    syncDivisionVisibility();
  });

  byId('req-conditions')?.addEventListener('click', () => {
    if (!activeGetSummary) return;
    const req = activeGetSummary().requirements;
    if (!req.allConditionsFilled) {
      activeSelectFilter?.('unconditioned', true);
    } else {
      document.querySelector('.inventory-section')?.scrollIntoView({behavior: 'smooth', block: 'nearest'});
    }
  });

  byId('req-critical')?.addEventListener('click', () => {
    if (!activeGetSummary) return;
    const req = activeGetSummary().requirements;
    if (req.criticalTotal > 0) {
      activeSelectCondition?.('critico', true);
    } else {
      showDetails('Requerimento · Imóvel Crítico', [
        make('p', 'Marque ao menos um imóvel com a condição "Crítico" na coluna Condição e selecione um ou mais herdeiros em Desejo para cumprir este requerimento.', 'detail-values')
      ]);
    }
  });

  function place(popup, source) {
    const target = source.getBoundingClientRect();
    const width = popup.offsetWidth || 240;
    const height = popup.offsetHeight || 260;
    const x = Math.max(8, Math.min(target.left, window.innerWidth - width - 8));
    const fitsBelow = target.bottom + height + 8 <= window.innerHeight;
    const preferredY = fitsBelow ? target.bottom + 4 : target.top - height - 4;
    const y = Math.max(8, Math.min(preferredY, window.innerHeight - height - 8));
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

  function closeMenu() {
    if (menu.matches(':popover-open')) menu.hidePopover();
  }

  menu.addEventListener('toggle', event => {
    if (event.newState !== 'closed' || !menuAnchor) return;
    const anchor = menuAnchor;
    menuAnchor = undefined;
    anchor.setAttribute('aria-expanded', 'false');
    anchor.removeAttribute('aria-controls');
  });

  function openMenu(anchor, property, heirs, onChange) {
    const wasSame = menuAnchor === anchor && menu.matches(':popover-open');
    closeMenu();
    if (wasSame) return;
    hideTip();
    menuAnchor = anchor;
    anchor.setAttribute('aria-expanded', 'true');
    anchor.setAttribute('aria-controls', menu.id);

    const header = make('div', null, 'wish-menu-head');
    node('strong', 'Interessados', null, header);
    node('span', property.address, 'wish-menu-addr', header);

    const list = make('div', null, 'wish-menu-list');
    const boxes = heirs.map((name, index) => {
      const item = node('label', null, 'wish-option', list);
      const input = make('input');
      input.type = 'checkbox';
      input.value = name;
      input.checked = property.interests.includes(name);
      input.addEventListener('change', () => {
        const selected = boxes.filter(b => b.checked).map(b => b.value);
        onChange(selected);
      });
      item.append(input, make('span', null, 'heir-swatch tone' + index), make('span', name, 'wish-option-name'));
      return input;
    });

    const footer = make('div', null, 'wish-menu-actions');
    action('Deixar vazio', 'btn-text wish-clear-btn', () => {
      for (const box of boxes) box.checked = false;
      onChange([]);
    }, footer);
    action('Concluir', 'primary wish-done-btn', () => {
      closeMenu();
      anchor.focus();
    }, footer);

    menu.replaceChildren(header, list, footer);
    menu.showPopover();
    place(menu, anchor);
    boxes[0]?.focus();
  }

  function renderWishes(trigger, interests, heirs) {
    const content = make('span', null, 'wish-trigger-content');
    if (!interests.length) {
      node('span', 'Selecionar interessados…', 'wish-placeholder', content);
    } else {
      for (const name of interests) {
        const idx = heirs.indexOf(name);
        node('span', name, 'wish-chip' + (idx !== -1 ? ' tone' + idx : ''), content);
      }
    }
    const caret = make('span', '▾', 'wish-caret');
    caret.setAttribute('aria-hidden', 'true');
    trigger.replaceChildren(content, caret);
  }

  function showDetails(title, content, wide = false) {
    hideTip();
    closeMenu();
    detailDialog.classList.toggle('wide-dialog', wide);
    byId('detail-title').textContent = title;
    byId('detail-body').replaceChildren(...content);
    detailDialog.showModal();
  }

  function detailLine(label, value, extraClass) {
    const row = make('div', null, 'detail-row' + (extraClass ? ' ' + extraClass : ''));
    row.append(make('span', label), make('strong', value));
    return row;
  }

  function setZoom(value) {
    zoom = Math.min(300, Math.max(100, value));
    const img = byId('photo-large');
    const stage = photoDialog.querySelector('.photo-stage');
    const zoomed = zoom > 100;
    stage.classList.toggle('is-zoomed', zoomed);
    img.style.width = zoomed ? zoom + '%' : '';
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
  detailDialog.addEventListener('close',() => {
    detailDialog.classList.remove('wide-dialog');
    activeKey = undefined;
    renderCurrentDetails = undefined;
  });

  document.addEventListener('keydown',event => {
    if (event.key === 'Escape') hideTip();
  });
  window.addEventListener('resize',() => {
    hideTip();
    if (menuAnchor && menu.matches(':popover-open')) place(menu, menuAnchor);
  });
  sheetScroll?.addEventListener('scroll', () => {
    hideTip();
    closeMenu();
  }, {passive: true});

  function openPhoto(property, path) {
    hideTip();
    closeMenu();
    byId('photo-title').textContent = property.address;
    const img = byId('photo-large');
    img.alt = 'Foto do imóvel em ' + property.address;
    img.src = path;
    setZoom(100);
    photoDialog.showModal();
    photoDialog.querySelector('.photo-stage').scrollTo(0,0);
  }

  function openHeirBreakdown(heirIndex) {
    if (!activeModel || !activeGetSummary) return;
    const summary = activeGetSummary();
    const name = activeModel.heirs[heirIndex];
    const total = summary.totals[heirIndex];
    const balance = summary.balances[heirIndex];
    const state = summary.balanceStates[heirIndex];
    const isAbove = state === 'above';
    const box = make('div', null, 'detail-values');
    box.append(
      detailLine('Total simulado de ' + name, money(total)),
      detailLine('Cota média igualitária', money(summary.quota)),
      detailLine(
        isAbove ? 'Situação da cota (acima da média)' : 'Situação da cota',
        isAbove ? signedMoney(balance) + ' · Acima da média' : (balance < -50 ? signedMoney(balance) + ' · Regular' : 'Regular'),
        isAbove ? 'is-danger' : 'is-ok'
      )
    );
    const parcels = make('div', null, 'detail-values');
    let hasParcels = false;
    for (const property of activeModel.rows) {
      const calc = summary.properties.get(property.key);
      const part = calc.parts[heirIndex];
      if (!part) continue;
      hasParcels = true;
      const fracTag = property.fractionCount > 1 ? ' (' + formatSharePercent(property.fractionCount) + ')' : '';
      const reason = calc.count === 0 ? 'sem interessados (÷ ' + activeModel.heirs.length + ')'
        : calc.count > 1 ? 'em disputa · ' + formatSharePercent(calc.count) : 'exclusivo (100%)';
      parcels.append(detailLine(property.address + fracTag + ' · ' + reason, money(part)));
    }
    if (!hasParcels) parcels.append(make('p', 'Nenhuma parcela atribuída no momento.'));
    showDetails('Cálculo por herdeiro · ' + name, [box, parcels]);
  }

  function openChoiceBreakdown(heirIndex) {
    if (!activeModel || !activeGetSummary) return;
    const summary = activeGetSummary();
    const name = activeModel.heirs[heirIndex];
    const total = summary.choiceTotals[heirIndex];
    const balance = summary.choiceBalances[heirIndex];

    const chosenRows = [];
    let exclusiveCount = 0;
    let disputedCount = 0;
    for (const property of activeModel.rows) {
      if (!property.interests.includes(name)) continue;
      const calc = summary.properties.get(property.key);
      if (calc.count > 1) disputedCount++;
      else exclusiveCount++;
      chosenRows.push({property, calc, part: calc.choiceParts[heirIndex]});
    }

    const box = make('div', null, 'detail-values');
    const summaryCounts = chosenRows.length
      ? chosenRows.length + (chosenRows.length === 1 ? ' imóvel' : ' imóveis')
        + ' (' + exclusiveCount + (exclusiveCount === 1 ? ' exclusivo' : ' exclusivos')
        + (disputedCount ? ' · ' + disputedCount + ' em disputa' : '') + ')'
      : 'Nenhum imóvel escolhido';
    box.append(
      detailLine('Total escolhido por ' + name, money(total)),
      detailLine('Imóveis em Desejo', summaryCounts),
      detailLine('Cota média igualitária (1/' + activeModel.heirs.length + ')', money(summary.quota)),
      detailLine('Diferença para a cota média', signedMoney(balance))
    );

    if (!chosenRows.length) {
      showDetails('Escolhas · ' + name, [box, make('p', 'Nenhum imóvel escolhido por ' + name + ' no momento.', 'detail-subtitle')]);
      return;
    }

    const wrap = make('div', null, 'extra-table-wrap');
    const table = make('table', null, 'extra-data-table choice-breakdown-table');
    const thead = make('thead');
    const hrow = make('tr');
    for (const col of [
      {label: 'Imóvel', cls: ''},
      {label: 'Situação de escolha', cls: ''},
      {label: 'Condição', cls: ''},
      {label: 'Valor', cls: 'choice-col-val'}
    ]) {
      const th = node('th', col.label, col.cls, hrow);
      th.scope = 'col';
    }
    thead.append(hrow);

    const body = make('tbody');
    for (const {property, calc, part} of chosenRows) {
      const tr = make('tr');

      // Col 1: Imóvel
      const addrTd = make('td', null, 'choice-col-addr');
      const addrWrap = node('div', null, 'choice-addr-wrap', addrTd);
      node('span', property.address, 'choice-addr-name', addrWrap);
      if (property.fractionCount > 1) {
        node('span', formatSharePercent(property.fractionCount) + ' · Parte ' + property.fractionIndex + '/' + property.fractionCount, 'choice-addr-frac', addrWrap);
      }
      tr.append(addrTd);

      // Col 2: Situação de escolha (with exact equal split % on disputes)
      const statusTd = make('td', null, 'choice-col-status');
      if (calc.count > 1) {
        const pctLabel = formatSharePercent(calc.count);
        node('span', 'Em disputa · ' + calc.count + ' interessados (' + pctLabel + ')', 'choice-status is-disputed', statusTd);
        const others = property.interests.filter(h => h !== name);
        if (others.length) node('span', 'Com: ' + others.join(', '), 'choice-status-sub', statusTd);
      } else {
        node('span', 'Exclusivo (100%)', 'choice-status is-exclusive', statusTd);
      }
      tr.append(statusTd);

      // Col 3: Condição marcada
      const condTd = make('td', null, 'choice-col-cond');
      const condKey = InheritanceModel.conditionKey(property.condition);
      const isMissing = condKey === 'sem-condicao';
      const condLabel = isMissing ? 'Sem condição' : property.condition.trim();
      node('span', condLabel, 'choice-cond-tag ' + (isMissing ? 'condition-empty' : 'condition-' + condKey), condTd);
      tr.append(condTd);

      // Col 4: Valor (share + full net value if disputed)
      const valTd = make('td', null, 'choice-col-val mono');
      node('span', money(part), 'choice-val-main', valTd);
      if (calc.count > 1 && calc.net != null) {
        node('span', 'Total: ' + money(calc.net) + ' ÷ ' + calc.count, 'choice-val-sub', valTd);
      }
      tr.append(valTd);

      body.append(tr);
    }

    table.append(thead, body);
    wrap.append(table);
    showDetails('Escolhas · ' + name, [box, wrap], true);
  }

  byId('metric-gross')?.addEventListener('click', () => {
    if (!activeGetSummary) return;
    const s = activeGetSummary();
    showDetails('Monte-mor bruto', [make('p', 'Soma das médias das avaliações de todos os imóveis antes de depreciações: ' + money(s.gross) + '.', 'detail-values')]);
  });
  byId('metric-net')?.addEventListener('click', () => {
    if (!activeGetSummary) return;
    const s = activeGetSummary();
    showDetails('Monte-mor líquido', [make('p', 'Soma dos valores líquidos após descontos de depreciação: ' + money(s.net) + '. Diferença para o bruto: ' + money(s.gross - s.net) + '.', 'detail-values')]);
  });
  byId('metric-quota')?.addEventListener('click', () => {
    if (!activeGetSummary || !activeModel) return;
    const s = activeGetSummary();
    showDetails('Cota média por herdeiro', [make('p', money(s.net) + ' ÷ ' + activeModel.heirs.length + ' herdeiros = ' + money(s.quota) + ' por pessoa. Apenas herdeiros acima dessa média ficam destacados em vermelho; quem está na média ou abaixo é considerado regular.', 'detail-values')]);
  });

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
      const numeric = Number(parsed);
      if (raw === '') { input.setCustomValidity(''); update(null); return; }
      if (!/^\d+(?:\.\d{1,2})?$/.test(parsed) || numeric > max) {
        input.setCustomValidity(max === 100 ? 'Informe uma porcentagem entre 0 e 100.' : 'Informe um valor positivo com até dois centavos.');
        return;
      }
      input.setCustomValidity('');
      update(numeric);
    });
    return input;
  }

  function selectField(values, current, label, onChange, blank = false) {
    const select = make('select',null,'field');
    select.setAttribute('aria-label',label);
    if (blank) select.add(new Option('Selecionar',''));
    for (const value of new Set(current ? [...values,current] : values)) select.add(new Option(value,value));
    select.value = current;
    select.addEventListener('change',() => onChange(select.value));
    return select;
  }

  function openExtraDataOverview() {
    if (!activeModel) return;
    const cols = activeModel.extraColumns || [];
    const intro = make('p', activeModel.rows.length + ' imóveis consolidados de ' + (activeModel.sources?.length || 1) + ' aba(s) importada(s).', 'detail-subtitle');
    const wrap = make('div', null, 'extra-table-wrap');
    const table = make('table', null, 'extra-data-table');
    const thead = make('thead');
    const hrow = make('tr');
    for (const label of ['Imóvel', 'Origem', ...cols]) {
      const th = node('th', label, null, hrow);
      th.scope = 'col';
    }
    thead.append(hrow);
    const body = make('tbody');
    for (const property of activeModel.rows) {
      const tr = make('tr');
      node('td', property.address, 'extra-cell-addr', tr);
      node('td', (property.sources || []).join(', ') || '—', 'extra-cell-src', tr);
      for (const col of cols) {
        node('td', property.extraFields?.[col] || '—', null, tr);
      }
      body.append(tr);
    }
    table.append(thead, body);
    wrap.append(table);
    showDetails('Todos os dados extraídos das planilhas', [intro, wrap], true);
  }

  function buildHorizontalComparison(property, onApply) {
    if (!activeModel) return null;
    const diff = InheritanceModel.buildProposalDiffs(activeModel, property);
    if (diff.sources.length < 2 || !diff.fields.length) return null;

    const section = make('section', null, 'compare-section');
    const headRow = make('div', null, 'compare-head');
    const titleText = property.divergent.length
      ? 'Comparação horizontal das planilhas unidas · Conflito em ' + property.divergent.join(', ')
      : 'Comparação horizontal das planilhas unidas (' + diff.sources.length + ')';
    node('h3', titleText, 'detail-section-title' + (property.divergent.length ? ' is-warn' : ''), headRow);
    section.append(headRow);

    const wrap = make('div', null, 'compare-scroll');
    const table = make('table', null, 'compare-table');
    const thead = make('thead');
    const htr = make('tr');
    const fieldTh = node('th', 'Campo', 'compare-col-field', htr);
    fieldTh.scope = 'col';
    diff.sources.forEach((src, idx) => {
      const th = make('th', null, 'compare-col-source');
      th.scope = 'col';
      node('span', 'Planilha ' + (idx + 1), 'compare-src-tag', th);
      node('span', src.label, 'compare-src-name', th);
      htr.append(th);
    });
    const diffTh = node('th', 'Diferença', 'compare-col-diff', htr);
    diffTh.scope = 'col';
    thead.append(htr);

    const tbodyEl = make('tbody');
    const formatCellVal = (item, raw) => {
      if (item.type === 'money') return raw == null ? '—' : money(raw * 100);
      if (item.type === 'percent') return raw == null ? '—' : decimalFormatter.format(raw) + '%';
      return raw || '—';
    };

    for (const item of diff.fields) {
      const tr = make('tr', null, item.isConflict ? 'compare-row-conflict' : (item.isDiff ? 'compare-row-diff' : ''));
      const labelTh = node('th', item.label, 'compare-field-name', tr);
      labelTh.scope = 'row';

      item.values.forEach((val, idx) => {
        const td = make('td', null, 'compare-val-cell' + (item.type === 'money' || item.type === 'percent' ? ' mono' : ''));
        const valWrap = node('div', null, 'compare-val-wrap', td);
        node('span', formatCellVal(item, val), 'compare-val-text', valWrap);
        if (onApply && item.isConflict && item.field) {
          const candidate = item.rawValues ? item.rawValues[idx] : val;
          const isValidCandidate = candidate != null && candidate !== '';
          const isCurrent = candidate === item.currentValue;
          if (isValidCandidate) {
            if (isCurrent) {
              node('span', 'Em uso', 'compare-active-tag', valWrap);
            } else {
              const useBtn = action('Usar', 'compare-use-btn', () => {
                onApply(item.field, candidate, item.slotIndex);
              }, valWrap);
              useBtn.setAttribute('aria-label', 'Usar ' + formatCellVal(item, val) + ' em ' + item.label);
            }
          }
        }
        tr.append(td);
      });

      const diffTd = make('td', null, 'compare-diff-cell' + (item.isConflict ? ' is-conflict' : ''));
      if (item.isConflict && item.type === 'money' && item.delta > 0) {
        diffTd.classList.add('mono');
        diffTd.textContent = 'Δ ' + money(item.delta * 100);
      } else if (item.isConflict && item.type === 'percent' && item.delta > 0) {
        diffTd.classList.add('mono');
        diffTd.textContent = 'Δ ' + decimalFormatter.format(item.delta) + '%';
      } else if (item.summary === 'average-diff' && item.delta > 0) {
        diffTd.classList.add('mono');
        diffTd.textContent = 'Δ ' + money(item.delta * 100);
      } else {
        diffTd.textContent = item.summary === 'conflict' ? 'Divergente' : item.summary;
      }
      tr.append(diffTd);
      tbodyEl.append(tr);
    }

    table.append(thead, tbodyEl);
    wrap.append(table);
    section.append(wrap);
    return section;
  }

  let activeEditCallback;

  function openConflictsOverview() {
    if (!activeModel) return;
    const conflicted = activeModel.rows.filter(row => row.divergent.length > 0);
    if (!conflicted.length) {
      showDetails('Conflitos entre planilhas', [make('p', 'Nenhum conflito pendente no momento.', 'detail-subtitle')]);
      return;
    }
    const intro = make(
      'p',
      conflicted.length + (conflicted.length === 1 ? ' imóvel possui' : ' imóveis possuem')
        + ' dados divergentes entre as planilhas unidas. Compare lado a lado e clique em "Usar" se quiser trocar o valor aplicado.',
      'detail-subtitle'
    );
    const list = make('div', null, 'conflicts-overview-list');
    for (const property of conflicted) {
      const card = make('div', null, 'conflict-overview-card');
      const cardHead = make('div', null, 'conflict-card-head');
      node('h3', property.address, 'conflict-card-title', cardHead);
      node('span', 'Conflito: ' + property.divergent.join(', '), 'conflict-card-tag', cardHead);
      card.append(cardHead);
      const comp = buildHorizontalComparison(property, (field, value, slotIndex) => {
        activeEditCallback?.(property.key, field, value, slotIndex);
        openConflictsOverview();
      });
      if (comp) card.append(comp);
      list.append(card);
    }
    showDetails('Conflitos entre planilhas (' + conflicted.length + ')', [intro, list], true);
  }

  byId('extra-data-btn')?.addEventListener('click', openExtraDataOverview);
  byId('conflicts-btn')?.addEventListener('click', openConflictsOverview);

  function rowDetail(property, calculation, edit, focusComparison = false) {
    const compareContainer = make('div', null, 'detail-compare-host');
    const renderComparison = () => {
      const comp = buildHorizontalComparison(property, (field, value, slotIndex) => {
        edit(field, value, slotIndex);
      });
      if (comp) compareContainer.replaceChildren(comp);
      else compareContainer.replaceChildren();
    };

    const grid = make('div',null,'detail-grid');
    const occupancy = node('label','Ocupação do imóvel',null,grid);
    occupancy.append(selectField(['Ocupado','Desocupado','A confirmar'],property.occupancy,'Ocupação do imóvel',value => edit('occupancy',value)));
    const depreciation = node('label','Depreciação (%)',null,grid);
    depreciation.append(numberField(property.depreciation,'Depreciação (%)',100,value => edit('depreciation',value)));
    const valueBox = make('div',null,'detail-values');
    const hasDiff = (property.proposals?.length || 0) > 1
      && InheritanceModel.buildProposalDiffs(activeModel, property).fields.length > 0;
    const sections = hasDiff && (focusComparison || property.divergent.length > 0)
      ? [compareContainer, valueBox, grid]
      : (hasDiff ? [grid, valueBox, compareContainer] : [grid, valueBox]);

    const extraEntries = Object.entries(property.extraFields || {});
    if (extraEntries.length || (property.sources && property.sources.length)) {
      const extraBox = make('div', null, 'detail-values detail-extras');
      node('h3', 'Dados extraídos da planilha', 'detail-section-title', extraBox);
      if (property.sources?.length) {
        extraBox.append(detailLine('Origem', property.sources.join(', ')));
      }
      for (const [label, value] of extraEntries) {
        extraBox.append(detailLine(label, value));
      }
      sections.push(extraBox);
    }

    renderCurrentDetails = () => {
      const current = calculation();
      const avgLabel = property.summedAverages
        ? 'Avaliação média somada (' + property.summedAverages.length + ' registros)'
        : (Number.isFinite(property.lockedAverage) ? 'Avaliação média da planilha' : 'Média das avaliações');
      valueBox.replaceChildren(
        detailLine(avgLabel, money(current.gross)),
        detailLine('Desconto por depreciação', money(current.gross == null ? null : Math.round(current.gross) - current.net)),
        detailLine('Valor líquido', money(current.net)),
        ...current.parts.flatMap((amount,index) => amount ? [detailLine('Parcela · ' + current.people[index], money(amount))] : [])
      );
      if (hasDiff) renderComparison();
    };
    activeKey = property.key;
    renderCurrentDetails();
    showDetails(property.address, sections, hasDiff);
  }

  function renderChoiceChart(model, summary) {
    const container = byId('choice-chart');
    if (!container) return;
    const divisorEl = byId('choice-divisor-label');
    if (divisorEl) divisorEl.textContent = String(model.heirs.length);
    const totalEl = byId('choice-total-label');
    if (totalEl) totalEl.textContent = money(summary.choiceTotalSum);
    const quotaEl = byId('choice-quota-label');
    if (quotaEl) quotaEl.textContent = money(summary.quota);

    const maxVal = Math.max(summary.quota * 1.15, ...summary.choiceTotals, 1);
    const quotaPct = Math.min(96, Math.max(4, (summary.quota / maxVal) * 100));

    const fragment = document.createDocumentFragment();
    model.heirs.forEach((name, index) => {
      const total = summary.choiceTotals[index];
      const balance = summary.choiceBalances[index];
      const barPct = Math.min(100, Math.max(0, (total / maxVal) * 100));
      const sharePct = summary.choiceTotalSum > 0 ? (total / summary.choiceTotalSum) * 100 : 0;

      const card = make('button', null, 'heir-card heir-card-choice');
      card.type = 'button';
      card.setAttribute('aria-label', 'Ver imóveis escolhidos por ' + name + ': ' + money(total));
      card.addEventListener('click', () => openChoiceBreakdown(index));

      const top = node('div', null, 'heir-card-top', card);
      const identity = node('div', null, 'heir-identity', top);
      node('span', null, 'heir-swatch tone' + (index % 5), identity);
      node('span', name, 'heir-name', identity);
      node('span', summary.counts[index] + (summary.counts[index] === 1 ? ' escolha' : ' escolhas'), 'heir-count mono', top);

      node('span', money(total), 'heir-total mono val-choice', card);

      const svg = svgEl('svg', {
        class: 'heir-bar-svg',
        viewBox: '0 0 220 12',
        preserveAspectRatio: 'none',
        'aria-hidden': 'true'
      });
      svg.append(svgEl('rect', {x: 0, y: 2.5, width: 220, height: 7, rx: 2, class: 'bar-track'}));
      const fillWidth = Math.max(total > 0 ? 3 : 0, (barPct / 100) * 220);
      svg.append(svgEl('rect', {
        x: 0,
        y: 2.5,
        width: fillWidth.toFixed(1),
        height: 7,
        rx: 2,
        class: 'bar-fill bar-choice'
      }));
      const qx = ((quotaPct / 100) * 220).toFixed(1);
      svg.append(svgEl('line', {x1: qx, y1: 0, x2: qx, y2: 12, class: 'bar-quota-line'}));
      card.append(svg);

      const bottom = node('div', null, 'heir-card-bottom', card);
      const deltaLabel = total === 0
        ? 'Sem escolhas'
        : signedMoney(balance) + ' vs cota';
      node('span', deltaLabel, 'heir-delta mono val-choice', bottom);
      node('span', percentFormatter.format(sharePct) + '%', 'heir-share mono', bottom);

      fragment.append(card);
    });

    container.replaceChildren(fragment);
  }

  function renderHeirChart(model, summary) {
    const container = byId('heir-chart');
    if (!container) return;
    const divLabel = byId('heir-divisor-label');
    if (divLabel) divLabel.textContent = String(model.heirs.length);
    const divCaption = byId('heir-divisor-caption');
    if (divCaption) divCaption.textContent = String(model.heirs.length);
    byId('rail-quota-label').textContent = money(summary.quota);
    const maxVal = Math.max(summary.quota * 1.15, ...summary.totals, 1);
    const quotaPct = Math.min(96, Math.max(4, (summary.quota / maxVal) * 100));

    const fragment = document.createDocumentFragment();
    model.heirs.forEach((name, index) => {
      const total = summary.totals[index];
      const balance = summary.balances[index];
      const state = summary.balanceStates[index];
      const isAbove = state === 'above';
      const barPct = Math.min(100, Math.max(0, (total / maxVal) * 100));
      const sharePct = summary.net > 0 ? (total / summary.net) * 100 : 0;

      const card = make('button', null, 'heir-card heir-card-division' + (isAbove ? ' is-off-average' : ' is-balanced'));
      card.type = 'button';
      card.setAttribute('aria-label', 'Ver detalhes do cálculo de ' + name + ': ' + money(total));
      card.addEventListener('click', () => openHeirBreakdown(index));

      const top = node('div', null, 'heir-card-top', card);
      const identity = node('div', null, 'heir-identity', top);
      node('span', null, 'heir-swatch tone' + (index % 5), identity);
      node('span', name, 'heir-name', identity);
      node('span', summary.counts[index] + (summary.counts[index] === 1 ? ' bem' : ' bens'), 'heir-count mono', top);

      const amount = node('span', money(total), 'heir-total mono val-heir-green', card);
      amount.dataset.balanceState = state;

      const svg = svgEl('svg', {
        class: 'heir-bar-svg',
        viewBox: '0 0 220 12',
        preserveAspectRatio: 'none',
        'aria-hidden': 'true'
      });
      svg.append(svgEl('rect', {x: 0, y: 2.5, width: 220, height: 7, rx: 2, class: 'bar-track'}));
      const fillWidth = Math.max(total > 0 ? 3 : 0, (barPct / 100) * 220);
      svg.append(svgEl('rect', {
        x: 0,
        y: 2.5,
        width: fillWidth.toFixed(1),
        height: 7,
        rx: 2,
        class: 'bar-fill bar-heir-green'
      }));
      const qx = ((quotaPct / 100) * 220).toFixed(1);
      svg.append(svgEl('line', {x1: qx, y1: 0, x2: qx, y2: 12, class: 'bar-quota-line'}));
      card.append(svg);

      const bottom = node('div', null, 'heir-card-bottom', card);
      const deltaLabel = isAbove
        ? signedMoney(balance) + ' · Acima'
        : (balance < -50 ? signedMoney(balance) + ' · Regular' : 'Regular');
      node('span', deltaLabel, 'heir-delta mono ' + (isAbove ? 'val-danger' : 'val-heir-green'), bottom);
      node('span', percentFormatter.format(sharePct) + '%', 'heir-share mono', bottom);

      fragment.append(card);
    });

    container.replaceChildren(fragment);
  }

  function renderDeviationChart(model, summary) {
    const container = byId('deviation-chart');
    if (!container) return;
    const maxAbs = Math.max(...summary.balances.map(Math.abs), 1);

    const fragment = document.createDocumentFragment();

    const header = make('div', null, 'dev-axis-labels');
    node('span', '← Regular', 'dev-axis-left', header);
    node('span', 'Média', 'dev-axis-center', header);
    node('span', 'Acima →', 'dev-axis-right', header);
    fragment.append(header);

    model.heirs.forEach((name, index) => {
      const balance = summary.balances[index];
      const state = summary.balanceStates[index];
      const isAbove = state === 'above';

      const row = make('div', null, 'dev-row');
      node('span', name, 'dev-name', row);

      const svg = svgEl('svg', {
        class: 'dev-svg',
        viewBox: '0 0 180 14',
        preserveAspectRatio: 'none',
        'aria-hidden': 'true'
      });
      svg.append(svgEl('rect', {x: 0, y: 4, width: 180, height: 6, rx: 2, class: 'bar-track'}));
      svg.append(svgEl('line', {x1: 90, y1: 0, x2: 90, y2: 14, class: 'dev-zero-line'}));

      if (Math.abs(balance) > 50) {
        const len = Math.max(4, (Math.abs(balance) / maxAbs) * 86);
        const x = balance < 0 ? 90 - len : 90;
        svg.append(svgEl('rect', {
          x: x.toFixed(1),
          y: 3,
          width: len.toFixed(1),
          height: 8,
          rx: 2,
          class: isAbove ? 'bar-off' : 'bar-heir-green'
        }));
      } else {
        svg.append(svgEl('circle', {cx: 90, cy: 7, r: 3.5, class: 'bar-heir-green'}));
      }
      row.append(svg);

      const valText = isAbove
        ? compactSigned(balance)
        : (balance < -50 ? compactSigned(balance) : 'Regular');
      node('span', valText, 'dev-val mono ' + (isAbove ? 'val-danger' : 'val-heir-green'), row);
      fragment.append(row);
    });

    container.replaceChildren(fragment);
  }

  function renderStatusChart(summary) {
    const container = byId('status-chart');
    if (!container) return;
    const totalCount = summary.counters.all || 1;
    const items = [
      {key: 'single', filter: 'all', label: 'Definidos (1 interessado)', cls: 'seg-single', ...summary.statusBreakdown.single},
      {key: 'disputed', filter: 'disputed', label: 'Em disputa', cls: 'seg-disputed', ...summary.statusBreakdown.disputed},
      {key: 'unassigned', filter: 'unassigned', label: 'Sem interessados', cls: 'seg-unassigned', ...summary.statusBreakdown.unassigned}
    ];

    const svg = svgEl('svg', {
      class: 'stacked-bar-svg',
      viewBox: '0 0 320 12',
      preserveAspectRatio: 'none',
      role: 'img',
      'aria-label': 'Distribuição dos imóveis por situação'
    });
    svg.append(svgEl('rect', {x: 0, y: 0, width: 320, height: 12, rx: 3, class: 'bar-track'}));
    let cursor = 0;
    for (const item of items) {
      if (!item.count) continue;
      const width = (item.count / totalCount) * 320;
      svg.append(svgEl('rect', {
        x: cursor.toFixed(1),
        y: 0,
        width: Math.max(2, width).toFixed(1),
        height: 12,
        class: item.cls
      }));
      cursor += width;
    }

    const list = make('div', null, 'chart-legend');
    for (const item of items) {
      const row = make('button', null, 'legend-row');
      row.type = 'button';
      row.addEventListener('click', () => activeSelectFilter?.(item.filter));
      const left = node('span', null, 'legend-label-wrap', row);
      node('span', null, 'legend-dot ' + item.cls, left);
      node('span', item.label, 'legend-name', left);
      const right = node('span', null, 'legend-values mono', row);
      node('span', item.count + (item.count === 1 ? ' bem' : ' bens'), 'legend-count', right);
      node('span', money(item.net), 'legend-money', right);
      list.append(row);
    }

    container.replaceChildren(svg, list);
  }

  function conditionColor(item) {
    if (item.key === 'sem-condicao') return item.count > 0 ? '#c78a1b' : CONDITION_COLORS['sem-condicao'];
    return CONDITION_COLORS[item.key] || CONDITION_COLORS['sem-condicao'];
  }

  function renderConditionChart(summary, activeCondition = currentConditionFilter) {
    const container = byId('condition-chart');
    if (!container) return;
    const layout = make('div', null, 'donut-layout');

    const size = 104;
    const radius = 38;
    const circumference = 2 * Math.PI * radius;
    const svg = svgEl('svg', {
      class: 'donut-svg',
      viewBox: '0 0 ' + size + ' ' + size,
      width: size,
      height: size,
      role: 'img',
      'aria-label': 'Proporção do valor líquido por condição do imóvel'
    });
    svg.append(svgEl('circle', {
      cx: size / 2,
      cy: size / 2,
      r: radius,
      fill: 'none',
      stroke: '#e6ebe7',
      'stroke-width': 13
    }));

    let offset = 0;
    for (const item of summary.conditionBreakdown) {
      const fraction = summary.net > 0 ? item.share : (summary.counters.all > 0 ? item.count / summary.counters.all : 0);
      if (fraction <= 0) continue;
      const dash = fraction * circumference;
      const color = conditionColor(item);
      svg.append(svgEl('circle', {
        cx: size / 2,
        cy: size / 2,
        r: radius,
        fill: 'none',
        stroke: color,
        'stroke-width': 13,
        'stroke-dasharray': dash.toFixed(2) + ' ' + (circumference - dash).toFixed(2),
        'stroke-dashoffset': (-offset).toFixed(2),
        transform: 'rotate(-90 ' + (size / 2) + ' ' + (size / 2) + ')'
      }));
      offset += dash;
    }

    const centerCount = svgEl('text', {x: size / 2, y: size / 2 - 2, 'text-anchor': 'middle', class: 'donut-center-num'});
    centerCount.textContent = String(summary.counters.all);
    const centerSub = svgEl('text', {x: size / 2, y: size / 2 + 12, 'text-anchor': 'middle', class: 'donut-center-sub'});
    centerSub.textContent = summary.counters.all === 1 ? 'imóvel' : 'imóveis';
    svg.append(centerCount, centerSub);

    const legend = make('div', null, 'donut-legend');
    for (const item of summary.conditionBreakdown) {
      const isSelected = activeCondition === item.key;
      const isUncond = item.key === 'sem-condicao';
      const rowClasses = 'donut-row'
        + (isUncond ? ' is-unconditioned' : '')
        + (isUncond && item.count > 0 ? ' has-pending' : '');
      const row = make('button', null, rowClasses);
      row.type = 'button';
      row.setAttribute('aria-pressed', String(isSelected));
      row.title = isSelected ? 'Remover filtro de condição' : 'Filtrar imóveis: ' + item.label;
      row.addEventListener('click', () => activeSelectCondition?.(item.key, true));

      const left = node('span', null, 'legend-label-wrap', row);
      const dot = make('span', null, 'legend-dot');
      dot.style.backgroundColor = conditionColor(item);
      left.append(dot, make('span', item.label, 'legend-name'));

      const right = node('span', null, 'donut-right mono', row);
      node('span', item.count + (item.count === 1 ? ' bem' : ' bens'), 'donut-count', right);
      node('span', percentFormatter.format(item.share * 100) + '%', 'donut-pct', right);
      node('span', money(item.net), 'legend-money', right);
      legend.append(row);
    }

    layout.append(svg, legend);
    container.replaceChildren(layout);
  }

  function syncConditionFilterUi(summary, conditionFilter, filter = 'all') {
    const effectiveCondition = conditionFilter || (filter === 'unconditioned' ? 'sem-condicao' : '');
    renderConditionChart(summary, effectiveCondition);
    const clearBtn = byId('condition-filter-clear');
    if (!clearBtn) return;
    if (conditionFilter) {
      const entry = summary.conditionBreakdown.find(item => item.key === conditionFilter);
      clearBtn.textContent = 'Condição: ' + (entry?.label || conditionFilter) + ' ×';
      clearBtn.hidden = false;
    } else {
      clearBtn.hidden = true;
    }
  }

  function render(model, getSummary, edit, selectFilter, selectCondition) {
    activeModel = model;
    activeGetSummary = getSummary;
    activeEditCallback = edit;
    activeSelectFilter = selectFilter;
    activeSelectCondition = selectCondition;
    currentConditionFilter = '';
    closeMenu();
    views.clear();
    visible = 0;

    // Clean Editorial Table Header (no Excel column letters or row indices)
    const headerRow = make('tr');
    const columns = [
      {label: 'Imagem', cls: 'th-photo'},
      {label: 'Imóvel', cls: 'th-address'},
      {label: 'Desejo', cls: 'th-wish'},
      {label: model.labels[0] || 'Avaliação 1', cls: 'th-num'},
      {label: model.labels[1] || 'Avaliação 2', cls: 'th-num'},
      {label: model.labels[2] || 'Avaliação 3', cls: 'th-num'},
      {label: 'Média', cls: 'th-num'},
      {label: 'Condição', cls: 'th-cond'}
    ];
    for (const col of columns) {
      const th = node('th', col.label, col.cls, headerRow);
      th.scope = 'col';
    }
    head.replaceChildren(headerRow);

    const fragment = document.createDocumentFragment();

    const renderPhotoFallback = (cell, property) => {
      if (property.image) {
        const external = make('a', 'Ver foto', 'photo-ext-link');
        external.href = property.image;
        external.target = '_blank';
        external.rel = 'noopener noreferrer';
        cell.replaceChildren(external);
      } else {
        cell.replaceChildren(make('span', 'Sem foto', 'no-photo'));
      }
    };

    for (const property of model.rows) {
      const row = make('tr', null, 'ledger-row');
      const change = (field, value, index) => edit(property.key, field, value, index);
      const current = () => ({...getSummary().properties.get(property.key), people: model.heirs});

      // Col 1: Real Property Photograph from imagens/catalogo.js (no fake images)
      const photoCell = node('td', null, 'cell-photo', row);
      const path = InheritanceModel.photoFor(property.address);
      if (path) {
        const photoBtn = action(null, 'photo-button', () => openPhoto(property, path), photoCell);
        photoBtn.setAttribute('aria-label', group(property.address, 'Ampliar foto do imóvel'));
        const thumb = picture(path, 'Foto de ' + property.address, 'photo-thumb');
        thumb.loading = 'lazy';
        thumb.addEventListener('error', () => {
          hideTip();
          renderPhotoFallback(photoCell, property);
        });
        photoBtn.append(thumb);
        help(photoBtn, () => [picture(path, 'Foto de ' + property.address), make('p', property.address)]);
      } else {
        renderPhotoFallback(photoCell, property);
      }

      // Col 2: Property Address + Unboxed Semantic Status + Missing Condition + Extra Fields Indicator + Conflicts
      const addrCell = node('td', null, 'cell-address', row);
      const addressBtn = action(property.address, 'address-button', () => rowDetail(property, current, change), addrCell);
      addressBtn.setAttribute('aria-label', group(property.address, 'Ver detalhes e dados extraídos'));
      const meta = node('div', null, 'row-meta', addrCell);
      const status = node('span', null, 'row-status', meta);
      if (property.fractionCount > 1) {
        node('span', formatSharePercent(property.fractionCount) + ' · Parte ' + property.fractionIndex + '/' + property.fractionCount, 'row-fraction-tag', meta);
      }
      const missingCond = node('span', 'Sem condição', 'condition-missing-note', meta);
      missingCond.hidden = true;
      const occNote = node('span', null, 'row-occ', meta);
      const extraCount = Object.keys(property.extraFields || {}).length;
      const diffCount = (property.proposals?.length || 0) > 1
        ? InheritanceModel.buildProposalDiffs(model, property).fields.length
        : 0;
      let mergedTag = null;
      if (extraCount) {
        const extraTag = action('+' + extraCount + (extraCount === 1 ? ' dado extra' : ' dados extras'), 'row-extra-btn', () => rowDetail(property, current, change, diffCount > 0), meta);
        extraTag.setAttribute('aria-label', group(property.address, 'Ver ' + extraCount + ' dados extras e comparação'));
      } else if (diffCount) {
        mergedTag = action('+' + diffCount + (diffCount === 1 ? ' dado unido' : ' dados unidos'), 'row-extra-btn', () => rowDetail(property, current, change, true), meta);
        mergedTag.setAttribute('aria-label', group(property.address, 'Comparar ' + diffCount + ' diferenças entre planilhas unidas'));
      }
      const divergent = action('', 'row-conflict-btn', () => rowDetail(property, current, change, true), meta);
      divergent.setAttribute('aria-label', group(property.address, 'Comparar diferenças entre planilhas'));
      divergent.hidden = true;

      // Col 3: Desejo Dropdown Selector (exact dropdown behavior like the document)
      const wishCell = node('td', null, 'cell-wish', row);
      const wishTrigger = action(null, 'wish-trigger', () => {
        openMenu(wishTrigger, property, model.heirs, selected => change('interests', selected));
      }, wishCell);
      wishTrigger.setAttribute('aria-haspopup', 'dialog');
      wishTrigger.setAttribute('aria-expanded', 'false');
      wishTrigger.setAttribute('aria-label', group(property.address, 'Escolher interessados'));

      // Col 4-6: 3 Editable Appraisal Values
      const valInputs = [];
      property.values.forEach((value, index) => {
        const valCell = node('td', null, 'cell-val', row);
        const input = numberField(value, group(property.address, model.labels[index]), 1e10, amount => change('values', amount, index));
        valInputs.push(input);
        valCell.append(input);
      });

      // Col 7: Average Valuation (Bold Single-Line Tabular)
      const avgCell = node('td', null, 'cell-avg', row);
      const average = action('—', 'calc-button mono', () => {
        const values = property.values.filter(Number.isFinite);
        let explanation;
        if (property.summedAverages?.length) {
          explanation = 'Soma da coluna Avaliação Média (' + property.summedAverages.length + ' registros do mesmo endereço na mesma planilha): '
            + property.summedAverages.map(v => money(v * 100)).join(' + ') + ' = ' + money(current().gross)
            + '. Ao editar qualquer avaliação na tabela, a média passa a ser recalculada.';
        } else if (Number.isFinite(property.lockedAverage)) {
          const joinedList = values.length ? values.map(v => money(v * 100)).join(' · ') : 'nenhuma';
          explanation = 'Avaliação média da planilha: ' + money(current().gross)
            + '. Avaliações individuais: ' + joinedList
            + '. Ao editar qualquer avaliação na tabela, a média passa a ser recalculada.';
        } else {
          explanation = !values.length
            ? 'Informe ao menos uma avaliação para calcular a média.'
            : '(' + values.map(v => money(v * 100)).join(' + ') + ') ÷ ' + values.length + ' = ' + money(current().gross) + '.';
        }
        showDetails('Média das avaliações · ' + property.address, [make('p', explanation, 'detail-values')]);
      }, avgCell);
      average.setAttribute('aria-label', group(property.address, 'Como calcular a média'));
      const netNote = node('span', '', 'avg-net-note mono', avgCell);
      netNote.hidden = true;

      // Col 8: Condition Select
      const condCell = node('td', null, 'cell-cond', row);
      const condition = selectField(model.conditions, property.condition, group(property.address, 'Condição do imóvel'), value => change('condition', value), true);
      condCell.append(condition);

      const extraSearch = Object.entries(property.extraFields || {}).map(([k, v]) => k + ' ' + v).join(' ');
      const sourceSearch = (property.sources || []).join(' ');
      const search = Workbook.normalize(property.address + ' ' + property.interests.join(' ') + ' ' + property.condition + ' ' + extraSearch + ' ' + sourceSearch);
      views.set(property.key, {
        row, wishTrigger, status, missingCond, occNote, mergedTag, divergent, valInputs, average, netNote, condition, property, search
      });
      fragment.append(row);
    }

    tbody.replaceChildren(fragment);
    const extraBtn = byId('extra-data-btn');
    if (extraBtn) {
      const colCount = model.extraColumns?.length || 0;
      extraBtn.hidden = !colCount;
      extraBtn.textContent = 'Dados extras (' + colCount + ')';
    }
    byId('results').hidden = false;
    byId('export').hidden = false;
    byId('print').hidden = false;
    syncDivisionVisibility();
  }

  function matches(view, filter, query, conditionFilter = '') {
    const statusOk = filter === 'all'
      || filter === view.row.dataset.status
      || (filter === 'unconditioned' && view.row.dataset.condition === 'sem-condicao')
      || (filter === 'divergent' && view.property.divergent.length > 0);
    const condOk = !conditionFilter || view.row.dataset.condition === conditionFilter;
    return view.search.includes(query) && statusOk && condOk;
  }

  function showCount() {
    const text = visible + ' de ' + views.size + ' imóveis exibidos.';
    const count = byId('row-count');
    if (count.textContent !== text) count.textContent = text;
  }

  function filterRows(filter, query, conditionFilter = '') {
    currentConditionFilter = conditionFilter;
    visible = 0;
    for (const view of views.values()) {
      const shown = matches(view, filter, query, conditionFilter);
      if (view.row.hidden === shown) view.row.hidden = !shown;
      visible += Number(shown);
    }
    showCount();
    if (activeGetSummary) syncConditionFilterUi(activeGetSummary(), conditionFilter, filter);
  }

  function refresh(model, summary, filter, query, changedKey, conditionFilter = '') {
    currentConditionFilter = conditionFilter;
    // Financial Summary Strip (below top overview charts)
    byId('metric-gross').textContent = money(summary.gross);
    byId('metric-net').textContent = money(summary.net);
    byId('metric-quota').textContent = money(summary.quota);
    const balanceStatus = byId('metric-balance-status');
    if (summary.offAverageCount > 0) {
      balanceStatus.textContent = summary.offAverageCount + (summary.offAverageCount === 1 ? ' herdeiro acima da média' : ' herdeiros acima da média');
      balanceStatus.className = 'metric-subtext val-danger';
    } else {
      balanceStatus.textContent = 'Todos os herdeiros regulares';
      balanceStatus.className = 'metric-subtext val-ok';
    }

    // Render Partition Requirements Strip
    const req = summary.requirements;
    const reqCondBtn = byId('req-conditions');
    if (reqCondBtn && req) {
      reqCondBtn.className = 'req-item ' + (req.allConditionsFilled ? 'is-ok' : 'is-pending');
      const mark = make('span', req.allConditionsFilled ? '✓' : '!', 'req-mark');
      mark.setAttribute('aria-hidden', 'true');
      const wrap = make('span', null, 'req-text');
      if (req.allConditionsFilled) {
        node('span', 'Condições preenchidas', null, wrap);
        node('span', '· Todos os ' + summary.counters.all + ' imóveis possuem condição', 'req-detail', wrap);
      } else {
        node('span', 'Requerimento: todos os imóveis devem ter condição', null, wrap);
        node('span', '· Faltam ' + req.missingConditionCount + ' (clique para filtrar)', 'req-detail', wrap);
      }
      reqCondBtn.replaceChildren(mark, wrap);
    }

    const reqCritBtn = byId('req-critical');
    if (reqCritBtn && req) {
      reqCritBtn.className = 'req-item ' + (req.criticalChosen ? 'is-ok' : 'is-pending');
      const mark = make('span', req.criticalChosen ? '✓' : '!', 'req-mark');
      mark.setAttribute('aria-hidden', 'true');
      const wrap = make('span', null, 'req-text');
      if (req.criticalChosen) {
        node('span', 'Imóvel Crítico escolhido', null, wrap);
        node('span', '· ' + req.criticalChosenHeirs.join(', ') + ' (' + req.criticalChosenCount + ' de ' + req.criticalTotal + ')', 'req-detail', wrap);
      } else if (req.criticalTotal > 0) {
        node('span', 'Requerimento: escolher ao menos um imóvel Crítico', null, wrap);
        node('span', '· ' + req.criticalTotal + (req.criticalTotal === 1 ? ' disponível' : ' disponíveis') + ' (clique para filtrar)', 'req-detail', wrap);
      } else {
        node('span', 'Requerimento: ao menos um imóvel Crítico escolhido', null, wrap);
        node('span', '· Nenhum imóvel marcado como Crítico', 'req-detail', wrap);
      }
      reqCritBtn.replaceChildren(mark, wrap);
    }

    const counters = {...summary.counters, below: summary.offAverageCount};

    const updateRow = view => {
      const property = view.property;
      const item = summary.properties.get(property.key);
      view.row.dataset.status = item.status;

      renderWishes(view.wishTrigger, property.interests, model.heirs);

      if (item.status === 'disputed') {
        view.status.textContent = 'Em disputa · ' + item.count + ' interessados';
        view.status.className = 'row-status danger';
      } else if (item.status === 'unassigned') {
        view.status.textContent = 'Sem interessados';
        view.status.className = 'row-status warn';
      } else {
        view.status.textContent = 'Exclusivo · ' + property.interests[0];
        view.status.className = 'row-status ok';
      }

      if (property.depreciation) {
        view.occNote.textContent = property.occupancy + ' · Deprec. ' + property.depreciation + '%';
        view.occNote.hidden = false;
      } else if (property.occupancy && property.occupancy !== 'A confirmar') {
        view.occNote.textContent = property.occupancy;
        view.occNote.hidden = false;
      } else {
        view.occNote.textContent = '';
        view.occNote.hidden = true;
      }

      view.divergent.textContent = property.divergent.length
        ? 'Conflito: ' + property.divergent.join(', ') + ' · Ver diferença'
        : '';
      view.divergent.hidden = !property.divergent.length;
      if (view.mergedTag) {
        view.mergedTag.hidden = property.divergent.length > 0;
      }

      // Keep appraisal & condition controls synced if resolved via comparison modal
      property.values.forEach((val, idx) => {
        const input = view.valInputs?.[idx];
        if (input && document.activeElement !== input) {
          input.value = val == null ? '' : decimalFormatter.format(val);
        }
      });
      if (view.condition && document.activeElement !== view.condition) {
        view.condition.value = property.condition || '';
      }

      view.average.textContent = money(item.gross);
      if (property.summedAverages?.length) {
        view.average.title = 'Avaliação média somada: ' + property.summedAverages.map(v => money(v * 100)).join(' + ');
      } else if (Number.isFinite(property.lockedAverage)) {
        view.average.title = 'Avaliação média da planilha (clique para detalhes)';
      } else {
        view.average.removeAttribute('title');
      }
      if (property.depreciation) {
        view.netNote.textContent = 'Líq. ' + money(item.net);
        view.netNote.hidden = false;
      } else {
        view.netNote.textContent = '';
        view.netNote.hidden = true;
      }

      const condKey = InheritanceModel.conditionKey(property.condition);
      const isMissingCond = condKey === 'sem-condicao';
      view.row.dataset.condition = condKey;
      view.row.dataset.missingCondition = String(isMissingCond);
      view.missingCond.hidden = !isMissingCond;
      view.condition.className = 'field condition-select ' + (isMissingCond ? 'condition-empty' : 'condition-' + condKey);
      const extraSearch = Object.entries(property.extraFields || {}).map(([k, v]) => k + ' ' + v).join(' ');
      const sourceSearch = (property.sources || []).join(' ');
      view.search = Workbook.normalize(property.address + ' ' + property.interests.join(' ') + ' ' + property.condition + ' ' + extraSearch + ' ' + sourceSearch);
    };

    if (changedKey) {
      const view = views.get(changedKey);
      if (view) {
        updateRow(view);
        const show = matches(view, filter, query, conditionFilter);
        if (view.row.hidden === show) {
          view.row.hidden = !show;
          visible += show ? 1 : -1;
        }
        showCount();
      }
    } else {
      for (const view of views.values()) updateRow(view);
      filterRows(filter, query, conditionFilter);
    }

    if (changedKey === activeKey) renderCurrentDetails?.();

    for (const [key, value] of Object.entries(counters)) {
      const target = byId(key);
      if (target) target.textContent = value;
    }

    const divergentBtn = byId('filter-divergent');
    if (divergentBtn) divergentBtn.hidden = counters.divergent === 0;

    const conflictsBtn = byId('conflicts-btn');
    if (conflictsBtn) {
      conflictsBtn.hidden = counters.divergent === 0;
      conflictsBtn.textContent = 'Comparar conflitos (' + counters.divergent + ')';
    }

    const uncondBtn = byId('filter-unconditioned');
    if (uncondBtn) uncondBtn.classList.toggle('has-pending', counters.unconditioned > 0);

    byId('distribution-note').textContent = 'Sem interessados: divide entre todos · Em disputa: divide entre os interessados.'
      + (counters.divergent ? ' Conflitos ocorrem quando duas planilhas trazem valores diferentes para o mesmo imóvel.' : '');

    // Live-update Cálculo por Escolha (blue, top), Cálculo por herdeiro (green, above inventory) and all 3 visual charts
    renderChoiceChart(model, summary);
    renderHeirChart(model, summary);
    renderDeviationChart(model, summary);
    renderStatusChart(summary);
    syncConditionFilterUi(summary, conditionFilter, filter);
  }

  function message(text, error = false) {
    const paragraph = byId('message');
    paragraph.textContent = text;
    paragraph.hidden = !text;
    paragraph.classList.toggle('error', error);
  }

  function formatBytes(bytes) {
    if (!Number.isFinite(bytes) || bytes <= 0) return '';
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return Math.round(bytes / 1024) + ' KB';
    return (bytes / (1024 * 1024)).toFixed(1).replace('.', ',') + ' MB';
  }

  function chosen(files, onRemove) {
    byId('file-count').textContent = files.length
      ? files.length + (files.length === 1 ? ' arquivo selecionado · adicione mais se quiser' : ' arquivos selecionados · adicione mais se quiser')
      : 'Nenhum arquivo selecionado · ou arraste aqui';
    const items = files.map((file, index) => {
      const li = make('li', null, 'file-list-item');
      node('span', file.name, 'file-item-name', li);
      const sizeText = formatBytes(file.size);
      if (sizeText) node('span', sizeText, 'file-item-size', li);
      if (onRemove) {
        const removeBtn = action('×', 'file-remove-btn', () => onRemove(index), li);
        removeBtn.setAttribute('aria-label', 'Remover ' + file.name);
        removeBtn.title = 'Remover ' + file.name;
      }
      return li;
    });
    byId('file-list').replaceChildren(...items);
    byId('file-list').hidden = !files.length;
  }

  return {byId, render, refresh, filterRows, message, chosen};
})();
