function escHtml(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

const DAY_ORDER = ['Segunda-feira','Terça-feira','Quarta-feira','Quinta-feira','Sexta-feira'];
const DAY_SHORT = {'Segunda-feira':'Seg','Terça-feira':'Ter','Quarta-feira':'Qua','Quinta-feira':'Qui','Sexta-feira':'Sex'};
const IS_4T = turno => /4[°º]?\s*turno/i.test(turno || '');

let masterColabs = {};
let pontoData = [];
let allRecords = [];
let all4TRecords = [];
let allDates = [];
let all4TDates = [];
let selectedDates = new Set();
let sortCol = null;   /* 'recurso' | 'mat' | 'nome' | 'turno' | 'hp' | 'ht' */
let sortDir = 'asc';

/* ── FILTROS DE COLUNA (estilo Excel) ── */
const colFilters = {};          /* colKey → Set<string> | null */
let   _lastColabView  = [];     /* snapshot para popular popups */
let   _lastActiveDates = [];

function colCellValue(c, colKey, activeDates) {
  if (colKey === 'recurso') return c.recurso || '—';
  if (colKey === 'mat')     return String(c.mat);
  if (colKey === 'nome')    return c.nome || '';
  if (colKey === 'turno')   return c.turno || '';
  if (colKey === 'hp')    return c.hp   || '—';
  if (colKey === 'ht')    return c.ht   || '—';
  if (colKey === 'hperd') return c.hperd > 0 ? c.hperd.toFixed(1) + 'h' : '—';
  if (['e1','s1','e2','s2','e3','s3','e4','s4'].includes(colKey)) return c[colKey] || '—';
  if (colKey.startsWith('day')) {
    const idx = parseInt(colKey.slice(3));
    const iso = activeDates[idx];
    if (!iso) return '';
    const dayData = c.days[iso];
    if (!dayData) return 'AUSENTE';
    const today = new Date().toISOString().split('T')[0];
    if (dayData.status === 'PRESENTE' && iso < today && dayData.ht) return dayData.ht;
    return dayData.status || 'AUSENTE';
  }
  return '';
}

function applyColFilters(view, activeDates) {
  return view.filter(c =>
    Object.entries(colFilters).every(([key, allowed]) => {
      if (!allowed || allowed.size === 0) return true;
      return allowed.has(colCellValue(c, key, activeDates));
    })
  );
}

function openColFilter(colKey, thEl) {
  closeColFilter();

  const allVals = [...new Set(_lastColabView.map(c => colCellValue(c, colKey, _lastActiveDates)))].sort();
  const active  = colFilters[colKey] || new Set(allVals);
  const isAllSel = active.size === allVals.length;

  const popup = document.createElement('div');
  popup.className = 'cf-popup';
  popup.id = 'cf-popup';
  popup.dataset.col = colKey;

  popup.innerHTML = `
    <div class="cf-search-wrap">
      <input class="cf-search" type="text" placeholder="Pesquisar..." autocomplete="off">
    </div>
    <div class="cf-selectall">
      <label><input type="checkbox" id="cf-all" ${isAllSel ? 'checked' : ''}> <span>Selecionar tudo</span></label>
    </div>
    <div class="cf-list" id="cf-list">
      ${allVals.map(v => `
        <label class="cf-item">
          <input type="checkbox" value="${v}" ${active.has(v) ? 'checked' : ''}>
          <span>${v}</span>
        </label>`).join('')}
    </div>
    <div class="cf-footer">
      <button class="cf-ok" id="cf-ok">OK</button>
      <button class="cf-cancel" id="cf-cancel">Cancelar</button>
    </div>`;

  document.body.appendChild(popup);

  /* Posicionamento abaixo do th */
  const rect = thEl.getBoundingClientRect();
  popup.style.left = Math.min(rect.left, window.innerWidth - popup.offsetWidth - 8) + 'px';
  popup.style.top  = (rect.bottom + 2) + 'px';

  /* Pesquisa inline */
  popup.querySelector('.cf-search').addEventListener('input', e => {
    const q = e.target.value.toLowerCase();
    popup.querySelectorAll('.cf-item').forEach(item => {
      item.style.display = item.querySelector('span').textContent.toLowerCase().includes(q) ? '' : 'none';
    });
  });

  /* Selecionar tudo */
  popup.querySelector('#cf-all').addEventListener('change', e => {
    popup.querySelectorAll('.cf-item input').forEach(cb => { cb.checked = e.target.checked; });
  });

  /* Sync "selecionar tudo" */
  popup.querySelector('#cf-list').addEventListener('change', () => {
    const cbs = [...popup.querySelectorAll('.cf-item input')];
    popup.querySelector('#cf-all').checked = cbs.every(cb => cb.checked);
  });

  /* OK */
  popup.querySelector('#cf-ok').addEventListener('click', () => {
    const checked = [...popup.querySelectorAll('.cf-item input:checked')].map(cb => cb.value);
    if (checked.length === allVals.length) {
      delete colFilters[colKey];
    } else {
      colFilters[colKey] = new Set(checked);
    }
    updateFilterIndicators();
    closeColFilter();
    applyFilters();
  });

  /* Cancelar */
  popup.querySelector('#cf-cancel').addEventListener('click', closeColFilter);

  /* Fecha ao clicar fora */
  setTimeout(() => {
    document.addEventListener('click', outsideClickHandler, { once: true });
  }, 0);
}

function outsideClickHandler(e) {
  const p = document.getElementById('cf-popup');
  if (p && !p.contains(e.target)) closeColFilter();
  else if (p) document.addEventListener('click', outsideClickHandler, { once: true });
}

function closeColFilter() {
  const p = document.getElementById('cf-popup');
  if (p) p.remove();
}

function updateFilterIndicators() {
  document.querySelectorAll('.cf-btn').forEach(btn => {
    const key = btn.dataset.col;
    btn.classList.toggle('cf-btn--active', !!colFilters[key] && colFilters[key].size > 0);
  });
}

function injectFilterButtons(activeDates) {
  /* Remove buttons antigos */
  document.querySelectorAll('.cf-btn').forEach(b => b.remove());

  const COL_KEYS = [
    { th: 'th-recurso', key: 'recurso' },
    { th: 'th-mat',     key: 'mat'     },
    { th: 'th-nome',    key: 'nome'    },
    { th: 'th-turno',   key: 'turno'   },
    ...activeDates.map((_, i) => ({ th: `th-d${i}`, key: `day${i}` })),
    { th: 'th-hp',   key: 'hp'    },
    { th: 'th-ht',   key: 'ht'    },
  ];

  COL_KEYS.forEach(({ th, key }) => {
    const el = document.getElementById(th);
    if (!el || el.style.display === 'none') return;
    const btn = document.createElement('button');
    btn.className = 'cf-btn';
    btn.dataset.col = key;
    btn.innerHTML = colFilters[key] ? '&#9660;' : '&#9660;';
    btn.title = 'Filtrar coluna';
    btn.addEventListener('click', e => { e.stopPropagation(); openColFilter(key, el); });
    el.appendChild(btn);
  });

  updateFilterIndicators();
}

function initFromData(data) {
  _hideSkeleton();
  /* Garante workspace visível e zero-state oculto */
  const _ws = document.getElementById('workspace');
  const _ov = document.getElementById('zero-state-overlay');
  if (_ws) _ws.hidden = false;
  if (_ov) _ov.hidden = true;

  masterColabs = {};
  data.records.forEach(r => {
    if (!masterColabs[r.mat])
      masterColabs[r.mat] = { recurso: r.recurso, nome: r.nome, setor: r.setor, turno: r.turno };
  });

  const isWeekday   = iso => { const d = new Date(iso + 'T12:00:00').getDay(); return d >= 1 && d <= 5; };
  const is4TWeekday = iso => { const d = new Date(iso + 'T12:00:00').getDay(); return d >= 1 && d <= 6; };
  allRecords   = data.records.filter(r => isWeekday(r.data)   && !IS_4T(r.turno));
  all4TRecords = data.records.filter(r => is4TWeekday(r.data) &&  IS_4T(r.turno));
  allDates   = [...new Set(allRecords.map(r => r.data))].sort();
  all4TDates = [...new Set(all4TRecords.filter(r => new Date(r.data + 'T12:00:00').getDay() !== 6).map(r => r.data))].sort();
  selectedDates.clear();
  calYear = null; calMonth = null;

  populateFilters(data);
  renderCalendar();
  updateDateHeaders();
  applyFilters();
  document.getElementById('lastUpdate').textContent = data.records.length
    ? 'Atualizado: ' + (allDates[allDates.length-1] || '—')
    : '';
}

function populateFilters(data) {
  const setorSel = document.getElementById('filterSetor');
  setorSel.innerHTML = '<option value="">Todos os Setores</option>';
  data.setores.forEach(s => {
    const o = document.createElement('option'); o.value = s; o.textContent = s;
    setorSel.appendChild(o);
  });

  const turnoSel = document.getElementById('filterTurno');
  turnoSel.innerHTML = '<option value="">Todos os Turnos</option>';
  data.turnos.filter(t => !IS_4T(t)).forEach(t => {
    const o = document.createElement('option'); o.value = t; o.textContent = t;
    turnoSel.appendChild(o);
  });
  const t4name = data.turnos.find(t => IS_4T(t));
  if (t4name) {
    const o = document.createElement('option'); o.value = t4name; o.textContent = t4name + ' (IA)';
    turnoSel.appendChild(o);
  }
}

/* Converte "HH:MM" → minutos */
const toMin = hhmm => {
  if (!hhmm) return 0;
  const [h, m] = hhmm.split(':').map(Number);
  return (h || 0) * 60 + (m || 0);
};
/* Converte minutos → "HH:MM" */
const toHHMM = min => {
  if (!min) return '';
  return String(Math.floor(min / 60)).padStart(2, '0') + ':' + String(min % 60).padStart(2, '0');
};

// Build per-collaborator view aggregating days
// somarHoras=true apenas quando o usuário selecionou múltiplas datas manualmente
function buildColabView(records, filterDate, somarHoras = false) {
  const map = {};
  const PUNCH_KEYS = ['e1','s1','e2','s2','e3','s3','e4','s4'];
  records.forEach(r => {
    const key = r.mat;
    if (!map[key]) {
      map[key] = {
        mat: r.mat, recurso: r.recurso, nome: r.nome, setor: r.setor, turno: r.turno,
        days: {}, _hpMin: 0, _htMin: 0,
        hp: r.horas_previstas, ht: r.horas_trabalhadas,
        hperd: 0, motivo: r.motivo,
        e1:'', s1:'', e2:'', s2:'', e3:'', s3:'', e4:'', s4:'',
        _latestDate: ''
      };
    }
    /* Acumula em minutos (para modo soma) */
    map[key]._hpMin += toMin(r.horas_previstas);
    map[key]._htMin += toMin(r.horas_trabalhadas);
    /* Padrão: mantém o valor da data mais recente */
    if (r.data >= (map[key]._latestDate || '')) {
      if (r.horas_previstas) map[key].hp = r.horas_previstas;
      if (r.horas_trabalhadas) map[key].ht = r.horas_trabalhadas;
    }
    map[key].hperd  += (r.horas_perdidas || 0);

    /* Guarda status, horários e horas por data (para o modal) */
    map[key].days[r.data] = {
      status: r.status, dia: r.dia, motivo: r.motivo,
      hp: r.horas_previstas, ht: r.horas_trabalhadas, hperd: r.horas_perdidas || 0,
      e1: r.e1||'', s1: r.s1||'', e2: r.e2||'', s2: r.s2||'',
      e3: r.e3||'', s3: r.s3||'', e4: r.e4||'', s4: r.s4||'',
    };
    if (r.motivo && r.motivo !== 'Sem registro') map[key].motivo = r.motivo;
    /* Horários de ponto da última data para resumo na linha */
    if (r.data >= map[key]._latestDate && PUNCH_KEYS.some(k => r[k])) {
      map[key]._latestDate = r.data;
      PUNCH_KEYS.forEach(k => { map[key][k] = r[k] || ''; });
    }
  });
  /* Converte minutos acumulados apenas no modo soma */
  return Object.values(map).map(c => ({
    ...c,
    hp: somarHoras ? toHHMM(c._hpMin) : c.hp,
    ht: somarHoras ? toHHMM(c._htMin) : c.ht,
  }));
}

function updateDateHeaders() {
  // Show columns for active dates (up to 5 weekdays)
  const activeDates = allDates.slice(-5); // last 5 dates
  for (let i = 0; i < 5; i++) {
    const th = document.getElementById('th-d' + i);
    if (!th) continue;
    if (activeDates[i]) {
      const dt = new Date(activeDates[i] + 'T12:00:00');
      const dayName = dt.toLocaleDateString('pt-BR', { weekday: 'long' });
      th.innerHTML = dayName.toUpperCase();
      th.hidden = false;
      th.dataset.date = activeDates[i];
    } else {
      th.hidden = true;
      th.dataset.date = '';
    }
  }
}

/* Retorna a segunda-feira da semana de uma data ISO */
function mondayOf(iso) {
  const dt = new Date(iso + 'T12:00:00');
  const dow = dt.getDay();
  const mon = new Date(dt);
  mon.setDate(dt.getDate() - (dow === 0 ? 6 : dow - 1));
  return mon.toISOString().split('T')[0];
}

function getActiveDates() {
  const turnoVal = (document.getElementById('filterTurno') || {}).value || '';
  const is4TSel = IS_4T(turnoVal);
  const maxDow  = 5;
  const maxCols = 5;
  const srcDates = is4TSel ? all4TDates : allDates;
  const isWD = iso => { const d = new Date(iso + 'T12:00:00').getDay(); return d >= 1 && d <= maxDow; };

  if (selectedDates.size > 0) {
    return [...selectedDates].filter(isWD).sort().slice(0, maxCols);
  }

  const weekdays = srcDates.filter(isWD);
  if (!weekdays.length) return [];

  const lastMon = mondayOf(weekdays[weekdays.length - 1]);
  const endDay = new Date(lastMon + 'T12:00:00');
  endDay.setDate(endDay.getDate() + 4);
  const lastEnd = endDay.toISOString().split('T')[0];

  const weekDates = weekdays.filter(iso => iso >= lastMon && iso <= lastEnd);
  return weekDates.length ? weekDates : weekdays.slice(-maxCols);
}

function clearAllFilters() {
  document.getElementById('searchBox').value = '';
  document.getElementById('filterSetor').value = '';
  document.getElementById('filterTurno').value = '';
  document.getElementById('filterStatus').value = '';
  selectedDates.clear();
  renderCalendar();
  applyFilters();
}

function applyFilters() {
  const setor  = document.getElementById('filterSetor').value;
  const turno  = document.getElementById('filterTurno').value;
  const status = document.getElementById('filterStatus').value;
  const search = document.getElementById('searchBox').value.toLowerCase().trim();

  const is4TSelected = IS_4T(turno);
  const disclaimer = document.getElementById('ia-4t-disclaimer');
  if (disclaimer) disclaimer.hidden = !is4TSelected;
  const sourceRecords = is4TSelected ? all4TRecords : allRecords;
  renderCalendar();

  const activeDates = getActiveDates();
  const activeDateSet = new Set(activeDates);

  /* Para 4T: semanas ativas (usadas para incluir sábado no total) */
  const activeWeeks = is4TSelected ? new Set([...activeDateSet].map(mondayOf)) : null;

  /* 1ª passagem: identifica quais mats têm o status buscado nos dias ativos */
  const matsComStatus = status
    ? new Set(sourceRecords.filter(r => activeDateSet.has(r.data) && r.status === status).map(r => r.mat))
    : null;

  let filtered = sourceRecords.filter(r => {
    const inActive = activeDateSet.has(r.data);
    if (!inActive) {
      /* 4T sábado: entra no cálculo do total (semana, não seleção de 1 dia) */
      if (!is4TSelected || activeDates.length <= 1) return false;
      if (new Date(r.data + 'T12:00:00').getDay() !== 6) return false;
      if (!activeWeeks.has(mondayOf(r.data))) return false;
    }
    if (setor  && r.setor  !== setor)  return false;
    if (turno  && r.turno  !== turno)  return false;
    /* Status: mantém TODOS os registros do colaborador que tem o status buscado */
    if (matsComStatus && !matsComStatus.has(r.mat)) return false;
    if (search) {
      const hay = (r.nome + r.mat + r.recurso).toLowerCase();
      if (!hay.includes(search)) return false;
    }
    return true;
  });

  /* 4T com múltiplas datas: soma inclui sábado automaticamente */
  const somarHoras = selectedDates.size > 1 || (is4TSelected && activeDates.length > 1);
  let colabView = buildColabView(filtered, activeDates.length === 1 ? activeDates[0] : null, somarHoras);
  _lastColabView   = colabView;
  _lastActiveDates = activeDates;
  colabView = applyColFilters(colabView, activeDates);

  if (sortCol) {
    const _sortMin = hhmm => { if (!hhmm) return -1; const [h,m] = hhmm.split(':').map(Number); return h*60+(m||0); };
    colabView.sort((a, b) => {
      let va, vb;
      if (sortCol === 'mat')    { va = parseInt(a.mat)||0;      vb = parseInt(b.mat)||0; }
      else if (sortCol === 'hp') { va = _sortMin(a.hp);          vb = _sortMin(b.hp); }
      else if (sortCol === 'ht') { va = _sortMin(a.ht);          vb = _sortMin(b.ht); }
      else { va = (a[sortCol]||''); vb = (b[sortCol]||''); return sortDir==='asc' ? va.localeCompare(vb,'pt-BR') : vb.localeCompare(va,'pt-BR'); }
      return sortDir === 'asc' ? va - vb : vb - va;
    });
  } else {
    /* Ordem padrão: 1° turno primeiro, depois demais turnos alfabeticamente */
    colabView.sort((a, b) => (a.turno||'').localeCompare(b.turno||'', 'pt-BR'));
  }

  const maxDayCols = 5;
  for (let i = 0; i < 6; i++) {
    const th = document.getElementById('th-d' + i);
    if (!th) continue;
    if (i < maxDayCols && activeDates[i]) {
      const dt = new Date(activeDates[i] + 'T12:00:00');
      const dayFull = dt.toLocaleDateString('pt-BR', { weekday: 'long' }).toUpperCase();
      const dayFmt  = dt.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' });
      th.innerHTML = dayFull;
      th.style.display = '';
      th.dataset.date  = activeDates[i];
    } else {
      th.style.display = 'none';
    }
  }

  renderTable(colabView, activeDates);
  injectFilterButtons(activeDates);
  updateStats(filtered, activeDates);
}

function renderTable(colabList, activeDates) {
  const tbody = document.getElementById('tbody');
  if (!tbody) return;

  if (colabList.length === 0) {
    tbody.innerHTML = '<tr><td colspan="12"><div class="empty"><div class="e-icon">🔍</div><p>Nenhum colaborador encontrado com os filtros aplicados.</p></div></td></tr>';
    return;
  }

  const rows = colabList.map((c, idx) => {
    const dayCells = activeDates.map((d, i) => {
      const dayData = c.days[d];
      if (!dayData) {
        // Collaborator exists but no data for this date → AUSENTE
        return '<td class="td-day"><span class="badge badge-ausente">AUSENTE</span></td>';
      }
      if (dayData.status === 'EM ANDAMENTO') {
        return '<td class="td-day"><span class="badge badge-andamento">EM ANDAMENTO</span></td>';
      }
      if (dayData.status === 'AGUARDANDO') {
        return '<td class="td-day"><span class="badge badge-aguardando">AGUARDANDO</span></td>';
      }
      if (dayData.status === 'PRESENTE') {
        const today = new Date().toISOString().split('T')[0];
        if (d < today && dayData.ht) {
          return `<td class="td-day"><span class="badge badge-horas">${escHtml(dayData.ht)}</span></td>`;
        }
        return '<td class="td-day"><span class="badge badge-presente">PRESENTE</span></td>';
      }
      if (dayData.status === 'FÉRIAS') {
        return '<td class="td-day"><span class="badge badge-ferias">FÉRIAS</span></td>';
      }
      if (dayData.status === 'AFASTAMENTO') {
        return '<td class="td-day"><span class="badge badge-afastamento">AFASTAMENTO</span></td>';
      }
      return '<td class="td-day"><span class="badge badge-ausente">AUSENTE</span></td>';
    });

    // Pad to 5 columns
    while (dayCells.length < 5) {
      dayCells.push('<td class="td-day" hidden></td>');
    }

    return `<tr>
      <td class="td-seq">${idx + 1}</td>
      <td class="td-recurso">${c.recurso || '—'}</td>
      <td class="td-mat">${c.mat}</td>
      <td class="td-nome td-nome--link" title="Clique para ver horários" data-mat="${c.mat}">${c.nome}</td>
      <td class="td-turno">${c.turno}</td>
      ${dayCells.join('')}
      <td class="td-h prev">${c.hp || '—'}</td>
      <td class="td-h ${c.ht ? 'trab' : 'perd'}">${c.ht || '00:00'}</td>
    </tr>`;
  });

  /* P11 — fade rápido antes de trocar conteúdo */
  tbody.classList.add('filtering');
  requestAnimationFrame(() => {
    tbody.innerHTML = rows.join('');
    tbody.classList.remove('filtering');

    /* P4 — stagger fade-in nas linhas */
    tbody.classList.add('anim-rows');
    const trs = tbody.querySelectorAll('tr');
    const maxDelay = 120;
    trs.forEach((tr, i) => {
      const delay = trs.length > 1 ? Math.min(i * (maxDelay / trs.length), maxDelay) : 0;
      tr.style.animationDelay = delay + 'ms';
    });
    /* Remove classe de animação após a última linha terminar */
    const cleanup = setTimeout(() => tbody.classList.remove('anim-rows'), maxDelay + 250);

    /* P6 — tfoot aparece após as linhas */
    const tfoot = document.getElementById('tfoot-count');
    if (tfoot) {
      tfoot.classList.remove('visible');
      setTimeout(() => tfoot.classList.add('visible'), 80);
    }

    /* Clique no nome abre modal de horários */
    tbody.querySelectorAll('.td-nome--link').forEach(td => {
      td.addEventListener('click', () => openColabModal(td.dataset.mat, activeDates));
    });
  });
}

/* ── MODAL DE HORÁRIOS DO COLABORADOR ── */
function openColabModal(mat, activeDates) {
  const records = allRecords.filter(r => String(r.mat) === String(mat));
  if (!records.length) return;

  const first = records[0];
  document.getElementById('cm-title').textContent = first.nome;
  document.getElementById('cm-meta').textContent =
    `Mat. ${mat}  ·  ${first.turno || ''}  ·  ${first.setor || ''}`;

  /* Datas: usa o período visível na tabela principal (max 5 dias) */
  const dates = _lastActiveDates.length > 0
    ? _lastActiveDates
    : [...new Set(records.map(r => r.data))].sort().slice(-5);
  const PUNCH_LABELS = ['1ª Entrada','1ª Saída','2ª Entrada','2ª Saída',
                        '3ª Entrada','3ª Saída','4ª Entrada','4ª Saída'];
  const PUNCH_KEYS   = ['e1','s1','e2','s2','e3','s3','e4','s4'];

  /* Índice rápido: data → record */
  const recByDate = {};
  records.forEach(r => { recByDate[r.data] = r; });

  /* Descobre quantos pares de batida existem */
  let maxPairs = 1;
  dates.forEach(iso => {
    const rec = recByDate[iso];
    if (!rec) return;
    for (let i = 3; i >= 0; i--) {
      if (rec[PUNCH_KEYS[i*2]] || rec[PUNCH_KEYS[i*2+1]]) {
        maxPairs = Math.max(maxPairs, i + 1); break;
      }
    }
  });

  /* Cabeçalho com colunas separadas por entrada/saída */
  let pairHeaders = '';
  for (let i = 0; i < maxPairs; i++)
    pairHeaders += `<th>${i+1}ª Entrada</th><th>${i+1}ª Saída</th>`;

  const tableRows = dates.map(iso => {
    const rec = recByDate[iso];
    if (!rec) return '';
    const dt     = new Date(iso + 'T12:00:00');
    const dLabel = dt.toLocaleDateString('pt-BR', { weekday:'long', day:'2-digit', month:'2-digit' });
    const statusCls = rec.status==='PRESENTE'    ?'cm-badge--pres'
                    : rec.status==='EM ANDAMENTO'?'cm-badge--and'
                    : rec.status==='AGUARDANDO'  ?'cm-badge--ag'
                    : rec.status==='FÉRIAS'      ?'cm-badge--fer'
                    : rec.status==='AFASTAMENTO' ?'cm-badge--afa'
                    : 'cm-badge--aus';

    let pairCells = '';
    for (let i = 0; i < maxPairs; i++) {
      const e = rec[PUNCH_KEYS[i*2]]   || '';
      const s = rec[PUNCH_KEYS[i*2+1]] || '';
      pairCells += `<td class="cm-td-time${e?'':' cm-td-empty'}">${e||'—'}</td>`;
      pairCells += `<td class="cm-td-time${s?'':' cm-td-empty'}">${s||'—'}</td>`;
    }
    const perd = rec.horas_perdidas > 0 ? rec.horas_perdidas.toFixed(1)+'h' : '—';
    return `<tr>
      <td class="cm-td-dia">${dLabel}</td>
      ${pairCells}
      <td class="cm-td-h">${rec.horas_previstas||'—'}</td>
      <td class="cm-td-h cm-td-trab">${rec.horas_trabalhadas||'—'}</td>
      <td class="cm-td-h cm-td-perd">${perd}</td>
      <td><span class="cm-badge ${statusCls}">${rec.status}</span></td>
    </tr>`;
  }).filter(Boolean).join('');

  const html = `
    <table class="cm-table">
      <thead><tr>
        <th>Data</th>${pairHeaders}
        <th>H. Previstas</th><th>H. Trabalhadas</th><th>H. Perdidas</th><th>Status</th>
      </tr></thead>
      <tbody>${tableRows}</tbody>
    </table>`;

  document.getElementById('cm-body').innerHTML = tableRows
    ? html
    : '<p class="modal-empty-msg">Sem dados para os dias selecionados.</p>';

  /* P13 — abre com fade+scale */
  const overlay = document.getElementById('colab-modal-overlay');
  if (!overlay) return;
  overlay.hidden = false;
  requestAnimationFrame(() => {
    requestAnimationFrame(() => overlay.classList.add('is-open'));
  });
  document.getElementById('cm-close').focus();
}

function closeColabModal() {
  /* P14 — fecha com fade reverso, aguarda transição */
  const overlay = document.getElementById('colab-modal-overlay');
  if (overlay.hidden) return;
  overlay.classList.remove('is-open');
  const done = () => { overlay.hidden = true; };
  overlay.addEventListener('transitionend', done, { once: true });
  /* fallback caso transitionend não dispare */
  setTimeout(done, 250);
}

/* Fecha ao clicar no overlay ou pressionar Esc */
document.addEventListener('DOMContentLoaded', () => {
  /* Ordenação por coluna */
  const sortCols = [
    { id: 'th-recurso', col: 'recurso',  label: 'Recurso'       },
    { id: 'th-mat',     col: 'mat',      label: 'Matrícula'     },
    { id: 'th-nome',    col: 'nome',     label: 'Nome Completo' },
    { id: 'th-turno',   col: 'turno',    label: 'Turno'         },
    { id: 'th-hp',      col: 'hp',       label: 'Horas Prev.'   },
    { id: 'th-ht',      col: 'ht',       label: 'Horas Trab.'   },
  ];
  sortCols.forEach(({ id, col, label }) => {
    const th = document.getElementById(id);
    if (!th) return;
    th.style.cursor = 'pointer';
    th.title = `Ordenar por ${label}`;
    th.addEventListener('click', () => {
      if (sortCol === col) sortDir = sortDir === 'asc' ? 'desc' : 'asc';
      else { sortCol = col; sortDir = 'asc'; }
      /* Reset visual em todos, marca o ativo */
      sortCols.forEach(({ id: tid, label: tlabel }) => {
        const t = document.getElementById(tid);
        if (t) { t.style.borderBottom = ''; t.style.color = ''; }
      });
      th.style.borderBottom = '3px solid rgba(255,255,255,0.8)';
      applyFilters();
    });
  });

  document.getElementById('colab-modal-overlay').addEventListener('click', e => {
    if (e.target === e.currentTarget) closeColabModal();
  });
  document.getElementById('cm-close').addEventListener('click', closeColabModal);
  document.addEventListener('keydown', e => { if (e.key === 'Escape') closeColabModal(); });

  function updateClock() {
    const now = new Date();
    const hh = String(now.getHours()).padStart(2,'0');
    const mm = String(now.getMinutes()).padStart(2,'0');
    const ss = String(now.getSeconds()).padStart(2,'0');
    const timeEl = document.getElementById('clock-time');
    const dateEl = document.getElementById('clock-date');
    if (timeEl) timeEl.textContent = `${hh}:${mm}:${ss}`;
    if (dateEl) dateEl.textContent = now.toLocaleDateString('pt-BR', { weekday:'long', day:'2-digit', month:'long', year:'numeric' });
  }
  updateClock();
  setInterval(updateClock, 1000);

  const uploadDiario = document.getElementById('upload-diario');
  if (uploadDiario) uploadDiario.addEventListener('change', e => handleFileUpload(e.target));
});

function timeToH(s) {
  if (!s) return 0;
  const p = String(s).split(':');
  if (p.length >= 2) return parseInt(p[0] || 0) + parseInt(p[1] || 0) / 60;
  return 0;
}

function updateStats(filtered, activeDates) {
  const total = filtered.length;
  const presentes = filtered.filter(r => r.status === 'PRESENTE').length;
  const ausentes = total - presentes;
  const pct = total > 0 ? (presentes / total * 100).toFixed(1) : 0;

  // Unique colabs
  const uniqueMats = new Set(filtered.map(r => r.mat));

  const el = id => document.getElementById(id);

  // Gauge (elementos opcionais — podem não existir no layout)
  const circ = 2 * Math.PI * 38;
  const fill = circ * presentes / (total || 1);
  const colorMap = {'var(--green)':'#16a34a','var(--gold)':'#f59e0b','var(--red)':'#dc2626'};
  const gColor = pct >= 85 ? 'var(--green)' : pct >= 70 ? 'var(--gold)' : 'var(--red)';
  el('gaugeArc')?.setAttribute('stroke-dasharray', fill.toFixed(1) + ' ' + circ.toFixed(1));
  el('gaugeArc')?.setAttribute('stroke', colorMap[gColor] || '#16a34a');
  if (el('gaugePct')) { el('gaugePct').textContent = pct + '%'; el('gaugePct').style.color = colorMap[gColor] || '#16a34a'; }
  if (el('presBar'))  el('presBar').style.width = pct + '%';
  if (el('lgPres'))   el('lgPres').textContent  = presentes;
  if (el('lgAus'))    el('lgAus').textContent   = ausentes;
  if (el('lgTotal'))  el('lgTotal').textContent = total;

  // KPIs
  const hperd = filtered.reduce((s, r) => s + (r.horas_perdidas || 0), 0);
  const prevH = filtered.map(r => timeToH(r.horas_previstas)).filter(h => h > 0);
  const trabH = filtered.map(r => timeToH(r.horas_trabalhadas)).filter(h => h > 0);
  if (el('kpiColab')) el('kpiColab').textContent = uniqueMats.size;
  if (el('kpiPerd'))  el('kpiPerd').textContent  = hperd > 0 ? hperd.toFixed(0) + 'h' : '0h';
  if (el('kpiPrev'))  el('kpiPrev').textContent  = prevH.length > 0 ? prevH.reduce((a, b) => a + b, 0).toFixed(0) + 'h' : '—';
  if (el('kpiTrab'))  el('kpiTrab').textContent  = trabH.length > 0 ? trabH.reduce((a, b) => a + b, 0).toFixed(0) + 'h' : '—';

  // Day breakdown
  const dayMap = {};
  filtered.forEach(r => {
    const d = r.data;
    if (!d) return;
    if (!dayMap[d]) dayMap[d] = { pres: 0, aus: 0 };
    r.status === 'PRESENTE' ? dayMap[d].pres++ : dayMap[d].aus++;
  });
  const maxDay = Math.max(...Object.values(dayMap).map(v => v.pres + v.aus), 1);
  const dayHtml = activeDates.filter(d => dayMap[d]).map(d => {
    const { pres, aus } = dayMap[d];
    const tot = pres + aus;
    const p = tot > 0 ? pres / tot * 100 : 0;
    const dt = new Date(d + 'T12:00:00');
    const label = dt.toLocaleDateString('pt-BR', { weekday: 'short' }).toUpperCase().replace('.','');
    const cls = p >= 85 ? 'good' : p >= 70 ? 'ok' : 'bad';
    return `<div class="day-row">
      <div class="day-name">${label}</div>
      <div class="day-bar"><div class="day-fill day-fill--${cls}" style="width:${p.toFixed(0)}%"></div></div>
      <div class="day-nums day-nums--${cls}">${pres}/${tot}</div>
    </div>`;
  }).join('') || '<p class="no-data-msg">Nenhum dado</p>';
  if (el('dayBreak')) el('dayBreak').innerHTML = dayHtml;

  // Setor breakdown
  const setorMap = {};
  filtered.forEach(r => {
    const s = r.setor;
    if (!s) return;
    if (!setorMap[s]) setorMap[s] = { pres: 0, aus: 0 };
    r.status === 'PRESENTE' ? setorMap[s].pres++ : setorMap[s].aus++;
  });
  const setorSorted = Object.entries(setorMap).sort((a, b) => (b[1].pres + b[1].aus) - (a[1].pres + a[1].aus));
  const maxSetor = Math.max(...setorSorted.map(([, v]) => v.pres + v.aus), 1);
  const setorHtml = setorSorted.map(([s, v]) => {
    const tot = v.pres + v.aus;
    const p = tot > 0 ? v.pres / tot * 100 : 0;
    const cls = p >= 85 ? 'good' : p >= 70 ? 'ok' : 'bad';
    const label = s.length > 16 ? s.substring(0, 16) + '…' : s;
    return `<div class="day-row">
      <div class="day-name day-name--setor" title="${s}">${label}</div>
      <div class="day-bar"><div class="day-fill day-fill--${cls}" style="width:${p.toFixed(0)}%"></div></div>
      <div class="day-nums day-nums--${cls}">${v.pres}/${tot}</div>
    </div>`;
  }).join('') || '<p class="no-data-msg">Nenhum dado</p>';
  if (el('setorBreak')) el('setorBreak').innerHTML = setorHtml;
}

// ── FILE UPLOAD — client-side ──
function handleFileUpload(input) {
  const file = input.files[0];
  if (!file) return;

  const navLabel = document.getElementById('upload-nav-btn');
  const origHTML = navLabel ? navLabel.innerHTML : null;
  if (navLabel) {
    navLabel.innerHTML = '<span class="upload-spinner"></span><span>Carregando…</span>';
  }

  const uploadOverlay = document.getElementById('upload-overlay');
  if (uploadOverlay) uploadOverlay.hidden = false;

  function _finishUpload() {
    if (navLabel && origHTML) navLabel.innerHTML = origHTML;
    if (uploadOverlay) uploadOverlay.hidden = true;
  }

  processXlsxClient(file)
    .then(result => {
      sessionStorage.setItem('diario_data',  JSON.stringify(result.diario));
      sessionStorage.setItem('semanal_data', JSON.stringify(result.semanal));
      sessionStorage.setItem('data_loaded', '1');
      _finishUpload();
      initFromData(result.diario);
      const lastUpdateEl = document.getElementById('lastUpdate');
      if (lastUpdateEl) lastUpdateEl.textContent = 'Atualizado às ' + new Date().toLocaleTimeString('pt-BR');
    })
    .catch(err => {
      _finishUpload();
      alert('Erro ao carregar planilha:\n' + err.message);
    })
    .finally(() => { input.value = ''; });
}

/* ── CALENDÁRIO MENSAL — diário ── */
let calYear  = null;
let calMonth = null;

function renderCalendar() {
  const turnoVal = (document.getElementById('filterTurno') || {}).value || '';
  const is4TSel  = /4[°º]?\s*turno/i.test(turnoVal);
  const calDates = is4TSel ? all4TDates : allDates;

  if (!calDates.length) {
    const c = document.getElementById('cal-picker');
    if (c) c.innerHTML = '<p style="font-size:11px;color:var(--text-light);padding:6px 0">Sem datas carregadas</p>';
    return;
  }

  /* Mês inicial: último dia disponível */
  if (calYear === null) {
    const last = new Date(calDates[calDates.length - 1] + 'T12:00:00');
    calYear  = last.getFullYear();
    calMonth = last.getMonth();
  }

  renderCal('cal-picker', new Set(calDates), selectedDates, calYear, calMonth, {
    onToggle: iso => {
      if (selectedDates.has(iso)) selectedDates.delete(iso);
      else selectedDates.add(iso);
      renderCalendar();
      applyFilters();
    },
    onPrev: () => {
      calMonth--;
      if (calMonth < 0) { calMonth = 11; calYear--; }
      renderCalendar();
    },
    onNext: () => {
      calMonth++;
      if (calMonth > 11) { calMonth = 0; calYear++; }
      renderCalendar();
    },
    onClear: () => {
      selectedDates.clear();
      renderCalendar();
      applyFilters();
    },
  });
}

function _hideSkeleton() {
  const cal = document.getElementById('cal-picker');
  if (cal && cal.querySelector('.skel-cal')) cal.innerHTML = '';
}

function showDiarioZero() {
  _hideSkeleton();
  const ws = document.getElementById('workspace');
  const ov = document.getElementById('zero-state-overlay');
  if (ws) ws.hidden = true;
  if (ov) ov.hidden = false;
}

(function initDiario() {
  const cached = sessionStorage.getItem('diario_data');
  if (cached) {
    try { initFromData(JSON.parse(cached)); return; }
    catch { /* cache corrompido */ }
  }
  showDiarioZero();
})();
