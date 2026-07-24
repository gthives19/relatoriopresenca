function escHtml(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

const DAY_ORDER = ['Segunda-feira', 'Terça-feira', 'Quarta-feira', 'Quinta-feira', 'Sexta-feira'];
const DAY_SHORT = { 'Segunda-feira': 'Seg', 'Terça-feira': 'Ter', 'Quarta-feira': 'Qua', 'Quinta-feira': 'Qui', 'Sexta-feira': 'Sex' };
const IS_4T = turno => /4[°º]?\s*turno/i.test(turno || '');

let masterColabs = {};
let pontoData = [];
let allRecords = [];
let all4TRecords = [];
let allDates = [];
let allMaquinas = [];
let allVagas = [];
let allColabs = [];
let allRealocSheet = [];           /* realocações vindas da planilha (Rodizio_Funcionarios) */
let allRealoc = [];                /* mescla: planilha + criadas pelo usuário na interface */
let ordemByRecurso = {};
let all4TDates = [];
let selectedDates = new Set();
let sortCol = null;   /* 'recurso' | 'mat' | 'nome' | 'turno' | 'hp' | 'ht' */
let sortDir = 'asc';

/* ── FILTROS DE COLUNA (estilo Excel) ── */
const colFilters = {};          /* colKey → Set<string> | null */
let _lastColabView = [];     /* snapshot para popular popups */
let _lastActiveDates = [];

function colCellValue(c, colKey, activeDates) {
  if (colKey === 'recurso') return c.recurso || '—';
  if (colKey === 'mat') return String(c.mat);
  if (colKey === 'nome') return c.nome || '';
  if (colKey === 'turno') return c.turno || '';
  if (colKey === 'hp') return c.hp || '—';
  if (colKey === 'ht') return c.ht || '—';
  if (colKey === 'he') return c.he || '—';
  if (colKey === 'motivo') return '';
  if (colKey === 'hperd') return c.hperd > 0 ? c.hperd.toFixed(1) + 'h' : '—';
  if (['e1', 's1', 'e2', 's2', 'e3', 's3', 'e4', 's4'].includes(colKey)) return c[colKey] || '—';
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
  const active = colFilters[colKey] || new Set(allVals);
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
  popup.style.top = (rect.bottom + 2) + 'px';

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
    { th: 'th-mat', key: 'mat' },
    { th: 'th-nome', key: 'nome' },
    ...activeDates.map((_, i) => ({ th: `th-d${i}`, key: `day${i}` })),
    { th: 'th-hp', key: 'hp' },
    { th: 'th-ht', key: 'ht' },
    { th: 'th-he', key: 'he' },
    { th: 'th-obs', key: 'motivo' },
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

/* ═══════════════════════════════════════════════════════════════════════
   REALOCAÇÃO TEMPORÁRIA — funcionalidade operacional pela interface
   Reaproveita a estrutura Rodizio_Funcionarios. As realocações criadas pelo
   usuário ficam em sessionStorage ('realoc_overlay') e são mescladas, em tempo
   de render, com as que vieram da planilha. O mapa reflete a ocupação REAL.
   ═══════════════════════════════════════════════════════════════════════ */
const REALOC_KEY = 'realoc_overlay';
let _realocIndex = {};                 /* "matN|data" → realocação efetiva */

function getUserRealoc() {
  try { const a = JSON.parse(sessionStorage.getItem(REALOC_KEY) || '[]'); return Array.isArray(a) ? a : []; }
  catch { return []; }
}
function saveUserRealoc(arr) { sessionStorage.setItem(REALOC_KEY, JSON.stringify(arr)); }

/* Mescla planilha + usuário (usuário sobrepõe; registro com cancel:true remove). */
function rebuildRealoc() {
  const idx = {};
  allRealocSheet.forEach(rl => { if (rl && rl.mat != null && rl.data) idx[parseInt(rl.mat) + '|' + rl.data] = rl; });
  getUserRealoc().forEach(rl => {
    if (!rl || rl.mat == null || !rl.data) return;
    const k = parseInt(rl.mat) + '|' + rl.data;
    if (rl.cancel) delete idx[k]; else idx[k] = rl;
  });
  _realocIndex = idx;
  allRealoc = Object.values(idx);
  applyRealocOverlay();
}

/* Recalcula recurso/realocado/função/ordem de TODOS os registros a partir da
   lotação de cadastro + índice mesclado. Idempotente (reverte ao cancelar). */
function applyRealocOverlay() {
  const idx = _realocIndex;
  const apply = recs => recs.forEach(r => {
    const rl = idx[parseInt(r.mat) + '|' + r.data];
    if (rl && rl.destino) {
      r.recurso = rl.destino;
      r.realocado = true;
      r.funcao = rl.funcao || 'Realocado';
      r.recursoOrigem = rl.origem || r.recursoCadastro || '';
      r.ordem = (ordemByRecurso[(rl.destino || '').toUpperCase()] ?? (r.ordemCadastro ?? r.ordem)) + 0.5;
    } else {
      r.recurso = r.recursoCadastro || r.recurso;
      r.realocado = false;
      r.funcao = '';
      r.recursoOrigem = '';
      r.ordem = (r.ordemCadastro != null ? r.ordemCadastro : r.ordem);
    }
  });
  apply(allRecords); apply(all4TRecords);
}

/* Realocação ativa de um colaborador numa data (ou null). */
function findActiveRealoc(mat, data) { return _realocIndex[parseInt(mat) + '|' + data] || null; }

/* Cria/atualiza uma realocação e atualiza o mapa imediatamente. */
function addRealoc(reg) {
  const arr = getUserRealoc().filter(r => !(parseInt(r.mat) === parseInt(reg.mat) && r.data === reg.data));
  arr.push(reg);
  saveUserRealoc(arr);
  refreshRealoc();
}

/* Retorna o colaborador à máquina de origem (cancela a realocação daquela data). */
function cancelRealoc(mat, data) {
  const matN = parseInt(mat);
  let arr = getUserRealoc().filter(r => !(parseInt(r.mat) === matN && r.data === data));
  /* se a realocação veio da planilha, grava um "tombstone" para neutralizá-la */
  if (allRealocSheet.some(rl => parseInt(rl.mat) === matN && rl.data === data))
    arr.push({ mat: matN, data, cancel: true, criadoEm: new Date().toISOString() });
  saveUserRealoc(arr);
  refreshRealoc();
}

/* Recalcula tudo e re-renderiza o mapa. */
function refreshRealoc() {
  rebuildRealoc();
  if (typeof applyFilters === 'function') applyFilters();
  if (typeof renderKpiEstamparia === 'function') renderKpiEstamparia();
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

  const isWeekday = iso => { const d = new Date(iso + 'T12:00:00').getDay(); return d >= 1 && d <= 5; };
  const is4TWeekday = iso => { const d = new Date(iso + 'T12:00:00').getDay(); return d >= 1 && d <= 6; };
  allRecords = data.records.filter(r => isWeekday(r.data) && !IS_4T(r.turno));
  all4TRecords = data.records.filter(r => is4TWeekday(r.data) && IS_4T(r.turno));
  allDates = [...new Set(allRecords.map(r => r.data))].sort();
  all4TDates = [...new Set(all4TRecords.filter(r => new Date(r.data + 'T12:00:00').getDay() !== 6).map(r => r.data))].sort();
  allMaquinas = Array.isArray(data.maquinas) ? data.maquinas : [];
  allVagas = Array.isArray(data.vagas) ? data.vagas : [];
  allColabs = Array.isArray(data.colabs) ? data.colabs : [];
  allRealocSheet = Array.isArray(data.realocacoes) ? data.realocacoes : [];
  ordemByRecurso = data.ordemByRecurso || {};
  rebuildRealoc();          /* mescla planilha + realocações do usuário e aplica no mapa */
  selectedDates.clear();
  calYear = null; calMonth = null;

  populateFilters(data);
  renderCalendar();
  updateDateHeaders();
  applyFilters();
}

function populateFilters(data) {
  const setorContainer = document.getElementById('filterSetorList');
  if (setorContainer) {
    setorContainer.innerHTML = '';
    data.setores.forEach(s => {
      const lbl = document.createElement('label');
      lbl.style.display = 'flex';
      lbl.style.alignItems = 'center';
      lbl.style.gap = '6px';
      lbl.style.fontSize = '13px';
      lbl.style.color = '#374151';
      lbl.style.cursor = 'pointer';
      lbl.style.margin = '0';
      lbl.style.padding = '2px 0';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.value = s;
      cb.onchange = applyFilters;

      lbl.appendChild(cb);
      lbl.appendChild(document.createTextNode(s));
      setorContainer.appendChild(lbl);
    });
  }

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

function toggleSetorDropdown() {
  const list = document.getElementById('filterSetorList');
  if (list) {
    list.style.display = list.style.display === 'none' ? 'flex' : 'none';
  }
}

document.addEventListener('click', function(e) {
  const container = document.getElementById('filterSetorContainer');
  if (container && !container.contains(e.target)) {
    const list = document.getElementById('filterSetorList');
    if (list) list.style.display = 'none';
  }
});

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
  const PUNCH_KEYS = ['e1', 's1', 'e2', 's2', 'e3', 's3', 'e4', 's4'];
  records.forEach(r => {
    const key = r.mat;
    if (!map[key]) {
      map[key] = {
        mat: r.mat, recurso: r.recurso, nome: r.nome, setor: r.setor, turno: r.turno,
        ordem: r.ordem,
        realocado: r.realocado, funcao: r.funcao, recursoOrigem: r.recursoOrigem, recursoCadastro: r.recursoCadastro,
        days: {}, _hpMin: 0, _htMin: 0, _heMin: 0,
        hp: r.horas_previstas, ht: r.horas_trabalhadas, he: r.horas_extras,
        hperd: 0, motivo: r.motivo,
        e1: '', s1: '', e2: '', s2: '', e3: '', s3: '', e4: '', s4: '',
        _latestDate: ''
      };
    }
    /* Acumula em minutos (para modo soma) */
    map[key]._hpMin += toMin(r.horas_previstas);
    map[key]._htMin += toMin(r.horas_trabalhadas);
    map[key]._heMin += toMin(r.horas_extras || '00:00');
    /* Padrão: mantém o valor da data mais recente */
    if (r.data >= (map[key]._latestDate || '')) {
      if (r.horas_previstas) map[key].hp = r.horas_previstas;
      if (r.horas_trabalhadas) map[key].ht = r.horas_trabalhadas;
      if (r.horas_extras) map[key].he = r.horas_extras;
    }
    map[key].hperd += (r.horas_perdidas || 0);

    /* Recurso/realocação refletem a data mais recente do período exibido
       (ex.: colaborador realocado hoje aparece na máquina de destino) */
    if (r.data >= (map[key]._recDate || '')) {
      map[key]._recDate = r.data;
      map[key].recurso = r.recurso;
      map[key].realocado = r.realocado;
      map[key].funcao = r.funcao;
      map[key].recursoOrigem = r.recursoOrigem;
      map[key].recursoCadastro = r.recursoCadastro;
      map[key].ordem = r.ordem;
    }

    /* Guarda status, horários e horas por data (para o modal) */
    map[key].days[r.data] = {
      status: r.status, dia: r.dia, motivo: r.motivo,
      hp: r.horas_previstas, ht: r.horas_trabalhadas, he: r.horas_extras, hperd: r.horas_perdidas || 0,
      e1: r.e1 || '', s1: r.s1 || '', e2: r.e2 || '', s2: r.s2 || '',
      e3: r.e3 || '', s3: r.s3 || '', e4: r.e4 || '', s4: r.s4 || '',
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
    he: somarHoras ? toHHMM(c._heMin) : c.he,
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
  const maxDow = 5;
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
  const selSetor = document.getElementById('filterSetorList');
  if(selSetor) Array.from(selSetor.querySelectorAll('input[type="checkbox"]')).forEach(cb => cb.checked = false);
  document.getElementById('filterTurno').value = '';
  document.getElementById('filterStatus').value = '';
  selectedDates.clear();
  renderCalendar();
  applyFilters();
}

/* Helper para pegar setores selecionados */
function getSelectedSetores() {
  const container = document.getElementById('filterSetorList');
  if (!container) return [];
  return Array.from(container.querySelectorAll('input[type="checkbox"]:checked')).map(cb => cb.value).filter(Boolean);
}

/* Título da seção conforme filtros: "[Setor] - [Turno]" (só setor / só turno / ou padrão) */
function updatePaneTitle() {
  const el = document.querySelector('.pane-title');
  if (!el) return;
  const selectedSetores = getSelectedSetores();
  const setor = selectedSetores.length > 0 ? selectedSetores.join(', ') : '';
  const turnoRaw = (document.getElementById('filterTurno') || {}).value || '';
  const turno = turnoRaw
    ? turnoRaw.split(' ').map(w => w ? w[0].toUpperCase() + w.slice(1) : w).join(' ')  // "1º turno" → "1º Turno"
    : '';
  const parts = [setor, turno].filter(Boolean);
  el.textContent = parts.length ? parts.join(' - ') : 'Colaboradores — Presença';
}

function applyFilters() {
  const selectedSetores = getSelectedSetores();
  const setorTextEl = document.getElementById('filterSetorText');
  if (setorTextEl) {
    if (selectedSetores.length === 0) {
      setorTextEl.textContent = 'Todos os Setores';
    } else if (selectedSetores.length === 1) {
      setorTextEl.textContent = selectedSetores[0];
    } else {
      setorTextEl.textContent = `${selectedSetores.length} setores`;
    }
  }
  const turno = document.getElementById('filterTurno').value;
  const status = document.getElementById('filterStatus').value;
  const search = document.getElementById('searchBox').value.toLowerCase().trim();

  const is4TSelected = IS_4T(turno);
  const disclaimer = document.getElementById('ia-4t-disclaimer');
  if (disclaimer) disclaimer.hidden = !is4TSelected;
  const sourceRecords = is4TSelected ? all4TRecords : allRecords;
  renderCalendar();

  const activeDates = getActiveDates();
  const activeDateSet = new Set(activeDates);
  renderMaquinas(activeDates);
  renderKpiEstamparia(activeDates);
  updatePaneTitle();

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
    if (selectedSetores.length > 0 && !selectedSetores.includes(r.setor)) return false;
    if (turno && r.turno !== turno) return false;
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
  _lastColabView = colabView;
  _lastActiveDates = activeDates;
  colabView = applyColFilters(colabView, activeDates);

  if (sortCol) {
    const _sortMin = hhmm => { if (!hhmm) return -1; const [h, m] = hhmm.split(':').map(Number); return h * 60 + (m || 0); };
    colabView.sort((a, b) => {
      let va, vb;
      if (sortCol === 'mat') { va = parseInt(a.mat) || 0; vb = parseInt(b.mat) || 0; }
      else if (sortCol === 'hp') { va = _sortMin(a.hp); vb = _sortMin(b.hp); }
      else if (sortCol === 'ht') { va = _sortMin(a.ht); vb = _sortMin(b.ht); }
      else if (sortCol === 'he') { va = _sortMin(a.he); vb = _sortMin(b.he); }
      else { va = (a[sortCol] || ''); vb = (b[sortCol] || ''); }
      
      if (va !== vb) {
        if (typeof va === 'number' && typeof vb === 'number') return sortDir === 'asc' ? va - vb : vb - va;
        return sortDir === 'asc' ? va.localeCompare(vb, 'pt-BR') : vb.localeCompare(va, 'pt-BR');
      }
      return 0;
    });
  } else {
    /* Ordem padrão: sequência operacional dos recursos (ordem das linhas no arquivo) */
    colabView.sort((a, b) => (a.ordem ?? 1e9) - (b.ordem ?? 1e9));
  }

  const maxDayCols = 5;
  for (let i = 0; i < 6; i++) {
    const th = document.getElementById('th-d' + i);
    if (!th) continue;
    if (i < maxDayCols && activeDates[i]) {
      const dt = new Date(activeDates[i] + 'T12:00:00');
      const dayFull = dt.toLocaleDateString('pt-BR', { weekday: 'long' }).toUpperCase();
      const dayFmt = dt.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' });
      th.innerHTML = dayFull;
      th.style.display = '';
      th.dataset.date = activeDates[i];
    } else {
      th.style.display = 'none';
    }
  }

  renderTable(colabView, activeDates);
  injectFilterButtons(activeDates);
  updateStats(filtered, activeDates);
}

/* Máquinas paradas por FALTA DE OPERADOR e sem colaborador no recurso →
   linhas sintéticas "Falta Colaborador" (Recurso preenchido com o equipamento). */
function _faltaColabRows(activeDates) {
  if (!allVagas.length || !allMaquinas.length) return [];
  const statusFil = (document.getElementById('filterStatus') || {}).value || '';
  if (statusFil) return [];                                    // filtro de status ativo → não mistura linhas sintéticas
  const turnoFil = (document.getElementById('filterTurno') || {}).value || '';
  const selectedSetores = getSelectedSetores();
  const search = ((document.getElementById('searchBox') || {}).value || '').toLowerCase().trim();
  const dset = new Set(activeDates);

  /* recursos parados por falta de operador nas datas ativas */
  const recParadoFalta = new Set();
  allMaquinas.forEach(m => {
    const faltaOper = /falta/i.test(m.motivo || '') && /oper|aux|colab/i.test(m.motivo || '');
    if (m.data && dset.has(m.data) && faltaOper) recParadoFalta.add((m.maquina || '').toUpperCase());
  });
  if (!recParadoFalta.size) return [];

  /* 1 linha por vaga aberta desses recursos, respeitando filtros de turno/setor/busca */
  return allVagas.filter(v => {
    const rec = (v.recurso || '').toUpperCase();
    if (!recParadoFalta.has(rec)) return false;
    if (turnoFil && v.turno !== turnoFil) return false;
    if (selectedSetores.length > 0 && !selectedSetores.includes(v.setor)) return false;
    if (search && !(rec.toLowerCase().includes(search) || (v.obs || '').toLowerCase().includes(search))) return false;
    return true;
  });
}

/* Origem de realocação que ficou SEM operador presente → linha "(VAZIO)" mantendo o status da máquina */
function _vazioRealocRows(activeDates, colabList) {
  if (!allRealoc.length) return [];
  const statusFil = (document.getElementById('filterStatus') || {}).value || '';
  if (statusFil) return [];
  const turnoFil = (document.getElementById('filterTurno') || {}).value || '';
  const selectedSetores = getSelectedSetores();
  const dset = new Set(activeDates);
  /* "titular presente" = colaborador cuja máquina de cadastro é a própria máquina onde
     está exibido. Um realocado vindo de fora (cadastro ≠ recurso) NÃO preenche o slot do
     titular — então a posição dele continua sendo exibida como (VAZIO). */
  const titularPresente = new Set(
    colabList
      .filter(c => (c.recurso || '').toUpperCase() === (c.recursoCadastro || '').toUpperCase())
      .map(c => (c.recurso || '').toUpperCase())
  );
  /* máquina já coberta por OUTRO colaborador realocado para ela → não é (VAZIO) */
  const maqsCobertas = new Set(
    colabList.filter(c => c.realocado).map(c => (c.recurso || '').toUpperCase())
  );
  const paradaInfo = {};
  allMaquinas.forEach(m => {
    if (!m.data || !dset.has(m.data) || /resolv/i.test(m.status || '')) return;
    const rec = (m.maquina || '').toUpperCase();
    if (!paradaInfo[rec]) paradaInfo[rec] = { motivo: m.motivo || '', status: m.status || '' };
  });
  const out = [], seen = new Set();
  allRealoc.forEach(rl => {
    if (!rl.data || !dset.has(rl.data)) return;
    const orig = (rl.origem || '').toUpperCase();
    if (!orig || titularPresente.has(orig) || maqsCobertas.has(orig) || seen.has(orig)) return;   // titular ainda na máquina, ou coberta por outro realocado → não é vazio
    const _eq = (a, b) => (a || '').toString().trim().toLowerCase() === (b || '').toString().trim().toLowerCase();
    if (turnoFil && !_eq(rl.turno, turnoFil)) return;
    if (selectedSetores.length > 0 && !selectedSetores.includes(rl.setor)) return;
    seen.add(orig);
    out.push({ recurso: rl.origem, ordem: ordemByRecurso[orig] ?? 1e9, parada: paradaInfo[orig] || null });
  });
  return out;
}

/* Colaboradores de férias (titulares) → nunca ocupam uma linha normal, sempre vão
   para o final da listagem — cobertos por um realocado ou não. */
function _feriasColabRows(activeDates, colabList) {
  return colabList.filter(c => {
    const hasFerias = activeDates.some(d => c.days[d] && c.days[d].status === 'FÉRIAS');
    return hasFerias && !c.realocado;
  });
}

/* Dentre os de férias, só os que AINDA não têm cobertura geram a linha sintética
   "Aguardando Realocação" no lugar do recurso (some quando alguém é realocado p/ lá). */
function _feriasAguardandoRows(feriasColabs, colabList) {
  const maqsCobertas = new Set(
    colabList.filter(c => c.realocado).map(c => (c.recurso || '').toUpperCase())
  );
  return feriasColabs.filter(c => !maqsCobertas.has((c.recursoCadastro || c.recurso || '').toUpperCase()));
}

/* Coluna OBSERVAÇÃO temporariamente esvaziada (sem texto algum) a pedido do usuário */
function _obsText(m) {
  return '';
}

function renderTable(colabList, activeDates) {
  const tbody = document.getElementById('tbody');
  if (!tbody) return;

  const faltaColab = _faltaColabRows(activeDates);
  const vazioColab = _vazioRealocRows(activeDates, colabList);
  const feriasColabs = _feriasColabRows(activeDates, colabList);
  const feriasVazio = _feriasAguardandoRows(feriasColabs, colabList);
  const feriasMatSet = new Set(feriasColabs.map(c => c.mat));
  const normalColabs = colabList.filter(c => !feriasMatSet.has(c.mat));

  if (normalColabs.length === 0 && faltaColab.length === 0 && vazioColab.length === 0 && feriasColabs.length === 0) {
    tbody.innerHTML = '<tr><td colspan="14"><div class="empty"><div class="e-icon">🔍</div><p>Nenhum colaborador encontrado com os filtros aplicados.</p></div></td></tr>';
    return;
  }

  /* máquinas paradas (não resolvidas) → mapa por RECURSO e por DATA, p/ marcar a célula do dia certo */
  const recParadoByDate = {};
  allMaquinas.forEach(m => {
    if (!m.data || /resolv/i.test(m.status || '')) return;
    const rec = (m.maquina || '').toUpperCase();
    (recParadoByDate[rec] || (recParadoByDate[rec] = {}))[m.data] = { status: m.status || '', motivo: m.motivo || '' };
  });

  /* linha de colaborador (operador) */
  const renderOp = (c, seqNum) => {
    const recUp = (c.recurso || '').toUpperCase();
    const dayCells = activeDates.map((d) => {
      const dayData = c.days[d];
      let inner;
      if (!dayData) inner = '<span class="badge badge-ausente">AUSENTE</span>';
      else if (dayData.status === 'EM ANDAMENTO') inner = '<span class="badge badge-andamento">EM ANDAMENTO</span>';
      else if (dayData.status === 'AGUARDANDO') inner = '<span class="badge badge-aguardando">AGUARDANDO</span>';
      else if (dayData.status === 'PRESENTE') {
        const today = new Date().toISOString().split('T')[0];
        inner = (d < today && dayData.ht)
          ? `<span class="badge badge-horas">${escHtml(dayData.ht)}</span>`
          : '<span class="badge badge-presente">PRESENTE</span>';
      }
      else if (dayData.status === 'FÉRIAS') inner = '<span class="badge badge-ferias">FÉRIAS</span>';
      else if (dayData.status === 'AFASTAMENTO') inner = '<span class="badge badge-afastamento">AFASTAMENTO</span>';
      else if (dayData.status === 'CURSO') inner = '<span class="badge badge-curso">CURSO</span>';
      else inner = '<span class="badge badge-ausente">AUSENTE</span>';

      /* selo "PARADA" SÓ no dia em que a máquina ficou parada E não está coberta por realocação */
      const mp = !c.realocado && recParadoByDate[recUp] && recParadoByDate[recUp][d];
      const paradaBadge = mp
        ? `<span class="badge badge-maq-parada" title="Máquina parada — ${escHtml(mp.motivo)} (${escHtml(mp.status)})">PARADA</span>`
        : '';
      return `<td class="td-day">${inner}${paradaBadge}</td>`;
    });
    while (dayCells.length < 5) dayCells.push('<td class="td-day" hidden></td>');
    /* realocado cobrindo a máquina → não pinta de vermelho (posição coberta) */
    const temParada = !c.realocado && recParadoByDate[recUp] && activeDates.some(d => recParadoByDate[recUp][d]);
    return `<tr${temParada ? ' class="tr-maq-parada"' : ''}>
      <td class="td-seq">${seqNum}</td>
      <td class="td-recurso">${c.recurso || '—'}</td>
      <td class="td-mat">${c.mat}</td>
      <td class="td-nome td-nome--link" title="Clique para ver horários" data-mat="${c.mat}">${c.nome}${c.realocado ? `<br><span class="badge badge-realoc" title="Realocado de ${escHtml(c.recursoOrigem || '')}">${escHtml(c.funcao || 'Realocado')}</span>` : ''}</td>
      ${dayCells.join('')}
      <td class="td-h prev">${c.hp || '—'}</td>
      <td class="td-h ${c.ht ? 'trab' : 'perd'}">${c.ht || '00:00'}</td>
      <td class="td-h ext">${c.he || '00:00'}</td>
      <td class="td-obs" title="${_obsText(c.motivo)}">${_obsText(c.motivo)}</td>
    </tr>`;
  };

  /* linha sintética "Falta Colaborador" (máquina parada por falta de operador) */
  const renderFalta = (f) => {
    const dayCells = activeDates.map(() => `<td class="td-day" style="color:#000">–</td>`);
    while (dayCells.length < 5) dayCells.push('<td class="td-day" hidden></td>');
    const obsTxt = escHtml(f.obs || 'Vaga aberta');
    return `<tr class="tr-maq-parada tr-falta-colab">
      <td class="td-seq">–</td>
      <td class="td-recurso td-recurso--parada">${escHtml(f.recurso)} <span class="maq-flag" title="${obsTxt}">PARADA</span></td>
      <td class="td-mat">—</td>
      <td class="td-nome td-falta-colab" title="${obsTxt}">Falta Colaborador</td>
      ${dayCells.join('')}
      <td class="td-h prev">—</td>
      <td class="td-h perd">—</td>
      <td class="td-h perd">—</td>
      <td class="td-obs"></td>
    </tr>`;
  };

  /* linha "(VAZIO)" — posição sem operador (ex.: titular realocado); mantém o status da máquina */
  const renderVazio = (v) => {
    const dayCells = activeDates.map(() => `<td class="td-day" style="color:#000">–</td>`);
    while (dayCells.length < 5) dayCells.push('<td class="td-day" hidden></td>');
    const motivo = v.parada ? `${v.parada.motivo} (${v.parada.status})` : 'Operador realocado temporariamente';
    return `<tr class="tr-maq-parada tr-falta-colab">
      <td class="td-seq">–</td>
      <td class="td-recurso td-recurso--parada">${escHtml(v.recurso)}</td>
      <td class="td-mat">—</td>
      <td class="td-nome td-falta-colab">-</td>
      ${dayCells.join('')}
      <td class="td-h prev">—</td>
      <td class="td-h perd">—</td>
      <td class="td-h perd">—</td>
      <td class="td-obs" title="${escHtml(motivo)}">${escHtml(motivo)}</td>
    </tr>`;
  };

  /* linha sintética: recurso do titular de férias — aguardando realocação */
  const renderFeriasVazio = (c) => {
    const dayCells = activeDates.map(() =>
      `<td class="td-day" style="color:var(--text-muted)">–</td>`
    );
    while (dayCells.length < 5) dayCells.push('<td class="td-day" hidden></td>');
    return `<tr class="tr-ferias-vazio">
      <td class="td-seq">–</td>
      <td class="td-recurso">${escHtml(c.recursoCadastro || c.recurso || '—')}</td>
      <td class="td-mat">—</td>
      <td class="td-nome td-nome--ferias">Aguardando Realocação<span class="ferias-hint">Férias do titular</span></td>
      ${dayCells.join('')}
      <td class="td-h prev">—</td>
      <td class="td-h perd">—</td>
      <td class="td-h perd">—</td>
      <td class="td-obs"></td>
    </tr>`;
  };

  /* linha de colaborador em férias — aparece no final da listagem, sem ocupar recurso */
  const renderFeriasColab = (c) => {
    const dayCells = activeDates.map(d => {
      const dayData = c.days[d];
      const cls = dayData && dayData.status === 'FÉRIAS' ? 'badge-ferias' : 'badge-ausente';
      const txt = dayData ? (dayData.status || 'AUSENTE') : 'AUSENTE';
      return `<td class="td-day"><span class="badge ${cls}">${txt}</span></td>`;
    });
    while (dayCells.length < 5) dayCells.push('<td class="td-day" hidden></td>');
    return `<tr class="tr-ferias-vazio">
      <td class="td-seq">–</td>
      <td class="td-recurso" style="color:var(--text-muted)">—</td>
      <td class="td-mat">${escHtml(String(c.mat))}</td>
      <td class="td-nome td-nome--ferias">${escHtml(c.nome || '')}</td>
      ${dayCells.join('')}
      <td class="td-h prev">—</td>
      <td class="td-h perd">—</td>
      <td class="td-h perd">—</td>
      <td class="td-obs" title="${_obsText(c.motivo)}">${_obsText(c.motivo)}</td>
    </tr>`;
  };

  /* lista unificada: operadores + "Aguardando Realocação" (férias titular) + Falta + VAZIO + colabs de férias ao final */
  const items = [
    ...normalColabs.map(c => ({ ordem: c.ordem ?? 1e9, op: c })),
    ...feriasVazio.map(c => ({ ordem: c.ordem ?? 1e9, ferias: c })),
    ...faltaColab.map(f => ({ ordem: f.ordem ?? 1e9, falta: f })),
    ...vazioColab.map(v => ({ ordem: v.ordem ?? 1e9, vazio: v })),
    ...feriasColabs.map(c => ({ ordem: 2e9, feriasColab: c })),
  ];
  if (!sortCol) items.sort((a, b) => a.ordem - b.ordem);
  let _seq = 0;
  const htmlRows = items.map(it =>
    it.op ? renderOp(it.op, ++_seq) :
      it.ferias ? renderFeriasVazio(it.ferias) :
        it.feriasColab ? renderFeriasColab(it.feriasColab) :
          it.falta ? renderFalta(it.falta) :
            renderVazio(it.vazio)
  ).join('');

  /* P11 — fade rápido antes de trocar conteúdo */
  tbody.classList.add('filtering');
  requestAnimationFrame(() => {
    tbody.innerHTML = htmlRows;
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

/* ── UI de realocação (dentro do modal do colaborador) ── */
const FUNCOES_REALOC = ['Operador Principal', 'Ajudante', 'Apoio', 'Cobertura Temporária'];

function _recursoOptions() {
  const recs = Object.keys(ordemByRecurso).sort((a, b) => ordemByRecurso[a] - ordemByRecurso[b]);
  return ['<option value="">— selecione —</option>']
    .concat(recs.map(r => `<option value="${escHtml(r)}">${escHtml(r)}</option>`)).join('');
}

function _realocSectionHtml(dates, origem) {
  const datasDesc = [...dates].sort().reverse();
  const dateOpts = datasDesc.map(d => {
    const dt = new Date(d + 'T12:00:00');
    return `<option value="${d}">${dt.toLocaleDateString('pt-BR', { weekday: 'short', day: '2-digit', month: '2-digit' })}</option>`;
  }).join('');
  const resp = (localStorage.getItem('realoc_user') || '');
  return `
  <div class="rl-section">
    <div class="rl-head">
      <span class="rl-title">⇄ Realocação temporária</span>
      <span class="rl-sub">Máquina de origem (cadastro): <b>${escHtml(origem || '—')}</b></span>
    </div>
    <div id="rl-status"></div>
    <form id="rl-form" class="rl-form" autocomplete="off">
      <div class="rl-row">
        <label class="rl-field"><span>Data</span><select id="rl-data" class="fb-select">${dateOpts}</select></label>
        <label class="rl-field"><span>Máquina destino</span><select id="rl-destino" class="fb-select">${_recursoOptions()}</select></label>
        <label class="rl-field"><span>Função no destino</span><select id="rl-funcao" class="fb-select">${FUNCOES_REALOC.map(f => `<option value="${f}">${f}</option>`).join('')}</select></label>
      </div>
      <div class="rl-row">
        <label class="rl-field rl-field--grow"><span>Responsável</span><input id="rl-resp" class="rl-input" type="text" placeholder="quem está realocando" value="${escHtml(resp)}"></label>
        <div class="rl-actions">
          <button type="button" id="rl-return" class="rl-btn rl-btn--ghost" hidden>↩ Retornar à origem</button>
          <button type="submit" id="rl-confirm" class="rl-btn rl-btn--ok">Confirmar realocação</button>
        </div>
      </div>
    </form>
  </div>`;
}

function _wireRealocSection(mat, first) {
  const form = document.getElementById('rl-form');
  if (!form) return;
  const selData = document.getElementById('rl-data');
  const selDest = document.getElementById('rl-destino');
  const selFunc = document.getElementById('rl-funcao');
  const inpResp = document.getElementById('rl-resp');
  const btnRet = document.getElementById('rl-return');
  const statusEl = document.getElementById('rl-status');
  const origem = (first.recursoCadastro || first.recurso || '').toUpperCase();

  const sync = () => {
    const ativa = findActiveRealoc(mat, selData.value);
    if (ativa && ativa.destino) {
      statusEl.innerHTML = `<div class="rl-active">Hoje em <b>${escHtml(ativa.destino)}</b> como <b>${escHtml(ativa.funcao || 'Realocado')}</b>${ativa.responsavel ? ` · por ${escHtml(ativa.responsavel)}` : ''}. Confirmar de novo <b>altera</b>; "Retornar" desfaz.</div>`;
      selDest.value = String(ativa.destino).toUpperCase();
      if ([...selFunc.options].some(o => o.value === ativa.funcao)) selFunc.value = ativa.funcao;
      btnRet.hidden = false;
    } else {
      statusEl.innerHTML = '';
      btnRet.hidden = true;
    }
  };
  selData.addEventListener('change', sync);
  sync();

  form.addEventListener('submit', e => {
    e.preventDefault();
    const data = selData.value;
    const destino = (selDest.value || '').toUpperCase().trim();
    const funcao = selFunc.value;
    const resp = (inpResp.value || '').trim();
    if (!destino) { alert('Selecione a máquina de destino.'); return; }
    if (destino === origem) { alert('A máquina de destino deve ser diferente da origem.'); return; }
    if (resp) localStorage.setItem('realoc_user', resp);
    addRealoc({
      mat: parseInt(mat), nome: first.nome, origem, destino, funcao,
      motivo: `${funcao} - ${origem}→${destino}`,
      data, turno: first.turno || '', setor: first.setor || '',
      responsavel: resp || '—', criadoEm: new Date().toISOString(),
    });
    closeColabModal();
  });

  btnRet.addEventListener('click', () => { cancelRealoc(mat, selData.value); closeColabModal(); });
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
  const PUNCH_LABELS = ['1ª Entrada', '1ª Saída', '2ª Entrada', '2ª Saída',
    '3ª Entrada', '3ª Saída', '4ª Entrada', '4ª Saída'];
  const PUNCH_KEYS = ['e1', 's1', 'e2', 's2', 'e3', 's3', 'e4', 's4'];

  /* Índice rápido: data → record */
  const recByDate = {};
  records.forEach(r => { recByDate[r.data] = r; });

  /* Descobre quantos pares de batida existem */
  let maxPairs = 1;
  dates.forEach(iso => {
    const rec = recByDate[iso];
    if (!rec) return;
    for (let i = 3; i >= 0; i--) {
      if (rec[PUNCH_KEYS[i * 2]] || rec[PUNCH_KEYS[i * 2 + 1]]) {
        maxPairs = Math.max(maxPairs, i + 1); break;
      }
    }
  });

  /* Cabeçalho com colunas separadas por entrada/saída */
  let pairHeaders = '';
  for (let i = 0; i < maxPairs; i++)
    pairHeaders += `<th>${i + 1}ª Entrada</th><th>${i + 1}ª Saída</th>`;

  const tableRows = dates.map(iso => {
    const rec = recByDate[iso];
    if (!rec) return '';
    const dt = new Date(iso + 'T12:00:00');
    const dLabel = dt.toLocaleDateString('pt-BR', { weekday: 'long', day: '2-digit', month: '2-digit' });
    const statusCls = rec.status === 'PRESENTE' ? 'cm-badge--pres'
      : rec.status === 'EM ANDAMENTO' ? 'cm-badge--and'
        : rec.status === 'AGUARDANDO' ? 'cm-badge--ag'
          : rec.status === 'FÉRIAS' ? 'cm-badge--fer'
            : rec.status === 'AFASTAMENTO' ? 'cm-badge--afa'
              : rec.status === 'CURSO' ? 'cm-badge--cur'
                : 'cm-badge--aus';

    let pairCells = '';
    for (let i = 0; i < maxPairs; i++) {
      const e = rec[PUNCH_KEYS[i * 2]] || '';
      const s = rec[PUNCH_KEYS[i * 2 + 1]] || '';
      pairCells += `<td class="cm-td-time${e ? '' : ' cm-td-empty'}">${e || '—'}</td>`;
      pairCells += `<td class="cm-td-time${s ? '' : ' cm-td-empty'}">${s || '—'}</td>`;
    }
    const perd = rec.horas_perdidas > 0 ? rec.horas_perdidas.toFixed(1) + 'h' : '—';
    return `<tr>
      <td class="cm-td-dia">${dLabel}</td>
      ${pairCells}
      <td class="cm-td-h">${rec.horas_previstas || '—'}</td>
      <td class="cm-td-h cm-td-trab">${rec.horas_trabalhadas || '—'}</td>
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

  const tableHtml = tableRows ? html : '<p class="modal-empty-msg">Sem dados para os dias selecionados.</p>';
  const origem = (first.recursoCadastro || first.recurso || '');
  document.getElementById('cm-body').innerHTML = tableHtml + _realocSectionHtml(dates, origem);
  _wireRealocSection(mat, first);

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

function renderMaquinas(activeDates) {
  const selectedSetores = getSelectedSetores();
  const turnoVal = (document.getElementById('filterTurno') || {}).value || '';
  const search = ((document.getElementById('searchBox') || {}).value || '').toLowerCase().trim();
  const dset = new Set(activeDates);
  
  const filteredMaquinas = allMaquinas.filter(m => {
    if (m.data && !dset.has(m.data)) return false;
    if (selectedSetores.length > 0 && !selectedSetores.includes(m.setor)) return false;
    if (turnoVal && m.turno !== turnoVal) return false;
    if (search && !(m.maquina.toLowerCase().includes(search) || (m.motivo || '').toLowerCase().includes(search))) return false;
    return true;
  });
  // ... resto da renderização de máquinas ...
}

/* Exporta a visão atual (filtros ativos) como tabela simplificada Mat./Nome/Recurso Fixo/Recurso Realocado */
function generatePDF() {
  const selectedSetores = getSelectedSetores();
  const setor = selectedSetores.length > 0 ? selectedSetores.join(', ') : '';
  const turno = (document.getElementById('filterTurno') || {}).value || '';
  const subtitle = [setor, turno].filter(Boolean).join(' · ');

  const activeDates = _lastActiveDates;
  const colabView = applyColFilters(_lastColabView, activeDates);
  /* Exclui titulares de férias — não estão em nenhum recurso produtivo */
  const toExport = colabView
    .filter(c => {
      const hasFerias = activeDates.some(d => c.days && c.days[d] && c.days[d].status === 'FÉRIAS');
      return !(hasFerias && !c.realocado);
    })
    .sort((a, b) => (a.ordem ?? 1e9) - (b.ordem ?? 1e9));

  if (!toExport.length) { alert('Nenhum colaborador a exportar com os filtros aplicados.'); return; }

  const now = new Date().toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric' });

  const _e = str => String(str == null ? '' : str)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  const rows = toExport.map(c => {
    const recursoRealocado = c.realocado ? _e(c.recurso || '—') : '–';
    const trClass = c.realocado ? ' class="em-realoc"' : '';
    return `<tr${trClass}>
      <td>${_e(String(c.mat).padStart(5, '0'))}</td>
      <td>${_e(c.nome || '—')}</td>
      <td>${_e(c.recursoCadastro || c.recurso || '—')}</td>
      <td>${recursoRealocado}</td>
    </tr>`;
  }).join('');

  const html = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<title>Alocação de Máquinas — ${now}</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600;700&family=IBM+Plex+Sans:wght@400;500;600;700&display=swap');
  *{margin:0;padding:0;box-sizing:border-box}
  body{font-family:'IBM Plex Sans',sans-serif;background:#fff;color:#1e293b;padding:24px 28px}
  h1{font-size:17px;font-weight:700;color:#0d1b3e;margin-bottom:3px}
  .sub{font-size:11px;color:#64748b;margin-bottom:18px}
  table{width:100%;border-collapse:collapse;font-size:12.5px}
  thead tr{background:#bd2024}
  th{padding:9px 13px;text-align:left;font-family:'IBM Plex Sans',sans-serif;font-size:11px;
     font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:rgba(255,255,255,.95);
     border-right:1px solid rgba(255,255,255,.14)}
  th:last-child{border-right:none}
  tbody tr{border-bottom:1px solid #e2e8f0}
  tbody tr:nth-child(even){background:#f8fafc}
  tbody tr:hover{background:#f1f5f9}
  td{padding:8px 13px;font-size:12.5px}
  td:first-child{font-family:'IBM Plex Mono',monospace;font-size:11.5px;color:#64748b}
  .em-realoc td:last-child{font-weight:700;color:#0369a1}
  @media print{body{padding:10px}@page{margin:14mm}}
</style>
</head>
<body>
<h1>Alocação de Colaboradores · ${_e(now)}</h1>
${subtitle ? `<p class="sub">${_e(subtitle)}</p>` : ''}
<table>
  <thead><tr><th>Mat.</th><th>Nome</th><th>Recurso Fixo</th><th>Recurso Realocado</th></tr></thead>
  <tbody>${rows}</tbody>
</table>
</body>
</html>`;

  const win = window.open('', '_blank');
  if (!win) { alert('Permita pop-ups para exportar.'); return; }
  win.document.write(html);
  win.document.close();
}

/* Fecha ao clicar no overlay ou pressionar Esc */
document.addEventListener('DOMContentLoaded', () => {
  /* Ordenação por coluna */
  const sortCols = [
    { id: 'th-recurso', col: 'recurso', label: 'Recurso' },
    { id: 'th-mat', col: 'mat', label: 'Matrícula' },
    { id: 'th-nome', col: 'nome', label: 'Nome Completo' },
    { id: 'th-hp', col: 'hp', label: 'Horas Prev.' },
    { id: 'th-ht', col: 'ht', label: 'Horas Trab.' },
    { id: 'th-he', col: 'he', label: 'Horas Extras' },
    { id: 'th-obs', col: 'motivo', label: 'Observação' },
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
    const hh = String(now.getHours()).padStart(2, '0');
    const mm = String(now.getMinutes()).padStart(2, '0');
    const ss = String(now.getSeconds()).padStart(2, '0');
    const timeEl = document.getElementById('clock-time');
    const dateEl = document.getElementById('clock-date');
    if (timeEl) timeEl.textContent = `${hh}:${mm}:${ss}`;
    if (dateEl) dateEl.textContent = now.toLocaleDateString('pt-BR', { weekday: 'long', day: '2-digit', month: 'long', year: 'numeric' });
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
  const colorMap = { 'var(--green)': '#16a34a', 'var(--gold)': '#f59e0b', 'var(--red)': '#dc2626' };
  const gColor = pct >= 85 ? 'var(--green)' : pct >= 70 ? 'var(--gold)' : 'var(--red)';
  el('gaugeArc')?.setAttribute('stroke-dasharray', fill.toFixed(1) + ' ' + circ.toFixed(1));
  el('gaugeArc')?.setAttribute('stroke', colorMap[gColor] || '#16a34a');
  if (el('gaugePct')) { el('gaugePct').textContent = pct + '%'; el('gaugePct').style.color = colorMap[gColor] || '#16a34a'; }
  if (el('presBar')) el('presBar').style.width = pct + '%';
  if (el('lgPres')) el('lgPres').textContent = presentes;
  if (el('lgAus')) el('lgAus').textContent = ausentes;
  if (el('lgTotal')) el('lgTotal').textContent = total;

  // KPIs
  const hperd = filtered.reduce((s, r) => s + (r.horas_perdidas || 0), 0);
  const prevH = filtered.map(r => timeToH(r.horas_previstas)).filter(h => h > 0);
  const trabH = filtered.map(r => timeToH(r.horas_trabalhadas)).filter(h => h > 0);
  if (el('kpiColab')) el('kpiColab').textContent = uniqueMats.size;
  if (el('kpiPerd')) el('kpiPerd').textContent = hperd > 0 ? hperd.toFixed(0) + 'h' : '0h';
  if (el('kpiPrev')) el('kpiPrev').textContent = prevH.length > 0 ? prevH.reduce((a, b) => a + b, 0).toFixed(0) + 'h' : '—';
  if (el('kpiTrab')) el('kpiTrab').textContent = trabH.length > 0 ? trabH.reduce((a, b) => a + b, 0).toFixed(0) + 'h' : '—';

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
    const label = dt.toLocaleDateString('pt-BR', { weekday: 'short' }).toUpperCase().replace('.', '');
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
/* ── Upload (mesmo modelo do Semanal: estados + selo de versão) ── */
const _UP_EXPECTED = 'banco_de_dados_dash';
const _UP_ICON = { idle: 'up', uploading: 'spin', success: 'ok', error: 'err' };
const _UP_LABEL = { idle: 'Atualizar Dados', uploading: 'Enviando…', success: 'Sucesso!', error: 'Arquivo inválido' };

function setUploadState(state, customMsg) {
  const btn = document.getElementById('upload-nav-btn');
  const lbl = document.getElementById('upload-label-text');
  if (btn) btn.dataset.state = state;
  if (lbl) lbl.textContent = customMsg || _UP_LABEL[state] || _UP_LABEL.idle;
  ['up', 'spin', 'ok', 'err'].forEach(k => {
    const el = document.getElementById('upload-ico-' + k);
    if (el) el.hidden = (k !== _UP_ICON[state]);
  });
}
function updateVersionBadge(version) {
  const badge = document.getElementById('upload-version-badge');
  if (!badge) return;
  if (version && version > 0) { badge.textContent = 'v' + version; badge.hidden = false; }
  else { badge.hidden = true; }
}

function handleFileUpload(input) {
  const file = input.files[0];
  if (!file) return;

  if (!file.name.toLowerCase().includes(_UP_EXPECTED)) {
    setUploadState('error');
    alert('O arquivo deve se chamar "Banco_De_Dados_Dash".\nSelecionado: "' + file.name + '"');
    setTimeout(() => setUploadState('idle'), 3500);
    input.value = '';
    return;
  }

  const uploadOverlay = document.getElementById('upload-overlay');
  if (uploadOverlay) uploadOverlay.hidden = false;
  setUploadState('uploading');

  processXlsxClient(file)
    .then(result => Promise.all([
      bigStoreSet('diario_data', result.diario),
      bigStoreSet('semanal_data', result.semanal),
    ]).then(() => result))
    .then(result => {
      sessionStorage.setItem('data_loaded', '1');
      const v = (parseInt(sessionStorage.getItem('upload_version') || '0') + 1);
      sessionStorage.setItem('upload_version', String(v));
      if (uploadOverlay) uploadOverlay.hidden = true;
      initFromData(result.diario);
      setUploadState('success');
      updateVersionBadge(v);
      setTimeout(() => setUploadState('idle'), 1500);
    })
    .catch(err => {
      if (uploadOverlay) uploadOverlay.hidden = true;
      const msg = err.message && err.message.length < 50 ? err.message : 'Erro ao processar';
      setUploadState('error', msg);
      setTimeout(() => setUploadState('idle'), 4000);
    })
    .finally(() => { input.value = ''; });
}

/* ── CALENDÁRIO MENSAL — diário ── */
let calYear = null;
let calMonth = null;

/* ── KPIs 1º turno · Estamparia (mesma lógica do semanal: Ideais = Ativos + Vagas) ── */
function renderKpiEstamparia(activeDates) {
  const card = document.getElementById('kpi-estamparia-card');
  if (!card) return;
  /* só aparece quando o filtro selecionado é Estamparia de Chapas + 1º turno */
  const setorSel = (document.getElementById('filterSetor') || {}).value || '';
  const turnoSel = (document.getElementById('filterTurno') || {}).value || '';
  const filtroOk = /estamparia de chapas/i.test(setorSel) && String(turnoSel).trim().startsWith('1');
  if (!filtroOk || !allColabs.length) { card.hidden = true; return; }

  const ehEstamparia1T = x =>
    /estamparia de chapas/i.test(x.setor || '') && String(x.turno || '').trim().startsWith('1');

  /* Headcount (aba Dados_Colaboradores) */
  const sel = allColabs.filter(ehEstamparia1T);
  const ativo = sel.filter(c => c.status === 'Ativo').length;
  const vagas = sel.filter(c => /vaga/i.test(c.status || '')).length;
  const afas = sel.filter(c => c.status === 'Afastado').length;

  /* Férias vem do ponto (Observações) → registros com status FÉRIAS na(s) data(s) ativa(s) */
  const dset = new Set(activeDates || []);
  const ferias = new Set(
    allRecords.filter(r => r.status === 'FÉRIAS' && dset.has(r.data) && ehEstamparia1T(r))
      .map(r => r.mat)).size;

  card.hidden = false;
  const set = (id, v) => { const el = document.getElementById(id); if (el) el.textContent = v; };
  set('dk-ideal', ativo + vagas);   // Ideais = Ativos + Vagas (exclui Afastados)
  set('dk-ativo', ativo);
  set('dk-vagas', vagas);
  set('dk-ferias', ferias);
  set('dk-afas', afas);
}

/* ── PAINEL MÁQUINAS PARADAS (sidebar) ── */
function renderMaquinas(activeDates) {
  const card = document.getElementById('maquinas-card');
  const list = document.getElementById('maquinas-list');
  const countEl = document.getElementById('mq-count');
  if (!card || !list) return;

  /* só aparece quando o filtro selecionado é Estamparia de Chapas + 1º turno */
  const setorSel = (document.getElementById('filterSetor') || {}).value || '';
  const turnoSel = (document.getElementById('filterTurno') || {}).value || '';
  const filtroOk = /estamparia de chapas/i.test(setorSel) && String(turnoSel).trim().startsWith('1');
  if (!filtroOk || !allMaquinas.length) { card.hidden = true; return; }
  card.hidden = false;

  const dset = new Set(activeDates);
  const rows = allMaquinas.filter(m => m.data && dset.has(m.data));

  /* classe do badge reaproveitando a paleta existente dos badges */
  const stClass = s => {
    const n = (s || '').toLowerCase();
    if (n.includes('resolv')) return 'badge-mq-ok';
    if (n.includes('aberto')) return 'badge-mq-aberto';
    return 'badge-mq-crit';            // "Sem Previsão" e afins
  };

  const abertas = rows.filter(m => !/resolv/i.test(m.status)).length;
  if (countEl) countEl.textContent = rows.length ? `${abertas} parada${abertas === 1 ? '' : 's'}` : '';

  list.innerHTML = rows.length
    ? rows.map(m => `
      <div class="mq-row">
        <span class="mq-id">${m.maquina}</span>
        <span class="mq-motivo" title="${m.motivo}">${m.motivo}</span>
        <span class="badge ${stClass(m.status)}">${m.status}</span>
      </div>`).join('')
    : '<div class="mq-empty">Sem máquinas paradas nas datas selecionadas.</div>';
}

function renderCalendar() {
  const turnoVal = (document.getElementById('filterTurno') || {}).value || '';
  const is4TSel = /4[°º]?\s*turno/i.test(turnoVal);
  const calDates = is4TSel ? all4TDates : allDates;

  if (!calDates.length) {
    const c = document.getElementById('cal-picker');
    if (c) c.innerHTML = '<p style="font-size:11px;color:var(--text-light);padding:6px 0">Sem datas carregadas</p>';
    return;
  }

  /* Mês inicial: último dia disponível */
  if (calYear === null) {
    const last = new Date(calDates[calDates.length - 1] + 'T12:00:00');
    calYear = last.getFullYear();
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

(async function initDiario() {
  updateVersionBadge(parseInt(sessionStorage.getItem('upload_version') || '0'));
  try {
    const cached = await bigStoreGet('diario_data');
    if (cached) { initFromData(cached); return; }
  } catch { /* cache corrompido ou indisponível */ }
  showDiarioZero();
})();
