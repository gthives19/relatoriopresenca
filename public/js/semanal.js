/* ══════════════════════════════════════════════════════════════════
   DASHBOARD INDUSTRIAL — FILTROS + BUSCA POR COLABORADOR
   Fonte: dados_dashboard.json (gerado de Dados1.xlsx)
   ══════════════════════════════════════════════════════════════════ */
'use strict';

function escHtml(str) {
  return String(str == null ? '' : str)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/* ─────────────────────────────────────────────────────────────────
   CONSTANTES
   ───────────────────────────────────────────────────────────────── */
let SEMANA = 0;
let PERIODO = { ini: '—', fim: '—', dias: 'SEGUNDA A SEXTA' };
const HE_PREV_H = 5;
const DIAS_MAP = ['Segunda', 'Terca', 'Quarta', 'Quinta', 'Sexta'];
const DIAS_ABREV = { 0: 'SEG', 1: 'TER', 2: 'QUA', 3: 'QUI', 4: 'SEX' };
const DIAS_LABEL = { Segunda: 'Segunda', Terca: 'Terça', Quarta: 'Quarta', Quinta: 'Quinta', Sexta: 'Sexta' };
let DATAS_MAP = {};

/* ─────────────────────────────────────────────────────────────────
   ESTADO GLOBAL
   ───────────────────────────────────────────────────────────────── */
let RAW = null;
let STATE = { setor: [], turno: '', semana: '' };
let METRICS = null;
let searchTimer = null;

/* ─────────────────────────────────────────────────────────────────
   LOAD DATA — busca do servidor; fallback para dados.js estático
   ───────────────────────────────────────────────────────────────── */
async function loadData() {
  if (!sessionStorage.getItem('data_loaded')) { showZeroState(); return; }
  try {
    const data = await bigStoreGet('semanal_data');
    if (!data) { showZeroState(); return; }
    applySemanalData(data);
    const v = sessionStorage.getItem('upload_version');
    if (v) updateVersionBadge(parseInt(v));
  } catch { showZeroState(); }
}

function applySemanalData(data) {
  SEMANA = data.semana || 0;
  PERIODO = data.periodo || { ini: '—', fim: '—', dias: 'SEGUNDA A SEXTA' };
  DATAS_MAP = data.datasMap || {};
  RAW = data;
  init();
}

/* ─────────────────────────────────────────────────────────────────
   INIT — preenche selects e renderiza
   ───────────────────────────────────────────────────────────────── */
function init() {
  populateSelects();
  bindEvents();
  renderAll();
}

function populateSelects() {
  const setores = [...new Set(RAW.colabs.map(c => c.setor).filter(Boolean))].sort();
  const turnos = [...new Set(RAW.colabs.map(c => c.turno).filter(Boolean))].sort();

  const selSetor = document.getElementById('filter-setor');
  selSetor.innerHTML = '';
  setores.forEach(s => {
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
    cb.onchange = () => {
      STATE.setor = Array.from(selSetor.querySelectorAll('input:checked')).map(x => x.value).filter(Boolean);
      const textEl = document.getElementById('filterSetorText');
      if (textEl) {
        if (STATE.setor.length === 0) textEl.textContent = 'Todos os Setores';
        else if (STATE.setor.length === 1) textEl.textContent = STATE.setor[0];
        else textEl.textContent = `${STATE.setor.length} setores`;
      }
      updateActiveTags();
      renderAll();
    };

    lbl.appendChild(cb);
    lbl.appendChild(document.createTextNode(s));
    selSetor.appendChild(lbl);
  });

  const selTurno = document.getElementById('filter-turno');
  turnos.forEach(t => {
    const o = document.createElement('option');
    o.value = t; o.textContent = t;
    selTurno.appendChild(o);
  });

  /* Semanas disponíveis */
  const selSemana = document.getElementById('filter-semana');
  if (selSemana && RAW.semanas?.length) {
    selSemana.innerHTML = '<option value="">Todas as semanas</option>';
    RAW.semanas.forEach(s => {
      const o = document.createElement('option');
      o.value = s.w;

      /* Calcula o número da semana (ISO Week) a partir da data de segunda-feira (s.w) */
      const d = new Date(s.w + 'T00:00:00Z');
      d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
      const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
      const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);

      const textoPeriodo = s.periodo ? `${s.periodo.ini} a ${s.periodo.fim}` : s.w;
      o.textContent = `Semana ${weekNo} (${textoPeriodo})`;

      selSemana.appendChild(o);
    });
    /* Seleciona a semana mais recente por padrão */
    const last = RAW.semanas[RAW.semanas.length - 1];
    STATE.semana = last.w;
    const lastOpt = selSemana.querySelector(`option[value="${last.w}"]`);
    if (lastOpt) lastOpt.selected = true;
    applySemanaMeta(last);
  }
}

/* Atualiza DATAS_MAP e PERIODO com os dados da semana selecionada */
function applySemanaMeta(s) {
  if (!s) return;
  DATAS_MAP = s.datasMap || {};
  PERIODO = s.periodo || { ini: '—', fim: '—', dias: 'SEGUNDA A SEXTA' };
}

/* ─────────────────────────────────────────────────────────────────
   EVENTS
   ───────────────────────────────────────────────────────────────── */
function bindEvents() {
  // O evento de change do setor é tratado inline nos checkboxes

  document.getElementById('filter-turno').addEventListener('change', e => {
    STATE.turno = e.target.value;
    updateActiveTags();
    renderAll();
  });

  document.getElementById('filter-semana')?.addEventListener('change', e => {
    STATE.semana = e.target.value;
    const s = RAW.semanas?.find(x => x.w === STATE.semana) || RAW.semanas?.[RAW.semanas.length - 1];
    applySemanaMeta(s);
    renderAll();
  });

  document.getElementById('filter-reset').addEventListener('click', resetFilters);

  /* Search */
  const input = document.getElementById('search-colab');
  const clearBtn = document.getElementById('search-clear');

  input.addEventListener('input', () => {
    clearBtn.hidden = !input.value;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => doSearch(input.value.trim()), 250);
  });

  input.addEventListener('keydown', e => {
    if (e.key === 'Escape') closeSearch();
  });

  clearBtn.addEventListener('click', () => {
    input.value = '';
    clearBtn.hidden = true;
    closeSearch();
    input.focus();
  });

  /* Fecha dropdown ao clicar fora */
  document.addEventListener('click', e => {
    if (!e.target.closest('.filter-bar__search-wrap')) closeSearch();
  });

  /* Filtro HE */
  document.getElementById('he-search').addEventListener('input', () => {
    if (METRICS) renderHETable(METRICS);
  });

  /* Modal */
  document.getElementById('modal-close').addEventListener('click', closeModal);
  document.getElementById('modal-overlay').addEventListener('click', e => {
    if (e.target === e.currentTarget) closeModal();
  });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') closeModal();
  });
}

function toggleSetorDropdown() {
  const list = document.getElementById('filter-setor');
  if (list) {
    list.style.display = list.style.display === 'none' ? 'flex' : 'none';
  }
}

document.addEventListener('click', function (e) {
  const container = document.getElementById('filterSetorContainer');
  if (container && !container.contains(e.target)) {
    const list = document.getElementById('filter-setor');
    if (list) list.style.display = 'none';
  }
});

function resetFilters() {
  STATE.setor = [];
  STATE.turno = '';
  Array.from(document.getElementById('filter-setor').querySelectorAll('input')).forEach(cb => cb.checked = false);
  const textEl = document.getElementById('filterSetorText');
  if (textEl) textEl.textContent = 'Todos os Setores';
  document.getElementById('filter-turno').value = '';
  document.getElementById('search-colab').value = '';
  document.getElementById('search-clear').hidden = true;
  /* mantém semana selecionada ao limpar outros filtros */
  closeSearch();
  updateActiveTags();
  renderAll();
}

function updateActiveTags() {
  const wrap = document.getElementById('filter-active-tags');
  wrap.innerHTML = '';
  if (STATE.setor.length > 0) wrap.appendChild(makeTag(STATE.setor.length === 1 ? STATE.setor[0] : `${STATE.setor.length} setores`, () => {
    STATE.setor = [];
    Array.from(document.getElementById('filter-setor').querySelectorAll('input')).forEach(cb => cb.checked = false);
    const textEl = document.getElementById('filterSetorText');
    if (textEl) textEl.textContent = 'Todos os Setores';
    updateActiveTags(); renderAll();
  }));
  if (STATE.turno) wrap.appendChild(makeTag(STATE.turno, () => {
    STATE.turno = '';
    document.getElementById('filter-turno').value = '';
    updateActiveTags(); renderAll();
  }));
}

function makeTag(label, onRemove) {
  const tag = document.createElement('span');
  tag.className = 'filter-tag';
  tag.innerHTML = `${label} <button class="filter-tag__remove" title="Remover filtro">✕</button>`;
  tag.querySelector('button').addEventListener('click', onRemove);
  return tag;
}

/* ─────────────────────────────────────────────────────────────────
   FILTER LOGIC
   ───────────────────────────────────────────────────────────────── */
function getFilteredColabs() {
  return RAW.colabs.filter(c => {
    if (STATE.setor.length > 0 && !STATE.setor.includes(c.setor)) return false;
    if (STATE.turno && c.turno !== STATE.turno) return false;
    return true;
  });
}

function getRegistrosForMats(mats) {
  const matSet = new Set(mats);
  return RAW.registros.filter(r => {
    if (!matSet.has(r.m)) return false;
    if (STATE.semana && r.w !== STATE.semana) return false;
    return true;
  });
}

/* ─────────────────────────────────────────────────────────────────
   AFASTAMENTO FORMAL — situações que NÃO contam como ausência
   (afastamento temporário, licença, férias, aposentadoria)
   ───────────────────────────────────────────────────────────────── */
const AFAST_FORMAL_KEYS = [
  'AFASTAMENTO', 'LICEN', 'APOSENTADORIA', 'INVALIDEZ',
  'FERIAS', 'FÉRIAS', 'FERIA', 'CURSO'
];
function isAfastFormal(motivo) {
  const m = (motivo || '').toUpperCase();
  return AFAST_FORMAL_KEYS.some(k => m.includes(k));
}

/* ─────────────────────────────────────────────────────────────────
   COMPUTE METRICS — dinâmico por filtro
   ───────────────────────────────────────────────────────────────── */
function computeMetrics(colabs, registros) {
  const activeDias = DIAS_MAP;
  let hPerdAtestado = 0;
  let hPerdAtraso = 0;
  let hPerdFalta = 0;

  /* ── Por dia ── */
  const byDay = {};
  activeDias.forEach(d => byDay[d] = {
    dia: DIAS_LABEL[d], abrev: DIAS_ABREV[DIAS_MAP.indexOf(d)],
    data: DATAS_MAP[d],
    colabs: new Set(),
    presentes: new Set(),
    hPrev: 0, hTrab: 0, hPerd: 0,
    faltas: 0, atestados: 0, atrasos: 0,
    faltasMat: new Set(),
    meioPerMat: new Set(),
    atestadosMat: new Set(),
    feriasMat: new Set(),
    cursoMat: new Set(),
  });

  registros.forEach(r => {
    const day = byDay[r.d];
    if (!day) return;
    if (r.p > 0) day.colabs.add(r.m);
    if (r.t > 0) day.presentes.add(r.m);
    day.hPrev += r.p;
    day.hTrab += r.t;
    day.hPerd += r.x || 0;
    const mot = (r.o || '').toUpperCase();

    if (!isAfastFormal(r.o)) {
      if (mot.includes('ATESTADO') || mot.includes('DECLARA')) {
        day.atestadosMat.add(r.m);
      } else if (r.t === 0 && r.p > 0) {
        day.faltasMat.add(r.m);   /* inclui motivo vazio ou FALTA */
      } else if (r.t > 0 && r.x > 0 && mot.includes('FALTA') && !mot.includes('JUSTIF')) {
        day.meioPerMat.add(r.m);   /* meio período */
      }
    } else if (isAfastFormal(r.o)) {
      if (mot.includes('FERIAS') || mot.includes('FÉRIAS') || mot.includes('FERIA')) {
        day.feriasMat.add(r.m);
      } else if (mot.includes('CURSO')) {
        day.cursoMat.add(r.m);
      }
    }
    if (mot.includes('ATRASO') || mot.includes('ANTECIPADA')) day.atrasos++;

    const hPerdVal = r.x || 0;
    if (hPerdVal > 0 && !isAfastFormal(r.o)) {
      if (mot.includes('ATESTADO') || mot.includes('DECLARA')) {
        hPerdAtestado += hPerdVal;
      } else if (mot.includes('ATRASO') || mot.includes('ANTECIPADA')) {
        hPerdAtraso += hPerdVal;
      } else {
        hPerdFalta += hPerdVal;
      }
    }
  });

  const porDia = activeDias.map(d => {
    const bd = byDay[d];
    const faltas = bd.faltasMat.size;
    const meioPer = bd.meioPerMat.size;
    const atestados = bd.atestadosMat.size;
    const ferias = bd.feriasMat.size;
    const curso = bd.cursoMat.size;
    const aus = faltas + meioPer + atestados;
    const hPerd = bd.hPerd;
    return {
      ...bd,
      hPerd,
      ideal: bd.colabs.size,
      presentes: bd.presentes.size,
      faltas,
      meioPer,
      atestados,
      ferias,
      curso,
      aus,
    };
  });

  /* ── Totais ── */
  const hPrev = porDia.reduce((s, d) => s + d.hPrev, 0);
  const hTrab = porDia.reduce((s, d) => s + d.hTrab, 0);
  const hPerd = porDia.reduce((s, d) => s + d.hPerd, 0);
  const efic = hPrev > 0 ? hTrab / hPrev : 0;
  const avgPres = porDia.reduce((s, d) => s + d.presentes, 0) / porDia.length;

  /* Headcount global / travado pela aba Dados_Colaboradores (Ideal, Vagas, Afastados) */
  const countAtivoGlobal = colabs.filter(c => c.status === 'Ativo').length;
  const countVagas = colabs.filter(c => c.status === 'Vaga Aberta').length;
  const countAfas = colabs.filter(c => c.status === 'Afastado').length;
  const avgIdeal = countAtivoGlobal + countVagas;

  /* Ativos dinâmico — considera apenas colaboradores Ativos que possuem registros na semana OU que são Supervisores (pois não batem ponto) */
  const matsInWeek = new Set(registros.map(r => r.m));
  const colabsInWeek = colabs.filter(c =>
    matsInWeek.has(c.mat) || (c.recurso && c.recurso.toUpperCase().includes('SUPERV'))
  );
  const countAtivo = colabsInWeek.filter(c => c.status === 'Ativo').length;

  const feriasWeekMat = new Set();
  registros.forEach(r => {
    const mot = (r.o || '').toUpperCase();
    if (mot.includes('FÉRIA') || mot.includes('FERIA')) {
      feriasWeekMat.add(r.m);
    }
  });
  const countFerias = feriasWeekMat.size;
  const feriasPct = countAtivo > 0 ? (countFerias / countAtivo) : 0;

  /* % presença: média dos 5 dias úteis (dias sem dados contam como 0) */
  const avgPct = porDia.reduce((s, d) => s + (d.ideal > 0 ? d.presentes / d.ideal : 0), 0) / porDia.length;

  /* ── HE Sábado — vinculado à semana selecionada via heByWeek ── */
  let heSource;
  if (STATE.semana && RAW.heByWeek) {
    heSource = RAW.heByWeek[STATE.semana] || [];
  } else if (RAW.heByWeek && Object.keys(RAW.heByWeek).length > 0) {
    /* "Todas as semanas" — agrega todas */
    heSource = Object.values(RAW.heByWeek).flat();
  } else {
    heSource = RAW.heSabado || [];
  }
  const heFiltrada = heSource.filter(w => {
    if (STATE.setor.length > 0 && !STATE.setor.includes(w.setor)) return false;
    if (STATE.turno && w.turno !== STATE.turno) return false;
    return true;
  });
  const heConv = heFiltrada.length;
  const heComp = heFiltrada.filter(w => w.s).length;
  const heAus = heConv - heComp;
  const hePrevH = heConv * HE_PREV_H;
  const heTrabH = heFiltrada.reduce((s, w) => s + w.h, 0) / 3600;
  const heAprov = hePrevH > 0 ? heTrabH / hePrevH : 0;

  const avgFerias = porDia.reduce((s, d) => s + d.ferias, 0) / porDia.length;

  return {
    porDia, avgIdeal, avgPres, avgPct, feriasPct, avgFerias,
    countAtivo, countVagas, countAfas,
    hPrev, hTrab, hPerd, efic,
    hPerdAtestado, hPerdAtraso, hPerdFalta,
    heConv, heComp, heAus, hePrevH, heTrabH, heAprov,
    heFiltrada,
    totalColabs: colabs.length,
  };
}

/* ─────────────────────────────────────────────────────────────────
   FORMATADORES
   ───────────────────────────────────────────────────────────────── */
const F = {
  pct: v => (v * 100).toFixed(1).replace('.', ',') + '%',
  h: v => Number(v.toFixed(1)).toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + 'h',
  hInt: v => Math.round(v).toLocaleString('pt-BR') + 'h',
  hMM: sec => {
    const h = Math.floor(sec / 3600);
    const m = Math.floor((sec % 3600) / 60);
    return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}`;
  },
  dec: v => Number(v.toFixed(1)).toLocaleString('pt-BR'),
};

/* ─────────────────────────────────────────────────────────────────
   COUNT-UP ANIMATION
   ───────────────────────────────────────────────────────────────── */
function countUp(el, to, fmt, dur) {
  if (!el) return;
  const ease = t => 1 - Math.pow(1 - t, 3);
  const start = performance.now();
  (function tick(now) {
    const p = Math.min((now - start) / dur, 1);
    el.innerHTML = fmt(to * ease(p));
    if (p < 1) requestAnimationFrame(tick);
    else el.innerHTML = fmt(to);
  }(performance.now()));
}

function animCountInEl(container, dur) {
  if (!container) return;
  const fmtMap = { int: v => String(Math.round(v)), h: F.h, pct: F.pct, dec: F.dec, hint: F.hInt };
  container.querySelectorAll('[data-cu]').forEach(el => {
    const to = parseFloat(el.dataset.cu);
    const fmt = fmtMap[el.dataset.fmt] || (v => String(Math.round(v)));
    if (isNaN(to)) return;
    el.textContent = fmt(0);
    countUp(el, to, fmt, dur);
  });
}

function animateRing(pct, dur, arcId = 'ring-arc', txtId = 'kv-presenca-pct') {
  const circ = 2 * Math.PI * 32;
  const arc = document.getElementById(arcId);
  const txt = document.getElementById(txtId);
  if (!arc || !txt) return;
  arc.setAttribute('class', 'ring-fill');
  arc.setAttribute('stroke-dasharray', `0 ${circ.toFixed(2)}`);
  const ease = t => 1 - Math.pow(1 - t, 3);
  const start = performance.now();
  (function tick(now) {
    const p = Math.min((now - start) / dur, 1);
    const val = pct * ease(p);
    arc.setAttribute('stroke-dasharray', `${(val * circ).toFixed(2)} ${circ.toFixed(2)}`);
    txt.textContent = F.pct(val);
    if (p < 1) requestAnimationFrame(tick);
    else {
      arc.setAttribute('stroke-dasharray', `${(pct * circ).toFixed(2)} ${circ.toFixed(2)}`);
      txt.textContent = F.pct(pct);
    }
  }(performance.now()));
}

function pBadge(pct) {
  const c = pct >= .95 ? 'g' : pct >= .92 ? 'y' : 'r';
  return `<span class="pbadge pbadge--${c}">${F.pct(pct)}</span>`;
}

/* ─────────────────────────────────────────────────────────────────
   RENDER ALL — ponto de entrada principal
   ───────────────────────────────────────────────────────────────── */
const CONTENT_SECTIONS = ['.kpi-strip', '.ops-grid', '.chart-grid'];

function setContentVisible(visible) {
  CONTENT_SECTIONS.forEach(sel => {
    const el = document.querySelector(sel);
    if (el) el.hidden = !visible;
  });
}

function showZeroState() {
  const el = document.getElementById('zero-state-overlay');
  if (el) el.hidden = false;
  setContentVisible(false);
}

function hideZeroState() {
  const el = document.getElementById('zero-state-overlay');
  if (el) el.hidden = true;
}

function updateVersionBadge(version) {
  const badge = document.getElementById('upload-version-badge');
  if (!badge) return;
  if (version && version > 0) { badge.textContent = 'v' + version; badge.hidden = false; }
  else { badge.hidden = true; }
}

function renderAll() {
  if (!RAW || !RAW.colabs || RAW.colabs.length === 0) {
    showZeroState();
    renderHeader();
    return;
  }

  hideZeroState();
  setContentVisible(true);

  const colabs = getFilteredColabs();
  const mats = colabs.map(c => c.mat).filter(Boolean);
  const registros = getRegistrosForMats(mats);
  const m = computeMetrics(colabs, registros);
  METRICS = m;

  const setorLabel = STATE.setor.length > 0 ? STATE.setor.join(', ') : 'Todos os Setores';
  const turnoLabel = STATE.turno || 'Todos os Turnos';

  renderHeader();
  renderKPIs(m);
  renderDailyTable(m);
  renderHorasProd(m);
  renderHESummary(m);
  renderMotivos(m);
  renderDonut(m);
  renderHETable(m);
  renderInsights(m, setorLabel, turnoLabel);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HEADER
   ───────────────────────────────────────────────────────────────── */
function renderHeader() {
  const setor = STATE.setor.length > 0 ? STATE.setor.join(', ') : 'TODOS OS SETORES';
  const turno = STATE.turno;

  /* Setor: mostra filtro ativo ou "TODOS OS SETORES" */
  const hdrSetor = document.getElementById('hdr-setor');
  if (hdrSetor) hdrSetor.textContent = setor.toUpperCase();

  /* Rótulo muda conforme filtros */
  const hdrSetorLbl = document.getElementById('hdr-setor-lbl');
  if (hdrSetorLbl) hdrSetorLbl.textContent = STATE.setor.length > 0 ? 'SETOR:' : 'VISUALIZAÇÃO:';

  /* Linha de turno — visível apenas quando filtro de turno está ativo */
  const turnoLine = document.getElementById('hdr-turno-line');
  if (turnoLine) {
    if (turno) {
      const hdrTurno = document.getElementById('hdr-turno');
      if (hdrTurno) hdrTurno.textContent = turno.toUpperCase();
    }
    turnoLine.hidden = !turno;
  }

  document.getElementById('hdr-supervisor').textContent = '_______________';
  document.getElementById('hdr-periodo').textContent = `${PERIODO.ini} a ${PERIODO.fim}`;
  const semanaAtiva = STATE.semana || SEMANA;
  const d = new Date(semanaAtiva + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  const weekNo = Math.ceil((((d - yearStart) / 86400000) + 1) / 7);

  document.getElementById('hdr-periodo-lbl').textContent = `PERÍODO: SEMANA ${weekNo}`;
  document.getElementById('hdr-semana').textContent = PERIODO.dias.toUpperCase();
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: KPI STRIP
   ───────────────────────────────────────────────────────────────── */
function renderKPIs(m) {
  const D = 900;
  const g = id => document.getElementById(id);
  countUp(g('kv-ideal'), m.avgIdeal, v => String(Math.round(v)), D);
  countUp(g('kv-status-ativo'), m.countAtivo, v => String(Math.round(v)), D);
  countUp(g('kv-status-vagas'), m.countVagas, v => String(Math.round(v)), D);
  countUp(g('kv-status-afas'), m.countAfas, v => String(Math.round(v)), D);
  animateRing(m.avgPct, D + 100, 'ring-arc', 'kv-presenca-pct');
  animateRing(m.feriasPct, D + 100, 'ring-arc-ferias', 'kv-ferias-pct');
  
  // Novos KPIs
  let metaBase = 220;
  if (typeof RAW !== 'undefined' && RAW && RAW.metaSemanalData) {
    if (STATE.setor && STATE.setor.length === 1 && RAW.metaSemanalData[STATE.setor[0]] !== undefined) {
      metaBase = RAW.metaSemanalData[STATE.setor[0]];
    } else if (STATE.setor && STATE.setor.length > 1) {
      metaBase = STATE.setor.reduce((acc, s) => acc + (RAW.metaSemanalData[s] || 0), 0);
      if (metaBase === 0) metaBase = 220;
    }
  }

  const metaAjustada = metaBase * (1 - m.feriasPct);
  countUp(g('kv-meta-semanal'), metaBase, v => String(Math.round(v)) + ' TON', D);
  countUp(g('kv-meta-ajustada'), metaAjustada, v => String(Math.round(v)) + ' TON', D);

  
  const equivFaltas = m.hPerd / 40.5;
  const equivFerias = m.avgFerias || 0;
  const elEquiv = g('kv-equiv-func');
  if (elEquiv) {
    const valFaltas = Math.round(equivFaltas);
    const valFerias = Math.round(equivFerias);
    elEquiv.textContent = `${valFaltas} + ${valFerias} = ${valFaltas + valFerias}`;
  }

  countUp(g('kv-htrab'), m.hTrab, F.h, D);
  countUp(g('kv-hperd'), m.hPerd, F.h, D);
  countUp(g('kv-he'), m.heTrabH, F.h, D);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: COMPARATIVO DIÁRIO
   ───────────────────────────────────────────────────────────────── */
function renderDailyTable(m) {
  document.getElementById('daily-tbody').innerHTML =
    m.porDia.map(d => {
      const pct = d.ideal > 0 ? d.presentes / d.ideal : 0;
      return `
        <tr class="dtable__row--clickable" data-dia="${d.dia}" title="Clique para ver detalhes de ${d.dia}">
          <td class="ta-l">${d.dia}<span class="row-detail-hint">▶</span></td>
          <td>${m.countAtivo}</td>
          <td><strong>${d.presentes}</strong></td>
          <td>${d.faltas > 0 ? `<span class="abs-badge abs-badge--red">${d.faltas}</span>` : d.faltas}</td>
          <td>${d.meioPer > 0 ? `<span class="abs-badge abs-badge--orange">${d.meioPer}</span>` : d.meioPer}</td>
          <td>${d.atrasos > 0 ? `<span class="abs-badge abs-badge--orange">${d.atrasos}</span>` : d.atrasos}</td>
          <td>${d.atestados > 0 ? `<span class="abs-badge abs-badge--orange">${d.atestados}</span>` : d.atestados}</td>
          <td>${d.ferias > 0 ? `<span class="abs-badge abs-badge--gray">${d.ferias}</span>` : d.ferias}</td>
          <td>${d.curso > 0 ? `<span class="abs-badge abs-badge--gray">${d.curso}</span>` : d.curso}</td>
          <td>${d.aus > 0 ? `<span class="abs-badge abs-badge--gray">${d.aus}</span>` : d.aus}</td>
          <td>${pBadge(pct)}</td>
        </tr>`;
    }).join('');

  /* Delegação de eventos — clique em qualquer linha do comparativo */
  document.getElementById('daily-tbody').onclick = e => {
    const tr = e.target.closest('tr[data-dia]');
    if (tr) openDayDetail(tr.dataset.dia, m);
  };

  const n = m.porDia.length;
  const vPres = m.porDia.reduce((s, d) => s + d.presentes, 0) / n;
  const vFalt = m.porDia.reduce((s, d) => s + d.faltas, 0) / n;
  const vMeio = m.porDia.reduce((s, d) => s + d.meioPer, 0) / n;
  const vAtras = m.porDia.reduce((s, d) => s + d.atrasos, 0) / n;
  const vAtes = m.porDia.reduce((s, d) => s + d.atestados, 0) / n;
  const vFeri = m.porDia.reduce((s, d) => s + d.ferias, 0) / n;
  const vCur = m.porDia.reduce((s, d) => s + d.curso, 0) / n;
  const vAus = m.porDia.reduce((s, d) => s + d.aus, 0) / n;

  document.getElementById('daily-tfoot').innerHTML = `
    <tr>
      <td class="ta-l">MÉDIA SEMANAL</td>
      <td data-cu="${m.countAtivo}" data-fmt="int">0</td>
      <td data-cu="${vPres}"  data-fmt="dec">0</td>
      <td data-cu="${vFalt}"  data-fmt="dec">0</td>
      <td data-cu="${vMeio}"  data-fmt="dec">0</td>
      <td data-cu="${vAtras}" data-fmt="dec">0</td>
      <td data-cu="${vAtes}"  data-fmt="dec">0</td>
      <td data-cu="${vFeri}"  data-fmt="dec">0</td>
      <td data-cu="${vCur}"   data-fmt="dec">0</td>
      <td data-cu="${vAus}"   data-fmt="dec">0</td>
      <td data-cu="${m.avgPct}" data-fmt="pct">0%</td>
    </tr>`;
  animCountInEl(document.getElementById('daily-tfoot'), 900);
}

/* ─────────────────────────────────────────────────────────────────
   MODAL DETALHE DO DIA — ausências e ocorrências
   ───────────────────────────────────────────────────────────────── */
function openDayDetail(dia, m) {
  /* Matriculas do filtro atual — colabMap inclui TODOS (Ativo + Afastado) para resolver nome via mat */
  const colabs = getFilteredColabs();
  const matSet = new Set(colabs.map(c => c.mat).filter(Boolean));
  const colabMap = Object.fromEntries(
    (RAW.colabs || []).filter(c => c.mat).map(c => [c.mat, c])
  );

  /* Converte label (ex: 'Terça') para chave raw dos registros (ex: 'Terca') */
  const diaRaw = Object.keys(DIAS_LABEL).find(k => DIAS_LABEL[k] === dia) || dia;

  const semAtual = STATE.semana || (RAW.semanas?.[RAW.semanas.length - 1]?.w);
  /* Registros do dia selecionado — ativos, semana correta */
  const regsDay = RAW.registros.filter(r => r.d === diaRaw && r.w === semAtual && matSet.has(r.m));
  /* Afastados do dia — semana correta */
  const regsAfast = RAW.registros.filter(r => r.d === diaRaw && r.w === semAtual && r.af === true);

  /* Dados do dia nos metrics */
  const diaData = m.porDia.find(d => d.dia === dia || d.dia === DIAS_LABEL[Object.keys(DIAS_LABEL).find(k => DIAS_LABEL[k] === dia)]);
  const dataFmt = diaData ? diaData.data : '';

  /* Categorias — exclui afastados formais e licenças */
  const ausentes = regsDay.filter(r =>
    r.t === 0 && r.p > 0 && !isAfastFormal(r.o)
  );
  const ocorrencias = regsDay.filter(r => {
    const m = (r.o || '').toUpperCase();
    return r.o && r.o !== '' && r.o !== '-'
      && !m.includes('HORA EXTRA') && !m.includes('COMPENSA')
      && !isAfastFormal(r.o);
  });

  const ferias = regsDay.filter(r => {
    const m = (r.o || '').toUpperCase();
    return m.includes('FÉRIA') || m.includes('FERIA');
  });

  /* Remove duplicatas — prefere ocorrência sobre ausência pura */
  const vistos = new Set();
  const linhas = [];

  ocorrencias.forEach(r => { if (!vistos.has(r.m)) { vistos.add(r.m); r._isFerias = false; linhas.push(r); } });
  ausentes.forEach(r => { if (!vistos.has(r.m)) { vistos.add(r.m); r._isFerias = false; linhas.push(r); } });
  ferias.forEach(r => { if (!vistos.has(r.m)) { vistos.add(r.m); r._isFerias = true; linhas.push(r); } });

  linhas.sort((a, b) => {
    if (a._isFerias && !b._isFerias) return 1;
    if (!a._isFerias && b._isFerias) return -1;

    const cA = colabMap[a.m] || {}, cB = colabMap[b.m] || {};
    const sA = (cA.setor || '').toUpperCase(), sB = (cB.setor || '').toUpperCase();
    if (sA < sB) return -1;
    if (sA > sB) return 1;

    const motA = (a.o || '').replace(/\[LM\]/g, '').trim().toUpperCase();
    const motB = (b.o || '').replace(/\[LM\]/g, '').trim().toUpperCase();
    if (motA < motB) return -1;
    if (motA > motB) return 1;

    const nA = (cA.nome || '').toUpperCase(), nB = (cB.nome || '').toUpperCase();
    if (nA < nB) return -1;
    if (nA > nB) return 1;

    return 0;
  });

  /* Título */
  document.getElementById('modal-title').textContent =
    `AUSÊNCIAS E OCORRÊNCIAS — ${dia.toUpperCase()}`;
  document.getElementById('modal-meta').innerHTML = `
    <span class="modal-box__meta-chip">Data: <strong>${dataFmt}</strong></span>
    <span class="modal-box__meta-chip">Ideal: <strong>${m.avgIdeal}</strong></span>
    <span class="modal-box__meta-chip">Presentes: <strong>${diaData ? diaData.presentes : '—'}</strong></span>
    <span class="modal-box__meta-chip">Ausências: <strong>${diaData ? m.avgIdeal - diaData.presentes : '—'}</strong></span>`;

  if (!linhas.length) {
    document.getElementById('modal-body').innerHTML =
      '<p style="text-align:center;color:#6a7f9a;padding:24px 0">Nenhuma ocorrência ou ausência registrada neste dia.</p>';
  } else {
    const rows = linhas.map((r, i) => {
      const c = colabMap[r.m] || {};
      const mot = (r.o || '').replace(/\[LM\]/g, '').trim() || 'Ausência sem motivo';
      const motU = mot.toUpperCase();
      let tipo = 'other', tipoLabel = 'OCORRÊNCIA';
      if (r._isFerias) { tipo = 'fer'; tipoLabel = 'FÉRIAS'; }
      else if (r._afastado) { tipo = 'afas'; tipoLabel = 'AFASTAMENTO'; }
      else if (motU.includes('FALTA')) { tipo = 'falta'; tipoLabel = 'FALTA'; }
      else if (motU.includes('ATESTADO') || motU.includes('DECLARA')) { tipo = 'atestado'; tipoLabel = 'ATESTADO'; }
      else if (motU.includes('ATRASO') || motU.includes('ANTECIPADA')) { tipo = 'atraso'; tipoLabel = 'ATRASO'; }
      else if (motU.includes('AFASTAMENTO') || motU.includes('LICENCA')) { tipo = 'afas'; tipoLabel = 'AFASTAMENTO'; }
      else if (r.t === 0 && r.p > 0) { tipo = 'falta'; tipoLabel = 'AUSENTE'; }

      const hPerdVal = r.x || 0;
      const hPerd = hPerdVal > 0 ? F.h(hPerdVal) : '—';

      const currSetor = (c.setor || '').toUpperCase();
      const nextR = linhas[i + 1];
      const nextSetor = nextR ? ((colabMap[nextR.m] || {}).setor || '').toUpperCase() : '';

      const isSectorEnd = (!r._isFerias && nextR && !nextR._isFerias && currSetor !== nextSetor);
      const isBeforeFerias = (!r._isFerias && nextR && nextR._isFerias);

      const trClass = r._isFerias ? 'tr-ferias-vazio' : '';
      const trStyle = (isSectorEnd || isBeforeFerias) ? 'border-bottom: 2px solid black;' : '';

      return `
        <tr class="${trClass}" style="${trStyle}">
          <td class="col-n">${i + 1}</td>
          <td class="ta-l" style="font-size:.85rem;color:var(--text3);max-width:220px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="${escHtml(c.setor)}">${escHtml(c.setor || '—')}</td>
          <td class="ta-l" style="font-family:var(--f-sans);font-size:.9rem">
            <a href="#" onclick="openPontoModal(${r.m}, '${diaRaw}'); return false;" class="td-nome--link">${escHtml(c.nome || r.m)}</a>
          </td>
          <td style="font-family:var(--f-mono);font-size:.85rem;color:var(--text3)">${escHtml(String(r.m))}</td>
          <td><span class="day-badge day-badge--${tipo}">${tipoLabel}</span></td>
          <td style="font-family:var(--f-sans);font-size:.85rem;color:var(--text2);max-width:280px;
                     white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="${escHtml(mot)}">${escHtml(mot)}</td>
          <td>${hPerd}</td>
        </tr>`;
    }).join('');

    document.getElementById('modal-body').innerHTML = `
      <table class="modal-table">
        <thead>
          <tr>
            <th class="col-n">Nº</th>
            <th class="ta-l">SETOR</th>
            <th class="ta-l" style="min-width:220px;">NOME</th>
            <th>MATRÍCULA</th>
            <th>TIPO</th>
            <th class="ta-l">MOTIVO / OCORRÊNCIA</th>
            <th>H. PERDIDAS</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
        <tfoot>
          <tr>
            <td colspan="3" class="ta-l">TOTAL</td>
            <td colspan="2">${linhas.length} registro(s)</td>
            <td>—</td>
            <td>${F.h(linhas.reduce((s, r) => s + (r.x || 0), 0))}</td>
          </tr>
        </tfoot>
      </table>
`;
  }

  document.getElementById('modal-overlay').hidden = false;
  document.getElementById('modal-close').focus();
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HORAS PRODUÇÃO
   ───────────────────────────────────────────────────────────────── */
function renderHorasProd(m) {
  const D = 900, g = id => document.getElementById(id);
  countUp(g('kv-hprev'), m.hPrev, F.h, D);
  countUp(g('kv-htrab2'), m.hTrab, F.h, D);
  countUp(g('kv-hperd2'), m.hPerd, F.h, D);
  countUp(g('kv-efic'), m.efic, F.pct, D);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HE SÁBADO
   ───────────────────────────────────────────────────────────────── */
function renderHESummary(m) {
  const D = 900, g = id => document.getElementById(id);
  countUp(g('kv-he-conv'), m.heConv, v => String(Math.round(v)), D);
  countUp(g('kv-he-comp'), m.heComp, v => String(Math.round(v)), D);
  countUp(g('kv-he-aus'), m.heAus, v => String(Math.round(v)), D);
  countUp(g('kv-he-hprev'), m.hePrevH, F.hInt, D);
  countUp(g('kv-he-hreal'), m.heTrabH, F.h, D);
  countUp(g('kv-aprov'), m.heAprov, F.pct, D);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: MOTIVOS HORAS PERDIDAS
   ───────────────────────────────────────────────────────────────── */
function renderMotivos(m) {
  const D = 900, g = id => document.getElementById(id);
  const totalMotivos = m.hPerdAtestado + m.hPerdAtraso + m.hPerdFalta;

  countUp(g('kv-mot-falta'), m.hPerdFalta, F.h, D);
  countUp(g('kv-mot-atraso'), m.hPerdAtraso, F.h, D);
  countUp(g('kv-mot-atestado'), m.hPerdAtestado, F.h, D);
  countUp(g('kv-mot-total'), totalMotivos, F.h, D);

  if (totalMotivos === 0) {
    document.getElementById('donut-motivos-wrap').innerHTML = '';
    document.getElementById('donut-motivos-legend').innerHTML = '';
    return;
  }

  const slices = [
    { label: 'Faltas', val: m.hPerdFalta, color: 'url(#dm-1)', dotColor: '#e53935', fmt: F.h(m.hPerdFalta) },
    { label: 'Atrasos', val: m.hPerdAtraso, color: 'url(#dm-2)', dotColor: '#f57c00', fmt: F.h(m.hPerdAtraso) },
    { label: 'Atestados', val: m.hPerdAtestado, color: 'url(#dm-3)', dotColor: '#2196f3', fmt: F.h(m.hPerdAtestado) },
  ];

  const S = 190, cx = S / 2, cy = S / 2, R = 84, r = 46;
  const DURATION = 1200;
  const STAGGER = 180;

  const plan = [];
  let angle = -Math.PI / 2;
  slices.forEach((sl, i) => {
    const sweep = (sl.val / totalMotivos) * 2 * Math.PI;
    const pv = sl.val / totalMotivos;
    let labelHtml = '';
    if (pv > .02) {
      const mid = angle + sweep / 2, lr = r + (R - r) / 2;
      const fs = pv > .15 ? 10 : pv > .07 ? 9 : 8;
      labelHtml = `<text x="${(cx + lr * Math.cos(mid)).toFixed(1)}"
                         y="${(cy + lr * Math.sin(mid)).toFixed(1)}"
                         text-anchor="middle" dominant-baseline="middle"
                         font-family="IBM Plex Mono,monospace"
                         font-size="${fs}" font-weight="700" fill="#fff">
                     ${(pv * 100).toFixed(1).replace('.', ',')}%
                   </text>`;
    }
    plan.push({ a1: angle, a2: angle + sweep, color: sl.color, labelHtml });
    angle += sweep;
  });

  const labels = plan.map(p => p.labelHtml).join('');
  const pathTags = plan.map((p, i) =>
    `<path data-sm="${i}" fill="${p.color}" stroke="white" stroke-width="1.5" class="slice-anim"/>`
  ).join('');

  const donutDefs = `<defs>
    <linearGradient id="dm-1" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#ef9a9a"/><stop offset="100%" stop-color="#b71c1c"/>
    </linearGradient>
    <linearGradient id="dm-2" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#ffcc80"/><stop offset="100%" stop-color="#e65100"/>
    </linearGradient>
    <linearGradient id="dm-3" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#64b5f6"/><stop offset="100%" stop-color="#1565c0"/>
    </linearGradient>
  </defs>`;

  document.getElementById('donut-motivos-wrap').innerHTML =
    `<svg viewBox="0 0 ${S} ${S}" width="${S}" height="${S}">${donutDefs}${pathTags}${labels}</svg>`;

  document.getElementById('donut-motivos-legend').innerHTML = slices.map(sl => `
    <div class="dl-item">
      <div class="dl-dot" style="background:${sl.dotColor}"></div>
      <div>
        <div class="dl-label">${sl.label} <span class="dl-sub">(${sl.fmt})</span></div>
        <div class="dl-value">${(sl.val / totalMotivos * 100).toFixed(1).replace('.', ',')}%</div>
      </div>
    </div>
  `).join('');

  const ease = t => t < .5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2;
  const svg = document.getElementById('donut-motivos-wrap').querySelector('svg');
  const paths = svg.querySelectorAll('path[data-sm]');
  const t0 = performance.now();

  function frame(now) {
    const elapsed = now - t0;
    let running = false;

    plan.forEach((p, i) => {
      const sliceStart = i * STAGGER;
      const sliceElapsed = Math.max(0, elapsed - sliceStart);
      const progress = Math.min(sliceElapsed / DURATION, 1);
      const easedP = ease(progress);

      const currentA2 = p.a1 + (p.a2 - p.a1) * easedP;
      const el = paths[i];

      if (progress > 0) {
        const safeA2 = currentA2 > p.a1 + 0.001 ? currentA2 : p.a1 + 0.001;
        el.setAttribute('d', arcPath(cx, cy, R, r, p.a1, safeA2));
        el.style.opacity = Math.min(0.93, easedP * 1.5 * 0.93);
      }

      if (progress < 1) running = true;
    });

    if (running) requestAnimationFrame(frame);
  }
  requestAnimationFrame(frame);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: DONUT
   ───────────────────────────────────────────────────────────────── */
function arcPath(cx, cy, R, r, a1, a2) {
  const [c, s] = [Math.cos, Math.sin];
  const p = (a, rd) => [cx + rd * c(a), cy + rd * s(a)];
  const [ox, oy] = p(a1, R), [tx, ty] = p(a2, R);
  const [ix, iy] = p(a1, r), [jx, jy] = p(a2, r);
  const lg = (a2 - a1) > Math.PI ? 1 : 0;
  return `M${ox} ${oy} A${R} ${R} 0 ${lg} 1 ${tx} ${ty} L${jx} ${jy} A${r} ${r} 0 ${lg} 0 ${ix} ${iy}Z`;
}

function renderDonut(m) {
  const total = m.hTrab + m.hPerd + m.heTrabH;
  if (total === 0) { document.getElementById('donut-wrap').innerHTML = ''; return; }

  const slices = [
    { label: 'Horas Trabalhadas', val: m.hTrab, color: 'url(#dg-0)', dotColor: '#2196f3', fmt: F.h(m.hTrab) },
    { label: 'Horas Perdidas', val: m.hPerd, color: 'url(#dg-1)', dotColor: '#e53935', fmt: F.h(m.hPerd) },
    { label: 'HE Sábado', val: m.heTrabH, color: 'url(#dg-2)', dotColor: '#8e24aa', fmt: F.h(m.heTrabH) },
  ];

  const S = 190, cx = S / 2, cy = S / 2, R = 84, r = 46;
  const DURATION = 1200;  /* ms por fatia */
  const STAGGER = 180;   /* ms de espera entre início de cada fatia */

  /* Calcula ângulos finais de cada fatia */
  const plan = [];
  let angle = -Math.PI / 2;
  slices.forEach((sl, i) => {
    const sweep = (sl.val / total) * 2 * Math.PI;
    const pv = sl.val / total;
    let labelHtml = '';
    if (pv > .02) {
      const mid = angle + sweep / 2, lr = r + (R - r) / 2;
      const fs = pv > .15 ? 10 : pv > .07 ? 9 : 8;
      labelHtml = `<text x="${(cx + lr * Math.cos(mid)).toFixed(1)}"
                         y="${(cy + lr * Math.sin(mid)).toFixed(1)}"
                         text-anchor="middle" dominant-baseline="middle"
                         font-family="IBM Plex Mono,monospace"
                         font-size="${fs}" font-weight="700" fill="#fff">
                     ${(pv * 100).toFixed(1).replace('.', ',')}%
                   </text>`;
    }
    plan.push({ a1: angle, a2: angle + sweep, color: sl.color, labelHtml });
    angle += sweep;
  });

  /* Monta SVG com paths vazios; labels ficam no fim (acima das fatias) */
  const labels = plan.map(p => p.labelHtml).join('');
  const pathTags = plan.map((p, i) =>
    `<path data-si="${i}" fill="${p.color}" stroke="white" stroke-width="1.5" class="slice-anim"/>`
  ).join('');

  const donutDefs = `<defs>
    <linearGradient id="dg-0" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#64b5f6"/><stop offset="100%" stop-color="#1565c0"/>
    </linearGradient>
    <linearGradient id="dg-1" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#ef9a9a"/><stop offset="100%" stop-color="#b71c1c"/>
    </linearGradient>
    <linearGradient id="dg-2" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#ce93d8"/><stop offset="100%" stop-color="#6a1b9a"/>
    </linearGradient>
  </defs>`;

  document.getElementById('donut-wrap').innerHTML =
    `<svg viewBox="0 0 ${S} ${S}" width="${S}" height="${S}">${donutDefs}${pathTags}${labels}</svg>`;

  /* Easing ease-in-out cúbico — começa e termina devagar */
  const ease = t => t < .5 ? 4 * t * t * t : 1 - Math.pow(-2 * t + 2, 3) / 2;

  const svg = document.getElementById('donut-wrap').querySelector('svg');
  const paths = svg.querySelectorAll('path[data-si]');
  const t0 = performance.now();

  function frame(now) {
    const elapsed = now - t0;
    let running = false;

    plan.forEach((p, i) => {
      const sliceStart = i * STAGGER;
      const sliceElapsed = Math.max(0, elapsed - sliceStart);
      const progress = Math.min(sliceElapsed / DURATION, 1);
      const easedP = ease(progress);

      const currentA2 = p.a1 + (p.a2 - p.a1) * easedP;
      const el = paths[i];

      if (progress > 0) {
        /* Garante que não tentamos desenhar arco de comprimento zero */
        const safeA2 = currentA2 > p.a1 + 0.001 ? currentA2 : p.a1 + 0.001;
        el.setAttribute('d', arcPath(cx, cy, R, r, p.a1, safeA2));
        el.style.opacity = Math.min(0.93, easedP * 1.5 * 0.93);
      }

      if (progress < 1) running = true;
    });

    if (running) requestAnimationFrame(frame);
  }

  requestAnimationFrame(frame);
  document.getElementById('donut-legend').innerHTML =
    slices.map(sl => `
      <div class="dl-item">
        <div class="dl-dot" style="background:${sl.dotColor}"></div>
        <div>
          <div class="dl-label">${sl.label} <span class="dl-sub">(${sl.fmt})</span></div>
          <div class="dl-value">${(sl.val / total * 100).toFixed(1).replace('.', ',')}%</div>
        </div>
      </div>`).join('');
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HE TABLE
   ───────────────────────────────────────────────────────────────── */
function renderHETable(m) {
  const term = document.getElementById('he-search').value.trim();
  const termN = normalize(term);

  const lista = m.heFiltrada.filter(w => {
    if (!term) return true;
    if (normalize(w.n).includes(termN)) return true;
    if (String(w.mat ?? '').includes(term)) return true;
    if (normalize(w.setor ?? '').includes(termN)) return true;
    const situacao = w.s ? 'compareceu' : 'ausente';
    if (situacao.includes(termN)) return true;
    return false;
  });

  document.getElementById('he-tbody').innerHTML = lista.length
    ? lista.map((w, i) => `
      <tr>
        <td class="col-n">${i + 1}</td>
        <td style="font-family:var(--f-mono);font-size:.85rem">${w.mat ?? '—'}</td>
        <td class="ta-l nome-cell">${w.n}</td>
        <td class="ta-l" style="font-size:.85rem;color:var(--text2)">${w.setor ?? '—'}</td>
        <td>${w.s ? '<span class="sbadge sbadge--s">COMPARECEU</span>'
        : '<span class="sbadge sbadge--n">AUSENTE</span>'}</td>
        <td>${w.h > 0 ? F.hMM(w.h) : '—'}</td>
      </tr>`).join('')
    : '<tr><td colspan="6" style="text-align:center;color:var(--text3);padding:16px">Nenhum resultado encontrado.</td></tr>';

  document.getElementById('he-foot').innerHTML = `
    <div class="he-foot__cell">
      <div class="he-foot__lbl">TOTAL COMPARECERAM</div>
      <div class="he-foot__val he-foot__val--green" data-cu="${m.heComp}" data-fmt="int">0</div>
    </div>
    <div class="he-foot__cell">
      <div class="he-foot__lbl">TOTAL AUSENTES</div>
      <div class="he-foot__val he-foot__val--red" data-cu="${m.heAus}" data-fmt="int">0</div>
    </div>
    <div class="he-foot__cell">
      <div class="he-foot__lbl">TOTAL HORAS REALIZADAS</div>
      <div class="he-foot__val" data-cu="${m.heTrabH}" data-fmt="h">0,0h</div>
    </div>`;
  animCountInEl(document.getElementById('he-foot'), 900);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: INSIGHTS
   ───────────────────────────────────────────────────────────────── */
function renderInsights(m, setorLabel, turnoLabel) {
  const best = m.porDia.reduce((a, b) => (b.hTrab / b.hPrev) > (a.hTrab / a.hPrev) ? b : a);
  const worst = m.porDia.reduce((a, b) => (b.hTrab / b.hPrev) < (a.hTrab / a.hPrev) ? b : a);
  const totF = m.porDia.reduce((s, d) => s + d.faltas, 0);
  const totA = m.porDia.reduce((s, d) => s + d.atestados, 0);
  const totAt = m.porDia.reduce((s, d) => s + d.atrasos, 0);

  document.getElementById('analysis-text').innerHTML = [
    `A presença média da semana foi de ${F.pct(m.avgPct)} — ${setorLabel}${turnoLabel !== 'Todos os Turnos' ? ' / ' + turnoLabel : ''}.`,
    `Melhor desempenho na ${best.dia} (${F.pct(best.hTrab / best.hPrev)}), menor na ${worst.dia} (${F.pct(worst.hTrab / worst.hPrev)}).`,
    `Registradas ${totF} falta(s), ${totA} atestado(s) e ${totAt} atraso(s), resultando em ${F.h(m.hPerd)} de horas perdidas.`,
    `Eficiência da semana: ${F.pct(m.efic)}.`,
  ].map(f => `<li>${f}</li>`).join('');
}

/* ─────────────────────────────────────────────────────────────────
   BUSCA DE COLABORADORES
   ───────────────────────────────────────────────────────────────── */
function normalize(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}

function doSearch(term) {
  const dropdown = document.getElementById('search-dropdown');
  if (!term || term.length < 2) { closeSearch(); return; }

  const norm = normalize(term);
  const results = RAW.colabs.filter(c => {
    if (!c.nome && !c.mat) return false;
    if (normalize(c.nome).includes(norm)) return true;
    if (String(c.mat).startsWith(term)) return true;
    return false;
  }).slice(0, 10);

  if (!results.length) {
    dropdown.innerHTML = `<div class="search-no-result">Nenhum colaborador encontrado</div>`;
  } else {
    dropdown.innerHTML = results.map(c => `
      <div class="search-item" tabindex="0" role="option"
           data-mat="${c.mat}" data-nome="${c.nome}">
        <span class="search-item__mat">${escHtml(String(c.mat || 'S/N'))}</span>
        <span class="search-item__nome">${escHtml(c.nome)}</span>
        <span class="search-item__setor">${escHtml(c.turno || '')}</span>
      </div>`).join('');

    dropdown.querySelectorAll('.search-item').forEach(item => {
      item.addEventListener('click', () => {
        const mat = parseInt(item.dataset.mat);
        if (isNaN(mat)) return;
        openColabModal(mat);
        closeSearch();
        document.getElementById('search-colab').value = item.dataset.nome;
      });
      item.addEventListener('keydown', e => {
        if (e.key === 'Enter') item.click();
      });
    });
  }

  dropdown.hidden = false;
}

function closeSearch() {
  const dropdown = document.getElementById('search-dropdown');
  dropdown.hidden = true;
  dropdown.innerHTML = '';
}

/* ─────────────────────────────────────────────────────────────────
   MODAL COLABORADOR — detalhe individual
   ───────────────────────────────────────────────────────────────── */
function openColabModal(mat) {
  const colab = RAW.colabs.find(c => c.mat === mat);
  if (!colab) return;

  const regs = RAW.registros.filter(r => r.m === mat);
  const overlay = document.getElementById('modal-overlay');

  /* Header */
  document.getElementById('modal-title').textContent = colab.nome;
  document.getElementById('modal-meta').innerHTML = `
    <span class="modal-box__meta-chip">Matrícula: <strong>${escHtml(String(colab.mat))}</strong></span>
    <span class="modal-box__meta-chip">Setor: <strong>${escHtml(colab.setor)}</strong></span>
    <span class="modal-box__meta-chip">Turno: <strong>${escHtml(colab.turno)}</strong></span>
    <span class="modal-box__meta-chip">Status: <strong>${escHtml(colab.status)}</strong></span>`;

  /* Tabela por dia */
  if (!regs.length) {
    document.getElementById('modal-body').innerHTML =
      '<p style="text-align:center;color:#6a7f9a;padding:20px">Sem registros para este colaborador no período.</p>';
  } else {
    const totalPrev = regs.reduce((s, r) => s + r.p, 0);
    const totalTrab = regs.reduce((s, r) => s + r.t, 0);
    const totalPerd = regs.reduce((s, r) => s + r.x, 0);

    const rows = DIAS_MAP.map(dk => {
      const r = regs.find(r => r.d === dk);
      if (!r) return `<tr><td>${DIAS_LABEL[dk]}</td><td colspan="5" style="color:#aaa;text-align:center">—</td></tr>`;
      const isAlert = r.x > 0 || (r.o && r.o !== '-' && !r.o.includes('HORA EXTRA'));
      const motClass = isAlert ? 'modal-motivo modal-motivo--alert' : 'modal-motivo';
      const mot = r.o && r.o !== '-' ? r.o.replace(/\[LM\]/g, '').trim() : '—';
      return `
        <tr>
          <td>${DIAS_LABEL[dk]}</td>
          <td>${DATAS_MAP[dk]}</td>
          <td>${r.p > 0 ? F.h(r.p) : '—'}</td>
          <td>${r.t > 0 ? F.h(r.t) : '—'}</td>
          <td>${r.x > 0 ? F.h(r.x) : '—'}</td>
          <td><span class="${motClass}" title="${escHtml(mot)}">${escHtml(mot)}</span></td>
        </tr>`;
    }).join('');

    const efic = totalPrev > 0 ? (totalTrab / totalPrev * 100).toFixed(1).replace('.', ',') + '%' : '—';

    document.getElementById('modal-body').innerHTML = `
      <table class="modal-table">
        <thead>
          <tr>
            <th>DIA</th><th>DATA</th>
            <th>H. PREV.</th><th>H. TRAB.</th><th>H. PERD.</th>
            <th>MOTIVO / OCORRÊNCIA</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
        <tfoot>
          <tr>
            <td>TOTAL</td><td>—</td>
            <td>${F.h(totalPrev)}</td>
            <td>${F.h(totalTrab)}</td>
            <td>${totalPerd > 0 ? F.h(totalPerd) : '—'}</td>
            <td>Eficiência: ${efic}</td>
          </tr>
        </tfoot>
      </table>`;
  }

  overlay.hidden = false;
  document.getElementById('modal-close').focus();
}

/* ─────────────────────────────────────────────────────────────────
   MODAL DE HORÁRIOS DO COLABORADOR (Secundário)
   ───────────────────────────────────────────────────────────────── */
async function openPontoModal(mat, diaRaw) {
  const semAtual = STATE.semana || (RAW.semanas?.[RAW.semanas.length - 1]?.w);
  const records = RAW.registros.filter(r => String(r.m) === String(mat) && r.d === diaRaw && r.w === semAtual);
  if (!records.length) return;

  const first = records[0];
  const colabMap = Object.fromEntries((RAW.colabs || []).filter(c => c.mat).map(c => [c.mat, c]));
  const c = colabMap[mat] || {};
  const nome = c.nome || first.m;
  const turno = first.turno || c.turno || '';
  const setor = first.setor || c.setor || '';

  document.getElementById('cm-title').textContent = nome;
  document.getElementById('cm-meta').textContent = `Mat. ${mat}  ·  ${turno}  ·  ${setor}`;

  let dData = null;
  try {
    const diario = await bigStoreGet('diario_data');
    if (diario && diario.records) {
      const formattedIso = DATAS_MAP[diaRaw]; // e.g. "20/07"
      dData = diario.records.find(r => {
        if (String(r.mat) !== String(mat)) return false;
        if (r.data) {
          const p = r.data.split('-');
          if (p.length === 3 && p[2] + '/' + p[1] === formattedIso) return true;
        }
        return false;
      });
    }
  } catch (e) {
    console.error('Erro ao buscar diario_data', e);
  }

  const sourceObj = dData || first;

  const PUNCH_KEYS = ['e1', 's1', 'e2', 's2', 'e3', 's3', 'e4', 's4'];
  let maxPairs = 1;
  for (let i = 3; i >= 0; i--) {
    if (sourceObj[PUNCH_KEYS[i * 2]] || sourceObj[PUNCH_KEYS[i * 2 + 1]]) {
      maxPairs = Math.max(maxPairs, i + 1); break;
    }
  }

  let pairHeaders = '';
  for (let i = 0; i < maxPairs; i++) {
    pairHeaders += `<th>${i + 1}ª Entrada</th><th>${i + 1}ª Saída</th>`;
  }

  const mot = (first.o || '').toUpperCase();
  let status = 'PRESENTE', statusCls = 'cm-badge--pres';
  if (first._afastado || (typeof isAfastFormal === 'function' && isAfastFormal(mot)) || mot.includes('AFASTAMENTO') || mot.includes('LICENCA')) { status = 'AFASTAMENTO'; statusCls = 'cm-badge--afa'; }
  else if (mot.includes('FALTA') || (first.t === 0 && first.p > 0)) { status = 'FALTA'; statusCls = 'cm-badge--aus'; }
  else if (mot.includes('FÉRIA') || mot.includes('FERIA')) { status = 'FÉRIAS'; statusCls = 'cm-badge--fer'; }
  else if (mot.includes('ATESTADO') || mot.includes('DECLARA')) { status = 'ATESTADO'; statusCls = 'cm-badge--and'; }
  else if (mot.includes('ATRASO') || mot.includes('ANTECIPADA')) { status = 'ATRASO'; statusCls = 'cm-badge--ag'; }

  const dLabel = DIAS_LABEL[diaRaw] || diaRaw;

  let pairCells = '';
  for (let i = 0; i < maxPairs; i++) {
    const e = sourceObj[PUNCH_KEYS[i * 2]] || '';
    const s = sourceObj[PUNCH_KEYS[i * 2 + 1]] || '';
    pairCells += `<td class="cm-td-time${e ? '' : ' cm-td-empty'}">${e || '—'}</td>`;
    pairCells += `<td class="cm-td-time${s ? '' : ' cm-td-empty'}">${s || '—'}</td>`;
  }

  const hPrev = first.p > 0 ? F.h(first.p) : '—';
  const hTrab = first.t > 0 ? F.h(first.t) : '—';
  const hPerdVal = (first.p > 0) ? Math.max(0, first.p - first.t) : 0;
  const hPerd = hPerdVal > 0 ? F.h(hPerdVal) : '—';

  const tableRows = `<tr>
    <td class="cm-td-dia">${dLabel}</td>
    ${pairCells}
    <td class="cm-td-h">${hPrev}</td>
    <td class="cm-td-h cm-td-trab">${hTrab}</td>
    <td class="cm-td-h cm-td-perd">${hPerd}</td>
    <td><span class="cm-badge ${statusCls}">${status}</span></td>
  </tr>`;

  document.getElementById('cm-body').innerHTML = `
    <table class="cm-table">
      <thead><tr>
        <th>Dia</th>${pairHeaders}
        <th>H. Previstas</th><th>H. Trabalhadas</th><th>H. Perdidas</th><th>Status</th>
      </tr></thead>
      <tbody>${tableRows}</tbody>
    </table>`;

  const overlay = document.getElementById('colab-modal-overlay');
  if (!overlay) return;
  overlay.hidden = false;
  requestAnimationFrame(() => {
    requestAnimationFrame(() => overlay.classList.add('is-open'));
  });

  const closeBtn = document.getElementById('cm-close');
  if (closeBtn) closeBtn.onclick = closePontoModal;
  overlay.onclick = (e) => { if (e.target === overlay) closePontoModal(); };
}

function closePontoModal() {
  const overlay = document.getElementById('colab-modal-overlay');
  if (overlay && !overlay.hidden) {
    overlay.classList.remove('is-open');
    const done = () => { overlay.hidden = true; };
    overlay.addEventListener('transitionend', done, { once: true });
    setTimeout(done, 250);
  }
}


function closeModal() {
  document.getElementById('modal-overlay').hidden = true;
}


/* ─────────────────────────────────────────────────────────────────
   BOOT
   ───────────────────────────────────────────────────────────────── */
document.addEventListener('DOMContentLoaded', loadData);

