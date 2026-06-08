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
let SEMANA   = 0;
let PERIODO  = { ini:'—', fim:'—', dias:'SEGUNDA A SEXTA' };
const HE_PREV_H = 5;
const DIAS_MAP  = ['Segunda','Terca','Quarta','Quinta','Sexta'];
const DIAS_ABREV= {0:'SEG',1:'TER',2:'QUA',3:'QUI',4:'SEX'};
const DIAS_LABEL= {Segunda:'Segunda',Terca:'Terça',Quarta:'Quarta',Quinta:'Quinta',Sexta:'Sexta'};
let DATAS_MAP = {};

/* ─────────────────────────────────────────────────────────────────
   ESTADO GLOBAL
   ───────────────────────────────────────────────────────────────── */
let RAW    = null;
let STATE  = { setor:'', turno:'', semana:'' };
let METRICS = null;
let searchTimer = null;

/* ─────────────────────────────────────────────────────────────────
   LOAD DATA — busca do servidor; fallback para dados.js estático
   ───────────────────────────────────────────────────────────────── */
function loadData() {
  if (!sessionStorage.getItem('data_loaded')) { showZeroState(); return; }
  const cached = sessionStorage.getItem('semanal_data');
  if (!cached) { showZeroState(); return; }
  try {
    const data = JSON.parse(cached);
    applySemanalData(data);
    const v = sessionStorage.getItem('upload_version');
    if (v) updateVersionBadge(parseInt(v));
  } catch { showZeroState(); }
}

function applySemanalData(data) {
  SEMANA    = data.semana    || 0;
  PERIODO   = data.periodo   || { ini:'—', fim:'—', dias:'SEGUNDA A SEXTA' };
  DATAS_MAP = data.datasMap  || {};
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
  const turnos  = [...new Set(RAW.colabs.map(c => c.turno).filter(Boolean))].sort();

  const selSetor = document.getElementById('filter-setor');
  setores.forEach(s => {
    const o = document.createElement('option');
    o.value = s; o.textContent = s;
    selSetor.appendChild(o);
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
      o.textContent = s.periodo
        ? `${s.periodo.ini} a ${s.periodo.fim}`
        : s.w;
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
  PERIODO   = s.periodo  || { ini:'—', fim:'—', dias:'SEGUNDA A SEXTA' };
}

/* ─────────────────────────────────────────────────────────────────
   EVENTS
   ───────────────────────────────────────────────────────────────── */
function bindEvents() {
  document.getElementById('filter-setor').addEventListener('change', e => {
    STATE.setor = e.target.value;
    updateActiveTags();
    renderAll();
  });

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

function resetFilters() {
  STATE.setor   = '';
  STATE.turno   = '';
  document.getElementById('filter-setor').value = '';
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
  if (STATE.setor) wrap.appendChild(makeTag(STATE.setor, () => {
    STATE.setor = '';
    document.getElementById('filter-setor').value = '';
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
    if (STATE.setor && c.setor !== STATE.setor) return false;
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
  'FERIAS', 'FÉRIAS', 'FERIA',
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

  /* ── Por dia ── */
  const byDay = {};
  activeDias.forEach(d => byDay[d] = {
    dia: DIAS_LABEL[d], abrev: DIAS_ABREV[DIAS_MAP.indexOf(d)],
    data: DATAS_MAP[d],
    colabs:    new Set(),
    presentes: new Set(),
    hPrev:0, hTrab:0, hPerd:0,
    faltas:0, atestados:0, atrasos:0,
    faltasMat:    new Set(),
    meioPerMat:   new Set(),
    atestadosMat: new Set(),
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

    if (!isAfastFormal(r.o) && !mot.includes('BATIDA')) {
      if (r.t === 0 && r.p > 0) {
        /* Ausência dia inteiro: motivo vazio, FALTA ou ATESTADO */
        if (mot.includes('ATESTADO') || mot.includes('DECLARACAO')) {
          day.atestadosMat.add(r.m);
        } else {
          day.faltasMat.add(r.m);   /* inclui motivo vazio */
        }
      } else if (r.t > 0 && mot.includes('FALTA') && !mot.includes('JUSTIF')) {
        day.meioPerMat.add(r.m);   /* meio período */
      }
    }
    if (mot.includes('ATRASO') || mot.includes('ANTECIPADA')) day.atrasos++;
  });

  const porDia = activeDias.map(d => {
    const bd        = byDay[d];
    const faltas    = bd.faltasMat.size;
    const meioPer   = bd.meioPerMat.size;
    const atestados = bd.atestadosMat.size;
    const aus       = faltas + meioPer + atestados;
    const hPerd     = bd.hPerd;
    return {
      ...bd,
      hPerd,
      ideal:     bd.colabs.size,
      presentes: bd.presentes.size,
      faltas,
      meioPer,
      atestados,
      aus,
    };
  });

  /* ── Totais ── */
  const hPrev  = porDia.reduce((s,d) => s + d.hPrev, 0);
  const hTrab  = porDia.reduce((s,d) => s + d.hTrab, 0);
  const hPerd  = porDia.reduce((s,d) => s + d.hPerd, 0);
  const efic   = hPrev > 0 ? hTrab / hPrev : 0;
  const avgPres= porDia.reduce((s,d) => s + d.presentes, 0) / porDia.length;

  /* Headcount por status — aba Dados_Colaboradores filtrada por setor+turno
     Ideal = Ativos + Vagas Abertas (exclui Afastados conforme regra de negócio) */
  const countAtivo = colabs.filter(c => c.status === 'Ativo').length;
  const countVagas = colabs.filter(c => c.status === 'Vaga Aberta').length;
  const countAfas  = colabs.filter(c => c.status === 'Afastado').length;
  const avgIdeal   = countAtivo + countVagas;

  /* % presença: média dos 5 dias úteis (dias sem dados contam como 0) */
  const avgPct = porDia.reduce((s,d) => s + (d.ideal > 0 ? d.presentes / d.ideal : 0), 0) / porDia.length;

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
  const heFiltrada  = heSource.filter(w => {
    if (STATE.setor && w.setor !== STATE.setor) return false;
    if (STATE.turno && w.turno !== STATE.turno) return false;
    return true;
  });
  const heConv  = heFiltrada.length;
  const heComp  = heFiltrada.filter(w => w.s).length;
  const heAus   = heConv - heComp;
  const hePrevH = heConv * HE_PREV_H;
  const heTrabH = heFiltrada.reduce((s, w) => s + w.h, 0) / 3600;
  const heAprov = hePrevH > 0 ? heTrabH / hePrevH : 0;

  return {
    porDia, avgIdeal, avgPres, avgPct,
    countAtivo, countVagas, countAfas,
    hPrev, hTrab, hPerd, efic,
    heConv, heComp, heAus, hePrevH, heTrabH, heAprov,
    heFiltrada,
    totalColabs: colabs.length,
  };
}

/* ─────────────────────────────────────────────────────────────────
   FORMATADORES
   ───────────────────────────────────────────────────────────────── */
const F = {
  pct : v => (v * 100).toFixed(1).replace('.', ',') + '%',
  h   : v => v.toFixed(1).replace('.', ',') + 'h',
  hInt: v => Math.round(v).toLocaleString('pt-BR') + 'h',
  hMM : sec => {
    const h = Math.floor(sec / 3600);
    const m = Math.floor((sec % 3600) / 60);
    return `${String(h).padStart(2,'0')}:${String(m).padStart(2,'0')}`;
  },
  dec : v => Number(v.toFixed(1)).toLocaleString('pt-BR'),
};

/* ─────────────────────────────────────────────────────────────────
   COUNT-UP ANIMATION
   ───────────────────────────────────────────────────────────────── */
function countUp(el, to, fmt, dur) {
  if (!el) return;
  const ease  = t => 1 - Math.pow(1 - t, 3);
  const start = performance.now();
  (function tick(now) {
    const p = Math.min((now - start) / dur, 1);
    el.textContent = fmt(to * ease(p));
    if (p < 1) requestAnimationFrame(tick);
    else el.textContent = fmt(to);
  }(performance.now()));
}

function animCountInEl(container, dur) {
  if (!container) return;
  const fmtMap = { int: v => String(Math.round(v)), h: F.h, pct: F.pct, dec: F.dec, hint: F.hInt };
  container.querySelectorAll('[data-cu]').forEach(el => {
    const to  = parseFloat(el.dataset.cu);
    const fmt = fmtMap[el.dataset.fmt] || (v => String(Math.round(v)));
    if (isNaN(to)) return;
    el.textContent = fmt(0);
    countUp(el, to, fmt, dur);
  });
}

function animateRing(pct, dur) {
  const circ = 2 * Math.PI * 32;
  const arc  = document.getElementById('ring-arc');
  const txt  = document.getElementById('kv-presenca-pct');
  if (!arc || !txt) return;
  arc.setAttribute('class', 'ring-fill');
  arc.setAttribute('stroke-dasharray', `0 ${circ.toFixed(2)}`);
  const ease  = t => 1 - Math.pow(1 - t, 3);
  const start = performance.now();
  (function tick(now) {
    const p   = Math.min((now - start) / dur, 1);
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

  const colabs     = getFilteredColabs();
  const mats       = colabs.map(c => c.mat).filter(Boolean);
  const registros  = getRegistrosForMats(mats);
  const m          = computeMetrics(colabs, registros);
  METRICS          = m;

  const setorLabel = STATE.setor || 'Todos os Setores';
  const turnoLabel = STATE.turno || 'Todos os Turnos';

  renderHeader();
  renderKPIs(m);
  renderDailyTable(m);
  renderHorasProd(m);
  renderHESummary(m);
  renderBarChart(m);
  renderDonut(m);
  renderHETable(m);
  renderInsights(m, setorLabel, turnoLabel);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HEADER
   ───────────────────────────────────────────────────────────────── */
function renderHeader() {
  const setor = STATE.setor || 'TODOS OS SETORES';
  const turno = STATE.turno;

  /* Setor: mostra filtro ativo ou "TODOS OS SETORES" */
  const hdrSetor = document.getElementById('hdr-setor');
  if (hdrSetor) hdrSetor.textContent = setor.toUpperCase();

  /* Rótulo muda conforme filtros */
  const hdrSetorLbl = document.getElementById('hdr-setor-lbl');
  if (hdrSetorLbl) hdrSetorLbl.textContent = STATE.setor ? 'SETOR:' : 'VISUALIZAÇÃO:';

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
  document.getElementById('hdr-periodo').textContent    = `${PERIODO.ini} a ${PERIODO.fim}`;
  document.getElementById('hdr-semana').textContent     = `SEMANA ${SEMANA} · ${PERIODO.dias}`;
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: KPI STRIP
   ───────────────────────────────────────────────────────────────── */
function renderKPIs(m) {
  const D = 900;
  const g = id => document.getElementById(id);
  countUp(g('kv-ideal'),       m.avgIdeal,   v => String(Math.round(v)), D);
  countUp(g('kv-status-ativo'),m.countAtivo, v => String(Math.round(v)), D);
  countUp(g('kv-status-vagas'),m.countVagas, v => String(Math.round(v)), D);
  countUp(g('kv-status-afas'), m.countAfas,  v => String(Math.round(v)), D);
  animateRing(m.avgPct, D + 100);
  countUp(g('kv-htrab'), m.hTrab,    F.h, D);
  countUp(g('kv-hperd'), m.hPerd,    F.h, D);
  countUp(g('kv-he'),    m.heTrabH,  F.h, D);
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
          <td>${m.avgIdeal}</td>
          <td><strong>${d.presentes}</strong></td>
          <td>${d.faltas    > 0 ? `<span class="abs-badge abs-badge--red">${d.faltas}</span>`       : d.faltas}</td>
          <td>${d.meioPer   > 0 ? `<span class="abs-badge abs-badge--orange">${d.meioPer}</span>`  : d.meioPer}</td>
          <td>${d.atestados > 0 ? `<span class="abs-badge abs-badge--orange">${d.atestados}</span>`: d.atestados}</td>
          <td>${d.aus       > 0 ? `<span class="abs-badge abs-badge--gray">${d.aus}</span>`        : d.aus}</td>
          <td>${pBadge(pct)}</td>
        </tr>`;
    }).join('');

  /* Delegação de eventos — clique em qualquer linha do comparativo */
  document.getElementById('daily-tbody').onclick = e => {
    const tr = e.target.closest('tr[data-dia]');
    if (tr) openDayDetail(tr.dataset.dia, m);
  };

  const n      = m.porDia.length;
  const vPres  = m.porDia.reduce((s,d)=>s+d.presentes,0)/n;
  const vFalt  = m.porDia.reduce((s,d)=>s+d.faltas,0)/n;
  const vMeio  = m.porDia.reduce((s,d)=>s+d.meioPer,0)/n;
  const vAtes  = m.porDia.reduce((s,d)=>s+d.atestados,0)/n;
  const vAus   = m.porDia.reduce((s,d)=>s+d.aus,0)/n;

  document.getElementById('daily-tfoot').innerHTML = `
    <tr>
      <td class="ta-l">MÉDIA SEMANAL</td>
      <td data-cu="${m.avgIdeal}" data-fmt="int">0</td>
      <td data-cu="${vPres}"  data-fmt="dec">0</td>
      <td data-cu="${vFalt}"  data-fmt="dec">0</td>
      <td data-cu="${vMeio}"  data-fmt="dec">0</td>
      <td data-cu="${vAtes}"  data-fmt="dec">0</td>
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
  const colabs    = getFilteredColabs();
  const matSet    = new Set(colabs.map(c => c.mat).filter(Boolean));
  const colabMap  = Object.fromEntries(
    (RAW.colabs || []).filter(c => c.mat).map(c => [c.mat, c])
  );

  /* Converte label (ex: 'Terça') para chave raw dos registros (ex: 'Terca') */
  const diaRaw  = Object.keys(DIAS_LABEL).find(k => DIAS_LABEL[k] === dia) || dia;

  const semAtual = STATE.semana || (RAW.semanas?.[RAW.semanas.length-1]?.w);
  /* Registros do dia selecionado — ativos, semana correta */
  const regsDay = RAW.registros.filter(r => r.d === diaRaw && r.w === semAtual && matSet.has(r.m));
  /* Afastados do dia — semana correta */
  const regsAfast = RAW.registros.filter(r => r.d === diaRaw && r.w === semAtual && r.af === true);

  /* Dados do dia nos metrics */
  const diaData   = m.porDia.find(d => d.dia === dia || d.dia === DIAS_LABEL[Object.keys(DIAS_LABEL).find(k => DIAS_LABEL[k] === dia)]);
  const dataFmt   = diaData ? diaData.data : '';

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

  /* Remove duplicatas — prefere ocorrência sobre ausência pura */
  const vistos = new Set();
  const linhas = [];

  ocorrencias.forEach(r => {
    if (!vistos.has(r.m)) { vistos.add(r.m); linhas.push(r); }
  });
  ausentes.forEach(r => {
    if (!vistos.has(r.m)) { vistos.add(r.m); linhas.push(r); }
  });

  linhas.sort((a, b) => {
    const ma = (a.o||'').toUpperCase(), mb = (b.o||'').toUpperCase();
    if (ma.includes('FALTA') && !mb.includes('FALTA')) return -1;
    if (mb.includes('FALTA') && !ma.includes('FALTA')) return 1;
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
      const c   = colabMap[r.m] || {};
      const mot = (r.o || '').replace(/\[LM\]/g, '').trim() || 'Ausência sem motivo';
      const motU= mot.toUpperCase();
      let tipo  = 'other', tipoLabel = 'OCORRÊNCIA';
      if (r._afastado)                                         { tipo = 'afas';     tipoLabel = 'AFASTAMENTO'; }
      else if (motU.includes('FALTA'))                         { tipo = 'falta';    tipoLabel = 'FALTA'; }
      else if (motU.includes('ATESTADO') || motU.includes('DECLARACAO')) { tipo = 'atestado'; tipoLabel = 'ATESTADO'; }
      else if (motU.includes('ATRASO') || motU.includes('ANTECIPADA'))   { tipo = 'atraso';   tipoLabel = 'ATRASO'; }
      else if (motU.includes('AFASTAMENTO') || motU.includes('LICENCA')) { tipo = 'afas';     tipoLabel = 'AFASTAMENTO'; }
      else if (r.t === 0 && r.p > 0)                          { tipo = 'falta';    tipoLabel = 'AUSENTE'; }

      const isBatida = motU.includes('BATIDA');
      const hPerdVal = (!isBatida && r.p > 0) ? Math.max(0, r.p - r.t) : 0;
      const hPerd    = hPerdVal > 0 ? F.h(hPerdVal) : '—';
      return `
        <tr>
          <td class="col-n">${i+1}</td>
          <td class="ta-l" style="font-family:var(--f-sans);font-size:.72rem">${escHtml(c.nome || r.m)}</td>
          <td style="font-family:var(--f-mono);font-size:.7rem;color:var(--text3)">${escHtml(String(r.m))}</td>
          <td><span class="day-badge day-badge--${tipo}">${tipoLabel}</span></td>
          <td style="font-family:var(--f-sans);font-size:.68rem;color:var(--text2);max-width:160px;
                     white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="${escHtml(mot)}">${escHtml(mot)}</td>
          <td>${hPerd}</td>
        </tr>`;
    }).join('');

    document.getElementById('modal-body').innerHTML = `
      <table class="modal-table">
        <thead>
          <tr>
            <th class="col-n">Nº</th>
            <th class="ta-l">NOME</th>
            <th>MATRÍCULA</th>
            <th>TIPO</th>
            <th class="ta-l">MOTIVO / OCORRÊNCIA</th>
            <th>H. PERDIDAS</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
        <tfoot>
          <tr>
            <td colspan="2" class="ta-l">TOTAL</td>
            <td colspan="2">${linhas.length} registro(s)</td>
            <td>—</td>
            <td>${F.h(linhas.reduce((s,r)=>{
              const mot2=(r.o||'').toUpperCase();
              return s + (mot2.includes('BATIDA') ? 0 : Math.max(0,r.p-r.t));
            },0))}</td>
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
  countUp(g('kv-hprev'),  m.hPrev,  F.h,   D);
  countUp(g('kv-htrab2'), m.hTrab,  F.h,   D);
  countUp(g('kv-hperd2'), m.hPerd,  F.h,   D);
  countUp(g('kv-efic'),   m.efic,   F.pct, D);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HE SÁBADO
   ───────────────────────────────────────────────────────────────── */
function renderHESummary(m) {
  const D = 900, g = id => document.getElementById(id);
  countUp(g('kv-he-conv'),  m.heConv,    v => String(Math.round(v)), D);
  countUp(g('kv-he-comp'),  m.heComp,    v => String(Math.round(v)), D);
  countUp(g('kv-he-aus'),   m.heAus,     v => String(Math.round(v)), D);
  countUp(g('kv-he-hprev'), m.hePrevH,   F.hInt, D);
  countUp(g('kv-he-hreal'), m.heTrabH,   F.h,    D);
  countUp(g('kv-aprov'),    m.heAprov,   F.pct,  D);
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: BAR CHART
   ───────────────────────────────────────────────────────────────── */
function renderBarChart(m) {
  const W=380, H=260, padL=36, padR=10, padT=20, padB=30;
  const cW=W-padL-padR, cH=H-padT-padB;

  /* Eixo Y fixo: 0% a 100%, marcas de 10 em 10 */
  const minVal = 0;
  const maxVal = 1;
  const yRange = 1;
  const yPx    = v => padT + cH * (1 - v);
  const yH     = v => cH * v;

  const yLabels = [];
  for (let pct = 0; pct <= 100; pct += 10) {
    const v  = pct / 100;
    const py = yPx(v);
    yLabels.push(`
      <text x="${padL-5}" y="${(py+3.5).toFixed(1)}" text-anchor="end"
            font-family="IBM Plex Mono,monospace" font-size="9" fill="#52637a">
        ${pct}%
      </text>`);
  }


  const slotW = cW / m.porDia.length;
  const barW  = Math.min(slotW * 0.6, 54);

  const bars = m.porDia.map((d, i) => {
    const pct  = d.hPrev>0 ? d.hTrab/d.hPrev : 0;
    const cx   = padL + i*slotW + slotW/2;
    const bh   = Math.max(yH(pct), 1);
    const by   = yPx(pct);
    const lblY = Math.max(by - 5, padT - 2);
    const delay = (i * 60) + 'ms';
    return `
      <rect x="${(cx-barW/2).toFixed(1)}" y="${by.toFixed(1)}"
            width="${barW}" height="${bh.toFixed(1)}" fill="url(#bar-grad)" rx="2"
            class="bar-anim" style="animation-delay:${delay}"/>
      <text x="${cx.toFixed(1)}" y="${lblY.toFixed(1)}" text-anchor="middle"
            font-family="IBM Plex Mono,monospace" font-size="10" font-weight="700" fill="#1a3a6b">
        ${F.pct(pct)}
      </text>
      <text x="${cx.toFixed(1)}" y="${(padT+cH+16).toFixed(1)}" text-anchor="middle"
            font-family="IBM Plex Sans,sans-serif" font-size="10" font-weight="700"
            fill="#3a5070" letter-spacing="1">${d.abrev}</text>`;
  }).join('');

  /* Eixos em L — preto */
  const axes = `
    <line x1="${padL}" y1="${padT}" x2="${padL}" y2="${padT+cH}" stroke="#111" stroke-width="1.8"/>
    <line x1="${padL}" y1="${padT+cH}" x2="${W-padR}" y2="${padT+cH}" stroke="#111" stroke-width="1.8"/>`;

  const defs = `<defs>
    <linearGradient id="bar-grad" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#64b5f6"/>
      <stop offset="100%" stop-color="#1565c0"/>
    </linearGradient>
  </defs>`;

  document.getElementById('bar-chart').innerHTML = `
    <svg viewBox="0 0 ${W} ${H}" width="100%" height="${H}"
         role="img" aria-label="Presença diária">
      ${defs}${yLabels.join('')}${bars}${axes}
    </svg>`;
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: DONUT
   ───────────────────────────────────────────────────────────────── */
function arcPath(cx,cy,R,r,a1,a2) {
  const [c,s]=[Math.cos,Math.sin];
  const p=(a,rd)=>[cx+rd*c(a),cy+rd*s(a)];
  const[ox,oy]=p(a1,R),[tx,ty]=p(a2,R);
  const[ix,iy]=p(a1,r),[jx,jy]=p(a2,r);
  const lg=(a2-a1)>Math.PI?1:0;
  return `M${ox} ${oy} A${R} ${R} 0 ${lg} 1 ${tx} ${ty} L${jx} ${jy} A${r} ${r} 0 ${lg} 0 ${ix} ${iy}Z`;
}

function renderDonut(m) {
  const total = m.hTrab + m.hPerd + m.heTrabH;
  if (total === 0) { document.getElementById('donut-wrap').innerHTML=''; return; }

  const slices = [
    { label:'Horas Trabalhadas', val:m.hTrab,   color:'url(#dg-0)', dotColor:'#2196f3', fmt:F.h(m.hTrab)   },
    { label:'Horas Perdidas',    val:m.hPerd,   color:'url(#dg-1)', dotColor:'#e53935', fmt:F.h(m.hPerd)   },
    { label:'HE Sábado',         val:m.heTrabH, color:'url(#dg-2)', dotColor:'#8e24aa', fmt:F.h(m.heTrabH) },
  ];

  const S=190, cx=S/2, cy=S/2, R=84, r=46;
  const DURATION = 1200;  /* ms por fatia */
  const STAGGER  = 180;   /* ms de espera entre início de cada fatia */

  /* Calcula ângulos finais de cada fatia */
  const plan = [];
  let angle = -Math.PI/2;
  slices.forEach((sl, i) => {
    const sweep = (sl.val/total) * 2 * Math.PI;
    const pv    = sl.val/total;
    let labelHtml = '';
    if (pv > .02) {
      const mid = angle + sweep/2, lr = r + (R-r)/2;
      const fs  = pv>.15 ? 10 : pv>.07 ? 9 : 8;
      labelHtml = `<text x="${(cx+lr*Math.cos(mid)).toFixed(1)}"
                         y="${(cy+lr*Math.sin(mid)).toFixed(1)}"
                         text-anchor="middle" dominant-baseline="middle"
                         font-family="IBM Plex Mono,monospace"
                         font-size="${fs}" font-weight="700" fill="#fff">
                     ${(pv*100).toFixed(1).replace('.',',')}%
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
  const ease = t => t < .5 ? 4*t*t*t : 1 - Math.pow(-2*t+2, 3)/2;

  const svg    = document.getElementById('donut-wrap').querySelector('svg');
  const paths  = svg.querySelectorAll('path[data-si]');
  const t0     = performance.now();

  function frame(now) {
    const elapsed = now - t0;
    let running = false;

    plan.forEach((p, i) => {
      const sliceStart   = i * STAGGER;
      const sliceElapsed = Math.max(0, elapsed - sliceStart);
      const progress     = Math.min(sliceElapsed / DURATION, 1);
      const easedP       = ease(progress);

      const currentA2 = p.a1 + (p.a2 - p.a1) * easedP;
      const el        = paths[i];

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
  document.getElementById('donut-legend').innerHTML=
    slices.map(sl=>`
      <div class="dl-item">
        <div class="dl-dot" style="background:${sl.dotColor}"></div>
        <div>
          <div class="dl-label">${sl.label} <span class="dl-sub">(${sl.fmt})</span></div>
          <div class="dl-value">${(sl.val/total*100).toFixed(1).replace('.',',')}%</div>
        </div>
      </div>`).join('');
}

/* ─────────────────────────────────────────────────────────────────
   RENDER: HE TABLE
   ───────────────────────────────────────────────────────────────── */
function renderHETable(m) {
  const term  = document.getElementById('he-search').value.trim();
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
    ? lista.map((w,i)=>`
      <tr>
        <td class="col-n">${i+1}</td>
        <td style="font-family:var(--f-mono);font-size:.68rem">${w.mat ?? '—'}</td>
        <td class="ta-l nome-cell">${w.n}</td>
        <td class="ta-l" style="font-size:.68rem;color:var(--text2)">${w.setor ?? '—'}</td>
        <td>${w.s?'<span class="sbadge sbadge--s">COMPARECEU</span>'
               :'<span class="sbadge sbadge--n">AUSENTE</span>'}</td>
        <td>${w.h>0 ? F.hMM(w.h) : '—'}</td>
      </tr>`).join('')
    : '<tr><td colspan="6" style="text-align:center;color:var(--text3);padding:16px">Nenhum resultado encontrado.</td></tr>';

  document.getElementById('he-foot').innerHTML=`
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
  const best  = m.porDia.reduce((a,b)=>(b.hTrab/b.hPrev)>(a.hTrab/a.hPrev)?b:a);
  const worst = m.porDia.reduce((a,b)=>(b.hTrab/b.hPrev)<(a.hTrab/a.hPrev)?b:a);
  const totF  = m.porDia.reduce((s,d)=>s+d.faltas,0);
  const totA  = m.porDia.reduce((s,d)=>s+d.atestados,0);
  const totAt = m.porDia.reduce((s,d)=>s+d.atrasos,0);

  document.getElementById('analysis-text').innerHTML = [
    `A presença média da semana foi de ${F.pct(m.avgPct)} — ${setorLabel}${turnoLabel !== 'Todos os Turnos' ? ' / ' + turnoLabel : ''}.`,
    `Melhor desempenho na ${best.dia} (${F.pct(best.hTrab/best.hPrev)}), menor na ${worst.dia} (${F.pct(worst.hTrab/worst.hPrev)}).`,
    `Registradas ${totF} falta(s), ${totA} atestado(s) e ${totAt} atraso(s), resultando em ${F.h(m.hPerd)} de horas perdidas.`,
    `Eficiência da semana: ${F.pct(m.efic)}.`,
  ].map(f => `<li>${f}</li>`).join('');
}

/* ─────────────────────────────────────────────────────────────────
   BUSCA DE COLABORADORES
   ───────────────────────────────────────────────────────────────── */
function normalize(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase();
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

  const regs  = RAW.registros.filter(r => r.m === mat);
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
    const totalPrev = regs.reduce((s,r)=>s+r.p,0);
    const totalTrab = regs.reduce((s,r)=>s+r.t,0);
    const totalPerd = regs.reduce((s,r)=>s+r.x,0);

    const rows = DIAS_MAP.map(dk => {
      const r = regs.find(r => r.d === dk);
      if (!r) return `<tr><td>${DIAS_LABEL[dk]}</td><td colspan="5" style="color:#aaa;text-align:center">—</td></tr>`;
      const isAlert = r.x > 0 || (r.o && r.o !== '-' && !r.o.includes('HORA EXTRA'));
      const motClass = isAlert ? 'modal-motivo modal-motivo--alert' : 'modal-motivo';
      const mot = r.o && r.o !== '-' ? r.o.replace(/\[LM\]/g,'').trim() : '—';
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

    const efic = totalPrev > 0 ? (totalTrab/totalPrev*100).toFixed(1).replace('.',',')+'%' : '—';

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
            <td>${totalPerd>0?F.h(totalPerd):'—'}</td>
            <td>Eficiência: ${efic}</td>
          </tr>
        </tfoot>
      </table>`;
  }

  overlay.hidden = false;
  document.getElementById('modal-close').focus();
}

function closeModal() {
  document.getElementById('modal-overlay').hidden = true;
}


/* ─────────────────────────────────────────────────────────────────
   BOOT
   ───────────────────────────────────────────────────────────────── */
document.addEventListener('DOMContentLoaded', loadData);

