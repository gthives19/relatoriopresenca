'use strict';

/* ════════════════════════════════════════════════════════════════════
   PROCESSADOR XLSX — client-side (GitHub Pages / sem servidor)
   Lógica idêntica ao server.js processXlsx()
   Requer window.XLSX (SheetJS via CDN)
   ════════════════════════════════════════════════════════════════════ */

const TURNO_START_CLI = { 3: 16.5 };

function _xlDateWD(v) {
  if (!v || typeof v !== 'number') return null;
  return new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000).getUTCDay();
}

function _xlTimeToH(v) {
  if (v == null || typeof v !== 'number') return 0.0;
  return Math.round((v - Math.floor(v)) * 24 * 10000) / 10000;
}

/* Mapeamento normalizado: remove acentos + lowercase para tolerar variações de cabeçalho */
function _normKey(s) {
  return String(s).trim().normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}
function _colIdxN(headerRow) {
  const map = {};
  (headerRow || []).forEach((cell, i) => { if (cell != null) map[_normKey(String(cell))] = i; });
  return map;
}

const _CN = (row, map, name) => row[map[_normKey(name)]];


function _mondayOf(iso) {
  const dt  = new Date(iso + 'T12:00:00');
  const dow = dt.getDay();
  const mon = new Date(dt);
  mon.setDate(dt.getDate() - (dow === 0 ? 6 : dow - 1));
  return mon.toISOString().split('T')[0];
}

/**
 * Calcula horas trabalhadas, extras e faltas corretamente
 * para qualquer turno, incluindo os que cruzam a meia-noite.
 */
function calcularHorasTurno(registro) {
  const TOLERANCIA_MIN = 5;
  const turno      = String(registro[3] || '');
  const e1_seg     = registro[6];
  const s1_seg     = registro[7];
  const e2_seg     = registro[8];
  const s2_seg     = registro[9];
  const prevSeg    = registro[14];
  const obs        = String(registro[20] || '');

  if (!prevSeg) return { trabalhadasMin: 0, extrasMin: 0, faltaMin: 0, status: 'folga' };

  const previstas_min = prevSeg / 60;
  const ausenciaJustificada = ['Férias', 'Feriado', 'Atestado', 'DECLARACAO', 'Afastado'];
  if (ausenciaJustificada.some(p => obs.includes(p))) {
    return { trabalhadasMin: 0, extrasMin: 0, faltaMin: 0, status: 'justificado' };
  }

  const is4turno = turno.includes('00:00') || turno.includes('MADRUGADA') || turno.includes('4º');
  const is3turno = turno.includes('16:30') || turno.includes('3º');
  let trabalhadasMin = 0;

  if (is4turno) {
    if (!e1_seg && !s1_seg) return { trabalhadasMin: 0, extrasMin: 0, faltaMin: previstas_min, status: 'ausente' };
    if (e1_seg && s1_seg) {
      const e_min = e1_seg / 60;
      const s_min = s1_seg / 60;
      trabalhadasMin = e_min > s_min ? (1440 - e_min) + s_min : s_min - e_min;
    } else {
      return { trabalhadasMin: 0, extrasMin: 0, faltaMin: previstas_min, status: 'ausente' };
    }
  } else if (is3turno) {
    if (!e1_seg && !s1_seg && !e2_seg && !s2_seg) return { trabalhadasMin: 0, extrasMin: 0, faltaMin: previstas_min, status: 'ausente' };
    let bloco1 = 0;
    if (e1_seg && s1_seg) bloco1 = (s1_seg - e1_seg) / 60;
    let bloco2 = 0;
    if (e2_seg && s2_seg) {
      const e2_min = e2_seg / 60;
      const s2_min = s2_seg / 60;
      bloco2 = s2_min < e2_min ? (1440 - e2_min) + s2_min : s2_min - e2_min;
    }
    trabalhadasMin = bloco1 + bloco2;
  } else {
    return null;
  }

  let extrasMin = 0;
  let faltaMin  = 0;
  if (trabalhadasMin >= previstas_min - TOLERANCIA_MIN) {
    if (trabalhadasMin > previstas_min + TOLERANCIA_MIN) extrasMin = trabalhadasMin - previstas_min;
  } else {
    faltaMin = previstas_min - trabalhadasMin;
  }
  return { trabalhadasMin, extrasMin, faltaMin, status: trabalhadasMin > 0 ? 'presente' : 'ausente' };
}

/* Lê File → ArrayBuffer → processa → resolve({ semanal, diario, info }) */
function processXlsxClient(file) {
  return new Promise((resolve, reject) => {
    if (typeof XLSX === 'undefined') return reject(new Error('SheetJS não carregado'));
    const reader = new FileReader();
    reader.onerror = () => reject(new Error('Erro ao ler arquivo'));
    reader.onload  = e => {
      try { resolve(_processWb(XLSX.read(new Uint8Array(e.target.result), { type: 'array' }))); }
      catch (err) { reject(err); }
    };
    reader.readAsArrayBuffer(file);
  });
}

function _processWb(wb) {
  const abas    = wb.SheetNames.join(', ');
  const fmtBR   = iso => { const [y,m,d] = iso.split('-'); return `${d}/${m}/${y}`; };
  const fmtDDMM = iso => { const [,m,d]  = iso.split('-'); return `${d}/${m}`; };

  /* ── 1. Colaboradores ── */
  const ws_c = wb.Sheets['Dados_Colaboradores'];
  if (!ws_c) throw new Error(`Aba "Dados_Colaboradores" não encontrada. Abas: ${abas}`);

  const rows_c = XLSX.utils.sheet_to_json(ws_c, { header: 1, defval: null });
  if (!rows_c.length) throw new Error('Aba "Dados_Colaboradores" sem dados');
  const CC = _colIdxN(rows_c[0]);
  const colabs = [], matMap = {};

  for (let i = 1; i < rows_c.length; i++) {
    const r = rows_c[i];
    if (!_CN(r,CC,'Nome Completo') && !_CN(r,CC,'Matrícula')) continue;
    if (!_CN(r,CC,'Setor')) continue;
    const mat     = _CN(r,CC,'Matrícula') != null ? parseInt(_CN(r,CC,'Matrícula')) : null;
    const recurso = _CN(r,CC,'Recurso')   ? String(_CN(r,CC,'Recurso')).trim()   : null;
    const nomeR   = _CN(r,CC,'Nome Completo') ? String(_CN(r,CC,'Nome Completo')).trim() : null;
    const nome    = nomeR ? (nomeR.includes(' - ') ? nomeR.split(' - ')[0].trim() : nomeR) : null;
    const setor   = _CN(r,CC,'Setor')          ? String(_CN(r,CC,'Setor')).trim()          : null;
    const turno   = _CN(r,CC,'Turno')          ? String(_CN(r,CC,'Turno')).trim()          : null;
    const status  = _CN(r,CC,'Status')         ? String(_CN(r,CC,'Status')).trim()         : null;
    const jornada = _CN(r,CC,'Jornada Padrão') != null ? parseFloat(_CN(r,CC,'Jornada Padrão')) : null;
    colabs.push({ mat, recurso, nome, setor, turno, status, jornada });
    if (mat) matMap[mat] = { setor, turno, recurso, jornada };
  }

  /* ── 2. Registros diários ── */
  const DAY_JS = { 1:'Segunda', 2:'Terca', 3:'Quarta', 4:'Quinta', 5:'Sexta' };
  const ws_d   = wb.Sheets['dados'];
  if (!ws_d) throw new Error(`Aba "dados" não encontrada. Abas: ${abas}`);

  const rows_d    = XLSX.utils.sheet_to_json(ws_d, { header: 1, defval: null });
  if (!rows_d.length) throw new Error('Aba "dados" sem dados');
  const CD        = _colIdxN(rows_d[0]);
  const registros = [], weekDDMap = {}, pontoMap = {};
  const allDates  = new Set();
  const todayISO  = new Date().toISOString().split('T')[0];

  // ==========================================
  // PRE-PROCESSAMENTO: Montar mapa de batidas
  // ==========================================
  const rawPunches = {};
  for (let i = 1; i < rows_d.length; i++) {
    const r = rows_d[i];
    const rData = _CN(r,CD,'Data'), rMat = _CN(r,CD,'Mat.');
    if (!rData || !rMat) continue;
    let iso = null;
    if (rData instanceof Date) iso = rData.toISOString().split('T')[0];
    else if (typeof rData === 'number') iso = new Date(Date.UTC(1899,11,30)+Math.floor(rData)*86400000).toISOString().split('T')[0];
    if (iso) {
      rawPunches[String(parseInt(rMat)) + '_' + iso] = r;
    }
  }

  for (let i = 1; i < rows_d.length; i++) {
    const r = rows_d[i];
    const rData = _CN(r,CD,'Data'), rMat = _CN(r,CD,'Mat.');
    if (!rData || !rMat) continue;
    const wd = _xlDateWD(rData);
    if (wd === null) continue;

    let isoDate = null;
    if (rData instanceof Date) isoDate = rData.toISOString().split('T')[0];
    else if (typeof rData === 'number')
      isoDate = new Date(Date.UTC(1899,11,30)+Math.floor(rData)*86400000).toISOString().split('T')[0];

    if (isoDate && wd >= 1 && wd <= 5) allDates.add(isoDate);
    else if (isoDate && wd === 6 && /madrugada|00:00/i.test(_CN(r,CD,'Turno') || '')) allDates.add(isoDate);

    // --- CÁLCULO DE HORAS CORRIGIDO PARA TURNOS NOTURNOS ---
    let tVal = _xlTimeToH(_CN(r,CD,'Trabalhadas'));
    let xVal = _CN(r,CD,'Falta/Atraso') != null ? _xlTimeToH(_CN(r,CD,'Falta/Atraso')) : 0.0;
    
    const getSeg = name => {
      const v = _CN(r,CD,name);
      return (v != null && typeof v === 'number') ? Math.round((v - Math.floor(v)) * 86400) : null;
    };

    const linhaDoExcel = [];
    linhaDoExcel[3]  = _CN(r,CD,'Turno');
    linhaDoExcel[6]  = getSeg('1º Entrada');
    linhaDoExcel[7]  = getSeg('1º Saída');
    linhaDoExcel[8]  = getSeg('2º Entrada');
    linhaDoExcel[9]  = getSeg('2º Saída');
    linhaDoExcel[14] = getSeg('Previstas');
    linhaDoExcel[20] = _CN(r,CD,'Observações');

    // Se houver deslocamento do 3º turno no Excel, corrige os inputs para a função
    const _e1Raw = _xlTimeToH(_CN(r,CD,'1º Entrada'));
    const _s1Raw = _xlTimeToH(_CN(r,CD,'1º Saída'));
    if (/16:30|16:25|noturno/i.test(linhaDoExcel[3] || '') && _e1Raw > 0 && _e1Raw <= 6 && _s1Raw >= 16) {
      linhaDoExcel[6] = getSeg('1º Saída');
      linhaDoExcel[7] = getSeg('2º Entrada');
      linhaDoExcel[8] = getSeg('2º Saída');
      linhaDoExcel[9] = null;
    }

    const is4T = /madrugada|00:00/i.test(_CN(r,CD,'Turno') || '');
    if (is4T) {
      const NOITE_MIN   = 22 * 3600;
      const MANHA_MAX   = 8  * 3600;
      const JORNADA_SEG = 6  * 3600;

      const e1Curr = getSeg('1º Entrada');
      const s1Curr = getSeg('1º Saída');

      const dtP = new Date(isoDate + 'T12:00:00'); dtP.setDate(dtP.getDate() - 1);
      const dtN = new Date(isoDate + 'T12:00:00'); dtN.setDate(dtN.getDate() + 1);
      const prevRow4 = rawPunches[String(parseInt(rMat)) + '_' + dtP.toISOString().split('T')[0]];
      const nextRow4 = rawPunches[String(parseInt(rMat)) + '_' + dtN.toISOString().split('T')[0]];

      const _g4 = (row, col) => {
        if (!row) return null;
        const v = row[CD[_normKey(col)]];
        return (v != null && typeof v === 'number') ? Math.round((v - Math.floor(v)) * 86400) : null;
      };

      const e1Prev = _g4(prevRow4, '1º Entrada');
      const s1Prev = _g4(prevRow4, '1º Saída');
      const e1Next = _g4(nextRow4, '1º Entrada');
      const s1Next = _g4(nextRow4, '1º Saída');

      const prevNight = (e1Prev !== null && e1Prev >= NOITE_MIN) ? e1Prev
                      : (s1Prev !== null && s1Prev >= NOITE_MIN) ? s1Prev
                      : null;

      let entradaCorr = null;
      let saidaCorr   = null;
      let isFill      = false;

      if (e1Curr !== null && e1Curr >= NOITE_MIN && s1Curr !== null && s1Curr < MANHA_MAX) {
        entradaCorr = e1Curr; saidaCorr = s1Curr;                // Caso A'

      } else if (s1Curr !== null && s1Curr >= NOITE_MIN && (e1Curr === null || e1Curr < MANHA_MAX)) {
        entradaCorr = s1Curr;                                     // Caso E
        if      (e1Next !== null && e1Next < MANHA_MAX) saidaCorr = e1Next;
        else if (s1Next !== null && s1Next < MANHA_MAX) saidaCorr = s1Next;
        else { saidaCorr = (entradaCorr + JORNADA_SEG) % 86400; isFill = true; }

      } else if (e1Curr !== null && e1Curr < MANHA_MAX && s1Curr !== null && s1Curr < MANHA_MAX && e1Curr < s1Curr) {
        entradaCorr = e1Curr; saidaCorr = s1Curr;                // Caso A

      } else if (prevNight !== null) {
        entradaCorr = prevNight;                                  // Caso B
        if      (s1Curr !== null && s1Curr < MANHA_MAX) saidaCorr = s1Curr;
        else if (e1Curr !== null && e1Curr < MANHA_MAX) saidaCorr = e1Curr;
        else if (e1Next !== null && e1Next < MANHA_MAX) saidaCorr = e1Next;
        else if (s1Next !== null && s1Next < MANHA_MAX) saidaCorr = s1Next;
        else { saidaCorr = (entradaCorr + JORNADA_SEG) % 86400; isFill = true; }

      } else if (e1Curr === null && s1Curr !== null && s1Curr < MANHA_MAX) {
        saidaCorr = s1Curr;                                       // Caso C

      } else if (e1Curr !== null && e1Curr >= NOITE_MIN && s1Curr === null) {
        entradaCorr = e1Curr;                                     // Caso D
        if      (e1Next !== null && e1Next < MANHA_MAX) saidaCorr = e1Next;
        else if (s1Next !== null && s1Next < MANHA_MAX) saidaCorr = s1Next;
        else { saidaCorr = (entradaCorr + JORNADA_SEG) % 86400; isFill = true; }
      }

      // Invalida se HT calculado > 10h (anomalia para turno de 6h)
      if (entradaCorr !== null && saidaCorr !== null) {
        const eM = entradaCorr / 60, sM = saidaCorr / 60;
        if ((eM > sM ? (1440 - eM) + sM : sM - eM) > 600) {
          entradaCorr = null; saidaCorr = null;
        }
      }

      linhaDoExcel[6] = entradaCorr;
      linhaDoExcel[7] = saidaCorr;
      linhaDoExcel[8] = null;
      linhaDoExcel[9] = null;
    }

    const calcTurno = calcularHorasTurno(linhaDoExcel);
    if (calcTurno !== null) {
      if (calcTurno.trabalhadasMin > 0) {
        tVal = calcTurno.trabalhadasMin / 60;
        xVal = calcTurno.faltaMin / 60;
      } else if (is4T && tVal > 10) {
        // HT do XLSX anômalo (> 10h) para turno de 6h — força ausente
        tVal = 0;
        xVal = (linhaDoExcel[14] || 0) / 3600;
      }
      // calcTurno=0 com tVal(XLSX) em range normal → mantém tVal como fallback
    }
    // --------------------------------------------------------

    if (DAY_JS[wd] && isoDate) {
      const w = _mondayOf(isoDate);
      if (!weekDDMap[w]) weekDDMap[w] = {};
      if (!weekDDMap[w][DAY_JS[wd]]) weekDDMap[w][DAY_JS[wd]] = isoDate;

      let o = _CN(r,CD,'Observações') != null ? String(_CN(r,CD,'Observações')).trim() : '';
      if (o === '-' || o === 'None') o = '';
      const analise   = _CN(r,CD,'Analise') != null ? String(_CN(r,CD,'Analise')).trim() : 'Ativo';
      const afastado  = analise === 'Afastado';
      const matKey    = parseInt(rMat);
      if (!matMap[matKey]) continue;
      const jornada       = matMap[matKey]?.jornada || 0;
      const pFromXls      = _xlTimeToH(_CN(r,CD,'Previstas'));
      const ent1Semanal   = _xlTimeToH(_CN(r,CD,'1º Entrada'));
      const pSemanal      = afastado ? 0 : (pFromXls > 0 ? pFromXls : jornada);
      const is4TSem       = /madrugada|00:00/i.test(_CN(r,CD,'Turno') || '');
      const e1hSem        = is4TSem ? (linhaDoExcel[6] !== null ? linhaDoExcel[6]/86400 * 24 : 0) : ent1Semanal;
      const hasRealPunchSem = is4TSem ? (e1hSem >= 22 || tVal > 0) : ent1Semanal > 0;
      const emAndamento   = isoDate === todayISO && hasRealPunchSem && (tVal === 0 || pSemanal > tVal);
      const turnoNumS     = parseInt((matMap[matKey]?.turno || '').match(/\d+/)?.[0]);
      const turnoStartS   = TURNO_START_CLI[turnoNumS];
      const nowHS         = new Date().getHours() + new Date().getMinutes() / 60;
      const aguardSemanal = isoDate === todayISO && tVal === 0 && e1hSem === 0
                          && turnoStartS !== undefined && nowHS < turnoStartS;
      registros.push({
        m: matKey, d: DAY_JS[wd], w,
        p: pSemanal, t: tVal,
        x: (emAndamento || aguardSemanal) ? 0.0 : xVal,
        o, ea: emAndamento || aguardSemanal, af: afastado,
      });
    }

    if (isoDate && (wd >= 1 && wd <= 5 || wd === 6 && is4T)) {
      const matInt  = parseInt(rMat);
      if (!matMap[matInt]) continue;
      const mat     = String(matInt);
      const jornada = matMap[matInt]?.jornada || 0;
      const analiseD  = _CN(r,CD,'Analise') != null ? String(_CN(r,CD,'Analise')).trim() : 'Ativo';
      const afastadoD = analiseD === 'Afastado';

      const htXls = tVal;
      const _e1 = _xlTimeToH(_CN(r,CD,'1º Entrada')); const _s1 = _xlTimeToH(_CN(r,CD,'1º Saída'));
      const _e2 = _xlTimeToH(_CN(r,CD,'2º Entrada')); const _s2 = _xlTimeToH(_CN(r,CD,'2º Saída'));
      const _e3 = _xlTimeToH(_CN(r,CD,'3º Entrada')); const _s3 = _xlTimeToH(_CN(r,CD,'3º Saída'));
      const _e4 = _xlTimeToH(_CN(r,CD,'4º Entrada')); const _s4 = _xlTimeToH(_CN(r,CD,'4º Saída'));

      const is4T = /madrugada|00:00/i.test(_CN(r,CD,'Turno') || '');
      const is3T = /16:30|16:25|noturno/i.test(_CN(r,CD,'Turno') || '');
      const deslocado3T = is3T && _e1 > 0 && _e1 <= 6 && _s1 >= 16;

      // Para o 4º turno, o tVal e xVal foram calculados usando linhaDoExcel reescrita.
      // Usamos esses mesmos valores (em horas) para a exibição no diário
      const e1h = is4T ? (linhaDoExcel[6] !== null ? linhaDoExcel[6]/86400 * 24 : 0) : (deslocado3T ? _s1 : _e1);
      const s1r = is4T ? (linhaDoExcel[7] !== null ? linhaDoExcel[7]/86400 * 24 : 0) : (deslocado3T ? _e2 : _s1);
      const e2r = is4T ? 0 : (deslocado3T ? _s2 : _e2);
      const s2r = is4T ? 0 : (deslocado3T ? 0   : _s2);

      const toHHMM = h => h > 0
        ? `${String(Math.floor(h)).padStart(2,'0')}:${String(Math.round((h%1)*60)).padStart(2,'0')}`
        : '';

      const e1 = toHHMM(e1h); const s1 = toHHMM(s1r);
      const e2 = toHHMM(e2r); const s2 = toHHMM(s2r);
      const e3 = deslocado3T ? '' : toHHMM(_e3); const s3 = deslocado3T ? '' : toHHMM(_s3);
      const e4 = deslocado3T ? '' : toHHMM(_e4); const s4 = deslocado3T ? '' : toHHMM(_s4);

      const hasAnyPunch = is4T
        ? (_e1 >= 22 || htXls > 0)
        : (e1h > 0 || e2r > 0 || (!deslocado3T && (_e3 > 0 || _e4 > 0)));

      const hasPoint = isoDate < todayISO ? htXls > 0 : hasAnyPunch;
      const hpH = afastadoD ? 0 : (_xlTimeToH(_CN(r,CD,'Previstas')) > 0 ? _xlTimeToH(_CN(r,CD,'Previstas')) : jornada);
      const hp  = toHHMM(hpH);
      const htH = (deslocado3T || !hasPoint) ? 0 : htXls;
      const ht  = toHHMM(htH);
      const isToday = isoDate === todayISO;

      const turnoCompleto = is4T  ? htXls > 0
        : s2r > 0                 ? true
        : e2r > 0                 ? false
        : s1r > 0 && htXls > 0 && hpH > 0 && htXls >= hpH * 0.6;

      const emAnd      = isToday && hasAnyPunch && !turnoCompleto;
      const aguardando = isToday && !hasAnyPunch;
      const hperd  = (emAnd || aguardando) ? 0 : xVal; // Usa a falta já corrigida
      const motivo = _CN(r,CD,'Observações') != null ? String(_CN(r,CD,'Observações')).trim() : '';
      const diaNome = wd === 6 ? 'Sábado'
        : (DAY_JS[wd]
          ? { Segunda:'Segunda-feira', Terca:'Terça-feira', Quarta:'Quarta-feira',
              Quinta:'Quinta-feira', Sexta:'Sexta-feira' }[DAY_JS[wd]] || '' : '');

      if (!pontoMap[mat]) pontoMap[mat] = {};
      if (!pontoMap[mat][isoDate] || hasPoint)
        pontoMap[mat][isoDate] = { hasPoint, emAnd, aguardando, afastado: afastadoD,
          dia: diaNome, hp, ht, hperd, motivo, e1, s1, e2, s2, e3, s3, e4, s4 };
    }
  }

  /* ── 3. HE Sábado ── */
  const ws_he  = wb.Sheets['HE_SABADO'];
  const heSabado = [], heByWeek = {};
  let semana = null;

  if (ws_he) {
    const rows_he = XLSX.utils.sheet_to_json(ws_he, { header: 1, defval: null });
    const CH = _colIdxN(rows_he[0]);
    /* Coluna de data pode se chamar 'Data' (serial Excel) ou 'Semana' (nº ISO da semana) */
    const _heDate = r => _CN(r,CH,'Data') ?? _CN(r,CH,'Semana');

    /* Detecta se o valor é nº de semana ISO (< 200) ou serial de data Excel (> 1000) */
    const _firstVal  = _heDate(rows_he.slice(1).find(r => _heDate(r) != null) || []);
    const _heIsWeekNum = typeof _firstVal === 'number' && _firstVal > 0 && _firstVal < 200;

    /* Se for nº de semana ISO: constrói mapa semanaISO → Monday da semana de trabalho */
    const _isoWk = iso => {
      const d   = new Date(iso + 'T12:00:00');
      const thu = new Date(d);
      thu.setDate(d.getDate() + (4 - (d.getDay() || 7)));
      const jan1 = new Date(Date.UTC(thu.getFullYear(), 0, 1));
      return Math.ceil(((thu - jan1) / 86400000 + 1) / 7);
    };
    const _wkNumToMonday = {};
    if (_heIsWeekNum) {
      Object.keys(weekDDMap).forEach(mon => { _wkNumToMonday[_isoWk(mon)] = mon; });
    }

    for (const r of rows_he.slice(1).filter(r => _heDate(r) != null)) {
      const rD = _heDate(r);
      if (typeof rD !== 'number') continue;
      let w;
      if (_heIsWeekNum) {
        w = _wkNumToMonday[rD] || ('semana-' + rD);
      } else {
        const sabISO = new Date(Date.UTC(1899,11,30)+Math.floor(rD)*86400000).toISOString().split('T')[0];
        w = _mondayOf(sabISO);
      }
      const mat = _CN(r,CH,'Matrícula') != null ? parseInt(_CN(r,CH,'Matrícula')) : null;
      const s   = _CN(r,CH,'Compareceu') != null
        ? String(_CN(r,CH,'Compareceu')).toUpperCase().trim() === 'SIM' : false;
      const h   = _CN(r,CH,'Horas Trab') != null
        ? Math.round(_xlTimeToH(_CN(r,CH,'Horas Trab')) * 3600) : 0;
      const info = matMap[mat] || {};
      if (!heByWeek[w]) heByWeek[w] = [];
      heByWeek[w].push({ mat, n: _CN(r,CH,'Nome') ? String(_CN(r,CH,'Nome')).trim() : '',
        setor: info.setor||null, turno: info.turno||null, s, h });
    }
    const semanas_he = Object.keys(heByWeek).sort();
    if (semanas_he.length) {
      const lastW = semanas_he[semanas_he.length - 1];
      heSabado.push(...heByWeek[lastW]);
      semana = lastW;
    }
  }

  /* ── 4. Metadados ── */
  const semanas = Object.keys(weekDDMap).sort().map(w => {
    const ddm  = weekDDMap[w];
    const isos = Object.values(ddm).sort();
    return {
      w,
      datasMap: Object.fromEntries(Object.entries(ddm).map(([k, iso]) => [k, fmtDDMM(iso)])),
      periodo:  isos.length
        ? { ini: fmtBR(isos[0]), fim: fmtBR(isos[isos.length-1]), dias: 'SEGUNDA A SEXTA' }
        : null,
    };
  });

  const lastSem  = semanas.length ? semanas[semanas.length - 1] : null;
  const datasMap = lastSem?.datasMap || {};
  const periodo  = lastSem?.periodo  || null;

  /* ── 5. Diário records ── */
  const sortedDates = [...allDates].sort();
  const records     = [];
  const nowH = new Date().getHours() + new Date().getMinutes() / 60;
  for (const [mat] of Object.entries(matMap)) {
    const colab = colabs.find(x => x.mat === parseInt(mat));
    if (!colab || colab.status !== 'Ativo') continue;
    for (const d of sortedDates) {
      const p = pontoMap[mat]?.[d];
      if (!p) continue;
      const isRecordToday = d === todayISO;
      const turnoNum   = colab.turno ? parseInt(colab.turno.match(/\d+/)?.[0]) : NaN;
      const turnoStart = TURNO_START_CLI[turnoNum];
      const aguardandoTurno = isRecordToday && !p.hasPoint && !p.emAnd
                           && turnoStart !== undefined && nowH < turnoStart;
      records.push({
        mat, recurso: colab.recurso || '', nome: colab.nome, setor: colab.setor, turno: colab.turno,
        data: d, dia: p.dia,
        status: p.afastado       ? 'AFASTAMENTO'
              : p.emAnd          ? 'EM ANDAMENTO'
              : aguardandoTurno  ? 'AGUARDANDO'
              : p.hasPoint       ? 'PRESENTE'
              : /férias/i.test(p.motivo) ? 'FÉRIAS'
              :                    'AUSENTE',
        has_point: p.hasPoint, em_andamento: !!p.emAnd, aguardando: aguardandoTurno,
        horas_previstas: p.hp, horas_trabalhadas: p.ht,
        horas_perdidas: p.hperd, motivo: p.motivo,
        e1: p.e1, s1: p.s1, e2: p.e2, s2: p.s2,
        e3: p.e3, s3: p.s3, e4: p.e4, s4: p.s4,
      });
    }
  }
  const setores = [...new Set(colabs.filter(c=>c.status==='Ativo').map(c=>c.setor).filter(Boolean))].sort();
  const turnos  = [...new Set(colabs.filter(c=>c.status==='Ativo').map(c=>c.turno).filter(Boolean))].sort();

  return {
    semanal: { colabs, registros, heSabado, heByWeek, semanas, semana, periodo, datasMap },
    diario:  { records, setores, turnos, dates: sortedDates },
    info:    { colabs: colabs.length, registros: registros.length, diario: records.length, semana, periodo },
  };
}
