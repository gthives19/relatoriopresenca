'use strict';

const express = require('express');
const multer  = require('multer');
const XLSX    = require('xlsx');
const path    = require('path');
const fs      = require('fs');

const app  = express();
const PORT = process.env.PORT || 3002;

/* ── Helpers — todos os valores chegam como número serial (sem cellDates) ── */
function xlDateWD(v) {
  if (!v || typeof v !== 'number') return null;
  const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 86400000);
  return d.getUTCDay();
}

/* Serial de tempo Excel (fração do dia) → horas decimais */
function xlTimeToH(v) {
  if (v == null || typeof v !== 'number') return 0.0;
  const frac = v - Math.floor(v);          /* remove parte inteira (data) */
  return Math.round(frac * 24 * 10000) / 10000;
}

/* Hora (decimal) de término do turno a partir da escala (ex.: "07:45-12:00-13:12-17:45" → 17.75). null se não houver. */
function turnoFimH(s) {
  const m = String(s || '').match(/\d{1,2}:\d{2}/g);
  if (!m || !m.length) return null;
  const [h, mi] = m[m.length - 1].split(':');
  return parseInt(h, 10) + parseInt(mi, 10) / 60;
}

/* ──────────────────────────────────────────────────────────────
   PROCESSAMENTO DO XLSX — retorna { semanal, diario }
   Colunas Dados_Colaboradores: [0]Mat [1]Recurso [2]Nome [3]Setor [4]Turno [5]Status
   Colunas dados: [0]Data [4]Mat [14]Previstas [15]Trabalhadas [17]Falta/Atraso [20]Obs
   ────────────────────────────────────────────────────────────── */
const TURNO_START = { 3: 16.5 }; // 16:30 — expandir com outros turnos futuramente

/* Normaliza chave: remove acentos + lowercase — tolera 'MATRICULA', 'Matrícula', etc. */
function _normKey(s) {
  return String(s).trim().normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}

/* Constrói mapa nome→índice a partir da linha de cabeçalho, normalizando espaços.
   Loga aviso para colunas esperadas ausentes. Retorna o mapa e lista de erros. */
function buildColIndex(headerRow, expectedCols, sheetName) {
  const map = {};
  (headerRow || []).forEach((cell, i) => {
    if (cell != null) {
      map[String(cell).trim()] = i;
      map[_normKey(String(cell))] = i; /* alias normalizado para lookup tolerante */
    }
  });
  const missing = expectedCols.filter(name => map[name] === undefined && map[_normKey(name)] === undefined);
  if (missing.length) {
    console.warn(`[coluna] Aba "${sheetName}" — esperadas mas não encontradas: ${missing.join(', ')}`);
    console.warn(`[coluna] Colunas presentes: ${[...new Set(Object.keys(map))].join(', ')}`);
  }
  return { map, missing };
}

/* Acessa map[name] com fallback normalizado (sem throw — row[undefined] = undefined) */
const C = (row, map, name) => {
  const idx = map[name] !== undefined ? map[name] : map[_normKey(name)];
  return row[idx];
};

function processXlsx(buffer) {
  const fmtBR   = iso => { const [y,m,d] = iso.split('-'); return `${d}/${m}/${y}`; };
  const fmtDDMM = iso => { const [,m,d]  = iso.split('-'); return `${d}/${m}`; };

  const wb   = XLSX.read(buffer, { type: 'buffer' });  /* sem cellDates — usamos seriais brutos */
  const abas = wb.SheetNames.join(', ');

  /* ── 1. Colaboradores ── */
  const ws_c = wb.Sheets['Dados_Colaboradores'];
  if (!ws_c) throw new Error(`Aba "Dados_Colaboradores" não encontrada. Abas: ${abas}`);

  const rows_c = XLSX.utils.sheet_to_json(ws_c, { header: 1, defval: null });
  const { map: CC } = buildColIndex(rows_c[0],
    ['Matrícula','Recurso','Nome Completo','Setor','Turno','Status','Jornada Padrão'],
    'Dados_Colaboradores');

  const colabs = [];
  const matMap = {};

  for (let i = 1; i < rows_c.length; i++) {
    const r = rows_c[i];
    if (!C(r,CC,'Nome Completo') && !C(r,CC,'Matrícula')) continue;
    if (!C(r,CC,'Setor')) continue;
    const mat     = C(r,CC,'Matrícula') != null ? parseInt(C(r,CC,'Matrícula')) : null;
    const recurso = C(r,CC,'Recurso')   ? String(C(r,CC,'Recurso')).trim()   : null;
    const nomeR   = C(r,CC,'Nome Completo') ? String(C(r,CC,'Nome Completo')).trim() : null;
    const nome    = nomeR ? (nomeR.includes(' - ') ? nomeR.split(' - ')[0].trim() : nomeR) : null;
    const setor   = C(r,CC,'Setor')   ? String(C(r,CC,'Setor')).trim()   : null;
    const turno   = C(r,CC,'Turno')   ? String(C(r,CC,'Turno')).trim()   : null;
    const status  = C(r,CC,'Status')  ? String(C(r,CC,'Status')).trim()  : null;
    const jornada = C(r,CC,'Jornada Padrão') != null ? parseFloat(C(r,CC,'Jornada Padrão')) : null;
    colabs.push({ mat, recurso, nome, setor, turno, status, jornada });
    if (mat) matMap[mat] = { setor, turno, recurso, jornada };
  }

  /* ── 2. Registros diários ── */
  const DAY_JS = { 1:'Segunda', 2:'Terca', 3:'Quarta', 4:'Quinta', 5:'Sexta' };
  const ws_d   = wb.Sheets['dados'];
  if (!ws_d) throw new Error(`Aba "dados" não encontrada. Abas: ${abas}`);

  const rows_d = XLSX.utils.sheet_to_json(ws_d, { header: 1, defval: null });
  const { map: CD } = buildColIndex(rows_d[0], [
    'Data','Turno','Matrícula','Nome Completo',
    '1º Entrada','1º Saída','2º Entrada','2º Saída',
    '3º Entrada','3º Saída','4º Entrada','4º Saída',
    'Previstas','Trabalhadas','Falta/Atraso','Observações','Analise',
  ], 'dados');
  /* compat: a aba 'dados' renomeou 'Mat.' → 'Matrícula' — alias p/ a leitura por 'Mat.' continuar valendo */
  if (CD[_normKey('Mat.')] == null && CD[_normKey('Matrícula')] != null) CD[_normKey('Mat.')] = CD[_normKey('Matrícula')];

  const registros  = [];
  const weekDDMap  = {};
  const pontoMap   = {};
  const ponto4t    = [];
  const allDates   = new Set();
  const todayISO   = new Date().toISOString().split('T')[0];

  const mondayOf = iso => {
    const dt  = new Date(iso + 'T12:00:00');
    const dow = dt.getDay();
    const diff = dow === 0 ? 6 : dow - 1;
    const mon  = new Date(dt);
    mon.setDate(dt.getDate() - diff);
    return mon.toISOString().split('T')[0];
  };

  const { calcularHorasTurno } = require('./utils_ponto');

  /* Mapa para lookahead de batidas noturnas */
  const rawPunches = {};
  for (let i = 1; i < rows_d.length; i++) {
    const r = rows_d[i];
    const rData = C(r,CD,'Data');
    const rMat  = C(r,CD,'Mat.');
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
    const rData = C(r,CD,'Data');
    const rMat  = C(r,CD,'Mat.');
    if (!rData || !rMat) continue;
    const wd = xlDateWD(rData);
    if (wd === null) continue;

    let isoDate = null;
    if (rData instanceof Date) isoDate = rData.toISOString().split('T')[0];
    else if (typeof rData === 'number') {
      isoDate = new Date(Date.UTC(1899,11,30)+Math.floor(rData)*86400000).toISOString().split('T')[0];
    }

    if (isoDate && wd >= 1 && wd <= 5) allDates.add(isoDate);
    else if (isoDate && wd === 6 && /madrugada|00:00/i.test(C(r,CD,'Turno') || '')) allDates.add(isoDate);

    // --- CÁLCULO DE HORAS CORRIGIDO PARA TURNOS NOTURNOS ---
    let tVal = xlTimeToH(C(r,CD,'Trabalhadas'));
    let xVal = C(r,CD,'Falta/Atraso') != null ? xlTimeToH(C(r,CD,'Falta/Atraso')) : 0.0;
    
    const getSeg = name => {
      const v = C(r,CD,name);
      return (v != null && typeof v === 'number') ? Math.round((v - Math.floor(v)) * 86400) : null;
    };

    const linhaDoExcel = [];
    linhaDoExcel[3]  = C(r,CD,'Turno');
    linhaDoExcel[6]  = getSeg('1º Entrada');
    linhaDoExcel[7]  = getSeg('1º Saída');
    linhaDoExcel[8]  = getSeg('2º Entrada');
    linhaDoExcel[9]  = getSeg('2º Saída');
    linhaDoExcel[14] = getSeg('Previstas');
    linhaDoExcel[20] = C(r,CD,'Observações');

    // Se houver deslocamento do 3º turno no Excel, corrige os inputs para a função
    const _e1Raw = xlTimeToH(C(r,CD,'1º Entrada'));
    const _s1Raw = xlTimeToH(C(r,CD,'1º Saída'));
    if (/16:30|16:25|noturno/i.test(linhaDoExcel[3] || '') && _e1Raw > 0 && _e1Raw <= 6 && _s1Raw >= 16) {
      linhaDoExcel[6] = getSeg('1º Saída');
      linhaDoExcel[7] = getSeg('2º Entrada');
      linhaDoExcel[8] = getSeg('2º Saída');
      linhaDoExcel[9] = null;
    }

    const is4T_corr = /madrugada|00:00/i.test(C(r,CD,'Turno') || '');
    if (is4T_corr) {
      /* Pareamento completo de batidas para o 4º turno (00:00/06:00 MADRUGADA).
         A entrada (~23:xx ou ~00:xx) e a saída (~06:xx) podem estar em linhas de
         dias calendário diferentes. Considera todos os dias da semana (Dom-Sáb).
         Caso A : E1 e S1 no mesmo dia, ambos < 8h e E1 < S1   → pós-meia-noite completo
         Caso A': E1 ≥ 22h + S1 < 8h no mesmo dia             → entrada noturna + saída manhã
         Caso B : entrada noturna (≥22h) em D-1                → busca saída em D ou D+1
         Caso C : apenas S1 < 8h (E1 ausente)                  → usa HT do XLSX como fallback
         Caso D : entrada noturna no dia atual sem S1           → busca saída em D+1
         Caso E : (E1 < 8h ou ausente) + S1 ≥ 22h   → S1 é entrada do turno atual, saída em D+1  */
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

      // Entrada noturna de D-1: pode estar em E1 ou S1 do dia anterior
      const prevNight = (e1Prev !== null && e1Prev >= NOITE_MIN) ? e1Prev
                      : (s1Prev !== null && s1Prev >= NOITE_MIN) ? s1Prev
                      : null;

      let entradaCorr = null;
      let saidaCorr   = null;
      let casoLabel   = '—';
      let isFill      = false;

      if (e1Curr !== null && e1Curr >= NOITE_MIN          // CASO A'
       && s1Curr !== null && s1Curr < MANHA_MAX) {
        entradaCorr = e1Curr; saidaCorr = s1Curr;
        casoLabel = "A'";

      } else if (s1Curr !== null && s1Curr >= NOITE_MIN    // CASO E
              && (e1Curr === null || e1Curr < MANHA_MAX)) {
        // S1 = entrada do turno atual; E1 = saída do turno anterior ou ausente
        entradaCorr = s1Curr;
        if      (e1Next !== null && e1Next < MANHA_MAX) saidaCorr = e1Next;
        else if (s1Next !== null && s1Next < MANHA_MAX) saidaCorr = s1Next;
        else { saidaCorr = (entradaCorr + JORNADA_SEG) % 86400; isFill = true; }
        casoLabel = 'E';

      } else if (e1Curr !== null && e1Curr < MANHA_MAX    // CASO A
              && s1Curr !== null && s1Curr < MANHA_MAX
              && e1Curr < s1Curr) {
        entradaCorr = e1Curr; saidaCorr = s1Curr;
        casoLabel = 'A';

      } else if (prevNight !== null) {                     // CASO B
        entradaCorr = prevNight;
        if      (s1Curr !== null && s1Curr < MANHA_MAX) saidaCorr = s1Curr;
        else if (e1Curr !== null && e1Curr < MANHA_MAX) saidaCorr = e1Curr;
        else if (e1Next !== null && e1Next < MANHA_MAX) saidaCorr = e1Next;
        else if (s1Next !== null && s1Next < MANHA_MAX) saidaCorr = s1Next;
        else { saidaCorr = (entradaCorr + JORNADA_SEG) % 86400; isFill = true; }
        casoLabel = 'B';

      } else if (e1Curr === null                           // CASO C
              && s1Curr !== null && s1Curr < MANHA_MAX) {
        saidaCorr = s1Curr;
        casoLabel = 'C';

      } else if (e1Curr !== null                           // CASO D
              && e1Curr >= NOITE_MIN && s1Curr === null) {
        entradaCorr = e1Curr;
        if      (e1Next !== null && e1Next < MANHA_MAX) saidaCorr = e1Next;
        else if (s1Next !== null && s1Next < MANHA_MAX) saidaCorr = s1Next;
        else { saidaCorr = (entradaCorr + JORNADA_SEG) % 86400; isFill = true; }
        casoLabel = 'D';
      }

      // Invalida se HT calculado > 10h (anomalia para turno de 6h)
      if (entradaCorr !== null && saidaCorr !== null) {
        const eM = entradaCorr / 60, sM = saidaCorr / 60;
        if ((eM > sM ? (1440 - eM) + sM : sM - eM) > 600) {
          entradaCorr = null; saidaCorr = null; casoLabel = '⚠';
        }
      }

      // Registra comparativo bruto × corrigido
      if (isoDate && matMap[parseInt(rMat)]) {
        const _hm = s => s !== null
          ? String(Math.floor(s / 3600)).padStart(2,'0') + ':' + String(Math.round((s % 3600) / 60)).padStart(2,'0')
          : '';
        const htXlsSeg  = Math.round(xlTimeToH(C(r,CD,'Trabalhadas')) * 3600);
        const htCorrSeg = (entradaCorr !== null && saidaCorr !== null)
          ? (saidaCorr < entradaCorr ? saidaCorr + 86400 : saidaCorr) - entradaCorr : null;
        const htPrevSeg = Math.round(xlTimeToH(C(r,CD,'Previstas')) * 3600);
        const e2Curr = getSeg('2º Entrada');
        const s2Curr = getSeg('2º Saída');
        ponto4t.push({
          data:    isoDate,
          mat:     parseInt(rMat),
          nome:    C(r,CD,'Nome Completo') ? String(C(r,CD,'Nome Completo')).trim() : '',
          e1Raw:   _hm(e1Curr),
          s1Raw:   _hm(s1Curr),
          e2Raw:   _hm(e2Curr),
          s2Raw:   _hm(s2Curr),
          htRaw:   htXlsSeg > 0 ? _hm(htXlsSeg) : '',
          e1Corr:  _hm(entradaCorr),
          s1Corr:  _hm(saidaCorr),
          htCorr:  htCorrSeg !== null ? _hm(htCorrSeg) : (htXlsSeg > 0 && htXlsSeg <= 36000 ? _hm(htXlsSeg) : ''),
          caso:    casoLabel,
          isFill:  isFill,
          htPrev:  htPrevSeg > 0 ? _hm(htPrevSeg) : '',
          obsXlsx: C(r,CD,'Observações') ? String(C(r,CD,'Observações')).trim() : '',
        });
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
        xVal = calcTurno.faltaMin       / 60;
      } else if (is4T_corr && tVal > 10) {
        // HT do XLSX anômalo (> 10h) para turno de 6h — força ausente
        tVal = 0;
        xVal = (linhaDoExcel[14] || 0) / 3600;
      }
      // calcTurno=0 mas tVal(XLSX) em range normal → mantém tVal como fallback
    }
    // --------------------------------------------------------

    if (DAY_JS[wd] && isoDate) {
      const w = mondayOf(isoDate);
      if (!weekDDMap[w]) weekDDMap[w] = {};
      if (!weekDDMap[w][DAY_JS[wd]]) weekDDMap[w][DAY_JS[wd]] = isoDate;
      let o = C(r,CD,'Observações') != null ? String(C(r,CD,'Observações')).trim() : '';
      if (o === '-' || o === 'None') o = '';
      const analise  = C(r,CD,'Analise') != null ? String(C(r,CD,'Analise')).trim() : 'Ativo';
      const afastado = analise === 'Afastado';
      const matKey   = parseInt(rMat);
      if (!matMap[matKey]) continue;
      const jornada      = matMap[matKey]?.jornada || 0;
      const pFromXls     = xlTimeToH(C(r,CD,'Previstas'));
      const ent1Semanal  = xlTimeToH(C(r,CD,'1º Entrada'));
      const pSemanal      = afastado ? 0 : (pFromXls > 0 ? pFromXls : jornada);
      const is4TSem       = /madrugada|00:00/i.test(C(r,CD,'Turno') || '');
      const e1hSem        = is4TSem ? (linhaDoExcel[6] !== null ? linhaDoExcel[6]/86400 * 24 : 0) : ent1Semanal;
      const hasRealPunchSem = is4TSem ? (e1hSem >= 22 || tVal > 0) : ent1Semanal > 0;
      const emAndamento  = isoDate === todayISO && hasRealPunchSem && (tVal === 0 || pSemanal > tVal);
      const turnoNumS    = parseInt((matMap[matKey]?.turno || '').match(/\d+/)?.[0]);
      const turnoStartS  = TURNO_START[turnoNumS];
      const nowHS        = new Date().getHours() + new Date().getMinutes() / 60;
      const aguardSemanal = isoDate === todayISO && tVal === 0 && e1hSem === 0
                          && turnoStartS !== undefined && nowHS < turnoStartS;
      registros.push({
        m: matKey, d: DAY_JS[wd], w,
        p: pSemanal, t: tVal,
        x: (emAndamento || aguardSemanal) ? 0.0 : xVal,
        o, ea: emAndamento || aguardSemanal, af: afastado,
      });
    }

    if (isoDate && (wd >= 1 && wd <= 5 || wd === 6 && is4T_corr)) {
      const matInt   = parseInt(rMat);
      if (!matMap[matInt]) continue;
      const mat      = String(matInt);
      const jornada  = matMap[matInt]?.jornada || 0;
      const analiseD = C(r,CD,'Analise') != null ? String(C(r,CD,'Analise')).trim() : 'Ativo';
      const afastadoD = analiseD === 'Afastado';

      /* ── Valores brutos (horas decimais) para todas as batidas ── */
      const htXls = tVal; // Usa o valor já corrigido no início do loop
      const _e1   = xlTimeToH(C(r,CD,'1º Entrada')); const _s1 = xlTimeToH(C(r,CD,'1º Saída'));
      const _e2   = xlTimeToH(C(r,CD,'2º Entrada')); const _s2 = xlTimeToH(C(r,CD,'2º Saída'));
      const _e3   = xlTimeToH(C(r,CD,'3º Entrada')); const _s3 = xlTimeToH(C(r,CD,'3º Saída'));
      const _e4   = xlTimeToH(C(r,CD,'4º Entrada')); const _s4 = xlTimeToH(C(r,CD,'4º Saída'));

      const is4T  = /madrugada|00:00/i.test(C(r,CD,'Turno') || '');
      const is3T  = /16:30|16:25|noturno/i.test(C(r,CD,'Turno') || '');

      /*
       * Deslocamento 3º turno: quando o turno cruza a meia-noite, o Excel registra
       * a saída da noite anterior (01:xx) como E1 e a entrada real (16:xx) como S1.
       * Condição: e1 <= 6h  E  s1 >= 16h
       * Remapeamento: e1_real=S1, s1_real=E2, e2_real=S2, s2_real=-- (saída = amanhã)
       */
      const deslocado3T = is3T && _e1 > 0 && _e1 <= 6 && _s1 >= 16;

      const e1h = deslocado3T ? _s1 : (is4T_corr && linhaDoExcel[6] !== null ? linhaDoExcel[6] / 3600 : _e1);
      const s1r = deslocado3T ? _e2 : (is4T_corr && linhaDoExcel[7] !== null ? linhaDoExcel[7] / 3600 : _s1);
      const e2r = deslocado3T ? _s2 : _e2;   /* 2ª entrada real */
      const s2r = deslocado3T ? 0   : _s2;   /* 2ª saída real (cross-midnight = amanhã) */

      /* Formata decimal hours → "HH:MM" */
      const toHHMM = h => h > 0
        ? `${String(Math.floor(h)).padStart(2,'0')}:${String(Math.round((h%1)*60)).padStart(2,'0')}`
        : '';

      /* Batidas para exibição — usam valores remapeados */
      const e1 = toHHMM(e1h); const s1 = toHHMM(s1r);
      const e2 = toHHMM(e2r); const s2 = toHHMM(s2r);
      const e3 = deslocado3T ? '' : toHHMM(_e3); const s3 = deslocado3T ? '' : toHHMM(_s3);
      const e4 = deslocado3T ? '' : toHHMM(_e4); const s4 = deslocado3T ? '' : toHHMM(_s4);

      /* 4º turno: e1 < 8h é saída do dia anterior misalocada */
      const hasAnyPunch = is4T
        ? (_e1 >= 22 || htXls > 0)
        : (e1h > 0 || e2r > 0
                   || (!deslocado3T && (_e3 > 0 || _e4 > 0)));

      const hasPoint = isoDate < todayISO ? htXls > 0 : hasAnyPunch;
      const hpH = afastadoD ? 0 : (xlTimeToH(C(r,CD,'Previstas')) > 0 ? xlTimeToH(C(r,CD,'Previstas')) : jornada);
      const hp  = toHHMM(hpH);
      /* Deslocamento 3T: htXls calculado com e1 errado → descarta */
      const htH = (deslocado3T || !hasPoint) ? 0 : htXls;
      const ht  = toHHMM(htH);
      const isToday = isoDate === todayISO;

      /*
       * turnoCompleto (para hoje): determina PRESENTE vs EM ANDAMENTO.
       * Turno dia (1º/2º): fica EM ANDAMENTO até o horário de término do turno
       *   (último horário da escala em 'Turno', ex.: …-17:45); ao encerrar conclui
       *   mostrando as horas trabalhadas. Saída final (s2) também conclui.
       * 4º turno (cross-midnight): Excel só computa htXls após saída → htXls > 0.
       * 3º turno / dias passados: fallback pela heurística antiga (s2 / e2 / ≥60%).
       */
      const tFimH   = turnoFimH(C(r,CD,'Turno'));
      const nowHcur = new Date().getHours() + new Date().getMinutes() / 60;
      const turnoCompleto =
          is4T                          ? htXls > 0
        : (isToday && !is3T && tFimH)   ? nowHcur >= tFimH   // hoje, turno dia: SÓ o horário decide (ignora 2ª saída pré-preenchida)
        : s2r > 0                       ? true
        : e2r > 0                       ? false
        : s1r > 0 && htXls > 0 && hpH > 0 && htXls >= hpH * 0.6;

      const emAnd    = isToday && hasAnyPunch && !turnoCompleto;
      const aguardando    = isToday && !hasAnyPunch;
      const hperd  = (emAnd || aguardando) ? 0 : xVal; // Usa a falta já corrigida
      const motivo = C(r,CD,'Observações') != null ? String(C(r,CD,'Observações')).trim() : '';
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
  const heSabado = [];
  const heByWeek = {};
  let semana = null;

  if (ws_he) {
    const rows_he = XLSX.utils.sheet_to_json(ws_he, { header: 1, defval: null });
    const { map: CH } = buildColIndex(rows_he[0],
      ['Matrícula','Nome','Compareceu','Horas Trab'], 'HE_SABADO');

    /* Coluna de data pode se chamar 'Data' ou 'Semana' dependendo do Excel */
    const _heDate = r => C(r,CH,'Data') ?? C(r,CH,'Semana');
    for (const r of rows_he.slice(1).filter(r => _heDate(r) != null)) {
      const rD = _heDate(r);
      if (typeof rD !== 'number') continue;
      const sabISO = new Date(Date.UTC(1899,11,30)+Math.floor(rD)*86400000).toISOString().split('T')[0];
      const w   = mondayOf(sabISO);
      const mat = C(r,CH,'Matrícula') != null ? parseInt(C(r,CH,'Matrícula')) : null;
      const s   = C(r,CH,'Compareceu') != null ? String(C(r,CH,'Compareceu')).toUpperCase().trim()==='SIM' : false;
      const h   = C(r,CH,'Horas Trab') != null ? Math.round(xlTimeToH(C(r,CH,'Horas Trab'))*3600) : 0;
      const info = matMap[mat] || {};
      const entry = { mat, n: C(r,CH,'Nome') ? String(C(r,CH,'Nome')).trim() : '',
        setor: info.setor||null, turno: info.turno||null, s, h };
      if (!heByWeek[w]) heByWeek[w] = [];
      heByWeek[w].push(entry);
    }

    const semanas_he = Object.keys(heByWeek).sort();
    if (semanas_he.length) {
      const lastW = semanas_he[semanas_he.length - 1];
      heSabado.push(...heByWeek[lastW]);
      semana = lastW;
    }
  }

  /* ── 4. Metadados ── lista de semanas disponíveis ── */
  const semanas = Object.keys(weekDDMap).sort().map(w => {
    const ddm  = weekDDMap[w];
    const isos = Object.values(ddm).sort();
    return {
      w,
      datasMap: Object.fromEntries(Object.entries(ddm).map(([k, iso]) => [k, fmtDDMM(iso)])),
      periodo:  isos.length
        ? { ini: fmtBR(isos[0]), fim: fmtBR(isos[isos.length - 1]), dias: 'SEGUNDA A SEXTA' }
        : null,
    };
  });

  /* Semana mais recente como padrão */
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
      if (p) {
        const isRecordToday = d === todayISO;
        const turnoNum = colab.turno ? parseInt(colab.turno.match(/\d+/)?.[0]) : NaN;
        const turnoStart = TURNO_START[turnoNum];
        const aguardandoTurno = isRecordToday && !p.hasPoint && !p.emAnd
                             && turnoStart !== undefined && nowH < turnoStart;
        records.push({
          mat, recurso: colab.recurso || '', nome: colab.nome, setor: colab.setor, turno: colab.turno,
          data: d, dia: p.dia,
          status: p.afastado                                     ? 'AFASTAMENTO'
               : p.emAnd                                       ? 'EM ANDAMENTO'
               : aguardandoTurno                               ? 'AGUARDANDO'
               : p.hasPoint                                    ? 'PRESENTE'
               : /férias/i.test(p.motivo)                     ? 'FÉRIAS'
               :                                                'AUSENTE',
          has_point: p.hasPoint,
          em_andamento: !!p.emAnd,
          aguardando:   aguardandoTurno,
          horas_previstas: p.hp, horas_trabalhadas: p.ht,
          horas_perdidas: p.hperd, motivo: p.motivo,
          e1: p.e1, s1: p.s1, e2: p.e2, s2: p.s2,
          e3: p.e3, s3: p.s3, e4: p.e4, s4: p.s4,
        });
      }
    }
  }
  const setores = [...new Set(colabs.filter(c=>c.status==='Ativo').map(c=>c.setor).filter(Boolean))].sort();
  const turnos  = [...new Set(colabs.filter(c=>c.status==='Ativo').map(c=>c.turno).filter(Boolean))].sort();

  /* ── Meta Semanal ── */
  const metaSemanalData = {};
  const ws_meta = wb.Sheets['Meta_Semanal'];
  if (ws_meta) {
    const rows_meta = XLSX.utils.sheet_to_json(ws_meta, { header: 1, defval: null });
    for (let i = 1; i < rows_meta.length; i++) {
      const row = rows_meta[i];
      if (!row) continue;
      const setor = String(row[0] || '').trim();
      const meta = parseFloat(row[1]);
      if (setor && !isNaN(meta)) {
        metaSemanalData[setor] = meta;
      }
    }
  }

  return {
    semanal: { colabs, registros, heSabado, heByWeek, semanas, semana, periodo, datasMap, metaSemanalData },
    diario:  { records, setores, turnos, dates: sortedDates },
    ponto4t,
    info: { colabs: colabs.length, registros: registros.length, heSabado: heSabado.length, diario: records.length, semana, periodo, datasMap },
  };
}

/* ──────────────────────────────────────────────────────────────
   ESTADO DO SERVIDOR
   ────────────────────────────────────────────────────────────── */
let STORE = { semanal: null, diario: null, ponto4t: null, updatedAt: null, version: 0 };

/* Grava os arquivos JS estáticos de fallback de forma assíncrona (não bloqueia o event loop) */
function writeStaticFallbacks() {
  const semJson = 'const DADOS_SEMANAL = ' + JSON.stringify(STORE.semanal) + ';';
  const dirJson = 'const DADOS_DIARIO = '  + JSON.stringify(STORE.diario)  + ';';
  fs.writeFile(path.join(__dirname, 'public', 'js', 'dados_semanal.js'), semJson, 'utf8', err => {
    if (err) console.error('[static] erro ao gravar dados_semanal.js:', err.message);
  });
  fs.writeFile(path.join(__dirname, 'public', 'js', 'dados_diario.js'),  dirJson, 'utf8', err => {
    if (err) console.error('[static] erro ao gravar dados_diario.js:', err.message);
    else     console.log('[static] fallbacks atualizados');
  });
}

/* Boot — tenta processar o xlsx automaticamente */
(function bootLoad() {
  const xlsxPath = path.join(__dirname, 'data', 'Banco_De_Dados_Dash.xlsx');
  if (!fs.existsSync(xlsxPath)) {
    console.log('[boot] xlsx não encontrado — aguardando upload');
    return;
  }
  try {
    const buffer = fs.readFileSync(xlsxPath);
    const result = processXlsx(buffer);
    STORE.semanal   = result.semanal;
    STORE.diario    = result.diario;
    STORE.ponto4t   = result.ponto4t;
    STORE.updatedAt = new Date().toISOString();
    STORE.version   = 1;
    const i = result.info;
    console.log(`[boot] colabs=${i.colabs} | registros=${i.registros} | diario=${i.diario} | periodo=${i.periodo?.ini}–${i.periodo?.fim}`);
    writeStaticFallbacks();
  } catch (e) {
    console.error('[boot] erro ao carregar xlsx:', e.message);
    console.error('[boot] ATENÇÃO: arquivos estáticos podem estar desatualizados');
  }
})();

/* ── Static files ── */
app.use(express.static(path.join(__dirname, 'public')));
app.use(express.json());

/* ── Upload middleware ── */
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 50 * 1024 * 1024 } });

/* ── Rota principal ── */
app.get('/', (_req, res) => res.redirect('/semanal.html'));

/* ──────────────────────────────────────────────────────────────
   GET /api/analise/correcao-3turno — simula remapeamento de batidas
   deslocadas pelo cruzamento de meia-noite no 3º turno
   ────────────────────────────────────────────────────────────── */
app.get('/api/analise/correcao-3turno', (_req, res) => {
  const xlsxPath = require('path').join(__dirname, 'data', 'Banco_De_Dados_Dash.xlsx');
  if (!require('fs').existsSync(xlsxPath)) return res.json({ error: 'Planilha não encontrada.' });

  const XLSX = require('xlsx');
  const buf  = require('fs').readFileSync(xlsxPath);
  const wb   = XLSX.read(buf, { type: 'buffer' });
  const ws   = wb.Sheets['dados'];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  const toMin = v => { if (!v || typeof v !== 'number') return null; return Math.round((v - Math.floor(v)) * 24 * 60); };
  const fmt   = m => m === null ? null : String(Math.floor(m/60)).padStart(2,'0') + ':' + String(m%60).padStart(2,'0');
  const isoOf = v => new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().split('T')[0];
  const nextISO = iso => { const d = new Date(iso+'T12:00:00'); d.setDate(d.getDate()+1); return d.toISOString().split('T')[0]; };
  const prevISO = iso => { const d = new Date(iso+'T12:00:00'); d.setDate(d.getDate()-1); return d.toISOString().split('T')[0]; };

  const is3Turno = t => /16:30|16:25|noturno/i.test(t||'');

  /* Mapa mat+iso → linha */
  const mapa = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    if (!is3Turno(r[3])) continue;
    const iso = isoOf(r[0]);
    const mat = String(parseInt(r[4]));
    mapa[mat+'_'+iso] = {
      iso, mat, nome: (r[5]||'').trim(), turno: (r[3]||'').trim(),
      e1: toMin(r[6]), s1: toMin(r[7]), e2: toMin(r[8]), s2: toMin(r[9]),
      htXls: Math.round((r[15]||0)*24*60),
      hpXls: Math.round((r[14]||0)*24*60),
      obs:   (r[20]||'').trim(),
    };
  }

  const casos = [];

  Object.values(mapa).forEach(dia => {
    /* CONDIÇÃO: E1<=06h e S1>=16h e E2>=20h → batidas deslocadas 1 posição */
    if (dia.e1 === null || dia.e1 > 360) return;
    if (dia.s1 === null || dia.s1 < 960) return;
    if (dia.e2 === null || dia.e2 < 1200) return;

    /* Busca dia seguinte para obter S2 real */
    const prox = mapa[dia.mat + '_' + nextISO(dia.iso)];
    const s2Real = (prox && prox.e1 !== null && prox.e1 <= 360) ? prox.e1 : null;

    /* Remapeamento */
    const e1Real = dia.s1;           /* S1 Excel → E1 real */
    const s1Real = dia.e2;           /* E2 Excel → S1 real (saída intervalo) */
    const e2Real = dia.s2;           /* S2 Excel → E2 real (retorno intervalo) */
    /* S2 real = E1 do dia seguinte (cruza meia-noite) */

    /* Calcula HT correto */
    let htReal = null;
    if (e1Real !== null && s1Real !== null) {
      const per1 = s1Real - e1Real; /* mesmo dia */
      if (e2Real !== null && s2Real !== null) {
        const per2 = e2Real > s2Real
          ? (1440 - e2Real) + s2Real   /* cruza meia-noite */
          : s2Real - e2Real;
        htReal = per1 + per2;
      } else {
        htReal = per1; /* só primeiro período */
      }
    }

    /* S2 do dia ANTERIOR: E1 desta linha corrige o dia anterior */
    const ant = mapa[dia.mat + '_' + prevISO(dia.iso)];
    const corrigeAnterior = ant !== null && ant !== undefined;

    casos.push({
      mat: dia.mat, nome: dia.nome, turno: dia.turno,
      iso: dia.iso,
      /* Como Excel mostra */
      excel_e1: fmt(dia.e1), excel_s1: fmt(dia.s1),
      excel_e2: fmt(dia.e2), excel_s2: fmt(dia.s2),
      ht_excel: fmt(dia.htXls), ht_excel_min: dia.htXls,
      /* Após remapeamento */
      e1_real: fmt(e1Real), s1_real: fmt(s1Real),
      e2_real: fmt(e2Real), s2_real: fmt(s2Real),
      ht_real: fmt(htReal), ht_real_min: htReal,
      hp: fmt(dia.hpXls),
      /* Contexto */
      s2_de_anterior: fmt(dia.e1),   /* E1 desta linha = S2 do dia anterior */
      corrige_anterior: corrigeAnterior,
      obs: dia.obs,
      /* Resultado */
      delta_min: htReal !== null ? htReal - dia.htXls : null,
    });
  });

  casos.sort((a,b) => a.nome.localeCompare(b.nome,'pt-BR') || a.iso.localeCompare(b.iso));

  const resumo = {
    total:          casos.length,
    com_s2_real:    casos.filter(c => c.s2_real !== null).length,
    sem_s2_real:    casos.filter(c => c.s2_real === null).length,
    ht_aumenta:     casos.filter(c => c.delta_min !== null && c.delta_min > 0).length,
    ht_diminui:     casos.filter(c => c.delta_min !== null && c.delta_min < 0).length,
    ht_igual:       casos.filter(c => c.delta_min === 0).length,
  };

  res.json({ resumo, casos });
});

/* ──────────────────────────────────────────────────────────────
   GET /api/analise/turnos-noturnos — todos do 3º e 4º turno com batidas
   ────────────────────────────────────────────────────────────── */
app.get('/api/analise/turnos-noturnos', (_req, res) => {
  const xlsxPath = require('path').join(__dirname, 'data', 'Banco_De_Dados_Dash.xlsx');
  if (!require('fs').existsSync(xlsxPath)) return res.json({ error: 'Planilha não encontrada.' });

  const XLSX = require('xlsx');
  const buf  = require('fs').readFileSync(xlsxPath);
  const wb   = XLSX.read(buf, { type: 'buffer' });
  const ws   = wb.Sheets['dados'];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  const toMin = v => { if (!v || typeof v !== 'number') return null; return Math.round((v - Math.floor(v)) * 24 * 60); };
  const fmt   = m => m === null ? null : String(Math.floor(m/60)).padStart(2,'0') + ':' + String(m%60).padStart(2,'0');
  const isoOf = v => new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().split('T')[0];

  /* Identifica 3º e 4º turno pela string do turno */
  const isNoturno = t => /16:30|16:25|noturno|madrugada|00:00/i.test(t||'');
  const turnoNum  = t => /madrugada|00:00/i.test(t||'') ? '4º' : /16:/i.test(t||'') ? '3º' : null;

  const nextISO = iso => { const d = new Date(iso+'T12:00:00'); d.setDate(d.getDate()+1); return d.toISOString().split('T')[0]; };

  /* Primeiro passo: mapa completo mat+iso → batidas brutas (sem filtro de dia) */
  const mapaRaw = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    if (!isNoturno((r[3]||'').trim())) continue;
    const iso = isoOf(r[0]);
    const mat = String(parseInt(r[4]));
    mapaRaw[mat+'_'+iso] = {
      e1: toMin(r[6]), s1: toMin(r[7]),
    };
  }

  const registros = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    const turno = (r[3]||'').trim();
    if (!isNoturno(turno)) continue;
    const iso = isoOf(r[0]);
    const dow = new Date(iso+'T12:00:00').getDay();
    if (dow === 6) continue; /* sábado sempre ignorado */
    if (dow === 0 && turnoNum(turno) !== '4º') continue; /* domingo só para 4º turno */

    const mat = String(parseInt(r[4]));
    const e1=toMin(r[6]), s1=toMin(r[7]), e2=toMin(r[8]), s2=toMin(r[9]);
    const htXls = r[15] ? Math.round((r[15]-Math.floor(r[15]))*24*60) : 0;
    const hpXls = r[14] ? Math.round((r[14]-Math.floor(r[14]))*24*60) : 0;
    const obs   = (r[20]||'').trim();
    const impar = obs.toLowerCase().includes('mpar');

    /* Para domingo dom_entrada_ok: busca saída na segunda */
    let saidaDom = null;
    if (dow === 0 && e1 !== null && e1 >= 1380 && s1 === null) {
      const seg = mapaRaw[mat+'_'+nextISO(iso)];
      if (seg) {
        /* Saída pode estar em s1 (caso normal) ou em e1 (caso deslocado) */
        if (seg.s1 !== null && seg.s1 <= 420)       saidaDom = seg.s1;
        else if (seg.e1 !== null && seg.e1 <= 420)   saidaDom = seg.e1;
      }
    }

    /* Status da batida */
    let statusBatida = 'regular';
    if (dow === 0 && e1 !== null && e1 >= 1380 && s1 === null)
      statusBatida = 'dom_entrada_ok';
    else if (dow === 0 && e1 !== null && e1 >= 1380 && s1 !== null && s1 <= 420)
      statusBatida = 'dom_saida_errada';
    else if (turnoNum(turno) === '4º' && e1 !== null && e1 >= 1320 && s1 === null && e2 === null && s2 === null && htXls === 0)
      statusBatida = 'sem_saida_4t';
    else if (impar && e1!==null && e1>=960 && s1===null) statusBatida = 'impar_sem_saida';
    else if (impar && e1!==null && e1<=390 && s1===null) statusBatida = 'impar_saida_como_entrada';
    else if (impar) statusBatida = 'impar_outro';
    else if (e1===null && s1===null && e2===null && s2===null) statusBatida = 'sem_batida';

    /* HT real para domingo (cruza meia-noite): (1440 - e1) + saidaDom */
    const htDom = (statusBatida === 'dom_entrada_ok' && saidaDom !== null)
      ? (1440 - e1) + saidaDom : null;

    registros.push({
      iso, mat, nome: (r[5]||'').trim(),
      turno, turno_num: turnoNum(turno),
      e1: fmt(e1), s1: fmt(s1), e2: fmt(e2), s2: fmt(s2),
      e1_min: e1, s1_min: s1,
      saida_dom: fmt(saidaDom),   /* saída real (segunda) para dom_entrada_ok */
      ht_dom: fmt(htDom),         /* HT calculado cruzando meia-noite */
      ht_xls: fmt(htXls) || '00:00', ht_xls_min: htXls,
      hp_xls: fmt(hpXls) || '00:00',
      obs, status_batida: statusBatida,
    });
  }

  registros.sort((a,b) => a.nome.localeCompare(b.nome,'pt-BR') || a.iso.localeCompare(b.iso));

  const resumo = {
    total: registros.length,
    terceiro_turno: registros.filter(r=>r.turno_num==='3º').length,
    quarto_turno:   registros.filter(r=>r.turno_num==='4º').length,
    regular:        registros.filter(r=>r.status_batida==='regular').length,
    sem_batida:     registros.filter(r=>r.status_batida==='sem_batida').length,
    impar_sem_saida:         registros.filter(r=>r.status_batida==='impar_sem_saida').length,
    impar_saida_como_entrada:registros.filter(r=>r.status_batida==='impar_saida_como_entrada').length,
    impar_outro:    registros.filter(r=>r.status_batida==='impar_outro').length,
    dom_entrada_ok:   registros.filter(r=>r.status_batida==='dom_entrada_ok').length,
    dom_saida_errada: registros.filter(r=>r.status_batida==='dom_saida_errada').length,
    sem_saida_4t:     registros.filter(r=>r.status_batida==='sem_saida_4t').length,
  };

  res.json({ resumo, registros });
});

/* ──────────────────────────────────────────────────────────────
   GET /api/analise/alertas-sem-saida
   4º turno: entrada noturna (≥22h) sem saída registrada (HT=00:00)
   O colaborador esqueceu de bater a saída — só bateu na entrada do dia seguinte.
   ────────────────────────────────────────────────────────────── */
app.get('/api/analise/alertas-sem-saida', (_req, res) => {
  const xlsxPath = require('path').join(__dirname, 'data', 'Banco_De_Dados_Dash.xlsx');
  if (!require('fs').existsSync(xlsxPath)) return res.json({ alertas: [] });

  const XLSX = require('xlsx');
  const buf  = require('fs').readFileSync(xlsxPath);
  const wb   = XLSX.read(buf, { type: 'buffer' });
  const ws   = wb.Sheets['dados'];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  const toMin  = v => { if (!v || typeof v !== 'number') return null; return Math.round((v - Math.floor(v)) * 24 * 60); };
  const fmt    = m => m === null ? null : String(Math.floor(m/60)).padStart(2,'0') + ':' + String(m%60).padStart(2,'0');
  const isoOf  = v => new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().split('T')[0];
  const nextISO = iso => { const d = new Date(iso+'T12:00:00'); d.setDate(d.getDate()+1); return d.toISOString().split('T')[0]; };
  const is4T   = t => /madrugada|00:00/i.test(t||'');

  /* Mapa completo para look-ahead */
  const mapa = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    const iso = isoOf(r[0]);
    const mat = String(parseInt(r[4]));
    mapa[mat+'_'+iso] = {
      e1: toMin(r[6]), s1: toMin(r[7]), e2: toMin(r[8]), s2: toMin(r[9]),
      ht: r[15] ? Math.round((r[15]-Math.floor(r[15]))*24*60) : 0,
      hp: r[14] ? Math.round((r[14]-Math.floor(r[14]))*24*60) : 0,
    };
  }

  const alertas = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    if (!is4T(r[3])) continue;
    const iso = isoOf(r[0]);
    const mat = String(parseInt(r[4]));
    const e1  = toMin(r[6]);
    const s1  = toMin(r[7]);
    const e2  = toMin(r[8]);
    const s2  = toMin(r[9]);
    const ht  = r[15] ? Math.round((r[15]-Math.floor(r[15]))*24*60) : 0;
    const hp  = r[14] ? Math.round((r[14]-Math.floor(r[14]))*24*60) : 0;

    /* Condição: tem entrada noturna (≥22h), sem saída nenhuma, HT=0 */
    if (e1 === null || e1 < 1320) continue;  /* entrada antes das 22h → ignora */
    if (s1 !== null || e2 !== null || s2 !== null) continue; /* tem alguma saída → ok */
    if (ht > 0) continue; /* sistema já calculou algo → ok */

    /* Busca o dia seguinte */
    const prox = mapa[mat+'_'+nextISO(iso)];

    /* Exclui domingos onde a saída foi encontrada na segunda (dom_entrada_ok resolvido) */
    const dow = new Date(iso+'T12:00:00').getDay();
    if (dow === 0 && prox) {
      const saidaProx = (prox.s1 !== null && prox.s1 <= 420) ? prox.s1
                      : (prox.e1 !== null && prox.e1 <= 420) ? prox.e1 : null;
      if (saidaProx !== null) continue; /* saída encontrada → não é alerta */
    }

    /* Próxima entrada (confirma que só bateu na chegada do turno seguinte) */
    const entradaProx = prox ? fmt(prox.e1 !== null && prox.e1 >= 1320 ? prox.e1 : (prox.s1 !== null && prox.s1 >= 1320 ? prox.s1 : null)) : null;

    alertas.push({
      mat, nome: (r[5]||'').trim(), turno: (r[3]||'').trim(),
      iso, dia: new Date(iso+'T12:00:00').getDay(),
      entrada: fmt(e1),
      hp: fmt(hp),
      entrada_prox_dia: entradaProx,
      iso_prox: nextISO(iso),
    });
  }

  alertas.sort((a,b) => a.iso.localeCompare(b.iso) || a.nome.localeCompare(b.nome,'pt-BR'));
  res.json({ total: alertas.length, alertas });
});

/* ──────────────────────────────────────────────────────────────
   GET /api/analise/noturnos — simula pareamento de turnos noturnos
   ────────────────────────────────────────────────────────────── */
app.get('/api/analise/noturnos', (_req, res) => {
  const xlsxPath = require('path').join(__dirname, 'data', 'Banco_De_Dados_Dash.xlsx');
  if (!require('fs').existsSync(xlsxPath)) return res.json({ error: 'Planilha não encontrada.' });

  const XLSX = require('xlsx');
  const buf  = require('fs').readFileSync(xlsxPath);
  const wb   = XLSX.read(buf, { type: 'buffer' });
  const ws   = wb.Sheets['dados'];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  const toMin = v => { if (!v || typeof v !== 'number') return null; return Math.round((v - Math.floor(v)) * 24 * 60); };
  const fmt   = m => m === null ? null : String(Math.floor(m/60)).padStart(2,'0') + ':' + String(m%60).padStart(2,'0');
  const isoOf = v => new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().split('T')[0];

  /* Monta mapa mat+iso → linha */
  const linhas = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    const iso = isoOf(r[0]);
    const mat = String(parseInt(r[4]));
    linhas[mat + '_' + iso] = {
      iso, mat, nome: (r[5]||'').trim(), turno: (r[3]||'').trim(),
      e1: toMin(r[6]), s1: toMin(r[7]), e2: toMin(r[8]), s2: toMin(r[9]),
      htXls: toMin(r[15]) !== null ? Math.round((r[15]||0)*24*60) : 0,
      hpXls: toMin(r[14]) !== null ? Math.round((r[14]||0)*24*60) : 0,
      obs: (r[20]||'').trim(),
    };
  }

  const resultado = [];

  Object.values(linhas).forEach(dia => {
    /* Caso 1: linha com só entrada noturna (>=16h) sem saída — batida ímpar [saída] */
    const somenteEntradaNoturna = dia.e1 !== null && dia.e1 >= 960 && dia.s1 === null && dia.e2 === null && dia.s2 === null;
    if (!somenteEntradaNoturna) return;

    /* Busca dia seguinte */
    const dt = new Date(dia.iso + 'T12:00:00');
    dt.setDate(dt.getDate() + 1);
    const isoNext = dt.toISOString().split('T')[0];
    const diaSeg  = linhas[dia.mat + '_' + isoNext];
    if (!diaSeg) return;

    /* Caso A: dia seguinte tem E1 <= 6h e obs "ímpar [saída]" → E1 é na verdade a saída */
    const exitComoE1 = diaSeg.e1 !== null && diaSeg.e1 <= 390 /* <=6:30 */ &&
                       diaSeg.s1 === null && diaSeg.obs.toLowerCase().includes('mpar');

    /* Caso B: dia seguinte tem S1 <= 6h (caso menos comum) */
    const exitComoS1 = diaSeg.s1 !== null && diaSeg.s1 <= 390 &&
                       diaSeg.e1 === null;

    if (!exitComoE1 && !exitComoS1) return;

    const saidaMin  = exitComoE1 ? diaSeg.e1 : diaSeg.s1;
    const htCorr    = (1440 - dia.e1) + saidaMin;
    const hpMin     = dia.hpXls || 480; /* fallback 8h */
    const tolerancia = 5;
    const dentroTol = Math.abs(htCorr - hpMin) <= tolerancia;
    const extras    = dentroTol ? 0 : Math.max(0, htCorr - hpMin);
    const falta     = dentroTol ? 0 : Math.max(0, hpMin - htCorr);

    resultado.push({
      mat: dia.mat, nome: dia.nome, turno: dia.turno,
      /* Dia da entrada */
      data_entrada: dia.iso, entrada: fmt(dia.e1),
      obs_original_entrada: dia.obs || '—',
      ht_original_min: 0,
      status_original: 'AUSENTE/EM ANDAMENTO (incorreto)',
      /* Correção simulada */
      data_saida: isoNext, saida: fmt(saidaMin),
      modo_saida: exitComoE1 ? 'E1 do dia seguinte' : 'S1 do dia seguinte',
      obs_original_saida: diaSeg.obs || '—',
      ht_corrigido_min: htCorr, ht_corrigido_fmt: fmt(htCorr),
      hp_min: hpMin, hp_fmt: fmt(hpMin),
      dentro_tolerancia: dentroTol,
      extras_min: extras, extras_fmt: fmt(extras),
      falta_min: falta, falta_fmt: fmt(falta),
      status_corrigido: 'PRESENTE',
    });
  });

  resultado.sort((a,b) => a.nome.localeCompare(b.nome, 'pt-BR'));
  res.json({ total: resultado.length, casos: resultado });
});

/* ──────────────────────────────────────────────────────────────
   GET /api/analise/semana-corrigida
   Para cada funcionário com caso de remapeamento, monta o fechamento
   semanal (domingo a sábado) com HT corrigido onde aplicável.
   ────────────────────────────────────────────────────────────── */
app.get('/api/analise/semana-corrigida', (_req, res) => {
  const xlsxPath = require('path').join(__dirname, 'data', 'Banco_De_Dados_Dash.xlsx');
  if (!require('fs').existsSync(xlsxPath)) return res.json({ error: 'Planilha não encontrada.' });

  const XLSX = require('xlsx');
  const buf  = require('fs').readFileSync(xlsxPath);
  const wb   = XLSX.read(buf, { type: 'buffer' });
  const ws   = wb.Sheets['dados'];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  const toMin  = v => { if (!v || typeof v !== 'number') return null; return Math.round((v - Math.floor(v)) * 24 * 60); };
  const fmt    = m => m === null ? null : String(Math.floor(m/60)).padStart(2,'0') + ':' + String(m%60).padStart(2,'0');
  const isoOf  = v => new Date(Date.UTC(1899,11,30)+Math.floor(v)*86400000).toISOString().split('T')[0];
  const nextISO = iso => { const d = new Date(iso+'T12:00:00'); d.setDate(d.getDate()+1); return d.toISOString().split('T')[0]; };

  const is3Turno = t => /16:30|16:25|noturno/i.test(t||'');

  /* Monta mapa completo mat+iso → linha (3º turno apenas) */
  const mapa = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0] || typeof r[0] !== 'number' || !r[4]) continue;
    if (!is3Turno(r[3])) continue;
    const iso = isoOf(r[0]);
    const mat = String(parseInt(r[4]));
    mapa[mat+'_'+iso] = {
      iso, mat, nome: (r[5]||'').trim(), turno: (r[3]||'').trim(),
      e1: toMin(r[6]), s1: toMin(r[7]), e2: toMin(r[8]), s2: toMin(r[9]),
      htXls: Math.round((r[15]||0)*24*60),
      hpXls: Math.round((r[14]||0)*24*60),
      obs: (r[20]||'').trim(),
    };
  }

  /* Detecta casos de remapeamento */
  const correcoes = {}; /* mat_iso → htReal */
  Object.values(mapa).forEach(dia => {
    if (dia.e1 === null || dia.e1 > 360) return;
    if (dia.s1 === null || dia.s1 < 960) return;
    if (dia.e2 === null || dia.e2 < 1200) return;
    const prox   = mapa[dia.mat + '_' + nextISO(dia.iso)];
    const s2Real = (prox && prox.e1 !== null && prox.e1 <= 360) ? prox.e1 : null;
    const e1Real = dia.s1, s1Real = dia.e2, e2Real = dia.s2;
    let htReal = null;
    if (e1Real !== null && s1Real !== null) {
      const per1 = s1Real - e1Real;
      if (e2Real !== null && s2Real !== null) {
        const per2 = e2Real > s2Real ? (1440 - e2Real) + s2Real : s2Real - e2Real;
        htReal = per1 + per2;
      } else {
        htReal = per1;
      }
    }
    correcoes[dia.mat+'_'+dia.iso] = {
      htReal, e1Real: fmt(e1Real), s1Real: fmt(s1Real),
      e2Real: fmt(e2Real), s2Real: fmt(s2Real),
    };
  });

  if (!Object.keys(correcoes).length) return res.json({ semanas: [] });

  /* Agrupa por funcionário + semana (dom a sáb) */
  const semanaKey = iso => {
    const d = new Date(iso+'T12:00:00');
    const dow = d.getDay(); /* 0=Dom */
    const dom = new Date(d); dom.setDate(d.getDate() - dow);
    return dom.toISOString().split('T')[0]; /* ISO do domingo da semana */
  };

  const grupos = {}; /* mat_domISO → { nome, mat, turno, dias[] } */

  Object.entries(correcoes).forEach(([key]) => {
    const [mat, iso] = [key.slice(0,key.lastIndexOf('_')), key.slice(key.lastIndexOf('_')+1)];
    const dom = semanaKey(iso);
    const gKey = mat+'_'+dom;
    if (!grupos[gKey]) {
      const d = mapa[key];
      grupos[gKey] = { mat, nome: d.nome, turno: d.turno, domISO: dom, dias: [] };
    }
  });

  /* Para cada grupo, percorre dom a sáb e coleta dados */
  Object.values(grupos).forEach(g => {
    let totalHtExcel = 0, totalHtCorr = 0, totalHp = 0;
    for (let i = 0; i < 7; i++) {
      const d   = new Date(g.domISO+'T12:00:00');
      d.setDate(d.getDate() + i);
      const iso = d.toISOString().split('T')[0];
      const dow = d.getDay();
      const dia = mapa[g.mat+'_'+iso];
      const corr = correcoes[g.mat+'_'+iso];
      if (!dia && !corr) {
        g.dias.push({ iso, dow, fonte: 'sem_registro', htExcel: null, htCorr: null, hp: null });
        continue;
      }
      const htExcel = dia ? dia.htXls : null;
      const hp      = dia ? dia.hpXls : null;
      const htCorr  = corr ? corr.htReal : htExcel;
      totalHtExcel += htExcel || 0;
      totalHtCorr  += htCorr  || 0;
      totalHp      += hp      || 0;
      g.dias.push({
        iso, dow,
        fonte: corr ? (corr.htReal !== htExcel ? 'corrigido' : 'corrigido_igual') : 'excel',
        htExcel, htExcelFmt: fmt(htExcel),
        htCorr,  htCorrFmt: fmt(htCorr),
        hp,      hpFmt: fmt(hp),
        e1Real: corr ? corr.e1Real : null,
        s1Real: corr ? corr.s1Real : null,
        e2Real: corr ? corr.e2Real : null,
        s2Real: corr ? corr.s2Real : null,
        obs: dia ? dia.obs : '',
      });
    }
    g.totalHtExcel = totalHtExcel; g.totalHtExcelFmt = fmt(totalHtExcel);
    g.totalHtCorr  = totalHtCorr;  g.totalHtCorrFmt  = fmt(totalHtCorr);
    g.totalHp      = totalHp;      g.totalHpFmt      = fmt(totalHp);
    g.delta        = totalHtCorr - totalHp;
    g.deltaFmt     = fmt(Math.abs(g.delta));
    g.domFmt       = (iso => { const [y,m,d2]=iso.split('-'); return `${d2}/${m}/${y}`; })(g.domISO);
    const sabISO   = (() => { const d=new Date(g.domISO+'T12:00:00'); d.setDate(d.getDate()+6); return d.toISOString().split('T')[0]; })();
    g.sabFmt       = (iso => { const [y,m,d2]=iso.split('-'); return `${d2}/${m}/${y}`; })(sabISO);
  });

  res.json({ semanas: Object.values(grupos).sort((a,b) => a.nome.localeCompare(b.nome,'pt-BR')) });
});

/* ──────────────────────────────────────────────────────────────
   GET /api/data/semanal  — retorna dados semanal armazenados
   GET /api/data/diario   — retorna dados diário armazenados
   ────────────────────────────────────────────────────────────── */
app.get('/api/data/semanal', (_req, res) => {
  if (!STORE.semanal) return res.json(null);
  res.json({ ...STORE.semanal, updatedAt: STORE.updatedAt, version: STORE.version });
});

app.get('/api/data/diario', (_req, res) => {
  if (!STORE.diario) return res.json(null);
  res.json({ ...STORE.diario, updatedAt: STORE.updatedAt });
});

app.get('/api/data/ponto4t', (_req, res) => {
  if (!STORE.ponto4t) return res.json([]);
  res.json(STORE.ponto4t);
});

/* ──────────────────────────────────────────────────────────────
   POST /api/upload — processa xlsx e atualiza STORE (ambos)
   ────────────────────────────────────────────────────────────── */
app.post('/api/upload', upload.single('planilha'), (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'Nenhum arquivo enviado.' });

    const result = processXlsx(req.file.buffer);
    STORE.semanal   = result.semanal;
    STORE.diario    = result.diario;
    STORE.ponto4t   = result.ponto4t;
    STORE.updatedAt = new Date().toISOString();
    STORE.version   = (STORE.version || 0) + 1;

    const i = result.info;
    console.log(`[upload] v${STORE.version} | colabs=${i.colabs} | registros=${i.registros} | diario=${i.diario}`);
    writeStaticFallbacks();
    res.json({ ...i, version: STORE.version, updatedAt: STORE.updatedAt });

  } catch (err) {
    console.error('[upload]', err);
    res.status(500).json({ error: err.message });
  }
});

/* ── Start ── */
app.listen(PORT, () => {
  console.log(`\n  Dashboard → http://localhost:${PORT}`);
  console.log(`  Semanal  → http://localhost:${PORT}/semanal.html`);
  console.log(`  Diário   → http://localhost:${PORT}/diario.html\n`);
});
