/**
 * Calcula horas trabalhadas, extras e faltas corretamente
 * para qualquer turno, incluindo os que cruzam a meia-noite.
 *
 * @param {object} registro - linha da planilha (índices 0-based) ou objeto com chaves específicas
 * @returns {object} { trabalhadasMin, extrasMin, faltaMin, status }
 */
function calcularHorasTurno(registro) {
  const TOLERANCIA_MIN = 5;

  // Lê os campos do registro (valores em segundos)
  const turno      = String(registro[3] || '');
  const e1_seg     = registro[6];   // 1ª Entrada
  const s1_seg     = registro[7];   // 1ª Saída
  const e2_seg     = registro[8];   // 2ª Entrada
  const s2_seg     = registro[9];   // 2ª Saída
  const prevSeg    = registro[14];  // Horas Previstas
  const obs        = String(registro[20] || '');

  // Sem jornada prevista = dia de folga/domingo
  if (!prevSeg) {
    return { trabalhadasMin: 0, extrasMin: 0, faltaMin: 0, status: 'folga' };
  }

  const previstas_min = prevSeg / 60;

  // --- Ausência justificada ---
  const ausenciaJustificada = ['Férias', 'Feriado', 'Atestado', 'DECLARACAO', 'Afastado'];
  if (ausenciaJustificada.some(p => obs.includes(p))) {
    return { trabalhadasMin: 0, extrasMin: 0, faltaMin: 0, status: 'justificado' };
  }

  // --- Identifica o turno ---
  const is4turno = turno.includes('00:00') || turno.includes('MADRUGADA') || turno.includes('4º');
  const is3turno = turno.includes('16:30') || turno.includes('3º');

  let trabalhadasMin = 0;

  // =========================================================
  // 4º TURNO: entrada única, vira meia-noite
  // =========================================================
  if (is4turno) {
    if (!e1_seg && !s1_seg) {
      // Sem batidas = ausente
      return { trabalhadasMin: 0, extrasMin: 0, faltaMin: previstas_min, status: 'ausente' };
    }

    if (e1_seg && s1_seg) {
      const e_min = e1_seg / 60;
      const s_min = s1_seg / 60;

      // CORREÇÃO: se entrada > saída, houve virada de meia-noite
      trabalhadasMin = e_min > s_min
        ? (1440 - e_min) + s_min
        : s_min - e_min;
    } else {
      // Bateu apenas entrada ou apenas saída
      return { trabalhadasMin: 0, extrasMin: 0, faltaMin: previstas_min, status: 'ausente' };
    }
  }

  // =========================================================
  // 3º TURNO: dois blocos, o 2º cruza meia-noite
  // =========================================================
  else if (is3turno) {
    if (!e1_seg && !s1_seg && !e2_seg && !s2_seg) {
      return { trabalhadasMin: 0, extrasMin: 0, faltaMin: previstas_min, status: 'ausente' };
    }

    // Bloco 1 (16:30 → 21:00) — sempre no mesmo dia
    let bloco1 = 0;
    if (e1_seg && s1_seg) {
      bloco1 = (s1_seg - e1_seg) / 60;
    }

    // Bloco 2 (22:05 → 01:53) — pode cruzar meia-noite
    let bloco2 = 0;
    if (e2_seg && s2_seg) {
      const e2_min = e2_seg / 60;
      const s2_min = s2_seg / 60;

      // CORREÇÃO: saída menor que entrada = virada de dia
      bloco2 = s2_min < e2_min
        ? (1440 - e2_min) + s2_min
        : s2_min - e2_min;
    }

    trabalhadasMin = bloco1 + bloco2;
  }

  // =========================================================
  // 1º TURNO (e outros diurnos) — lógica original, não mexer
  // =========================================================
  else {
    // Mantém o cálculo já existente no dashboard para turnos diurnos
    // (este bloco não deve ser alterado)
    return null; // sinaliza para usar o cálculo original
  }

  // =========================================================
  // Calcula extras e faltas com tolerância de ±5 min
  // =========================================================
  let extrasMin = 0;
  let faltaMin  = 0;

  if (trabalhadasMin >= previstas_min - TOLERANCIA_MIN) {
    // Dentro da tolerância ou acima → sem falta
    if (trabalhadasMin > previstas_min + TOLERANCIA_MIN) {
      extrasMin = trabalhadasMin - previstas_min;
    }
  } else {
    // Abaixo da tolerância → registra falta
    faltaMin = previstas_min - trabalhadasMin;
  }

  // Define status de presença
  const status = trabalhadasMin > 0 ? 'presente' : 'ausente';

  return { trabalhadasMin, extrasMin, faltaMin, status };
}

module.exports = { calcularHorasTurno };
