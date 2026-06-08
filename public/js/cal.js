'use strict';
/* ═══════════════════════════════════════════════════════════════
   CAL2 — Calendário mensal Seg–Sex (5 colunas, sem Dom/Sab)
   renderCal(id, availSet, selSet, year, month, cbs)
   cbs: { onToggle(iso), onPrev(), onNext(), onClear() }
   ═══════════════════════════════════════════════════════════════ */

const CAL_MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho',
                   'Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
const CAL_DOW   = ['Dom','Seg','Ter','Qua','Qui','Sex','Sab'];

function renderCal(id, availSet, selSet, year, month, cbs) {
  const el = document.getElementById(id);
  if (!el) return;

  const mm           = String(month + 1).padStart(2, '0');
  const firstOfMonth = new Date(year, month, 1);
  const lastOfMonth  = new Date(year, month + 1, 0);

  /* Domingo da semana que contém o 1º do mês */
  const dow0 = firstOfMonth.getDay();               /* 0=Dom … 6=Sab */
  const startSunday = new Date(firstOfMonth);
  startSunday.setDate(firstOfMonth.getDate() - dow0);

  /* Gera semanas (linhas) com os 7 dias cada */
  const weeks = [];
  const cur = new Date(startSunday);
  while (cur <= lastOfMonth) {
    const week = [];
    for (let i = 0; i < 7; i++) {
      week.push(new Date(cur));
      cur.setDate(cur.getDate() + 1);
    }
    weeks.push(week);
  }

  /* Header */
  let html = `
  <div class="cal2">
    <div class="cal2__nav">
      <button class="cal2__arrow" id="${id}__prev">&#8249;</button>
      <span class="cal2__title">${CAL_MESES[month]} ${year}</span>
      <button class="cal2__arrow" id="${id}__next">&#8250;</button>
    </div>
    <div class="cal2__grid">
      <div class="cal2__row cal2__row--dow">
        ${CAL_DOW.map(d => `<div class="cal2__cell cal2__cell--dow">${d}</div>`).join('')}
      </div>`;

  /* Semanas */
  weeks.forEach(week => {
    html += '<div class="cal2__row">';
    week.forEach(dt => {
      const inMonth = dt.getMonth() === month;
      const ddStr   = String(dt.getDate()).padStart(2, '0');
      const mmStr   = String(dt.getMonth() + 1).padStart(2, '0');
      const iso     = `${dt.getFullYear()}-${mmStr}-${ddStr}`;
      const avail   = availSet.has(iso);
      const sel     = selSet.has(iso);

      if (!inMonth) {
        /* Dia fora do mês — mostra apagado, nunca clicável */
        html += `<div class="cal2__cell cal2__cell--day cal2__cell--dim cal2__cell--out">${dt.getDate()}</div>`;
      } else if (avail) {
        const cls = `cal2__cell cal2__cell--day cal2__cell--avail${sel ? ' cal2__cell--sel' : ''}`;
        html += `<button class="${cls}" data-iso="${iso}">${dt.getDate()}</button>`;
      } else {
        html += `<div class="cal2__cell cal2__cell--day cal2__cell--dim">${dt.getDate()}</div>`;
      }
    });
    html += '</div>';
  });

  html += '</div>'; /* cal2__grid */

  /* Botão limpar */
  if (selSet.size > 0 && cbs.onClear) {
    const n = selSet.size;
    html += `<button class="cal2__clear" id="${id}__clear">${n} dia${n > 1 ? 's' : ''} selecionado${n > 1 ? 's' : ''} — Limpar</button>`;
  }

  html += '</div>'; /* cal2 */
  el.innerHTML = html;

  document.getElementById(`${id}__prev`).onclick = cbs.onPrev;
  document.getElementById(`${id}__next`).onclick = cbs.onNext;

  el.querySelectorAll('.cal2__cell--avail').forEach(btn => {
    btn.onclick = () => cbs.onToggle(btn.dataset.iso);
  });

  const clearBtn = document.getElementById(`${id}__clear`);
  if (clearBtn && cbs.onClear) clearBtn.onclick = cbs.onClear;
}
