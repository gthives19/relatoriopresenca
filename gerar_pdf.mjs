import { chromium } from 'playwright-core';
import path from 'path';

const XLSX = path.resolve('Banco_De_Dados_Dash.xlsx');
const OUT  = path.resolve('Relatorio_Estamparia_1Turno.pdf');
const URL  = 'http://localhost:3000/diario.html';

const browser = await chromium.launch({ channel: 'msedge', headless: true });
const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });

await page.goto(URL, { waitUntil: 'networkidle' });

// Carrega a planilha (dispara o evento change → processamento client-side)
await page.setInputFiles('#upload-diario', XLSX);

// Espera as opções de filtro existirem (dados processados)
await page.waitForFunction(() => {
  const s = document.getElementById('filterSetor');
  return s && [...s.options].some(o => /estamparia de chapas/i.test(o.value));
}, { timeout: 60000 });

// Aplica os filtros: Estamparia de Chapas + 1º turno
await page.evaluate(() => {
  const ss = document.getElementById('filterSetor');
  const so = [...ss.options].find(o => /estamparia de chapas/i.test(o.value));
  if (so) { ss.value = so.value; ss.dispatchEvent(new Event('change')); }
  const ts = document.getElementById('filterTurno');
  const to = [...ts.options].find(o => /^\s*1/.test(o.value));
  if (to) { ts.value = to.value; ts.dispatchEvent(new Event('change')); }
});

await page.waitForTimeout(1200); // anima/renderiza tabela, KPIs e máquinas

// A4 paisagem paginado (usa o @media print / @page do diario.css)
await page.pdf({
  path: OUT,
  printBackground: true,
  preferCSSPageSize: true,
});

await browser.close();
console.log('PDF gerado em: ' + OUT);
