import { chromium } from 'playwright-core';
import path from 'path';
const browser = await chromium.launch({ channel: 'msedge', headless: true });
const page = await browser.newPage({ viewport: { width: 1280, height: 1000 } });
await page.goto('http://localhost:3000/diario.html', { waitUntil: 'networkidle' });
await page.setInputFiles('#upload-diario', path.resolve('Banco_De_Dados_Dash.xlsx'));
await page.waitForFunction(() => document.getElementById('upload-nav-btn').dataset.state === 'success', { timeout: 60000 }).catch(()=>{});
await page.evaluate(() => {
  const ss=document.getElementById('filterSetor'); const so=[...ss.options].find(o=>/estamparia de chapas/i.test(o.value)); ss.value=so.value; ss.dispatchEvent(new Event('change'));
  const ts=document.getElementById('filterTurno'); const to=[...ts.options].find(o=>/^\s*1/.test(o.value)); ts.value=to.value; ts.dispatchEvent(new Event('change'));
});
await page.waitForTimeout(900);
const rows = await page.evaluate(() => [...document.querySelectorAll('#tbody tr')].map(tr => ({
  rec: tr.querySelector('.td-recurso')?.textContent.replace(/PARADA/,'').trim(),
  mat: tr.querySelector('.td-mat')?.textContent.trim(),
  nome: tr.querySelector('.td-nome')?.textContent.trim(),
})));
// foca nas linhas relevantes
console.log('Linhas com PN02 / PV10 / Clarinda(967) / Valdecir(3113):');
rows.forEach((r,i) => {
  if (/PN02|PV10/.test(r.rec) || /967|3113/.test(r.mat)) console.log(`  ${String(i+1).padStart(2)} | rec=${r.rec} | mat=${r.mat} | ${r.nome}`);
});
await browser.close();
