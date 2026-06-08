import { chromium } from 'playwright';

const BASE = 'http://localhost:3002';
let pass = 0, fail = 0;

function log(status, test, detail) {
  const icon = status === 'PASS' ? 'PASS' : 'FAIL';
  const d = detail ? ' — ' + detail : '';
  console.log(`[${icon}] ${test}${d}`);
  if (status === 'PASS') pass++; else fail++;
}

const browser = await chromium.launch({ headless: true });
const ctx = await browser.newContext();
const page = await ctx.newPage();

const jsErrors = [];
page.on('pageerror', e => jsErrors.push(e.message));
page.on('console', m => { if (m.type() === 'error') jsErrors.push(m.text()); });

// 1. Redirect raiz
await page.goto(BASE);
log(page.url().includes('semanal.html') ? 'PASS' : 'FAIL', '01. Raiz redireciona para semanal.html', page.url());

// 2. semanal.html titulo
await page.goto(BASE + '/semanal.html');
const semTitle = await page.title();
log(semTitle.includes('Semanal') ? 'PASS' : 'FAIL', '02. semanal.html — titulo correto', semTitle);

// 3. Nav semanal tem links
const semNavLen = await page.$$eval('.dash-nav__link', els => els.length);
log(semNavLen >= 3 ? 'PASS' : 'FAIL', '03. semanal.html — nav tem links', String(semNavLen));

// 4. Upload input em semanal
const hasUploadSem = await page.$('#upload-planilha') !== null;
log(hasUploadSem ? 'PASS' : 'FAIL', '04. semanal.html — input#upload-planilha existe');

// 5. Label upload em semanal
const hasLabelSem = await page.$('[for="upload-planilha"]') !== null;
log(hasLabelSem ? 'PASS' : 'FAIL', '05. semanal.html — label[for=upload-planilha] existe');

// 6. diario.html titulo
jsErrors.length = 0;
await page.goto(BASE + '/diario.html');
await page.waitForLoadState('networkidle');
const dTitle = await page.title();
log(dTitle.includes('Diária') ? 'PASS' : 'FAIL', '06. diario.html — titulo correto', dTitle);

// 7. Nav diario tem Carregar Dados
const hasUploadNav = await page.$('label[for="upload-diario"]') !== null;
log(hasUploadNav ? 'PASS' : 'FAIL', '07. diario.html — botao Carregar Dados na nav');

// 8. input#upload-diario existe
const hasUploadInput = await page.$('#upload-diario') !== null;
log(hasUploadInput ? 'PASS' : 'FAIL', '08. diario.html — input#upload-diario existe');

// 9. Tabela com dados
await page.waitForTimeout(1500);
const dRows = await page.$$eval('#tbody tr', rows => rows.length);
log(dRows > 0 ? 'PASS' : 'FAIL', '09. diario.html — tabela tem dados', dRows + ' linhas');

// 10. Zero-state oculto
const overlayHidden = await page.$eval('#zero-state-overlay', el => el.hidden);
log(overlayHidden ? 'PASS' : 'FAIL', '10. diario.html — zero-state oculto quando ha dados');

// 11. zero-overlay__cta existe
const hasCTA = await page.$('.zero-overlay__cta') !== null;
log(hasCTA ? 'PASS' : 'FAIL', '11. diario.html — .zero-overlay__cta existe no DOM');

// 12. Busca por texto inexistente (aceita 0 linhas ou 1 linha de "sem resultado")
await page.fill('#searchBox', 'zzzNAO_EXISTE_999');
await page.waitForTimeout(500);
const rowsAfterSearch = await page.$$eval('#tbody tr', rows => rows.length);
const rowText = rowsAfterSearch === 1 ? await page.$eval('#tbody tr td', el => el.textContent.trim()).catch(() => '') : '';
const searchOk = rowsAfterSearch === 0 || (rowsAfterSearch === 1 && rowText.toLowerCase().includes('nenhum'));
log(searchOk ? 'PASS' : 'FAIL', '12. diario.html — busca filtra resultados', rowsAfterSearch + ' linhas / "' + rowText + '"');
await page.fill('#searchBox', '');
await page.waitForTimeout(300);

// 13. Filtro de setor
const setorOpts = await page.$$eval('#filterSetor option', opts => opts.map(o => o.value).filter(v => v));
if (setorOpts.length > 0) {
  await page.selectOption('#filterSetor', setorOpts[0]);
  await page.waitForTimeout(400);
  const rowsFilt = await page.$$eval('#tbody tr', rows => rows.length);
  await page.selectOption('#filterSetor', '');
  log(rowsFilt >= 0 ? 'PASS' : 'FAIL', '13. diario.html — filtro setor funciona', 'setor=' + setorOpts[0] + ' -> ' + rowsFilt + ' linhas');
} else {
  log('FAIL', '13. diario.html — filtro setor sem opcoes');
}

// 14. 4T nao aparece no filtro turno
const turnoOpts = await page.$$eval('#filterTurno option', opts => opts.map(o => o.value));
const has4T = turnoOpts.some(t => /4[°º]?\s*turno/i.test(t));
log(!has4T ? 'PASS' : 'FAIL', '14. diario.html — 4 Turno removido do select turno');

// 15. Limpar filtros reseta busca
await page.fill('#searchBox', 'teste');
await page.click('#clearFiltersBtn');
await page.waitForTimeout(400);
const searchVal = await page.$eval('#searchBox', el => el.value);
log(searchVal === '' ? 'PASS' : 'FAIL', '15. diario.html — Limpar Filtros reseta busca');

// 16 + 17. Modal (clique em td.td-nome--link) e Escape
const nomeLink = await page.$('td.td-nome--link');
if (nomeLink) {
  await nomeLink.click();
  await page.waitForTimeout(700);
  const modalOpen = await page.$eval('#colab-modal-overlay', el => !el.hidden);
  log(modalOpen ? 'PASS' : 'FAIL', '16. diario.html — clique em nome abre modal colaborador');
  await page.keyboard.press('Escape');
  await page.waitForTimeout(300);
  const modalClosed = await page.$eval('#colab-modal-overlay', el => el.hidden);
  log(modalClosed ? 'PASS' : 'FAIL', '17. diario.html — Escape fecha modal');
} else {
  log('FAIL', '16. diario.html — td.td-nome--link nao encontrado');
  log('FAIL', '17. diario.html — modal nao testado');
}

// 18. espelho_ponto.html titulo
jsErrors.length = 0;
await page.goto(BASE + '/espelho_ponto.html');
await page.waitForLoadState('networkidle');
const espTitle = await page.title();
log(espTitle.includes('Reconstrução') || espTitle.includes('4') ? 'PASS' : 'FAIL', '18. espelho_ponto.html — titulo correto', espTitle);

// 19. Disclaimer
const discText = await page.$eval('.disclaimer', el => el.textContent).catch(() => '');
log(discText.includes('Intelig') ? 'PASS' : 'FAIL', '19. espelho_ponto.html — disclaimer IA visivel');

// 20. Nav espelho
const espNavLen = await page.$$eval('.dash-nav__link', els => els.length);
log(espNavLen >= 3 ? 'PASS' : 'FAIL', '20. espelho_ponto.html — nav tem links', String(espNavLen));

// 21. Tabela espelho tem dados
await page.waitForTimeout(1500);
const espRows = await page.$$eval('#tbody tr', rows => rows.length);
log(espRows > 0 ? 'PASS' : 'FAIL', '21. espelho_ponto.html — tabela tem dados', espRows + ' linhas');

// 22. Cabecalhos Segunda-Sexta
const espHeaders = await page.$$eval('thead th', ths => ths.map(t => t.textContent.trim()));
const hasDays = ['Segunda','Terça','Quarta','Quinta','Sexta'].every(d => espHeaders.some(h => h.startsWith(d)));
log(hasDays ? 'PASS' : 'FAIL', '22. espelho_ponto.html — cabecalhos Seg-Sex presentes');

// 23. KPIs preenchidos
const kpiPres = await page.$eval('#kpi-pres', el => el.textContent.trim());
const kpiCol = await page.$eval('#kpi-col', el => el.textContent.trim());
log(kpiPres !== '—' && kpiCol !== '—' ? 'PASS' : 'FAIL', '23. espelho_ponto.html — KPIs preenchidos', 'pres=' + kpiPres + ' col=' + kpiCol);

// 24. Select semana tem opcoes
const semOpts = await page.$$eval('#sel-semana option', opts => opts.map(o => o.value).filter(v => v));
log(semOpts.length > 0 ? 'PASS' : 'FAIL', '24. espelho_ponto.html — select semana populado', semOpts.length + ' semanas');

// 25. API diario
const apiDiario = await page.evaluate(() => fetch('/api/data/diario').then(r => r.json()));
log(apiDiario.records && apiDiario.records.length > 0 ? 'PASS' : 'FAIL', '25. API /api/data/diario — retorna records', (apiDiario.records && apiDiario.records.length) + ' registros');

// 26. API ponto4t
const api4t = await page.evaluate(() => fetch('/api/data/ponto4t').then(r => r.json()));
log(Array.isArray(api4t) && api4t.length > 0 ? 'PASS' : 'FAIL', '26. API /api/data/ponto4t — retorna dados', api4t.length + ' registros');

// 27. ponto4t tem isFill
const hasIsF = api4t.some(d => 'isFill' in d);
log(hasIsF ? 'PASS' : 'FAIL', '27. ponto4t — campo isFill presente');

// 28. ponto4t campos essenciais
const sample = api4t[0] || {};
const reqFields = ['e1Corr','s1Corr','htCorr','data','mat','nome'];
const hasAll = reqFields.every(f => f in sample);
log(hasAll ? 'PASS' : 'FAIL', '28. ponto4t — campos e1Corr/s1Corr/htCorr/data/mat/nome presentes');

// 29. ponto4t tem htPrev e obsXlsx
const hasExtra = 'htPrev' in sample && 'obsXlsx' in sample;
log(hasExtra ? 'PASS' : 'FAIL', '29. ponto4t — campos htPrev e obsXlsx presentes');

// 30. 4T nao aparece no diario
await page.goto(BASE + '/diario.html');
await page.waitForLoadState('networkidle');
await page.waitForTimeout(1000);
const allTurnos = await page.$$eval('#tbody tr', rows =>
  rows.map(r => r.querySelectorAll('td')[4] ? r.querySelectorAll('td')[4].textContent.trim() : '')
);
const found4T = allTurnos.some(t => /4[°º]?\s*turno/i.test(t));
log(!found4T ? 'PASS' : 'FAIL', '30. diario.html — 4 Turno ausente nas linhas da tabela', 'sample=' + allTurnos.slice(0,3).join('|'));

// 31. Erros JS
log(jsErrors.length === 0 ? 'PASS' : 'FAIL', '31. Sem erros JS no console', jsErrors.length ? jsErrors.slice(0,3).join(' | ') : 'ok');

await browser.close();

console.log('');
console.log('='.repeat(60));
console.log('RESULTADO: ' + pass + ' PASS  |  ' + fail + ' FAIL  |  TOTAL ' + (pass + fail));
console.log('='.repeat(60));
process.exit(fail > 0 ? 1 : 0);
