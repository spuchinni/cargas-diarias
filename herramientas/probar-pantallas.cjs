// Prueba la app en modo demostración con Playwright (sirve los archivos locales sin servidor).
// Uso: node herramientas/probar-pantallas.cjs CARGAS.xlsx HR.xlsx carpetaCapturas
const { chromium } = require('playwright');
const fs = require('fs'), path = require('path');
const raiz = path.resolve(__dirname, '..');
const [, , fCargas, fHR, out] = process.argv;
const tipos = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.svg': 'image/svg+xml', '.png': 'image/png' };
(async () => {
  const b = await chromium.launch();
  const errores = [];
  for (const [nombre, vp] of [['pc', { width: 1280, height: 900 }], ['cel', { width: 390, height: 844 }]]) {
    const ctx = await b.newContext({ viewport: vp });
    const p = await ctx.newPage();
    p.on('pageerror', e => errores.push(nombre + ': ' + e.message));
    p.on('console', m => m.type() === 'error' && errores.push(nombre + ' consola: ' + m.text()));
    await p.route('**/*', r => {
      const u = new URL(r.request().url());
      if (u.hostname === 'cdn.jsdelivr.net') return r.fulfill({ path: path.join(raiz, 'node_modules/xlsx/dist/xlsx.full.min.js'), contentType: 'text/javascript' });
      if (u.hostname !== 'app.local') return r.abort();
      const f = path.join(raiz, u.pathname === '/' ? 'index.html' : u.pathname);
      return fs.existsSync(f) ? r.fulfill({ path: f, contentType: tipos[path.extname(f)] || 'application/octet-stream' }) : r.fulfill({ status: 404 });
    });
    await p.goto('http://app.local/?demo#ajustes');
    await p.waitForSelector('#archHist', { state: 'attached' });
    if (nombre === 'pc') {
      p.once('dialog', d => d.accept());
      await p.setInputFiles('#archHist', fCargas);
      await p.waitForSelector('#resImp p');
      console.log('Importación:', await p.textContent('#resImp'));
      await p.goto('http://app.local/?demo#hr');
      await p.setInputFiles('#archHR', fHR);
      await p.waitForTimeout(500);
      console.log('Aviso:', await p.textContent('#aviso'));
    }
    await p.goto('http://app.local/?demo#cargas'); await p.waitForSelector('.estados');
    console.log(nombre, 'estados:', (await p.textContent('.estados')).replace(/\s+/g, ' '));
    await p.screenshot({ path: `${out}/${nombre}-cargas.png`, fullPage: false });
    await p.goto('http://app.local/?demo#nueva'); await p.waitForSelector('#fCarga');
    await p.selectOption('[name=fletero]', 'romero');
    await p.click('[data-campo=origenes] [data-id=cepas]'); await p.click('[data-campo=origenes] [data-id=pompeya]');
    await p.fill('[name=embarque]', '6100009999');
    await p.click('[data-campo=destinos] [data-id=adactes]');
    await p.fill('[name=aclaracion]', 'prueba 16 posiciones');
    await p.click('#fCarga .primario'); await p.waitForTimeout(300);
    await p.screenshot({ path: `${out}/${nombre}-nueva.png`, fullPage: true });
    if (nombre === 'pc') {
      for (const r of ['hr', 'resumen', 'ajustes']) { await p.goto('http://app.local/?demo#' + r); await p.waitForTimeout(300); await p.screenshot({ path: `${out}/pc-${r}.png` }); }
      // exportar
      await p.goto('http://app.local/?demo#cargas'); await p.waitForSelector('#excel');
      const [dl] = await Promise.all([p.waitForEvent('download'), p.click('#excel')]);
      await dl.saveAs(`${out}/export.xlsx`); console.log('Exportado', dl.suggestedFilename());
      await ctx.storageState({ path: `${out}/estado.json` });
    }
    await ctx.close();
  }
  console.log('Errores:', errores.length ? errores : 'ninguno');
  await b.close();
})();
