// Prueba la app en modo demostración con Playwright (sirve los archivos locales sin servidor).
// Uso: node herramientas/probar-pantallas.cjs Planilla_HR.xlsx carpetaCapturas
const { chromium } = require('playwright');
const fs = require('fs'), path = require('path');
const raiz = path.resolve(__dirname, '..');
const [, , fHR, out] = process.argv;
const tipos = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.png': 'image/png' };
const BASE = 'http://app.local/?demo';

(async () => {
  const b = await chromium.launch();
  const errores = [];
  const ctx = await b.newContext({ viewport: { width: 1280, height: 900 } });
  const p = await ctx.newPage();
  p.on('pageerror', e => errores.push(e.message));
  p.on('console', m => m.type() === 'error' && errores.push('consola: ' + m.text()));
  p.on('dialog', d => d.type() === 'prompt' ? d.accept('PEREZ CARLOS') : d.accept());
  await ctx.route('**/*', r => {
    const u = new URL(r.request().url());
    if (u.hostname === 'cdn.jsdelivr.net') return r.fulfill({ path: path.join(raiz, 'node_modules/xlsx/dist/xlsx.full.min.js'), contentType: 'text/javascript' });
    if (u.hostname !== 'app.local') return r.abort();
    const f = path.join(raiz, u.pathname === '/' ? 'index.html' : u.pathname);
    return fs.existsSync(f) ? r.fulfill({ path: f, contentType: tipos[path.extname(f)] || 'application/octet-stream' }) : r.fulfill({ status: 404 });
  });
  const foto = n => p.screenshot({ path: `${out}/${n}.png`, fullPage: true });
  const chip = (n, campo, id) => p.click(`.tramo >> nth=${n} >> [data-campo=${campo}] [data-id=${id}]`);
  const fecha = (n, f) => p.fill(`.tramo >> nth=${n} >> [name=fecha]`, f);

  await p.goto(BASE); await p.waitForSelector('#fEntrar'); await foto('1-entrar');
  await p.fill('[name=usuario]', 'demo'); await p.fill('[name=clave]', 'x'); await p.click('#fEntrar button');
  await p.waitForSelector('text=Faltan llegar');

  // Viaje ADA: reparto → Las Marías, con chofer nuevo
  await p.click('text=Nuevo viaje'); await p.waitForSelector('#fViaje');
  await p.selectOption('[name=fletero]', 'zacarias'); await p.click('#nuevoChofer');
  await fecha(0, '2026-10-28'); await chip(0, 'destinos', 'lasmarias');
  await p.click('#fViaje .primario'); await p.waitForSelector('text=En ruta');
  // Sigue viaje: Las Marías → Buenos Aires
  await p.click('text=Sigue viaje >> nth=0'); await p.waitForSelector('#fViaje');
  await fecha(1, '2026-10-29'); await chip(1, 'destinos', 'bsas');
  await p.click('#fViaje .primario'); await p.waitForSelector('text=Faltan llegar');
  // Sigue viaje: CEPAS + POMPEYA → ADA CTES con embarque
  await p.click('text=Sigue viaje >> nth=0'); await p.waitForSelector('#fViaje');
  await fecha(2, '2026-11-01'); await chip(2, 'origenes', 'cepas'); await chip(2, 'origenes', 'pompeya'); await chip(2, 'destinos', 'adactes');
  await p.fill('.tramo >> nth=2 >> [name=embarque]', '6100005530');
  await foto('2-sigue-viaje');
  await p.click('#fViaje .primario'); await p.waitForSelector('text=Faltan llegar');

  // Tercero: Branca → ADA CTES (sin embarque, cruza por fletero + fecha)
  await p.click('text=Nuevo viaje'); await p.waitForSelector('#fViaje');
  await p.click('label:has([value=tercero])');
  await p.selectOption('[name=fletero]', 'vallejos');
  await fecha(0, '2026-11-04'); await chip(0, 'origenes', 'branca');
  await p.click('#fViaje .primario'); await p.waitForSelector('text=Faltan llegar');
  // Tercero de hoy, recién cargado
  await p.click('text=Nuevo viaje'); await p.waitForSelector('#fViaje');
  await p.click('label:has([value=tercero])');
  await p.selectOption('[name=fletero]', 'dacos'); await chip(0, 'origenes', 'loginter');
  await p.click('#fViaje .primario'); await p.waitForSelector('text=Faltan llegar');
  // Viaje ADA en ruta
  await p.click('text=Nuevo viaje'); await p.waitForSelector('#fViaje');
  await p.selectOption('[name=fletero]', 'yaya'); await fecha(0, '2026-11-30'); await chip(0, 'destinos', 'chodorge');
  await p.click('#fViaje .primario'); await p.waitForSelector('text=Faltan llegar');
  await foto('3-inicio-antes-HR');

  // HR
  await p.click('#menuBtn'); await foto('4-menu'); await p.click('#menuLista >> text=HR recibidas');
  await p.setInputFiles('#archHR', fHR); await p.waitForTimeout(500);
  console.log('Aviso HR:', await p.textContent('#aviso'));
  await p.goto(BASE + '#inicio'); await p.waitForSelector('text=Faltan llegar'); await p.waitForTimeout(300);
  await foto('5-inicio');
  console.log('Inicio:', (await p.$$eval('.bloque h2', l => l.map(x => x.textContent.trim()))).join(' | '));
  await p.goto(BASE + '#viajes'); await p.fill('[name=desde]', '2026-10-01'); await p.waitForTimeout(300);
  console.log('Estados:', (await p.textContent('.estados')).replace(/\s+/g, ' '));
  await foto('6-viajes');
  for (const r of ['resumen', 'catalogos']) { await p.goto(BASE + '#' + r); await p.waitForTimeout(300); await foto('7-' + r); }

  // Celular
  await p.setViewportSize({ width: 390, height: 844 });
  await p.goto(BASE + '#inicio'); await p.waitForSelector('text=Faltan llegar'); await foto('8-cel-inicio');
  await p.click('text=Nuevo viaje'); await p.waitForSelector('#fViaje'); await foto('9-cel-nuevo');
  await p.click('#menuBtn'); await p.click('#salir'); await p.waitForSelector('#fEntrar'); await foto('10-cel-entrar');

  console.log('Errores:', errores.length ? errores : 'ninguno');
  await b.close();
})().catch(e => { console.error(e); process.exit(1); });
