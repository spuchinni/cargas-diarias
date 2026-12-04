// Prueba la app en modo demostración con Playwright (sirve los archivos locales sin servidor).
// Arranca vacía y carga fleteros, choferes y lugares con los ＋ (con la advertencia), como en el uso real.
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
  p.on('dialog', d => d.accept());
  await ctx.route('**/*', r => {
    const u = new URL(r.request().url());
    if (u.hostname === 'cdn.jsdelivr.net') return r.fulfill({ path: path.join(raiz, u.pathname.includes('exceljs') ? 'node_modules/exceljs/dist/exceljs.min.js' : 'node_modules/xlsx/dist/xlsx.full.min.js'), contentType: 'text/javascript' });
    if (u.hostname !== 'app.local') return r.abort();
    const f = path.join(raiz, u.pathname === '/' ? 'index.html' : u.pathname);
    return fs.existsSync(f) ? r.fulfill({ path: f, contentType: tipos[path.extname(f)] || 'application/octet-stream' }) : r.fulfill({ status: 404 });
  });
  const foto = (n, full = true) => p.screenshot({ path: `${out}/${n}.png`, fullPage: full });
  const T = '.tramo[open]';
  const recurso = async (boton, nombre, zona, cruza) => {
    await p.click(boton); await p.waitForSelector('#dlg[open]');
    await p.fill('#fRec [name=nombre]', nombre);
    if (zona) await p.selectOption('#fRec [name=zona]', zona);
    await p.click('#fRec .primario'); await p.waitForSelector('#dlg:not([open])', { state: 'attached' });
  };
  // escribe en un campo con sugerencias y sale con Tab (si no existe, aparece el cartel de "¿lo guardo?")
  const escribir = async (sel, txt) => { await p.fill(sel, txt); await p.press(sel, 'Tab'); await p.waitForTimeout(150); };
  const nuevo = async () => { await p.click('.nuevo'); await p.waitForSelector('#fViaje'); };
  const guardar = async () => { await p.click('#fViaje .primario'); await p.waitForSelector('.kpis'); };
  const fecha = f => p.fill(`${T} [name=fecha]`, f);

  await p.goto(BASE); await p.waitForSelector('#fEntrar');
  await p.fill('[name=usuario]', 'demo'); await p.fill('[name=clave]', 'x');
  await p.click('#ojo'); console.log('Ojito:', await p.getAttribute('[name=clave]', 'type')); await foto('0-ojito', false); await p.click('#ojo'); await p.click('#fEntrar .primario');
  await p.waitForSelector('.kpis'); await foto('1-inicio-vacio');

  // Viaje ADA: reparto → Las Marías (todo nuevo, con advertencia)
  await nuevo();
  await p.click('#nuevoFletero'); await p.waitForSelector('#dlg[open]'); await p.fill('#fRec [name=nombre]', 'Zacarias Marcelo');
  await foto('2-advertencia', false);
  await p.click('#fRec .primario'); await p.waitForSelector('#dlg:not([open])', { state: 'attached' });
  await recurso('#nuevoChofer', 'Perez Carlos');
  await fecha('2026-10-28');
  await recurso(`${T} [data-campo=origenes] .mas-lugar`, 'Las Marías', 'mis', false);
  await recurso(`${T} [data-campo=destinos] .mas-lugar`, 'Buenos Aires', 'bsas', false);
  await foto('3-nuevo-ada', false);
  await guardar();
  // Sigue: CEPAS + POMPEYA → ADA CTES con embarque
  await p.hover('.vcard'); await p.click('.vcard >> text=Sigue viaje'); await p.waitForSelector('#fViaje');
  await fecha('2026-11-01');
  await recurso(`${T} [data-campo=origenes] .mas-lugar`, 'Cepas', 'bsas', false);
  await p.click(`${T} [data-campo=origenes] .otro-lugar`);
  await recurso(`${T} [data-campo=origenes] .conboton >> nth=1 >> .mas-lugar`, 'Pompeya', 'bsas', false);
  await escribir(`${T} [data-campo=destinos] .combo`, 'ada ctes');
  await p.fill(`${T} [name=embarque]`, '6100005530');
  await foto('4-sigue-viaje');
  await guardar();

  // Tercero: Branca → ADA CTES (sin embarque: cruza por fletero + fecha)
  await nuevo(); await p.click('label:has([value=tercero])');
  await escribir('[name=fletero]', 'Vallejos Jorge'); await p.waitForSelector('#dlg[open]');
  console.log('Cartel al escribir uno nuevo:', (await p.textContent('#fRec h2')).trim());
  await foto('2b-nuevo-escrito', false);
  await p.click('#fRec .primario'); await p.waitForSelector('#dlg:not([open])', { state: 'attached' });
  console.log('Transporte elegido:', await p.inputValue('[name=fletero]'), '| id?', !!(await p.getAttribute('[name=fletero]', 'data-id')));
  await p.click('#fViaje .primario'); // sin origen: tiene que avisar
  console.log('Validación:', await p.textContent('#aviso'));
  await fecha('2026-11-04');
  await recurso(`${T} [data-campo=origenes] .mas-lugar`, 'Branca', 'bsas', false);
  await guardar();
  // Tercero de hoy y un ADA en ruta
  await nuevo(); await p.click('label:has([value=tercero])');
  await recurso('#nuevoFletero', 'dacos');
  await escribir(`${T} [data-campo=origenes] .combo`, 'branca');
  await guardar();
  await nuevo(); await recurso('#nuevoFletero', 'Yaya'); await fecha('2026-11-30');
  await recurso(`${T} [data-campo=origenes] .mas-lugar`, 'Chodorge', 'mis', false);
  await escribir(`${T} [data-campo=destinos] .combo`, 'BUENOS AIRES');
  await p.fill(`${T} [name=embarque]`, '7075');
  await guardar();
  // Repetido: avisa que ya existe
  await nuevo(); await recurso('#nuevoFletero', 'YAYA');
  console.log('Repetido:', await p.textContent('#aviso'));
  await p.goto(BASE + '#inicio'); await p.waitForSelector('.kpis');
  // Cerrar viaje (recepción en ADA a mano) del viaje en ruta de Yaya
  await p.click('.kpi.k-ruta'); await p.hover('.vcard'); await p.click('.vcard .cerrar');
  await p.waitForSelector('#dlg[open]'); await p.fill('#fCerrar [name=fecha]', '2026-12-01');
  console.log('N° de HR al cerrar (sale del embarque):', await p.inputValue('#fCerrar [name=hr]'));
  await foto('6b-cerrar', false);
  await p.click('#fCerrar .primario'); await p.waitForTimeout(400);
  console.log('Cerrar:', await p.textContent('#aviso'));
  // Clic en la tarjeta: abre el viaje completo
  await p.goto(BASE + '#inicio'); await p.waitForSelector('.kpis'); await p.click('.kpi.k-visados'); await p.waitForTimeout(200);
  await p.click('.vcard .vc-ruta'); await p.waitForSelector('.detalle');
  console.log('Viaje completo:', (await p.textContent('.det-datos')).replace(/\s+/g, ' ').trim());
  await foto('6f-detalle', false);
  await p.click('#volver'); await p.waitForSelector('.kpis');
  // Entrega directa a cliente: Zacarías carga en Branca y va directo a JOTA BE - POSADAS
  await nuevo(); await p.click('label:has([value=tercero])');
  await escribir('[name=fletero]', 'zacarias marcelo');
  await escribir(`${T} [data-campo=origenes] .combo`, 'BRANCA');
  await recurso(`${T} [data-campo=destinos] .mas-lugar`, 'Jota Be - Posadas', 'cli');
  await p.click(`${T} [data-campo=destinos] .conboton >> nth=0 >> .boton.mas-lugar`, { trial: true });
  await guardar();
  await p.goto(BASE + '#viajes'); await p.waitForSelector('.entregar');
  await foto('6c-entregar-tabla', false);
  await p.click('.entregar'); await p.waitForSelector('#dlg[open]'); await p.fill('#fEntrega [name=nota]', 'Remito 0001-1234');
  await foto('6d-entregado-dlg', false);
  await p.click('#fEntrega .primario'); await p.waitForTimeout(400);
  console.log('Entregado:', await p.textContent('#aviso'), '|', (await p.textContent('tbody tr:first-child td[data-t=Visado]')).replace(/\s+/g, ' '));
  // Editar el viaje no borra la entrega, y la fecha de entrega se puede cambiar
  await p.click('tbody tr:first-child >> text=Editar'); await p.waitForSelector('#fViaje');
  console.log('Fecha de entrega en el formulario:', await p.inputValue(`${T} [name=entrega]`));
  await foto('6e-editar-entregado', false);
  await p.fill(`${T} [name=aclaracion]`, 'cambio de prueba'); await p.click('#fViaje .primario'); await p.waitForSelector('.kpis');
  await p.goto(BASE + '#viajes'); await p.waitForSelector('tbody');
  console.log('Después de editar:', (await p.textContent('tbody tr:first-child td[data-t=Visado]')).replace(/\s+/g, ' '));
  await p.click('tbody tr:first-child >> text=Editar'); await p.waitForSelector('#fViaje');
  await p.fill(`${T} [name=entrega]`, '2026-12-01'); await p.click('#fViaje .primario'); await p.waitForSelector('.kpis');
  await p.goto(BASE + '#viajes'); await p.waitForSelector('tbody');
  console.log('Fecha cambiada:', (await p.textContent('tbody tr:first-child td[data-t=Visado]')).replace(/\s+/g, ' '));
  await p.goto(BASE + '#inicio'); await p.waitForSelector('.kpis');

  // HR
  await p.click('#menuBtn'); await p.click('#menuLista >> text=HR recibidas');
  await p.setInputFiles('#archHR', fHR); await p.waitForTimeout(500);
  console.log('Aviso HR:', await p.textContent('#aviso'));
  await p.goto(BASE + '#hr'); await p.waitForSelector('h2'); await p.waitForTimeout(300);
  console.log('HR:', (await p.$$eval('details h2', l => l.map(x => x.textContent.trim()))).join(' | '));
  await foto('5b-hr', false);
  await p.goto(BASE + '#inicio'); await p.waitForSelector('.kpis'); await p.waitForTimeout(300);
  console.log('KPIs:', (await p.$$eval('.kpi', l => l.map(x => x.innerText.replace(/\s+/g, ' ')))).join(' | '));
  await foto('5-inicio', false);
  await p.click('.kpi.k-faltan'); await p.hover('.vcard >> nth=0'); await p.waitForTimeout(400); await foto('6-inicio-hover', false);
  await p.click('.kpi.k-visados'); await p.waitForTimeout(200); await p.hover('.vcard'); await p.waitForTimeout(400); await foto('7-visados', false);
  await p.goto(BASE + '#viajes'); await p.fill('[name=desde]', '2026-10-01'); await p.waitForTimeout(300);
  console.log('Estados:', (await p.textContent('.estados')).replace(/\s+/g, ' '));
  const [dl] = await Promise.all([p.waitForEvent('download'), p.click('#excel')]);
  await dl.saveAs(`${out}/export-app.xlsx`); console.log('Exportado:', dl.suggestedFilename());
  await p.goto(BASE + '#catalogos'); await p.waitForTimeout(300);
  // Usuarios: crear, cambiar rol y desactivar
  await p.click('summary:has-text("Usuarios")');
  await p.fill('#fUsuario [name=nombre]', 'Juan Pérez'); await p.fill('#fUsuario [name=usuario]', 'juan'); await p.fill('#fUsuario [name=clave]', '123456');
  await p.click('#fUsuario .primario'); await p.waitForTimeout(300);
  const fila = '#usuarios tbody tr:last-child'; // ordenados por nombre: Juan va último
  await p.selectOption(`${fila} [data-u=rol]`, 'admin'); await p.waitForTimeout(200);
  await p.fill(`${fila} [data-u=nombre]`, 'Juan Pérez (depósito)'); await p.press(`${fila} [data-u=nombre]`, 'Tab'); await p.waitForTimeout(200);
  await p.fill(`${fila} [data-u=usuario]`, 'juanp'); await p.press(`${fila} [data-u=usuario]`, 'Tab'); await p.waitForTimeout(300);
  console.log('Usuario corto:', await p.textContent('#aviso'));
  await p.click(`${fila} .nueva-clave`); await p.waitForSelector('#dlg[open]'); await p.fill('#fNueva [name=nueva]', 'abc123');
  await foto('8c-nueva-clave', false); await p.click('#fNueva .primario'); await p.waitForTimeout(300);
  console.log('Nueva clave:', await p.textContent('#aviso'));
  await p.uncheck(`${fila} [data-u=activo]`); await p.waitForTimeout(300);
  console.log('Usuarios:', (await p.$$eval('#usuarios tbody tr', l => l.map(tr => [...tr.querySelectorAll('input,select,td')].map(x => x.type === 'checkbox' ? (x.checked ? 'activo' : 'inactivo') : (x.value ?? '')).filter(Boolean).join('/')))).join(' | '));
  await foto('8-catalogos');
  await p.click('#menuBtn'); await p.click('#miClave'); await p.waitForSelector('#dlg[open]'); await foto('8b-clave', false);
  await p.click('#fClave [value=no]');

  await p.setViewportSize({ width: 390, height: 844 });
  await p.goto(BASE + '#inicio'); await p.waitForSelector('.kpis'); await p.click('.kpi.k-visados');
  await foto('9-cel-inicio');
  await p.click('.vcard >> nth=0'); await p.waitForSelector('.detalle'); await foto('9b-cel-detalle');
  await p.goto(BASE + '#inicio'); await p.waitForSelector('.kpis');
  await nuevo(); await foto('10-cel-nuevo');
  // Enter pasa al campo siguiente
  await p.focus('[name=fletero]');
  const orden = [];
  for (let k = 0; k < 4; k++) { await p.keyboard.press('Enter'); orden.push(await p.evaluate(() => document.activeElement.name || document.activeElement.closest('[data-campo]')?.dataset.campo || document.activeElement.tagName)); }
  console.log('Enter recorre:', orden.join(' → '));

  console.log('Errores:', errores.length ? errores : 'ninguno');
  await b.close();
})().catch(e => { console.error(e); process.exit(1); });
