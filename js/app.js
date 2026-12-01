import { Datos, DEMO } from './datos.js';
import { SEMILLA } from './semilla.js';
import { cruzar, leerPlanillaHR, ESTADOS, LIMITE_HS } from './cruce.js';
import { importarHistorico } from './importar.js';
import { hoy, fechaAr, sumarDias, dias, norm, id as nuevoId } from './util.js';

// ───────────── estado ─────────────
const S = {
  yo: null, cat: null, cargas: [], recs: [], usuarios: [],
  desde: sumarDias(hoy(), -120),           // período que se baja de la base
  filtro: { desde: sumarDias(hoy(), -30), hasta: '', fletero: '', estado: '', texto: '' },
  cruce: { porCarga: {}, sobrantes: [], hasta: '' },
  editando: null,
};
let bajas = [];

const $ = s => document.querySelector(s);
const h = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const esAdmin = () => S.yo?.rol === 'admin';
const nombreDe = (lista, i) => (S.cat?.[lista] || []).find(x => x.id === i)?.nombre || '';
const nombres = (lista, ids) => (ids || []).map(i => nombreDe(lista, i)).filter(Boolean).join(' + ');
const activos = lista => (S.cat?.[lista] || []).filter(x => !x.oculto).sort((a, b) => a.nombre.localeCompare(b.nombre));
const plata = n => n == null ? '' : '$ ' + Math.round(n).toLocaleString('es-AR');

function aviso(txt, malo) {
  const a = $('#aviso');
  a.textContent = txt; a.className = 'ver' + (malo ? ' malo' : '');
  clearTimeout(aviso.t); aviso.t = setTimeout(() => (a.className = ''), 3500);
}

// Se puede editar: el administrador siempre; el encargado, lo suyo y hasta 2 días después.
const puedeEditar = c => esAdmin() || (c.usuario?.uid === S.yo?.uid && dias(c.fecha, hoy()) <= 2);

// ───────────── arranque ─────────────
if (DEMO) $('#demo').hidden = false;

Datos.alEntrar(u => {
  bajas.forEach(f => f()); bajas = [];
  S.yo = u;
  if (!u) return pantallaEntrar();
  if (!u.rol) return pantallaSinPermiso();
  $('#barra').hidden = false;
  $('#quien').innerHTML = `${h(u.nombre)} <button class="link" id="salir">Salir</button>`;
  $('#salir').onclick = () => Datos.salir();
  suscribir();
  armarMenu();
  ir();
});

function suscribir() {
  bajas.forEach(f => f());
  const err = e => aviso('Error con la base: ' + e.message, true);
  bajas = [
    Datos.escucharCatalogos(c => { S.cat = c || SEMILLA; if (!c && esAdmin()) Datos.guardarCatalogos(SEMILLA); recalcular(); }),
    Datos.escucharCargas(S.desde, l => { S.cargas = l; recalcular(); }, err),
    Datos.escucharRecepciones(sumarDias(S.desde, -5), l => { S.recs = l; recalcular(); }, err),
  ];
  if (esAdmin()) bajas.push(Datos.escucharUsuarios(l => { S.usuarios = l; usuariosLista(); }));
}

function recalcular() {
  if (!S.cat) return;
  S.cruce = cruzar(S.cargas, S.recs, S.cat, hoy());
  // En el formulario no se redibuja todo (se perdería lo que se está escribiendo).
  if (ruta() === 'nueva' && $('#fCarga')) listaDelDia();
  else if (ruta() === 'ajustes' && $('#fUsuario')) usuariosLista();
  else ir();
}

// ───────────── menú y rutas ─────────────
const RUTAS = {
  nueva: { txt: '➕ Cargar', fn: pantallaNueva },
  cargas: { txt: '📋 Cargas', fn: pantallaCargas },
  hr: { txt: '📥 HR recibidas', fn: pantallaHR, admin: true },
  resumen: { txt: '📊 Resumen', fn: pantallaResumen, admin: true },
  ajustes: { txt: '⚙️ Catálogos', fn: pantallaAjustes, admin: true },
};
const ruta = () => (location.hash.slice(1).split('?')[0] || 'nueva');
window.addEventListener('hashchange', () => { if (S.yo?.rol) { armarMenu(); ir(); } });

function armarMenu() {
  $('#menu').innerHTML = Object.entries(RUTAS).filter(([, r]) => !r.admin || esAdmin())
    .map(([k, r]) => `<a href="#${k}" class="${ruta() === k ? 'activo' : ''}">${r.txt}</a>`).join('');
}
function ir() {
  if (!S.cat || !S.yo?.rol) return;
  const r = RUTAS[ruta()];
  (r && (!r.admin || esAdmin()) ? r.fn : pantallaNueva)();
}

// ───────────── entrar ─────────────
function pantallaEntrar() {
  $('#barra').hidden = true;
  $('#app').innerHTML = `
  <form class="tarjeta entrar" id="fEntrar">
    <h1>🚚 Cargas diarias</h1>
    <label>Mail <input type="email" name="mail" autocomplete="username" required></label>
    <label>Contraseña <input type="password" name="clave" autocomplete="current-password" required></label>
    <button class="primario">Entrar</button>
    <button type="button" class="link" id="olvide">Me olvidé la contraseña</button>
  </form>`;
  $('#fEntrar').onsubmit = async e => {
    e.preventDefault();
    const f = new FormData(e.target);
    try { await Datos.entrar(f.get('mail').trim(), f.get('clave')); }
    catch (er) { aviso('No se pudo entrar: revisa el mail y la contraseña.', true); }
  };
  $('#olvide').onclick = async () => {
    const mail = $('#fEntrar [name=mail]').value.trim();
    if (!mail) return aviso('Escribe tu mail primero.', true);
    try { await Datos.olvideClave(mail); aviso('Te mandamos un mail para cambiar la contraseña.'); }
    catch (er) { aviso('No se pudo mandar el mail.', true); }
  };
}

function pantallaSinPermiso() {
  $('#barra').hidden = true;
  $('#app').innerHTML = `<div class="tarjeta entrar"><h1>Falta tu permiso</h1>
    <p>Entraste como <b>${h(S.yo.email)}</b>, pero tu usuario todavía no está habilitado.
    Pásale este código al administrador:</p><p class="codigo">${h(S.yo.uid)}</p>
    <button class="primario" id="salir2">Salir</button></div>`;
  $('#salir2').onclick = () => Datos.salir();
}

// ───────────── nueva carga ─────────────
function chips(nombre, lista, elegidos) {
  return `<div class="chips" data-campo="${nombre}">` + lista.map(x =>
    `<button type="button" class="chip ${elegidos.includes(x.id) ? 'si' : ''}" data-id="${h(x.id)}" aria-pressed="${elegidos.includes(x.id)}">${h(x.nombre)}</button>`
  ).join('') + '</div>';
}

function pantallaNueva() {
  const q = new URLSearchParams(location.hash.split('?')[1] || '');
  const ed = q.get('id') ? S.cargas.find(c => c.id === q.get('id')) : null;
  if (q.get('id') && !ed) { location.hash = 'nueva'; return; }
  S.editando = ed || null;
  const c = ed || { fecha: hoy(), origenes: [], destinos: [] };
  const fleteros = activos('fleteros');
  if (ed?.fletero && !fleteros.some(f => f.id === ed.fletero)) fleteros.push(S.cat.fleteros.find(f => f.id === ed.fletero));

  $('#app').innerHTML = `
  <form class="tarjeta" id="fCarga" autocomplete="off">
    <h2>${ed ? 'Editar carga' : 'Nueva carga'}</h2>
    <div class="fila2">
      <label>Fecha <input type="date" name="fecha" value="${h(c.fecha)}" max="${sumarDias(hoy(), 1)}" required></label>
      <label>Fletero
        <select name="fletero" required><option value="">Elegir…</option>
          ${fleteros.map(f => `<option value="${h(f.id)}" ${c.fletero === f.id ? 'selected' : ''}>${h(f.nombre)}</option>`).join('')}
        </select></label>
    </div>
    <fieldset><legend>Origen <small>(puedes marcar varios)</small></legend>${chips('origenes', activos('origenes'), c.origenes || [])}</fieldset>
    <label>N° de embarque / HM <small>(si lo tienes; varios separados por espacio)</small>
      <input name="embarque" inputmode="text" value="${h(c.embarque || '')}" placeholder="ej. 5530"></label>
    <fieldset><legend>Destino</legend>${chips('destinos', activos('destinos'), c.destinos || [])}
      <label class="check"><input type="checkbox" name="directo" ${c.directo ? 'checked' : ''}> Entrega directa al cliente</label>
    </fieldset>
    <label>Aclaración <textarea name="aclaracion" rows="2" placeholder="pallets, posiciones, compartido, etc.">${h(c.aclaracion || '')}</textarea></label>
    <div class="botones">
      <button class="primario">${ed ? 'Guardar cambios' : 'Guardar carga'}</button>
      ${ed ? '<a class="boton" href="#cargas">Cancelar</a>' : '<button type="button" id="nada" class="boton">No se cargó nada este día</button>'}
    </div>
  </form>
  <section class="tarjeta" id="delDia"></section>`;

  $('#fCarga').addEventListener('click', e => {
    const b = e.target.closest('.chip'); if (!b) return;
    b.classList.toggle('si'); b.setAttribute('aria-pressed', b.classList.contains('si'));
  });
  $('#fCarga [name=fecha]').onchange = listaDelDia;
  $('#fCarga').onsubmit = async e => {
    e.preventDefault();
    const f = e.target;
    const elegidos = campo => [...f.querySelectorAll(`[data-campo=${campo}] .chip.si`)].map(b => b.dataset.id);
    const carga = {
      fecha: f.fecha.value, fletero: f.fletero.value,
      origenes: elegidos('origenes'), destinos: elegidos('destinos'),
      embarque: f.embarque.value.trim(), directo: f.directo.checked,
      aclaracion: f.aclaracion.value.trim(), sinCarga: false,
    };
    if (!carga.origenes.length) return aviso('Marca al menos un origen.', true);
    if (!carga.destinos.length) return aviso('Marca al menos un destino.', true);
    if (ed) carga.id = ed.id;
    const btn = f.querySelector('.primario'); btn.disabled = true;
    try {
      await Datos.guardarCarga(carga, S.yo);
      aviso(ed ? 'Cambios guardados ✔' : 'Carga guardada ✔');
      if (ed) location.hash = 'cargas';
      else { f.reset(); f.fecha.value = carga.fecha; f.querySelectorAll('.chip.si').forEach(b => b.classList.remove('si')); }
    } catch (er) { aviso('No se pudo guardar: ' + er.message, true); }
    btn.disabled = false;
  };
  const nada = $('#nada');
  if (nada) nada.onclick = async () => {
    const fecha = $('#fCarga [name=fecha]').value;
    if (S.cargas.some(c => c.fecha === fecha && !c.sinCarga)) return aviso('Ese día ya tiene cargas.', true);
    if (S.cargas.some(c => c.fecha === fecha && c.sinCarga)) return aviso('Ya está marcado.', true);
    try { await Datos.guardarCarga({ fecha, sinCarga: true, origenes: [], destinos: [] }, S.yo); aviso('Marcado: no se cargó nada el ' + fechaAr(fecha)); }
    catch (er) { aviso('No se pudo guardar: ' + er.message, true); }
  };
  listaDelDia();
}

function listaDelDia() {
  const box = $('#delDia'); if (!box) return;
  const fecha = $('#fCarga [name=fecha]')?.value || hoy();
  const l = S.cargas.filter(c => c.fecha === fecha).sort((a, b) => (a.creada || 0) - (b.creada || 0));
  box.innerHTML = `<h3>Cargas del ${fechaAr(fecha)} (${l.filter(c => !c.sinCarga).length})</h3>` +
    (l.length ? tabla(l, true) : '<p class="vacio">Todavía no hay nada cargado ese día.</p>');
}

// ───────────── listado ─────────────
function textoCarga(c) {
  return norm([nombreDe('fleteros', c.fletero), nombres('origenes', c.origenes), nombres('destinos', c.destinos), c.embarque, c.aclaracion, c.usuario?.nombre].join(' '));
}

function filtrar() {
  const F = S.filtro;
  return S.cargas.filter(c =>
    (!F.desde || c.fecha >= F.desde) && (!F.hasta || c.fecha <= F.hasta) &&
    (!F.fletero || c.fletero === F.fletero) &&
    (!F.estado || S.cruce.porCarga[c.id]?.estado === F.estado) &&
    (!F.texto || textoCarga(c).includes(norm(F.texto)))
  ).sort((a, b) => b.fecha.localeCompare(a.fecha) || (b.creada || 0) - (a.creada || 0));
}

function celdaEstado(c) {
  const p = S.cruce.porCarga[c.id] || {};
  const e = ESTADOS[p.estado] || { ico: '', txt: '' };
  let det = '';
  if (p.recepciones?.length) {
    det = p.recepciones.map(r => `HR ${h(r.embarque)} · ${fechaAr(r.fecha)}`).join('<br>') +
      (p.dias > 0 ? ` · ${p.dias} día${p.dias > 1 ? 's' : ''}` : '') +
      (p.via === 'fletero' ? ' <span class="nota" title="Cruzado por fletero y fecha (sin N° de embarque)">≈</span>' : '') +
      (p.otroFletero ? '<br><span class="alerta">La HR dice otro fletero</span>' : '');
  } else if (['demorado', 'sinrecepcion'].includes(p.estado)) {
    det = `${p.dias} día${p.dias === 1 ? '' : 's'} sin recepción`;
  }
  return `<span class="estado e-${p.estado}">${e.ico} ${e.txt}</span>${det ? `<small class="det">${det}</small>` : ''}`;
}

function tabla(lista, corta) {
  return `<div class="tabla"><table><thead><tr>
    ${corta ? '' : '<th>Fecha</th>'}<th>Fletero</th><th>Origen</th><th>Destino</th><th>Embarque</th><th>Aclaración</th><th>Visado</th>${corta ? '' : '<th>Cargó</th>'}<th></th>
  </tr></thead><tbody>` + lista.map(c => c.sinCarga ? `<tr class="sincarga">
      ${corta ? '' : `<td data-t="Fecha">${fechaAr(c.fecha)}</td>`}<td colspan="6">No se cargó nada</td>${corta ? '' : `<td data-t="Cargó">${h(c.usuario?.nombre)}</td>`}
      <td>${puedeEditar(c) ? `<button class="link borrar" data-id="${h(c.id)}">Borrar</button>` : ''}</td></tr>` : `<tr>
      ${corta ? '' : `<td data-t="Fecha">${fechaAr(c.fecha)}</td>`}
      <td data-t="Fletero"><b>${h(nombreDe('fleteros', c.fletero) || '—')}</b></td>
      <td data-t="Origen">${h(nombres('origenes', c.origenes))}</td>
      <td data-t="Destino">${h(nombres('destinos', c.destinos))}${c.directo ? ' <span class="tag">directo</span>' : ''}</td>
      <td data-t="Embarque">${h(c.embarque)}</td>
      <td data-t="Aclaración" class="acl">${h(c.aclaracion)}</td>
      <td data-t="Visado">${celdaEstado(c)}</td>
      ${corta ? '' : `<td data-t="Cargó">${h(c.usuario?.nombre)}</td>`}
      <td class="acciones">${puedeEditar(c) ? `<a class="link" href="#nueva?id=${encodeURIComponent(c.id)}">Editar</a> <button class="link borrar" data-id="${h(c.id)}">Borrar</button>` : ''}</td>
    </tr>`).join('') + '</tbody></table></div>';
}

document.addEventListener('click', async e => {
  const b = e.target.closest('.borrar'); if (!b) return;
  if (!confirm('¿Borrar esta carga?')) return;
  try { await Datos.borrarCarga(b.dataset.id); aviso('Borrada.'); } catch (er) { aviso('No se pudo borrar: ' + er.message, true); }
});

function pantallaCargas() {
  const F = S.filtro;
  const lista = filtrar();
  const cuenta = {};
  S.cargas.filter(c => (!F.desde || c.fecha >= F.desde) && (!F.hasta || c.fecha <= F.hasta))
    .forEach(c => { const e = S.cruce.porCarga[c.id]?.estado; cuenta[e] = (cuenta[e] || 0) + 1; });
  const foco = document.activeElement?.name;
  $('#app').innerHTML = `
  <section class="tarjeta">
    <div class="titulo"><h2>Cargas</h2><button class="boton" id="excel">⬇️ Exportar a Excel</button></div>
    <form class="filtros" id="fFiltro">
      <label>Desde <input type="date" name="desde" value="${h(F.desde)}"></label>
      <label>Hasta <input type="date" name="hasta" value="${h(F.hasta)}"></label>
      <label>Fletero <select name="fletero"><option value="">Todos</option>
        ${activos('fleteros').map(f => `<option value="${h(f.id)}" ${F.fletero === f.id ? 'selected' : ''}>${h(f.nombre)}</option>`).join('')}</select></label>
      <label>Buscar <input type="search" name="texto" value="${h(F.texto)}" placeholder="embarque, cliente…"></label>
    </form>
    <div class="estados">
      <button class="chip ${!F.estado ? 'si' : ''}" data-e="">Todas</button>
      ${Object.entries(ESTADOS).sort((a, b) => a[1].orden - b[1].orden).filter(([k]) => cuenta[k])
        .map(([k, e]) => `<button class="chip ${F.estado === k ? 'si' : ''}" data-e="${k}">${e.ico} ${e.txt} <b>${cuenta[k]}</b></button>`).join('')}
    </div>
    <p class="info">${S.cruce.hasta ? `Planilla de HR cargada hasta el <b>${fechaAr(S.cruce.hasta)}</b>.` : 'Todavía no se subió ninguna planilla de HR.'}
      Visado = recibida en ADA en ${LIMITE_HS} hs o menos.</p>
    ${lista.length ? tabla(lista) : '<p class="vacio">No hay cargas con esos filtros.</p>'}
  </section>`;
  const fF = $('#fFiltro');
  fF.oninput = () => {
    const d = Object.fromEntries(new FormData(fF));
    Object.assign(S.filtro, d);
    if (d.desde && d.desde < S.desde) { S.desde = d.desde; suscribir(); return; }
    pantallaCargas();
  };
  if (foco) { const el = fF.querySelector(`[name=${foco}]`); if (el) { el.focus(); if (el.type === 'search') el.setSelectionRange(99, 99); } }
  document.querySelectorAll('.estados .chip').forEach(b => (b.onclick = () => { S.filtro.estado = b.dataset.e; pantallaCargas(); }));
  $('#excel').onclick = () => exportar(lista);
}

function exportar(lista) {
  if (!window.XLSX) return aviso('Falta la librería de Excel (¿sin internet?).', true);
  const filas = [...lista].reverse().map(c => {
    const p = S.cruce.porCarga[c.id] || {};
    return {
      FECHA: new Date(c.fecha + 'T12:00:00'),
      FLETERO: c.sinCarga ? 'NO SE CARGO NADA' : nombreDe('fleteros', c.fletero),
      ORIGEN: nombres('origenes', c.origenes),
      DESTINO: nombres('destinos', c.destinos) + (c.directo ? ' (DIRECTO)' : ''),
      'N° EMBARQUE': c.embarque || '',
      ACLARACION: c.aclaracion || '',
      VISADO: ESTADOS[p.estado]?.txt || '',
      'HR RECIBIDA': (p.recepciones || []).map(r => r.embarque).join(' / '),
      'FECHA RECEP.': p.recepciones?.length ? new Date(p.recepciones[0].fecha + 'T12:00:00') : '',
      'DÍAS': p.recepciones?.length ? p.dias : '',
      'CARGÓ': c.usuario?.nombre || '',
    };
  });
  const ws = XLSX.utils.json_to_sheet(filas, { cellDates: true, dateNF: 'dd/mm/yyyy' });
  ws['!cols'] = [12, 20, 30, 30, 14, 40, 18, 16, 12, 6, 14].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Cargas');
  const sob = S.cruce.sobrantes.map(r => ({ 'FECHA RECEP.': new Date(r.fecha + 'T12:00:00'), 'N° EMBARQUE': r.embarque, FLETERO: r.fletero, VALOR: r.valor, REMITOS: r.remitos }));
  if (sob.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sob, { cellDates: true, dateNF: 'dd/mm/yyyy' }), 'HR sin carga');
  XLSX.writeFile(wb, `CARGAS_DIARIAS_${hoy()}.xlsx`);
}

// ───────────── HR recibidas ─────────────
function leerExcel(archivo) {
  return new Promise((ok, mal) => {
    if (!window.XLSX) return mal(new Error('Falta la librería de Excel (¿sin internet?)'));
    const fr = new FileReader();
    fr.onload = () => { try { ok(XLSX.read(fr.result, { type: 'array', cellDates: true })); } catch (e) { mal(e); } };
    fr.onerror = () => mal(fr.error);
    fr.readAsArrayBuffer(archivo);
  });
}
const filasDe = (wb, nombre) => XLSX.utils.sheet_to_json(wb.Sheets[nombre] || wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true });

function pantallaHR() {
  const sob = [...S.cruce.sobrantes].sort((a, b) => b.fecha.localeCompare(a.fecha));
  const ultimas = [...S.recs].sort((a, b) => b.fecha.localeCompare(a.fecha)).slice(0, 15);
  $('#app').innerHTML = `
  <section class="tarjeta">
    <h2>Subir planilla de HR recibidas</h2>
    <p>Arrastra acá el Excel que sale del sistema (<i>Planilla_HR_recibidas_….xlsx</i>), o tócalo para elegirlo.
      Se puede subir las veces que quieras: lo repetido se actualiza, no se duplica.</p>
    <label class="soltar" id="soltar"><input type="file" accept=".xlsx,.xls" id="archHR" hidden>📥 Elegir o soltar el Excel</label>
    <p class="info">${S.cruce.hasta ? `Recepciones cargadas: <b>${S.recs.length}</b>, la última del <b>${fechaAr(S.cruce.hasta)}</b>.` : 'Todavía no hay recepciones cargadas.'}</p>
  </section>
  <section class="tarjeta">
    <h2>⚠️ HR recibidas sin carga registrada (${sob.length})</h2>
    <p class="info">Llegaron a ADA pero ningún encargado las cargó (o se cargaron con otro fletero o fecha).</p>
    ${sob.length ? tablaRecs(sob) : '<p class="vacio">Ninguna. Todo lo recibido tiene su carga. 👍</p>'}
  </section>
  <section class="tarjeta"><h3>Últimas recepciones</h3>${ultimas.length ? tablaRecs(ultimas) : '<p class="vacio">—</p>'}</section>`;
  const subir = async archivo => {
    try {
      const wb = await leerExcel(archivo);
      const lista = leerPlanillaHR(filasDe(wb, 'Planilla'));
      if (!lista.length) return aviso('No encontré recepciones en ese Excel.', true);
      const nuevas = lista.filter(r => !S.recs.some(x => x.id === r.id)).length;
      await Datos.guardarRecepciones(lista);
      aviso(`Listo: ${lista.length} recepciones (${nuevas} nuevas).`);
    } catch (e) { aviso('No se pudo leer: ' + e.message, true); }
  };
  $('#archHR').onchange = e => e.target.files[0] && subir(e.target.files[0]);
  const z = $('#soltar');
  z.ondragover = e => { e.preventDefault(); z.classList.add('encima'); };
  z.ondragleave = () => z.classList.remove('encima');
  z.ondrop = e => { e.preventDefault(); z.classList.remove('encima'); e.dataTransfer.files[0] && subir(e.dataTransfer.files[0]); };
}

function tablaRecs(l) {
  return `<div class="tabla"><table><thead><tr><th>Fecha recep.</th><th>N° embarque</th><th>Fletero</th><th>Valor</th><th>Remitos</th></tr></thead><tbody>` +
    l.map(r => `<tr><td data-t="Fecha">${fechaAr(r.fecha)}</td><td data-t="Embarque">${h(r.embarque)}</td><td data-t="Fletero">${h(r.fletero)}</td>
      <td data-t="Valor" class="num">${plata(r.valor)}</td><td data-t="Remitos" class="num">${h(r.remitos ?? '')}</td></tr>`).join('') + '</tbody></table></div>';
}

// ───────────── resumen ─────────────
function pantallaResumen() {
  const meses = {};
  const porFl = {};
  for (const c of S.cargas) {
    if (c.sinCarga) continue;
    const m = c.fecha.slice(0, 7), e = S.cruce.porCarga[c.id]?.estado;
    const k = c.fletero || '?';
    (porFl[k] ||= { total: 0, meses: {}, visado: 0, demora: 0, falta: 0 });
    porFl[k].total++; porFl[k].meses[m] = (porFl[k].meses[m] || 0) + 1;
    if (e === 'visado') porFl[k].visado++;
    if (e === 'demora') porFl[k].demora++;
    if (e === 'demorado' || e === 'sinrecepcion') porFl[k].falta++;
    meses[m] = (meses[m] || 0) + 1;
  }
  const ms = Object.keys(meses).sort().slice(-6);
  const mes = m => ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'][+m.slice(5) - 1] + ' ' + m.slice(2, 4);
  const filas = Object.entries(porFl).sort((a, b) => b[1].total - a[1].total);
  $('#app').innerHTML = `
  <section class="tarjeta">
    <h2>Cargas por fletero</h2>
    <p class="info">Últimos ${ms.length} meses cargados en la app (desde ${fechaAr(S.desde)}).</p>
    <div class="tabla"><table class="resumen"><thead><tr><th>Fletero</th>${ms.map(m => `<th class="num">${mes(m)}</th>`).join('')}
      <th class="num">Total</th><th class="num">✅ en 24 hs</th><th class="num">🟠 con demora</th><th class="num">⚠️❌ sin recep.</th></tr></thead><tbody>
      ${filas.map(([k, v]) => `<tr><td><b>${h(nombreDe('fleteros', k) || 'Sin fletero')}</b></td>${ms.map(m => `<td class="num">${v.meses[m] || ''}</td>`).join('')}
        <td class="num"><b>${v.total}</b></td><td class="num">${v.visado || ''}</td><td class="num">${v.demora || ''}</td><td class="num">${v.falta ? `<span class="alerta">${v.falta}</span>` : ''}</td></tr>`).join('')}
      <tr class="total"><td>Total</td>${ms.map(m => `<td class="num">${meses[m]}</td>`).join('')}<td class="num">${filas.reduce((s, [, v]) => s + v.total, 0)}</td><td></td><td></td><td></td></tr>
    </tbody></table></div>
  </section>`;
}

// ───────────── catálogos, usuarios, importación ─────────────
function pantallaAjustes() {
  const cat = JSON.parse(JSON.stringify(S.cat));
  const lista = (k, titulo, extra) => `
    <details class="tarjeta" ${k === 'fleteros' ? 'open' : ''}><summary><h2>${titulo} (${cat[k].filter(x => !x.oculto).length})</h2></summary>
    <div class="tabla"><table class="editable" data-k="${k}"><thead><tr><th>Nombre</th><th>${k === 'fleteros' ? 'Otros nombres (como aparece en la planilla de HR), separados por coma' : 'Palabras para reconocerlo al importar'}</th>${extra ? '<th>Se cruza con HR</th>' : ''}<th>Oculto</th></tr></thead><tbody>
    ${cat[k].map((x, i) => `<tr data-i="${i}"><td><input data-c="nombre" value="${h(x.nombre)}"></td>
      <td><input data-c="${k === 'fleteros' ? 'alias' : 'claves'}" value="${h((x.alias || x.claves || []).join(', '))}"></td>
      ${extra ? `<td class="centro"><input type="checkbox" data-c="cruza" ${x.cruza !== false ? 'checked' : ''}></td>` : ''}
      <td class="centro"><input type="checkbox" data-c="oculto" ${x.oculto ? 'checked' : ''}></td></tr>`).join('')}
    </tbody></table></div>
    <button class="boton agregar" data-k="${k}">+ Agregar</button></details>`;
  $('#app').innerHTML = `
  <div class="titulo"><h2>Catálogos</h2><button class="primario" id="guardarCat">Guardar catálogos</button></div>
  <p class="info">Para sacar algo de las listas márcalo como <b>oculto</b> (no se borra porque lo usan cargas viejas).</p>
  ${lista('fleteros', '🚚 Fleteros')}${lista('origenes', '📍 Orígenes')}${lista('destinos', '🏁 Destinos', true)}
  <section class="tarjeta"><h2>👤 Usuarios</h2>
    <div id="usuarios"></div>
    <form id="fUsuario" class="filtros">
      <label>Nombre <input name="nombre" required placeholder="ej. Juan (depósito)"></label>
      <label>Mail <input name="mail" type="email" required></label>
      <label>Contraseña inicial <input name="clave" minlength="6" required></label>
      <label>Rol <select name="rol"><option value="encargado">Encargado</option><option value="admin">Administrador</option></select></label>
      <button class="primario">Crear usuario</button>
    </form>
  </section>
  <section class="tarjeta"><h2>📂 Importar la planilla vieja de cargas</h2>
    <p>Sube <i>CARGAS_DIARIAS.xlsx</i> para pasar el histórico a la app. Los nombres se pasan a los del catálogo;
      el texto original queda en la aclaración. Si la subes de nuevo, se reemplaza lo importado antes (no se duplica).</p>
    <label class="soltar"><input type="file" accept=".xlsx,.xls" id="archHist" hidden>📂 Elegir CARGAS_DIARIAS.xlsx</label>
    <div id="resImp"></div>
  </section>`;

  usuariosLista();
  const leer = () => {
    document.querySelectorAll('table.editable').forEach(t => {
      const k = t.dataset.k;
      t.querySelectorAll('tbody tr').forEach(tr => {
        const x = cat[k][+tr.dataset.i];
        tr.querySelectorAll('[data-c]').forEach(inp => {
          const c = inp.dataset.c;
          if (inp.type === 'checkbox') x[c] = inp.checked;
          else if (c === 'alias' || c === 'claves') x[c] = inp.value.split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
          else x[c] = inp.value.trim().toUpperCase();
        });
      });
      cat[k] = cat[k].filter(x => x.nombre);
    });
  };
  document.querySelectorAll('.agregar').forEach(b => (b.onclick = () => {
    leer();
    const k = b.dataset.k;
    cat[k].push({ id: nuevoId(), nombre: '', [k === 'fleteros' ? 'alias' : 'claves']: [], ...(k === 'destinos' ? { cruza: true } : {}) });
    const tb = document.querySelector(`table[data-k=${k}] tbody`);
    const i = cat[k].length - 1;
    tb.insertAdjacentHTML('beforeend', `<tr data-i="${i}"><td><input data-c="nombre"></td><td><input data-c="${k === 'fleteros' ? 'alias' : 'claves'}"></td>
      ${k === 'destinos' ? '<td class="centro"><input type="checkbox" data-c="cruza" checked></td>' : ''}<td class="centro"><input type="checkbox" data-c="oculto"></td></tr>`);
    tb.lastElementChild.querySelector('input').focus();
  }));
  $('#guardarCat').onclick = async () => {
    leer();
    try { await Datos.guardarCatalogos(cat); aviso('Catálogos guardados ✔'); } catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
  };
  $('#fUsuario').onsubmit = async e => {
    e.preventDefault();
    const f = new FormData(e.target);
    try {
      await Datos.crearUsuario(f.get('mail').trim(), f.get('clave'), f.get('nombre').trim(), f.get('rol'));
      aviso('Usuario creado. Pásale el mail y la contraseña.'); e.target.reset();
    } catch (er) { aviso('No se pudo crear: ' + er.message, true); }
  };
  $('#archHist').onchange = async e => {
    const a = e.target.files[0]; if (!a) return;
    try {
      const wb = await leerExcel(a);
      const { cargas, dudas } = importarHistorico(filasDe(wb), S.cat);
      if (!confirm(`Se van a importar ${cargas.length} cargas (del ${fechaAr(cargas[0]?.fecha)} al ${fechaAr(cargas.at(-1)?.fecha)}). ¿Seguir?`)) return;
      await Datos.importarCargas(cargas);
      const min = cargas.reduce((m, c) => (c.fecha < m ? c.fecha : m), S.desde);
      if (min < S.desde) { S.desde = min; S.filtro.desde = min; suscribir(); }
      $('#resImp').innerHTML = `<p>✔ ${cargas.length} cargas importadas.</p>` +
        (dudas.length ? `<p>Revisar a mano:</p><ul>${dudas.map(d => `<li>${h(d)}</li>`).join('')}</ul>` : '');
    } catch (er) { aviso('No se pudo importar: ' + er.message, true); }
  };
}

function usuariosLista() {
  const box = $('#usuarios'); if (!box) return;
  const us = [...S.usuarios].sort((a, b) => (a.nombre || '').localeCompare(b.nombre || ''));
  box.innerHTML = `<div class="tabla"><table><thead><tr><th>Nombre</th><th>Mail</th><th>Rol</th></tr></thead><tbody>
    ${us.map(u => `<tr><td>${h(u.nombre)}</td><td>${h(u.email)}</td><td>${u.rol === 'admin' ? 'Administrador' : 'Encargado'}</td></tr>`).join('')}</tbody></table></div>`;
}
