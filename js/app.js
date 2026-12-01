import { Datos, DEMO, deMail } from './datos.js';
import { SEMILLA, ZONAS, TIPOS, migrarCatalogo, VERSION_CAT } from './semilla.js';
import { cruzar, leerPlanillaHR, ESTADOS, LIMITE_HS } from './cruce.js';
import { hoy, fechaAr, sumarDias, dias, norm, id as nuevoId } from './util.js';

// ───────────── estado ─────────────
const S = {
  yo: null, cat: null, viajes: [], choferes: [], recs: [], usuarios: [],
  desde: sumarDias(hoy(), -60),            // período que se baja de la base (más los viajes abiertos)
  filtro: { desde: sumarDias(hoy(), -15), hasta: '', fletero: '', tipo: '', estado: '', texto: '' },
  cruce: { porCarga: {}, sobrantes: [], hasta: '' },
};
let bajas = [];
const cerrando = new Set();

const $ = s => document.querySelector(s);
const h = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const esAdmin = () => S.yo?.rol === 'admin';
const fletero = i => S.cat?.fleteros.find(x => x.id === i)?.nombre || '';
const chofer = i => S.choferes.find(x => x.id === i)?.nombre || '';
const lugar = i => S.cat?.lugares.find(x => x.id === i);
const lugares = ids => (ids || []).map(i => lugar(i)?.nombre).filter(Boolean).join(' + ');
const visibles = l => (l || []).filter(x => !x.oculto).sort((a, b) => a.nombre.localeCompare(b.nombre));
const plata = n => n == null ? '' : '$ ' + Math.round(n).toLocaleString('es-AR');
const ayer = () => sumarDias(hoy(), -1);

function aviso(txt, malo) {
  const a = $('#aviso');
  a.textContent = txt; a.className = 'ver' + (malo ? ' malo' : '');
  clearTimeout(aviso.t); aviso.t = setTimeout(() => (a.className = ''), 3500);
}

// Tramos de todos los viajes, en el formato que usa el cruce.
const claveTramo = (v, t) => v.id + ':' + t.id;
function tramosPlanos(viajes) {
  return viajes.flatMap(v => (v.tramos || []).map((t, n) => ({
    id: claveTramo(v, t), viaje: v, tramo: t, n, fecha: t.fecha, fletero: v.fletero,
    destinos: t.destinos, embarque: t.embarque, creada: (v.creada || 0) + n,
  })));
}
const estadoTramo = (v, t) => S.cruce.porCarga[claveTramo(v, t)] || {};

// Estado del viaje = el de su último tramo. Si el último tramo no va a ADA, está "en ruta".
function estadoViaje(v) {
  const t = v.tramos?.at(-1);
  if (!t) return 'enruta';
  const e = estadoTramo(v, t).estado;
  if (e === 'noaplica') return v.cerrado ? 'terminado' : 'enruta';
  if (v.cerrado && !['visado', 'demora'].includes(e)) return 'terminado';
  return e;
}
const EST_VIAJE = {
  ...ESTADOS,
  enruta: { txt: 'En ruta', ico: '🛣️', orden: 2.5 },
  terminado: { txt: 'Terminado', ico: '🏁', orden: 6 },
};

// ───────────── arranque ─────────────
if (DEMO) $('#demo').hidden = false;

Datos.alEntrar(u => {
  bajas.forEach(f => f()); bajas = [];
  S.yo = u;
  document.body.classList.toggle('fuera', !u?.rol);
  if (!u) return pantallaEntrar();
  if (!u.rol) return pantallaSinPermiso();
  $('#quien').textContent = u.nombre;
  $('#barra').hidden = false;
  armarMenu();
  suscribir();
});

function suscribir() {
  bajas.forEach(f => f());
  const err = e => aviso('Error con la base: ' + e.message, true);
  bajas = [
    Datos.escucharCatalogos(c => {
      S.cat = c ? migrarCatalogo(c) : SEMILLA;
      if ((!c || c.v !== VERSION_CAT) && esAdmin()) Datos.guardarCatalogos(S.cat);
      recalcular();
    }),
    Datos.escucharChoferes(l => { S.choferes = l; recalcular(); }, err),
    Datos.escucharViajes(S.desde, l => { S.viajes = l; recalcular(); }, err),
    Datos.escucharRecepciones(sumarDias(S.desde, -5), l => { S.recs = l; recalcular(); }, err),
  ];
  if (esAdmin()) bajas.push(Datos.escucharUsuarios(l => { S.usuarios = l; usuariosLista(); }));
}

function recalcular() {
  if (!S.cat) return;
  S.cruce = cruzar(tramosPlanos(S.viajes), S.recs, S.cat, hoy());
  autoCerrar();
  // En los formularios no se redibuja (se perdería lo que se está escribiendo).
  if (ruta() === 'viaje' && $('#fViaje')) return;
  if (ruta() === 'catalogos' && $('#fUsuario')) return usuariosLista();
  ir();
}

// Un viaje cuyo último tramo ya llegó a ADA queda terminado solo.
function autoCerrar() {
  for (const v of S.viajes) {
    if (v.cerrado || cerrando.has(v.id)) continue;
    const e = estadoTramo(v, v.tramos?.at(-1) || {}).estado;
    if (e === 'visado' || e === 'demora') {
      cerrando.add(v.id);
      Datos.guardarViaje({ id: v.id, cerrado: true }, S.yo).catch(() => cerrando.delete(v.id));
    }
  }
}

// ───────────── menú y rutas ─────────────
const RUTAS = {
  inicio: { txt: '🏠 Inicio', fn: pantallaInicio },
  viaje: { fn: pantallaViaje },
  viajes: { txt: '📋 Todos los viajes', fn: pantallaViajes },
  hr: { txt: '📥 HR recibidas', fn: pantallaHR, admin: true },
  resumen: { txt: '📊 Resumen', fn: pantallaResumen, admin: true },
  catalogos: { txt: '⚙️ Catálogos', fn: pantallaCatalogos, admin: true },
};
const ruta = () => (location.hash.slice(1).split('?')[0] || 'inicio');
const params = () => new URLSearchParams(location.hash.split('?')[1] || '');
window.addEventListener('hashchange', () => { cerrarMenu(); if (S.yo?.rol) { armarMenu(); ir(); scrollTo(0, 0); } });

function armarMenu() {
  $('#menuLista').innerHTML = Object.entries(RUTAS).filter(([, r]) => r.txt && (!r.admin || esAdmin()))
    .map(([k, r]) => `<a href="#${k}" class="${ruta() === k ? 'activo' : ''}">${r.txt}</a>`).join('') +
    `<hr><span class="yo">👤 ${h(S.yo.nombre)}</span><button id="salir">🚪 Salir</button>`;
  $('#salir').onclick = () => Datos.salir();
}
const cerrarMenu = () => { $('#menuLista').hidden = true; $('#menuBtn').setAttribute('aria-expanded', 'false'); };
$('#menuBtn').onclick = e => {
  e.stopPropagation();
  const l = $('#menuLista'); l.hidden = !l.hidden;
  $('#menuBtn').setAttribute('aria-expanded', String(!l.hidden));
};
document.addEventListener('click', e => { if (!e.target.closest('#menuLista')) cerrarMenu(); });

function ir() {
  if (!S.cat || !S.yo?.rol) return;
  const r = RUTAS[ruta()];
  (r && (!r.admin || esAdmin()) ? r.fn : pantallaInicio)();
}

// ───────────── entrar ─────────────
function pantallaEntrar() {
  $('#barra').hidden = true;
  $('#app').innerHTML = `
  <form class="login" id="fEntrar">
    <img src="img/ada.png" alt="ADA" class="logo">
    <h1>Gestión de Cargas</h1>
    <p>Ingresa con tu usuario</p>
    <input name="usuario" placeholder="Usuario" autocomplete="username" autocapitalize="none" required aria-label="Usuario">
    <input name="clave" type="password" placeholder="Contraseña" autocomplete="current-password" required aria-label="Contraseña">
    <button class="primario">Entrar</button>
    <small>🔒 La sesión se cierra al cerrar la ventana</small>
  </form>`;
  $('#fEntrar').onsubmit = async e => {
    e.preventDefault();
    const f = new FormData(e.target), b = e.target.querySelector('button');
    b.disabled = true;
    try { await Datos.entrar(f.get('usuario').trim(), f.get('clave')); }
    catch (er) { aviso('Usuario o contraseña incorrectos.', true); }
    b.disabled = false;
  };
}

function pantallaSinPermiso() {
  $('#barra').hidden = true;
  $('#app').innerHTML = `<div class="login"><img src="img/ada.png" alt="ADA" class="logo"><h1>Falta tu permiso</h1>
    <p>Entraste como <b>${h(deMail(S.yo.email))}</b>, pero tu usuario todavía no está habilitado. Pásale este código al administrador:</p>
    <p class="codigo">${h(S.yo.uid)}</p><button class="primario" id="salir2">Salir</button></div>`;
  $('#salir2').onclick = () => Datos.salir();
}

// ───────────── inicio ─────────────
function tarjetaViaje(v) {
  const e = estadoViaje(v), E = EST_VIAJE[e] || {};
  const tramos = (v.tramos || []).map((t, n) => {
    const p = estadoTramo(v, t);
    const vis = p.estado && !['noaplica'].includes(p.estado);
    return `<li><span class="tf">${fechaAr(t.fecha).slice(0, 5)}</span>
      <span class="tr">${h(lugares(t.origenes))} → <b>${h(lugares(t.destinos))}</b>${t.embarque ? ` <span class="tag">N° ${h(t.embarque)}</span>` : ''}
      ${t.aclaracion ? `<small class="det">${h(t.aclaracion)}</small>` : ''}</span>
      ${vis ? `<span class="estado e-${p.estado}">${ESTADOS[p.estado].ico} ${ESTADOS[p.estado].txt}</span>` : ''}</li>`;
  }).join('');
  const abierto = !v.cerrado;
  return `<article class="viaje">
    <header><div><b>${h(fletero(v.fletero))}</b>${v.chofer ? ` · ${h(chofer(v.chofer))}` : ''}
      <span class="tag t-${v.tipo}">${h(TIPOS[v.tipo]?.corto || '')}</span></div>
      <span class="estado e-${e}">${E.ico} ${E.txt}</span></header>
    <ol class="tramos">${tramos}</ol>
    <footer>
      ${abierto ? `<a class="boton chico" href="#viaje?sigue=${encodeURIComponent(v.id)}">➕ Sigue viaje</a>` : ''}
      <a class="link" href="#viaje?id=${encodeURIComponent(v.id)}">Editar</a>
      ${abierto ? `<button class="link terminar" data-id="${h(v.id)}">Terminar viaje</button>` : ''}
    </footer></article>`;
}

function pantallaInicio() {
  const abiertos = S.viajes.filter(v => !v.cerrado);
  const faltan = abiertos.filter(v => ['pendiente', 'demorado', 'sinrecepcion', 'sindatos'].includes(estadoViaje(v)))
    .sort((a, b) => EST_VIAJE[estadoViaje(a)].orden - EST_VIAJE[estadoViaje(b)].orden || a.ultima.localeCompare(b.ultima));
  const enRuta = abiertos.filter(v => estadoViaje(v) === 'enruta').sort((a, b) => a.ultima.localeCompare(b.ultima));
  const deAyer = S.viajes.filter(v => (v.tramos || []).some(t => t.fecha === ayer()));
  const sec = (titulo, l, vacio) => `<section class="bloque"><h2>${titulo} <span class="cuenta">${l.length}</span></h2>
    ${l.length ? `<div class="grilla">${l.map(tarjetaViaje).join('')}</div>` : `<p class="vacio">${vacio}</p>`}</section>`;
  $('#app').innerHTML = `
  <div class="titulo"><h1>Inicio</h1><a class="primario grande" href="#viaje">➕ Nuevo viaje</a></div>
  ${S.cruce.hasta ? `<p class="info">Planilla de HR recibidas cargada hasta el <b>${fechaAr(S.cruce.hasta)}</b>.</p>` : ''}
  ${sec('⏳ Faltan llegar a ADA', faltan, 'Nada pendiente de llegar.')}
  ${sec('🛣️ En ruta (sin carga de vuelta todavía)', enRuta, 'Ningún viaje en ruta.')}
  ${sec(`📅 Movimientos de ayer (${fechaAr(ayer())})`, deAyer, 'Ayer no se registró nada.')}`;
}

document.addEventListener('click', async e => {
  const t = e.target.closest('.terminar');
  if (t) {
    if (!confirm('¿Terminar este viaje? (por ejemplo, volvió vacío o no viene a ADA)')) return;
    try { await Datos.guardarViaje({ id: t.dataset.id, cerrado: true }, S.yo); aviso('Viaje terminado.'); }
    catch (er) { aviso('No se pudo: ' + er.message, true); }
  }
});

// ───────────── nuevo viaje / editar / sigue viaje ─────────────
function chipsLugares(campo, elegidos) {
  const l = visibles(S.cat.lugares);
  return ZONAS.map(z => {
    const de = l.filter(x => (x.zona || 'otro') === z.id || (z.id === 'otro' && !ZONAS.some(q => q.id === x.zona)));
    if (!de.length) return '';
    return `<div class="zona"><small>${z.nombre}</small><div class="chips" data-campo="${campo}">` + de.map(x =>
      `<button type="button" class="chip ${elegidos.includes(x.id) ? 'si' : ''}" data-id="${h(x.id)}" aria-pressed="${elegidos.includes(x.id)}">${h(x.nombre)}</button>`
    ).join('') + '</div></div>';
  }).join('');
}

function htmlTramo(t, n, total) {
  // Los tramos anteriores quedan plegados (se abren tocando el título); el último, abierto.
  const resumen = `${fechaAr(t.fecha).slice(0, 5)} · ${lugares(t.origenes) || '¿origen?'} → ${lugares(t.destinos) || '¿destino?'}`;
  return `<details class="tramo" data-tid="${h(t.id)}" ${n === total - 1 ? 'open' : ''}>
    <summary><b>Tramo ${n + 1}</b>${n ? ' · sigue viaje' : ''} <span class="res">${h(resumen)}</span></summary>
    ${total > 1 ? '<button type="button" class="link quitar">Quitar tramo</button>' : ''}
    <label>Fecha de carga <input type="date" name="fecha" value="${h(t.fecha)}" max="${sumarDias(hoy(), 1)}" required></label>
    <div class="grupo"><b>Origen</b> <small>(dónde carga; puedes marcar varios)</small>${chipsLugares('origenes', t.origenes || [])}</div>
    <div class="grupo"><b>Destino</b> <small>(adónde va)</small>${chipsLugares('destinos', t.destinos || [])}</div>
    <div class="fila2">
      <label>N° de embarque / HM <small>(si lo tienes)</small><input name="embarque" value="${h(t.embarque || '')}" placeholder="ej. 5530"></label>
      <label>Aclaración <input name="aclaracion" value="${h(t.aclaracion || '')}" placeholder="pallets, posiciones, compartido…"></label>
    </div>
  </details>`;
}

function pantallaViaje() {
  const q = params();
  const base = S.viajes.find(v => v.id === (q.get('id') || q.get('sigue')));
  if ((q.get('id') || q.get('sigue')) && !base) { location.hash = 'inicio'; return; }
  const sigue = !!q.get('sigue');
  const v = base ? JSON.parse(JSON.stringify(base)) : { tipo: 'ada', fletero: '', chofer: '', tramos: [] };
  if (!base) v.tramos.push({ id: nuevoId(), fecha: hoy(), origenes: ['repartoada'], destinos: [] });
  if (sigue) {
    const prev = v.tramos.at(-1);
    const sigueDe = (prev?.destinos || []).filter(d => !['bsas', 'adactes'].includes(d));
    v.tramos.push({ id: nuevoId(), fecha: hoy(), origenes: sigueDe, destinos: [] });
  }
  let tocado = !!base; // si no se tocó el primer tramo, cambiar el tipo cambia sus valores sugeridos
  const fleteros = visibles(S.cat.fleteros);
  if (v.fletero && !fleteros.some(f => f.id === v.fletero)) fleteros.push(S.cat.fleteros.find(f => f.id === v.fletero));

  $('#app').innerHTML = `
  <form class="tarjeta" id="fViaje" autocomplete="off" novalidate>
    <h2>${sigue ? '➕ Sigue viaje' : base ? 'Editar viaje' : 'Nuevo viaje'}</h2>
    <div class="segmento" role="radiogroup" aria-label="Tipo">
      ${Object.entries(TIPOS).map(([k, t]) => `<label><input type="radio" name="tipo" value="${k}" ${v.tipo === k ? 'checked' : ''}> ${t.nombre}</label>`).join('')}
    </div>
    <div class="fila2">
      <label>Fletero <select name="fletero" required><option value="">Elegir…</option>
        ${fleteros.map(f => `<option value="${h(f.id)}" ${v.fletero === f.id ? 'selected' : ''}>${h(f.nombre)}</option>`).join('')}</select></label>
      <label>Chofer <div class="conboton"><select name="chofer"></select><button type="button" class="boton" id="nuevoChofer" title="Agregar chofer">＋</button></div></label>
    </div>
    <div id="tramos"></div>
    <button type="button" class="boton ancho" id="masTramo">➕ Sigue viaje (agregar tramo)</button>
    <div class="botones">
      <button class="primario">Guardar viaje</button>
      <a class="boton" href="#inicio">Cancelar</a>
      ${base && (esAdmin() || base.usuario?.uid === S.yo.uid) ? '<button type="button" class="boton peligro" id="borrar">Borrar viaje</button>' : ''}
    </div>
  </form>`;

  const f = $('#fViaje');
  const elegidos = (box, campo) => [...box.querySelectorAll(`[data-campo=${campo}] .chip.si`)].map(b => b.dataset.id);
  const leerTramos = () => [...f.querySelectorAll('.tramo')].map(box => ({
    id: box.dataset.tid, fecha: box.querySelector('[name=fecha]').value,
    origenes: elegidos(box, 'origenes'), destinos: elegidos(box, 'destinos'),
    embarque: box.querySelector('[name=embarque]').value.trim(), aclaracion: box.querySelector('[name=aclaracion]').value.trim(),
  }));
  const dibujarTramos = l => {
    $('#tramos').innerHTML = l.map((t, n) => htmlTramo(t, n, l.length)).join('');
    if (sigue || l.length > 1) [...f.querySelectorAll('.tramo')].at(-1)?.scrollIntoView({ block: 'start' });
  };
  const dibujarChoferes = (elegido) => {
    const l = visibles(S.choferes.filter(c => c.fletero === f.fletero.value));
    f.chofer.innerHTML = `<option value="">${f.fletero.value ? (l.length ? 'Elegir…' : 'Sin choferes: agrega con ＋') : 'Primero el fletero'}</option>` +
      l.map(c => `<option value="${h(c.id)}" ${c.id === elegido ? 'selected' : ''}>${h(c.nombre)}</option>`).join('');
  };
  dibujarTramos(v.tramos);
  dibujarChoferes(v.chofer);

  f.fletero.onchange = () => dibujarChoferes('');
  $('#nuevoChofer').onclick = async () => {
    if (!f.fletero.value) return aviso('Elige primero el fletero.', true);
    const nombre = (prompt(`Nombre y apellido del chofer de ${fletero(f.fletero.value)}:`) || '').trim().toUpperCase();
    if (!nombre) return;
    try {
      const i = await Datos.guardarChofer({ fletero: f.fletero.value, nombre });
      S.choferes = [...S.choferes.filter(c => c.id !== i), { id: i, fletero: f.fletero.value, nombre }];
      dibujarChoferes(i); aviso('Chofer agregado.');
    } catch (er) { aviso('No se pudo agregar: ' + er.message, true); }
  };
  f.addEventListener('click', e => {
    const b = e.target.closest('.chip');
    if (b) { b.classList.toggle('si'); b.setAttribute('aria-pressed', b.classList.contains('si')); tocado = true; return; }
    if (e.target.closest('.quitar')) {
      if (!confirm('¿Quitar este tramo?')) return;
      e.target.closest('.tramo').remove();
      dibujarTramos(leerTramos());
    }
  });
  f.querySelectorAll('[name=tipo]').forEach(r => (r.onchange = () => {
    if (tocado) return;
    const l = leerTramos();
    if (r.value === 'tercero') { l[0].origenes = []; l[0].destinos = ['adactes']; }
    else { l[0].origenes = ['repartoada']; l[0].destinos = []; }
    dibujarTramos(l);
  }));
  $('#masTramo').onclick = () => {
    const l = leerTramos(), prev = l.at(-1);
    l.push({ id: nuevoId(), fecha: hoy(), origenes: (prev?.destinos || []).filter(d => !['bsas', 'adactes'].includes(d)), destinos: [] });
    dibujarTramos(l);
  };
  const borrar = $('#borrar');
  if (borrar) borrar.onclick = async () => {
    if (!confirm('¿Borrar el viaje completo, con todos sus tramos?')) return;
    try { await Datos.borrarViaje(base.id); aviso('Viaje borrado.'); location.hash = 'inicio'; }
    catch (er) { aviso('No se pudo borrar: ' + er.message, true); }
  };

  f.onsubmit = async e => {
    e.preventDefault();
    if (!f.fletero.value) return aviso('Elige el fletero.', true);
    const tramos = leerTramos();
    const mal = tramos.findIndex(t => !t.origenes.length || !t.destinos.length || !t.fecha);
    if (mal >= 0) { f.querySelectorAll('.tramo')[mal].open = true; return aviso(`Tramo ${mal + 1}: falta la fecha, el origen o el destino.`, true); }
    const viaje = {
      tipo: f.tipo.value, fletero: f.fletero.value, chofer: f.chofer.value, tramos,
      ultima: tramos.reduce((m, t) => (t.fecha > m ? t.fecha : m), ''),
      cerrado: sigue ? false : (base?.cerrado ?? false),
    };
    if (base) viaje.id = base.id;
    const btn = f.querySelector('.primario'); btn.disabled = true;
    try {
      await Datos.guardarViaje(viaje, S.yo);
      aviso('Viaje guardado ✔');
      location.hash = 'inicio';
    } catch (er) { aviso('No se pudo guardar: ' + er.message, true); btn.disabled = false; }
  };
}

// ───────────── todos los viajes (un renglón por tramo) ─────────────
function filtrar() {
  const F = S.filtro, txt = norm(F.texto);
  return tramosPlanos(S.viajes).filter(x =>
    (!F.desde || x.fecha >= F.desde) && (!F.hasta || x.fecha <= F.hasta) &&
    (!F.fletero || x.fletero === F.fletero) && (!F.tipo || x.viaje.tipo === F.tipo) &&
    (!F.estado || S.cruce.porCarga[x.id]?.estado === F.estado) &&
    (!txt || norm([fletero(x.fletero), chofer(x.viaje.chofer), lugares(x.tramo.origenes), lugares(x.tramo.destinos), x.embarque, x.tramo.aclaracion].join(' ')).includes(txt))
  ).sort((a, b) => b.fecha.localeCompare(a.fecha) || (b.creada || 0) - (a.creada || 0));
}

function celdaEstado(id) {
  const p = S.cruce.porCarga[id] || {};
  const e = ESTADOS[p.estado] || { ico: '', txt: '' };
  let det = '';
  if (p.recepciones?.length) {
    det = p.recepciones.map(r => `HR ${h(r.embarque)} · ${fechaAr(r.fecha)}`).join('<br>') +
      (p.dias > 0 ? ` · ${p.dias} día${p.dias > 1 ? 's' : ''}` : '') +
      (p.via === 'fletero' ? ' <span class="nota" title="Cruzado por fletero y fecha (sin N° de embarque)">≈</span>' : '') +
      (p.otroFletero ? '<br><span class="alerta">La HR dice otro fletero</span>' : '');
  } else if (['demorado', 'sinrecepcion'].includes(p.estado)) det = `${p.dias} días sin recepción`;
  return `<span class="estado e-${p.estado}">${e.ico} ${e.txt}</span>${det ? `<small class="det">${det}</small>` : ''}`;
}

function pantallaViajes() {
  const F = S.filtro, lista = filtrar();
  const cuenta = {};
  tramosPlanos(S.viajes).filter(x => (!F.desde || x.fecha >= F.desde) && (!F.hasta || x.fecha <= F.hasta))
    .forEach(x => { const e = S.cruce.porCarga[x.id]?.estado; cuenta[e] = (cuenta[e] || 0) + 1; });
  const foco = document.activeElement?.name;
  $('#app').innerHTML = `
  <section class="tarjeta">
    <div class="titulo"><h2>Todos los viajes</h2><button class="boton" id="excel">⬇️ Exportar a Excel</button></div>
    <form class="filtros" id="fFiltro">
      <label>Desde <input type="date" name="desde" value="${h(F.desde)}"></label>
      <label>Hasta <input type="date" name="hasta" value="${h(F.hasta)}"></label>
      <label>Tipo <select name="tipo"><option value="">Todos</option>${Object.entries(TIPOS).map(([k, t]) => `<option value="${k}" ${F.tipo === k ? 'selected' : ''}>${t.nombre}</option>`).join('')}</select></label>
      <label>Fletero <select name="fletero"><option value="">Todos</option>
        ${visibles(S.cat.fleteros).map(f => `<option value="${h(f.id)}" ${F.fletero === f.id ? 'selected' : ''}>${h(f.nombre)}</option>`).join('')}</select></label>
      <label>Buscar <input type="search" name="texto" value="${h(F.texto)}" placeholder="embarque, chofer, lugar…"></label>
    </form>
    <div class="estados">
      <button class="chip ${!F.estado ? 'si' : ''}" data-e="">Todos</button>
      ${Object.entries(ESTADOS).sort((a, b) => a[1].orden - b[1].orden).filter(([k]) => cuenta[k])
        .map(([k, e]) => `<button class="chip ${F.estado === k ? 'si' : ''}" data-e="${k}">${e.ico} ${e.txt} <b>${cuenta[k]}</b></button>`).join('')}
    </div>
    <p class="info">Un renglón por tramo. Visado = recibido en ADA en ${LIMITE_HS} hs o menos (solo tramos que van a ADA o directo a cliente).</p>
    ${lista.length ? `<div class="tabla"><table><thead><tr><th>Fecha</th><th>Tipo</th><th>Fletero / chofer</th><th>Origen</th><th>Destino</th><th>Embarque</th><th>Aclaración</th><th>Visado</th><th>Cargó</th><th></th></tr></thead><tbody>
      ${lista.map(x => `<tr>
        <td data-t="Fecha">${fechaAr(x.fecha)}</td>
        <td data-t="Tipo"><span class="tag t-${x.viaje.tipo}">${h(TIPOS[x.viaje.tipo]?.corto || '')}</span>${x.viaje.tramos.length > 1 ? ` <small>tramo ${x.n + 1}/${x.viaje.tramos.length}</small>` : ''}</td>
        <td data-t="Fletero"><b>${h(fletero(x.fletero))}</b>${x.viaje.chofer ? `<small class="det">${h(chofer(x.viaje.chofer))}</small>` : ''}</td>
        <td data-t="Origen">${h(lugares(x.tramo.origenes))}</td>
        <td data-t="Destino">${h(lugares(x.tramo.destinos))}</td>
        <td data-t="Embarque">${h(x.embarque)}</td>
        <td data-t="Aclaración" class="acl">${h(x.tramo.aclaracion)}</td>
        <td data-t="Visado">${celdaEstado(x.id)}</td>
        <td data-t="Cargó">${h(x.viaje.usuario?.nombre)}</td>
        <td class="acciones"><a class="link" href="#viaje?id=${encodeURIComponent(x.viaje.id)}">Ver / editar</a></td>
      </tr>`).join('')}</tbody></table></div>` : '<p class="vacio">No hay viajes con esos filtros.</p>'}
  </section>`;
  const fF = $('#fFiltro');
  fF.oninput = () => {
    const d = Object.fromEntries(new FormData(fF));
    Object.assign(S.filtro, d);
    if (d.desde && d.desde < S.desde) { S.desde = d.desde; suscribir(); return; }
    pantallaViajes();
  };
  if (foco) { const el = fF.querySelector(`[name=${foco}]`); if (el) { el.focus(); if (el.type === 'search') el.setSelectionRange(99, 99); } }
  document.querySelectorAll('.estados .chip').forEach(b => (b.onclick = () => { S.filtro.estado = b.dataset.e; pantallaViajes(); }));
  $('#excel').onclick = () => exportar(lista);
}

function exportar(lista) {
  if (!window.XLSX) return aviso('Falta la librería de Excel (¿sin internet?).', true);
  const fecha = s => new Date(s + 'T12:00:00');
  const filas = [...lista].reverse().map(x => {
    const p = S.cruce.porCarga[x.id] || {};
    return {
      FECHA: fecha(x.fecha), TIPO: TIPOS[x.viaje.tipo]?.corto || '', FLETERO: fletero(x.fletero), CHOFER: chofer(x.viaje.chofer),
      TRAMO: `${x.n + 1}/${x.viaje.tramos.length}`, ORIGEN: lugares(x.tramo.origenes), DESTINO: lugares(x.tramo.destinos),
      'N° EMBARQUE': x.embarque || '', ACLARACION: x.tramo.aclaracion || '', VISADO: ESTADOS[p.estado]?.txt || '',
      'HR RECIBIDA': (p.recepciones || []).map(r => r.embarque).join(' / '),
      'FECHA RECEP.': p.recepciones?.length ? fecha(p.recepciones[0].fecha) : '',
      'DÍAS': p.recepciones?.length ? p.dias : '', 'CARGÓ': x.viaje.usuario?.nombre || '',
    };
  });
  const ws = XLSX.utils.json_to_sheet(filas, { cellDates: true, dateNF: 'dd/mm/yyyy' });
  ws['!cols'] = [12, 8, 20, 20, 6, 30, 30, 14, 36, 18, 16, 12, 6, 14].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Viajes');
  const sob = S.cruce.sobrantes.map(r => ({ 'FECHA RECEP.': fecha(r.fecha), 'N° EMBARQUE': r.embarque, FLETERO: r.fletero, VALOR: r.valor, REMITOS: r.remitos }));
  if (sob.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sob, { cellDates: true, dateNF: 'dd/mm/yyyy' }), 'HR sin viaje');
  XLSX.writeFile(wb, `VIAJES_${hoy()}.xlsx`);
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
    <h2>⚠️ HR recibidas sin viaje registrado (${sob.length})</h2>
    <p class="info">Llegaron a ADA pero nadie las registró (o se registraron con otro fletero o fecha).
      Las anteriores al primer viaje cargado en la app también aparecen acá.</p>
    ${sob.length ? tablaRecs(sob) : '<p class="vacio">Ninguna. Todo lo recibido tiene su viaje. 👍</p>'}
  </section>
  <section class="tarjeta"><h3>Últimas recepciones</h3>${ultimas.length ? tablaRecs(ultimas) : '<p class="vacio">—</p>'}</section>`;
  const subir = async archivo => {
    try {
      const wb = await leerExcel(archivo);
      const l = leerPlanillaHR(filasDe(wb, 'Planilla'));
      if (!l.length) return aviso('No encontré recepciones en ese Excel.', true);
      const nuevas = l.filter(r => !S.recs.some(x => x.id === r.id)).length;
      await Datos.guardarRecepciones(l);
      aviso(`Listo: ${l.length} recepciones (${nuevas} nuevas).`);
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
  const meses = {}, porFl = {};
  for (const v of S.viajes) {
    const m = (v.tramos?.[0]?.fecha || '').slice(0, 7); if (!m) continue;
    const k = v.fletero || '?';
    const p = porFl[k] ||= { total: 0, meses: {}, visado: 0, demora: 0, falta: 0 };
    p.total++; p.meses[m] = (p.meses[m] || 0) + 1; meses[m] = (meses[m] || 0) + 1;
    for (const t of v.tramos) {
      const e = estadoTramo(v, t).estado;
      if (e === 'visado') p.visado++;
      if (e === 'demora') p.demora++;
      if (e === 'demorado' || e === 'sinrecepcion') p.falta++;
    }
  }
  const ms = Object.keys(meses).sort().slice(-6);
  const mes = m => ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'][+m.slice(5) - 1] + ' ' + m.slice(2, 4);
  const filas = Object.entries(porFl).sort((a, b) => b[1].total - a[1].total);
  $('#app').innerHTML = `
  <section class="tarjeta">
    <h2>Viajes por fletero</h2>
    <p class="info">Viajes por mes de salida; las columnas de visado cuentan tramos que llegan a ADA o a cliente.</p>
    ${filas.length ? `<div class="tabla"><table class="resumen"><thead><tr><th>Fletero</th>${ms.map(m => `<th class="num">${mes(m)}</th>`).join('')}
      <th class="num">Total</th><th class="num">✅ en 24 hs</th><th class="num">🟠 con demora</th><th class="num">⚠️❌ sin recep.</th></tr></thead><tbody>
      ${filas.map(([k, v]) => `<tr><td><b>${h(fletero(k) || 'Sin fletero')}</b></td>${ms.map(m => `<td class="num">${v.meses[m] || ''}</td>`).join('')}
        <td class="num"><b>${v.total}</b></td><td class="num">${v.visado || ''}</td><td class="num">${v.demora || ''}</td><td class="num">${v.falta ? `<span class="alerta">${v.falta}</span>` : ''}</td></tr>`).join('')}
      <tr class="total"><td>Total</td>${ms.map(m => `<td class="num">${meses[m]}</td>`).join('')}<td class="num">${filas.reduce((s, [, v]) => s + v.total, 0)}</td><td></td><td></td><td></td></tr>
    </tbody></table></div>` : '<p class="vacio">Todavía no hay viajes.</p>'}
  </section>`;
}

// ───────────── catálogos y usuarios ─────────────
function pantallaCatalogos() {
  const cat = JSON.parse(JSON.stringify(S.cat));
  const fil = (k, x, i) => {
    if (k === 'fleteros') return `<tr data-i="${i}"><td><input data-c="nombre" value="${h(x.nombre)}"></td>
      <td><input data-c="alias" value="${h((x.alias || []).join(', '))}"></td>
      <td class="centro"><input type="checkbox" data-c="oculto" ${x.oculto ? 'checked' : ''}></td></tr>`;
    return `<tr data-i="${i}"><td><input data-c="nombre" value="${h(x.nombre)}"></td>
      <td><select data-c="zona">${ZONAS.map(z => `<option value="${z.id}" ${x.zona === z.id ? 'selected' : ''}>${z.nombre}</option>`).join('')}</select></td>
      <td class="centro"><input type="checkbox" data-c="cruza" ${x.cruza !== false ? 'checked' : ''}></td>
      <td class="centro"><input type="checkbox" data-c="oculto" ${x.oculto ? 'checked' : ''}></td></tr>`;
  };
  const enc = {
    fleteros: '<th>Nombre</th><th>Otros nombres (como aparece en la planilla de HR), separados por coma</th><th>Oculto</th>',
    lugares: '<th>Nombre</th><th>Zona</th><th title="Un tramo que va a este lugar se busca en la planilla de HR">Se visa con HR</th><th>Oculto</th>',
  };
  const bloque = (k, titulo, abierto) => `
    <details class="tarjeta" ${abierto ? 'open' : ''}><summary><h2>${titulo} (${cat[k].filter(x => !x.oculto).length})</h2></summary>
    <div class="tabla"><table class="editable" data-k="${k}"><thead><tr>${enc[k]}</tr></thead><tbody>${cat[k].map((x, i) => fil(k, x, i)).join('')}</tbody></table></div>
    <button class="boton agregar" data-k="${k}">+ Agregar</button></details>`;
  const chs = [...S.choferes].sort((a, b) => fletero(a.fletero).localeCompare(fletero(b.fletero)) || a.nombre.localeCompare(b.nombre));
  $('#app').innerHTML = `
  <div class="titulo"><h1>Catálogos</h1><button class="primario" id="guardarCat">Guardar fleteros y lugares</button></div>
  <p class="info">Para sacar algo de las listas márcalo como <b>oculto</b> (no se borra porque lo usan viajes viejos).</p>
  ${bloque('fleteros', '🚚 Fleteros', true)}
  ${bloque('lugares', '📍 Lugares (orígenes y destinos)')}
  <details class="tarjeta"><summary><h2>🧑‍✈️ Choferes (${chs.filter(c => !c.oculto).length})</h2></summary>
    <p class="info">Los encargados también pueden agregar choferes desde el viaje (botón ＋). Los cambios se guardan solos.</p>
    <div class="tabla"><table class="editable"><thead><tr><th>Fletero</th><th>Nombre y apellido</th><th>Oculto</th></tr></thead><tbody>
      ${chs.map(c => `<tr data-ch="${h(c.id)}"><td>${h(fletero(c.fletero))}</td><td><input data-cc="nombre" value="${h(c.nombre)}"></td>
        <td class="centro"><input type="checkbox" data-cc="oculto" ${c.oculto ? 'checked' : ''}></td></tr>`).join('')}
    </tbody></table></div></details>
  <section class="tarjeta"><h2>👤 Usuarios</h2>
    <div id="usuarios"></div>
    <form id="fUsuario" class="filtros">
      <label>Nombre <input name="nombre" required placeholder="ej. Juan Pérez"></label>
      <label>Usuario <input name="usuario" required pattern="[A-Za-z0-9._\\-@]+" placeholder="ej. juan" autocapitalize="none"></label>
      <label>Contraseña inicial <input name="clave" minlength="6" required></label>
      <label>Rol <select name="rol"><option value="encargado">Encargado</option><option value="admin">Administrador</option></select></label>
      <button class="primario">Crear usuario</button>
    </form>
  </section>`;
  usuariosLista();

  const leer = () => {
    document.querySelectorAll('table.editable[data-k]').forEach(t => {
      const k = t.dataset.k;
      t.querySelectorAll('tbody tr').forEach(tr => {
        const x = cat[k][+tr.dataset.i];
        tr.querySelectorAll('[data-c]').forEach(inp => {
          const c = inp.dataset.c;
          if (inp.type === 'checkbox') x[c] = inp.checked;
          else if (c === 'alias') x[c] = inp.value.split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
          else if (c === 'zona') x[c] = inp.value;
          else x[c] = inp.value.trim().toUpperCase();
        });
      });
    });
    cat.fleteros = cat.fleteros.filter(x => x.nombre); cat.lugares = cat.lugares.filter(x => x.nombre);
  };
  document.querySelectorAll('.agregar').forEach(b => (b.onclick = () => {
    leer();
    const k = b.dataset.k;
    cat[k].push(k === 'fleteros' ? { id: nuevoId(), nombre: '', alias: [] } : { id: nuevoId(), nombre: '', zona: 'bsas', cruza: false });
    const tb = document.querySelector(`table[data-k=${k}] tbody`);
    tb.insertAdjacentHTML('beforeend', fil(k, cat[k].at(-1), cat[k].length - 1));
    tb.lastElementChild.querySelector('input').focus();
  }));
  $('#guardarCat').onclick = async () => {
    leer();
    try { await Datos.guardarCatalogos(cat); aviso('Catálogos guardados ✔'); } catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
  };
  document.querySelectorAll('[data-ch] [data-cc]').forEach(inp => (inp.onchange = async () => {
    const tr = inp.closest('tr'), c = S.choferes.find(x => x.id === tr.dataset.ch);
    const cambio = { ...c, nombre: tr.querySelector('[data-cc=nombre]').value.trim().toUpperCase(), oculto: tr.querySelector('[data-cc=oculto]').checked };
    try { await Datos.guardarChofer(cambio); aviso('Chofer guardado.'); } catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
  }));
  $('#fUsuario').onsubmit = async e => {
    e.preventDefault();
    const f = new FormData(e.target);
    try {
      await Datos.crearUsuario(f.get('usuario').trim(), f.get('clave'), f.get('nombre').trim(), f.get('rol'));
      aviso(`Usuario "${f.get('usuario').trim()}" creado. Pásale el usuario y la contraseña.`); e.target.reset();
    } catch (er) {
      aviso(er.code === 'auth/email-already-in-use' ? 'Ese usuario ya existe.' : 'No se pudo crear: ' + er.message, true);
    }
  };
}

function usuariosLista() {
  const box = $('#usuarios'); if (!box) return;
  const us = [...S.usuarios].sort((a, b) => (a.nombre || '').localeCompare(b.nombre || ''));
  box.innerHTML = `<div class="tabla"><table><thead><tr><th>Nombre</th><th>Usuario</th><th>Rol</th></tr></thead><tbody>
    ${us.map(u => `<tr><td data-t="Nombre">${h(u.nombre)}</td><td data-t="Usuario">${h(deMail(u.email))}</td><td data-t="Rol">${u.rol === 'admin' ? 'Administrador' : 'Encargado'}</td></tr>`).join('')}</tbody></table></div>`;
}
