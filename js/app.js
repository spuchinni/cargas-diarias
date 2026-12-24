import { Datos, DEMO, deMail } from './datos.js';
import { ZONAS, TIPOS, LUGARES_FIJOS, DESDE_HR } from './semilla.js';
import { leerPlanillaHR, vigentes, ESTADOS, LIMITE_HS } from './cruce.js';
import { claveTramo, tramosPlanos, todosLugares as lugaresCon, vaABase, desdeCuando, calcularCruce, libroExcelFormato } from './reporte.js';
import { hoy, fechaAr, sumarDias, dias, diasHabiles, norm, id as nuevoId } from './util.js';
import { VERSION } from './version.js';

// ───────────── estado ─────────────
const S = {
  yo: null, viajes: [], fleteros: [], lugaresCol: [], choferes: [], recs: [], usuarios: [],
  listo: { fleteros: false, lugares: false, choferes: false, viajes: false },
  desde: sumarDias(hoy(), -60),            // período que se baja de la base (más los viajes abiertos)
  filtro: { desde: sumarDias(hoy(), -15), hasta: '', fletero: '', tipo: '', estado: '', fac: '', pag: 1, firma: '' },
  pestaña: 'faltan',
  // Buscador de la barra: cada pantalla recuerda su texto y sus fechas (en Inicio, sin fechas = todos los viajes).
  busca: Object.fromEntries(['inicio', 'viajes', 'hr', 'facturacion', 'resumen', 'catalogos'].map(k => [k, { q: '', desde: '', hasta: '' }])),
  selHR: new Set(),                         // HR tildadas en Facturación (se conservan al buscar)
  cruce: { porCarga: {}, sobrantes: [], hasta: '' },
};
let bajas = [];
const cerrando = new Set();

const $ = s => document.querySelector(s);
const h = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const esAdmin = () => S.yo?.rol === 'admin';
// El robot (usuario del Excel diario) solo mira: sin "Nuevo viaje" ni botones que cargan o cambian viajes.
const esRobot = () => S.yo?.rol === 'robot';
// Facturación: carga las facturas de los transportes (y además hace lo mismo que un encargado).
const esFact = () => S.yo?.rol === 'facturacion';
const puedeFacturar = () => esAdmin() || esFact();
// Se cruza con la planilla de HR: ADA CTES y las entregas directas a cliente (no se elige a mano).
const todosLugares = () => lugaresCon(S.lugaresCol);
const cat = () => ({ fleteros: S.fleteros, lugares: todosLugares() });
const fletero = i => S.fleteros.find(x => x.id === i)?.nombre || '';
const chofer = i => S.choferes.find(x => x.id === i)?.nombre || '';
const lugar = i => todosLugares().find(x => x.id === i);
const lugares = ids => (ids || []).map(i => lugar(i)?.nombre).filter(Boolean).join(' + ');
const porNombre = (a, b) => a.nombre.localeCompare(b.nombre);
const visibles = l => (l || []).filter(x => !x.oculto).sort(porNombre);
const plata = n => n == null ? '' : '$ ' + Math.round(n).toLocaleString('es-AR');
// Íconos de línea para los botones (toman el color del texto).
const ico = d => `<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">${d}</svg>`;
const ICO = { mas: ico('<path d="M12 5v14M5 12h14"/>'), lapiz: ico('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>'), ok: ico('<path d="M20 6 9 17l-5-5"/>'),
  ojo: ico('<path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/>'),
  tacho: ico('<path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M6 6l1 14h10l1-14"/>'),
  camion: ico('<path d="M2 5h12v11H2z"/><path d="M14 9h4l4 4v3h-8"/><circle cx="6.5" cy="17.5" r="2"/><circle cx="17.5" cy="17.5" r="2"/>'),
  caja: ico('<path d="M21 8 12 3 3 8v8l9 5 9-5Z"/><path d="m3 8 9 5 9-5"/><path d="M12 13v8"/>'),
  casa: ico('<path d="M3 11 12 4l9 7"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/>'),
  lista: ico('<path d="M9 6h11M9 12h11M9 18h11"/><path d="M4 6h.01M4 12h.01M4 18h.01"/>'),
  bandeja: ico('<path d="M22 12h-6l-2 3h-4l-2-3H2"/><path d="M5.5 5h13L22 12v6a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2v-6Z"/>'),
  recibo: ico('<path d="M5 3h14v18l-3-2-2 2-2-2-2 2-2-2-3 2Z"/><path d="M9 8h6M9 12h6"/>'),
  grafico: ico('<path d="M3 3v18h18"/><path d="M8 17v-5M13 17V8M18 17V5"/>'),
  ajustes: ico('<path d="M4 6h10M18 6h2M4 12h4M12 12h8M4 18h12"/><circle cx="16" cy="6" r="2"/><circle cx="10" cy="12" r="2"/><circle cx="18" cy="18" r="2"/>'),
  reloj: ico('<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>'),
  ruta: ico('<path d="M4 20 9 4M20 20 15 4"/><path d="M12 5v2M12 11v2M12 17v2"/>'),
  calendario: ico('<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>'),
  okc: ico('<circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/>'),
  etiqueta: ico('<path d="M3 12V4h8l10 10-8 8Z"/><circle cx="7.5" cy="8.5" r="1.3"/>'),
  alerta: ico('<path d="M12 3 2 20h20Z"/><path d="M12 10v4M12 17h.01"/>'),
  enlace: ico('<path d="M10 14a4 4 0 0 0 5.66 0l3-3a4 4 0 0 0-5.66-5.66l-1 1"/><path d="M14 10a4 4 0 0 0-5.66 0l-3 3a4 4 0 0 0 5.66 5.66l1-1"/>'),
  pin: ico('<path d="M12 21s7-6.2 7-12a7 7 0 0 0-14 0c0 5.8 7 12 7 12Z"/><circle cx="12" cy="9" r="2.5"/>'),
  volante: ico('<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="2"/><path d="M3.5 10H10M14 10h6.5M12 14v7"/>'),
  usuario: ico('<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>'),
  llave: ico('<circle cx="8" cy="15" r="4"/><path d="m11 12 9-9M16 7l3 3M18 5l2 2"/>'),
  salir: ico('<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><path d="m16 17 5-5-5-5"/><path d="M21 12H9"/>'),
  descarga: ico('<path d="M12 3v12M7 10l5 5 5-5"/><path d="M4 20h16"/>') };
const ayer = () => sumarDias(hoy(), -1);
const hace = f => { const d = dias(f, hoy()); return d <= 0 ? 'hoy' : d === 1 ? 'ayer' : `hace ${d} días`; };
const iniciales = s => (s || '?').split(/\s+/).filter(Boolean).slice(0, 2).map(p => p[0]).join('');

function aviso(txt, malo) {
  const a = $('#aviso');
  a.textContent = txt; a.className = 'ver' + (malo ? ' malo' : '');
  clearTimeout(aviso.t); aviso.t = setTimeout(() => (a.className = ''), 3500);
}

const estadoTramo = (v, t) => S.cruce.porCarga[claveTramo(v, t)] || {};

// El viaje termina solo cuando llega a base (ADA CTES): con "Cerrar viaje" o porque la planilla de HR lo visó.
// En los propios (ADA) una entrega directa a cliente no lo cierra: el camión sigue y se le pueden agregar tramos.
// En los de terceros no se agregan tramos: la entrega directa del último tramo cierra el viaje.
const siguePuede = v => v.tipo !== 'tercero';
const cierraEntrega = v => !siguePuede(v) && !!v.tramos?.at(-1)?.entrega?.fecha && !v.recepcion?.fecha;
function estadoViaje(v) {
  const t = v.tramos?.at(-1);
  if (!t) return 'enruta';
  if (cierraEntrega(v)) return 'entregado';
  const e = estadoTramo(v, t).estado;
  if (v.cerrado) {
    if (v.recepcion?.fecha) return diasHabiles(desdeCuando(t), v.recepcion.fecha) * 24 <= LIMITE_HS ? 'visado' : 'demora';
    return ['visado', 'demora'].includes(e) ? e : 'terminado';
  }
  // Abierto: "pendiente de recibir" solo si el último tramo viene a base; si no, está en ruta.
  if (!vaABase(t) || e === 'noaplica') return 'enruta';
  return e;
}
// Íconos de línea para las etiquetas de estado (en cruce.js quedan los emojis, que no usa la pantalla).
const ICO_EST = {
  visado: ICO.okc, demora: ico('<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/><path d="M18 3l3 3"/>'), pendiente: ICO.camion,
  demorado: ICO.alerta, sinrecepcion: ico('<circle cx="12" cy="12" r="9"/><path d="m15 9-6 6M9 9l6 6"/>'), entregado: ICO.caja,
  sindatos: ico('<circle cx="12" cy="12" r="9"/><path d="M9.5 9a2.5 2.5 0 1 1 3.5 2.3c-.6.3-1 .9-1 1.6V14M12 17h.01"/>'),
  noaplica: ico('<circle cx="12" cy="12" r="9"/><path d="M8 12h8"/>'), sincarga: ico('<circle cx="12" cy="12" r="1.5"/>'),
};
for (const [k, i] of Object.entries(ICO_EST)) if (ESTADOS[k]) ESTADOS[k].ico = i;
const EST_VIAJE = {
  ...ESTADOS,
  enruta: { txt: 'En ruta', ico: ICO.ruta, orden: 2.5 },
  terminado: { txt: 'Cerrado', ico: ico('<path d="M5 21V4"/><path d="M5 4h12l-2 4 2 4H5"/>'), orden: 6 },
};

// ───────────── agregar un recurso nuevo (con advertencia) ─────────────
// tipo: 'fleteros' | 'lugares' | 'choferes'. Devuelve el id nuevo (o el existente si ya estaba).
const QUE = { fleteros: 'un transporte', lugares: 'un lugar', choferes: 'un chofer' };
function agregarRecurso(tipo, extra = {}) {
  return new Promise(ok => {
    const d = $('#dlg');
    const lista = tipo === 'fleteros' ? S.fleteros : tipo === 'choferes' ? S.choferes.filter(c => c.fletero === extra.fletero) : todosLugares();
    const escrito = (extra.nombre || '').trim().toUpperCase().replace(/\s+/g, ' ');
    d.innerHTML = `<form method="dialog" id="fRec">
      <h2>${escrito ? `“${h(escrito)}” no existe. ¿Lo guardo como ${QUE[tipo]} nuevo?` : `${ICO.mas} Agregar ${QUE[tipo]}`}</h2>
      <p class="advertencia">⚠️ Estás por agregar <b>un recurso nuevo</b> a la base${tipo === 'choferes' ? ` (chofer de <b>${h(fletero(extra.fletero))}</b>)` : ''}.
        Fíjate que no exista ya con otro nombre: queda para todos.</p>
      <label>${tipo === 'choferes' ? 'Nombre y apellido' : 'Nombre'} <input name="nombre" required autocomplete="off" list="dlgLista" value="${h(escrito)}"></label>
      <datalist id="dlgLista">${lista.map(x => `<option value="${h(x.nombre)}">`).join('')}</datalist>
      <p class="parecidos" id="parecidos"></p>
      ${tipo === 'lugares' ? `
        <label>Zona <select name="zona">${ZONAS.filter(z => z.id !== 'ada').map(z => `<option value="${z.id}" ${z.id === extra.zona ? 'selected' : ''}>${z.nombre}</option>`).join('')}</select></label>` : ''}
      <div class="botones"><button class="primario" value="ok">${escrito ? 'Sí, guardar' : 'Sí, agregar'}</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
    </form>`;
    const f = $('#fRec');
    // Parecidos que ya existen: un toque y se usa ese en vez de crear otro.
    f.nombre.oninput = () => {
      const n = norm(f.nombre.value);
      const pa = n.length > 2 ? lista.filter(x => norm(x.nombre).includes(n) || n.includes(norm(x.nombre))).slice(0, 4) : [];
      $('#parecidos').innerHTML = pa.length ? `Ya hay parecidos (toca para usarlo): ${pa.map(x => `<button type="button" class="chip usar" data-id="${h(x.id)}">${h(x.nombre)}</button>`).join(' ')}` : '';
    };
    $('#parecidos').onclick = e => {
      const b = e.target.closest('.usar'); if (!b) return;
      d.returnValue = 'usar:' + b.dataset.id; d.close();
    };
    f.nombre.oninput();
    d.returnValue = '';
    d.onclose = async () => {
      if (d.returnValue.startsWith('usar:')) return ok(d.returnValue.slice(5));
      if (d.returnValue !== 'ok') return ok(null);
      const nombre = f.nombre.value.trim().toUpperCase().replace(/\s+/g, ' ');
      if (!nombre) return ok(null);
      const ya = lista.find(x => norm(x.nombre) === norm(nombre));
      if (ya) { aviso(`"${ya.nombre}" ya existía: quedó elegido.`); return ok(ya.id); }
      const doc = { nombre, ...(tipo === 'choferes' ? { fletero: extra.fletero } : {}),
        ...(tipo === 'lugares' ? { zona: f.zona.value } : {}), ...(tipo === 'fleteros' ? { alias: [] } : {}),
        agregadoPor: S.yo.nombre };
      try {
        const i = await Datos.guardar(tipo, doc);
        const col = tipo === 'lugares' ? 'lugaresCol' : tipo;
        S[col] = [...S[col].filter(x => x.id !== i), { ...doc, id: i }];
        aviso(`${nombre} agregado ✔`); ok(i);
      } catch (er) { aviso('No se pudo agregar: ' + er.message, true); ok(null); }
    };
    d.showModal();
    f.nombre.focus();
  });
}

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
  const marca = k => { S.listo[k] = true; recalcular(); };
  bajas = [
    Datos.escuchar('fleteros', l => { S.fleteros = l; marca('fleteros'); }, err),
    Datos.escuchar('lugares', l => { S.lugaresCol = l; marca('lugares'); }, err),
    Datos.escuchar('choferes', l => { S.choferes = l; marca('choferes'); }, err),
    Datos.escucharViajes(S.desde, l => { S.viajes = l; marca('viajes'); }, err),
    Datos.escucharRecepciones(sumarDias(S.desde, -5), l => { S.recs = vigentes(l); recalcular(); }, err),
  ];
  if (esAdmin()) bajas.push(Datos.escucharUsuarios(l => { S.usuarios = l; usuariosLista(); }));
  if (puedeFacturar()) bajas.push(Datos.escuchar('facturas', l => { S.facturas = l; recalcular(); }, err));
  if (puedeFacturar()) bajas.push(Datos.escuchar('config', l => {
    const m = l.find(c => c.id === 'facturacion')?.montoADA;
    if (m !== S.montoADA) { S.montoADA = m; if (ruta() === 'facturacion') recalcular(); }
  }, () => {}));   // si no se puede leer, queda el monto por defecto
}

// Normalmente se bajan solo 60 días. Facturación (y buscar en HR) necesita todas las HR desde DESDE_HR,
// y los viajes desde un mes antes para poder cruzarlas.
function bajarTodasLasHR() {
  const piso = sumarDias(DESDE_HR, -30);
  if (S.desde > piso) { S.desde = piso; suscribir(); }
}

function recalcular() {
  if (!Object.values(S.listo).every(Boolean)) return;
  S.cruce = calcularCruce(S.viajes, S.recs, cat(), hoy());
  autoCerrar();
  // En los formularios no se redibuja (se perdería lo que se está escribiendo).
  if (ruta() === 'viaje' && $('#fViaje')) return;
  if (ruta() === 'catalogos' && $('#fUsuario')) return usuariosLista();
  if (ruta() === 'facturacion' && document.activeElement?.matches?.('#app select')) return; // se cerraría la lista abierta
  if ($('#dlg').open) return;
  ir();
}

// Tramo que va directo a un cliente y todavía no se marcó como entregado.
const esDirecto = t => (t.destinos || []).some(d => lugar(d)?.zona === 'cli');
// Se puede marcar en cualquier tramo que no termine en base (ADA) y que todavía no esté entregado ni visado.
const vaAADA = t => (t.destinos || []).some(d => lugar(d)?.zona === 'ada');
const puedeEntregar = (v, t) => !vaAADA(t) && !t.entrega?.fecha && estadoTramo(v, t).estado !== 'visado';
const botonEntregar = (v, t) => `<button type="button" class="boton chico entregar" data-v="${h(v.id)}" data-t="${h(t.id)}">${ICO.caja} Entregado</button>`;

// N° de embarque de un tramo: se carga o se corrige desde cualquier pantalla.
const botonEmbarque = (v, t, mostrar = t.embarque) => esRobot()
  ? (mostrar ? `<span class="tag">N° ${h(mostrar)}</span>` : '')
  : mostrar
    ? `<button type="button" class="tag poner-emb" data-v="${h(v.id)}" data-t="${h(t.id)}" title="Cambiar el N° de embarque">N° ${h(mostrar)}</button>`
    : `<button type="button" class="tag poner-emb falta" data-v="${h(v.id)}" data-t="${h(t.id)}" title="Cargar el N° de embarque">+ N° embarque</button>`;

function ponerEmbarque(v, t) {
  if (!v || !t) return;
  const d = $('#dlg');
  d.innerHTML = `<form method="dialog" id="fEmb">
    <h2>${ICO.etiqueta} N° de embarque</h2>
    <p><b>${h(fletero(v.fletero))}</b> · ${fechaAr(t.fecha)} · ${h(lugares(t.origenes))} → <b>${h(lugares(t.destinos))}</b></p>
    <label>N° de embarque / HM <input name="emb" value="${h(t.embarque || '')}" autocomplete="off" placeholder="ej. 5530"></label>
    <div class="botones"><button class="primario" value="ok">Guardar</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
  </form>`;
  const f = $('#fEmb');
  d.onclose = async () => {
    if (d.returnValue !== 'ok') return;
    const emb = f.emb.value.trim();
    if (emb === (t.embarque || '')) return;
    const tramos = v.tramos.map(x => x.id === t.id ? { ...x, embarque: emb } : x);
    try { await Datos.guardarViaje({ id: v.id, tramos }, S.yo); aviso(emb ? `N° ${emb} guardado ✔` : 'N° de embarque borrado'); }
    catch (er) { aviso('No se pudo guardar: ' + er.message, true); }
  };
  d.showModal();
  f.emb.focus(); f.emb.select();
}

function marcarEntregado(v, t) {
  if (!v || !t) return;
  const d = $('#dlg');
  d.innerHTML = `<form method="dialog" id="fEntrega">
    <h2>${ICO.caja} Entregado al cliente</h2>
    <p><b>${h(fletero(v.fletero))}</b> entregó en <b>${h(lugares(t.destinos))}</b>.</p>
    <p class="info">Cargó el ${fechaAr(t.fecha)} en ${h(lugares(t.origenes))}.</p>
    <div class="fila2">
      <label>Fecha de entrega <input type="date" name="fecha" value="${hoy()}" min="${t.fecha}" max="${hoy()}" required></label>
      <label>Observación <small>(remito, quién recibió…)</small><input name="nota" autocomplete="off"></label>
    </div>
    <div class="botones"><button class="primario" value="ok">Sí, entregado</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
  </form>`;
  const f = $('#fEntrega');
  d.onclose = async () => {
    if (d.returnValue !== 'ok' || !f.fecha.value) return;
    const tramos = v.tramos.map(x => x.id === t.id ? { ...x, entrega: { fecha: f.fecha.value, nota: f.nota.value.trim(), por: S.yo.nombre } } : x);
    try { await Datos.guardarViaje({ id: v.id, tramos }, S.yo); aviso(`Entregado el ${fechaAr(f.fecha.value)} ✔`); }
    catch (er) { aviso('No se pudo guardar: ' + er.message, true); }
  };
  d.showModal();
}

// Un viaje cuyo último tramo ya llegó a ADA queda cerrado solo.
function autoCerrar() {
  if (esRobot()) return; // el robot no cambia viajes (las reglas tampoco lo dejan)
  for (const v of S.viajes) {
    if (cerrando.has(v.id)) continue;
    const t = v.tramos?.at(-1) || {};
    const e = estadoTramo(v, t).estado;
    // tercero con entrega directa en el último tramo: se cierra
    if (!v.cerrado && cierraEntrega(v)) {
      cerrando.add(v.id);
      Datos.guardarViaje({ id: v.id, cerrado: true }, S.yo).catch(() => cerrando.delete(v.id));
      continue;
    }
    // la versión anterior cerraba solo al entregar a un cliente (también en los propios): esos se reabren
    if (v.cerrado && !v.recepcion?.fecha && !vaABase(t) && !cierraEntrega(v)) {
      cerrando.add(v.id);
      Datos.guardarViaje({ id: v.id, cerrado: false }, S.yo).catch(() => {}).finally(() => cerrando.delete(v.id));
      continue;
    }
    if (!v.cerrado && vaABase(t) && (e === 'visado' || e === 'demora')) {
      cerrando.add(v.id);
      Datos.guardarViaje({ id: v.id, cerrado: true }, S.yo).catch(() => cerrando.delete(v.id));
    }
  }
}

// ───────────── versión nueva ─────────────
// version.json se actualiza con cada cambio de la app. Si es distinta a la que está corriendo, aparece el aviso
// grande "Actualizar": baja de nuevo los archivos (sin usar los guardados) y recarga.
async function buscarVersion() {
  if (!navigator.onLine) return;
  try {
    const r = await fetch('version.json', { cache: 'no-store' });
    if (!r.ok) return;
    const n = await r.json();
    if (n.version && n.version !== VERSION) mostrarVersion(n);
  } catch { /* sin conexión: se prueba más tarde */ }
}
function mostrarVersion(n) {
  const b = $('#nueva');
  if (!b.hidden) return;
  b.hidden = false;
  $('#actualizar').onclick = async () => {
    $('#actualizar').disabled = true; $('#actualizar').textContent = 'Actualizando…';
    await Promise.all((n.archivos || []).map(f => fetch(f, { cache: 'reload' }).catch(() => {})));
    location.reload();
  };
}
setInterval(buscarVersion, 3 * 60 * 1000);
document.addEventListener('visibilitychange', () => { if (!document.hidden) buscarVersion(); });
buscarVersion();

// ───────────── menú y rutas ─────────────
const RUTAS = {
  inicio: { ico: ICO.casa, txt: 'Inicio', fn: pantallaInicio },
  viaje: { fn: pantallaViaje },
  detalle: { fn: pantallaDetalle },
  viajes: { ico: ICO.lista, txt: 'Todos los viajes', fn: pantallaViajes },
  hr: { ico: ICO.bandeja, txt: 'HR recibidas', fn: pantallaHR, admin: true },
  facturacion: { ico: ICO.recibo, txt: 'Facturación', fn: pantallaFacturacion, ver: puedeFacturar },
  resumen: { ico: ICO.grafico, txt: 'Resumen', fn: pantallaResumen, admin: true },
  catalogos: { ico: ICO.ajustes, txt: 'Catálogos', fn: pantallaCatalogos, admin: true },
};
const ruta = () => (location.hash.slice(1).split('?')[0] || 'inicio');
const params = () => new URLSearchParams(location.hash.split('?')[1] || '');
window.addEventListener('hashchange', () => { cerrarMenu(); S.selHR.clear(); if (S.yo?.rol) { armarMenu(); ir(); scrollTo(0, 0); } });

function armarMenu() {
  $('#menuLista').innerHTML = Object.entries(RUTAS).filter(([, r]) => r.txt && (!r.admin || esAdmin()) && (!r.ver || r.ver()))
    .map(([k, r]) => `<a href="#${k}" class="${ruta() === k ? 'activo' : ''}">${r.ico || ''}${r.txt}</a>`).join('') +
    `<hr><span class="yo">${ICO.usuario}${h(S.yo.nombre)}</span><button id="miClave">${ICO.llave}Cambiar mi contraseña</button><button id="salir">${ICO.salir}Salir</button>`;
  $('#salir').onclick = () => Datos.salir();
  $('#miClave').onclick = cambiarMiClave;
}
const cerrarMenu = () => { $('#menuLista').hidden = true; $('#menuBtn').setAttribute('aria-expanded', 'false'); };
$('#menuBtn').onclick = e => {
  e.stopPropagation();
  const l = $('#menuLista'); l.hidden = !l.hidden;
  $('#menuBtn').setAttribute('aria-expanded', String(!l.hidden));
};
document.addEventListener('click', e => { if (!e.target.closest('#menuLista')) cerrarMenu(); });

const puedeVer = r => !!r && (!r.admin || esAdmin()) && (!r.ver || r.ver());
function ir() {
  if (!S.yo?.rol || !Object.values(S.listo).every(Boolean)) return;
  const r = RUTAS[ruta()];
  if (ruta() === 'viaje' && esRobot()) { location.hash = 'inicio'; return; } // el robot no carga viajes
  sincronizarBarra();
  (puedeVer(r) ? r.fn : pantallaInicio)();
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
    <div class="clave"><input name="clave" type="password" placeholder="Contraseña" autocomplete="current-password" required aria-label="Contraseña">
      <button type="button" class="ojo" id="ojo" aria-label="Mostrar contraseña" title="Mostrar contraseña">👁</button></div>
    <button class="primario">Entrar</button>
    <small>🔒 La sesión se cierra al cerrar la ventana</small>
  </form>`;
  $('#ojo').onclick = () => {
    const c = $('#fEntrar [name=clave]'), ver = c.type === 'password';
    c.type = ver ? 'text' : 'password';
    $('#ojo').classList.toggle('activo', ver);
    $('#ojo').setAttribute('aria-label', ver ? 'Ocultar contraseña' : 'Mostrar contraseña');
    c.focus();
  };
  $('#fEntrar').onsubmit = async e => {
    e.preventDefault();
    const f = new FormData(e.target), b = e.target.querySelector('.primario');
    b.disabled = true;
    try { await Datos.entrar(f.get('usuario').trim(), f.get('clave')); }
    catch (er) { aviso('Usuario o contraseña incorrectos.', true); }
    b.disabled = false;
  };
}

function pantallaSinPermiso() {
  $('#barra').hidden = true;
  $('#app').innerHTML = S.yo.bloqueado
    ? `<div class="login"><img src="img/ada.png" alt="ADA" class="logo"><h1>Usuario desactivado</h1>
    <p>El usuario <b>${h(deMail(S.yo.email))}</b> está desactivado. Habla con el administrador.</p>
    <button class="primario" id="salir2">Salir</button></div>`
    : `<div class="login"><img src="img/ada.png" alt="ADA" class="logo"><h1>Falta tu permiso</h1>
    <p>Entraste como <b>${h(deMail(S.yo.email))}</b>, pero tu usuario todavía no está habilitado. Pásale este código al administrador:</p>
    <p class="codigo">${h(S.yo.uid)}</p><button class="primario" id="salir2">Salir</button></div>`;
  $('#salir2').onclick = () => Datos.salir();
}

// ───────────── inicio ─────────────
function tarjetaViaje(v) {
  const e = estadoViaje(v), E = EST_VIAJE[e] || {};
  const ult = v.tramos?.at(-1) || {};
  const tramos = (v.tramos || []).map(t => {
    const p = estadoTramo(v, t);
    const vis = p.estado && p.estado !== 'noaplica';
    return `<li><span class="tf">${fechaAr(t.fecha).slice(0, 5)}</span>
      <span class="tr">${h(lugares(t.origenes))} → <b>${h(lugares(t.destinos))}</b> ${botonEmbarque(v, t)}
      ${t.aclaracion ? `<small class="det">${h(t.aclaracion)}</small>` : ''}
      ${t.entrega?.fecha ? `<small class="det ok">📦 Entregado el ${fechaAr(t.entrega.fecha)}${t.entrega.nota ? ' · ' + h(t.entrega.nota) : ''}</small>` : ''}
      ${puedeEntregar(v, t) && !esRobot() ? botonEntregar(v, t) : ''}</span>
      ${vis ? `<span class="estado mini e-${p.estado}" title="${ESTADOS[p.estado].txt}">${ESTADOS[p.estado].ico}</span>` : ''}</li>`;
  }).join('');
  const abierto = !v.cerrado && !esRobot();
  return `<article class="vcard b-${e}" tabindex="0" data-id="${h(v.id)}" title="Clic para ver el viaje completo">
    <div class="vc-top">
      <span class="avatar t-${v.tipo}">${h(iniciales(fletero(v.fletero)))}</span>
      <div class="vc-quien"><b>${h(fletero(v.fletero) || 'Sin transporte')}</b>
        <small>${h(TIPOS[v.tipo]?.corto || '')}${v.chofer ? ' · ' + h(chofer(v.chofer)) : ''}</small></div>
      <span class="estado e-${e}">${E.ico} ${E.txt}</span>
    </div>
    <div class="vc-ruta">${h(lugares(ult.origenes))} <span class="flecha">→</span> <b>${h(lugares(ult.destinos))}</b></div>
    <div class="vc-pie"><span class="pasos">${(v.tramos || []).map(t => `<i class="${estadoTramo(v, t).estado || ''}"></i>`).join('')}</span>
      <small><b>Inició ${fechaAr(v.tramos?.[0]?.fecha).slice(0, 5)}</b>${v.tramos.length > 1 ? ` · ${v.tramos.length} tramos` : ''}${v.recepcion?.fecha ? ` · recibido ${fechaAr(v.recepcion.fecha).slice(0, 5)}` : ` · ${hace(ult.fecha)}`}</small></div>
    <div class="vc-mas"><div>
      <ol class="tramos">${tramos}</ol>
      ${v.recepcion?.fecha ? `<p class="recibido">✅ Recibido en ADA el ${fechaAr(v.recepcion.fecha)}${v.recepcion.hr ? ` · HR ${h(v.recepcion.hr)}` : ''} <small>(cerrado por ${h(v.recepcion.por || '')})</small></p>` : ''}
      <div class="vc-acciones">
        ${abierto && siguePuede(v) ? `<a class="boton chico" href="#viaje?sigue=${encodeURIComponent(v.id)}">${ICO.mas} Sigue viaje</a>` : ''}
        ${esRobot() ? '' : `<a class="boton chico editar" href="#viaje?id=${encodeURIComponent(v.id)}">${ICO.lapiz} Editar</a>`}
        ${abierto ? `<button class="boton chico cerrar" data-id="${h(v.id)}">${ICO.ok} Cerrar viaje</button>` : ''}
        ${v.cerrado && (v.recepcion?.fecha || cierraEntrega(v)) && !esRobot() ? `<button class="boton chico reabrir" data-id="${h(v.id)}">↺ Reabrir viaje</button>` : ''}
      </div>
    </div></div>
  </article>`;
}

// Tramo sin N° de embarque: se carga ahí mismo (cuando se carga el viaje a veces todavía no se sabe).
function tarjetaSinEmbarque(x) {
  const v = x.viaje, p = S.cruce.porCarga[x.id] || {}, E = ESTADOS[p.estado];
  return `<article class="tcard">
    <div class="vc-top">
      <span class="avatar t-${v.tipo}">${h(iniciales(fletero(v.fletero)))}</span>
      <div class="vc-quien"><b>${h(fletero(v.fletero) || 'Sin transporte')}</b>
        <small>${h(TIPOS[v.tipo]?.corto || '')}${v.chofer ? ' · ' + h(chofer(v.chofer)) : ''} · tramo ${x.n + 1}/${v.tramos.length}</small></div>
      ${E && p.estado !== 'noaplica' ? `<span class="estado e-${p.estado}">${E.ico} ${E.txt}</span>` : ''}
    </div>
    <div class="vc-ruta"><span class="tf">${fechaAr(x.fecha).slice(0, 5)}</span> ${h(lugares(x.tramo.origenes))} <span class="flecha">→</span> <b>${h(lugares(x.tramo.destinos))}</b></div>
    ${esRobot() ? '' : `<form class="form-emb conboton" data-v="${h(v.id)}" data-t="${h(x.tramo.id)}">
      <input name="emb" placeholder="N° de embarque / HM" autocomplete="off" aria-label="N° de embarque">
      <button class="boton chico">Guardar</button></form>`}
  </article>`;
}

function pantallaInicio() {
  const abiertos = S.viajes.filter(v => !v.cerrado);
  const orden = (a, b) => EST_VIAJE[estadoViaje(a)].orden - EST_VIAJE[estadoViaje(b)].orden || a.ultima.localeCompare(b.ultima);
  const hace7 = sumarDias(hoy(), -7);
  const grupos = {
    faltan: { ico: ICO.reloj, txt: 'Pendientes', sub: 'por recibir en ADA', vacio: 'Nada pendiente. 👍',
      l: abiertos.filter(v => ['pendiente', 'demorado', 'sinrecepcion', 'sindatos'].includes(estadoViaje(v))).sort(orden) },
    ruta: { ico: ICO.ruta, txt: 'En ruta', sub: 'todavía no vuelve a base', vacio: 'Ningún viaje en ruta.',
      l: abiertos.filter(v => estadoViaje(v) === 'enruta').sort(orden) },
    ayer: { ico: ICO.calendario, txt: 'Ayer', sub: fechaAr(ayer()), vacio: 'Ayer no se registró nada.',
      l: S.viajes.filter(v => (v.tramos || []).some(t => t.fecha === ayer())).sort(orden) },
    visados: { ico: ICO.okc, txt: 'Cerrados', sub: 'últimos 7 días', vacio: 'Todavía no se cerró ningún viaje esta semana.',
      l: S.viajes.filter(v => v.cerrado && (v.recepcion?.fecha || v.ultima) >= hace7).sort((a, b) => b.ultima.localeCompare(a.ultima)) },
    sinemb: { ico: ICO.etiqueta, txt: 'Sin embarque', sub: null, vacio: 'Todos los tramos tienen su N° de embarque. 👍',
      tarjeta: tarjetaSinEmbarque,
      l: tramosPlanos(S.viajes).filter(x => x.fecha >= DESDE_HR && !(x.embarque || '').trim())
        .sort((a, b) => a.fecha.localeCompare(b.fecha) || (a.creada || 0) - (b.creada || 0)) },
  };
  grupos.sinemb.sub = grupos.sinemb.l.length ? 'falta el N°' : 'todos tienen su N°';
  const demorados = grupos.faltan.l.filter(v => ['demorado', 'sinrecepcion'].includes(estadoViaje(v))).length;
  const g = grupos[S.pestaña] || grupos.faltan;
  const h0 = new Date().getHours();
  const foco = document.activeElement?.name;
  $('#app').innerHTML = `
  <div class="saludo">
    <div><h1>${h0 < 12 ? 'Buen día' : h0 < 20 ? 'Buenas tardes' : 'Buenas noches'}, ${h(S.yo.nombre.split(' ')[0])}</h1>
      <p>${new Date().toLocaleDateString('es-AR', { weekday: 'long', day: 'numeric', month: 'long' })}
      ${S.cruce.hasta ? ` · HR recibidas hasta el <b>${fechaAr(S.cruce.hasta)}</b>` : ''}</p></div>
    ${esRobot() ? '' : `<a class="primario grande nuevo" href="#viaje">${ICO.mas} Nuevo viaje</a>`}
  </div>
  <div class="kpis" role="tablist">
    ${Object.entries(grupos).map(([k, x]) => `<button class="kpi k-${k} ${S.pestaña === k ? 'activo' : ''}" role="tab" aria-selected="${S.pestaña === k}" data-k="${k}">
      <span class="k-ico">${x.ico}</span><span class="k-num">${x.l.length}</span><span class="k-txt">${x.txt}<small>${x.sub}</small></span>
      ${k === 'faltan' && demorados ? `<span class="k-alerta">${demorados} demorado${demorados > 1 ? 's' : ''}</span>` : ''}</button>`).join('')}
  </div>
  <section class="lista-viajes" id="listaInicio"></section>`;
  const listar = () => {
    const B = S.busca.inicio, q = norm(B.q), busca = !!(q || B.desde || B.hasta);
    document.querySelectorAll('.kpi').forEach(b => b.classList.toggle('apagado', busca));
    if (busca) {
      // Sin "Desde" busca en todos los viajes: la primera vez baja también los viejos (normalmente solo hay 60 días).
      const piso = B.desde || '2000-01-01';
      if (piso < S.desde) { S.desde = piso; $('#listaInicio').innerHTML = '<p class="info">Buscando…</p>'; suscribir(); return; }
      const l = buscarViajes(q, B.desde, B.hasta);
      const rango = B.desde || B.hasta ? ` · ${B.desde ? 'desde el ' + fechaAr(B.desde) : ''}${B.desde && B.hasta ? ' ' : ''}${B.hasta ? 'hasta el ' + fechaAr(B.hasta) : ''}` : ' · todas las fechas';
      $('#listaInicio').innerHTML = `<p class="info">${l.length ? `${l.length} viaje${l.length > 1 ? 's' : ''}` : 'Ningún viaje'}${q ? ` con “${h(B.q.trim())}”` : ''}${rango}.</p>` +
        (l.length ? `<div class="grilla">${l.map(tarjetaViaje).join('')}</div>` : '');
      return;
    }
    $('#listaInicio').innerHTML = g.l.length ? `<div class="grilla">${g.l.map(g.tarjeta || tarjetaViaje).join('')}</div>` : `<div class="vacio-grande"><span>${g.ico}</span><p>${g.vacio}</p>
      ${S.viajes.length || esRobot() ? '' : `<a class="primario" href="#viaje">${ICO.mas} Cargar el primer viaje</a>`}</div>`;
    activarFormsEmb();
  };
  listarInicio = listar;
  listar();
  document.querySelectorAll('.kpi').forEach(b => (b.onclick = () => { S.pestaña = b.dataset.k; limpiarBusqueda(); pantallaInicio(); }));
}

// Buscador de la barra de arriba: busca en la pantalla en la que se está (en el detalle de un viaje, lleva a Inicio).
// fechas: si el botón "Fechas" filtra esa pantalla ("Todos los viajes" ya tiene sus propias fechas).
const BUSCADOR = {
  inicio: { txt: 'Buscar viaje: embarque, transporte, chofer, lugar…', fechas: true },
  viajes: { txt: 'Buscar en todos los viajes: embarque, chofer, lugar…' },
  hr: { txt: 'Buscar HR: embarque, transporte, lugar, factura…', fechas: true },
  facturacion: { txt: 'Buscar en facturación: HR, N° de factura, transporte, importe…', fechas: true },
  resumen: { txt: 'Buscar transporte…' },
  catalogos: { txt: 'Buscar transporte, lugar, chofer o usuario…' },
};
const pantallaBusca = () => (BUSCADOR[ruta()] && puedeVer(RUTAS[ruta()]) ? ruta() : 'inicio');
// ¿La fila pasa el buscador de la pantalla? Los importes se comparan con 4 cifras o más (si no, "209" traería de todo).
function pasaBusqueda(B, fecha, textos, importes = []) {
  if (B.desde && fecha < B.desde || B.hasta && fecha > B.hasta) return false;
  const q = norm(B.q); if (!q) return true;
  if (norm(textos.join(' ')).includes(q)) return true;
  const n = q.replace(/ /g, '');
  return /^\d{4,}$/.test(n) && importes.some(i => String(Math.round(i || 0)).includes(n));
}
const hayBusqueda = B => !!(norm(B.q) || B.desde || B.hasta);
const textosTramo = x => (x ? [fletero(x.fletero), chofer(x.viaje.chofer), lugares(x.tramo.origenes), lugares(x.tramo.destinos)] : []);

let listarInicio = null, limpiarBusqueda = () => {}, sincronizarBarra = () => {};
{
  const bb = $('#buscarBarra'), fb = $('#fechasBtn'), pop = $('#fechasPop'), de = $('#bDesde'), ha = $('#bHasta');
  const abrir = si => { pop.hidden = !si; fb.setAttribute('aria-expanded', String(si)); };
  const pintarFechas = B => {
    const corta = f => fechaAr(f).slice(0, 5);
    $('#fechasTxt').textContent = B.desde || B.hasta ? `${B.desde ? corta(B.desde) : '…'} a ${B.hasta ? corta(B.hasta) : 'hoy'}` : 'Fechas';
    fb.classList.toggle('activo', !!(B.desde || B.hasta));
  };
  // Pone en la barra lo buscado en la pantalla actual. En el formulario de un viaje no se muestra (se perdería lo escrito).
  sincronizarBarra = () => {
    const k = pantallaBusca(), B = S.busca[k];
    if (bb.value !== B.q) bb.value = B.q;
    if (document.activeElement !== de && de.value !== B.desde) de.value = B.desde;
    if (document.activeElement !== ha && ha.value !== B.hasta) ha.value = B.hasta;
    bb.placeholder = BUSCADOR[k].txt; bb.setAttribute('aria-label', BUSCADOR[k].txt.replace(/[:…].*$/, ''));
    fb.hidden = !BUSCADOR[k].fechas; if (fb.hidden) abrir(false);
    document.querySelector('.busca-barra').classList.toggle('sin-uso', ruta() === 'viaje');
    pintarFechas(B);
  };
  const buscar = () => {
    const k = pantallaBusca(), B = S.busca[k];
    Object.assign(B, { q: bb.value, desde: de.value, hasta: ha.value });
    pintarFechas(B);
    if (ruta() === 'detalle') { if (hayBusqueda(B)) location.hash = 'inicio'; return; }
    if (k === 'inicio') return listarInicio?.();
    if (k === 'hr' && hayBusqueda(B)) bajarTodasLasHR();
    if (k === 'catalogos') return filtrarCatalogos();   // no se redibuja: se puede estar editando
    ir();
  };
  bb.oninput = buscar;
  bb.onkeydown = e => {
    if (e.key === 'Escape') { bb.value = ''; buscar(); }
    if (e.key === 'Enter') bb.blur();
  };
  // Botón de fechas al lado del buscador: abre Desde / Hasta
  fb.onclick = e => { e.stopPropagation(); abrir(pop.hidden); };
  document.addEventListener('click', e => { if (!e.target.closest('.busca-barra')) abrir(false); });
  de.onchange = ha.onchange = buscar;
  $('#fechasBorrar').onclick = () => { de.value = ha.value = ''; buscar(); abrir(false); };
  limpiarBusqueda = () => { bb.value = de.value = ha.value = ''; buscar(); };
}

// Buscador de Inicio: todos los viajes (con algún tramo entre Desde y Hasta, si se ponen) (abiertos y cerrados), los más nuevos primero.
function buscarViajes(q, desde, hasta) {
  return S.viajes.filter(v => (!desde && !hasta || (v.tramos || []).some(t => (!desde || t.fecha >= desde) && (!hasta || t.fecha <= hasta))) &&
    norm([fletero(v.fletero), chofer(v.chofer), TIPOS[v.tipo]?.nombre, v.recepcion?.hr, v.usuario?.nombre,
    ...(v.tramos || []).flatMap(t => [lugares(t.origenes), lugares(t.destinos), t.embarque, t.aclaracion, t.entrega?.nota])].join(' ')).includes(q))
    .sort((a, b) => (b.ultima || '').localeCompare(a.ultima || ''));
}

function activarFormsEmb() {
  document.querySelectorAll('.form-emb').forEach(f => (f.onsubmit = async e => {
    e.preventDefault();
    const emb = f.emb.value.trim();
    if (!emb) return aviso('Escribe el N° de embarque.', true);
    const v = S.viajes.find(x => x.id === f.dataset.v); if (!v) return;
    const tramos = v.tramos.map(t => (t.id === f.dataset.t ? { ...t, embarque: emb } : t));
    f.querySelector('button').disabled = true;
    try { await Datos.guardarViaje({ id: v.id, tramos }, S.yo); aviso(`N° ${emb} guardado ✔`); }
    catch (er) { aviso('No se pudo guardar: ' + er.message, true); f.querySelector('button').disabled = false; }
  }));
}

// Enter pasa al campo siguiente (como Tab). En el último campo, Enter hace lo de siempre (guardar / entrar).
document.addEventListener('keydown', e => {
  if (e.key !== 'Enter' || e.shiftKey || e.ctrlKey || e.altKey || e.isComposing) return;
  const el = e.target;
  const f = el.closest?.('form');
  if (!f || !el.matches('input, select') || ['checkbox', 'radio', 'submit', 'button'].includes(el.type)) return;
  const campos = [...f.querySelectorAll('input, select, textarea')].filter(x =>
    !x.disabled && x.offsetParent !== null && !['checkbox', 'radio', 'hidden', 'submit', 'button'].includes(x.type));
  const i = campos.indexOf(el);
  if (i < 0 || i === campos.length - 1) return;
  e.preventDefault();
  campos[i + 1].focus(); // al salir del campo, el navegador dispara su "change" solo
  campos[i + 1].select?.();
});

document.addEventListener('click', async e => {
  const t = e.target.closest('.cerrar');
  if (t) { cerrarViaje(S.viajes.find(v => v.id === t.dataset.id)); return; }
  const ra = e.target.closest('.reabrir');
  if (ra) { reabrirViaje(S.viajes.find(v => v.id === ra.dataset.id)); return; }
  const pe = e.target.closest('.poner-emb');
  if (pe) { const v = S.viajes.find(x => x.id === pe.dataset.v); ponerEmbarque(v, v?.tramos.find(x => x.id === pe.dataset.t)); return; }
  const en = e.target.closest('.entregar');
  if (en) { const v = S.viajes.find(x => x.id === en.dataset.v); marcarEntregado(v, v?.tramos.find(x => x.id === en.dataset.t)); return; }
  // Clic (o tocar) en la tarjeta: abre el viaje completo.
  const c = e.target.closest('.vcard');
  if (c && !e.target.closest('a, button')) location.hash = 'detalle?id=' + encodeURIComponent(c.dataset.id);
});
document.addEventListener('keydown', e => {
  if (e.key === 'Enter' && e.target.matches?.('.vcard')) location.hash = 'detalle?id=' + encodeURIComponent(e.target.dataset.id);
});

// ───────────── viaje completo ─────────────
function pantallaDetalle() {
  const v = S.viajes.find(x => x.id === params().get('id'));
  const volver = `<button class="volver" id="volver">‹ Volver</button>`;
  if (!v) {
    $('#app').innerHTML = `<section class="tarjeta">${volver}<p class="vacio">No encontré ese viaje (puede ser de hace más de ${S.desde ? 'los días cargados' : 'un tiempo'}).</p></section>`;
  } else {
    const e = estadoViaje(v), E = EST_VIAJE[e] || {};
    const tr = v.tramos || [], primero = tr[0] || {}, abierto = !v.cerrado && !esRobot();
    const fx = puedeFacturar() ? facturaPorHR() : {};
    $('#app').innerHTML = `
    <section class="tarjeta detalle b-${e}">
      ${volver}
      <div class="det-cab">
        <span class="avatar t-${v.tipo}">${h(iniciales(fletero(v.fletero)))}</span>
        <div class="vc-quien"><h2>${h(fletero(v.fletero) || 'Sin transporte')}</h2>
          <small>${h(TIPOS[v.tipo]?.nombre || '')}${v.chofer ? ' · Chofer: ' + h(chofer(v.chofer)) : ''}</small></div>
        <span class="estado e-${e}">${E.ico} ${E.txt}</span>
      </div>
      <dl class="det-datos">
        <div><dt>Inició</dt><dd>${fechaAr(primero.fecha)}</dd></div>
        <div><dt>Recorrido</dt><dd>${h(lugares(primero.origenes))} → ${tr.map(t => h(lugares(t.destinos))).join(' → ')}</dd></div>
        <div><dt>Tramos</dt><dd>${tr.length}</dd></div>
        <div><dt>Recibido en ADA</dt><dd>${v.recepcion?.fecha ? `${fechaAr(v.recepcion.fecha)}${v.recepcion.hr ? ' · HR ' + h(v.recepcion.hr) : ''}` : (v.cerrado ? 'Sí (por la planilla de HR)' : 'Todavía no')}</dd></div>
        ${puedeFacturar() ? `<div><dt>Facturación</dt><dd>${estadoFactura(tr.flatMap(t => recsFactura(v, t)), fx)}</dd></div>` : ''}
      </dl>
      <h3>Tramos</h3>
      <div class="tabla"><table><thead><tr><th>#</th><th>Fecha</th><th>Origen</th><th>Destino</th><th>Embarque</th><th>Observación</th><th>Estado</th>${puedeFacturar() ? '<th>Factura</th>' : ''}<th></th></tr></thead><tbody>
        ${tr.map((t, i) => {
          const k = claveTramo(v, t);
          return `<tr>
          <td data-t="Tramo">${i + 1}${i ? ' <small>sigue viaje</small>' : ''}</td>
          <td data-t="Fecha">${fechaAr(t.fecha)}</td>
          <td data-t="Origen">${h(lugares(t.origenes))}</td>
          <td data-t="Destino"><b>${h(lugares(t.destinos))}</b></td>
          <td data-t="Embarque">${botonEmbarque(v, t)}</td>
          <td data-t="Observación" class="acl">${h(t.aclaracion || '')}</td>
          <td data-t="Estado"><div>${celdaEstado(k, true)}</div></td>
          ${puedeFacturar() ? `<td data-t="Factura"><div>${estadoFactura(recsFactura(v, t), fx, true)}</div></td>` : ''}
          <td class="acciones">${puedeEntregar(v, t) && !esRobot() ? botonEntregar(v, t) : ''}</td></tr>`;
        }).join('')}</tbody></table></div>
      <div class="vc-acciones det-acciones">
        ${abierto && siguePuede(v) ? `<a class="boton" href="#viaje?sigue=${encodeURIComponent(v.id)}">${ICO.mas} Sigue viaje (agregar tramo)</a>` : ''}
        ${esRobot() ? '' : `<a class="boton editar" href="#viaje?id=${encodeURIComponent(v.id)}">${ICO.lapiz} Editar</a>`}
        ${abierto ? `<button class="boton cerrar" data-id="${h(v.id)}">${ICO.ok} Cerrar viaje</button>` : ''}
        ${v.cerrado && (v.recepcion?.fecha || cierraEntrega(v)) && !esRobot() ? `<button class="boton reabrir" data-id="${h(v.id)}">↺ Reabrir viaje</button>` : ''}
      </div>
    </section>`;
  }
  $('#volver').onclick = () => (history.length > 1 ? history.back() : (location.hash = 'inicio'));
}

// Cerrar viaje = se recibió en ADA (visado a mano, con la fecha de recepción).
function cerrarViaje(v) {
  if (!v) return;
  const t = v.tramos.at(-1);
  // El N° de HR sale del embarque ya cargado (el del último tramo que lo tenga); se puede cambiar.
  const emb = [...v.tramos].reverse().find(x => x.embarque)?.embarque || '';
  const d = $('#dlg');
  d.innerHTML = `<form method="dialog" id="fCerrar">
    <h2>${ICO.okc} Cerrar viaje</h2>
    <p>Confirma que <b>${h(fletero(v.fletero))}</b> llegó y se <b>recibió en ADA</b>. Queda visado.</p>
    <p class="info">Último tramo: ${fechaAr(t.fecha)} · ${h(lugares(t.origenes))} → ${h(lugares(t.destinos))}${t.entrega?.fecha ? ` · entregado el ${fechaAr(t.entrega.fecha)}` : ''}.
      Visado si llega en ${LIMITE_HS} hs desde ${t.entrega?.fecha ? 'la entrega' : 'la carga'}.</p>
    <div class="fila2">
      <label>Fecha de recepción en ADA <input type="date" name="fecha" value="${hoy()}" min="${t.fecha}" max="${hoy()}" required></label>
      <label>N° de HR / embarque <small>${emb ? '(del viaje)' : '(si lo tienes)'}</small><input name="hr" value="${h(emb)}" placeholder="ej. 5530"></label>
    </div>
    <div class="botones"><button class="primario" value="ok">Sí, cerrar viaje</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
  </form>`;
  const f = $('#fCerrar');
  d.onclose = async () => {
    if (d.returnValue !== 'ok' || !f.fecha.value) return;
    const dd = diasHabiles(desdeCuando(t), f.fecha.value);
    try {
      await Datos.guardarViaje({ id: v.id, cerrado: true, recepcion: { fecha: f.fecha.value, hr: f.hr.value.trim(), por: S.yo.nombre } }, S.yo);
      aviso(dd * 24 <= LIMITE_HS ? 'Viaje cerrado: entregado en ADA ✔' : `Viaje cerrado: entregado en ADA con demora (${dd} días).`);
    } catch (er) { aviso('No se pudo cerrar: ' + er.message, true); }
  };
  d.showModal();
}

// Reabrir = deshacer un "Cerrar viaje" hecho por error: vuelve a estar en ruta / pendiente.
// (Si la planilla de HR ya muestra la recepción en ADA, se vuelve a cerrar solo.)
async function reabrirViaje(v) {
  if (!v) return;
  const ent = cierraEntrega(v), t = v.tramos.at(-1);
  if (!confirm(`¿Reabrir el viaje de ${fletero(v.fletero) || 'este transporte'}? ` + (ent
    ? `Se borra la entrega al cliente del ${fechaAr(t.entrega.fecha)}.` : `Se borra la recepción en ADA del ${fechaAr(v.recepcion?.fecha)}.`))) return;
  try {
    await Datos.guardarViaje(ent ? { id: v.id, cerrado: false, tramos: v.tramos.map(x => x.id === t.id ? { ...x, entrega: null } : x) }
      : { id: v.id, cerrado: false, recepcion: null }, S.yo);
    aviso('Viaje reabierto.');
  } catch (er) { aviso('No se pudo reabrir: ' + er.message, true); }
}

// ───────────── nuevo viaje / editar / sigue viaje ─────────────
// Campo para escribir con sugerencias (transporte, chofer o lugar). data-id = el elegido; si lo escrito no existe,
// al salir del campo pregunta si se guarda como nuevo.
function htmlCombo(tipo, id, nombre, extra = '') {
  return `<input class="combo" data-tipo="${tipo}" data-id="${h(id || '')}" value="${h(nombre || '')}" list="dl-${tipo}"
    autocomplete="off" placeholder="Escribir o elegir…" ${extra}>`;
}
const filaLugar = (id, quitar) => `<div class="conboton">${htmlCombo('lugares', id, lugar(id)?.nombre, 'aria-label="Lugar"')}
  <button type="button" class="boton mas-lugar" title="Agregar un lugar nuevo">＋</button>
  ${quitar ? '<button type="button" class="boton quitar-lugar" title="Quitar">✕</button>' : ''}</div>`;

// Lista de lugares (origen o destino) con su ＋ y "otro más".
function campoLugares(campo, ids) {
  const vals = ids.length ? ids : [''];
  return `<div class="lugares" data-campo="${campo}">${vals.map((id, i) => filaLugar(id, i > 0)).join('')}
    <button type="button" class="boton mini sutil otro-lugar">${ICO.mas} otro ${campo === 'origenes' ? 'lugar de carga' : 'destino'}</button></div>`;
}

function htmlTramo(t, n, total, tipo) {
  const resumen = `${fechaAr(t.fecha).slice(0, 5)} · ${lugares(t.origenes) || '¿origen?'} → ${lugares(t.destinos) || '¿destino?'}`;
  return `<details class="tramo" data-tid="${h(t.id)}" ${n === total - 1 ? 'open' : ''}>
    <summary><b>Tramo ${n + 1}</b>${n ? ' · sigue viaje' : ''} <span class="res">${h(resumen)}</span></summary>
    ${total > 1 ? `<button type="button" class="boton mini peligro quitar">${ICO.tacho} Quitar tramo</button>` : ''}
    <div class="fila3">
      <label>Fecha de carga <input type="date" name="fecha" value="${h(t.fecha)}" max="${sumarDias(hoy(), 1)}"></label>
      <div class="campo"><span class="etq">Origen <small>(dónde carga)</small></span>${campoLugares('origenes', t.origenes || [])}</div>
      <div class="campo"><span class="etq">Destino</span>${campoLugares('destinos', t.destinos || [])}</div>
    </div>
    <div class="fila-extra ${t.entrega?.fecha || esDirecto(t) ? 'con-entrega' : ''}">
      <label>N° de embarque / HM <small>(si lo tienes)</small><input name="embarque" value="${h(t.embarque || '')}" placeholder="ej. 5530"></label>
      <label>Observación <input name="aclaracion" value="${h(t.aclaracion || '')}" placeholder="pallets, posiciones, compartido…"></label>
      ${t.entrega?.fecha || esDirecto(t) ? `<label>📦 Fecha de entrega <small>(vacía = sin entregar)</small>
        <input type="date" name="entrega" value="${h(t.entrega?.fecha || '')}" min="${h(t.fecha)}" max="${hoy()}"></label>` : ''}
    </div>
  </details>`;
}

function pantallaViaje() {
  const q = params();
  const base = S.viajes.find(v => v.id === (q.get('id') || q.get('sigue')));
  if ((q.get('id') || q.get('sigue')) && !base) { location.hash = 'inicio'; return; }
  const sigue = !!q.get('sigue');
  const v = base ? JSON.parse(JSON.stringify(base)) : { tipo: 'ada', fletero: '', chofer: '', tramos: [] };
  const sugerido = prev => (prev?.destinos || []).filter(d => d !== 'adactes' && lugar(d)?.zona !== 'cli');
  if (!base) v.tramos.push({ id: nuevoId(), fecha: hoy(), origenes: [], destinos: [] });
  if (sigue) v.tramos.push({ id: nuevoId(), fecha: hoy(), origenes: sugerido(v.tramos.at(-1)), destinos: [] });

  $('#app').innerHTML = `
  <form class="tarjeta formviaje" id="fViaje" autocomplete="off" novalidate>
    <div class="titulo"><h2>${sigue ? ICO.mas + ' Sigue viaje' : base ? ICO.lapiz + ' Editar viaje' : ICO.camion + ' Nuevo viaje'}</h2><a class="volver" href="#inicio">‹ Volver</a></div>
    <div class="segmento" role="radiogroup" aria-label="Tipo">
      ${Object.entries(TIPOS).map(([k, t]) => `<label><input type="radio" name="tipo" value="${k}" ${v.tipo === k ? 'checked' : ''}> ${t.nombre}</label>`).join('')}
    </div>
    <div class="fila2">
      <div class="campo"><span class="etq">Transporte</span><div class="conboton">${htmlCombo('fleteros', v.fletero, fletero(v.fletero), 'name="fletero" aria-label="Transporte"')}<button type="button" class="boton" id="nuevoFletero" title="Agregar transporte">＋</button></div></div>
      <div class="campo"><span class="etq">Chofer</span><div class="conboton">${htmlCombo('choferes', v.chofer, chofer(v.chofer), 'name="chofer" aria-label="Chofer"')}<button type="button" class="boton" id="nuevoChofer" title="Agregar chofer">＋</button></div></div>
    </div>
    <datalist id="dl-fleteros"></datalist><datalist id="dl-choferes"></datalist><datalist id="dl-lugares"></datalist>
    <div id="tramos"></div>
    <button type="button" class="boton ancho" id="masTramo">${ICO.mas} Sigue viaje (agregar tramo)</button>
    <div class="botones">
      <button class="primario">${ICO.ok} Guardar viaje</button>
      <a class="boton" href="#inicio">Cancelar</a>
      ${base && (esAdmin() || base.usuario?.uid === S.yo.uid) ? '<button type="button" class="boton peligro" id="borrar">Borrar viaje</button>' : ''}
    </div>
  </form>`;

  const f = $('#fViaje');
  const tipo = () => f.tipo.value;
  const cFletero = f.querySelector('[name=fletero]'), cChofer = f.querySelector('[name=chofer]');
  const leerCampo = (box, campo) => {
    const c = box.querySelector(`[data-campo=${campo}]`);
    return [...new Set([...c.querySelectorAll('.combo')].map(i => i.dataset.id).filter(Boolean))];
  };
  // Entregas ya marcadas: al editar se conservan (con su observación y quién la marcó); la fecha se puede cambiar.
  const entregas = Object.fromEntries(v.tramos.filter(t => t.entrega?.fecha).map(t => [t.id, t.entrega]));
  const leerTramos = () => [...f.querySelectorAll('.tramo')].map(box => {
    const id = box.dataset.tid, fe = box.querySelector('[name=entrega]')?.value;
    const t = {
      id, fecha: box.querySelector('[name=fecha]').value,
      origenes: leerCampo(box, 'origenes'), destinos: leerCampo(box, 'destinos'),
      embarque: box.querySelector('[name=embarque]').value.trim(), aclaracion: box.querySelector('[name=aclaracion]').value.trim(),
    };
    if (fe) t.entrega = { ...(entregas[id] || { por: S.yo.nombre }), fecha: fe };
    else if (fe === undefined && entregas[id]) t.entrega = entregas[id];
    if (t.entrega) entregas[id] = t.entrega;
    return t;
  });
  const dibujarTramos = l => {
    $('#tramos').innerHTML = l.map((t, n) => htmlTramo(t, n, l.length, tipo())).join('');
    if (l.length > 1) [...f.querySelectorAll('.tramo')].at(-1)?.scrollIntoView({ block: 'start' });
  };
  // ── campos para escribir (transporte, chofer, lugares) ──
  const candidatos = tipo => tipo === 'fleteros' ? S.fleteros
    : tipo === 'choferes' ? S.choferes.filter(c => c.fletero === cFletero.dataset.id) : todosLugares();
  const zonaDe = id => ZONAS.find(z => z.id === id)?.nombre || '';
  const listas = () => {
    if (!document.body.contains(f)) return;                 // ya se salió del formulario
    $('#dl-fleteros').innerHTML = visibles(S.fleteros).map(x => `<option value="${h(x.nombre)}">`).join('');
    $('#dl-choferes').innerHTML = visibles(candidatos('choferes')).map(x => `<option value="${h(x.nombre)}">`).join('');
    $('#dl-lugares').innerHTML = visibles(todosLugares()).map(x => `<option value="${h(x.nombre)}">${h(zonaDe(x.zona))}</option>`).join('');
    cChofer.placeholder = cFletero.dataset.id ? 'Escribir o elegir…' : 'Primero el transporte';
  };
  const elegir = (inp, id) => {
    const anterior = inp.dataset.id;
    inp.dataset.id = id || '';
    inp.value = id ? (candidatos(inp.dataset.tipo).find(x => x.id === id)?.nombre || inp.value) : inp.value;
    inp.classList.toggle('falta', !id && !!inp.value.trim());
    if (inp === cFletero && anterior !== inp.dataset.id) {      // otro transporte: el chofer tiene que ser de ese
      if (!candidatos('choferes').some(c => c.id === cChofer.dataset.id)) { cChofer.dataset.id = ''; cChofer.value = ''; cChofer.classList.remove('falta'); }
    }
    listas();
  };
  // Lo escrito: si existe, se elige; si no, pregunta si se guarda como nuevo.
  const resolverAhora = async inp => {
    const txt = inp.value.trim(), tipo = inp.dataset.tipo;
    if (!txt) return elegir(inp, '');
    const ya = candidatos(tipo).find(x => norm(x.nombre) === norm(txt));
    if (ya) return elegir(inp, ya.id);
    if (tipo === 'choferes' && !cFletero.dataset.id) { aviso('Elige primero el transporte.', true); inp.value = ''; return elegir(inp, ''); }
    const i = await agregarRecurso(tipo, { nombre: txt, zona: 'bsas', fletero: cFletero.dataset.id });
    elegir(inp, i || '');
  };
  const resolver = inp => (inp._p ||= resolverAhora(inp).finally(() => { inp._p = null; }));
  f.addEventListener('input', e => {
    const inp = e.target.closest('.combo'); if (!inp) return;
    const actual = candidatos(inp.dataset.tipo).find(x => x.id === inp.dataset.id);
    if (!actual || norm(actual.nombre) !== norm(inp.value)) inp.dataset.id = '';   // se cambió lo escrito
    inp.classList.remove('falta');
  });
  f.addEventListener('change', e => { const inp = e.target.closest('.combo'); if (inp) resolver(inp); });
  dibujarTramos(v.tramos);
  listas();

  $('#nuevoFletero').onclick = async () => {
    const i = await agregarRecurso('fleteros');
    if (i) elegir(cFletero, i);
  };
  $('#nuevoChofer').onclick = async () => {
    if (!cFletero.dataset.id) return aviso('Elige primero el transporte.', true);
    const i = await agregarRecurso('choferes', { fletero: cFletero.dataset.id });
    if (i) elegir(cChofer, i);
  };
  f.addEventListener('click', async e => {
    const t = e.target;
    if (t.closest('.quitar')) {
      if (!confirm('¿Quitar este tramo?')) return;
      t.closest('.tramo').remove(); dibujarTramos(leerTramos()); return;
    }
    if (t.closest('.otro-lugar')) {
      t.insertAdjacentHTML('beforebegin', filaLugar('', true));
      t.previousElementSibling.querySelector('.combo').focus();
      return;
    }
    if (t.closest('.quitar-lugar')) { t.closest('.conboton').remove(); return; }
    if (t.closest('.mas-lugar')) {
      const inp = t.closest('.conboton').querySelector('.combo');
      const i = await agregarRecurso('lugares', { zona: 'bsas' });
      if (i) elegir(inp, i);
    }
  });
  f.querySelectorAll('[name=tipo]').forEach(r => (r.onchange = () => {
    const l = leerTramos();
    // Tercero: normalmente carga en Buenos Aires y viene a ADA, se propone ese destino.
    if (r.value === 'tercero') { if (!l[0].destinos.length) l[0].destinos = ['adactes']; }
    else if (l.length === 1 && l[0].destinos.join() === 'adactes') l[0].destinos = [];
    dibujarTramos(l);
  }));
  $('#masTramo').onclick = () => {
    const l = leerTramos();
    l.push({ id: nuevoId(), fecha: hoy(), origenes: sugerido(l.at(-1)), destinos: [] });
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
    // termina de resolver lo que se escribió (y pregunta por lo que no existe) antes de guardar
    for (const inp of f.querySelectorAll('.combo')) {
      if (inp._p) await inp._p;
      if (inp.value.trim() && !inp.dataset.id) await resolver(inp);
    }
    const sinGuardar = [...f.querySelectorAll('.combo')].find(i => i.value.trim() && !i.dataset.id);
    if (sinGuardar) { sinGuardar.focus(); return aviso(`"${sinGuardar.value.trim()}" no está guardado: elige uno de la lista o guárdalo.`, true); }
    if (!cFletero.dataset.id) return aviso('Escribe o elige el transporte.', true);
    const tramos = leerTramos();
    const mal = tramos.findIndex(t => !t.origenes.length || !t.destinos.length || !t.fecha);
    if (mal >= 0) { f.querySelectorAll('.tramo')[mal].open = true; return aviso(`Tramo ${mal + 1}: falta la fecha, el origen o el destino.`, true); }
    const viaje = {
      tipo: tipo(), fletero: cFletero.dataset.id, chofer: cChofer.dataset.id, tramos,
      ultima: tramos.reduce((m, t) => (t.fecha > m ? t.fecha : m), ''),
      cerrado: sigue ? false : (base?.cerrado ?? false),
    };
    if (sigue && base?.recepcion) viaje.recepcion = null; // sigue viaje: deja de estar recibido
    if (base) viaje.id = base.id;
    const btn = f.querySelector('.primario'); btn.disabled = true;
    try {
      await Datos.guardarViaje(viaje, S.yo);
      // al volver al inicio, mostrar la pestaña donde quedó el viaje
      S.pestaña = vaABase(tramos.at(-1)) ? 'faltan' : 'ruta';
      aviso('Viaje guardado ✔');
      location.hash = 'inicio';
    } catch (er) { aviso('No se pudo guardar: ' + er.message, true); btn.disabled = false; }
  };
}

// ───────────── todos los viajes (un renglón por tramo) ─────────────
// Facturación de un tramo: 'pend' (falta facturar alguna de sus HR), 'fact' (todo facturado) o '' (todavía no se entregó).
function facturacionTramo(x, fx) {
  const recs = recsFactura(x.viaje, x.tramo).filter(r => fx[r.id] || !r.fecha || r.fecha >= DESDE_HR);
  return !recs.length ? '' : recs.every(r => fx[r.id]) ? 'fact' : 'pend';
}
// Tramos que cumplen los filtros, sin contar el de estado ni el de facturación (esos van aparte, para las cantidades).
function filtrar(fx) {
  const F = S.filtro, txt = norm(S.busca.viajes.q);
  return tramosPlanos(S.viajes).filter(x =>
    (!F.desde || x.fecha >= F.desde) && (!F.hasta || x.fecha <= F.hasta) &&
    (!F.fletero || x.fletero === F.fletero) && (!F.tipo || x.viaje.tipo === F.tipo) &&
    (!txt || norm([fletero(x.fletero), chofer(x.viaje.chofer), lugares(x.tramo.origenes), lugares(x.tramo.destinos), x.embarque, x.tramo.aclaracion,
      ...recsFactura(x.viaje, x.tramo).flatMap(r => [r.embarque, fx[r.id]?.numero])].join(' ')).includes(txt))
  ).sort((a, b) => b.fecha.localeCompare(a.fecha) || (b.creada || 0) - (a.creada || 0));
}

function celdaEstado(id, sinQuien) {
  const p = S.cruce.porCarga[id] || {};
  const e = ESTADOS[p.estado] || { ico: '', txt: '' };
  let det = '';
  if (p.recepciones?.length) {
    // los días van al lado de la primera HR que llegó, que es la que se usa para medir la demora
    const primera = p.recepciones.reduce((a, r) => (r.fecha < a.fecha ? r : a));
    det = p.recepciones.map(r => `HR ${h(r.embarque)} · ${fechaAr(r.fecha)}` +
      (r === primera && p.dias > 0 ? ` · ${p.dias} día${p.dias > 1 ? 's' : ''}` : '') +
      (p.otroFletero?.includes(r.id) ? `<br><span class="alerta">Esa HR dice otro transporte: ${h(r.fletero)}</span>` : '')).join('<br>') +
      (p.via === 'fletero' ? ' <span class="nota" title="Cruzado por transporte y fecha (sin N° de embarque)">≈</span>' : '') +
      (p.via === 'manual' || p.manual ? `<br><span class="nota">Cerrado a mano${p.por && !sinQuien ? ' por ' + h(p.por) : ''}</span>` : '');
  } else if (['demorado', 'sinrecepcion'].includes(p.estado)) det = `${p.dias} días sin recepción`;
  if (p.entrega) det = `El ${fechaAr(p.entrega.fecha)}${p.dias > 0 ? ` · ${p.dias} día${p.dias > 1 ? 's' : ''}` : ''}` +
    (p.entrega.nota ? `<br>${h(p.entrega.nota)}` : '') + (p.entrega.por && !sinQuien ? `<br><span class="nota">por ${h(p.entrega.por)}</span>` : '');
  return `<span class="estado e-${p.estado}">${e.ico} ${e.txt}</span>${det ? `<small class="det">${det}</small>` : ''}`;
}

function pantallaViajes() {
  const F = S.filtro, B = S.busca.viajes, conFac = puedeFacturar(), fx = conFac ? facturaPorHR() : {};
  const todos = filtrar(fx), estadoDe = x => S.cruce.porCarga[x.id]?.estado;
  const conFactura = l => l.filter(x => !conFac || !F.fac || facturacionTramo(x, fx) === F.fac);
  const conEstado = l => l.filter(x => !F.estado || estadoDe(x) === F.estado);
  const deFac = conFactura(todos), deEstado = conEstado(todos), lista = conEstado(deFac);
  const cuenta = {};
  deFac.forEach(x => { const e = estadoDe(x); cuenta[e] = (cuenta[e] || 0) + 1; });
  const firma = JSON.stringify([F.desde, F.hasta, F.fletero, F.tipo, F.estado, F.fac, B.q, porPagina()]);
  if (firma !== F.firma) { F.firma = firma; F.pag = 1; }          // cambió un filtro: vuelve a la página 1
  const g = paginar(lista, F.pag);
  F.pag = g.p;
  const tarjeta = (k, clase, icono, txt, sub) => `<button type="button" class="kpi ${clase} ${(F.fac || '') === k ? 'activo' : ''}" aria-pressed="${(F.fac || '') === k}" data-fac="${k}">
    <span class="k-ico">${icono}</span><span class="k-num">${k ? deEstado.filter(x => facturacionTramo(x, fx) === k).length : deEstado.length}</span><span class="k-txt">${txt}<small>${sub}</small></span></button>`;
  const factura = x => facturacionTramo(x, fx) ? estadoFactura(recsFactura(x.viaje, x.tramo), fx, true)
    : '<span class="nota" title="Se factura cuando se entrega">—</span>';

  // Al redibujar se conserva el cursor del buscador y el foco de los filtros, las tarjetas y las páginas.
  const act = document.activeElement, cursor = act?.id === 'buscarViajes' ? act.selectionStart : null;
  const foco = act?.id === 'porPagina' ? '#porPagina' : act?.dataset?.fac !== undefined ? `[data-fac="${act.dataset.fac}"]`
    : act?.name && act.closest('#fFiltro') ? `#fFiltro [name=${act.name}]` : null;
  $('#app').innerHTML = `
  <div class="titulo"><h1>${ICO.lista} Todos los viajes</h1><button class="boton" id="excel">${ICO.descarga} Exportar a Excel</button></div>
  ${conFac ? `<div class="kpis kpis-viajes">
    ${tarjeta('', 'k-ruta', ICO.camion, 'Todos', 'un renglón por tramo')}
    ${tarjeta('pend', 'k-faltan', ICO.reloj, 'Pendientes de facturar', F.desde ? `entregados, cargados desde el ${fechaAr(F.desde).slice(0, 5)}` : 'ya entregados')}
    ${tarjeta('fact', 'k-visados', ICO.okc, 'Facturados', 'con factura cargada')}
  </div>` : ''}
  <section class="tarjeta">
    <form class="filtros filtros-viajes" id="fFiltro">
      <label class="f-buscar">Buscar <input type="search" id="buscarViajes" value="${h(B.q)}" placeholder="Embarque, chofer, lugar…" autocomplete="off"></label>
      <label>Desde <input type="date" name="desde" value="${h(F.desde)}"></label>
      <label>Hasta <input type="date" name="hasta" value="${h(F.hasta)}"></label>
      <label>Tipo <select name="tipo"><option value="">Todos</option>${Object.entries(TIPOS).map(([k, t]) => `<option value="${k}" ${F.tipo === k ? 'selected' : ''}>${t.nombre}</option>`).join('')}</select></label>
      <label>Transporte <select name="fletero"><option value="">Todos</option>
        ${visibles(S.fleteros).map(f => `<option value="${h(f.id)}" ${F.fletero === f.id ? 'selected' : ''}>${h(f.nombre)}</option>`).join('')}</select></label>
    </form>
    <div class="estados">
      <button class="chip ${!F.estado ? 'si' : ''}" data-e="">Todos</button>
      ${Object.entries(ESTADOS).sort((a, b) => a[1].orden - b[1].orden).filter(([k]) => cuenta[k] || F.estado === k)
        .map(([k, e]) => `<button class="chip ${F.estado === k ? 'si' : ''}" data-e="${k}">${e.ico} ${e.txt} <b>${cuenta[k] || 0}</b></button>`).join('')}
    </div>
    ${g.de ? `<div class="tabla tabla-viajes"><table><thead><tr><th>Fecha</th><th>Transporte / chofer</th><th>Recorrido</th><th>Embarque</th><th>Estado</th>${conFac ? '<th>Factura</th>' : ''}<th></th></tr></thead><tbody>
      ${g.filas.map(x => `<tr>
        <td data-t="Fecha"><div>${fechaAr(x.fecha)}${x.viaje.tramos.length > 1 ? `<small class="det">Tramo ${x.n + 1}/${x.viaje.tramos.length}</small>` : ''}${x.viaje.usuario?.nombre ? `<small class="det suave">Cargó ${h(x.viaje.usuario.nombre)}</small>` : ''}</div></td>
        <td data-t="Transporte"><div><b>${h(fletero(x.fletero))}</b> <span class="tag t-${x.viaje.tipo}">${h(TIPOS[x.viaje.tipo]?.corto || '')}</span>${x.viaje.chofer ? `<small class="det">${h(chofer(x.viaje.chofer))}</small>` : ''}</div></td>
        <td data-t="Recorrido"><div>${h(lugares(x.tramo.origenes))} → ${h(lugares(x.tramo.destinos))}${x.tramo.aclaracion ? `<small class="det suave">${h(x.tramo.aclaracion)}</small>` : ''}</div></td>
        <td data-t="Embarque">${botonEmbarque(x.viaje, x.tramo, x.embarque)}</td>
        <td data-t="Estado"><div>${celdaEstado(x.id)}</div></td>
        ${conFac ? `<td data-t="Factura"><div>${factura(x)}</div></td>` : ''}
        <td class="acciones">${esRobot() ? '' : (puedeEntregar(x.viaje, x.tramo) ? botonEntregar(x.viaje, x.tramo) + '<br>' : '') + `<span class="mini-acc"><a class="boton mini" href="#detalle?id=${encodeURIComponent(x.viaje.id)}" title="Ver el viaje">${ICO.ojo} Ver</a><a class="boton mini editar" href="#viaje?id=${encodeURIComponent(x.viaje.id)}" title="Editar el viaje">${ICO.lapiz} Editar</a></span>`}</td>
      </tr>`).join('')}</tbody></table></div>${pieTabla(g)}` : '<p class="vacio">No hay viajes con esos filtros.</p>'}
  </section>`;
  const fF = $('#fFiltro'), q = $('#buscarViajes');
  if (cursor !== null) { q.focus(); q.setSelectionRange(cursor, cursor); } else if (foco) $(foco)?.focus();
  fF.onsubmit = e => e.preventDefault();
  fF.oninput = e => {
    if (e.target === q) { B.q = q.value; sincronizarBarra(); pantallaViajes(); return; }  // es el mismo buscador de la barra
    const d = Object.fromEntries(new FormData(fF));
    Object.assign(S.filtro, d);
    if (d.desde && d.desde < S.desde) { S.desde = d.desde; suscribir(); return; }
    pantallaViajes();
  };
  document.querySelectorAll('.estados .chip').forEach(b => (b.onclick = () => { F.estado = b.dataset.e; pantallaViajes(); }));
  document.querySelectorAll('[data-fac]').forEach(b => (b.onclick = () => { F.fac = b.dataset.fac; pantallaViajes(); }));
  document.querySelectorAll('[data-pag]').forEach(b => (b.onclick = () => { F.pag = +b.dataset.pag; pantallaViajes(); }));
  if ($('#porPagina')) $('#porPagina').onchange = e => { localStorage.setItem('fac_por_pagina', e.target.value); pantallaViajes(); };
  $('#excel').onclick = () => exportar(lista);
}

// ExcelJS (escribe Excel con formato: negritas, colores, agrupado). Se baja recién al exportar.
let cargandoExcelJS = null;
function excelJS() {
  if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
  return (cargandoExcelJS ||= new Promise((ok, mal) => {
    const s = document.createElement('script');
    s.src = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
    s.onload = () => ok(window.ExcelJS);
    s.onerror = () => { cargandoExcelJS = null; mal(new Error('No se pudo cargar la librería de Excel (¿sin internet?)')); };
    document.head.appendChild(s);
  }));
}

async function exportar(lista) {
  const b = $('#excel'); if (b) b.disabled = true;
  try {
    const wb = libroExcelFormato(await excelJS(), lista, S.cruce, { fletero, chofer, lugares }, DESDE_HR);
    const blob = new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(blob), download: `VIAJES_${hoy()}.xlsx` });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  } catch (e) { aviso('No se pudo exportar: ' + e.message, true); }
  if (b) b.disabled = false;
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

// Recepción (id) -> tramo de la app al que la asignó el cruce.
// Transporte de una HR: si en la planilla figura SIN TRANSPORTE (cargada a mano en el sistema), el del viaje de la app.
const tteHR = (r, x) => (!r.fletero || /^sin transporte$/i.test(r.fletero.trim())) && x ? fletero(x.fletero) : r.fletero;

function recepcionATramo() {
  const m = {};
  for (const [k, p] of Object.entries(S.cruce.porCarga)) for (const r of p.recepciones || []) if (r.id) m[r.id] = k;
  return m;
}

function pantallaHR() {
  const B = S.busca.hr, busca = hayBusqueda(B), fx = busca && puedeFacturar() ? facturaPorHR() : {};
  const pasa = (r, x) => pasaBusqueda(B, r.fecha, [r.embarque, tteHR(r, x), ...textosTramo(x), fx[r.id]?.numero], [r.valor]);
  const nada = '<p class="vacio">Nada coincide con la búsqueda.</p>';
  const sob = S.cruce.sobrantes.filter(r => r.fecha >= DESDE_HR && pasa(r)).sort((a, b) => b.fecha.localeCompare(a.fecha));
  const aTramo = recepcionATramo();
  const tramos = Object.fromEntries(tramosPlanos(S.viajes).map(x => [x.id, x]));
  const cruce = S.recs.filter(r => r.fecha >= DESDE_HR).sort((a, b) => b.fecha.localeCompare(a.fecha) || a.embarque.localeCompare(b.embarque))
    .map(r => ({ r, x: tramos[aTramo[r.id]] })).filter(c => pasa(c.r, c.x));
  const conViaje = cruce.filter(c => c.x).length;
  $('#app').innerHTML = `
  <section class="tarjeta">
    <h2>${ICO.bandeja} Subir planilla de HR recibidas</h2>
    <p>Arrastra acá el Excel que sale del sistema (<i>Planilla_HR_recibidas_….xlsx</i>), o tócalo para elegirlo.
      Se puede subir las veces que quieras: lo repetido se actualiza, no se duplica.</p>
    <label class="soltar" id="soltar"><input type="file" accept=".xlsx,.xls" id="archHR" hidden>${ICO.bandeja} Elegir o soltar el Excel</label>
    <p class="info">${S.cruce.hasta ? `Recepciones cargadas: <b>${S.recs.length}</b>, la última del <b>${fechaAr(S.cruce.hasta)}</b>.` : 'Todavía no hay recepciones cargadas.'}</p>
  </section>
  <details class="tarjeta" ${sob.length ? 'open' : ''}><summary><h2>${ICO.alerta} HR recibidas sin viaje registrado (${sob.length})</h2></summary>
    <p class="info">Llegaron a ADA desde el ${fechaAr(DESDE_HR)} pero nadie las registró (o se registraron con otro transporte o fecha).</p>
    ${sob.length ? tablaRecs(sob) : busca ? nada : '<p class="vacio">Ninguna. Todo lo recibido tiene su viaje. 👍</p>'}
  </details>
  <details class="tarjeta" open><summary><h2>${ICO.enlace} Cruce con la planilla de HR (${conViaje} de ${cruce.length} con viaje)</h2></summary>
    <p class="info">Cada HR recibida desde el ${fechaAr(DESDE_HR)} con el viaje de la app que le corresponde
      (por N° de embarque, o por transporte y fecha ≈).</p>
    ${cruce.length ? tablaCruce(cruce) : busca ? nada : '<p class="vacio">Todavía no hay recepciones desde esa fecha.</p>'}
  </details>`;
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

function tablaCruce(l) {
  return `<div class="tabla"><table><thead><tr><th>Fecha recep.</th><th>N° embarque</th><th>Transporte (planilla)</th><th>Valor</th><th>Remitos</th>
    <th>Viaje en la app</th><th>Estado</th>${puedeFacturar() ? '<th>Factura</th>' : ''}<th></th></tr></thead><tbody>` +
    l.map(({ r, x }) => {
      const fac = puedeFacturar() ? celdaFactura(facturaPorHR()[r.id], r) : null;
      const p = x ? S.cruce.porCarga[x.id] || {} : {};
      return `<tr class="${x ? '' : 'sinviaje'}"><td data-t="Fecha">${fechaAr(r.fecha)}</td><td data-t="Embarque">${h(r.embarque)}</td>
        <td data-t="Transporte">${h(tteHR(r, x))}</td><td data-t="Valor" class="num">${plata(r.valor)}</td><td data-t="Remitos" class="num">${h(r.remitos ?? '')}</td>
        <td data-t="Viaje">${x ? `<b>${h(fletero(x.fletero))}</b> · ${fechaAr(x.fecha).slice(0, 5)}<small class="det">${h(lugares(x.tramo.origenes))} → ${h(lugares(x.tramo.destinos))}${p.via === 'fletero' ? ' <span class="nota" title="Cruzado por transporte y fecha (sin N° de embarque)">≈</span>' : ''}</small>` : '<span class="alerta">Sin viaje registrado</span>'}</td>
        <td data-t="Estado">${x && ESTADOS[p.estado] ? `<span class="estado e-${p.estado}">${ESTADOS[p.estado].ico} ${ESTADOS[p.estado].txt}</span>` : ''}</td>
        ${fac === null ? '' : `<td data-t="Factura">${fac}</td>`}
        <td class="acciones">${x && !esRobot() ? `<a class="boton mini" href="#viaje?id=${encodeURIComponent(x.viaje.id)}">${ICO.ojo} Ver viaje</a>` : ''}</td></tr>`;
    }).join('') + '</tbody></table></div>';
}

// ───────────── facturación ─────────────
// HR (id de recepción) -> factura que la incluye.
function facturaPorHR() {
  const m = {};
  for (const f of S.facturas || []) for (const id of f.hrs || []) m[id] = f;
  // Se facturó el viaje cuando todavía no tenía HR y la HR llegó después: esa HR ya está facturada.
  for (const id of Object.keys(m)) for (const r of hrsDeViaje(id)) m[r.id] ||= m[id];
  // Se facturó una HR a la que después le corrigieron el N°: la corregida ya está facturada.
  for (const r of S.recs) for (const id of r.reemplaza || []) if (m[id]) m[r.id] ||= m[id];
  return m;
}
// Un tramo entregado que no tiene HR en la planilla se factura con el id "viaje:<tramo>" en vez del de la HR.
const SIN_HR = 'viaje:';
const recsReales = k => (S.cruce.porCarga[k]?.recepciones || []).filter(r => r.id);
const hrsDeViaje = id => (id.startsWith(SIN_HR) ? recsReales(id.slice(SIN_HR.length)) : []);
const fechaEntregado = (v, t) => t.entrega?.fecha || (t === v.tramos.at(-1) && v.recepcion?.fecha) || '';
const sinHR = (v, t) => S.recs.length > 0 && t.fecha >= DESDE_HR && !!fechaEntregado(v, t) && !recsReales(claveTramo(v, t)).length;
// Lo que se factura de un tramo: sus HR o, si se entregó sin HR en la planilla, el viaje.
const recsFactura = (v, t) => (sinHR(v, t) ? [{ id: SIN_HR + claveTramo(v, t) }] : recsReales(claveTramo(v, t)));
// ¿Está facturado? Según las HR recibidas de un tramo o de todo el viaje (las cerradas a mano, sin planilla, no tienen id).
function estadoFactura(recs, fx, conDatos) {
  const hrs = [...new Set(recs.map(r => r.id).filter(Boolean))], con = hrs.filter(i => fx[i]);
  if (!hrs.length) return '<span class="nota">Sin HR en la planilla</span>';
  if (!con.length) return `<span class="estado e-demora">${ICO.reloj} Sin facturar</span>`;
  const facts = [...new Set(con.map(i => fx[i]))];
  return (con.length === hrs.length ? `<span class="estado e-visado">${ICO.okc} Facturado</span>`
    : `<span class="estado e-demora">${ICO.reloj} Facturado ${con.length} de ${hrs.length} HR</span>`) +
    (conDatos ? facts.map(f => `<small class="det">${linkFactura(f)} · ${fechaAr(f.fecha)} · neto ${plata(netoDe(f, con))}${f.hrs?.length > 1 ? ` (factura de ${f.hrs.length} HR por ${plata(f.neto)})` : ''}</small>`).join('') : '');
}
// Neto que corresponde a esas HR dentro de una factura.
const netoDe = (f, ids) => [...new Set(ids.map(i => parteDe(f, i)?.id).filter(Boolean))].reduce((s, i) => s + parteDe(f, i).neto, 0);
// Las HR de una factura, cada una con su neto y su valor: el de la planilla si está cargada; si no, el que se guardó al facturar.
function detalleFactura(f) {
  const recs = Object.fromEntries((S.recs || []).flatMap(r => [...(r.reemplaza || []), r.id].map(id => [id, r])));
  const det = (f.detalle || []).map(d => ({ ...d, rec: recs[d.id], valor: recs[d.id]?.valor ??
    (hrsDeViaje(d.id).reduce((n, r) => n + (r.valor || 0), 0) || d.valor || 0) }));
  if (det.length === 1) det[0].neto = f.neto || 0;
  else if (det.some(d => d.neto == null)) {   // cargada antes de que se guardara el neto de cada HR
    const partes = repartir(f.neto || 0, det.map(d => d.valor), /^PROPIO/i.test(f.numero || ''));
    det.forEach((d, i) => (d.neto = partes[i]));
  }
  return det;
}
// Reparte un neto entre varias HR: en partes iguales (servicios de ADA, o si a alguna le falta el valor) o según el valor de cada una.
function repartir(neto, valores, iguales) {
  const total = valores.reduce((s, v) => s + v, 0);
  const l = valores.map(v => Math.round(neto * (iguales || valores.some(v => !v) ? 1 / valores.length : v / total) * 100) / 100);
  if (l.length) l[l.length - 1] = Math.round((neto - l.slice(0, -1).reduce((s, v) => s + v, 0)) * 100) / 100;
  return l;
}
// Los servicios de ADA se facturan a un monto fijo por embarque (lo cambia el administrador en Facturación).
const montoADA = () => S.montoADA || 1400000;
const esServicioADA = x => !!x && fletero(x.fletero).trim().toUpperCase() === 'ADA';
// Lo que una factura tiene de una HR (o del viaje, si se facturó antes de que llegara su HR).
const parteDe = (f, id) => detalleFactura(f).find(d => d.id === id || d.rec?.id === id || hrsDeViaje(d.id).some(r => r.id === id));
const valorHRs = f => detalleFactura(f).reduce((s, d) => s + d.valor, 0);
const pct = (dif, base) => (base ? ` (${dif > 0 ? '+' : ''}${(dif / base * 100).toFixed(1).replace('.', ',')} %)` : '');
function textoDif(dif, base) {
  const alerta = base && Math.abs(dif / base) > 0.02;           // más de 2 % de diferencia
  return `<span class="${alerta ? 'alerta' : 'ok-dif'}">${dif > 0 ? '+' : ''}${plata(dif)}${pct(dif, base)}</span>`;
}
// Celda "Factura" de una HR: N°, su neto y la diferencia contra su valor.
function celdaFactura(f, r) {
  if (!f) return '<span class="nota">Pendiente</span>';
  const d = parteDe(f, r.id), n = f.hrs?.length || 0, neto = d?.neto ?? f.neto ?? 0, v = d?.valor ?? r.valor ?? 0;
  return `${linkFactura(f)} · ${fechaAr(f.fecha)}<small class="det">Neto ${plata(neto)}${n > 1 ? ` (factura de ${n} HR por ${plata(f.neto)})` : ''}${v ? ` · dif. ${textoDif(neto - v, v)}` : ''}</small>`;
}

// Páginas de una tabla: cuántos registros se ven lo elige el usuario (queda guardado en su navegador).
const POR_PAGINA = [10, 25, 50, 0];               // 0 = todos
const porPagina = () => { const n = Number(localStorage.getItem('fac_por_pagina') ?? 10); return POR_PAGINA.includes(n) ? n : 10; };
function paginar(l, pag) {
  const n = porPagina() || l.length || 1, total = Math.max(1, Math.ceil(l.length / n)), p = Math.min(Math.max(1, pag), total);
  return { p, total, filas: l.slice((p - 1) * n, p * n), desde: l.length ? (p - 1) * n + 1 : 0, hasta: Math.min(p * n, l.length), de: l.length };
}
const pieTabla = g => `<nav class="paginas" aria-label="Páginas">
  <label>Mostrar <select id="porPagina">${POR_PAGINA.map(n => `<option value="${n}" ${n === porPagina() ? 'selected' : ''}>${n || 'Todos'}</option>`).join('')}</select></label>
  <span class="info">${g.desde}–${g.hasta} de ${g.de}</span>
  <span class="pag-botones"><button type="button" class="boton mini" data-pag="${g.p - 1}" ${g.p <= 1 ? 'disabled' : ''}>‹ Anterior</button>
    <span>Página <b>${g.p}</b> de ${g.total}</span>
    <button type="button" class="boton mini" data-pag="${g.p + 1}" ${g.p >= g.total ? 'disabled' : ''}>Siguiente ›</button></span></nav>`;

function pantallaFacturacion() {
  bajarTodasLasHR();   // las pendientes se ven siempre, por viejas que sean
  const fx = facturaPorHR();
  const aTramo = recepcionATramo();
  const planos = tramosPlanos(S.viajes), tramos = Object.fromEntries(planos.map(x => [x.id, x]));
  const F = (S.filtroFac ||= { ver: 'pend', transporte: { pend: '', fact: '' }, pag: { pend: 1, fact: 1 }, firma: '' });
  const B = S.busca.facturacion, busca = hayBusqueda(B);
  const firma = JSON.stringify([B, F.transporte, porPagina()]);
  if (firma !== F.firma) { F.firma = firma; F.pag = { pend: 1, fact: 1 }; } // cambió la búsqueda: vuelve a la página 1
  const verPend = F.ver === 'pend';

  // Pendientes: las HR de la planilla sin factura y los viajes entregados que no tienen HR en la planilla.
  const pend = [
    ...S.recs.filter(r => r.fecha >= DESDE_HR && !fx[r.id]).map(r => ({ ...r, x: tramos[aTramo[r.id]], fletero: tteHR(r, tramos[aTramo[r.id]]) })),
    ...planos.filter(x => sinHR(x.viaje, x.tramo) && !fx[SIN_HR + x.id]).map(x => ({ id: SIN_HR + x.id, x, sinHR: true,
      fecha: fechaEntregado(x.viaje, x.tramo), embarque: x.embarque || 'S/N', fletero: fletero(x.fletero), valor: null, remitos: null })),
  ].sort((a, b) => a.fecha.localeCompare(b.fecha) || a.embarque.localeCompare(b.embarque));
  const pendientes = new Set(pend.map(r => r.id));
  S.selHR.forEach(i => pendientes.has(i) || S.selHR.delete(i));
  // Las tildadas quedan siempre en la lista, así se pueden buscar y juntar varias HR en una misma factura.
  const lista = pend.filter(r => S.selHR.has(r.id) || (!F.transporte.pend || r.fletero === F.transporte.pend) &&
    pasaBusqueda(B, r.fecha, [r.embarque, r.fletero, ...textosTramo(r.x)], [r.valor]));
  const todasFacts = S.facturas || [];
  const facts = todasFacts.filter(f => (!F.transporte.fact || f.transporte === F.transporte.fact) &&
    pasaBusqueda(B, f.fecha, [f.numero, f.transporte, f.obs, f.usuario?.nombre, ...(f.detalle || []).map(d => d.embarque)],
      [f.neto, f.iva, f.total, valorHRs(f)])).sort((a, b) => b.fecha.localeCompare(a.fecha) || (b.creado || 0) - (a.creado || 0));
  const transportes = [...new Set((verPend ? pend.map(r => r.fletero) : todasFacts.map(f => f.transporte)).filter(Boolean))].sort();
  const g = paginar(verPend ? lista : facts, F.pag[F.ver]);
  F.pag[F.ver] = g.p;
  const sumaPend = lista.reduce((s, r) => s + (r.valor || 0), 0), sumaFact = facts.reduce((s, f) => s + (f.neto || 0), 0);
  const tarjeta = (k, clase, icono, l, todo, txt, sub) => `<button type="button" class="kpi ${clase} ${F.ver === k ? 'activo' : ''}" aria-pressed="${F.ver === k}" data-ver="${k}">
    <span class="k-ico">${icono}</span><span class="k-num">${l.length}${l.length !== todo.length ? `<small> de ${todo.length}</small>` : ''}</span><span class="k-txt">${txt}<small>${sub}</small></span></button>`;

  const tablaPend = () => `<div class="tabla tabla-fac"><table><thead><tr><th><input type="checkbox" id="todasHR" aria-label="Elegir las de esta página"></th><th>Fecha recep.</th><th>N° embarque</th><th>Transporte</th><th>Viaje en la app</th><th class="num">Valor HR</th><th class="num">Remitos</th></tr></thead><tbody>
      ${g.filas.map(r => { const x = r.x; return `<tr>
        <td><input type="checkbox" class="selHR" value="${h(r.id)}" ${S.selHR.has(r.id) ? 'checked' : ''} aria-label="Elegir ${h(r.embarque)}"></td>
        <td data-t="Fecha">${fechaAr(r.fecha)}</td><td data-t="Embarque">${h(r.embarque)}</td><td data-t="Transporte">${h(r.fletero)}</td>
        <td data-t="Viaje"><div>${x ? `${h(fletero(x.fletero))} · ${fechaAr(x.fecha).slice(0, 5)} <small class="det">${h(lugares(x.tramo.origenes))} → ${h(lugares(x.tramo.destinos))}</small>` : '<span class="nota">Sin viaje</span>'}</div></td>
        <td data-t="Valor" class="num">${r.sinHR ? '<span class="estado e-demora" title="Se entregó, pero su HR no está en la planilla del sistema">Sin HR en la planilla</span>' : plata(r.valor)}</td><td data-t="Remitos" class="num">${h(r.remitos ?? '')}</td></tr>`; }).join('')}
      </tbody></table></div>`;
  const tablaFact = () => `<div class="tabla tabla-fac"><table><thead><tr><th>Fecha</th><th>N° factura</th><th>Transporte</th><th>HR</th><th class="num">Valor HR</th><th class="num">Neto</th><th class="num">IVA</th><th class="num">Total</th><th class="num">Diferencia<br>(neto − HR)</th><th>Cargó</th><th></th></tr></thead><tbody>
      ${g.filas.map(f => { const v = valorHRs(f); return `<tr class="fila-fac" data-verfac="${h(f.id)}" title="Ver el detalle de la factura">
        <td data-t="Fecha">${fechaAr(f.fecha)}</td><td data-t="N° factura"><div>${linkFactura(f)}${f.obs ? `<small class="det">${h(f.obs)}</small>` : ''}</div></td>
        <td data-t="Transporte">${h(f.transporte)}</td><td data-t="HR">${(f.detalle || []).map(d => h(d.embarque)).join(', ')}</td>
        <td data-t="Valor HR" class="num">${plata(v)}</td><td data-t="Neto" class="num">${plata(f.neto)}</td><td data-t="IVA" class="num">${plata(f.iva)}</td>
        <td data-t="Total" class="num"><b>${plata(f.total)}</b></td><td data-t="Diferencia" class="num dif">${v ? textoDif((f.neto || 0) - v, v) : '<span class="nota">Sin valor de HR</span>'}</td>
        <td data-t="Cargó">${h(f.usuario?.nombre)}</td>
        <td class="acciones"><span class="mini-acc"><button class="boton mini editar editar-fac" data-id="${h(f.id)}">${ICO.lapiz} Editar</button>
          ${esAdmin() || f.usuario?.uid === S.yo.uid ? `<button class="boton mini peligro borrar-fac" data-id="${h(f.id)}">${ICO.tacho} Borrar</button>` : ''}</span></td></tr>`; }).join('')}
    </tbody></table></div>`;
  const vacio = verPend ? (pend.length ? 'Ninguna HR pendiente coincide con la búsqueda.' : 'No hay HR pendientes de facturación. 👍')
    : (todasFacts.length ? 'Ninguna factura coincide con la búsqueda.' : 'Todavía no se cargó ninguna factura.');
  const otras = verPend ? facts.length : lista.length;

  // Al redibujar se conserva el cursor del buscador y, con el teclado, el foco de las tarjetas y las páginas.
  const act = document.activeElement, cursor = act?.id === 'buscarFac' ? act.selectionStart : null;
  const foco = act?.id === 'porPagina' ? '#porPagina' : act?.name === 'transporte' ? '#fFiltroFac [name=transporte]' : act?.dataset?.ver ? `[data-ver=${act.dataset.ver}]` : null;
  $('#app').innerHTML = `
  <div class="titulo"><h1>${ICO.recibo} Facturación</h1><span class="info">HR recibidas desde el ${fechaAr(DESDE_HR)}</span></div>
  <div class="kpis kpis-fac">
    ${tarjeta('pend', 'k-faltan', ICO.reloj, lista, pend, 'Pendientes de facturación', `${plata(sumaPend)} en HR`)}
    ${tarjeta('fact', 'k-visados', ICO.okc, facts, todasFacts, 'Facturado', `${plata(sumaFact)} neto`)}
  </div>
  <section class="tarjeta">
    <h2>${verPend ? `${ICO.reloj} Pendientes de facturación` : `${ICO.okc} Facturas cargadas`}</h2>
    ${verPend ? '' : '<p class="info">Hacé clic en una factura para ver qué HR y viajes cubre.</p>'}
    ${verPend ? '<p class="info">Tilda las HR que cubre una factura del transporte y cárgala: queda el valor de las HR contra lo facturado.</p>' : ''}
    ${verPend ? `<p class="info">Servicios de ADA: <b>${plata(montoADA())}</b> de neto por embarque.${esAdmin() ? ' <button type="button" class="link-fac" id="cambiarMonto">Cambiar</button>' : ''}</p>` : ''}
    <form class="filtros filtros-fac" id="fFiltroFac">
      <label>Buscar <input type="search" id="buscarFac" value="${h(B.q)}" placeholder="HR, N° de factura, transporte, importe…" autocomplete="off"></label>
      <label>Transporte <select name="transporte"><option value="">Todos</option>
      ${transportes.map(t => `<option ${F.transporte[F.ver] === t ? 'selected' : ''}>${h(t)}</option>`).join('')}</select></label></form>
    ${g.de ? (verPend ? tablaPend() : tablaFact()) + pieTabla(g) : `<p class="vacio">${vacio}</p>`}
    ${busca && !g.de && otras ? `<p><button type="button" class="boton chico" data-ver="${verPend ? 'fact' : 'pend'}">Hay ${otras} en ${verPend ? 'Facturado' : 'Pendientes'}: ver</button></p>` : ''}
    ${verPend && lista.length ? `<div class="botones barra-fac"><button class="primario" id="cargarFac" disabled></button></div>` : ''}
  </section>`;

  const q = $('#buscarFac');
  if (cursor !== null) { q.focus(); q.setSelectionRange(cursor, cursor); } else if (foco) $(foco)?.focus();
  $('#fFiltroFac').onsubmit = e => e.preventDefault();
  q.oninput = () => { B.q = q.value; sincronizarBarra(); pantallaFacturacion(); }; // es el mismo buscador de la barra
  $('#fFiltroFac [name=transporte]').onchange = e => { F.transporte[F.ver] = e.target.value; pantallaFacturacion(); };
  document.querySelectorAll('[data-ver]').forEach(b => (b.onclick = () => { F.ver = b.dataset.ver; pantallaFacturacion(); }));
  document.querySelectorAll('[data-pag]').forEach(b => (b.onclick = () => { F.pag[F.ver] = +b.dataset.pag; pantallaFacturacion(); }));
  if ($('#porPagina')) $('#porPagina').onchange = e => { localStorage.setItem('fac_por_pagina', e.target.value); pantallaFacturacion(); };

  const elegidas = () => pend.filter(r => S.selHR.has(r.id));   // también las tildadas en otras páginas
  const todas = $('#todasHR'), casillas = [...document.querySelectorAll('.selHR')];
  const actualizar = () => {
    casillas.forEach(c => S.selHR[c.checked ? 'add' : 'delete'](c.value));
    if (todas) todas.checked = casillas.every(c => c.checked);
    const l = elegidas(), b = $('#cargarFac'); if (!b) return;
    b.disabled = !l.length;
    b.innerHTML = ICO.recibo + (l.length ? ` Cargar factura de ${l.length} HR (${plata(l.reduce((s, r) => s + (r.valor || 0), 0))})` : ' Cargar factura de las HR elegidas');
  };
  casillas.forEach(c => (c.onchange = actualizar));
  if (todas) todas.onchange = () => { casillas.forEach(c => (c.checked = todas.checked)); actualizar(); };
  actualizar();
  if ($('#cargarFac')) $('#cargarFac').onclick = () => {
    const l = elegidas();
    const distintos = new Set(l.map(r => r.fletero));
    if (distintos.size > 1 && !confirm(`Elegiste HR de ${distintos.size} transportes distintos. ¿Es la misma factura?`)) return;
    dialogoFactura(null, l);
  };
  if ($('#cambiarMonto')) $('#cambiarMonto').onclick = async () => {
    const t = prompt('Neto por embarque de los servicios de ADA (vale para las facturas que se carguen de ahora en más):', montoADA());
    if (t === null) return;
    const n = Number(t.trim().replace(/[$\s]/g, '').replace(/\.(?=\d{3}(\D|$))/g, '').replace(',', '.'));
    if (!(n > 0)) return aviso('Ese monto no es válido.', true);
    try { await Datos.guardar('config', { id: 'facturacion', montoADA: n }); S.montoADA = n; aviso(`Monto por embarque: ${plata(n)} ✔`); pantallaFacturacion(); }
    catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
  };
  document.querySelectorAll('.editar-fac').forEach(b => (b.onclick = () => dialogoFactura(S.facturas.find(f => f.id === b.dataset.id))));
  document.querySelectorAll('.borrar-fac').forEach(b => (b.onclick = async () => {
    const f = S.facturas.find(x => x.id === b.dataset.id);
    if (!confirm(`¿Borrar la factura ${f.numero}? Sus HR vuelven a quedar pendientes.`)) return;
    try { await Datos.borrar('facturas', f.id); aviso('Factura borrada.'); pantallaFacturacion(); } catch (e) { aviso('No se pudo borrar: ' + e.message, true); }
  }));
}

// N° de factura que abre su detalle (en Facturación, Todos los viajes, el detalle del viaje y HR recibidas).
const linkFactura = f => `<button type="button" class="link-fac" data-verfac="${h(f.id)}" title="Ver el detalle de la factura">${h(f.numero)}</button>`;
document.addEventListener('click', e => {
  const x = e.target.closest('[data-verfac]');
  if (!x || !puedeFacturar() || (x.tagName === 'TR' && (e.target.closest('button, a') || String(getSelection())))) return;
  const f = (S.facturas || []).find(i => i.id === x.dataset.verfac);
  if (f) verFactura(f);
});

// Detalle de una factura: sus datos y cada HR que cubre, con su viaje y la parte del neto que le toca (según su valor).
function verFactura(f) {
  const aTramo = recepcionATramo(), tramos = Object.fromEntries(tramosPlanos(S.viajes).map(x => [x.id, x]));
  const det = detalleFactura(f), valor = det.reduce((s, x) => s + x.valor, 0), neto = f.neto || 0, varias = det.length > 1;
  const d = $('#dlg');
  d.innerHTML = `<div class="verfac">
    <h2>${ICO.recibo} Factura ${h(f.numero)}</h2>
    <dl class="datos-fac">
      <div><dt>Fecha</dt><dd>${fechaAr(f.fecha)}</dd></div>
      <div><dt>Transporte</dt><dd>${h(f.transporte)}</dd></div>
      <div><dt>Cargó</dt><dd>${h(f.usuario?.nombre || '—')}${f.creado ? `<small>${new Date(f.creado).toLocaleString('es-AR', { dateStyle: 'short', timeStyle: 'short' })}</small>` : ''}</dd></div>
      <div><dt>Neto</dt><dd>${plata(neto)}</dd></div>
      <div><dt>IVA</dt><dd>${plata(f.iva)}</dd></div>
      <div><dt>Total</dt><dd>${plata(f.total)}</dd></div>
    </dl>
    ${f.obs ? `<p><b>Observación:</b> ${h(f.obs)}</p>` : ''}
    <h3>${det.length} HR en esta factura</h3>
    <div class="tabla"><table><thead><tr><th>HR</th><th>Recibida</th><th>Viaje</th><th class="num">Valor HR</th><th class="num">Neto</th><th class="num">Diferencia</th></tr></thead><tbody>
      ${det.map(i => {
        const x = tramos[i.id.startsWith(SIN_HR) ? i.id.slice(SIN_HR.length) : aTramo[i.id]], e = x && ESTADOS[S.cruce.porCarga[x.id]?.estado];
        return `<tr><td data-t="HR"><b>${h(i.embarque)}</b></td><td data-t="Recibida">${fechaAr(i.rec?.fecha || i.fecha)}</td>
          <td data-t="Viaje"><div>${x ? `<b>${h(fletero(x.fletero))}</b>${x.viaje.chofer ? ` · ${h(chofer(x.viaje.chofer))}` : ''} · ${fechaAr(x.fecha).slice(0, 5)}
            <small class="det">${h(lugares(x.tramo.origenes))} → ${h(lugares(x.tramo.destinos))}</small>
            <small class="det">${e ? `${e.txt} · ` : ''}<a href="#detalle?id=${encodeURIComponent(x.viaje.id)}" class="ir-viaje">Ver viaje</a></small>`
            : `${h(i.fletero)}<small class="det nota">Sin viaje en la app</small>`}</div></td>
          <td data-t="Valor HR" class="num">${i.valor ? plata(i.valor) : '<span class="nota">Sin valor</span>'}</td><td data-t="Neto" class="num">${plata(i.neto)}</td>
          <td data-t="Diferencia" class="num">${i.valor ? textoDif(i.neto - i.valor, i.valor) : ''}</td></tr>`; }).join('')}
      ${varias ? `<tr class="total"><td data-t="Total">Total</td><td></td><td></td><td data-t="Valor HR" class="num">${plata(valor)}</td><td data-t="Neto" class="num">${plata(neto)}</td><td data-t="Diferencia" class="num">${valor ? textoDif(neto - valor, valor) : ''}</td></tr>` : ''}
    </tbody></table></div>
    <div class="botones"><button type="button" class="primario" id="cerrarFac">Cerrar</button><button type="button" class="boton" id="editarFac">${ICO.lapiz} Editar</button></div>
  </div>`;
  d.onclose = null;
  $('#cerrarFac').onclick = () => d.close();
  $('#editarFac').onclick = () => { d.close(); dialogoFactura(f); };
  d.querySelectorAll('.ir-viaje').forEach(a => a.addEventListener('click', () => d.close()));
  d.showModal();
  $('#cerrarFac').focus();
}

// Cada HR lleva su neto (los servicios de ADA proponen el monto por embarque); el de la factura es la suma.
// Si se escribe el neto de la factura, se reparte entre las HR.
// Cargar (o editar) una factura: N°, fecha, neto, IVA (21 % por defecto) y total; muestra la diferencia contra las HR.
function dialogoFactura(f, hrs) {
  const det = f ? f.detalle || [] : hrs.map(r => ({ id: r.id, embarque: r.embarque, fecha: r.fecha, fletero: r.fletero, valor: r.valor ?? 0 }));
  const aTramo = recepcionATramo(), tramos = Object.fromEntries(tramosPlanos(S.viajes).map(x => [x.id, x]));
  const viajes = det.map(i => tramos[i.id.startsWith(SIN_HR) ? i.id.slice(SIN_HR.length) : aTramo[i.id]]);
  const ada = viajes.map(esServicioADA), iguales = ada.every(Boolean) || /^PROPIO/i.test(f?.numero || '');
  const partes = f ? detalleFactura(f).map(i => i.neto) : ada.map(a => (a ? montoADA() : ''));
  const valores = f ? detalleFactura(f).map(i => i.valor) : det.map(i => i.valor || 0);
  const valor = valores.reduce((s, v) => s + v, 0), varias = det.length > 1;
  const netoInicial = f?.neto ?? (varias ? '' : partes[0]);
  const d = $('#dlg');
  d.innerHTML = `<form method="dialog" id="fFac" novalidate>
    <h2>${ICO.recibo} ${f ? 'Editar factura' : 'Cargar factura'}</h2>
    <p class="info">${det.length} HR: ${det.map(x => h(x.embarque)).join(', ')} · ${h([...new Set(det.map(x => x.fletero))].join(', '))}<br>Valor de las HR: <b>${valor ? plata(valor) : 'sin valor en la planilla'}</b></p>
    <div class="fila2">
      <label>N° de factura <input name="numero" required placeholder="ej. A 0001-00001234" value="${h(f?.numero || '')}" autocomplete="off"></label>
      <label>Fecha <input type="date" name="fecha" value="${h(f?.fecha || hoy())}" max="${hoy()}"></label>
    </div>
    ${varias ? `<fieldset class="partes"><legend>Neto por embarque</legend>
      ${det.map((i, n) => `<label><span><b>${h(i.embarque)}</b>${ada[n] ? ' <span class="nota">Servicio de ADA</span>' : ''}<small class="det">${viajes[n] ? `${h(lugares(viajes[n].tramo.origenes))} → ${h(lugares(viajes[n].tramo.destinos))} · ` : ''}${valores[n] ? `HR ${plata(valores[n])}` : 'sin valor de HR'}</small></span>
        <input class="parte" type="number" step="0.01" min="0" value="${partes[n]}" inputmode="decimal" aria-label="Neto de ${h(i.embarque)}"></label>`).join('')}
    </fieldset>` : ''}
    <div class="fila3 fac">
      <label>Neto${varias ? ' <small>(suma; si lo escribís, se reparte)</small>' : ada[0] ? ' <small>(servicio de ADA)</small>' : ''}<input name="neto" type="number" step="0.01" min="0" value="${netoInicial}" inputmode="decimal"></label>
      <label>IVA <small>(21 %, se puede cambiar)</small><input name="iva" type="number" step="0.01" min="0" value="${f?.iva ?? ''}" inputmode="decimal"></label>
      <label>Total <input name="total" type="number" step="0.01" readonly tabindex="-1" value="${f?.total ?? ''}"></label>
    </div>
    <label>Observación <input name="obs" value="${h(f?.obs || '')}" autocomplete="off"></label>
    <p class="info" id="difFac"></p>
    <div class="botones"><button class="primario" value="ok">Guardar factura</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
  </form>`;
  const fm = $('#fFac');
  // el IVA se recalcula solo (21 %) salvo que se haya puesto a mano otro valor
  let ivaTocado = !!f && Math.abs((f.iva || 0) - Math.round((f.neto || 0) * 21) / 100) > 0.01;
  const num = x => parseFloat(String(x).replace(',', '.')) || 0;
  const calc = () => {
    if (!ivaTocado) fm.iva.value = fm.neto.value === '' ? '' : (Math.round(num(fm.neto.value) * 21) / 100).toFixed(2);
    fm.total.value = fm.neto.value === '' ? '' : (num(fm.neto.value) + num(fm.iva.value)).toFixed(2);
    $('#difFac').innerHTML = fm.neto.value === '' || !valor ? '' : `Neto contra valor de las HR: ${textoDif(num(fm.neto.value) - valor, valor)}`;
  };
  const cajas = [...fm.querySelectorAll('.parte')], cent = n => Math.round(n * 100) / 100;
  const sumar = () => { fm.neto.value = cajas.some(c => c.value !== '') ? cent(cajas.reduce((s, c) => s + num(c.value), 0)) : ''; calc(); };
  cajas.forEach(c => (c.oninput = sumar));
  fm.neto.oninput = () => {
    if (varias) { const l = repartir(num(fm.neto.value), valores, iguales); cajas.forEach((c, i) => (c.value = fm.neto.value === '' ? '' : l[i])); }
    calc();
  };
  if (varias && !f) sumar();
  fm.iva.oninput = () => { ivaTocado = true; calc(); };
  calc();
  fm.onsubmit = async e => {
    if (e.submitter?.value !== 'ok') return;
    e.preventDefault();
    if (!fm.numero.value.trim()) return aviso('Falta el N° de factura.', true);
    if (fm.neto.value === '') return aviso('Falta el neto.', true);
    const falta = cajas.findIndex(c => c.value === '');
    if (falta >= 0) { cajas[falta].focus(); return aviso(`Falta el neto del embarque ${det[falta].embarque}.`, true); }
    const detalle = det.map((i, n) => ({ ...i, neto: varias ? num(cajas[n].value) : num(fm.neto.value) }));
    const doc = {
      numero: fm.numero.value.trim().toUpperCase(), fecha: fm.fecha.value || hoy(), obs: fm.obs.value.trim(),
      neto: num(fm.neto.value), iva: num(fm.iva.value), total: cent(num(fm.neto.value) + num(fm.iva.value)), detalle,
      ...(f ? { id: f.id } : { hrs: det.map(x => x.id), valorHR: valor, transporte: [...new Set(det.map(x => x.fletero))].join(' / '),
        usuario: { uid: S.yo.uid, nombre: S.yo.nombre } }),
    };
    fm.querySelector('.primario').disabled = true;
    try {
      await Datos.guardar('facturas', doc); d.close(); aviso(`Factura ${doc.numero} guardada ✔`);
      if (ruta() === 'facturacion') pantallaFacturacion(); else ir();
    }
    catch (er) { aviso('No se pudo guardar: ' + er.message, true); fm.querySelector('.primario').disabled = false; }
  };
  d.onclose = null;
  d.showModal();
  fm.numero.focus();
}

function tablaRecs(l) {
  return `<div class="tabla"><table><thead><tr><th>Fecha recep.</th><th>N° embarque</th><th>Transporte</th><th>Valor</th><th>Remitos</th></tr></thead><tbody>` +
    l.map(r => `<tr><td data-t="Fecha">${fechaAr(r.fecha)}</td><td data-t="Embarque">${h(r.embarque)}</td><td data-t="Transporte">${h(r.fletero)}</td>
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
  const q = norm(S.busca.resumen.q);
  const filas = Object.entries(porFl).filter(([k]) => !q || norm(fletero(k) || 'Sin transporte').includes(q)).sort((a, b) => b[1].total - a[1].total);
  $('#app').innerHTML = `
  <section class="tarjeta">
    <h2>${ICO.grafico} Viajes por transporte</h2>
    <p class="info">Viajes por mes de salida; las columnas de visado cuentan tramos que llegan a ADA o a cliente.</p>
    ${filas.length ? `<div class="tabla"><table class="resumen"><thead><tr><th>Transporte</th>${ms.map(m => `<th class="num">${mes(m)}</th>`).join('')}
      <th class="num">Total</th><th class="num">✅ en 24 hs</th><th class="num">🟠 con demora</th><th class="num">⚠️❌ sin recep.</th></tr></thead><tbody>
      ${filas.map(([k, v]) => `<tr><td><b>${h(fletero(k) || 'Sin transporte')}</b></td>${ms.map(m => `<td class="num">${v.meses[m] || ''}</td>`).join('')}
        <td class="num"><b>${v.total}</b></td><td class="num">${v.visado || ''}</td><td class="num">${v.demora || ''}</td><td class="num">${v.falta ? `<span class="alerta">${v.falta}</span>` : ''}</td></tr>`).join('')}
      <tr class="total"><td>Total</td>${ms.map(m => `<td class="num">${filas.reduce((s, [, v]) => s + (v.meses[m] || 0), 0)}</td>`).join('')}<td class="num">${filas.reduce((s, [, v]) => s + v.total, 0)}</td><td></td><td></td><td></td></tr>
    </tbody></table></div>` : `<p class="vacio">${q ? 'Ningún transporte coincide con la búsqueda.' : 'Todavía no hay viajes.'}</p>`}
  </section>`;
}

// ───────────── catálogos y usuarios ─────────────
// Cada fila se guarda sola al cambiarla.
function pantallaCatalogos() {
  const usos = {};
  S.viajes.forEach(v => {
    usos[v.fletero] = (usos[v.fletero] || 0) + 1; if (v.chofer) usos[v.chofer] = (usos[v.chofer] || 0) + 1;
    v.tramos.forEach(t => [...t.origenes, ...t.destinos].forEach(i => (usos[i] = (usos[i] || 0) + 1)));
  });
  const n = l => l.filter(x => !x.oculto).length;
  const ocultoTd = x => `<td class="centro"><input type="checkbox" data-c="oculto" ${x.oculto ? 'checked' : ''}></td>`;
  const uso = x => `<td class="num"><small>${usos[x.id] || ''}</small></td>`;
  const fl = [...S.fleteros].sort(porNombre), lu = [...S.lugaresCol].sort((a, b) => (a.zona || '').localeCompare(b.zona || '') || porNombre(a, b));
  const ch = [...S.choferes].sort((a, b) => fletero(a.fletero).localeCompare(fletero(b.fletero)) || porNombre(a, b));
  $('#app').innerHTML = `
  <div class="titulo"><h1>${ICO.ajustes} Catálogos</h1></div>
  <p class="info">Los cambios se guardan solos. Para sacar algo de las listas márcalo como <b>oculto</b>
    (no se borra porque lo pueden usar viajes viejos). "Usos" = en cuántos viajes aparece.</p>
  <details class="tarjeta" open><summary><h2>${ICO.camion} Transportes (${n(fl)})</h2></summary>
    <div class="tabla"><table class="editable" data-col="fleteros"><thead><tr><th>Nombre</th><th>Otros nombres (como aparece en la planilla de HR), separados por coma</th><th>Usos</th><th>Oculto</th></tr></thead><tbody>
    ${fl.map(x => `<tr data-id="${h(x.id)}"><td><input data-c="nombre" value="${h(x.nombre)}"></td><td><input data-c="alias" value="${h((x.alias || []).join(', '))}"></td>${uso(x)}${ocultoTd(x)}</tr>`).join('') || '<tr><td colspan="4" class="vacio">Vacío. Se agregan desde el viaje o con el botón.</td></tr>'}
    </tbody></table></div><button class="boton agregar" data-col="fleteros">+ Agregar transporte</button></details>
  <details class="tarjeta"><summary><h2>${ICO.pin} Lugares (${n(lu)} + 2 fijos)</h2></summary>
    <p class="info">Fijos: <b>REPARTO ADA</b> y <b>ADA CTES</b>.</p>
    <div class="tabla"><table class="editable" data-col="lugares"><thead><tr><th>Nombre</th><th>Zona</th><th>Usos</th><th>Oculto</th></tr></thead><tbody>
    ${lu.map(x => `<tr data-id="${h(x.id)}"><td><input data-c="nombre" value="${h(x.nombre)}"></td>
      <td><select data-c="zona">${ZONAS.filter(z => z.id !== 'ada').map(z => `<option value="${z.id}" ${x.zona === z.id ? 'selected' : ''}>${z.nombre}</option>`).join('')}</select></td>
${uso(x)}${ocultoTd(x)}</tr>`).join('') || '<tr><td colspan="4" class="vacio">Vacío.</td></tr>'}
    </tbody></table></div><button class="boton agregar" data-col="lugares">+ Agregar lugar</button></details>
  <details class="tarjeta"><summary><h2>${ICO.volante} Choferes (${n(ch)})</h2></summary>
    <p class="info">Los choferes se agregan desde el viaje (＋ al lado del chofer), porque van con su transporte.</p>
    <div class="tabla"><table class="editable" data-col="choferes"><thead><tr><th>Transporte</th><th>Nombre y apellido</th><th>Usos</th><th>Oculto</th></tr></thead><tbody>
    ${ch.map(x => `<tr data-id="${h(x.id)}"><td>${h(fletero(x.fletero))}</td><td><input data-c="nombre" value="${h(x.nombre)}"></td>${uso(x)}${ocultoTd(x)}</tr>`).join('') || '<tr><td colspan="4" class="vacio">Vacío.</td></tr>'}
    </tbody></table></div></details>
  <details class="tarjeta"><summary><h2>${ICO.usuario} Usuarios</h2></summary>
    <div id="usuarios"></div>
    <form id="fUsuario" class="filtros">
      <label>Nombre <input name="nombre" required placeholder="ej. Juan Pérez"></label>
      <label>Usuario <small>(sin espacios)</small><input name="usuario" required pattern="[A-Za-z0-9._\\-]+" placeholder="ej. juan" autocapitalize="none"></label>
      <label>Contraseña inicial <input name="clave" minlength="6" required></label>
      <label>Rol <select name="rol">${opcionesRol('encargado')}</select></label>
      <button class="primario">Crear usuario</button>
    </form>
  </details>`;
  usuariosLista();
  filtrarCatalogos();

  document.querySelectorAll('table.editable [data-c]').forEach(inp => (inp.onchange = async () => {
    const col = inp.closest('table').dataset.col, tr = inp.closest('tr');
    const c = inp.dataset.c;
    const val = inp.type === 'checkbox' ? inp.checked
      : c === 'alias' ? inp.value.split(',').map(s => s.trim().toUpperCase()).filter(Boolean)
      : c === 'zona' ? inp.value : inp.value.trim().toUpperCase();
    if (c === 'nombre' && !val) return aviso('El nombre no puede quedar vacío.', true);
    const viejo = (col === 'lugares' ? S.lugaresCol : S[col]).find(x => x.id === tr.dataset.id);
    try { await Datos.guardar(col, { ...viejo, [c]: val }); aviso('Guardado ✔'); } catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
  }));
  document.querySelectorAll('.agregar').forEach(b => (b.onclick = async () => {
    const i = await agregarRecurso(b.dataset.col);
    if (i) pantallaCatalogos();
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

// Buscador en Catálogos: esconde las filas que no coinciden y abre las secciones que tienen alguna.
function filtrarCatalogos() {
  const q = norm(S.busca.catalogos.q);
  document.querySelectorAll('#app details').forEach(d => {
    let hay = false;
    d.querySelectorAll('tr[data-id], tr[data-uid]').forEach(tr => {
      const sel = tr.querySelector('select');               // de un select cuenta solo la opción elegida
      const txt = [sel ? sel.selectedOptions[0]?.textContent : tr.textContent,
        ...[...tr.querySelectorAll('input:not([type=checkbox])')].map(i => i.value)];
      tr.hidden = !!q && !norm(txt.join(' ')).includes(q); hay ||= !tr.hidden;
    });
    if (q) d.open = hay;
  });
}

// Usuarios: el administrador cambia nombre, rol y si está activo (se guarda solo).
// A sí mismo no se puede quitar el rol ni desactivar, para no quedarse afuera.
const ROLES = { encargado: 'Encargado', facturacion: 'Facturación', admin: 'Administrador', robot: 'Robot (Excel diario)' };
const opcionesRol = actual => Object.entries(ROLES).map(([k, t]) => `<option value="${k}" ${(actual || 'encargado') === k ? 'selected' : ''}>${t}</option>`).join('');

function usuariosLista() {
  const box = $('#usuarios'); if (!box) return;
  if (box.contains(document.activeElement)) return; // no pisar lo que se está escribiendo
  const us = S.usuarios.filter(u => !u.reemplazado).sort((a, b) => (a.nombre || '').localeCompare(b.nombre || ''));
  box.innerHTML = `<div class="tabla"><table class="editable"><thead><tr><th>Nombre</th><th>Usuario</th><th>Rol</th><th>Activo</th><th></th></tr></thead><tbody>
    ${us.map(u => { const yo = u.uid === S.yo.uid; return `<tr data-uid="${h(u.uid)}" class="${u.bloqueado ? 'bloqueado' : ''}">
      <td><input data-u="nombre" value="${h(u.nombre)}" aria-label="Nombre"></td>
      <td><input data-u="usuario" value="${h(cortoDe(u))}" placeholder="ej. ${h((u.nombre || 'juan').split(' ')[0].toLowerCase())}" autocapitalize="none" aria-label="Usuario">
        ${mailDe(u) ? `<small class="det">${h(mailDe(u))}</small>` : ''}${yo ? ' <span class="tag">tú</span>' : ''}</td>
      <td><select data-u="rol" ${yo ? 'disabled' : ''} aria-label="Rol">${opcionesRol(u.rol)}</select></td>
      <td class="centro"><input type="checkbox" data-u="activo" ${u.bloqueado ? '' : 'checked'} ${yo ? 'disabled' : ''} aria-label="Activo"></td>
      <td>${yo ? '' : `<button type="button" class="boton chico nueva-clave">${ICO.llave} Nueva contraseña</button>`}</td></tr>`; }).join('')}
  </tbody></table></div>
  <p class="info">Si alguien se olvida la contraseña, tócale <b>🔑 Nueva contraseña</b>, escribe una y pásasela: sigue entrando con el mismo usuario.
    Cada uno también puede cambiar la suya desde ☰ → 🔑 Cambiar mi contraseña. Desactivar = no puede entrar más (sus viajes quedan).</p>`;
  filtrarCatalogos();
  box.querySelectorAll('.nueva-clave').forEach(b => (b.onclick = () => darNuevaClave(S.usuarios.find(u => u.uid === b.closest('tr').dataset.uid))));
  box.querySelectorAll('[data-u]').forEach(inp => (inp.onchange = async () => {
    const uid = inp.closest('tr').dataset.uid, c = inp.dataset.u;
    if (c === 'usuario') {
      const u = S.usuarios.find(x => x.uid === uid), nuevo = inp.value.trim().toLowerCase();
      if (!/^[a-z0-9._-]{2,}$/.test(nuevo)) { inp.value = cortoDe(u); return aviso('El usuario va sin espacios ni @ (letras, números, punto o guion).', true); }
      if (S.usuarios.some(x => x.uid !== uid && !x.reemplazado && cortoDe(x) === nuevo)) { inp.value = cortoDe(u); return aviso(`"${nuevo}" ya lo usa otro.`, true); }
      try { await Datos.cambiarUsuario(u, nuevo, uid === S.yo.uid ? S.yo.email : ''); aviso(`Listo: ahora entra con "${nuevo}" (o con su mail).`); }
      catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
      return;
    }
    const cambio = c === 'activo' ? { bloqueado: !inp.checked } : { [c]: inp.value.trim() };
    if (c === 'nombre' && !cambio.nombre) return aviso('El nombre no puede quedar vacío.', true);
    if (c === 'activo' && !inp.checked && !confirm('¿Desactivar este usuario? No va a poder entrar más.')) { inp.checked = true; return; }
    try { await Datos.guardarUsuario(uid, cambio); aviso('Usuario guardado ✔'); } catch (e) { aviso('No se pudo guardar: ' + e.message, true); }
  }));
}

// El administrador le da una contraseña nueva a otro usuario (sigue entrando con el mismo usuario).
// Con qué entra: su usuario (juan) o su mail real (juan@empresa.com).
const usuarioDe = u => cortoDe(u) || mailDe(u) || '—';
// Usuario corto (sin @) y mail real, si tiene.
const cortoDe = u => { const c = u.usuario || deMail(u.email); return c && !c.includes('@') ? c : ''; };
const mailDe = u => u.mailReal || (u.email && !deMail(u.email).match(/^[^@]+$/) ? u.email : '') || (u.uid === S.yo?.uid && S.yo.email.includes('@') && !S.yo.email.endsWith('gestion-cargas.ada') ? S.yo.email : '');

function darNuevaClave(u) {
  if (!u) return;
  const d = $('#dlg');
  d.innerHTML = `<form method="dialog" id="fNueva">
    <h2>${ICO.llave} Nueva contraseña</h2>
    <p>Contraseña nueva para <b>${h(u.nombre)}</b> (entra con <b>${h(usuarioDe(u))}</b>). Después pásasela: sigue entrando igual que siempre.</p>
    <label>Contraseña nueva <small>(mínimo 6)</small><input name="nueva" minlength="6" required autocomplete="off"></label>
    <div class="botones"><button class="primario" value="ok">Guardar contraseña</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
  </form>`;
  const f = $('#fNueva');
  f.onsubmit = async e => {
    if (e.submitter?.value !== 'ok') return;
    e.preventDefault();
    const btn = f.querySelector('.primario'); btn.disabled = true;
    try {
      const r = await Datos.nuevaClave(u, f.nueva?.value);
      d.close();
      aviso(`Listo: ${usuarioDe(u)} ya entra con la contraseña nueva.`);
    } catch (er) { aviso('No se pudo: ' + er.message, true); btn.disabled = false; }
  };
  d.onclose = null;
  d.showModal();
}

function cambiarMiClave() {
  cerrarMenu();
  const d = $('#dlg');
  d.innerHTML = `<form method="dialog" id="fClave">
    <h2>${ICO.llave} Cambiar mi contraseña</h2>
    <label>Contraseña actual <input type="password" name="actual" autocomplete="current-password" required></label>
    <label>Contraseña nueva <small>(mínimo 6)</small><input type="password" name="nueva" minlength="6" autocomplete="new-password" required></label>
    <label>Repetir la nueva <input type="password" name="otra" minlength="6" autocomplete="new-password" required></label>
    <div class="botones"><button class="primario" value="ok">Cambiar</button><button class="boton" value="no" formnovalidate>Cancelar</button></div>
  </form>`;
  const f = $('#fClave');
  f.onsubmit = async e => {
    if (e.submitter?.value !== 'ok') return;
    e.preventDefault();
    if (f.nueva.value !== f.otra.value) return aviso('Las dos contraseñas nuevas no coinciden.', true);
    try { await Datos.cambiarClave(f.actual.value, f.nueva.value); d.close(); aviso('Contraseña cambiada ✔'); }
    catch (er) { aviso(/wrong-password|invalid-credential/.test(er.code || '') ? 'La contraseña actual no es correcta.' : 'No se pudo cambiar: ' + er.message, true); }
  };
  d.onclose = null;
  d.showModal();
}
