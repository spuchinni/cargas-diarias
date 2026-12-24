// Cruce de las cargas con la planilla de HR recibidas en ADA (el "visado" automático).
import { norm, claveNombre, dias, diasHabiles, numerosEmbarque } from './util.js';

export const LIMITE_HS = 24;      // tiempo máximo de viaje antes de marcarlo como demorado
export const DIAS_SIN_RECEP = 7;  // después de esto, "sin recepción"
const VENTANA_FLETERO = 10;       // días hacia adelante para buscar por fletero + fecha
const VENTANA_EMBARQUE = 30;      // por número de embarque (exacto) se busca más lejos

export const ESTADOS = {
  visado:       { txt: 'Entregado en ADA', ico: '✅', orden: 5 },
  demora:       { txt: 'Entregado en ADA con demora', ico: '🟠', orden: 4 },
  pendiente:    { txt: 'En viaje',          ico: '⏳', orden: 3 },
  demorado:     { txt: 'Demorado',          ico: '⚠️', orden: 1 },
  sinrecepcion: { txt: 'Sin recepción',     ico: '❌', orden: 0 },
  entregado:    { txt: 'Entregado al cliente', ico: '📦', orden: 5 },
  sindatos:     { txt: 'Falta planilla HR',  ico: '❔', orden: 2 },
  noaplica:     { txt: 'No va a ADA',       ico: '➖', orden: 6 },
  sincarga:     { txt: 'No se cargó nada',  ico: '·',  orden: 7 },
};

// Busca el fletero del catálogo que corresponde a un nombre escrito de cualquier forma.
export function fleteroDe(texto, fleteros) {
  const k = claveNombre(texto);
  if (!k) return null;
  for (const f of fleteros) {
    if ([f.nombre, ...(f.alias || [])].some(n => claveNombre(n) === k)) return f;
  }
  // Si no es idéntico: el nombre (o un alias) del catálogo está contenido en el texto.
  const pal = new Set(k.split(' '));
  let mejor = null, largo = 0;
  for (const f of fleteros) {
    for (const n of [f.nombre, ...(f.alias || [])]) {
      const ps = claveNombre(n).split(' ').filter(Boolean);
      if (ps.length && ps.every(p => pal.has(p)) && ps.join(' ').length > largo) {
        mejor = f; largo = ps.join(' ').length;
      }
    }
  }
  return mejor;
}

// Si en el sistema se corrige el N° de una HR ("307/7978/8142" → "307/8142"), la planilla nueva la trae con otro id y la
// vieja queda guardada. La vieja se descarta cuando hay otra con la misma fecha y fletero que comparte un número y se subió
// después (las que siguen en la planilla se vuelven a subir juntas, así que tienen la misma hora de subida).
// La que queda guarda en "reemplaza" los ids de las viejas (por si ya estaban en una factura).
const MARGEN_SUBIDA = 5 * 60e3;
export function vigentes(recs) {
  const l = recs.map(r => ({ r, nums: numerosEmbarque(r.embarque), flet: claveNombre(r.fletero), subida: r.subida || 0 }));
  const comunes = (a, b) => a.nums.filter(n => b.nums.includes(n)).length;
  const nuevasDe = a => l.filter(b => b !== a && b.r.fecha === a.r.fecha && b.flet === a.flet &&
    b.subida - a.subida > MARGEN_SUBIDA && comunes(a, b) > 0);
  const viejas = new Set(l.filter(a => nuevasDe(a).length));
  const reemplaza = new Map();
  for (const a of viejas) {
    const b = nuevasDe(a).filter(x => !viejas.has(x)).sort((x, y) => comunes(a, y) - comunes(a, x))[0];
    if (b) reemplaza.set(b, [...(reemplaza.get(b) || []), a.r.id]);
  }
  return l.filter(x => !viejas.has(x)).map(x => (reemplaza.has(x) ? { ...x.r, reemplaza: reemplaza.get(x) } : x.r));
}

// cargas: tramos [{id, fecha, fletero, destinos[], embarque, sinCarga}]
// recepciones: [{id, fecha, embarque, fletero(texto), valor, remitos}]
// cat: {fleteros, lugares}
// Devuelve { porCarga: {id: {estado, recepciones[], dias, via}}, sobrantes: [recepciones sin carga], hasta }
export function cruzar(cargas, recepciones, cat, hoyStr) {
  const destCruza = Object.fromEntries((cat.lugares || cat.destinos || []).map(d => [d.id, d.cruza !== false]));
  const recs = recepciones
    .filter(r => r.fecha)
    .map(r => ({ ...r, _nums: numerosEmbarque(r.embarque), _flet: fleteroDe(r.fletero, cat.fleteros || [])?.id || null }));
  const hasta = recs.reduce((m, r) => (r.fecha > m ? r.fecha : m), '');
  const desde = recs.reduce((m, r) => (r.fecha < m ? r.fecha : m), '9999-99-99');
  // Para medir demoras se toma la fecha de la última planilla subida (si no, hoy):
  // si la planilla no está al día, no se marca todo como demorado.
  const ref = hasta && hasta < hoyStr ? hasta : hoyStr;

  const porCarga = {};
  const usadas = new Set();
  const asignar = (c, r, via) => {
    usadas.add(r.id);
    const p = porCarga[c.id] || (porCarga[c.id] = { recepciones: [], via });
    p.recepciones.push(r);
  };

  const aCruzar = [], fuera = [];
  for (const c of cargas) {
    if (c.sinCarga) { porCarga[c.id] = { estado: 'sincarga', recepciones: [] }; continue; }
    const ds = c.destinos || [];
    if (ds.length && ds.every(d => destCruza[d] === false)) {
      porCarga[c.id] = { estado: 'noaplica', recepciones: [] };
      if (c.embarque) fuera.push({ ...c, _nums: numerosEmbarque(c.embarque) });
      continue;
    }
    aCruzar.push({ ...c, _nums: numerosEmbarque(c.embarque) });
  }
  aCruzar.sort((a, b) => (a.fecha + (a.creada || 0)).localeCompare(b.fecha + (b.creada || 0)));

  // 1) Por número de embarque (exacto). Primero los viajes del mismo transporte que la HR (una HR puede traer
  //    embarques de dos viajes) y después el resto.
  for (const mismo of [true, false]) for (const c of aCruzar) {
    if (!c._nums.length) continue;
    for (const r of recs) {
      if (usadas.has(r.id) || (mismo && (!r._flet || r._flet !== c.fletero))) continue;
      const d = dias(c.fecha, r.fecha);
      if (d < -1 || d > VENTANA_EMBARQUE) continue;
      if (r._nums.some(n => c._nums.includes(n))) asignar(c, r, 'embarque');
    }
  }
  // 2) Por fletero + fecha, la recepción más cercana posterior a la carga.
  for (const c of aCruzar) {
    if (porCarga[c.id] || !c.fletero) continue;
    let mejor = null, md = 1e9;
    for (const r of recs) {
      if (usadas.has(r.id) || r._flet !== c.fletero) continue;
      const d = dias(c.fecha, r.fecha);
      if (d < 0 || d > VENTANA_FLETERO) continue;
      // si la carga dice un embarque y la HR tiene otro, no es esa
      if (c._nums.length && r._nums.length && !r._nums.some(n => c._nums.includes(n))) continue;
      if (d < md) { md = d; mejor = r; }
    }
    if (mejor) asignar(c, mejor, 'fletero');
  }

  // 3) Tramos que no van a ADA (p. ej. directos de reparto a Bs As) pero tienen HR en el sistema:
  //    se cruzan solo por N° de embarque, para que la HR no quede "sin viaje". El estado sigue siendo "No va a ADA".
  for (const c of fuera) {
    for (const r of recs) {
      if (usadas.has(r.id)) continue;
      const d = dias(c.fecha, r.fecha);
      if (d < -1 || d > VENTANA_EMBARQUE) continue;
      if (r._nums.some(n => c._nums.includes(n))) {
        usadas.add(r.id);
        const p = porCarga[c.id]; p.recepciones.push(r); p.via = 'embarque';
      }
    }
  }
  // Estados
  for (const c of aCruzar) {
    const p = porCarga[c.id];
    if (p) {
      const d = Math.min(...p.recepciones.map(r => diasHabiles(c.fecha, r.fecha)));
      p.dias = d;
      p.estado = d * 24 <= LIMITE_HS ? 'visado' : 'demora';
      // cruzó por número de embarque pero la HR dice otro fletero: avisar
      if (p.via === 'embarque' && c.fletero) {
        const otras = p.recepciones.filter(r => r._flet && r._flet !== c.fletero).map(r => r.id);
        if (otras.length) p.otroFletero = otras;
      }
    } else if (recs.length && c.fecha < desde) {
      // la carga es anterior a las planillas de HR subidas: no se puede saber
      porCarga[c.id] = { estado: 'sindatos', recepciones: [] };
    } else {
      const d = diasHabiles(c.fecha, ref);
      porCarga[c.id] = {
        estado: d * 24 <= LIMITE_HS ? 'pendiente' : d <= DIAS_SIN_RECEP ? 'demorado' : 'sinrecepcion',
        recepciones: [], dias: d,
      };
    }
  }
  const sobrantes = recs.filter(r => !usadas.has(r.id));
  return { porCarga, sobrantes, hasta, desde: recs.length ? desde : '' };
}

// Lee las filas de la hoja "Planilla" del Excel de HR recibidas (array de arrays, con encabezado).
export function leerPlanillaHR(filas) {
  const enc = (filas[0] || []).map(norm);
  const col = (...ks) => enc.findIndex(h => ks.some(k => h.includes(k)));
  const iF = col('FECHA'), iE = col('EMBARQUE', 'HM'), iFl = col('FLETERO'), iV = col('VALOR'), iR = col('REMITO');
  if (iF < 0 || iE < 0 || iFl < 0) throw new Error('No encuentro las columnas Fecha / N° EMBARQUE / Fletero');
  const out = [];
  for (const f of filas.slice(1)) {
    const fecha = aFecha(f[iF]);
    const emb = String(f[iE] ?? '').trim();
    if (!fecha || !emb) continue; // fila TOTAL o vacía
    out.push({
      id: norm(emb).replace(/ /g, '-'),
      fecha, embarque: emb,
      fletero: String(f[iFl] ?? '').trim(),
      valor: typeof f[iV] === 'number' ? f[iV] : null,
      remitos: typeof f[iR] === 'number' ? f[iR] : null,
    });
  }
  return out;
}

// Acepta Date, número de serie de Excel o texto dd/mm/aaaa.
export function aFecha(v) {
  if (v == null || v === '') return null;
  if (v instanceof Date && !isNaN(v)) {
    const z = n => String(n).padStart(2, '0');
    return `${v.getFullYear()}-${z(v.getMonth() + 1)}-${z(v.getDate())}`;
  }
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    return new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5).toISOString().slice(0, 10);
  }
  const m = String(v).match(/(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})/);
  if (m) {
    const a = m[3].length === 2 ? '20' + m[3] : m[3];
    return `${a}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  }
  const iso = String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return iso ? iso[0] : null;
}
