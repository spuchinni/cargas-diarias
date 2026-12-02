// Lo que comparten la app y el programa del Excel diario (herramientas/diario):
// el cruce con la planilla de HR (más los cierres y entregas a mano) y el armado del Excel.
// Sin DOM ni Firebase: se usa igual en el navegador y en Node.
import { cruzar, ESTADOS, LIMITE_HS } from './cruce.js';
import { LUGARES_FIJOS, TIPOS } from './semilla.js';
import { dias } from './util.js';

export const claveTramo = (v, t) => v.id + ':' + t.id;

// Un renglón por tramo de cada viaje.
export function tramosPlanos(viajes) {
  return viajes.flatMap(v => (v.tramos || []).map((t, n) => ({
    id: claveTramo(v, t), viaje: v, tramo: t, n, fecha: t.fecha, fletero: v.fletero,
    destinos: t.destinos, embarque: t.embarque, creada: (v.creada || 0) + n,
  })));
}

// Se cruza con la planilla de HR: ADA CTES y las entregas directas a cliente.
export const todosLugares = lugaresCol => [...LUGARES_FIJOS, ...(lugaresCol || []).map(x => ({ ...x, cruza: x.zona === 'cli' }))];

// El viaje termina cuando llega a base (ADA CTES).
export const vaABase = t => (t?.destinos || []).includes('adactes');
// Las 24 hs para volver a base se cuentan desde la entrega al cliente si la hubo; si no, desde la carga.
export const desdeCuando = t => (t?.entrega?.fecha > t?.fecha ? t.entrega.fecha : t?.fecha);

// Cruce con la planilla de HR + "Cerrar viaje" (recepción a mano) + "📦 Entregado".
export function calcularCruce(viajes, recs, cat, hoyStr) {
  const c = cruzar(tramosPlanos(viajes), recs, cat, hoyStr);
  for (const v of viajes) {
    const r = v.recepcion, t = v.tramos?.at(-1);
    if (!r?.fecha || !t) continue;
    const k = claveTramo(v, t), p = c.porCarga[k];
    if (p && ['visado', 'demora'].includes(p.estado)) continue;
    const d = Math.max(0, dias(desdeCuando(t), r.fecha));
    c.porCarga[k] = { estado: d * 24 <= LIMITE_HS ? 'visado' : 'demora', dias: d, via: 'manual',
      recepciones: [{ embarque: r.hr || 's/n', fecha: r.fecha }], por: r.por };
  }
  for (const v of viajes) for (const t of v.tramos || []) {
    if (!t.entrega?.fecha) continue;
    const k = claveTramo(v, t);
    c.porCarga[k] = { ...(c.porCarga[k] || {}), estado: 'entregado', dias: Math.max(0, dias(t.fecha, t.entrega.fecha)), entrega: t.entrega };
  }
  return c;
}

// Excel con las mismas columnas que "Todos los viajes" (hoja Viajes) y las HR recibidas sin viaje.
// lista = tramos (de tramosPlanos), más nuevo primero. n = { fletero(id), chofer(id), lugares(ids) } dan los nombres.
export function libroExcel(XLSX, lista, cruce, n) {
  const fecha = s => new Date(s + 'T12:00:00');
  const filas = [...lista].reverse().map(x => {
    const p = cruce.porCarga[x.id] || {};
    return {
      FECHA: fecha(x.fecha), TIPO: TIPOS[x.viaje.tipo]?.corto || '', TRANSPORTE: n.fletero(x.fletero), CHOFER: n.chofer(x.viaje.chofer),
      TRAMO: `${x.n + 1}/${x.viaje.tramos.length}`, ORIGEN: n.lugares(x.tramo.origenes), DESTINO: n.lugares(x.tramo.destinos),
      'N° EMBARQUE': x.embarque || '', OBSERVACION: x.tramo.aclaracion || '', VISADO: ESTADOS[p.estado]?.txt || '',
      'HR RECIBIDA': (p.recepciones || []).map(r => r.embarque).join(' / '),
      'FECHA RECEP.': p.entrega ? fecha(p.entrega.fecha) : p.recepciones?.length ? fecha(p.recepciones[0].fecha) : '',
      'DÍAS': p.entrega || p.recepciones?.length ? p.dias : '', 'CARGÓ': x.viaje.usuario?.nombre || '',
    };
  });
  const ws = XLSX.utils.json_to_sheet(filas, { cellDates: true, dateNF: 'dd/mm/yyyy' });
  ws['!cols'] = [12, 8, 20, 20, 6, 30, 30, 14, 36, 18, 16, 12, 6, 14].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Viajes');
  const sob = cruce.sobrantes.map(r => ({ 'FECHA RECEP.': fecha(r.fecha), 'N° EMBARQUE': r.embarque, TRANSPORTE: r.fletero, VALOR: r.valor, REMITOS: r.remitos }));
  if (sob.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sob, { cellDates: true, dateNF: 'dd/mm/yyyy' }), 'HR sin viaje');
  return wb;
}
