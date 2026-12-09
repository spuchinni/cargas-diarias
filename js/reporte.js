// Lo que comparten la app y el programa del Excel diario (herramientas/diario):
// el cruce con la planilla de HR (más los cierres y entregas a mano) y el armado del Excel.
// Sin DOM ni Firebase: se usa igual en el navegador y en Node.
import { cruzar, ESTADOS, LIMITE_HS } from './cruce.js';
import { LUGARES_FIJOS, TIPOS } from './semilla.js';
import { dias, diasHabiles } from './util.js';

export const claveTramo = (v, t) => v.id + ':' + t.id;

// Un renglón por tramo de cada viaje.
export function tramosPlanos(viajes) {
  return viajes.flatMap(v => (v.tramos || []).map((t, n) => ({
    id: claveTramo(v, t), viaje: v, tramo: t, n, fecha: t.fecha, fletero: v.fletero,
    // el último tramo, si no tiene N° de embarque, usa el N° de HR que se puso al cerrar el viaje
    destinos: t.destinos, embarque: t.embarque || (n === v.tramos.length - 1 ? v.recepcion?.hr || '' : ''), creada: (v.creada || 0) + n,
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
    const d = Math.max(0, diasHabiles(desdeCuando(t), r.fecha));
    // si ya cruzó con una HR de la planilla (p. ej. un tramo que no va a ADA), se queda con esa HR
    const reales = p?.recepciones?.length ? p.recepciones : null;
    c.porCarga[k] = { estado: d * 24 <= LIMITE_HS ? 'visado' : 'demora', dias: d, via: reales ? p.via : 'manual', manual: true,
      recepciones: reales || [{ embarque: r.hr || 's/n', fecha: r.fecha }], por: r.por };
  }
  for (const v of viajes) for (const t of v.tramos || []) {
    if (!t.entrega?.fecha) continue;
    const k = claveTramo(v, t);
    c.porCarga[k] = { ...(c.porCarga[k] || {}), estado: 'entregado', dias: Math.max(0, dias(t.fecha, t.entrega.fecha)), entrega: t.entrega };
  }
  return c;
}

// ───────────── Excel ("Exportar a Excel" de la app; la macro CargasDiarias.bas arma lo mismo) ─────────────
export const COLUMNAS = ['FECHA', 'TIPO', 'TRANSPORTE', 'CHOFER', 'TRAMO', 'ORIGEN', 'DESTINO', 'N° EMBARQUE', 'OBSERVACION',
  'VISADO', 'HR RECIBIDA', 'FECHA RECEP.', 'DÍAS', 'CARGÓ'];
const COL_FECHAS = [0, 11];                     // FECHA y FECHA RECEP.
const fechaXls = s => (s ? new Date(Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10))) : '');

// Filas de la hoja Viajes, agrupadas por viaje: un viaje con un solo tramo va en una fila ("solo");
// uno con varios lleva una fila "resumen" (fecha del primer tramo, transporte, chofer, "N tramos", estado del último)
// y debajo sus tramos ("tramo"). bloque = número de viaje (para alternar el color). Orden: del más viejo al más nuevo.
// lista = tramos (de tramosPlanos). n = { fletero(id), chofer(id), lugares(ids) } dan los nombres.
export function filasViajes(lista, cruce, n) {
  const porViaje = new Map();
  for (const x of lista) {
    if (!porViaje.has(x.viaje.id)) porViaje.set(x.viaje.id, []);
    porViaje.get(x.viaje.id).push(x);
  }
  const grupos = [...porViaje.values()].map(l => l.sort((a, b) => a.n - b.n))
    .sort((a, b) => a[0].fecha.localeCompare(b[0].fecha) || (a[0].creada || 0) - (b[0].creada || 0));
  const tramo = x => {
    const p = cruce.porCarga[x.id] || {};
    return [
      fechaXls(x.fecha), TIPOS[x.viaje.tipo]?.corto || '', n.fletero(x.fletero), n.chofer(x.viaje.chofer),
      `${x.n + 1}/${x.viaje.tramos.length}`, n.lugares(x.tramo.origenes), n.lugares(x.tramo.destinos),
      x.embarque || '', x.tramo.aclaracion || '', ESTADOS[p.estado]?.txt || '',
      (p.recepciones || []).map(r => r.embarque).join(' / '),
      p.entrega ? fechaXls(p.entrega.fecha) : p.recepciones?.length ? fechaXls(p.recepciones[0].fecha) : '',
      p.entrega || p.recepciones?.length ? p.dias : '', x.viaje.usuario?.nombre || '',
    ];
  };
  const filas = [];
  grupos.forEach((l, bloque) => {
    if (l.length === 1) return filas.push({ tipo: 'solo', bloque, valores: tramo(l[0]) });
    const v = l[0].viaje, ult = l.at(-1), p = cruce.porCarga[ult.id] || {};
    filas.push({ tipo: 'resumen', bloque, valores: [
      fechaXls(l[0].fecha), TIPOS[v.tipo]?.corto || '', n.fletero(v.fletero), n.chofer(v.chofer),
      `${l.length} tramos`, n.lugares(l[0].tramo.origenes), n.lugares(ult.tramo.destinos),
      '', '', ESTADOS[p.estado]?.txt || '', '', '', '', v.usuario?.nombre || '',
    ] });
    l.forEach(x => filas.push({ tipo: 'tramo', bloque, valores: tramo(x) }));
  });
  return filas;
}

// Libro con formato (ExcelJS): hoja Viajes con encabezado fijo, autofiltro, bordes, filas alternadas por viaje y
// los tramos agrupados debajo de su viaje (contraídos, botón +/- arriba); hoja "HR sin viaje" como tabla de Excel.
// En Viajes no se usa una tabla de Excel (ListObject) porque las filas resumen y el agrupado no conviven bien con ella.
export function libroExcelFormato(ExcelJS, lista, cruce, n, desdeHR = '') {
  const AZUL = 'FF215096', BANDA = 'FFEEF3F9', BORDE = { style: 'thin', color: { argb: 'FFD9DEE6' } };
  const filas = filasViajes(lista, cruce, n);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Viajes', {
    views: [{ state: 'frozen', ySplit: 1 }],
    properties: { outlineLevelRow: 1, outlineProperties: { summaryBelow: false } },
  });
  ws.addRow(COLUMNAS);
  for (const f of filas) {
    const r = ws.addRow(f.valores);
    if (f.tipo === 'resumen') r.font = { name: 'Calibri', size: 11, bold: true };
    if (f.tipo === 'tramo') { r.outlineLevel = 1; r.hidden = true; r.getCell(5).alignment = { indent: 1 }; }
    if (f.bloque % 2 === 1) r.eachCell({ includeEmpty: true }, c => (c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BANDA } }));
  }
  const cab = ws.getRow(1);
  cab.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  cab.eachCell(c => (c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AZUL } }));
  for (let i = 1; i <= ws.rowCount; i++) {
    const r = ws.getRow(i);
    for (let c = 1; c <= COLUMNAS.length; c++) r.getCell(c).border = { top: BORDE, left: BORDE, bottom: BORDE, right: BORDE };
  }
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: Math.max(1, ws.rowCount), column: COLUMNAS.length } };
  ajustarColumnas(ws, [COLUMNAS, ...filas.map(f => f.valores)], COL_FECHAS);

  const sob = cruce.sobrantes.filter(r => !desdeHR || r.fecha >= desdeHR);
  if (sob.length) {
    const ws2 = wb.addWorksheet('HR sin viaje', { views: [{ state: 'frozen', ySplit: 1 }] });
    const cols = ['FECHA RECEP.', 'N° EMBARQUE', 'TRANSPORTE', 'VALOR', 'REMITOS'];
    const datos = sob.map(r => [fechaXls(r.fecha), r.embarque || '', r.fletero || '', r.valor ?? null, r.remitos ?? null]);
    ws2.addTable({ name: 'HRSinViaje', ref: 'A1', headerRow: true, style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: cols.map(name => ({ name, filterButton: true })), rows: datos });
    ws2.getColumn(4).numFmt = '#,##0.00';
    ajustarColumnas(ws2, [cols, ...datos], [0]);
  }
  return wb;
}

// Ancho de columnas según el contenido (como "Autoajustar"), con tope; fechas en dd/mm/yyyy.
function ajustarColumnas(ws, filas, colFechas) {
  filas[0].forEach((_, c) => {
    const largo = Math.max(...filas.map(f => (f[c] instanceof Date ? 10 : String(f[c] ?? '').length)));
    ws.getColumn(c + 1).width = Math.min(Math.max(largo + 2, 8), 60);
    if (colFechas.includes(c)) ws.getColumn(c + 1).numFmt = 'dd/mm/yyyy';
  });
}
