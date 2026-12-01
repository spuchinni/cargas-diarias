// Prueba el importador y el cruce con las planillas reales.
// Uso: node herramientas/probar-cruce.mjs CARGAS_DIARIAS.xlsx Planilla_HR.xlsx [hoy AAAA-MM-DD]
import XLSX from 'xlsx';
import { SEMILLA } from '../js/semilla.js';
import { importarHistorico } from '../js/importar.js';
import { cruzar, leerPlanillaHR, ESTADOS } from '../js/cruce.js';
import { fechaAr } from '../js/util.js';

const [, , fCargas, fHR, hoy = '2026-12-01'] = process.argv;
const hoja = (f, nombre) => {
  const wb = XLSX.readFile(f, { cellDates: true });
  const ws = wb.Sheets[nombre] || wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true });
};
const { cargas, dudas } = importarHistorico(hoja(fCargas), SEMILLA);
const recs = leerPlanillaHR(hoja(fHR, 'Planilla'));
const { porCarga, sobrantes, hasta } = cruzar(cargas, recs, SEMILLA, hoy);

console.log(`Cargas importadas: ${cargas.length} · dudas: ${dudas.length}`);
dudas.forEach(d => console.log('  ' + d));
console.log(`Recepciones: ${recs.length} (hasta ${fechaAr(hasta)})`);
const fl = Object.fromEntries(SEMILLA.fleteros.map(f => [f.id, f.nombre]));
const desde = recs.reduce((m, r) => (r.fecha < m ? r.fecha : m), '9999');
const cuenta = {};
for (const c of cargas.filter(c => c.fecha >= '2026-10-25')) {
  const p = porCarga[c.id];
  cuenta[p.estado] = (cuenta[p.estado] || 0) + 1;
  console.log(fechaAr(c.fecha), (fl[c.fletero] || '?').padEnd(18), ESTADOS[p.estado].ico, ESTADOS[p.estado].txt.padEnd(18),
    p.recepciones.map(r => `${r.embarque} ${fechaAr(r.fecha)} (${p.via})`).join(', '));
}
console.log('Estados desde 25/10:', cuenta);
console.log('HR sin carga:', sobrantes.map(r => `${fechaAr(r.fecha)} ${r.embarque} ${r.fletero}`));
