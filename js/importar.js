// Importa el histórico de CARGAS_DIARIAS.xlsx (FECHA, FLETERO, ORIGEN, DESTINO, ACLARACION, VISADO)
// y lo pasa a cargas con los catálogos. Lo que no se reconoce queda escrito en la aclaración.
import { norm, numerosEmbarque } from './util.js';
import { fleteroDe, aFecha } from './cruce.js';

function porClaves(texto, lista) {
  const t = ' ' + norm(texto) + ' ';
  return lista.filter(x => (x.claves || []).some(k => t.includes(' ' + norm(k) + ' '))).map(x => x.id);
}

const basura = s => !/[A-Za-z0-9]/.test(String(s ?? ''));

export function importarHistorico(filas, cat) {
  const enc = (filas[0] || []).map(norm);
  const col = k => enc.findIndex(h => h.startsWith(k));
  const iF = col('FECHA'), iFl = col('FLETERO'), iO = col('ORIGEN'), iD = col('DESTINO'), iA = col('ACLARACION');
  const cargas = [], dudas = [];
  let ultima = null;
  filas.slice(1).forEach((f, i) => {
    const fila = i + 2;
    const fecha = aFecha(f[iF]) || ultima;
    const fl = String(f[iFl] ?? '').trim(), or = String(f[iO] ?? '').trim(), de = String(f[iD] ?? '').trim();
    const acl = iA >= 0 ? String(f[iA] ?? '').trim() : '';
    if (aFecha(f[iF])) ultima = aFecha(f[iF]);
    if (basura(fl) && basura(or) && basura(de)) return; // fila vacía o de separación
    if (!fecha) { dudas.push(`Fila ${fila}: sin fecha`); return; }
    const base = { id: 'h' + fila, fecha, creada: 0, usuario: { nombre: 'Histórico' }, importada: true };
    if (/NO\s*SE\s*CARG/i.test(fl + ' ' + de)) { cargas.push({ ...base, sinCarga: true, origenes: [], destinos: [] }); return; }
    const flet = fleteroDe(fl, cat.fleteros);
    if (!flet) dudas.push(`Fila ${fila}: fletero "${fl}" no está en el catálogo`);
    const origenes = porClaves(or, cat.origenes), destinos = porClaves(de, cat.destinos);
    const notas = [];
    if (!flet) notas.push('Fletero: ' + fl);
    notas.push(`Original: ${or || '—'} → ${de || '—'}`);
    if (acl) notas.push(acl);
    cargas.push({
      ...base,
      fletero: flet?.id || null,
      origenes, destinos,
      directo: /DIRECT/i.test(de),
      embarque: numerosEmbarque(or).filter(n => n.length >= 4).join(' '),
      aclaracion: notas.join(' · '),
    });
  });
  return { cargas, dudas };
}
