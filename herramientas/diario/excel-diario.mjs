// Excel diario de Gestión de Cargas (corre en la PC del trabajo, de lunes a viernes a las 22 hs).
// 1) Si encuentra la planilla de HR recibidas del día en "carpetaHR", la sube a la app (como el botón 📥).
// 2) Baja los viajes y guarda "Todos los viajes" en "salida" (por defecto \\192.168.10.105\ada s.a\CARGAS DIARIAS.xlsx),
//    con las mismas columnas que el botón "Exportar a Excel". El mail que ya está automatizado lo toma de ahí.
// Configuración: config.json al lado de este archivo (ver config.ejemplo.json). Uso: node excel-diario.mjs
// Para la PC del trabajo se usa la versión en un solo archivo (excel-diario.cjs, sin instalar nada):
//   npm run armar   (dentro de herramientas/diario)
import fs from 'node:fs';
import path from 'node:path';
import XLSX from 'xlsx';
import { initializeApp } from 'firebase/app';
import * as A from 'firebase/auth';
import * as F from 'firebase/firestore';
import { FIREBASE } from '../../js/config.js';
import { leerPlanillaHR } from '../../js/cruce.js';
import { calcularCruce, tramosPlanos, todosLugares, libroExcel } from '../../js/reporte.js';
import { hoy, sumarDias } from '../../js/util.js';

// Carpeta del programa (donde están config.json y el log): la del archivo que se ejecutó.
const AQUI = path.dirname(path.resolve(process.argv[1] || '.'));
const DOMINIO = 'gestion-cargas.ada'; // el mismo de js/datos.js
const log = (...a) => console.log(new Date().toLocaleString('es-AR'), '·', ...a);

function leerConfig() {
  const f = path.join(AQUI, 'config.json');
  if (!fs.existsSync(f)) throw new Error('Falta config.json (copiar config.ejemplo.json y completarlo).');
  const c = JSON.parse(fs.readFileSync(f, 'utf8'));
  return { dias: 30, salida: '\\\\192.168.10.105\\ada s.a\\CARGAS DIARIAS.xlsx', carpetaHR: '', horasHR: 36, ...c };
}

// La planilla de HR más nueva de la carpeta, si es de las últimas horas.
function planillaHR(carpeta, horas) {
  if (!carpeta) return null;
  if (!fs.existsSync(carpeta)) { log(`⚠️ No encuentro la carpeta de HR: ${carpeta}`); return null; }
  const l = fs.readdirSync(carpeta).filter(n => /^Planilla_HR_recibidas.*\.xlsx$/i.test(n) && !n.startsWith('~$'))
    .map(n => ({ f: path.join(carpeta, n), t: fs.statSync(path.join(carpeta, n)).mtimeMs })).sort((a, b) => b.t - a.t);
  if (!l.length) { log('⚠️ No hay ninguna Planilla_HR_recibidas*.xlsx en', carpeta); return null; }
  if (Date.now() - l[0].t > horas * 3600e3) { log(`⚠️ La planilla más nueva (${path.basename(l[0].f)}) tiene más de ${horas} hs: no se sube.`); return null; }
  return l[0].f;
}

// ── Firebase ──
async function conectar(cfg) {
  const app = initializeApp(FIREBASE);
  const db = F.getFirestore(app);
  let mail = cfg.usuario.includes('@') ? cfg.usuario : `${cfg.usuario}@${DOMINIO}`;
  try { const l = await F.getDoc(F.doc(db, 'logins', cfg.usuario.trim().toLowerCase())); if (l.exists()) mail = l.data().email; } catch (e) { /* prueba directo */ }
  await A.signInWithEmailAndPassword(A.getAuth(app), mail.toLowerCase(), cfg.clave);
  const todos = async q => (await F.getDocs(q)).docs.map(d => ({ ...d.data(), id: d.id }));
  return {
    async subirRecepciones(l) {
      for (let i = 0; i < l.length; i += 400) {
        const b = F.writeBatch(db);
        l.slice(i, i + 400).forEach(r => { const { id, ...d } = r; b.set(F.doc(db, 'recepciones', id), JSON.parse(JSON.stringify({ ...d, subida: Date.now() }))); });
        await b.commit();
      }
    },
    async bajar(desde) {
      const col = n => F.collection(db, n);
      const [fleteros, lugares, choferes, recientes, abiertos, recs] = await Promise.all([
        todos(col('fleteros')), todos(col('lugares')), todos(col('choferes')),
        todos(F.query(col('viajes'), F.where('ultima', '>=', desde))),
        todos(F.query(col('viajes'), F.where('cerrado', '==', false))),
        todos(F.query(col('recepciones'), F.where('fecha', '>=', sumarDias(desde, -5)))),
      ]);
      const viajes = [...new Map([...recientes, ...abiertos].map(v => [v.id, { ...v, creada: v.creada?.toMillis?.() ?? v.creada ?? 0 }])).values()];
      return { fleteros, lugares, choferes, viajes, recs };
    },
  };
}

// Arma el libro con los datos bajados (también lo usa la prueba).
export function armar(d, desde, hoyStr) {
  const lug = todosLugares(d.lugares);
  const cruce = calcularCruce(d.viajes, d.recs, { fleteros: d.fleteros, lugares: lug }, hoyStr);
  const nombre = (l, i) => l.find(x => x.id === i)?.nombre || '';
  const lista = tramosPlanos(d.viajes).filter(x => x.fecha >= desde)
    .sort((a, b) => b.fecha.localeCompare(a.fecha) || (b.creada || 0) - (a.creada || 0));
  const wb = libroExcel(XLSX, lista, cruce, {
    fletero: i => nombre(d.fleteros, i), chofer: i => nombre(d.choferes, i),
    lugares: ids => (ids || []).map(i => nombre(lug, i)).filter(Boolean).join(' + '),
  });
  return { wb, tramos: lista.length };
}

// Escribe al lado y después reemplaza, así nunca queda un Excel a medias en la carpeta compartida.
function guardar(wb, destino) {
  const tmp = destino.replace(/\.xlsx$/i, '') + ' (guardando).xlsx';
  XLSX.writeFile(wb, tmp);
  try { fs.rmSync(destino, { force: true }); fs.renameSync(tmp, destino); }
  catch (e) {
    fs.rmSync(tmp, { force: true });
    throw new Error(`No se pudo reemplazar "${destino}" (¿está abierto en Excel?): ${e.message}`);
  }
}

async function main() {
  const cfg = leerConfig();
  const hoyStr = hoy(), desde = sumarDias(hoyStr, -cfg.dias);
  log('Inicio. Viajes desde', desde, '→', cfg.salida);
  const base = await conectar(cfg);
  const hr = planillaHR(cfg.carpetaHR, cfg.horasHR);
  if (hr) {
    const wbHR = XLSX.readFile(hr, { cellDates: true });
    const ws = wbHR.Sheets.Planilla || wbHR.Sheets[wbHR.SheetNames[0]];
    const l = leerPlanillaHR(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true }));
    await base.subirRecepciones(l);
    log(`HR subida: ${path.basename(hr)} (${l.length} recepciones).`);
  }
  const datos = await base.bajar(desde);
  const { wb, tramos } = armar(datos, desde, hoyStr);
  guardar(wb, cfg.salida);
  log(`✔ Guardado ${cfg.salida} (${tramos} tramos, ${datos.viajes.length} viajes).`);
}

if (/excel-diario\.(mjs|cjs)$/i.test(process.argv[1] || '')) {
  main().then(() => process.exit(0)).catch(e => { log('❌ ERROR:', e.message); process.exit(1); });
}
