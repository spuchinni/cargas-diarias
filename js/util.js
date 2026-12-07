// Funciones comunes (sin dependencias: se usan también desde Node para las pruebas).

// Texto normalizado: mayúsculas, sin tildes, solo letras/números separados por un espacio.
export function norm(s) {
  return String(s ?? '')
    .normalize('NFD').replace(/[̀-ͯ]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9Ñ]+/g, ' ')
    .trim();
}

// Palabras que no sirven para reconocer a un fletero.
const RELLENO = new Set(['TTE', 'TRANSPORTE', 'TRANSP', 'EN', 'EL', 'DE', 'CAMION', 'FE', 'ERRATAS']);

// Clave de un nombre de fletero: palabras ordenadas, sin "TTE" ni relleno.
// Así "JUAN MAIDANA" y "MAIDANA JUAN" dan lo mismo.
export function claveNombre(s) {
  return norm(s).split(' ').filter(p => p && !RELLENO.has(p)).sort().join(' ');
}

// Fecha 'AAAA-MM-DD' (hora local) a partir de Date.
export function iso(d) {
  const z = n => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}`;
}

export function hoy() { return iso(new Date()); }

// Días entre dos fechas 'AAAA-MM-DD' (b - a).
export function dias(a, b) {
  const t = s => Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10));
  return Math.round((t(b) - t(a)) / 864e5);
}

// Feriados nacionales (no cuentan como días de demora). Los "días no laborables" (turísticos,
// Jueves Santo) NO van acá: para el depósito son días normales.
// 2027: falta que el Gobierno fije el traslado del 20/11 (cae sábado); agregarlo cuando salga.
export const FERIADOS = new Set([
  '2026-01-01', '2026-02-16', '2026-02-17', '2026-03-24', '2026-04-02', '2026-04-03', '2026-05-01', '2026-05-25', '2026-06-15', '2026-06-20', '2026-07-09', '2026-08-17', '2026-10-12', '2026-11-09', '2026-11-23', '2026-12-08', '2026-12-25',
  '2027-01-01', '2027-02-08', '2027-02-09', '2027-03-24', '2027-03-26', '2027-04-02', '2027-05-01', '2027-05-25', '2027-06-20', '2027-06-21', '2027-07-09', '2027-08-16', '2027-10-11', '2027-12-08', '2027-12-25',
]);

// Días de demora entre a y b: cuenta los días de a+1 hasta b, sin domingos ni feriados.
// Si b no es posterior a a, devuelve lo mismo que dias().
export function diasHabiles(a, b) {
  const total = dias(a, b);
  if (!(total > 0)) return total;
  let n = 0;
  for (let i = 1; i <= total; i++) {
    const f = sumarDias(a, i);
    if (new Date(f + 'T12:00:00Z').getUTCDay() !== 0 && !FERIADOS.has(f)) n++;
  }
  return n;
}

export function sumarDias(s, n) {
  const d = new Date(Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10) + n));
  return d.toISOString().slice(0, 10);
}

// '2026-11-05' -> '05/11/2026'
export function fechaAr(s) {
  return s ? `${s.slice(8, 10)}/${s.slice(5, 7)}/${s.slice(0, 4)}` : '';
}

// Números de embarque dentro de un texto ("278/5682", "CEPAS 6100005530 + POMPEYA").
// Devuelve los números sin ceros de relleno; los de CEPAS (6100xxxxxx) quedan como xxxxxx.
export function numerosEmbarque(s) {
  const out = [];
  for (const m of String(s ?? '').matchAll(/\d{3,}/g)) {
    let n = m[0];
    if (n.length === 10 && n.startsWith('61')) n = n.slice(2); // pedido de CEPAS 61000xxxxx
    n = n.replace(/^0+/, '');
    if (n.length >= 3 && !out.includes(n)) out.push(n);
  }
  return out;
}

export function id() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}
