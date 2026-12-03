// Recursos fijos y listas de opciones. Fleteros, lugares y choferes arrancan vacíos y se agregan
// a medida que aparecen (botón ＋ en el viaje) o desde ⚙️ Catálogos.

export const ZONAS = [
  { id: 'ada', nombre: 'ADA' },
  { id: 'mis', nombre: 'Misiones / Virasoro' },
  { id: 'bsas', nombre: 'Buenos Aires' },
  { id: 'cli', nombre: 'Cliente (entrega directa)' },
  { id: 'otro', nombre: 'Otros' },
];

export const TIPOS = {
  ada: { nombre: 'ADA (reparto)', corto: 'ADA' },
  tercero: { nombre: 'Tercero', corto: 'Tercero' },
};

// Lugares que no se pueden borrar ni cambiar.
// cruza = un tramo que va a ese lugar se busca en la planilla de HR recibidas en ADA (visado).
export const LUGARES_FIJOS = [
  { id: 'repartoada', nombre: 'REPARTO ADA', zona: 'ada', cruza: false, fijo: true },
  { id: 'adactes', nombre: 'ADA CTES', zona: 'ada', cruza: true, fijo: true },
];

// El cruce con la planilla de HR se muestra desde acá (última semana de noviembre: antes no se usaba la app).
// La macro del Excel diario tiene el mismo ajuste en config.ini (desdeHR).
export const DESDE_HR = '2026-11-23';
