// Catálogos iniciales. Se corrigen con el tiempo desde ⚙️ Catálogos.
// fleteros.alias = otras formas en que aparece el nombre en la planilla de HR del sistema.
// lugares: sirven de origen y de destino de cada tramo.
//   zona  = grupo en que se muestran.
//   cruza = un tramo que va a ese lugar se busca en la planilla de HR recibidas en ADA (visado).

export const VERSION_CAT = 2;

export const ZONAS = [
  { id: 'ada', nombre: 'ADA' },
  { id: 'mis', nombre: 'Misiones / Virasoro' },
  { id: 'bsas', nombre: 'Buenos Aires' },
  { id: 'cli', nombre: 'Directo a cliente' },
  { id: 'otro', nombre: 'Otros' },
];

export const TIPOS = {
  ada: { nombre: 'ADA (reparto)', corto: 'ADA' },
  tercero: { nombre: 'Tercero', corto: 'Tercero' },
};

export const SEMILLA = {
  v: VERSION_CAT,
  fleteros: [
    { id: 'romero', nombre: 'ROMERO GUSTAVO', alias: [] },
    { id: 'dacos', nombre: 'DACOS', alias: ['DACCOS', 'TTE DACOS'] },
    { id: 'yaya', nombre: 'YAYA', alias: ['TTE YAYA', 'TTE YAYA ESPINOZA RENATO'] },
    { id: 'monzon', nombre: 'MONZON DAMIAN', alias: ['MONZON', 'MONZON EDGAR DAMIAN'] },
    { id: 'vallejos', nombre: 'VALLEJOS JORGE', alias: ['VALLEJOS', 'TTE VALLEJOS'] },
    { id: 'sanchez', nombre: 'SANCHEZ DANIEL', alias: [] },
    { id: 'maidana', nombre: 'MAIDANA JUAN', alias: ['MAINANA JUAN'] },
    { id: 'zacarias', nombre: 'ZACARIAS MARCELO', alias: [] },
    { id: 'fernandez', nombre: 'FERNANDEZ RAUL', alias: [] },
    { id: 'agusto', nombre: 'DON AGUSTO', alias: ['DON AUGUSTO', 'TTE DON AUGUSTO'] },
    { id: 'renato', nombre: 'DON RENATO', alias: ['TTE DON RENATO'] },
    { id: 'tentor', nombre: 'TENTOR MARCELO', alias: ['TTE TENTOR'] },
    { id: 'belazco', nombre: 'BELAZCO JOSE', alias: ['VELAZCO JOSE', 'BELAZCO JOSE RAUL'] },
    { id: 'belazcor', nombre: 'BELAZCO RICARDO', alias: [] },
    { id: 'soveron', nombre: 'SOVERON MARCELO', alias: [] },
    { id: 'ojeda', nombre: 'OJEDA FACUNDO', alias: ['FACU'] },
    { id: 'ural', nombre: 'TTE URAL', alias: ['TTE GURAL', 'URAL'] },
    { id: 'mierez', nombre: 'MIEREZ', alias: [] },
    { id: 'manianes', nombre: 'MAÑANES', alias: [] },
    { id: 'beterete', nombre: 'BETERETE', alias: [] },
    { id: 'emilio', nombre: 'DON EMILIO', alias: [] },
    { id: 'fabio', nombre: 'FABIO', alias: [] },
    { id: 'laposta', nombre: 'LA POSTA', alias: [] },
    { id: 'gamarra', nombre: 'GAMARRA', alias: [] },
  ],
  lugares: [
    { id: 'repartoada', nombre: 'REPARTO ADA (MISIONES)', zona: 'ada', cruza: false },
    { id: 'adactes', nombre: 'ADA CTES', zona: 'ada', cruza: true },
    { id: 'chodorge', nombre: 'CHODORGE (MONTE CARLO)', zona: 'mis', cruza: false },
    { id: 'acon', nombre: 'ACON TIMBER (VIRASORO)', zona: 'mis', cruza: false },
    { id: 'lasmarias', nombre: 'LAS MARÍAS (VIRASORO)', zona: 'mis', cruza: false },
    { id: 'asecor', nombre: 'ASECOR (VIRASORO)', zona: 'mis', cruza: false },
    { id: 'bsas', nombre: 'BUENOS AIRES', zona: 'bsas', cruza: false },
    { id: 'cepas', nombre: 'CEPAS', zona: 'bsas', cruza: false },
    { id: 'loginter', nombre: 'LOGINTER', zona: 'bsas', cruza: false },
    { id: 'logicargo', nombre: 'LOGICARGO', zona: 'bsas', cruza: false },
    { id: 'caccia', nombre: 'CACCIA', zona: 'bsas', cruza: false },
    { id: 'pompeya', nombre: 'POMPEYA', zona: 'bsas', cruza: false },
    { id: 'branca', nombre: 'BRANCA', zona: 'bsas', cruza: false },
    { id: 'castro', nombre: 'CASTRO', zona: 'bsas', cruza: false },
    { id: 'maseti', nombre: 'MASETI', zona: 'bsas', cruza: false },
    { id: 'jbctes', nombre: 'JB CTES', zona: 'cli', cruza: true },
    { id: 'jbposadas', nombre: 'JB POSADAS', zona: 'cli', cruza: true },
    { id: 'jeman', nombre: 'JEMAN CTES', zona: 'cli', cruza: true },
    { id: 'kohn', nombre: 'KOHN (SÁENZ PEÑA)', zona: 'cli', cruza: true },
    { id: 'gastricini', nombre: 'GASTRICINI (CURUZÚ)', zona: 'cli', cruza: true },
    { id: 'hettinger', nombre: 'HETTINGER (EL DORADO)', zona: 'cli', cruza: true },
    { id: 'santos', nombre: 'SANTOS (QUITILIPI)', zona: 'cli', cruza: true },
    { id: 'onoko', nombre: 'ONOKO (LAS BREÑAS)', zona: 'cli', cruza: true },
    { id: 'maycar', nombre: 'MAYCAR', zona: 'cli', cruza: true },
    { id: 'dimpro', nombre: 'DIMPRO (RCIA)', zona: 'cli', cruza: true },
    { id: 'pedro', nombre: 'PEDRO Y PEDRO (CURUZÚ)', zona: 'cli', cruza: true },
    { id: 'treshermanos', nombre: 'TRES HERMANOS (GOYA)', zona: 'cli', cruza: true },
    { id: 'ceferino', nombre: 'CEFERINO', zona: 'cli', cruza: true },
    { id: 'teknofood', nombre: 'TEKNOFOOD (CTES)', zona: 'otro', cruza: false },
    { id: 'trebol', nombre: 'EL TRÉBOL (STA FE)', zona: 'otro', cruza: false },
    { id: 'santana', nombre: 'SANTANA (PUERTO TIROL)', zona: 'otro', cruza: false },
    { id: 'reconquista', nombre: 'RECONQUISTA (STA FE)', zona: 'otro', cruza: true },
    { id: 'repartoint', nombre: 'REPARTO INTERIOR', zona: 'otro', cruza: true },
  ],
};

// Catálogo de la versión anterior (fleteros/origenes/destinos): se conservan los fleteros.
export function migrarCatalogo(c) {
  if (c?.v === VERSION_CAT) return c;
  return { ...SEMILLA, fleteros: c?.fleteros?.length ? c.fleteros : SEMILLA.fleteros };
}
