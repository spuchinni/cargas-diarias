# Cargas diarias

App web para que los encargados de depósito registren las cargas del día (celular o PC) y
el visado automático contra la planilla de HR recibidas en ADA que sale del sistema.

- **Encargados**: ➕ Cargar (fecha, fletero, orígenes, N° de embarque/HM, destinos, directo, aclaración,
  "No se cargó nada") y 📋 Cargas. Pueden corregir o borrar lo suyo hasta 2 días después.
- **Administrador**: además 📥 HR recibidas (subir el Excel del sistema, ver HR sin carga),
  📊 Resumen por fletero y mes, ⚙️ Catálogos (fleteros con sus otros nombres, orígenes, destinos,
  usuarios, importar la planilla vieja).

## Visado (js/cruce.js)
1. Por **N° de embarque/HM** (exacto; los pedidos de CEPAS 6100005530 = HR 5530).
2. Si no hay número: por **fletero + fecha** (la HR más cercana hasta 10 días después; se marca con ≈).

| Estado | Cuándo |
|---|---|
| ✅ Visado | recibida en ADA en 24 hs o menos |
| 🟠 Visado con demora | recibida después de 24 hs |
| ⏳ En viaje | sin recepción, menos de 24 hs |
| ⚠️ Demorado | sin recepción, más de 24 hs |
| ❌ Sin recepción | sin recepción después de 7 días |
| ❔ Falta planilla HR | la carga es anterior a las planillas subidas |
| ➖ No se cruza | destino que no pasa por ADA (ej. Buenos Aires) |

Las demoras se miden hasta la fecha de la última planilla de HR subida (no hasta hoy), para que una
planilla atrasada no marque todo como demorado.

## Puesta en marcha (una sola vez)
1. Firebase → Authentication → Comenzar → habilitar **Correo electrónico/contraseña**.
2. Firebase → Firestore Database → Crear base de datos (modo producción, ubicación `southamerica-east1`).
   En **Reglas** pegar `firestore.rules` y Publicar.
3. Firebase → Configuración del proyecto → Tus apps → **App web** (`</>`) → copiar `apiKey`,
   `messagingSenderId` y `appId` a `js/config.js`.
4. Authentication → Usuarios → Agregar usuario (tu mail y contraseña). Copiar el **UID**.
   Firestore → Iniciar colección `usuarios` → ID del documento = ese UID → campos
   `nombre` (texto) y `rol` = `admin`.
5. Authentication → Configuración → Dominios autorizados → agregar `spuchinni.github.io`.
6. GitHub → Settings → Pages → Deploy from a branch → `main` / raíz.
7. Entrar a la app, ⚙️ Catálogos → crear los usuarios de los dos encargados e importar `CARGAS_DIARIAS.xlsx`.

## Probar sin Firebase
`?demo` en la dirección (o `js/config.js` sin `apiKey`): los datos quedan en el navegador.
`?demo&rol=encargado` muestra lo que ve un encargado.

- `node herramientas/probar-cruce.mjs CARGAS.xlsx HR.xlsx` → cruce en la consola.
- `node herramientas/probar-pantallas.cjs CARGAS.xlsx HR.xlsx carpeta` → prueba en el navegador y capturas.
  (Necesitan `npm install`.)
