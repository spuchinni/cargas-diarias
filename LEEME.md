# Gestión de Cargas

App web (celular y PC) para que los encargados de depósito registren los viajes y el visado
automático contra la planilla de HR recibidas en ADA que sale del sistema.

Publicada en https://spuchinni.github.io/cargas-diarias/ (GitHub Pages) con Firebase
(proyecto `cargas-diarias-f8a9a`: Authentication + Firestore).

## Cómo funciona
- **Entrada**: usuario y contraseña (los encargados tienen un usuario corto, ej. `juan`; en Firebase
  queda como `juan@gestion-cargas.ada`). La sesión se cierra al cerrar la ventana.
- **Inicio**: contadores (Pendientes = último tramo va a ADA CTES · En ruta = todavía no vuelve a base · Ayer · Cerrados en 7 días) que funcionan como
  pestañas, y tarjetas de viaje que se abren al pasar el puntero (en el celular, tocándolas).
  Botón **➕ Nuevo viaje**; menú ☰ con el resto.
- **Viaje** = tipo (ADA reparto / Tercero) + fletero + chofer + uno o más **tramos**
  (fecha, orígenes, destinos, N° de embarque/HM, aclaración). **➕ Sigue viaje** agrega el
  tramo siguiente (ej. REPARTO ADA → LAS MARÍAS → BUENOS AIRES → CEPAS + POMPEYA → ADA CTES).
  Un viaje se cierra solo cuando la planilla de HR lo visa, o a mano con **✅ Cerrar viaje** (= recepción en ADA: se pone la fecha y, si se tiene, el N° de HR; queda visado o visado con demora).
- **Recursos**: transportes, lugares y choferes arrancan vacíos. Se agregan desde el viaje con ＋
  (aviso de "recurso nuevo" y de nombres parecidos) o desde ⚙️ Catálogos. Fijos: REPARTO ADA
  y ADA CTES (destino que se visa); el origen de cada tramo (dónde carga) se elige siempre. Los choferes van por transporte.
- **Administrador**: 📥 HR recibidas (subir el Excel, ver HR sin viaje), 📊 Resumen,
  ⚙️ Catálogos (transportes con sus otros nombres de la planilla de HR, lugares con zona y si se
  visan, choferes, usuarios).

## Visado (js/cruce.js)
Solo los tramos cuyo destino tiene "Se visa con HR" (ADA CTES y clientes directos).
1. Por **N° de embarque/HM** (exacto; los pedidos de CEPAS 6100005530 = HR 5530).
2. Si no hay número: por **transporte + fecha** (la HR más cercana hasta 10 días después; se marca ≈).

| Estado | Cuándo |
|---|---|
| ✅ Entregado en ADA | recibido en ADA en 24 hs o menos |
| 🟠 Entregado en ADA con demora | recibido después de 24 hs |
| 📦 Entregado al cliente | entrega directa marcada con el botón Entregado |
| ⏳ En viaje | sin recepción, menos de 24 hs |
| ⚠️ Demorado | sin recepción, más de 24 hs |
| ❌ Sin recepción | sin recepción después de 7 días |
| ❔ Falta planilla HR | el tramo es anterior a las planillas subidas |
| ➖ No va a ADA | tramo intermedio (reparto, a Buenos Aires, etc.) |

Las demoras se miden hasta la fecha de la última planilla de HR subida (no hasta hoy).

## Firebase (una sola vez)
1. Authentication: habilitar Correo electrónico/contraseña; dominio autorizado `spuchinni.github.io`.
2. Firestore: publicar `firestore.rules` (Reglas → pegar → Publicar). **Volver a publicarlas si cambian.**
3. Administrador: usuario en Authentication + documento `usuarios/<UID>` con `nombre` y `rol: admin`.
4. Desde la app, ⚙️ Catálogos → crear los usuarios de los encargados.

## Probar sin Firebase
`?demo` en la dirección: los datos quedan en el navegador. `?demo&rol=encargado` = vista de encargado.
`node herramientas/probar-pantallas.cjs Planilla_HR.xlsx carpeta` hace el recorrido completo y saca
capturas (necesita `npm install`).
