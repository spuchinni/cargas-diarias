# Excel diario (CARGAS DIARIAS.xlsx)

Programa chico que corre en la PC del trabajo **de lunes a viernes a las 22:00** (Programador de tareas de Windows):

1. Si en `E:\Usuario\Desktop\DAVID` está la planilla de HR recibidas de las últimas 36 hs, la sube a la app
   (igual que el botón 📥 HR recibidas), así el visado queda al día.
2. Guarda **Todos los viajes** de los últimos 30 días (y los que siguen abiertos) en
   `\\192.168.10.105\ada s.a\CARGAS DIARIAS.xlsx`, con las mismas columnas que "Exportar a Excel"
   y la hoja "HR sin viaje". El mail automático lo toma de ahí.

## Instalar (una sola vez, en la PC del trabajo) — sin permisos de administrador
1. Publicar las reglas: Firebase → Firestore Database → Reglas → pegar `firestore.rules` del repo → Publicar
   (es en el navegador, no se instala nada).
2. En la app, ⚙️ Catálogos → Usuarios: crear el usuario **robot** con rol **Robot (Excel diario)**.
3. En GitHub, **Code → Download ZIP** del repo. Del ZIP solo hace falta esta carpeta (`herramientas\diario`):
   copiarla a tu usuario, por ejemplo `C:\Users\<tu-usuario>\GestionCargas`.
4. **Node portable** (no se instala): en https://nodejs.org/en/download elegir **Windows · x64 · ZIP** (versión LTS),
   descomprimirlo dentro de esa carpeta y renombrar la carpeta a `node` (tiene que quedar `node\node.exe`).
5. Doble clic en `instalar.bat`: abre `config.json` para poner la contraseña del robot y programa la tarea
   "Gestion de Cargas - Excel diario" con tu usuario (no pide administrador).
6. Probar: doble clic en `ejecutar.bat` y mirar `excel-diario.log` (y que aparezca el Excel en la carpeta compartida).

El programa es un solo archivo, `excel-diario.cjs` (no hace falta `npm install`). Se rearma desde
`excel-diario.mjs` con `npm install` + `npm run armar` dentro de esta carpeta, cuando cambia la app.

## A tener en cuenta
- La PC tiene que estar **prendida y con la sesión iniciada** a las 22 hs (la tarea corre con el usuario de Windows,
  que es el que tiene acceso a `\\192.168.10.105`).
- Si `CARGAS DIARIAS.xlsx` está abierto en Excel a esa hora no se puede reemplazar: queda anotado en el log.
- `config.json` (con la contraseña del robot) queda solo en esa PC; no se sube a GitHub.
- Cambiar horario o días: Programador de tareas → "Gestion de Cargas - Excel diario". Cambiar carpeta, días hacia atrás
  o dónde busca la planilla de HR: `config.json` (`salida`, `dias`, `carpetaHR`).
