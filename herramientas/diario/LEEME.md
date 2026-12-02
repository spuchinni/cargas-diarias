# Excel diario (CARGAS DIARIAS.xlsx)

Programa chico que corre en la PC del trabajo **de lunes a viernes a las 22:00** (Programador de tareas de Windows):

1. Si en `E:\Usuario\Desktop\DAVID` está la planilla de HR recibidas de las últimas 36 hs, la sube a la app
   (igual que el botón 📥 HR recibidas), así el visado queda al día.
2. Guarda **Todos los viajes** de los últimos 30 días (y los que siguen abiertos) en
   `\\192.168.10.105\ada s.a\CARGAS DIARIAS.xlsx`, con las mismas columnas que "Exportar a Excel"
   y la hoja "HR sin viaje". El mail automático lo toma de ahí.

## Instalar (una sola vez, en la PC del trabajo)
1. Instalar **Node.js LTS** desde https://nodejs.org.
2. En GitHub, botón **Code → Download ZIP** del repo y descomprimirlo, por ejemplo en `C:\GestionCargas`
   (tiene que quedar toda la carpeta: el programa usa los archivos de `js\`).
3. En la app, ⚙️ Catálogos → Usuarios: crear el usuario **robot** con rol **Robot (Excel diario)**.
4. Doble clic en `herramientas\diario\instalar.bat`: instala, abre `config.json` para poner la contraseña del robot
   y programa la tarea "Gestion de Cargas - Excel diario".
5. Probar: doble clic en `ejecutar.bat` y mirar `excel-diario.log` (y que aparezca el Excel en la carpeta compartida).

## A tener en cuenta
- La PC tiene que estar **prendida y con la sesión iniciada** a las 22 hs (la tarea corre con el usuario de Windows,
  que es el que tiene acceso a `\\192.168.10.105`).
- Si `CARGAS DIARIAS.xlsx` está abierto en Excel a esa hora no se puede reemplazar: queda anotado en el log.
- `config.json` (con la contraseña del robot) queda solo en esa PC; no se sube a GitHub.
- Cambiar horario o días: Programador de tareas → "Gestion de Cargas - Excel diario". Cambiar carpeta, días hacia atrás
  o dónde busca la planilla de HR: `config.json` (`salida`, `dias`, `carpetaHR`).
