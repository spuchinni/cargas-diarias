# Excel diario (CARGAS DIARIAS.xlsx) — macro de Excel

Corre en la PC del trabajo **de lunes a viernes a las 23:00 y los sábados a las 16:15** (después de que el sistema genera la planilla de HR: 22:00 de lunes a viernes y 16:00 los sábados) (Programador de tareas de Windows), sin instalar
nada ni permisos de administrador. Todo lo hace Excel (la conexión a internet también), así que el antivirus no
frena ningún programa nuevo.

1. Entra a Firebase con el usuario **robot** (rol "Robot (Excel diario)").
2. Si en `E:\Usuario\Desktop\DAVID` está la planilla de HR recibidas de las últimas 36 hs, la sube a la app
   (igual que el botón 📥 HR recibidas), así el visado queda al día.
3. Guarda **Todos los viajes** de los últimos 30 días (y los que siguen abiertos) en
   `\\192.168.10.105\ada s.a\CARGAS DIARIAS.xlsx`, igual que "Exportar a Excel" de la app:
   - Hoja **Viajes**: encabezado fijo, autofiltro, bordes y filas alternadas por viaje. Un viaje de un tramo va
     en una fila; uno de varios tramos lleva una fila resumen en negrita (fecha del primer tramo, transporte,
     chofer, "N tramos", estado del último tramo) y sus tramos agrupados debajo, contraídos (botón + a la izquierda).
   - Hoja **HR sin viaje**: tabla de Excel.
   El mail automático lo toma de ahí.

   Pestañas, en orden:
   - **Resumen** (va primera): números del día (viajes y tramos cargados, entregados en ADA, entregas al cliente,
     HR recibidas y su valor, pendientes, en ruta) y alertas: viajes demorados o sin recepción; lo que
     está en Saadis o en HR_manuales y no en la app (columna FUENTE); y al revés, lo entregado en la app que no está
     en Saadis ni en HR_manuales. Una alerta sigue saliendo todos los días hasta que se resuelve.
   - **Viajes**: lo de arriba.
   - **HR recibidas**: la hoja "Planilla" de la planilla del sistema, con 4 columnas más: transporte, fecha de carga,
     tramo y estado del viaje de la app que le corresponde ("Sin viaje registrado" o "Anterior a la app" si no hay),
     y 3 de facturación: factura (o "Pendiente"), neto y diferencia neto − valor de la HR. Si una
     factura cubre varias HR, el neto se reparte según el valor de cada una (las columnas se pueden sumar).
     Los viajes entregados sin HR en la planilla van al final, con el valor "Pendiente".
     El Resumen suma "HR pendientes de facturación" y su valor (igual que la pantalla Facturación de la app).
   - **Detalle costclie**: el detalle de remitos de la planilla, con transporte, tramo y estado del viaje (por N° HM).
     Al final van las HR de `HR_manuales.xlsx` del mes que no están en ese detalle ("HR manual" en la primera columna), con el remito, la localidad, los bultos y los kilos
     del sistema (los busca `HRManuales.bas`: hacen falta los dos módulos).
   - **HR sin viaje**.

4. **Manda el mail del reporte** con Outlook de esa PC (si en `config.ini` están `mailPara` y `mailCC`): el resumen
   del día y las alertas en el cuerpo (lo mismo que la pestaña Resumen) y CARGAS DIARIAS.xlsx adjunto. El asunto dice
   "Cargas diarias dd/mm/aaaa" y cuántas alertas hay. Corriendo la macro a mano, pregunta antes de mandarlo.
   La planilla de HR del sistema se sigue generando igual (la macro la necesita); su mail aparte ya no hace falta.

   Las pestañas de HR salen de la planilla más nueva de la carpeta, aunque tenga más de 36 hs (en ese caso no se
   sube a la app, solo se copia). Las HR (y sus alertas) van **desde el 23/11/2026** (última semana de noviembre,
   cuando se empezó a usar la app): se cambia con `desdeHR` en `config.ini`. En la app es `DESDE_HR` (js/semilla.js).
   Las HR que no hay que avisar más van en `ignorarHR` (números separados por coma); sin esa línea ignora la 824509 y la 6709.

## HR manuales automáticas (HRManuales.bas)
Los embarques que se cargan **directo en el sistema** (comprobantes con tipo de pedido **RSV**: Cepas y Loginter) no salen
en la planilla de HR, porque esa solo trae lo que entra por interface (**INT**). La macro **ActualizarHRManuales** los busca
en la base del sistema (solo lee, con la conexión de `planilla_hr_recibidas.vbs`) y los agrega a `HR_manuales.xlsx`:
- una fila por embarque (el N° de embarque del remito o, si no tiene, el N° de comprobante), con la fecha del comprobante, la
  fecha de recepción, el transporte (o **SIN TRANSPORTE** si en el sistema está vacío), el origen, el destino, el valor
  (el flete del sistema) y la cantidad de remitos;
- del **cliente 0** (los que no son cuenta corriente) trae solo los comprobantes que corresponden a un viaje entregado de la app
  que no tiene HR: tienen que coincidir el N° de embarque (campo Embarque), el transporte (Adicional 1: nombre, alias o chofer),
  y el destinatario o su localidad (contra el origen o el destino del viaje; el remitente siempre dice CONTADO). Lo que no coincide queda avisado en `excel-diario.log`;
- lo que ya está en la planilla no se toca: solo completa celdas vacías (fecha de recepción, transporte, valor);
- corre **lun a vie 21:45 y sáb 15:45** (antes de que se arme la planilla de HR) y deja una línea en `excel-diario.log`.
  A mano: Alt + F8 → **ActualizarHRManuales**.
- En `config.ini` (opcional): `rsvClientes` (códigos de cliente, por defecto `85,66` = Cepas y Fratelli Branca/Loginter)
  y `rsvDias` (días hacia atrás, por defecto 45; nunca antes de `desdeHR`, 23/11/2026).

## Archivos
- `CargasDiarias.bas`: la macro (se importa en un libro de Excel).
- `HRManuales.bas`: completa HR_manuales.xlsx desde el sistema (se importa en el mismo libro).
- `ejecutar.vbs`: abre Excel sin mostrarlo, corre la macro y cierra (lo usa la tarea programada).
- `instalar.bat`: crea `config.ini` y programa la tarea con tu usuario.
- `config.ejemplo.ini`: modelo de `config.ini` (usuario y clave del robot, carpetas, días).

## Instalar (una sola vez, en la PC del trabajo)
1. En GitHub, **Code → Download ZIP**. Antes de descomprimir: clic derecho en el ZIP → Propiedades →
   tildar **Desbloquear** → Aceptar (si no, Windows puede frenar el `.vbs`).
   Copiar la carpeta `herramientas\diario` a tu usuario, por ejemplo `C:\Users\<tu-usuario>\GestionCargas`.
2. Crear el libro con la macro:
   - Abrir Excel → **Libro en blanco** → **Alt + F11** (editor de VBA).
   - **Archivo → Importar archivo…** → elegir `CargasDiarias.bas` → cerrar el editor.
   - **Guardar como** → tipo **Libro de Excel habilitado para macros (*.xlsm)** → nombre **CargasDiarias.xlsm**,
     en esa misma carpeta. Cerrar Excel.
3. Doble clic en `instalar.bat`: abre `config.ini` para poner la clave del robot (guardar y cerrar) y programa la
   tarea "Gestion de Cargas - Excel diario".
4. Probar: doble clic en `ejecutar.vbs` (tarda unos segundos, no muestra nada) y mirar `excel-diario.log` y que
   aparezca el Excel en la carpeta compartida. También se puede correr a mano desde Excel: abrir
   `CargasDiarias.xlsm` → Alt + F8 → **GenerarCargasDiarias** → Ejecutar (muestra un cartel al terminar).

## A tener en cuenta
- La PC tiene que estar **prendida y con la sesión iniciada** a esas horas (la tarea corre con tu usuario de Windows,
  que es el que tiene acceso a `\\192.168.10.105`).
- Si `CARGAS DIARIAS.xlsx` está abierto a esa hora no se puede reemplazar: queda anotado en el log.
- `config.ini` (con la clave del robot) queda solo en esa PC; no se sube a GitHub.
- Cambiar horario o días: Programador de tareas → "Gestion de Cargas - Excel diario".
- El cruce con la planilla de HR es una copia de `js/cruce.js` y `js/reporte.js` de la app: si se cambia la regla
  del visado en la app, hay que cambiarla también en `CargasDiarias.bas` (y volver a importarla).
