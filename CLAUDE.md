# Pharmapp – guía para Claude

App web instalable (PWA) para el celular de un técnico de service de MG Pharmacorp (sucursal Bahía Blanca). Sin build: HTML + JS plano, publicada con GitHub Pages desde `main` (raíz) en https://nacho-rochon.github.io/pharmapp/.

## Cómo hablar con la usuaria
- Español rioplatense, simple, sin jerga técnica.
- Antes de crear cuentas, publicar fuera del repo o tocar su Google/Drive, preguntar.

## Archivos
- `index.html`, `styles.css`: pantalla y estilos (6 pestañas: Día, Viajes, Services, Problemas, Mes, Más).
- `app.js`: toda la lógica de pantallas y acciones (`actions` = botones con `data-act`).
- `util.js`: fechas, períodos (del 26 al 25), tipos de día, cálculo de horas extra.
- `excel.js`: planilla de horas (diseño propio con ExcelJS), rendición de gastos (sobre `templates/rendicion.xlsx`, planilla oficial de la empresa) y resumen de services.
- `drive.js`: respaldo de fotos en Google Drive vía un Apps Script que la usuaria pegó en su cuenta (el código del script se genera en la app, Más → Configurar Drive). Script versión 9: acciones `upload`, `mail`, `indice` (lee INDICE DE EQUIPOS), `registro` (guarda el service o problema en BASE COMUN), `historial` (lee HISTORIAL DE SERVICES para la pestaña Problemas), `ocr` (convierte una foto a texto con el OCR de Drive vía UrlFetchApp: por `fileId` si ya se subió o por `data`; crea un doc temporal y lo manda a la papelera) `viajes` (lee `BASE COMUN/RESUMENES/Viajes de service 2025-2026 (para Pharmapp).json`) `anular` (v8, marca la fila del HISTORIAL como Estado "Anulada" y anota en Actualizado; nunca borra) y `equipos` (v7, lee `BASE COMUN/RESUMENES/Equipos en clientes (para Pharmapp).json`, exportado de la app "Equipos en clientes"; se cachea en settings `equipos` y se refresca con el INDICE). Permisos: funciones `probarMail`, `probarBase` y `probarOcr`. Desde v5 la nota en NOTAS no frena el registro: si falla, la fila del HISTORIAL igual se guarda y vuelve `notaError` (así la app no reintenta creando documentos repetidos); si quedó un "Notas - X" suelto en la raíz se reusa. Proveedor/modelo se mandan con el nombre oficial del INDICE y la comparación ignora mayúsculas y espacios ("Cm260" = "CM 260").
- `db.js`: IndexedDB versión 2 (days, clients, trips, expenses, services, problemas, photos, settings). Todo funciona sin internet.
- `sw.js`: service worker. Con internet trae siempre lo último (network-first, 4 s de espera) y sin internet usa la copia guardada; al instalarse una versión nueva la app se recarga sola. **En cada cambio subir `VERSION`** (y el texto "Pharmapp vN" en app.js).
- `vendor/`: ExcelJS 4.4.0 y JSZip 3.10.1 (locales para modo offline).

## Reglas de negocio
- Jornada normal 8 a 16. Horas extra = lo que pasa de 8 hs en día hábil + todo lo trabajado en fin de semana, feriado o día libre.
- Tipos de día: normal, viaje (ida), idavuelta (ida y vuelta en el día: km = km de la localidad × 2, guarda `kmBase`), otra (jornada en otra localidad), regreso, extra, vacaciones, feriado, franco, licencia, estudio (con foto del comprobante).
- En `viaje`, `idavuelta` y `regreso` la jornada es salida → llegada (no se piden inicio/fin aparte). Solo esos llevan "VIAJE: SI" y km en la planilla.
- Colores en la app: lila = viaje / otra localidad / regreso (aunque haya extra); naranja = día con horas extra.
- Rendición: un Excel por viaje y medio de pago (VISA empresa o gasto personal). Saldo VISA al ir (E31) y al volver.
- Km del mes = suma de los km de cada día con VIAJE SI (ida y vuelta ya trae el doble).
- Planilla de horas: lila = viaje/otra localidad, naranja fuerte = horas extra, rosado = fin de semana/feriado/licencia. Sin firmas.
- Lista del período (pestaña Día): columnas Services y Comprobantes (fotos de las órdenes); en rojo si hay menos fotos que services.
- Envío por mail: botón en "Archivo listo" que manda el archivo a `cfg.mailTo` (por defecto servicebb@pharmacorp.com.ar, editable en Ajustes) vía el Apps Script (acción `mail`, MailApp). Scripts viejos responden error `accion` → la app pide actualizar el script.
- Planilla de horas: totales, resumen de arriba, hs trabajadas y hs extra de cada fila y la hoja HORAS EXTRA son fórmulas (con el resultado guardado). Columna "Traslado" en días de viaje/otra localidad (del día o del viaje vinculado).
- Licencia por estudio sin foto del comprobante: en rojo (clase `rf`) en listas y tarjeta del día.
- Medio de traslado: service (Auto personal / Auto de la empresa / Asistencia virtual → oculta y vacía tiempo de viaje), viaje (Auto de la empresa / personal / alquilado / Otro transporte; sale en B5:C5 de la rendición) y día.
- Registro técnico del service (error → solución): código de error, síntoma (`problema`), causa, solución (`tareas`), repuestos (`piezas`), estado (Resuelto/Provisorio/Pendiente; `solucion` SI/NO se deriva), etiquetas. Si tiene síntoma y solución se manda a BASE COMUN (Drive, ver "00 - GUIA DE LA BASE COMUN"): fila en la planilla HISTORIAL DE SERVICES (una por service, se actualiza por ID) y entrada nueva arriba en NOTAS/<Proveedor>/Notas - <Modelo> (nunca se pisa: los cambios van como "actualización"). Si el modelo no está en el INDICE se agrega. Marca/modelo se corrigen al nombre oficial del INDICE (cacheado en settings `indice`). Cola offline: `basePend`/`baseSig`.
- Pestaña Problemas (v12): junta los problemas de las órdenes de service, los cargados a mano (store `problemas`, ID `P-…`, tipo "Problema reportado") y las filas de HISTORIAL DE SERVICES (cacheadas en settings `historial`, se refrescan cada 10 min con la pestaña abierta). Verde = Resuelto, amarillo = Pendiente/Provisorio. Un problema pendiente se manda a BASE COMUN aunque no tenga solución; al resolverlo se actualiza la fila por ID y en NOTAS queda una entrada "(actualización)". Editar una fila que vino del HISTORIAL crea el registro local con el mismo ID.
- Feriados: una vez por semana consulta api.argentinadatos.com (respaldo date.nager.at) y pide confirmación antes de marcar.

- Remitos (v14): en la orden de service, fotos de remito aparte (`photos` con kind `remito`, refId `rem:<idService>`; no cuentan como comprobante/hoja firmada; en Drive van a `<período>/Remitos`). En la pestaña Mes: "Leer remitos" (OCR) → `U.parseRemito` (util.js) saca N° (4+8 dígitos), fecha, cliente (código-nombre), N.P., O/C y renglones (código de 5 dígitos, cant., catálogo, descripción; ignora el pie de imprenta, CUIT, CAI, VTO) y lo guarda en `photo.remito`. "Revisar remitos": se destildan renglones tachados y se corrige. Al armar la carpeta del mes o guardar el cierre en Drive se leen los que falten y sale la hoja "Remitos" en el resumen de services.
- Importar viajes (v14, Más → BASE COMUN): trae los viajes del JSON de RESUMENES solo a la pestaña Viajes (`importado`, `importId`, `historial`, `fechaAprox`, estado cerrado). No crea días ni toca horas, km o rendiciones. No repite: mismo `importId` o misma localidad con fechas que se superponen.

- v15 (3/12/2026):
  - Viaje en la orden: la lista muestra solo los viajes que incluyen la fecha y los abiertos (sin importados ni cerrados viejos), elige solo el de la fecha y tiene "➕ Crear viaje para esta fecha" (`quickTrip`). Desde la pestaña Día la orden toma el viaje del día; al guardar un día con viaje, las órdenes de ese día sin viaje quedan en él. En el día también hay "Crear viaje con estos datos".
  - Recordatorios en la orden nueva ("Antes de ir": repuestos, planilla; cubetas y limpieza si es preventivo; planillas Wiener MP y RDS-OC si la marca es Wiener; avisar a Yazmin) guardados en `check`. Al guardar un mantenimiento resuelto ofrece avisar a Yazmin por WhatsApp (`cfg.yazTel` en Ajustes, opcional; queda `avisoYaz`).
  - Cartel de la cabecera: cuenta fotos + registros en cola de BASE COMUN. En Problemas, "Failed to fetch" se muestra como mensaje claro.
  - "Equipo del cliente" en la orden y en Problemas: elegís el cliente y aparece la lista de sus equipos (app Equipos en clientes + services, problemas e HISTORIAL); al elegir completa marca, modelo, N° de serie y localidad. Empareja nombres por palabras (ignora HOSP, MUNICIPALIDAD, etc.) y si no encuentra muestra los de la localidad. "Otro equipo" = a mano.
  - Gastos sin viaje (`expenses` con `tripId` null): botón en Viajes y en Día; "Guardar y rendir este gasto ahora" o "Rendir gastos sin viaje" (tildando) arma la rendición oficial con localidad = sucursal; pregunta si marcarlos `rendido`. Los no rendidos del período salen en la carpeta de cierre (`Gastos sin viaje`) y avisa en Mes. Tickets en Drive a `<período>/Gastos sin viaje`.
- v16 (3/12/2026): saldo corrido de la VISA. `visaEstado()` toma el último saldo conocido (saldo al salir `saldoIda`/`saldoIdaTs`, saldo al volver `saldoVuelta`/`saldoVueltaTs` de viajes no importados, o corrección a mano en settings `visaAjustes` [{fecha, ts, saldo, nota}]) y resta los gastos VISA posteriores, con o sin viaje. Tarjeta "Saldo VISA actual" en Viajes con "Corregir saldo"; el viaje nuevo trae el saldo calculado; la rendición VISA de gastos sin viaje lleva saldo antes (E31) y después (E33); el "saldo esperado" de un viaje descuenta los gastos VISA de afuera hechos mientras estaba en curso (`visaAjenos`).
- v17 (3/12/2026): "Rendir gastos sin viaje" con Desde/Hasta y atajos (última semana, 15 días, todos) que tildan los no rendidos de esas fechas. La rendición de un viaje se puede marcar como rendida (`trip.rendido = {visa, personal}` y `expense.rendido`); si se vuelve a sacar avisa; "desmarcar" en el viaje. Toda rendición VISA (viaje, sin viaje, carpeta del mes) lleva una hoja aparte "Detalle saldo VISA" (`hojaDetalle` en excel.js, `visaDetalle` en app.js): saldo de partida, cada compra en orden con saldo antes / gasto / saldo después (fórmulas), estado (en esta rendición / ya rendido / sin rendir) y saldo final. La planilla oficial no cambia.

- v18 (7/12/2026):
  - Cliente con buscador (`clientPicker` + `clientesTodos` en app.js) en la orden, Problemas, el día y el viaje: al tocar muestra los clientes de la localidad elegida; al tipear busca entre todos (Pharmapp, Equipos en clientes, services, problemas, HISTORIAL), sin repetidos (`mismoCliente`; manda el nombre de Pharmapp y si no el que no tiene paréntesis). En el día y el viaje es múltiple (tocar suma o saca: "HOSP CURA, LIABI S.A.").
  - Equipos sin repetir (`equiposLista`): mismo N° de serie = uno; sin N° de serie se junta con el del mismo modelo y mismo cliente; gana el que tiene N° de serie.
  - El día se completa con las órdenes de esa fecha (localidad, km, clientes, viaje, traslado; tipo de viaje sugerido con `tipoViajeDe`) y muestra "Services de este día". "Crear viaje con estos datos" usa como motivo los clientes y equipos (`svcMotivo`) y mete las órdenes del día en el viaje.
  - Orden: "🗓️ Guardar y cargar el día como viaje" (`svcDay` → `saveService(id, {thenDay})`): guarda, crea el viaje si no hay y abre el día ya completo; solo falta la hora de llegada. Se oculta si el día ya es de viaje.
- v19 (9/12/2026):
  - Borrar una orden o un problema que ya estaba en BASE COMUN lo pone en la cola settings `anular` [{id, motivo, ts}]; `syncBase` llama a `Drive.anular` y la fila queda "Anulada" (cuenta en el cartel de la cabecera). Las filas anuladas no se muestran en Problemas, ni en clientes/equipos (`anulada`).
  - Orden nueva: `ordenParecida` busca otra del mismo cliente (`mismoCliente`) y equipo (serie o modelo) en la misma fecha o en los 7 días anteriores sin terminar; muestra aviso amarillo con "Abrir esa" (`#sDupBox`) y pide confirmación al guardar.
  - Pestaña Services: arriba "🟡 Sin terminar" (estado distinto de Resuelto y con síntoma).
- v20 (9/12/2026), script v9: al corregir un service ya anotado, la app manda `cambios` [{campo, antes, ahora}] (`cambiosBase`, comparando con `baseSig`) y el script (`modificar`) busca su entrada en NOTAS por "ID <id>)" en la línea Fuente y agrega al final "Modificación N (fecha, técnico): campo: antes → ahora". No pisa nada. Si no la encuentra, crea una entrada "(actualización)" como antes. Guía de BASE COMUN v8 con esta regla. En Problemas, las filas que vienen solo del HISTORIAL tienen "Anular (repetido o cargado por error)" (`anularHist` → cola `anular`).

## Repo público
Nunca subir datos personales (nombres, saldos, clientes reales con datos, fotos). El nombre del empleado se carga en Ajustes de la app.

## Probar
Servir la carpeta (`python3 -m http.server`) y probar con Playwright en un perfil de celular (Pixel 7). Revisar los Excel convirtiéndolos a PDF con LibreOffice.
