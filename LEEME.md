# Olaia eta Alejandro / Olaia y Alejandro — formulario de asistencia
Boda: viernes, 23 de abril de 2027, 13:00, Andra Mari (Getxo). Comida en Olagorta.

## Contenido
- index.html: página independiente, adaptable a la web de Olaia y Alejandro. Euskera batua por defecto; castellano alternativo.
- Code.gs: proyecto de Apps Script (Google Sheets), independiente del de Nora y Jon.
- correos.html: vista previa autónoma de los recordatorios ES/EU y de un ejemplo de aviso a los novios. No envía nada.
- recordatorio-es.html / recordatorio-eu.html: ejemplos del HTML generado por el mismo Code.gs; necesitan los PNG en el mismo directorio. Los TXT son la versión de texto.
- iglesia.png / olagorta.png: bocetos seleccionados.
- alianzas.png / alianzas.svg: elemento decorativo.

## 1. Probar el formulario
Abre index.html en un navegador; prueba los idiomas, los distintos tipos de asistencia, los acompañantes, menú, autobús, canciones, mensajes y recordatorio. Pulsa la bola para animarla. El botón de envío muestra la confirmación y confeti cuando se indica que sí se asiste. ATENCIÓN: el enlace de Apps Script ya está configurado. Una respuesta enviada puede guardarse y generar un aviso real. Para probar sin enviar nada, deja temporalmente ENDPOINT vacío en una copia local del HTML.

## 2. Google Sheets
1. Crea una hoja de cálculo NUEVA, por ejemplo «Boda Olaia y Alejandro». No uses ni copies los datos de la hoja de Nora y Jon.
2. En Extensiones → Apps Script, sustituye el contenido de Code.gs por el archivo del paquete y guarda. Si la aplicación web ya está publicada, actualiza su implementación con una nueva versión de ese mismo proyecto (manteniendo la URL /exec).
3. En los ajustes del proyecto, establece la zona horaria Europe/Madrid.
4. Si quieren recibir avisos en sus cuentas, introduce sus direcciones (separadas por comas) en AVISAR_A. Sin direcciones, el aviso irá a la cuenta ejecutora.
5. Ejecuta configurarHoja y concede los permisos necesarios. Se crean Respuestas, Resumen, Invitados, Canciones y Canciones · resumen.
6. Vuelve a abrir la hoja para que aparezca el menú Boda.

Cada confirmación queda en Respuestas; los resúmenes y canciones usan la última respuesta con el mismo nombre y dos apellidos normalizados. Las coincidencias de personas entre grupos se señalan para revisión. No existe identificación autenticada por invitado: compartir el formulario solo con invitados y revisar cambios anómalos. La hoja debe permanecer privada; los datos de alergias y correos no deben publicarse. El GET público solo devuelve el estado de un recibo aleatorio. Se permite una pareja por confirmación, únicamente menús normal y vegetariano, y un máximo de 3 canciones. Se conservan las columnas antiguas y los datos históricos de otros menús y canciones. Los orígenes provisionales Bermeo y Bilbao (Bilbo en euskera) se eligen con botones y se contabilizan por separado.

## 3. Conectar el formulario
1. En Apps Script, selecciona Implementar → Nueva implementación → Aplicación web. Ejecutar como la cuenta propietaria y permitir acceso a invitados sin autorización individual (opción de acceso público si la cuenta lo permite).
2. Ya hemos puesto la URL /exec facilitada para Olaia y Alejandro en ENDPOINT. Solo cámbiala si se genera una nueva URL en Apps Script. NO reutilices el enlace de Nora y Jon.
3. Sube el archivo a su alojamiento web HTTPS. Pueden enlazar al formulario o integrarlo adaptando el contenedor y estilos. El HTML no incluye portada, historia, álbum ni información general de la invitación.
4. Prueba con un invitado ficticio y borra la respuesta de prueba antes de abrirlo a la familia. Comprueba que se guarda, se actualizan las cinco pestañas y llega el aviso.

## 4. Tipografías
Marcellus se carga de Google Fonts; si no está disponible, utiliza Georgia. Pide a Alejandro el archivo web Brittany.woff2 y la licencia de uso web. Guárdalo junto a index.html con ese nombre exacto. Sin él se intenta una tipografía manuscrita del dispositivo y después Georgia. No se incluye una fuente Brittany no facilitada.

## 5. Recordatorio
El correo se genera en Code.gs; es HTML con alternativa de texto plano, en el idioma seleccionado y con el nombre de pila. Se enviará exclusivamente a los asistentes que lo hayan solicitado y hayan dado un correo válido. Incluye la ceremonia de las 13:00 y la comida en Olagorta.

Para incluir los bocetos sin depender del alojamiento de la web:
1. Sube iglesia.png y olagorta.png a Drive con la cuenta propietaria del proyecto o compártelos con esa cuenta. No es necesario hacerlos públicos.
2. Copia el ID de cada archivo de su enlace (la parte entre /d/ y /view) y colócalos en IMAGENES_DRIVE. Las alianzas ya están incorporadas en el código; se puede reemplazar su imagen mediante el ID opcional.
3. Para conservar Brittany en el email, pide una cabecera PNG transparente de «Olaia eta Alejandro / Olaia y Alejandro» en ese tipo de letra y marrón #4a2e1e. Súbela a Drive y rellena IMAGENES_DRIVE.cabecera. Mientras no esté, los nombres se muestran en Georgia cursiva.
4. Confirma los enlaces de Maps. Actualmente son búsquedas por nombre, no coordenadas verificadas.
5. Rellena WEB_BODA y actualiza TRANSPORTE.es/eu cuando se confirmen las paradas y horarios reales. Figuran provisionalmente salidas de Bermeo y Bilbao, con horarios de ida por confirmar, y vueltas a las 23:00 y 01:00 h. Actualiza también los textos de transporte y BUS_ORIGINS de index.html, así como ORIGENES del servidor si cambian las localidades.
6. En el menú Boda, usa «Vista previa del correo» y «Enviar prueba a mi correo» para verificar el resultado real y las imágenes.
7. Activa «Activar recordatorio del 22 de abril». Se programa un disparador para el 22/04/2027 aproximadamente a las 10:00 (hora peninsular). Verifica antes el cupo de correo disponible; los límites de la cuenta y los posibles fallos de entrega pueden impedir que llegue a todos. El código marca cada correo enviado y solo permite reintentos el mismo día.

## 6. Pendientes
- Plazo de confirmación: 31 de enero de 2027; se muestra como información en el formulario (no bloquea el envío posterior, para permitir rectificaciones).
- Confirmar las salidas de Bermeo y Bilbao, las paradas y horas de ida y los horarios provisionales de vuelta (23:00 y 01:00).
- Direcciones de email de Olaia y Alejandro, enlace final de su página, cabecera PNG en Brittany y fuente web.
- Confirmar ubicación exacta de Olagorta e iglesia antes de publicar.
- Revisar textos de euskera con los novios, especialmente dialecto y tratamiento.

## Comprobaciones
Sintaxis JavaScript validada. Pruebas simuladas de frontend (DOM), backend (Sheets/MailApp simulados), registro, recuento, actualización de canciones, aviso y generación de los dos correos correctas. No se ha desplegado ni probado contra una cuenta real de Google; no se ha podido validar el renderizado en un navegador real de este entorno. Hay que realizar las pruebas de publicación y de recepción reales antes de enviar el enlace.
