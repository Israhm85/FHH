# Importador de PO de Trader Joe's

Proyecto de Google Apps Script independiente para la pestaña **Datos** de la hoja de producción. Lee correos de Gmail con la etiqueta `[TRJO]` y escribe una fila por producto, sin borrar datos existentes.

## Instalación

1. Haz una copia de seguridad de la hoja. En **Archivo > Configuración**, establece la zona horaria `America/Los_Angeles`.
2. Desde esa hoja abre **Extensiones > Apps Script** y crea un proyecto independiente. Copia `Code.gs` en el editor. Activa «Mostrar el archivo de manifiesto appsscript.json» en configuración y copia el contenido de `appsscript.json`.
3. Guarda, vuelve a cargar la hoja y selecciona **Trader Joe’s > Activar actualización automática**. Autoriza los permisos solicitados con la cuenta propietaria del buzón y con acceso a la hoja. Solo una cuenta debe activar los disparadores: Apps Script no permite administrar los disparadores instalados por otras cuentas.
4. Verifica las nuevas pestañas **Concentrado PO** y **Recepciones PO**. La primera es una vista ordenada; la segunda guarda las fechas de recepción. No edites sus encabezados, la fórmula de `Concentrado PO!A2` ni las claves y fechas de `Recepciones PO`. Para detener los disparadores creados por esa cuenta, usa **Trader Joe’s > Desactivar actualización automática**.

La actualización se ejecuta todos los días durante las horas de las **11 a. m. y 10 p. m. de Los Ángeles**. Apps Script elige el minuto dentro de cada hora; no garantiza la ejecución exactamente a las 11:00 o 22:00. Cada ejecución busca los correos recibidos durante los últimos 10 días calendario, incluido hoy, sin filtrar por ARRIVE. Así recupera correos de días recientes si una ejecución se omite; no recupera automáticamente correos de más de 10 días. Los PO ya importados no se duplican. La activación configura los disparadores pero no ejecuta la primera importación inmediatamente.

El concentrado agrupa por fecha de recepción y después por ubicación y PO, tanto regulares como demos. Conserva el ARRIVE del correo: por ejemplo, los PO de Texas y Colorado recibidos hoy con ARRIVE de dos días después aparecen en el grupo de hoy con su ARRIVE original. Los demos se resaltan en amarillo. Un PO repetido usa la fecha de recepción más antigua que se haya encontrado; si un PO existente no coincide con el correo, no se le asigna esa fecha automáticamente.

Los PO existentes sin fecha de recepción conocida aparecen al principio del concentrado con esa fecha vacía. Las ejecuciones pueden recuperar la fecha si encuentran un correo coincidente dentro de los últimos 10 días; las órdenes más antiguas requieren revisión manual. El concentrado muestra las columnas A:I de `Datos` y no reordena ni modifica sus filas existentes. Si existen pestañas con los nombres del concentrado que no pertenecen a este proyecto, la activación se detiene en vez de sobrescribirlas.

Para una importación manual, selecciona **Trader Joe’s > Importar PO de Gmail** e introduce las fechas inicial y final de **ARRIVE** en formato `AAAA-MM-DD`, ambas inclusivas. También examina únicamente los últimos 10 días de correos. Si el concentrado está activado, registra las fechas de recepción de los PO encontrados.

Apps Script requiere acceso completo a Gmail para `GmailApp`, acceso a hojas de cálculo para abrir la hoja desde el disparador y permiso para administrar disparadores. El importador solo lee correos y no los modifica.

La primera fila de `Datos` debe contener, en este orden: `PROD_DATE`, `ARRIVE_DATE`, `LOCATION`, `PO_NUMBER`, `ORDER_TYPE`, `PRODUCT`, `QTY`, `UOM`, `NOTES`. Se agregan filas al final; no se modifican los formatos de las filas existentes.

## Formato de las filas

Las nuevas filas copian la tipografía y altura de las filas 2 y 3 de `Datos`. Además, se aplican los colores alternos blanco y gris claro, bordes y alineaciones de la plantilla; las filas `Demo` se resaltan en amarillo y negrita. Las filas 2 y 3 deben ser pedidos `Regular` con la tipografía y altura deseadas; si no lo son, la importación avisa que no pudo aplicar el formato.

Para dar formato a filas ya importadas, actualiza `Code.gs` en Apps Script, guarda y recarga la hoja. En **Trader Joe’s > Dar formato a filas existentes**, indica la primera fila que quieres modificar (por ejemplo, `17`). Se aplica hasta la última fila con datos, sin cambiar valores, fórmulas, validaciones ni formatos numéricos. Se reemplaza el formato visual de esas filas en las columnas A:I y su altura; haz una copia de seguridad si tienen formato personalizado. Si cambias manualmente el tipo de pedido, vuelve a aplicar el formato para actualizar el resaltado.

## Reglas y revisión

- Un PO con menos de 8 productos es `Demo`; con 8 o más es `Regular`. Se cuenta cada SKU del correo, no las cajas. Un SKU repetido bloquea la importación para evitar una clasificación incorrecta.
- `PROD_DATE` es el día calendario anterior a `ARRIVE`; `Case QTY` se registra en `CASES` y `Each QTY` en `UNITS`. El número de PO se guarda como texto para conservar los ceros iniciales.
- Los nombres conocidos del ejemplo se convierten al formato de la hoja; los demás se conservan tal como vienen en el correo. Agrega equivalencias exactas en `TJ_PRODUCTS` si necesitas agrupar otros nombres. Revisa que coincidan con los nombres usados en los resúmenes de la hoja.
- Si el PO ya existe, no se añaden ni sobrescriben filas, aunque se hayan perdido ceros iniciales en la hoja. Los correos idénticos del mismo PO se procesan una sola vez. El resultado avisa los PO cuyas fechas de llegada, ubicaciones, tipos, productos, cantidades o unidades difieren. `PROD_DATE` y `NOTES` no participan en la comparación, para permitir su edición manual. Corrige cambios o cancelaciones manualmente.
- Si dos correos del mismo PO tienen datos diferentes, o un correo no se puede interpretar sin ambigüedad, se detiene la importación antes de escribir. Revisa el correo y vuelve a intentar. Solo se reconocen ubicaciones PALMDALE, FONTANA, STOCKTON, SACRAMENTO, LACEY, ARIZONA, TEXAS y COLORADO; agrega equivalencias verificadas al código si aparece otra.
- Gmail puede incluir varios mensajes en una conversación: solo se procesan mensajes recibidos en los últimos 10 días que contienen `PURCHASE AGREEMENT`; en modo manual también se filtran por ARRIVE. Si no se puede determinar la fecha ARRIVE, la importación se detiene sin escribir. La regla presupone que cada mensaje contiene un PO completo. Revisa manualmente pedidos cancelados, modificaciones y correos reenviados con varios PO.
- En las ejecuciones automáticas, los PO existentes con datos distintos y la falta de plantillas de formato generan un error **después** de importar las filas nuevas; revisa **Ejecuciones** y configura las notificaciones de error de los disparadores en Apps Script. Una ejecución fallida no debe considerarse completa. Corrige el problema y espera la siguiente ejecución o vuelve a importar manualmente.

Prueba primero con una copia de la hoja y un buzón de prueba, verificando el concentrado y los totales antes de usarlo en producción. La cuenta que activa los disparadores debe conservar acceso al buzón y a la hoja.
