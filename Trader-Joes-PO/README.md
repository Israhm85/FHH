# Importador de PO de Trader Joe's

Proyecto de Google Apps Script independiente para la pestaña **Datos** de la hoja de producción. Lee correos de Gmail con la etiqueta `[TRJO]` y escribe una fila por producto, sin borrar datos existentes.

## Instalación

1. Haz una copia de seguridad de la hoja. En **Archivo > Configuración**, establece la zona horaria `America/Los_Angeles`.
2. Desde esa hoja abre **Extensiones > Apps Script** y crea un proyecto independiente. Copia `Code.gs` en el editor. Activa «Mostrar el archivo de manifiesto appsscript.json» en configuración y copia el contenido de `appsscript.json`.
3. Guarda, vuelve a cargar la hoja y selecciona **Trader Joe’s > Activar actualización automática**. Autoriza los permisos solicitados con la cuenta propietaria del buzón y con acceso a la hoja. Solo una cuenta debe activar los disparadores: Apps Script no permite administrar los disparadores instalados por otras cuentas.
4. Para detener los disparadores creados por esa cuenta, usa **Trader Joe’s > Desactivar actualización automática**.

La actualización se ejecuta todos los días durante las horas de las **11 a. m. y 10 p. m. de Los Ángeles**. Apps Script elige el minuto dentro de cada hora; no garantiza la ejecución exactamente a las 11:00 o 22:00. Cada ejecución busca los correos recibidos durante los últimos 10 días calendario, incluido hoy, sin filtrar por ARRIVE. Así recupera correos de días recientes si una ejecución se omite; no recupera automáticamente correos de más de 10 días. Los PO ya importados no se duplican. La activación configura los disparadores pero no ejecuta la primera importación inmediatamente.

Las importaciones manuales y automáticas agregan al final de **Datos** únicamente los PO que aún no existen; no borran, reordenan ni modifican filas existentes. Los correos repetidos del mismo PO tampoco generan filas duplicadas. Para ordenar y resaltar los pedidos, usa explícitamente **Trader Joe’s > Ordenar y resaltar pedidos**. Esa opción ordena por día de agrupación, ubicación y PO, incluyendo los demos. El día de agrupación es el `ARRIVE_DATE`, excepto para Texas y Colorado, que se agrupan dos días calendario antes de su `ARRIVE_DATE`. Por ejemplo, Texas y Colorado con ARRIVE 3 de diciembre aparecen junto a las demás ubicaciones con ARRIVE 1 de diciembre. Las fechas `ARRIVE_DATE` y `PROD_DATE` originales no se cambian. No se crean pestañas ni columnas permanentes.

La opción de ordenamiento explícita reordena también las filas existentes, incluidas las columnas después de I. El ordenamiento usa y elimina una columna auxiliar temporal al final de la hoja; evita editar la hoja durante la ejecución. Los valores, notas de la columna `NOTES`, validaciones y formato de las filas acompañan el ordenamiento. Las referencias o fórmulas que dependan de posiciones específicas de filas pueden verse afectadas: pruébalas primero en una copia. Si ya creaste las pestañas **Concentrado PO** y **Recepciones PO** de la versión anterior, esta versión no las usa ni las elimina; bórralas manualmente solo después de comprobar que no contienen datos que necesites.

Para una importación manual, selecciona **Trader Joe’s > Importar PO de Gmail** e introduce las fechas inicial y final de **ARRIVE** en formato `AAAA-MM-DD`, ambas inclusivas. También examina únicamente los últimos 10 días de correos.

Apps Script requiere acceso completo a Gmail para `GmailApp`, acceso a hojas de cálculo para abrir la hoja desde el disparador y permiso para administrar disparadores. El importador solo lee correos y no los modifica.

La primera fila de `Datos` debe contener, en este orden: `PROD_DATE`, `ARRIVE_DATE`, `LOCATION`, `PO_NUMBER`, `ORDER_TYPE`, `PRODUCT`, `QTY`, `UOM`, `NOTES`. Cada fila con datos debe tener PO, ubicación y fecha ARRIVE válida; una fila incompleta detiene la importación antes de añadir PO.

## Formato de las filas

Las filas nuevas copian el formato y altura de la primera fila `Regular` existente, o de la primera fila si no hay ninguna regular. Después de ordenar, las columnas A:I de los demos se resaltan en amarillo; las demás filas reciben el fondo blanco y gris claro alternado. Esto reemplaza los colores de fondo personalizados de A:I, pero no cambia los formatos numéricos de las filas existentes. Si la hoja está vacía, configura el formato deseado de sus filas antes de importar.

Para ordenar y actualizar los colores sin importar correos, usa **Trader Joe’s > Ordenar y resaltar pedidos**. Esta opción y cada importación corrigen a `East Coast` las filas de esas ubicaciones que la versión anterior marcó como `Demo` o `Regular` y retiran su fondo amarillo, sin cambiar PO, fechas, cantidades ni notas. Agrega `East Coast` a las opciones del desplegable de `ORDER_TYPE` si la hoja tiene validación de datos. Si cambias manualmente el tipo de pedido, vuelve a usar esa opción para actualizar el resaltado.

## Reglas y revisión

- Los PO de MINOOKA, DAYTONA, HARTFORD, CAROLINE, KENTUCKY, NAZARETH y NEW YORK tienen `ORDER_TYPE` = `East Coast`, independientemente de cuántos productos tengan, y no se resaltan en amarillo. Para las demás ubicaciones, un PO con menos de 8 productos es `Demo`; con 8 o más es `Regular`. Se cuenta cada SKU del correo, no las cajas. Un SKU repetido bloquea la importación para evitar una clasificación incorrecta.
- `PROD_DATE` es el día calendario anterior a `ARRIVE`; `Case QTY` se registra en `CASES` y `Each QTY` en `UNITS`. El número de PO se guarda como texto para conservar los ceros iniciales.
- Los nombres conocidos del ejemplo se convierten al formato de la hoja; los demás se conservan tal como vienen en el correo. Agrega equivalencias exactas en `TJ_PRODUCTS` si necesitas agrupar otros nombres. Revisa que coincidan con los nombres usados en los resúmenes de la hoja.
- Si el PO ya existe, no se añaden ni sobrescriben filas, aunque se hayan perdido ceros iniciales en la hoja. Los correos idénticos del mismo PO se procesan una sola vez. El resultado avisa los PO cuyas fechas de llegada, ubicaciones, tipos, productos, cantidades o unidades difieren. `PROD_DATE` y `NOTES` no participan en la comparación, para permitir su edición manual. Corrige cambios o cancelaciones manualmente.
- Si dos correos del mismo PO tienen datos diferentes, o un correo no se puede interpretar sin ambigüedad, se detiene la importación antes de escribir. Revisa el correo y vuelve a intentar. Se reconocen PALMDALE, FONTANA, STOCKTON, SACRAMENTO, LACEY, ARIZONA, TEXAS y COLORADO, además de las ubicaciones East Coast del catálogo de placards: MINOOKA, DAYTONA, HARTFORD, CAROLINE, KENTUCKY, NAZARETH y NEW YORK. Agrega equivalencias verificadas al código si aparece otro nombre.
- Gmail puede incluir varios mensajes en una conversación: solo se procesan mensajes recibidos en los últimos 10 días que contienen `PURCHASE AGREEMENT`; en modo manual también se filtran por ARRIVE. Si no se puede determinar la fecha ARRIVE, la importación se detiene sin escribir. La regla presupone que cada mensaje contiene un PO completo. Revisa manualmente pedidos cancelados, modificaciones y correos reenviados con varios PO.
- En las ejecuciones automáticas, los PO existentes con datos distintos generan un error **después** de importar las filas nuevas; revisa **Ejecuciones** y configura las notificaciones de error de los disparadores en Apps Script. Una ejecución fallida no debe considerarse completa. Corrige el problema y espera la siguiente ejecución o vuelve a importar manualmente.

Prueba primero con una copia de la hoja y un buzón de prueba, verificando el orden, los formatos y los totales antes de usarlo en producción. La cuenta que activa los disparadores debe conservar acceso al buzón y a la hoja.
