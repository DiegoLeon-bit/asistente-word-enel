# Asistente Enel para Word — Versión 0.16

Complemento de prueba (Office Add-in) para Word en la web. Permite completar los tres campos básicos y administrar campos adicionales desde el propio panel.

## Qué incluye esta versión

- Navegación más precisa desde un marcador en Word hasta su input: compara la posición de la selección con los rangos de los marcadores, incluso cuando hay varias etiquetas en el mismo párrafo.
- Atajo `Ctrl + Alt + Shift + P` para pausar o reanudar el desplazamiento automático cuando el foco está dentro del panel; el botón también se conserva.
- Botón de descarga del documento Word resaltado en verde.
- Los campos preestablecidos se enlazan por sus marcadores exactos: `{{NOMBRE_CLIENTE}}` → Nombre del cliente, `{{NUMERO_CASO}}` → Número de caso y `{{SUMINISTRO}}` → Número de suministro. Los nombres visibles de los inputs no tienen que escribirse como etiquetas en el documento.
- Atajo `Ctrl + Alt + Shift + P`: alterna pausa/reanudación del desplazamiento automático cuando el foco está dentro del panel. También se conserva el botón visible.

- Campos básicos: `{{NOMBRE_CLIENTE}}`, `{{NUMERO_CASO}}` y `{{SUMINISTRO}}`.
- Botón **+ Agregar** para crear campos personalizados sin editar JavaScript.
- Cada etiqueta encontrada tiene un botón **Agregar** para crear únicamente ese campo. Si ya está configurada, el botón indica **Agregada**.
- Cada etiqueta encontrada tiene un botón **Bloquear** para excluirla de las revisiones posteriores.
- Configuración de etiquetas personalizadas guardada localmente en el navegador. Los valores que escribas para cada caso no se guardan al cerrar el panel.
- Los campos vacíos se omiten y no borran sus marcadores.
- El botón **Limpiar formulario**, ubicado arriba junto a “Datos del caso”, borra los valores de los campos preestablecidos y personalizados sin modificar el documento ni eliminar las etiquetas configuradas.
- El botón **Reiniciar documento**, ubicado en la parte superior junto a las acciones, restaura el cuerpo del documento al estado anterior a la aplicación de las etiquetas y también borra los valores del formulario. Se ejecuta directamente, sin pedir confirmación.
- Todos los campos del formulario son de una sola línea. Se eliminó el campo **Respuesta de fondo**.
- El panel muestra una advertencia de que al reiniciar el documento se perderán las ediciones manuales hechas en el cuerpo después de aplicar las etiquetas.
- La copia de reinicio se mantiene solo en memoria mientras el panel permanece abierto; al cerrar o recargar el panel se elimina para no almacenar contenido del cliente en el navegador.

## Actualizar la versión que ya está publicada en GitHub Pages

1. Descarga y descomprime este paquete.
2. Abre tu repositorio `asistente-word-enel` en GitHub.
3. Entra en la carpeta raíz del repositorio (donde están `index.html`, `taskpane.js` y `taskpane.css`).
4. Selecciona **Add file → Upload files**.
5. Sube los archivos actualizados, reemplazando los anteriores: `index.html`, `taskpane.js`, `taskpane.css` y `README.md`. Puedes conservar la carpeta `assets` y el `manifest-template.xml` que ya tienes.
6. Pulsa **Commit changes**.
7. Cuando GitHub Pages termine de publicar, cierra el panel Asistente Enel en Word y vuelve a abrirlo. Si ves la versión anterior, actualiza la página de Word o cierra y vuelve a abrir el documento.

No necesitas volver a cargar el manifiesto en Word si conservas la misma dirección de GitHub Pages. La nueva función se publica actualizando los archivos alojados en GitHub Pages.

## Cómo crear campos desde el mismo panel

### Método automático
1. En Word escribe la etiqueta, por ejemplo `{{PERIODO_FACTURADO}}`.
2. En el panel pulsa **Revisar etiquetas**.
3. En la fila de cada etiqueta que quieras usar, pulsa **Agregar**.
4. El complemento creará solamente ese campo y lo mostrará en la parte superior, junto a los campos preestablecidos.
5. Diligencia su contenido y pulsa **Aplicar al documento**. Si una etiqueta no deseas que vuelva a aparecer en las revisiones, pulsa **Bloquear**.

### Método manual
1. Pulsa **+ Agregar**.
2. Escribe el nombre del campo, por ejemplo `Periodo facturado`.
3. Escribe la etiqueta exacta, por ejemplo `{{PERIODO_FACTURADO}}`.
4. En la parte superior, en “Datos del caso”, diligencia el campo identificado con la etiqueta que acabas de configurar. Después pulsa **Aplicar al documento**.

Las etiquetas personalizadas deben usar el formato `{{NOMBRE_CAMPO}}`, con letras mayúsculas, números y guion bajo. El texto de la etiqueta debe coincidir exactamente con el que está en Word.

## Privacidad y limitaciones

- El contenido del documento y los valores escritos en el formulario no se envían a un servidor mediante este código.
- Los nombres y las etiquetas de los campos personalizados se guardan en el almacenamiento local del navegador/WebView de Word. Esa configuración no se sincroniza automáticamente con otros computadores o perfiles.
- Los valores de los casos no se guardan en el almacenamiento local.
- La copia temporal usada por **Reiniciar documento** se conserva únicamente en la memoria del panel abierto. Cerrar o recargar el panel elimina esa copia.
- Al reiniciar, se sustituye todo el cuerpo principal del documento por la copia previa a la primera aplicación. Por eso, las ediciones realizadas después de aplicar los campos en ese cuerpo se perderán. Encabezados y pies de página no son modificados por la operación actual de reemplazo.
- La restauración utiliza `Body.insertOoxml`; Office.js no admite insertar OOXML que incluya contenido vinculado o externo, por lo que ciertos documentos con ese tipo de contenido podrían no permitir el restablecimiento.
- La revisión busca marcadores en el texto principal del documento. Encabezados, pies de página, cuadros de texto y otros elementos no están incluidos en esta versión de prueba.
- No necesita Node.js, npm ni un servidor backend.
- Usa Office.js desde el CDN oficial de Microsoft y requiere conexión a Internet para cargar el complemento.

## Publicación inicial y manifiesto

Para la primera publicación, sigue las instrucciones de la versión anterior del proyecto para configurar GitHub Pages y adaptar `manifest-template.xml` a tu usuario de GitHub. Esta versión no cambia la dirección del complemento.


## Cambios de la versión 0.6

- Los campos de contenido de etiquetas personalizadas están en la parte superior, junto a los datos preestablecidos, y cada entrada muestra el nombre de su etiqueta.
- La sección “Etiquetas personalizadas” queda para crear, editar y eliminar el nombre y el marcador de cada campo.
- Se agregó arriba el botón **Limpiar formulario**, que borra solamente los valores diligenciados.
- Se conserva **Reiniciar documento** en la parte superior, junto a las acciones del documento. Restaura la copia temporal y también limpia los valores del formulario.


### Reordenar y recorrer etiquetas (versión 0.6)

- En “Etiquetas personalizadas”, cada campo tiene un control de arrastre (⠿) para cambiar su posición. También se puede mover con las flechas arriba y abajo. El orden se conserva en la configuración local y se refleja en los campos de entrada de la parte superior.
- Los valores personalizados de la parte superior muestran el marcador exacto (por ejemplo, `{{PERIODO_FACTURADO}}`) como identificación, sin repetir el subtítulo “Contenido para insertar”.
- Los botones **Revisar etiquetas** y **Aplicar al documento** están ubicados en la parte superior del panel.
- La revisión ordena los marcadores de mayor a menor número de coincidencias; en caso de empate, los ordena alfabéticamente.
- Cada resultado ofrece **Ir a coincidencia 1 de N**. Al pulsarlo, Word selecciona y desplaza la vista hasta esa aparición. Cada nuevo clic avanza a la siguiente aparición de la misma etiqueta y vuelve a empezar al llegar a la última.
- El desplazamiento es por el texto principal del documento; los encabezados, pies de página y cuadros de texto permanecen fuera de la revisión de esta versión.


## Cambios de la Versión 0.9

- Se eliminó el aviso verde que informaba cuántos marcadores fueron reemplazados. Los errores y advertencias siguen apareciendo.
- Cada etiqueta encontrada tiene su propio botón **Agregar**, que crea solo ese campo personalizado en el formulario. Si ya está configurada, el botón indica **Agregada** y queda deshabilitado.
- Cada etiqueta encontrada tiene un botón **Bloquear**. Las etiquetas bloqueadas se excluyen de las revisiones siguientes y se guardan en el almacenamiento local del navegador.
- La sección **Etiquetas bloqueadas** permite **Desbloquear** una etiqueta para volver a incluirla en futuras revisiones.
- La revisión continúa ordenando las etiquetas activas por cantidad de coincidencias, de mayor a menor, y conserva la navegación por cada aparición.
- El botón general para crear todas las etiquetas nuevas se eliminó; ahora cada etiqueta se agrega individualmente.


## Navegación desde el documento al formulario (v0.9)

El complemento escucha los cambios de selección en Word. Si el usuario selecciona el texto de un marcador, enfoca su campo del formulario. Si hace clic y deja el cursor dentro de un párrafo que contiene un único marcador configurado, también identifica el campo y desplaza el panel hasta él.

Si un párrafo contiene varios marcadores, seleccionar el texto del marcador permite distinguir cuál debe enfocarse. Si el marcador aún no se ha agregado al formulario, el panel dirige al botón **Agregar** de ese resultado.


## Novedad de la versión 0.9

Se agregó un botón para pausar y reanudar el desplazamiento automático del panel. Mientras esté pausado, el complemento sigue detectando la etiqueta seleccionada en Word, pero no desplaza ni cambia el foco del panel hasta el campo asociado. La pausa aplica mientras el panel permanezca abierto; al volver a abrirlo, el desplazamiento automático inicia activado.


## Novedad de la versión 0.10: aplicar con Enter

- Al presionar **Enter** desde cualquiera de los campos de datos preestablecidos o personalizados, el complemento ejecuta la misma acción de **Aplicar al documento**.
- Se aplican únicamente los campos que tengan contenido; los campos vacíos se omiten y sus marcadores permanecen en la carta.
- La tecla Enter no recarga el panel ni envía el formulario del navegador.
- El atajo aplica solo a los campos de contenido del caso. Los campos para editar el nombre y la etiqueta de los campos personalizados no disparan la aplicación.
- El botón **Aplicar al documento** continúa disponible y conserva el mismo funcionamiento.


## Novedad de la versión 0.11: formato del texto seleccionado

- Se agregó la sección **Formato de la carta** al panel, con selector de tipo de fuente y tamaño en puntos.
- El usuario selecciona en Word el texto que desea modificar (puede seleccionar toda la carta) y pulsa **Aplicar fuente y tamaño**.
- El formato se aplica solamente al rango seleccionado mediante `Word.run` y las propiedades `Range.font.name` y `Range.font.size`.
- El tamaño permitido es de 6 a 72 puntos. La configuración inicial del panel es Arial de 11 puntos; estos valores son los valores de partida de los controles y no modifican el documento hasta pulsar el botón.
- Si no hay texto seleccionado, el complemento informa que primero debe seleccionarse el texto en Word.
- El formato se aplica al texto principal seleccionado en Word; no modifica automáticamente encabezados, pies de página ni texto fuera de la selección.

### Actualización a la versión 0.11

Reemplaza en la raíz del repositorio los archivos `index.html`, `taskpane.js`, `taskpane.css` y `README.md`. Conserva `assets` y el manifiesto existente. No es necesario volver a cargar el manifiesto. Después del `Commit changes`, cierra y vuelve a abrir el complemento en Word o presiona `Ctrl + F5` para recargarlo.


## Novedad de la versión 0.12: formato de fuente, tamaño y cursiva

- La sección **Formato de la carta** aparece inmediatamente debajo del aviso de conexión, antes de las acciones y de los datos del caso, con un borde resaltado para identificarla fácilmente.
- Se conservan los selectores de tipo de fuente y tamaño en puntos, junto con el botón **Aplicar fuente y tamaño**.
- Se agrega el botón **Aplicar / quitar cursiva**. Si toda la selección está en cursiva, la desactiva; si está en formato normal o mixto, activa la cursiva en toda la selección.
- Ambos controles actúan únicamente sobre el texto seleccionado en Word. Se debe seleccionar el texto antes de pulsar el botón.

### Actualización a la versión 0.12

Reemplaza en la raíz del repositorio `index.html`, `taskpane.js`, `taskpane.css` y `README.md`; conserva la carpeta `assets`. No es necesario volver a cargar el manifiesto. Comprueba que el pie del panel muestre **Versión 0.12** y que la sección **Formato de la carta** aparezca debajo del aviso de conexión. Si Word muestra archivos anteriores, cierra y vuelve a abrir el panel o presiona `Ctrl + F5`.


## Novedades de la versión 0.13: cursiva y descarga del documento

- Se corrigió el control de cursiva: aplicar fuente y tamaño ya no deshabilita el botón de cursiva. El botón **Aplicar / quitar cursiva** queda habilitado al terminar la operación de formato y utiliza `Word.Font.set({ italic: ... })` sobre la selección actual de Word.
- Se agregó la sección **Descargar documento**, con un campo para el nombre del archivo, selector de formato y botón de descarga.
- La opción **Word (.docx)** obtiene el documento actual mediante `Office.context.document.getFileAsync(Office.FileType.Compressed)` y descarga sus segmentos como un archivo DOCX, conservando el formato y el contenido del documento abierto.
- La opción **PDF (.pdf)** descarga el PDF desde el complemento cuando se ejecuta en Word para escritorio, donde la API lo admite.
- Limitación de Word para la web: Microsoft documenta que `getFileAsync` en Word para la web solo admite `Compressed`, no `Pdf`. Por eso, en Word Online la opción PDF muestra la ruta nativa para descargarlo: **Archivo > Exportar > Descargar como PDF**. El botón DOCX sí permite descargar directamente desde el panel.
- Los archivos se generan a partir de una copia del documento abierto; no se envía el documento a un servidor externo.

### Actualización a la versión 0.13

Reemplaza en la raíz del repositorio `index.html`, `taskpane.js`, `taskpane.css` y `README.md`; conserva la carpeta `assets` y el manifiesto que ya instalaste. No es necesario volver a cargar el manifiesto. Comprueba que las referencias CSS y JavaScript de `index.html` indiquen `v=0.13` y que el pie del panel muestre **Versión 0.13**. Después del `Commit changes`, cierra y vuelve a abrir el panel de Word o presiona `Ctrl + F5`.


## Novedades de la versión 0.14: justificación, resaltado y descarga DOCX

- Se agregó **Justificar texto**. El botón aplica alineación justificada a todos los párrafos que contienen el texto seleccionado en Word.
- Se agregó **Resaltar / quitar resaltado**. Aplica resaltado amarillo a la selección; si toda la selección ya tiene un resaltado uniforme, lo elimina. Si la selección tiene formatos de resaltado mixtos, aplica amarillo a toda la selección.
- Se mantiene **Aplicar / quitar cursiva** y se asigna la propiedad `italic` directamente a la fuente de la selección.
- Se eliminó el selector de formato PDF y el campo manual para nombrar la descarga. Ahora hay un solo botón **Descargar documento Word (.docx)**.
- El archivo descargado se nombra automáticamente `Propuesta de respuesta [Número de caso].docx`, tomando el número del campo **Número de caso**. Si está vacío, el archivo se descarga como `Propuesta de respuesta.docx`.
- La descarga obtiene una copia comprimida del documento abierto mediante `Office.context.document.getFileAsync(Office.FileType.Compressed)`. No genera una plantilla vacía ni envía el contenido a un servidor externo.

### Actualización a la versión 0.14

Reemplaza en la raíz del repositorio `index.html`, `taskpane.js`, `taskpane.css` y `README.md`; conserva la carpeta `assets` y el manifiesto ya instalado. No es necesario volver a cargar el manifiesto. Comprueba que los archivos CSS y JavaScript referencien `v=0.14` y que el pie del panel muestre **Versión 0.14**. Después del `Commit changes`, cierra y vuelve a abrir el panel de Word o presiona `Ctrl + F5`.


## Novedades de la versión 0.15: interlineado 1,0 y resaltado independiente

- Se agregó el botón **Interlineado 1,0**. Actúa sobre los párrafos que contienen el texto seleccionado en Word. La API de `Word.Paragraph.lineSpacing` expresa el interlineado en puntos; el valor de 12 puntos corresponde a 1,0 en la interfaz de Word.
- El antiguo botón combinado de resaltado se separó en dos acciones independientes: **Resaltar en amarillo** y **Quitar resaltado**.
- **Quitar resaltado** establece `Word.Font.highlightColor` en `null`, por lo que elimina el color de resaltado de toda la selección, incluso cuando la selección contiene tramos con resaltado mixto. No cambia el sombreado de párrafo ni el color de fuente.

### Actualización a la versión 0.15

Reemplaza en la raíz de `asistente-word-enel` los archivos `index.html`, `taskpane.js`, `taskpane.css` y `README.md`. Conserva la carpeta `assets` y el manifiesto que ya tienes instalado. No necesitas cargar otro manifiesto. Comprueba que las referencias CSS y JavaScript de `index.html` indiquen `v=0.15` y que el pie del panel muestre **Versión 0.15**. Después de `Commit changes`, actualiza Word con `Ctrl + F5` o cierra y vuelve a abrir el panel.
