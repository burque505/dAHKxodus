# Impresión, PDF y otros formatos

## Imprimir y Exportar a PDF

**Archivo > Imprimir** (Ctrl+P) muestra el cuadro de impresión, con su vista previa y la impresora. **Archivo > Exportar a PDF** guarda las páginas del documento como PDF.

Los dos imprimen la vista de página tal como se ve (dAHKxodus cambia a ella al 100% para hacerlo, y vuelve después), en papel del tamaño de la primera página del documento, sin la cinta ni las tarjetas de comentarios. Antes se actualizan los campos.

## PDF con comentarios y cambios { #pdfs-showing-comments-and-changes }

Cuando el documento tiene comentarios o cambios controlados, Exportar a PDF pregunta qué debe mostrar el PDF, como Guardar como PDF > Opciones de Word:

- **Documento:** las páginas de la vista de página, como arriba.
- **Documento con marcas:** los cambios controlados marcados como los imprime Word, y los comentarios
    - **en globos junto a cada página** (la impresión Todas las marcas de Word: la página reducida junto a un área de marcas; un comentario demasiado largo para su globo se imprime completo en páginas después de la última), o
    - **en una lista después del texto**.

El PDF con marcas se compone de nuevo a partir del documento tal como lo escribiría Guardar, en una vista de navegador propia, así que la vista de la ventana no cambia. En español, sale redactado como lo imprime Word en español. dAHKxodus recuerda la elección (`[General] PdfMarkup` en settings.ini).

Scripts: `Doc.ExportPdf(ruta)` para las páginas; `Doc.ExportPdf(ruta, "balloons")` o `Doc.ExportPdf(ruta, "endnotes")` para el documento con marcas.

## Un PDF en cada guardado

La macro **PDF on save** (pestaña Macros) hace un PDF junto al documento cada vez que se guarda. Ejecútela una vez para activarla: se pone a sí misma como [macro del evento](../automation/index.md#event-hooks) Saved. Ejecútela otra vez para desactivarla.

## Guardar una copia como

**Archivo > Guardar una copia como** escribe una copia como:

- una **página web** (.html, con las imágenes);
- **Markdown** (.md);
- **texto sin formato** (.txt, UTF-8);
- **formato de texto enriquecido** (.rtf), para programas que abren RTF pero no .docx: estilos, listas con su numeración, tablas, imágenes, encabezados y pies de página, notas al pie, campos, comentarios y cambios controlados;
- **texto de OpenDocument** (.odt), para LibreOffice y otros programas que usan OpenDocument, hecho de la misma lectura del documento que la copia RTF.

La ventana sigue con el .docx, que queda como estaba: una copia nunca ocupa su lugar. En una copia como página web, Markdown o texto sin formato se aceptan los cambios controlados y se omiten los comentarios; Markdown aún no lleva imágenes. Una copia RTF u OpenDocument conserva los comentarios y los cambios controlados, como Guardar como RTF de Word.

Scripts: `Doc.SaveCopy(ruta)`, el formato según la extensión.
