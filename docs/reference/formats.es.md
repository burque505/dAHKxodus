# Formatos de archivo

| Formato | Abrir | Guardar |
|---|---|---|
| Documento de Word (.docx) | sí | sí |
| Plantilla de Word (.dotx, .dotm) | sí: un documento nuevo a partir de ella, o la plantilla misma (Archivo > Abrir) | .dotx (Guardar como) |
| Documento de Word 97-2003 (.doc) | sí, convertido a .docx | como .docx |
| Formato de texto enriquecido (.rtf) | sí, convertido a .docx | como .docx; una copia (Guardar una copia como) |
| Texto de OpenDocument (.odt) | sí, convertido a .docx | como .docx; una copia (Guardar una copia como) |
| Página web (.html) | | una copia (Guardar una copia como) |
| Markdown (.md) | | una copia |
| Texto sin formato (.txt) | | una copia |
| PDF | | Exportar a PDF |

## .docx: se conserva tal como es

dAHKxodus edita el propio .docx, con el motor de Docxodus: lo que usted cambia se cambia en el documento, y lo que no cambia, incluido lo que dAHKxodus no muestra o no entiende, vuelve al archivo tal como llegó. Un documento puede ir y volver de Microsoft Word sin perder su formato.

## .doc, RTF y OpenDocument

Los documentos de Word 97-2003, los archivos RTF y el texto de OpenDocument (.odt, como lo guardan LibreOffice y Word) se convierten a .docx dentro de dAHKxodus, sin necesidad de Word ni de LibreOffice: los .doc con [DocSharp](https://github.com/manfromarce/DocSharp), los RTF con el conversor propio de AhkWord (pasan los estilos, comentarios, notas al pie, cambios controlados, formas y cuadros de texto), los .odt con [Reglet](https://github.com/m-rehder/Reglet) (estilos, listas con su numeración, tablas, imágenes, notas al pie, encabezados y pies de página). Un .doc o RTF que el primer conversor no puede leer se intenta otra vez con Reglet, que conserva su texto y la mayor parte de su formato. El archivo queda como estaba, y **Guardar** escribe un .docx a su lado.

Guardar en .doc espera un conversor lo bastante bueno; ninguno ha pasado las pruebas hasta ahora. RTF y .odt se pueden escribir como copia (abajo).

## Copias en otros formatos

**Archivo > Guardar una copia como** escribe una página web (con las imágenes), Markdown o texto sin formato, hechos por los conversores propios de Docxodus, o RTF u OpenDocument (.odt), hechos por los escritores de Reglet. En una copia como página web, Markdown o texto sin formato se aceptan los cambios controlados y se omiten los comentarios; Markdown aún no lleva imágenes. Una copia RTF u OpenDocument conserva los comentarios y los cambios controlados (un cambio de formato controlado sale como el formato nuevo, sin marcar). La ventana sigue con el .docx. Vea [Impresión, PDF y otros formatos](../guide/printing.md).
