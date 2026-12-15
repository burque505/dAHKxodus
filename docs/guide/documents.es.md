# Documentos y archivos

## El menú Archivo

El menú **Archivo** (la pestaña Archivo, o Alt+F) tiene Nuevo, Abrir, Guardar, Guardar como, los documentos recientes, Configuración, **Cerrar documento** y Cerrar. Nuevo, Abrir y Guardar están también en la barra de título.

| | |
|---|---|
| **Nuevo** | Ctrl+N: un documento nuevo en blanco, o uno de la plantilla elegida en Configuración (vea [Plantillas](templates.md)) |
| **Nuevo a partir de plantilla…** | un documento nuevo a partir de una de sus plantillas |
| **Abrir…** | Ctrl+O: un documento de Word (.docx), una plantilla (.dotx, .dotm), un documento de Word 97-2003 (.doc), un archivo RTF o un texto de OpenDocument (.odt) |
| **Guardar** | Ctrl+S; un documento que aún no tiene archivo pregunta dónde |
| **Guardar como…** | F12 o Ctrl+Mayús+S: un .docx, o una plantilla de Word (.dotx) |
| **Guardar una copia como…** | una página web, Markdown, texto sin formato, RTF u OpenDocument (.odt) (vea [Impresión, PDF y otros formatos](printing.md)) |
| **Imprimir…**, **Exportar a PDF…** | vea [Impresión, PDF y otros formatos](printing.md) |
| **Configuración** | Ctrl+, (también un botón junto a Guardar); vea [Configuración y carpetas](../reference/settings.md) |
| **Cerrar documento** | Ctrl+W: el documento se cierra, la ventana queda con uno nuevo en blanco |
| **Cerrar** | cierra la ventana |

El título muestra `*` mientras el documento tiene cambios sin guardar, y dAHKxodus pregunta antes de cerrarlo o reemplazarlo.

**Al guardar se escribe un archivo nuevo junto al antiguo, que después ocupa su lugar**, así que si algo falla al guardar, el archivo antiguo queda como estaba.

## Documentos recientes

La lista **Recientes** junto a Abrir, y los documentos recientes del menú Archivo, tienen los documentos abiertos o guardados últimamente. **Configuración > Documentos recientes en la lista** dice cuántos (0: sin lista). Si deja el puntero sobre una entrada de Recientes del menú Archivo, dAHKxodus empieza a leer ese documento, y se abre antes cuando hace clic.

**Configuración > Abrir el último documento cuando dAHKxodus se inicia sin ninguno** hace lo que dice.

## Abrir

Un documento de Word que se suelta en la ventana se abre en ella. Un documento que ya está abierto pasa al frente en lugar de abrirse dos veces, y cada documento tiene [su propia ventana](windows.md).

- **Plantillas:** Archivo > Abrir sobre un `.dotx` o `.dotm` abre la plantilla misma, para editarla. Una plantilla con doble clic en el Explorador, soltada en la ventana o elegida en **Nuevo a partir de plantilla** inicia en cambio un documento nuevo a partir de ella, como en Word.
- **Word 97-2003 (.doc) y RTF:** se convierten a .docx dentro de dAHKxodus, sin necesidad de Word ni de LibreOffice. El archivo queda como estaba; **Guardar** escribe un .docx a su lado. Vea [Formatos de archivo](../reference/formats.md).

Los documentos largos muestran pronto sus primeras páginas, y componen el resto mientras usted lee. Hasta que todo el documento está compuesto, las primeras páginas son de solo lectura.

## Autoguardado y recuperación { #autosave-and-recovery }

Mientras el documento tiene cambios sin guardar, dAHKxodus guarda una copia de recuperación: cada 10 minutos (**Configuración > Guardar una copia de recuperación cada … minutos**; 0 la desactiva) y siempre que usted cambia a otra ventana. La copia se borra cuando usted guarda el documento, abre o inicia otro, o lo cierra (guardado, o con No guardar). El autoguardado nunca escribe el archivo del documento.

Si dAHKxodus termina sin cerrarse (un fallo, un corte de luz, Windows que se reinicia), el siguiente inicio sin documento ofrece la copia:

- **Sí** la recupera como cambios sin guardar del documento que era (Guardar reemplaza ese archivo; Guardar como conserva los dos);
- **No** la descarta;
- **Cancelar** lo decide la próxima vez.

Si se inicia con un documento, dAHKxodus avisa en la barra de estado de que hay una copia esperando. Cada ventana de dAHKxodus guarda sus propias copias, así que dos ventanas nunca toman las de la otra por abandonadas. Las copias están en `%LOCALAPPDATA%\dAHKxodus\Recovery` (modo portable: `data\Recovery`).

## Su nombre en lo que añade

Los comentarios y los cambios controlados llevan su nombre e iniciales, y los comentarios su fecha. Vea [Su nombre en comentarios y cambios](../reference/settings.md#your-name-on-comments-and-changes).
