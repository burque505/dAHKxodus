# Revisión y comparación

## Comentarios

**Revisar > Nuevo comentario** (Ctrl+Alt+M) comenta la selección. Los comentarios se muestran como tarjetas junto a la página, con su nombre, sus iniciales y la fecha; resuelva o reabra un hilo, o elimínelo. **Comentario anterior** y **Comentario siguiente** los recorren; **Mostrar comentarios** los oculta o los muestra.

## Control de cambios

**Control de cambios** registra sus ediciones como cambios controlados, con su nombre, como hace Word.

- **Todas las marcas** muestra los cambios marcados; **Sin marcas** muestra el documento como si estuvieran aceptados (las ediciones se siguen controlando).
- El texto que agregue en un mismo lugar es un solo cambio, por mucho que tarde en escribirlo, como en Word; también lo es una fila nueva de una tabla con su texto. El número de cambios está en la pestaña Revisar, junto a **Rechazar todo**, y en la barra de estado.
- Cada documento guarda su propio ajuste, como en Word. Uno guardado con el **Control de cambios** activado se abre con él activado, aquí y en Word; uno guardado con él desactivado se abre desactivado, aunque todavía contenga cambios.
- **Aceptar** y **Rechazar** el cambio del cursor, **Cambio anterior** y **Cambio siguiente**, **Aceptar todo** y **Rechazar todo**.

Un documento con cambios controlados se abre en Todas las marcas.

![La pestaña Revisar: Comentarios, Seguimiento (Control de cambios, Todas las marcas, su nombre), Cambios y Comparar; en la página una inserción subrayada en verde, una eliminación tachada en rojo, un cambio de formato, y tarjetas de comentarios junto a la página](../assets/review.png)

## Comparar

**Revisar > Comparar** compara dos versiones de un documento, como Comparar de Word: las diferencias se convierten en cambios controlados de un documento nuevo, **Resultado de la comparación 1**, en una ventana nueva.

En el cuadro Comparar, el documento original y el revisado pueden ser cada uno **este documento** tal como está ahora (con sus ediciones sin guardar), un archivo reciente, o cualquier archivo (**Examinar…**). Un archivo abierto en otra ventana se compara tal como lo tiene esa ventana. Los ajustes son los de Word: si se comparan el formato, los cambios de mayúsculas, las tablas, los encabezados y pies, y los movimientos, y el nombre que llevan los cambios.

El resultado se abre en Todas las marcas, con sus cuentas (inserciones, eliminaciones, movimientos, formato) en la barra de estado. Cuando los dos no tienen diferencias, no se abre ninguna ventana.

Los scripts comparan con `Doc.Compare(original, revisado, autor)`.

## PDF con marcas

**Archivo > Exportar a PDF** puede mostrar los comentarios y los cambios controlados como los imprime Word: vea [Impresión, PDF y otros formatos](printing.md#pdfs-showing-comments-and-changes).
