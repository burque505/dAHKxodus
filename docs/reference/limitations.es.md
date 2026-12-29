# Limitaciones conocidas

dAHKxodus es una vista previa: tiene casi todo lo que necesita un procesador de textos, y algo está por llegar. La [hoja de ruta](https://github.com/burque505/dAHKxodus/blob/main/ROADMAP.md) tiene el plan.

## Archivos

- Nada se guarda en .doc, RTF ni OpenDocument (.odt): se abren, y se guardan como .docx.
- Guardar una copia como: Markdown aún no lleva imágenes; en una copia como página web, Markdown o texto sin formato se aceptan los cambios controlados y se omiten los comentarios. Una copia RTF los conserva, pero un cambio de formato controlado sale como el formato nuevo, sin marcar.
- Los fragmentos, como al pegar, traen texto, párrafos, listas, tablas, vínculos e imágenes, no campos, notas al pie, comentarios ni cambios controlados.

## Documentos largos

- Un documento largo muestra pronto sus primeras páginas; hasta que se compone el resto, esas páginas son de solo lectura.
- En la vista de página, una edición que desborda una página vuelve a componer las páginas desde ahí en cuanto usted hace una pausa o, cuando eso no es posible, todo el documento: en un documento largo, eso es una pausa.
- En la vista de página, un párrafo con una imagen, un cuadro de texto o bordes, uno junto a una imagen flotante, o uno en una tabla o en columnas no se divide entre dos páginas: pasa entero a la página siguiente, y uno más largo que una página queda cortado ahí. Imprimir y PDF dividen los párrafos como Word.

## Edición

- Mientras un encabezado o pie de página está abierto para editarlo, una tabla que contenga se muestra como sus párrafos, uno debajo de otro, que pueden tapar texto de la página; la tabla en sí se conserva.
- En la vista de página, tras una pausa al escribir en un encabezado o pie de página, las demás páginas pueden seguir mostrando el texto anterior una vez cerrado. La página donde escribió y el documento guardado están bien.
- Al pegar una palabra en una línea de un encabezado o pie de página, queda en un párrafo propio, lo que divide la línea; Ctrl+Z lo deshace.
- Con el Control de cambios activado, no se puede eliminar una selección cuyo primer párrafo es el último antes de un salto de sección.

## Interfaz

- La Referencia de la API de esta documentación está en inglés, como los nombres de las macros que trae dAHKxodus.
- Los cuadros de mensaje propios de Windows y los cuadros Abrir y Guardar siguen a Windows, no al tema de dAHKxodus. En un tema oscuro, las barras de desplazamiento y casillas de los cuadros se vuelven oscuras desde el siguiente inicio.
- La lista Recientes junto a Abrir en la cinta no empieza a leer un documento por adelantado, como lo hace la lista Recientes del menú Archivo cuando el puntero se detiene en una entrada.

## Instaladores

- Los instaladores aún no están firmados, así que Windows avisa (vea [Solución de problemas](troubleshooting.md)).
