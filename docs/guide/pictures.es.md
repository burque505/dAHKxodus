# Imágenes y cuadros de texto

## Imágenes

**Insertar > Imagen** pone una imagen de un archivo en el cursor, en línea con el texto: PNG, JPEG, GIF, BMP, TIFF o WebP. Las imágenes se guardan en el documento donde las guarda Word.

Haga clic en una imagen para seleccionarla; aparece la pestaña **Formato de imagen**:

- **Ajustar texto:** en línea con el texto, cuadrado, estrecho, transparente, arriba y abajo, detrás del texto o delante del texto;
- **Tamaño:** alto y ancho, con la relación de aspecto bloqueada o no; **Restablecer tamaño** le devuelve su propio tamaño;
- **Posición…** y **Tamaño y posición…:** el cuadro Diseño de Word, con la posición relativa a la columna, el margen, la página, el carácter o la línea, y la distancia del texto;
- **Texto alternativo…:** una descripción para lectores de pantalla;
- **Cambiar imagen…** y **Eliminar imagen.**

En la vista de página, una imagen flotante se puede arrastrar a otro lugar, y sus controladores la redimensionan.

## Cuadros de texto

**Insertar > Cuadro de texto** pone un cuadro de texto en el cursor; flota, con ajuste cuadrado, y el cursor entra en él. Escriba en él como en cualquier otra parte: Entrar y Retroceso funcionan dentro.

- **Esc** en un cuadro de texto selecciona el cuadro mismo; **Suprimir** lo quita entonces.
- En la vista de página, su borde lo arrastra y sus controladores lo redimensionan.

La pestaña **Formato de forma**, con un cuadro seleccionado o el cursor dentro: relleno, color y grosor del contorno, ajuste, márgenes interiores, alineación del texto, tamaño, y ajustar el cuadro a su texto.

Los scripts insertan cuadros de texto y les dan formato con `Doc.TextBox` y `Doc.TextBoxFormat` (vea la [Referencia de la API](../automation/api.md#text-boxes)).
