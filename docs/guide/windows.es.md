# Ventanas y temas

## Varias ventanas

Cada documento tiene su propia ventana, como en Word.

- **Nuevo** (Ctrl+N) y **Abrir** (Ctrl+O, Recientes, un archivo soltado en la ventana) abren una ventana nueva, salvo que la ventana tenga solo un documento nuevo en el que nadie ha escrito aún: entonces toma el documento.
- Un documento que ya está abierto pasa al frente en lugar de abrirse dos veces.
- Un .docx con doble clic mientras dAHKxodus está en marcha se abre en una ventana nueva del mismo dAHKxodus.

Todas las ventanas comparten un solo programa: cerrar una cierra solo esa, y dAHKxodus termina con la última. **Archivo > Cerrar documento** (Ctrl+W) cierra el documento y conserva la ventana, con uno nuevo en blanco.

La macro **Arrange windows** (pestaña Macros) pone las ventanas abiertas lado a lado en la pantalla de la activa (hasta tres en columnas, más en cuadrícula), cada una en vista de página con la página ajustada al ancho. Dele una tecla de acceso o un botón de la cinta para tenerla a mano.

dAHKxodus recuerda el lugar y el tamaño de la ventana, y se inicia allí la próxima vez.

## Temas

**Vista > Tema** colorea la ventana: **Claro** (el predeterminado), **Oscuro**, **Verde azulado**, **Azul marino**, **Bosque**, **Ciruela**, **Burdeos** o **Bronce**.

![dAHKxodus con el tema Azul marino: la cinta, la barra de título y el escritorio en azul marino, la página blanca con texto negro (la interfaz en inglés)](../assets/theme-navy.png)

- La cinta, los paneles, los menús, las tarjetas de comentarios, la barra de título y el escritorio alrededor de la página cambian al momento, en todas las ventanas abiertas.
- Los cuadros de diálogo propios de dAHKxodus (Configuración, Comparar, Combinar correspondencia, los de la pestaña Macros, plantillas, fragmentos) toman el tema al abrirse cada uno. Sus barras de desplazamiento y casillas se vuelven oscuras desde el siguiente inicio en un tema oscuro, y siguen oscuras hasta reiniciar después de volver a Claro.
- **La página sigue blanca con texto negro en todos los temas**, como se imprime. Igual la franja de la regla, las áreas de encabezado y pie, las vistas previas de los cuadros, y los globos de cambios de la vista de página. Los cuadros de mensaje propios de Windows y los cuadros Abrir y Guardar siguen a Windows, no al tema.

El tema se guarda en settings.ini (`[View] Theme`). La paleta de comandos (Alt+Q) lista los temas como "Tema: …". Scripts: `Doc.Theme` es el nombre del tema, `Doc.SetTheme("Navy")` lo cambia (con el nombre en inglés: Light, Dark, Teal, Navy, Forest, Plum, Burgundy, Bronze).

## Idioma

**Archivo > Configuración > Idioma**: español o inglés, o **Automático** (el idioma de presentación de Windows), para la cinta y los cuadros y mensajes propios de dAHKxodus. Vea [Configuración y carpetas](../reference/settings.md).
