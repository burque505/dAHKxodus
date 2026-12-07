# dAHKxodus

**dAHKxodus es un procesador de textos para Windows que abre y guarda documentos de Word (.docx) tal como son, y que los scripts de AutoHotkey pueden manejar mientras usted escribe.**

Tiene lo que necesita la escritura de todos los días: estilos, listas y numeración legal, tablas, imágenes y cuadros de texto, encabezados y pies de página, secciones y columnas, notas al pie, referencias cruzadas y tablas de contenido, comentarios y control de cambios, impresión y PDF. Lo que no entiende de un documento, lo conserva: un .docx vuelve a Microsoft Word con el formato con que llegó.

Y todo lo que hace se puede hacer desde un script de [AutoHotkey](https://www.autohotkey.com/): insertar texto, aplicar estilos, rellenar plantillas, reaccionar cuando se guarda el documento, o grabar sus propios pasos como una macro.

![dAHKxodus con un contrato de arrendamiento (la interfaz en inglés): la pestaña Inicio de la cinta, la página con un título, títulos, una lista numerada, una tabla con la fila de encabezado sombreada, y una tarjeta de comentario junto a la página](assets/showcase.png)

## Por dónde empezar

- **¿Es nuevo en dAHKxodus?** [Primeros pasos](getting-started.md) lo instala y abre su primer documento.
- **Para escribir:** la [Guía del usuario](guide/documents.md) recorre los documentos, el formato, los estilos, las tablas y las páginas.
- **Plantillas y cartas modelo:** [Plantillas, fragmentos y combinación de correspondencia](guide/templates.md).
- **Para programar:** [Automatización](automation/index.md) muestra cómo los scripts controlan dAHKxodus, y la [Referencia de la API](automation/api.md) lista cada llamada.

!!! note "Un trabajo en curso"
    dAHKxodus se construye por hitos, y esta documentación describe el último. La versión 1.0 llegará cuando pueda reemplazar a [AhkWord](https://github.com/burque505/AhkWord), su predecesor, en el trabajo diario; la [hoja de ruta](https://github.com/burque505/dAHKxodus/blob/main/ROADMAP.md) dice qué está hecho y qué viene.

## De qué está hecho

dAHKxodus es el sucesor de AhkWord. Su página es el editor de Word de [Docxodus](https://github.com/JSv4/Docxodus), mostrado en una ventana WebView2, y el motor de edición de Docxodus funciona de forma nativa en .NET, así que un documento largo se abre en pocos segundos. El programa que lo rodea (archivos, impresión, cuadros de diálogo, el puente con AutoHotkey) está escrito en C# y lo inicia AutoHotkey v2; [Csharp-in-AHK](https://github.com/burque505/Csharp-in-AHK) lo compila al iniciarse, o se ejecuta como `dAHKxodus.exe` ya compilado. Es libre y de código abierto, con la licencia MIT, en [github.com/burque505/dAHKxodus](https://github.com/burque505/dAHKxodus).
