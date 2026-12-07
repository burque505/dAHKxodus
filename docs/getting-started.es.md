# Primeros pasos

## 1. Obtener dAHKxodus

=== "El instalador"

    En la [página de versiones](https://github.com/burque505/dAHKxodus/releases), la vista previa más reciente del instalador trae:

    - **Light** (`dAHKxodus-…-light-setup.exe`, unos 26 MB): usa el AutoHotkey v2 y el .NET 10 Desktop Runtime que ya haya en su equipo. Si no los encuentra, el programa de instalación ofrece descargarlos.
    - **Full** (`dAHKxodus-…-setup.exe`, unos 59 MB): todo incluido, nada más que instalar.
    - **Portable** (`…-portable.zip`, en cualquiera de las dos ediciones): descomprímalo donde pueda escribir y ejecute `dAHKxodus.exe`; no se instala nada.

    Los dos instaladores instalan solo para su usuario de Windows, sin derechos de administrador. Todavía no están firmados, así que la primera vez Windows puede decir *Windows protegió su PC*: haga clic en **Más información** y luego en **Ejecutar de todas formas**. Las notas de la versión dicen lo mismo.

    Algunas versiones traen también compilaciones **-nowasm**: el mismo programa sin la copia WebAssembly del motor de edición, una descarga más pequeña. dAHKxodus edita con el motor nativo en ambos casos.

=== "Desde el repositorio"

    Necesita Windows 10 u 11 con el runtime de WebView2 (Windows 11 lo trae), [AutoHotkey v2](https://www.autohotkey.com/) de 64 bits, el SDK de .NET 10 con la carga de trabajo `wasm-tools`, Node.js y Git para Windows.

    1. Clone [el repositorio](https://github.com/burque505/dAHKxodus) y, a su lado, el fork de Docxodus:
       `git clone https://github.com/burque505/Docxodus docxodus-src`
    2. En el clon del fork, extraiga el commit que indica `docxodus.lock`.
    3. En la carpeta de dAHKxodus, compile el motor y el paquete del editor (la compilación WebAssembly tarda varios minutos):
       `.\build-engine.ps1`
    4. Inícielo: `AutoHotkey64.exe dAHKxodus.ahk [archivo.docx]`

    [Para desarrolladores](developers.md) tiene más: la compilación del exe, las comprobaciones y cómo encajan las piezas.

## 2. El primer inicio

dAHKxodus se abre con un documento nuevo en blanco, o con el documento con que lo inició. Haga doble clic en un `.docx` (cuando dAHKxodus sea su programa), suelte uno en la ventana, o use **Archivo > Abrir** (Ctrl+O). Vea [Documentos y archivos](guide/documents.md).

- **Alt+Q**, o el cuadro **Buscar** de la barra de título, encuentra cualquier comando por su nombre, como el cuadro de búsqueda de Word. Vea [La cinta y el teclado](guide/ribbon.md).
- También se abren los documentos de Word 97-2003 (`.doc`) y los archivos RTF, convertidos a .docx dentro de dAHKxodus; **Guardar** escribe entonces un .docx junto al archivo antiguo. Vea [Formatos de archivo](reference/formats.md).

!!! tip "In English"
    La interfaz de dAHKxodus está en español o en inglés, la cinta incluida: **Archivo > Configuración > Idioma**. **Automático** sigue el idioma de presentación de Windows. Vea [Configuración y carpetas](reference/settings.md).

!!! tip "Su nombre en los comentarios"
    Los comentarios y los cambios controlados llevan su nombre e iniciales. dAHKxodus los toma de Office (lo que usa Word) o de su cuenta de Windows; para elegirlos usted, vea [Configuración](reference/settings.md#your-name-on-comments-and-changes).

## Dónde se guarda su configuración

`settings.ini`, sus plantillas, fragmentos, registros y macros están en `%APPDATA%\dAHKxodus` (escríbalo en la barra de direcciones del Explorador para ir allí); las copias de recuperación y el perfil de WebView2, en `%LOCALAPPDATA%\dAHKxodus`.

**Modo portable:** con un archivo llamado `portable` (o `portable.txt`) junto a `dAHKxodus.ahk`, todo eso va a una carpeta `data` a su lado, y la carpeta se puede llevar a otro equipo. [Configuración y carpetas](reference/settings.md) tiene los detalles.

## ¿Es nuevo en AutoHotkey?

[AutoHotkey](https://www.autohotkey.com/) es un lenguaje de scripts gratuito para Windows, para teclas de acceso y pequeños programas. dAHKxodus funciona con él, pero **no necesita conocerlo para escribir documentos**.

Lo que AutoHotkey añade es que dAHKxodus se puede automatizar, si usted quiere:

- **Macros** (la pestaña Macros): scripts que hacen cosas en el documento por usted. **Grabar macro** (Ctrl+Mayús+R) escribe una a partir de lo que usted teclea y pulsa, así que puede hacer una sin escribir código.
- **Teclas de acceso** para macros y fragmentos, y **macros de eventos**: una macro que se ejecuta sola cuando se abre o se guarda un documento.
- **Botones de la cinta** para sus propias macros.

[Scripts, eventos y macros](automation/index.md) tiene los detalles.

Una macro es un programa, y puede hacer en su equipo todo lo que hace un programa. Ejecute, o asocie a un evento, solo macros que haya escrito usted o que vengan de alguien de confianza.

## Después

- La [Guía del usuario](guide/documents.md), empezando por abrir y guardar documentos.
- [Solución de problemas](reference/troubleshooting.md), si el primer inicio no sale como se describe.
