# Para desarrolladores

## Cómo está armado

- **La página** (`web\index.html`): el editor de Word y la cinta de Docxodus, del paquete del editor compilado a partir del [fork de Docxodus](https://github.com/burque505/Docxodus), mostrados en una ventana WebView2. La página añade las partes propias de dAHKxodus: el menú Archivo, la paleta de comandos, los temas, los fragmentos, la pestaña Macros.
- **El motor**: el motor de edición de Docxodus, que funciona de forma nativa en .NET en el proceso anfitrión; la página lo llama a través de un objeto anfitrión de WebView2. (También se distribuye una copia WebAssembly para unas pocas funciones poco usadas; las compilaciones `-nowasm` la omiten.)
- **El anfitrión** (`dAHKxodus.cs` y `host\*.cs`): la ventana, los archivos, la impresión y el PDF, los cuadros de diálogo, la configuración, la recuperación y el puente con AutoHotkey. [Csharp-in-AHK](https://github.com/burque505/Csharp-in-AHK) lo compila cuando se inicia `dAHKxodus.ahk`, así que un cambio en un archivo `.cs` vale desde el siguiente inicio.
- **El lado de AutoHotkey** (`dAHKxodus.ahk`, `Doc.ahk`): inicia el anfitrión, y lleva a la ventana las llamadas y los eventos de los scripts (mensajes WM_COPYDATA).

Casi todos los cambios de la edición van al fork, en ramas pequeñas que se pueden ofrecer al proyecto original; `docxodus.lock` indica el commit del fork con que se compila dAHKxodus.

## Compilar

Desde el código fuente, vea [Primeros pasos](getting-started.md) ("Desde el repositorio"). Después:

- `.\build-engine.ps1` compila el motor y el paquete del editor a partir del commit del fork que indica `docxodus.lock` (el clon del fork debe estar limpio y en ese commit; `-UpdateLock` toma el commit del clon como nuevo lock).
- `vs\dAHKxodus.csproj` compila las mismas fuentes en `dAHKxodus.exe`, que se inicia sin la compilación de Csharp-in-AHK. `.\build-exe.ps1` lo publica, ya compilado, en `vs\publish`. `vs\dAHKxodus.slnx` se abre en Visual Studio, donde los errores y el depurador señalan los archivos reales. El exe busca `web\` y `dAHKxodus.ahk` en la carpeta superior, e inicia `dAHKxodus.ahk /companion` a su lado para el puente con AutoHotkey (AutoHotkey v2 desde `DAHKXODUS_AUTOHOTKEY`, junto al exe, o donde lo puso su instalador).
- `installer\make_installer.ps1` (PowerShell 7) hace los instaladores y los zip portables.

## Comprobaciones

- `tests\engine`: comprobaciones sin interfaz del motor de edición (`dotnet run -c Release` en esa carpeta).
- `AutoHotkey64.exe dAHKxodus.ahk archivo.docx /measure salida.docx`: abre el archivo, hace una edición a través del puente con AutoHotkey, comprueba Deshacer y Rehacer, añade un comentario y una imagen, guarda una copia y cierra; los tiempos y resultados van a `logs\dahkxodus.log`. `tests\run-measure.ps1` lo ejecuta en un escritorio propio (`-Exe` para `dAHKxodus.exe`, `-Language es` en español, `-Recovery` y `-RecoveryLater` para la recuperación).
- `tests\check-lang.ps1`: cada `lang\*.json` tiene todos los textos de `lang\en.json`, con los mismos marcadores. `node tests\check-ribbon-lang.mjs` comprueba las tablas de la cinta (`lang\*.ribbon.json`).
- `tests\check-saved.ps1 salida.docx`: el comentario y la imagen de la copia guardada.
- `tests\pdf-markup-check.ps1`: Exportar a PDF con marcas.
- `dotnet run -c Release` en `tests\merge`: la combinación de correspondencia.

## Traducciones

Los textos del programa están en `lang\en.json` y `lang\es.json`; los de la cinta en `lang\es.ribbon.json`, con su inglés como clave. Un idioma nuevo es un par de archivos nuevo, que comprueban los scripts de arriba.

## Esta documentación

Las páginas son Markdown en `docs\`, compiladas con [MkDocs](https://www.mkdocs.org/) y el [tema Material](https://squidfunk.github.io/mkdocs-material/) (`mkdocs.yml`), y publicadas en GitHub Pages por `.github\workflows\docs.yml` en cada envío a `main` que las cambie.

- `pip install -r docs\requirements.txt` instala las versiones con que se compila el sitio.
- `python make_docs.py serve` muestra el sitio en `http://127.0.0.1:8000`, recompilado a medida que cambian las páginas; `python make_docs.py build` lo compila en `site\`.
- `python make_docs.py api` escribe la [Referencia de la API](automation/api.md) a partir de un dAHKxodus en marcha: inícielo primero. Ejecútelo después de cambiar los comandos, y haga commit de la página.
- Una página en español es `pagina.es.md` junto a `pagina.md`; una página sin ella se muestra en inglés en el sitio en español.

## Contribuir

Las incidencias y solicitudes de incorporación son bienvenidas en [github.com/burque505/dAHKxodus](https://github.com/burque505/dAHKxodus). dAHKxodus tiene la licencia MIT; las licencias de sus componentes están en `THIRD-PARTY-NOTICES.md` y `licenses`.
