# Solución de problemas

## dAHKxodus no se inicia

**"Windows protegió su PC"** (SmartScreen) la primera vez: dAHKxodus aún no está firmado. Haga clic en **Más información** y luego en **Ejecutar de todas formas**.

**"Control inteligente de aplicaciones bloqueó una aplicación que puede no ser segura".** El Control inteligente de aplicaciones, activado en algunos equipos nuevos con Windows 11, bloquea los programas que no firma un editor que conozca, sin opción de ejecutarlos igualmente. Está en **Seguridad de Windows > Control de aplicaciones y navegador > Configuración del Control inteligente de aplicaciones**. Piénselo antes de desactivarlo: en muchas versiones de Windows 11 no se puede volver a activar sin restablecer Windows.

**Un error sobre .NET** (la edición Light). dAHKxodus necesita el .NET 10 Desktop Runtime; un .NET anterior no basta. Instálelo con `winget install Microsoft.DotNet.DesktopRuntime.10`, o use la edición Full, que lo trae incluido.

**Una ventana en blanco, o un error sobre WebView2.** El editor necesita el Microsoft Edge WebView2 Runtime. Windows 11 lo trae; en Windows 10, instálelo desde la [página de Microsoft](https://developer.microsoft.com/microsoft-edge/webview2/).

## Al escribir

**Después de acoplar la ventana a un lado de la pantalla** (Windows+Izquierda o Derecha, o arrastrándola a un borde), **haga clic en el documento antes de escribir**: el acoplamiento le quita el foco del teclado. En un documento vacío, un clic en cualquier parte de la página debajo de la primera línea pone allí el cursor.

**Las primeras páginas de un documento largo no admiten escritura.** Son de solo lectura hasta que se compone el resto del documento, normalmente unos segundos.

## Scripts

**"dAHKxodus is not running"** desde un script: inicie dAHKxodus primero, o compruebe `Doc.IsRunning`.

**Un error `busy`:** dAHKxodus le espera en un cuadro de diálogo. Ciérrelo, y la siguiente llamada pasa.

**Un script habla con la ventana equivocada:** fije `Doc.Window` con el identificador de la ventana (`Doc.NewWindow` responde con él), o inicie el script desde la pestaña Macros de la ventana a la que va dirigido.

## Recuperar un documento

Si dAHKxodus terminó sin cerrarse, su siguiente inicio sin documento ofrece la copia de recuperación (vea [Autoguardado y recuperación](../guide/documents.md#autosave-and-recovery)). Las copias están en `%LOCALAPPDATA%\dAHKxodus\Recovery` hasta que usted las recupera o las descarta.

## El registro

dAHKxodus escribe lo que hace, y cualquier error, en su registro: `logs\dahkxodus.log` en la carpeta del programa. Informe de un problema en la [página de incidencias](https://github.com/burque505/dAHKxodus/issues), con lo que dice el registro sobre él (revíselo antes: tiene los nombres de los archivos que abrió).
