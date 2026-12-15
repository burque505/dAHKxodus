# Requisitos

## Para usarlo

- **Windows 10 u 11**, de 64 bits.
- El **Microsoft Edge WebView2 Runtime**, que muestra el editor. Windows 11 lo trae; en Windows 10 suele venir con Microsoft Edge, o desde la [página de Microsoft](https://developer.microsoft.com/microsoft-edge/webview2/).
- El instalador **Full** y su zip portable no necesitan nada más.
- El instalador **Light** y su zip portable usan el **.NET 10 Desktop Runtime** (64 bits) y **AutoHotkey v2** (64 bits) que ya haya en el equipo; si no los encuentra, el programa de instalación ofrece descargarlos. Un .NET anterior (9 o antes) no basta.

Los instaladores instalan solo para su usuario de Windows y no necesitan derechos de administrador.

## Para usarlo desde el código fuente

- AutoHotkey v2, de 64 bits;
- el SDK de .NET 10, con la carga de trabajo `wasm-tools`;
- Node.js;
- Git para Windows.

Vea [Para desarrolladores](../developers.md).

## Opcional

- **Microsoft Office**: dAHKxodus toma su nombre e iniciales de la información de usuario de Office cuando está instalado. Una base de datos de Access como origen de datos de la combinación de correspondencia necesita el Access Database Engine, que viene con Office.
- **AutoHotkey v2** instalado, para escribir y editar sus propias macros en el editor que prefiera.

Para abrir documentos de Word 97-2003 (.doc), archivos RTF y textos de OpenDocument (.odt) no hace falta ni Word ni LibreOffice.
