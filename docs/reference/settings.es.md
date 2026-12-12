# Configuración y carpetas

## El cuadro Configuración

**Archivo > Configuración** (o Ctrl+,, o el botón junto a Guardar) abre la configuración de dAHKxodus:

- **Su nombre en comentarios y cambios**, y sus iniciales (vea abajo).
- **Idioma:** español o inglés, o **Automático** (el idioma de presentación de Windows), para la cinta y los cuadros y mensajes propios de dAHKxodus.
- **Documentos recientes en la lista:** cuántos documentos guarda la lista Recientes (0: sin lista).
- **Guardar una copia de recuperación cada … minutos** (vea [Autoguardado y recuperación](../guide/documents.md#autosave-and-recovery); 0: nunca).
- **Abrir el último documento cuando dAHKxodus se inicia sin ninguno.**
- **Carpeta de plantillas:** dónde se guardan sus plantillas; vacía: `%APPDATA%\dAHKxodus\Templates`. **Examinar…** elige cualquier carpeta, también una compartida en la red.
- **Los documentos nuevos empiezan con:** un documento en blanco, o una plantilla de su carpeta Templates.

dAHKxodus recuerda además el lugar y el tamaño de la ventana, la vista (página o continua, zoom, comentarios visibles, los paneles laterales) y el tema, y se inicia con ellos la próxima vez.

## Su nombre en comentarios y cambios { #your-name-on-comments-and-changes }

dAHKxodus pone su nombre e iniciales en los comentarios que usted añade y en los cambios que controla. Los toma de la información de usuario de Office (lo que usa Word) cuando Office está instalado, y si no, de su cuenta de Windows. Para elegirlos usted, escríbalos en Configuración, o añádalos a `settings.ini`:

```ini
[User]
Name=Ada Lovelace
Initials=AL
```

## Carpetas

| Qué | Dónde |
|---|---|
| `settings.ini`, con los documentos recientes | `%APPDATA%\dAHKxodus` |
| Sus plantillas | `%APPDATA%\dAHKxodus\Templates`, o la carpeta elegida en Configuración |
| Sus fragmentos | `%APPDATA%\dAHKxodus\Snippets` |
| Registros de combinación | `%APPDATA%\dAHKxodus\Records` |
| Sus macros | `%APPDATA%\dAHKxodus\Macros` |
| Copias de recuperación | `%LOCALAPPDATA%\dAHKxodus\Recovery` |
| El perfil de WebView2 y otros archivos de trabajo | `%LOCALAPPDATA%\dAHKxodus` |

Escriba el nombre de una carpeta, como `%APPDATA%\dAHKxodus`, en la barra de direcciones del Explorador para ir allí.

**Modo portable:** con un archivo llamado `portable` (o `portable.txt`) junto a `dAHKxodus.ahk`, todo eso va a una carpeta `data` a su lado, y la carpeta se puede llevar a otro equipo. Una copia portable nueva tiene `data\Templates` vacía: copie allí sus plantillas desde `%APPDATA%\dAHKxodus\Templates` para tenerlas.

(Las versiones anteriores guardaban settings.ini junto a `dAHKxodus.ahk`; se mueve la primera vez.)

## settings.ini

Casi todo settings.ini lo escriben los cuadros de diálogo. Algunas entradas que conviene conocer:

| Sección y clave | |
|---|---|
| `[User] Name`, `Initials` | su nombre e iniciales en comentarios y cambios |
| `[General] Language` | el idioma (`en`, `es`, o vacío para Automático: el idioma de presentación de Windows si dAHKxodus lo tiene, si no inglés) |
| `[General] RecentMax` | cuántos documentos recientes se listan |
| `[General] AutosaveMinutes` | minutos entre copias de recuperación (0: nunca) |
| `[General] OpenLastAtStart` | abrir el último documento en un inicio sin ninguno |
| `[General] NewFrom` | la plantilla con que empieza Nuevo (vacío: en blanco) |
| `[General] PdfMarkup` | la última elección de marcas de Exportar a PDF |
| `[View] Theme` | el tema |
| `[Merge] Markers` | los marcadores de los campos de combinación escritos |

## Variables de entorno

| Variable | |
|---|---|
| `DAHKXODUS_LANGUAGE` | el idioma para esta ejecución (`en` o `es`), sin tocar la configuración |
| `DAHKXODUS_AUTOHOTKEY` | el AutoHotkey v2 que usa `dAHKxodus.exe` para el puente con AutoHotkey |
| `DAHKXODUS_HWND` | la recibe una macro iniciada desde una ventana: esa ventana, para `Doc` |
| `DAHKXODUS_EVENT`, `DAHKXODUS_EVENT_DETAIL` | las recibe la macro de un evento: el evento y su archivo |
