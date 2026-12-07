# Scripts, eventos y macros

Cualquier script de AutoHotkey v2 puede manejar un dAHKxodus en marcha a través de `Doc.ahk` (junto a `dAHKxodus.ahk`):

```autohotkey
#Requires AutoHotkey v2.0
#Include "Doc.ahk"
Doc.InsertText("Estimado señor:`n")
Doc.Bold()
MsgBox Doc.Text
Doc.On("Saved", (e) => TrayTip(e.Path, "Guardado"))
```

Todo lo que puede hacer un script está en la [Referencia de la API](api.md) (en inglés); `Doc.Help()` también lo lista, desde el dAHKxodus que está en marcha.

## Llamadas

- **Cualquier comando por su nombre:** `Doc.InsertText("…")`, `Doc.FontSize(14)`, con los argumentos en el orden que muestra la referencia, o como un objeto con nombres: `Doc.Find({text: "señor", matchCase: true})`. `Doc.Exec("fontSize", {pts: 14})` es lo mismo que `Doc.FontSize(14)`.
- **Las consultas se leen como propiedades:** `Doc.Text`, `Doc.WordCount`, `Doc.Path`, `Doc.Modified` (o `Doc.Text()`).
- **Los conmutadores** alternan sin argumento y fijan con uno: `Doc.Bold()` alterna, `Doc.Bold(true)` fija.
- **Los del programa:** `Doc.Open`, `Doc.New`, `Doc.Save`, `Doc.ExportPdf`, `Doc.SaveCopy`, `Doc.Close`, `Doc.SetStatus`…

Los comandos actúan donde actuaría el usuario: sobre la selección, o en el cursor. Cada comando de edición es un solo paso de deshacer. Los resultados vuelven como valores de AutoHotkey: texto, números, verdadero/falso (1/0), objetos (`Doc.FormatState().bold`) y matrices; el null de JSON como `""`.

Las llamadas esperan su resultado, como mucho `Doc.Timeout` milisegundos (30 segundos). El editor ejecuta cada llamada cuando han terminado las anteriores, de cualquier script. No llame a `Doc` desde un hilo Critical: la respuesta llega como un mensaje, y un hilo Critical no lo recibe.

### Qué ventana

Un script iniciado desde la pestaña Macros de dAHKxodus habla con esa ventana. Cualquier otro script habla con la ventana de dAHKxodus usada por última vez (la de más al frente), o con `Doc.Window` si está fijado. `Doc.NewWindow(ruta)` abre una ventana y responde con su identificador:

```autohotkey
w := Doc.NewWindow("C:\Cartas\respuesta.docx")
Doc.Window := w      ; desde aquí, las llamadas a Doc van a la ventana nueva
```

`Doc.IsRunning` es verdadero mientras hay un dAHKxodus en marcha.

### Errores { #errors }

Un comando que falla lanza un `DocError`, cuyo `Code` dice por qué:

| Código | |
|---|---|
| `unknown_command` | no hay ningún comando con ese nombre |
| `bad_arguments` | los argumentos no corresponden al comando |
| `closed` | no hay documento (dAHKxodus se está iniciando, o la ventana se cerró) |
| `refused` | no hay nada sobre qué actuar |
| `cancelled` | el usuario canceló un cuadro de diálogo |
| `busy` | dAHKxodus espera al usuario (hay un cuadro abierto) |
| `error` | cualquier otra cosa; el mensaje dice qué |

```autohotkey
try Doc.GoToBookmark("Firma")
catch DocError as e
    MsgBox e.Code ": " e.Message
```

## Eventos

`Doc.On(Evento, Función)` llama a `Función(e)` cada vez que ocurre el evento; `Doc.Off(Evento [, Función])` lo detiene, y `Doc.Off()` los detiene todos. Las funciones se ejecutan de una en una, en el orden en que ocurrieron los eventos, en un hilo propio; pueden llamar a `Doc`. Cada `e` tiene `e.Name`; algunos eventos dicen más:

| Evento | Cuándo | También en `e` |
|---|---|---|
| `Opened` | se abrió un documento, o se empezó uno nuevo | `e.Path` (`""` para uno nuevo), `e.FileName` |
| `Saved` | se guardó el documento | `e.Path` |
| `Modified` | el documento pasó a tener cambios, o se guardó | `e.Modified` (verdadero: cambios sin guardar) |
| `TextChanged` | cuando se hace una pausa al escribir (unos 0,3 s), o después de un comando | |
| `Command` | se ejecutó un comando (de la cinta, una tecla o un script) | `e.Command` (su nombre), `e.Label`, `e.Args` |
| `Closed` | la ventana se cerró | |

`Doc.On` hace persistente el script: termínelo con `ExitApp` (en el evento `Closed`, por ejemplo).

## Macros

En la pestaña **Macros**:

![La pestaña Macros: Macros, Grabar macro, Teclas de acceso, Eventos y Paleta de comandos, y Mis botones con el botón de una macro (Insert date) y Botones de la cinta](../assets/macros.png)

- **Macros ▾** ejecuta las macros de la carpeta `macros` del programa y las suyas (`Macros` junto a settings.ini); haga clic con el botón derecho en una de las suyas para eliminarla.
- **Grabar macro** (Ctrl+Mayús+R) graba lo que usted escribe y los comandos que ejecuta como una macro nueva, cada línea una llamada a `Doc`: una macro grabada es también una buena manera de aprender las llamadas.
- **Teclas de acceso…** da a una macro (o a un [fragmento](../guide/templates.md#snippets)) una tecla de acceso, activa mientras dAHKxodus es la ventana activa.
- **Eventos…**: vea abajo.
- **Botones de la cinta…** pone macros en la cinta como botones propios, en **Mis botones**.
- **Paleta de comandos** (Ctrl+Mayús+P, o Alt+Q) encuentra cualquier comando, macro, estilo o documento reciente.

Una macro iniciada desde una ventana recibe el identificador de esa ventana en la variable de entorno `DAHKXODUS_HWND`, y `Doc` habla con ella.

### Las macros que trae

Las macros tienen nombres en inglés:

- **Arrange windows:** pone lado a lado las ventanas de dAHKxodus abiertas en la pantalla de la activa, cada página ajustada al ancho de su ventana.
- **Document statistics:** las cuentas de palabras, caracteres y párrafos del documento, y su archivo.
- **Event monitor:** muestra los eventos a medida que ocurren; una manera de ver lo que recibe `Doc.On`.
- **Insert date:** la fecha de hoy en el cursor.
- **Join Selected Lines:** une en uno los párrafos que toca la selección, conservando su formato: el texto copiado de un PDF, con un párrafo por cada línea impresa, vuelve a ser texto corrido.
- **PDF on save:** cada guardado hace también un PDF junto al documento. Es una macro del evento Saved: ejecútela para activarla o desactivarla.
- **Selection to Title Case:** pone en mayúscula la inicial de cada palabra de la selección (o de la palabra del cursor), conservando su formato.
- **Word goal tracker:** una ventanita siempre visible con el avance hacia una meta de palabras, al día mientras escribe.

## Macros de eventos { #event-hooks }

**Macros > Eventos…** da a un evento una macro que dAHKxodus ejecuta solo cuando ocurre. A diferencia de un script con `Doc.On`, nada tiene que seguir en marcha: la macro empieza, hace su trabajo y termina.

| Evento | Cuándo | `A_Args[2]` |
|---|---|---|
| Started | dAHKxodus se inició | |
| Opened | se abrió un documento | su archivo |
| NewDocument | se empezó un documento nuevo | |
| BeforeSave | un documento está por guardarse: dAHKxodus espera a la macro | el archivo |
| Saved | se guardó un documento | su archivo |
| PdfExported | se escribió un PDF | el PDF |
| Closing | la ventana está por cerrarse: dAHKxodus espera a la macro | el archivo |

La macro recibe el nombre del evento en `A_Args[1]` (y en la variable de entorno `DAHKXODUS_EVENT`), y el archivo en `A_Args[2]` (`DAHKXODUS_EVENT_DETAIL`). **BeforeSave** y **Closing** esperan a su macro, hasta 15 segundos, para que pueda cambiar el documento antes de guardarlo, o guardarlo antes de que se cierre la ventana; los demás eventos no esperan.

Desactive una macro de evento para conservarla elegida sin que se ejecute. Los scripts usan `Doc.SetHook("Saved", "PDF on save.ahk")`, `Doc.SetHookOn("Saved", false)` y `Doc.Hooks()`.

Un ejemplo, una macro del evento Saved que guarda una copia fechada de cada guardado en una carpeta `Backups` junto al documento:

```autohotkey
#Requires AutoHotkey v2.0
SavedFile := A_Args.Length >= 2 ? A_Args[2] : ""
if SavedFile != "" {
    SplitPath(SavedFile, , &Dir, &Ext, &Stem)
    DirCreate(Dir "\Backups")
    FileCopy(SavedFile, Dir "\Backups\" Stem " " FormatTime(, "yyyy-MM-dd HHmm") "." Ext, true)
}
```
