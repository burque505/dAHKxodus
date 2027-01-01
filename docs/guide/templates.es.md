# Plantillas, fragmentos y combinación de correspondencia

## Plantillas

Una plantilla es un documento del que se parte para hacer otros: un membrete, un escrito, un formulario. dAHKxodus guarda las suyas en una carpeta **Templates**, `%APPDATA%\dAHKxodus\Templates` (modo portable: `data\Templates`), salvo que elija otra en **Configuración > Carpeta de plantillas**: plantillas de Word (`.dotx`, `.dotm`) y documentos comunes (`.docx`).

- **Archivo > Nuevo a partir de plantilla…** las lista e inicia un documento nuevo, sin título, a partir de la que usted elija. Las carpetas que cree dentro de la carpeta Templates (por ejemplo `Cartas` e `Informes`) agrupan sus plantillas: el cuadro las muestra como un árbol, y la casilla de arriba encuentra una plantilla por cualquier palabra de su nombre o de su carpeta, en todas las carpetas a la vez. Su primer Guardar pide un nombre de .docx, así que la plantilla queda como estaba. **Examinar…** parte de una plantilla guardada en cualquier otro lugar (un `.dotx`, `.dotm` o `.docx`); el cuadro recuerda su carpeta para la próxima vez.
- **Configuración > Los documentos nuevos empiezan con** una plantilla de la carpeta (o de una carpeta dentro de ella) hace que **Nuevo** (Ctrl+N) empiece con ella.
- **Guardar como > Plantilla de Word (\*.dotx)** guarda el documento como plantilla (el cuadro empieza en la carpeta Templates; abra o cree allí una de sus carpetas para ponerla en ese grupo).
- **Archivo > Abrir** sobre una plantilla abre la plantilla misma, para cambiarla.

Una plantilla con doble clic en el Explorador, o soltada en la ventana, inicia un documento nuevo a partir de ella, como en Word.

## Fragmentos { #snippets }

**Insertar > Fragmentos** guarda trozos de documentos para insertarlos otra vez: un membrete, una cláusula, un bloque de firma.

- Selecciónelo y elija **Guardar selección como fragmento…**; la lista lo inserta luego en el cursor con su propio formato (como lo pega Mantener formato de origen).
- **Administrar fragmentos…** los inserta, les cambia el nombre (F2) y los elimina (a la Papelera de reciclaje).
- Un fragmento puede tener una tecla de acceso: **Teclas de acceso…** de la pestaña Macros lista los fragmentos después de las macros. La paleta de comandos los lista como "Fragmento: nombre".

Un fragmento es un archivo `.html` en `%APPDATA%\dAHKxodus\Snippets` (modo portable: `data\Snippets`), una página propia que se abre también en un navegador. Un archivo `.html` o `.txt` que usted ponga allí también aparece en la lista; uno `.txt` entra como texto sin formato, tomando el formato del lugar donde cae. Como al pegar, un fragmento trae texto, párrafos, listas, tablas, vínculos e imágenes, no campos, notas al pie, comentarios ni cambios controlados.

## Rellenar un formulario { #filling-in-a-form }

Un formulario hecho en Word puede tener campos propios (controles de contenido): un nombre que se escribe, un estado que se elige de una lista, una fecha, una casilla. Al hacer clic en uno, se sombrea.

- **Texto**: las palabras grises de un campo vacío («Haga clic o pulse aquí para escribir texto.») se seleccionan con un clic, y lo que escriba ocupa su lugar. Si lo borra todo, vuelven. Tab va al campo siguiente.
- **Una lista**: la flecha de su extremo, o Alt+Abajo, la abre. Haga clic en un elemento, o vaya a él con las flechas o con su primera letra y pulse Entrar. Esc cierra la lista y no cambia nada. En un **cuadro combinado** también puede escribir algo que no esté en la lista.
- **Una fecha**: la flecha, o Alt+Abajo, abre un calendario: haga clic en un día, o vaya a él con las flechas (Av Pág avanza cuatro semanas y Re Pág las retrocede) y pulse Entrar. **Hoy**, o su primera letra, elige el día de hoy. Una fecha que escriba se muestra como el campo muestra las fechas en cuanto sale de él.
- **Una casilla**: un clic la cambia, y también la barra espaciadora.

Los campos que representan lo mismo, como el nombre de un prestatario en varios lugares, cambian juntos, también en encabezados y pies de página. Un campo que su autor bloqueó no se puede cambiar. Con el Control de cambios activado, una elección es un cambio controlado como cualquier otro, y cada elección es un paso para Deshacer.

## Combinación de correspondencia

Una plantilla con campos que rellenar, abierta como documento nuevo (**Nuevo a partir de plantilla**, o **Nuevo** con una plantilla elegida en Configuración), se abre con sus campos, tal como los tiene la plantilla. **Archivo > Combinar correspondencia…** los rellena cuando usted quiera: su cuadro tiene un cuadro por campo, y una casilla para un campo sí/no que comprueba un IF. **Combinar** crea un documento nuevo con los valores (el abierto queda como está). Hasta que se guarda el documento nuevo, la combinación usa el origen de datos, las correspondencias de campos y el patrón de nombres de archivo de la plantilla; al guardarlo por primera vez, los conserva.

### Los campos que rellena

- **MERGEFIELD** de Word (con sus modificadores `\* \b \f \# \@`), **IF** (su texto puede ocupar varios párrafos), fórmulas `=`, **FILLIN**, **ASK** y los campos REF que muestran su respuesta;
- **controles de contenido**, por su etiqueta, su título o el XML personalizado al que están enlazados;
- marcadores escritos: `{{Nombre}}`, `{{Nombre|predeterminado}}` y `<<Nombre>>` (los marcadores son `[Merge] Markers` en settings.ini).

El texto que solo parece un campo de combinación (`«Nombre»` escrito o pegado como texto) queda como está, como en Word. El ajuste de origen de datos de Word se quita del documento nuevo, para que Word no pida un origen de datos.

### Orígenes de datos

Arriba del cuadro, **Abrir…** una lista de filas:

- texto CSV o separado por tabulaciones;
- un libro de Excel (una hoja);
- JSON (una matriz de objetos; las claves anidadas como `a.b`);
- una base de datos de Access (una tabla o una consulta de selección guardada; necesita el Access Database Engine, que viene con Office).

**Pegar…** toma una lista copiada de Excel. Una columna rellena el campo del mismo nombre (no cuentan las mayúsculas, los espacios ni `_`); **Asignar campos…** elige una columna para los demás, y un campo sin columna conserva lo que usted escriba (lo mismo en todas las filas).

Las flechas muestran una fila a la vez en los cuadros; **Destinatarios…** lista las filas, cada una con una casilla, y un cuadro Buscar, para las que se combinan. **Combinar** hace entonces:

- la fila que se muestra, como documento nuevo;
- todas las filas marcadas en un documento nuevo, cada una desde una página nueva;
- un archivo de Word por fila, o un PDF por fila, en la carpeta que usted elija, con nombres según un patrón como `{Apellido} carta` (`{#}`: el número de la fila).

El cuadro recuerda el origen de datos de cada plantilla, sus asignaciones de campos y su patrón de nombres.

### Registros

Los **registros** guardan un conjunto de valores con un nombre (el cuadro Registro, **Guardar**): elija uno para volver a rellenar los cuadros. Son archivos JSON en `%APPDATA%\dAHKxodus\Records` (modo portable: `data\Records`); también los puede escribir un script.

### La pestaña Correspondencia

La pestaña **Correspondencia** es la de Word, para hacer documentos de combinación:

- **Iniciar combinación de correspondencia**, **Seleccionar destinatarios** (usar una lista existente, usar una lista de campos, editar la lista de destinatarios, quitar destinatarios);
- el panel **Campos combinados**, para insertar, dar formato y editar campos de combinación; **Resaltar campos de combinación**;
- **Bloque de direcciones**, **Línea de saludo** y **Reglas**;
- **Sobres**, impresos en su propio tamaño de papel, y **Etiquetas**, en tamaños Avery y personalizados;
- **Vista previa de resultados**, un registro a la vez, y **Finalizar y combinar**.

### Desde un script

`Doc.MergeFields()` lista los campos; `Doc.Merge(valores)` combina el documento de esta ventana (valores: un Map de nombre de campo a texto, o el nombre de un registro; si se omite, pregunta el cuadro); `Doc.New(plantilla, valores)` inicia un documento combinado a partir de una plantilla sin el cuadro.

```autohotkey
#Requires AutoHotkey v2.0
#Include "Doc.ahk"
Doc.New("Carta de encargo", Map("Cliente", "Ada Lovelace", "Honorarios", "500"))
Doc.Save("C:\Cartas\Lovelace.docx")
```
