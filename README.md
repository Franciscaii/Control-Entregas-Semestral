<h1 align="center">Control de Entregas y Gestión Semestral 📊</h1>

<p align="center">
  Planifica evaluaciones, distribuye tareas y registra entregas desde Google Sheets.<br>
  Vincula cada evaluación con su informe en Google Docs y automatiza avisos por correo.
</p>

Mira el sistema funcionando: [▶️Ver demostración en YouTube](https://youtu.be/MB9kS352Kxg)

## Características principales

| Funcionalidad | Qué permite |
| --- | --- |
| Planificación | Organizar evaluaciones por asignatura, asignar responsables y aplicar flujos predefinidos para equipos de tres o cuatro integrantes. |
| Configuración por evaluación | Elegir **Grupal** o **Individual** y definir si la entrega corresponde a **Un integrante** o a **Todos los integrantes**. |
| Informes vinculados | Generar un documento desde una plantilla o enlazar un informe existente. |
| Seguimiento | Calcular el avance individual y general, los días restantes y el riesgo a partir del estado de las tareas y la fecha de entrega. |
| Entregas y avisos | Guardar comprobantes en Drive, enviar correos y registrar el resultado de los envíos. |

## Arquitectura y funcionamiento

```mermaid
flowchart TD
    Sheets["Google Sheets · Panel de evaluaciones"] <-->|"Tablas, fechas y estados"| Script["Google Apps Script"]
    Script <-->|"Tabla vinculada"| Docs["Google Docs · Informe"]
    Script -->|"Copias y comprobantes"| Drive["Google Drive"]
    Script -->|"Recordatorios y confirmaciones"| Gmail["Gmail"]
```

| Componente | Servicio | Uso |
| --- | --- | --- |
| Google Sheets | `SpreadsheetApp` | Panel, validaciones y registro de avisos. |
| Google Docs | `DocumentApp` | Portada, marcadores y tablas de informes. |
| Google Drive | `DriveApp` | Copias de la plantilla y archivos de evidencia. |
| Gmail | `GmailApp` | Recordatorios y confirmaciones de entrega. |
| Google Apps Script | `ScriptApp`, `PropertiesService`, `HtmlService` | Disparadores, estado interno y diálogos de carga. |

### Sincronización Sheets ↔ Docs

El script usa un marcador de posición en Docs para localizar la tabla y compara hashes con el último estado sincronizado. El disparador se ejecuta aproximadamente cada minuto. El tiempo hasta que se refleje un cambio depende del procesamiento.

| Cambio desde la última sincronización | Resultado |
| --- | --- |
| Solo cambió Sheets | Se actualiza Docs. |
| Solo cambió Docs | Se actualiza Sheets. |
| Cambiaron ambos | Gana el lado indicado por `CONFLICTO_GANA`. El valor incluido es `SHEETS`. |
| Se borró la tabla en Docs | Vuelve a escribir `[TABLA]` donde estaba. El sincronizador puede volver a insertarla en el mismo documento. |

## Instalación y configuración

1. Descarga [Control_de_Entregas.xlsx](./Control_de_Entregas.xlsx), súbelo a Drive y guárdalo como **Google Sheets**. Usa esa copia como panel.
2. Sube [Formato_Informe.docx](./Formato_Informe.docx) a Drive y guárdalo como **Google Docs**. Conserva `[TABLA]` donde se debe insertar el seguimiento. Mantén los marcadores de la portada, entre ellos `[NOMBREASIGNATURA]`, `[SECCION]`, `[NOMBREDOCENTE]`,`[FECHA]` y actualiza los nombres de los integrantes en "Nombre de los integrantes del grupo".
3. Desde la hoja, abre **Extensiones → Apps Script** y pega el contenido de [Codigo_Control_Entregas_Semestral.txt](./Codigo_Control_Entregas_Semestral.txt). Reemplaza los valores de `SPREADSHEET_ID`, `PLANTILLA_INFORME_ID`, `CARPETA_DESTINO_ID` y `REMITENTE_CORREO_ENVIADO`. La tabla de parámetros indica qué valor corresponde a cada constante.
4. Actualiza los nombres de los integrantes del equipo en las Hojas 4 y 5 de Google Sheets y en el script.
5. Guarda y ejecuta `configurarDisparadores()` con la cuenta que enviará los correos. Autoriza los accesos a Sheets, Docs, Drive y Gmail que solicite Google.
6. Recarga la hoja para que `onOpen()` prepare los selectores y muestre **📄 Menu Informes** y **🔀 Flujos**. Usa **Verificar acceso a documentos** para comprobar los vínculos.

### Personalizar la plantilla

| Dónde | Qué debes cambiar |
| --- | --- |
| **Hoja 4 → Configuración de recordatorios** (`AH7:AN11`) | Reemplaza los nombres de ejemplo y añade el correo de cada integrante. |
| **Hoja 4 → Bloques de asignaturas** | Cambia los nombres de las asignaturas en los encabezados y actualiza los campos de sección y docente de cada evaluación. Usa los mismos nombres de asignatura en la **Matriz Tipo de Evaluación**. Conserva las etiquetas y posiciones que usa el script. |
| **Apps Script → Integrantes y flujos** | Sustituye los nombres de ejemplo en `FLUJOS_INTEGRANTES_3`, `FLUJOS_INTEGRANTES_4`, `COLOR_POR_INTEGRANTE` y `OPCIONES_ENCARGADO_GESTION`. Usa la misma escritura que en **Configuración de recordatorios**. |

### Parámetros de Apps Script

| Constante | Valor o función |
| --- | --- |
| `SPREADSHEET_ID` | ID del libro convertido a Google Sheets. |
| `SHEET_NAME` | `Hoja 4`, nombre de la pestaña principal. |
| `PLANTILLA_INFORME_ID` | ID de la plantilla convertida a Google Docs. |
| `CARPETA_DESTINO_ID` | ID de la carpeta de Drive donde se guardan los informes generados. |
| `REMITENTE_CORREO_ENVIADO` | Dirección habilitada en Gmail para la cuenta que ejecuta los envíos. Si se usa un alias, debe estar verificado en **Enviar correo como**. El remitente de los recordatorios reutiliza este valor. |
| `CONFLICTO_GANA` | `SHEETS` por defecto. El código también contempla `DOCS`. |

El proyecto se configura mediante constantes del script. Las propiedades de Apps Script conservan datos internos como vínculos, estados de entrega y avisos enviados.

### Estructura de la hoja

| Área | Distribución que lee el código |
| --- | --- |
| **Hoja 4** | Encabezados de asignatura en la fila 2. Bloques en `C:F`, `J:L`, `P:R`, `V:X` y `AB:AD`. Conserva la posición de cada bloque aunque se desactive una asignatura. |
| **Configuración de recordatorios** | Encabezados en la fila 6 y hasta cinco integrantes en `AH7:AN11`. Incluye nombre, correo, activación, anticipación, hora, minuto y aviso de envío de informe. |
| **Matriz Tipo de Evaluación** | Cruza asignaturas y evaluaciones para seleccionar **Grupal** o **Individual**. |
| **Hoja 5** | Registro de avisos de tareas pendientes, avisos de envío y confirmaciones de entrega desde `D10`. |

## Guía de uso

| Rol | Responsabilidad |
| --- | --- |
| **Encargado de gestión** | Coordina la división del trabajo, registra las asignaciones, vincula el informe y organiza la entrega. El campo **Encargado** es independiente de **Parte 1** a **Parte 4**. |
| **Integrante** | Desarrolla sus tareas, actualiza el avance y adjunta su comprobante cuando el tipo de entrega es **Todos los integrantes**. |

### Preparar y seguir una evaluación

| Paso | Acción |
| --- | --- |
| Repartir la coordinación | Distribuye las evaluaciones grupales en bloques de tamaño similar. Para 14 evaluaciones y tres responsables, una distribución posible es `5 / 5 / 4`. El equipo puede sortear a quién le corresponden los bloques de distinto tamaño. |
| Acordar las tareas | Revisa la rúbrica, las instrucciones y el caso. Divide el trabajo según el equipo, registra las tareas y aplica el flujo adecuado desde **🔀 Flujos**. Deja en **rojo** las tareas pendientes. |
| Ajustar el rango | Si agregas o eliminas filas, actualiza **Rango** con la referencia completa de la tabla, por ejemplo `C10:H35`, sin espacios. |
| Crear un informe estándar | Selecciona **Informe** y elige **📄 Menu Informes → Crear formato informe (celda seleccionada)**. El script crea el documento, completa los marcadores disponibles, inserta la tabla y deja el enlace en la celda inferior. |
| Actualizar el avance | Cambia de **rojo** a **blanco** el fondo de cada tarea que termines, desde Sheets o desde la tabla del informe en Docs. |


### Interpretar el riesgo

| Estado | Regla del script |
| --- | --- |
| **Alto** | Quedan de 1 a 2 días y el avance general es inferior al 80 %. |
| **Medio** | Quedan de 3 a 7 días y el avance general es inferior al 50 %. |
| **Bajo** | Quedan más de 7 días o se aplica el caso residual con una fecha válida. |

### Registrar la entrega

Primero entrega el trabajo en el aula virtual. En el panel, selecciona la celda **Informe** y elige **📄 Menu Informes → Enviado** y adjunta la captura del comprobante.

| Tipo de entrega | Quién entrega y registra la evidencia |
| --- | --- |
| **Un integrante** | El encargado de gestión. |
| **Todos los integrantes** | Cada persona registra su propia entrega y comprobante. |

Una vez finalizado el registro, la evaluación queda **Inactiva**, se muestra en escala de grises y sale del seguimiento de tareas pendientes.

</details>

### Configurar correos

Registra el nombre y correo del integrante en **Configuración de recordatorios**.

| Correo | Destinatario y horario |
| --- | --- |
| **Tareas pendientes** | Cada integrante que active el aviso puede indicar los días de anticipación, la hora y el minuto. |
| **Recordatorio para el envío del informe** | Si está habilitado, se dirige al encargado a las **08:00** del día de entrega. La hora es fija en esta configuración. |
| **Confirmación de entrega** | Usa los correos registrados para notificar el envío de entrega. |
