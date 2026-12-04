<h1 align="center">Control de Entregas y Gestión Semestral 📊</h1>

<p align="center">
  Planifica evaluaciones, distribuye tareas y registra entregas desde Google Sheets.<br>
  Vincula cada evaluación con su informe en Google Docs y automatiza avisos por correo.
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Datos-Google%20Sheets-0F9D58?style=flat&amp;logo=googlesheets&amp;logoColor=white" alt="Datos: Google Sheets">
  <img src="https://img.shields.io/badge/Informes-Google%20Docs-4285F4?style=flat&amp;logo=googledocs&amp;logoColor=white" alt="Informes: Google Docs">
  <img src="https://img.shields.io/badge/Automatizaci%C3%B3n-Google%20Apps%20Script-3367D6?style=flat&amp;logo=googleappsscript&amp;logoColor=white" alt="Automatización: Google Apps Script">
  <img src="https://img.shields.io/badge/Archivos-Google%20Drive-188038?style=flat&amp;logo=googledrive&amp;logoColor=white" alt="Archivos: Google Drive">
  <img src="https://img.shields.io/badge/Avisos-Gmail-C5221F?style=flat&amp;logo=gmail&amp;logoColor=white" alt="Avisos: Gmail">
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
flowchart LR
    Sheets["Google Sheets"] <-->|"Evaluaciones y avance"| Script["Apps Script"]
    Script <-->|"Sincroniza la tabla"| Docs["Google Docs"]
    Script -->|"Guarda copias y comprobantes"| Drive["Google Drive"]
    Script -->|"Envía recordatorios y confirmaciones"| Gmail["Gmail"]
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

| **Paso** | **Instrucciones** |
| --- | --- |
| **1. Descargar los archivos** | Descarga los siguientes archivos:<ul><li><code>Control_de_Entregas.xlsx</code></li><li><code>Formato_Informe.docx</code></li><li><strong><code>Codigo_Control_Entregas_Semestral.js</code></strong></li></ul> |
| **2. Subir y convertir los archivos** | <ol><li>Sube los archivos Excel y Word a Google Drive.</li><li>Convierte <code>Control_de_Entregas.xlsx</code> a <strong>Google Sheets</strong>.</li><li>Convierte <code>Formato_Informe.docx</code> a <strong>Google Docs</strong>.</li></ol> |
| **3. Personalizar los archivos** | **Control_de_Entregas.xlsx**<br>&nbsp; Actualiza en las hojas 4 y 5:<ol><li>Los nombres de los integrantes.</li><li>Los nombres de las asignaturas.</li><li>Las secciones y los nombres de los docentes.</li></ol>**Formato_Informe.docx**<ol><li>Actualiza los nombres de los integrantes.</li><li>Conserva los marcadores originales de la plantilla.</li></ol>**`Codigo_Control_Entregas_Semestral.js`**<ol><li>Actualiza los nombres de los integrantes.</li><li>Completa los siguientes parámetros:<ul><li><code>SPREADSHEET_ID</code></li><li><code>PLANTILLA_INFORME_ID</code></li><li><code>CARPETA_DESTINO_ID</code></li><li><code>REMITENTE_CORREO_ENVIADO</code></li></ul></li>|
| **4. Incorporar el codigo a apps script** | <ol><li>Abre el panel en Google Sheets.</li><li>Dirígete a <strong>Extensiones → Apps Script</strong>.</li><li>Copia y pega el contenido del archivo <strong><code>Codigo_Control_Entregas_Semestral.js</code></strong> previamente personalizado.</li><li>Guarda el script.</li></ol> |
| **5. Activar las automatizaciones** | <ol><li>Ejecuta la función <code>configurarDisparadores()</code> desde la cuenta que enviará los correos electrónicos.</li><li>Autoriza los permisos solicitados por Google.</li></ol> |
| **6. Habilitar el menú de informes** | <ol><li>Ejecuta la función <code>onOpen()</code>.</li><li>Recarga Google Sheets.</li><li>Comprueba que aparezca el <strong>📄 Menú Informes</strong>.</li></ol> |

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
| Acordar las tareas | Revisa la rúbrica, las instrucciones . Divide el trabajo según el equipo, registra las tareas y aplica el flujo adecuado. Deja en **rojo** las tareas pendientes. |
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
