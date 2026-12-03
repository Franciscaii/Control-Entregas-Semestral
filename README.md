# Control de Entregas y Gestión Semestral

Sistema para planificar evaluaciones académicas, repartir tareas y registrar entregas durante el semestre. Google Sheets centraliza el seguimiento y cada evaluación puede vincularse con su informe en Google Docs.

[Ver demostración en YouTube](https://youtu.be/MB9kS352Kxg)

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
2. Sube [Formato_Informe.docx](./Formato_Informe.docx) a Drive y guárdalo como **Google Docs**. Conserva `[TABLA]` donde se debe insertar el seguimiento. Mantén los marcadores de la portada, entre ellos `[NOMBREASIGNATURA]`, `[SECCION]`, `[NOMBREDOCENTE]` y `[FECHA]`.
3. Desde la hoja, abre **Extensiones → Apps Script** y pega el contenido de [Codigo_Control_Entregas_Semestral.txt](./Codigo_Control_Entregas_Semestral.txt). Completa las constantes de la tabla siguiente.
4. Guarda y ejecuta `configurarDisparadores()` con la cuenta que enviará los correos. Autoriza los accesos a Sheets, Docs, Drive y Gmail que solicite Google.
5. Recarga la hoja para que `onOpen()` prepare los selectores y muestre **📄 Menu Informes** y **🔀 Flujos**. Usa **Verificar acceso a documentos** para comprobar los vínculos.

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
| Vincular una plantilla específica | Para evaluaciones como las de **Proyecto de Título**, prepara el Google Doc correspondiente. Completa manualmente los datos de portada, coloca `Fecha de entrega:[FECHA]` fuera del cuadro de texto y `[TABLA]` debajo del índice. Pega el enlace del documento debajo de **Informe**. |
| Actualizar el avance | Cambia de **rojo** a **blanco** el fondo de cada tarea que termines, desde Sheets o desde la tabla del informe en Docs. |

**Coordinación del equipo.** Los enlaces a la rúbrica, el caso, las instrucciones y el informe se comparten manualmente en el canal del grupo. Si una portada tiene tres espacios y el equipo es de cuatro personas, agrega manualmente a la cuarta.

### Interpretar el riesgo

| Estado | Regla del script |
| --- | --- |
| **Alto** | Quedan de 1 a 2 días y el avance general es inferior al 80 %. |
| **Medio** | Quedan de 3 a 7 días y el avance general es inferior al 50 %. |
| **Bajo** | Quedan más de 7 días o se aplica el caso residual con una fecha válida. |
| **Inactiva** | La evaluación ya está registrada como enviada. |
| **En blanco** | La evaluación activa carece de una fecha válida. |

### Registrar la entrega

Primero entrega el trabajo en el aula virtual. En el panel, selecciona la celda **Informe** y elige **📄 Menu Informes → Enviado** y adjunta la captura del comprobante.

| Tipo de entrega | Quién entrega y registra la evidencia |
| --- | --- |
| **Un integrante** | El encargado de gestión. |
| **Todos los integrantes** | Cada persona registra su propia entrega y comprobante. |

Una vez finalizado el registro, la evaluación queda **Inactiva**, se muestra en escala de grises y sale del seguimiento de tareas pendientes.

<details>
<summary>Proyecto de Título con una tabla para la formativa y la sumativa</summary>

1. Completa el registro de la formativa con **Enviado** y su comprobante.
2. Corta con `Ctrl+X` la celda que contiene el enlace del informe para revertir el estado de entrega y recuperar los colores y las casillas.
3. Pega nuevamente el enlace y actualiza **Fecha Entrega** a la fecha de la sumativa en ese mismo momento.
4. Al entregar la sumativa, registra el envío con su comprobante.

</details>

### Configurar correos

Registra el nombre y correo del integrante en **Configuración de recordatorios**.

| Correo | Destinatario y horario |
| --- | --- |
| **Tareas pendientes** | Cada integrante que active el aviso puede indicar los días de anticipación, la hora y el minuto. |
| **Recordatorio de envío del informe** | Si está habilitado, se dirige al encargado a las **08:00** del día de entrega. La hora es fija en esta configuración. |
| **Confirmación de entrega** | Usa los correos registrados para notificar el envío según el flujo de entrega. |

## Archivos del repositorio

| Archivo | Contenido |
| --- | --- |
| [Control_de_Entregas.xlsx](./Control_de_Entregas.xlsx) | Plantilla del panel para importar a Google Sheets. |
| [Formato_Informe.docx](./Formato_Informe.docx) | Plantilla de informe para convertir a Google Docs. |
| [Codigo_Control_Entregas_Semestral.txt](./Codigo_Control_Entregas_Semestral.txt) | Código fuente para el editor de Apps Script. |
| [README.md](./README.md) | Documentación de configuración y uso. |

## Consideraciones importantes

- **Acceso al panel.** Comparte Google Sheets con quienes administren el sistema. Los colaboradores adicionales pueden actualizar sus tareas desde los Docs de sus evaluaciones si tienen acceso de edición.
- **Permisos de los informes.** El script configura las copias para que cualquiera con el enlace pueda editarlas, sujeto a las políticas de Drive. Revisa los permisos antes de trabajar con documentación del equipo.
- **Disparadores y cuotas.** La sincronización y la revisión de recordatorios se programan con frecuencia de un minuto. Se ejecutan con la cuenta que los instala y están sujetas a las cuotas de Apps Script y Gmail.
- **Mantenimiento del panel.** Conserva los nombres, las etiquetas y las posiciones que lee el código. Para reparar formatos y desplegables, ejecuta `repararFormatoTablas()` desde el editor de Apps Script.
