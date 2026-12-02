<h1 align="center">Control de Entregas y Gestión Semestral 📊</h1>

<p align="center">
  Planifica evaluaciones, distribuye tareas y registra entregas desde Google Sheets.<br>
  Vincula cada evaluación con su informe en Google Docs y automatiza avisos por correo.
</p>

<p align="center">
  <img alt="Google Sheets" src="https://img.shields.io/badge/Google-Sheets-0F9D58?logo=googlesheets&logoColor=white">
  <img alt="Google Apps Script" src="https://img.shields.io/badge/Google-Apps%20Script-4285F4?logo=googleappsscript&logoColor=white">
</p>

---

## Video

[▶️Ver la demostración en YouTube](https://youtu.be/MB9kS352Kxg)

[![Miniatura del video Control de Entregas y Gestión Semestral](https://i.ytimg.com/vi/MB9kS352Kxg/maxresdefault.jpg)](https://youtu.be/MB9kS352Kxg)

## Características principales

| Funcionalidad | Qué permite |
| --- | --- |
| Gestión de evaluaciones | Organizar tareas, responsables, fechas de entrega, avance y riesgo por asignatura. |
| Flujos de trabajo | Aplicar distribuciones predefinidas para equipos de tres o cuatro integrantes. |
| Tipo de evaluación | Alternar entre **Grupal** e **Individual** desde la matriz de configuración. |
| Tipo de entrega | Elegir **Un integrante** o **Todos los integrantes** para el registro de comprobantes. |
| Informes vinculados | Crear un Google Doc desde una plantilla e intercambiar cambios de la tabla con Sheets. |
| Comprobantes y avisos | Guardar capturas en Drive, enviar notificaciones por Gmail y registrar el resultado en la hoja de seguimiento. |

## Arquitectura y funcionamiento

```mermaid
flowchart LR
    A["Google Sheets · Hoja 4"] <-->|"Lectura y actualización"| B["Google Apps Script"]
    B <-->|"Sincronización de tablas"| C["Google Docs"]
    B -->|"Plantillas y comprobantes"| D["Google Drive"]
    B -->|"Avisos y confirmaciones"| E["Gmail"]
    B -->|"Resultados de envío"| F["Hoja 5"]
```

El script detecta cambios en Sheets y Docs mediante hashes y localiza la tabla vinculada con un marcador de posición guardado en el documento. Si ambos lados cambian desde la última sincronización, `CONFLICTO_GANA` determina la prioridad. La configuración incluida prioriza **Sheets**.

## Tecnologías utilizadas

| Componente | API o servicio | Uso |
| --- | --- | --- |
| Google Sheets | `SpreadsheetApp` | Tablas, validaciones, menús y seguimiento. |
| Google Docs | `DocumentApp` | Inserción y actualización de tablas de informes. |
| Google Drive | `DriveApp` | Copias de la plantilla y almacenamiento de comprobantes. |
| Gmail | `GmailApp` | Envíos, recordatorios y confirmaciones. |
| Google Apps Script | `ScriptApp`, `PropertiesService`, `HtmlService` | Disparadores, estado persistente y diálogos de carga. |

## Instalación y configuración

1. Prepara un Google Sheets con la estructura descrita abajo y abre **Extensiones → Apps Script**.
2. Copia el contenido de [`Codigo_Control_Entregas_Semestral_FINAL.txt`](Codigo_Control_Entregas_Semestral_FINAL.txt) en el editor.
3. Prepara la plantilla en Google Docs con el texto **`[TABLA]`** donde debe insertarse la tabla.
4. Configura los IDs y el remitente en el script. Guarda y ejecuta **`configurarDisparadores()`** desde el editor con la cuenta que enviará los avisos. Autoriza el acceso a Sheets, Docs, Drive y Gmail cuando Google lo solicite.
5. Recarga la hoja para mostrar **Menú Informes** e instalar los selectores que prepara `onOpen()`.

### Estructura de la hoja

| Área | Distribución que usa el script |
| --- | --- |
| `Hoja 4` | Panel principal. Reconoce encabezados de asignatura en la fila 2 y bloques en `C:F`, `J:L`, `P:R`, `V:X` y `AB:AD`. Mantiene la posición de cada bloque incluso si una asignatura está desactivada. |
| Configuración de recordatorios | Encabezados en la fila 6 y hasta cinco personas en `AH7:AN11`. Incluye nombre, correo, activación, anticipación, hora, minuto y aviso de envío de informe. |
| Matriz Tipo de Evaluación | Cruza asignaturas con evaluaciones y admite `Grupal` o `Individual`. |
| `Hoja 5` | Cuadrícula de resultados de correo que el código sitúa desde `D10`. Registra avisos de tarea pendiente, aviso de envío y confirmación de entrega. |

### Parámetros de configuración

La configuración de esta implementación se define con **constantes de Apps Script**. El script usa **propiedades del proyecto** para conservar estados internos como vinculaciones, entregas y avisos enviados.

| Parámetro | Valor o uso |
| --- | --- |
| `SPREADSHEET_ID` | ID del libro de Google Sheets. |
| `SHEET_NAME` | `Hoja 4` en esta implementación. |
| `PLANTILLA_INFORME_ID` | ID del Google Doc que contiene `[TABLA]`. |
| `CARPETA_DESTINO_ID` | ID de la carpeta de Drive donde se crean las copias de los informes. |
| `REMITENTE_CORREO_ENVIADO` | Dirección que `GmailApp` usa como remitente. Debe estar habilitada para la cuenta que ejecuta el envío. |
| `CONFLICTO_GANA` | `SHEETS` por defecto. |

## Uso y ejemplos

| Si quieres… | Acción |
| --- | --- |
| Vincular un informe nuevo | Selecciona la celda **Informe** y elige **Menú Informes → Crear formato informe (celda seleccionada)**. La URL del documento queda en la celda inferior. |
| Registrar una entrega | Selecciona la celda **Informe**, elige **Menú Informes → Enviado** y adjunta la captura del comprobante. |
| Configurar recordatorios | Completa la fila del integrante en la tabla de recordatorios y activa la notificación correspondiente. |
| Diagnosticar permisos | Elige **Menú Informes → Verificar acceso a documentos**. |
| Reparar formatos y desplegables | Ejecuta `repararFormatoTablas()` desde Apps Script. |

## Estructura del repositorio

| Archivo | Contenido |
| --- | --- |
| `Codigo_Control_Entregas_Semestral_FINAL.txt` | Código fuente para copiar a Google Apps Script. |
| `README.md` | Configuración, arquitectura y guía de uso. |

## Consideraciones importantes

- **Permisos de los informes.** El código configura las copias para que cualquier persona con el enlace pueda editarlas, sujeto a las políticas de Drive de la cuenta. Revisa esa configuración antes de usar el script con documentos reales.
- **Disparadores.** `configurarDisparadores()` instala la sincronización y la revisión de recordatorios con frecuencia de un minuto. Los disparadores se ejecutan con la cuenta que los instala y están sujetos a las cuotas de Apps Script y Gmail.
- **Estructura de la hoja.** Conserva las etiquetas y las posiciones que usa el código al adaptar el libro. El repositorio contiene el script y la documentación. La hoja de cálculo y la plantilla de Docs se preparan por separado.

