/**
 * ============================================================================
 *  SINCRONIZACIÓN BIDIRECCIONAL SHEETS <-> DOCS  (AAA - Hoja 4 + Informes)
 * ============================================================================
 *
 *  QUÉ HACE ESTA VERSIÓN
 *  ----------------------------------------------------------
 *  1) Trabaja sobre "Hoja 4".
 *
 *  2) La etiqueta que el script usa para reconocer cada bloque/tabla es
 *     "Crear formato informe". Esa celda funciona como "botón" a través
 *     del menú "📄 Informes" (ver punto IMPORTANTE más abajo sobre por
 *     qué NO se puede usar "seleccionar la celda" como disparador real).
 *     Al usar el menú, el script:
 *       a) Crea una copia de la PLANTILLA de informe en Drive (si la
 *          celda de abajo todavía no tiene un ID guardado).
 *       b) Configura la copia para que cualquier persona con el enlace
 *          pueda editarla.
 *       c) Guarda la URL COMPLETA del documento creado, en texto plano,
 *          en la celda inmediatamente debajo de "Crear formato informe"
 *          (así el usuario puede hacer clic sobre la celda y abrir el
 *          documento directamente, sin pasos extra).
 *       d) Inserta la tabla correspondiente en el lugar del marcador
 *          [TABLA] dentro de ese documento, y borra el marcador.
 *     Si la celda de abajo YA tiene una URL (o, por compatibilidad con
 *     datos antiguos, un ID en texto plano) guardada, no se crea un
 *     documento nuevo: se reutiliza el existente. En todos los casos en
 *     que el script necesita el ID puro del documento (para abrirlo,
 *     para las claves de hashes/bookmarks, etc.), lo extrae
 *     automáticamente desde ese valor con extraerIdDocumentoDesdeCelda().
 *
 *     NOTA: la celda de abajo funciona como enlace clickeable porque
 *     contiene la URL completa como texto plano (no una fórmula
 *     =HYPERLINK). Sigue siendo un dato de Sheets como cualquier otro.
 *
 *  3) El marcador dentro de los documentos es fijo: [TABLA]. Esto es
 *     correcto porque cada informe es un Google Doc individual (una
 *     copia de la plantilla por bloque/tabla), así que dentro de ese
 *     documento solo existe una tabla y no hace falta numerarla.
 *
 *  4) "Restaurar la tabla" (si alguien la borra sin querer del Doc) sigue
 *     funcionando con la MISMA lógica de anclaje (bookmark): el trigger
 *     de 1 minuto (sincronizarBidireccional) detecta que la tabla
 *     anclada a ese vínculo ya no está, vuelve a buscar el marcador
 *     [TABLA] en el documento y, si el usuario lo volvió a escribir,
 *     inserta la tabla ahí y borra el marcador. No hace falta crear un
 *     documento nuevo ni tocar la celda de ID: el documento ya estaba
 *     asociado y se sigue usando.
 *
 *  Todo lo demás (comparación de hashes, formato de celdas, cálculo de
 *  Avance/Riesgo, notas de estado, diagnóstico de accesos, etc.) se
 *  mantiene igual que en las versiones anteriores.
 *
 *  CONFIGURACIÓN QUE DEBES REVISAR ANTES DE USAR
 *  -----------------------------------------------
 *  - PLANTILLA_INFORME_ID: ID del Google Doc que se usará como plantilla
 *    (debe contener el texto [TABLA] en el lugar donde quieres que se
 *    inserte la tabla). Ya cargado con el ID que compartiste.
 *  - CARPETA_DESTINO_ID: fijo con el ID real de la carpeta donde está la
 *    plantilla. Todas las copias se guardan siempre ahí, sin importar
 *    qué usuario ejecute la función. Si algún día mueves la plantilla
 *    a otra carpeta y quieres que los nuevos informes se guarden en la
 *    carpeta nueva, actualiza este valor con el nuevo ID (o vuelve a
 *    dejarlo en "" para que se recalcule automáticamente).
 *
 *  IMPORTANTE — POR QUÉ NO EXISTE UN "CLIC" REAL SOBRE LA CELDA-BOTÓN
 *  -----------------------------------------------------------------
 *  Se intentó instalar "onSelectionChange" como trigger instalable para
 *  detectar el clic en la celda y crear el documento automáticamente,
 *  pero Google Apps Script NO lo permite: "onSelectionChange" solo
 *  existe como TRIGGER SIMPLE (una función suelta en el código), y los
 *  triggers simples corren en modo restringido, sin autorización para
 *  usar DriveApp/DocumentApp (que es justo lo que se necesita para
 *  crear la copia de la plantilla). Por eso NO se puede convertir la
 *  celda "Crear formato informe" en un botón "de verdad" con clic simple.
 *
 *  La solución soportada y 100% funcional es el MENÚ "📄 Informes"
 *  (se agrega solo al abrir la hoja, gracias a onOpen()): selecciona la
 *  celda "Crear formato informe" y luego usa
 *  Menú → 📄 Informes → "Crear informe (celda seleccionada)".
 *  Ese camino sí corre con autorización completa.
 *
 *  Si más adelante quieres un clic real (sin pasar por el menú), las
 *  dos alternativas soportadas por Google son:
 *   a) Insertar un Dibujo/Imagen sobre la celda (Insertar > Dibujo) y
 *      asignarle la función crearInformeDesdeCeldaActiva (clic derecho
 *      sobre el dibujo > Asignar script). Esto sí es un botón real.
 *   b) Agregar una casilla de verificación (checkbox) junto al texto y
 *      usar un trigger instalable de onEdit para detectar cuando se
 *      marca. Puedo implementarlo si lo prefieres.
 *
 *  DISPARADORES A INSTALAR (una sola vez, desde la cuenta principal)
 *  --------------------------------------------------------------------
 *  Ejecuta manualmente la función  configurarDisparadores()  UNA vez.
 *  Eso instala:
 *    1. sincronizarBidireccional -> cada 1 minuto (sync + restauración)
 *  Además, onOpen() agrega el menú "📄 Informes" (disparador simple,
 *  no requiere instalación) con la opción para crear el informe desde
 *  la celda activa.
 *
 *  SI YA PROBASTE LA VERSIÓN CON ENLACE "📄 Abrir informe"
 *  --------------------------------------------------------------------
 *  Si alguna celda de ID quedó con la fórmula =HYPERLINK(...) de esa
 *  prueba, corre una vez la función limpiarEnlacesInformesAntiguos()
 *  (sección 16) para devolverla a texto plano con el ID.
 * ============================================================================
 */

//========================================================================
// CONFIGURACIÓN GENERAL
//========================================================================

const SPREADSHEET_ID = "TU_ID_DE_HOJA";
const SHEET_NAME = "Hoja 4";

// Si Sheets y Docs cambiaron al mismo tiempo (conflicto), ¿quién gana?
// Valores posibles: "SHEETS" o "DOCS"
const CONFLICTO_GANA = "SHEETS";

// Texto que actúa como "botón" para crear/reutilizar el informe.
const TEXTO_BOTON_CREAR_INFORME = "Informe";

// Marcador dentro del Google Doc donde se inserta la tabla.
const MARCADOR_TABLA = "[TABLA]";

// ID del Google Doc que se usa como plantilla de informe.
const PLANTILLA_INFORME_ID = "TU_ID_DE_PLANTILLA";

// Carpeta de Drive donde se guardan las copias generadas.
// Fijo con el ID real de la carpeta donde está la plantilla, para
// garantizar que TODAS las copias, sin importar qué usuario ejecute la
// función, se guarden siempre en ese mismo lugar.
const CARPETA_DESTINO_ID = "TU_ID_DE_CARPETA";


// ------------------------------------------------------------------
// [FECHA] EN LA PORTADA — mantenido siempre sincronizado con la fecha
// que ya viaja dentro de la tabla (misma fecha, no se toca su lógica).
// ------------------------------------------------------------------
// Texto fijo, tal cual aparece en la plantilla, que antecede al valor
// de la fecha en la portada ("Fecha de entrega:[FECHA]"). Se usa como
// ancla para ubicar SIEMPRE el lugar correcto, sin importar si lo que
// hay después es todavía el marcador "[FECHA]" (primera vez) o una
// fecha ya escrita anteriormente (actualizaciones siguientes).
const ETIQUETA_FECHA_PORTADA = "Fecha de entrega:";

// Marcador original dentro de la plantilla (se mantiene por compatibilidad
// y como respaldo si alguna portada todavía no fue rellenada nunca).
const MARCADOR_FECHA = "[FECHA]";

// Formato exigido para la portada:
//   "Fecha de entrega:" -> Arial 14, negrita.
//   Fecha (el valor)    -> Arial 14, sin negrita.
const FUENTE_PORTADA = "Arial";
const TAMANO_FUENTE_PORTADA = 14;


//========================================================================
// UTILIDAD: extraer el ID del documento desde la celda de Sheets
//========================================================================
// A partir de ahora, la celda guarda la URL COMPLETA del informe (para
// que el usuario pueda hacer clic y abrirlo directamente), en lugar del
// ID en texto plano. Esta función centraliza la extracción del ID desde
// ese texto, para que el resto del código (bookmarks, hashes, apertura
// del documento, etc.) siga trabajando con el ID exactamente igual que
// antes, sin enterarse de que ahora se guarda una URL.
//
// Es compatible además con datos "viejos" que todavía tengan solo el ID
// en texto plano guardado en la celda (no hace falta migrar nada a mano):
// si el texto no tiene forma de URL de Google Docs, se asume que ya es
// el ID y se devuelve tal cual.
function extraerIdDocumentoDesdeCelda(valorCelda) {

  const texto = String(valorCelda || "").trim();

  if (texto === "") {
    return "";
  }

  const coincidencia = texto.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);

  if (coincidencia) {
    return coincidencia[1];
  }

  // No tiene forma de URL: se asume que ya es un ID en texto plano
  // (compatibilidad con celdas creadas por versiones anteriores).
  return texto;

}

// Construye la URL completa de edición de un Google Doc a partir de su ID.
function construirUrlDocumento(documentId) {
  return "https://docs.google.com/document/d/" + documentId + "/edit";
}


//========================================================================
// PUNTO DE ENTRADA — esta es la función que va en el trigger de 1 minuto
//========================================================================

function sincronizarBidireccional() {

  const cuentaEjecutora = Session.getEffectiveUser().getEmail();
  Logger.log("Ejecutando como: " + (cuentaEjecutora || "(no disponible)"));

  // Procesa primero la cola de notificaciones pendientes (ver
  // PREFIJO_COLA_ENVIO). Va en su propio try/catch para que un problema
  // acá nunca impida que el resto de la sincronización siga corriendo.
  try {
    procesarColaEnvios();
  } catch (e) {
    Logger.log("Cola de envíos: error general: " + e);
  }

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName(SHEET_NAME);

  if (!sheet) {
    throw new Error("No existe la hoja: " + SHEET_NAME);
  }

  const vinculos = obtenerVinculos(sheet)
    .filter(v => v.documentId !== ""); // solo procesa los que ya tienen documento creado

  Logger.log("Vínculos encontrados: " + vinculos.length);

  for (const vinculo of vinculos) {
    try {
      procesarVinculo(vinculo);
      marcarEstado(vinculo, "✅ Sincronizado: " + formatearFecha(new Date()));
    } catch (e) {
      const mensaje = "❌ Error: " + e.message;
      Logger.log(
        "ERROR procesando tabla " + vinculo.numeroTabla +
        " (doc " + vinculo.documentId + "): " + e
      );
      marcarEstado(vinculo, mensaje);
    }
  }

  // Recalcula "Días restantes" y "Estado Riesgo" para TODAS las tablas,
  // SIEMPRE, en cada ejecución de este trigger de 1 minuto — sin
  // depender de que se haya detectado un cambio de hash Sheets/Docs
  // arriba. Va en un try/catch propio para que un problema acá nunca
  // interrumpa el resto de sincronizarBidireccional().
  try {
    actualizarDiasRestantesYRiesgoTodasLasTablas();
  } catch (e) {
    Logger.log("Días restantes: error general: " + e);
  }

}

function formatearFecha(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM HH:mm:ss");
}

// Fecha/hora de envío del correo de notificación, con formato completo
// (incluye año) para que quede claro en el cuerpo del correo.
function formatearFechaEnvioCorreo(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
}

// Solo la fecha (sin hora), usada para mostrar la fecha de entrega de
// la evaluación (celda "Fecha Entrega:" de cada tabla) en el correo.
function formatearFechaSolo(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM/yyyy");
}


//========================================================================
// 1) ESCANEAR LA HOJA Y ARMAR LA LISTA DE VÍNCULOS (Sheets <-> Docs)
//========================================================================
//  Para cada celda con el texto "Crear formato informe" se arma un
//  vínculo con:
//    - celdaBoton : la celda "Crear formato informe" misma (para
//                    detectar el clic / selección).
//    - celdaId    : la celda inmediatamente debajo, donde se guarda o
//                    ya está guardado el ID del Google Doc.
//    - rango      : el rango de datos de esa tabla en Sheets (se lee de
//                    la celda "Rango:A1:B2" ubicada una fila arriba).
//    - titulo/numeroTabla: se leen de la celda "Tabla N" ubicada dos
//                    filas arriba y una columna a la izquierda.
//
//  IMPORTANTE: a diferencia de la v2, aquí SÍ se incluyen los vínculos
//  cuyo documentId todavía está vacío (documento aún no creado). Esos
//  vínculos quedan disponibles para el flujo de creación por botón,
//  pero se excluyen del bucle de sincronización hasta que tengan ID
//  (ver filtro en sincronizarBidireccional).
//========================================================================

function obtenerVinculos(sheet) {

  const rangoCompleto = sheet.getDataRange();
  const datos = rangoCompleto.getDisplayValues();
  const vinculos = [];

  for (let fila = 0; fila < datos.length; fila++) {

    for (let col = 0; col < datos[fila].length; col++) {

      if (String(datos[fila][col]).trim() !== TEXTO_BOTON_CREAR_INFORME) {
        continue;
      }

      const valorCeldaId = String(datos[fila + 1][col]).trim();
      const documentId = extraerIdDocumentoDesdeCelda(valorCeldaId);
      const textoRango = String(datos[fila - 1][col]).trim();

      let rango = "";
      const coincidenciaRango =
        textoRango.match(/Rango\s*:\s*([A-Z]+\d+:[A-Z]+\d+)/i);

      if (coincidenciaRango) {
        rango = coincidenciaRango[1];
      }

      if (rango === "") {
        Logger.log("Bloque ignorado por falta de Rango (fila " + (fila + 1) + ", col " + (col + 1) + ").");
        continue;
      }

      // --- Ubicar a qué bloque de columnas pertenece este botón --------
      // ANTES este código asumía offsets FIJOS respecto de la columna
      // del botón (col-1, col-2), lo que solo es correcto en los
      // bloques de 3 integrantes (J, P, V, AB). En el bloque de 4
      // integrantes (Innovación, columnas C:F) el botón sigue estando
      // en la última columna del bloque, pero "Tabla N", "Eva_N" y la
      // asignatura quedan UNA columna más a la izquierda de lo que
      // col-1/col-2 asumían, así que ese bloque nunca lograba obtener
      // el número de tabla y el vínculo se descartaba por completo
      // (esto era la causa de que "Crear formato informe" no funcionara
      // en las tablas de 4 integrantes de Innovación).
      // Ahora se usa BLOQUES_COLUMNAS_TABLAS para encontrar el bloque
      // real (por su colIzquierda + ancho) y calcular las columnas a
      // partir de colIzquierda, así funciona igual con ancho 3 o 4.
      const colBoton1 = col + 1; // columna del botón, 1-indexada
      const bloqueActual = BLOQUES_COLUMNAS_TABLAS.find(function (b) {
        return (b.colIzquierda + b.ancho - 1) === colBoton1;
      });

      if (!bloqueActual) {
        Logger.log(
          "Botón \"" + TEXTO_BOTON_CREAR_INFORME + "\" en fila " + (fila + 1) +
          ", columna " + colBoton1 + " no coincide con ningún bloque de " +
          "BLOQUES_COLUMNAS_TABLAS. Bloque ignorado."
        );
        continue;
      }

      const colIzquierda0 = bloqueActual.colIzquierda - 1; // 0-indexada
      const colMedio0 = colIzquierda0 + 1; // 0-indexada: "Tabla N" y asignatura

      const titulo = String(datos[fila - 2][colMedio0]).trim();
      const numero = titulo.match(/(\d+)/);

      if (!numero) {
        Logger.log("No pude obtener el número desde: " + titulo);
        continue;
      }

      // Celda "Crear formato informe" (botón).
      const celdaBoton = sheet.getRange(fila + 1, col + 1);

      // Celda donde está / irá el ID del documento (texto plano).
      const celdaId = sheet.getRange(fila + 2, col + 1);

      // Nombre personalizado del informe: se arma a partir de dos celdas
      // que están en la MISMA fila que "Rango:..." (fila - 1):
      //   - la columna izquierda del bloque (colIzquierda0): algo como
      //     "Eva_1 - 15% " -> de ahí se extrae solo "Eva_1".
      //   - la columna del medio del bloque (colMedio0): el nombre
      //     de la asignatura, ej. "Evaluación_de_Proyectos".
      // Resultado final: "Eva_1_Evaluación_de_Proyectos".
      // Si por algún motivo no se puede armar (celdas vacías o con un
      // formato distinto), se usa como respaldo el nombre anterior
      // ("Informe - Tabla N") para no romper la creación del documento.
      const textoEva = String(datos[fila - 1][colIzquierda0] || "").trim();
      const asignatura = String(datos[fila - 1][colMedio0] || "").trim();

      const coincidenciaEva = textoEva.match(/Eva_\d+/i);
      const etiquetaEva = coincidenciaEva ? coincidenciaEva[0] : "";

      let nombrePersonalizado = "";
      if (etiquetaEva && asignatura) {
        nombrePersonalizado = etiquetaEva + "_" + asignatura;
      } else {
        nombrePersonalizado = "Informe - " + titulo;
        Logger.log(
          "Tabla " + numero[1] + ": no se pudo armar el nombre personalizado " +
          "(Eva=\"" + textoEva + "\", Asignatura=\"" + asignatura + "\"). " +
          "Se usará de respaldo: \"" + nombrePersonalizado + "\"."
        );
      }

      // Encabezado compartido (Asignatura / Sección / Nombre del docente):
      // vive en una celda combinada arriba de TODAS las tablas apiladas
      // de esa columna (ej. C2:E4 sirve para Tabla 1, 5, 9 y 13 por
      // igual), en la MISMA columna que "Eva_N" (colIzquierda0, ya
      // calculado más arriba a partir del bloque real). Se busca
      // escaneando hacia arriba desde el botón hasta encontrar la celda
      // que contiene "Asignatura:", sin asumir una fila fija, así sigue
      // funcionando aunque cambie el alto de las filas de arriba.
      const colEncabezado = colIzquierda0;
      let textoEncabezado = "";

      if (colEncabezado >= 0) {
        for (let f = 0; f < fila; f++) {
          const posible = String(datos[f][colEncabezado] || "");
          if (posible.indexOf("Asignatura:") !== -1) {
            textoEncabezado = posible;
            break;
          }
        }
      }

      const encabezado = parsearEncabezado(textoEncabezado);

      if (!textoEncabezado) {
        Logger.log(
          "Tabla " + numero[1] + ": no encontré la celda de encabezado " +
          "(\"Asignatura: ...\") por encima del botón en la columna " +
          "correspondiente. [NOMBREASIGNATURA]/[SECCION]/[NOMBREDOCENTE] " +
          "quedarán vacíos para esta tabla."
        );
      }

      // Fecha de entrega: a diferencia del encabezado, ESTA sí es propia
      // de cada tabla individual (cada bloque tiene su propia fila
      // "Fecha Entrega:" con su valor debajo). Está siempre 2 filas
      // debajo del botón y 3 filas debajo, respectivamente, en la misma
      // columna que "Eva_N" (col - 2).
      const filaFecha = fila + 3;
      const fechaEntrega =
        (colEncabezado >= 0 && filaFecha < datos.length)
          ? String(datos[filaFecha][colEncabezado] || "").trim()
          : "";

      // Referencia directa a la celda de la fecha (misma posición que
      // fechaEntrega, pero como Range en vez de texto). Esta fecha ya
      // forma parte del rango de la tabla que se sincroniza en ambos
      // sentidos (Sheets <-> Docs); guardamos la celda para, DESPUÉS de
      // cada sincronización, poder releer el valor final ya resuelto
      // (gane Sheets o gane Docs) y reflejarlo también en el marcador
      // [FECHA] de la portada. No se cambia con esto cómo se sincroniza
      // la fecha dentro de la tabla, sólo se la vuelve a leer una vez
      // resuelta.
      const celdaFecha =
        (colEncabezado >= 0 && filaFecha < datos.length)
          ? sheet.getRange(filaFecha + 1, colEncabezado + 1)
          : null;

      if (!fechaEntrega) {
        Logger.log(
          "Tabla " + numero[1] + ": no encontré la fecha de entrega en la " +
          "posición esperada. [FECHA] quedará vacío para esta tabla."
        );
      }

      vinculos.push({
        sheet: sheet,
        rango: rango,
        rangoSheet: sheet.getRange(rango),
        filaTitulo: fila - 1,
        columnaAsignatura: colIzquierda0 + 1,
        anchoTabla: bloqueActual.ancho,
        textoEva: textoEva,
        asignaturaDeLaTabla: asignatura,
        documentId: documentId,
        numeroTabla: numero[1],
        titulo: titulo,
        nombrePersonalizado: nombrePersonalizado,
        encabezado: encabezado,
        fechaEntrega: fechaEntrega,
        celdaFecha: celdaFecha,
        celdaBoton: celdaBoton,
        celdaId: celdaId
      });

    }

  }

  return vinculos;

}

// Parsea el texto combinado de la celda de encabezado, con el formato:
//   "Asignatura: Evaluación_de_Proyectos
//    Sección:2026/O ATEP01/V-IINF-N7-P1-C2(F)/V Santiago Sur IEI
//    Nombre del docente:Claudio Marcelo Alarcon Diaz"
// y devuelve { asignatura, seccion, docente } con cada valor ya limpio
// (sin la etiqueta ni espacios de sobra). Si alguna etiqueta no aparece,
// esa propiedad queda como cadena vacía.
function parsearEncabezado(texto) {

  const resultado = { asignatura: "", seccion: "", docente: "" };

  if (!texto) {
    return resultado;
  }

  const coincidenciaAsignatura = texto.match(/Asignatura\s*:\s*([^\n\r]*)/i);
  if (coincidenciaAsignatura) {
    resultado.asignatura = coincidenciaAsignatura[1].trim();
  }

  const coincidenciaSeccion = texto.match(/Secci[oó]n\s*:\s*([^\n\r]*)/i);
  if (coincidenciaSeccion) {
    resultado.seccion = coincidenciaSeccion[1].trim();
  }

  const coincidenciaDocente = texto.match(/Nombre del docente\s*:\s*([^\n\r]*)/i);
  if (coincidenciaDocente) {
    resultado.docente = coincidenciaDocente[1].trim();
  }

  return resultado;

}

function marcarEstado(vinculo, mensaje) {
  try {
    const props = PropertiesService.getScriptProperties();
    const clave = claveIndicadoresIndividuales(vinculo);
    const guardado = props.getProperty(clave);
    if (guardado) {
      const indicadores = JSON.parse(guardado);
      indicadores.nota = mensaje;
      props.setProperty(clave, JSON.stringify(indicadores));
    } else {
      vinculo.celdaId.setNote(mensaje);
    }
  } catch (e) {
    Logger.log("No se pudo escribir la nota de estado: " + e);
  }
}


//========================================================================
// 2) PROCESAR UN VÍNCULO: comparar hashes y decidir la dirección
//========================================================================

function procesarVinculo(vinculo) {

  const doc = abrirDocumentoSeguro(vinculo);

  try {

    const props = PropertiesService.getScriptProperties();
    const keySheets = "HASH_SHEETS::" + vinculo.documentId + "::" + vinculo.numeroTabla;
    const keyDocs = "HASH_DOCS::" + vinculo.documentId + "::" + vinculo.numeroTabla;

    // --- Estado actual de Sheets ---
    const estadoSheets = leerEstadoSheets(vinculo.rangoSheet);
    const hashSheetsActual = calcularHash(estadoSheets);

    // --- Estado actual de Docs (SOLO la tabla anclada a este vínculo) ---
    const tablaVinculada = localizarTablaVinculada(doc, vinculo);
    const tablaDocsExiste = tablaVinculada !== null;
    const estadoDocs = tablaDocsExiste
      ? leerEstadoDocs(tablaVinculada)
      : null;
    const hashDocsActual = estadoDocs ? calcularHash(estadoDocs) : null;

    const baselineSheets = props.getProperty(keySheets);
    const baselineDocs = props.getProperty(keyDocs);

    //----------------------------------------------------------------
    // CASO A: todavía no existe LA TABLA DE ESTE VÍNCULO en el Doc
    // (puede ser la primera vez, o porque alguien la borró y volvió a
    // escribir el marcador [TABLA] para "restaurarla"). Se inserta
    // desde Sheets buscando el marcador [TABLA].
    //----------------------------------------------------------------
    if (!tablaDocsExiste) {

      Logger.log("Tabla " + vinculo.numeroTabla + ": (re)insertando tabla (Sheets → Docs).");
      sincronizarBloqueSheetsADocs(vinculo, doc);
      guardarBaseline(vinculo, doc, props, keySheets, keyDocs);
      actualizarFechaPortadaSiCambio(vinculo, doc, props);
      return;

    }

    //----------------------------------------------------------------
    // CASO B: el Doc ya tiene la tabla anclada pero nunca guardamos
    // baseline (por ejemplo, se corrió reiniciarBaseline()). No forzamos
    // ninguna dirección para no pisar nada: sólo dejamos guardado el
    // estado actual como punto de partida.
    //----------------------------------------------------------------
    if (baselineSheets === null || baselineDocs === null) {

      Logger.log(
        "Tabla " + vinculo.numeroTabla +
        ": no hay baseline previo, se guarda el estado actual sin sincronizar."
      );

      props.setProperty(keySheets, hashSheetsActual);
      props.setProperty(keyDocs, hashDocsActual);
      actualizarFechaPortadaSiCambio(vinculo, doc, props);
      return;

    }

    //----------------------------------------------------------------
    // CASO C: comparar contra el baseline para saber quién cambió
    //----------------------------------------------------------------
    const sheetsCambio = hashSheetsActual !== baselineSheets;
    const docsCambio = hashDocsActual !== baselineDocs;

    if (!sheetsCambio && !docsCambio) {
      Logger.log("Tabla " + vinculo.numeroTabla + ": sin cambios.");
      return;
    }

    if (sheetsCambio && docsCambio) {

      Logger.log(
        "Tabla " + vinculo.numeroTabla +
        ": CONFLICTO (cambiaron los dos lados). Gana " + CONFLICTO_GANA + "."
      );

      if (CONFLICTO_GANA === "DOCS") {
        sincronizarBloqueDocsASheets(vinculo, doc, estadoDocs);
      } else {
        sincronizarBloqueSheetsADocs(vinculo, doc);
      }

    }
    else if (sheetsCambio) {

      Logger.log("Tabla " + vinculo.numeroTabla + ": cambió Sheets -> Sheets → Docs.");
      sincronizarBloqueSheetsADocs(vinculo, doc);

    }
    else if (docsCambio) {

      Logger.log("Tabla " + vinculo.numeroTabla + ": cambió Docs -> Docs → Sheets.");
      sincronizarBloqueDocsASheets(vinculo, doc, estadoDocs);

    }

    guardarBaseline(vinculo, doc, props, keySheets, keyDocs);
    actualizarFechaPortadaSiCambio(vinculo, doc, props);

  } finally {
    doc.saveAndClose();
  }

}

//========================================================================
// 2-BIS) MANTENER [FECHA] DE LA PORTADA SIEMPRE IGUAL A LA FECHA
//        YA SINCRONIZADA DENTRO DE LA TABLA
//========================================================================
//  No cambia en nada cómo se sincroniza la fecha dentro de la tabla (eso
//  sigue viajando como una celda más del rango, con la MISMA lógica de
//  siempre). Lo único que hace esta sección es, después de cada
//  ejecución del trigger de 1 minuto y ya con la tabla resuelta (haya
//  ganado Sheets o haya ganado Docs), releer esa misma celda de fecha
//  -ya actualizada- y reflejar su valor también en la portada,
//  respetando siempre el último cambio real, venga de donde venga.
//========================================================================

// Compara la fecha final (ya sincronizada) contra la última que se
// escribió en la portada. Si cambió (o es la primera vez), actualiza la
// portada; si no cambió, no toca el documento.
function actualizarFechaPortadaSiCambio(vinculo, doc, props) {

  if (!vinculo.celdaFecha) {
    return; // esta tabla no tiene una celda de fecha reconocible
  }

  const fechaActual = String(vinculo.celdaFecha.getDisplayValue() || "").trim();
  const keyFechaPortada = "FECHA_PORTADA::" + vinculo.documentId;
  const fechaPrevia = props.getProperty(keyFechaPortada);

  if (fechaPrevia === fechaActual) {
    return; // sin cambios respecto de la última vez: no se toca la portada
  }

  try {

    actualizarFechaPortadaEnBody(doc.getBody(), fechaActual);
    props.setProperty(keyFechaPortada, fechaActual);

    Logger.log(
      "Tabla " + vinculo.numeroTabla +
      ": [FECHA] de la portada actualizada a \"" + fechaActual + "\"."
    );

  } catch (e) {
    Logger.log(
      "Tabla " + vinculo.numeroTabla +
      ": no se pudo actualizar [FECHA] en la portada: " + e
    );
  }

}

// Ubica, dentro del body del documento, el párrafo que contiene la
// etiqueta fija "Fecha de entrega:" y reemplaza TODO lo que venga
// después de esa etiqueta (ya sea el marcador "[FECHA]" la primera vez,
// o una fecha anterior en las siguientes) por el nuevo valor, aplicando
// siempre el formato exigido:
//   - "Fecha de entrega:" -> Arial 14, negrita.
//   - Fecha (el valor)    -> Arial 14, sin negrita.
// Al ubicar por la etiqueta (y no por el marcador [FECHA]) esta función
// funciona igual la primera vez que en todas las siguientes, sin
// depender de que el marcador siga existiendo.
function actualizarFechaPortadaEnBody(body, nuevaFecha) {

  const encontrado = body.findText(ETIQUETA_FECHA_PORTADA);

  if (!encontrado) {
    Logger.log(
      "No se encontró la etiqueta \"" + ETIQUETA_FECHA_PORTADA +
      "\" en la portada; no se pudo actualizar " + MARCADOR_FECHA + "."
    );
    return;
  }

  let contenedor = encontrado.getElement().getParent();

  // Sube hasta el párrafo (o elemento de lista) que contiene el texto
  // completo, por si el elemento encontrado viniera anidado más adentro.
  while (
    contenedor &&
    contenedor.getType &&
    contenedor.getType() !== DocumentApp.ElementType.PARAGRAPH &&
    contenedor.getType() !== DocumentApp.ElementType.LIST_ITEM
  ) {
    contenedor = contenedor.getParent();
  }

  if (!contenedor) {
    Logger.log("No se pudo ubicar el párrafo de \"" + ETIQUETA_FECHA_PORTADA + "\".");
    return;
  }

  const textoCompleto = contenedor.getText();
  const posEtiqueta = textoCompleto.indexOf(ETIQUETA_FECHA_PORTADA);

  if (posEtiqueta === -1) {
    Logger.log("No se pudo ubicar el texto exacto de la etiqueta dentro del párrafo.");
    return;
  }

  const inicioValor = posEtiqueta + ETIQUETA_FECHA_PORTADA.length;
  const finValorActual = textoCompleto.length - 1; // índice inclusivo del último carácter
  const rangoTexto = contenedor.editAsText();

  // Borra lo que haya después de la etiqueta (marcador o fecha anterior).
  if (finValorActual >= inicioValor) {
    rangoTexto.deleteText(inicioValor, finValorActual);
  }

  const valorFinal = String(nuevaFecha || "");

  if (valorFinal.length > 0) {
    rangoTexto.insertText(inicioValor, valorFinal);
  }

  // --- Formato exigido, forzado siempre (sin depender de cómo haya
  //     quedado el formato en la plantilla o en ejecuciones anteriores) ---
  const finEtiqueta = posEtiqueta + ETIQUETA_FECHA_PORTADA.length - 1;

  // "Fecha de entrega:" -> Arial 14, negrita.
  rangoTexto.setFontFamily(posEtiqueta, finEtiqueta, FUENTE_PORTADA);
  rangoTexto.setFontSize(posEtiqueta, finEtiqueta, TAMANO_FUENTE_PORTADA);
  rangoTexto.setBold(posEtiqueta, finEtiqueta, true);

  // Fecha (el valor) -> Arial 14, sin negrita.
  if (valorFinal.length > 0) {
    const finValorNuevo = inicioValor + valorFinal.length - 1;
    rangoTexto.setFontFamily(inicioValor, finValorNuevo, FUENTE_PORTADA);
    rangoTexto.setFontSize(inicioValor, finValorNuevo, TAMANO_FUENTE_PORTADA);
    rangoTexto.setBold(inicioValor, finValorNuevo, false);
  }

}

// Vuelve a leer el estado final (ya sincronizado) de ambos lados y lo
// guarda como nuevo "punto de partida" para la próxima comparación.
function guardarBaseline(vinculo, doc, props, keySheets, keyDocs) {

  const estadoSheetsFinal = leerEstadoSheets(vinculo.rangoSheet);

  const tablaVinculada = localizarTablaVinculada(doc, vinculo);
  const estadoDocsFinal = tablaVinculada
    ? leerEstadoDocs(tablaVinculada)
    : { valores: [], fondos: [] };

  props.setProperty(keySheets, calcularHash(estadoSheetsFinal));
  props.setProperty(keyDocs, calcularHash(estadoDocsFinal));

}


//========================================================================
// 3) ACCESO SEGURO AL DOCUMENTO (diagnóstico claro de permisos/ID)
//========================================================================

function abrirDocumentoSeguro(vinculo) {

  try {
    return DocumentApp.openById(vinculo.documentId);
  } catch (e) {

    const cuentaEjecutora = Session.getEffectiveUser().getEmail() || "(cuenta del trigger)";

    throw new Error(
      "No se pudo abrir el documento (ID: " + vinculo.documentId + "). " +
      "Verifica que: 1) el ID sea correcto, 2) el documento sea un Google Doc " +
      "(no un Word subido sin convertir), y 3) esté compartido con permisos de " +
      "Editor para la cuenta que ejecuta el script (" + cuentaEjecutora + "). " +
      "Detalle técnico: " + e.message
    );

  }

}


//========================================================================
// 4) LOCALIZAR / LEER LA TABLA VINCULADA A ESTE MARCADOR (ancla = Bookmark)
//========================================================================

function obtenerClaveBookmark(vinculo) {
  return "BOOKMARK::" + vinculo.documentId + "::" + vinculo.numeroTabla;
}

// Encuentra la tabla que pertenece específicamente a este vínculo
// (documentId + numeroTabla), sin importar cuántas otras tablas tenga
// el documento. Devuelve null si todavía no fue insertada o si el
// bookmark fue borrado (por ejemplo, alguien borró la tabla a mano).
function localizarTablaVinculada(doc, vinculo) {

  const props = PropertiesService.getScriptProperties();
  const clave = obtenerClaveBookmark(vinculo);
  const bookmarkId = props.getProperty(clave);

  if (!bookmarkId) {
    return null;
  }

  const bookmarks = doc.getBookmarks();
  const bookmark = bookmarks.filter(b => b.getId() === bookmarkId)[0];

  if (!bookmark) {
    Logger.log("Tabla " + vinculo.numeroTabla + ": el bookmark ya no existe (¿se borró la tabla?). Se re-creará.");
    props.deleteProperty(clave);
    return null;
  }

  const body = doc.getBody();
  const elementoAncla = subirHastaHijoDelBody(body, bookmark.getPosition().getElement());

  if (!elementoAncla) {
    props.deleteProperty(clave);
    return null;
  }

  const indiceAncla = body.getChildIndex(elementoAncla);
  const siguiente = (indiceAncla + 1) < body.getNumChildren()
    ? body.getChild(indiceAncla + 1)
    : null;

  if (siguiente && siguiente.getType() === DocumentApp.ElementType.TABLE) {
    return siguiente.asTable();
  }

  Logger.log("Tabla " + vinculo.numeroTabla + ": el bookmark existe pero no hay tabla justo después (¿se movió?). Se re-creará.");
  props.deleteProperty(clave);
  return null;

}

// Sube desde cualquier elemento anidado hasta encontrar el ancestro que
// es hijo directo del body (necesario porque los bookmarks a veces
// apuntan a un elemento de texto dentro del párrafo, no al párrafo).
function subirHastaHijoDelBody(body, elemento) {

  let actual = elemento;

  while (actual) {
    try {
      body.getChildIndex(actual);
      return actual;
    } catch (e) {
      actual = actual.getParent ? actual.getParent() : null;
    }
  }

  return null;

}

// Lee texto + color de fondo de cada celda de la tabla ya localizada.
function leerEstadoDocs(tabla) {

  const valores = [];
  const fondos = [];

  for (let i = 0; i < tabla.getNumRows(); i++) {

    const filaValores = [];
    const filaFondos = [];

    for (let j = 0; j < tabla.getRow(i).getNumCells(); j++) {

      const celda = tabla.getCell(i, j);

      filaValores.push(celda.getText());

      const fondo = celda.getBackgroundColor();
      filaFondos.push(
        fondo ? String(fondo).toLowerCase() : "#ffffff"
      );

    }

    valores.push(filaValores);
    fondos.push(filaFondos);

  }

  return { valores: valores, fondos: fondos };

}


//========================================================================
// 5) LECTURA DE ESTADO — Sheets
//========================================================================

function leerEstadoSheets(rangoSheet) {

  return {
    valores: rangoSheet.getDisplayValues(),
    fondos: rangoSheet.getBackgrounds().map(
      fila => fila.map(c => String(c).toLowerCase())
    )
  };

}


//========================================================================
// 6) DIRECCIÓN: SHEETS → DOCS
//========================================================================

function sincronizarBloqueSheetsADocs(vinculo, doc) {

  const rangoSheet = vinculo.rangoSheet;

  const data = rangoSheet.getDisplayValues();
  const fondos = rangoSheet.getBackgrounds();

  // Calcula Avance Individual / General y Estado de Riesgo, y los
  // escribe directamente en la hoja (misma lógica que la versión original).
  actualizarAvanceYRiesgo(rangoSheet, data, fondos, vinculo);

  // Como actualizarAvanceYRiesgo pudo modificar celdas (avance %, riesgo),
  // releemos todo antes de escribir en el Doc.
  const dataFinal = rangoSheet.getDisplayValues();
  const fondosFinal = rangoSheet.getBackgrounds();
  const coloresFinal = rangoSheet.getFontColors();
  const pesosFinal = rangoSheet.getFontWeights();
  const cursivasFinal = rangoSheet.getFontStyles();
  const tamanosFinal = rangoSheet.getFontSizes();
  const fuentesFinal = rangoSheet.getFontFamilies();
  const alineacionesFinal = rangoSheet.getHorizontalAlignments();

  escribirTablaEnDocumento(
    doc,
    vinculo,
    dataFinal,
    fondosFinal,
    coloresFinal,
    pesosFinal,
    cursivasFinal,
    tamanosFinal,
    fuentesFinal,
    alineacionesFinal
  );

}


//========================================================================
// 7) DIRECCIÓN: DOCS → SHEETS
//========================================================================

function sincronizarBloqueDocsASheets(vinculo, doc, estadoDocs) {

  const rangoSheet = vinculo.rangoSheet;

  const filasSheet = rangoSheet.getNumRows();
  const colsSheet = rangoSheet.getNumColumns();

  const filasDocs = estadoDocs.valores.length;
  const colsDocs = filasDocs > 0 ? estadoDocs.valores[0].length : 0;

  if (filasDocs !== filasSheet || colsDocs !== colsSheet) {

    Logger.log(
      "Tabla " + vinculo.numeroTabla +
      ": la tabla del Doc no tiene el mismo tamaño que el rango de Sheets (" +
      filasDocs + "x" + colsDocs + " vs " + filasSheet + "x" + colsSheet +
      "). No se puede sincronizar Docs → Sheets automáticamente."
    );
    return;

  }

  // Nota: desde Docs sólo podemos traer de vuelta texto y color de fondo.
  // Negrita / cursiva / fuente / tamaño / alineación no se leen de Docs
  // en esta versión (se conservan tal como estén en la hoja).
  rangoSheet.setValues(estadoDocs.valores);
  rangoSheet.setBackgrounds(estadoDocs.fondos);

  // Recalcular Avance/Riesgo en Sheets (fuente de verdad de estos cálculos)
  actualizarAvanceYRiesgo(rangoSheet, estadoDocs.valores, estadoDocs.fondos, vinculo);

  // Y empujar el resultado final (con avance/riesgo ya recalculados) de
  // vuelta al Doc, para que ambos lados queden consistentes.
  const dataFinal = rangoSheet.getDisplayValues();
  const fondosFinal = rangoSheet.getBackgrounds();
  const coloresFinal = rangoSheet.getFontColors();
  const pesosFinal = rangoSheet.getFontWeights();
  const cursivasFinal = rangoSheet.getFontStyles();
  const tamanosFinal = rangoSheet.getFontSizes();
  const fuentesFinal = rangoSheet.getFontFamilies();
  const alineacionesFinal = rangoSheet.getHorizontalAlignments();

  escribirTablaEnDocumento(
    doc,
    vinculo,
    dataFinal,
    fondosFinal,
    coloresFinal,
    pesosFinal,
    cursivasFinal,
    tamanosFinal,
    fuentesFinal,
    alineacionesFinal
  );

}


//========================================================================
// 8) CÁLCULO DE AVANCE INDIVIDUAL / GENERAL Y ESTADO DE RIESGO
//    (misma lógica de la versión original, ahora reutilizable)
//========================================================================

function actualizarAvanceYRiesgo(rangoSheet, valores, fondos, vinculo) {

  // Si la tabla ya fue marcada como "Enviado" (estado interno Inactiva,
  // ver iniciarFlujoEnviado()/guardarComprobanteYEnviar()), Avance General
  // y Avance Individual dejan de recalcularse y quedan congelados tal
  // como estaban en el momento del envío (igual que ya se hacía con el
  // Estado de Riesgo). Esto es necesario porque aplicarEscalaDeGrisesATabla()
  // convierte los fondos de la tabla a escala de grises, y el cálculo de
  // abajo depende de comparar el color EXACTO de fondo (#ffffff = completado,
  // rojos = pendiente); una vez en escala de grises esos colores ya no
  // coinciden con ninguno de los dos, así que si se siguiera recalculando,
  // el Avance General subiría artificialmente hacia el 100% (los pendientes
  // dejan de contarse) mientras el Avance Individual de columnas sin
  // ninguna celda blanca caería a 0%. Vuelve a recalcularse con normalidad
  // sólo cuando se revierte la entrega (ver revertirEntregaSiSeEliminaElEnlace()).
  // Además de las tablas ya "Enviado" (Inactiva), también se congelan
  // (dejan de recalcularse) las tablas cuyo Tipo de Evaluación en la
  // matriz de Hoja 4 es "Individual": para esas, el Avance General y el
  // Avance Individual quedan fijos en el valor que ya tenían, sin
  // importar los ✓/✕ que se sigan marcando. Ver esTablaDeEvaluacionIndividual().
  const tablaYaEnviada = vinculo && (obtenerEstadoTabla(vinculo) === "Inactiva" || esTablaDeEvaluacionIndividual(vinculo));

  if (!tablaYaEnviada) {

  //------------------------------------------------
  // Avance General (recorriendo todas las columnas con "Avance Individual:")
  //------------------------------------------------

  let pendientesTotal = 0;
  let completadasTotal = 0;

  for (let j = 0; j < valores[0].length; j++) {

    for (let i = 0; i < valores.length; i++) {

      if (String(valores[i][j]).trim() === "Avance Individual:") {

        for (let k = i + 2; k < valores.length; k++) {

          const texto = String(valores[k][j]).trim();
          if (texto === "") continue;

          const color = String(fondos[k][j]).toLowerCase();

          if (color === "#ffffff") {
            completadasTotal++;
          } else if (
            color === "#ea9999" ||
            color === "#f4cccc" ||
            color === "#ff0000" ||
            color === "#ff6666"
          ) {
            pendientesTotal++;
          }

        }

      }

    }

  }

  const total = completadasTotal + pendientesTotal;
  const avance = total === 0 ? 0 : completadasTotal / total;

  Logger.log("Avance general: " + (avance * 100).toFixed(2) + "%");

  for (let i = 0; i < valores.length; i++) {
    for (let j = 0; j < valores[i].length; j++) {
      if (valores[i][j] === "Avance General:") {
        rangoSheet
          .getCell(i + 2, j + 1)
          .setValue(avance)
          .setNumberFormat("0%");
      }
    }
  }

  //------------------------------------------------
  // Avance Individual (por columna)
  //------------------------------------------------

  for (let j = 0; j < valores[0].length; j++) {

    for (let i = 0; i < valores.length; i++) {

      if (String(valores[i][j]).trim() === "Avance Individual:") {

        let pendientes = 0;
        let completadas = 0;

        for (let k = i + 2; k < valores.length; k++) {

          const texto = String(valores[k][j]).trim();
          if (texto === "") continue;

          const color = String(fondos[k][j]).toLowerCase();

          if (color === "#ffffff") {
            completadas++;
          } else if (
            color === "#ea9999" ||
            color === "#f4cccc" ||
            color === "#ff0000" ||
            color === "#ff6666"
          ) {
            pendientes++;
          }

        }

        const totalCol = completadas + pendientes;
        const avanceIndividual = totalCol === 0 ? 0 : completadas / totalCol;

        rangoSheet
          .getCell(i + 2, j + 1)
          .setValue(avanceIndividual)
          .setNumberFormat("0%");

        Logger.log(
          "Columna " + (j + 1) + " -> " + (avanceIndividual * 100).toFixed(2) + "%"
        );

        break;

      }

    }

  }

  } // fin if (!tablaYaEnviada) — Avance General / Individual

  // NOTA: "Días restantes" y "Estado Riesgo" YA NO se calculan aquí.
  // Antes este bloque leía "Días restantes" como un número estático
  // guardado en la celda (no lo calculaba desde "Fecha Entrega"), y
  // además hacía referencia a la variable "avance" fuera del bloque
  // donde estaba declarada (dentro de "if (!tablaYaEnviada) {...}"),
  // lo que producía un ReferenceError cada vez que el riesgo debía
  // evaluarse como Medio o Alto (es decir, justo en los casos que más
  // importan). Ese error interrumpía procesarVinculo() antes de guardar
  // el baseline, por lo que la tabla quedaba "trabada" reintentando y
  // fallando en cada ciclo de 1 minuto.
  //
  // Ahora ambos se recalculan en actualizarDiasRestantesYRiesgoDeTabla(),
  // que SIEMPRE calcula "Días restantes" en vivo a partir de la fecha
  // real en "Fecha Entrega" (no de un número guardado), y que se llama
  // para TODAS las tablas en cada ejecución del trigger de 1 minuto
  // (ver el llamado a actualizarDiasRestantesYRiesgoTodasLasTablas()
  // al final de sincronizarBidireccional()), sin depender de que haya
  // cambios de hash entre Sheets y Docs. Así, un cambio en la fecha de
  // entrega (o simplemente el paso de un día completo) se refleja en
  // menos de un minuto.

}

//========================================================================
// DÍAS RESTANTES + ESTADO DE RIESGO — RECÁLCULO EN VIVO, CADA 1 MINUTO
//========================================================================
// A diferencia de la versión anterior, "Días restantes" ya NO se lee
// como un número estático guardado en la celda: se calcula SIEMPRE a
// partir de la fecha real que hay en "Fecha Entrega:" (comparada contra
// HOY), usando la misma diferenciaEnDias() que ya usa el sistema de
// recordatorios. El resultado se escribe de vuelta en la celda "Días
// restantes:" y el "Estado Riesgo" se recalcula con ese valor fresco.
//
// Se llama para TODAS las tablas (con documento) en cada ejecución del
// trigger de 1 minuto de sincronizarBidireccional(), SIN depender de
// que haya un cambio de hash entre Sheets y Docs. Esto cubre los dos
// casos que antes no se reflejaban rápido:
//   1) Alguien edita "Fecha Entrega" -> se recalcula en el minuto
//      siguiente (antes, además, el cálculo real fallaba por el bug
//      de "avance" fuera de scope descrito arriba).
//   2) Nadie edita nada, pero pasa un día completo -> "Días restantes"
//      baja igual, porque se recalcula contra la fecha de HOY en cada
//      ejecución, no solo cuando algo cambia.
//========================================================================

function actualizarDiasRestantesYRiesgoTodasLasTablas() {

  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log("Días restantes: no existe la hoja " + SHEET_NAME);
    return;
  }

  // A diferencia del resto de sincronizarBidireccional() (que solo
  // sincroniza Sheets<->Docs para tablas que YA tienen un informe
  // creado), "Días restantes" y "Estado Riesgo" deben calcularse para
  // TODAS las tablas de la hoja, exista o no un documento/link asociado
  // todavía. Por eso aquí NO se filtra por documentId !== "".
  const vinculos = obtenerVinculos(sheet);

  vinculos.forEach(function (vinculo) {
    try {
      actualizarDiasRestantesYRiesgoDeTabla(sheet, vinculo);
    } catch (e) {
      Logger.log(
        "Días restantes: error en tabla " + vinculo.numeroTabla + ": " + e
      );
    }
  });

}

function actualizarDiasRestantesYRiesgoDeTabla(sheet, vinculo) {

  const rangoSheet = obtenerRangoVisualDeTabla(vinculo);
  const valores = rangoSheet.getDisplayValues();

  const tablaEnviada = obtenerEstadoTabla(vinculo) === "Inactiva";

  // Si el Tipo de Evaluación de esta tabla es "Individual" (matriz de
  // Hoja 4) y todavía NO fue marcada como enviada, sus cálculos quedan
  // COMPLETAMENTE congelados: no se toca ni el valor ni el color de
  // "Días restantes" ni de "Estado Riesgo". Esto es a propósito
  // distinto del camino "tablaYaEnviada" de más abajo (que si escribe
  // un color fijo gris con el texto "Inactiva"): acá NO se debe tocar
  // ningún color, porque aplicarTipoDeEvaluacionATabla() ya dejó esta
  // tabla teñida con la escala de colores de su asignatura/sección, y
  // este recálculo corre cada 1 minuto — si tocara colores, la pisaría
  // una y otra vez. (Si la tabla individual además ya fue enviada, sí
  // sigue el camino normal de "tablaYaEnviada" de abajo, igual que
  // cualquier otra tabla marcada como Inactiva.)
  if (!tablaEnviada && esTablaDeEvaluacionIndividual(vinculo, sheet)) {
    return;
  }

  const tablaYaEnviada = tablaEnviada;

  // --- Fecha de entrega real (valor "crudo", no texto) y días restantes ---
  // Si la tabla ya fue marcada como "Enviado" (estado interno Inactiva),
  // "Días restantes" deja de recalcularse y queda CONGELADO tal como
  // estaba en el momento del envío (mismo criterio que ya se aplicaba a
  // Avance General/Individual en actualizarAvanceYRiesgo()). No tiene
  // sentido seguir contando días para una evaluación ya entregada, y así
  // además se preserva el valor que tenía justo al momento de enviarla.
  // Vuelve a calcularse con normalidad sólo cuando se revierte la entrega
  // (ver revertirEntregaSiSeEliminaElEnlace()).
  let diasRestantes = null;

  if (!tablaYaEnviada) {
    const fechaEntregaValor = obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo);
    diasRestantes = fechaEntregaValor
      ? diferenciaEnDias(fechaEntregaValor, new Date())
      : null;
  }

  // --- Avance General actual (ya calculado por separado; solo se LEE
  //     aquí, no se recalcula, para no duplicar ese trabajo) ---
  let avance = 0;
  for (let i = 0; i < valores.length; i++) {
    for (let j = 0; j < valores[i].length; j++) {
      if (String(valores[i][j]).trim() === "Avance General:") {
        const valorAvance = rangoSheet.getCell(i + 2, j + 1).getValue();
        avance = typeof valorAvance === "number" ? valorAvance : (parseFloat(valorAvance) || 0);
      }
    }
  }

  //------------------------------------------------
  // Estado de Riesgo (misma escala de siempre)
  //------------------------------------------------
  // Si la tabla ya fue marcada como "Enviado" (estado interno Inactiva,
  // ver iniciarFlujoEnviado()/guardarComprobanteYEnviar()), el Estado de
  // Riesgo queda fijo en "Inactiva" (en gris), sin importar los días
  // restantes o el avance. Vuelve a funcionar normalmente sólo cuando
  // se borra el enlace del informe (ver revertirEntregaSiSeEliminaElEnlace()).

  let riesgo = "";
  let color = "#ffffff";

  if (tablaYaEnviada) {
    riesgo = "Inactiva";
    color = "#cccccc";
  } else if (diasRestantes === null) {
    // No se pudo leer una fecha de entrega válida: se deja en blanco en
    // vez de mostrar un riesgo incorrecto.
    riesgo = "";
    color = "#ffffff";
  } else if (diasRestantes > 7) {
    riesgo = "Bajo";
    color = "#8dff89";
  } else if (diasRestantes >= 3 && diasRestantes <= 7 && avance < 0.50) {
    riesgo = "Medio";
    color = "#ffeb54";
  } else if (diasRestantes >= 1 && diasRestantes <= 2 && avance < 0.80) {
    riesgo = "Alto";
    color = "#ff6666";
  } else {
    riesgo = "Bajo";
    color = "#8dff89";
  }

  //------------------------------------------------
  // Escribe "Días restantes" y "Estado Riesgo" en la hoja
  //------------------------------------------------

  for (let i = 0; i < valores.length; i++) {
    for (let j = 0; j < valores[i].length; j++) {

      if (String(valores[i][j]).trim() === "Días restantes:" && !tablaYaEnviada) {
        rangoSheet.getCell(i + 2, j + 1)
          .setValue(diasRestantes === null ? "" : diasRestantes);
      }

      if (String(valores[i][j]).trim() === "Estado Riesgo:") {

        const encabezado = rangoSheet.getCell(i + 1, j + 1);
        encabezado.setBackground(color).setFontColor("black");

        const resultado = rangoSheet.getCell(i + 2, j + 1);
        resultado.setValue(riesgo).setBackground(color).setFontColor("black");
        encabezado.setBorder(null, null, true, null, null, null,
          color, SpreadsheetApp.BorderStyle.SOLID);

      }

    }
  }

}

// Prueba manual: fuerza AHORA MISMO el recálculo de "Días restantes" y
// "Estado Riesgo" para todas las tablas, sin esperar al trigger de 1
// minuto, y muestra un resumen en un toast (además de dejar el detalle
// de cualquier error en Ver > Registro / Ejecuciones). Pensada para
// correrse manualmente desde el editor de Apps Script (seleccionar
// "probarDiasRestantesAhora" en el desplegable de funciones y presionar
// "Ejecutar") al probar este cambio.
function probarDiasRestantesAhora() {

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No existe la hoja: " + SHEET_NAME);
    return;
  }

  // Mismo alcance que actualizarDiasRestantesYRiesgoTodasLasTablas(): se
  // incluyen también las tablas que todavía no tienen informe/link creado.
  const vinculos = obtenerVinculos(sheet);
  let actualizadas = 0;
  let errores = 0;

  vinculos.forEach(function (vinculo) {
    try {
      actualizarDiasRestantesYRiesgoDeTabla(sheet, vinculo);
      actualizadas++;
    } catch (e) {
      errores++;
      Logger.log("Días restantes (prueba) - Tabla " + vinculo.numeroTabla + ": " + e);
    }
  });

  SpreadsheetApp.getActive().toast(
    "Tablas actualizadas: " + actualizadas +
      (errores > 0 ? " | Con error: " + errores + " (ver Registro/Ejecuciones)" : ""),
    "Días restantes",
    6
  );

}


//========================================================================
// 9) ESCRIBIR / REEMPLAZAR LA TABLA EN EL DOCUMENTO
//    (unifica "insertar por primera vez" y "reemplazar existente",
//    siempre localizando la tabla exclusivamente por su bookmark)
//========================================================================

function escribirTablaEnDocumento(
  doc,
  vinculo,
  data,
  fondos,
  colores,
  pesos,
  cursivas,
  tamanos,
  fuentes,
  alineaciones
) {

  const body = doc.getBody();

  let tabla = localizarTablaVinculada(doc, vinculo);

  if (tabla) {

    // Ya existe: se reemplaza EN EL MISMO LUGAR, conservando el ancla
    // (bookmark) intacta, ya que está en el párrafo anterior a la tabla.
    const indice = body.getChildIndex(tabla);
    body.removeChild(tabla);
    tabla = body.insertTable(indice, data);

  } else {

    // Primera vez (o "restauración"): hay que ubicar el marcador
    // [TABLA] en el documento.
    const patron = "\\[TABLA\\]";
    const encontrado = body.findText(patron);

    if (!encontrado) {
      throw new Error(
        "No se encontró el marcador " + MARCADOR_TABLA + " en el documento. " +
        "Verifica que el texto esté escrito exactamente así (sin espacios extra ni " +
        "autocorrección de corchetes) y que no esté dentro de una tabla u otro elemento especial."
      );
    }

    const elementoTexto = encontrado.getElement().asText();
    elementoTexto.deleteText(
      encontrado.getStartOffset(),
      encontrado.getEndOffsetInclusive()
    );

    const parrafo = subirHastaHijoDelBody(body, elementoTexto);
    const indice = body.getChildIndex(parrafo);

    tabla = body.insertTable(indice + 1, data);

    // Ancla (bookmark) en el párrafo -ahora vacío- que quedó justo antes
    // de la tabla. A partir de ahora, esta tabla se localizará SIEMPRE
    // por este bookmark, sin importar qué más tenga el documento.
    const posicion = doc.newPosition(parrafo, 0);
    const bookmark = doc.addBookmark(posicion);

    PropertiesService.getScriptProperties().setProperty(
      obtenerClaveBookmark(vinculo),
      bookmark.getId()
    );

  }

  aplicarFormatoTabla(
    tabla, fondos, colores, pesos, cursivas, tamanos, fuentes, alineaciones
  );

}

function aplicarFormatoTabla(
  tabla, fondos, colores, pesos, cursivas, tamanos, fuentes, alineaciones
) {

  for (let i = 0; i < tabla.getNumRows(); i++) {

    for (let j = 0; j < tabla.getRow(i).getNumCells(); j++) {

      const celda = tabla.getCell(i, j);

      celda.setBackgroundColor(fondos[i][j]);

      const parrafo = celda.getChild(0).asParagraph();

      switch (alineaciones[i][j]) {
        case "left":
          parrafo.setAlignment(DocumentApp.HorizontalAlignment.LEFT);
          break;
        case "center":
          parrafo.setAlignment(DocumentApp.HorizontalAlignment.CENTER);
          break;
        case "right":
          parrafo.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
          break;
        case "justify":
          parrafo.setAlignment(DocumentApp.HorizontalAlignment.JUSTIFY);
          break;
      }

      const texto = celda.editAsText();

      texto.setForegroundColor(colores[i][j]);
      texto.setBold(pesos[i][j] === "bold");
      texto.setItalic(cursivas[i][j] === "italic");
      texto.setFontFamily(fuentes[i][j]);
      texto.setFontSize(tamanos[i][j]);

    }

  }

  const encabezado = tabla.getRow(0);

  for (let i = 0; i < encabezado.getNumCells(); i++) {
    encabezado.getCell(i).setBackgroundColor("#4285F4");
    encabezado.getCell(i).editAsText().setBold(true);
  }

}


//========================================================================
// 10) UTILIDADES
//========================================================================

function calcularHash(datos) {

  const texto = JSON.stringify(datos);

  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5,
    texto
  );

  return bytes
    .map(b => ('0' + (b & 0xFF).toString(16)).slice(-2))
    .join('');

}


//========================================================================
// 11) CREACIÓN DE INFORMES DESDE LA PLANTILLA (flujo "botón")
//========================================================================
//  Se dispara desde el menú "📄 Informes" → "Crear informe (celda
//  seleccionada)" (ver sección 12 sobre por qué no puede dispararse
//  con solo seleccionar la celda).
//
//  Lo que hace, para el vínculo correspondiente a la celda:
//   1. Si la celda de ID (debajo del botón) ya tiene un documento
//      asociado -> no crea nada nuevo, reutiliza ese documento e
//      intenta insertar la tabla si el marcador [TABLA] está presente
//      (por si el usuario lo volvió a escribir a mano para "restaurar"
//      la tabla).
//   2. Si la celda de ID está vacía -> crea la copia de la plantilla,
//      la comparte con permiso de edición para cualquiera con el
//      enlace, inserta la tabla en el marcador [TABLA] de esa copia, y
//      guarda el ID del documento en la celda.
//========================================================================

// Devuelve SIEMPRE la misma carpeta de Drive (la de la plantilla),
// sin importar qué cuenta de Google ejecute la función.
//
// - Si CARPETA_DESTINO_ID está definido, se usa esa carpeta directamente
//   (la forma más segura y explícita: garantiza el mismo destino para
//   cualquier usuario, sin depender de que ese usuario pueda "ver" la
//   carpeta de la plantilla).
// - Si CARPETA_DESTINO_ID está vacío, la carpeta de la plantilla se
//   resuelve UNA sola vez (la primera vez que alguien crea un informe)
//   y su ID se guarda en las Propiedades del Script. Las Propiedades
//   del Script son compartidas por todas las cuentas que ejecuten el
//   proyecto, así que a partir de ese momento TODOS los usuarios
//   reutilizan ese mismo ID de carpeta guardado, en lugar de que cada
//   uno vuelva a calcular getParents() con su propio acceso a Drive
//   (lo cual podía variar según el usuario y era la causa de que el
//   informe terminara guardándose en el Drive de quien ejecutaba la
//   acción).
function obtenerCarpetaDestinoFija(plantilla) {

  if (CARPETA_DESTINO_ID) {
    return DriveApp.getFolderById(CARPETA_DESTINO_ID);
  }

  const props = PropertiesService.getScriptProperties();
  const idCarpetaGuardada = props.getProperty("CARPETA_DESTINO_RESUELTA");

  if (idCarpetaGuardada) {
    return DriveApp.getFolderById(idCarpetaGuardada);
  }

  const carpeta = plantilla.getParents().hasNext()
    ? plantilla.getParents().next()
    : DriveApp.getRootFolder();

  props.setProperty("CARPETA_DESTINO_RESUELTA", carpeta.getId());

  return carpeta;

}

function crearInformeDesdeBoton(vinculo) {

  const ui = intentarObtenerUi();

  // Releer directamente de la celda por si el objeto vinculo es viejo.
  // La celda puede tener la URL completa (formato actual) o, si viene de
  // una versión anterior, el ID en texto plano: en ambos casos se extrae
  // el ID de la misma manera.
  const valorCeldaActual = String(vinculo.celdaId.getDisplayValue()).trim();
  const idActual = extraerIdDocumentoDesdeCelda(valorCeldaActual);

  // Si la celda de abajo de "Informe" YA tiene un link (o, por
  // compatibilidad con datos antiguos, un ID en texto plano) guardado,
  // se RECHAZA la acción: no se crea nada nuevo, no se toca el
  // documento existente ni la tabla, y se avisa al usuario con un
  // mensaje claro (mediante alert, para que sea imposible pasarlo por
  // alto como el toast).
  if (idActual !== "") {

    Logger.log(
      "Tabla " + vinculo.numeroTabla +
      ": acción rechazada, ya existe un informe (" + idActual + ")."
    );

    const mensajeRechazo =
      "Ya existe un informe para esta tabla (celda con el enlace ya " +
      "ocupada). No se realizó ninguna acción. Si quieres crear un " +
      "documento nuevo, primero borra manualmente el contenido de la " +
      "celda debajo de \"" + TEXTO_BOTON_CREAR_INFORME + "\".";

    marcarEstado(vinculo, "⛔ Rechazado: ya existía un informe (" + formatearFecha(new Date()) + ")");

    if (ui) {
      ui.alert(mensajeRechazo);
    } else {
      avisar(ui, mensajeRechazo);
    }

    return;

  }

  // --- No existe ID todavía: crear el documento desde la plantilla ---
  try {

    const plantilla = DriveApp.getFileById(PLANTILLA_INFORME_ID);

    const carpetaDestino = obtenerCarpetaDestinoFija(plantilla);

    // Nombre personalizado armado en obtenerVinculos() a partir de la
    // tabla (ej. "Eva_1_Evaluación_de_Proyectos"). vinculo siempre llega
    // recién leído de obtenerVinculos(sheet), así que ya lo trae listo.
    const nombreInforme = vinculo.nombrePersonalizado || ("Informe - " + vinculo.titulo);

    const copia = plantilla.makeCopy(nombreInforme, carpetaDestino);

    // Cualquier persona con el enlace puede editar.
    copia.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);

    const nuevoId = copia.getId();
    const nuevaUrl = copia.getUrl();

    // Se guarda la URL completa en la celda (para que el usuario pueda
    // hacer clic y abrir el documento directamente). Internamente, el
    // resto del flujo sigue usando el ID puro (vinculo.documentId).
    vinculo.celdaId.setValue(nuevaUrl);
    vinculo.documentId = nuevoId;

    Logger.log("Tabla " + vinculo.numeroTabla + ": documento creado (" + nuevoId + ", " + nuevaUrl + ").");

    // Rellenar los marcadores de encabezado ([NOMBREASIGNATURA], [SECCION],
    // [NOMBREDOCENTE], [FECHA]) con la info leída desde Sheets. Se hace
    // apenas se crea la copia, antes de insertar la tabla. Un error acá
    // no debe impedir que se siga con la inserción de la tabla.
    try {
      rellenarMarcadoresEncabezado(nuevoId, vinculo);
      Logger.log("Tabla " + vinculo.numeroTabla + ": marcadores de encabezado rellenados.");
    } catch (e) {
      Logger.log(
        "Tabla " + vinculo.numeroTabla +
        ": no se pudieron rellenar los marcadores de encabezado: " + e
      );
    }

    // Insertar la tabla de inmediato (busca [TABLA] y lo reemplaza).
    try {
      procesarVinculo(vinculo);
      marcarEstado(vinculo, "✅ Informe creado e insertado: " + formatearFecha(new Date()));
      avisar(ui, "Informe creado correctamente y tabla insertada.");
    } catch (e) {
      marcarEstado(vinculo, "⚠️ Documento creado, pero falló la inserción: " + e.message);
      avisar(ui, "El documento se creó, pero no se pudo insertar la tabla: " + e.message);
    }

  } catch (e) {
    Logger.log("ERROR creando informe para tabla " + vinculo.numeroTabla + ": " + e);
    marcarEstado(vinculo, "❌ Error creando el informe: " + e.message);
    avisar(ui, "No se pudo crear el informe: " + e.message);
  }

}

//========================================================================
// RELLENO DE MARCADORES DE ENCABEZADO ([NOMBREASIGNATURA], [SECCION],
// [NOMBREDOCENTE], [FECHA]) — se ejecuta UNA sola vez, justo al crear
// la copia del documento a partir de la plantilla.
//========================================================================
//  - [NOMBREASIGNATURA], [SECCION] y [NOMBREDOCENTE] salen de la celda
//    combinada que está arriba de TODAS las tablas de esa columna
//    (compartida entre, por ejemplo, Tabla 1/5/9/13).
//  - [FECHA] sale de la fila "Fecha Entrega:" de ESA tabla en particular
//    (cada tabla tiene la suya).
//  Si algún dato viene vacío (no se encontró en Sheets), el marcador se
//  reemplaza por texto vacío en vez de dejarlo con los corchetes.
//========================================================================

function rellenarMarcadoresEncabezado(documentId, vinculo) {

  const doc = DocumentApp.openById(documentId);
  const body = doc.getBody();

  const encabezado = vinculo.encabezado || { asignatura: "", seccion: "", docente: "" };

  reemplazarMarcadorEnDocumento(body, "[NOMBREASIGNATURA]", encabezado.asignatura);
  reemplazarMarcadorEnDocumento(body, "[SECCION]", encabezado.seccion);
  reemplazarMarcadorEnDocumento(body, "[NOMBREDOCENTE]", encabezado.docente);

  // [FECHA]: se rellena con la misma función que después usará el
  // trigger de 1 minuto para mantenerla actualizada, así queda con el
  // formato exigido (Arial 14; etiqueta en negrita, fecha sin negrita)
  // desde este primer relleno.
  const fechaInicial = vinculo.fechaEntrega || "";
  actualizarFechaPortadaEnBody(body, fechaInicial);
  PropertiesService.getScriptProperties().setProperty(
    "FECHA_PORTADA::" + documentId,
    fechaInicial
  );

  doc.saveAndClose();

}

// Reemplaza un marcador literal (ej. "[NOMBREASIGNATURA]") por un valor,
// escapando tanto el patrón de búsqueda (para que los corchetes no se
// interpreten como regex) como el reemplazo (para que un "$" dentro del
// valor no se interprete como referencia a grupo capturado).
function reemplazarMarcadorEnDocumento(body, marcador, valor) {

  const patronEscapado = marcador.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const valorEscapado = String(valor || "").replace(/\$/g, "$$$$");

  body.replaceText(patronEscapado, valorEscapado);

}

function intentarObtenerUi() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null; // p.ej. cuando se ejecuta desde un trigger, sin UI disponible
  }
}

function avisar(ui, mensaje) {
  try {
    if (ui) {
      SpreadsheetApp.getActive().toast(mensaje, "Informes", 6);
    }
  } catch (e) {
    Logger.log("No se pudo mostrar aviso: " + mensaje);
  }
}

//========================================================================
// 12) DISPARADORES DE INTERFAZ (selección de celda + menú de respaldo)
//========================================================================

// Trigger SIMPLE (se dispara solo, sin instalar nada) al seleccionar una
// celda. NO puede usar DriveApp/DocumentApp (modo restringido de los
// triggers simples), así que en Hoja 4 NO crea el informe: solo muestra
// un aviso recordando que hay que usar el menú "📄 Informes" para
// ejecutar la creación con autorización completa. En Hoja 5, en cambio,
// SÍ actúa directamente: limpiar los tickets es una operación normal de
// Sheets (no requiere Drive/Docs), así que seleccionar el cuadro
// "Restablecer" limpia la cuadrícula al instante, sin pasar por ningún
// menú.
function onSelectionChange(e) {

  try {

    const rango = e.range;
    if (!rango) return;

    const sheet = rango.getSheet();

    if (sheet.getName() === NOMBRE_HOJA5) {
      if (esCeldaRestablecerHoja5(rango)) {
        restablecerTicketsHoja5();
      }
      return;
    }

    if (sheet.getName() !== SHEET_NAME) return;
    if (rango.getNumRows() !== 1 || rango.getNumColumns() !== 1) return;

    const valorCelda = String(rango.getDisplayValue()).trim();
    if (valorCelda !== TEXTO_BOTON_CREAR_INFORME) return;

    SpreadsheetApp.getActive().toast(
      "Usa el menú 📄 Menu Informes → \"Crear formato informe (celda seleccionada)\" para crear/actualizar este informe.",
      "Informes",
      6
    );

  } catch (err) {
    // Los triggers simples no deben lanzar errores hacia el usuario.
    Logger.log("Error en onSelectionChange (simple): " + err);
  }

}

// Menú principal: agrega "📄 Informes" al abrir la hoja.
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📄 Menu Informes")
    .addItem("Crear formato informe (celda seleccionada)", "crearInformeDesdeCeldaActiva")
    .addItem("Enviado", "iniciarFlujoEnviado")
    .addItem("Verificar acceso a documentos", "verificarAccesoDocumentos")
    .addToUi();

  // Instala automaticamente el desplegable de "Encargado" (Fran/Juan/Luis)
  // en las 16 tablas cada vez que se abre la hoja. No requiere ningun
  // paso manual ni menu aparte: si ya estaba instalado, no hace nada
  // distinto (vuelve a aplicar la misma validacion de datos).
  try {
    configurarSelectoresDeEncargado();
  } catch (err) {
    Logger.log("Error instalando selectores de Encargado en onOpen: " + err);
  }

  // Instala automáticamente el desplegable "Tipo de entrega" (Un
  // integrante / Todos los integrantes) en las 20 tablas, dejando
  // "Un integrante" como valor por defecto en las celdas vacías (así
  // las tablas ya existentes se comportan exactamente igual que antes).
  try {
    configurarSelectoresDeTipoEntrega();
  } catch (err) {
    Logger.log("Error instalando selectores de Tipo de entrega en onOpen: " + err);
  }

  try {
    configurarDesplegablesTipoEvaluacion();
  } catch (err) {
    Logger.log("Error instalando desplegables Grupal/Individual: " + err);
  }

  // Aplica (o revierte) el color de "Tipo de Evaluación" en las 20
  // tablas, según la matriz de Hoja 4 (Grupal/Individual por Eva x
  // asignatura). Se recalcula cada vez que se abre la hoja, por si la
  // matriz cambió mientras estaba cerrada.
  try {
    aplicarTipoDeEvaluacionATodasLasTablas();
  } catch (err) {
    Logger.log("Error aplicando Tipo de Evaluación en onOpen: " + err);
  }

  // Desplegable de hora (00-23) en la tabla "Configuración de
  // Recordatorios". Reemplaza al antiguo menú/diálogo modal (ver sección
  // 17): ahora elegir la hora es una edición de celda normal, así que
  // nadie necesita autorizar el script para hacerlo.
  try {
    configurarSelectorHoraRecordatorios();
  } catch (err) {
    Logger.log("Error instalando selector de Hora en onOpen: " + err);
  }

  // Desplegable de minutos (00-59) en la misma tabla, columna "Min".
  try {
    configurarSelectorMinutoRecordatorios();
  } catch (err) {
    Logger.log("Error instalando selector de Minuto en onOpen: " + err);
  }

  // Desplegable "Activo / Inactivo" en la columna "Notificar tarea
  // pendiente" de la tabla de Recordatorios (sección 18).
  try {
    configurarSelectorNotificarRecordatorios();
  } catch (err) {
    Logger.log("Error instalando selector de Notificar en onOpen: " + err);
  }

  // Desplegable "Activo / Inactivo" en la columna "Notificar para enviar
  // el informe" (recordatorio exclusivo del Encargado Gestión de cada
  // evaluación, sección 18-BIS).
  try {
    configurarSelectorNotificarEnvioInforme();
  } catch (err) {
    Logger.log("Error instalando selector de Notificar envío informe en onOpen: " + err);
  }

  // Colorea de inmediato las celdas "Notificar tarea pendiente" y
  // "Notificar para enviar el informe" que ya tengan Activo/Inactivo
  // elegido (verde/rojo), por si alguien lo seleccionó antes de instalar
  // este cambio.
  try {
    aplicarColorNotificarATodasLasFilas();
  } catch (err) {
    Logger.log("Error coloreando selector de Notificar en onOpen: " + err);
  }
}

// Menú aparte, independiente del "📄 Menu Informes". No se agrega solo
// al abrir la hoja: hay que ejecutar esta función UNA vez manualmente
// desde el editor de Apps Script (seleccionarla en el desplegable de
// funciones y presionar "Ejecutar" ▶). Al ejecutarla, agrega el menú
// "🔀 Flujos" en la barra de la hoja de cálculo, con las dos acciones
// del selector de Flujo. El menú queda visible mientras la hoja siga
// abierta en esa pestaña; si se recarga la página, hay que volver a
// ejecutar esta función para que reaparezca.
function crearMenuFlujos() {
  SpreadsheetApp.getUi()
    .createMenu("🔀 Flujos")
    .addItem("Instalar selector de Flujo (2A-2F y 1A-1W en Innovación)", "configurarSelectoresDeFlujo")
    .addItem("Reaplicar Flujo vigente en las 20 tablas", "aplicarFlujoATodasLasTablas")
    .addToUi();
}

//========================================================================
// 13) SELECTOR DE FLUJO (Parte 1 / Parte 2 / Parte 3 / [Parte 4]) — reutilizable
//========================================================================
//
// Cada una de las tablas tiene, justo encima del bloque "Parte 1 /
// Parte 2 / Parte 3(/4)", una celda "Flujo" (por ejemplo D12, K12, Q12,
// W12, AC12, D31, K31, ...). Esa celda es SIEMPRE la 2ª columna del
// bloque (columna izquierda = Parte 1, 2ª columna = Parte 2 = celda
// "Flujo", ..., última columna = última Parte), y la fila "Parte
// 1/2/3(/4)" es SIEMPRE la fila inmediatamente debajo de la celda
// "Flujo". A partir de ese patrón fijo (definido en
// BLOQUES_COLUMNAS_TABLAS y FILAS_FLUJO más abajo) se genera la lista
// de las 20 tablas sin tener que escribirlas una por una.
//
// La mayoría de las asignaturas trabaja con 3 integrantes (Fran, Juan,
// Luis). La asignatura Innovación trabaja con 4 (Fran, Juan, Maria,
// Luis) y tiene una columna extra ("Parte 4") en su bloque de tablas.
//
// Esa celda "Flujo" es un menú desplegable (validación de datos):
//   - En las tablas de 3 integrantes, las opciones son "Flujo 2A",
//     "Flujo 2B" y "Flujo 2C" (mismos integrantes y mismo orden que
//     los antiguos "Flujo A/B/C": 2A=A, 2B=B, 2C=C). Los valores
//     antiguos "Flujo A/B/C" que ya estén guardados en alguna celda
//     se siguen reconociendo y aplicando exactamente igual que antes;
//     solo dejan de ofrecerse como opción nueva en el desplegable.
//   - En las tablas de 4 integrantes (Innovación), las opciones son
//     "Flujo 1A", "Flujo 1B", "Flujo 1C" y "Flujo 1D".
// Al cambiar el valor de la celda "Flujo", el trigger onEdit(e) llama
// a la MISMA función parametrizable aplicarFlujoATabla(sheet, tabla)
// para reescribir SOLO lo que pertenece al bloque de integrantes de
// esa tabla:
//   - la barra de color de "Flujo ..." (tal como en la plantilla original),
//   - los encabezados "Parte 1 / Parte 2 / Parte 3(/4)" (texto + color),
//   - la etiqueta "Avance Individual:" (solo color, una fila debajo).
// La fila de PORCENTAJES de avance individual, las tareas, fechas,
// estados, "Informe", bordes, etc. no se tocan: su color/valor depende
// de otra lógica (completado/pendiente) que es independiente del flujo.

// Orden de integrantes para cada flujo.
//
// FLUJOS DE 3 INTEGRANTES (todas las asignaturas EXCEPTO Innovación):
// se mantienen las claves antiguas "Flujo A/B/C" (compatibilidad con
// datos ya guardados) y se agregan las 6 permutaciones nuevas
// "Flujo 2A" a "Flujo 2F" (todas las combinaciones posibles de
// Fran/Luis/Juan):
//   2A: Fran, Luis, Juan   2B: Fran, Juan, Luis
//   2C: Luis, Fran, Juan   2D: Luis, Juan, Fran
//   2E: Juan, Fran, Luis   2F: Juan, Luis, Fran
//
// FLUJOS DE 4 INTEGRANTES (exclusivos de la asignatura Innovación):
// las 24 permutaciones posibles de Fran/Luis/Juan/Maria, "Flujo 1A"
// a "Flujo 1W" (incluye "Flujo 1Ñ").
const FLUJOS_INTEGRANTES_3 = {
  "Flujo A": ["Fran", "Juan", "Luis"],
  "Flujo B": ["Luis", "Fran", "Juan"],
  "Flujo C": ["Juan", "Luis", "Fran"],
  "Flujo 2A": ["Fran", "Luis", "Juan"],
  "Flujo 2B": ["Fran", "Juan", "Luis"],
  "Flujo 2C": ["Luis", "Fran", "Juan"],
  "Flujo 2D": ["Luis", "Juan", "Fran"],
  "Flujo 2E": ["Juan", "Fran", "Luis"],
  "Flujo 2F": ["Juan", "Luis", "Fran"]
};

const FLUJOS_INTEGRANTES_4 = {
  "Flujo 1A": ["Fran", "Luis", "Juan", "Maria"],
  "Flujo 1B": ["Fran", "Luis", "Maria", "Juan"],
  "Flujo 1C": ["Fran", "Juan", "Luis", "Maria"],
  "Flujo 1D": ["Fran", "Juan", "Maria", "Luis"],
  "Flujo 1E": ["Fran", "Maria", "Luis", "Juan"],
  "Flujo 1F": ["Fran", "Maria", "Juan", "Luis"],
  "Flujo 1G": ["Luis", "Fran", "Juan", "Maria"],
  "Flujo 1H": ["Luis", "Fran", "Maria", "Juan"],
  "Flujo 1I": ["Luis", "Juan", "Fran", "Maria"],
  "Flujo 1J": ["Luis", "Juan", "Maria", "Fran"],
  "Flujo 1K": ["Luis", "Maria", "Fran", "Juan"],
  "Flujo 1L": ["Luis", "Maria", "Juan", "Fran"],
  "Flujo 1M": ["Juan", "Fran", "Luis", "Maria"],
  "Flujo 1N": ["Juan", "Fran", "Maria", "Luis"],
  "Flujo 1Ñ": ["Juan", "Luis", "Fran", "Maria"],
  "Flujo 1O": ["Juan", "Luis", "Maria", "Fran"],
  "Flujo 1P": ["Juan", "Maria", "Fran", "Luis"],
  "Flujo 1Q": ["Juan", "Maria", "Luis", "Fran"],
  "Flujo 1R": ["Maria", "Fran", "Luis", "Juan"],
  "Flujo 1S": ["Maria", "Fran", "Juan", "Luis"],
  "Flujo 1T": ["Maria", "Luis", "Fran", "Juan"],
  "Flujo 1U": ["Maria", "Luis", "Juan", "Fran"],
  "Flujo 1V": ["Maria", "Juan", "Fran", "Luis"],
  "Flujo 1W": ["Maria", "Juan", "Luis", "Fran"]
};

// Mapa combinado que usa aplicarFlujoATabla() para resolver CUALQUIER
// valor guardado en la celda "Flujo" (3 o 4 integrantes, incluyendo
// los nombres antiguos A/B/C), sin tener que saber de antemano a cuál
// de los dos grupos pertenece.
const FLUJOS_INTEGRANTES = Object.assign({}, FLUJOS_INTEGRANTES_3, FLUJOS_INTEGRANTES_4);

// Opciones que se instalan en el desplegable, según el ancho de la
// tabla (3 o 4 integrantes). Las tablas de 3 integrantes ya NO ofrecen
// "Flujo A/B/C" como opción nueva en el desplegable (se reemplazan por
// las 6 permutaciones 2A-2F) — pero esos valores antiguos se siguen
// reconociendo si ya estaban guardados (ver FLUJOS_INTEGRANTES_3 arriba).
const OPCIONES_FLUJO_3 = ["Flujo 2A", "Flujo 2B", "Flujo 2C", "Flujo 2D", "Flujo 2E", "Flujo 2F"];
const OPCIONES_FLUJO_4 = [
  "Flujo 1A", "Flujo 1B", "Flujo 1C", "Flujo 1D", "Flujo 1E", "Flujo 1F",
  "Flujo 1G", "Flujo 1H", "Flujo 1I", "Flujo 1J", "Flujo 1K", "Flujo 1L",
  "Flujo 1M", "Flujo 1N", "Flujo 1Ñ", "Flujo 1O", "Flujo 1P", "Flujo 1Q",
  "Flujo 1R", "Flujo 1S", "Flujo 1T", "Flujo 1U", "Flujo 1V", "Flujo 1W"
];

// Color de fondo fijo asociado a cada integrante. El color "sigue" al
// integrante, no a la posición (Parte 1/2/3/4): por eso, al cambiar de
// flujo, cada nombre se lleva su color consigo a la columna que le toque.
const COLOR_POR_INTEGRANTE = {
  "Fran": "#D8F5F8",  // celeste
  "Juan": "#B6AAF4",  // morado
  "Luis": "#C7F5C7",  // verde
  "Maria": "#ffd3ff"  // rosa — color nuevo para el 4º integrante (Innovación)
};

// Describe, para cada bloque de columnas de la hoja, dónde empieza
// (colIzquierda) y cuántas columnas de integrantes tiene (ancho: 3 o
// 4). Es lo único que hay que tocar si en el futuro se agrega, quita o
// cambia de ancho una columna de tablas: el resto de la lógica
// (desplegables, colores, Avance Individual, recordatorios, etc.) se
// adapta solo a partir de esta lista.
//   - Bloque 1 (columna C): Innovación y Emprendimiento III -> 4 integrantes.
//   - Bloques 2 a 5 (columnas J, P, V, AB): resto de asignaturas -> 3 integrantes.
const BLOQUES_COLUMNAS_TABLAS = [
  { colIzquierda: 3,  ancho: 4 }, // C:F  (Innovación)
  { colIzquierda: 10, ancho: 3 }, // J:L
  { colIzquierda: 16, ancho: 3 }, // P:R
  { colIzquierda: 22, ancho: 3 }, // V:X
  { colIzquierda: 28, ancho: 3 }  // AB:AD
];

// Devuelve true si el bloque de columnas que empieza en colIzquierda ya
// NO tiene una asignatura activa: su celda "Asignatura: ..." (fila 2,
// misma columna que colIzquierda) quedó vacía porque esa asignatura se
// eliminó de la hoja (caso real: bloque AB, columna 28, tras sacar la
// 5ª asignatura). Se usa para que los selectores "Tipo de entrega",
// "Encargado Gestión" y "Flujo" dejen de instalarse/reinstalarse en un
// bloque sin tablas, y para limpiar lo que hubiera quedado ahí de antes.
// A propósito NO se toca BLOQUES_COLUMNAS_TABLAS para esto (aunque el
// bloque ya no tenga asignatura, se deja en la lista): varias partes del
// script (numeración de "Tabla N", búsqueda de encabezado por índice, la
// cuadrícula de Hoja 5) dependen de que BLOQUES_COLUMNAS_TABLAS conserve
// siempre sus 5 posiciones para que los cálculos por módulo/índice sigan
// alineados; quitar el bloque de la lista correría esos cálculos y
// desordenaría las tablas restantes.
function bloqueSinAsignaturaActiva(sheet, colIzquierda) {
  const valor = String(sheet.getRange(2, colIzquierda).getValue() || "").trim();
  return valor === "";
}

const FILAS_FLUJO = [12, 31, 50, 69]; // fila de la celda "Flujo" en cada bloque

// Genera la lista de las 20 tablas (5 bloques de columnas x 4 filas
// apiladas) a partir del patrón fijo de la hoja. Si en el futuro se
// agregan más filas de tablas siguiendo el mismo patrón, basta con
// sumar el valor correspondiente a FILAS_FLUJO: no hace falta duplicar
// ninguna lógica. Cada tabla generada incluye:
//   - colIzquierda / colDerecha: primera y última columna del bloque.
//   - colMedio: columna de la celda "Flujo" (siempre la 2ª del bloque,
//     igual que antes, sea la tabla de 3 o de 4 integrantes).
//   - ancho: 3 o 4 (cuántos integrantes tiene esta tabla).
//   - columnas: arreglo con TODAS las columnas del bloque, en orden
//     (Parte 1, Parte 2, ..., Parte "ancho"). Reemplaza al viejo
//     patrón fijo [colIzquierda, colMedio, colDerecha] para que el
//     resto del código (aplicarFlujoATabla, recordatorios, etc.)
//     funcione igual de bien con 3 o con 4 columnas sin duplicarse.
function obtenerCeldasFlujo() {
  const celdas = [];
  FILAS_FLUJO.forEach(function (fila) {
    BLOQUES_COLUMNAS_TABLAS.forEach(function (bloque) {
      const columnas = [];
      for (let i = 0; i < bloque.ancho; i++) columnas.push(bloque.colIzquierda + i);
      celdas.push({
        fila: fila,
        colIzquierda: bloque.colIzquierda,                   // columna de "Parte 1"
        colMedio: bloque.colIzquierda + 1,                    // columna de "Parte 2" == columna de la celda "Flujo"
        colDerecha: bloque.colIzquierda + bloque.ancho - 1,   // columna de la última Parte
        ancho: bloque.ancho,                                  // 3 (normal) o 4 (Innovación)
        columnas: columnas                                    // todas las columnas del bloque, en orden
      });
    });
  });
  return celdas;
}

// Instala (o repara) el desplegable de Flujo en las 20 celdas "Flujo":
// "Flujo 2A" a "Flujo 2F" en las tablas de 3 integrantes, "Flujo 1A" a
// "Flujo 1W" en las tablas de 4 integrantes (Innovación). Ejecutar UNA vez desde
// el menú (o de nuevo si se agregan/quitan tablas, o si cambia el
// ancho de algún bloque en BLOQUES_COLUMNAS_TABLAS). Solo agrega la
// validación de datos: no cambia ningún valor, color ni formato
// existente, y no borra los valores antiguos "Flujo A/B/C" que ya
// estén guardados en alguna celda.
function configurarSelectoresDeFlujo() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla3 = SpreadsheetApp.newDataValidation()
    .requireValueInList(OPCIONES_FLUJO_3, true)
    .setAllowInvalid(false)
    .build();

  const regla4 = SpreadsheetApp.newDataValidation()
    .requireValueInList(OPCIONES_FLUJO_4, true)
    .setAllowInvalid(false)
    .build();

  obtenerCeldasFlujo().forEach(function (tabla) {
    if (bloqueSinAsignaturaActiva(sheet, tabla.colIzquierda)) return;
    const regla = (tabla.ancho === 4) ? regla4 : regla3;
    sheet.getRange(tabla.fila, tabla.colMedio).setDataValidation(regla);
  });

  SpreadsheetApp.getActive().toast(
    "Selector de Flujo instalado en las 20 tablas (2A-2F en las de 3 integrantes, 1A-1W en Innovación).",
    "Flujos",
    5
  );
}

// FUNCIÓN ÚNICA Y PARAMETRIZABLE que reutilizan las 20 tablas: dado un
// objeto {fila, colIzquierda, colMedio, colDerecha, ancho, columnas}
// que describe UNA tabla (de 3 o de 4 integrantes), lee el flujo
// seleccionado en su celda "Flujo" y reescribe SOLO las celdas
// "Parte 1/2/3(/4)" (texto + color de fondo). No toca ninguna otra
// celda de esa tabla.
function aplicarFlujoATabla(sheet, tabla) {
  const celdaFlujo = sheet.getRange(tabla.fila, tabla.colMedio);
  const nombreFlujo = String(celdaFlujo.getValue()).trim();

  const integrantes = FLUJOS_INTEGRANTES[nombreFlujo];
  // Valor no reconocido, celda vacía, o un flujo de 3 integrantes
  // guardado por error en una tabla de 4 (o viceversa): no se toca nada.
  if (!integrantes || integrantes.length !== tabla.columnas.length) return;

  const columnas = tabla.columnas;

  // 1) Barra "Flujo ...": una sola franja de color (la del integrante
  //    de la Parte 1), repetida en todas las columnas de la tabla, tal
  //    como se ve en la plantilla original.
  const colorBarra = COLOR_POR_INTEGRANTE[integrantes[0]] || null;
  columnas.forEach(function (col) {
    sheet.getRange(tabla.fila, col).setBackground(colorBarra);
  });

  // 2) Encabezados "Parte 1 / Parte 2 / Parte 3(/4)" (texto + color, uno
  //    por columna, según el integrante que le toque en este flujo).
  const filaParte = tabla.fila + 1;
  columnas.forEach(function (col, i) {
    const numeroParte = i + 1;
    const integrante = integrantes[i];
    const celda = sheet.getRange(filaParte, col);

    celda.setValue("Parte " + numeroParte + " -\nEncargado: " + integrante);
    celda.setBackground(COLOR_POR_INTEGRANTE[integrante] || null);
  });

  // 3) Etiqueta "Avance Individual:" (solo el color de fondo, el texto
  //    no cambia). Va una fila debajo de "Parte 1/2/3(/4)" y usa el
  //    mismo color que su columna.
  const filaAvanceIndividual = tabla.fila + 2;
  columnas.forEach(function (col, i) {
    const integrante = integrantes[i];
    sheet.getRange(filaAvanceIndividual, col).setBackground(COLOR_POR_INTEGRANTE[integrante] || null);
  });

  // 4) Celda del PORCENTAJE individual (una fila debajo de "Avance
  //    Individual:"). También usa el color de su columna, igual que en
  //    la plantilla original. Solo se cambia el color de fondo; el
  //    valor numérico del porcentaje no se toca — ese lo sigue
  //    calculando el resto del script a partir de las tareas
  //    (fondo blanco/rojo), sin relación con el flujo.
  const filaPorcentaje = tabla.fila + 3;
  columnas.forEach(function (col, i) {
    const integrante = integrantes[i];
    sheet.getRange(filaPorcentaje, col).setBackground(COLOR_POR_INTEGRANTE[integrante] || null);
  });
}

// Aplica el flujo actualmente seleccionado en cada una de las 16 tablas
// (útil para forzar de una sola vez el texto/color correcto, por
// ejemplo justo después de instalar los selectores).
function aplicarFlujoATodasLasTablas() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  obtenerCeldasFlujo().forEach(function (tabla) {
    aplicarFlujoATabla(sheet, tabla);
  });

  SpreadsheetApp.getActive().toast(
    "Flujo vigente reaplicado en las 16 tablas.",
    "Flujos",
    5
  );
}

//========================================================================
// 13-BIS) SELECTOR DE ENCARGADO (menu desplegable Fran / Juan / Luis)
//========================================================================
//
// Cada una de las 16 tablas tiene, encima de la celda "Flujo", una celda
// "Encargado" (por ejemplo C8, I8, O8, U8, C27, ...) y, justo debajo,
// la celda que guarda el nombre elegido (C9, I9, O9, U9, ...). Esa celda
// "Encargado" esta SIEMPRE 4 filas arriba de la celda "Flujo" de la
// misma tabla, y su columna es SIEMPRE la columna izquierda de la tabla
// (colIzquierda). Se reutiliza obtenerCeldasFlujo() para no duplicar el
// patron de las 16 tablas: a partir de cada {fila, colIzquierda} de esa
// lista se calculan la fila del encabezado "Encargado" y la fila de la
// celda de valor.
//
// La celda de VALOR (debajo de "Encargado") es un menu desplegable
// (validacion de datos) con las opciones "Fran", "Juan" y "Luis" -- igual
// que el selector de Flujo. Al elegir un integrante, el trigger onEdit(e)
// llama a aplicarEncargadoATabla(sheet, tabla), que:
//   - guarda el nombre elegido en la celda de valor (ya lo hace el propio
//     desplegable al seleccionar),
//   - pinta tanto la celda "Encargado" como la celda de valor con el
//     color fijo de ese integrante (el mismo mapa COLOR_POR_INTEGRANTE
//     que ya usa el selector de Flujo, asi los colores son siempre
//     consistentes en toda la hoja).
// No se toca ninguna otra celda de la tabla.

// Genera, a partir de las 16 tablas de obtenerCeldasFlujo(), la lista de
// celdas "Encargado" (encabezado + valor) de cada una.
function obtenerCeldasEncargado() {
  return obtenerCeldasFlujo().map(function (tabla) {
    return {
      filaHeader: tabla.fila - 4,   // fila de la celda "Encargado"
      filaValor: tabla.fila - 3,    // fila de la celda con el nombre elegido
      col: tabla.colIzquierda       // misma columna para encabezado y valor
    };
  });
}

// Opciones del desplegable "Encargado Gestión". A propósito NO se usa
// Object.keys(COLOR_POR_INTEGRANTE) (que incluye a "Maria", agregada
// solo para el bloque de 4 integrantes de Innovación en el selector de
// Flujo/Partes): el "Encargado Gestión" -la persona responsable de
// subir el informe final al Aula Intranet- es siempre una de estas 3
// personas, sin importar si la tabla es de 3 o de 4 integrantes.
const OPCIONES_ENCARGADO_GESTION = ["Fran", "Juan", "Luis"];

// Instala (o repara) el desplegable "Fran / Juan / Luis" en las 16
// celdas de valor de "Encargado". Solo agrega la validacion de datos
// (lo que hace aparecer el triangulo de desplegable en la esquina de la
// celda); no cambia ningun valor ni color existente. Se llama sola desde
// onOpen(), asi que no hace falta ejecutarla a mano ni pasar por ningun
// menu: el desplegable queda instalado apenas se abre la hoja.
function configurarSelectoresDeEncargado() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const opciones = OPCIONES_ENCARGADO_GESTION; // ["Fran", "Juan", "Luis"] — sin Maria
  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(opciones, true)
    .setAllowInvalid(false)
    .build();

  const celdasEncargado = obtenerCeldasEncargado();
  const ultimaFila = sheet.getMaxRows();

  // 1) LIMPIEZA: antes de reinstalar, se quita CUALQUIER validación de
  // datos que haya quedado en las columnas donde vive "Encargado"
  // (colIzquierda de cada bloque: C, J, P, V, AB), sin importar su
  // origen (arrastrar el desplegable con el tirador de relleno, una
  // versión anterior del script con otro ancho de bloque en Innovación,
  // copiar/pegar celdas, etc.). Antes este código solo AGREGABA la
  // validación en la celda correcta y nunca quitaba las que hubiera
  // fuera de lugar, así que esas validaciones "fantasma" quedaban para
  // siempre — por eso el desplegable de Encargado aparecía también en
  // celdas fuera de las tablas. Se limpia la columna COMPLETA (no solo
  // la celda de valor) porque "Encargado" es lo único que debería tener
  // este tipo de validación en esas columnas.
  const columnasUnicas = Array.from(new Set(celdasEncargado.map(function (c) { return c.col; })));
  columnasUnicas.forEach(function (col) {
    sheet.getRange(1, col, ultimaFila, 1).clearDataValidations();
  });

  // 2) Reinstalar la validación SOLO en la celda exacta de valor de
  // "Encargado" de cada una de las 20 tablas (3 o 4 integrantes), salvo
  // en los bloques cuya asignatura ya no existe (ver
  // bloqueSinAsignaturaActiva): esos quedan sin desplegable, ya
  // limpiados por el paso 1 de arriba.
  celdasEncargado.forEach(function (celdas) {
    if (bloqueSinAsignaturaActiva(sheet, celdas.col)) return;
    sheet.getRange(celdas.filaValor, celdas.col).setDataValidation(regla);
  });
}

// FUNCION UNICA Y PARAMETRIZABLE que reutilizan las 16 tablas: dado un
// objeto {filaHeader, filaValor, col} que describe el "Encargado" de UNA
// tabla, lee el nombre elegido en la celda de valor y pinta esa celda y
// la celda "Encargado" de arriba con el color fijo del integrante.
function aplicarEncargadoATabla(sheet, celdas) {
  const celdaValor = sheet.getRange(celdas.filaValor, celdas.col);
  const integrante = String(celdaValor.getValue()).trim();

  const color = COLOR_POR_INTEGRANTE[integrante];
  if (!color) return; // valor no reconocido o celda vacia: no se toca nada

  sheet.getRange(celdas.filaHeader, celdas.col).setBackground(color);
  celdaValor.setBackground(color);
}

// Aplica el color correspondiente al Encargado actualmente seleccionado
// en cada una de las 16 tablas (util para forzar de una sola vez el
// color correcto, por ejemplo justo despues de instalar los selectores,
// o si se pegaron valores sin pasar por el desplegable).
function aplicarEncargadoATodasLasTablas() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  obtenerCeldasEncargado().forEach(function (celdas) {
    aplicarEncargadoATabla(sheet, celdas);
  });
}

//========================================================================
// 13-TER) SELECTOR DE "TIPO DE ENTREGA" (Un integrante / Todos los integrantes)
//========================================================================
//
// Cada una de las 20 tablas tiene, en la esquina superior izquierda del
// bloque -justo encima de "Tabla N"-, un desplegable "Tipo de entrega"
// con dos opciones:
//   - "Un integrante": comportamiento igual al que ya existía. El
//     Encargado Gestión sube UNA captura (menú "Enviado") y la tabla
//     pasa a Inactiva de inmediato.
//   - "Todos los integrantes": cada integrante de "Parte 1/2/3(/4)"
//     debe marcar su propia entrega con su propia captura (mismo menú
//     "Enviado", pero ahora pide elegir el nombre). La tabla solo pasa
//     a Inactiva cuando TODOS ya lo hicieron, y el correo final se
//     manda a todos los integrantes con las capturas de todos
//     adjuntas.
//
// La celda vive 7 filas arriba de la celda "Flujo" (el título "Tipo de
// entrega") y 6 filas arriba (el valor/desplegable), en la columna
// izquierda del bloque -misma columna que "Eva_N" y "Encargado
// Gestión"-. Esas dos filas están vacías en la plantilla original
// (quedan justo encima de "Tabla N"), así que instalar este selector no
// pisa ningún dato existente. Se reutiliza obtenerCeldasFlujo() para no
// duplicar el patrón de las 20 tablas.
//========================================================================

const TIPO_ENTREGA_UN_INTEGRANTE = "Un integrante";
const TIPO_ENTREGA_TODOS = "Todos los integrantes";
const OPCIONES_TIPO_ENTREGA = [TIPO_ENTREGA_UN_INTEGRANTE, TIPO_ENTREGA_TODOS];

// Genera, a partir de las 20 tablas de obtenerCeldasFlujo(), la lista de
// celdas "Tipo de entrega" (encabezado + valor) de cada una.
function obtenerCeldasTipoEntrega() {
  return obtenerCeldasFlujo().map(function (tabla) {
    return {
      filaHeader: tabla.fila - 7,
      filaValor: tabla.fila - 6,
      col: tabla.colIzquierda
    };
  });
}

// Instala (o repara) el desplegable "Tipo de entrega" en las 20 tablas:
// escribe el título del encabezado (solo si la celda está vacía),
// agrega la validación de datos con las dos opciones y deja
// "Un integrante" como valor por defecto en las celdas que todavía
// estén vacías -así las tablas ya existentes, creadas antes de este
// cambio, se siguen comportando exactamente igual que antes hasta que
// alguien elija explícitamente "Todos los integrantes"-. Se llama sola
// desde onOpen(), igual que el resto de los selectores.
function configurarSelectoresDeTipoEntrega() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(OPCIONES_TIPO_ENTREGA, true)
    .setAllowInvalid(false)
    .build();

  obtenerCeldasTipoEntrega().forEach(function (celdas) {
    const celdaHeader = sheet.getRange(celdas.filaHeader, celdas.col);
    const celdaValor = sheet.getRange(celdas.filaValor, celdas.col);

    // Si el bloque de esta columna ya no tiene una asignatura activa (se
    // eliminó de la hoja), se limpia por completo el recuadro "Tipo de
    // entrega" que hubiera quedado ahí (texto, desplegable, fondo y
    // bordes) en vez de reinstalarlo, y no se sigue con el resto de este
    // bloque del forEach.
    if (bloqueSinAsignaturaActiva(sheet, celdas.col)) {
      celdaHeader.clearDataValidations().clearContent().setBackground(null)
        .setBorder(false, false, false, false, false, false);
      celdaValor.clearDataValidations().clearContent().setBackground(null)
        .setBorder(false, false, false, false, false, false);
      return;
    }

    if (String(celdaHeader.getValue()).trim() === "") {
      celdaHeader.setValue("Tipo de entrega");
    }

    // Encabezado "Tipo de entrega": centrado, 10px, negrita, fondo
    // #4285f4 (mismo azul que la casilla del valor, para que el
    // recuadro se vea como una sola unidad visual), letra NEGRA (se
    // mantiene siempre en negro mientras la evaluación está activa,
    // sin importar el Tipo de Evaluación de esa tabla — ver
    // aplicarTipoDeEvaluacionATabla(), que nunca tiñe este recuadro con
    // la escala de colores de la asignatura), y con los 4 bordes
    // visibles en negro (recuadro exterior).
    celdaHeader
      .setFontWeight("bold")
      .setFontSize(10)
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground("#4285f4")
      .setFontColor("#000000")
      .setBorder(true, true, true, true, false, false, "black", SpreadsheetApp.BorderStyle.SOLID);

    celdaValor.setDataValidation(regla);

    if (String(celdaValor.getValue()).trim() === "") {
      celdaValor.setValue(TIPO_ENTREGA_UN_INTEGRANTE);
    }

    // Casilla del desplegable (valor elegido: "Un integrante" / "Todos
    // los integrantes"): centrada, 10px, fondo #4285f4, letra NEGRA
    // (misma regla que el encabezado: se mantiene en negro mientras la
    // evaluación está activa), y también con los 4 bordes visibles en
    // negro (mismo recuadro exterior que el encabezado).
    celdaValor
      .setFontSize(10)
      .setFontWeight("normal")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle")
      .setBackground("#4285f4")
      .setFontColor("#000000")
      .setBorder(true, true, true, true, false, false, "black", SpreadsheetApp.BorderStyle.SOLID);
  });
}

// Devuelve "Un integrante" o "Todos los integrantes" para la tabla del
// vínculo dado. Si la celda está vacía o con un valor no reconocido
// (por ejemplo, tablas creadas antes de este cambio y todavía no
// abiertas ni una vez, así que configurarSelectoresDeTipoEntrega() no
// alcanzó a rellenarlas), se asume "Un integrante" para mantener el
// comportamiento anterior sin sorpresas.
function obtenerTipoDeEntregaDeTabla(sheet, vinculo) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const celdas = obtenerCeldasTipoEntrega()[idx];
  if (!celdas) return TIPO_ENTREGA_UN_INTEGRANTE;

  const valor = String(sheet.getRange(celdas.filaValor, celdas.col).getDisplayValue() || "").trim();
  return (valor === TIPO_ENTREGA_TODOS) ? TIPO_ENTREGA_TODOS : TIPO_ENTREGA_UN_INTEGRANTE;
}

// Devuelve el rango (2 filas x 1 columna: encabezado + valor) del
// recuadro "Tipo de entrega" de la tabla del vínculo dado. Se usa para
// que ese recuadro también pase a escala de grises (y se pueda
// restaurar) junto con el resto de la tabla al marcarla como
// Inactiva/Activa, ya que vive un poco por encima del rango principal
// de la tabla (vinculo.rangoSheet) y por eso no queda incluido ahí.
function obtenerRangoTipoEntregaDeTabla(sheet, vinculo) {
  if (!vinculo.filaTitulo || !vinculo.columnaAsignatura || vinculo.filaTitulo <= 1) return null;
  return sheet.getRange(vinculo.filaTitulo - 1, vinculo.columnaAsignatura, 2, 1);
}

// Trigger simple onEdit: se dispara solo (sin instalar nada) cada vez
// que alguien edita una celda a mano, incluyendo al elegir una opción
// del desplegable de Flujo. Detecta si la celda editada es una de las
// 16 celdas "Flujo" y, si lo es, actualiza ÚNICAMENTE esa tabla. No usa
// DriveApp/DocumentApp, así que funciona sin problemas como trigger
// simple (no requiere autorización adicional ni instalarlo aparte).
function onEdit(e) {
  try {
    const rango = e && e.range;
    if (!rango) return;
    if (rango.getNumRows() !== 1 || rango.getNumColumns() !== 1) return;

    const sheet = rango.getSheet();
    if (sheet.getName() !== SHEET_NAME) return;

    const fila = rango.getRow();
    const col = rango.getColumn();

    // --- Caso 0: celda dentro de la matriz "Tipo de Evaluacion" ---
    // Si la celda editada es una de las celdas "Grupal"/"Individual" de
    // la matriz de Hoja 4, se recalcula el color de TODAS las tablas
    // (son solo 20, y así queda consistente sin tener que reconstruir
    // manualmente a qué tabla exacta corresponde esa celda).
    try {
      const matrizTipoEval = obtenerMatrizTipoEvaluacion(sheet);
      if (matrizTipoEval && celdaPerteneceAMatrizTipoEvaluacion(matrizTipoEval, fila, col)) {
        aplicarTipoDeEvaluacionATodasLasTablas();
        return;
      }
    } catch (errTipoEval) {
      Logger.log("Error aplicando Tipo de Evaluación desde onEdit: " + errTipoEval);
    }

    // --- Caso 1: selector de Flujo (A/B/C) ---
    const tablaFlujo = obtenerCeldasFlujo().find(function (t) {
      return t.fila === fila && t.colMedio === col;
    });

    if (tablaFlujo) {
      aplicarFlujoATabla(sheet, tablaFlujo);

      // Si el Flujo cambia mientras la tabla está activa y ya había
      // entregas individuales parciales guardadas (modo "Todos los
      // integrantes"), se limpian: los nombres de Parte 1/2/3(/4) ya
      // no son los mismos, así que esas marcas dejaron de tener
      // sentido.
      try {
        const idxFlujo = obtenerCeldasFlujo().indexOf(tablaFlujo);
        const vinculoFlujo = obtenerVinculos(sheet).find(function (v) {
          return parseInt(v.numeroTabla, 10) - 1 === idxFlujo;
        });
        if (vinculoFlujo && obtenerEstadoTabla(vinculoFlujo) !== "Inactiva") {
          limpiarEntregasIndividualesDeTabla(sheet, vinculoFlujo);
        }
      } catch (err) {
        Logger.log("No se pudo limpiar el progreso individual tras cambiar el Flujo: " + err);
      }

      return;
    }

    // --- Caso 1-bis: selector de Encargado (Fran/Juan/Luis) ---
    const tablaEncargado = obtenerCeldasEncargado().find(function (t) {
      return t.filaValor === fila && t.col === col;
    });

    if (tablaEncargado) {
      aplicarEncargadoATabla(sheet, tablaEncargado);
      return;
    }

    // --- Caso 1-ter: selector Activo/Inactivo ("Notificar tarea
    // pendiente" o "Notificar para enviar el informe") de la tabla de
    // Recordatorios. Verde si Activo, rojo si Inactivo.
    if (
      (col === COL_NOTIFICAR_RECORDATORIOS || col === COL_NOTIFICAR_ENVIO_INFORME) &&
      fila > FILA_ENCABEZADO_RECORDATORIOS
    ) {
      aplicarColorNotificar(rango);
      return;
    }

    // --- Caso 1-quater: selector de Tipo de entrega (Un integrante /
    // Todos los integrantes). Si se cambia el tipo mientras la tabla
    // está activa y ya había entregas individuales parciales
    // guardadas, se limpian (ticks ✅ + registro interno), ya que
    // dejaron de tener sentido con el nuevo modo elegido.
    const tablaTipoEntrega = obtenerCeldasTipoEntrega().find(function (t) {
      return t.filaValor === fila && t.col === col;
    });

    if (tablaTipoEntrega) {
      try {
        const idxTipo = obtenerCeldasTipoEntrega().indexOf(tablaTipoEntrega);
        const vinculoTipo = obtenerVinculos(sheet).find(function (v) {
          return parseInt(v.numeroTabla, 10) - 1 === idxTipo;
        });
        if (vinculoTipo && obtenerEstadoTabla(vinculoTipo) !== "Inactiva") {
          limpiarEntregasIndividualesDeTabla(sheet, vinculoTipo);
        }
      } catch (err) {
        Logger.log("No se pudo limpiar el progreso individual tras cambiar el Tipo de entrega: " + err);
      }
      return;
    }

    // --- Caso 2: se borró el enlace debajo de "Informe" ---
    revertirEntregaSiSeEliminaElEnlace(e, sheet, rango, fila, col);

  } catch (err) {
    // Los triggers simples no deben lanzar errores hacia el usuario.
    Logger.log("Error en onEdit: " + err);
  }
}

// Detecta si la celda editada es la celda de ID/enlace ubicada
// inmediatamente debajo de una celda "Informe", y si quedó VACÍA
// después de la edición. En ese caso, si la tabla correspondiente
// estaba marcada como "Inactiva" (ya entregada), revierte ese estado:
//   1. La desmarca como Inactiva (borra el registro interno y la nota
//      en la celda "Informe").
//   2. Restaura los colores originales de la tabla, guardados justo
//      antes de que se aplicara la escala de grises al momento de la
//      entrega (ver guardarComprobanteYEnviar()).
// Si la celda no corresponde a un informe, si quedó con contenido, o
// si la tabla no estaba marcada como Inactiva, no hace nada.
function revertirEntregaSiSeEliminaElEnlace(e, sheet, rango, fila, col) {

  if (fila <= 1) return; // no hay fila arriba: no puede ser una celda de ID

  const celdaSuperior = sheet.getRange(fila - 1, col);
  const textoSuperior = String(celdaSuperior.getDisplayValue()).trim();

  if (textoSuperior !== TEXTO_BOTON_CREAR_INFORME) return; // no es la celda de ID de un informe

  const valorActual = String(rango.getDisplayValue()).trim();
  if (valorActual !== "") return; // sólo actuamos cuando el enlace fue eliminado (celda vacía)

  const valorAnterior = String((e && e.oldValue) || "").trim();
  if (valorAnterior === "") return; // no había enlace antes: no hay nada que revertir

  const idAnterior = extraerIdDocumentoDesdeCelda(valorAnterior);
  if (idAnterior === "") return;

  const vinculos = obtenerVinculos(sheet);
  const vinculo = vinculos.find(v => v.celdaId.getA1Notation() === rango.getA1Notation());
  if (!vinculo) return;

  const props = PropertiesService.getScriptProperties();
  const claveEstado = PREFIJO_ESTADO_TABLA + idAnterior + "::" + vinculo.numeroTabla;

  if (props.getProperty(claveEstado) !== "Inactiva") {
    return; // la tabla no estaba marcada como entregada: no hay nada que revertir
  }

  // 1) Restaurar los colores originales guardados antes de la entrega.
  restaurarColoresOriginalesDeTabla(vinculo, idAnterior);

  // 1-bis) Quitar el texto "Inactiva" de la celda superior derecha del
  // encabezado (vuelve a quedar vacía, como antes de la entrega).
  try {
    const celdaEncabezado = obtenerCeldaEncabezadoDerecha(vinculo);
    if (celdaEncabezado) {
      celdaEncabezado.clearContent();
    }
  } catch (err) {
    Logger.log("No se pudo limpiar 'Inactiva' del encabezado al revertir la entrega: " + err);
  }

  // 2) Desmarcar la tabla como Inactiva.
  props.deleteProperty(claveEstado);

  try {
    vinculo.celdaBoton.clearNote();
  } catch (err) {
    Logger.log("No se pudo limpiar la nota de estado Inactiva: " + err);
  }

  // 2-bis) Si la tabla era "Todos los integrantes", limpiar el
  // registro interno de entregas individuales y los "✅" de los
  // encabezados "Parte 1/2/3(/4)" (no aplica al flujo de un solo
  // integrante, que no guarda nada de esto; ahí simplemente no hace
  // nada).
  try {
    limpiarEntregasIndividualesDeTabla(sheet, vinculo);
  } catch (err) {
    Logger.log("No se pudo limpiar el progreso individual al revertir la entrega: " + err);
  }

  // 3) Restablecer de inmediato el funcionamiento normal del Estado de
  // Riesgo (sin esperar al próximo ciclo del sync de 1 minuto), ya que
  // obtenerEstadoTabla(vinculo) ya no devolverá "Inactiva" tras borrar
  // la propiedad anterior.
  try {
    const dataActual = vinculo.rangoSheet.getDisplayValues();
    const fondosActual = vinculo.rangoSheet.getBackgrounds();
    actualizarAvanceYRiesgo(vinculo.rangoSheet, dataActual, fondosActual, vinculo);
  } catch (err) {
    Logger.log("No se pudo recalcular Avance/Riesgo tras revertir la entrega: " + err);
  }

  marcarEstado(
    vinculo,
    "↩️ Entrega revertida (se eliminó el enlace del informe): " + formatearFecha(new Date())
  );

  SpreadsheetApp.getActive().toast(
    "Se eliminó el enlace del informe: la tabla " + vinculo.numeroTabla +
    " fue desmarcada como entregada y sus colores originales fueron restaurados.",
    "Reversión de entrega",
    6
  );

}

// Ubica el vínculo correspondiente a la celda "Crear formato informe"
// actualmente seleccionada. Devuelve { vinculo } o { error } (mensaje
// ya listo para mostrar).
function obtenerVinculoDeCeldaActiva() {

  const sheet = SpreadsheetApp.getActiveSheet();

  if (sheet.getName() !== SHEET_NAME) {
    return { error: "Debes ubicarte en la hoja \"" + SHEET_NAME + "\" y seleccionar una celda \"" + TEXTO_BOTON_CREAR_INFORME + "\"." };
  }

  const celda = sheet.getActiveCell();
  const valorCelda = String(celda.getDisplayValue()).trim();

  if (valorCelda !== TEXTO_BOTON_CREAR_INFORME) {
    return { error: "La celda seleccionada no es \"" + TEXTO_BOTON_CREAR_INFORME + "\". Selecciona esa celda e inténtalo de nuevo." };
  }

  const vinculos = obtenerVinculos(sheet);
  const a1Click = celda.getA1Notation();
  const vinculo = vinculos.find(v => v.celdaBoton.getA1Notation() === a1Click);

  if (!vinculo) {
    return { error: "No se pudo armar el vínculo de esta celda (revisa que existan el \"Rango:\" y el título \"Tabla N\" en las posiciones esperadas)." };
  }

  return { vinculo: vinculo };

}

// Llamado desde el menú: toma la celda activa y, si es un botón válido,
// ejecuta el mismo flujo que el clic automático.
function crearInformeDesdeCeldaActiva() {

  const resultado = obtenerVinculoDeCeldaActiva();

  if (resultado.error) {
    SpreadsheetApp.getUi().alert(resultado.error);
    return;
  }

  crearInformeDesdeBoton(resultado.vinculo);

}


//========================================================================
// 12-BIS) FLUJO "ENVIADO" (📄 Menu Informes → "Enviado")
//========================================================================
//  Se dispara seleccionando la celda "Informe" de una tabla y luego
//  usando el menú 📄 Menu Informes → "Enviado". Hace lo siguiente:
//
//   1. Valida que exista un informe para esa tabla comprobando que la
//      celda de abajo de "Informe" tenga un link guardado (si está
//      vacía, avisa y no continúa).
//   2. Abre un diálogo modal donde se debe adjuntar una captura de
//      pantalla como comprobante de que el archivo fue subido al Aula
//      Intranet, con botones "Guardar" y "Cancelar".
//   3. Al pinchar "Guardar":
//        a) Envía un correo de confirmación de entrega a cada
//           integrante de esa tabla (los 3 nombres de "Parte 1/2/3 -
//           Encargado: NOMBRE"), buscando su correo en la sección
//           individual (columnas "Nombre"/"Correo", ej. AA6:AB9).
//        b) Marca la tabla como "Inactiva" (uso interno del código,
//           guardado en las Propiedades del Script + una nota en la
//           celda "Informe"; NO afecta la sincronización automática de
//           1 minuto, que sigue corriendo igual que siempre para esa
//           tabla).
//        c) Convierte toda la tabla a escala de grises (se respeta el
//           contraste relativo de cada celda, solo se le quita el
//           color).
//   4. Al pinchar "Cancelar": el diálogo se cierra sin hacer nada de lo
//      anterior (no se envía correo, no cambia el estado, no se
//      aplica el gris). No afecta ninguna otra acción ya realizada en
//      la hoja.
//========================================================================

// Remitente que se usa al enviar el correo de confirmación de entrega.
// IMPORTANTE: para que el correo salga realmente desde esta dirección,
// debe estar configurada como alias verificado ("Enviar correo como")
// en la cuenta de Gmail que ejecuta el script. Si no lo está, Gmail
// igual enviará el correo, pero usando como remitente la cuenta real
// que ejecuta el script.
const REMITENTE_CORREO_ENVIADO = "TU_CORREO_REMITENTE";

// Nombre visible del remitente para TODOS los correos que envía el
// script (recordatorios y confirmación de evaluación enviada), en vez
// de mostrar solo la dirección cruda. Ayuda a que el destinatario (y
// el filtro de spam de Gmail) reconozca el remitente como algo
// legítimo y consistente.
const NOMBRE_REMITENTE_VISIBLE = "Control de Entregas";

// Prefijo de la propiedad de script que guarda el estado interno
// (Activa/Inactiva) de cada tabla, una vez que se marca como enviada.
const PREFIJO_ESTADO_TABLA = "ESTADO_TABLA::";

// Prefijo de la propiedad de script que guarda los colores originales
// (fondo + color de fuente) de una tabla, tomados justo ANTES de
// convertirla a escala de grises al marcarla como "Enviado". Sirven
// para poder restaurarlos automáticamente si más adelante se revierte
// la entrega (ver revertirEntregaSiSeEliminaElEnlace()).
const PREFIJO_COLORES_ORIGINALES = "COLORES_ORIGINALES::";

// ------------------------------------------------------------------
// COLA DE ENVÍO DE NOTIFICACIONES — corrección (ago-2026)
// ------------------------------------------------------------------
// guardarComprobanteYEnviar() se llama desde un diálogo modal, vía
// google.script.run. Ese tipo de llamada SIEMPRE se ejecuta con la
// identidad de quien hace clic en "Guardar" en ese momento, no con la
// de Francisca. GmailApp.sendEmail(..., {from: REMITENTE_CORREO_ENVIADO})
// solo funciona si la cuenta que EJECUTA el script es exactamente esa
// dirección (o la tiene agregada y verificada como alias "Enviar correo
// como"). Por eso, cuando abría y guardaba Francisca, el correo salía
// bien; cuando lo hacía cualquier otra cuenta, Gmail rechazaba el envío
// -y el try/catch de abajo se lo tragaba en silencio, sin avisar-.
//
// Solución: en vez de enviar el correo en el momento del clic, se
// encola toda la información necesaria (Propiedades del Script) y es
// el trigger de 1 minuto (sincronizarBidireccional -> procesarColaEnvios)
// el que hace el envío real. Los triggers instalables SIEMPRE se
// ejecutan con la identidad de quien los instaló (Francisca, mediante
// configurarDisparadores()), sin importar qué cuenta tenga la hoja
// abierta, así que "from" siempre coincide y nunca vuelve a fallar.
const PREFIJO_COLA_ENVIO = "COLA_ENVIO::";

// Punto de entrada del ítem de menú "Enviado".
function iniciarFlujoEnviado() {

  const resultado = obtenerVinculoDeCeldaActiva();

  if (resultado.error) {
    SpreadsheetApp.getUi().alert(resultado.error);
    return;
  }

  const vinculo = resultado.vinculo;

  // Validación: solo se verifica que exista un link guardado debajo de
  // la celda "Informe" (no se valida nada más sobre el documento).
  const valorCeldaId = String(vinculo.celdaId.getDisplayValue()).trim();

  if (valorCeldaId === "") {
    SpreadsheetApp.getUi().alert(
      "Todavía no existe un informe para esta tabla. Primero usa " +
      "\"Crear formato informe (celda seleccionada)\" y vuelve a intentarlo."
    );
    return;
  }

  if (obtenerEstadoTabla(vinculo) === "Inactiva") {
    SpreadsheetApp.getUi().alert("Esta tabla ya fue marcada como enviada anteriormente.");
    return;
  }

  // Bifurcación según el desplegable "Tipo de entrega" de esa tabla
  // (ver sección 13-TER). Si no se pudo determinar la hoja por algún
  // motivo, se asume "Un integrante" (comportamiento anterior).
  const sheetActiva = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  const tipoEntrega = sheetActiva
    ? obtenerTipoDeEntregaDeTabla(sheetActiva, vinculo)
    : TIPO_ENTREGA_UN_INTEGRANTE;

  if (tipoEntrega === TIPO_ENTREGA_TODOS) {
    mostrarDialogoComprobanteIndividual(sheetActiva, vinculo);
  } else {
    mostrarDialogoComprobanteEnvio(vinculo);
  }

}

// Muestra el diálogo modal para adjuntar la captura de pantalla.
function mostrarDialogoComprobanteEnvio(vinculo) {

  const a1Boton = vinculo.celdaBoton.getA1Notation();
  const html = HtmlService
    .createHtmlOutput(construirHtmlDialogoComprobante(a1Boton, vinculo.numeroTabla))
    .setWidth(440)
    .setHeight(560);

  SpreadsheetApp.getUi().showModalDialog(html, "Comprobante de envío");

}

// Arma el HTML del diálogo (sin depender de un archivo .html aparte):
// encabezado con color, zona de "arrastrar y soltar" la captura,
// chip con el nombre del archivo elegido, vista previa, y botones con
// estado de carga (spinner) mientras se guarda/envía.
function construirHtmlDialogoComprobante(a1Boton, numeroTabla) {

  return "" +
    "<style>" +
    "  *{box-sizing:border-box;}" +
    "  body{font-family:'Google Sans',Roboto,Arial,sans-serif;margin:0;padding:0;color:#202124;background:#fff;overflow-y:auto;}" +
    "  .encabezado{background:linear-gradient(135deg,#4285F4,#34A2F4);padding:18px 24px;}" +
    "  .encabezado h2{margin:0;font-size:16px;color:#fff;font-weight:600;}" +
    "  .encabezado span{font-size:12px;color:#e8f0fe;}" +
    "  .contenido{padding:20px 24px 22px;}" +
    "  .subtitulo{font-size:13px;color:#5f6368;line-height:1.5;margin:0 0 16px;}" +
    "  .zona-carga{display:block;width:100%;position:relative;border:2px dashed #c7d2e0;border-radius:10px;padding:26px 14px;text-align:center;cursor:pointer;background:#f8f9fb;transition:border-color .15s,background .15s;}" +
    "  .zona-carga:hover{border-color:#4285F4;background:#f0f6ff;}" +
    "  .zona-carga.arrastrando{border-color:#4285F4;background:#eaf1ff;}" +
    "  .zona-carga input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%;}" +
    "  .zona-carga svg{width:30px;height:30px;margin-bottom:6px;}" +
    "  .texto-principal{font-size:13px;color:#3c4043;font-weight:500;}" +
    "  .texto-secundario{font-size:11px;color:#80868b;margin-top:2px;}" +
    "  .chip-archivo{display:none;align-items:center;gap:8px;margin-top:12px;padding:9px 12px;background:#e8f0fe;border-radius:8px;font-size:12px;color:#1967d2;}" +
    "  .chip-archivo .icono{font-size:14px;}" +
    "  .chip-archivo .nombre{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}" +
    "  .chip-archivo .quitar{cursor:pointer;color:#5f6368;font-weight:bold;padding:0 4px;}" +
    "  .chip-archivo .quitar:hover{color:#d93025;}" +
    "  #previsualizacion{max-width:100%;max-height:170px;display:none;margin-top:12px;border-radius:8px;border:1px solid #e0e0e0;}" +
    "  #mensajeError{display:block;width:100%;clear:both;min-height:16px;margin-top:12px;font-size:12px;line-height:1.4;word-break:break-word;}" +
    "  .botones{margin-top:22px;display:flex;justify-content:flex-end;gap:10px;}" +
    "  button{padding:9px 18px;border-radius:6px;border:1px solid #dadce0;cursor:pointer;font-size:13px;font-weight:500;background:#fff;color:#3c4043;transition:background .15s;}" +
    "  button:hover{background:#f1f3f4;}" +
    "  #btnGuardar{background:#4285F4;color:#fff;border-color:#4285F4;display:inline-flex;align-items:center;gap:7px;}" +
    "  #btnGuardar:hover{background:#3367d6;}" +
    "  button:disabled{opacity:.6;cursor:default;}" +
    "  .spinner{width:13px;height:13px;border:2px solid rgba(255,255,255,.5);border-top-color:#fff;border-radius:50%;display:none;animation:girar .7s linear infinite;}" +
    "  @keyframes girar{to{transform:rotate(360deg);}}" +
    "</style>" +
    "<div class='encabezado'>" +
    "  <h2>📨 Marcar evaluación como enviada</h2>" +
    "  <span>Tabla " + numeroTabla + "</span>" +
    "</div>" +
    "<div class='contenido'>" +
    "  <p class='subtitulo'>Adjunta una captura de pantalla como comprobante de que el " +
    "archivo fue subido al Aula Intranet.</p>" +
    "  <label class='zona-carga' id='zonaCarga'>" +
    "    <input type='file' id='archivo' accept='image/*'>" +
    "    <svg viewBox='0 0 24 24' fill='none' stroke='#4285F4' stroke-width='1.6' stroke-linecap='round' stroke-linejoin='round'>" +
    "      <path d='M12 16V4M12 4l-4 4M12 4l4 4'/><path d='M4 16v2a2 2 0 002 2h12a2 2 0 002-2v-2'/>" +
    "    </svg>" +
    "    <div class='texto-principal'>Haz clic para elegir una imagen</div>" +
    "    <div class='texto-secundario'>o arrástrala aquí — PNG, JPG</div>" +
    "  </label>" +
    "  <div class='chip-archivo' id='chipArchivo'>" +
    "    <span class='icono'>🖼️</span>" +
    "    <span class='nombre' id='nombreArchivoTexto'></span>" +
    "    <span class='quitar' id='quitarArchivo' title='Quitar'>✕</span>" +
    "  </div>" +
    "  <img id='previsualizacion'>" +
    "  <div id='mensajeError'></div>" +
    "  <div class='botones'>" +
    "    <button id='btnCancelar' type='button'>Cancelar</button>" +
    "    <button id='btnGuardar' type='button'>" +
    "      <span class='spinner' id='spinner'></span>" +
    "      <span id='textoGuardar'>Guardar</span>" +
    "    </button>" +
    "  </div>" +
    "</div>" +
    "<script>" +
    "  var a1Boton = '" + a1Boton + "';" +
    "  var archivoBase64 = null, archivoMime = null, archivoNombre = null;" +
    "  var zonaCarga = document.getElementById('zonaCarga');" +
    "  var mensajeError = document.getElementById('mensajeError');" +
    "  function mostrarError(msg){ mensajeError.style.color = '#d93025'; mensajeError.textContent = msg; }" +
    "  function limpiarError(){ mensajeError.textContent = ''; }" +
    "  function procesarArchivo(file){" +
    "    if (!file.type || file.type.indexOf('image/') !== 0) { mostrarError('El archivo debe ser una imagen.'); return; }" +
    "    var reader = new FileReader();" +
    "    reader.onload = function(evt){" +
    "      var resultado = evt.target.result;" +
    "      archivoBase64 = resultado.split(',')[1];" +
    "      archivoMime = file.type || 'image/png';" +
    "      archivoNombre = file.name || 'comprobante.png';" +
    "      document.getElementById('nombreArchivoTexto').textContent = archivoNombre;" +
    "      document.getElementById('chipArchivo').style.display = 'flex';" +
    "      var img = document.getElementById('previsualizacion');" +
    "      img.src = resultado;" +
    "      img.style.display = 'block';" +
    "      limpiarError();" +
    "    };" +
    "    reader.readAsDataURL(file);" +
    "  }" +
    "  document.getElementById('archivo').addEventListener('change', function(e){" +
    "    var file = e.target.files[0];" +
    "    if (file) procesarArchivo(file);" +
    "  });" +
    "  zonaCarga.addEventListener('dragover', function(e){ e.preventDefault(); zonaCarga.classList.add('arrastrando'); });" +
    "  zonaCarga.addEventListener('dragleave', function(){ zonaCarga.classList.remove('arrastrando'); });" +
    "  zonaCarga.addEventListener('drop', function(e){" +
    "    e.preventDefault();" +
    "    zonaCarga.classList.remove('arrastrando');" +
    "    if (e.dataTransfer.files && e.dataTransfer.files[0]) procesarArchivo(e.dataTransfer.files[0]);" +
    "  });" +
    "  document.getElementById('quitarArchivo').addEventListener('click', function(e){" +
    "    e.preventDefault(); e.stopPropagation();" +
    "    archivoBase64 = null; archivoMime = null; archivoNombre = null;" +
    "    document.getElementById('archivo').value = '';" +
    "    document.getElementById('chipArchivo').style.display = 'none';" +
    "    document.getElementById('previsualizacion').style.display = 'none';" +
    "  });" +
    "  document.getElementById('btnCancelar').addEventListener('click', function(){" +
    "    google.script.host.close();" +
    "  });" +
    "  document.getElementById('btnGuardar').addEventListener('click', function(){" +
    "    if (!archivoBase64) { mostrarError('Debes adjuntar una captura de pantalla antes de guardar.'); return; }" +
    "    document.getElementById('btnGuardar').disabled = true;" +
    "    document.getElementById('btnCancelar').disabled = true;" +
    "    document.getElementById('spinner').style.display = 'inline-block';" +
    "    document.getElementById('textoGuardar').textContent = 'Guardando...';" +
    "    mensajeError.style.color = '#5f6368';" +
    "    mensajeError.textContent = 'Enviando notificaciones a los integrantes...';" +
    "    google.script.run" +
    "      .withSuccessHandler(function(){ google.script.host.close(); })" +
    "      .withFailureHandler(function(err){" +
    "        mostrarError('Error: ' + (err && err.message ? err.message : err));" +
    "        document.getElementById('btnGuardar').disabled = false;" +
    "        document.getElementById('btnCancelar').disabled = false;" +
    "        document.getElementById('spinner').style.display = 'none';" +
    "        document.getElementById('textoGuardar').textContent = 'Guardar';" +
    "      })" +
    "      .guardarComprobanteYEnviar(a1Boton, archivoBase64, archivoMime, archivoNombre);" +
    "  });" +
    "</script>";

}

// Función llamada desde el diálogo (botón "Guardar"). Hace todo el
// trabajo del lado del servidor: envía los correos, marca la tabla
// como Inactiva y aplica la escala de grises.
function guardarComprobanteYEnviar(a1Boton, base64Data, mimeType, nombreArchivo) {

  if (!base64Data) {
    throw new Error("Debes adjuntar una captura de pantalla antes de guardar.");
  }

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error("No existe la hoja: " + SHEET_NAME);
  }

  const vinculos = obtenerVinculos(sheet);
  const vinculo = vinculos.find(v => v.celdaBoton.getA1Notation() === a1Boton);

  if (!vinculo) {
    throw new Error("No se pudo ubicar la tabla correspondiente. Cierra este diálogo e inténtalo de nuevo.");
  }

  const blob = Utilities.newBlob(
    Utilities.base64Decode(base64Data),
    mimeType || "image/png",
    nombreArchivo || "comprobante.png"
  );

  const integrantes = obtenerIntegrantesDeTabla(sheet, vinculo); // [{ nombre, correo }, ...]
  const nombreEvaluacion = vinculo.nombrePersonalizado || vinculo.titulo;

  // Datos adicionales que se incluyen en el correo: quien es el
  // responsable de la entrega (el Encargado elegido en el desplegable
  // de la tabla), cuando se envio este correo y cual es la fecha de
  // entrega de la evaluacion (tomada de la celda "Fecha Entrega:" de
  // la misma tabla).
  const nombreEncargado = obtenerEncargadoDeTabla(sheet, vinculo);
  const fechaEnvio = formatearFechaEnvioCorreo(new Date());
  const fechaEntrega = obtenerFechaEntregaDeTabla(sheet, vinculo);

  // NO se envía el correo aquí (ver nota en PREFIJO_COLA_ENVIO más
  // arriba): se encola, y lo envía de verdad el trigger de 1 minuto,
  // que siempre corre con la identidad de Francisca sin importar qué
  // cuenta esté usando la hoja en este momento.
  encolarEnvioComprobante(
    vinculo, integrantes, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, blob
  );

  // Guarda los colores actuales (fondo + fuente) ANTES de aplicar la
  // escala de grises, para poder restaurarlos si más adelante se
  // elimina el enlace del informe y se revierte la entrega.
  guardarColoresOriginalesDeTabla(vinculo);

  marcarTablaInactiva(vinculo);

  // Deja el Estado de Riesgo en "Inactiva" de inmediato (sin esperar al
  // próximo ciclo del sync de 1 minuto), ya que obtenerEstadoTabla(vinculo)
  // ahora devuelve "Inactiva" tras marcarTablaInactiva().
  try {
    const dataActual = vinculo.rangoSheet.getDisplayValues();
    const fondosActual = vinculo.rangoSheet.getBackgrounds();
    actualizarAvanceYRiesgo(vinculo.rangoSheet, dataActual, fondosActual, vinculo);
  } catch (err) {
    Logger.log("No se pudo congelar el Estado de Riesgo al marcar como enviada: " + err);
  }

  aplicarEscalaDeGrisesATabla(sheet, vinculo);

  marcarEstado(
    vinculo,
    "⏳ Comprobante guardado: " + formatearFecha(new Date()) +
    " — la notificación a " + integrantes.length +
    " integrante(s) se enviará en menos de 1 minuto (vía disparador automático)."
  );

  SpreadsheetApp.getActive().toast(
    "Comprobante guardado. La notificación a los integrantes se enviará en menos de 1 minuto.",
    "Enviado",
    6
  );

  return { ok: true, encolado: true };

}

// Guarda en Drive el comprobante (captura de pantalla) y, en las
// Propiedades del Script, todos los datos necesarios para armar y
// enviar después el correo real. El archivo se crea en la cuenta de
// quien está ejecutando esta función (quien hizo clic en "Guardar") y
// se comparte como "cualquiera con el enlace puede ver", para que la
// cuenta que procesa la cola (Francisca, vía el trigger) pueda leerlo
// aunque no sea la dueña del archivo.
function encolarEnvioComprobante(
  vinculo, integrantes, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, blob
) {

  let archivoId = "";

  try {
    const archivo = DriveApp.createFile(blob);
    archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    archivoId = archivo.getId();
  } catch (e) {
    Logger.log(
      "No se pudo guardar el comprobante en Drive para encolar el envío " +
      "(el correo se enviará igual, sin adjunto): " + e
    );
  }

  const datosCola = {
    integrantes: integrantes,
    nombreEvaluacion: nombreEvaluacion,
    nombreEncargado: nombreEncargado,
    fechaEnvio: fechaEnvio,
    fechaEntrega: fechaEntrega,
    archivoId: archivoId,
    numeroTabla: vinculo.numeroTabla
  };

  PropertiesService.getScriptProperties().setProperty(
    PREFIJO_COLA_ENVIO + vinculo.celdaBoton.getA1Notation() + "::" + new Date().getTime(),
    JSON.stringify(datosCola)
  );

}

// Recorre la cola de envíos pendientes (ver PREFIJO_COLA_ENVIO) y manda
// los correos reales. Se llama SIEMPRE desde sincronizarBidireccional(),
// que corre como trigger instalable -> se ejecuta con la identidad de
// quien instaló los disparadores (Francisca, mediante
// configurarDisparadores()), así que "from: REMITENTE_CORREO_ENVIADO"
// siempre coincide con la cuenta real que envía, sin importar qué
// cuenta haya guardado el comprobante.
function procesarColaEnvios() {

  const props = PropertiesService.getScriptProperties();
  const claves = props.getKeys().filter(k => k.indexOf(PREFIJO_COLA_ENVIO) === 0);

  if (claves.length === 0) return;

  Logger.log("Cola de envíos pendientes: " + claves.length);

  claves.forEach(function (clave) {

    try {

      const datos = JSON.parse(props.getProperty(clave));
      const asunto = "Se ha enviado la evaluación " + datos.nombreEvaluacion + ".";

      // Soporta tanto el flujo de un solo integrante (datos.archivoId,
      // un único ID) como el flujo "Todos los integrantes"
      // (datos.archivosIds, un arreglo con un ID por integrante).
      const idsArchivos = (datos.archivosIds && datos.archivosIds.length)
        ? datos.archivosIds
        : (datos.archivoId ? [datos.archivoId] : []);

      const blobs = [];
      idsArchivos.forEach(function (idArchivo) {
        try {
          blobs.push(DriveApp.getFileById(idArchivo).getBlob());
        } catch (e) {
          Logger.log("Cola de envíos: no se pudo leer un comprobante (" + idArchivo + "): " + e);
        }
      });

      // Si viene la asociación nombre <-> archivoId (flujo "Todos los
      // integrantes"), se arma la lista { nombre, blob } para que el
      // correo pueda mostrar, de forma explícita, la captura de CADA
      // integrante junto a su nombre ("Entrega de Luis: [captura]").
      // En el flujo de un solo integrante esto queda vacío y el correo
      // sigue mostrando el texto genérico de siempre.
      const entregasConBlob = [];
      (datos.entregasPorIntegrante || []).forEach(function (entrega) {
        try {
          entregasConBlob.push({
            nombre: entrega.nombre,
            blob: DriveApp.getFileById(entrega.archivoId).getBlob()
          });
        } catch (e) {
          Logger.log(
            "Cola de envíos: no se pudo leer la captura de " + entrega.nombre +
            " (" + entrega.archivoId + "): " + e
          );
        }
      });

      let enviados = 0;

      (datos.integrantes || []).forEach(function (integrante) {
        try {

          const opciones = {
            from: REMITENTE_CORREO_ENVIADO,
            name: NOMBRE_REMITENTE_VISIBLE,
            replyTo: REMITENTE_CORREO_ENVIADO,
            htmlBody: construirCuerpoCorreoHtml(
              integrante.nombre, datos.nombreEvaluacion, datos.nombreEncargado,
              datos.fechaEnvio, datos.fechaEntrega, blobs.length, entregasConBlob
            )
          };

          if (blobs.length > 0) {
            opciones.attachments = blobs;
          }

          if (entregasConBlob.length > 0) {
            const inlineImages = {};
            entregasConBlob.forEach(function (entrega, idx) {
              inlineImages["entrega_" + idx] = entrega.blob;
            });
            opciones.inlineImages = inlineImages;
          }

          GmailApp.sendEmail(
            integrante.correo,
            asunto,
            construirCuerpoCorreoTexto(
              integrante.nombre, datos.nombreEvaluacion, datos.nombreEncargado,
              datos.fechaEnvio, datos.fechaEntrega, blobs.length, entregasConBlob
            ),
            opciones
          );

          enviados++;
          marcarTicketHoja5(integrante.nombre, datos.numeroTabla, TIPO_HOJA5_INFORME_ENVIADO, true);

        } catch (e) {
          Logger.log("Cola de envíos: no se pudo enviar a " + integrante.correo + ": " + e);
          marcarTicketHoja5(integrante.nombre, datos.numeroTabla, TIPO_HOJA5_INFORME_ENVIADO, false);
        }
      });

      Logger.log(
        "Cola de envíos: tabla " + datos.numeroTabla + " -> notificados " +
        enviados + " de " + (datos.integrantes || []).length + "."
      );

      // Intenta borrar los archivos temporales de Drive (uno o varios,
      // según el flujo). Si esta cuenta no es la dueña de alguno (lo
      // creó otra persona), puede fallar; no es grave, simplemente
      // queda ese archivo suelto en el Drive de quien lo subió.
      idsArchivos.forEach(function (idArchivo) {
        try {
          DriveApp.getFileById(idArchivo).setTrashed(true);
        } catch (e) {
          Logger.log("Cola de envíos: no se pudo borrar el archivo temporal (" + idArchivo + "): " + e);
        }
      });

      props.deleteProperty(clave);

    } catch (e) {
      Logger.log("Cola de envíos: error procesando '" + clave + "': " + e);
    }

  });

}

//========================================================================
// 12-TER) FLUJO "ENVIADO" INDIVIDUAL (Tipo de entrega = "Todos los integrantes")
//========================================================================
//
//  Se dispara igual que el flujo normal (celda "Informe" seleccionada +
//  menú 📄 Menu Informes → "Enviado"), pero iniciarFlujoEnviado() lo
//  redirige aquí cuando obtenerTipoDeEntregaDeTabla() devuelve
//  "Todos los integrantes". Diferencias con el flujo de un solo
//  integrante:
//
//   1. El diálogo pide, además de la captura, elegir el nombre de
//      quien está entregando (un desplegable con los integrantes de
//      "Parte 1/2/3(/4)" que todavía no hayan marcado su entrega).
//   2. Cada entrega se guarda por separado (Drive + Propiedades del
//      Script, una clave por integrante) y se marca con un "✅" al
//      final del texto "Parte N -\nEncargado: NOMBRE" de esa columna.
//   3. La tabla NO pasa a Inactiva hasta que TODOS los integrantes
//      hayan marcado su entrega. Recién en ese momento se encola un
//      único correo (mismo mecanismo de cola que el flujo normal, ver
//      PREFIJO_COLA_ENVIO) con las capturas de TODOS adjuntas, y se
//      aplica la escala de grises.
//========================================================================

// Prefijo de la propiedad de script que guarda, por integrante, el
// ID de Drive de su propia captura de comprobante (flujo "Todos los
// integrantes"). Clave completa: PREFIJO_ENTREGA_INDIVIDUAL +
// documentId + "::" + numeroTabla + "::" + nombreIntegrante.
const PREFIJO_ENTREGA_INDIVIDUAL = "ENTREGA_INDIVIDUAL::";

function claveEntregaIndividual(vinculo, nombreIntegrante) {
  return PREFIJO_ENTREGA_INDIVIDUAL + vinculo.documentId + "::" + vinculo.numeroTabla + "::" + nombreIntegrante;
}

// Devuelve, para cada integrante de la tabla, si ya marcó su entrega
// (y con qué archivoId de Drive quedó guardada su captura).
function obtenerEntregasIndividualesDeTabla(vinculo, integrantes) {
  const props = PropertiesService.getScriptProperties();
  return integrantes.map(function (integrante) {
    const archivoId = props.getProperty(claveEntregaIndividual(vinculo, integrante.nombre)) || "";
    return {
      nombre: integrante.nombre,
      correo: integrante.correo,
      archivoId: archivoId,
      entregado: archivoId !== ""
    };
  });
}

function marcarEntregaIndividual(vinculo, nombreIntegrante, archivoId) {
  PropertiesService.getScriptProperties().setProperty(
    claveEntregaIndividual(vinculo, nombreIntegrante), archivoId
  );
}

// Agrega (o quita) el "✅" al final del texto "Parte N -\nEncargado:
// NOMBRE" de la columna que le corresponde a nombreIntegrante dentro de
// esa tabla. No toca el color ni ninguna otra celda.
function marcarTickDeParte(sheet, vinculo, nombreIntegrante, marcado) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const tablaFlujo = obtenerCeldasFlujo()[idx];
  if (!tablaFlujo) return;

  const filaParte = tablaFlujo.fila + 1;
  tablaFlujo.columnas.forEach(function (col) {
    const celda = sheet.getRange(filaParte, col);
    const texto = String(celda.getDisplayValue() || "");
    const m = texto.match(/Encargado:\s*(.+?)\s*(?:✅)?\s*$/i);
    if (!m || m[1].trim() !== nombreIntegrante) return;

    const base = texto.replace(/\s*✅\s*$/, "");
    celda.setValue(marcado ? (base + " ✅") : base);
  });
}

// Quita cualquier "✅" que haya quedado en los encabezados "Parte
// 1/2/3(/4)" de esa tabla (se usa al limpiar el progreso individual:
// cambio de Flujo, cambio de Tipo de entrega, o reversión de entrega).
function quitarTicksDeEncabezadosDeParte(sheet, vinculo) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const tablaFlujo = obtenerCeldasFlujo()[idx];
  if (!tablaFlujo) return;

  const filaParte = tablaFlujo.fila + 1;
  tablaFlujo.columnas.forEach(function (col) {
    const celda = sheet.getRange(filaParte, col);
    const texto = String(celda.getDisplayValue() || "");
    if (/✅/.test(texto)) celda.setValue(texto.replace(/\s*✅\s*$/, ""));
  });
}

// Borra el registro interno (Drive + Propiedades) de todas las
// entregas individuales parciales de esa tabla y quita los "✅" de los
// encabezados. Se llama al cambiar el Flujo o el Tipo de entrega de una
// tabla todavía activa (ver onEdit), para que no queden marcas de
// integrantes que ya no corresponden.
function limpiarEntregasIndividualesDeTabla(sheet, vinculo) {
  const props = PropertiesService.getScriptProperties();
  const integrantes = obtenerIntegrantesDeTabla(sheet, vinculo);

  integrantes.forEach(function (integrante) {
    const clave = claveEntregaIndividual(vinculo, integrante.nombre);
    const archivoId = props.getProperty(clave);
    if (archivoId) {
      try {
        DriveApp.getFileById(archivoId).setTrashed(true);
      } catch (e) {
        Logger.log("No se pudo borrar el comprobante individual huérfano (" + archivoId + "): " + e);
      }
    }
    props.deleteProperty(clave);
  });

  quitarTicksDeEncabezadosDeParte(sheet, vinculo);
}

// Punto de entrada cuando la tabla es "Todos los integrantes": muestra
// el diálogo para que UN integrante puntual marque su propia entrega.
function mostrarDialogoComprobanteIndividual(sheet, vinculo) {

  const integrantes = obtenerIntegrantesDeTabla(sheet, vinculo);

  if (integrantes.length === 0) {
    SpreadsheetApp.getUi().alert(
      "No se pudo identificar a los integrantes de esta tabla (revisa que el " +
      "Flujo esté seleccionado en \"Parte 1/2/3\")."
    );
    return;
  }

  const entregas = obtenerEntregasIndividualesDeTabla(vinculo, integrantes);
  const pendientes = entregas.filter(function (en) { return !en.entregado; });

  if (pendientes.length === 0) {
    SpreadsheetApp.getUi().alert(
      "Los " + integrantes.length + " integrantes ya marcaron su entrega para esta tabla. " +
      "La evaluación debería quedar Inactiva en menos de 1 minuto."
    );
    return;
  }

  const a1Boton = vinculo.celdaBoton.getA1Notation();
  const html = HtmlService
    .createHtmlOutput(construirHtmlDialogoComprobanteIndividual(a1Boton, vinculo.numeroTabla, pendientes, entregas))
    .setWidth(440)
    .setHeight(620);

  SpreadsheetApp.getUi().showModalDialog(html, "Comprobante de envío individual");

}

// Arma el HTML del diálogo individual: mismo estilo visual que
// construirHtmlDialogoComprobante(), con un chip de estado por cada
// integrante (✅ ya entregó / ⬜ pendiente) y un desplegable para elegir
// quién está entregando ahora (solo aparecen los pendientes).
function construirHtmlDialogoComprobanteIndividual(a1Boton, numeroTabla, pendientes, todasLasEntregas) {

  const opcionesHtml = pendientes.map(function (p) {
    return "<option value='" + p.nombre.replace(/'/g, "&#39;") + "'>" + p.nombre + "</option>";
  }).join("");

  const chipsEstadoHtml = todasLasEntregas.map(function (en) {
    return "" +
      "<span style='display:inline-flex;align-items:center;gap:4px;margin:0 8px 6px 0;font-size:12px;font-weight:500;" +
      "color:" + (en.entregado ? "#188038" : "#5f6368") + ";'>" +
      (en.entregado ? "✅" : "⬜") + " " + en.nombre +
      "</span>";
  }).join("");

  return "" +
    "<style>" +
    "  *{box-sizing:border-box;}" +
    "  body{font-family:'Google Sans',Roboto,Arial,sans-serif;margin:0;padding:0;color:#202124;background:#fff;overflow-y:auto;}" +
    "  .encabezado{background:linear-gradient(135deg,#4285F4,#34A2F4);padding:18px 24px;}" +
    "  .encabezado h2{margin:0;font-size:16px;color:#fff;font-weight:600;}" +
    "  .encabezado span{font-size:12px;color:#e8f0fe;}" +
    "  .contenido{padding:18px 24px 22px;}" +
    "  .estado-integrantes{margin:0 0 14px;padding:10px 12px;background:#f8f9fb;border-radius:8px;border:1px solid #eceef1;}" +
    "  .subtitulo{font-size:13px;color:#5f6368;line-height:1.5;margin:0 0 12px;}" +
    "  select{width:100%;padding:9px 10px;border-radius:6px;border:1px solid #dadce0;font-size:13px;margin-bottom:14px;background:#fff;color:#202124;}" +
    "  .zona-carga{display:block;width:100%;position:relative;border:2px dashed #c7d2e0;border-radius:10px;padding:22px 14px;text-align:center;cursor:pointer;background:#f8f9fb;transition:border-color .15s,background .15s;}" +
    "  .zona-carga:hover{border-color:#4285F4;background:#f0f6ff;}" +
    "  .zona-carga.arrastrando{border-color:#4285F4;background:#eaf1ff;}" +
    "  .zona-carga input[type=file]{position:absolute;inset:0;opacity:0;cursor:pointer;width:100%;height:100%;}" +
    "  .zona-carga svg{width:28px;height:28px;margin-bottom:6px;}" +
    "  .texto-principal{font-size:13px;color:#3c4043;font-weight:500;}" +
    "  .texto-secundario{font-size:11px;color:#80868b;margin-top:2px;}" +
    "  .chip-archivo{display:none;align-items:center;gap:8px;margin-top:12px;padding:9px 12px;background:#e8f0fe;border-radius:8px;font-size:12px;color:#1967d2;}" +
    "  .chip-archivo .icono{font-size:14px;}" +
    "  .chip-archivo .nombre{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}" +
    "  .chip-archivo .quitar{cursor:pointer;color:#5f6368;font-weight:bold;padding:0 4px;}" +
    "  .chip-archivo .quitar:hover{color:#d93025;}" +
    "  #previsualizacion{max-width:100%;max-height:150px;display:none;margin-top:12px;border-radius:8px;border:1px solid #e0e0e0;}" +
    "  #mensajeError{display:block;width:100%;clear:both;min-height:16px;margin-top:12px;font-size:12px;line-height:1.4;word-break:break-word;}" +
    "  .botones{margin-top:20px;display:flex;justify-content:flex-end;gap:10px;}" +
    "  button{padding:9px 18px;border-radius:6px;border:1px solid #dadce0;cursor:pointer;font-size:13px;font-weight:500;background:#fff;color:#3c4043;transition:background .15s;}" +
    "  button:hover{background:#f1f3f4;}" +
    "  #btnGuardar{background:#4285F4;color:#fff;border-color:#4285F4;display:inline-flex;align-items:center;gap:7px;}" +
    "  #btnGuardar:hover{background:#3367d6;}" +
    "  button:disabled{opacity:.6;cursor:default;}" +
    "  .spinner{width:13px;height:13px;border:2px solid rgba(255,255,255,.5);border-top-color:#fff;border-radius:50%;display:none;animation:girar .7s linear infinite;}" +
    "  @keyframes girar{to{transform:rotate(360deg);}}" +
    "</style>" +
    "<div class='encabezado'>" +
    "  <h2>📨 Marcar mi entrega</h2>" +
    "  <span>Tabla " + numeroTabla + " — Todos los integrantes</span>" +
    "</div>" +
    "<div class='contenido'>" +
    "  <div class='estado-integrantes'>" + chipsEstadoHtml + "</div>" +
    "  <p class='subtitulo'>Elige tu nombre y adjunta tu propia captura de pantalla como comprobante de tu entrega.</p>" +
    "  <select id='selectorIntegrante'>" +
    "    <option value=''>Selecciona tu nombre...</option>" +
    opcionesHtml +
    "  </select>" +
    "  <label class='zona-carga' id='zonaCarga'>" +
    "    <input type='file' id='archivo' accept='image/*'>" +
    "    <svg viewBox='0 0 24 24' fill='none' stroke='#4285F4' stroke-width='1.6' stroke-linecap='round' stroke-linejoin='round'>" +
    "      <path d='M12 16V4M12 4l-4 4M12 4l4 4'/><path d='M4 16v2a2 2 0 002 2h12a2 2 0 002-2v-2'/>" +
    "    </svg>" +
    "    <div class='texto-principal'>Haz clic para elegir una imagen</div>" +
    "    <div class='texto-secundario'>o arrástrala aquí — PNG, JPG</div>" +
    "  </label>" +
    "  <div class='chip-archivo' id='chipArchivo'>" +
    "    <span class='icono'>🖼️</span>" +
    "    <span class='nombre' id='nombreArchivoTexto'></span>" +
    "    <span class='quitar' id='quitarArchivo' title='Quitar'>✕</span>" +
    "  </div>" +
    "  <img id='previsualizacion'>" +
    "  <div id='mensajeError'></div>" +
    "  <div class='botones'>" +
    "    <button id='btnCancelar' type='button'>Cancelar</button>" +
    "    <button id='btnGuardar' type='button'>" +
    "      <span class='spinner' id='spinner'></span>" +
    "      <span id='textoGuardar'>Guardar</span>" +
    "    </button>" +
    "  </div>" +
    "</div>" +
    "<script>" +
    "  var a1Boton = '" + a1Boton + "';" +
    "  var archivoBase64 = null, archivoMime = null, archivoNombre = null;" +
    "  var zonaCarga = document.getElementById('zonaCarga');" +
    "  var mensajeError = document.getElementById('mensajeError');" +
    "  function mostrarError(msg){ mensajeError.style.color = '#d93025'; mensajeError.textContent = msg; }" +
    "  function limpiarError(){ mensajeError.textContent = ''; }" +
    "  function procesarArchivo(file){" +
    "    if (!file.type || file.type.indexOf('image/') !== 0) { mostrarError('El archivo debe ser una imagen.'); return; }" +
    "    var reader = new FileReader();" +
    "    reader.onload = function(evt){" +
    "      var resultado = evt.target.result;" +
    "      archivoBase64 = resultado.split(',')[1];" +
    "      archivoMime = file.type || 'image/png';" +
    "      archivoNombre = file.name || 'comprobante.png';" +
    "      document.getElementById('nombreArchivoTexto').textContent = archivoNombre;" +
    "      document.getElementById('chipArchivo').style.display = 'flex';" +
    "      var img = document.getElementById('previsualizacion');" +
    "      img.src = resultado;" +
    "      img.style.display = 'block';" +
    "      limpiarError();" +
    "    };" +
    "    reader.readAsDataURL(file);" +
    "  }" +
    "  document.getElementById('archivo').addEventListener('change', function(e){" +
    "    var file = e.target.files[0];" +
    "    if (file) procesarArchivo(file);" +
    "  });" +
    "  zonaCarga.addEventListener('dragover', function(e){ e.preventDefault(); zonaCarga.classList.add('arrastrando'); });" +
    "  zonaCarga.addEventListener('dragleave', function(){ zonaCarga.classList.remove('arrastrando'); });" +
    "  zonaCarga.addEventListener('drop', function(e){" +
    "    e.preventDefault();" +
    "    zonaCarga.classList.remove('arrastrando');" +
    "    if (e.dataTransfer.files && e.dataTransfer.files[0]) procesarArchivo(e.dataTransfer.files[0]);" +
    "  });" +
    "  document.getElementById('quitarArchivo').addEventListener('click', function(e){" +
    "    e.preventDefault(); e.stopPropagation();" +
    "    archivoBase64 = null; archivoMime = null; archivoNombre = null;" +
    "    document.getElementById('archivo').value = '';" +
    "    document.getElementById('chipArchivo').style.display = 'none';" +
    "    document.getElementById('previsualizacion').style.display = 'none';" +
    "  });" +
    "  document.getElementById('btnCancelar').addEventListener('click', function(){" +
    "    google.script.host.close();" +
    "  });" +
    "  document.getElementById('btnGuardar').addEventListener('click', function(){" +
    "    var nombre = document.getElementById('selectorIntegrante').value;" +
    "    if (!nombre) { mostrarError('Debes seleccionar tu nombre antes de guardar.'); return; }" +
    "    if (!archivoBase64) { mostrarError('Debes adjuntar una captura de pantalla antes de guardar.'); return; }" +
    "    document.getElementById('btnGuardar').disabled = true;" +
    "    document.getElementById('btnCancelar').disabled = true;" +
    "    document.getElementById('spinner').style.display = 'inline-block';" +
    "    document.getElementById('textoGuardar').textContent = 'Guardando...';" +
    "    mensajeError.style.color = '#5f6368';" +
    "    mensajeError.textContent = 'Guardando tu entrega...';" +
    "    google.script.run" +
    "      .withSuccessHandler(function(){ google.script.host.close(); })" +
    "      .withFailureHandler(function(err){" +
    "        mostrarError('Error: ' + (err && err.message ? err.message : err));" +
    "        document.getElementById('btnGuardar').disabled = false;" +
    "        document.getElementById('btnCancelar').disabled = false;" +
    "        document.getElementById('spinner').style.display = 'none';" +
    "        document.getElementById('textoGuardar').textContent = 'Guardar';" +
    "      })" +
    "      .guardarComprobanteIndividualYEnviar(a1Boton, archivoBase64, archivoMime, archivoNombre, nombre);" +
    "  });" +
    "</script>";

}

// Función llamada desde el diálogo individual (botón "Guardar"). Guarda
// la captura de ESE integrante en Drive, marca su "✅" en el
// encabezado "Parte N" y, si con esta entrega ya quedaron los N
// integrantes completos, cierra la evaluación: encola el correo final
// (con las N capturas adjuntas), marca la tabla como Inactiva y aplica
// la escala de grises. Si todavía faltan integrantes, solo guarda y
// avisa cuántos faltan.
function guardarComprobanteIndividualYEnviar(a1Boton, base64Data, mimeType, nombreArchivo, nombreIntegrante) {

  if (!base64Data) {
    throw new Error("Debes adjuntar una captura de pantalla antes de guardar.");
  }
  if (!nombreIntegrante) {
    throw new Error("Debes seleccionar tu nombre antes de guardar.");
  }

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    throw new Error("No existe la hoja: " + SHEET_NAME);
  }

  const vinculos = obtenerVinculos(sheet);
  const vinculo = vinculos.find(v => v.celdaBoton.getA1Notation() === a1Boton);

  if (!vinculo) {
    throw new Error("No se pudo ubicar la tabla correspondiente. Cierra este diálogo e inténtalo de nuevo.");
  }

  if (obtenerEstadoTabla(vinculo) === "Inactiva") {
    throw new Error("Esta tabla ya fue marcada como enviada anteriormente.");
  }

  const integrantes = obtenerIntegrantesDeTabla(sheet, vinculo);
  const integrante = integrantes.find(function (i) { return i.nombre === nombreIntegrante; });

  if (!integrante) {
    throw new Error("\"" + nombreIntegrante + "\" no es uno de los integrantes de esta tabla. Cierra este diálogo e inténtalo de nuevo.");
  }

  const yaEntregado = PropertiesService.getScriptProperties()
    .getProperty(claveEntregaIndividual(vinculo, nombreIntegrante));

  if (yaEntregado) {
    throw new Error(nombreIntegrante + " ya había marcado su entrega para esta tabla.");
  }

  const blob = Utilities.newBlob(
    Utilities.base64Decode(base64Data),
    mimeType || "image/png",
    nombreIntegrante + " - " + (nombreArchivo || "comprobante.png")
  );

  let archivoId = "";
  try {
    const archivo = DriveApp.createFile(blob);
    archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    archivoId = archivo.getId();
  } catch (e) {
    Logger.log("No se pudo guardar el comprobante individual en Drive (" + nombreIntegrante + "): " + e);
    throw new Error("No se pudo guardar la captura en Drive. Inténtalo de nuevo.");
  }

  marcarEntregaIndividual(vinculo, nombreIntegrante, archivoId);
  marcarTickDeParte(sheet, vinculo, nombreIntegrante, true);

  try {
    marcarTicketHoja5(nombreIntegrante, vinculo.numeroTabla, TIPO_HOJA5_INFORME_ENVIADO, true);
  } catch (e) {
    Logger.log("No se pudo marcar el ticket de Hoja 5 (entrega individual, " + nombreIntegrante + "): " + e);
  }

  const entregasActuales = obtenerEntregasIndividualesDeTabla(vinculo, integrantes);
  const faltan = entregasActuales.filter(function (en) { return !en.entregado; });

  if (faltan.length > 0) {
    SpreadsheetApp.getActive().toast(
      "Entrega de " + nombreIntegrante + " guardada. Falta: " +
      faltan.map(function (en) { return en.nombre; }).join(", ") + ".",
      "Entrega individual",
      6
    );
    return { ok: true, completo: false, faltan: faltan.map(function (en) { return en.nombre; }) };
  }

  // Los N integrantes ya marcaron su entrega -> cierra la evaluación,
  // con exactamente el mismo mecanismo (cola + Inactiva + escala de
  // grises) que usa el flujo de un solo integrante.
  //
  // A diferencia del flujo de un solo integrante (donde el responsable
  // de subir el archivo es el "Encargado Gestión" elegido en su propio
  // desplegable), en "Todos los integrantes" NO hay una única persona
  // responsable: entregaron los N integrantes de "Parte 1/2/3(/4)". Por
  // eso aquí el correo debe indicar "Responsable de la entrega: Todos
  // los integrantes", en vez del nombre del Encargado Gestión (que ni
  // siquiera participa en este modo).
  const nombreEvaluacion = vinculo.nombrePersonalizado || vinculo.titulo;
  const nombreEncargado = TIPO_ENTREGA_TODOS; // "Todos los integrantes"
  const fechaEnvio = formatearFechaEnvioCorreo(new Date());
  const fechaEntrega = obtenerFechaEntregaDeTabla(sheet, vinculo);

  encolarEnvioComprobanteMultiple(
    vinculo, integrantes, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega,
    entregasActuales.map(function (en) { return en.archivoId; }),
    // Asociación nombre <-> archivoId de cada integrante, para que el
    // correo final pueda identificar la entrega de cada uno junto a su
    // propia captura (ver construirCuerpoCorreoHtml/Texto).
    entregasActuales.map(function (en) { return { nombre: en.nombre, archivoId: en.archivoId }; })
  );

  guardarColoresOriginalesDeTabla(vinculo);
  marcarTablaInactiva(vinculo);

  try {
    const dataActual = vinculo.rangoSheet.getDisplayValues();
    const fondosActual = vinculo.rangoSheet.getBackgrounds();
    actualizarAvanceYRiesgo(vinculo.rangoSheet, dataActual, fondosActual, vinculo);
  } catch (err) {
    Logger.log("No se pudo congelar el Estado de Riesgo al completar la entrega grupal: " + err);
  }

  aplicarEscalaDeGrisesATabla(sheet, vinculo);

  marcarEstado(
    vinculo,
    "⏳ Los " + integrantes.length + " integrantes marcaron su entrega: " + formatearFecha(new Date()) +
    " — la notificación se enviará en menos de 1 minuto (vía disparador automático)."
  );

  SpreadsheetApp.getActive().toast(
    "¡Entrega completa! Los " + integrantes.length + " integrantes ya marcaron su entrega. " +
    "La notificación (con las " + integrantes.length + " capturas) se enviará en menos de 1 minuto.",
    "Entrega individual",
    6
  );

  return { ok: true, completo: true };

}

// Igual que encolarEnvioComprobante(), pero para el flujo "Todos los
// integrantes": en vez de un solo blob, recibe VARIOS archivoId de
// Drive (uno por integrante, ya guardados por
// guardarComprobanteIndividualYEnviar) y los adjunta todos al mismo
// correo final. El envío real lo sigue haciendo procesarColaEnvios()
// desde el trigger de 1 minuto, por la misma razón que en el flujo
// normal (así "from" siempre coincide con la cuenta que instaló los
// disparadores, sin importar quién haya sido el último en guardar).
function encolarEnvioComprobanteMultiple(
  vinculo, integrantes, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, archivosIds,
  entregasPorIntegrante
) {

  const datosCola = {
    integrantes: integrantes,
    nombreEvaluacion: nombreEvaluacion,
    nombreEncargado: nombreEncargado,
    fechaEnvio: fechaEnvio,
    fechaEntrega: fechaEntrega,
    archivosIds: archivosIds || [],
    // [{ nombre, archivoId }, ...] — permite que el correo final
    // identifique la captura de CADA integrante (ver procesarColaEnvios
    // y construirCuerpoCorreoHtml/Texto). Si por algún motivo no llega,
    // el correo simplemente cae al texto genérico anterior ("Adjuntas:
    // N capturas...").
    entregasPorIntegrante: entregasPorIntegrante || [],
    numeroTabla: vinculo.numeroTabla
  };

  PropertiesService.getScriptProperties().setProperty(
    PREFIJO_COLA_ENVIO + vinculo.celdaBoton.getA1Notation() + "::" + new Date().getTime(),
    JSON.stringify(datosCola)
  );

}

// Lee el correo de cada persona DIRECTAMENTE desde la tabla
// "Configuración de Recordatorios" (columnas "Nombre"/"Correo", ver
// COL_NOMBRE_RECORDATORIOS / COL_CORREO_RECORDATORIOS, sección 17-18).
// Esta es la fuente AUTORITATIVA de correos para identificar a los
// integrantes de una tabla (Parte 1/2/3...): antes, obtenerRosterCorreos()
// escaneaba TODA la hoja buscando el primer par de encabezados
// "Nombre"/"Correo" que encontrara y se quedaba con ESE (podía ser una
// tabla vieja/incompleta ubicada antes en la hoja), en vez de usar
// siempre esta tabla. Eso hacía que, en el flujo "Todos los
// integrantes", algunos nombres no encontraran correo y quedaran
// afuera de obtenerIntegrantesDeTabla() -en el peor caso, dejando
// como único destinatario/adjunto al último integrante que sí
// aparecía en ese roster incorrecto-.
function obtenerRosterCorreosDesdeRecordatorios(sheet) {

  const roster = {};
  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;

  for (let i = 0; i < CANTIDAD_PERSONAS_RECORDATORIOS; i++) {

    const fila = primeraFila + i;
    const nombre = String(sheet.getRange(fila, COL_NOMBRE_RECORDATORIOS).getDisplayValue() || "").trim();
    if (nombre === "") continue;

    const correo = String(sheet.getRange(fila, COL_CORREO_RECORDATORIOS).getDisplayValue() || "").trim();
    if (correo !== "") {
      roster[nombre] = correo;
    }

  }

  return roster;

}

// Busca, en la sección individual de la hoja (columnas con encabezado
// "Nombre" / "Correo" en la misma fila, ej. AA6/AB6), el correo de cada
// nombre. Devuelve un objeto { "Fran": "correo@...", "Juan": "...", ... }.
function obtenerRosterCorreos(sheet) {

  // Fuente principal: la tabla "Configuración de Recordatorios" (ver
  // obtenerRosterCorreosDesdeRecordatorios). Es la única tabla
  // pensada para mantenerse siempre al día con el correo real de
  // cada persona.
  const rosterRecordatorios = obtenerRosterCorreosDesdeRecordatorios(sheet);

  const datos = sheet.getDataRange().getDisplayValues();
  const rosterLegado = {};

  for (let f = 0; f < datos.length; f++) {
    for (let c = 0; c < datos[f].length - 1; c++) {

      if (
        String(datos[f][c]).trim() === "Nombre" &&
        String(datos[f][c + 1]).trim() === "Correo"
      ) {

        let fila = f + 1;
        while (fila < datos.length) {
          const nombre = String(datos[fila][c] || "").trim();
          if (nombre === "") break;
          const correo = String(datos[fila][c + 1] || "").trim();
          if (correo !== "") {
            rosterLegado[nombre] = correo;
          }
          fila++;
        }

      }

    }
  }

  // Se combinan ambas fuentes: primero el roster de respaldo (por si
  // algún nombre no estuviera todavía en "Configuración de
  // Recordatorios"), y ENCIMA el de "Configuración de Recordatorios",
  // que siempre tiene prioridad y sobrescribe cualquier valor antiguo.
  return Object.assign({}, rosterLegado, rosterRecordatorios);

}

// Devuelve la lista (sin duplicados por correo) de los 3 integrantes
// ("Parte 1/2/3 - Encargado: NOMBRE") de la tabla del vínculo dado, ya
// cruzados contra el roster de obtenerRosterCorreos(). Cada elemento es
// { nombre, correo }. Se apoya en obtenerCeldasFlujo(), que genera las
// 16 tablas en el mismo orden que numeroTabla (1 a 16), para ubicar
// directamente la fila/columnas de "Parte 1/2/3" sin tener que volver
// a escanear toda la hoja.
function obtenerIntegrantesDeTabla(sheet, vinculo) {

  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const celdasFlujo = obtenerCeldasFlujo();
  const tablaFlujo = celdasFlujo[idx];

  if (!tablaFlujo) {
    Logger.log("Tabla " + vinculo.numeroTabla + ": no se pudo ubicar el bloque de integrantes (Parte 1/2/3).");
    return [];
  }

  const filaParte = tablaFlujo.fila + 1;
  const columnas = tablaFlujo.columnas; // dinámico: 3 o 4 columnas según el bloque (Innovación)

  const nombres = columnas
    .map(col => String(sheet.getRange(filaParte, col).getDisplayValue() || ""))
    .map(texto => {
      // IMPORTANTE: cuando un integrante ya marcó su entrega, su celda
      // queda como "Parte N -\nEncargado: NOMBRE ✅" (ver
      // marcarTickDeParte). La regex anterior (\s*(.+)) capturaba
      // TODO lo que viniera después de "Encargado:", incluyendo el
      // "✅" pegado al nombre -> el nombre resultante ("Fran ✅") ya
      // no coincidía con la clave del roster ("Fran"), así que ese
      // integrante quedaba excluido de la lista de destinatarios/
      // capturas. Por eso el correo final solo terminaba incluyendo
      // al último integrante en entregar (el único cuya celda TODAVÍA
      // no tenía el ✅ en el momento de leer esta lista). Se usa la
      // misma forma no-codiciosa que marcarTickDeParte() para quitar
      // el ✅ (y cualquier espacio) al final, sin importar si ya
      // estaba marcado o no.
      const m = texto.match(/Encargado:\s*(.+?)\s*(?:✅)?\s*$/i);
      return m ? m[1].trim() : "";
    })
    .filter(n => n !== "");

  const roster = obtenerRosterCorreos(sheet);
  const integrantes = [];
  const correosYaAgregados = [];

  nombres.forEach(nombre => {
    const correo = roster[nombre];
    if (correo && correosYaAgregados.indexOf(correo) === -1) {
      integrantes.push({ nombre: nombre, correo: correo });
      correosYaAgregados.push(correo);
    } else if (!correo) {
      Logger.log(
        "Tabla " + vinculo.numeroTabla + ": no se encontró correo en la sección " +
        "individual para \"" + nombre + "\"."
      );
    }
  });

  return integrantes;

}

// Devuelve el nombre elegido en el desplegable "Encargado" de la tabla
// del vínculo dado (la persona responsable de subir la evaluación al
// Aula Intranet, distinta de los 3 integrantes de "Parte 1/2/3"). Se
// apoya en obtenerCeldasEncargado(), que genera las 16 tablas en el
// mismo orden que numeroTabla (1 a 16).
function obtenerEncargadoDeTabla(sheet, vinculo) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const celdasEncargado = obtenerCeldasEncargado()[idx];

  if (!celdasEncargado) {
    Logger.log("Tabla " + vinculo.numeroTabla + ": no se pudo ubicar la celda de Encargado.");
    return "";
  }

  return String(sheet.getRange(celdasEncargado.filaValor, celdasEncargado.col).getDisplayValue() || "").trim();
}

// Devuelve la fecha de entrega de la evaluación (celda debajo de
// "Fecha Entrega:") de la tabla del vínculo dado, ya formateada como
// texto (dd/MM/yyyy). Esa celda está siempre 1 fila arriba de la celda
// "Flujo" de la misma tabla, en la columna izquierda.
function obtenerFechaEntregaDeTabla(sheet, vinculo) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const tablaFlujo = obtenerCeldasFlujo()[idx];

  if (!tablaFlujo) {
    Logger.log("Tabla " + vinculo.numeroTabla + ": no se pudo ubicar la celda de Fecha Entrega.");
    return "";
  }

  const celda = sheet.getRange(tablaFlujo.fila - 1, tablaFlujo.colIzquierda);
  const valor = celda.getValue();

  if (valor instanceof Date) {
    return formatearFechaSolo(valor);
  }

  return String(celda.getDisplayValue() || "").trim();
}

// Cuerpo del correo en texto plano (respaldo para clientes de correo
// que no muestran HTML).
function construirCuerpoCorreoTexto(nombreIntegrante, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, cantidadAdjuntos, entregasPorIntegrante) {
  const cantidad = cantidadAdjuntos || 1;
  const hayEntregasIndividuales = entregasPorIntegrante && entregasPorIntegrante.length > 0;

  const textoAdjunto = hayEntregasIndividuales
    ? "Adjuntas: " + entregasPorIntegrante.length + " capturas de pantalla, una por cada integrante:\n" +
      entregasPorIntegrante.map(function (en) { return "  - Entrega de " + en.nombre + ": ver captura adjunta."; }).join("\n")
    : (cantidad > 1
        ? "Adjuntas: " + cantidad + " capturas de pantalla (una por cada integrante que confirmó su entrega)."
        : "Adjunto: captura de pantalla del comprobante de envío.");

  return "" +
    "Hola" + (nombreIntegrante ? " " + nombreIntegrante : "") + ",\n\n" +
    "Se ha enviado la evaluación " + nombreEvaluacion + " al Aula Intranet.\n\n" +
    (nombreEncargado ? "Responsable de la entrega: " + nombreEncargado + "\n" : "") +
    "Fecha de Envío: " + fechaEnvio + "\n" +
    (fechaEntrega ? "Fecha límite de entrega: " + fechaEntrega + "\n" : "") +
    "\n" + textoAdjunto + "\n\n" +
    "Este es un mensaje automático generado por el sistema de gestión de evaluaciones.";
}

// Una fila de la mini tabla de datos (Responsable / Fecha de envío /
// Fecha de entrega) que se muestra dentro del correo HTML.
function construirFilaInfoCorreo(etiqueta, valor) {
  return "" +
    "<tr>" +
    "  <td style='padding:5px 0;font-size:12px;color:#5f6368;'>" + etiqueta + "</td>" +
    "  <td style='padding:5px 0;font-size:12px;color:#202124;font-weight:600;text-align:right;'>" + valor + "</td>" +
    "</tr>";
}

// Cuerpo del correo en HTML: tarjeta con encabezado, saludo
// personalizado, nombre de la evaluación destacado, datos de la entrega
// (responsable, fecha de envío y fecha de entrega) y aviso del adjunto.
// Los íconos se escriben como entidades HTML (por ejemplo &#9989;) en
// lugar del emoji directo, para que nunca se vean como "rombos con
// signos de interrogación" sin importar la codificación del cliente de
// correo que lo reciba. El ancho es fluido (100% hasta un máximo de
// 520px) y hay una media query para achicar los márgenes en pantallas
// angostas, así se ve bien tanto en computador como en celular.
function construirCuerpoCorreoHtml(nombreIntegrante, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, cantidadAdjuntos, entregasPorIntegrante) {

  const cantidad = cantidadAdjuntos || 1;
  const hayEntregasIndividuales = entregasPorIntegrante && entregasPorIntegrante.length > 0;

  const textoAdjunto = hayEntregasIndividuales
    ? "&#128206; Adjuntas: " + entregasPorIntegrante.length + " capturas de pantalla, una por cada integrante que confirmó su entrega."
    : (cantidad > 1
        ? "&#128206; Adjuntas: " + cantidad + " capturas de pantalla (una por cada integrante que confirmó su entrega)."
        : "&#128206; Adjunto: captura de pantalla del comprobante de envío.");

  // Cuando el correo viene del flujo "Todos los integrantes", se arma
  // una tarjeta por cada integrante ("Entrega de NOMBRE:") con su
  // propia captura incrustada (referenciada por cid, ver
  // opciones.inlineImages en procesarColaEnvios), para dejar clara la
  // entrega individual de cada uno dentro del mismo correo.
  const bloqueEntregasIndividuales = hayEntregasIndividuales
    ? "    <div style='margin:0 0 18px;'>" +
      entregasPorIntegrante.map(function (en, idx) {
        return "" +
          "      <div style='border:1px solid #e0e0e0;border-radius:8px;padding:12px 14px;margin-bottom:10px;background:#fafafa;'>" +
          "        <p style='margin:0 0 8px;font-size:13px;color:#202124;font-weight:600;'>Entrega de " + en.nombre + ":</p>" +
          "        <img src='cid:entrega_" + idx + "' alt='Captura de " + en.nombre + "' style='max-width:100%;border-radius:6px;border:1px solid #e0e0e0;'>" +
          "      </div>";
      }).join("") +
      "    </div>"
    : "";

  const filasInfo =
    (nombreEncargado ? construirFilaInfoCorreo("Responsable de la entrega", "<strong>" + nombreEncargado + "</strong>") : "") +
    construirFilaInfoCorreo("Fecha de Envío", fechaEnvio) +
    (fechaEntrega ? construirFilaInfoCorreo("Fecha límite de entrega", fechaEntrega) : "");

  return "" +
    "<div style='width:100%;background:#f5f6f7;padding:32px 16px;box-sizing:border-box;'>" +
    "<style>" +
    "  .tarjeta-correo{max-width:640px;}" +
    "  @media only screen and (min-width:700px){" +
    "    .tarjeta-correo{max-width:760px !important;}" +
    "    .tarjeta-cuerpo{padding:36px 44px !important;}" +
    "    .tarjeta-encabezado{padding:24px 44px !important;}" +
    "  }" +
    "  @media only screen and (max-width:480px){" +
    "    .tarjeta-correo{border-radius:0 !important;}" +
    "    .tarjeta-cuerpo{padding:20px 16px !important;}" +
    "    .tarjeta-encabezado{padding:16px 18px !important;}" +
    "  }" +
    "</style>" +
    "<div class='tarjeta-correo' style='font-family:Roboto,Arial,sans-serif;width:100%;margin:0 auto;box-sizing:border-box;'>" +
    "  <div class='tarjeta-encabezado' style='background:linear-gradient(135deg,#34A853,#188038);border-radius:10px 10px 0 0;padding:20px 26px;box-sizing:border-box;'>" +
    "    <span style='font-size:15px;color:#ffffff;font-weight:600;'>&#9989; Evaluación enviada</span>" +
    "  </div>" +
    "  <div class='tarjeta-cuerpo' style='border:1px solid #e0e0e0;border-top:none;border-radius:0 0 10px 10px;padding:26px;background:#ffffff;box-sizing:border-box;'>" +
    "    <p style='margin:0 0 14px;font-size:14px;color:#202124;'>Hola" +
    (nombreIntegrante ? " <strong>" + nombreIntegrante + "</strong>" : "") + ",</p>" +
    "    <p style='margin:0 0 18px;font-size:14px;color:#3c4043;line-height:1.6;'>" +
    "      Se ha enviado la evaluación <strong style='color:#188038;'>" + nombreEvaluacion + "</strong> al Aula Intranet." +
    "    </p>" +
    "    <table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='width:100%;border-collapse:collapse;margin:0 0 18px;border-top:1px solid #eeeeee;border-bottom:1px solid #eeeeee;'>" +
           filasInfo +
    "    </table>" +
           bloqueEntregasIndividuales +
    "    <div style='background:#f1f8f4;border-left:4px solid #34a853;border-radius:6px;padding:12px 16px;margin-bottom:18px;box-sizing:border-box;'>" +
    "      <p style='margin:0;font-size:13px;color:#1e4620;'>" + textoAdjunto + "</p>" +
    "    </div>" +
    "    <hr style='border:none;border-top:1px solid #eeeeee;margin:0 0 14px;'>" +
    "    <p style='margin:0;font-size:11px;color:#9aa0a6;'>Este es un mensaje automático generado por el sistema de gestión de evaluaciones.</p>" +
    "  </div>" +
    "</div>" +
    "</div>";
}

// Estado interno (Activa/Inactiva) de una tabla, guardado en las
// Propiedades del Script (no depende de ninguna celda visible).
function obtenerEstadoTabla(vinculo) {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(PREFIJO_ESTADO_TABLA + vinculo.documentId + "::" + vinculo.numeroTabla) || "Activa";
}

// Convierte una letra de columna ("A", "B", ..., "Z", "AA", ...) a su
// índice numérico (1-based). Se usa para ubicar por letra+fila la celda
// del encabezado de cada tabla a partir del texto "Rango:A1:B2".
function letraColumnaAIndice(letra) {
  let resultado = 0;
  for (let i = 0; i < letra.length; i++) {
    resultado = resultado * 26 + (letra.charCodeAt(i) - 64);
  }
  return resultado;
}

// Celda superior derecha de la barra de encabezado de la tabla: misma
// fila que "Tabla N", última columna del "Rango:..." de esa tabla (por
// ej., para "Tabla 4" con Rango:U6:W21, es la celda W6). Es una celda
// vacía que ya comparte el mismo fondo que "Tabla N"; ahí se escribe
// "Inactiva" al marcar la tabla como enviada (y se vuelve a dejar vacía
// si la entrega se revierte). Devuelve null si no se pudo interpretar
// el rango de la tabla.
function obtenerCeldaEncabezadoDerecha(vinculo) {
  return vinculo.sheet.getRange(
    vinculo.filaTitulo, vinculo.columnaAsignatura + vinculo.anchoTabla - 1
  );
}

// Marca la tabla como Inactiva (solo como registro interno del código,
// consultable con obtenerEstadoTabla) y deja una nota visible en la
// celda "Informe" para quien revise la hoja. NO modifica el
// comportamiento de la sincronización automática de 1 minuto: esa
// tabla sigue sincronizándose con normalidad.
function marcarTablaInactiva(vinculo) {

  const props = PropertiesService.getScriptProperties();
  props.setProperty(
    PREFIJO_ESTADO_TABLA + vinculo.documentId + "::" + vinculo.numeroTabla,
    "Inactiva"
  );

  try {
    vinculo.celdaBoton.setNote("Estado: Inactiva — evaluación entregada.");
  } catch (e) {
    Logger.log("No se pudo escribir la nota de estado Inactiva: " + e);
  }

  // Escribe "Inactiva" en la celda superior derecha de la barra de
  // encabezado (mismo fondo que "Tabla N"), para dejar registrado que
  // la tabla está inactiva. El color de letra se iguala al color de
  // fondo de esa misma celda para que el texto quede "invisible"
  // visualmente (no se lee, pero el dato queda igual en la celda).
  // Nota: al aplicarse después la escala de grises a toda la tabla,
  // fondo y letra parten del mismo valor hex, así que la conversión los
  // deja igual de grises a ambos y el texto sigue sin verse.
  try {
    const celdaEncabezado = obtenerCeldaEncabezadoDerecha(vinculo);
    if (celdaEncabezado) {
      const colorFondo = celdaEncabezado.getBackground();
      celdaEncabezado.setValue("Inactiva").setFontColor(colorFondo);
    }
  } catch (e) {
    Logger.log("No se pudo escribir 'Inactiva' en el encabezado de la tabla: " + e);
  }

  // Deja vacías las celdas de ticket de Hoja 5 de esta tabla: al quedar
  // Inactiva, no deben seguir mostrando el último ✓/✕ registrado.
  try {
    vaciarTicketsHoja5DeTabla(vinculo.numeroTabla);
  } catch (e) {
    Logger.log("No se pudieron vaciar los tickets de Hoja 5 al marcar Inactiva: " + e);
  }

}

// Convierte todos los colores (fondo y texto) del rango de la tabla a
// su equivalente en escala de grises, respetando el contraste relativo
// de cada celda (no se pinta todo del mismo gris parejo).
function aplicarEscalaDeGrisesATabla(sheet, vinculo) {

  ajustarIndicadoresIndividuales(vinculo, false);
  const rango = obtenerRangoVisualDeTabla(vinculo);

  const fondos = rango.getBackgrounds();
  rango.setBackgrounds(fondos.map(fila => fila.map(convertirHexAGris)));

  const coloresFuente = rango.getFontColors();
  rango.setFontColors(coloresFuente.map(fila => fila.map(convertirHexAGris)));

  // El recuadro "Tipo de entrega" vive por encima del rango principal
  // de la tabla, así que se convierte a gris aparte, para que quede
  // consistente con el resto de la tabla cuando la evaluación pasa a
  // "Inactiva".
  const rangoTipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);
  if (rangoTipoEntrega) {

    const fondosTipoEntrega = rangoTipoEntrega.getBackgrounds();
    rangoTipoEntrega.setBackgrounds(fondosTipoEntrega.map(fila => fila.map(convertirHexAGris)));

    const coloresFuenteTipoEntrega = rangoTipoEntrega.getFontColors();
    rangoTipoEntrega.setFontColors(coloresFuenteTipoEntrega.map(fila => fila.map(convertirHexAGris)));

  }

  actualizarBordesInterioresDeTabla(vinculo);
}

// Guarda, en las Propiedades del Script, el estado actual de colores
// (fondo + fuente) de TODO el rango de la tabla. Se llama justo antes
// de aplicarEscalaDeGrisesATabla, para poder restaurar exactamente los
// mismos colores más adelante si se revierte la entrega.
function guardarColoresOriginalesDeTabla(vinculo) {

  const rango = obtenerRangoVisualDeTabla(vinculo);
  const rangoTipoEntrega = obtenerRangoTipoEntregaDeTabla(vinculo.sheet, vinculo);

  const datos = {
    fondos: rango.getBackgrounds(),
    coloresFuente: rango.getFontColors(),
    fondosTipoEntrega: rangoTipoEntrega ? rangoTipoEntrega.getBackgrounds() : null,
    coloresFuenteTipoEntrega: rangoTipoEntrega ? rangoTipoEntrega.getFontColors() : null
  };

  PropertiesService.getScriptProperties().setProperty(
    PREFIJO_COLORES_ORIGINALES + vinculo.documentId + "::" + vinculo.numeroTabla,
    JSON.stringify(datos)
  );

}

// Restaura los colores (fondo + fuente) guardados previamente por
// guardarColoresOriginalesDeTabla() para esta tabla, y borra la
// propiedad guardada (ya cumplió su propósito). Si no hay nada
// guardado (por ejemplo, la tabla nunca llegó a marcarse como enviada
// con esta versión del script), no hace nada y sólo deja un registro
// en el log.
function restaurarColoresOriginalesDeTabla(vinculo, documentId) {

  const props = PropertiesService.getScriptProperties();
  const clave = PREFIJO_COLORES_ORIGINALES + documentId + "::" + vinculo.numeroTabla;
  const guardado = props.getProperty(clave);

  if (!guardado) {
    Logger.log(
      "Tabla " + vinculo.numeroTabla +
      ": no hay colores originales guardados para restaurar (documento " +
      documentId + ")."
    );
    return;
  }

  try {

    const datos = JSON.parse(guardado);

    const rango = obtenerRangoVisualDeTabla(vinculo);
    rango.setBackgrounds(datos.fondos);
    rango.setFontColors(datos.coloresFuente);

    if (datos.fondosTipoEntrega && datos.coloresFuenteTipoEntrega) {
      const rangoTipoEntrega = obtenerRangoTipoEntregaDeTabla(vinculo.sheet, vinculo);
      if (rangoTipoEntrega) {
        rangoTipoEntrega.setBackgrounds(datos.fondosTipoEntrega);
        rangoTipoEntrega.setFontColors(datos.coloresFuenteTipoEntrega);
      }
    }

    actualizarBordesInterioresDeTabla(vinculo);
    props.deleteProperty(clave);

  } catch (e) {
    Logger.log(
      "Tabla " + vinculo.numeroTabla +
      ": error al restaurar los colores originales: " + e
    );
  }

}

// Convierte un color hexadecimal ("#rrggbb") a su equivalente en gris,
// usando la fórmula estándar de luminancia percibida. Si el valor no
// tiene forma de color hex (null, "transparent", etc.) se devuelve tal
// cual, sin tocarlo.
function convertirHexAGris(hex) {

  const limpio = String(hex || "").trim();

  if (!/^#([0-9a-fA-F]{6})$/.test(limpio)) {
    return hex;
  }

  const r = parseInt(limpio.substr(1, 2), 16);
  const g = parseInt(limpio.substr(3, 2), 16);
  const b = parseInt(limpio.substr(5, 2), 16);

  const luminancia = Math.round(0.299 * r + 0.587 * g + 0.114 * b);
  const componente = ("0" + luminancia.toString(16)).slice(-2);

  return "#" + componente + componente + componente;

}


//========================================================================
// 12-QUATER) TIPO DE EVALUACIÓN POR ASIGNATURA (Grupal / Individual)
//========================================================================
// Matriz de configuración ubicada en Hoja 4, a la derecha del bloque de
// "Configuración de Recordatorios" (columnas AH en adelante):
//
//   AH15: "Tipo de Evaluacion"                    (etiqueta ancla)
//   AH16: "Evaluacion" | AI16, AJ16, ... : nombre de cada asignatura,
//         EXACTAMENTE igual al que aparece en el encabezado compartido
//         "Asignatura: ..." de esa tabla (ej. "Big Data").
//   AH18: "Eva 1"
//   AH19: "Eva 2"
//   AH20: "Eva 3"
//   AH21: "Eva 4"
//   Celdas AI18:AL21 (o más columnas, si se agregan asignaturas):
//     "Grupal" o "Individual", para esa combinación Eva x Asignatura.
//
// Comportamiento:
//   - "Grupal": no se aplica ningún cambio (o se revierte al color
//     original de la tabla, si antes había sido "Individual").
//   - "Individual": TODA la tabla correspondiente (incluida la fila de
//     integrantes "Parte 1/2/3(/4)") se tiñe con la MISMA escala de
//     colores que usa el encabezado compartido "Asignatura: ..." de esa
//     asignatura/sección (mismo color identificador, con distintos
//     tonos según el brillo original de cada celda — igual mecánica que
//     la escala de grises de "Inactiva", pero tiñendo con ese color en
//     vez de gris).
//
// La matriz se ubica buscando el texto ancla, así que sigue funcionando
// aunque se agreguen filas/columnas arriba o a la izquierda. Si no se
// encuentra la matriz, o la asignatura/fila "Eva N" de una tabla no
// aparece en ella, esa tabla se deja tal cual (no se le aplica ningún
// cambio), para no arriesgarse a colorear la tabla equivocada.
//========================================================================

const ETIQUETA_TIPO_EVALUACION = "Tipo de Evaluacion";
const TIPO_EVALUACION_INDIVIDUAL = "Individual";
const TIPO_EVALUACION_GRUPAL = "Grupal";
const PREFIJO_COLORES_DEFAULT_TIPO_EVAL = "coloresDefaultTipoEval::";

// Normaliza texto para comparar sin importar tildes, mayúsculas ni
// espacios de sobra (ej. "Evaluación" vs "Evaluacion", o "Big Data "
// vs "Big Data").
function normalizarTexto(texto) {
  return String(texto || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase();
}

// Ubica la celda ancla "Tipo de Evaluacion" en la hoja y devuelve la
// matriz ya parseada: columnas de asignaturas (col + nombre, leídos de
// la fila justo debajo de la etiqueta ancla) y filas "Eva N" (fila +
// número, leídas dos filas debajo de esa misma fila de encabezados).
// Devuelve null si no encuentra la etiqueta ancla, para no romper nada
// si la matriz todavía no existe o cambió de lugar.
function obtenerMatrizTipoEvaluacion(sheet) {

  const datos = sheet.getDataRange().getValues();
  let filaAncla = -1, colAncla = -1;

  for (let f = 0; f < datos.length && filaAncla === -1; f++) {
    for (let c = 0; c < datos[f].length; c++) {
      if (normalizarTexto(datos[f][c]) === normalizarTexto(ETIQUETA_TIPO_EVALUACION)) {
        filaAncla = f;
        colAncla = c;
        break;
      }
    }
  }

  if (filaAncla === -1) {
    Logger.log("No se encontró la etiqueta \"" + ETIQUETA_TIPO_EVALUACION + "\" en " + SHEET_NAME + ".");
    return null;
  }

  const filaHeader = filaAncla + 1;     // "Evaluacion" | Asignatura1 | Asignatura2 | ...
  const filaPrimeraEva = filaAncla + 2; // "Eva 1"

  if (filaHeader >= datos.length || filaPrimeraEva >= datos.length) {
    Logger.log("La matriz de Tipo de Evaluación no tiene el alto esperado (fila ancla " + (filaAncla + 1) + ").");
    return null;
  }

  const columnasAsignaturas = [];
  for (let c = colAncla + 1; c < datos[filaHeader].length; c++) {
    const nombre = String(datos[filaHeader][c] || "").trim();
    if (nombre !== "") {
      columnasAsignaturas.push({ col: c, nombre: nombre });
    }
  }

  const filasEva = [];
  for (let f = filaPrimeraEva; f < datos.length; f++) {
    const etiqueta = String(datos[f][colAncla] || "").trim();
    if (!etiqueta && filasEva.length === 0 && f === filaPrimeraEva) continue;
    const numero = normalizarTexto(etiqueta).match(/^eva(?:luacion)?[\s_.-]*(\d+)$/);
    if (!numero) break;
    if (numero) {
      filasEva.push({ fila: f, numero: parseInt(numero[1], 10) });
    }
  }

  return { colAncla: colAncla, filaAncla: filaAncla, columnasAsignaturas: columnasAsignaturas, filasEva: filasEva, datos: datos };

}

// Devuelve true si la celda {fila, col} (1-indexadas, como las que
// entrega un evento onEdit) cae dentro del área de VALORES de la matriz
// (las celdas "Grupal"/"Individual", no las etiquetas). Se usa desde
// onEdit para saber si hay que recalcular los colores.
// Crea el desplegable solamente en las intersecciones Eva × asignatura.
function configurarDesplegablesTipoEvaluacion() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return;
  const matriz = obtenerMatrizTipoEvaluacion(sheet);
  if (!matriz) return;

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList([TIPO_EVALUACION_GRUPAL, TIPO_EVALUACION_INDIVIDUAL], true)
    .setAllowInvalid(false)
    .build();
  matriz.filasEva.forEach(({ fila }) => {
    matriz.columnasAsignaturas.forEach(({ col }) => {
      const celda = sheet.getRange(fila + 1, col + 1);
      celda.setDataValidation(regla);
      if (celda.isBlank()) celda.setValue(TIPO_EVALUACION_GRUPAL);
    });
  });
}

function celdaPerteneceAMatrizTipoEvaluacion(matriz, fila1, col1) {
  if (!matriz) return false;
  const filaOk = matriz.filasEva.some(function (e) { return (e.fila + 1) === fila1; });
  const colOk = matriz.columnasAsignaturas.some(function (a) { return (a.col + 1) === col1; });
  return filaOk && colOk;
}

// Devuelve "Individual" o "Grupal" para la tabla del vínculo dado,
// consultando la matriz ya parseada. Si algo no calza (matriz ausente,
// asignatura no listada, o Eva no encontrada), devuelve "Grupal" por
// defecto, así el sistema nunca aplica un cambio de color a la tabla
// equivocada por una coincidencia dudosa.
function normalizarAsignatura(nombre) {
  return normalizarTexto(nombre)
    .replace(/[^a-z0-9]+/g, " ")
    .trim()
    .replace(/\bia\b/g, "inteligencia artificial")
    .replace(/\b(?:de|en|para) inteligencia artificial\b/g, "inteligencia artificial")
    .replace(/\s+(?:i|ii|iii|iv|v|[1-5])$/, "");
}

function obtenerTipoDeEvaluacionDeTabla(vinculo, matriz) {

  if (!matriz) return TIPO_EVALUACION_GRUPAL;

  const matchEva = String(vinculo.textoEva || vinculo.nombrePersonalizado || "")
    .match(/\beva(?:luaci[oó]n)?[\s_-]*(\d+)/i);
  if (!matchEva) return TIPO_EVALUACION_GRUPAL;
  const numEva = Number(matchEva[1]);

  const nombresTabla = [
    vinculo.encabezado && vinculo.encabezado.asignatura,
    vinculo.asignaturaDeLaTabla
  ].map(normalizarAsignatura).filter(Boolean);
  const columnas = matriz.columnasAsignaturas.map(a => ({
    col: a.col,
    nombre: normalizarAsignatura(a.nombre)
  }));
  const exactas = columnas.filter(a => nombresTabla.includes(a.nombre));
  const candidatas = exactas.length ? exactas : columnas.filter(a =>
    a.nombre && nombresTabla.some(nombre =>
      nombre.startsWith(a.nombre + " ") || a.nombre.startsWith(nombre + " ")
    )
  );
  if (candidatas.length !== 1) return TIPO_EVALUACION_GRUPAL;
  const colAsignatura = candidatas[0];

  const filaEva = matriz.filasEva.find(function (e) { return e.numero === numEva; });
  if (!filaEva) return TIPO_EVALUACION_GRUPAL;

  const valor = normalizarTexto(matriz.datos[filaEva.fila][colAsignatura.col]);
  return (valor === normalizarTexto(TIPO_EVALUACION_INDIVIDUAL)) ? TIPO_EVALUACION_INDIVIDUAL : TIPO_EVALUACION_GRUPAL;

}

// Atajo: devuelve true si el Tipo de Evaluación de esta tabla (leído
// desde la matriz de Hoja 4) es "Individual". Se usa para CONGELAR
// (dejar de recalcular) Avance General, Avance Individual, Días
// restantes y Estado Riesgo de esa tabla específica, exactamente igual
// que ya se hace con las tablas marcadas como "Inactiva" — ver
// actualizarAvanceYRiesgo() y actualizarDiasRestantesYRiesgoDeTabla().
// Vuelve a leer la matriz cada vez que se llama (sheet.getDataRange()
// es una sola llamada liviana), para no tener que pasar el parámetro
// "matriz" a través de funciones que hoy no lo reciben.
function esTablaDeEvaluacionIndividual(vinculo, sheetOpcional) {
  if (!vinculo) return false;
  const sheet = sheetOpcional || vinculo.sheet;
  if (!sheet) return false;
  const matriz = obtenerMatrizTipoEvaluacion(sheet);
  if (!matriz) return false;
  return obtenerTipoDeEvaluacionDeTabla(vinculo, matriz) === TIPO_EVALUACION_INDIVIDUAL;
}

// Busca, para la tabla del vínculo dado, la celda del encabezado
// compartido "Asignatura: ..." que le corresponde (misma columna que
// "Eva_N", buscando hacia arriba desde el inicio de su rango principal
// — misma lógica que ya usa obtenerVinculos() para leer el TEXTO de ese
// encabezado). Se usa aquí para leer su COLOR DE FONDO, que es el color
// identificador de esa asignatura/sección.
function obtenerCeldaEncabezadoDeTabla(sheet, vinculo) {
  const col = vinculo.columnaAsignatura;
  const filaTabla = vinculo.filaTitulo;
  if (!col || filaTabla <= 1) return null;

  const valores = sheet.getRange(1, col, filaTabla - 1, 1).getDisplayValues();
  for (let i = valores.length - 1; i >= 0; i--) {
    if (/^\s*Asignatura\s*:/i.test(valores[i][0])) {
      return sheet.getRange(i + 1, col);
    }
  }
  return null;
}

// El formato pertenece al bloque que contiene el botón Informe.
// El rango declarado se conserva para la sincronización con Docs.
function obtenerRangoVisualDeTabla(vinculo) {
  const rango = vinculo.rangoSheet;
  const alto = Math.min(rango.getNumRows(), 16);
  return vinculo.sheet.getRange(
    vinculo.filaTitulo, vinculo.columnaAsignatura, alto, vinculo.anchoTabla
  );
}

// Las líneas suaves separan celdas del mismo grupo visual. El contorno,
// las divisiones entre integrantes y los límites entre secciones se conservan.
function claveIndicadoresIndividuales(vinculo) {
  return "indicadoresIndividual::" + vinculo.sheet.getSheetId() + "::" +
    vinculo.celdaBoton.getA1Notation();
}

function ajustarIndicadoresIndividuales(vinculo, ocultar) {
  const props = PropertiesService.getScriptProperties();
  const clave = claveIndicadoresIndividuales(vinculo);
  const guardado = props.getProperty(clave);
  if (!ocultar && !guardado) return;

  const datos = guardado ? JSON.parse(guardado) : { nota: "", desplegables: [] };
  const criterios = SpreadsheetApp.DataValidationCriteria;

  function cambiarFlecha(celda, regla, mostrar) {
    if (!regla) return false;
    const tipo = regla.getCriteriaType();
    if (tipo !== criterios.VALUE_IN_LIST && tipo !== criterios.VALUE_IN_RANGE) return false;
    const [opciones, visible] = regla.getCriteriaValues();
    if (visible === mostrar) return false;

    const copia = regla.copy();
    if (tipo === criterios.VALUE_IN_LIST) copia.requireValueInList(opciones, mostrar);
    else copia.requireValueInRange(opciones, mostrar);
    celda.setDataValidation(copia.build());
    return true;
  }

  if (!ocultar) {
    datos.desplegables.forEach(a1 => {
      const celda = vinculo.sheet.getRange(a1);
      cambiarFlecha(celda, celda.getDataValidation(), true);
    });
    if (datos.nota && !vinculo.celdaId.getNote()) vinculo.celdaId.setNote(datos.nota);
    props.deleteProperty(clave);
    return;
  }

  const rango = obtenerRangoVisualDeTabla(vinculo);
  const posiciones = new Set(datos.desplegables);
  rango.getDataValidations().forEach((fila, i) => {
    fila.forEach((regla, j) => {
      if (!regla) return;
      const celda = rango.getCell(i + 1, j + 1);
      if (cambiarFlecha(celda, regla, false)) posiciones.add(celda.getA1Notation());
    });
  });
  datos.desplegables = Array.from(posiciones);
  const nota = vinculo.celdaId.getNote();
  if (nota) datos.nota = nota;
  props.setProperty(clave, JSON.stringify(datos));
  if (nota) vinculo.celdaId.clearNote();
}

function actualizarBordesInterioresDeTabla(vinculo, colorUniforme) {
  const rango = obtenerRangoVisualDeTabla(vinculo);
  const sheet = vinculo.sheet;
  const alto = rango.getNumRows();
  const ancho = rango.getNumColumns();
  const fila = rango.getRow();
  const col = rango.getColumn();
  const estilo = SpreadsheetApp.BorderStyle.SOLID;
  const tipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);

  if (colorUniforme) {
    rango.setBorder(true, true, true, true, true, true, colorUniforme, estilo);
    if (tipoEntrega) {
      tipoEntrega.setBorder(true, true, true, true, false, true, colorUniforme, estilo);
    }
    return;
  }

  const borde = "#000000";
  rango.setBorder(true, true, true, true, false, false, borde, estilo);
  if (tipoEntrega) {
    tipoEntrega.setBorder(true, true, true, true, false, true, borde, estilo);
  }

  // Título, datos de evaluación, gestión, riesgo, flujo y tareas.
  [0, 1, 3, 5, 6, 9].filter(offset => offset < alto - 1).forEach(offset => {
    sheet.getRange(fila + offset, col, 1, ancho)
      .setBorder(null, null, true, null, null, null, borde, estilo);
  });

  if (alto >= 6) {
    [col, col + ancho - 2].forEach(columna => {
      sheet.getRange(fila + 2, columna, 4, 1)
        .setBorder(null, null, null, true, null, null, borde, estilo);
    });
  }
  if (alto <= 7) return;
  sheet.getRange(fila + 7, col, alto - 7, ancho)
    .setBorder(null, null, null, null, true, null, borde, estilo);

  if (alto <= 11) return;
  const tareas = sheet.getRange(fila + 10, col, alto - 10, ancho);
  const fondos = tareas.getBackgrounds();
  for (let j = 0; j < ancho; j++) {
    const color = oscurecerColorTabla(fondos[0][j], 18);
    tareas.offset(0, j, alto - 10, 1)
      .setBorder(null, null, null, null, null, true, color, estilo);
  }
}

// Igual que convertirHexAGris, pero en vez de un gris neutro, mezcla
// cada color con un color base (el color identificador de la
// asignatura/sección), preservando el mismo brillo relativo que tenía
// el color original: las celdas que ya eran claras quedan cerca del
// blanco, y las que eran más oscuras quedan más cerca del color base.
// Si hex o colorBase no tienen forma de color hex válido, se devuelve
// hex sin tocar.
function oscurecerColorTabla(hex, cantidad) {
  if (!/^#[0-9a-f]{6}$/i.test(hex)) return hex;
  return "#" + [1, 3, 5].map(pos => {
    const canal = parseInt(hex.slice(pos, pos + 2), 16);
    return Math.max(0, canal - cantidad).toString(16).padStart(2, "0");
  }).join("");
}

function convertirHexAEscalaDeColor(hex, colorBase) {

  const limpio = String(hex || "").trim();
  const baseLimpio = String(colorBase || "").trim();

  if (!/^#([0-9a-fA-F]{6})$/.test(limpio) || !/^#([0-9a-fA-F]{6})$/.test(baseLimpio)) {
    return hex;
  }

  const r = parseInt(limpio.substr(1, 2), 16);
  const g = parseInt(limpio.substr(3, 2), 16);
  const b = parseInt(limpio.substr(5, 2), 16);
  const luminancia = 0.299 * r + 0.587 * g + 0.114 * b; // 0 (negro) .. 255 (blanco)
  const t = luminancia / 255; // 1 = blanco, 0 = negro

  const baseR = parseInt(baseLimpio.substr(1, 2), 16);
  const baseG = parseInt(baseLimpio.substr(3, 2), 16);
  const baseB = parseInt(baseLimpio.substr(5, 2), 16);

  const mezclar = function (canalBase) {
    const valor = Math.round(canalBase * (1 - t) + 255 * t);
    return ("0" + valor.toString(16)).slice(-2);
  };

  return "#" + mezclar(baseR) + mezclar(baseG) + mezclar(baseB);

}

// Guarda, en las Propiedades del Script, la paleta de colores (fondo +
// fuente) ACTUAL de la tabla. Por defecto (forzar = false/undefined) solo
// guarda si todavía no había una paleta guardada para esa tabla; si
// forzar = true, la pisa siempre con los colores actuales.
// Esto sirve como línea base para poder:
//   a) recalcular siempre la tinta a partir de los mismos colores
//      "Grupal" mientras la tabla permanece en "Individual" (así
//      re-aplicar esta función varias veces seguidas -cada apertura de
//      la hoja, cada edición de la matriz- no va desviando el color en
//      cada pasada), y
//   b) restaurar esos mismos colores "Grupal" cuando la evaluación
//      vuelve a "Grupal".
// IMPORTANTE: aplicarTipoDeEvaluacionATabla() llama a esta función con
// forzar = true exactamente en el momento de una transición REAL
// Grupal -> Individual, para capturar de nuevo los colores "Grupal" tal
// como estén en ESE momento (por si el usuario los cambió a mano
// mientras la tabla estaba en Grupal). Si siempre se guardara solo la
// primera vez, esos cambios manuales posteriores se perderían al volver
// a "Grupal" (se restauraría la paleta vieja en vez de la actual).
function guardarColoresDefaultDeTablaSiNoExisten(sheet, vinculo, forzar) {

  const clave = PREFIJO_COLORES_DEFAULT_TIPO_EVAL + vinculo.numeroTabla;
  const props = PropertiesService.getScriptProperties();
  if (!forzar && props.getProperty(clave)) return;

  const rango = obtenerRangoVisualDeTabla(vinculo);
  const rangoTipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);

  const datos = {
    fondos: rango.getBackgrounds(),
    coloresFuente: rango.getFontColors(),
    fondosTipoEntrega: rangoTipoEntrega ? rangoTipoEntrega.getBackgrounds() : null,
    coloresFuenteTipoEntrega: rangoTipoEntrega ? rangoTipoEntrega.getFontColors() : null
  };

  props.setProperty(clave, JSON.stringify(datos));

}

function obtenerColoresDefaultDeTabla(vinculo) {
  const clave = PREFIJO_COLORES_DEFAULT_TIPO_EVAL + vinculo.numeroTabla;
  const guardado = PropertiesService.getScriptProperties().getProperty(clave);
  return guardado ? JSON.parse(guardado) : null;
}

// Aplica (o revierte) el color de "Tipo de Evaluación" a UNA tabla,
// según lo que diga la matriz de Hoja 4 para su Eva/asignatura. No toca
// tablas que ya estén "Inactiva" (en escala de grises): ese estado ya
// tiene su propio mecanismo de guardado/restauración de colores, y no
// conviene mezclarlos mientras la tabla está "congelada".
function esPaletaGrupalValida(datos, rango) {
  if (!datos || !Array.isArray(datos.fondos) || !Array.isArray(datos.coloresFuente)) return false;
  const alto = rango.getNumRows();
  const ancho = rango.getNumColumns();
  const coincide = matriz => matriz.length === alto &&
    matriz.every(fila => Array.isArray(fila) && fila.length === ancho);
  return coincide(datos.fondos) && coincide(datos.coloresFuente) &&
    datos.fondos[1][0] !== datos.coloresFuente[1][0];
}

function reconstruirPaletaGrupal(sheet, vinculo, rango) {
  const valores = rango.getDisplayValues();
  const ancho = rango.getNumColumns();
  const flujo = valores[6].map(valor => FLUJOS_INTEGRANTES[valor.trim()]).find(Boolean) || [];
  const encargado = COLOR_POR_INTEGRANTE[valores[3][0].trim()] || "#d9d9d9";
  const fondos = valores.map((fila, i) => fila.map((valor, j) => {
    if (i === 0) return "#4285f4";
    if (i === 1) return "#a4c2f4";
    if (i === 2 && j === ancho - 1) return "#0000ff";
    if ((i === 2 || i === 3) && j === 0) return encargado;
    if (i <= 5) return "#d9d9d9";
    if (i === 6) return COLOR_POR_INTEGRANTE[flujo[0]] || "#d9d9d9";
    if (i <= 9) return COLOR_POR_INTEGRANTE[flujo[j]] || "#d9d9d9";
    return "#ea9999";
  }));
  rango.setBackgrounds(fondos).setFontColor("#000000");
  rango.getCell(3, ancho).setFontColor("#ffffff");
  const tipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);
  if (tipoEntrega) tipoEntrega.setBackground("#4285f4").setFontColor("#000000");
}

function aplicarTipoDeEvaluacionATabla(sheet, vinculo, matriz) {

  if (obtenerEstadoTabla(vinculo) === "Inactiva") return;

  const rango = obtenerRangoVisualDeTabla(vinculo);
  const tipo = obtenerTipoDeEvaluacionDeTabla(vinculo, matriz);
  const celdaSuperiorDerecha = obtenerCeldaEncabezadoDerecha(vinculo);
  const encabezadoEval = rango.getCell(2, 1);
  const marcadorAnterior = celdaSuperiorDerecha.getValue() === TIPO_EVALUACION_INDIVIDUAL;
  const props = PropertiesService.getScriptProperties();
  const tablaOculta = marcadorAnterior ||
    Boolean(props.getProperty(claveIndicadoresIndividuales(vinculo))) ||
    encabezadoEval.getFontColor() === encabezadoEval.getBackground();

  if (tipo === TIPO_EVALUACION_GRUPAL) {
    if (!tablaOculta) return;
    const datos = obtenerColoresDefaultDeTabla(vinculo);
    if (esPaletaGrupalValida(datos, rango)) {
      rango.setBackgrounds(datos.fondos).setFontColors(datos.coloresFuente);
      const tipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);
      if (tipoEntrega && datos.fondosTipoEntrega && datos.fondosTipoEntrega.length === 2) {
        tipoEntrega.setBackgrounds(datos.fondosTipoEntrega);
        tipoEntrega.setFontColors(datos.coloresFuenteTipoEntrega || [["#000000"], ["#000000"]]);
      }
    } else {
      reconstruirPaletaGrupal(sheet, vinculo, rango);
    }
    if (marcadorAnterior) celdaSuperiorDerecha.clearContent();
    actualizarBordesInterioresDeTabla(vinculo);
    actualizarDiasRestantesYRiesgoDeTabla(sheet, vinculo);
    ajustarIndicadoresIndividuales(vinculo, false);
    return;
  }

  // tipo === "Individual"
  const celdaEncabezado = obtenerCeldaEncabezadoDeTabla(sheet, vinculo);
  const colorBase = celdaEncabezado ? celdaEncabezado.getBackground() : null;
  if (!colorBase || colorBase === "#ffffff") return; // sin color identificador -> no se aplica nada

  if (!tablaOculta) guardarColoresDefaultDeTablaSiNoExisten(sheet, vinculo, true);

  const colorIndividual = oscurecerColorTabla(colorBase, 55);
  rango.setBackground(colorIndividual).setFontColor(colorIndividual);

  const rangoTipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);
  if (rangoTipoEntrega) {
    rangoTipoEntrega.setBackground(colorIndividual).setFontColor(colorIndividual);
  }
  actualizarBordesInterioresDeTabla(vinculo, colorIndividual);
  ajustarIndicadoresIndividuales(vinculo, true);


}

// Recorre las 20 tablas y aplica/revierte el color de "Tipo de
// Evaluación" en cada una, según la matriz de Hoja 4. Se llama sola
// desde onOpen() y desde onEdit() (cuando se edita una celda dentro de
// la matriz). Si la matriz no existe todavía, no hace nada (no arriesga
// a tocar colores sin la fuente de verdad).
// Ejecutar una vez al actualizar una hoja con líneas ya alteradas.
function repararFormatoTablas() {
  configurarDesplegablesTipoEvaluacion();
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return;
  const matriz = obtenerMatrizTipoEvaluacion(sheet);
  if (!matriz) throw new Error("No se encontró la matriz Tipo de Evaluación en " + SHEET_NAME);
  obtenerVinculos(sheet).forEach(vinculo => {
    aplicarTipoDeEvaluacionATabla(sheet, vinculo, matriz);
    if (obtenerTipoDeEvaluacionDeTabla(vinculo, matriz) !== TIPO_EVALUACION_INDIVIDUAL ||
        obtenerEstadoTabla(vinculo) === "Inactiva") {
      actualizarBordesInterioresDeTabla(vinculo);
      actualizarDiasRestantesYRiesgoDeTabla(sheet, vinculo);
    }
  });
}

function aplicarTipoDeEvaluacionATodasLasTablas() {

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return;

  const matriz = obtenerMatrizTipoEvaluacion(sheet);
  if (!matriz) return;

  const vinculos = obtenerVinculos(sheet);

  vinculos.forEach(function (vinculo) {
    try {
      aplicarTipoDeEvaluacionATabla(sheet, vinculo, matriz);
    } catch (e) {
      Logger.log("Tabla " + vinculo.numeroTabla + ": error aplicando Tipo de Evaluación: " + e);
    }
  });

}


//========================================================================
// 13) CREAR LOS DISPARADORES DEL PROYECTO
//     Correr esta función UNA sola vez, manualmente, desde la CUENTA
//     PRINCIPAL (la misma con la que todo el equipo debe compartir sus
//     Google Docs como Editor, y la misma que debe tener acceso a la
//     plantilla). Los triggers quedarán ejecutándose con la identidad
//     de quien los crea.
//========================================================================

function configurarDisparadores() {

  // Borra triggers previos de esta función para no duplicarlos.
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "sincronizarBidireccional") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("sincronizarBidireccional")
    .timeBased()
    .everyMinutes(1)
    .create();

  // Borra triggers previos de enviarRecordatoriosPendientes para no
  // duplicarlos, e instala uno nuevo que corre cada 1 minuto. IMPORTANTE:
  // no se usa .everyHours(1) porque ese tipo de trigger NO se dispara
  // necesariamente en punto (:00) — Apps Script solo garantiza que corre
  // "aproximadamente" una vez por hora, en el minuto en que se creó el
  // trigger (podría ser, por ejemplo, siempre a la :37). Como
  // enviarRecordatoriosPendientes compara la hora Y el minuto configurados
  // por cada persona contra una ventana de tiempo (ver
  // VENTANA_ENVIO_RECORDATORIO_MINUTOS más abajo), necesita correr con
  // más frecuencia para no "saltarse" el horario elegido.
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "enviarRecordatoriosPendientes") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("enviarRecordatoriosPendientes")
    .timeBased()
    .everyMinutes(INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS)
    .create();

  // El menú "📄 Informes" (onOpen) y el aviso al seleccionar celda
  // (onSelectionChange) son triggers SIMPLES: se activan solos, sin
  // necesidad de instalarlos aquí. No hace falta (ni se puede) crear
  // un trigger instalable para ellos.

  Logger.log(
    "Disparadores creados, ejecutándose como " +
    Session.getEffectiveUser().getEmail() +
    ": sincronizarBidireccional (cada 1 min) y enviarRecordatoriosPendientes " +
    "(cada " + INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS + " min). El menú 📄 Menu Informes se activa solo al abrir la hoja."
  );

}

// Se mantiene por compatibilidad si solo quieres el trigger de sync.
function crearTriggerCada1Minuto() {

  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "sincronizarBidireccional") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("sincronizarBidireccional")
    .timeBased()
    .everyMinutes(1)
    .create();

  Logger.log(
    "Trigger creado: sincronizarBidireccional cada 1 minuto, ejecutándose como " +
    Session.getEffectiveUser().getEmail()
  );

}


//========================================================================
// 14) DIAGNÓSTICO — correr manualmente cuando algo no sincroniza
//     Revisa, para cada vínculo registrado en la hoja, si el documento
//     se puede abrir con la cuenta que ejecuta el script. No modifica
//     ninguna tabla, solo reporta.
//========================================================================

function verificarAccesoDocumentos() {

  const cuentaEjecutora = Session.getEffectiveUser().getEmail();
  Logger.log("=== Diagnóstico de acceso ===");
  Logger.log("Cuenta que ejecuta el script: " + (cuentaEjecutora || "(no disponible)"));
  Logger.log(
    "Todos los Google Docs deben estar compartidos como Editor con esta cuenta."
  );

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName(SHEET_NAME);

  const vinculos = obtenerVinculos(sheet);

  vinculos.forEach(vinculo => {

    if (vinculo.documentId === "") {
      const mensaje = "⏳ Pendiente — Tabla " + vinculo.numeroTabla + ": aún no se creó el informe (usa \"" + TEXTO_BOTON_CREAR_INFORME + "\").";
      Logger.log(mensaje);
      marcarEstado(vinculo, mensaje);
      return;
    }

    try {
      const doc = DocumentApp.openById(vinculo.documentId);
      const nombre = doc.getName();
      const tablaVinculada = localizarTablaVinculada(doc, vinculo);

      const mensaje =
        "✅ OK — Tabla " + vinculo.numeroTabla + " (\"" + nombre + "\") — " +
        (tablaVinculada ? "tabla ya insertada" : "pendiente de insertar (buscará " + MARCADOR_TABLA + ")");

      Logger.log(mensaje);
      marcarEstado(vinculo, mensaje);

    } catch (e) {

      const mensaje =
        "❌ SIN ACCESO — Tabla " + vinculo.numeroTabla + " (ID " + vinculo.documentId + "): " +
        "comparte el documento como Editor con " + cuentaEjecutora;

      Logger.log(mensaje);
      marcarEstado(vinculo, mensaje);

    }

  });

  Logger.log("=== Fin diagnóstico ===");

}


//========================================================================
// 15) REINICIAR ESTADO GUARDADO
//========================================================================

// Reinicia solo los "hashes" de comparación (mismo comportamiento que la
// versión original): la próxima ejecución no fuerza ninguna dirección,
// solo vuelve a tomar el estado actual como punto de partida. Las tablas
// ya insertadas (bookmarks) NO se pierden.
function reiniciarBaseline() {

  const props = PropertiesService.getScriptProperties();
  const claves = props.getKeys();

  claves.forEach(k => {
    if (k.startsWith("HASH_SHEETS::") || k.startsWith("HASH_DOCS::")) {
      props.deleteProperty(k);
    }
  });

  Logger.log("Baseline reiniciado. La próxima ejecución sólo guardará el estado actual sin sincronizar (ver CASO B).");

}

// Olvida TODO lo aprendido (hashes + bookmarks) para uno o todos los
// vínculos. Úsalo si un documento fue recreado y quieres que el script
// vuelva a buscar el marcador [TABLA] desde cero.
// Ejemplo: reiniciarVinculacionCompleta("ID_DEL_DOCUMENTO") o sin
// argumentos para reiniciar todo.
// NOTA: esto NO borra el ID guardado en la celda de Sheets; si quieres
// que se cree un documento nuevo, primero debes borrar manualmente el
// contenido de esa celda de ID.
function reiniciarVinculacionCompleta(documentId) {

  const props = PropertiesService.getScriptProperties();
  const claves = props.getKeys();

  claves.forEach(k => {
    const esClaveDeSync =
      k.startsWith("HASH_SHEETS::") ||
      k.startsWith("HASH_DOCS::") ||
      k.startsWith("BOOKMARK::");

    if (!esClaveDeSync) return;

    if (!documentId || k.indexOf("::" + documentId + "::") !== -1 || k.endsWith("::" + documentId)) {
      props.deleteProperty(k);
    }
  });

  Logger.log(
    documentId
      ? "Vinculación reiniciada para el documento " + documentId + "."
      : "Vinculación reiniciada para TODOS los documentos."
  );

}


//========================================================================
// 16) LIMPIEZA — revertir celdas que hayan quedado con el enlace tipo
//     botón ("📄 Abrir informe", =HYPERLINK(...)) de una versión anterior
//     de prueba, y dejarlas de nuevo con el ID en texto plano. Solo hace
//     falta correrla UNA vez, manualmente, si llegaste a probar esa
//     versión sobre datos reales. Si nunca la usaste, no hace falta.
//========================================================================

function limpiarEnlacesInformesAntiguos() {

  const sheet = SpreadsheetApp
    .openById(SPREADSHEET_ID)
    .getSheetByName(SHEET_NAME);

  const rangoCompleto = sheet.getDataRange();
  const formulas = rangoCompleto.getFormulas();
  let limpiadas = 0;

  for (let i = 0; i < formulas.length; i++) {
    for (let j = 0; j < formulas[i].length; j++) {

      const formula = String(formulas[i][j] || "").trim();

      if (formula.toUpperCase().startsWith("=HYPERLINK(")) {

        const coincidencia = formula.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);
        if (!coincidencia) continue;

        const celda = sheet.getRange(i + 1, j + 1);

        celda
          .setFormula("")
          .setValue(coincidencia[1])
          .setBackground(null)
          .setFontColor(null)
          .setFontWeight("normal")
          .setHorizontalAlignment("left")
          .setVerticalAlignment("bottom");

        limpiadas++;

      }

    }
  }

  Logger.log("Celdas revertidas a ID en texto plano: " + limpiadas);

}


//========================================================================
// 17) SELECTOR DE HORA Y MINUTO — Tabla "Configuración de Recordatorios"
//     (Hoja 4)
//========================================================================
//
//  Qué hace:
//  - Las columnas "Hora" y "Min" tienen cada una un desplegable nativo de
//    Sheets (Datos > Validación de datos > Lista): "Hora" con "00" a
//    "23", "Min" con "00" a "59". Se instalan automáticamente desde
//    onOpen() (sección 12) por configurarSelectorHoraRecordatorios() y
//    configurarSelectorMinutoRecordatorios().
//  - Elegir hora y minuto son ediciones de celda normales: no ejecutan
//    código del script, así que NINGUNA persona (Fran, Luis, Juan, ni
//    nadie que se agregue después) recibe el aviso de "Se requiere
//    autorización" al elegirlas, ni siquiera la primera vez.
//  - No hace falta ningún archivo HTML adicional ni menú aparte: se
//    reemplazó el antiguo diálogo modal (SelectorHora.html) por estos
//    dos desplegables. Si ese archivo HTML seguía instalado en el
//    proyecto de Apps Script, ya no se usa y se puede borrar sin
//    problema.
//========================================================================

// Fila donde están los encabezados de la tabla ("Nombre", "Correo", ... "Hora").
const FILA_ENCABEZADO_RECORDATORIOS = 6;

// Columna "Nombre" (AH = 34).
// CORREGIDO: estaba en 33 (AG), un desfase de una columna respecto del
// layout real de la hoja (verificado contra los datos: "Fran"/"Juan"/
// "Luis"/"Maria" están en AH7:AH10, no en AG7:AG10). Ese desfase hacía
// que Nombre, Correo, Notificar, Dias con anticipación y Hora se
// leyeran/escribieran todos una columna a la izquierda de donde
// realmente están los datos.
const COL_NOMBRE_RECORDATORIOS = 34;

// Columna "Hora" (AL = 38).
const COL_HORA_RECORDATORIOS = 38;

// Columna "Min" (AM = 39). Desplegable aparte para los minutos, igual
// que "Hora" pero en su propia columna (ver imagen de la tabla).
const COL_MINUTO_RECORDATORIOS = 39;

// Columna "Correo" (AI = 35).
const COL_CORREO_RECORDATORIOS = 35;

// Columna "Notificar tarea pendiente" (AJ = 36). Valores: "Activo" / "Inactivo".
const COL_NOTIFICAR_RECORDATORIOS = 36;

// Columna "Dias con anticipacion" (AK = 37).
const COL_DIAS_ANTICIPACION_RECORDATORIOS = 37;

// Cantidad máxima de personas que puede tener la tabla "Configuración de
// Recordatorios" (AH7 en adelante). Antes estaba fijo en 4 (Fran, Juan,
// Luis, Maria) repetido en dos funciones distintas; ahora es UNA sola
// constante para poder agregar integrantes sin tocar el resto del código.
// Súbelo si necesitas más filas (cada unidad = una fila nueva, ej. 8 =
// AH7:AH14). No hace falta que todas las filas estén ocupadas: las que
// queden con "Nombre" vacío simplemente se ignoran al enviar recordatorios
// (ver obtenerConfiguracionRecordatorios), pero SÍ conviene dejar margen
// aquí para poder ingresar nuevas personas sin volver a tocar el código.
const CANTIDAD_PERSONAS_RECORDATORIOS = 5; // AH7:AH11 — 5 personas en total

// Lista de horas para el desplegable nativo de la columna "Hora" de la
// tabla de Recordatorios: ["00", "01", ..., "23"]. Reemplaza al selector
// modal (SelectorHora.html) para que elegir una hora sea una edición de
// celda normal (Datos > Validación de datos > Lista) y NO una ejecución
// de código del script — así ninguna persona (ni Fran, ni Luis, ni Juan)
// recibe el aviso de "Se requiere autorización" al elegir su hora, ni
// siquiera la primera vez.
const OPCIONES_HORA_RECORDATORIOS = Array.from({ length: 24 }, function (_, i) {
  return (i < 10 ? "0" : "") + i;
});

// Lista de minutos para el desplegable nativo de la columna "Min":
// ["00", "01", ..., "59"]. Misma lógica que OPCIONES_HORA_RECORDATORIOS:
// es un desplegable nativo, no un diálogo, así que no pide autorización.
const OPCIONES_MINUTO_RECORDATORIOS = Array.from({ length: 60 }, function (_, i) {
  return (i < 10 ? "0" : "") + i;
});

// Prefijo de las claves en PropertiesService usadas para no reenviar dos
// veces el mismo recordatorio (una persona, una tarea puntual -tabla +
// parte-, un mismo día).
const PREFIJO_RECORDATORIO_ENVIADO = "RECORDATORIO_ENVIADO::";

// Columna "Notificar para enviar el informe" (AN = 40). Activo/Inactivo:
// controla si esa persona recibe el recordatorio de "hay que enviar el
// informe" para las evaluaciones en las que ella es la "Encargado
// Gestión" (el desplegable C9/J9/P9/V9/AB9... de cada tabla, NO la
// columna "Notificar tarea pendiente" de más arriba, que es para las
// Partes 1/2/3 individuales).
const COL_NOTIFICAR_ENVIO_INFORME = 40;

// Hora fija a la que se envía el recordatorio de "enviar el informe":
// SIEMPRE 08:00 del mismo día de la "Fecha Entrega" de la tabla, sin
// importar la hora que esa persona tenga configurada en las columnas
// "Hora"/"Min" (esas son exclusivas del recordatorio de tareas
// pendientes). No es una hora editable desde la hoja.
const HORA_NOTIFICACION_ENVIO_INFORME = 8;
const MINUTO_NOTIFICACION_ENVIO_INFORME = 0;

// Prefijo de las claves en PropertiesService para no reenviar dos veces
// el mismo recordatorio de "enviar el informe" (una persona, una tabla,
// un mismo día).
const PREFIJO_NOTIFICACION_INFORME_ENVIADA = "NOTIF_INFORME_ENVIADA::";

//========================================================================
// HOJA 5 — "Control de Envío de Notificaciones" (tickets automáticos)
//========================================================================
//  Cuadrícula de casillas de verificación (checkbox = TRUE/FALSE) que
//  registra, para cada persona (Fran/Juan/Luis/Maria/[vacío] — mismo
//  orden que la tabla "Configuración de Recordatorios" de Hoja 4) y
//  cada una de sus 4 evaluaciones apiladas ("Eva 1" a "Eva 4", una por
//  cada FILAS_FLUJO) dentro de cada una de las 5 asignaturas (mismo
//  orden que BLOQUES_COLUMNAS_TABLAS), si YA se le envió cada uno de
//  los 3 tipos de correo que maneja el sistema:
//    1) Envío Notificación Tarea Pendiente   (enviarRecordatoriosPendientes)
//    2) Envío Notificación para enviar el informe (enviarNotificacionesEnvioInforme)
//    3) Notificación de informe Enviado      (procesarColaEnvios)
//
//  El script NUNCA decide a quién avisar a partir de esta hoja (esa
//  lógica sigue siendo, como siempre, la tabla de Configuración de
//  Recordatorios + el Encargado Gestión/Flujo de cada tabla): esta
//  hoja es solo un REGISTRO de lectura para el usuario. Cada vez que
//  se envía un correo de verdad, se marca automáticamente el ticket
//  correspondiente aquí (ver marcarTicketHoja5, llamado desde los 3
//  lugares donde se envían los correos).
//========================================================================

const NOMBRE_HOJA5 = "Hoja 5";

// Primera fila y columna de datos de la cuadrícula (celda D10, ticket
// de "Tarea Pendiente" de Fran / Eva 1 / Innovación).
const FILA_PRIMERA_HOJA5 = 10;
const COL_PRIMERA_HOJA5 = 4; // D

// Cada persona ocupa 4 filas seguidas (Eva 1 a Eva 4); cada asignatura
// ocupa 3 columnas seguidas (Tarea Pendiente / Envío informe / Informe
// Enviado). Se reutilizan las mismas constantes/listas que ya generan
// el resto de la hoja, para que esta cuadrícula quede perfectamente
// sincronizada si algún día cambia la cantidad de personas, de tablas
// apiladas por bloque, o de asignaturas.
const FILAS_POR_PERSONA_HOJA5 = FILAS_FLUJO.length;                  // 4 (Eva 1..4)
const COLS_POR_ASIGNATURA_HOJA5 = 3;                                  // Tarea Pendiente / Envío informe / Informe Enviado
const TOTAL_FILAS_HOJA5 = CANTIDAD_PERSONAS_RECORDATORIOS * FILAS_POR_PERSONA_HOJA5;
const TOTAL_COLUMNAS_HOJA5 = BLOQUES_COLUMNAS_TABLAS.length * COLS_POR_ASIGNATURA_HOJA5;

// Offset de columna (0/1/2), dentro del bloque de 3 columnas de cada
// asignatura, para cada uno de los 3 tipos de notificación.
const TIPO_HOJA5_TAREA_PENDIENTE = 0;
const TIPO_HOJA5_ENVIO_INFORME = 1;
const TIPO_HOJA5_INFORME_ENVIADO = 2;

// Símbolos que se escriben en la cuadrícula de Hoja 5 en vez de
// TRUE/FALSE (casilla de verificación): "✓" si el envío se realizó
// correctamente, "✕" si se intentó pero falló. El color de fondo de
// la celda nunca se toca al escribir estos símbolos (ver
// marcarTicketHoja5): setValue() no modifica el relleno de la celda.
const SIMBOLO_TICKET_OK = "✓";
const SIMBOLO_TICKET_ERROR = "✕";

// Ubicación del "botón" (cuadro combinado con el texto "Restablecer",
// ver Q33:S34) que limpia todos los tickets de esta hoja.
const FILA_INICIO_RESTABLECER_HOJA5 = 33;
const FILA_FIN_RESTABLECER_HOJA5 = 34;
const COL_INICIO_RESTABLECER_HOJA5 = 17; // Q
const COL_FIN_RESTABLECER_HOJA5 = 19;    // S

// Devuelve la celda (Range) de Hoja 5 que corresponde a un ticket
// puntual: la persona (por nombre, ej. "Fran"), el número de tabla
// (vinculo.numeroTabla, 1 a 20) y el tipo de notificación (una de las
// constantes TIPO_HOJA5_...). Devuelve null si no se pudo ubicar (por
// ejemplo, si el nombre no está en la tabla de Configuración de
// Recordatorios, o si no existe la hoja "Hoja 5").
function obtenerCeldaTicketHoja5(nombrePersona, numeroTabla, tipoColumna) {

  const sheetHoja5 = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(NOMBRE_HOJA5);
  if (!sheetHoja5) return null;

  const sheetConfig = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sheetConfig) return null;

  const nombreNormalizado = String(nombrePersona || "").trim().toLowerCase();
  if (nombreNormalizado === "") return null;

  // Ubica el índice (0-based) de la persona dentro de AH7:AH11, para
  // saber qué bloque de FILAS_POR_PERSONA_HOJA5 filas le corresponde.
  let indicePersona = -1;
  for (let i = 0; i < CANTIDAD_PERSONAS_RECORDATORIOS; i++) {
    const nombreFila = String(
      sheetConfig.getRange(FILA_ENCABEZADO_RECORDATORIOS + 1 + i, COL_NOMBRE_RECORDATORIOS).getDisplayValue() || ""
    ).trim().toLowerCase();
    if (nombreFila === nombreNormalizado) {
      indicePersona = i;
      break;
    }
  }

  if (indicePersona === -1) return null;

  const numero = parseInt(numeroTabla, 10);
  if (isNaN(numero)) return null;

  // obtenerCeldasFlujo() genera las tablas en el orden:
  // FILAS_FLUJO (Eva 1..4) x BLOQUES_COLUMNAS_TABLAS (asignaturas), así
  // que numeroTabla = indiceEva * cantidadAsignaturas + indiceAsignatura + 1.
  const cantidadAsignaturas = BLOQUES_COLUMNAS_TABLAS.length;
  const indiceEva = Math.floor((numero - 1) / cantidadAsignaturas);       // 0..3
  const indiceAsignatura = (numero - 1) % cantidadAsignaturas;            // 0..4

  if (indiceEva < 0 || indiceEva >= FILAS_POR_PERSONA_HOJA5) return null;

  const fila = FILA_PRIMERA_HOJA5 + (indicePersona * FILAS_POR_PERSONA_HOJA5) + indiceEva;
  const col = COL_PRIMERA_HOJA5 + (indiceAsignatura * COLS_POR_ASIGNATURA_HOJA5) + tipoColumna;

  return sheetHoja5.getRange(fila, col);

}

// Marca el ticket correspondiente en Hoja 5 con "✓" (envío correcto) o
// "✕" (envío fallido), justo después de intentar enviar de verdad un
// correo. Antes de escribir, quita cualquier validación de datos tipo
// "casilla de verificación" que pudiera quedar en esa celda puntual
// (de una versión anterior de la hoja), para que el símbolo se pueda
// mostrar sin que Sheets lo rechace o lo convierta a TRUE/FALSE. El
// color de fondo de la celda NUNCA se toca aquí: setValue() no
// modifica el relleno de la celda. Nunca lanza error hacia quien la
// llama: si algo falla (Hoja 5 no existe, nombre no reconocido, etc.)
// solo deja constancia en el log, para no interrumpir el envío de
// correos por un problema de esta cuadrícula de registro.
function marcarTicketHoja5(nombrePersona, numeroTabla, tipoColumna, exito) {
  try {
    const celda = obtenerCeldaTicketHoja5(nombrePersona, numeroTabla, tipoColumna);
    if (celda) {
      celda.setDataValidation(null);
      celda.setValue(exito ? SIMBOLO_TICKET_OK : SIMBOLO_TICKET_ERROR);
    }
  } catch (e) {
    Logger.log(
      "Hoja 5: no se pudo marcar el ticket (" + nombrePersona + ", tabla " +
      numeroTabla + ", tipo " + tipoColumna + ", exito=" + exito + "): " + e
    );
  }
}

// Verdadero si el rango dado (una celda seleccionada, o el rango que
// entrega Sheets al seleccionar una celda combinada) cae dentro del
// cuadro "Restablecer" (Q33:S34) de Hoja 5.
function esCeldaRestablecerHoja5(rango) {
  const fila = rango.getRow();
  const col = rango.getColumn();
  return (
    fila >= FILA_INICIO_RESTABLECER_HOJA5 && fila <= FILA_FIN_RESTABLECER_HOJA5 &&
    col >= COL_INICIO_RESTABLECER_HOJA5 && col <= COL_FIN_RESTABLECER_HOJA5
  );
}

// Limpia TODOS los tickets (✓/✕) de la cuadrícula de Hoja 5. Se
// dispara al seleccionar el cuadro "Restablecer" (ver
// onSelectionChange). Es una operación puramente de Sheets (no usa
// DriveApp/DocumentApp), así que funciona sin problema como trigger
// simple, sin pedirle autorización a nadie.
// Quita cualquier validación de datos que quede en el rango (por
// compatibilidad con la antigua casilla de verificación) y borra el
// CONTENIDO con clearContent(), que nunca toca el formato/color de
// fondo de la celda: todas las celdas quedan vacías, con su color de
// fondo original intacto, listas para un nuevo ciclo de verificación
// y envío.
function restablecerTicketsHoja5() {

  const sheet = SpreadsheetApp.getActive().getSheetByName(NOMBRE_HOJA5);
  if (!sheet) return;

  const rango = sheet.getRange(
    FILA_PRIMERA_HOJA5, COL_PRIMERA_HOJA5,
    TOTAL_FILAS_HOJA5, TOTAL_COLUMNAS_HOJA5
  );

  rango.setDataValidation(null);
  rango.clearContent();

  SpreadsheetApp.getActive().toast(
    "Se restablecieron todos los tickets de notificaciones.",
    "Restablecer",
    5
  );

}

// Vacía (sin ✓ ni ✕, conservando el color de fondo) las 3 columnas de
// ticket de UNA tabla puntual (Tarea Pendiente / Envío informe /
// Informe Enviado), en la fila correspondiente de TODAS las personas
// de Hoja 5. Se usa cuando una tabla pasa a "Inactiva" (ver
// marcarTablaInactiva): como ya no se le va a disparar ninguna
// notificación más, sus celdas de ticket no deben seguir mostrando el
// último ✓/✕ que hayan quedado de cuando todavía estaba Activa.
function vaciarTicketsHoja5DeTabla(numeroTabla) {

  const sheetHoja5 = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(NOMBRE_HOJA5);
  if (!sheetHoja5) return;

  const numero = parseInt(numeroTabla, 10);
  if (isNaN(numero)) return;

  const cantidadAsignaturas = BLOQUES_COLUMNAS_TABLAS.length;
  const indiceEva = Math.floor((numero - 1) / cantidadAsignaturas);       // 0..3
  const indiceAsignatura = (numero - 1) % cantidadAsignaturas;            // 0..4

  if (indiceEva < 0 || indiceEva >= FILAS_POR_PERSONA_HOJA5) return;

  const colInicio = COL_PRIMERA_HOJA5 + (indiceAsignatura * COLS_POR_ASIGNATURA_HOJA5);

  for (let p = 0; p < CANTIDAD_PERSONAS_RECORDATORIOS; p++) {
    const fila = FILA_PRIMERA_HOJA5 + (p * FILAS_POR_PERSONA_HOJA5) + indiceEva;
    const rango = sheetHoja5.getRange(fila, colInicio, 1, COLS_POR_ASIGNATURA_HOJA5);
    rango.setDataValidation(null);
    rango.clearContent();
  }

}

// Remitente de los correos de recordatorio. Se reutiliza la misma cuenta
// que ya se usa para el correo de "evaluación enviada".
const REMITENTE_CORREO_RECORDATORIO = REMITENTE_CORREO_ENVIADO;

// ------------------------------------------------------------------
// SELECTOR DE HORA Y MINUTO — desplegables nativos (Hora: 00 a 23, Min:
// 00 a 59), NO un diálogo del script. Reemplazan al antiguo menú
// "🕐 Recordatorios" + SelectorHora.html + guardarHoraSeleccionada(),
// que obligaban a cada persona a autorizar el script para poder elegir
// su hora (porque abrir el diálogo ya era ejecutar código del proyecto
// bajo su propia cuenta). Con desplegables de Validación de datos,
// elegir la hora y el minuto son ediciones de celda comunes y
// corrientes: no disparan ningún permiso.
//
// Se instalan solos, desde onOpen(), igual que los otros desplegables de
// la hoja (Encargado, Notificar tarea pendiente).
function configurarSelectorHoraRecordatorios() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(OPCIONES_HORA_RECORDATORIOS, true)
    .setAllowInvalid(false)
    .build();

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;

  sheet
    .getRange(primeraFila, COL_HORA_RECORDATORIOS, CANTIDAD_PERSONAS_RECORDATORIOS, 1)
    .setDataValidation(regla);
}

// Desplegable nativo de minutos (00 a 59) en la columna "Min". Misma
// lógica que configurarSelectorHoraRecordatorios(), en su propia
// columna. Se instala sola desde onOpen().
function configurarSelectorMinutoRecordatorios() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(OPCIONES_MINUTO_RECORDATORIOS, true)
    .setAllowInvalid(false)
    .build();

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;

  sheet
    .getRange(primeraFila, COL_MINUTO_RECORDATORIOS, CANTIDAD_PERSONAS_RECORDATORIOS, 1)
    .setDataValidation(regla);
}

//========================================================================
// 18) RECORDATORIOS POR CORREO — Tabla "Configuración de Recordatorios"
//========================================================================
//
//  Qué hace:
//  - Cada persona de la tabla AA:AE ("Nombre", "Correo", "Notificar tarea
//    pendiente", "Dias con anticipacion", "Hora") puede recibir, una sola
//    vez por tarea, un correo el día exacto en que la fecha de entrega de
//    una evaluación queda a "Dias con anticipacion" días de distancia.
//  - Solo se consideran "tareas pendientes" las Partes (1/2/3) con
//    "Avance Individual" < 100% asignadas a esa persona (por nombre),
//    dentro de tablas que estén en estado "Activa" (con enlace guardado
//    debajo de la celda "Informe": vinculo.documentId no vacío).
//  - Si "Notificar tarea pendiente" = "Inactivo", esa persona no recibe
//    nada.
//  - El correo se envía a la hora configurada por la persona (columna
//    "Hora", el mismo selector de la sección 17), comparando solo la
//    hora (no los minutos), porque el trigger instalable corre cada hora
//    en punto (ver crearTriggerRecordatorios()/configurarDisparadores()).
//  - El correo incluye: nombre de la asignatura, fecha límite de entrega
//    y la tabla completa, reproducida en HTML con los MISMOS colores,
//    negritas, alineación y celdas combinadas que tiene en la hoja
//    (ver construirTablaHtmlColoreada) — una tarjeta por cada tarea que
//    corresponda ese día; si una persona tiene varias tareas que cumplen
//    el umbral el mismo día, se agrupan en un solo correo.
//  - Cada combinación (correo + tabla + parte + día) se marca como
//    enviada en PropertiesService para no reenviar el mismo aviso si el
//    trigger corre más de una vez dentro de la misma hora, ni al abrir
//    la hoja, etc.
//
//  INSTALACIÓN DEL TRIGGER (una sola vez):
//  - Ejecuta manualmente configurarDisparadores() (ya instala también el
//    trigger de sincronización); o, si solo quieres instalar/reinstalar
//    el de recordatorios, ejecuta crearTriggerRecordatorios().
//  - Para probar sin esperar a que sea la hora configurada, usa el menú
//    "🕐 Recordatorios → Enviar recordatorios ahora (prueba, ignora la
//    hora)".
//========================================================================

// Instala (o repara) el desplegable "Activo / Inactivo" en la columna
// "Notificar tarea pendiente" (AJ) de la tabla de Recordatorios. Se llama
// sola desde onOpen(), igual que los otros selectores de la hoja.
function configurarSelectorNotificarRecordatorios() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Activo", "Inactivo"], true)
    .setAllowInvalid(false)
    .build();

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;
  const cantidadFilas = CANTIDAD_PERSONAS_RECORDATORIOS; // antes fijo en 4, ver constante arriba

  // La columna AI también contiene el selector de Innovación.
  // La regla de recordatorios se aplica únicamente a sus propias celdas.
  sheet
    .getRange(primeraFila, COL_NOTIFICAR_RECORDATORIOS, cantidadFilas, 1)
    .setDataValidation(regla);
}

// Instala (o repara) el mismo desplegable "Activo / Inactivo", ahora en
// la columna "Notificar para enviar el informe" (AN). Se llama sola
// desde onOpen(), igual que el resto de los selectores de la hoja.
function configurarSelectorNotificarEnvioInforme() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Activo", "Inactivo"], true)
    .setAllowInvalid(false)
    .build();

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;
  const cantidadFilas = CANTIDAD_PERSONAS_RECORDATORIOS;

  sheet
    .getRange(primeraFila, COL_NOTIFICAR_ENVIO_INFORME, cantidadFilas, 1)
    .setDataValidation(regla);
}

// ------------------------------------------------------------------
// COLOR SEGÚN Activo / Inactivo (columna "Notificar tarea pendiente")
// ------------------------------------------------------------------
// Verde = Activo, Rojo = Inactivo. Mismos tonos que ya usa el Estado de
// Riesgo (sección 8-BIS) para mantener consistencia visual en la hoja.
const COLOR_NOTIFICAR_ACTIVO = "#8dff89";
const COLOR_NOTIFICAR_INACTIVO = "#ea9999";

// Pinta UNA celda de la columna "Notificar tarea pendiente" según su
// valor actual ("Activo" -> verde, "Inactivo" -> rojo). Si el valor no
// es ninguno de los dos (celda vacía, etc.), no se toca el color.
function aplicarColorNotificar(celda) {
  const valor = String(celda.getValue()).trim().toLowerCase();

  if (valor === "activo") {
    celda.setBackground(COLOR_NOTIFICAR_ACTIVO);
  } else if (valor === "inactivo") {
    celda.setBackground(COLOR_NOTIFICAR_INACTIVO);
  }
}

// Aplica el color correspondiente a las 4 filas de la tabla de
// Recordatorios (AI7:AI10). Útil para forzar el color correcto de una
// sola vez (por ejemplo, si alguien ya había elegido Activo/Inactivo
// ANTES de instalar este cambio, o si se pegaron valores sin pasar por
// el desplegable). Se llama sola desde onOpen().
function aplicarColorNotificarATodasLasFilas() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return;

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;
  const cantidadFilas = CANTIDAD_PERSONAS_RECORDATORIOS; // antes fijo en 4, ver constante arriba

  for (let i = 0; i < cantidadFilas; i++) {
    aplicarColorNotificar(sheet.getRange(primeraFila + i, COL_NOTIFICAR_RECORDATORIOS));
    aplicarColorNotificar(sheet.getRange(primeraFila + i, COL_NOTIFICAR_ENVIO_INFORME));
  }
}

// Lee la tabla "Configuración de Recordatorios" (AA:AE) y devuelve un
// arreglo de personas: [{ fila, nombre, correo, notificar, diasAnticipacion,
// hora: { hora, minuto } }, ...]. Se detiene apenas encuentra la columna
// "Nombre" vacía (fin de la tabla).
function obtenerConfiguracionRecordatorios(sheet) {

  const config = [];
  const maxFila = sheet.getLastRow();
  let fila = FILA_ENCABEZADO_RECORDATORIOS + 1;

  while (fila <= maxFila) {

    const nombre = String(sheet.getRange(fila, COL_NOMBRE_RECORDATORIOS).getDisplayValue() || "").trim();
    if (nombre === "") break;

    const correo = String(sheet.getRange(fila, COL_CORREO_RECORDATORIOS).getDisplayValue() || "").trim();
    const notificarTexto = String(sheet.getRange(fila, COL_NOTIFICAR_RECORDATORIOS).getDisplayValue() || "").trim().toLowerCase();
    const notificarEnvioInformeTexto = String(sheet.getRange(fila, COL_NOTIFICAR_ENVIO_INFORME).getDisplayValue() || "").trim().toLowerCase();
    const diasValor = sheet.getRange(fila, COL_DIAS_ANTICIPACION_RECORDATORIOS).getValue();
    const diasAnticipacion = Number(diasValor);
    const horaValor = sheet.getRange(fila, COL_HORA_RECORDATORIOS).getValue();

    let hora = 8;
    let minuto = 0;
    if (horaValor instanceof Date) {
      // Formato antiguo (selector modal con hora + minuto ya combinados
      // en la misma celda). Se sigue respetando por compatibilidad con
      // filas que ya tenían una hora guardada así antes de este cambio.
      hora = horaValor.getHours();
      minuto = horaValor.getMinutes();
    } else {
      // Formato nuevo (desplegables nativos "Hora" y "Min" por separado).
      const horaTexto = String(horaValor || "").trim();
      const horaNumero = parseInt(horaTexto, 10);
      if (!isNaN(horaNumero) && horaNumero >= 0 && horaNumero <= 23) {
        hora = horaNumero;
      }

      const minutoValor = sheet.getRange(fila, COL_MINUTO_RECORDATORIOS).getDisplayValue();
      const minutoTexto = String(minutoValor || "").trim();
      const minutoNumero = parseInt(minutoTexto, 10);
      if (!isNaN(minutoNumero) && minutoNumero >= 0 && minutoNumero <= 59) {
        minuto = minutoNumero;
      }
    }

    config.push({
      fila: fila,
      nombre: nombre,
      correo: correo,
      notificar: notificarTexto === "activo",
      notificarEnvioInforme: notificarEnvioInformeTexto === "activo",
      diasAnticipacion: isNaN(diasAnticipacion) ? null : diasAnticipacion,
      hora: { hora: hora, minuto: minuto }
    });

    fila++;

  }

  return config;

}

// Devuelve solo los vínculos (tablas) que cumplen las condiciones 1 y 2
// para que puedan recibir recordatorios de tareas pendientes:
//   1) NO estar marcadas como "Inactiva" (evaluación ya entregada vía
//      el flujo "Enviado" -> marcarTablaInactiva()). Si la tabla está
//      Inactiva, NO debe enviarse ninguna notificación de tarea
//      pendiente, sin importar el resto de las condiciones.
//   2) Tener un enlace de informe guardado debajo de la celda "Informe"
//      (vinculo.documentId no vacío).
// Reutiliza obtenerVinculos(), que ya hace todo el escaneo de la hoja.
function obtenerTablasActivasConInforme(sheet) {
  return obtenerVinculos(sheet).filter(function (vinculo) {
    if (!vinculo.documentId) return false; // condición 2: debe existir informe
    if (obtenerEstadoTabla(vinculo) === "Inactiva") return false; // condición 1: nunca si está Inactiva
    return true;
  });
}

// Fecha de entrega de la tabla del vínculo dado, como objeto Date (o
// null si la celda no tiene una fecha real). A diferencia de
// obtenerFechaEntregaDeTabla() (que devuelve texto ya formateado para
// mostrar), esta variante devuelve la fecha "cruda" para poder hacer
// cálculos de días de diferencia.
function obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo) {
  const valor = vinculo.celdaFecha ? vinculo.celdaFecha.getValue() : null;
  return (valor instanceof Date) ? valor : null;
}

// Diferencia en días completos entre dos fechas (fechaFutura - fechaHoy),
// normalizando ambas a medianoche en la zona horaria del script, para que
// la comparación no se vea afectada por horas/minutos.
function diferenciaEnDias(fechaFutura, fechaHoy) {
  const zona = Session.getScriptTimeZone();
  const f1 = new Date(Utilities.formatDate(fechaFutura, zona, "yyyy-MM-dd") + "T00:00:00");
  const f2 = new Date(Utilities.formatDate(fechaHoy, zona, "yyyy-MM-dd") + "T00:00:00");
  return Math.round((f1.getTime() - f2.getTime()) / 86400000);
}

// Devuelve todas las "tareas pendientes" (Parte 1/2/3 con Avance
// Individual < 100%) asignadas a nombrePersona, dentro de las tablas
// activas dadas. Cada tarea: { vinculo, numeroParte, asignatura,
// fechaEntrega (Date|null), fechaEntregaTexto }.
function obtenerTareasPendientesDePersona(sheet, nombrePersona, tablasActivas) {

  const nombreNormalizado = String(nombrePersona || "").trim().toLowerCase();
  if (nombreNormalizado === "") return [];

  const celdasFlujo = obtenerCeldasFlujo();
  const tareas = [];

  tablasActivas.forEach(function (vinculo) {

    const idx = parseInt(vinculo.numeroTabla, 10) - 1;
    const tablaFlujo = celdasFlujo[idx];
    if (!tablaFlujo) return;

    const filaParte = tablaFlujo.fila + 1;
    const filaAvanceIndividual = tablaFlujo.fila + 3;
    const columnas = tablaFlujo.columnas; // dinámico: 3 o 4 columnas según el bloque (Innovación)

    columnas.forEach(function (col, i) {

      const numeroParte = i + 1;
      const textoParte = String(sheet.getRange(filaParte, col).getDisplayValue() || "");
      // Misma corrección que en obtenerIntegrantesDeTabla(): se quita
      // el "✅" (si ya está marcado) antes de comparar el nombre, para
      // no dejar de reconocer a un integrante solo porque su Parte ya
      // tiene el tick de entrega.
      const coincidencia = textoParte.match(/Encargado:\s*(.+?)\s*(?:✅)?\s*$/i);
      const nombreAsignado = coincidencia ? coincidencia[1].trim() : "";

      if (nombreAsignado.toLowerCase() !== nombreNormalizado) return;

      const avanceValor = sheet.getRange(filaAvanceIndividual, col).getValue();
      const avanceNumero = typeof avanceValor === "number" ? avanceValor : parseFloat(avanceValor);

      // Si el valor no es numérico, o ya está en 100% (o más), no es una
      // tarea pendiente.
      if (isNaN(avanceNumero) || avanceNumero >= 1) return;

      tareas.push({
        vinculo: vinculo,
        numeroParte: numeroParte,
        asignatura: (vinculo.encabezado && vinculo.encabezado.asignatura) || vinculo.titulo,
        fechaEntrega: obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo),
        fechaEntregaTexto: obtenerFechaEntregaDeTabla(sheet, vinculo)
      });

    });

  });

  return tareas;

}

// Arma una tabla HTML que replica FIELMENTE el rango de la tabla del
// vínculo dado tal como se ve en la hoja: mismo color de fondo y de
// letra por celda, negrita, alineación horizontal y ancho relativo de
// columnas (a partir del ancho real de cada columna en Sheets). También
// respeta las celdas combinadas (fusionadas) del rango, usando
// rowspan/colspan para que ninguna celda "se corra" de lugar.
//
// Se prefiere esto por sobre exportar el rango como imagen PNG (que
// depende de un endpoint no oficial de Sheets y puede fallar según el
// contexto de ejecución): esta versión siempre se genera localmente, sin
// llamadas externas, así que es más confiable y además preserva los
// colores exactos de la hoja.
function construirTablaHtmlColoreada(vinculo) {

  const rango = vinculo.rangoSheet;
  const numFilas = rango.getNumRows();
  const numCols = rango.getNumColumns();
  const filaInicio = rango.getRow();
  const colInicio = rango.getColumn();

  const valores = rango.getDisplayValues();
  const fondos = rango.getBackgrounds();
  const coloresFuente = rango.getFontColors();
  const negritas = rango.getFontWeights();
  const alineaciones = rango.getHorizontalAlignments();

  // Ancho relativo de cada columna, tomado del ancho real (en píxeles)
  // que tiene esa columna en la hoja, para conservar las proporciones.
  const anchosCol = [];
  for (let c = 0; c < numCols; c++) {
    anchosCol.push(vinculo.sheet.getColumnWidth(colInicio + c));
  }
  const anchoTotal = anchosCol.reduce(function (a, b) { return a + b; }, 0) || 1;
  const colgroupHtml = "<colgroup>" + anchosCol.map(function (w) {
    return "<col style='width:" + ((w / anchoTotal) * 100).toFixed(2) + "%;'>";
  }).join("") + "</colgroup>";

  // Ubica las celdas combinadas dentro del rango: para la celda "ancla"
  // (esquina superior izquierda de la fusión) se guarda su rowspan y
  // colspan; el resto de las celdas cubiertas por esa fusión se omiten
  // por completo (no se dibujan dos veces).
  const spanDeAncla = {};
  const cubiertaPorFusion = {};

  rango.getMergedRanges().forEach(function (rangoFusion) {
    const f0 = rangoFusion.getRow() - filaInicio;
    const c0 = rangoFusion.getColumn() - colInicio;
    const filasFusion = rangoFusion.getNumRows();
    const colsFusion = rangoFusion.getNumColumns();

    if (f0 < 0 || c0 < 0 || f0 >= numFilas || c0 >= numCols) return;

    spanDeAncla[f0 + "," + c0] = { rowSpan: filasFusion, colSpan: colsFusion };

    for (let ff = f0; ff < f0 + filasFusion; ff++) {
      for (let cc = c0; cc < c0 + colsFusion; cc++) {
        if (ff === f0 && cc === c0) continue;
        cubiertaPorFusion[ff + "," + cc] = true;
      }
    }
  });

  let filasHtml = "";

  for (let f = 0; f < numFilas; f++) {
    let celdasHtml = "";

    for (let c = 0; c < numCols; c++) {
      const clave = f + "," + c;
      if (cubiertaPorFusion[clave]) continue;

      const valor = String(valores[f][c] || "").replace(/\n/g, "<br>");
      const fondo = fondos[f][c] || "#ffffff";
      const colorTexto = coloresFuente[f][c] || "#000000";
      const esNegrita = negritas[f][c] === "bold";
      const alineacion = String(alineaciones[f][c] || "left").toLowerCase();
      const span = spanDeAncla[clave];
      const atributosSpan = span
        ? " rowspan='" + span.rowSpan + "' colspan='" + span.colSpan + "'"
        : "";

      celdasHtml +=
        "<td class='celda-recordatorio'" + atributosSpan + " style='" +
        "border:1px solid #cccccc;" +
        "padding:5px 8px;" +
        "font-size:11px;" +
        "background-color:" + fondo + ";" +
        "color:" + colorTexto + ";" +
        "font-weight:" + (esNegrita ? "700" : "400") + ";" +
        "text-align:" + alineacion + ";" +
        "vertical-align:middle;" +
        "'>" + (valor || "&nbsp;") + "</td>";
    }

    filasHtml += "<tr class='fila-recordatorio'>" + celdasHtml + "</tr>";
  }

  // En pantallas grandes (PC/laptop/tablet) esta tabla se ve como una
  // tabla normal, con columnas lado a lado en las mismas proporciones que
  // tiene en Sheets (ver colgroupHtml) y ensanchándose para llenar el
  // espacio disponible del correo (width:100%).
  //
  // En celulares, en vez de tratar de mostrar 3 columnas angostas
  // apretadas (que obligaba a cortar cada palabra en varias líneas y
  // dejaba una columna casi invisible), se APILA cada celda como un
  // bloque de ancho completo, una debajo de la otra. Esto se logra con
  // la regla @media de la sección de estilos (ver .tabla-recordatorio en
  // construirCuerpoCorreoRecordatorio), que fuerza display:block en la
  // tabla, filas y celdas SOLO por debajo de 600px de ancho de pantalla.
  // NOTA: se prefiere este apilamiento (soportado por Gmail app desde
  // hace años) en lugar de un contenedor con scroll horizontal, porque
  // la app de Gmail para Android/iOS no respeta de forma confiable el
  // overflow-x en un <div> dentro de un correo (el contenido se corta en
  // vez de mostrar una barra de desplazamiento).
  return "<div style='width:100%;margin-top:8px;'>" +
    "<table role='presentation' cellpadding='0' cellspacing='0' class='tabla-recordatorio' style='border-collapse:collapse;width:100%;table-layout:fixed;'>" +
    colgroupHtml + filasHtml + "</table>" +
    "</div>";

}

// Tarjeta HTML de UNA tarea dentro del correo de recordatorio: nombre de
// la asignatura, fecha límite de entrega, número de parte asignada y la
// tabla completa (con los mismos colores y estructura que en la hoja).
function construirTarjetaRecordatorio(tarea) {

  return "" +
    "<div style='border:1px solid #e0e0e0;border-radius:8px;padding:16px 18px;margin-bottom:14px;background:#fffbf5;'>" +
    "  <p style='margin:0 0 4px;font-size:14px;color:#202124;font-weight:700;'>" + tarea.asignatura + "</p>" +
    "  <p style='margin:0 0 2px;font-size:12px;color:#5f6368;'>Parte " + tarea.numeroParte + " asignada a ti &middot; Avance individual pendiente</p>" +
    "  <p style='margin:0;font-size:12px;color:#5f6368;'>Fecha límite de entrega: <strong style='color:#202124;'>" + (tarea.fechaEntregaTexto || "sin definir") + "</strong></p>" +
    construirTablaHtmlColoreada(tarea.vinculo) +
    "</div>";

}

// Cuerpo HTML completo del correo de recordatorio: tarjeta de encabezado
// (estilo ámbar, para diferenciarlo visualmente del correo verde de
// "evaluación enviada") + una tarjeta por cada tarea pendiente del día.
function construirCuerpoCorreoRecordatorio(nombrePersona, tarjetasHtml) {
  return "" +
    "<div style='width:100%;background:#f5f6f7;padding:32px 16px;box-sizing:border-box;'>" +
    "<style>" +
    "  .tarjeta-recordatorio{max-width:640px;}" +
    "  @media only screen and (min-width:700px){" +
    "    .tarjeta-recordatorio{max-width:760px !important;}" +
    "    .cuerpo-recordatorio{padding:36px 44px !important;}" +
    "    .encabezado-recordatorio{padding:24px 44px !important;}" +
    "  }" +
    "  @media only screen and (min-width:1000px){" +
    "    .tarjeta-recordatorio{max-width:920px !important;}" +
    "  }" +
    "  @media only screen and (max-width:480px){" +
    "    .tarjeta-recordatorio{border-radius:0 !important;}" +
    "    .cuerpo-recordatorio{padding:20px 16px !important;}" +
    "    .encabezado-recordatorio{padding:16px 18px !important;}" +
    "  }" +
    "  @media only screen and (max-width:600px){" +
    "    table.tabla-recordatorio, table.tabla-recordatorio tbody, " +
    "    table.tabla-recordatorio tr.fila-recordatorio, " +
    "    table.tabla-recordatorio td.celda-recordatorio {" +
    "      display:block !important;" +
    "      width:100% !important;" +
    "    }" +
    "    table.tabla-recordatorio td.celda-recordatorio {" +
    "      box-sizing:border-box !important;" +
    "      font-size:13px !important;" +
    "    }" +
    "  }" +
    "</style>" +
    "<div class='tarjeta-recordatorio' style='font-family:Roboto,Arial,sans-serif;width:100%;margin:0 auto;box-sizing:border-box;'>" +
    "  <div class='encabezado-recordatorio' style='background:linear-gradient(135deg,#f9ab00,#e37400);border-radius:10px 10px 0 0;padding:20px 26px;box-sizing:border-box;'>" +
    "    <span style='font-size:15px;color:#ffffff;font-weight:600;'>&#9200; Recordatorio de tareas pendientes</span>" +
    "  </div>" +
    "  <div class='cuerpo-recordatorio' style='border:1px solid #e0e0e0;border-top:none;border-radius:0 0 10px 10px;padding:26px;background:#ffffff;box-sizing:border-box;'>" +
    "    <p style='margin:0 0 16px;font-size:14px;color:#202124;'>Hola" +
    (nombrePersona ? " <strong>" + nombrePersona + "</strong>" : "") + ",</p>" +
    "    <p style='margin:0 0 18px;font-size:14px;color:#3c4043;line-height:1.6;'>" +
    "      Tienes tarea(s) pendiente(s) que se acercan a su fecha límite de entrega:" +
    "    </p>" +
    tarjetasHtml +
    "    <hr style='border:none;border-top:1px solid #eeeeee;margin:4px 0 14px;'>" +
    "    <p style='margin:0;font-size:11px;color:#9aa0a6;'>Este es un mensaje automático generado por el sistema de gestión de evaluaciones.</p>" +
    "  </div>" +
    "</div>" +
    "</div>";
}

// Cuerpo en texto plano (respaldo para clientes que no muestran HTML).
function construirCuerpoCorreoRecordatorioTexto(nombrePersona, tareas) {

  const lineas = tareas.map(function (t) {
    return "- " + t.asignatura + " (Parte " + t.numeroParte + ") — fecha límite: " + (t.fechaEntregaTexto || "sin definir");
  });

  return "" +
    "Hola" + (nombrePersona ? " " + nombrePersona : "") + ",\n\n" +
    "Tienes tarea(s) pendiente(s) que se acercan a su fecha límite de entrega:\n\n" +
    lineas.join("\n") + "\n\n" +
    "Este es un mensaje automático generado por el sistema de gestión de evaluaciones.";

}

// Envía UN correo a la persona dada, con una tarjeta por cada tarea en
// tareas (ya filtradas por umbral de días cumplido y sin enviar antes).
// El asunto indica la CANTIDAD DE TABLAS distintas involucradas (no la
// cantidad de tareas): si una misma tabla aporta más de una tarea (poco
// común, pero posible), sigue contando como una sola tabla.
function enviarCorreoRecordatorio(persona, tareas) {

  const tarjetasHtml = tareas.map(function (tarea) {
    return construirTarjetaRecordatorio(tarea);
  }).join("");

  const numTablas = new Set(tareas.map(function (t) {
    return t.vinculo.numeroTabla;
  })).size;

  const asunto = numTablas === 1
    ? "Tienes tarea pendiente en 1 Tabla"
    : "Tienes tareas pendientes en " + numTablas + " Tablas";

  GmailApp.sendEmail(
    persona.correo,
    asunto,
    construirCuerpoCorreoRecordatorioTexto(persona.nombre, tareas),
    {
      from: REMITENTE_CORREO_RECORDATORIO,
      name: NOMBRE_REMITENTE_VISIBLE,
      replyTo: REMITENTE_CORREO_RECORDATORIO,
      htmlBody: construirCuerpoCorreoRecordatorio(persona.nombre, tarjetasHtml)
    }
  );

}

// FUNCIÓN PRINCIPAL — pensada para correr cada pocos minutos vía trigger
// instalable (ver crearTriggerRecordatorios()/configurarDisparadores()).
// Por cada persona activa de la tabla de Recordatorios cuya "Hora"
// configurada (hora Y minuto) ya se cumplió hoy dentro de la ventana de
// tolerancia (VENTANA_ENVIO_RECORDATORIO_MINUTOS), revisa sus tareas
// pendientes y envía UN correo agrupando las que justo hoy cumplen su
// umbral de días de anticipación (y que no se le hayan enviado antes).
//
// IMPORTANTE sobre el horario: NO se compara "¿la hora actual es
// exactamente igual a la hora configurada?", porque el trigger no corre
// exactamente en el minuto :00 de cada hora (ver nota en
// configurarDisparadores()). En cambio, se compara cuántos minutos han
// pasado desde la medianoche en ambos casos (actual vs. configurado) y se
// acepta si el momento actual cayó DENTRO de la ventana [objetivo,
// objetivo + VENTANA_ENVIO_RECORDATORIO_MINUTOS). Como el trigger corre
// cada INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS minutos, esa ventana
// siempre incluye al menos una ejecución del trigger, así que el correo
// no se salta el horario elegido. El propio control de "ya enviado hoy"
// (PropertiesService) evita que se mande más de una vez aunque el
// trigger vuelva a correr dentro de la misma ventana.
const INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS = 1;
const VENTANA_ENVIO_RECORDATORIO_MINUTOS = 5;

function enviarRecordatoriosPendientes() {

  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log("Recordatorios: no existe la hoja " + SHEET_NAME);
    return;
  }

  const zona = Session.getScriptTimeZone();
  const ahora = new Date();
  const hoyTexto = Utilities.formatDate(ahora, zona, "yyyy-MM-dd");
  const hoy = new Date(hoyTexto + "T00:00:00");

  const partesHoraActual = Utilities.formatDate(ahora, zona, "HH:mm").split(":");
  const minutosActuales = parseInt(partesHoraActual[0], 10) * 60 + parseInt(partesHoraActual[1], 10);

  const personas = obtenerConfiguracionRecordatorios(sheet);
  const tablasActivas = obtenerTablasActivasConInforme(sheet);
  const props = PropertiesService.getScriptProperties();

  personas.forEach(function (persona) {

    if (!persona.notificar) return;
    if (!persona.correo) return;
    if (persona.diasAnticipacion === null) return;

    const minutosObjetivo = persona.hora.hora * 60 + persona.hora.minuto;
    const dentroDeVentana =
      minutosActuales >= minutosObjetivo &&
      minutosActuales < minutosObjetivo + VENTANA_ENVIO_RECORDATORIO_MINUTOS;

    if (!dentroDeVentana) return;

    const tareasDelDia = obtenerTareasPendientesDePersona(sheet, persona.nombre, tablasActivas)
      .filter(function (t) {
        if (!t.fechaEntrega) return false;
        return diferenciaEnDias(t.fechaEntrega, hoy) === persona.diasAnticipacion;
      });

    const tareasSinEnviar = tareasDelDia.filter(function (t) {
      const clave = PREFIJO_RECORDATORIO_ENVIADO + persona.correo + "::" +
        t.vinculo.numeroTabla + "::" + t.numeroParte + "::" + hoyTexto;
      return !props.getProperty(clave);
    });

    if (tareasSinEnviar.length === 0) return;

    // UN SOLO correo agrupando todas las tareas pendientes que cumplen el
    // umbral hoy para esta persona, aunque pertenezcan a varias tablas
    // distintas (una tarjeta por tarea dentro del mismo correo).
    try {
      enviarCorreoRecordatorio(persona, tareasSinEnviar);
      tareasSinEnviar.forEach(function (tarea) {
        const clave = PREFIJO_RECORDATORIO_ENVIADO + persona.correo + "::" +
          tarea.vinculo.numeroTabla + "::" + tarea.numeroParte + "::" + hoyTexto;
        props.setProperty(clave, "1");
        marcarTicketHoja5(persona.nombre, tarea.vinculo.numeroTabla, TIPO_HOJA5_TAREA_PENDIENTE, true);
      });
      Logger.log(
        "Recordatorios: correo enviado a " + persona.correo +
        " (" + tareasSinEnviar.length + " tarea(s))."
      );
    } catch (e) {
      Logger.log(
        "Recordatorios: error enviando correo a " + persona.correo + ": " + e
      );
      // El envío falló para TODAS las tareas agrupadas en este correo:
      // se marca ✕ en cada una. A propósito NO se marca la clave de
      // PropertiesService como "ya enviado hoy", así que el trigger la
      // reintentará automáticamente en la próxima pasada; si esa vez
      // tiene éxito, el ✕ se reemplaza por ✓.
      tareasSinEnviar.forEach(function (tarea) {
        marcarTicketHoja5(persona.nombre, tarea.vinculo.numeroTabla, TIPO_HOJA5_TAREA_PENDIENTE, false);
      });
    }

  });

  // Recordatorio de "enviar el informe", exclusivo del Encargado
  // Gestión de cada evaluación (sección 18-BIS). Va en su propio
  // try/catch para que un problema acá nunca impida que el recordatorio
  // de tareas pendientes de arriba siga funcionando con normalidad.
  try {
    enviarNotificacionesEnvioInforme();
  } catch (e) {
    Logger.log("Notificación Encargado Gestión: error general: " + e);
  }

}

//========================================================================
// 18-BIS) NOTIFICACIÓN "ENVIAR EL INFORME" — exclusiva del Encargado
//         Gestión de cada evaluación (columna AN, "Notificar para
//         enviar el informe")
//========================================================================
//
//  Qué hace:
//  - A diferencia del recordatorio de "tareas pendientes" (sección 18),
//    que avisa a cada integrante sobre sus Partes individuales sin
//    terminar, esta notificación es SOLO para la persona designada como
//    "Encargado Gestión" de una tabla (el desplegable C9/J9/P9/V9/AB9...
//    de cada evaluación, leído con obtenerEncargadoDeTabla()). Le
//    recuerda que ES SU RESPONSABILIDAD hacer la entrega final del
//    informe al Aula Intranet.
//  - Se envía SIEMPRE a las 08:00 del mismo día que la "Fecha Entrega"
//    de esa evaluación (HORA_NOTIFICACION_ENVIO_INFORME /
//    MINUTO_NOTIFICACION_ENVIO_INFORME) — no usa la hora configurable de
//    cada persona (esa es solo para el recordatorio de tareas
//    pendientes).
//  - Solo se envía si la tabla NO está en estado "Inactiva" (si ya fue
//    marcada como entregada con el flujo "Enviado", no tiene sentido
//    seguir recordándole a nadie que la envíe).
//  - Se puede activar/desactivar por persona desde la columna "Notificar
//    para enviar el informe" (AN) de la tabla "Configuración de
//    Recordatorios": "Activo" = esa persona SÍ recibe este recordatorio
//    cuando sea la Encargado Gestión de una evaluación que vence hoy;
//    "Inactivo" = no lo recibe nunca, aunque sea la Encargado Gestión.
//  - Igual que el recordatorio de tareas pendientes, cada combinación
//    (correo + tabla + día) se marca como enviada en PropertiesService
//    para no reenviar el mismo aviso si el trigger corre más de una vez
//    dentro de la misma ventana horaria.
//  - Corre dentro del MISMO trigger de 1 minuto que ya usa el
//    recordatorio de tareas pendientes (enviarRecordatoriosPendientes),
//    así que no hace falta instalar ningún trigger nuevo.
//========================================================================

// Recorre las tablas activas (no Inactivas, con informe ya creado) cuya
// "Fecha Entrega" es HOY y, para cada una, si la persona designada como
// Encargado Gestión tiene "Notificar para enviar el informe" = Activo,
// le envía (una única vez por tabla y por día) el recordatorio.
function enviarNotificacionesEnvioInforme() {

  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log("Notificación Encargado Gestión: no existe la hoja " + SHEET_NAME);
    return;
  }

  const zona = Session.getScriptTimeZone();
  const ahora = new Date();
  const hoyTexto = Utilities.formatDate(ahora, zona, "yyyy-MM-dd");
  const hoy = new Date(hoyTexto + "T00:00:00");

  const partesHoraActual = Utilities.formatDate(ahora, zona, "HH:mm").split(":");
  const minutosActuales = parseInt(partesHoraActual[0], 10) * 60 + parseInt(partesHoraActual[1], 10);
  const minutosObjetivo = HORA_NOTIFICACION_ENVIO_INFORME * 60 + MINUTO_NOTIFICACION_ENVIO_INFORME;

  // Misma ventana de tolerancia que ya usa enviarRecordatoriosPendientes,
  // para no depender de que el trigger caiga justo en el minuto :00.
  const dentroDeVentana =
    minutosActuales >= minutosObjetivo &&
    minutosActuales < minutosObjetivo + VENTANA_ENVIO_RECORDATORIO_MINUTOS;

  if (!dentroDeVentana) return;

  const personas = obtenerConfiguracionRecordatorios(sheet);

  // Reutiliza el mismo filtro que el recordatorio de tareas pendientes:
  // tabla NO Inactiva (condición 1) y con informe ya creado (condición
  // 2). Sin informe creado, no hay nada que "enviar" todavía.
  const tablasActivas = obtenerTablasActivasConInforme(sheet);

  const tablasDeHoy = tablasActivas.filter(function (vinculo) {
    const fecha = obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo);
    return fecha && diferenciaEnDias(fecha, hoy) === 0;
  });

  if (tablasDeHoy.length === 0) return;

  const props = PropertiesService.getScriptProperties();

  tablasDeHoy.forEach(function (vinculo) {

    const nombreEncargado = obtenerEncargadoDeTabla(sheet, vinculo);
    if (!nombreEncargado) return;

    const persona = personas.find(function (p) {
      return p.nombre.trim().toLowerCase() === nombreEncargado.trim().toLowerCase();
    });

    if (!persona || !persona.notificarEnvioInforme || !persona.correo) return;

    const clave =
      PREFIJO_NOTIFICACION_INFORME_ENVIADA + persona.correo + "::" +
      vinculo.numeroTabla + "::" + hoyTexto;

    if (props.getProperty(clave)) return; // ya se le envió hoy para esta tabla

    try {
      enviarCorreoNotificacionEnvioInforme(persona, vinculo);
      props.setProperty(clave, "1");
      marcarTicketHoja5(persona.nombre, vinculo.numeroTabla, TIPO_HOJA5_ENVIO_INFORME, true);
      Logger.log(
        "Notificación Encargado Gestión: correo enviado a " + persona.correo +
        " (Tabla " + vinculo.numeroTabla + ")."
      );
    } catch (e) {
      Logger.log(
        "Notificación Encargado Gestión: error enviando a " + persona.correo + ": " + e
      );
      marcarTicketHoja5(persona.nombre, vinculo.numeroTabla, TIPO_HOJA5_ENVIO_INFORME, false);
    }

  });

}

// Cuerpo en texto plano (respaldo para clientes que no muestran HTML).
function construirCuerpoCorreoEnvioInformeTexto(nombrePersona, nombreEvaluacion, fechaEntregaTexto) {
  return "" +
    "Hola" + (nombrePersona ? " " + nombrePersona : "") + ",\n\n" +
    "Este es un recordatorio de que hoy vence el plazo de entrega de la evaluación " +
    nombreEvaluacion + ".\n\n" +
    "Tú eres la persona designada como Encargado de Gestión de esta evaluación, " +
    "por lo que eres responsable de realizar la entrega final del informe al Aula Intranet.\n\n" +
    (fechaEntregaTexto ? "Fecha límite de entrega: " + fechaEntregaTexto + "\n\n" : "") +
    "Este es un mensaje automático generado por el sistema de gestión de evaluaciones.";
}

// Cuerpo HTML del correo: tarjeta con el mismo estilo visual que el
// resto de los correos del sistema (violeta, para diferenciarlo del
// recordatorio de tareas pendientes -ámbar- y del de evaluación enviada
// -verde-).
function construirCuerpoCorreoEnvioInformeHtml(nombrePersona, nombreEvaluacion, fechaEntregaTexto) {
  return "" +
    "<div style='width:100%;background:#f5f6f7;padding:32px 16px;box-sizing:border-box;'>" +
    "<style>" +
    "  .tarjeta-envio-informe{max-width:640px;}" +
    "  @media only screen and (min-width:700px){" +
    "    .tarjeta-envio-informe{max-width:760px !important;}" +
    "    .cuerpo-envio-informe{padding:36px 44px !important;}" +
    "    .encabezado-envio-informe{padding:24px 44px !important;}" +
    "  }" +
    "  @media only screen and (max-width:480px){" +
    "    .tarjeta-envio-informe{border-radius:0 !important;}" +
    "    .cuerpo-envio-informe{padding:20px 16px !important;}" +
    "    .encabezado-envio-informe{padding:16px 18px !important;}" +
    "  }" +
    "</style>" +
    "<div class='tarjeta-envio-informe' style='font-family:Roboto,Arial,sans-serif;width:100%;margin:0 auto;box-sizing:border-box;'>" +
    "  <div class='encabezado-envio-informe' style='background:linear-gradient(135deg,#8430ce,#5e17a6);border-radius:10px 10px 0 0;padding:20px 26px;box-sizing:border-box;'>" +
    "    <span style='font-size:15px;color:#ffffff;font-weight:600;'>&#128232; Recordatorio: enviar informe hoy</span>" +
    "  </div>" +
    "  <div class='cuerpo-envio-informe' style='border:1px solid #e0e0e0;border-top:none;border-radius:0 0 10px 10px;padding:26px;background:#ffffff;box-sizing:border-box;'>" +
    "    <p style='margin:0 0 14px;font-size:14px;color:#202124;'>Hola" +
    (nombrePersona ? " <strong>" + nombrePersona + "</strong>" : "") + ",</p>" +
    "    <p style='margin:0 0 18px;font-size:14px;color:#3c4043;line-height:1.6;'>" +
    "      Hoy vence el plazo de entrega de la evaluación <strong style='color:#5e17a6;'>" + nombreEvaluacion + "</strong>." +
    "    </p>" +
    "    <div style='background:#f5f0fb;border-left:4px solid #8430ce;border-radius:6px;padding:12px 16px;margin-bottom:18px;box-sizing:border-box;'>" +
    "      <p style='margin:0;font-size:13px;color:#3c1c66;'>Tú eres la persona designada como <strong>Encargado de Gestión</strong> " +
    "de esta evaluación, por lo que eres responsable de realizar la <strong>entrega final del informe</strong> al Aula Intranet.</p>" +
    "    </div>" +
    (fechaEntregaTexto ?
      "    <table role='presentation' width='100%' cellpadding='0' cellspacing='0' style='width:100%;border-collapse:collapse;margin:0 0 18px;border-top:1px solid #eeeeee;border-bottom:1px solid #eeeeee;'>" +
      construirFilaInfoCorreo("Fecha límite de entrega", fechaEntregaTexto) +
      "    </table>" : "") +
    "    <hr style='border:none;border-top:1px solid #eeeeee;margin:0 0 14px;'>" +
    "    <p style='margin:0;font-size:11px;color:#9aa0a6;'>Este es un mensaje automático generado por el sistema de gestión de evaluaciones.</p>" +
    "  </div>" +
    "</div>" +
    "</div>";
}

// Arma y envía el correo de recordatorio de "enviar el informe" a la
// persona (Encargado Gestión) de una tabla puntual.
function enviarCorreoNotificacionEnvioInforme(persona, vinculo) {

  const nombreEvaluacion = vinculo.nombrePersonalizado || vinculo.titulo;
  const fechaEntregaTexto = vinculo.fechaEntrega || "";

  const asunto = "Recordatorio: hoy debes enviar el informe de " + nombreEvaluacion;

  GmailApp.sendEmail(
    persona.correo,
    asunto,
    construirCuerpoCorreoEnvioInformeTexto(persona.nombre, nombreEvaluacion, fechaEntregaTexto),
    {
      from: REMITENTE_CORREO_RECORDATORIO,
      name: NOMBRE_REMITENTE_VISIBLE,
      replyTo: REMITENTE_CORREO_RECORDATORIO,
      htmlBody: construirCuerpoCorreoEnvioInformeHtml(persona.nombre, nombreEvaluacion, fechaEntregaTexto)
    }
  );

}

// Prueba manual: envía HOY el recordatorio de "enviar el informe" a
// quien corresponda, IGNORANDO tanto la hora fija (08:00) como el
// control de "ya enviado hoy" (no lee ni escribe
// PREFIJO_NOTIFICACION_INFORME_ENVIADA). Pensada para ejecutarse
// manualmente desde el editor de Apps Script al probar este cambio.
function probarNotificacionEnvioInformeAhora() {

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No existe la hoja: " + SHEET_NAME);
    return;
  }

  const zona = Session.getScriptTimeZone();
  const hoyTexto = Utilities.formatDate(new Date(), zona, "yyyy-MM-dd");
  const hoy = new Date(hoyTexto + "T00:00:00");

  const personas = obtenerConfiguracionRecordatorios(sheet);
  const tablasActivas = obtenerTablasActivasConInforme(sheet);

  const tablasDeHoy = tablasActivas.filter(function (vinculo) {
    const fecha = obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo);
    return fecha && diferenciaEnDias(fecha, hoy) === 0;
  });

  let totalEnviados = 0;

  tablasDeHoy.forEach(function (vinculo) {

    const nombreEncargado = obtenerEncargadoDeTabla(sheet, vinculo);
    if (!nombreEncargado) return;

    const persona = personas.find(function (p) {
      return p.nombre.trim().toLowerCase() === nombreEncargado.trim().toLowerCase();
    });

    if (!persona || !persona.notificarEnvioInforme || !persona.correo) return;

    try {
      enviarCorreoNotificacionEnvioInforme(persona, vinculo);
      totalEnviados++;
    } catch (e) {
      Logger.log("Notificación Encargado Gestión (prueba): error enviando a " + persona.correo + ": " + e);
    }

  });

  SpreadsheetApp.getActive().toast(
    totalEnviados > 0
      ? "Se enviaron " + totalEnviados + " correo(s) de prueba."
      : "Ninguna tabla vence hoy, o el Encargado Gestión correspondiente tiene 'Notificar para enviar el informe' en Inactivo.",
    "Notificación Encargado Gestión",
    6
  );

}

// Instala (o reinstala) SOLO el trigger de recordatorios, por si no
// quieres volver a correr configurarDisparadores() completo. Corre cada
// INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS minutos (no cada hora en punto:
// ver la nota completa dentro de enviarRecordatoriosPendientes()).
function crearTriggerRecordatorios() {

  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "enviarRecordatoriosPendientes") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("enviarRecordatoriosPendientes")
    .timeBased()
    .everyMinutes(INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS)
    .create();

  Logger.log(
    "Trigger creado: enviarRecordatoriosPendientes cada " + INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS +
    " minutos, ejecutándose como " + Session.getEffectiveUser().getEmail()
  );

}

// Diagnóstico rápido: muestra en un toast si el trigger de recordatorios
// está instalado y con qué frecuencia. Útil para confirmar, sin tener que
// entrar al editor de Apps Script, que configurarDisparadores() (o
// crearTriggerRecordatorios()) sí se ejecutó al menos una vez.
function verificarTriggerRecordatorios() {

  const triggers = ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "enviarRecordatoriosPendientes");

  const mensaje = triggers.length === 0
    ? "⚠️ No hay ningún trigger instalado para enviarRecordatoriosPendientes. " +
      "Ejecuta configurarDisparadores() o crearTriggerRecordatorios() una vez desde el editor."
    : "✅ Trigger de recordatorios instalado (" + triggers.length + "). Debería correr cada " +
      INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS + " minutos.";

  SpreadsheetApp.getActive().toast(mensaje, "Recordatorios", 8);
  Logger.log(mensaje);

}

// Prueba manual desde el menú "🕐 Recordatorios": envía los recordatorios
// que correspondan HOY, IGNORANDO la hora configurada por cada persona Y
// TAMBIÉN ignorando el control de "ya enviado una vez" (solo para esta
// función de prueba: no lee ni escribe las claves de
// PREFIJO_RECORDATORIO_ENVIADO). Es a propósito: así este botón se puede
// presionar las veces que haga falta durante las pruebas y SIEMPRE
// reenvía, sin quedar "bloqueado" por un envío anterior del mismo día.
// El trigger automático real (enviarRecordatoriosPendientes) NO se ve
// afectado por este cambio: ese sigue respetando tanto la hora configurada
// como el envío único por día con total normalidad.
// Sigue respetando "Notificar tarea pendiente", el umbral de días de
// anticipación y las condiciones 1 y 2 de obtenerTablasActivasConInforme
// (no Inactiva + con informe). Todas las tareas pendientes del día para
// una misma persona se agrupan en UN SOLO correo (una tarjeta por tabla),
// igual que en enviarRecordatoriosPendientes.
function probarRecordatoriosAhora() {

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No existe la hoja: " + SHEET_NAME);
    return;
  }

  const zona = Session.getScriptTimeZone();
  const hoyTexto = Utilities.formatDate(new Date(), zona, "yyyy-MM-dd");
  const hoy = new Date(hoyTexto + "T00:00:00");

  const personas = obtenerConfiguracionRecordatorios(sheet);
  const tablasActivas = obtenerTablasActivasConInforme(sheet);
  let totalEnviados = 0;

  personas.forEach(function (persona) {

    if (!persona.notificar || !persona.correo || persona.diasAnticipacion === null) return;

    const tareasDelDia = obtenerTareasPendientesDePersona(sheet, persona.nombre, tablasActivas)
      .filter(function (t) {
        if (!t.fechaEntrega) return false;
        return diferenciaEnDias(t.fechaEntrega, hoy) === persona.diasAnticipacion;
      });

    if (tareasDelDia.length === 0) return;

    // UN SOLO correo agrupando todas las tareas pendientes del día para
    // esta persona (una tarjeta por tabla dentro del mismo correo). Aquí
    // NO se marca ni se consulta PREFIJO_RECORDATORIO_ENVIADO: es solo
    // una prueba manual.
    try {
      enviarCorreoRecordatorio(persona, tareasDelDia);
      totalEnviados++;
    } catch (e) {
      Logger.log("Recordatorios (prueba): error enviando a " + persona.correo + ": " + e);
    }

  });

  SpreadsheetApp.getActive().toast(
    totalEnviados > 0
      ? "Se enviaron " + totalEnviados + " correo(s) de prueba."
      : "Nadie cumple hoy el umbral de días de anticipación.",
    "Recordatorios",
    6
  );

}
