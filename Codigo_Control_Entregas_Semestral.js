

const SPREADSHEET_ID = "TU_ID_DE_HOJA";
const SHEET_NAME = "Hoja 4";

const CONFLICTO_GANA = "SHEETS";

const TEXTO_BOTON_CREAR_INFORME = "Informe";

const MARCADOR_TABLA = "[TABLA]";

const PLANTILLA_INFORME_ID = "TU_ID_DE_PLANTILLA";

const CARPETA_DESTINO_ID = "TU_ID_DE_CARPETA";


const ETIQUETA_FECHA_PORTADA = "Fecha de entrega:";

const MARCADOR_FECHA = "[FECHA]";

const FUENTE_PORTADA = "Arial";
const TAMANO_FUENTE_PORTADA = 14;


function extraerIdDocumentoDesdeCelda(valorCelda) {

  const texto = String(valorCelda || "").trim();

  if (texto === "") {
    return "";
  }

  const coincidencia = texto.match(/\/document\/d\/([a-zA-Z0-9_-]+)/);

  if (coincidencia) {
    return coincidencia[1];
  }

  return texto;

}

function construirUrlDocumento(documentId) {
  return "https://docs.google.com/document/d/" + documentId + "/edit";
}



function sincronizarBidireccional() {

  const cuentaEjecutora = Session.getEffectiveUser().getEmail();
  Logger.log("Ejecutando como: " + (cuentaEjecutora || "(no disponible)"));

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
    .filter(v => v.documentId !== "");  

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

  try {
    actualizarDiasRestantesYRiesgoTodasLasTablas();
  } catch (e) {
    Logger.log("Días restantes: error general: " + e);
  }

}

function formatearFecha(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM HH:mm:ss");
}

function formatearFechaEnvioCorreo(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
}

function formatearFechaSolo(fecha) {
  return Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd/MM/yyyy");
}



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

      const colBoton1 = col + 1;  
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

      const colIzquierda0 = bloqueActual.colIzquierda - 1;  
      const colMedio0 = colIzquierda0 + 1;  

      const titulo = String(datos[fila - 2][colMedio0]).trim();
      const numero = titulo.match(/(\d+)/);

      if (!numero) {
        Logger.log("No pude obtener el número desde: " + titulo);
        continue;
      }

      const celdaBoton = sheet.getRange(fila + 1, col + 1);

      const celdaId = sheet.getRange(fila + 2, col + 1);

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

      const filaFecha = fila + 3;
      const fechaEntrega =
        (colEncabezado >= 0 && filaFecha < datos.length)
          ? String(datos[filaFecha][colEncabezado] || "").trim()
          : "";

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



function procesarVinculo(vinculo) {

  const doc = abrirDocumentoSeguro(vinculo);

  try {

    const props = PropertiesService.getScriptProperties();
    const keySheets = "HASH_SHEETS::" + vinculo.documentId + "::" + vinculo.numeroTabla;
    const keyDocs = "HASH_DOCS::" + vinculo.documentId + "::" + vinculo.numeroTabla;

    const estadoSheets = leerEstadoSheets(vinculo.rangoSheet);
    const hashSheetsActual = calcularHash(estadoSheets);

    const tablaVinculada = localizarTablaVinculada(doc, vinculo);
    const tablaDocsExiste = tablaVinculada !== null;
    const estadoDocs = tablaDocsExiste
      ? leerEstadoDocs(tablaVinculada)
      : null;
    const hashDocsActual = estadoDocs ? calcularHash(estadoDocs) : null;

    const baselineSheets = props.getProperty(keySheets);
    const baselineDocs = props.getProperty(keyDocs);

    if (!tablaDocsExiste) {

      Logger.log("Tabla " + vinculo.numeroTabla + ": (re)insertando tabla (Sheets → Docs).");
      sincronizarBloqueSheetsADocs(vinculo, doc);
      guardarBaseline(vinculo, doc, props, keySheets, keyDocs);
      actualizarFechaPortadaSiCambio(vinculo, doc, props);
      return;

    }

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


function actualizarFechaPortadaSiCambio(vinculo, doc, props) {

  if (!vinculo.celdaFecha) {
    return;  
  }

  const fechaActual = String(vinculo.celdaFecha.getDisplayValue() || "").trim();
  const keyFechaPortada = "FECHA_PORTADA::" + vinculo.documentId;
  const fechaPrevia = props.getProperty(keyFechaPortada);

  if (fechaPrevia === fechaActual) {
    return;  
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
  const finValorActual = textoCompleto.length - 1;  
  const rangoTexto = contenedor.editAsText();

  if (finValorActual >= inicioValor) {
    rangoTexto.deleteText(inicioValor, finValorActual);
  }

  const valorFinal = String(nuevaFecha || "");

  if (valorFinal.length > 0) {
    rangoTexto.insertText(inicioValor, valorFinal);
  }

  const finEtiqueta = posEtiqueta + ETIQUETA_FECHA_PORTADA.length - 1;

  rangoTexto.setFontFamily(posEtiqueta, finEtiqueta, FUENTE_PORTADA);
  rangoTexto.setFontSize(posEtiqueta, finEtiqueta, TAMANO_FUENTE_PORTADA);
  rangoTexto.setBold(posEtiqueta, finEtiqueta, true);

  if (valorFinal.length > 0) {
    const finValorNuevo = inicioValor + valorFinal.length - 1;
    rangoTexto.setFontFamily(inicioValor, finValorNuevo, FUENTE_PORTADA);
    rangoTexto.setFontSize(inicioValor, finValorNuevo, TAMANO_FUENTE_PORTADA);
    rangoTexto.setBold(inicioValor, finValorNuevo, false);
  }

}

function guardarBaseline(vinculo, doc, props, keySheets, keyDocs) {

  const estadoSheetsFinal = leerEstadoSheets(vinculo.rangoSheet);

  const tablaVinculada = localizarTablaVinculada(doc, vinculo);
  const estadoDocsFinal = tablaVinculada
    ? leerEstadoDocs(tablaVinculada)
    : { valores: [], fondos: [] };

  props.setProperty(keySheets, calcularHash(estadoSheetsFinal));
  props.setProperty(keyDocs, calcularHash(estadoDocsFinal));

}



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



function obtenerClaveBookmark(vinculo) {
  return "BOOKMARK::" + vinculo.documentId + "::" + vinculo.numeroTabla;
}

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



function leerEstadoSheets(rangoSheet) {

  return {
    valores: rangoSheet.getDisplayValues(),
    fondos: rangoSheet.getBackgrounds().map(
      fila => fila.map(c => String(c).toLowerCase())
    )
  };

}



function sincronizarBloqueSheetsADocs(vinculo, doc) {

  const rangoSheet = vinculo.rangoSheet;

  const data = rangoSheet.getDisplayValues();
  const fondos = rangoSheet.getBackgrounds();

  actualizarAvanceYRiesgo(rangoSheet, data, fondos, vinculo);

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

  rangoSheet.setValues(estadoDocs.valores);
  rangoSheet.setBackgrounds(estadoDocs.fondos);

  actualizarAvanceYRiesgo(rangoSheet, estadoDocs.valores, estadoDocs.fondos, vinculo);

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



function actualizarAvanceYRiesgo(rangoSheet, valores, fondos, vinculo) {

  const tablaYaEnviada = vinculo && (obtenerEstadoTabla(vinculo) === "Inactiva" || esTablaDeEvaluacionIndividual(vinculo));

  if (!tablaYaEnviada) {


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

  }  


}


function actualizarDiasRestantesYRiesgoTodasLasTablas() {

  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sheet) {
    Logger.log("Días restantes: no existe la hoja " + SHEET_NAME);
    return;
  }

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

  if (!tablaEnviada && esTablaDeEvaluacionIndividual(vinculo, sheet)) {
    return;
  }

  const tablaYaEnviada = tablaEnviada;

  let diasRestantes = null;

  if (!tablaYaEnviada) {
    const fechaEntregaValor = obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo);
    diasRestantes = fechaEntregaValor
      ? diferenciaEnDias(fechaEntregaValor, new Date())
      : null;
  }

  let avance = 0;
  for (let i = 0; i < valores.length; i++) {
    for (let j = 0; j < valores[i].length; j++) {
      if (String(valores[i][j]).trim() === "Avance General:") {
        const valorAvance = rangoSheet.getCell(i + 2, j + 1).getValue();
        avance = typeof valorAvance === "number" ? valorAvance : (parseFloat(valorAvance) || 0);
      }
    }
  }


  let riesgo = "";
  let color = "#ffffff";

  if (tablaYaEnviada) {
    riesgo = "Inactiva";
    color = "#cccccc";
  } else if (diasRestantes === null) {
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

function probarDiasRestantesAhora() {

  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No existe la hoja: " + SHEET_NAME);
    return;
  }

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

    const indice = body.getChildIndex(tabla);
    body.removeChild(tabla);
    tabla = body.insertTable(indice, data);

  } else {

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

  const valorCeldaActual = String(vinculo.celdaId.getDisplayValue()).trim();
  const idActual = extraerIdDocumentoDesdeCelda(valorCeldaActual);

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

  try {

    const plantilla = DriveApp.getFileById(PLANTILLA_INFORME_ID);

    const carpetaDestino = obtenerCarpetaDestinoFija(plantilla);

    const nombreInforme = vinculo.nombrePersonalizado || ("Informe - " + vinculo.titulo);

    const copia = plantilla.makeCopy(nombreInforme, carpetaDestino);

    copia.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);

    const nuevoId = copia.getId();
    const nuevaUrl = copia.getUrl();

    vinculo.celdaId.setValue(nuevaUrl);
    vinculo.documentId = nuevoId;

    Logger.log("Tabla " + vinculo.numeroTabla + ": documento creado (" + nuevoId + ", " + nuevaUrl + ").");

    try {
      rellenarMarcadoresEncabezado(nuevoId, vinculo);
      Logger.log("Tabla " + vinculo.numeroTabla + ": marcadores de encabezado rellenados.");
    } catch (e) {
      Logger.log(
        "Tabla " + vinculo.numeroTabla +
        ": no se pudieron rellenar los marcadores de encabezado: " + e
      );
    }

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


function rellenarMarcadoresEncabezado(documentId, vinculo) {

  const doc = DocumentApp.openById(documentId);
  const body = doc.getBody();

  const encabezado = vinculo.encabezado || { asignatura: "", seccion: "", docente: "" };

  reemplazarMarcadorEnDocumento(body, "[NOMBREASIGNATURA]", encabezado.asignatura);
  reemplazarMarcadorEnDocumento(body, "[SECCION]", encabezado.seccion);
  reemplazarMarcadorEnDocumento(body, "[NOMBREDOCENTE]", encabezado.docente);

  const fechaInicial = vinculo.fechaEntrega || "";
  actualizarFechaPortadaEnBody(body, fechaInicial);
  PropertiesService.getScriptProperties().setProperty(
    "FECHA_PORTADA::" + documentId,
    fechaInicial
  );

  doc.saveAndClose();

}

function reemplazarMarcadorEnDocumento(body, marcador, valor) {

  const patronEscapado = marcador.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const valorEscapado = String(valor || "").replace(/\$/g, "$$$$");

  body.replaceText(patronEscapado, valorEscapado);

}

function intentarObtenerUi() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;  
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
    Logger.log("Error en onSelectionChange (simple): " + err);
  }

}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📄 Menu Informes")
    .addItem("Crear formato informe (celda seleccionada)", "crearInformeDesdeCeldaActiva")
    .addItem("Enviado", "iniciarFlujoEnviado")
    .addItem("Verificar acceso a documentos", "verificarAccesoDocumentos")
    .addToUi();

  try {
    configurarSelectoresDeEncargado();
  } catch (err) {
    Logger.log("Error instalando selectores de Encargado en onOpen: " + err);
  }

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

  try {
    aplicarTipoDeEvaluacionATodasLasTablas();
  } catch (err) {
    Logger.log("Error aplicando Tipo de Evaluación en onOpen: " + err);
  }

  try {
    configurarSelectorHoraRecordatorios();
  } catch (err) {
    Logger.log("Error instalando selector de Hora en onOpen: " + err);
  }

  try {
    configurarSelectorMinutoRecordatorios();
  } catch (err) {
    Logger.log("Error instalando selector de Minuto en onOpen: " + err);
  }

  try {
    configurarSelectorNotificarRecordatorios();
  } catch (err) {
    Logger.log("Error instalando selector de Notificar en onOpen: " + err);
  }

  try {
    configurarSelectorNotificarEnvioInforme();
  } catch (err) {
    Logger.log("Error instalando selector de Notificar envío informe en onOpen: " + err);
  }

  try {
    aplicarColorNotificarATodasLasFilas();
  } catch (err) {
    Logger.log("Error coloreando selector de Notificar en onOpen: " + err);
  }
}

function crearMenuFlujos() {
  SpreadsheetApp.getUi()
    .createMenu("🔀 Flujos")
    .addItem("Instalar selector de Flujo (2A-2F y 1A-1W en Innovación)", "configurarSelectoresDeFlujo")
    .addItem("Reaplicar Flujo vigente en las 20 tablas", "aplicarFlujoATodasLasTablas")
    .addToUi();
}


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

const FLUJOS_INTEGRANTES = Object.assign({}, FLUJOS_INTEGRANTES_3, FLUJOS_INTEGRANTES_4);

const OPCIONES_FLUJO_3 = ["Flujo 2A", "Flujo 2B", "Flujo 2C", "Flujo 2D", "Flujo 2E", "Flujo 2F"];
const OPCIONES_FLUJO_4 = [
  "Flujo 1A", "Flujo 1B", "Flujo 1C", "Flujo 1D", "Flujo 1E", "Flujo 1F",
  "Flujo 1G", "Flujo 1H", "Flujo 1I", "Flujo 1J", "Flujo 1K", "Flujo 1L",
  "Flujo 1M", "Flujo 1N", "Flujo 1Ñ", "Flujo 1O", "Flujo 1P", "Flujo 1Q",
  "Flujo 1R", "Flujo 1S", "Flujo 1T", "Flujo 1U", "Flujo 1V", "Flujo 1W"
];

const COLOR_POR_INTEGRANTE = {
  "Fran": "#D8F5F8",   
  "Juan": "#B6AAF4",   
  "Luis": "#C7F5C7",   
  "Maria": "#ffd3ff"   
};

const BLOQUES_COLUMNAS_TABLAS = [
  { colIzquierda: 3,  ancho: 4 },  
  { colIzquierda: 10, ancho: 3 },  
  { colIzquierda: 16, ancho: 3 },  
  { colIzquierda: 22, ancho: 3 },  
  { colIzquierda: 28, ancho: 3 }   
];

function bloqueSinAsignaturaActiva(sheet, colIzquierda) {
  const valor = String(sheet.getRange(2, colIzquierda).getValue() || "").trim();
  return valor === "";
}

const FILAS_FLUJO = [12, 31, 50, 69];  

function obtenerCeldasFlujo() {
  const celdas = [];
  FILAS_FLUJO.forEach(function (fila) {
    BLOQUES_COLUMNAS_TABLAS.forEach(function (bloque) {
      const columnas = [];
      for (let i = 0; i < bloque.ancho; i++) columnas.push(bloque.colIzquierda + i);
      celdas.push({
        fila: fila,
        colIzquierda: bloque.colIzquierda,                    
        colMedio: bloque.colIzquierda + 1,                     
        colDerecha: bloque.colIzquierda + bloque.ancho - 1,    
        ancho: bloque.ancho,                                   
        columnas: columnas                                     
      });
    });
  });
  return celdas;
}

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

function aplicarFlujoATabla(sheet, tabla) {
  const celdaFlujo = sheet.getRange(tabla.fila, tabla.colMedio);
  const nombreFlujo = String(celdaFlujo.getValue()).trim();

  const integrantes = FLUJOS_INTEGRANTES[nombreFlujo];
  if (!integrantes || integrantes.length !== tabla.columnas.length) return;

  const columnas = tabla.columnas;

  const colorBarra = COLOR_POR_INTEGRANTE[integrantes[0]] || null;
  columnas.forEach(function (col) {
    sheet.getRange(tabla.fila, col).setBackground(colorBarra);
  });

  const filaParte = tabla.fila + 1;
  columnas.forEach(function (col, i) {
    const numeroParte = i + 1;
    const integrante = integrantes[i];
    const celda = sheet.getRange(filaParte, col);

    celda.setValue("Parte " + numeroParte + " -\nEncargado: " + integrante);
    celda.setBackground(COLOR_POR_INTEGRANTE[integrante] || null);
  });

  const filaAvanceIndividual = tabla.fila + 2;
  columnas.forEach(function (col, i) {
    const integrante = integrantes[i];
    sheet.getRange(filaAvanceIndividual, col).setBackground(COLOR_POR_INTEGRANTE[integrante] || null);
  });

  const filaPorcentaje = tabla.fila + 3;
  columnas.forEach(function (col, i) {
    const integrante = integrantes[i];
    sheet.getRange(filaPorcentaje, col).setBackground(COLOR_POR_INTEGRANTE[integrante] || null);
  });
}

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


function obtenerCeldasEncargado() {
  return obtenerCeldasFlujo().map(function (tabla) {
    return {
      filaHeader: tabla.fila - 4,    
      filaValor: tabla.fila - 3,     
      col: tabla.colIzquierda        
    };
  });
}

const OPCIONES_ENCARGADO_GESTION = ["Fran", "Juan", "Luis"];

function configurarSelectoresDeEncargado() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const opciones = OPCIONES_ENCARGADO_GESTION;  
  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(opciones, true)
    .setAllowInvalid(false)
    .build();

  const celdasEncargado = obtenerCeldasEncargado();
  const ultimaFila = sheet.getMaxRows();

  const columnasUnicas = Array.from(new Set(celdasEncargado.map(function (c) { return c.col; })));
  columnasUnicas.forEach(function (col) {
    sheet.getRange(1, col, ultimaFila, 1).clearDataValidations();
  });

  celdasEncargado.forEach(function (celdas) {
    if (bloqueSinAsignaturaActiva(sheet, celdas.col)) return;
    sheet.getRange(celdas.filaValor, celdas.col).setDataValidation(regla);
  });
}

function aplicarEncargadoATabla(sheet, celdas) {
  const celdaValor = sheet.getRange(celdas.filaValor, celdas.col);
  const integrante = String(celdaValor.getValue()).trim();

  const color = COLOR_POR_INTEGRANTE[integrante];
  if (!color) return;  

  sheet.getRange(celdas.filaHeader, celdas.col).setBackground(color);
  celdaValor.setBackground(color);
}

function aplicarEncargadoATodasLasTablas() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  obtenerCeldasEncargado().forEach(function (celdas) {
    aplicarEncargadoATabla(sheet, celdas);
  });
}


const TIPO_ENTREGA_UN_INTEGRANTE = "Un integrante";
const TIPO_ENTREGA_TODOS = "Todos los integrantes";
const OPCIONES_TIPO_ENTREGA = [TIPO_ENTREGA_UN_INTEGRANTE, TIPO_ENTREGA_TODOS];

function obtenerCeldasTipoEntrega() {
  return obtenerCeldasFlujo().map(function (tabla) {
    return {
      filaHeader: tabla.fila - 7,
      filaValor: tabla.fila - 6,
      col: tabla.colIzquierda
    };
  });
}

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

function obtenerTipoDeEntregaDeTabla(sheet, vinculo) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const celdas = obtenerCeldasTipoEntrega()[idx];
  if (!celdas) return TIPO_ENTREGA_UN_INTEGRANTE;

  const valor = String(sheet.getRange(celdas.filaValor, celdas.col).getDisplayValue() || "").trim();
  return (valor === TIPO_ENTREGA_TODOS) ? TIPO_ENTREGA_TODOS : TIPO_ENTREGA_UN_INTEGRANTE;
}

function obtenerRangoTipoEntregaDeTabla(sheet, vinculo) {
  if (!vinculo.filaTitulo || !vinculo.columnaAsignatura || vinculo.filaTitulo <= 1) return null;
  return sheet.getRange(vinculo.filaTitulo - 1, vinculo.columnaAsignatura, 2, 1);
}

function onEdit(e) {
  try {
    const rango = e && e.range;
    if (!rango) return;
    if (rango.getNumRows() !== 1 || rango.getNumColumns() !== 1) return;

    const sheet = rango.getSheet();
    if (sheet.getName() !== SHEET_NAME) return;

    const fila = rango.getRow();
    const col = rango.getColumn();

    try {
      const matrizTipoEval = obtenerMatrizTipoEvaluacion(sheet);
      if (matrizTipoEval && celdaPerteneceAMatrizTipoEvaluacion(matrizTipoEval, fila, col)) {
        aplicarTipoDeEvaluacionATodasLasTablas();
        return;
      }
    } catch (errTipoEval) {
      Logger.log("Error aplicando Tipo de Evaluación desde onEdit: " + errTipoEval);
    }

    const tablaFlujo = obtenerCeldasFlujo().find(function (t) {
      return t.fila === fila && t.colMedio === col;
    });

    if (tablaFlujo) {
      aplicarFlujoATabla(sheet, tablaFlujo);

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

    const tablaEncargado = obtenerCeldasEncargado().find(function (t) {
      return t.filaValor === fila && t.col === col;
    });

    if (tablaEncargado) {
      aplicarEncargadoATabla(sheet, tablaEncargado);
      return;
    }

    if (
      (col === COL_NOTIFICAR_RECORDATORIOS || col === COL_NOTIFICAR_ENVIO_INFORME) &&
      fila > FILA_ENCABEZADO_RECORDATORIOS
    ) {
      aplicarColorNotificar(rango);
      return;
    }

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

    revertirEntregaSiSeEliminaElEnlace(e, sheet, rango, fila, col);

  } catch (err) {
    Logger.log("Error en onEdit: " + err);
  }
}

function revertirEntregaSiSeEliminaElEnlace(e, sheet, rango, fila, col) {

  if (fila <= 1) return;  

  const celdaSuperior = sheet.getRange(fila - 1, col);
  const textoSuperior = String(celdaSuperior.getDisplayValue()).trim();

  if (textoSuperior !== TEXTO_BOTON_CREAR_INFORME) return;  

  const valorActual = String(rango.getDisplayValue()).trim();
  if (valorActual !== "") return;  

  const valorAnterior = String((e && e.oldValue) || "").trim();
  if (valorAnterior === "") return;  

  const idAnterior = extraerIdDocumentoDesdeCelda(valorAnterior);
  if (idAnterior === "") return;

  const vinculos = obtenerVinculos(sheet);
  const vinculo = vinculos.find(v => v.celdaId.getA1Notation() === rango.getA1Notation());
  if (!vinculo) return;

  const props = PropertiesService.getScriptProperties();
  const claveEstado = PREFIJO_ESTADO_TABLA + idAnterior + "::" + vinculo.numeroTabla;

  if (props.getProperty(claveEstado) !== "Inactiva") {
    return;  
  }

  restaurarColoresOriginalesDeTabla(vinculo, idAnterior);

  try {
    const celdaEncabezado = obtenerCeldaEncabezadoDerecha(vinculo);
    if (celdaEncabezado) {
      celdaEncabezado.clearContent();
    }
  } catch (err) {
    Logger.log("No se pudo limpiar 'Inactiva' del encabezado al revertir la entrega: " + err);
  }

  props.deleteProperty(claveEstado);

  try {
    vinculo.celdaBoton.clearNote();
  } catch (err) {
    Logger.log("No se pudo limpiar la nota de estado Inactiva: " + err);
  }

  try {
    limpiarEntregasIndividualesDeTabla(sheet, vinculo);
  } catch (err) {
    Logger.log("No se pudo limpiar el progreso individual al revertir la entrega: " + err);
  }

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

function crearInformeDesdeCeldaActiva() {

  const resultado = obtenerVinculoDeCeldaActiva();

  if (resultado.error) {
    SpreadsheetApp.getUi().alert(resultado.error);
    return;
  }

  crearInformeDesdeBoton(resultado.vinculo);

}



const REMITENTE_CORREO_ENVIADO = "TU_CORREO_REMITENTE";

const NOMBRE_REMITENTE_VISIBLE = "Control de Entregas";

const PREFIJO_ESTADO_TABLA = "ESTADO_TABLA::";

const PREFIJO_COLORES_ORIGINALES = "COLORES_ORIGINALES::";

const PREFIJO_COLA_ENVIO = "COLA_ENVIO::";

function iniciarFlujoEnviado() {

  const resultado = obtenerVinculoDeCeldaActiva();

  if (resultado.error) {
    SpreadsheetApp.getUi().alert(resultado.error);
    return;
  }

  const vinculo = resultado.vinculo;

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

function mostrarDialogoComprobanteEnvio(vinculo) {

  const a1Boton = vinculo.celdaBoton.getA1Notation();
  const html = HtmlService
    .createHtmlOutput(construirHtmlDialogoComprobante(a1Boton, vinculo.numeroTabla))
    .setWidth(440)
    .setHeight(560);

  SpreadsheetApp.getUi().showModalDialog(html, "Comprobante de envío");

}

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

  const integrantes = obtenerIntegrantesDeTabla(sheet, vinculo);  
  const nombreEvaluacion = vinculo.nombrePersonalizado || vinculo.titulo;

  const nombreEncargado = obtenerEncargadoDeTabla(sheet, vinculo);
  const fechaEnvio = formatearFechaEnvioCorreo(new Date());
  const fechaEntrega = obtenerFechaEntregaDeTabla(sheet, vinculo);

  encolarEnvioComprobante(
    vinculo, integrantes, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, blob
  );

  guardarColoresOriginalesDeTabla(vinculo);

  marcarTablaInactiva(vinculo);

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

function procesarColaEnvios() {

  const props = PropertiesService.getScriptProperties();
  const claves = props.getKeys().filter(k => k.indexOf(PREFIJO_COLA_ENVIO) === 0);

  if (claves.length === 0) return;

  Logger.log("Cola de envíos pendientes: " + claves.length);

  claves.forEach(function (clave) {

    try {

      const datos = JSON.parse(props.getProperty(clave));
      const asunto = "Se ha enviado la evaluación " + datos.nombreEvaluacion + ".";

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


const PREFIJO_ENTREGA_INDIVIDUAL = "ENTREGA_INDIVIDUAL::";

function claveEntregaIndividual(vinculo, nombreIntegrante) {
  return PREFIJO_ENTREGA_INDIVIDUAL + vinculo.documentId + "::" + vinculo.numeroTabla + "::" + nombreIntegrante;
}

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

  const nombreEvaluacion = vinculo.nombrePersonalizado || vinculo.titulo;
  const nombreEncargado = TIPO_ENTREGA_TODOS;  
  const fechaEnvio = formatearFechaEnvioCorreo(new Date());
  const fechaEntrega = obtenerFechaEntregaDeTabla(sheet, vinculo);

  encolarEnvioComprobanteMultiple(
    vinculo, integrantes, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega,
    entregasActuales.map(function (en) { return en.archivoId; }),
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
    entregasPorIntegrante: entregasPorIntegrante || [],
    numeroTabla: vinculo.numeroTabla
  };

  PropertiesService.getScriptProperties().setProperty(
    PREFIJO_COLA_ENVIO + vinculo.celdaBoton.getA1Notation() + "::" + new Date().getTime(),
    JSON.stringify(datosCola)
  );

}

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

function obtenerRosterCorreos(sheet) {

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

  return Object.assign({}, rosterLegado, rosterRecordatorios);

}

function obtenerIntegrantesDeTabla(sheet, vinculo) {

  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const celdasFlujo = obtenerCeldasFlujo();
  const tablaFlujo = celdasFlujo[idx];

  if (!tablaFlujo) {
    Logger.log("Tabla " + vinculo.numeroTabla + ": no se pudo ubicar el bloque de integrantes (Parte 1/2/3).");
    return [];
  }

  const filaParte = tablaFlujo.fila + 1;
  const columnas = tablaFlujo.columnas;  

  const nombres = columnas
    .map(col => String(sheet.getRange(filaParte, col).getDisplayValue() || ""))
    .map(texto => {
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

function obtenerEncargadoDeTabla(sheet, vinculo) {
  const idx = parseInt(vinculo.numeroTabla, 10) - 1;
  const celdasEncargado = obtenerCeldasEncargado()[idx];

  if (!celdasEncargado) {
    Logger.log("Tabla " + vinculo.numeroTabla + ": no se pudo ubicar la celda de Encargado.");
    return "";
  }

  return String(sheet.getRange(celdasEncargado.filaValor, celdasEncargado.col).getDisplayValue() || "").trim();
}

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

function construirFilaInfoCorreo(etiqueta, valor) {
  return "" +
    "<tr>" +
    "  <td style='padding:5px 0;font-size:12px;color:#5f6368;'>" + etiqueta + "</td>" +
    "  <td style='padding:5px 0;font-size:12px;color:#202124;font-weight:600;text-align:right;'>" + valor + "</td>" +
    "</tr>";
}

function construirCuerpoCorreoHtml(nombreIntegrante, nombreEvaluacion, nombreEncargado, fechaEnvio, fechaEntrega, cantidadAdjuntos, entregasPorIntegrante) {

  const cantidad = cantidadAdjuntos || 1;
  const hayEntregasIndividuales = entregasPorIntegrante && entregasPorIntegrante.length > 0;

  const textoAdjunto = hayEntregasIndividuales
    ? "&#128206; Adjuntas: " + entregasPorIntegrante.length + " capturas de pantalla, una por cada integrante que confirmó su entrega."
    : (cantidad > 1
        ? "&#128206; Adjuntas: " + cantidad + " capturas de pantalla (una por cada integrante que confirmó su entrega)."
        : "&#128206; Adjunto: captura de pantalla del comprobante de envío.");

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

function obtenerEstadoTabla(vinculo) {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(PREFIJO_ESTADO_TABLA + vinculo.documentId + "::" + vinculo.numeroTabla) || "Activa";
}

function letraColumnaAIndice(letra) {
  let resultado = 0;
  for (let i = 0; i < letra.length; i++) {
    resultado = resultado * 26 + (letra.charCodeAt(i) - 64);
  }
  return resultado;
}

function obtenerCeldaEncabezadoDerecha(vinculo) {
  return vinculo.sheet.getRange(
    vinculo.filaTitulo, vinculo.columnaAsignatura + vinculo.anchoTabla - 1
  );
}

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

  try {
    const celdaEncabezado = obtenerCeldaEncabezadoDerecha(vinculo);
    if (celdaEncabezado) {
      const colorFondo = celdaEncabezado.getBackground();
      celdaEncabezado.setValue("Inactiva").setFontColor(colorFondo);
    }
  } catch (e) {
    Logger.log("No se pudo escribir 'Inactiva' en el encabezado de la tabla: " + e);
  }

  try {
    vaciarTicketsHoja5DeTabla(vinculo.numeroTabla);
  } catch (e) {
    Logger.log("No se pudieron vaciar los tickets de Hoja 5 al marcar Inactiva: " + e);
  }

}

function aplicarEscalaDeGrisesATabla(sheet, vinculo) {

  ajustarIndicadoresIndividuales(vinculo, false);
  const rango = obtenerRangoVisualDeTabla(vinculo);

  const fondos = rango.getBackgrounds();
  rango.setBackgrounds(fondos.map(fila => fila.map(convertirHexAGris)));

  const coloresFuente = rango.getFontColors();
  rango.setFontColors(coloresFuente.map(fila => fila.map(convertirHexAGris)));

  const rangoTipoEntrega = obtenerRangoTipoEntregaDeTabla(sheet, vinculo);
  if (rangoTipoEntrega) {

    const fondosTipoEntrega = rangoTipoEntrega.getBackgrounds();
    rangoTipoEntrega.setBackgrounds(fondosTipoEntrega.map(fila => fila.map(convertirHexAGris)));

    const coloresFuenteTipoEntrega = rangoTipoEntrega.getFontColors();
    rangoTipoEntrega.setFontColors(coloresFuenteTipoEntrega.map(fila => fila.map(convertirHexAGris)));

  }

  actualizarBordesInterioresDeTabla(vinculo);
}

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



const ETIQUETA_TIPO_EVALUACION = "Tipo de Evaluacion";
const TIPO_EVALUACION_INDIVIDUAL = "Individual";
const TIPO_EVALUACION_GRUPAL = "Grupal";
const PREFIJO_COLORES_DEFAULT_TIPO_EVAL = "coloresDefaultTipoEval::";

function normalizarTexto(texto) {
  return String(texto || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase();
}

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

  const filaHeader = filaAncla + 1;      
  const filaPrimeraEva = filaAncla + 2;  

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

function esTablaDeEvaluacionIndividual(vinculo, sheetOpcional) {
  if (!vinculo) return false;
  const sheet = sheetOpcional || vinculo.sheet;
  if (!sheet) return false;
  const matriz = obtenerMatrizTipoEvaluacion(sheet);
  if (!matriz) return false;
  return obtenerTipoDeEvaluacionDeTabla(vinculo, matriz) === TIPO_EVALUACION_INDIVIDUAL;
}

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

function obtenerRangoVisualDeTabla(vinculo) {
  const rango = vinculo.rangoSheet;
  const alto = Math.min(rango.getNumRows(), 16);
  return vinculo.sheet.getRange(
    vinculo.filaTitulo, vinculo.columnaAsignatura, alto, vinculo.anchoTabla
  );
}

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
  const luminancia = 0.299 * r + 0.587 * g + 0.114 * b;  
  const t = luminancia / 255;  

  const baseR = parseInt(baseLimpio.substr(1, 2), 16);
  const baseG = parseInt(baseLimpio.substr(3, 2), 16);
  const baseB = parseInt(baseLimpio.substr(5, 2), 16);

  const mezclar = function (canalBase) {
    const valor = Math.round(canalBase * (1 - t) + 255 * t);
    return ("0" + valor.toString(16)).slice(-2);
  };

  return "#" + mezclar(baseR) + mezclar(baseG) + mezclar(baseB);

}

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

  const celdaEncabezado = obtenerCeldaEncabezadoDeTabla(sheet, vinculo);
  const colorBase = celdaEncabezado ? celdaEncabezado.getBackground() : null;
  if (!colorBase || colorBase === "#ffffff") return;  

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



function configurarDisparadores() {

  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "sincronizarBidireccional") {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger("sincronizarBidireccional")
    .timeBased()
    .everyMinutes(1)
    .create();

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
    "Disparadores creados, ejecutándose como " +
    Session.getEffectiveUser().getEmail() +
    ": sincronizarBidireccional (cada 1 min) y enviarRecordatoriosPendientes " +
    "(cada " + INTERVALO_TRIGGER_RECORDATORIOS_MINUTOS + " min). El menú 📄 Menu Informes se activa solo al abrir la hoja."
  );

}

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



const FILA_ENCABEZADO_RECORDATORIOS = 6;

const COL_NOMBRE_RECORDATORIOS = 34;

const COL_HORA_RECORDATORIOS = 38;

const COL_MINUTO_RECORDATORIOS = 39;

const COL_CORREO_RECORDATORIOS = 35;

const COL_NOTIFICAR_RECORDATORIOS = 36;

const COL_DIAS_ANTICIPACION_RECORDATORIOS = 37;

const CANTIDAD_PERSONAS_RECORDATORIOS = 5;  

const OPCIONES_HORA_RECORDATORIOS = Array.from({ length: 24 }, function (_, i) {
  return (i < 10 ? "0" : "") + i;
});

const OPCIONES_MINUTO_RECORDATORIOS = Array.from({ length: 60 }, function (_, i) {
  return (i < 10 ? "0" : "") + i;
});

const PREFIJO_RECORDATORIO_ENVIADO = "RECORDATORIO_ENVIADO::";

const COL_NOTIFICAR_ENVIO_INFORME = 40;

const HORA_NOTIFICACION_ENVIO_INFORME = 8;
const MINUTO_NOTIFICACION_ENVIO_INFORME = 0;

const PREFIJO_NOTIFICACION_INFORME_ENVIADA = "NOTIF_INFORME_ENVIADA::";


const NOMBRE_HOJA5 = "Hoja 5";

const FILA_PRIMERA_HOJA5 = 10;
const COL_PRIMERA_HOJA5 = 4;  

const FILAS_POR_PERSONA_HOJA5 = FILAS_FLUJO.length;                   
const COLS_POR_ASIGNATURA_HOJA5 = 3;                                   
const TOTAL_FILAS_HOJA5 = CANTIDAD_PERSONAS_RECORDATORIOS * FILAS_POR_PERSONA_HOJA5;
const TOTAL_COLUMNAS_HOJA5 = BLOQUES_COLUMNAS_TABLAS.length * COLS_POR_ASIGNATURA_HOJA5;

const TIPO_HOJA5_TAREA_PENDIENTE = 0;
const TIPO_HOJA5_ENVIO_INFORME = 1;
const TIPO_HOJA5_INFORME_ENVIADO = 2;

const SIMBOLO_TICKET_OK = "✓";
const SIMBOLO_TICKET_ERROR = "✕";

const FILA_INICIO_RESTABLECER_HOJA5 = 33;
const FILA_FIN_RESTABLECER_HOJA5 = 34;
const COL_INICIO_RESTABLECER_HOJA5 = 17;  
const COL_FIN_RESTABLECER_HOJA5 = 19;     

function obtenerCeldaTicketHoja5(nombrePersona, numeroTabla, tipoColumna) {

  const sheetHoja5 = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(NOMBRE_HOJA5);
  if (!sheetHoja5) return null;

  const sheetConfig = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
  if (!sheetConfig) return null;

  const nombreNormalizado = String(nombrePersona || "").trim().toLowerCase();
  if (nombreNormalizado === "") return null;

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

  const cantidadAsignaturas = BLOQUES_COLUMNAS_TABLAS.length;
  const indiceEva = Math.floor((numero - 1) / cantidadAsignaturas);        
  const indiceAsignatura = (numero - 1) % cantidadAsignaturas;             

  if (indiceEva < 0 || indiceEva >= FILAS_POR_PERSONA_HOJA5) return null;

  const fila = FILA_PRIMERA_HOJA5 + (indicePersona * FILAS_POR_PERSONA_HOJA5) + indiceEva;
  const col = COL_PRIMERA_HOJA5 + (indiceAsignatura * COLS_POR_ASIGNATURA_HOJA5) + tipoColumna;

  return sheetHoja5.getRange(fila, col);

}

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

function esCeldaRestablecerHoja5(rango) {
  const fila = rango.getRow();
  const col = rango.getColumn();
  return (
    fila >= FILA_INICIO_RESTABLECER_HOJA5 && fila <= FILA_FIN_RESTABLECER_HOJA5 &&
    col >= COL_INICIO_RESTABLECER_HOJA5 && col <= COL_FIN_RESTABLECER_HOJA5
  );
}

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

function vaciarTicketsHoja5DeTabla(numeroTabla) {

  const sheetHoja5 = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(NOMBRE_HOJA5);
  if (!sheetHoja5) return;

  const numero = parseInt(numeroTabla, 10);
  if (isNaN(numero)) return;

  const cantidadAsignaturas = BLOQUES_COLUMNAS_TABLAS.length;
  const indiceEva = Math.floor((numero - 1) / cantidadAsignaturas);        
  const indiceAsignatura = (numero - 1) % cantidadAsignaturas;             

  if (indiceEva < 0 || indiceEva >= FILAS_POR_PERSONA_HOJA5) return;

  const colInicio = COL_PRIMERA_HOJA5 + (indiceAsignatura * COLS_POR_ASIGNATURA_HOJA5);

  for (let p = 0; p < CANTIDAD_PERSONAS_RECORDATORIOS; p++) {
    const fila = FILA_PRIMERA_HOJA5 + (p * FILAS_POR_PERSONA_HOJA5) + indiceEva;
    const rango = sheetHoja5.getRange(fila, colInicio, 1, COLS_POR_ASIGNATURA_HOJA5);
    rango.setDataValidation(null);
    rango.clearContent();
  }

}

const REMITENTE_CORREO_RECORDATORIO = REMITENTE_CORREO_ENVIADO;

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


function configurarSelectorNotificarRecordatorios() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error("No existe la hoja: " + SHEET_NAME);

  const regla = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Activo", "Inactivo"], true)
    .setAllowInvalid(false)
    .build();

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;
  const cantidadFilas = CANTIDAD_PERSONAS_RECORDATORIOS;  

  sheet
    .getRange(primeraFila, COL_NOTIFICAR_RECORDATORIOS, cantidadFilas, 1)
    .setDataValidation(regla);
}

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

const COLOR_NOTIFICAR_ACTIVO = "#8dff89";
const COLOR_NOTIFICAR_INACTIVO = "#ea9999";

function aplicarColorNotificar(celda) {
  const valor = String(celda.getValue()).trim().toLowerCase();

  if (valor === "activo") {
    celda.setBackground(COLOR_NOTIFICAR_ACTIVO);
  } else if (valor === "inactivo") {
    celda.setBackground(COLOR_NOTIFICAR_INACTIVO);
  }
}

function aplicarColorNotificarATodasLasFilas() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return;

  const primeraFila = FILA_ENCABEZADO_RECORDATORIOS + 1;
  const cantidadFilas = CANTIDAD_PERSONAS_RECORDATORIOS;  

  for (let i = 0; i < cantidadFilas; i++) {
    aplicarColorNotificar(sheet.getRange(primeraFila + i, COL_NOTIFICAR_RECORDATORIOS));
    aplicarColorNotificar(sheet.getRange(primeraFila + i, COL_NOTIFICAR_ENVIO_INFORME));
  }
}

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
      hora = horaValor.getHours();
      minuto = horaValor.getMinutes();
    } else {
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

function obtenerTablasActivasConInforme(sheet) {
  return obtenerVinculos(sheet).filter(function (vinculo) {
    if (!vinculo.documentId) return false;  
    if (obtenerEstadoTabla(vinculo) === "Inactiva") return false;  
    return true;
  });
}

function obtenerFechaEntregaDeTablaComoFecha(sheet, vinculo) {
  const valor = vinculo.celdaFecha ? vinculo.celdaFecha.getValue() : null;
  return (valor instanceof Date) ? valor : null;
}

function diferenciaEnDias(fechaFutura, fechaHoy) {
  const zona = Session.getScriptTimeZone();
  const f1 = new Date(Utilities.formatDate(fechaFutura, zona, "yyyy-MM-dd") + "T00:00:00");
  const f2 = new Date(Utilities.formatDate(fechaHoy, zona, "yyyy-MM-dd") + "T00:00:00");
  return Math.round((f1.getTime() - f2.getTime()) / 86400000);
}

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
    const columnas = tablaFlujo.columnas;  

    columnas.forEach(function (col, i) {

      const numeroParte = i + 1;
      const textoParte = String(sheet.getRange(filaParte, col).getDisplayValue() || "");
      const coincidencia = textoParte.match(/Encargado:\s*(.+?)\s*(?:✅)?\s*$/i);
      const nombreAsignado = coincidencia ? coincidencia[1].trim() : "";

      if (nombreAsignado.toLowerCase() !== nombreNormalizado) return;

      const avanceValor = sheet.getRange(filaAvanceIndividual, col).getValue();
      const avanceNumero = typeof avanceValor === "number" ? avanceValor : parseFloat(avanceValor);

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

  const anchosCol = [];
  for (let c = 0; c < numCols; c++) {
    anchosCol.push(vinculo.sheet.getColumnWidth(colInicio + c));
  }
  const anchoTotal = anchosCol.reduce(function (a, b) { return a + b; }, 0) || 1;
  const colgroupHtml = "<colgroup>" + anchosCol.map(function (w) {
    return "<col style='width:" + ((w / anchoTotal) * 100).toFixed(2) + "%;'>";
  }).join("") + "</colgroup>";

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

  return "<div style='width:100%;margin-top:8px;'>" +
    "<table role='presentation' cellpadding='0' cellspacing='0' class='tabla-recordatorio' style='border-collapse:collapse;width:100%;table-layout:fixed;'>" +
    colgroupHtml + filasHtml + "</table>" +
    "</div>";

}

function construirTarjetaRecordatorio(tarea) {

  return "" +
    "<div style='border:1px solid #e0e0e0;border-radius:8px;padding:16px 18px;margin-bottom:14px;background:#fffbf5;'>" +
    "  <p style='margin:0 0 4px;font-size:14px;color:#202124;font-weight:700;'>" + tarea.asignatura + "</p>" +
    "  <p style='margin:0 0 2px;font-size:12px;color:#5f6368;'>Parte " + tarea.numeroParte + " asignada a ti &middot; Avance individual pendiente</p>" +
    "  <p style='margin:0;font-size:12px;color:#5f6368;'>Fecha límite de entrega: <strong style='color:#202124;'>" + (tarea.fechaEntregaTexto || "sin definir") + "</strong></p>" +
    construirTablaHtmlColoreada(tarea.vinculo) +
    "</div>";

}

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
      tareasSinEnviar.forEach(function (tarea) {
        marcarTicketHoja5(persona.nombre, tarea.vinculo.numeroTabla, TIPO_HOJA5_TAREA_PENDIENTE, false);
      });
    }

  });

  try {
    enviarNotificacionesEnvioInforme();
  } catch (e) {
    Logger.log("Notificación Encargado Gestión: error general: " + e);
  }

}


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

  const dentroDeVentana =
    minutosActuales >= minutosObjetivo &&
    minutosActuales < minutosObjetivo + VENTANA_ENVIO_RECORDATORIO_MINUTOS;

  if (!dentroDeVentana) return;

  const personas = obtenerConfiguracionRecordatorios(sheet);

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

    if (props.getProperty(clave)) return;  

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
