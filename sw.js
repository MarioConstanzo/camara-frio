/**
 * Backend AgroOps WMS - Petroval Cámara de Frío 03
 * - Fechas formateadas estrictamente a dd/MM/yyyy HH:mm o dd/MM/yyyy
 * - Blindaje para evitar cadenas "Wed Aug 13..."
 * - Nomenclatura Folio Guía y Folio Extra con separador "-"
 */

const ID_PRODUSIS_ACTUAL = "15VboEQq4JN5tivOujZOO4cT7RyMaD6SrbTn-WJj7C9M";
const ID_TEMP_2025_2026  = "18chbhxCMuz0HAfoLuXUUxtEcnA1KiW04Boww2Sej44E";
const ID_TEMP_2024_2025  = "1SFvylD7gWsWTWBUf3p8Nk_xMfccS3byFYZs5u87ypgQ";

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetStock = ss.getSheetByName("Stock_Actual");
  var datos = sheetStock.getDataRange().getValues();
  
  var mapa = [];
  for (var i = 1; i < datos.length; i++) {
    mapa.push({
      id: String(datos[i][0]).trim(),
      rack: String(datos[i][1]).trim(),
      piso: String(datos[i][2]).trim(),
      pos: String(datos[i][3]).trim(),
      estado: String(datos[i][4]).trim().toUpperCase(),
      tarja: datos[i][5] != null ? String(datos[i][5]).trim() : "",
      adicionales: datos[i][6] != null ? String(datos[i][6]).trim() : "",
      fechaEntrada: formatearFechaEstandar(datos[i][7]),
      especie: datos[i][12] != null ? String(datos[i][12]).trim() : "",
      subproducto: datos[i][13] != null ? String(datos[i][13]).trim() : "",
      envase: datos[i][14] != null ? String(datos[i][14]).trim() : "",
      cajas: datos[i][15] != null ? Number(datos[i][15]) : 0,
      kilos: datos[i][16] != null ? Number(datos[i][16]) : 0,
      origen: datos[i][17] != null ? String(datos[i][17]).trim() : "",
      fechaProceso: formatearFechaEstandar(datos[i][18])
    });
  }

  return ContentService.createTextOutput(
    JSON.stringify({ success: true, total: mapa.length, ubicaciones: mapa })
  ).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var hasLock = lock.tryLock(45000);
  
  if (!hasLock) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, error: "Servidor ocupado. Reintente." })
    ).setMimeType(ContentService.MimeType.JSON);
  }

  try {
    var rawData = e.postData.contents;
    var data = JSON.parse(rawData);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetMov = ss.getSheetByName("Movimientos");
    var sheetStock = ss.getSheetByName("Stock_Actual");

    var stockValues = sheetStock.getDataRange().getValues();
    var ubicacionFilaMap = {};
    for (var r = 1; r < stockValues.length; r++) {
      var uId = String(stockValues[r][0]).trim();
      ubicacionFilaMap[uId] = r + 1;
    }

    var procesados = [];
    var fechaReal = new Date();

    for (var i = 0; i < data.registros.length; i++) {
      var reg = data.registros[i];
      var fotoUrl = "Sin Foto";

      if (reg.fotoBase64 && reg.fotoBase64.indexOf("data:image") !== -1) {
        fotoUrl = guardarFotoEnDrive(reg.fotoBase64, reg.idEvento, reg.tarjaGuia);
      }

      var tarjasLimpias = normalizarTarjasExtras(reg.tarjasAdicionales);
      var esRecepcion = (reg.esRecepcion === true);

      // 1. Guardar en Movimientos
      sheetMov.appendRow([
        reg.idEvento,
        fechaReal,
        reg.tipoAccion,
        String(reg.tarjaGuia),
        tarjasLimpias ? ("'" + tarjasLimpias) : "N/A",
        reg.camaraOrigen || "",
        reg.ubicacionOrigen || "",
        reg.camaraDestino || "",
        reg.ubicacionDestino || "",
        fotoUrl,
        fechaReal
      ]);
      var ultimaFila = sheetMov.getLastRow();
      sheetMov.getRange(ultimaFila, 2).setNumberFormat("yyyy-mm-dd hh:mm:ss");
      sheetMov.getRange(ultimaFila, 11).setNumberFormat("yyyy-mm-dd hh:mm:ss");

      // 2. Actualizar Stock_Actual con cruce Produsis
      if (reg.tipoAccion === "INGRESO" && reg.ubicacionDestino) {
        var filaDestino = ubicacionFilaMap[reg.ubicacionDestino];
        if (filaDestino) {
          var info = cruzarPalletConProdusis(reg.tarjaGuia, tarjasLimpias, esRecepcion);
          sheetStock.getRange(filaDestino, 5, 1, 5).setValues([[
            "OCUPADO",
            String(reg.tarjaGuia),
            tarjasLimpias ? ("'" + tarjasLimpias) : "",
            fechaReal,
            fotoUrl
          ]]);
          sheetStock.getRange(filaDestino, 8).setNumberFormat("yyyy-mm-dd hh:mm:ss");
          sheetStock.getRange(filaDestino, 13, 1, 7).setValues([[
            info.especie,
            info.subproducto,
            info.envase,
            info.cajas,
            info.kilos,
            info.origen,
            "'" + info.fechaProceso
          ]]);
        }
      } 
      else if (reg.tipoAccion === "REUBICACION") {
        if (reg.ubicacionOrigen && ubicacionFilaMap[reg.ubicacionOrigen]) {
          var fOrig = ubicacionFilaMap[reg.ubicacionOrigen];
          sheetStock.getRange(fOrig, 5, 1, 5).setValues([["LIBRE", "", "", "", ""]]);
          sheetStock.getRange(fOrig, 13, 1, 7).setValues([["", "", "", "", "", "", ""]]);
        }
        if (reg.ubicacionDestino && ubicacionFilaMap[reg.ubicacionDestino]) {
          var fDest = ubicacionFilaMap[reg.ubicacionDestino];
          var infoReub = cruzarPalletConProdusis(reg.tarjaGuia, tarjasLimpias, esRecepcion);
          sheetStock.getRange(fDest, 5, 1, 5).setValues([["OCUPADO", String(reg.tarjaGuia), tarjasLimpias ? ("'" + tarjasLimpias) : "", fechaReal, (fotoUrl !== "Sin Foto" ? fotoUrl : "")]]);
          sheetStock.getRange(fDest, 8).setNumberFormat("yyyy-mm-dd hh:mm:ss");
          sheetStock.getRange(fDest, 13, 1, 7).setValues([[infoReub.especie, infoReub.subproducto, infoReub.envase, infoReub.cajas, infoReub.kilos, infoReub.origen, "'" + infoReub.fechaProceso]]);
        }
      } 
      else if (reg.tipoAccion === "SALIDA" && reg.ubicacionOrigen) {
        var fSal = ubicacionFilaMap[reg.ubicacionOrigen];
        if (fSal) {
          sheetStock.getRange(fSal, 5, 1, 5).setValues([["LIBRE", "", "", "", ""]]);
          sheetStock.getRange(fSal, 13, 1, 7).setValues([["", "", "", "", "", "", ""]]);
        }
      }
      else if (reg.tipoAccion === "AGREGAR_TARJA" && reg.ubicacionOrigen) {
        var fTarja = ubicacionFilaMap[reg.ubicacionOrigen];
        if (fTarja) {
          var adicPrev = String(sheetStock.getRange(fTarja, 7).getValue() || "").trim();
          var nuevasAdic = adicPrev ? (adicPrev + "-" + tarjasLimpias) : tarjasLimpias;
          var tGuia = sheetStock.getRange(fTarja, 6).getValue();
          var infoAgreg = cruzarPalletConProdusis(tGuia, nuevasAdic, esRecepcion);

          sheetStock.getRange(fTarja, 7).setValue("'" + nuevasAdic);
          sheetStock.getRange(fTarja, 13, 1, 7).setValues([[infoAgreg.especie, infoAgreg.subproducto, infoAgreg.envase, infoAgreg.cajas, infoAgreg.kilos, infoAgreg.origen, "'" + infoAgreg.fechaProceso]]);
        }
      }

      procesados.push(reg.idEvento);
    }

    return ContentService.createTextOutput(
      JSON.stringify({ success: true, procesados: procesados, mensaje: "Datos procesados y sincronizados con éxito." })
    ).setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ success: false, error: err.toString() })
    ).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function normalizarTarjasExtras(texto) {
  if (!texto || texto === "N/A") return "";
  return String(texto).replace(/[\s,;/]+/g, '-').replace(/^-+|-+$/g, '');
}

// Formateador estricto sin zonas horarias ni días en inglés
function formatearFechaEstandar(valor) {
  if (!valor) return "";
  var str = String(valor).trim();
  if (!str) return "";

  // Si ya viene formateado como dd/MM/yyyy
  if (/^\d{2}\/\d{2}\/\d{4}/.test(str)) {
    return str;
  }

  try {
    var d = (valor instanceof Date) ? valor : new Date(valor);
    if (isNaN(d.getTime())) {
      return str;
    }

    var tz = "America/Santiago";
    var hora = d.getHours();
    var min = d.getMinutes();
    
    // Si no tiene horas (00:00) y la entrada no traía dos puntos ":"
    if (hora === 0 && min === 0 && str.indexOf(":") === -1) {
      return Utilities.formatDate(d, tz, "dd/MM/yyyy");
    } else {
      return Utilities.formatDate(d, tz, "dd/MM/yyyy HH:mm");
    }
  } catch (e) {
    return str;
  }
}

function cruzarPalletConProdusis(tarjaGuia, tarjasAdicionales, esRecepcion) {
  var listaTarjas = [];
  if (tarjaGuia && tarjaGuia !== "sin tarja") listaTarjas.push(String(tarjaGuia).trim());
  
  if (tarjasAdicionales && tarjasAdicionales !== "N/A") {
    var partes = String(tarjasAdicionales).split("-");
    partes.forEach(function(p) {
      var limpio = p.trim();
      if (limpio && listaTarjas.indexOf(limpio) === -1) {
        listaTarjas.push(limpio);
      }
    });
  }

  var totalCajas = 0;
  var totalKilos = 0;
  var especies = [];
  var subproductos = [];
  var envases = [];
  var fechaUltimoProceso = "";
  var origenBD = "";

  var ssActual = null;
  var ss2526 = null;
  var ss2425 = null;

  try { ssActual = SpreadsheetApp.openById(ID_PRODUSIS_ACTUAL); } catch(e){}

  for (var i = 0; i < listaTarjas.length; i++) {
    var t = listaTarjas[i];
    var hallado = false;

    var numT = Number(t);
    var buscarIngresoPrimero = esRecepcion || (!isNaN(numT) && numT > 0 && numT < 78000);

    if (buscarIngresoPrimero) {
      if (ssActual && !hallado) {
        hallado = buscarEnDetIngreso(ssActual.getSheetByName("Det_ingreso"), t, acumular);
        if (hallado) origenBD = "Produsis Recepción 26-27";
      }
      if (!hallado) {
        try {
          if (!ss2526) ss2526 = SpreadsheetApp.openById(ID_TEMP_2025_2026);
          hallado = buscarEnDetIngreso(ss2526.getSheetByName("Det_ingresos"), t, acumular);
          if (hallado) origenBD = "Ingresos 25-26";
        } catch(e){}
      }
      if (!hallado) {
        try {
          if (!ss2425) ss2425 = SpreadsheetApp.openById(ID_TEMP_2024_2025);
          hallado = buscarEnDetIngreso(ss2425.getSheetByName("Det_ingresos"), t, acumular);
          if (hallado) origenBD = "Ingresos 24-25";
        } catch(e){}
      }
    }

    if (!hallado) {
      if (ssActual && !hallado) {
        hallado = buscarEnDetProceso(ssActual.getSheetByName("Det_proceso"), t, acumular);
        if (hallado) origenBD = "Produsis Proceso 26-27";
      }
      if (!hallado) {
        try {
          if (!ss2526) ss2526 = SpreadsheetApp.openById(ID_TEMP_2025_2026);
          hallado = buscarEnDetProceso(ss2526.getSheetByName("Det_proceso"), t, acumular);
          if (hallado) origenBD = "Proceso 25-26";
        } catch(e){}
      }
      if (!hallado) {
        try {
          if (!ss2425) ss2425 = SpreadsheetApp.openById(ID_TEMP_2024_2025);
          hallado = buscarEnDetProceso(ss2425.getSheetByName("Det_proceso"), t, acumular);
          if (hallado) origenBD = "Proceso 24-25";
        } catch(e){}
      }
    }

    if (!hallado && !buscarIngresoPrimero) {
      if (ssActual && !hallado) {
        hallado = buscarEnDetIngreso(ssActual.getSheetByName("Det_ingreso"), t, acumular);
        if (hallado) origenBD = "Produsis Recepción 26-27";
      }
      if (!hallado) {
        try {
          if (!ss2526) ss2526 = SpreadsheetApp.openById(ID_TEMP_2025_2026);
          hallado = buscarEnDetIngreso(ss2526.getSheetByName("Det_ingresos"), t, acumular);
          if (hallado) origenBD = "Ingresos 25-26";
        } catch(e){}
      }
      if (!hallado) {
        try {
          if (!ss2425) ss2425 = SpreadsheetApp.openById(ID_TEMP_2024_2025);
          hallado = buscarEnDetIngreso(ss2425.getSheetByName("Det_ingresos"), t, acumular);
          if (hallado) origenBD = "Ingresos 24-25";
        } catch(e){}
      }
    }
  }

  function acumular(esp, sub, env, cj, kg, fProc) {
    totalCajas += cj;
    totalKilos += kg;
    if (esp && especies.indexOf(esp) === -1) especies.push(esp);
    if (sub && subproductos.indexOf(sub) === -1) subproductos.push(sub);
    if (env && envases.indexOf(env) === -1) envases.push(env);
    if (fProc && !fechaUltimoProceso) fechaUltimoProceso = fProc;
  }

  return {
    especie: especies.length > 0 ? especies.join(" / ") : "Sin info",
    subproducto: subproductos.length > 0 ? subproductos.join(" / ") : "N/A",
    envase: envases.length > 0 ? envases.join(" / ") : "N/A",
    cajas: totalCajas,
    kilos: Math.round(totalKilos * 10) / 10,
    origen: origenBD || "No encontrado",
    fechaProceso: fechaUltimoProceso || "N/A"
  };
}

function buscarEnDetProceso(sheet, tarja, callback) {
  if (!sheet) return false;
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    var fP = String(data[r][0]).trim();
    if (fP === tarja) {
      var esp = String(data[r][2] || "").trim(); // Linea.nombre
      var cj  = Number(data[r][5]) || 0;          // cantidad
      var env = String(data[r][6] || "").trim(); // EnvaseRecepcion.nombre
      var pb  = Number(data[r][7]) || 0;          // pesobruto
      var pp  = Number(data[r][8]) || 0;          // pesopallet
      var kg  = pb > 0 ? (pb - pp) : 0;
      var sub = String(data[r][10] || "").trim(); // SubProductos.nombre
      var hp  = formatearFechaEstandar(data[r][15]); // horaproceso

      callback(esp, sub, env, cj, kg, hp);
      return true;
    }
  }
  return false;
}

function buscarEnDetIngreso(sheet, tarja, callback) {
  if (!sheet) return false;
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    var fI = String(data[r][0]).trim();
    var tR = String(data[r][2]).trim();
    if (fI === tarja || tR === tarja) {
      var fIng = formatearFechaEstandar(data[r][4]); // fecha (sin hora)
      var esp  = String(data[r][5] || "").trim();    // MateriaPrima.nombre
      var sub  = String(data[r][6] || "").trim();    // VariedadMP.nombre
      var cj   = Number(data[r][7]) || 0;            // cantidad
      var kg   = Number(data[r][10]) || 0;           // pesoneto
      var env  = String(data[r][11] || "").trim();   // EnvaseRecepcion.nombre

      callback(esp, sub, env, cj, kg, fIng);
      return true;
    }
  }
  return false;
}

function guardarFotoEnDrive(base64Data, idEvento, tarja) {
  try {
    var folderName = "Fotos_Tarjas_Camara3";
    var folders = DriveApp.getFoldersByName(folderName);
    var folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
    var base64Parts = base64Data.split(",");
    var contentType = base64Parts[0].split(";")[0].replace("data:", "");
    var decodedData = Utilities.base64Decode(base64Parts[1]);
    var blob = Utilities.newBlob(decodedData, contentType, "Tarja_" + tarja + "_" + idEvento + ".jpg");
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) {
    return "Error foto: " + e.toString();
  }
}

function cruzarTodoElStockExistente() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Stock_Actual");
  var data = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (data[i][4] === "OCUPADO") {
      var tGuia = String(data[i][5] || "").trim();
      var tAdic = String(data[i][6] || "").trim();

      if (tGuia && tGuia !== "sin tarja") {
        var res = cruzarPalletConProdusis(tGuia, tAdic, false);
        sheet.getRange(i + 1, 13, 1, 7).setValues([[
          res.especie,
          res.subproducto,
          res.envase,
          res.cajas,
          res.kilos,
          res.origen,
          "'" + res.fechaProceso
        ]]);
      }
    }
  }
}
