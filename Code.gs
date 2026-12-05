// ===== Google Apps Script: recibe pedidos de la app y lee/escribe en la hoja =====
// Este archivo es PRIVADO: vive solo en Apps Script, NO se sube a GitHub.

var NOMBRE_HOJA = "Clientes";
var HOJA_PLANTILLAS = "Plantillas";
var ZONA_HORARIA = "America/La_Paz";

// CLAVE: la que escribirá cada persona en su celular la primera vez.
// Cámbiala por una palabra tuya. Ya NO se escribe en index.html.
var CLAVE = "cambia-esta-clave";

var ENCABEZADOS = [
  "id", "fecha", "codigo", "nombre", "empresa", "categoria", "departamento",
  "direccion", "telefono", "latitud", "longitud", "precision_m",
  "origen_ubicacion", "observaciones", "ver_en_mapa"
];

// ---------------------------------------------------------------
// Ejecutar UNA sola vez a mano (botón ▶ Ejecutar): prepara las hojas.
// Se puede volver a ejecutar sin perder datos.
// ---------------------------------------------------------------
function configurar() {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(NOMBRE_HOJA) || libro.insertSheet(NOMBRE_HOJA);

  hoja.getRange(1, 1, 1, ENCABEZADOS.length).setValues([ENCABEZADOS]).setFontWeight("bold");

  // Formato texto ("@") en id (A), codigo (C) y telefono (I):
  // así Sheets no borra ceros iniciales ni convierte "+591..." en fórmula.
  hoja.getRange("A:A").setNumberFormat("@");
  hoja.getRange("C:C").setNumberFormat("@");
  hoja.getRange("I:I").setNumberFormat("@");
  hoja.setFrozenRows(1); // la primera fila queda fija al bajar

  obtenerHojaPlantillas(); // crea también la pestaña "Plantillas"
}

// ---------------------------------------------------------------
// Punto de entrada: TODOS los pedidos de la app llegan aquí (POST).
// Cada pedido trae "accion" y la "clave". Sin "accion" es un cliente nuevo.
// ---------------------------------------------------------------
function doPost(e) {
  var datos;
  try {
    datos = JSON.parse(e.postData.contents);
  } catch (error) {
    return responder({ ok: false, mensaje: "Datos no válidos." });
  }

  // Lo primero: revisar la clave. Sin ella no se lee ni se escribe nada.
  if (datos.clave !== CLAVE) {
    return responder({ ok: false, mensaje: "Clave incorrecta." });
  }

  var accion = datos.accion || "registrar";
  var resultado;

  try {
    // Pedidos de solo lectura (no necesitan candado)
    if (accion === "listarClientes") {
      resultado = listarClientes();
    } else if (accion === "listarPlantillas") {
      resultado = listarPlantillas();
    } else if (accion === "resolverEnlace") {
      resultado = resolverEnlace(String(datos.enlace || ""));

    // Pedidos que escriben en la hoja (con candado)
    } else if (accion === "registrar") {
      resultado = conCandado(function () { return registrarCliente(datos); });
    } else if (accion === "editarComentario") {
      resultado = conCandado(function () { return editarComentario(datos); });
    } else if (accion === "guardarPlantilla") {
      resultado = conCandado(function () { return guardarPlantilla(datos); });
    } else if (accion === "borrarPlantilla") {
      resultado = conCandado(function () { return borrarPlantilla(datos); });
    } else {
      resultado = { ok: false, mensaje: "Acción desconocida." };
    }
  } catch (error) {
    resultado = { ok: false, mensaje: String(error) };
  }

  return responder(resultado);
}

// Ejecuta una función con "candado": si dos celulares escriben a la vez,
// uno espera su turno. Esto también evita códigos repetidos.
function conCandado(funcion) {
  var candado = LockService.getScriptLock();
  try {
    candado.waitLock(30000);
  } catch (error) {
    return { ok: false, mensaje: "Servidor ocupado, reintenta." };
  }
  try {
    return funcion();
  } catch (error) {
    return { ok: false, mensaje: String(error) };
  } finally {
    candado.releaseLock();
  }
}


// =====================================================================
//  CLIENTES
// =====================================================================

// Agrega un cliente nuevo (o responde ok si ese id ya estaba).
function registrarCliente(datos) {
  var lat = Number(datos.lat);
  var lng = Number(datos.lng);
  if (!datos.id || !datos.nombre || isNaN(lat) || isNaN(lng) ||
      datos.lat === null || datos.lng === null || datos.lat === "" || datos.lng === "") {
    return { ok: false, mensaje: "Faltan nombre, latitud o longitud." };
  }
  if (!String(datos.telefono || "").trim()) {
    return { ok: false, mensaje: "Falta el teléfono." };
  }

  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
  if (!hoja) {
    return { ok: false, mensaje: "No existe la hoja Clientes. Ejecuta configurar()." };
  }

  // Si el id ya está en la columna A, es un reenvío: no duplicar.
  var filaExistente = buscarFilaPorId(hoja, datos.id);
  if (filaExistente) {
    return { ok: true, codigo: String(hoja.getRange(filaExistente, 3).getValue()) };
  }

  var codigo = siguienteCodigo();

  // Fecha en hora de Bolivia (la del momento en que se guardó en el celular).
  var fecha = Utilities.formatDate(
    datos.fecha ? new Date(datos.fecha) : new Date(),
    ZONA_HORARIA, "yyyy-MM-dd HH:mm:ss");

  // Si la empresa viene vacía, se escribe "N.A." para que no queden huecos.
  var empresa = String(datos.empresa || "").trim();
  if (empresa === "") { empresa = "N.A."; }

  var fila = hoja.getLastRow() + 1;
  hoja.getRange(fila, 1, 1, 14).setValues([[
    String(datos.id),                       // A id
    fecha,                                  // B fecha
    codigo,                                 // C codigo (formato texto)
    protegerTexto(datos.nombre),            // D nombre
    protegerTexto(empresa),                 // E empresa ("N.A." si estaba vacía)
    String(datos.categoria || ""),          // F categoria
    String(datos.departamento || ""),       // G departamento
    protegerTexto(datos.direccion),         // H direccion
    String(datos.telefono || ""),           // I telefono (formato texto)
    lat,                                    // J latitud
    lng,                                    // K longitud
    Number(datos.precision) || "",          // L precision_m (vacío si vino de enlace)
    String(datos.origen || "GPS"),          // M origen_ubicacion (GPS / Enlace)
    protegerTexto(datos.observaciones)      // N observaciones
  ]]);

  // Enlace a Google Maps. Las coordenadas se convierten a TEXTO con String():
  // JavaScript siempre usa punto decimal, sin importar la configuración regional.
  // OJO: setFormula() SIEMPRE se escribe con comas (estilo inglés), aunque la hoja
  // esté en Bolivia con punto y coma; Sheets lo convierte solo al mostrarlo.
  var url = "https://www.google.com/maps?q=" + String(lat) + "," + String(lng);
  hoja.getRange(fila, 15).setFormula('=HYPERLINK("' + url + '","Ver en mapa")');

  SpreadsheetApp.flush(); // asegurar que se escribió antes de soltar el candado
  return { ok: true, codigo: codigo };
}

// Devuelve todos los clientes (los más nuevos primero) para el tablero.
function listarClientes() {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
  if (!hoja) {
    return { ok: false, mensaje: "No existe la hoja Clientes. Ejecuta configurar()." };
  }
  var ultima = hoja.getLastRow();
  if (ultima < 2) { return { ok: true, clientes: [] }; }

  var filas = hoja.getRange(2, 1, ultima - 1, 14).getValues();
  var clientes = [];
  for (var i = filas.length - 1; i >= 0; i--) {   // de abajo hacia arriba
    var f = filas[i];
    if (!f[0]) { continue; }                      // fila vacía
    clientes.push({
      id: String(f[0]),
      codigo: String(f[2]),
      nombre: String(f[3]),
      empresa: String(f[4]),
      categoria: String(f[5]),
      departamento: String(f[6]),
      telefono: String(f[8]),
      observaciones: String(f[13])
    });
  }
  return { ok: true, clientes: clientes };
}

// Cambia el comentario (columna "observaciones") de un cliente.
function editarComentario(datos) {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(NOMBRE_HOJA);
  var fila = buscarFilaPorId(hoja, datos.id);
  if (!fila) {
    return { ok: false, mensaje: "No se encontró el cliente en la hoja." };
  }
  hoja.getRange(fila, 14).setValue(protegerTexto(datos.observaciones));
  SpreadsheetApp.flush();
  return { ok: true };
}

// Busca en la columna A el id y devuelve su número de fila (0 si no existe).
function buscarFilaPorId(hoja, id) {
  var celda = hoja.getRange("A:A").createTextFinder(String(id)).matchEntireCell(true).findNext();
  return (celda && celda.getRow() > 1) ? celda.getRow() : 0;
}


// =====================================================================
//  MENSAJES PLANTILLA  (pestaña "Plantillas": id | titulo | mensaje)
// =====================================================================

function obtenerHojaPlantillas() {
  var libro = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = libro.getSheetByName(HOJA_PLANTILLAS);
  if (!hoja) {
    hoja = libro.insertSheet(HOJA_PLANTILLAS);
    hoja.getRange(1, 1, 1, 3).setValues([["id", "titulo", "mensaje"]]).setFontWeight("bold");
    hoja.getRange("A:C").setNumberFormat("@"); // todo como texto
    hoja.setFrozenRows(1);
  }
  return hoja;
}

function listarPlantillas() {
  var hoja = obtenerHojaPlantillas();
  var ultima = hoja.getLastRow();
  if (ultima < 2) { return { ok: true, plantillas: [] }; }

  var filas = hoja.getRange(2, 1, ultima - 1, 3).getValues();
  var plantillas = [];
  for (var i = 0; i < filas.length; i++) {
    if (!filas[i][0]) { continue; }
    plantillas.push({ id: String(filas[i][0]), titulo: String(filas[i][1]), mensaje: String(filas[i][2]) });
  }
  return { ok: true, plantillas: plantillas };
}

// Crea una plantilla nueva, o cambia una existente si viene "idPlantilla".
function guardarPlantilla(datos) {
  var titulo = String(datos.titulo || "").trim();
  var mensaje = String(datos.mensaje || "").trim();
  if (!titulo || !mensaje) {
    return { ok: false, mensaje: "Faltan el título o el mensaje." };
  }
  if (titulo.length > 40 || mensaje.length > 1500) {
    return { ok: false, mensaje: "Título (máx. 40) o mensaje (máx. 1500) demasiado largo." };
  }

  var hoja = obtenerHojaPlantillas();
  var fila = datos.idPlantilla ? buscarFilaPorId(hoja, datos.idPlantilla) : 0;

  if (fila) {
    hoja.getRange(fila, 2, 1, 2).setValues([[titulo, mensaje]]);       // editar
  } else {
    hoja.appendRow([Utilities.getUuid(), titulo, mensaje]);            // crear
  }
  SpreadsheetApp.flush();
  return { ok: true };
}

function borrarPlantilla(datos) {
  var hoja = obtenerHojaPlantillas();
  var fila = buscarFilaPorId(hoja, datos.idPlantilla);
  if (!fila) { return { ok: false, mensaje: "No se encontró el mensaje." }; }
  hoja.deleteRow(fila);
  return { ok: true };
}


// =====================================================================
//  OTRAS FUNCIONES
// =====================================================================

// Abre un enlace corto de Google Maps y devuelve el enlace largo al que lleva.
// Un enlace corto (maps.app.goo.gl/...) solo "redirige": hay que seguir la redirección
// para ver las coordenadas. Se hace aquí porque el navegador del celular no puede.
function resolverEnlace(enlace) {
  // Seguridad: solo se abren enlaces cortos de Google Maps (no cualquier dirección).
  if (!/^https:\/\/(maps\.app\.goo\.gl|goo\.gl\/maps)\//i.test(enlace)) {
    return { ok: false, mensaje: "Solo se aceptan enlaces cortos de Google Maps." };
  }

  try {
    var url = enlace;

    // Seguimos la redirección a mano, máximo 5 saltos.
    for (var i = 0; i < 5; i++) {
      var respuesta = UrlFetchApp.fetch(url, { followRedirects: false, muteHttpExceptions: true });
      var codigoHttp = respuesta.getResponseCode();
      var cabeceras = respuesta.getHeaders();
      var destino = cabeceras["Location"] || cabeceras["location"];

      if (codigoHttp >= 300 && codigoHttp < 400 && destino) {
        if (destino.charAt(0) === "/") { destino = "https://www.google.com" + destino; }
        url = destino;
      } else {
        break; // ya no hay más redirecciones
      }
    }

    // Si el enlace largo no trae coordenadas, las buscamos dentro de la página.
    var texto = "";
    if (!/@-?\d|!3d-?\d|[?&](q|ll|query)=-?\d/.test(decodeURIComponent(url))) {
      var pagina = UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText();
      var m = pagina.match(/center=(-?\d+\.\d+)(?:%2C|,)(-?\d+\.\d+)/) ||
              pagina.match(/@(-?\d+\.\d+),(-?\d+\.\d+)/);
      if (m) { texto = m[1] + "," + m[2]; }
    }

    return { ok: true, url: url, texto: texto };

  } catch (error) {
    return { ok: false, mensaje: String(error) };
  }
}

// Entrega el siguiente código. El último número usado se guarda en las
// "propiedades del script" (una memoria pequeña del proyecto), así un código
// nunca se repite, ni siquiera si borras filas de la hoja.
// Solo se llama dentro de registrarCliente, que ya tiene el candado puesto.
function siguienteCodigo() {
  var propiedades = PropertiesService.getScriptProperties();
  var numero = Number(propiedades.getProperty("ultimoNumero") || 0) + 1;
  propiedades.setProperty("ultimoNumero", String(numero));

  var texto = String(numero);
  while (texto.length < 4) { texto = "0" + texto; } // 7 → "0007"
  return "CLI-" + texto;
}

// OPCIONAL: ejecútala a mano SOLO si terminaste las pruebas, borraste las filas
// de prueba y quieres que los códigos vuelvan a empezar en CLI-0001.
function reiniciarContador() {
  PropertiesService.getScriptProperties().setProperty("ultimoNumero", "0");
}

// Si un texto empieza con = + - @, Sheets lo tomaría como fórmula y daría error
// (por ejemplo "+59171234567"). Anteponer un apóstrofo lo evita.
// Se usa en las columnas de formato normal; Código y Teléfono ya están en formato
// texto, y ahí el apóstrofo se vería literalmente, por eso no se les aplica.
function protegerTexto(valor) {
  var texto = String(valor || "");
  if (/^[=+\-@]/.test(texto)) {
    return "'" + texto;
  }
  return texto;
}

// Devuelve una respuesta JSON a la app.
function responder(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}
