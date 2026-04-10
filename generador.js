//===============================================================================
//                        CONFIGURACION TECNICA
//===============================================================================
const ID_MACHOTE = "";
const ID_BD = "";
const ID_CARPETA_SALIDA = "";

//===============================================================================

const documento = SpreadsheetApp.openById(ID_BD);
const hoja = documento.getSheetByName("Datos");

function onEdit(e) {
  if (!e) return;
  const rango = e.range;
  const hojaEditada = rango.getSheet();

  if (hojaEditada.getName() === "Datos" && rango.getA1Notation() === "A2" && e.value === "TRUE") {
    rango.setValue(false);
    
    // Mostramos un mensaje de carga al usuario
    documento.toast("Generando contrato, por favor espera...", "Procesando", 3);

    // B. OBTENEMOS LOS DATOS (Usamos getDisplayValues para conservar formato de fechas y moneda)
    const dataSheet = hoja.getRange("B1:Y2").getDisplayValues();
    const headers = dataSheet[0];
    const values = dataSheet[1];
    const data = {};

    headers.forEach((key, i) => {
      data[key] = values[i];
    });

    // C. EJECUTAMOS LA CREACIÓN Y LA EDICIÓN
    const idCopia = crearCopia(data);
    editarDocumento(idCopia, data);

    // D. Notificamos que terminó
    documento.toast("¡El contrato de " + data["NOMBRE"] + " se ha guardado en Drive!", "¡Éxito!", 5);
  }
}

// 2. FUNCIÓN PARA CREAR LA COPIA
function crearCopia(data) {
  const plantilla = DriveApp.getFileById(ID_MACHOTE);
  const carpetaDestino = DriveApp.getFolderById(ID_CARPETA_SALIDA);

  // Usamos la data que nos pasó onEdit
  const nombreNuevoArchivo = `Contrato con periodo de prueba - ${data["NOMBRE"]}`;
  const copia = plantilla.makeCopy(nombreNuevoArchivo, carpetaDestino);

  return copia.getId();
}

// 3. FUNCIÓN PARA EDITAR EL DOCUMENTO
function editarDocumento(idCopia, data) {
  // Abrimos el documento recién creado con su ID
  const doc = DocumentApp.openById(idCopia);
  const cuerpo = doc.getBody();

  // Recorremos todo nuestro objeto de datos
  for (const key in data) {
    // Construimos la llave tal cual está en el documento: {{CLAVE}}
    const llave = `{{${key}}}`;
    const valor = data[key];

    // Buscamos la llave en el texto y la reemplazamos por el valor
    cuerpo.replaceText(llave, valor);
  }

  // Guardamos y cerramos para aplicar los cambios en Google Drive
  doc.saveAndClose();
}
