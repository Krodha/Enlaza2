const idTabla = "1iQ7gia_kCAz7Eyl50oBLn-GnTcDCtygMw_AF0mncMF8";
const idDocum = "1HKstqY5gNOKyQwyjwHMZV4Z0H8yJfHjZSmsMwppdlYs";
const anioDoc = Number(DocumentApp.getActiveDocument().getName().substring(8, 12));

const TABLA_PAG = 0;
const TABLA_RESPONS = 1;
const TABLA_PAU_LOBECOS = 3;
const TABLA_PAU_RANGERS = 5;
const TABLA_PAU_PIONEROS = 7;
const TABLA_PAU_RUTAS = 9;
let tablasDocPAG = [TABLA_PAG, TABLA_PAU_LOBECOS, TABLA_PAU_RANGERS, TABLA_PAU_PIONEROS, TABLA_PAU_RUTAS];

const TABLA_PTU_LOBECOS = 1;
const TABLA_PTU_RANGERS = 3;
const TABLA_PTU_PIONEROS = 5;
const TABLA_PTU_RUTAS = 7;
let tablasDocPTU = [TABLA_PTU_LOBECOS, TABLA_PTU_RANGERS, TABLA_PTU_PIONEROS, TABLA_PTU_RUTAS];



/**
 * Activador simple que se ejecuta al abrir el documento. Crea el menú "Enlaza2" en la interfaz
 * de Google Docs con las opciones para sincronizar los PAUs con el PAG, sincronizar los PTUs
 * con los PAUs y abrir el tutorial y la documentación.
 *
 * @returns {void}
 */
function onOpen() {
  DocumentApp.getUi().createMenu("Enlaza2")
    .addItem("Sincronizar PAUs con PAG", "sincronizarPAU")
    .addItem("Sincronizar con PTUs con PAUs", "sincronizarPTU")
    .addItem("Abrir Tutorial y Documentación", "openDocs")
    .addToUi();
}

/**
 * Busca en la tabla de IDs (hoja de cálculo {@link idTabla}) el identificador asociado a un nombre.
 * Recorre los datos de la hoja, donde la columna 0 es el nombre y la columna 1 el ID.
 *
 * @param {string} nombre - Nombre del elemento a buscar (p. ej. `2627_1_PTU`).
 * @returns {string} ID del documento si se encuentra; cadena vacía (`""`) si no.
 */
function getIdElementoTabla(nombre) {
  let tabla = SpreadsheetApp.openById(idTabla);

  let datosTabla = tabla.getDataRange().getValues();

  /*
  datosTabla[x][0] -> Nombre
  datosTabla[x][1] -> Id
  */
  for (i = 0; i < datosTabla.length; i++) {
    if (datosTabla[i][0] == nombre) {
      return datosTabla[i][1];
    }
  }
  return "";
}

/**
 * Copia las actividades escritas en la tabla general del PAG (columna 1 de las filas cuya primera
 * celda empieza por un dígito, es decir, las filas con fecha) a las tablas de PAU de cada rama
 * (Lobecos, Rangers, Pioneros y Rutas) del mismo documento, en la misma fila.
 * Las filas sin actividad se ignoran, por lo que no sobrescriben el contenido existente en los PAUs.
 * Se ejecuta desde el menú "Enlaza2" del documento activo.
 *
 * @returns {void}
 */
function sincronizarPAU() {
  let tablasPAG = DocumentApp.getActiveDocument().getBody().getTables();
  let tablaPAG = tablasPAG[TABLA_PAG];
  for (let filas = 0; filas < tablaPAG.getNumRows(); filas++) {
    if (/^\d/.test(tablaPAG.getRow(filas).getCell(0).getText())) {
      let actividad = tablaPAG.getRow(filas).getCell(1).getText();
      if (actividad != "") {
        //Inserto lo escrito en la fila numero 'fila' de TABLA_PAG en las tablas almacenadas en tablasDocPAG (TABLA_PAU_LOBECOS, TABLA_PAU_RANGERS, TABLA_PAU_PIONEROS, TABLA_PAU_RUTAS)
        for (let table = 1; table < tablasDocPAG.length; table++) {
          tablasPAG[tablasDocPAG[table]].getRow(filas).getCell(1).setText(actividad);
        }
      }
    }
  }
}

/**
 * Copia las actividades de las tablas de PAU de cada rama (documento activo) a los tres documentos de PTU
 * de la misma xeira. La xeira se deduce del nombre del documento activo ({@link anioDoc}) y los IDs de los
 * PTUs se obtienen de la tabla de IDs con {@link getIdElementoTabla} (nombres `AABB_1_PTU`, `AABB_2_PTU`
 * y `AABB_3_PTU`).
 *
 * Para cada rama y cada fila con fecha y actividad no vacía, la fila se envía al PTU del trimestre
 * correspondiente según su posición: las primeras filas al trimestre 1, las siguientes al 2 y las últimas
 * al 3, calculado a partir del número de filas de la tabla de Lobecos de cada PTU. Se ejecuta desde el
 * menú "Enlaza2".
 *
 * @returns {void}
 */
function sincronizarPTU() {
  //xeiraPtus es, por ejemplo 2627_
  let xeiraPtus = anioDoc.toString().substring(2) + (anioDoc + 1).toString().substring(2) + "_";
  //2627_1_PTU
  const ptu1 = DocumentApp.openById(getIdElementoTabla(xeiraPtus + "1_PTU"));
  //2627_1_PTU
  const ptu2 = DocumentApp.openById(getIdElementoTabla(xeiraPtus + "2_PTU"));
  //2627_1_PTU
  const ptu3 = DocumentApp.openById(getIdElementoTabla(xeiraPtus + "3_PTU"));

  const trim1Length = ptu1.getBody().getTables()[TABLA_PTU_LOBECOS].getNumRows();
  const trim2Length = ptu2.getBody().getTables()[TABLA_PTU_LOBECOS].getNumRows() + trim1Length;
  const trim3Length = ptu3.getBody().getTables()[TABLA_PTU_LOBECOS].getNumRows() + trim2Length;

  let tablasPAG = DocumentApp.getActiveDocument().getBody().getTables();

  //Por cada rama recorro su PAU y por cada PAU recorro sus filas. En funcion del numero de fila los datos se envían a un documento de PTU u otro
  for (let rama = 0; rama < 4; rama++) {
    //Cojo la tabla del PAU
    let tablaPAU = tablasPAG[tablasDocPAG[rama + 1]];
    //Cojo la tabla de la rama dentro del Trimestre 1
    let tablaTrim1 = ptu1.getBody().getTables()[tablasDocPTU[rama]];
    //Cojo la tabla de la rama dentro del Trimestre 2
    let tablaTrim2 = ptu2.getBody().getTables()[tablasDocPTU[rama]];
    //Cojo la tabla de la rama dentro del Trimestre 3
    let tablaTrim3 = ptu3.getBody().getTables()[tablasDocPTU[rama]];

    for (let fila = 0; fila < tablasPAG[tablasDocPAG[rama + 1]].getNumRows(); fila++) {
      if (/^\d/.test(tablaPAU.getRow(fila).getCell(0).getText())) {
        let actividad = tablaPAU.getRow(fila).getCell(1).getText();
        if (actividad != "") {
          //Si la fila es menor que el tamaño total del PTU del trimestre 1...
          if (fila < trim1Length) {
            //Dentro de la tabla del trimestre 1 añado el valor de la fila del PAU en el PTU 1
            tablaTrim1.getRow(fila).getCell(1).setText(actividad);
          } else if (fila < trim2Length) { //Si la fila es mayor que la de trimestre 1 pero menor que la de trimestre 2...
            //Dentro de la tabla del trimestre 2 añado el valor de la fila del PAU en el PTU 2
            tablaTrim2.getRow(fila - trim1Length).getCell(1).setText(actividad);
          } else if (fila < trim3Length){ //Si la fila es mayor que la de trimestre 2...
            //Dentro de la tabla del trimestre 3 añado el valor de la fila del PAU en el PTU 3
            tablaTrim3.getRow(fila - trim2Length).getCell(1).setText(actividad);
          }
        }
      }
    }
  }
}


/**
 * Muestra un cuadro de diálogo modal con un enlace que abre, en otra pestaña, el documento de
 * tutorial y documentación ({@link idDocum}).
 *
 * @returns {void}
 */
function openDocs() {
  const docum = DriveApp.getFileById(idDocum);
  const url = docum.getUrl();

  const html = `
    <!DOCTYPE html>
    <html>
      <body style="font-family: Arial, sans-serif; padding: 16px;">
        <p>Pincha en 
          <a href="${url}" target="_blank" rel="noopener noreferrer">
            ${docum.getName()}
          </a>
           para abrir el tutorial en otra pestaña.
        </p>
      </body>
    </html>
  `;

  const output = HtmlService.createHtmlOutput(html).setWidth(320).setHeight(130);
  
  DocumentApp.getUi().showModalDialog(output, 'Abrir archivo');
}