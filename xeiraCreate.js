/**
 * Este fichero se encarga de la creación de copias de PAG_PLANTILLA y de las PLANTILLAS DE LOS PTUS dentro del árbol de directorios de cada año.
 * Cada copia de PLANTILLAS DE PTUs se almacena en el Google Sheets TABLA_IDS para que el Script vinculado al PAG de cada año pueda buscar el id de los
 * PTUs de su año. 
 * Para cada copia que se hace, sea de PAG o PTU, se actualiza su portada, cabecera y calendarios.
 */
//Creacion de carpetas dentro de XEIRA
const carpetasInicio = ["1. LOBECOS", "2. RANGERS", "3. PIONEIROS", "4. ROTAS"];
//ID de carpeta con plantillas de PAG y PTUs
const idCarpetaPlantillas = "1e2K7WsX2bBbPUkjj-11Z7NFL1vO4hI3E";
//ID de tabla con datos de elementos importantes
const idTabla = "1iQ7gia_kCAz7Eyl50oBLn-GnTcDCtygMw_AF0mncMF8";


/**
 * Función pensada para ejecutarse a diario mediante un activador (trigger) de tiempo.
 * Comprueba la fecha actual y, cuando coincide con el día 1 de junio
 * lanza {@link novaXeira}, que arranca la creación del sistema de directorios de la xeira siguiente.
 *
 * @returns {void}
 */
function checkTrigger() {
  const hoy = new Date();
  const mes = hoy.getMonth();
  const dia = hoy.getDate(); 
  if (mes === 5 && dia === 1) {
    novaXeira();
  }
}

/**
 * Crea el árbol de directorios de una nueva xeira en la raíz de Drive:
 * - Carpeta `XEIRA AAAA-BBBB`.
 * - Dentro, carpeta `PROGRAMACIONES AAAA-BBBB` con copias actualizadas de las plantillas de PAG y PTUs.
 * - Dentro de la xeira, el resto de carpetas definidas en {@link carpetasInicio}.
 *
 * Es idempotente: si alguna carpeta ya existe, no se vuelve a crear.
 * El año de inicio de la xeira se toma del año de la fecha actual.
 *
 * @returns {void}
 */
function novaXeira() {

  //Obtengo fecha para crear directorio con nombre de xeira
  const fecha = new Date();
  let anio = fecha.getFullYear();
  //Nombre de carpeta de nueva XEIRA
  let xeiraName = "XEIRA " + anio + "-" + (anio + 1);
  let xeiraID;

  xeiraID = existeCarpeta(xeiraName, DriveApp.getRootFolder().getId());

  //Si no existe carpeta de XEIRA
  if (!xeiraID) {
    //Creo carpeta para XEIRA
    let xeira = DriveApp.createFolder(xeiraName);
    xeiraID = xeira.getId();
    Logger.log("Creada carpeta " + xeira.getName());
  }

  //Nombre de carpeta PROGRAMACIONES contenida en XEIRA
  let programacionesName = "PROGRAMACIONES " + anio + "-" + (anio + 1);
  let programacionesID;

  programacionesID = existeCarpeta(programacionesName, xeiraID);

  //Si no existe carpeta de PROGRAMACIONES
  if (!programacionesID) {
    //Creo carpeta para PROGRAMACIONES
    let programaciones = DriveApp.getFolderById(xeiraID).createFolder(programacionesName);
    programacionesID = programaciones.getId();
    Logger.log("Creada carpeta " + programaciones.getName() + " en " + DriveApp.getFolderById(xeiraID).getName());
  }

  //Hago una copia de las plantillas de programaciones en la carpeta PROGRAMACIONES
  copiarPlantillas(DriveApp.getFolderById(programacionesID), anio);

  //Creo el resto de carpetas indicadas en el array carpetasInicio
  for (let i = 0; i < carpetasInicio.length; i++) {
    if (!existeCarpeta(carpetasInicio[i], xeiraID)) {
      DriveApp.getFolderById(xeiraID).createFolder(carpetasInicio[i]);
    }
  }
}

/**
 * Comprueba si dentro de una carpeta existe una subcarpeta directa con un nombre concreto.
 * La búsqueda no es recursiva y compara el nombre de forma exacta (sensible a mayúsculas).
 *
 * @param {string} name - Nombre de la subcarpeta que se busca.
 * @param {string} carpetaID - ID de la carpeta en la que se busca.
 * @returns {string} ID de la subcarpeta si existe; cadena vacía (`""`, valor falsy) si no existe.
 */
function existeCarpeta(name, carpetaID) {
  //Compruebo que no exista ya un directorio para esa xeira
  let carpetaRaiz = DriveApp.getFolderById(carpetaID);
  let carpetas = carpetaRaiz.getFolders();
  if (!carpetas.hasNext()) {
    //No hay subcarpetas en carpetaRaiz
    return "";
  } else {
    //Si sí que hay subcarpetas en dentro de carpetaRaiz, busco a ver si ya existe una con nombre xeiraName
    let currentXeira;
    while (carpetas.hasNext()) {
      currentXeira = carpetas.next();
      if (currentXeira.getName() === name) {
        Logger.log("La carpeta " + name + " ya existe");
        //Devuelvo ID de la carpeta XEIRA (true)
        return currentXeira.getId();
      }
    }
  }
  //Devuelvo String vacío (false)
  return "";
}

/**
 * Copia todas las plantillas de la carpeta de plantillas ({@link idCarpetaPlantillas}) a la carpeta destino,
 * actualizando cada copia para la xeira indicada (ver {@link copiarYActualizarPlantilla}).
 * Para las plantillas de PTU (cuyo nombre contiene "PTU" en las posiciones 2-5) registra además
 * su ID en la tabla de IDs con el nombre `AABB_T_PTU` (p. ej. `2627_1_PTU`), de modo que el script
 * vinculado al PAG pueda localizarlos después.
 * Si la carpeta de plantillas está vacía, escribe un error en el log y termina.
 *
 * @param {GoogleAppsScript.Drive.Folder} destino - Carpeta donde se guardarán las copias.
 * @param {number} anio - Año de inicio de la xeira (p. ej. 2026 para la xeira 2026-2027).
 * @returns {void}
 */
function copiarPlantillas(destino, anio) {
  //Para cada plantilla dentro de la carpeta PLANTILLAS la copio en la carpeta DESTINO y añado nombre e ID en TABLA
  let documentos = DriveApp.getFolderById(idCarpetaPlantillas).getFiles();

  if (!documentos.hasNext()) {
    //Alguien me borró las plantillas...
    Logger.log("ERROR: no hay plantillas en la carpeta " + DriveApp.getFolderById(idCarpetaPlantillas).getName());
    return;

  } else {

    while (documentos.hasNext()) {

      //Leo todas las plantillas
      let plantilla = documentos.next();
      let nombrePlantilla = plantilla.getName();

      //Para cada uno creo una copia, la actualizo y la muevo a DESTINO
      let copiaPlantilla = copiarYActualizarPlantilla(plantilla.getId(), anio, destino);

      //Inserto la plantilla en la TABLA
      Logger.log("Copiada plantilla " + nombrePlantilla + " en " + destino.getName() + " con nombre " + copiaPlantilla.getName());

      //Insertar datos en TABLA con el código del nombre XXYY_T_PTU
      if (plantilla.getName().toString().substring(2, 5) == "PTU") {
        let name = anio.toString().substring(2) + (anio + 1).toString().substring(2) + "_" + plantilla.getName().toString().substring(0, 5);
        insertarElementoEnTabla(name, copiaPlantilla.getId());
      }
    }
  }
}

/**
 * Inserta una fila `[nombre, id]` al final de la hoja "progs" de la tabla de IDs, solo si
 * no existe ya un elemento con ese nombre (evita duplicados).
 *
 * @param {string} nombre - Nombre clave del elemento (p. ej. `2627_1_PTU`).
 * @param {string} id - ID del documento de Drive asociado.
 * @returns {void}
 */
function insertarElementoEnTabla(nombre, id) {
  let tabla = SpreadsheetApp.openById(idTabla);
  //Abro su única página "progs"
  let hoja = tabla.getSheetByName("progs");

  let elementoId = getIdElementoTabla(nombre);

  if (!elementoId) {
    hoja.appendRow([nombre, id]);
    Logger.log("Insertada linea con Nombre " + nombre + ", id " + id);
  } else {
    Logger.log("El elemento " + nombre + " con id " + elementoId + " ya existe en la tabla");
  }

}

/**
 * Busca en la tabla de IDs el identificador asociado a un nombre.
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
  for (let i = 0; i < datosTabla.length; i++) {
    if (datosTabla[i][0] == nombre) {
      return datosTabla[i][1];
    }
  }
  return "";
}

/**
 * Crea una copia de una plantilla (PAG o PTU) en la carpeta destino y la actualiza
 * (título, cabecera y calendarios) para la xeira indicada.
 * - Si el nombre de la plantilla empieza por "PAG": la copia se llama `PAG ALH AAAA-BBBB`.
 * - En otro caso se trata de un PTU: el primer carácter del nombre es el trimestre y la copia
 *   se llama `PTU-Tº Trim ALH AAAA-BBBB`.
 *
 * @param {string} idDocumento - ID de la plantilla original.
 * @param {number} anio - Año de inicio de la xeira.
 * @param {GoogleAppsScript.Drive.Folder} destino - Carpeta donde se guarda la copia.
 * @returns {GoogleAppsScript.Drive.File} Archivo de Drive de la copia ya creada y modificada.
 */
function copiarYActualizarPlantilla(idDocumento, anio, destino) {
  let doc = DriveApp.getFileById(idDocumento);
  let idCopiaPlantilla;


  if (doc.getName().substring(0, 3) == "PAG") {
    //Creo una copia del doc en DESTINO con nombre PAG ALH XXXX-XXXX
    idCopiaPlantilla = doc.makeCopy("PAG ALH " + anio + "-" + (anio + 1), destino).getId();
    actualizarPAG(idCopiaPlantilla, anio);
  } else {
    //Creo una copia del doc en DESTINO con nombre PTU-Tº Trim ALH XXXX-YYYY
    let trimestre = Number(doc.getName().charAt(0));
    idCopiaPlantilla = doc.makeCopy("PTU-" + trimestre + "º Trim ALH " + anio + "-" + (anio + 1), destino).getId();
    actualizarPTU(idCopiaPlantilla, trimestre, anio);
  }

  //Devuelvo el documento almacenado en DESTINO y modificado
  return DriveApp.getFileById(idCopiaPlantilla);
}

/**
 * Calcula todos los sábados de una xeira (desde el 1 de septiembre de `anio` hasta agosto de `anio + 1`)
 * agrupados por mes. La posición 0 de la matriz corresponde a septiembre y la 11 a agosto.
 *
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {string[][]} Matriz de 12 filas (una por mes); cada fila contiene los días del mes
 *   que son sábado con formato `"dd"` (p. ej. `["06", "13", "20", "27"]`).
 */
function calcularSabados(anio) {
  //Comenzamos a buscar sábados de la xeira a partir del 1 de septiembre (meses comienzan en 0)
  let fecha = new Date(anio, 8);
  let sabados = [[], [], [], [], [], [], [], [], [], [], [], [],];

  //Busco primer sábado desde el 1 de septiembre
  while (fecha.getDay() !== 6) {
    fecha.setDate(fecha.getDate() + 1);
  }

  let i = -1;
  let prevMonth = -1;
  //Mientras no llegue a septiembre del año siguiente
  while (fecha.getMonth() !== 8 || fecha.getFullYear() !== (anio + 1)) {
    //Cada vez que cambie de mes cambio de fila en la matriz
    let currMonth = Utilities.formatDate(fecha, Session.getScriptTimeZone(), "MM");
    if (currMonth != prevMonth) {
      prevMonth = currMonth;
      i++;
    }
    //Para cada sabado del mes inserto una columna en la fila sabados[i]
    let day = Utilities.formatDate(fecha, Session.getScriptTimeZone(), "dd");
    sabados[i].push(day);

    //Siguiente semana
    fecha.setDate(fecha.getDate() + 7);
  }

  return sabados;
}

//==================================================================================
//                                  CÓDIGO PAG
//==================================================================================

const TABLA_PAG = 0;
const TABLA_RESPONS = 1;
const TABLA_PAU_LOBECOS = 3;
const TABLA_PAU_RANGERS = 5;
const TABLA_PAU_PIONEROS = 7;
const TABLA_PAU_RUTAS = 9;
let tablasDocPAG = [TABLA_PAG, TABLA_PAU_LOBECOS, TABLA_PAU_RANGERS, TABLA_PAU_PIONEROS, TABLA_PAU_RUTAS];

/**
 * Actualiza una copia recién creada de la plantilla del PAG para una xeira concreta:
 * 1. Añade el texto `AAAA-BBBB` (en rojo) a los párrafos que mencionan "xeira"
 *    (se omite el segundo párrafo encontrado, que pertenece a un índice).
 * 2. Añade la cabecera del documento ({@link headerPAG}).
 * 3. Genera las filas de los calendarios de sábados ({@link tablasPAGCreate}).
 * Al final guarda y cierra el documento.
 *
 * @param {string} idCopiaPlantilla - ID del documento PAG copiado.
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {void}
 */
function actualizarPAG(idCopiaPlantilla, anio) {
  let nuevoPAG = DocumentApp.openById(idCopiaPlantilla);
  let body = nuevoPAG.getBody();

  //Actualiza todos los párrafos en los que se menciona algo de las xeiras
  let xeirasAActualizar = findParagraph(idCopiaPlantilla, "xeira");
  for (let i = 0; i < xeirasAActualizar.length; i++) {
    //Esto es una ñapa para corregir un error: el segundo elemento almacenado en este array pertenece a un índice. Si se le añade 
    //el numero de la xeira XXXX-YYYY queda feo, no se coloca donde debería. Si se te ocurre una forma mejor de solucionarlo mandale, sin miedo
    if (i != 1) {
      let heading = body.getParagraphs()[xeirasAActualizar[i]].appendText(" " + anio + "-" + (anio + 1));
      heading.setForegroundColor("#ff0000");
    }
  };

  //Actualiza encabezado
  headerPAG(idCopiaPlantilla, anio);

  //Crea calendarios acorde con el año de la xeira
  tablasPAGCreate(idCopiaPlantilla, anio);

  nuevoPAG.saveAndClose();
}

/**
 * Rellena los calendarios del PAG (tabla general y tablas de PAU de cada rama, según {@link tablasDocPAG})
 * con los sábados de la xeira. Recorre cada tabla de abajo arriba; cada fila con la primera celda vacía
 * marca el inicio de un mes (también de abajo arriba), y se rellena con los sábados de ese mes duplicando
 * la fila de plantilla tantas veces como sábados haya.
 *
 * @param {string} idDoc - ID del documento PAG.
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {void}
 */
function tablasPAGCreate(idDoc, anio) {
  let tablas = DocumentApp.openById(idDoc).getBody().getTables();

  let sabados = calcularSabados(anio);

  for (let t = 0; t < tablasDocPAG.length; t++) {
    let tablaPAG = tablas[tablasDocPAG[t]];
    let numFila = tablaPAG.getNumRows() - 1;
    let mes = sabados.length - 1;

    while (numFila > 0) {

      if (tablaPAG.getRow(numFila).getCell(0).getText() == '') {
        let filaInicioMes = numFila;

        for (let i = 0; i < sabados[mes].length; i++) {
          let filaPlantilla = tablaPAG.getRow(filaInicioMes).copy();
          tablaPAG.getRow(filaInicioMes).getCell(0).setText(sabados[mes][i]);

          if (i != sabados[mes].length - 1) {
            tablaPAG.insertTableRow(++filaInicioMes, filaPlantilla);
          }
        }
        mes--;
      }
      numFila--;
    }
  }

}

/**
 * Busca los párrafos del cuerpo de un documento cuyo texto contiene una cadena
 * (sin distinguir mayúsculas de minúsculas).
 *
 * @param {string} idDoc - ID del documento donde buscar.
 * @param {string} name - Texto a buscar dentro de los párrafos.
 * @returns {number[]} Índices (dentro de `body.getParagraphs()`) de los párrafos que contienen el texto.
 */
function findParagraph(idDoc, name) {
  let paragrphs = DocumentApp.openById(idDoc).getBody().getParagraphs();
  let occurrences = [];
  for (let i = 0; i < paragrphs.length; i++) {
    if (paragrphs[i].getText().toLowerCase().includes(name.toLowerCase())) {
      occurrences.push(i);
    }
  }
  return occurrences;
}

/**
 * Añade a la cabecera del PAG un párrafo alineado a la derecha con el texto
 * "P.A.G Grupo Scout Alhoia Xeira AAAA-BBBB", en negrita y alternando gris (#666666) y rojo (#ff0000).
 *
 * @param {string} idDoc - ID del documento PAG.
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {void}
 */
function headerPAG(idDoc, anio) {
  let nuevoPAG = DocumentApp.openById(idDoc);

  let header = nuevoPAG.getHeader();
  //Crear nuevo párrafo alineado a la derecha
  let parrafoHeader = header.appendParagraph("");
  parrafoHeader.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);

  let programacion = parrafoHeader.appendText("P.A.G ");
  programacion.setBold(true);
  programacion.setForegroundColor("#666666"); //gris

  let nombreGrupo = parrafoHeader.appendText("Grupo Scout Alhoia ");
  nombreGrupo.setBold(true);
  nombreGrupo.setForegroundColor("#ff0000"); //rojo

  let xeira = parrafoHeader.appendText("Xeira ");
  xeira.setBold(true);
  xeira.setForegroundColor("#666666"); //gris

  let anios = parrafoHeader.appendText(anio + "-" + (anio + 1));
  anios.setBold(true);
  anios.setForegroundColor("#ff0000"); //rojo
}

//==================================================================================
//                                  CÓDIGO PTUs
//==================================================================================

const TABLA_PTU_LOBECOS = 1;
const TABLA_PTU_RANGERS = 3;
const TABLA_PTU_PIONEROS = 5;
const TABLA_PTU_RUTAS = 7;
let tablasDocPTU = [TABLA_PTU_LOBECOS, TABLA_PTU_RANGERS, TABLA_PTU_PIONEROS, TABLA_PTU_RUTAS];

/**
 * Actualiza una copia recién creada de una plantilla de PTU para una xeira y trimestre concretos:
 * 1. Añade el texto `AAAA-BBBB` (en rojo) al subtítulo (tercer párrafo del cuerpo).
 * 2. Añade la cabecera del documento ({@link headerPTU}).
 * 3. Genera los calendarios de sábados del trimestre ({@link tablasPTUCreate}).
 * Al final guarda y cierra el documento.
 *
 * @param {string} idCopiaPlantilla - ID del documento PTU copiado.
 * @param {number} trimestre - Número de trimestre (1, 2 o 3).
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {void}
 */
function actualizarPTU(idCopiaPlantilla, trimestre, anio) {
  let nuevoPTU = DocumentApp.openById(idCopiaPlantilla);
  let body = nuevoPTU.getBody();

  //Actualiza año del título
  let heading = body.getParagraphs()[2];
  let subtitulo = heading.appendText(" " + anio + "-" + (anio + 1));
  subtitulo.setForegroundColor("#ff0000");

  //Actualiza encabezado
  headerPTU(idCopiaPlantilla, trimestre, anio);

  //Crea calendarios para cada trimestre acorde con el año de la xeira
  tablasPTUCreate(idCopiaPlantilla, trimestre, anio);

  nuevoPTU.saveAndClose();
}

/**
 * Rellena los calendarios de un PTU (una tabla por rama, según {@link tablasDocPTU}) con los sábados
 * de los meses que corresponden al trimestre:
 * - Trimestre 1: septiembre-diciembre.
 * - Trimestre 2: enero-marzo.
 * - Trimestre 3: abril-junio.
 * Funciona igual que {@link tablasPAGCreate}: recorre las tablas de abajo arriba y duplica la fila de
 * plantilla de cada mes tantas veces como sábados tenga.
 *
 * @param {string} idDoc - ID del documento PTU.
 * @param {number|string} trimestre - Número de trimestre (1, 2 o 3).
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {void}
 */
function tablasPTUCreate(idDoc, trimestre, anio) {
  let tablas = DocumentApp.openById(idDoc).getBody().getTables();

  let sabados = calcularSabados(anio);
  let sabadosTrim;
  //dependiendo del trimestre me quedo solo con los sabados de unos meses u otros
  //Trimestre 1: sept-dic (0-3), 2: ene-mar (4-6), 3: abr-jun (7-9)
  const rangosTrim = { 1: [0, 4], 2: [4, 7], 3: [7, 10] };
  const rango = rangosTrim[Number(trimestre)];
  if (rango) {
    sabados = sabados.slice(rango[0], rango[1]);
  }

  for (let t = 0; t < tablasDocPTU.length; t++) {
    let tablaPAG = tablas[tablasDocPTU[t]];
    let numFila = tablaPAG.getNumRows() - 1;
    let mes = sabados.length - 1;

    while (numFila > 0) {

      if (tablaPAG.getRow(numFila).getCell(0).getText() == '') {
        let filaInicioMes = numFila;

        for (let i = 0; i < sabados[mes].length; i++) {
          let filaPlantilla = tablaPAG.getRow(filaInicioMes).copy();
          tablaPAG.getRow(filaInicioMes).getCell(0).setText(sabados[mes][i]);

          if (i != sabados[mes].length - 1) {
            tablaPAG.insertTableRow(++filaInicioMes, filaPlantilla);
          }
        }
        mes--;
      }
      numFila--;
    }
  }
}

/**
 * Añade a la cabecera del PTU un párrafo alineado a la derecha con el texto
 * "P.T.U.s Grupo Scout Alhoia - Tº Trimestre - Xeira AAAA-BBBB", en negrita y alternando
 * gris (#666666) y rojo (#ff0000).
 *
 * @param {string} idDoc - ID del documento PTU.
 * @param {number} trimestre - Número de trimestre (1, 2 o 3).
 * @param {number} anio - Año de inicio de la xeira.
 * @returns {void}
 */
function headerPTU(idDoc, trimestre, anio) {
  let nuevoPTU = DocumentApp.openById(idDoc);
  let header = nuevoPTU.getHeader();

  //Crear nuevo párrafo alineado a la derecha
  let parrafoHeader = header.appendParagraph("");
  parrafoHeader.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);

  let programacion = parrafoHeader.appendText("P.T.U.s ");
  programacion.setBold(true);
  programacion.setForegroundColor("#666666"); //gris

  let nombreGrupo = parrafoHeader.appendText("Grupo Scout Alhoia ");
  nombreGrupo.setBold(true);
  nombreGrupo.setForegroundColor("#ff0000"); //rojo

  let guion = parrafoHeader.appendText("- ");
  guion.setBold(true);
  guion.setForegroundColor("#666666"); //gris

  let trim = parrafoHeader.appendText(trimestre + "º ");
  trim.setBold(true);
  trim.setForegroundColor("#ff0000"); //rojo

  let xeira = parrafoHeader.appendText("Trimestre - Xeira ");
  xeira.setBold(true);
  xeira.setForegroundColor("#666666"); //gris

  let anios = parrafoHeader.appendText(anio + "-" + (anio + 1));
  anios.setBold(true);
  anios.setForegroundColor("#ff0000"); //rojo
}