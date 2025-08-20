
$ruta = "C:\\Users\\Usuario\\Desktop\\Generador automatico de lonas"
var csvFilePath = $ruta + "\\brutos\\medidas_csv\\AUTOMATIZACIÓN LONAS.csv";


var logFilePath = $ruta + "\\output\\logs\\log.txt";
// Verificar si el archivo de log existe, si no, crearlo
var logFile = new File(logFilePath);
if (!logFile.exists) {
    var logDir = new Folder(logFile.parent);
    if (!logDir.exists) logDir.create();
    logFile.open("w");
    logFile.close();
}

// Función para registrar mensajes en el archivo de log
function logMessage(message) {
    logFile.open("a");
    logFile.writeln(new Date().toLocaleString() + " - " + message);
    logFile.close();
}


// Función para leer el archivo CSV
function readCSV(filePath) {
    var file = new File(filePath);

    var data = [];
    if (file.exists) {
        file.open("r");
        while (!file.eof) {
            var line = file.readln();
            var fields = line.split(";");
            data.push(fields);
        }
        file.close();
    } else {
        logMessage("Archivo CSV no encontrado en la ruta especificada.");
        alert("Archivo CSV no encontrado en la ruta especificada.");
    }
    return data;
}

function listarCapas(doc) {
    if (!doc || !doc.layers) {
        logMessage("El documento no tiene capas o el objeto doc es inválido.");
        return;
    }


    var layers = doc.layers;

    for (var i = 0; i < layers.length; i++) {
        var layer = layers[i];

    }
}

function redondear(numero){
    numero = numero * 0.03528;  
    return Math.round(numero );

}


// Iniciar el registro de log
logMessage("----------Iniciando el procesamiento de archivos PDF...----------");

// Leer el archivo CSV
var csvData = readCSV(csvFilePath);

// Ruta del primer archivo PDF base
// var basePdfDir = "..\\brutos\\lonas_pdf";
var basePdfDir = "C:\\Users\\Usuario\\Desktop\\Generador automatica e lonas dinamicamente-v2\\brutos\\lonas_pdf";
var basePdfFile = new Folder(basePdfDir).getFiles("*.pdf");
var selectedPdfFiles = [];



if (!basePdfFile) {
    logMessage("No se encontró ningún archivo PDF en la ruta especificada.");
    alert("No se encontró ningún archivo PDF en la ruta especificada.");
} else {
    // Procesar cada fila en el archivo CSV (omitimos la primera fila de encabezado)
    for (var z = 1; z < csvData.length; z++) {
        var row = csvData[z];
        if (!row || typeof row.length !== 'number' || row.length < 3) {
            logMessage("Error: La fila " + (z + 1) + " no tiene suficientes columnas o no es un array.");
            alert("Error: La fila " + (z + 1) + " no tiene suficientes columnas o no es un array.");
            continue;
        }
        var pais = row[0];
        var altura_cm = parseFloat(row[1]);
        var ancho_cm = parseFloat(row[2]);

        for(var q = 0;q < basePdfFile.length; q++){
            var pdfFile = basePdfFile[q];
            // logMessage("Se va a procesar: " + pais + " con dimensiones " +  altura_cm  + "cm x " + ancho_cm + "cm");
            if(pdfFile.name.indexOf(pais+"_") !== -1){
               

                // logMessage("Procesando: " + pais + " con dimensiones " + altura_cm + "cm x " + ancho_cm+ "cm");

                var doc;
                if (pdfFile.exists) {
                    // Abrir el archivo PDF base
                    try {
                        doc = app.open(pdfFile);
        
                        var units = doc.rulerUnits;
        
        
                    } catch (e) {
                        logMessage("Error al abrir el archivo PDF base: " + e.message);
                        alert("Error al abrir el archivo PDF base: " + e.message);
                        continue;
                    }
                } else {
                    logMessage("Archivo PDF base no encontrado.");
                    alert("Archivo PDF base no encontrado.");
                    continue;
                }
        
                // Redimensionar mesa de trabajo
                try {
                    // Definimos el porcentaje de escalado
                    var scaleFactor = 0;
        
                    var posBajo1 = 0;
                    var posBajo2 = 0;
                    var posBajo3 = 0;
        
                    // Obtener el documento activo
                    var doc = app.activeDocument;
        
                    // Redimensionar cada mesa de trabajo simétricamente desde el centro
                    for (var i = 0; i < doc.artboards.length; i++) {
                        var artboard = doc.artboards[i];
        
                        // Obtener las coordenadas originales de la mesa de trabajo
                        var rect = artboard.artboardRect; // [izquierda, arriba, derecha, abajo]
        
                        var anchoOriginal = -1 * (rect[0] - rect[2]); 
                        var altoOriginal = -1 * (rect[3] - rect[1]);
        
                        anchoOriginal = redondear(anchoOriginal)
                        altoOriginal = redondear(altoOriginal);

                        scaleFactor = ancho_cm / (anchoOriginal);

                        scaleFactor100 = scaleFactor * 100;
        
                        scaleFactorHigh = altura_cm / (altoOriginal);

                        scaleFactorHigh100 = scaleFactorHigh * 100;

                        var newRect = [
                            rect[0] * scaleFactor, // Nueva izquierda  x1
                            rect[1] * scaleFactorHigh, // Nuevo arriba     y1
                            rect[2] * scaleFactor, // Nuevo derecha    x2
                            rect[3] * scaleFactorHigh// Nuevo abajo        y2
                        ];
        
                        var posicionArriba = rect[1] * scaleFactorHigh;
                        var posicionBajo = rect[3] * scaleFactorHigh;
                        var posicionIzquierda = rect[0] * scaleFactor;
                        var posicionDerecha = rect[2] * scaleFactor;

                        // logMessage("Posicion arriba "+ posicionArriba);
                        // logMessage("Posicion bajo " + posicionBajo);
                        // logMessage("Posicion izq " + posicionIzquierda);
                        // logMessage("POsi der " + posicionDerecha);

        
                        // // Asignar las nuevas coordenadas a la mesa de trabajo
                        artboard.artboardRect = newRect;

                        // logMessage("Mesa redimensionada...");
                    }
        
                    var error = "";
                    
                    // Redimensionar todos los objetos del documento desde su centro
                    for (var j = 0; j < doc.layers.length; j++) {
                        var item = doc.pageItems[j];
                        var group = doc.groupItems[j];
                        var capa = doc.layers[j];
        
                        if(capa.name == "FONDO"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                var item = capa.pageItems[i];
                                // logMessage("Fondo antes de resize: " + item.top);
                                item.resize(scaleFactor100, scaleFactorHigh100, true, true, false, false, 0); // Redimensiona desde el centro (0)
                                // logMessage("Fondo redimensionado: " + item.top);
                            }
                            // logMessage("Redimensionando objetos...");
                        }
        
                        if(capa.name == "CENTRO"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                var item = capa.pageItems[i];
                                //logMessage("Centro antes de resize: " + item.top);
                                item.resize(scaleFactor100, scaleFactor100, true, true, true, true, 0); // Redimensiona desde el centro (0)
                                //logMessage("Centro redimensionado: " + item.top);
                            }
                        }
        
                        if(capa.name == "ARRIBA 1"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                var item = capa.pageItems[i];
                                // logMessage("Arriba 1 antes de resize: " + item.top);
                                item.resize(scaleFactor100, scaleFactor100, true, true, true, true, 0);
                                item.top= posicionArriba;
                                // logMessage("item.top : " + item.top);
                                // logMessage("Arriba 1 redimensionado: " + item.top);


                                
                            }
                        }
        
                        if(capa.name == "BAJO 1"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                var item = capa.pageItems[i];
                                if (!isActuallyVisible(item)) continue;
                                // logMessage("Bajo 1 antes de resize: " + item.top);
                                posBajo1 = posicionBajo + item.height;
                                item.resize(scaleFactor100, scaleFactor100, true, true, true, true, 0);
                                item.top = posBajo1;
                                item.left = posicionIzquierda;

                                // logMessage("item.top : " + item.top);
                                // logMessage("Bajo 1 redimensionado: " + item.top);
                            }
                        }
        
                        if(capa.name == "BAJO 2"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                
                                var item = capa.pageItems[i];
                                if (isActuallyVisible(item)){

                                    // logMessage("Bajo 2 antes de resize: " + item.top);
                                    posBajo2 = posBajo1 - item.height;
                                    item.resize(scaleFactor100, scaleFactor100, true, true, true, true, 0);
                                    // item.top = posBajo2;
                                    item.left = posicionIzquierda;
                                    // logMessage("item.top : " + item.top);
                                }

                            }
                        }
        
                        if(capa.name == "BAJO 3"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                var item = capa.pageItems[i];
                                // logMessage("Bajo 3 antes de resize: " + item.top);
                                posBajo3 = posBajo2 + item.height;
                                // item.left = item.left ;
                                item.resize(scaleFactor100, scaleFactor100, true, true, true, true, 0);
                                item.top = posBajo3;
                                // logMessage("item.top : " + item.top);
                                // logMessage("Bajo 3 redimensionado: " + item.top);

                            }
                        }
        
                        if(capa.name == "ELEMENTO FONDO"){
                            for(var i = 0; i < capa.pageItems.length; i++){
                                var item = capa.pageItems[i];
                                // logMessage("ELEMENTO FONDO antes de resize: " + item.top);
                                item.resize(scaleFactorHigh100, scaleFactorHigh100, true, true, true, true, 0);
                                // logMessage("ELEMENTO FONDO redimensionado: " + item.top);
                            }
                        }
        
                        
                        
                    }
        
                } catch (e) {
                    logMessage("Error al redimensionar la mesa de trabajo: " + pais + " con dimensiones " + altura_cm + "cm x " + ancho_cm+ "cm");
                    alert("Error al redimensionar la mesa de trabajo: " + pais + " con dimensiones " + altura_cm + "cm x " + ancho_cm+ "cm");
                    error = "ERRONEO-";
                }
                
                listarCapas(doc);

                // Guardar el archivo PDF modificado o nuevo
                // logMessage("Preparando opciones de guardado para el archivo PDF.");
                var saveOptions = new PDFSaveOptions();
                saveOptions.compatibility = PDFCompatibility.ACROBAT8;
                saveOptions.preserveEditability = true;
                            
        
                // Guardar el archivo PDF modificado o nuevo
                var newFilePath = $ruta + "\\output\\lonas_adaptadas\\"+""+error+""+ pdfFile.name.substring(0., pdfFile.name.lastIndexOf(".")) + "_"+altura_cm+"x"+ancho_cm+".pdf";
                var newFile = new File(newFilePath);
                try {
                    doc.saveAs(newFile, saveOptions);
                    doc.close(SaveOptions.DONOTSAVECHANGES);
                } catch (e) {
                    logMessage("Error al guardar el archivo PDF: " + e.message);
                    alert("Error al guardar el archivo PDF: " + e.message);
                }
                
            }else{

            logMessage("No se procesa");

            }
        }

    }
    // logMessage("Fin del proceso");
    alert("Fin del proceso");
}
