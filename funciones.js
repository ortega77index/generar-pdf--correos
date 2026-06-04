
// funcion para insertar los datos en el documento de google y generar el pdf,
//  ademas de enviar el correo electronico al destinatario
function InsertarDatos() {

  var ui = SpreadsheetApp.getUi();
  var respuesta = ui.alert(
    'Estas a punto de generar los documentos, selecciona OK para continuar',
    ui.ButtonSet.YES_NO
  );

  if (respuesta == ui.Button.YES) {

    // Obteniendo documento origen
    var DocActual = DriveApp.getFileById('1JNBm_gMcfUw-BjiGN33qLMT8UnQqJwyaN73kW33Dsbg');

    var fila = 2;
    var nombreCelda = 'A' + fila;
    var hojaActual = SpreadsheetApp.getActiveSheet();
    var celdaActual = hojaActual.getRange(nombreCelda);
    var documentosGenerados = 0;

    while (!celdaActual.isBlank()) {

      if (hojaActual.getRange('E' + fila).getValue() != true) {

        // incrementador de documentos generados
        documentosGenerados++;

        if (documentosGenerados == 1) {
          // Creamos una carpeta donde se ubica la hoja de calculo 'combinar correspondencia'
          var idHoja = SpreadsheetApp.getActive().getId();
          var carpetaPadre = DriveApp.getFolderById("1Idl1GHM_SCi--JTQ06ijUPF-zbatHtag");
          var carpeta = carpetaPadre.createFolder('Certificados: ' + new Date());

        }

        // Documento nuevo
        var docNuevo = DocActual.makeCopy(
          "Nombre: " + hojaActual.getRange('A' + fila).getValue()
        );

        var documento = DocumentApp.openById(docNuevo.getId());

        // Obtener fecha actual
        var fecha = new Date();
        var mes = fecha.getMonth();
        var dia = fecha.getDate();
        var anyo = fecha.getFullYear();

        // Obtener mes en texto
        switch (mes) {
          case 0: mes = "Enero"; break;
          case 1: mes = "Febrero"; break;
          case 2: mes = "Marzo"; break;
          case 3: mes = "Abril"; break;
          case 4: mes = "Mayo"; break;
          case 5: mes = "Junio"; break;
          case 6: mes = "Julio"; break;
          case 7: mes = "Agosto"; break;
          case 8: mes = "Septiembre"; break;
          case 9: mes = "Octubre"; break;
          case 10: mes = "Noviembre"; break;
          case 11: mes = "Diciembre"; break;
        }

        // CORREGIDO: orden de la fecha
        var fechaT = "Este certificado fue emitido el " +
          dia + " de " + mes + " de " + anyo;

        // Reemplazar los datos
        documento.getBody().replaceText("<<nombre>>", hojaActual.getRange('A' + fila).getValue());
        documento.getBody().replaceText("<<dni>>", hojaActual.getRange('B' + fila).getValue());
        documento.getBody().replaceText("<<empresa>>", hojaActual.getRange('C' + fila).getValue());
        documento.getBody().replaceText("<<calificacion>>", hojaActual.getRange('D' + fila).getValue());
        documento.getBody().replaceText("<<fecha>>", fechaT);

        // Añadimos el check
        hojaActual.getRange('E' + fila).insertCheckboxes();

        // CORREGIDO: booleano en lugar de texto
        hojaActual.getRange('E' + fila).setValue(true);

        // CORREGIDO: quitar espacios en la referencia
        hojaActual.getRange('F' + fila).setValue(fecha);

        // Convertir a PDF
        documento.saveAndClose();

        var docPdf = documento.getAs('application/pdf');
        docPdf.setName(documento.getName() + ".pdf");
        var docNuevoPdf = DriveApp.createFile(docPdf);

        //Guardar el documento de google y el pdf en la carpeta creada previamente

        docNuevo.moveTo(carpeta);
        docNuevoPdf.moveTo(carpeta);

        //Enviamos correo electronico al destinatario
        var destinatarioCorreo = hojaActual.getRange('G' + fila).getValue();
        var tituloCorreo = 'Certificado  ' + hojaActual.getRange('C' + fila).getValue();
        var cuerpoCorreo = 'Enhorabuena  ' + hojaActual.getRange('A' + fila).getValue()+', usted ha sido el ganador de 50 cajas de POLET ' + hojaActual.getRange('C' + fila).getValue();
        GmailApp.sendEmail(destinatarioCorreo, tituloCorreo, cuerpoCorreo, {attachments: [docNuevoPdf]});
      }

      // Se baja una fila
      fila++;
      nombreCelda = 'A' + fila;
      celdaActual = hojaActual.getRange(nombreCelda);
    }

    if (documentosGenerados > 0)
    {
      //Borramos la carpeta
      carpeta.setTrashed(true);

      //Mensaje
      ui.alert('Se han generado: ' + documentosGenerados + ' documentos generados correctamente');
    } else {
      ui.alert('No se pudieron generar documentos');
    }

  }

}




