//Variables
let estilosGuardados = PropertiesService.getDocumentProperties();


function onOpen() {
  SpreadsheetApp.getUi().createMenu('Herramientas Avanzadas')
  .addItem('Barra Lateral', 'barraLateral')
  .addToUi();
  
}

function barraLateral() {
  var ui = HtmlService.createTemplateFromFile('BarraLateral')
  .evaluate()
  .setTitle('Menu de Barra Lateral');
  SpreadsheetApp.getUi().showSidebar(ui);
}

function guardarEstilosWindows() {
  return  estilosGuardados.getProperties();
}

function guardarEstilo(num) {
  Logger.log('El numero es: '+num)

  //borramos estilos
  eliminarEstilos(num)
  
  var hojaActual = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var celda = hojaActual.getActiveCell();

  //se guardan los bordes 
  guardarBorder(celda, num);

  estilosGuardados.setProperty('colorLetra'+num, celda.getFontColorObject().asRgbColor().asHexString())
                  .setProperty('colorFondo'+num, celda.getBackground())
                  .setProperty('sizeFuente'+num,celda.getFontSize());

  return {
    colorFondo: estilosGuardados.getProperty('colorFondo'+num),
    colorLetra: estilosGuardados.getProperty('colorLetra'+num),
    sizeFuente: estilosGuardados.getProperty('sizeFuente'+num),
    BordeSupCO: estilosGuardados.getProperty('BordeSupCO'+num),
    BordeSupST: estilosGuardados.getProperty('BordeSupST'+num),
    BordeinfCO: estilosGuardados.getProperty('BordeinfCO'+num),
    BordeinfST: estilosGuardados.getProperty('BordeinfST'+num),
    BordedrcCO: estilosGuardados.getProperty('BordedrcCO'+num),
    BordedrcST: estilosGuardados.getProperty('BordedrcST'+num),
    BordeizqCO: estilosGuardados.getProperty('BordeizqCO'+num),
    BordeizqST: estilosGuardados.getProperty('BordeizqST'+num)
  };
}

function guardarBorder(celda, num) {
  var bordes = celda.getBorder();
  Logger.log('Se guardan los bordes');
  Logger.log(bordes);

  if (bordes != null) {

    var borde_sup = bordes.getTop();
    var borde_inf = bordes.getBottom();
    var borde_derecha = bordes.getRight();
    var borde_izq = bordes.getLeft();
    

    if (borde_sup.getColor() != null && borde_sup.getBorderStyle() != null ) {
      estilosGuardados.setProperty('BordeSupCO'+num, borde_sup.getColor().asRgbColor().asHexString())
                      .setProperty('BordeSupST'+num, borde_sup.getBorderStyle());
    }

    if (borde_inf.getColor() != null && borde_inf.getBorderStyle() != null ) {
      estilosGuardados.setProperty('BordeinfCO'+num, borde_inf.getColor().asRgbColor().asHexString())
                      .setProperty('BordeinfST'+num, borde_inf.getBorderStyle());
    }

    if (borde_derecha.getColor() != null && borde_derecha.getBorderStyle() != null ) {
      estilosGuardados.setProperty('BordedrcCO'+num, borde_derecha.getColor().asRgbColor().asHexString())
                      .setProperty('BordedrcST'+num, borde_derecha.getBorderStyle());
    }

    if (borde_izq.getColor() != null && borde_izq.getBorderStyle() != null) {
      estilosGuardados.setProperty('BordeizqCO'+num, borde_izq.getColor().asRgbColor().asHexString())
                      .setProperty('BordeizqST'+num, borde_izq.getBorderStyle());
    }
  }
}


function aplicarEstiloGuardado(num) {
  var hojaActual = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var celdas = hojaActual.getActiveRange();  

  celdas.setFontColor(estilosGuardados.getProperty('colorLetra'+num))
        .setBackground(estilosGuardados.getProperty('colorFondo'+num))
        .setFontSize(parseInt(estilosGuardados.getProperty('sizeFuente'+num)))
        .setValue('Estilo'+num);
  
  //aplicar bordes
  if(comprobarBorder('sup', num)) {
    celdas.setBorder(true, null, null,null,null, true, estilosGuardados.getProperty('BordeSupCO'+num), obtenerEnumBorde(estilosGuardados.getProperty('BordeSupST'+num)))
  }

  if(comprobarBorder('inf', num)) {
    celdas.setBorder(null, null, true,null,null, true, estilosGuardados.getProperty('BordeinfCO'+num), obtenerEnumBorde(estilosGuardados.getProperty('BordeinfST'+num)))
  }

  if(comprobarBorder('der', num)) {
    celdas.setBorder(null, null, null,true,true, null, estilosGuardados.getProperty('BordedrcCO'+num), obtenerEnumBorde(estilosGuardados.getProperty('BordedrcST'+num)))
  }

  if(comprobarBorder('izq', num)) {
    celdas.setBorder(null, true, null,null,true, null, estilosGuardados.getProperty('BordeizqCO'+num), obtenerEnumBorde(estilosGuardados.getProperty('BordeizqST'+num)))
  }
}

function comprobarBorder(borde, num){
 switch(borde) {
  case 'sup': return estilosGuardados.getProperty('BordeSupCO'+num) != null;
  case 'izq': return estilosGuardados.getProperty('BordeizqCO'+num) != null;
  case 'inf': return estilosGuardados.getProperty('BordeinfCO'+num) != null;
  case 'der': return estilosGuardados.getProperty('BordedrcCO'+num) != null;
 }
}

//obtener el ENUM del borde del string
function obtenerEnumBorde(tipoBorde) {
  switch(tipoBorde) {
    case 'DOTTED': return SpreadsheetApp.BorderStyle.DOTTED;
    case 'DASHED': return SpreadsheetApp.BorderStyle.DASHED;
    case 'SOLID': return SpreadsheetApp.BorderStyle.SOLID;
    case 'SOLID_MEDIUM': return SpreadsheetApp.BorderStyle.SOLID_MEDIUM;
    case 'SOLID_THICK': return SpreadsheetApp.BorderStyle.SOLID_THICK;
    case 'DOUBLE': return SpreadsheetApp.BorderStyle.DOUBLE;
    default: return null;
  }
}

function borrarEstilos(){
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveRange().clear({formatOnly: true});
}

function borrarTodo(){
  SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getActiveRange().clear();
}

function crearAlerta(txt){
  var ui = SpreadsheetApp.getUi();
  ui.alert(txt);
}

function eliminarEstilos(estilo) {
  console.log('ESTILOS BORRADOS: ');
  console.log(estilosGuardados['colorLetra'+estilo]);
  estilosGuardados.deleteProperty('colorLetra'+estilo);
  estilosGuardados.deleteProperty('colorFondo'+estilo);
  estilosGuardados.deleteProperty('sizeFuente'+estilo);

  //bordes
  estilosGuardados.deleteProperty('BordeSupCO'+estilo);
  estilosGuardados.deleteProperty('BordeSupST'+estilo);
  estilosGuardados.deleteProperty('BordeinfCO'+estilo);
  estilosGuardados.deleteProperty('BordeinfST'+estilo);
  estilosGuardados.deleteProperty('BordedrcCO'+estilo);
  estilosGuardados.deleteProperty('BordedrcST'+estilo);
  estilosGuardados.deleteProperty('BordeizqCO'+estilo);
  estilosGuardados.deleteProperty('BordeizqST'+estilo);

  return estilosGuardados['colorLetra'+estilo]
};

function imprimirArrayEstilos(){
  console.log('se ejecutola funcion traer imprimir ArrayEstilos')
  return estilosGuardados.getProperties();
}

function borrarDatosDiccionario() {
  estilosGuardados.deleteAllProperties();
}

