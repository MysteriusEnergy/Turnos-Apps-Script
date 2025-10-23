function crearHojaTurnos(empleados, fechaInicio, fechaFin, periodo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();

  // VALIDACIÓN: detectar si los datos son iguales al último guardado
  const ultimoJSON = props.getProperty('ULTIMO_JSON');
  const actualJSON = JSON.stringify({
    empleados: empleados.map(e => e.id || e.cedula || e).sort(),
    fechaInicio,
    fechaFin,
    periodo
  });

  // Si los datos son exactamente iguales, NO recrear la hoja
  if (ultimoJSON === actualJSON) {
    Logger.log('Los datos son iguales. No se recreará la hoja.');
    const hojaExistente = ss.getSheetByName('Programación Turnos');
    if (hojaExistente) {
      Logger.log('Retornando hoja existente sin modificar');
      return hojaExistente;
    }
  }

  // Si llegamos aquí, los datos son diferentes o no existe la hoja
  Logger.log('Datos diferentes o hoja no existe. Recreando hoja...');
  props.setProperty('ULTIMO_JSON', actualJSON);

  // Validar fechas
  if (!fechaInicio || !fechaFin) {
    fechaInicio = props.getProperty('FECHA_INICIO');
    fechaFin = props.getProperty('FECHA_FIN');
    if (!fechaInicio || !fechaFin) {
      throw new Error('Fecha de inicio o fin no definida');
    }
  }

  // CREAR O LIMPIAR LA HOJA (solo si los datos cambiaron)
  let sheet = ss.getSheetByName('Programación Turnos');
  if (!sheet) {
    sheet = ss.insertSheet('Programación Turnos');
    Logger.log('Hoja creada desde cero');
  } else {
    Logger.log('Hoja existe. Limpiando contenido anterior...');
    
    // Limpiar TODO: contenido Y validaciones
    const maxRows = sheet.getMaxRows();
    const maxCols = sheet.getMaxColumns();
    sheet.getRange(1, 1, maxRows, maxCols).clear(); // Limpia contenido
    sheet.getRange(1, 1, maxRows, maxCols).clearDataValidations(); // Limpia validaciones
  }

  // OBTENER TURNOS Y CREAR MAPAS
  const turnos = obtenerTurnos();
  const turnosMap = {};
  const turnosOpciones = [''];

  turnos.forEach(t => {
    if (!t.hora_inicio || !t.hora_fin) return;
    const opcion = `${t.descripcion} (${t.hora_inicio}-${t.hora_fin})`;
    turnosOpciones.push(opcion);

    turnosMap[opcion] = {
      id: t.id,
      nombre: t.descripcion,
      horaInicio: t.hora_inicio,
      horaFin: t.hora_fin,
      horas: convertirLimiteTurnoAHoras(t.limite_turno),
      limite_turno: t.limite_turno
    };
  });

  props.setProperty('TURNOS_MAP', JSON.stringify(turnosMap));
  props.setProperty('FECHA_INICIO', fechaInicio);
  props.setProperty('FECHA_FIN', fechaFin);
  props.setProperty('PERIODO', periodo);

  const fechas = generarFechas(fechaInicio, fechaFin);

  // Obtener turnos asignados y crear un mapa para búsqueda rápida
  const turnosAsignados = obtenerTurnosAsignados(fechaInicio, fechaFin, "0") || [];
  const turnosAsignadosMap = {};

  turnosAsignados.forEach(t => {
    const key = `${t.id_persona}_${t.fecha_entera || t.fecha}`;
    turnosAsignadosMap[key] = t;
  });

  // CONSTRUIR ENCABEZADOS
  const headers = ['Cédula', 'Empleado'];
  const subHeaders = ['', ''];
  const mergeRanges = [];
  const totalSemanaColumns = [];

  let colIndex = 3;

  fechas.forEach((f, index) => {
    headers.push(f.fecha);
    subHeaders.push('Turno');
    headers.push('');
    subHeaders.push('Horas');

    mergeRanges.push([1, colIndex, 1, colIndex + 1]); // Merge fecha
    colIndex += 2;

    if (f.diaSemana === 0 || index === fechas.length - 1) {
      headers.push('Total Semana');
      subHeaders.push('Horas');
      totalSemanaColumns.push(colIndex);
      colIndex++;
    }
  });

  headers.push('ID');
  subHeaders.push('');
  headers.push('Total Periodo');
  subHeaders.push('Horas');

  const totalCols = headers.length;
  const colIdEmpleado = totalCols - 1;
  const colTotalPeriodo = totalCols;

  // ESCRIBIR ENCABEZADOS (una sola operación)
  sheet.getRange(1, 1, 2, totalCols).setValues([headers, subHeaders]);

  // CONSTRUIR DATOS DE EMPLEADOS
  const employeeData = [];
  const employeeFormulas = [];
  const horasCells = [];
  // *** ELIMINADO: const turnoValidations = []; ***

  empleados.forEach((emp, empIndex) => {
    const row = new Array(totalCols).fill(''); // Array con tamaño exacto
    const formulas = [];
    let colIndexData = 3;
    let inicioSemana = 3;

    row[0] = emp.cedula || emp.id;
    row[1] = emp.nombre;

    fechas.forEach((fecha, index) => {
      const fechaStr = Utilities.formatDate(fecha.fechaCompleta, Session.getScriptTimeZone(), 'yyyyMMdd');
      const key = `${emp.id}_${fechaStr}`;
      const turnoAsignado = turnosAsignadosMap[key];

      let turnoValor = '';
      let horasValor = '';

      if (turnoAsignado) {
        const valor = mapIdTurnoAValor(turnoAsignado.id_turno);
        if (valor) {
          turnoValor = valor;
          const turnoObj = turnosMap[valor];
          if (turnoObj) {
            let valorHoras = turnoObj.horas || 0;
            if (typeof valorHoras === 'string' && valorHoras.includes(':')) {
              const [horas, minutos] = valorHoras.split(':').map(Number);
              valorHoras = horas + (minutos / 60);
            }
            horasValor = valorHoras;
            horasCells.push([empIndex + 3, colIndexData + 1]);
          }
        }
      }

      row[colIndexData - 1] = turnoValor;
      row[colIndexData] = horasValor;

      // *** ELIMINADO: código que guardaba posiciones para turnoValidations ***

      colIndexData += 2;

      // Total Semana
      if (fecha.diaSemana === 0 || index === fechas.length - 1) {
        let rangoHoras = '';
        for (let c = inicioSemana + 1; c < colIndexData; c += 2) {
          if (rangoHoras) rangoHoras += ',';
          rangoHoras += getA1Notation(empIndex + 3, c);
        }

        // row[colIndexData - 1] ya está como '' del fill inicial
        formulas.push([empIndex + 3, colIndexData, rangoHoras ? `=SUM(${rangoHoras})` : '=0']);

        colIndexData++;
        inicioSemana = colIndexData;
      }
    });

    // ID empleado
    row[colIdEmpleado - 1] = emp.id;

    // Total Periodo (fórmula)
    let formulaTotalPeriodo = totalSemanaColumns.map(c =>
      getA1Notation(empIndex + 3, c)
    ).join('+');

    // row[colTotalPeriodo - 1] ya está como ''
    formulas.push([empIndex + 3, colTotalPeriodo, formulaTotalPeriodo ? `=${formulaTotalPeriodo}` : '=0']);

    employeeData.push(row);
    employeeFormulas.push(...formulas);
  });

  // ESCRIBIR TODOS LOS DATOS DE UNA VEZ
  if (employeeData.length > 0) {
    sheet.getRange(3, 1, employeeData.length, totalCols).setValues(employeeData);
  }

  // APLICAR FÓRMULAS
  employeeFormulas.forEach(([row, col, formula]) => {
    sheet.getRange(row, col).setFormula(formula);
  });

  // APLICAR FORMATOS POR LOTES

  // Encabezado principal
  sheet.getRange(1, 1, 1, totalCols)
    .setFontWeight('bold')
    .setBackground('#4A86E8')
    .setFontColor('white')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  // Sub-encabezado
  sheet.getRange(2, 1, 1, totalCols)
    .setFontWeight('bold')
    .setBackground('#9FC5F8')
    .setFontColor('black')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  // Merge de fechas
  mergeRanges.forEach(([row, col1, rows, col2]) => {
    sheet.getRange(row, col1, 1, 2).merge();
  });

  // Formato de horas con datos
  horasCells.forEach(([row, col]) => {
    const cell = sheet.getRange(row, col);
    cell.setNumberFormat('0')
      .setBackground('#C6EFCE')
      .setFontWeight('bold');
  });

  // Formato de todas las columnas de horas
  for (let c = 4; c <= totalCols; c += 2) {
    const subHeader = sheet.getRange(2, c).getValue();
    if (subHeader === 'Horas') {
      sheet.getRange(3, c, empleados.length, 1)
        .setNumberFormat('0')
        .setHorizontalAlignment('center');
    }
  }

  // Formato Total Semana
  totalSemanaColumns.forEach(col => {
    sheet.getRange(3, col, empleados.length, 1)
      .setNumberFormat('0.00')
      .setBackground('#FFD966')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
  });

  // Formato Total Periodo
  sheet.getRange(3, colTotalPeriodo, empleados.length, 1)
    .setNumberFormat('0.00')
    .setBackground('#FFC7CE')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // ELIMINAR FILAS Y COLUMNAS EXTRA ANTES DE APLICAR VALIDACIONES
  const maxCols = sheet.getMaxColumns();
  if (maxCols > totalCols) {
    sheet.deleteColumns(totalCols + 1, maxCols - totalCols);
  }
  
  // ELIMINAR FILAS EXTRA (esto es clave para evitar dropdowns en filas vacías)
  const maxRows = sheet.getMaxRows();
  const rowsNecesarias = 2 + empleados.length; // 2 encabezados + empleados
  if (maxRows > rowsNecesarias) {
    sheet.deleteRows(rowsNecesarias + 1, maxRows - rowsNecesarias);
  }

  // ============================================================
  // *** VALIDACIONES DE DATOS (DESPUÉS DE ELIMINAR FILAS EXTRA) ***
  // ============================================================
  // Aplicar validaciones solo en el rango exacto de empleados
  if (empleados.length > 0) {
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(turnosOpciones, true)
      .setAllowInvalid(true)
      .build();

    // Recorrer todas las columnas y aplicar validaciones solo en columnas de "Turno"
    for (let c = 3; c <= totalCols; c++) {
      const headerVal = sheet.getRange(1, c).getValue();
      const subHeaderVal = sheet.getRange(2, c).getValue();
      
      // Solo aplicar en columnas de Turno (no en Total Semana, Total Periodo, ID, etc.)
      if (subHeaderVal === 'Turno' && headerVal !== 'Total Semana' && headerVal !== 'Total Periodo' && headerVal !== 'ID') {
        // *** CLAVE: Aplicar validación SOLO en las filas con empleados ***
        // Rango: desde fila 3, columna c, altura = número de empleados, ancho = 1
        sheet.getRange(3, c, empleados.length, 1).setDataValidation(rule);
      }
    }
  }
  // ============================================================

  // Limpiar validaciones de las columnas de totales (por precaución)
  totalSemanaColumns.forEach(col => {
    sheet.getRange(3, col, empleados.length, 1).clearDataValidations();
  });

  sheet.getRange(3, colIdEmpleado, empleados.length, 1).clearDataValidations();
  sheet.getRange(3, colTotalPeriodo, empleados.length, 1).clearDataValidations();

  // AJUSTES DE COLUMNAS
  sheet.setColumnWidth(1, 120);
  sheet.setColumnWidth(2, 250);

  for (let c = 3; c <= totalCols; c++) {
    const header = sheet.getRange(1, c).getValue();
    const subHeader = sheet.getRange(2, c).getValue();

    if (header === 'Total Semana') {
      sheet.setColumnWidth(c, 130); // Total Semana más ancho
    } else if (header === 'Total Periodo') {
      sheet.setColumnWidth(c, 130); // Total Periodo más ancho
    } else if (header === 'ID') {
      sheet.setColumnWidth(c, 80); // ID normal
    } else if (subHeader === 'Turno') {
      sheet.setColumnWidth(c, 200); // Turno más ancho
    } else if (subHeader === 'Horas') {
      sheet.setColumnWidth(c, 80); // Horas estrecho
    }
  }

  // CONGELAR FILAS Y COLUMNAS
  sheet.setFrozenRows(2);
  sheet.setFrozenColumns(2);

  // OCULTAR COLUMNA ID
  sheet.hideColumns(colIdEmpleado);

  // AJUSTES FINALES
  sheet.getRange(3, 1, empleados.length, 1)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.getRange(3, 2, empleados.length, 1)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');

  crearHojaReferenciaTurnos(turnosMap);

  return sheet;
}


function recargarTurnosAsignados() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Programación Turnos');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('No se encontró la hoja de programación');
    return;
  }

  try {
    // Recuperar fechas de las propiedades
    const fechaInicio = PropertiesService.getScriptProperties().getProperty('FECHA_INICIO');
    const fechaFin = PropertiesService.getScriptProperties().getProperty('FECHA_FIN');
    const turnosMap = JSON.parse(PropertiesService.getScriptProperties().getProperty('TURNOS_MAP') || '{}');

    if (!fechaInicio || !fechaFin) {
      SpreadsheetApp.getUi().alert('No se encontraron las fechas del periodo. Debe crear una nueva hoja desde el formulario web.');
      return;
    }

    Logger.log('Recargando turnos asignados para periodo: ' + fechaInicio + ' a ' + fechaFin);

    // Obtener turnos asignados desde la API
    const turnosAsignados = obtenerTurnosAsignados(fechaInicio, fechaFin, "1") || [];
    Logger.log('Turnos asignados recibidos: ' + turnosAsignados.length);

    if (turnosAsignados.length === 0) {
      SpreadsheetApp.getUi().alert('No se encontraron turnos asignados en el sistema para este periodo.');
      return;
    }

    // Generar fechas del periodo
    const fechas = generarFechas(fechaInicio, fechaFin);

    // Obtener datos de la hoja
    const data = sheet.getDataRange().getValues();
    const headers = data[0];

    // Encontrar la columna del ID (debería estar después de "Total Periodo")
    const colTotalPeriodoIndex = headers.indexOf('Total Periodo');
    const colIdIndex = colTotalPeriodoIndex - 1; // La columna AG está después de AF (Total Periodo)

    Logger.log('Índice columna Total Periodo: ' + colTotalPeriodoIndex);
    Logger.log('Índice columna ID: ' + colIdIndex);

    // Recorrer empleados (desde fila 3 en adelante, índice 2 en el array)
    for (let row = 2; row < data.length; row++) {
      const cedula = data[row][0];
      const nombre = data[row][1];

      // Obtener el ID del empleado desde la columna correcta
      // row + 1 porque getRange usa base-1, y colIdIndex + 1 por la misma razón
      const idEmpleado = sheet.getRange(row + 1, colIdIndex + 1).getValue();

      Logger.log(`Procesando ${nombre} (Cédula: ${cedula}, ID: ${idEmpleado})`);

      if (!idEmpleado) {
        Logger.log(`Advertencia: No se encontró ID para ${nombre}`);
        continue;
      }

      let col = 3; // Columna donde empiezan los turnos (columna C = 3)

      // Recorrer cada fecha
      fechas.forEach((fecha, index) => {
        const fechaStr = Utilities.formatDate(fecha.fechaCompleta, Session.getScriptTimeZone(), 'yyyyMMdd');

        // Buscar si hay turno asignado para este empleado y fecha
        const turnoAsignado = turnosAsignados.find(t => {
          const idPersonaMatch = String(t.id_persona) === String(idEmpleado);
          const fechaMatch = String(t.fecha_entera) === String(fechaStr) || String(t.fecha) === String(fechaStr);
          return idPersonaMatch && fechaMatch;
        });

        if (turnoAsignado) {
          const valor = mapIdTurnoAValor(turnoAsignado.id_turno);

          if (valor) {
            const cellTurno = sheet.getRange(row + 1, col);
            cellTurno.setValue(valor);

            // Actualizar horas
            const cellHoras = sheet.getRange(row + 1, col + 1);
            const turnoObj = turnosMap[valor];
            if (turnoObj) {
              let valorHoras = turnoObj.horas || 0;

              if (typeof valorHoras === 'string' && valorHoras.includes(':')) {
                const [horas, minutos] = valorHoras.split(':').map(Number);
                valorHoras = horas + (minutos / 60);
              }

              cellHoras.setValue(valorHoras);
              cellHoras.setNumberFormat('0');
              cellHoras.setBackground('#C6EFCE');
              cellHoras.setFontWeight('bold');
            }

            Logger.log(`Turno pintado: ${nombre} - ${fechaStr} - ${valor}`);
          }
        }

        col += 2;

        // Si es Domingo, saltar columna Total Semana
        if (fecha.diaSemana === 0 || index === fechas.length - 1) {
          col++;
        }
      });
    }

    // Recalcular totales
    calcularTotalPeriodo();

    SpreadsheetApp.getUi().alert('Turnos asignados recargados exitosamente desde el sistema.');
    Logger.log('Recarga completada');

  } catch (e) {
    Logger.log('ERROR al recargar turnos: ' + e.message);
    SpreadsheetApp.getUi().alert('Error al recargar turnos: ' + e.message);
  }
}


function convertirLimiteTurnoAHoras(limiteTurno) {
  if (!limiteTurno || limiteTurno === '') return 0;

  // Si limite_turno viene como "18:00" (formato hora)
  if (limiteTurno.includes(':')) {
    const [h, m] = limiteTurno.split(':').map(Number);
    return h + (m / 60);
  }

  // Si viene como número directo (ej: "10.5")
  const numero = parseFloat(limiteTurno);
  if (!isNaN(numero)) return numero;

  return 0;
}


// ====================================================
// FUNCIÓN PARA CREAR LA HOJA DE REFERENCIA DE TURNOS
// ====================================================

function crearHojaReferenciaTurnos(turnosMap) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let refSheet = ss.getSheetByName('TurnosRef');

  if (refSheet) {
    refSheet.clear();
  } else {
    refSheet = ss.insertSheet('TurnosRef');
  }

  refSheet.getRange(1, 1, 1, 2).setValues([['Turno', 'Horas']]).setFontWeight('bold');

  // Inicializar row en 2 (fila 1 usada por encabezados)
  let row = 2;

  for (const [nombre, datos] of Object.entries(turnosMap)) {
    if (nombre !== '') {
      const valorHoras = (typeof datos.horas === 'number' && !isNaN(datos.horas))
        ? datos.horas
        : 0;
      refSheet.getRange(row, 1).setValue(nombre);
      refSheet.getRange(row, 2).setValue(valorHoras);
      row++;
    }
  }

  // Opcional: ocultar hoja de referencia si así lo quieres
  try {
    refSheet.hideSheet();
  } catch (e) {
    Logger.log('No se pudo ocultar TurnosRef: ' + e.message);
  }
}

// =============================================
// FUNCIÓN PARA CALCULAR EL TOTAL DEL PERIODO
// =============================================

function calcularTotalPeriodo() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Programación Turnos');
  if (!sheet) return;

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const headerRow1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const headerRow2 = sheet.getRange(2, 1, 1, lastCol).getValues()[0];

  // Detectar columnas "Total Semana" solo en fila 1
  const columnasTotales = [];
  for (let i = 0; i < lastCol; i++) {
    const h1 = headerRow1[i] ? headerRow1[i].toString().trim() : '';
    if (h1 === 'Total Semana') {
      columnasTotales.push(i + 1); // índice 1-based
    }
  }

  // Buscar columna "Total Periodo"
  const colTotalPeriodo = headerRow1.findIndex(h => h === 'Total Periodo') + 1;
  if (colTotalPeriodo === 0) return;

  // Recalcular cada fila de empleados
  for (let row = 3; row <= lastRow; row++) {
    let total = 0;
    columnasTotales.forEach(c => {
      const valor = Number(sheet.getRange(row, c).getValue()) || 0;
      total += valor;
    });
    sheet.getRange(row, colTotalPeriodo).setValue(total);
  }
}


// =============================================
// FUNCIÓN PARA RECALCULAR EL TOTAL DEL PERIODO
// =============================================

function recalcularFilaTotalPeriodo(row) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Programación Turnos');
  if (!sheet) return;

  const lastCol = sheet.getLastColumn();
  const headerRow1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  // Detectar columnas "Total Semana" solo en fila 1
  const columnasTotales = [];
  for (let i = 0; i < lastCol; i++) {
    const h1 = headerRow1[i] ? headerRow1[i].toString().trim() : '';
    if (h1 === 'Total Semana') {
      columnasTotales.push(i + 1);
    }
  }

  // Buscar columna "Total Periodo"
  const colTotalPeriodo = headerRow1.findIndex(h => h === 'Total Periodo') + 1;
  if (colTotalPeriodo === 0) return;

  // Calcular total
  let total = 0;
  columnasTotales.forEach(c => {
    const valor = Number(sheet.getRange(row, c).getValue()) || 0;
    total += valor;
  });

  sheet.getRange(row, colTotalPeriodo).setValue(total);
}