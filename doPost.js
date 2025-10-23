// ============================================
// FUNCIÓN WEB APP - RECIBIR DATOS DESDE LA WEB
// ============================================

function doPost(e) {
  try {
    Logger.log('Recibiendo petición POST');
    Logger.log('Parámetros: ' + JSON.stringify(e.parameter));

    const jsonString = e.parameter.json_data;
    if (!jsonString) {
      throw new Error('No se recibió el parámetro json_data');
    }

    Logger.log('JSON recibido: ' + jsonString);
    const datos = JSON.parse(jsonString);

    // Extraer datos
    const empleados = datos.empleados;
    const fechaInicio = datos.inicio || datos.fechaInicio;
    const fechaFin = datos.fin || datos.fechaFin;
    const periodo = datos.periodo;

    Logger.log('Empleados: ' + empleados.length);
    Logger.log('Fecha inicio: ' + fechaInicio);
    Logger.log('Fecha fin: ' + fechaFin);

    // Validaciones básicas
    if (!empleados || empleados.length === 0) {
      throw new Error('No se recibieron empleados');
    }

    if (!fechaInicio || !fechaFin) {
      throw new Error('Fechas no válidas');
    }

    // ============================================================
    // VALIDAR SI YA EXISTE UNA HOJA CON LOS MISMOS PARÁMETROS
    // ============================================================
    
    const props = PropertiesService.getScriptProperties();
    const ultimoJSON = props.getProperty('ULTIMO_JSON');
    const actualJSON = JSON.stringify({
      empleados: empleados.map(e => e.id || e.cedula || e).sort(),
      fechaInicio,
      fechaFin,
      periodo
    });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const hojaExistente = ss.getSheetByName('Programación Turnos');

    // Si los datos son iguales Y la hoja existe, no recrear
    if (ultimoJSON === actualJSON && hojaExistente) {
      Logger.log('Los datos son EXACTAMENTE iguales a la última ejecución.');
      Logger.log('La hoja NO será recreada para preservar los datos ingresados.');

      const spreadsheetId = ss.getId();
      const hojaId = hojaExistente.getSheetId();
      const link = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit#gid=${hojaId}`;

      const html = `
        <!DOCTYPE html>
        <html>
          <head>
            <base target="_top">
            <script>
              window.location.href = '${link}';
            </script>
          </head>
          <body>
            <p>Ya existe una hoja con estos mismos datos. Redirigiendo...</p>
            <p>Si no se abre automáticamente, <a href="${link}" target="_blank">haz clic aquí</a></p>
          </body>
        </html>
      `;
      return HtmlService.createHtmlOutput(html);
    }

    // ============================================================
    // CREAR LA HOJA NUEVA (los datos son diferentes)
    // ============================================================
    Logger.log('✓ Datos diferentes o hoja no existe. Creando/recreando hoja...');

    const hoja = crearHojaTurnos(empleados, fechaInicio, fechaFin, periodo);

    const spreadsheetId = ss.getId();
    const hojaId = hoja.getSheetId();
    const link = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit#gid=${hojaId}`;

    const html = `
      <!DOCTYPE html>
      <html>
        <head>
          <base target="_top">
          <script>
            window.location.href = '${link}';
          </script>
        </head>
        <body>
          <p>Hoja de turnos creada exitosamente. Redirigiendo...</p>
          <p>Si no se abre automáticamente, <a href="${link}" target="_blank">haz clic aquí</a></p>
        </body>
      </html>
    `;

    return HtmlService.createHtmlOutput(html);

  } catch (error) {
    Logger.log('ERROR en doPost: ' + error.message);
    Logger.log('Stack: ' + error.stack);

    const htmlError = `
      <!DOCTYPE html>
      <html>
        <head>
          <base target="_top">
          <style>
            body { font-family: Arial; padding: 20px; }
            .error { color: red; background: #fee; padding: 15px; border-radius: 5px; }
          </style>
        </head>
        <body>
          <div class="error">
            <h2>Error al crear la hoja</h2>
            <p><strong>Mensaje:</strong> ${error.message}</p>
            <p><strong>Detalles:</strong> Revisa los logs en Apps Script para más información.</p>
          </div>
        </body>
      </html>
    `;

    return HtmlService.createHtmlOutput(htmlError);
  }
}

// =====================================================================================================

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Turnos')
    .addItem('Enviar Turnos', 'enviarTurnosAPI')
    .addItem('Actualizar Token', 'obtenerToken')
    .addItem('Recargar Turnos Asignados', 'recargarTurnosAsignados')
    .addItem('Limpiar Caché de Turnos', 'limpiarCacheTurnos')

    .addToUi();
}

// =====================================================================================================


function onEdit(e) {

  const hoja = e.source.getActiveSheet();
  if (hoja.getName() !== 'Programación Turnos') return;

  const range = e.range;
  const numRows = range.getNumRows();
  const numCols = range.getNumColumns();
  const turnosMap = JSON.parse(PropertiesService.getScriptProperties().getProperty('TURNOS_MAP'));

  // Recorremos todas las celdas editadas (una o varias)
  for (let r = 0; r < numRows; r++) {
    for (let c = 0; c < numCols; c++) {
      const cell = range.offset(r, c, 1, 1);
      const row = cell.getRow();
      const col = cell.getColumn();
      const valor = cell.getValue();

      const header = hoja.getRange(2, col).getValue();
      if (row <= 2 || header !== 'Turno') continue;

      const turno = turnosMap[valor];
      const cellTurno = hoja.getRange(row, col);
      const cellHoras = hoja.getRange(row, col + 1);


      if (turno) {
        let valorHoras = turno.horas || '';

        // Si viene como "10:00", conviértelo a número (10.00)
        if (typeof valorHoras === 'string' && valorHoras.includes(':')) {
          const [horas, minutos] = valorHoras.split(':').map(Number);
          valorHoras = horas + (minutos / 60);
        }

        cellHoras.setValue(valorHoras);
        cellHoras.setNumberFormat('0');
        cellHoras.setBackground('#C6EFCE');
        cellHoras.setFontWeight('bold');
      } else {
        cellHoras.setValue('');
        cellHoras.setBackground('#FFFFFF');
        cellHoras.setFontWeight('normal');
      }

    }
  }



  // Esperar un momento antes de recalcular
  Utilities.sleep(100);

  // Recalcular Total Periodo para todas las filas afectadas
  const filasAfectadas = new Set();
  for (let r = 0; r < numRows; r++) {
    const row = range.getRow() + r;
    if (row > 2) filasAfectadas.add(row);
  }

  filasAfectadas.forEach(row => {
    recalcularFilaTotalPeriodo(row);
  });
}




