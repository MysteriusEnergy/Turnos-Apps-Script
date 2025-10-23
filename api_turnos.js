function obtenerTurnos() {
  const cache = CacheService.getScriptCache();
  const cachedTurnos = cache.get('TURNOS_CACHED');

  if (cachedTurnos) {
    Logger.log('Usando turnos desde caché');
    return JSON.parse(cachedTurnos);
  }

  // === Si no hay caché, se consulta la API ===
  const token = obtenerToken();
  if (!token) throw new Error('No se pudo obtener token de autenticación');

  const url = `${API_BASE_URL}/ProgramadorExcel/Turnos?login=${USERNAME}`;
  const options = {
    method: 'get',
    headers: { 'Authorization': `Bearer ${token}` },
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const text = response.getContentText();

    Logger.log('========== RESPUESTA TURNOS ==========');
    Logger.log('Código HTTP: ' + responseCode);
    Logger.log('Respuesta: ' + text);

    if (responseCode === 401) throw new Error('Token no autorizado. Verifica las credenciales.');
    if (responseCode !== 200) throw new Error('Error HTTP ' + responseCode + ': ' + text);

    const data = JSON.parse(text);
    if (!Array.isArray(data)) throw new Error('La API devolvió: ' + JSON.stringify(data));

    Logger.log('Total turnos recibidos: ' + data.length);
    if (data.length > 0) Logger.log('Primer turno: ' + JSON.stringify(data[0]));

    // Guardar en caché por 2 horas (7200 segundos)
    cache.put('TURNOS_CACHED', JSON.stringify(data), 2 * 60 * 60);

    return data;

  } catch (e) {
    Logger.log('ERROR al obtener turnos: ' + e.message);
    throw new Error('No se pudieron obtener los turnos: ' + e.message);
  }
}



// ============================================
// FUNCIÓN PARA ENVIAR TURNOS
// ============================================

function enviarTurnosAPI() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Programación Turnos');
  if (!sheet) {
    SpreadsheetApp.getUi().alert('No se encontró la hoja de programación');
    return;
  }

  const token = PropertiesService.getScriptProperties().getProperty('AUTH_TOKEN') || obtenerToken();
  Logger.log('Token obtenido: ' + token);
  if (!token) {
    SpreadsheetApp.getUi().alert('No se pudo obtener token de autenticación');
    return;
  }

  const turnosMap = JSON.parse(PropertiesService.getScriptProperties().getProperty('TURNOS_MAP'));
  const fechaInicio = PropertiesService.getScriptProperties().getProperty('FECHA_INICIO');
  const fechaFin = PropertiesService.getScriptProperties().getProperty('FECHA_FIN');

  const data = sheet.getDataRange().getValues();
  const programacion = [];


  const fechas = generarFechas(fechaInicio, fechaFin);

  for (let row = 2; row < data.length; row++) {
    // Buscar la columna donde están los IDs (justo antes de "Total Periodo")
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const colTotalPeriodoIndex = headers.indexOf('Total Periodo');
    const colIdIndex = colTotalPeriodoIndex - 1; // El ID está ANTES de "Total Periodo"
    const idEmpleado = sheet.getRange(row + 1, colIdIndex + 1).getValue();


    // Limpiar ID (quitar decimales)
    const idEmpleadoLimpio = Math.trunc(Number(idEmpleado));

    Logger.log(`Empleado: ${data[row][1]} - ID limpio: ${idEmpleadoLimpio}`);


    let col = 2; // Empieza en columna 3 (después de Cédula y Empleado)
    fechas.forEach(f => {
      const turnoSeleccionado = data[row][col];

      if (turnoSeleccionado && turnoSeleccionado !== '') {
        const turnoData = turnosMap[turnoSeleccionado];
        if (turnoData) {
          const fechaEntera = Utilities.formatDate(f.fechaCompleta, Session.getScriptTimeZone(), 'yyyyMMdd');

          programacion.push({
            id_persona: idEmpleadoLimpio,
            fecha_entera: parseInt(fechaEntera),
            id_turno: turnoData.id.toString()
          });
        }
      }

      col += 2;

      // Si es Domingo, saltar columna Total Semana
      if (f.diaSemana === 0) {
        col++;
      }
    });
  }

  /////////////////////////////////////////////////////////////////////////////////////////////////////////

  if (!programacion || programacion.length === 0) {
    Logger.log('enviarTurnosAPI: no hay turnos seleccionados para enviar.');
    SpreadsheetApp.getUi().alert('No hay turnos seleccionados para enviar.');
    return;
  }
  /////////////////////////////////////////////////////////////////////////////////////////////////////////

  Logger.log('Programación a enviar: ' + JSON.stringify(programacion, null, 2));

  const url = `${API_BASE_URL}/ProgramadorExcel/ProgramarTurnos?login=${USERNAME}`;

  try {
    const response = UrlFetchApp.fetch(url, {
      method: 'POST',
      contentType: 'application/json',
      payload: JSON.stringify(programacion),
      headers: { Authorization: `Bearer ${token}` },
      muteHttpExceptions: true
    });

    const responseCode = response.getResponseCode();
    const result = response.getContentText();

    Logger.log('Código de respuesta: ' + responseCode);
    Logger.log('Respuesta del servidor: ' + result);



    if (responseCode === 200) {
      SpreadsheetApp.getUi().alert('Turnos enviados exitosamente a la base de datos.');
    } else {
      SpreadsheetApp.getUi().alert('Error al enviar turnos: ' + result);
    }

  } catch (e) {
    Logger.log('Error al enviar turnos: ' + e);
    SpreadsheetApp.getUi().alert('Error al enviar turnos: ' + e.message);
  }
}


// ======================================================================
// OBTENER TURNOS YA ASIGNADOS ENTRE DOS FECHAS (DEVUELVE [] SI NO HAY)
// ======================================================================

function obtenerTurnosAsignados(fechaInicio, fechaFin, idDependencia) {
  try {
    const token = PropertiesService.getScriptProperties().getProperty('AUTH_TOKEN') || obtenerToken();
    if (!token) {
      Logger.log('No hay token para obtener turnos asignados');
      return [];
    }

    // CONVIERTE LAS FECHAS AL FORMATO CORRECTO
    const fechaInicial = convertirFechaDDMMYYYYaAAAAMMDD(fechaInicio);
    const fechaFinal = convertirFechaDDMMYYYYaAAAAMMDD(fechaFin);


    // Usa POST y body JSON
    const url = `${API_BASE_URL}/ProgramadorExcel/AgendaTurnos?login=${USERNAME}`;
    const payload = {
      fechaInicial: fechaInicial,   // Ejemplo: "20241001"
      fechaFinal: fechaFinal,        // Ejemplo: "20241031"
      idDependencia: String(idDependencia || "0") // Ejemplo: "0" para todos
    };

    const options = {
      method: 'post',
      headers: { 'Authorization': `Bearer ${token}` },
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
    
    const response = UrlFetchApp.fetch(url, options);
    if (response.getResponseCode() !== 200) {
      Logger.log('Error al obtener turnos asignados: ' + response.getResponseCode() + ' ' + response.getContentText());
      return [];
    }
    const data = JSON.parse(response.getContentText());
    return Array.isArray(data) ? data : [];
  } catch (e) {
    Logger.log('Exception obtenerTurnosAsignados: ' + e.message);
    return [];
  }
}


// =======================================================================================
// MAPEAR id_turno VALOR VISIBLE EN EL COMBO BOX (USA TURNOS_MAP) GUARDADO EN PROPERTIES)
// =======================================================================================

function mapIdTurnoAValor(idTurno) {
  try {
    const turnosMap = JSON.parse(PropertiesService.getScriptProperties().getProperty('TURNOS_MAP') || '{}');
    for (const key in turnosMap) {
      if (!turnosMap.hasOwnProperty(key)) continue;
      if (String(turnosMap[key].id) === String(idTurno)) return key;
    }
  } catch (e) {
    Logger.log('mapIdTurnoAValor error: ' + e.message);
  }
  return;
}