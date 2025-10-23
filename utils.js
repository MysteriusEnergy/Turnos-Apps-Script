// ============================================
// FUNCIONES AUXILIARES
// ============================================

function convertirTeoricoAHoras(teorico) {
  if (!teorico) return 0;
  const [h, m] = teorico.split(':').map(Number);
  return h + (m / 60);
}


function calcularHoras(horaInicio, horaFin) {
  if (!horaInicio || !horaFin) return 0;

  const [h1, m1] = horaInicio.split(':').map(Number);
  const [h2, m2] = horaFin.split(':').map(Number);

  let inicio = h1 + m1 / 60;
  let fin = h2 + m2 / 60;

  // Si el turno pasa de medianoche (ej. 22:00 a 06:00)
  if (fin < inicio) fin += 24;

  return fin - inicio;
}


function generarFechas(fechaInicio, fechaFin) {
    const fechas = [];

    // Convertir de DD/MM/YYYY a objeto Date
    const convertirFecha = (fechaStr) => {
        const partes = fechaStr.split('/');
        // partes[0] = día, partes[1] = mes, partes[2] = año
        return new Date(partes[2], partes[1] - 1, partes[0]);
    };

    const inicio = convertirFecha(fechaInicio);
    const fin = convertirFecha(fechaFin);

    Logger.log('Generando fechas desde ' + inicio + ' hasta ' + fin);

    const diasSemana = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];

    for (let d = new Date(inicio); d <= fin; d.setDate(d.getDate() + 1)) {
        const dia = d.getDay();
        fechas.push({
            fecha: `${Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd-MM-yyyy')} ${diasSemana[dia]}`,
            fechaCompleta: new Date(d),
            diaSemana: dia
        });
    }

    Logger.log('Total fechas generadas: ' + fechas.length);
    return fechas;
}


function limpiarCacheTurnos() {
    const cache = CacheService.getScriptCache();
    cache.remove('TURNOS_CACHED');
    Logger.log('Caché de turnos limpiado.');
}

function convertirFechaDDMMYYYYaAAAAMMDD(fechaStr) {
    // fechaStr: "06/10/2025"
    const partes = fechaStr.split('/');
    return partes[2] + partes[1] + partes[0];
}


// Función auxiliar para obtener notación A1
function getA1Notation(row, col) {
  let columnLetter = '';
  let temp = col;

  while (temp > 0) {
    temp--;
    columnLetter = String.fromCharCode(65 + (temp % 26)) + columnLetter;
    temp = Math.floor(temp / 26);
  }

  return columnLetter + row;
}

