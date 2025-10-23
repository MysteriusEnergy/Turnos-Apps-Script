// ============================================
// FUNCIÓN PARA OBTENER TOKEN
// ============================================

function obtenerToken() {
  const url = `${API_BASE_URL}/auth/login`;
  const payload = {
    username: USERNAME,
    password: PASSWORD
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    Logger.log('Obteniendo token de autenticación...');
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const text = response.getContentText();

    Logger.log('Login - Código: ' + responseCode);
    Logger.log('Login - Respuesta: ' + text);

    if (responseCode !== 200) {
      throw new Error('Error de autenticación HTTP ' + responseCode);
    }

    const data = JSON.parse(text);

    if (data.token) {
      Logger.log('Token obtenido exitosamente');
      PropertiesService.getScriptProperties().setProperty('AUTH_TOKEN', data.token);
      return data.token;
    }

    throw new Error('La respuesta no contiene un token válido');

  } catch (e) {
    Logger.log('ERROR en obtenerToken: ' + e.message);
    throw new Error('Fallo la autenticación: ' + e.message);
  }
}
