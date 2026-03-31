const HOJA_CUENTAS = 'Cuentas_Matriz';
const HOJA_CLIENTES = 'Clientes';
const HOJA_ASIGNACIONES = 'Asignaciones';
const HOJA_HISTORIAL = 'Historial_Renovaciones';
const HOJA_USUARIOS = 'Usuarios_Sistema';
const HOJA_APROBACIONES = 'Aprobaciones_Pendientes';

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Panel de Control - Cuentas')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    let datos = JSON.parse(e.postData.contents);
    let accion = datos.accion;
    let parametros = datos.parametros || {};
    let respuesta;

    // Enrutador Principal
    switch (accion) {
      case 'login':
        respuesta = validarLogin(parametros.usuario, parametros.clave);
        break;
      case 'obtenerDatosDashboard':
        respuesta = obtenerDatosSistema(); 
        break;
      case 'guardarClienteBackend':
        respuesta = guardarClienteBackend(parametros);
        break;
      case 'inactivarClienteBackend':
        respuesta = inactivarClienteBackend(parametros);
        break;
      // --- NUEVAS RUTAS ---
      case 'actualizarCampoBackend':
        respuesta = actualizarCampoBackend(parametros);
        break;
      case 'moverClienteBackend':
        respuesta = moverClienteBackend(parametros);
        break;
      default:
        throw new Error("Acción no reconocida.");
    }

    return ContentService.createTextOutput(JSON.stringify({ exito: true, data: respuesta })).setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({ exito: false, mensaje: error.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function validarLogin(usuarioIngresado, claveIngresada) {
  const hojaUsuarios = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_USUARIOS);
  const datos = hojaUsuarios.getDataRange().getValues();
  for (let i = 1; i < datos.length; i++) {
    // Usar toString() evita errores si las claves se guardaron como números en Sheets
    if (datos[i][0].toString() === usuarioIngresado.toString() && datos[i][1].toString() === claveIngresada.toString()) {
      return { usuario: datos[i][0], rol: datos[i][2] };
    }
  }
  throw new Error("Usuario o contraseña incorrectos.");
}

// --- LÓGICA DE LECTURA DE BASE DE DATOS ---

function obtenerDatosSistema() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const zonaHoraria = Session.getScriptTimeZone(); 

  function hojaAObjetos(nombreHoja) {
    const hoja = libro.getSheetByName(nombreHoja);
    const datos = hoja.getDataRange().getValues(); 
    if (datos.length <= 1) return [];
    
    const llaves = datos[0];
    const resultado = [];
    
    for (let i = 1; i < datos.length; i++) {
      let obj = {};
      for (let j = 0; j < llaves.length; j++) { 
        let valor = datos[i][j];
        if (valor instanceof Date) {
          valor = Utilities.formatDate(valor, zonaHoraria, "yyyy-MM-dd");
        }
        obj[llaves[j]] = valor; 
      }
      resultado.push(obj);
    }
    return resultado;
  }

  const cuentas = hojaAObjetos(HOJA_CUENTAS);
  const clientes = hojaAObjetos(HOJA_CLIENTES);
  const asignaciones = hojaAObjetos(HOJA_ASIGNACIONES);

  const cuentasEstructuradas = cuentas.map(cuenta => {
    const asigCuenta = asignaciones.filter(a => a.ID_Cuenta === cuenta.ID_Cuenta && a.Estado_Asignacion === 'Activo');

    const regulares = asigCuenta
      .filter(a => a.Tipo_Cupo === 'Regular')
      .map(a => cruzarCliente(a, clientes));

    const preferenciales = asigCuenta
      .filter(a => a.Tipo_Cupo === 'Preferencial')
      .map(a => cruzarCliente(a, clientes));

    return {
      id: cuenta.ID_Cuenta,
      correo: cuenta.Correo,
      clave: cuenta.Clave,
      fecha_pago: cuenta.Fecha_Pago_Cuenta,
      estado: cuenta.Estado,
      regulares: regulares,
      preferenciales: preferenciales,
      historial: [] 
    };
  });

  return { cuentas: cuentasEstructuradas };
}

function cruzarCliente(asignacion, clientes) {
  const cliente = clientes.find(c => c.ID_Cliente === asignacion.ID_Cliente);
  return {
    id_asignacion: asignacion.ID_Asignacion,
    id_cliente: asignacion.ID_Cliente,
    nombre: cliente ? cliente.Nombre : 'Desconocido',
    fecha_corte: asignacion.Fecha_Corte
  };
}

// ==========================================
// FUNCIONES DE ESCRITURA Y VALIDACIÓN
// ==========================================

function generarIDAutomático(nombreHoja, prefijo) {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombreHoja);
  const ultimaFila = hoja.getLastRow();
  
  if (ultimaFila <= 1) return prefijo + '-001'; 
  
  const ultimoID = hoja.getRange(ultimaFila, 1).getValue(); 
  if (!ultimoID || !ultimoID.toString().includes('-')) return prefijo + '-001';
  
  const numero = parseInt(ultimoID.split('-')[1], 10) + 1;
  return prefijo + '-' + numero.toString().padStart(3, '0');
}

function guardarClienteBackend(datos) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hojaAsignaciones = libro.getSheetByName(HOJA_ASIGNACIONES);
  const hojaClientes = libro.getSheetByName(HOJA_CLIENTES);

  const asigData = hojaAsignaciones.getDataRange().getValues();
  let cuposOcupados = 0;
  
  for (let i = 1; i < asigData.length; i++) {
    if (asigData[i][2] === datos.id_cuenta && asigData[i][3] === datos.tipo_cupo && asigData[i][5] === 'Activo') {
      cuposOcupados++;
    }
  }

  const limiteMaximo = datos.tipo_cupo === 'Regular' ? 5 : 2;
  if (cuposOcupados >= limiteMaximo) {
    throw new Error(`Límite alcanzado: Ya tienes ${limiteMaximo} clientes ${datos.tipo_cupo}s en este correo.`);
  }

  const nuevoIdCliente = generarIDAutomático(HOJA_CLIENTES, 'CLI');
  hojaClientes.appendRow([nuevoIdCliente, datos.nombre, datos.telefono || '']);

  const nuevoIdAsig = generarIDAutomático(HOJA_ASIGNACIONES, 'ASI');
  hojaAsignaciones.appendRow([nuevoIdAsig, nuevoIdCliente, datos.id_cuenta, datos.tipo_cupo, datos.fecha_corte, 'Activo']);

  return "Cliente guardado con éxito";
}

function inactivarClienteBackend(idAsignacion) {
  const hojaAsignaciones = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_ASIGNACIONES);
  const datos = hojaAsignaciones.getDataRange().getValues();
  
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][0] === idAsignacion) {
      hojaAsignaciones.getRange(i + 1, 6).setValue('Inactivo');
      return "Cliente inactivado con éxito. Cupo liberado.";
    }
  }
  throw new Error("No se encontró el registro del cliente en esta cuenta.");
}

// ==========================================
// NUEVAS: EDICIÓN EN VIVO Y MOVER
// ==========================================

function actualizarCampoBackend(datos) {
  // Espera: { tabla: 'Cuentas_Matriz', id: 'CUE-001', columnaIdx: 3, valor: 'NuevaClave' }
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(datos.tabla);
  const info = hoja.getDataRange().getValues();
  
  for (let i = 1; i < info.length; i++) {
    if (info[i][0] === datos.id) {
      hoja.getRange(i + 1, datos.columnaIdx).setValue(datos.valor);
      return "Guardado correctamente";
    }
  }
  throw new Error("No se pudo guardar el cambio.");
}

function moverClienteBackend(datos) {
  // Espera: { id_asignacion: 'ASI-001', nueva_cuenta: 'CUE-002', sumar_dia: true }
  const hojaAsig = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_ASIGNACIONES);
  const info = hojaAsig.getDataRange().getValues();
  
  for (let i = 1; i < info.length; i++) {
    if (info[i][0] === datos.id_asignacion) {
      
      // Actualizar la cuenta en la columna C (índice 3 en Sheets)
      hojaAsig.getRange(i + 1, 3).setValue(datos.nueva_cuenta);
      
      // Añadir 1 día extra si se solicitó
      if(datos.sumar_dia) {
        let fechaActual = info[i][4]; // Columna E (Fecha_Corte)
        if(fechaActual instanceof Date) {
          fechaActual.setDate(fechaActual.getDate() + 1);
          hojaAsig.getRange(i + 1, 5).setValue(fechaActual);
        } else {
          let partes = fechaActual.split('-');
          let d = new Date(partes[0], partes[1] - 1, partes[2]);
          d.setDate(d.getDate() + 1);
          let nvaFecha = Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd");
          hojaAsig.getRange(i + 1, 5).setValue(nvaFecha);
        }
      }
      return "Cliente trasladado con éxito.";
    }
  }
  throw new Error("No se encontró la asignación para mover.");
}
