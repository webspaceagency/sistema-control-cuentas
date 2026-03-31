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
        respuesta = obtenerDatosSistema(); // <--- ¡NUEVA FUNCIÓN!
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
    if (datos[i][0] === usuarioIngresado && datos[i][1] == claveIngresada) {
      return { usuario: datos[i][0], rol: datos[i][2] };
    }
  }
  throw new Error("Usuario o contraseña incorrectos.");
}

// --- LÓGICA DE LECTURA DE BASE DE DATOS ---

// --- LÓGICA DE LECTURA DE BASE DE DATOS ---

function obtenerDatosSistema() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const zonaHoraria = Session.getScriptTimeZone(); // Obtiene tu zona horaria para no desfasar días

  // Convierte cualquier hoja en un Array de Objetos JSON
  function hojaAObjetos(nombreHoja) {
    const hoja = libro.getSheetByName(nombreHoja);
    const datos = hoja.getDataRange().getValues(); // getValues trae fechas como Objetos reales
    if (datos.length <= 1) return [];
    
    const llaves = datos[0];
    const resultado = [];
    
    for (let i = 1; i < datos.length; i++) {
      let obj = {};
      for (let j = 0; j < llaves.length; j++) { 
        let valor = datos[i][j];
        
        // Magia aquí: Si detecta que es una fecha, la fuerza al formato YYYY-MM-DD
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

  // Armamos la estructura final cruzando las tablas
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
// FUNCIONES DE ESCRITURA Y VALIDACIÓN (NUEVO)
// ==========================================

// Utilidad: Genera un ID automático leyendo la última fila (Ej. CLI-005)
function generarIDAutomático(nombreHoja, prefijo) {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(nombreHoja);
  const ultimaFila = hoja.getLastRow();
  
  if (ultimaFila <= 1) return prefijo + '-001'; // Si está vacía
  
  const ultimoID = hoja.getRange(ultimaFila, 1).getValue(); // Lee la columna A
  if (!ultimoID || !ultimoID.toString().includes('-')) return prefijo + '-001';
  
  const numero = parseInt(ultimoID.split('-')[1], 10) + 1;
  return prefijo + '-' + numero.toString().padStart(3, '0');
}

// Función maestra para guardar un cliente nuevo
function guardarClienteBackend(datos) {
  // datos espera: { id_cuenta, tipo_cupo, nombre, telefono, fecha_corte }
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hojaAsignaciones = libro.getSheetByName(HOJA_ASIGNACIONES);
  const hojaClientes = libro.getSheetByName(HOJA_CLIENTES);

  // 1. Validar que no se exceda el límite (5 regulares o 2 preferenciales)
  const asigData = hojaAsignaciones.getDataRange().getValues();
  let cuposOcupados = 0;
  
  for (let i = 1; i < asigData.length; i++) {
    // Índices: 2 = ID_Cuenta, 3 = Tipo_Cupo, 5 = Estado_Asignacion
    if (asigData[i][2] === datos.id_cuenta && asigData[i][3] === datos.tipo_cupo && asigData[i][5] === 'Activo') {
      cuposOcupados++;
    }
  }

  const limiteMaximo = datos.tipo_cupo === 'Regular' ? 5 : 2;
  if (cuposOcupados >= limiteMaximo) {
    throw new Error(`Límite alcanzado: Ya tienes ${limiteMaximo} clientes ${datos.tipo_cupo}s en este correo.`);
  }

  // 2. Insertar el nuevo Cliente
  const nuevoIdCliente = generarIDAutomático(HOJA_CLIENTES, 'CLI');
  hojaClientes.appendRow([nuevoIdCliente, datos.nombre, datos.telefono || '']);

  // 3. Insertar la nueva Asignación cruzando los datos
  const nuevoIdAsig = generarIDAutomático(HOJA_ASIGNACIONES, 'ASI');
  // Formato: [ID_Asignacion, ID_Cliente, ID_Cuenta, Tipo_Cupo, Fecha_Corte, Estado_Asignacion]
  hojaAsignaciones.appendRow([nuevoIdAsig, nuevoIdCliente, datos.id_cuenta, datos.tipo_cupo, datos.fecha_corte, 'Activo']);

  return "Cliente guardado con éxito";
}

// ==========================================
// ELIMINAR / INACTIVAR CLIENTE
// ==========================================
function inactivarClienteBackend(idAsignacion) {
  const hojaAsignaciones = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(HOJA_ASIGNACIONES);
  const datos = hojaAsignaciones.getDataRange().getValues();
  
  // Recorremos buscando el ID de la asignación
  for (let i = 1; i < datos.length; i++) {
    if (datos[i][0] === idAsignacion) {
      // La columna Estado_Asignacion es la F (índice 6 en getRange, porque getRange empieza en 1)
      hojaAsignaciones.getRange(i + 1, 6).setValue('Inactivo');
      return "Cliente inactivado con éxito. Cupo liberado.";
    }
  }
  throw new Error("No se encontró el registro del cliente en esta cuenta.");
}