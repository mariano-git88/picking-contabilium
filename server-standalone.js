const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');
const { URL } = require('url');
const { exec, spawn } = require('child_process');
const XLSX = require('xlsx');
const laNave = require('./lanave.js');

// La versión sale de package.json (pkg lo empaqueta junto con el resto). El
// front la usa para marcar con un punto verde cuando hay novedades sin leer:
// al subir la versión acá, agregar la entrada en la solapa "Novedades" de
// public/index.html.
const { version: APP_VERSION } = require('./package.json');

// --- Persistencia en disco (escritura atómica + respaldo) ---
// La PC del depósito se puede apagar de golpe. Un writeFileSync interrumpido
// deja el JSON cortado a la mitad, y si además arrancáramos con lista vacía,
// el primer guardado siguiente pisaría el archivo dañado y se perdería todo
// el historial. Por eso: se escribe en un temporal, se conserva la última
// versión buena en .bak, y recién ahí se reemplaza el archivo real.
function escribirJsonAtomico(rutaFinal, datos) {
  const rutaTmp = `${rutaFinal}.tmp`;
  const rutaBak = `${rutaFinal}.bak`;
  const contenido = JSON.stringify(datos, null, 2);

  const fd = fs.openSync(rutaTmp, 'w');
  try {
    fs.writeFileSync(fd, contenido, 'utf8');
    fs.fsyncSync(fd); // que llegue al disco antes de reemplazar nada
  } finally {
    fs.closeSync(fd);
  }

  try {
    if (fs.existsSync(rutaFinal)) fs.copyFileSync(rutaFinal, rutaBak);
  } catch (err) {
    console.log(`  ⚠ No se pudo respaldar ${path.basename(rutaFinal)}: ${err.message}`);
  }

  fs.renameSync(rutaTmp, rutaFinal); // atómico dentro del mismo volumen
}

// Lee un JSON tolerando que esté dañado: si el archivo principal no parsea,
// prueba con el .bak; si tampoco, aparta el corrupto con otro nombre (nunca
// lo pisa en silencio) y devuelve el valor por defecto.
function leerJsonSeguro(ruta, valorPorDefecto, validar) {
  for (const candidato of [ruta, `${ruta}.bak`]) {
    let crudo;
    try {
      crudo = fs.readFileSync(candidato, 'utf8');
    } catch {
      continue; // no existe: probamos el siguiente
    }
    try {
      const datos = JSON.parse(crudo);
      if (validar && !validar(datos)) throw new Error('el contenido no tiene el formato esperado');
      if (candidato !== ruta) {
        console.log(`  ⚠ ${path.basename(ruta)} estaba dañado; se recuperó desde el respaldo .bak`);
      }
      return datos;
    } catch (err) {
      const apartado = `${candidato}.dañado-${new Date().toISOString().replace(/[:.]/g, '-')}`;
      try {
        fs.renameSync(candidato, apartado);
        console.log(`  ⚠ No se pudo leer ${path.basename(candidato)} (${err.message}). Se guardó como ${path.basename(apartado)} para no perder los datos.`);
      } catch { /* si no se puede mover, al menos no lo sobreescribimos sin avisar */ }
    }
  }
  return valorPorDefecto;
}

// --- Catálogo de productos (EAN / DUN / Factor) ---
// Se parte del catálogo por defecto embebido en la app; si el usuario sube
// una tabla actualizada desde la interfaz, esa queda guardada junto al
// ejecutable (catalogo.json) y tiene prioridad a partir de ahí.
const catalogoDefault = require('./products.json');

function normalizar(s) {
  return (s || '').toString().trim().toUpperCase().replace(/\s+/g, ' ');
}

let productos = [];
let catalogoInfo = { origen: 'default', actualizado: null, archivo: null, cantidad: 0 };
let indicePorSku = new Map();
let indicePorNombre = new Map();

function reconstruirIndices() {
  indicePorSku = new Map();
  indicePorNombre = new Map();
  for (const p of productos) {
    if (p.sku) indicePorSku.set(normalizar(p.sku), p);
    if (p.nombre) {
      const key = normalizar(p.nombre);
      if (indicePorNombre.has(key)) indicePorNombre.set(key, 'AMBIGUO');
      else indicePorNombre.set(key, p);
    }
  }
}

function cargarCatalogoInicial() {
  const catalogoGuardadoPath = path.join(APP_DIR, 'catalogo.json');
  const raw = leerJsonSeguro(
    catalogoGuardadoPath,
    null,
    d => d && Array.isArray(d.productos) && d.productos.length > 0
  );
  if (raw) {
    productos = raw.productos;
    catalogoInfo = { origen: 'subido', actualizado: raw.actualizado, archivo: raw.archivo, cantidad: productos.length };
  } else {
    productos = catalogoDefault;
    catalogoInfo = { origen: 'default', actualizado: null, archivo: null, cantidad: productos.length };
  }
  reconstruirIndices();
}

function guardarCatalogo(nuevosProductos, nombreArchivo) {
  productos = nuevosProductos;
  catalogoInfo = {
    origen: 'subido',
    actualizado: new Date().toISOString(),
    archivo: nombreArchivo,
    cantidad: productos.length
  };
  reconstruirIndices();
  const catalogoGuardadoPath = path.join(APP_DIR, 'catalogo.json');
  escribirJsonAtomico(catalogoGuardadoPath, {
    productos,
    actualizado: catalogoInfo.actualizado,
    archivo: nombreArchivo
  });
}

function limpiarCodigo(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return String(Math.trunc(v));
  return String(v).trim() || null;
}

function limpiarFactor(v) {
  if (v === null || v === undefined || v === '') return null;
  const n = parseFloat(v);
  return isNaN(n) ? null : Math.trunc(n);
}

// Encuentra la columna correcta sin importar mayúsculas/espacios exactos
function buscarColumna(row, nombresPosibles) {
  const keys = Object.keys(row);
  for (const nombre of nombresPosibles) {
    const match = keys.find(k => normalizar(k) === normalizar(nombre));
    if (match) return row[match];
  }
  return null;
}

function parsearTablaProductos(buffer, nombreArchivo) {
  const esCSV = /\.csv$/i.test(nombreArchivo);
  let filas;

  if (esCSV) {
    const texto = buffer.toString('utf8');
    const lineas = texto.split(/\r?\n/).filter(l => l.trim() !== '');
    if (!lineas.length) throw new Error('El archivo CSV está vacío.');
    const headers = lineas[0].split(',').map(h => h.trim().replace(/^"|"$/g, ''));
    filas = lineas.slice(1).map(linea => {
      const valores = linea.split(',').map(v => v.trim().replace(/^"|"$/g, ''));
      const obj = {};
      headers.forEach((h, i) => { obj[h] = valores[i]; });
      return obj;
    });
  } else {
    const wb = XLSX.read(buffer, { type: 'buffer' });
    const sheetName = wb.SheetNames[0];
    const sheet = wb.Sheets[sheetName];
    filas = XLSX.utils.sheet_to_json(sheet, { defval: null });
  }

  const nuevosProductos = [];
  for (const row of filas) {
    const sku = buscarColumna(row, ['SKU']);
    if (!sku) continue;
    nuevosProductos.push({
      sku: String(sku).trim(),
      nombre: (buscarColumna(row, ['Nombre']) || '').toString().trim() || null,
      ean: limpiarCodigo(buscarColumna(row, ['EAN'])),
      dun: limpiarCodigo(buscarColumna(row, ['DUN'])),
      factor: limpiarFactor(buscarColumna(row, ['Factor']))
    });
  }

  if (!nuevosProductos.length) {
    throw new Error('No se encontraron filas válidas (revisá que exista una columna "SKU").');
  }

  return nuevosProductos;
}

function buscarProducto(codigo, concepto) {
  if (codigo) {
    const p = indicePorSku.get(normalizar(codigo));
    if (p) return p;
  }
  if (concepto) {
    const p = indicePorNombre.get(normalizar(concepto));
    if (p && p !== 'AMBIGUO') return p;
  }
  return null;
}

// Cuando se empaqueta con pkg, __dirname apunta al snapshot; usamos la carpeta
// real del ejecutable para poder leer/escribir config.json y para servir /public.
const APP_DIR = process.pkg ? path.dirname(process.execPath) : __dirname;
const CONFIG_PATH = path.join(APP_DIR, 'config.json');
const ARMADOS_PATH = path.join(APP_DIR, 'armados.json');
const ANULACIONES_PATH = path.join(APP_DIR, 'anulaciones.json');
const CLIENTES_CACHE_PATH = path.join(APP_DIR, 'clientes_cache.json');
const PUBLIC_DIR = path.join(__dirname, 'public');
const LOGO_PATH = path.join(APP_DIR, 'assets', 'logo_suprabond.png');
const TEMP_DIR = path.join(os.tmpdir(), 'picking-contabilium-etiquetas');

const BASE_URL = 'https://rest.contabilium.com.uy';

// Contabilium UY está detrás de Cloudflare y hay que identificarse: sin
// User-Agent propio, Cloudflare puede contestar una página HTML de error en
// vez de la API, y el mensaje que llega es un 400 que parece "credenciales
// mal". Los demás proyectos de GSU ya mandan el suyo.
const USER_AGENT = 'GSU-Picking/1.0';
const PORT = 3000;

// Por defecto la app escucha SOLO en la propia PC. Si en el depósito la
// quieren usar desde otra máquina de la red, agregar "host": "0.0.0.0" en
// config.json — pero ojo, en ese caso cualquiera que llegue al puerto 3000
// entra a la pantalla de login.
const HOST_DEFECTO = '127.0.0.1';

// Logo del encabezado de la etiqueta (se carga una vez al arrancar)
let logoBase64 = null;
try {
  logoBase64 = fs.readFileSync(LOGO_PATH).toString('base64');
} catch {
  console.log('  ⚠ No se encontró el logo en assets/logo_suprabond.png; se usará el encabezado de texto.');
}

// --- Pedidos armados (persistencia + consulta) ---
let armados = [];

function cargarArmadosInicial() {
  armados = leerJsonSeguro(ARMADOS_PATH, [], Array.isArray);
}

function guardarArmadosDisco() {
  escribirJsonAtomico(ARMADOS_PATH, armados);
}

// Normaliza el detalle de lo escaneado que manda el navegador. Guardamos una
// línea por producto con lo pedido y lo realmente contado, porque es lo que va
// a necesitar el facturador para emitir por lo que salió y no por lo que decía
// la orden. Las líneas de combo quedan marcadas: en la orden son un solo
// renglón, acá están abiertas en sus componentes.
// El motivo del faltante viaja acá adentro, no en una columna nueva del
// buzón: `items_json` ya cruza a la planilla y el facturador ya lo lee para
// pintar "pedido vs. preparado". Una columna nueva obligaría a migrar el
// encabezado de un log append-only con las dos puntas desplegadas por
// separado — el depósito actualiza a mano y la nube no.
function normalizarItemsArmado(items) {
  if (!Array.isArray(items)) return [];
  return items.slice(0, 500).map(it => {
    const pedido = Number(it && it.pedido) || 0;
    const escaneado = Number(it && it.escaneado) || 0;
    const item = {
      codigo: it && it.codigo ? String(it.codigo) : null,
      concepto: it && it.concepto ? String(it.concepto).slice(0, 200) : '',
      pedido,
      escaneado,
      combo: !!(it && it.combo),
      // Se contó a mano porque el producto no tiene código de barra en el
      // catálogo. No es un faltante: la mercadería salió completa.
      contadoAMano: !!(it && it.contadoAMano)
    };
    // Solo las líneas que salieron de menos llevan motivo. Guardamos el
    // código Y la etiqueta: el código para contar, la etiqueta para que la
    // planilla se entienda sin abrir el programa.
    if (escaneado < pedido && it && CODIGOS_MOTIVO.has(it.motivo)) {
      item.motivo = it.motivo;
      item.motivoTexto = etiquetaMotivo(it.motivo);
      const nota = it.motivoNota ? String(it.motivoNota).trim().slice(0, 200) : '';
      if (nota) item.motivoNota = nota;
    }
    return item;
  });
}

// Peso de cada bulto, en kilos. Lo pidió Gabriel Parodi (21/10/2026): hoy se
// anota a mano en la nota de pedido y se usa para controlar la factura del
// transporte y rastrear faltantes. Devuelve null si algo no cierra, para que
// el endpoint lo rechace en vez de guardar un peso a medias.
const KILOS_MAX_POR_BULTO = 1000;
function normalizarKilosBultos(kilosBultos, bultos) {
  if (!Array.isArray(kilosBultos) || kilosBultos.length !== Number(bultos)) return null;
  const kilos = kilosBultos.map(k => Number(String(k).replace(',', '.')));
  if (kilos.some(k => !Number.isFinite(k) || k <= 0 || k > KILOS_MAX_POR_BULTO)) return null;
  // Al gramo: la balanza del depósito no da más que eso, y así la suma no
  // arrastra decimales de coma flotante ("12.499999").
  return kilos.map(k => Math.round(k * 1000) / 1000);
}

function sumarKilos(kilosBultos) {
  return Math.round(kilosBultos.reduce((s, k) => s + k, 0) * 1000) / 1000;
}

function registrarArmado({ orderId, numeroOrden, fechaOrden, bultos, kilosBultos, lineas, unidades, idCliente, usuarioArmado, verificado, items, autorizadoPor }) {
  orderId = String(orderId);
  const timestamp = new Date().toISOString();
  const existente = armados.findIndex(a => a.orderId === orderId);
  const detalle = normalizarItemsArmado(items);
  const registro = {
    orderId, numeroOrden, fechaOrden, bultos, lineas, unidades, idCliente,
    kilosBultos, kilos: sumarKilos(kilosBultos),
    usuarioArmado, timestamp, verificado: !!verificado,
    items: detalle,
    // Se despachó exactamente lo pedido. Desde la v1.3 puede ser false: el
    // faltante se cierra con motivo por línea y autorización de un
    // supervisor. El facturador usa esto para NO facturarlo solo.
    completo: detalle.length > 0 && detalle.every(i => i.escaneado === i.pedido),
    // Usuario supervisor que autorizó el faltante. Vacío si salió completo.
    autorizadoPor: autorizadoPor || '',
    // Todavía no llegó al buzón del facturador. Lo pone en true
    // `sincronizarArmados()` cuando el envío se confirma.
    enviado: false
  };
  if (existente >= 0) armados[existente] = registro;
  else armados.push(registro);
  guardarArmadosDisco();
  return registro;
}

function registrarImpresion(orderId, usuarioImpresion) {
  orderId = String(orderId);
  const idx = armados.findIndex(a => a.orderId === orderId);
  if (idx >= 0) {
    armados[idx].usuarioImpresion = usuarioImpresion;
    armados[idx].fechaImpresion = new Date().toISOString();
    guardarArmadosDisco();
  }
}

// --- Anulación de un armado ---
//
// Antes "Deshacer" borraba el armado de este disco y nada más: el facturador
// ya lo tenía en el buzón y el pedido seguía en la cola de administración,
// listo para facturarse. Ahora anular deja un evento `anulado` que viaja al
// buzón igual que los armados (con reintentos) y saca el pedido de la cola
// hasta que se lo vuelva a armar. Lo pidió Gabriel Parodi por la NP 12773.
//
// La anulación se encola SIEMPRE, aunque el armado parezca no haber llegado
// al buzón: puede estar viajando en este mismo momento, y un `anulado` de
// más es inofensivo (el facturador lo ignora si no hay armado).
const MOTIVOS_ANULACION = [
  { codigo: 'cliente_cancelo', etiqueta: 'El cliente canceló el pedido' },
  { codigo: 'pedido_modificado', etiqueta: 'Se modificó el pedido: se vuelve a armar' },
  { codigo: 'error_armado', etiqueta: 'Error de armado' },
  { codigo: 'otro', etiqueta: 'Otro' }
];

let anulaciones = [];

function cargarAnulacionesInicial() {
  anulaciones = leerJsonSeguro(ANULACIONES_PATH, [], Array.isArray);
}

function guardarAnulacionesDisco() {
  escribirJsonAtomico(ANULACIONES_PATH, anulaciones);
}

function anularArmado(orderId, { autorizadoPor, motivo, nota }) {
  orderId = String(orderId);
  const armado = armados.find(a => a.orderId === orderId);
  if (!armado) return null;
  const etiqueta = (MOTIVOS_ANULACION.find(m => m.codigo === motivo) || {}).etiqueta || motivo;
  const anulacion = {
    orderId,
    numeroOrden: armado.numeroOrden || '',
    fechaOrden: armado.fechaOrden || '',
    idCliente: armado.idCliente == null ? '' : String(armado.idCliente),
    timestamp: new Date().toISOString(),
    autorizadoPor,
    motivo: etiqueta + (nota ? ` — ${nota}` : ''),
    // Lo que se anuló, para poder reconstruirlo si hiciera falta.
    armadoAnulado: { timestamp: armado.timestamp, bultos: armado.bultos, usuarioArmado: armado.usuarioArmado },
    enviado: false
  };
  // Primero se guarda la anulación y después se borra el armado: si la PC se
  // apaga en el medio, queda un armado de más en pantalla (se ve y se vuelve
  // a anular), nunca un armado borrado sin su aviso al facturador.
  anulaciones.push(anulacion);
  guardarAnulacionesDisco();
  armados = armados.filter(a => a.orderId !== orderId);
  guardarArmadosDisco();
  return anulacion;
}

// El timestamp se guarda en UTC (ISO), pero el depósito razona en hora de
// Uruguay (UTC−3). Si filtráramos por la fecha del ISO, un armado del viernes
// 21:30 quedaría archivado como del sábado — y encima el Excel muestra la
// hora local, así que el reporte se contradecía con su propio filtro.
// toLocaleString('es-AR') formatea en 12 horas y, en las versiones actuales de
// Node, se come el "p. m.": un armado de las 19:02 salía impreso como
// "07:02:45" en el Excel. Formateamos a mano para no depender del ICU de turno.
function formatearFechaHoraLocal(iso) {
  const d = new Date(iso);
  if (isNaN(d.getTime())) return '-';
  const dd = String(d.getDate()).padStart(2, '0');
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const hh = String(d.getHours()).padStart(2, '0');
  const mi = String(d.getMinutes()).padStart(2, '0');
  return `${dd}/${mm}/${d.getFullYear()} ${hh}:${mi}`;
}

function fechaLocalISO(iso) {
  const d = new Date(iso);
  if (isNaN(d.getTime())) return '';
  const local = new Date(d.getTime() - d.getTimezoneOffset() * 60000);
  return local.toISOString().slice(0, 10); // YYYY-MM-DD en hora local
}

function consultarArmados({ numeroOrden, fechaDesde, fechaHasta }) {
  let resultado = [...armados];
  if (numeroOrden) {
    const buscado = numeroOrden.trim().toLowerCase();
    resultado = resultado.filter(a => (a.numeroOrden || '').toLowerCase().includes(buscado));
  }
  if (fechaDesde) {
    resultado = resultado.filter(a => fechaLocalISO(a.timestamp) >= fechaDesde);
  }
  if (fechaHasta) {
    resultado = resultado.filter(a => fechaLocalISO(a.timestamp) <= fechaHasta);
  }
  return resultado.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
}

// --- Envío al facturador (buzón en Google Sheets) ---
//
// El armado se guarda SIEMPRE primero en disco y recién después se intenta
// mandar. Si el envío falla, el registro queda marcado `enviado: false` y se
// reintenta solo: al arrancar, cada 5 minutos, y cada vez que se confirma un
// armado nuevo. El depósito nunca queda trabado por un problema de internet.
//
// Reenviar de más es inofensivo: el buzón es un log de eventos y el
// facturador se queda con uno solo por orden. Perder un envío no lo es —
// ese pedido no le aparece nunca a quien factura.
//
// La autenticación es con un Service Account propio, cuyo archivo va al lado
// del ejecutable (`buzon-sa.json`). Ese service account tiene acceso a UNA
// sola planilla, la del buzón: si esta PC se pierde, no se llega desde acá a
// las planillas de comisiones ni a los logs de facturación.
//
// Se firma el token a mano con el módulo `crypto` de Node en vez de usar las
// librerías de Google, para no sumarle dependencias al .exe. Son 40 líneas y
// el protocolo (JWT firmado con RS256 → access token) no cambia nunca.
const SYNC_INTERVALO_MS = 5 * 60 * 1000;
const SYNC_LOTE_MAX = 50;
const BUZON_SA_PATH = path.join(APP_DIR, 'buzon-sa.json');
const BUZON_TAB = 'armados';
const BUZON_COLUMNAS = [
  'timestamp', 'fecha_local', 'evento', 'id_orden', 'numero_orden',
  'fecha_orden', 'id_cliente', 'bultos', 'lineas', 'unidades', 'usuario',
  'completo', 'verificado', 'items_json', 'id_comprobante', 'numero_factura',
  'cae', 'observacion',
  // v1.7.0. Al final a propósito: las filas viejas no las traen y el
  // facturador lee por nombre de columna.
  'kilos', 'kilos_bultos'
];

let sincronizando = false;
let sincronizacionUltimoError = null;
let googleToken = null;
let googleTokenExpira = 0;

// La planilla del buzón puede venir de config.json (cargada desde la app) o
// de un archivo `buzon-sheet.txt` que viaja en el paquete de actualización.
// El archivo existe para que quien instala en el depósito no tenga que pegar
// a mano una dirección larga: es el paso más fácil de errar de toda la
// instalación, y el más difícil de diagnosticar después.
function extraerSheetId(texto) {
  const limpio = (texto || '').trim();
  if (!limpio) return '';
  const desdeUrl = limpio.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  const id = desdeUrl ? desdeUrl[1] : limpio;
  return /^[a-zA-Z0-9_-]{20,}$/.test(id) ? id : '';
}

function sheetIdDelBuzon() {
  const cfg = leerConfig() || {};
  if (cfg.sheetId) return cfg.sheetId;
  try {
    return extraerSheetId(fs.readFileSync(path.join(APP_DIR, 'buzon-sheet.txt'), 'utf8'));
  } catch {
    return '';
  }
}

function leerServiceAccountBuzon() {
  try {
    const sa = JSON.parse(fs.readFileSync(BUZON_SA_PATH, 'utf8'));
    if (!sa.client_email || !sa.private_key) return null;
    return sa;
  } catch {
    return null;
  }
}

function base64url(buf) {
  return Buffer.from(buf).toString('base64')
    .replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

// Intercambia el Service Account por un access token de Google (OAuth2
// "JWT bearer"). El token dura una hora; lo cacheamos con un minuto de
// margen para no pedir uno por cada envío.
async function obtenerTokenGoogle(sa) {
  const ahora = Math.floor(Date.now() / 1000);
  if (googleToken && ahora < googleTokenExpira - 60) return googleToken;

  const header = { alg: 'RS256', typ: 'JWT' };
  const claims = {
    iss: sa.client_email,
    scope: 'https://www.googleapis.com/auth/spreadsheets',
    aud: sa.token_uri || 'https://oauth2.googleapis.com/token',
    iat: ahora,
    exp: ahora + 3600
  };

  const sinFirma = `${base64url(JSON.stringify(header))}.${base64url(JSON.stringify(claims))}`;
  const firma = crypto.createSign('RSA-SHA256').update(sinFirma).sign(sa.private_key);
  const jwt = `${sinFirma}.${base64url(firma)}`;

  const resp = await fetch(claims.aud, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
      assertion: jwt
    })
  });

  const datos = await resp.json().catch(() => ({}));
  if (!resp.ok || !datos.access_token) {
    throw new Error(
      `Google rechazó las credenciales del buzón (${resp.status}): ` +
      `${datos.error_description || datos.error || 'sin detalle'}`
    );
  }

  googleToken = datos.access_token;
  googleTokenExpira = ahora + (datos.expires_in || 3600);
  return googleToken;
}

async function googleFetch(url, opciones, token) {
  const resp = await fetch(url, {
    ...opciones,
    headers: {
      ...(opciones && opciones.headers),
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json'
    }
  });
  const datos = await resp.json().catch(() => ({}));
  if (!resp.ok) {
    const msg = (datos.error && datos.error.message) || `HTTP ${resp.status}`;
    throw new Error(msg);
  }
  return datos;
}

// Crea la pestaña y su encabezado si todavía no existen, para que la planilla
// del buzón se pueda estrenar vacía sin que nadie prepare nada a mano.
async function asegurarTabBuzon(sheetId, token) {
  const meta = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}?fields=sheets.properties.title`,
    { method: 'GET' }, token
  );
  const existe = (meta.sheets || []).some(
    s => s.properties && s.properties.title === BUZON_TAB
  );

  if (!existe) {
    await googleFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}:batchUpdate`,
      { method: 'POST', body: JSON.stringify({ requests: [{ addSheet: { properties: { title: BUZON_TAB } } }] }) },
      token
    );
  }

  // La planilla pudo nacer con menos columnas que el encabezado actual.
  // Escribir fuera de la grilla da 400, así que primero se agranda.
  const grilla = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}?fields=sheets.properties`,
    { method: 'GET' }, token
  );
  const hoja = (grilla.sheets || []).find(s => s.properties && s.properties.title === BUZON_TAB);
  const columnas = hoja && hoja.properties.gridProperties ? hoja.properties.gridProperties.columnCount : 0;
  if (hoja && columnas < BUZON_COLUMNAS.length) {
    await googleFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}:batchUpdate`,
      { method: 'POST', body: JSON.stringify({ requests: [{ appendDimension: {
        sheetId: hoja.properties.sheetId, dimension: 'COLUMNS',
        length: BUZON_COLUMNAS.length - columnas
      } }] }) },
      token
    );
  }

  const encabezado = await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}/values/${BUZON_TAB}!A1:Z1`,
    { method: 'GET' }, token
  );
  const actual = (encabezado.values && encabezado.values[0]) || [];
  // Vacío, o de una versión anterior con menos columnas: se reescribe
  // entero. Las columnas viejas no cambian de lugar, solo se suman al final.
  if (actual.length < BUZON_COLUMNAS.length) {
    await googleFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}/values/${BUZON_TAB}!A1?valueInputOption=RAW`,
      { method: 'PUT', body: JSON.stringify({ values: [BUZON_COLUMNAS] }) },
      token
    );
  }
}

async function enviarFilasAlBuzon(sheetId, sa, filas) {
  const token = await obtenerTokenGoogle(sa);
  await asegurarTabBuzon(sheetId, token);

  const valores = filas.map(f => BUZON_COLUMNAS.map(c => {
    const v = f[c];
    return (v === null || v === undefined) ? '' : String(v);
  }));

  // RAW y no USER_ENTERED: el número de orden viene con ceros a la izquierda
  // ("00012036") y USER_ENTERED lo guardaría como 12036, rompiendo el cruce
  // contra Contabilium del otro lado.
  await googleFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${sheetId}/values/${BUZON_TAB}!A1:append` +
    `?valueInputOption=RAW&insertDataOption=INSERT_ROWS`,
    { method: 'POST', body: JSON.stringify({ values: valores }) },
    token
  );
}

function armadoAFilaBuzon(a) {
  return {
    timestamp: a.timestamp,
    fecha_local: fechaLocalISO(a.timestamp),
    evento: 'armado',
    id_orden: a.orderId,
    numero_orden: a.numeroOrden || '',
    fecha_orden: a.fechaOrden || '',
    id_cliente: a.idCliente == null ? '' : String(a.idCliente),
    bultos: a.bultos == null ? '' : String(a.bultos),
    lineas: a.lineas == null ? '' : String(a.lineas),
    unidades: a.unidades == null ? '' : String(a.unidades),
    usuario: a.usuarioArmado || '',
    completo: a.completo ? 'SI' : 'NO',
    verificado: a.verificado ? 'SI' : 'NO',
    items_json: JSON.stringify(a.items || []).slice(0, 45000),
    id_comprobante: '',
    numero_factura: '',
    cae: '',
    // En los eventos `armado` esta columna venía siempre vacía (el
    // facturador la usa para la adenda al emitir). La aprovechamos para que
    // en la planilla se lea de un vistazo quién dejó salir el pedido
    // incompleto, sin tener que abrir el items_json.
    observacion: a.autorizadoPor ? `Faltante autorizado por ${a.autorizadoPor}` : '',
    // Con punto decimal y sin unidad, para que se pueda sumar en la planilla.
    kilos: a.kilos == null ? '' : String(a.kilos),
    kilos_bultos: Array.isArray(a.kilosBultos) ? a.kilosBultos.join(';') : ''
  };
}

function anulacionAFilaBuzon(n) {
  return {
    timestamp: n.timestamp,
    fecha_local: fechaLocalISO(n.timestamp),
    evento: 'anulado',
    id_orden: n.orderId,
    numero_orden: n.numeroOrden || '',
    fecha_orden: n.fechaOrden || '',
    id_cliente: n.idCliente || '',
    usuario: n.autorizadoPor || '',
    observacion: `Anulado: ${n.motivo}`
  };
}

function anulacionesPendientesDeEnvio() {
  return anulaciones.filter(n => n.enviado !== true);
}

function armadosPendientesDeEnvio() {
  return armados.filter(a => a.enviado !== true);
}

// Devuelve {ok, enviados, error}. Nunca lanza: la llaman handlers que no
// se pueden romper por esto.
async function sincronizarArmados() {
  const sheetId = sheetIdDelBuzon();
  const sa = leerServiceAccountBuzon();
  if (!sheetId || !sa) {
    return { ok: false, enviados: 0, error: 'sin_configurar' };
  }
  if (sincronizando) return { ok: true, enviados: 0, error: null };

  const pendientes = armadosPendientesDeEnvio().slice(0, SYNC_LOTE_MAX);
  const anulPendientes = anulacionesPendientesDeEnvio().slice(0, SYNC_LOTE_MAX);
  if (!pendientes.length && !anulPendientes.length) {
    sincronizacionUltimoError = null;
    return { ok: true, enviados: 0, error: null };
  }

  sincronizando = true;
  try {
    // Una sola escritura para los dos tipos de evento. El orden entre ellos
    // lo decide el timestamp de cada fila, no el orden de llegada.
    await enviarFilasAlBuzon(sheetId, sa, [
      ...pendientes.map(armadoAFilaBuzon),
      ...anulPendientes.map(anulacionAFilaBuzon)
    ]);

    // Se marca por identidad del registro y no por orderId: si mientras se
    // enviaba se anuló y se volvió a armar la misma orden, el armado nuevo
    // todavía no viajó y tiene que quedar pendiente.
    const armadosEnviados = new Set(pendientes);
    for (const a of armados) {
      if (armadosEnviados.has(a)) a.enviado = true;
    }
    guardarArmadosDisco();
    for (const n of anulPendientes) n.enviado = true;
    if (anulPendientes.length) guardarAnulacionesDisco();
    sincronizacionUltimoError = null;
    const total = pendientes.length + anulPendientes.length;
    console.log(`  ✔ Enviados al facturador: ${pendientes.length} armado(s), ${anulPendientes.length} anulación(es).`);
    return { ok: true, enviados: total, error: null };
  } catch (err) {
    sincronizacionUltimoError = err.message;
    console.log(`  ⚠ No se pudo enviar al facturador (${err.message}). Queda pendiente y se reintenta solo.`);
    return { ok: false, enviados: 0, error: err.message };
  } finally {
    sincronizando = false;
  }
}

function cfg_tieneSheetId() {
  const cfg = leerConfig() || {};
  return !!cfg.sheetId;
}

function estadoSincronizacion() {
  const sheetId = sheetIdDelBuzon();
  const sa = leerServiceAccountBuzon();
  return {
    configurado: !!(sheetId && sa),
    sheetId,
    credencialCargada: !!sa,
    credencialEmail: sa ? sa.client_email : '',
    // La carpeta donde la app busca buzon-sa.json y buzon-sheet.txt. Va a la
    // pantalla porque el error más común al actualizar es dejar esos archivos
    // en otro lado —"Extraer todo" de Windows los mete en una subcarpeta con
    // el nombre del ZIP— y "falta el archivo" sin decir DÓNDE lo busca no se
    // puede diagnosticar, menos por teléfono con el depósito.
    carpeta: APP_DIR,
    hojaEnArchivo: !cfg_tieneSheetId(),
    pendientes: armadosPendientesDeEnvio().length + anulacionesPendientesDeEnvio().length,
    ultimoError: sincronizacionUltimoError
  };
}

// --- Config (credenciales + usuarios) ---
// Ojo: acá viven también los usuarios de la app, así que perder este archivo
// obliga a reconfigurar todo. Va con el mismo respaldo que el resto.
function leerConfig() {
  return leerJsonSeguro(CONFIG_PATH, null, d => d && typeof d === 'object');
}
function guardarConfig(cfg) {
  escribirJsonAtomico(CONFIG_PATH, cfg);
}

// --- Faltantes: motivos y autorización ---
//
// La lista la definió Gabriel Parodi (2026-08-10). Son botones y no un campo
// de texto a propósito: en un depósito un cuadro para escribir termina vacío
// o con "falta". El código viaja al buzón adentro de items_json, así que
// agregar un motivo acá NO cambia el formato de la planilla.
const MOTIVOS_FALTANTE = [
  { codigo: 'stock', etiqueta: 'Faltante de stock' },
  { codigo: 'no_apto', etiqueta: 'No apto para despachar' },
  { codigo: 'vencido', etiqueta: 'Producto vencido' },
  { codigo: 'otro', etiqueta: 'Otro motivo' }
];
const CODIGOS_MOTIVO = new Set(MOTIVOS_FALTANTE.map(m => m.codigo));

function etiquetaMotivo(codigo) {
  const m = MOTIVOS_FALTANTE.find(x => x.codigo === codigo);
  return m ? m.etiqueta : '';
}

// --- Usuarios y sesiones ---
const crypto = require('crypto');

function hashPassword(password, salt) {
  salt = salt || crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(password, salt, 64).toString('hex');
  return { salt, hash };
}

function verificarPassword(password, salt, hashGuardado) {
  const { hash } = hashPassword(password, salt);
  return hash === hashGuardado;
}

function leerUsuarios() {
  const cfg = leerConfig();
  return (cfg && cfg.usuarios) || [];
}

function guardarUsuarios(usuarios) {
  const cfg = leerConfig() || {};
  guardarConfig({ ...cfg, usuarios });
}

// Cerrar un pedido con menos de lo pedido es lo que después dispara la
// factura por menos, así que lo tiene que autorizar un supervisor (Gabriel
// Parodi, 2026-08-10). Todo lo demás lo hace cualquiera.
function rolDe(usuario) {
  const u = leerUsuarios().find(x => x.usuario.toLowerCase() === String(usuario || '').toLowerCase());
  return u && u.rol === 'supervisor' ? 'supervisor' : 'operario';
}

function esSupervisor(usuario) {
  return rolDe(usuario) === 'supervisor';
}

// ¿Alguien definió los roles a mano en esta instalación?
//
// Mientras sea false, la app viene de una versión sin roles y NO sabe quién
// es supervisor. No lo puede adivinar: la 1.3.0 lo intentó con "el primero de
// la lista es quien instaló la app" y en el depósito el primer usuario es
// Jesica, que es la que usa la app todos los días — así que el que administra
// quedó afuera de la administración, sin forma de arreglarlo desde la app.
function rolesDefinidos() {
  const cfg = leerConfig() || {};
  return cfg.rolesDefinidos === true;
}

function marcarRolesDefinidos() {
  const cfg = leerConfig() || {};
  if (cfg.rolesDefinidos !== true) guardarConfig({ ...cfg, rolesDefinidos: true });
}

// Migración de las instalaciones sin roles (previas a la 1.3) y de las que
// quedaron con los roles repartidos por la regla vieja de la 1.3.0/1.3.1.
//
// Todos quedan supervisores, que es exactamente lo que podían hacer antes:
// hasta la 1.3 cualquier usuario hacía cualquier cosa. Así nadie pierde
// acceso y, sobre todo, nadie queda encerrado afuera. El control se cierra
// cuando una persona decide quién es quién en la pantalla de Usuarios, y
// hasta que eso pase la app lo avisa en pantalla.
//
// Preferir que quede abierto y visible antes que cerrado sobre la persona
// equivocada: de lo segundo no se sale sin editar config.json a mano en la
// PC del depósito.
function migrarRolesSiHaceFalta() {
  const cfg = leerConfig() || {};
  if (cfg.rolesDefinidos !== undefined) return;

  const usuarios = leerUsuarios();
  if (!usuarios.length) return;

  usuarios.forEach(u => { u.rol = 'supervisor'; });
  guardarConfig({ ...cfg, usuarios, rolesDefinidos: false });
  console.log(`  ℹ Actualización a roles: ${usuarios.map(u => u.usuario).join(', ')} quedaron todos como supervisores.`);
  console.log('    Definí quién es supervisor y quién operario en la pantalla de Usuarios.');
}

function crearUsuario(usuario, password, rol) {
  const usuarios = leerUsuarios();
  if (usuarios.some(u => u.usuario.toLowerCase() === usuario.toLowerCase())) {
    throw new Error('Ya existe un usuario con ese nombre.');
  }
  const { salt, hash } = hashPassword(password);
  usuarios.push({ usuario, salt, hash, rol: rol === 'supervisor' ? 'supervisor' : 'operario' });
  guardarUsuarios(usuarios);
}

function cantidadDeSupervisores(usuarios) {
  return usuarios.filter(u => u.rol === 'supervisor').length;
}

function cambiarRol(usuario, rol) {
  const usuarios = leerUsuarios();
  const u = usuarios.find(x => x.usuario.toLowerCase() === String(usuario || '').toLowerCase());
  if (!u) throw new Error('Ese usuario no existe.');
  const nuevo = rol === 'supervisor' ? 'supervisor' : 'operario';
  // Quedarse sin supervisores deja la app sin nadie que pueda autorizar un
  // faltante ni crear usuarios, y de esa no se sale sin editar config.json
  // a mano en la PC del depósito.
  if (u.rol === 'supervisor' && nuevo !== 'supervisor' && cantidadDeSupervisores(usuarios) <= 1) {
    throw new Error('Tiene que quedar al menos un supervisor. Nombrá otro antes de sacarle el rol a este.');
  }
  u.rol = nuevo;
  guardarUsuarios(usuarios);
  marcarRolesDefinidos();
  return nuevo;
}

// El paquete de actualización puede traer un supervisor ya creado, para que
// ninguna instalación quede sin alguien que pueda autorizar un faltante.
//
// Viaja en `usuario-inicial.json`, al lado del .exe, y **ya viene hasheado**:
// la contraseña en claro no queda ni en el repo (que es público) ni en el
// disco de la PC del depósito. El archivo lo genera `npm run paquete`.
//
// Solo CREA lo que falta: si el usuario ya existe no lo toca, así una
// actualización nunca le pisa la contraseña a alguien que ya la cambió.
// Las credenciales de Contabilium pueden venir en el paquete, igual que la
// credencial del buzón, para que la instalación no tenga ningún paso de
// configuración. Nadie del depósito tiene por qué tipear un email y una API
// Key: es el paso más fácil de errar y el más difícil de diagnosticar.
//
// Se adoptan si el config no las tiene, o si las que tiene NO FUNCIONAN —
// así una instalación que quedó con basura adentro (en el depósito quedó el
// usuario de la app en el campo del email) se arregla sola al actualizar.
async function adoptarCredencialesDelPaqueteSiHaceFalta() {
  let paquete;
  try {
    paquete = JSON.parse(fs.readFileSync(path.join(APP_DIR, 'contabilium.json'), 'utf8'));
  } catch {
    return;
  }
  if (!paquete || !paquete.clientId || !paquete.clientSecret) return;

  const cfg = leerConfig() || {};
  if (cfg.clientId && cfg.clientSecret) {
    const actuales = await probarCredenciales(cfg.clientId, cfg.clientSecret);
    if (actuales.ok) return;
    console.log(`  ⚠ Las credenciales guardadas no funcionan (${actuales.error})`);
  }

  const nuevas = await probarCredenciales(paquete.clientId, paquete.clientSecret);
  if (!nuevas.ok) {
    console.log(`  ⚠ Las credenciales del paquete tampoco funcionan: ${nuevas.error}`);
    return;
  }

  guardarConfig({ ...cfg, clientId: paquete.clientId, clientSecret: paquete.clientSecret });
  cachedToken = null;
  tokenExpiresAt = 0;
  console.log(`  ℹ Credenciales de Contabilium tomadas del paquete (${paquete.clientId}).`);
}

function crearUsuarioInicialSiHaceFalta() {
  let inicial;
  try {
    inicial = JSON.parse(fs.readFileSync(path.join(APP_DIR, 'usuario-inicial.json'), 'utf8'));
  } catch {
    return;
  }
  if (!inicial || !inicial.usuario || !inicial.salt || !inicial.hash) return;

  const usuarios = leerUsuarios();
  if (usuarios.some(u => u.usuario.toLowerCase() === String(inicial.usuario).toLowerCase())) return;

  const habiaUsuarios = usuarios.length > 0;
  usuarios.push({
    usuario: String(inicial.usuario),
    salt: String(inicial.salt),
    hash: String(inicial.hash),
    rol: inicial.rol === 'operario' ? 'operario' : 'supervisor'
  });
  guardarUsuarios(usuarios);
  console.log(`  ℹ Usuario ${inicial.usuario} creado como supervisor (venía en el paquete).`);

  // Instalación nueva: es el único usuario y es supervisor, no hay nada que
  // definir. Si ya había usuarios, sigue faltando decidir quién es quién —
  // que exista GABI no lo resuelve.
  if (!habiaUsuarios) marcarRolesDefinidos();
}

function eliminarUsuario(usuario) {
  const usuarios = leerUsuarios();
  const u = usuarios.find(x => x.usuario.toLowerCase() === String(usuario || '').toLowerCase());
  if (u && u.rol === 'supervisor' && cantidadDeSupervisores(usuarios) <= 1) {
    throw new Error('Es el único supervisor. Nombrá otro antes de eliminarlo.');
  }
  guardarUsuarios(usuarios.filter(x => x.usuario.toLowerCase() !== String(usuario || '').toLowerCase()));
}

// Devuelve el usuario (con su rol) o null. Antes devolvía un booleano; el
// rol hace falta para autorizar faltantes, y resolverlo acá evita leer
// config.json dos veces por login.
function autenticar(usuario, password) {
  const usuarios = leerUsuarios();
  const u = usuarios.find(x => x.usuario.toLowerCase() === (usuario || '').toLowerCase());
  if (!u) return null;
  if (!verificarPassword(password, u.salt, u.hash)) return null;
  return { usuario: u.usuario, rol: u.rol === 'supervisor' ? 'supervisor' : 'operario' };
}

// Sesiones en memoria: token -> { usuario, creado, ultimoUso }
const sesiones = new Map();

// Caducan a las 12 h SIN USO (no desde el login), para que no se corte a
// mitad de un turno pero tampoco quede una sesión abierta para siempre.
const SESION_TTL_MS = 12 * 60 * 60 * 1000;

function crearSesion(usuario) {
  const token = crypto.randomBytes(24).toString('hex');
  const ahora = Date.now();
  sesiones.set(token, { usuario, creado: ahora, ultimoUso: ahora });
  return token;
}

function usuarioDeSesion(token) {
  const s = sesiones.get(token);
  if (!s) return null;
  if (Date.now() - s.ultimoUso > SESION_TTL_MS) {
    sesiones.delete(token);
    return null;
  }
  s.ultimoUso = Date.now();
  return s.usuario;
}

function cerrarSesion(token) {
  sesiones.delete(token);
}

// --- Token (cache en memoria) ---
let cachedToken = null;
let tokenExpiresAt = 0;

// Pide un token con credenciales sueltas, sin tocar el config ni la caché.
// Sirve para probarlas ANTES de guardarlas: guardar algo que no funciona y
// enterarse recién al apretar "Actualizar" es cómo terminó el depósito con
// el nombre de usuario de la app metido en el campo del email.
async function probarCredenciales(clientId, clientSecret) {
  const body = new URLSearchParams({
    grant_type: 'client_credentials',
    client_id: clientId,
    client_secret: clientSecret
  });
  let resp;
  try {
    resp = await fetch(`${BASE_URL}/token`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded',
        'User-Agent': USER_AGENT
      },
      body
    });
  } catch (err) {
    return { ok: false, error: `No se pudo contactar a Contabilium: ${err.message}` };
  }
  if (resp.ok) return { ok: true };

  let motivo = '';
  try {
    const txt = (await resp.text()).trim();
    if (/^\s*</.test(txt)) {
      motivo = ' La respuesta vino de Cloudflare, no de la API.';
    } else if (txt) {
      try {
        const j = JSON.parse(txt);
        motivo = ` ${j.error_description || j.error || txt.slice(0, 160)}`;
      } catch {
        motivo = ` ${txt.slice(0, 160)}`;
      }
    }
  } catch { /* da igual */ }

  return { ok: false, error: `Contabilium rechazó estas credenciales (${resp.status}).${motivo}` };
}

async function getToken() {
  const cfg = leerConfig();
  if (!cfg || !cfg.clientId || !cfg.clientSecret) {
    throw new Error('Faltan las credenciales de Contabilium. Configuralas primero.');
  }

  const now = Date.now();
  if (cachedToken && now < tokenExpiresAt - 5000) return cachedToken;

  const body = new URLSearchParams({
    grant_type: 'client_credentials',
    client_id: cfg.clientId,
    client_secret: cfg.clientSecret
  });

  const resp = await fetch(`${BASE_URL}/token`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      'User-Agent': USER_AGENT
    },
    body
  });

  if (!resp.ok) {
    // El cuerpo de la respuesta suele decir el motivo real (invalid_client,
    // por ejemplo). Sin eso, "revisá tus credenciales" no le dice a nadie
    // qué revisar, y encima el formulario para corregirlas estaba escondido.
    // El cuerpo puede ser JSON (el motivo real, tipo invalid_client) o una
    // página HTML de Cloudflare. Pegar el HTML en pantalla no ayuda a nadie.
    let detalle = '';
    try {
      const txt = (await resp.text()).trim();
      if (/^\s*</.test(txt)) {
        detalle = ' La respuesta no vino de la API sino de Cloudflare, el portero del sitio.';
      } else if (txt) {
        detalle = ` ${txt.slice(0, 160)}`;
      }
    } catch { /* da igual */ }

    if (resp.status === 429) {
      throw new Error(
        'Contabilium está rechazando por exceso de pedidos (429). ' +
        'Esperá un minuto y volvé a intentar.'
      );
    }

    // La caché puede tener un token viejo de credenciales que ya no sirven.
    cachedToken = null;
    tokenExpiresAt = 0;

    if (resp.status === 400 || resp.status === 401) {
      throw new Error(
        `Contabilium rechazó el email o la API Key (${resp.status}).${detalle} ` +
        `Corregilas con el botón "Credenciales", arriba a la izquierda.`
      );
    }
    throw new Error(`No se pudo autenticar con Contabilium (${resp.status}).${detalle}`);
  }

  const data = await resp.json();
  cachedToken = data.access_token;
  tokenExpiresAt = now + (data.expires_in ? data.expires_in * 1000 : 60 * 1000);
  return cachedToken;
}

const REINTENTOS_MAX = 3;
const ESPERA_BASE_MS = 800;

function esperar(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// Contabilium responde 429 cuando se le pega muy seguido (ya nos pasó en los
// otros proyectos contra la misma API). Reintenta respetando el Retry-After
// que manda el servidor, y también ante 5xx o cortes de red, que son
// transitorios. Un error definitivo sigue levantando excepción.
async function authedFetch(url, { intentos = REINTENTOS_MAX } = {}) {
  let ultimoError = null;

  for (let intento = 1; intento <= intentos; intento++) {
    let resp;
    try {
      const token = await getToken();
      resp = await fetch(url, {
        headers: { Authorization: `Bearer ${token}`, 'User-Agent': USER_AGENT }
      });
    } catch (err) {
      ultimoError = new Error(`No se pudo contactar a Contabilium: ${err.message}`);
      if (intento === intentos) throw ultimoError;
      await esperar(ESPERA_BASE_MS * intento);
      continue;
    }

    if (resp.ok) return resp.json();

    // Token vencido antes de lo previsto: lo tiramos y pedimos uno nuevo.
    if (resp.status === 401 && intento < intentos) {
      cachedToken = null;
      tokenExpiresAt = 0;
      continue;
    }

    if ((resp.status === 429 || resp.status >= 500) && intento < intentos) {
      const retryAfter = parseInt(resp.headers.get('retry-after') || '', 10);
      const espera = Number.isFinite(retryAfter)
        ? retryAfter * 1000
        : ESPERA_BASE_MS * Math.pow(2, intento - 1);
      console.log(`  … Contabilium respondió ${resp.status}; reintento ${intento + 1}/${intentos} en ${Math.round(espera / 1000)}s`);
      await esperar(espera);
      continue;
    }

    const text = await resp.text();
    throw new Error(`Error consultando Contabilium (${resp.status}): ${text}`);
  }

  throw ultimoError || new Error('No se pudo consultar Contabilium.');
}

async function fetchAllOrdenes(fechaDesde, fechaHasta) {
  const ordenes = [];
  let page = 1;
  while (true) {
    const url = `${BASE_URL}/api/ordenesVenta/search?fechaDesde=${fechaDesde}&fechaHasta=${fechaHasta}&page=${page}`;
    const data = await authedFetch(url);
    const items = data.Items || data.items || [];
    ordenes.push(...items);
    if (items.length < 50) break;
    page += 1;
  }
  return ordenes;
}

async function fetchOrdenDetalle(id) {
  return authedFetch(`${BASE_URL}/api/ordenesVenta/?id=${id}`);
}

// --- Combos (expansión de SKU compuestos para picking) ---
const conceptosCache = new Map();

async function obtenerConcepto(idConcepto) {
  if (conceptosCache.has(idConcepto)) return conceptosCache.get(idConcepto);
  const data = await authedFetch(`${BASE_URL}/api/conceptos/?id=${idConcepto}`);
  conceptosCache.set(idConcepto, data);
  return data;
}

// Un producto se puede escanear solo si el catálogo le conoce un EAN o un
// DUN. Los que no, hay que contarlos a mano — y el servidor usa esto para que
// "contado a mano" NO sea una puerta para saltearse el escaneo en un producto
// que sí tiene código.
function productoSinCodigo(codigo, concepto) {
  const prod = buscarProducto(codigo, concepto);
  return !prod || (!prod.ean && !prod.dun);
}

function construirItemPicking(codigo, concepto, cantidad, extra = {}) {
  const prod = buscarProducto(codigo, concepto);
  return {
    codigo,
    concepto,
    cantidad,
    ean: prod ? prod.ean : null,
    dun: prod ? prod.dun : null,
    factor: prod ? prod.factor : null,
    reconocido: !!prod,
    ...extra
  };
}

// Expande los items de una orden: si un item es un Combo ("C"), lo reemplaza
// por sus componentes reales (SKU y cantidad = cantidad del combo × cantidad
// del componente), para que se pueda pickear cada producto físico.
async function expandirItemsOrden(items) {
  const resultado = [];

  for (const it of items) {
    if (it.Tipo === 'C') {
      try {
        const combo = await obtenerConcepto(it.IdConcepto);
        const componentes = combo.Items || [];

        if (componentes.length) {
          for (const comp of componentes) {
            const cantidadTotal = (comp.Cantidad || 0) * (it.Cantidad || 0);
            const prodInfo = buscarProducto(comp.Codigo, null);
            const nombreComponente = prodInfo && prodInfo.nombre ? prodInfo.nombre : comp.Codigo;
            resultado.push(construirItemPicking(
              comp.Codigo,
              `${nombreComponente} (combo: ${it.Concepto})`,
              cantidadTotal,
              { esComponenteCombo: true, comboOrigen: it.Concepto }
            ));
          }
          continue;
        }
        console.log(`  ⚠ El combo "${it.Concepto}" (idConcepto=${it.IdConcepto}) no trajo componentes; se deja como línea simple.`);
      } catch (err) {
        console.log(`  ⚠ No se pudo expandir el combo "${it.Concepto}" (idConcepto=${it.IdConcepto}): ${err.message}. Se deja como línea simple.`);
      }
    }

    resultado.push(construirItemPicking(it.Codigo, it.Concepto, it.Cantidad));
  }

  return resultado;
}

// --- Clientes (para etiquetas de despacho) ---
let clientesPorId = new Map();
let clientesCargados = false;
let clientesUltimaActualizacion = 0;
let clientesCargando = null; // Promise en curso, para no disparar cargas en paralelo duplicadas

function cargarClientesDesdeDiscoSiExiste() {
  const raw = leerJsonSeguro(CLIENTES_CACHE_PATH, null, d => d && Array.isArray(d.clientes));
  if (!raw) return; // todavía no hay caché; se carga desde la API cuando haga falta
  clientesPorId = new Map();
  for (const c of raw.clientes) clientesPorId.set(String(c.Id), c);
  clientesCargados = true;
  clientesUltimaActualizacion = new Date(raw.actualizado).getTime() || 0;
  console.log(`  Clientes cargados desde caché en disco: ${clientesPorId.size} (actualizado ${raw.actualizado})`);
}

function guardarClientesDisco() {
  try {
    escribirJsonAtomico(CLIENTES_CACHE_PATH, {
      actualizado: new Date().toISOString(),
      clientes: Array.from(clientesPorId.values())
    });
  } catch (err) {
    console.log(`  ⚠ No se pudo guardar la caché de clientes en disco: ${err.message}`);
  }
}

const CLIENTES_CONCURRENCIA = 6;

async function cargarClientesInterno() {
  const nuevoMapa = new Map();
  let page = 1;
  let seguir = true;

  while (seguir) {
    const paginas = Array.from({ length: CLIENTES_CONCURRENCIA }, (_, i) => page + i);

    // IMPORTANTE: acá no se puede tragar el error de una página. Antes, si una
    // fallaba (un 429, un corte) se la trataba como página vacía, el barrido
    // cortaba ahí y se guardaba en disco un padrón incompleto como si estuviera
    // completo. El síntoma no dice nada útil: etiquetas con "Cliente no
    // identificado". Ahora, si una página falla después de sus reintentos,
    // abortamos el refresco entero y conservamos la caché anterior.
    const resultados = await Promise.all(
      paginas.map(p =>
        authedFetch(`${BASE_URL}/api/clientes/search?pageSize=500&page=${p}`)
          .then(data => data.Items || data.items || (Array.isArray(data) ? data : []))
          .catch(err => {
            throw new Error(`falló la página ${p} del padrón de clientes: ${err.message}`);
          })
      )
    );

    let algunaVacia = false;
    for (let i = 0; i < resultados.length; i++) {
      const items = resultados[i];
      for (const c of items) nuevoMapa.set(String(c.Id), c);
      console.log(`  Clientes: página ${paginas[i]} → ${items.length} registro(s)`);
      if (items.length === 0) algunaVacia = true; // fin real del padrón
    }

    if (algunaVacia) seguir = false;
    else page += CLIENTES_CONCURRENCIA;

    if (page > 2000) break; // salvaguarda para no loopear indefinidamente
  }

  clientesPorId = nuevoMapa;
  clientesCargados = true;
  clientesUltimaActualizacion = Date.now();
  console.log(`  Total de clientes cargados en caché: ${clientesPorId.size}`);
  guardarClientesDisco();
}

// Evita que dos pedidos simultáneos disparen dos cargas completas en paralelo
function cargarClientes() {
  if (!clientesCargando) {
    clientesCargando = cargarClientesInterno().finally(() => { clientesCargando = null; });
  }
  return clientesCargando;
}

// IDs que ya buscamos con la caché fresca y no aparecieron (típicamente
// contactos cargados como Proveedor). Sin esto, cada etiqueta de esos
// contactos vuelve a paginar el padrón entero.
const clientesNoEncontrados = new Set();

async function obtenerCliente(idCliente) {
  if (!idCliente) return null;
  if (!clientesCargados) await cargarClientes(); // sin caché no hay nada que hacer: que el error suba

  const clave = String(idCliente);
  let c = clientesPorId.get(clave);

  // Si no aparece, puede ser un cliente nuevo: solo re-consultamos si la
  // caché ya tiene un rato (para no volver a paginar todo por cada intento)
  if (!c && !clientesNoEncontrados.has(clave) && Date.now() - clientesUltimaActualizacion > 5 * 60 * 1000) {
    try {
      await cargarClientes();
    } catch (err) {
      // Refrescar es best effort: seguimos con la caché que ya teníamos.
      console.log(`  ⚠ No se pudo refrescar el padrón de clientes: ${err.message}`);
    }
    c = clientesPorId.get(clave);
    if (!c) clientesNoEncontrados.add(clave);
  }

  return c || null;
}

async function obtenerProveedor(id) {
  try {
    const data = await authedFetch(`${BASE_URL}/api/proveedores/obtener?id=${id}`);
    return data && data.Id ? data : null;
  } catch (err) {
    return null;
  }
}

// Algunos contactos están registrados como Proveedor en Contabilium con el
// mismo ID que se usa como IDCliente en la orden, en vez de como Cliente.
async function obtenerClienteOProveedor(idCliente) {
  const cliente = await obtenerCliente(idCliente);
  if (cliente) return { datos: cliente, origen: 'cliente' };

  const proveedor = await obtenerProveedor(idCliente);
  if (proveedor) return { datos: proveedor, origen: 'proveedor' };

  return null;
}

function escaparHtml(s) {
  return (s ?? '').toString()
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function datosEtiquetaDesdeCliente(cliente) {
  const razonSocial = cliente ? (cliente.RazonSocial || '') : '';
  const nombreFantasia = cliente ? (cliente.NombreFantasia || '') : '';
  const destinatario = nombreFantasia
    ? `<b>${escaparHtml(nombreFantasia)}</b> (${escaparHtml(razonSocial)})`
    : escaparHtml(razonSocial) || 'Cliente no identificado';

  const direccionPartes = cliente
    ? [cliente.Domicilio, cliente.Ciudad, cliente.Provincia].filter(Boolean)
    : [];
  const direccion = direccionPartes.length ? direccionPartes.join(', ') : '-';

  const observaciones = cliente ? (cliente.Observaciones || '') : '';
  const contacto = cliente ? (cliente.Telefono || '-') : '-';

  return { destinatario, direccion, observaciones, contacto };
}

// Igual que datosEtiquetaDesdeCliente, pero en texto plano (sin HTML), para
// armar comandos ZPL en vez de una etiqueta HTML.
function datosEtiquetaPlano(cliente) {
  const razonSocial = cliente ? (cliente.RazonSocial || '') : '';
  const nombreFantasia = cliente ? (cliente.NombreFantasia || '') : '';
  const destinatario = nombreFantasia
    ? `${nombreFantasia} (${razonSocial})`
    : razonSocial || 'Cliente no identificado';

  const direccionPartes = cliente
    ? [cliente.Domicilio, cliente.Ciudad, cliente.Provincia].filter(Boolean)
    : [];
  const direccion = direccionPartes.length ? direccionPartes.join(', ') : '-';

  const observaciones = cliente ? (cliente.Observaciones || '') : '';
  const contacto = cliente ? (cliente.Telefono || '-') : '-';

  return { destinatario, direccion, observaciones, contacto };
}

function zplEscape(s) {
  return (s ?? '').toString()
    .replace(/\^/g, '')
    .replace(/~/g, '')
    .replace(/[\r\n]+/g, ' ');
}

// Genera el ZPL de una sola etiqueta (1200x800 dots = 15x10cm a 203dpi),
// para mandarlo directo a la impresora sin pasar por el driver GDI de
// Windows (que venía escalando mal el contenido).
// La impresora físicamente solo puede imprimir 800 dots (10cm) de ancho
// por pasada. Windows compensa esto para impresiones normales con una
// rotación de 90° configurada en el driver, pero esa rotación NO se aplica
// al ZPL enviado directo (bypass de Windows). Por eso diseñamos el
// contenido en un lienzo "virtual" acostado de 1200x800 (15x10cm, como se
// quiere leer) y lo rotamos 90° nosotros mismos hacia el lienzo físico
// real de la impresora (800x1200), usando texto con orientación rotada.
const VIRT_ANCHO = 1200; // 15cm, como se lee
const VIRT_ALTO = 800;   // 10cm, como se lee
const FISICO_ANCHO = 800;  // 10cm, ancho real del cabezal
const FISICO_ALTO = 1200;  // 15cm, largo real de avance

// Rota un punto del lienzo virtual (acostado) al lienzo físico real,
// 90° en sentido horario. El texto/línea rotado se extiende hacia
// mayor X físico a partir del origen, así que restamos también su
// propio alto/grosor para que no se pase del borde ni pise al vecino.
function rotarXY(x, y, alto) {
  return { x: FISICO_ANCHO - y - alto, y: x };
}

function campoTextoRotado(x, y, alto, ancho, blockWidth, lineas, spacing, justif, texto) {
  // Un bloque de varias líneas rotado ocupa, en el eje que usamos para
  // separar campos, el alto de UNA línea multiplicado por la cantidad de
  // líneas (más el espaciado entre ellas) — no solo el alto de una línea.
  const huella = alto * lineas + spacing * Math.max(0, lineas - 1);
  const p = rotarXY(x, y, huella);
  return `^FO${p.x},${p.y}^A0R,${alto},${ancho}^FB${blockWidth},${lineas},${spacing},${justif}^FD${zplEscape(texto)}^FS`;
}

function lineaHorizontalRotada(x, y, largo, grosor) {
  // Una línea horizontal en el diseño virtual se convierte en una línea
  // vertical en el lienzo físico real.
  const p = rotarXY(x, y, grosor);
  return `^FO${p.x},${p.y}^GB0,${largo},${grosor}^FS`;
}

function datosDestinatarioSeparados(cliente) {
  const razonSocial = cliente ? (cliente.RazonSocial || '') : '';
  const nombreFantasia = cliente ? (cliente.NombreFantasia || '') : '';
  if (nombreFantasia) {
    return { principal: nombreFantasia, secundario: `(${razonSocial})` };
  }
  return { principal: razonSocial || 'Cliente no identificado', secundario: '' };
}

function generarZplEtiqueta({ numeroOrden, i, totalBultos, cliente }) {
  const { direccion, observaciones, contacto } = datosEtiquetaPlano(cliente);
  const { principal, secundario } = datosDestinatarioSeparados(cliente);

  const lineaObs = observaciones ? `Obs.: ${observaciones}` : '';

  const MARGEN = 30;
  const BLOQUE = VIRT_ANCHO - MARGEN * 2;

  const partes = [
    '^XA',
    '^CI28',
    `^PW${FISICO_ANCHO}`,
    `^LL${FISICO_ALTO}`,
    '^LH0,0',
    // Encabezado: título centrado (60pt), celular más chico debajo (34pt)
    campoTextoRotado(MARGEN, 25, 60, 60, BLOQUE, 1, 0, 'C', 'GRUPO SUPRABOND URUGUAY SAS'),
    campoTextoRotado(850, 105, 34, 34, 320, 1, 0, 'R', 'Cel 093 900 536'),
    lineaHorizontalRotada(MARGEN, 160, BLOQUE, 4),
    // Nombre fantasía: 54pt, sin negrita simulada
    campoTextoRotado(MARGEN, 185, 54, 54, BLOQUE, 1, 0, 'L', principal)
  ];

  if (secundario) {
    partes.push(campoTextoRotado(MARGEN, 259, 40, 40, BLOQUE, 1, 0, 'L', secundario));
  }

  partes.push(
    campoTextoRotado(MARGEN, 319, 40, 40, BLOQUE, 2, 10, 'L', 'Direccion: ' + direccion),
    campoTextoRotado(MARGEN, 429, 40, 40, BLOQUE, 2, 8, 'L', lineaObs),
    campoTextoRotado(MARGEN, 537, 40, 40, BLOQUE, 1, 0, 'L', 'Contacto: ' + contacto),
    lineaHorizontalRotada(MARGEN, 655, BLOQUE, 4),
    // O/V N°: 54pt, número de bulto: 60pt
    campoTextoRotado(MARGEN, 690, 54, 54, 700, 1, 0, 'L', 'O/V N°: ' + numeroOrden),
    campoTextoRotado(750, 690, 60, 60, 420, 1, 0, 'R', `${i}/${totalBultos}`),
    '^XZ'
  );

  return partes.join('\n');
}

// El logo se lee de assets/ al arrancar. Si falta, la etiqueta cae al
// encabezado de texto (que es además lo que usa siempre la versión ZPL).
// Va como fondo por CSS y no como <img> para que el PNG viaje UNA sola vez
// aunque el pedido tenga 8 bultos: embebido por etiqueta, el HTML de una
// impresión pasaba del megabyte.
function claseEncabezado() {
  return logoBase64 ? 'encabezado con-logo' : 'encabezado';
}

function encabezadoHtml() {
  return logoBase64 ? '' : 'GRUPO SUPRABOND URUGUAY SAS';
}

function estilosEtiqueta() {
  if (!logoBase64) return ESTILOS_ETIQUETA;
  return `${ESTILOS_ETIQUETA}
  .encabezado.con-logo {
    background-image: url("data:image/png;base64,${logoBase64}");
    background-repeat: no-repeat;
    background-position: center;
    background-size: contain;
  }`;
}

const ESTILOS_ETIQUETA = `
  * { box-sizing: border-box; }
  body { margin: 0; font-family: Arial, Helvetica, sans-serif; }
  .etiqueta {
    width: 15cm;
    height: 10cm;
    padding: 0.9cm;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    page-break-after: always;
  }
  .etiqueta:last-child { page-break-after: auto; }
  .encabezado {
    font-size: 20pt;
    font-weight: bold;
    text-align: center;
    border-bottom: 2px solid #000;
    padding-bottom: 0.3cm;
    min-height: 1.6cm;
    display: flex;
    align-items: center;
    justify-content: center;
  }
  .encabezado img.logo { max-width: 100%; max-height: 1.6cm; }
  .cuerpo { flex: 1; margin-top: 0.4cm; }
  .campo { font-size: 15pt; margin-bottom: 0.3cm; }
  .campo .label { font-weight: bold; }
  .observaciones { font-size: 12pt; }
  .pie {
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-top: 2px solid #000;
    padding-top: 0.3cm;
    font-size: 13pt;
  }
  .bulto, .ov { font-size: 22pt; font-weight: bold; }
`;

function contenidoEtiqueta({ numeroOrden, i, totalBultos, destinatario, direccion, observaciones, contacto }) {
  return `
    <div class="etiqueta">
      <div class="${claseEncabezado()}">${encabezadoHtml()}</div>
      <div class="cuerpo">
        <div class="campo"><span class="label">Destinatario:</span> ${destinatario}</div>
        <div class="campo"><span class="label">Dirección:</span> ${escaparHtml(direccion)}</div>
        ${observaciones ? `<div class="campo observaciones"><span class="label">Obs.:</span> ${escaparHtml(observaciones)}</div>` : ''}
        <div class="campo"><span class="label">Contacto:</span> ${escaparHtml(contacto)}</div>
      </div>
      <div class="pie">
        <span class="ov">O/V N°: ${escaparHtml(numeroOrden)}</span>
        <span class="bulto">${i}/${totalBultos}</span>
      </div>
    </div>
  `;
}

// HTML con todas las etiquetas de una orden, para vista previa / impresión
// manual desde el navegador (respaldo si la impresión directa no está
// disponible en esta PC).
function generarHtmlEtiquetas({ numeroOrden, bultos, cliente }) {
  const datos = datosEtiquetaDesdeCliente(cliente);
  const totalBultos = bultos || 1;
  let etiquetasHtml = '';

  for (let i = 1; i <= totalBultos; i++) {
    etiquetasHtml += contenidoEtiqueta({ numeroOrden, i, totalBultos, ...datos });
  }

  return `<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8" />
<title>Etiquetas - Pedido ${escaparHtml(numeroOrden)}</title>
<style>
  @page { size: 15cm 10cm landscape; margin: 0; }
  ${estilosEtiqueta()}
  @media screen {
    body { background: #eee; padding: 20px; }
    .etiqueta { background: white; margin-bottom: 20px; box-shadow: 0 0 6px rgba(0,0,0,0.3); }
  }
</style>
</head>
<body>
${etiquetasHtml}
<script>
  window.onload = () => { window.print(); };
</script>
</body>
</html>`;
}

// --- Impresión directa (sin diálogo) ---
function ejecutarComando(comando, args, timeoutMs = 20000) {
  return new Promise((resolve, reject) => {
    const proceso = spawn(comando, args, { windowsHide: true });
    let stderr = '';
    let stdout = '';
    let terminado = false;

    const timer = setTimeout(() => {
      if (terminado) return;
      terminado = true;
      proceso.kill();
      reject(new Error(`"${comando}" no respondió a tiempo (posible ventana bloqueada en Windows). Se canceló automáticamente.`));
    }, timeoutMs);

    proceso.stdout && proceso.stdout.on('data', d => { stdout += d.toString(); });
    proceso.stderr && proceso.stderr.on('data', d => { stderr += d.toString(); });
    proceso.on('error', err => {
      if (terminado) return;
      terminado = true;
      clearTimeout(timer);
      reject(err);
    });
    proceso.on('close', code => {
      if (terminado) return;
      terminado = true;
      clearTimeout(timer);
      if (stdout.trim()) console.log(`  [${comando}] ${stdout.trim().replace(/\n/g, '\n  ')}`);
      if (code === 0) resolve(stdout);
      else reject(new Error(`"${comando}" terminó con código ${code}. ${stderr}`));
    });
  });
}

function generarScriptImpresionZPL() {
  return `
param(
  [Parameter(Mandatory=$true)][string]$ZplPath,
  [Parameter(Mandatory=$true)][string]$PrinterName
)

$codigoRaw = @"
using System;
using System.Runtime.InteropServices;

public class RawPrinterHelper {
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Ansi)]
  public class DOCINFOA {
    [MarshalAs(UnmanagedType.LPStr)] public string pDocName;
    [MarshalAs(UnmanagedType.LPStr)] public string pOutputFile;
    [MarshalAs(UnmanagedType.LPStr)] public string pDataType;
  }

  [DllImport("winspool.Drv", EntryPoint = "OpenPrinterA", SetLastError = true, CharSet = CharSet.Ansi, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool OpenPrinter([MarshalAs(UnmanagedType.LPStr)] string src, out IntPtr hPrinter, IntPtr pDefault);

  [DllImport("winspool.Drv", EntryPoint = "ClosePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool ClosePrinter(IntPtr hPrinter);

  [DllImport("winspool.Drv", EntryPoint = "StartDocPrinterA", SetLastError = true, CharSet = CharSet.Ansi, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool StartDocPrinter(IntPtr hPrinter, Int32 level, [In, MarshalAs(UnmanagedType.LPStruct)] DOCINFOA di);

  [DllImport("winspool.Drv", EntryPoint = "EndDocPrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool EndDocPrinter(IntPtr hPrinter);

  [DllImport("winspool.Drv", EntryPoint = "StartPagePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool StartPagePrinter(IntPtr hPrinter);

  [DllImport("winspool.Drv", EntryPoint = "EndPagePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool EndPagePrinter(IntPtr hPrinter);

  [DllImport("winspool.Drv", EntryPoint = "WritePrinter", SetLastError = true, ExactSpelling = true, CallingConvention = CallingConvention.StdCall)]
  public static extern bool WritePrinter(IntPtr hPrinter, IntPtr pBytes, Int32 dwCount, out Int32 dwWritten);

  public static bool SendBytesToPrinter(string printerName, byte[] bytes) {
    IntPtr hPrinter;
    DOCINFOA di = new DOCINFOA();
    di.pDocName = "Etiqueta ZPL";
    di.pDataType = "RAW";
    bool ok = false;

    if (OpenPrinter(printerName, out hPrinter, IntPtr.Zero)) {
      if (StartDocPrinter(hPrinter, 1, di)) {
        if (StartPagePrinter(hPrinter)) {
          IntPtr pUnmanagedBytes = Marshal.AllocCoTaskMem(bytes.Length);
          Marshal.Copy(bytes, 0, pUnmanagedBytes, bytes.Length);
          int dwWritten;
          ok = WritePrinter(hPrinter, pUnmanagedBytes, bytes.Length, out dwWritten);
          Marshal.FreeCoTaskMem(pUnmanagedBytes);
          EndPagePrinter(hPrinter);
        }
        EndDocPrinter(hPrinter);
      }
      ClosePrinter(hPrinter);
    }
    return ok;
  }
}
"@

Add-Type -TypeDefinition $codigoRaw -Language CSharp

$zplTexto = Get-Content -Path $ZplPath -Raw -Encoding UTF8
$bytes = [System.Text.Encoding]::UTF8.GetBytes($zplTexto)

$resultado = [RawPrinterHelper]::SendBytesToPrinter($PrinterName, $bytes)

if (-not $resultado) {
  Write-Error "No se pudo enviar el ZPL a la impresora '$PrinterName' (revisa el nombre exacto o que este encendida/conectada)."
  exit 1
}

Write-Output "ZPL enviado correctamente a '$PrinterName' ($($bytes.Length) bytes)."
`;
}

async function enviarZplAImpresora(zplTexto, nombreImpresora) {
  const rutaZpl = path.join(TEMP_DIR, `etiqueta_${Date.now()}.zpl`);
  const rutaScript = path.join(TEMP_DIR, 'imprimir_zpl.ps1');

  fs.writeFileSync(rutaZpl, zplTexto, 'utf8');
  fs.writeFileSync(rutaScript, generarScriptImpresionZPL());

  try {
    const stdout = await ejecutarComando('powershell.exe', [
      '-NoProfile',
      '-ExecutionPolicy', 'Bypass',
      '-File', rutaScript,
      '-ZplPath', rutaZpl,
      '-PrinterName', nombreImpresora
    ]);
    return stdout.trim();
  } finally {
    fs.unlink(rutaZpl, () => {});
  }
}

async function imprimirEtiquetasDirecto({ numeroOrden, bultos, cliente, nombreImpresora }) {
  if (!fs.existsSync(TEMP_DIR)) fs.mkdirSync(TEMP_DIR, { recursive: true });

  const totalBultos = bultos || 1;
  const diagnostico = [];

  for (let i = 1; i <= totalBultos; i++) {
    const zpl = generarZplEtiqueta({ numeroOrden, i, totalBultos, cliente });
    const salida = await enviarZplAImpresora(zpl, nombreImpresora);
    if (salida) diagnostico.push(`Bulto ${i}/${totalBultos}: ${salida}`);
  }

  return { totalBultos, diagnostico };
}

async function resolverClienteParaEtiqueta(registro) {
  if (!registro.idCliente) {
    console.log(`  ⚠ La orden ${registro.numeroOrden} no tiene idCliente guardado en el registro de armado (pedido armado con una versión anterior de la app?).`);
    return null;
  }
  try {
    const encontrado = await obtenerClienteOProveedor(registro.idCliente);
    if (encontrado) {
      if (encontrado.origen === 'proveedor') {
        console.log(`  ℹ El contacto idCliente=${registro.idCliente} de la orden ${registro.numeroOrden} se encontró como Proveedor, no como Cliente.`);
      }
      return encontrado.datos;
    }
    console.log(`  ⚠ No se encontró el contacto idCliente=${registro.idCliente} ni en Clientes ni en Proveedores para la orden ${registro.numeroOrden} (clientes en caché: ${clientesPorId.size})`);
    return null;
  } catch (err) {
    console.log(`  ⚠ Error al obtener el contacto idCliente=${registro.idCliente}: ${err.message}`);
    return null;
  }
}

// ==========================================================================
// --- La Nave CargoPostal (despacho al interior) ---
// ==========================================================================
//
// Gabriel (25/11/2026): al controlar y embalar hay DOS caminos, y el
// operario elige: (1) envío con La Nave, con su etiqueta, o (2) flota propia
// u otro transporte, con la etiqueta de siempre. Montevideo va siempre por el
// camino 2. La lógica pura (rangos, claves, localidad, EPL) vive en lanave.js.
//
// El despacho es un paso APARTE del armado, a propósito: el armado tiene que
// registrarse y viajar al facturador aunque La Nave esté caída.
//
// Credenciales: `lanave.json` viaja en el paquete (igual que contabilium.json);
// en la máquina que arma el paquete se llama `lanave-credenciales.json`. Sin
// ese archivo la opción de La Nave no aparece. Formato:
//   { "ambiente": "testing" | "produccion", "cliente": "2497", "pwd": "…" }
const ENVIOS_LANAVE_PATH = path.join(APP_DIR, 'envios_lanave.json');
const LANAVE_CRED_RUTAS = [path.join(APP_DIR, 'lanave.json'), path.join(APP_DIR, 'lanave-credenciales.json')];

let enviosLaNave = [];
const despachosEnCurso = new Set();

function cargarEnviosLaNaveInicial() {
  enviosLaNave = leerJsonSeguro(ENVIOS_LANAVE_PATH, [], Array.isArray);
}

function guardarEnviosLaNaveDisco() {
  escribirJsonAtomico(ENVIOS_LANAVE_PATH, enviosLaNave);
}

function credencialesLaNave() {
  for (const ruta of LANAVE_CRED_RUTAS) {
    try {
      const c = JSON.parse(fs.readFileSync(ruta, 'utf8'));
      if (c && c.cliente && c.pwd) return c;
    } catch { /* no está o no se lee: probamos la siguiente */ }
  }
  return null;
}

function clienteLaNave() {
  const c = credencialesLaNave();
  return c ? laNave.crearCliente(c) : null;
}

// Estados de un despacho: en_curso → despachado → anulado. Y dos salidas
// laterales: `descartado` (se tiró un plan que nunca llegó a La Nave) y
// `anulacion_pendiente` (se anuló el armado pero no se pudo VERIFICAR en La
// Nave que no quedara un envío vivo: se reintenta antes de despachar de nuevo
// esa orden, para no dejar un envío huérfano al lado del nuevo).
const ESTADOS_CERRADOS = new Set(['anulado', 'descartado', 'anulacion_pendiente']);

// El despacho vigente de una orden.
function envioLaNaveActivo(orderId) {
  orderId = String(orderId);
  for (let i = enviosLaNave.length - 1; i >= 0; i--) {
    const r = enviosLaNave[i];
    if (r.orderId === orderId && !ESTADOS_CERRADOS.has(r.estado)) return r;
  }
  return null;
}

// Lo que necesita la pantalla, sin las etiquetas (son largas).
function resumenEnvioLaNave(reg) {
  if (!reg) return null;
  return {
    estado: reg.estado,
    prueba: !!reg.prueba,
    localidad: reg.localidad,
    creado: reg.creado,
    envios: reg.envios.map(e => ({
      producto: e.producto, nombre: e.nombre, bultos: e.bultos, kilos: e.kilos,
      indicesBultos: e.indicesBultos, clave: e.clave, estado: e.estado,
      remito: e.remito || null, agencia: e.agencia || null, precio: e.precio == null ? null : e.precio,
      localidadLaNave: e.localidadLaNave || '', error: e.error || null,
      etiquetaReconstruida: e.estado === 'despachado' && !(e.etiquetas && e.etiquetas.length)
    }))
  };
}

// Relee UN cliente de Contabilium, sin pasar por la caché: si Dayana acaba
// de corregir la ciudad, la caché todavía tiene la vieja (obtenerCliente no
// refresca a un cliente que ya está). Actualiza la caché de paso.
async function obtenerClienteFresco(idCliente) {
  const id = String(idCliente || '');
  if (!/^\d+$/.test(id)) return null;
  try {
    const c = await authedFetch(`${BASE_URL}/api/clientes/${id}`);
    if (c && c.Id) {
      clientesPorId.set(String(c.Id), c);
      return c;
    }
  } catch (err) {
    console.log(`  ⚠ No se pudo releer el cliente ${id} en Contabilium (${err.message}); se prueba como proveedor.`);
  }
  return obtenerProveedor(id);
}

// Arma el plan de envíos de un armado: cliente fresco, localidad y bultos
// agrupados por rango. No llama a La Nave. Devuelve { plan } o { error }.
async function planEnvioLaNave(armado) {
  const cliente = await obtenerClienteFresco(armado.idCliente);
  const loc = laNave.localidadDelCliente(cliente);
  if (loc.problema) return { error: loc.problema, montevideo: !!loc.montevideo };

  const agrupado = laNave.agruparBultos(armado.kilosBultos);
  if (agrupado.error) return { error: agrupado.error };

  const dest = laNave.destinatarioDelCliente(cliente);
  if (!dest.destinatario) return { error: 'El cliente no tiene nombre cargado en Contabilium.' };
  if (!dest.direccion) return { error: 'El cliente no tiene dirección cargada en Contabilium.' };

  return {
    plan: {
      localidad: loc.localidad,
      localidadOrigen: loc.origen,
      ...dest,
      envios: agrupado.envios
    }
  };
}

// Despacha (o termina de despachar) los envíos de una orden. Se puede llamar
// todas las veces que haga falta: lo ya despachado no se repite.
//
// Antes de cada envío se CONSULTA su clave. Si La Nave ya lo tiene vivo (la
// respuesta anterior se perdió en el camino), se adopta en vez de volver a
// crearlo. No se decide por el código de error: el de clave repetida es el
// genérico 2, el mismo que cualquier otra falla.
async function despacharLaNave(orderId, usuario) {
  orderId = String(orderId);
  const armado = armados.find(a => a.orderId === orderId);
  if (!armado) return { status: 404, error: 'Esta orden no figura como armada en esta PC. Confirmá el armado antes de despachar.' };
  const cred = credencialesLaNave();
  if (!cred) return { status: 400, error: 'La conexión con La Nave no está configurada en esta PC.' };
  const cli = laNave.crearCliente(cred);

  let reg = envioLaNaveActivo(orderId);
  if (reg && reg.estado === 'despachado') return { status: 200, reg };

  if (!reg) {
    const pendiente = await resolverAnulacionesPendientes(orderId, cli);
    if (pendiente) return { status: 409, error: pendiente };
    const { plan, error } = await planEnvioLaNave(armado);
    if (error) return { status: 409, error };
    const intento = enviosLaNave.filter(r => r.orderId === orderId).length + 1;
    reg = {
      orderId,
      numeroOrden: armado.numeroOrden || '',
      idCliente: armado.idCliente == null ? '' : String(armado.idCliente),
      intento,
      prueba: cli.prueba,
      estado: 'en_curso',
      creado: new Date().toISOString(),
      usuario,
      // El armado del que salió: si se anula y se vuelve a armar, es otro.
      armadoTimestamp: armado.timestamp,
      localidad: plan.localidad,
      localidadOrigen: plan.localidadOrigen,
      destinatario: plan.destinatario,
      direccion: plan.direccion,
      telefono: plan.telefono,
      envios: plan.envios.map(e => ({
        ...e,
        clave: laNave.claveExterna(armado.numeroOrden || orderId, e.producto, intento),
        estado: 'pendiente'
      }))
    };
    // Se guarda ANTES de llamar a La Nave: si la PC se apaga en el medio, las
    // claves ya están anotadas y el reintento las encuentra.
    enviosLaNave.push(reg);
    guardarEnviosLaNaveDisco();
  }

  for (const e of reg.envios) {
    if (e.estado === 'despachado') continue;

    const previo = await cli.consultar(e.clave);
    if (!previo.ok) {
      e.error = `No se pudo consultar el envío en La Nave: ${previo.error}`;
      guardarEnviosLaNaveDisco();
      return { status: 502, error: e.error, reg };
    }
    if (previo.existe && previo.estadoCodigo !== 'AN') {
      Object.assign(e, {
        estado: 'despachado', remito: previo.remito, agencia: previo.agencia,
        codigoBarra: previo.codigoBarra, etiquetas: [], recuperado: true, error: null,
        despachado: new Date().toISOString()
      });
      guardarEnviosLaNaveDisco();
      continue;
    }

    const r = await cli.despachar({
      clave: e.clave, producto: e.producto, bultos: e.bultos, kilos: e.kilos,
      destinatario: reg.destinatario, direccion: reg.direccion, localidad: reg.localidad, telefono: reg.telefono
    });
    if (!r.ok) {
      e.error = r.error;
      guardarEnviosLaNaveDisco();
      return { status: 409, error: `La Nave no aceptó el envío "${e.nombre}": ${r.error}`, reg };
    }
    Object.assign(e, {
      estado: 'despachado', remito: r.remito, agencia: r.agencia, precio: r.precio,
      localidadLaNave: r.localidadLaNave, codigoBarra: r.codigoBarra,
      // La etiqueta se guarda desarmada AHORA: la consulta posterior no la
      // devuelve, y trae códigos de clasificación que no están en otro lado.
      etiquetas: (r.etiquetas || []).map(laNave.parsearEtiquetaEPL),
      fechaHora: r.fechaHora, error: null, despachado: new Date().toISOString()
    });
    guardarEnviosLaNaveDisco();
  }

  reg.estado = 'despachado';
  guardarEnviosLaNaveDisco();
  return { status: 200, reg };
}

// Anula en La Nave los envíos de un despacho. Nunca impide anular el armado
// (el facturador lo necesita), pero devuelve lo que no se pudo anular para
// mostrarlo. Dos casos distintos, y no hay que confundirlos:
//   - `fallidos`: La Nave CONTESTÓ que no (por ejemplo, el envío ya salió).
//     Es definitivo: queda anotado y se avisa.
//   - `sinVerificar`: no se pudo hablar con La Nave, o un envío que acá
//     figura sin remito no se pudo consultar. Puede haber un envío vivo que
//     no conocemos: el despacho queda en `anulacion_pendiente` y se resuelve
//     antes de volver a despachar esa orden.
async function anularRegistroLaNave(reg, cli) {
  const resultado = { remitos: [], fallidos: [], sinVerificar: [] };
  for (const e of reg.envios) {
    if (e.estado === 'anulado') continue;
    let remito = e.remito;
    let agencia = e.agencia;
    if (!remito) {
      // Sin remito acá no quiere decir que no exista allá: es justo el caso
      // de una respuesta que se perdió.
      if (!cli) { resultado.sinVerificar.push({ clave: e.clave, error: 'La conexión con La Nave no está configurada.' }); continue; }
      let c;
      try { c = await cli.consultar(e.clave); } catch (err) { c = { ok: false, error: err.message }; }
      if (!c.ok) { resultado.sinVerificar.push({ clave: e.clave, error: c.error }); continue; }
      if (!c.existe || c.estadoCodigo === 'AN') { e.estado = 'anulado'; continue; }
      remito = c.remito;
      agencia = c.agencia;
      e.remito = remito;
      e.agencia = agencia;
    }
    if (!cli) { resultado.sinVerificar.push({ clave: e.clave, remito, error: 'La conexión con La Nave no está configurada.' }); continue; }
    let r;
    try { r = await cli.anular(agencia, remito); } catch (err) { r = { ok: false, sinRespuesta: true, error: err.message }; }
    if (r.ok) { e.estado = 'anulado'; resultado.remitos.push(remito); continue; }
    // Un "no" de La Nave puede ser "ya salió" o cualquier otra falla
    // (contraseña, su sistema). Se mira el estado real del envío antes de
    // darlo por definitivo.
    let c;
    try { c = await cli.consultar(e.clave); } catch (err) { c = { ok: false, error: err.message }; }
    if (c.ok && (!c.existe || c.estadoCodigo === 'AN')) { e.estado = 'anulado'; resultado.remitos.push(remito); continue; }
    if (c.ok && c.existe) {
      e.estado = 'no_anulado';
      resultado.fallidos.push({ remito, error: `${r.error} (en La Nave figura: ${c.estado || c.estadoCodigo})` });
      continue;
    }
    resultado.sinVerificar.push({ clave: e.clave, remito, error: r.error });
  }
  reg.estado = resultado.sinVerificar.length ? 'anulacion_pendiente' : 'anulado';
  reg.anulado = new Date().toISOString();
  reg.anulacionFallida = resultado.fallidos;
  reg.anulacionSinVerificar = resultado.sinVerificar;
  guardarEnviosLaNaveDisco();
  return resultado;
}

async function anularEnviosLaNave(orderId) {
  const reg = envioLaNaveActivo(orderId);
  if (!reg) return null;
  return anularRegistroLaNave(reg, clienteLaNave());
}

// Antes de despachar de nuevo una orden: termina las anulaciones que
// quedaron sin verificar. Devuelve un mensaje si todavía no se puede.
async function resolverAnulacionesPendientes(orderId, cli) {
  const pendientes = enviosLaNave.filter(r => r.orderId === String(orderId) && r.estado === 'anulacion_pendiente');
  for (const reg of pendientes) {
    const r = await anularRegistroLaNave(reg, cli);
    if (r.sinVerificar.length) {
      const cuales = r.sinVerificar.map(x => x.remito ? `remito ${x.remito}` : `clave ${x.clave}`).join(', ');
      return `No se pudo confirmar con La Nave que el despacho anterior de esta orden quedó anulado (${cuales}). Para no dejar un envío duplicado, volvé a intentar en un rato.`;
    }
  }
  return null;
}

// Descarta un despacho que quedó a medias SIN ningún envío hecho (por
// ejemplo, La Nave rechazó la localidad y se corrigió el cliente): libera la
// orden para volver a empezar con datos frescos, o para mandarla por flota
// propia. Si La Nave ya tiene algún envío de este despacho, no se descarta:
// hay que terminarlo o anular el armado.
async function descartarDespachoLaNave(orderId) {
  const reg = envioLaNaveActivo(orderId);
  if (!reg || reg.estado !== 'en_curso') return { status: 404, error: 'No hay un despacho a medias para descartar.' };
  if (reg.envios.some(e => e.estado === 'despachado')) {
    return { status: 409, error: 'Parte de este pedido ya está despachado en La Nave: tocá "Terminar despacho", o anulá el armado para anular también lo despachado.' };
  }
  const cli = clienteLaNave();
  if (!cli) return { status: 400, error: 'La conexión con La Nave no está configurada en esta PC.' };
  for (const e of reg.envios) {
    let c;
    try { c = await cli.consultar(e.clave); } catch (err) { c = { ok: false, error: err.message }; }
    if (!c.ok) return { status: 502, error: `No se pudo confirmar con La Nave que el envío "${e.nombre}" no existe (${c.error}). Volvé a intentar en un rato.` };
    if (c.existe && c.estadoCodigo !== 'AN') {
      Object.assign(e, { estado: 'despachado', remito: c.remito, agencia: c.agencia, codigoBarra: c.codigoBarra, etiquetas: [], recuperado: true, error: null });
      guardarEnviosLaNaveDisco();
      return { status: 409, error: `La Nave ya tiene el envío "${e.nombre}" (remito ${c.remito}): no se puede descartar. Tocá "Terminar despacho", o anulá el armado.` };
    }
  }
  reg.estado = 'descartado';
  reg.descartado = new Date().toISOString();
  guardarEnviosLaNaveDisco();
  return { status: 200 };
}

// --- Etiqueta de La Nave en ZPL ---
//
// La Nave manda una etiqueta EPL chica (≈ 6,7 x 3,8 cm) y el depósito imprime
// en rollos de 10 x 15 con ZPL directo. Armamos nuestra propia etiqueta de
// 10 x 15: arriba, la de La Nave tal cual (mismos textos, posiciones y
// código de barras, agrandados); abajo, lo nuestro: orden, número de bulto
// y su peso, para que cada etiqueta vaya al bulto que corresponde.
//
// El código de barras va en Interleaved 2 of 5 (^B2), como el tipo "2" del EPL
// de La Nave. El 7/12/2026 Claudio (IT de La Nave) había elegido CODE128 mirando
// imágenes en pantalla; con las pruebas reales, Gabriel confirmó que lo óptimo es
// el Intercalado 2 de 5 (11/12/2026). I2of5 solo admite una cantidad PAR de
// dígitos: si alguna vez llega otro dato, va en CODE128 para no imprimir un
// código que no corresponde (la Zebra le agregaría un cero adelante).
const LN_ESCALA = 1.45;
const LN_ORIGEN_X = 50; // el EPL arranca en x=65: corremos todo a la izquierda
const LN_ARRIBA = 20;
const EPL_FUENTES = { 1: [8, 12], 2: [10, 16], 3: [12, 20], 4: [14, 24], 5: [32, 48] };

function lnX(x) { return Math.max(0, Math.round((x - LN_ORIGEN_X) * LN_ESCALA)); }
function lnY(y) { return Math.round(y * LN_ESCALA) + LN_ARRIBA; }

function zplBarrasLaNave(x, y, dato, angosta, alto) {
  const d = String(dato || '');
  if (/^(\d\d)+$/.test(d)) {
    return `^FO${x},${y}^BY${angosta},3.0,${alto}^B2N,${alto},N,N,N^FD${d}^FS`;
  }
  return `^FO${x},${y}^BY${angosta},3.0,${alto}^BCN,${alto},N,N,N^FD${zplEscape(d)}^FS`;
}

function zplBarrasDesdeEPL(b) {
  const angosta = Math.max(2, Math.round(b.angosta * LN_ESCALA));
  const alto = Math.round(b.alto * LN_ESCALA);
  return zplBarrasLaNave(lnX(b.x), lnY(b.y), b.dato, angosta, alto);
}

function zplTextoDesdeEPL(t) {
  if (!t.texto) return '';
  const [w, h] = EPL_FUENTES[t.fuente] || EPL_FUENTES[2];
  const alto = Math.round(h * t.multV * LN_ESCALA);
  const ancho = Math.round(w * t.multH * LN_ESCALA);
  return `^FO${lnX(t.x)},${lnY(t.y)}^A0N,${alto},${ancho}^FD${zplEscape(t.texto)}^FS`;
}

function zplTexto(x, y, alto, texto, { ancho = 760, lineas = 1, justif = 'L' } = {}) {
  if (!texto) return '';
  return `^FO${x},${y}^A0N,${alto},${alto}^FB${ancho},${lineas},4,${justif}^FD${zplEscape(texto)}^FS`;
}

// Parte de arriba cuando la etiqueta de La Nave se perdió (el envío se
// recuperó por consulta): lo mínimo para que lo puedan escanear.
function zplLaNaveReconstruida({ codigoBarra, envio, reg, k }) {
  return [
    zplTexto(20, 20, 30, 'LaNave-CargoPostal'),
    zplTexto(20, 60, 30, reg.destinatario),
    zplTexto(20, 95, 26, reg.direccion, { lineas: 2 }),
    zplBarrasLaNave(80, 160, codigoBarra, 3, 70),
    zplTexto(20, 245, 28, `Remito ${envio.agencia || '001'} ${envio.remito} - ${envio.localidadLaNave || reg.localidad}`),
    zplTexto(20, 285, 26, `${envio.producto} ${String(envio.nombre || '').toUpperCase()} - ${envio.clave} - ${k + 1}/${envio.bultos}`),
    zplTexto(20, 325, 24, 'Etiqueta reconstruida: faltan los codigos de clasificacion de La Nave.')
  ].join('\n');
}

function generarZplLaNave({ reg, envio, k, cliente, totalBultos }) {
  const etiqueta = envio.etiquetas && envio.etiquetas[k];
  const codigo = (envio.codigoBarra || [])[k] || '';
  const bulto = envio.indicesBultos[k];
  const kilos = envio.kilosBultos[k];
  const partes = ['^XA', '^CI28', `^PW${FISICO_ANCHO}`, `^LL${FISICO_ALTO}`, '^LH0,0'];

  if (etiqueta && (etiqueta.textos.length || etiqueta.barras.length)) {
    for (const r of etiqueta.recuadros) {
      const ancho = Math.round((r.x2 - r.x1) * LN_ESCALA);
      const alto = Math.round((r.y2 - r.y1) * LN_ESCALA);
      partes.push(`^FO${lnX(r.x1)},${lnY(r.y1)}^GB${ancho},${alto},${Math.max(2, Math.round(r.grosor * LN_ESCALA))}^FS`);
    }
    for (const t of etiqueta.textos) partes.push(zplTextoDesdeEPL(t));
    for (const b of etiqueta.barras) partes.push(zplBarrasDesdeEPL(b));
  } else {
    partes.push(zplLaNaveReconstruida({ codigoBarra: codigo, envio, reg, k }));
  }

  // --- Lo nuestro, debajo de la línea ---
  // La parte de La Nave termina en y≈515 (el EPL llega a y=326 ×1,45 + 20).
  const Y0 = 530;
  const { direccion, observaciones, contacto } = datosEtiquetaPlano(cliente);
  // Razón social primero (es lo que dice la factura que va en el bulto) y la
  // fantasía en su propio renglón: un solo bloque con las dos, si se pasa de
  // los renglones, ZPL encima el sobrante y sale ilegible.
  const { razonSocial, fantasia } = laNave.nombresParaEtiqueta(cliente);
  partes.push(
    `^FO20,${Y0}^GB760,4,4^FS`,
    zplTexto(20, Y0 + 15, 36, 'GRUPO SUPRABOND URUGUAY SAS'),
    zplTexto(20, Y0 + 60, 46, `O/V N°: ${reg.numeroOrden}`),
    zplTexto(20, Y0 + 115, 54, `Bulto ${bulto} de ${totalBultos} - ${String(kilos).replace('.', ',')} kg`),
    zplTexto(20, Y0 + 180, 28, `${envio.nombre} - ${k + 1}/${envio.bultos} de este envio`),
    `^FO20,${Y0 + 220}^GB760,2,2^FS`,
    // Hasta 82 caracteres en el padrón (10/12/2026): las más largas van con
    // letra un poco más chica para que entren en dos renglones con margen.
    zplTexto(20, Y0 + 232, razonSocial.length > 60 ? 30 : 34, razonSocial, { lineas: 2 }),
    zplTexto(20, Y0 + 308, 28, fantasia ? `(${fantasia})` : ''),
    zplTexto(20, Y0 + 345, 28, 'Direccion: ' + direccion, { lineas: 2 }),
    zplTexto(20, Y0 + 410, 26, observaciones ? 'Obs.: ' + observaciones : '', { lineas: 2 }),
    zplTexto(20, Y0 + 472, 26, 'Contacto: ' + contacto)
  );

  if (reg.prueba) {
    // Que nunca salga del depósito una etiqueta del ambiente de prueba.
    partes.push(`^FO20,${FISICO_ALTO - 110}^GB760,90,90^FS`, `^FO20,${FISICO_ALTO - 92}^FR^A0N,60,60^FB760,1,0,C^FDPRUEBA - NO DESPACHAR^FS`);
  }
  partes.push('^XZ');
  return partes.filter(Boolean).join('\n');
}

// Etiquetas en el orden de los bultos del armado (1, 2, 3…), no por envío:
// así el operario las pega en el mismo orden en que pesó.
function etiquetasLaNaveEnOrden(reg) {
  const lista = [];
  for (const envio of reg.envios) {
    envio.indicesBultos.forEach((bulto, k) => lista.push({ envio, k, bulto }));
  }
  return lista.sort((a, b) => a.bulto - b.bulto);
}

async function imprimirEtiquetasLaNave(reg, nombreImpresora) {
  if (!fs.existsSync(TEMP_DIR)) fs.mkdirSync(TEMP_DIR, { recursive: true });
  const armado = armados.find(a => a.orderId === reg.orderId);
  const totalBultos = armado ? armado.bultos : reg.envios.reduce((s, e) => s + e.bultos, 0);
  const cliente = await resolverClienteParaEtiqueta({ idCliente: reg.idCliente, numeroOrden: reg.numeroOrden });
  const diagnostico = [];
  const etiquetas = etiquetasLaNaveEnOrden(reg);
  for (const { envio, k, bulto } of etiquetas) {
    const zpl = generarZplLaNave({ reg, envio, k, cliente, totalBultos });
    const salida = await enviarZplAImpresora(zpl, nombreImpresora);
    if (salida) diagnostico.push(`Bulto ${bulto}: ${salida}`);
  }
  return { impresas: etiquetas.length, diagnostico };
}

// --- Helpers HTTP ---
function sendJSON(res, status, obj) {
  const body = JSON.stringify(obj);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(body)
  });
  res.end(body);
}

function serveStatic(req, res, urlPath) {
  let filePath = urlPath === '/' ? '/index.html' : urlPath;
  filePath = path.join(PUBLIC_DIR, filePath);

  if (!filePath.startsWith(PUBLIC_DIR)) {
    res.writeHead(403);
    return res.end('Forbidden');
  }

  fs.readFile(filePath, (err, data) => {
    if (err) {
      res.writeHead(404);
      return res.end('No encontrado');
    }
    const ext = path.extname(filePath);
    const types = { '.html': 'text/html', '.js': 'application/javascript', '.css': 'text/css' };
    res.writeHead(200, { 'Content-Type': (types[ext] || 'application/octet-stream') + '; charset=utf-8' });
    res.end(data);
  });
}

// ¿El pedido viene de la propia PC donde corre la app? Se usa para que la
// creación del primer usuario (la cuenta que después crea a las demás) no la
// pueda hacer alguien de la red si abren el puerto.
function esPedidoLocal(req) {
  const ip = req.socket.remoteAddress || '';
  return ip === '127.0.0.1' || ip === '::1' || ip === '::ffff:127.0.0.1';
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    let data = '';
    req.on('data', chunk => (data += chunk));
    req.on('end', () => resolve(data));
    req.on('error', reject);
  });
}

function readBodyBuffer(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on('data', chunk => chunks.push(chunk));
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

const server = http.createServer(async (req, res) => {
  const parsed = new URL(req.url, `http://localhost:${PORT}`);
  const pathname = parsed.pathname;

  try {
    // --- Autenticación ---
    if (pathname === '/api/auth/estado' && req.method === 'GET') {
      const hayUsuarios = leerUsuarios().length > 0;
      const token = req.headers['x-session-token'];
      const usuario = token ? usuarioDeSesion(token) : null;
      return sendJSON(res, 200, {
        hayUsuarios, autenticado: !!usuario, usuario, version: APP_VERSION,
        rol: usuario ? rolDe(usuario) : null,
        motivosFaltante: MOTIVOS_FALTANTE,
        motivosAnulacion: MOTIVOS_ANULACION
      });
    }

    if (pathname === '/api/auth/registrar-primero' && req.method === 'POST') {
      if (leerUsuarios().length > 0) {
        return sendJSON(res, 400, { error: 'Ya existen usuarios. Pedile a un usuario existente que te cree una cuenta.' });
      }
      if (!esPedidoLocal(req)) {
        return sendJSON(res, 403, { error: 'El primer usuario se tiene que crear desde la PC donde corre la app.' });
      }
      const raw = await readBody(req);
      const { usuario, password } = JSON.parse(raw || '{}');
      if (!usuario || !password) return sendJSON(res, 400, { error: 'Faltan datos' });
      // El primero es quien instala la app: arranca de supervisor, si no
      // no habría nadie que pueda crear usuarios ni autorizar faltantes.
      crearUsuario(usuario, password, 'supervisor');
      marcarRolesDefinidos();
      const token = crearSesion(usuario);
      return sendJSON(res, 200, { ok: true, token, usuario, rol: 'supervisor' });
    }

    if (pathname === '/api/auth/login' && req.method === 'POST') {
      const raw = await readBody(req);
      const { usuario, password } = JSON.parse(raw || '{}');
      const autenticado = autenticar(usuario, password);
      if (!autenticado) {
        return sendJSON(res, 401, { error: 'Usuario o contraseña incorrectos.' });
      }
      const token = crearSesion(autenticado.usuario);
      return sendJSON(res, 200, { ok: true, token, usuario: autenticado.usuario, rol: autenticado.rol });
    }

    if (pathname === '/api/auth/logout' && req.method === 'POST') {
      const token = req.headers['x-session-token'];
      if (token) cerrarSesion(token);
      return sendJSON(res, 200, { ok: true });
    }

    // A partir de acá, todas las rutas /api requieren sesión iniciada
    if (pathname.startsWith('/api/') && !pathname.startsWith('/api/auth/')) {
      const token = req.headers['x-session-token'];
      const usuarioActual = token ? usuarioDeSesion(token) : null;
      if (!usuarioActual) {
        return sendJSON(res, 401, { error: 'Sesión inválida o expirada. Volvé a iniciar sesión.' });
      }
      req.usuarioActual = usuarioActual;
      req.rolActual = rolDe(usuarioActual);
    }

    // --- Usuarios (gestión) ---
    if (pathname === '/api/usuarios' && req.method === 'GET') {
      const usuarios = leerUsuarios().map(u => ({
        usuario: u.usuario,
        rol: u.rol === 'supervisor' ? 'supervisor' : 'operario'
      }));
      return sendJSON(res, 200, {
        usuarios,
        puedeAdministrar: req.rolActual === 'supervisor',
        rolesDefinidos: rolesDefinidos()
      });
    }

    if (pathname === '/api/usuarios' && req.method === 'POST') {
      const raw = await readBody(req);
      const { usuario, password, rol } = JSON.parse(raw || '{}');
      if (req.rolActual !== 'supervisor') {
        return sendJSON(res, 403, { error: 'Solo un supervisor puede crear usuarios.' });
      }
      if (!usuario || !password) return sendJSON(res, 400, { error: 'Faltan datos' });
      if (password.length < 4) return sendJSON(res, 400, { error: 'La contraseña debe tener al menos 4 caracteres.' });
      try {
        crearUsuario(usuario, password, rol);
        // Elegir el rol de alguien en el desplegable es tan deliberado como
        // cambiárselo: cierra la migración.
        marcarRolesDefinidos();
        return sendJSON(res, 200, { ok: true });
      } catch (err) {
        return sendJSON(res, 400, { error: err.message });
      }
    }

    if (pathname === '/api/usuarios' && req.method === 'DELETE') {
      const usuario = parsed.searchParams.get('usuario');
      if (req.rolActual !== 'supervisor') {
        return sendJSON(res, 403, { error: 'Solo un supervisor puede eliminar usuarios.' });
      }
      if (!usuario) return sendJSON(res, 400, { error: 'Falta usuario' });
      if (usuario.toLowerCase() === req.usuarioActual.toLowerCase()) {
        return sendJSON(res, 400, { error: 'No podés eliminar tu propio usuario mientras tenés la sesión iniciada.' });
      }
      try {
        eliminarUsuario(usuario);
      } catch (err) {
        return sendJSON(res, 400, { error: err.message });
      }
      return sendJSON(res, 200, { ok: true });
    }

    if (pathname === '/api/usuarios/rol' && req.method === 'POST') {
      if (req.rolActual !== 'supervisor') {
        return sendJSON(res, 403, { error: 'Solo un supervisor puede cambiar roles.' });
      }
      const raw = await readBody(req);
      const { usuario, rol } = JSON.parse(raw || '{}');
      if (!usuario) return sendJSON(res, 400, { error: 'Falta usuario' });
      try {
        const nuevo = cambiarRol(usuario, rol);
        return sendJSON(res, 200, { ok: true, rol: nuevo });
      } catch (err) {
        return sendJSON(res, 400, { error: err.message });
      }
    }

    // --- Estado de configuración ---
    if (pathname === '/api/config' && req.method === 'GET') {
      const cfg = leerConfig();
      return sendJSON(res, 200, {
        configurado: !!(cfg && cfg.clientId && cfg.clientSecret),
        // Para poder reeditar sin tener que acordarse cuál se cargó. La API
        // Key NO se devuelve nunca: se vuelve a escribir entera.
        clientId: (cfg && cfg.clientId) || '',
        printerName: cfg ? (cfg.printerName || '') : '',
        sheetId: sheetIdDelBuzon()
      });
    }

    if (pathname === '/api/config' && req.method === 'POST') {
      const raw = await readBody(req);
      const { clientId, clientSecret, printerName } = JSON.parse(raw || '{}');
      if (!clientId || !clientSecret) {
        return sendJSON(res, 400, { error: 'Faltan datos' });
      }

      // El campo pide el EMAIL de la cuenta de Contabilium. En el depósito
      // alguien puso ahí el usuario de la app ("GABI") y la app lo guardó
      // igual: recién fallaba al buscar órdenes, con un error que parecía de
      // otra cosa.
      if (!String(clientId).includes('@')) {
        return sendJSON(res, 400, {
          error: 'El primer campo es el EMAIL de la cuenta de Contabilium (lleva @), no el usuario con el que entrás a esta app.'
        });
      }

      const prueba = await probarCredenciales(clientId, clientSecret);
      if (!prueba.ok) {
        return sendJSON(res, 400, { error: `${prueba.error} No se guardó nada.` });
      }
      // OJO: hay que conservar el resto del config. Acá viven también los
      // usuarios, sus roles y el sheetId del buzón: guardar solo estos tres
      // campos borraba todo lo demás, y este es justo el botón que se toca
      // cuando algo anda mal.
      const cfgAnterior = leerConfig() || {};
      guardarConfig({
        ...cfgAnterior,
        clientId,
        clientSecret,
        printerName: printerName !== undefined ? printerName : cfgAnterior.printerName
      });
      cachedToken = null;
      tokenExpiresAt = 0;
      return sendJSON(res, 200, { ok: true });
    }

    // --- Envío al facturador ---
    if (pathname === '/api/sincronizacion' && req.method === 'GET') {
      return sendJSON(res, 200, estadoSincronizacion());
    }

    if (pathname === '/api/sincronizacion' && req.method === 'POST') {
      const resultado = await sincronizarArmados();
      if (!resultado.ok && resultado.error === 'sin_configurar') {
        return sendJSON(res, 400, {
          error: 'Todavía no configuraste el envío al facturador (falta la dirección del buzón y su clave).'
        });
      }
      if (!resultado.ok) {
        return sendJSON(res, 502, { error: `No se pudo enviar: ${resultado.error}` });
      }
      return sendJSON(res, 200, { ok: true, enviados: resultado.enviados, ...estadoSincronizacion() });
    }

    if (pathname === '/api/config/buzon' && req.method === 'POST') {
      const raw = await readBody(req);
      let { sheetId } = JSON.parse(raw || '{}');
      const cfgActual = leerConfig();
      if (!cfgActual) return sendJSON(res, 400, { error: 'Primero configurá tus credenciales de Contabilium.' });

      // Se acepta la dirección entera de la planilla, no solo el ID: es lo
      // que uno tiene a mano cuando la está mirando en el navegador.
      const crudo = (sheetId || '').trim();
      sheetId = extraerSheetId(crudo);
      if (crudo && !sheetId) {
        return sendJSON(res, 400, {
          error: 'Eso no parece el ID de una planilla de Google. Pegá la dirección completa de la planilla del buzón.'
        });
      }

      guardarConfig({ ...cfgActual, sheetId });
      const resultado = await sincronizarArmados();
      return sendJSON(res, 200, {
        ok: true,
        enviados: resultado.enviados,
        errorEnvio: resultado.ok ? null : resultado.error,
        ...estadoSincronizacion()
      });
    }

    if (pathname === '/api/config/impresora' && req.method === 'POST') {
      const raw = await readBody(req);
      const { printerName } = JSON.parse(raw || '{}');
      const cfgActual = leerConfig();
      if (!cfgActual) return sendJSON(res, 400, { error: 'Primero configurá tus credenciales de Contabilium.' });
      guardarConfig({ ...cfgActual, printerName: printerName || '' });
      return sendJSON(res, 200, { ok: true, printerName: printerName || '' });
    }

    // --- Catálogo EAN/DUN ---
    if (pathname === '/api/catalogo' && req.method === 'GET') {
      return sendJSON(res, 200, catalogoInfo);
    }

    if (pathname === '/api/catalogo' && req.method === 'POST') {
      const nombreArchivoRaw = req.headers['x-filename'] || 'archivo';
      const nombreArchivo = decodeURIComponent(nombreArchivoRaw);
      const buffer = await readBodyBuffer(req);
      try {
        const nuevosProductos = parsearTablaProductos(buffer, nombreArchivo);
        guardarCatalogo(nuevosProductos, nombreArchivo);
        return sendJSON(res, 200, catalogoInfo);
      } catch (err) {
        return sendJSON(res, 400, { error: err.message });
      }
    }

    // --- Picking ---
    if (pathname === '/api/picking' && req.method === 'GET') {
      const fechaDesde = parsed.searchParams.get('fechaDesde');
      const fechaHasta = parsed.searchParams.get('fechaHasta');

      if (!fechaDesde || !fechaHasta) {
        return sendJSON(res, 400, { error: 'fechaDesde y fechaHasta son obligatorios' });
      }

      const ordenes = await fetchAllOrdenes(fechaDesde, fechaHasta);
      // Solo interesan las órdenes pendientes de picking. Una orden puede
      // quedar en Pendiente pero ya tener comprobante asociado (facturada
      // desde la web de Contabilium): esa no hay que volver a armarla.
      const filtradas = ordenes.filter(
        o => o.Estado === 'Pendiente' && !((o.IDComprobante || 0) > 0)
      );

      const picking = [];
      for (const orden of filtradas) {
        try {
          const detalle = await fetchOrdenDetalle(orden.ID);
          const itemsOriginales = detalle.Items || [];
          const items = await expandirItemsOrden(itemsOriginales);
          const cantidadProductos = items.reduce((sum, it) => sum + (it.cantidad || 0), 0);

          // Si esta orden ya fue armada antes (aunque Contabilium todavía la
          // muestre como Pendiente), avisamos al frontend para que no se
          // pueda volver a armar por error.
          const armadoExistente = armados.find(a => a.orderId === String(orden.ID)) || null;

          picking.push({
            id: orden.ID,
            idCliente: detalle.IDCliente,
            numeroOrden: detalle.NumeroOrden || orden.NumeroOrden,
            fecha: detalle.FechaCreacion || orden.FechaCreacion,
            estado: orden.Estado,
            cantidadProductos,
            items,
            armadoExistente,
            laNave: resumenEnvioLaNave(envioLaNaveActivo(orden.ID))
          });
        } catch (err) {
          picking.push({
            id: orden.ID,
            numeroOrden: orden.NumeroOrden,
            fecha: orden.FechaCreacion,
            estado: orden.Estado,
            cantidadProductos: null,
            items: [],
            error: 'No se pudo obtener el detalle de esta orden'
          });
        }
      }

      return sendJSON(res, 200, { total: picking.length, ordenes: picking });
    }

    // Releer UNA orden. Gabriel (2026-08-10) planteó los dos casos reales en
    // que el pedido cambia después de impreso: falta stock y hay que ajustar
    // la nota de pedido, o el vendedor quiere agregar producto. Los dos se
    // resuelven editando la orden en la web de Contabilium — por API no se
    // puede: /api/ordenesventa/<lo que sea>?id= es un handler genérico que
    // CANCELA la orden. Así que la app no edita: relee.
    if (pathname === '/api/picking/orden' && req.method === 'GET') {
      const id = parsed.searchParams.get('id');
      if (!id) return sendJSON(res, 400, { error: 'Falta id' });

      let detalle;
      try {
        detalle = await fetchOrdenDetalle(id);
      } catch (err) {
        return sendJSON(res, 502, { error: `No se pudo leer la orden en Contabilium: ${err.message}` });
      }

      const estado = (detalle.Estado || '').trim();
      const yaFacturada = (detalle.IDComprobante || 0) > 0;
      const items = await expandirItemsOrden(detalle.Items || []);

      return sendJSON(res, 200, {
        id: Number(id),
        idCliente: detalle.IDCliente,
        numeroOrden: detalle.NumeroOrden || '',
        fecha: detalle.FechaCreacion || '',
        estado,
        yaFacturada,
        // Si dejó de estar pendiente o ya tiene factura, no se arma más.
        armable: estado === 'Pendiente' && !yaFacturada,
        cantidadProductos: items.reduce((sum, it) => sum + (it.cantidad || 0), 0),
        items,
        armadoExistente: armados.find(a => a.orderId === String(id)) || null,
        laNave: resumenEnvioLaNave(envioLaNaveActivo(id))
      });
    }

    // --- Pedidos armados ---
    if (pathname === '/api/armado' && req.method === 'POST') {
      const raw = await readBody(req);
      const datos = JSON.parse(raw || '{}');
      const { orderId, bultos, lineas, unidades } = datos;
      if (!orderId || !bultos) {
        return sendJSON(res, 400, { error: 'Faltan datos (orderId, bultos)' });
      }
      const kilosBultos = normalizarKilosBultos(datos.kilosBultos, bultos);
      if (!kilosBultos) {
        return sendJSON(res, 400, {
          error: `Falta el peso de cada bulto (${bultos}), en kilos y mayor a cero.`
        });
      }

      // Una orden armada no se pisa con otro armado: primero se anula, así
      // el facturador se entera. Antes la pantalla lo impedía pero el
      // endpoint no.
      if (armados.some(a => a.orderId === String(orderId))) {
        return sendJSON(res, 409, {
          error: 'Esta orden ya está armada. Para volver a armarla, primero anulá el armado.'
        });
      }

      // --- Faltantes: motivo por línea + autorización de un supervisor ---
      //
      // Estos chequeos están acá y no solo en la pantalla: el front bloquea
      // el botón, pero el que dispara la factura por menos es este endpoint.
      const detalle = normalizarItemsArmado(datos.items);
      const excesos = detalle.filter(i => i.escaneado > i.pedido);
      if (excesos.length) {
        const cuales = excesos
          .map(i => `${i.concepto || i.codigo}: ${i.escaneado} de ${i.pedido}`)
          .join('; ');
        return sendJSON(res, 400, {
          error: `Hay productos escaneados de más (${cuales}). Nunca se despacha ni se factura de más: corregí el conteo antes de confirmar.`
        });
      }

      // Contar a mano solo vale donde escanear es imposible. Si el producto
      // tiene código, se escanea: si no, el control del escaneo se saltea
      // escribiendo un número.
      const manualIndebido = detalle.filter(
        i => i.contadoAMano && i.escaneado > 0 && !productoSinCodigo(i.codigo, i.concepto)
      );
      if (manualIndebido.length) {
        const cuales = manualIndebido.map(i => i.concepto || i.codigo).join('; ');
        return sendJSON(res, 400, {
          error: `Estos productos sí tienen código de barra, hay que escanearlos: ${cuales}.`
        });
      }

      const faltantes = detalle.filter(i => i.escaneado < i.pedido);
      let autorizadoPor = '';

      if (faltantes.length) {
        const sinMotivo = faltantes.filter(i => !i.motivo);
        if (sinMotivo.length) {
          const cuales = sinMotivo.map(i => i.concepto || i.codigo).join('; ');
          return sendJSON(res, 400, {
            error: `Falta indicar por qué salieron de menos: ${cuales}.`
          });
        }

        const aut = datos.autoriza || {};
        const supervisor = autenticar(aut.usuario, aut.password);
        if (!supervisor) {
          return sendJSON(res, 401, {
            error: 'Usuario o contraseña del supervisor incorrectos.'
          });
        }
        if (supervisor.rol !== 'supervisor') {
          return sendJSON(res, 403, {
            error: `${supervisor.usuario} no es supervisor. Un pedido incompleto lo tiene que autorizar un supervisor, porque es lo que después dispara la factura por menos.`
          });
        }
        autorizadoPor = supervisor.usuario;
      }

      // Releemos la orden en Contabilium en vez de confiar en lo que manda el
      // navegador: una pestaña abierta hace rato puede estar mostrando una
      // orden que mientras tanto se canceló o se facturó. Si la API no
      // responde, igual registramos el armado (el depósito no puede quedar
      // parado por eso) pero lo dejamos marcado como no verificado.
      let numeroOrden = datos.numeroOrden;
      let fechaOrden = datos.fechaOrden;
      let idCliente = datos.idCliente;
      let verificado = false;

      try {
        const detalle = await fetchOrdenDetalle(orderId);
        const estado = (detalle.Estado || '').trim();
        const yaFacturada = (detalle.IDComprobante || 0) > 0;
        if (estado !== 'Pendiente' || yaFacturada) {
          const motivo = yaFacturada ? 'ya tiene factura asociada' : `figura como "${estado || 'sin estado'}"`;
          return sendJSON(res, 409, {
            error: `La orden ${detalle.NumeroOrden || numeroOrden || orderId} ${motivo} en Contabilium. Volvé a consultar el listado antes de armarla.`
          });
        }
        numeroOrden = detalle.NumeroOrden || numeroOrden;
        fechaOrden = detalle.FechaCreacion || fechaOrden;
        idCliente = detalle.IDCliente || idCliente;
        verificado = true;
      } catch (err) {
        console.log(`  ⚠ No se pudo verificar la orden ${orderId} contra Contabilium (${err.message}). Se registra el armado igual, sin verificar.`);
      }

      const registro = registrarArmado({
        orderId, numeroOrden, fechaOrden, bultos, kilosBultos, lineas, unidades, idCliente,
        usuarioArmado: req.usuarioActual,
        verificado,
        items: datos.items,
        autorizadoPor
      });

      // El envío al facturador no bloquea la respuesta: el armado ya está
      // guardado en disco y, si el envío falla, se reintenta solo.
      sincronizarArmados().catch(() => {});

      return sendJSON(res, 200, registro);
    }

    if (pathname === '/api/armado/anular' && req.method === 'POST') {
      const datos = JSON.parse((await readBody(req)) || '{}');
      const orderId = datos.orderId ? String(datos.orderId) : '';
      if (!orderId) return sendJSON(res, 400, { error: 'Falta orderId' });
      if (!MOTIVOS_ANULACION.some(m => m.codigo === datos.motivo)) {
        return sendJSON(res, 400, { error: 'Elegí por qué se anula el armado.' });
      }
      const nota = datos.nota ? String(datos.nota).trim().slice(0, 200) : '';
      if (datos.motivo === 'otro' && !nota) {
        return sendJSON(res, 400, { error: 'Con "Otro" hay que escribir el motivo.' });
      }

      // Anular saca el pedido de la cola de facturación: lo autoriza un
      // supervisor, igual que un pedido incompleto.
      const aut = datos.autoriza || {};
      const supervisor = autenticar(aut.usuario, aut.password);
      if (!supervisor) {
        return sendJSON(res, 401, { error: 'Usuario o contraseña del supervisor incorrectos.' });
      }
      if (supervisor.rol !== 'supervisor') {
        return sendJSON(res, 403, {
          error: `${supervisor.usuario} no es supervisor. Anular un armado lo saca de la lista de facturación, así que lo tiene que autorizar un supervisor.`
        });
      }

      if (!armados.some(a => a.orderId === orderId)) {
        return sendJSON(res, 404, { error: 'Esta orden no figura como armada en esta PC.' });
      }
      if (despachosEnCurso.has(orderId)) {
        return sendJSON(res, 409, { error: 'Se está despachando esta orden por La Nave en este momento. Esperá a que termine y volvé a anular.' });
      }

      // Primero La Nave, después el armado: anularArmado borra el registro.
      // Si La Nave no puede (el envío ya salió), el armado se anula igual —
      // el facturador lo necesita— pero se avisa en pantalla.
      let laNaveAnulacion = null;
      try {
        laNaveAnulacion = await anularEnviosLaNave(orderId);
      } catch (err) {
        laNaveAnulacion = { remitos: [], fallidos: [], sinVerificar: [{ clave: null, error: err.message }] };
      }

      const anulacion = anularArmado(orderId, { autorizadoPor: supervisor.usuario, motivo: datos.motivo, nota });
      if (!anulacion) {
        return sendJSON(res, 404, { error: 'Esta orden no figura como armada en esta PC.' });
      }
      if (laNaveAnulacion) {
        anulacion.laNave = laNaveAnulacion;
        guardarAnulacionesDisco();
      }
      sincronizarArmados().catch(() => {});
      return sendJSON(res, 200, { ok: true, anulacion, laNave: laNaveAnulacion });
    }

    if (pathname === '/api/armado' && req.method === 'GET') {
      const numeroOrden = parsed.searchParams.get('numeroOrden');
      const fechaDesde = parsed.searchParams.get('fechaDesde');
      const fechaHasta = parsed.searchParams.get('fechaHasta');
      const resultado = consultarArmados({ numeroOrden, fechaDesde, fechaHasta });
      return sendJSON(res, 200, { total: resultado.length, armados: resultado });
    }

    if (pathname === '/api/etiquetas/imprimir' && req.method === 'GET') {
      const orderId = String(parsed.searchParams.get('orderId') || '');
      const registro = armados.find(a => a.orderId === orderId);

      if (!registro) {
        res.writeHead(404, { 'Content-Type': 'text/html; charset=utf-8' });
        return res.end('<h1>No se encontró el pedido armado</h1><p>Confirmá el armado antes de imprimir las etiquetas.</p>');
      }

      const cliente = await resolverClienteParaEtiqueta(registro);

      const html = generarHtmlEtiquetas({
        numeroOrden: registro.numeroOrden,
        bultos: registro.bultos,
        cliente
      });

      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      return res.end(html);
    }

    if (pathname === '/api/etiquetas/imprimir-directo' && req.method === 'POST') {
      const raw = await readBody(req);
      const { orderId } = JSON.parse(raw || '{}');
      const registro = armados.find(a => a.orderId === String(orderId || ''));

      if (!registro) {
        return sendJSON(res, 404, { error: 'No se encontró el pedido armado. Confirmá el armado antes de imprimir.' });
      }

      const cfg = leerConfig();
      const nombreImpresora = cfg && cfg.printerName;
      if (!nombreImpresora) {
        return sendJSON(res, 400, { error: 'Todavía no configuraste el nombre de la impresora Zebra. Configurala arriba, en el recuadro de la impresora.' });
      }

      const cliente = await resolverClienteParaEtiqueta(registro);

      try {
        const { totalBultos, diagnostico } = await imprimirEtiquetasDirecto({
          numeroOrden: registro.numeroOrden,
          bultos: registro.bultos,
          cliente,
          nombreImpresora
        });
        registrarImpresion(registro.orderId, req.usuarioActual);
        return sendJSON(res, 200, { ok: true, impresas: totalBultos, diagnostico });
      } catch (err) {
        console.log(`  ⚠ Error al imprimir etiquetas de la orden ${registro.numeroOrden}: ${err.message}`);
        return sendJSON(res, 500, { error: `No se pudo imprimir: ${err.message}` });
      }
    }

    // --- La Nave ---
    if (pathname === '/api/lanave/estado' && req.method === 'GET') {
      const c = credencialesLaNave();
      return sendJSON(res, 200, { habilitado: !!c, prueba: c ? c.ambiente !== 'produccion' : null, kilosMaxBulto: laNave.KILOS_MAX_BULTO });
    }

    // Antes de despachar: arma el plan y lo COTIZA (generarRemito "N", no
    // crea nada). Con eso se ve el precio, cómo entiende La Nave la localidad
    // y sus avisos ("no mercadería pesada", "retira de agencia").
    if (pathname === '/api/lanave/preparar' && req.method === 'POST') {
      const { orderId } = JSON.parse((await readBody(req)) || '{}');
      const armado = armados.find(a => a.orderId === String(orderId || ''));
      if (!armado) return sendJSON(res, 404, { error: 'Esta orden no figura como armada en esta PC.' });
      const activo = envioLaNaveActivo(armado.orderId);
      if (activo) return sendJSON(res, 200, { yaExiste: true, envio: resumenEnvioLaNave(activo) });
      const cli = clienteLaNave();
      if (!cli) return sendJSON(res, 400, { error: 'La conexión con La Nave no está configurada en esta PC.' });

      const { plan, error, montevideo } = await planEnvioLaNave(armado);
      if (error) return sendJSON(res, 200, { ok: false, error, montevideo: !!montevideo });

      const envios = [];
      for (const e of plan.envios) {
        const c = await cli.cotizar({
          producto: e.producto, bultos: e.bultos, kilos: e.kilos,
          destinatario: plan.destinatario, direccion: plan.direccion, localidad: plan.localidad, telefono: plan.telefono
        });
        envios.push({ ...e, precio: c.ok ? c.precio : null, localidadLaNave: c.ok ? c.localidadLaNave : '', error: c.ok ? null : c.error, codigoError: c.ok ? null : c.codigo });
      }
      const conError = envios.filter(e => e.error);
      let errorCotizacion = null;
      if (conError.length) {
        errorCotizacion = conError.some(e => e.codigoError === 18)
          ? `La Nave no reconoce la localidad "${plan.localidad}". Corregila en la ficha del cliente en Contabilium (Ciudad, o una línea "Localidad: …" en Observaciones) y volvé a tocar "Enviar con La Nave".`
          : conError.map(e => `${e.nombre}: ${e.error}`).join(' | ');
      }
      return sendJSON(res, 200, {
        ok: !errorCotizacion,
        error: errorCotizacion,
        prueba: cli.prueba,
        localidad: plan.localidad,
        localidadOrigen: plan.localidadOrigen,
        destinatario: plan.destinatario,
        direccion: plan.direccion,
        envios: envios.map(e => ({ producto: e.producto, nombre: e.nombre, bultos: e.bultos, kilos: e.kilos, kilosBultos: e.kilosBultos, indicesBultos: e.indicesBultos, precio: e.precio, localidadLaNave: e.localidadLaNave, error: e.error })),
        // El precio de La Nave incluye la tasa postal (10%, salvo bultos de
        // más de 20 kg) pero no el IVA (Gabriel, 25/11/2026).
        total: envios.reduce((s, e) => s + (e.precio || 0), 0)
      });
    }

    if (pathname === '/api/lanave/despachar' && req.method === 'POST') {
      const { orderId } = JSON.parse((await readBody(req)) || '{}');
      const id = String(orderId || '');
      if (!id) return sendJSON(res, 400, { error: 'Falta orderId' });
      if (despachosEnCurso.has(id)) return sendJSON(res, 409, { error: 'Esta orden ya se está despachando. Esperá unos segundos.' });
      despachosEnCurso.add(id);
      try {
        const r = await despacharLaNave(id, req.usuarioActual);
        if (r.error) return sendJSON(res, r.status, { error: r.error, envio: resumenEnvioLaNave(r.reg) });
        return sendJSON(res, 200, { ok: true, envio: resumenEnvioLaNave(r.reg) });
      } finally {
        despachosEnCurso.delete(id);
      }
    }

    if (pathname === '/api/lanave/descartar' && req.method === 'POST') {
      const { orderId } = JSON.parse((await readBody(req)) || '{}');
      const id = String(orderId || '');
      if (despachosEnCurso.has(id)) return sendJSON(res, 409, { error: 'Esta orden se está despachando en este momento.' });
      despachosEnCurso.add(id);
      try {
        const r = await descartarDespachoLaNave(id);
        if (r.error) return sendJSON(res, r.status, { error: r.error, envio: resumenEnvioLaNave(envioLaNaveActivo(id)) });
        return sendJSON(res, 200, { ok: true });
      } finally {
        despachosEnCurso.delete(id);
      }
    }

    // Reimprimir no vuelve a llamar a La Nave: sale de lo guardado.
    if (pathname === '/api/lanave/imprimir' && req.method === 'POST') {
      const { orderId } = JSON.parse((await readBody(req)) || '{}');
      const reg = envioLaNaveActivo(String(orderId || ''));
      if (!reg || reg.estado !== 'despachado') {
        return sendJSON(res, 404, { error: 'Esta orden no tiene un envío de La Nave despachado.' });
      }
      const cfg = leerConfig();
      const nombreImpresora = cfg && cfg.printerName;
      if (!nombreImpresora) {
        return sendJSON(res, 400, { error: 'Todavía no configuraste el nombre de la impresora Zebra. Configurala arriba, en el recuadro de la impresora.' });
      }
      try {
        const r = await imprimirEtiquetasLaNave(reg, nombreImpresora);
        registrarImpresion(reg.orderId, req.usuarioActual);
        return sendJSON(res, 200, { ok: true, ...r });
      } catch (err) {
        console.log(`  ⚠ Error al imprimir etiquetas de La Nave de la orden ${reg.numeroOrden}: ${err.message}`);
        return sendJSON(res, 500, { error: `No se pudo imprimir: ${err.message}` });
      }
    }

    if (pathname === '/api/armado/reporte' && req.method === 'GET') {
      const numeroOrden = parsed.searchParams.get('numeroOrden');
      const fechaDesde = parsed.searchParams.get('fechaDesde');
      const fechaHasta = parsed.searchParams.get('fechaHasta');
      const resultado = consultarArmados({ numeroOrden, fechaDesde, fechaHasta });

      const filas = resultado.map(a => ({
        'N° Orden': a.numeroOrden,
        'Fecha de la Orden': a.fechaOrden,
        'Líneas': a.lineas,
        'Unidades': a.unidades,
        'Bultos': a.bultos,
        // Vacío en los armados anteriores a la v1.7.0, que no pedían el peso.
        'Kilos': a.kilos == null ? '' : a.kilos,
        'Kilos por bulto': Array.isArray(a.kilosBultos) ? a.kilosBultos.join(' / ') : '',
        'Armado por': a.usuarioArmado || '-',
        'Armado el': formatearFechaHoraLocal(a.timestamp),
        'Impreso por': a.usuarioImpresion || '-',
        'Impreso el': a.fechaImpresion ? formatearFechaHoraLocal(a.fechaImpresion) : '-',
        // "-" en los armados anteriores a esta versión, que no se verificaban.
        'Orden verificada': a.verificado === undefined ? '-' : (a.verificado ? 'Sí' : 'No')
      }));

      const ws = XLSX.utils.json_to_sheet(filas);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Pedidos Armados');
      const buffer = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', bookSST: true });

      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="reporte_pedidos_armados.xlsx"',
        'Content-Length': buffer.length
      });
      return res.end(buffer);
    }

    // --- Archivos estáticos (la interfaz) ---
    if (req.method === 'GET') {
      return serveStatic(req, res, pathname);
    }

    res.writeHead(404);
    res.end('No encontrado');
  } catch (err) {
    sendJSON(res, 500, { error: err.message });
  }
});

const HOST = (leerConfig() || {}).host || HOST_DEFECTO;

server.listen(PORT, HOST, () => {
  cargarCatalogoInicial();
  cargarArmadosInicial();
  cargarAnulacionesInicial();
  cargarEnviosLaNaveInicial();
  cargarClientesDesdeDiscoSiExiste();
  migrarRolesSiHaceFalta();
  crearUsuarioInicialSiHaceFalta();
  // Necesita red, así que no bloquea el arranque.
  adoptarCredencialesDelPaqueteSiHaceFalta().catch(err => {
    console.log(`  (No se pudieron revisar las credenciales al arrancar: ${err.message})`);
  });

  console.log('==================================================');
  console.log(' Lista de Picking - Contabilium');
  console.log(` Abrí tu navegador en: http://localhost:${PORT}`);
  console.log(` Catálogo cargado: ${catalogoInfo.cantidad} productos (${catalogoInfo.origen})`);
  console.log(` Pedidos armados en el historial: ${armados.length}`);
  const credLN = credencialesLaNave();
  console.log(credLN
    ? ` La Nave: conectada${credLN.ambiente === 'produccion' ? '' : ' (AMBIENTE DE PRUEBA: no genera envíos reales)'}`
    : ' La Nave: sin configurar (falta lanave.json): solo etiqueta propia');
  const supervisores = leerUsuarios().filter(u => u.rol === 'supervisor').map(u => u.usuario);
  if (supervisores.length) {
    console.log(` Supervisores (autorizan pedidos incompletos): ${supervisores.join(', ')}`);
  }
  if (leerUsuarios().length && !rolesDefinidos()) {
    console.log(' ⚠ Todavía no se definió quién es supervisor: por ahora pueden todos.');
  }
  if (HOST !== HOST_DEFECTO) {
    console.log(` ⚠ Escuchando en ${HOST}: la app queda accesible desde la red.`);
  }
  console.log(' Dejá esta ventana abierta mientras usás la app.');
  console.log('==================================================');

  // Reintento de los armados que quedaron sin llegar al facturador: uno al
  // arrancar (por si la PC estuvo apagada) y después cada 5 minutos.
  const pendientesAlArrancar = armadosPendientesDeEnvio().length;
  if (pendientesAlArrancar) {
    console.log(`  ${pendientesAlArrancar} armado(s) todavía sin enviar al facturador; se reintenta ahora.`);
  }
  sincronizarArmados().catch(() => {});
  setInterval(() => { sincronizarArmados().catch(() => {}); }, SYNC_INTERVALO_MS);

  // Actualiza la caché de clientes en segundo plano (no bloquea el arranque).
  // Si todavía no hay credenciales configuradas, simplemente no hace nada
  // hasta que se impriman etiquetas por primera vez.
  cargarClientes().catch(err => {
    console.log(`  (No se pudo refrescar la caché de clientes al arrancar: ${err.message})`);
  });

  // Abre el navegador automáticamente
  const url = `http://localhost:${PORT}`;
  const cmd = process.platform === 'win32'
    ? `start ${url}`
    : process.platform === 'darwin'
      ? `open ${url}`
      : `xdg-open ${url}`;
  exec(cmd, () => {});
});
