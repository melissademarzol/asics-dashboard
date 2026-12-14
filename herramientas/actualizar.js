// Actualiza index.html con un Excel nuevo de POSCOMM, manteniendo la contraseña.
// Uso:  ASICS_PW='contraseña' node herramientas/actualizar.js "REPORTE VENTAS POSCOM.xlsx"
// Requiere:  npm i xlsx@0.18.5   (en la carpeta herramientas o global)
const fs = require('fs'), path = require('path'), zlib = require('zlib'), crypto = require('crypto');
const XLSX = require('xlsx');
const E = require('./engine.js');
const excel = process.argv[2], pw = process.env.ASICS_PW;
if (!excel || !pw) { console.error('Uso: ASICS_PW=... node herramientas/actualizar.js archivo.xlsx'); process.exit(1); }
const htmlPath = path.join(__dirname, '..', 'index.html');
const html = fs.readFileSync(htmlPath, 'utf8');
const OPEN = '<script id="asics-data" type="application/json">', CLOSE = '</script>';
const a = html.indexOf(OPEN), b = html.indexOf(CLOSE, a);
const enc = JSON.parse(html.slice(a + OPEN.length, b));
function dec(E_, pw_) {
  const key = crypto.pbkdf2Sync(Buffer.from(pw_, 'utf8'), Buffer.from(E_.salt, 'base64'), E_.iter, 32, 'sha256');
  const buf = Buffer.from(E_.ct, 'base64'), tag = buf.subarray(buf.length - 16), ct = buf.subarray(0, buf.length - 16);
  const d = crypto.createDecipheriv('aes-256-gcm', key, Buffer.from(E_.iv, 'base64')); d.setAuthTag(tag);
  let out = Buffer.concat([d.update(ct), d.final()]); if (E_.gz) out = zlib.gunzipSync(out);
  return JSON.parse(out.toString('utf8'));
}
function encr(obj, pw_) {
  const raw = zlib.gzipSync(Buffer.from(JSON.stringify(obj)), {level: 9});
  const salt = crypto.randomBytes(16), iv = crypto.randomBytes(12), iter = 200000;
  const key = crypto.pbkdf2Sync(Buffer.from(pw_, 'utf8'), salt, iter, 32, 'sha256');
  const c = crypto.createCipheriv('aes-256-gcm', key, iv);
  const ct = Buffer.concat([c.update(raw), c.final(), c.getAuthTag()]);
  return {enc: 1, gz: 1, iter, salt: salt.toString('base64'), iv: iv.toString('base64'), ct: ct.toString('base64')};
}
const prev = dec(enc, process.env.ASICS_PW_ANTERIOR || pw);   // para cambiar la contraseña: ASICS_PW_ANTERIOR=vieja ASICS_PW=nueva
const wb = XLSX.read(fs.readFileSync(excel), {type: 'buffer', dense: true});
let hoja = null, prof = null;
for (const n of wb.SheetNames) {
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[n], {header: 1, raw: true, defval: null});
  const head = rows.slice(0, 30).map(r => (r || []).map(x => String(x == null ? '' : x).trim().toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')));
  if (!hoja && head.some(r => r.includes('tienda') && r.includes('ncm') && r.includes('fecha'))) hoja = rows;
  else if (!prof && head.some(r => r.includes('modelocolor') && r.includes('talle'))) prof = rows;
}
const D = E.buildDataset(hoja, prof, path.basename(excel));
if (!prof) D.stock = prev.stock;
D.cfg = prev.cfg;
const out = html.slice(0, a + OPEN.length) + JSON.stringify(encr(D, pw)).replace(/</g, '\\u003c') + html.slice(b);
fs.writeFileSync(htmlPath, out);
console.log('OK: ventas ' + D.min_date + ' a ' + D.max_date + ', ' + D.facts.length + ' filas, stock ' + (prof ? 'actualizado' : 'anterior'));
