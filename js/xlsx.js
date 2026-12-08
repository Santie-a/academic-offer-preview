// Lector mínimo de archivos .xlsx sin dependencias.
// Un .xlsx es un ZIP con XML dentro: se descomprime con DecompressionStream
// (nativo del navegador) y se lee el XML con expresiones regulares.
// Todo ocurre en el dispositivo del usuario; nada se envía a un servidor.

export class XlsxError extends Error {
  constructor(code, message) {
    super(message);
    this.code = code;
  }
}

const utf8 = new TextDecoder('utf-8');

/**
 * Lee un libro de Excel (.xlsx) y devuelve sus hojas como matrices de celdas.
 * Además del valor, cada hoja trae `fmt`: el color de letra de las celdas que lo tienen
 * (y de cada tramo de texto, si la celda mezcla colores), en `fmt[fila][columna]`.
 * @param {ArrayBuffer|Uint8Array} buffer
 * @returns {Promise<{date1904: boolean, sheets: {name: string, hidden: boolean, rows: any[][], hiddenRows: number[], fmt: CellFmt[][]}[]}>}
 */
export async function readWorkbook(buffer) {
  const files = await unzip(buffer, (name) => name.startsWith('xl/'));

  const workbookXml = files.get('xl/workbook.xml');
  if (!workbookXml) {
    throw new XlsxError('not-xlsx', 'El archivo no parece ser un libro de Excel (.xlsx).');
  }

  const date1904 = /<(?:\w+:)?workbookPr\b[^>]*\bdate1904\s*=\s*["'](?:1|true)["']/.test(workbookXml);
  const rels = parseRels(files.get('xl/_rels/workbook.xml.rels') || '', 'xl/');

  let sst = { texts: [], runs: [] };
  const sstPath = [...rels.values()].find((r) => /sharedStrings$/i.test(r.type))?.target || 'xl/sharedstrings.xml';
  if (files.has(sstPath)) sst = parseSharedStrings(files.get(sstPath));
  const stylesPath = [...rels.values()].find((r) => /\/styles$/i.test(r.type))?.target || 'xl/styles.xml';
  const xfFonts = files.has(stylesPath) ? parseStyles(files.get(stylesPath)) : [];

  const sheets = [];
  for (const m of workbookXml.matchAll(/<(?:\w+:)?sheet\b([^>]*?)\/?>/g)) {
    const a = attrs(m[1]);
    const relId = Object.entries(a).find(([k]) => k === 'id' || k.endsWith(':id'))?.[1];
    const target = rels.get(relId)?.target;
    if (!target || !files.has(target)) continue;
    const { rows, hiddenRows, fmt } = parseSheet(files.get(target), sst, xfFonts);
    sheets.push({
      name: decodeXml(a.name || ''),
      hidden: a.state === 'hidden' || a.state === 'veryHidden',
      rows,
      hiddenRows,
      fmt,
    });
  }
  if (!sheets.length) throw new XlsxError('no-sheets', 'El libro no contiene hojas legibles.');
  return { date1904, sheets };
}

// ---------------------------------------------------------------- ZIP

async function unzip(buffer, filter) {
  const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);

  // Fin del directorio central (End Of Central Directory).
  let eocd = -1;
  const stop = Math.max(0, u8.length - 65557);
  for (let i = u8.length - 22; i >= stop; i--) {
    if (dv.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) {
    throw new XlsxError(
      'not-zip',
      'No se pudo leer el archivo. Asegúrate de que sea un .xlsx (si es .xls, ábrelo en Excel y guárdalo como .xlsx).',
    );
  }

  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const out = new Map();

  for (let n = 0; n < count; n++) {
    if (p + 46 > u8.length || dv.getUint32(p, true) !== 0x02014b50) {
      throw new XlsxError('bad-zip', 'El archivo está dañado o incompleto.');
    }
    const method = dv.getUint16(p + 10, true);
    const compressedSize = dv.getUint32(p + 20, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOffset = dv.getUint32(p + 42, true);
    const name = utf8
      .decode(u8.subarray(p + 46, p + 46 + nameLen))
      .replace(/\\/g, '/')
      .replace(/^\/+/, '')
      .toLowerCase();
    p += 46 + nameLen + extraLen + commentLen;

    if (!filter(name) || name.endsWith('/')) continue;

    const localNameLen = dv.getUint16(localOffset + 26, true);
    const localExtraLen = dv.getUint16(localOffset + 28, true);
    const start = localOffset + 30 + localNameLen + localExtraLen;
    const data = u8.subarray(start, start + compressedSize);

    let raw;
    if (method === 0) raw = data;
    else if (method === 8) raw = await inflateRaw(data);
    else throw new XlsxError('zip-method', 'El archivo usa una compresión no soportada.');
    out.set(name, utf8.decode(raw));
  }
  return out;
}

async function inflateRaw(data) {
  if (typeof DecompressionStream === 'undefined') {
    throw new XlsxError('no-decompress', 'Tu navegador es demasiado antiguo para leer archivos .xlsx. Actualízalo e intenta de nuevo.');
  }
  const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

// ---------------------------------------------------------------- XML

const ENTITIES = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

export function decodeXml(s) {
  return String(s)
    .replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) => {
      if (e[0] === '#') {
        const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
        return Number.isFinite(code) ? String.fromCodePoint(code) : m;
      }
      return ENTITIES[e] ?? m;
    })
    .replace(/_x([0-9a-fA-F]{4})_/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function attrs(s) {
  const out = {};
  for (const m of String(s).matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    out[m[1]] = m[2] ?? m[3];
  }
  return out;
}

function resolvePath(base, target) {
  if (target.startsWith('/')) return target.slice(1).toLowerCase();
  const parts = (base + target).split('/');
  const stack = [];
  for (const part of parts) {
    if (part === '..') stack.pop();
    else if (part !== '.' && part !== '') stack.push(part);
  }
  return stack.join('/').toLowerCase();
}

function parseRels(xml, base) {
  const map = new Map();
  for (const m of xml.matchAll(/<(?:\w+:)?Relationship\b([^>]*?)\/?>/g)) {
    const a = attrs(m[1]);
    if (!a.Id || !a.Target) continue;
    map.set(a.Id, { target: resolvePath(base, decodeXml(a.Target)), type: a.Type || '' });
  }
  return map;
}

function textRuns(xml) {
  let s = '';
  const clean = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
  for (const t of clean.matchAll(/<(?:\w+:)?t\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?t>)/g)) s += t[1] || '';
  return decodeXml(s);
}

/**
 * Tramos de un texto enriquecido (<r>), con su color de letra:
 * `undefined` si el tramo hereda la letra de la celda (sin <rPr>), `null` si usa el color automático.
 * Devuelve null si el texto no tiene tramos.
 */
function richRuns(xml) {
  if (!/<(?:\w+:)?r\b[\s>]/.test(xml)) return null;
  const clean = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
  const runs = [];
  for (const m of clean.matchAll(/<(?:\w+:)?r\b[^>]*>([\s\S]*?)<\/(?:\w+:)?r>/g)) {
    const rPr = /<(?:\w+:)?rPr\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?rPr>)/.exec(m[1]);
    runs.push({ text: textRuns(m[1]), color: rPr ? fontColor(rPr[1] || '') : undefined });
  }
  return runs.length ? runs : null;
}

function parseSharedStrings(xml) {
  const texts = [];
  const runs = [];
  for (const m of xml.matchAll(/<(?:\w+:)?si\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?si>)/g)) {
    texts.push(textRuns(m[1] || ''));
    runs.push(richRuns(m[1] || ''));
  }
  return { texts, runs };
}

// Colores de la paleta antigua de Excel (atributo indexed) que se usan para resaltar.
const INDEXED = { 2: 'FF0000', 3: '00FF00', 10: 'FF0000', 11: '00FF00', 16: '800000', 17: '008000', 53: 'FF6600', 60: '993300' };

/** Color RGB (6 dígitos hexadecimales, sin canal alfa) de la etiqueta <color> dentro de una fuente, o null. */
function fontColor(fontXml) {
  const m = /<(?:\w+:)?color\b([^>]*?)\/?>/.exec(fontXml);
  if (!m) return null;
  const a = attrs(m[1]);
  if (a.rgb && /^[0-9a-f]{6,8}$/i.test(a.rgb)) return a.rgb.slice(-6).toUpperCase();
  if (a.indexed !== undefined) return INDEXED[a.indexed] || null;
  return null; // colores del tema: no se interpretan
}

/** Para cada estilo de celda (índice s="…"), el color de su letra. */
function parseStyles(xml) {
  const block = (tag) => new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([\\s\\S]*?)<\\/(?:\\w+:)?${tag}>`).exec(xml)?.[1] || '';
  const fonts = [...block('fonts').matchAll(/<(?:\w+:)?font\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?font>)/g)].map((m) => fontColor(m[1] || ''));
  return [...block('cellXfs').matchAll(/<(?:\w+:)?xf\b([^>]*?)(?:\/>|>)/g)].map((m) => {
    const id = attrs(m[1]).fontId;
    return id !== undefined ? fonts[parseInt(id, 10)] ?? null : null;
  });
}

export function colIndex(ref) {
  let n = 0;
  for (const ch of ref) {
    const c = ch.charCodeAt(0);
    if (c >= 65 && c <= 90) n = n * 26 + (c - 64);
    else if (c >= 97 && c <= 122) n = n * 26 + (c - 96);
    else break;
  }
  return n - 1;
}

function parseRef(ref) {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref);
  return m ? { c: colIndex(m[1]), r: parseInt(m[2], 10) - 1 } : null;
}

/**
 * @typedef {{color: string|null, runs: {text: string, color: string|null|undefined}[]|null}} CellFmt
 */
function parseSheet(xml, sst, xfFonts = []) {
  const rows = [];
  const hiddenRows = [];
  const fmt = [];
  const body = /<(?:\w+:)?sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/(?:\w+:)?sheetData>)/.exec(xml)?.[1] || '';

  let nextRow = 0;
  for (const rm of body.matchAll(/<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g)) {
    const ra = attrs(rm[1]);
    const r = ra.r ? parseInt(ra.r, 10) - 1 : nextRow;
    nextRow = r + 1;
    if (ra.hidden === '1' || ra.hidden === 'true') hiddenRows.push(r);

    const row = [];
    let nextCol = 0;
    for (const cm of (rm[2] || '').matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
      const ca = attrs(cm[1]);
      const col = ca.r ? colIndex(ca.r) : nextCol;
      nextCol = col + 1;
      const inner = cm[2];
      if (!inner) continue;

      const type = ca.t || 'n';
      let value;
      let runs = null;
      if (type === 'inlineStr') {
        value = textRuns(inner);
        runs = richRuns(inner);
      } else {
        const vm = /<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/.exec(inner);
        if (!vm) continue;
        const raw = decodeXml(vm[1]);
        if (type === 's') {
          value = sst.texts[parseInt(raw, 10)];
          runs = sst.runs[parseInt(raw, 10)] || null;
        }
        else if (type === 'str' || type === 'd') value = raw;
        else if (type === 'b') value = raw === '1' || raw === 'true';
        else if (type === 'e') value = null;
        else {
          const num = Number(raw);
          value = raw.trim() !== '' && Number.isFinite(num) ? num : raw;
        }
      }
      if (value !== undefined && value !== null && value !== '') {
        row[col] = value;
        const color = ca.s !== undefined ? xfFonts[parseInt(ca.s, 10)] ?? null : null;
        if (color || runs?.some((x) => x.color)) (fmt[r] ||= [])[col] = { color, runs };
      }
    }
    rows[r] = row;
  }
  for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];

  // Celdas combinadas: se copia el valor de la esquina superior izquierda.
  const merges = /<(?:\w+:)?mergeCells\b[\s\S]*?<\/(?:\w+:)?mergeCells>/.exec(xml)?.[0] || '';
  for (const mm of merges.matchAll(/<(?:\w+:)?mergeCell\b([^>]*?)\/?>/g)) {
    const ref = attrs(mm[1]).ref;
    if (!ref || !ref.includes(':')) continue;
    const [a, b] = ref.split(':').map(parseRef);
    if (!a || !b) continue;
    const v = rows[a.r]?.[a.c];
    if (v === undefined) continue;
    for (let r = a.r; r <= b.r; r++) {
      if (!rows[r]) rows[r] = [];
      for (let c = a.c; c <= b.c; c++) {
        if (rows[r][c] === undefined) rows[r][c] = v;
      }
    }
  }
  return { rows, hiddenRows, fmt };
}
