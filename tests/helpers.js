import { deflateRawSync } from 'node:zlib';

// Construye un .xlsx mínimo en memoria (ZIP + XML) para probar el lector.
function crc32(buf) {
  let c;
  const table = crc32.table || (crc32.table = Array.from({ length: 256 }, (_, n) => {
    c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    return c >>> 0;
  }));
  let crc = 0xffffffff;
  for (const b of buf) crc = table[(crc ^ b) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

export function zip(files) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const nameBuf = Buffer.from(name);
    const raw = Buffer.from(content);
    const data = deflateRawSync(raw);
    const crc = crc32(raw);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    locals.push(local, nameBuf, data);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(raw.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, nameBuf);
    offset += 30 + nameBuf.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  const n = Object.keys(files).length;
  end.writeUInt16LE(n, 8);
  end.writeUInt16LE(n, 10);
  end.writeUInt32LE(cd.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, end]);
}

const xmlEsc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function colName(i) {
  let s = '';
  i++;
  while (i > 0) {
    const m = (i - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}

const runXml = (run) => {
  const rPr = run.color === undefined ? '' : run.color === null ? '<rPr><sz val="10"/></rPr>' : `<rPr><color rgb="FF${run.color}"/></rPr>`;
  return `<r>${rPr}<t xml:space="preserve">${xmlEsc(run.text)}</t></r>`;
};

/**
 * Crea un .xlsx con una hoja a partir de una matriz de valores.
 * Una celda puede ser un valor, `{ v, color }` (letra de color, RRGGBB) o
 * `{ runs: [{ text, color }], color }` (texto enriquecido; color undefined = hereda de la celda).
 */
export function makeXlsx(rows, { sheetName = 'OFERTA', merges = [] } = {}) {
  const strings = [];
  const idx = new Map();
  const colors = [];
  const styleOf = (color) => {
    if (!color) return '';
    if (!colors.includes(color)) colors.push(color);
    return ` s="${colors.indexOf(color) + 1}"`;
  };
  const sharedIndex = (key, xml) => {
    if (!idx.has(key)) {
      idx.set(key, strings.length);
      strings.push(xml);
    }
    return idx.get(key);
  };
  const sheetRows = rows
    .map((row, r) => {
      const cells = row
        .map((cell, c) => {
          if (cell === null || cell === undefined) return '';
          const ref = `${colName(c)}${r + 1}`;
          const isObj = typeof cell === 'object';
          const v = isObj ? cell.v : cell;
          const s = styleOf(isObj ? cell.color : null);
          if (isObj && cell.runs) {
            const i = sharedIndex(JSON.stringify(cell.runs), cell.runs.map(runXml).join(''));
            return `<c r="${ref}"${s} t="s"><v>${i}</v></c>`;
          }
          if (typeof v === 'number') return `<c r="${ref}"${s}><v>${v}</v></c>`;
          const i = sharedIndex(v, `<t xml:space="preserve">${xmlEsc(v)}</t>`);
          return `<c r="${ref}"${s} t="s"><v>${i}</v></c>`;
        })
        .join('');
      return `<row r="${r + 1}">${cells}</row>`;
    })
    .join('');
  const mergeXml = merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : '';
  return zip({
    '[Content_Types].xml': '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
    'xl/workbook.xml': `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${xmlEsc(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
    'xl/sharedStrings.xml': `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${strings.map((x) => `<si>${x}</si>`).join('')}</sst>`,
    'xl/styles.xml': `<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="${colors.length + 1}"><font><sz val="11"/><name val="Calibri"/></font>${colors.map((c) => `<font><sz val="11"/><color rgb="FF${c}"/><name val="Calibri"/></font>`).join('')}</fonts><cellXfs count="${colors.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${colors.map((_, i) => `<xf numFmtId="0" fontId="${i + 1}" fillId="0" borderId="0" xfId="0" applyFont="1"/>`).join('')}</cellXfs></styleSheet>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${sheetRows}</sheetData>${mergeXml}</worksheet>`,
  });
}

export const t = (h, m = 0) => (h * 60 + m) / 1440; // hora como fracción de día (Excel)

export const HEADER = ['PREGRADO / POSGRADO', ' PROGRAMA', 'SEMESTRE', 'ÁREA', 'CÓDIGO', 'CODIGO COMPARTIDO', 'NOMBRE ASIGNATURA', 'GRUPO', 'FECHA INICIO ', 'FECHA FIN', 'LUNES', null, 'MARTES', null, 'MIÉRCOLES', null, 'JUEVES', null, 'VIERNES', null, 'SÁBADO', null, 'SEDE', 'FECHAS CLASE'];

/** Fila con el mismo formato de la oferta. days: {0: [inicio, fin], ...} en horas. */
export function row({ programs = 'MA01', semester = '1', area = 'Área', code, shared = null, name, group = 1, days = {}, dates = null }) {
  const r = ['1-PREGRADO', programs, semester, area, code, shared, name, group, 46412, 46536];
  for (let d = 0; d < 6; d++) {
    const v = days[d];
    r.push(v ? t(...[].concat(v[0])) : null, v ? t(...[].concat(v[1])) : null);
  }
  r.push('CLAUSTRO', dates);
  return r;
}
