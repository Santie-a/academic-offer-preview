import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseOffer, parseTime, parseDate, parsePrograms, parseSemester, titleCase, offerSignature, diffSignatures, isMonitoriaColor, subjectView, groupWhen } from '../js/parser.js';
import { readWorkbook } from '../js/xlsx.js';
import { plan } from '../js/scheduler.js';
import { HEADER, row, t, makeXlsx } from './helpers.js';

const wb = (rows) => ({ date1904: false, sheets: [{ name: 'Otra', hidden: false, rows: [['Categoria', 'Valor']] }, { name: 'OFERTA', hidden: false, rows }] });

test('parseTime acepta fracciones de Excel y textos', () => {
  assert.equal(parseTime(t(7)), 420);
  assert.equal(parseTime(t(12, 30)), 750);
  assert.equal(parseTime(46412 + t(9)), 540);
  assert.equal(parseTime('7:00'), 420);
  assert.equal(parseTime('13:30'), 810);
  assert.equal(parseTime('1:30 p. m.'), 810);
  assert.equal(parseTime('12:00 a.m.'), 0);
  assert.equal(parseTime('7'), 420);
  assert.equal(parseTime(''), null);
  assert.equal(parseTime('mañana'), null);
});

test('parseDate entiende seriales y textos', () => {
  assert.equal(parseDate(46412), '2027-01-25');
  assert.equal(parseDate(46536), '2027-05-29');
  assert.equal(parseDate('29/01/2027'), '2027-01-29');
  assert.equal(parseDate('2027-02-12'), '2027-02-12');
});

test('parsePrograms separa por comas e "y"', () => {
  assert.deepEqual(parsePrograms('MA01, MA02, , EC04 y FI01, ADM1 '), ['MA01', 'MA02', 'EC04', 'FI01', 'ADM1']);
});

test('parseSemester reconoce rangos y electivas', () => {
  assert.deepEqual(parseSemester('3-4').nums, [3, 4]);
  assert.deepEqual(parseSemester('4-6').nums, [4, 5, 6]);
  assert.deepEqual(parseSemester(7).nums, [7]);
  const e = parseSemester('ELECTIVA - INT. ARTIFICIAL');
  assert.equal(e.elective, true);
  assert.equal(e.electiveArea, 'INT. ARTIFICIAL');
});

test('titleCase respeta minúsculas y siglas', () => {
  assert.equal(titleCase('CÁLCULO 2'), 'Cálculo 2');
  assert.equal(titleCase('LÓGICA PARA CIENCIAS DE LA COMPUTACIÓN'), 'Lógica para Ciencias de la Computación');
  assert.equal(titleCase('NMC: ADN Y LA EVOLUCIÓN DEL HOMBRE'), 'NMC: ADN y la Evolución del Hombre');
  assert.equal(titleCase('HERRAMIENTAS CAD-CAE'), 'Herramientas CAD-CAE');
});

test('parseOffer agrupa materias, componentes y grupos', () => {
  const rows = [
    HEADER,
    row({ code: 11310004, name: 'CÁLCULO 2', programs: 'MA01, ISE1', semester: '3', days: { 0: [9, 11], 2: [13, [14, 30]] } }),
    row({ code: 73210064, name: 'FÍSICA 1 LABORATORIO', group: 1, days: { 1: [7, 9] } }),
    row({ code: 73210064, name: 'FÍSICA 1 LABORATORIO', group: 2, days: { 1: [13, 15] } }),
    row({ code: 73210064, name: 'FÍSICA 1 MAGISTRAL', group: 1, days: { 2: [11, [12, 30]] } }),
    row({ code: 11320039, name: 'PASANTÍA', programs: 'IIN1' }),
    row({ code: 11310028, name: 'SEMINARIO DE GRADO ', days: { 4: [11, 13] }, dates: '29/01/2027, 12/02/2027' }),
    [null, null, null, null, null, null, 'Nota al pie sin datos'],
  ];
  const offer = parseOffer(wb(rows));
  assert.equal(offer.sheetName, 'OFERTA');
  assert.equal(offer.stats.subjects, 4);
  assert.equal(offer.stats.groups, 6);
  assert.equal(offer.stats.unscheduled, 1);
  assert.deepEqual(offer.programs, ['IIN1', 'ISE1', 'MA01']);

  const calc = offer.subjects.find((s) => s.code === '11310004');
  assert.equal(calc.displayName, 'Cálculo 2');
  assert.deepEqual(calc.components[0].groups[0].sessions, [
    { day: 0, start: 540, end: 660 },
    { day: 2, start: 780, end: 870 },
  ]);
  assert.equal(calc.components[0].groups[0].startDate, '2027-01-25');

  const fis = offer.subjects.find((s) => s.code === '73210064');
  assert.equal(fis.displayName, 'Física 1');
  assert.deepEqual(fis.components.map((c) => c.displayLabel), ['Laboratorio', 'Magistral']);
  assert.equal(fis.components[0].groups.length, 2);

  const sem = offer.subjects.find((s) => s.code === '11310028');
  assert.deepEqual(sem.components[0].groups[0].dates, ['2027-01-29', '2027-02-12']);
});

test('parseOffer falla con un mensaje claro si no hay tabla', () => {
  assert.throws(() => parseOffer({ sheets: [{ name: 'x', rows: [['hola']] }] }), /tabla de oferta/);
});

test('detecta grupos nuevos, eliminados y con cambios', () => {
  const base = [HEADER, row({ code: 1, name: 'A', days: { 0: [7, 9] } }), row({ code: 2, name: 'B', days: { 1: [7, 9] } })];
  const next = [HEADER, row({ code: 1, name: 'A', days: { 0: [9, 11] } }), row({ code: 3, name: 'C', days: { 1: [7, 9] } })];
  const d = diffSignatures(offerSignature(parseOffer(wb(base))), offerSignature(parseOffer(wb(next))));
  assert.deepEqual(d.added.map((g) => g.name), ['C']);
  assert.deepEqual(d.removed.map((g) => g.name), ['B']);
  assert.deepEqual(d.changed.map((g) => g.name), ['A']);
});

test('lee varias sesiones del mismo día en una celda (una por línea)', () => {
  const r1 = row({ code: 11320008, name: 'MATHEMATICAL MODELING', group: 2, days: { 1: [11, 13] } });
  r1[16] = '7:00\r\n11:00'; // jueves inicio
  r1[17] = '9:00\r\n13:00'; // jueves fin
  const r2 = row({ code: 5, name: 'RANGOS', days: {} });
  r2[10] = '7:00 - 9:00\n14:00 - 16:00'; // lunes, rango por línea sin columna de fin
  const offer = parseOffer(wb([HEADER, r1, r2]));
  assert.deepEqual(offer.warnings, []);
  const mm = offer.subjects.find((s) => s.code === '11320008');
  assert.deepEqual(mm.components[0].groups[0].sessions, [
    { day: 1, start: 660, end: 780 },
    { day: 3, start: 420, end: 540 },
    { day: 3, start: 660, end: 780 },
  ]);
  const rg = offer.subjects.find((s) => s.code === '5');
  assert.deepEqual(rg.components[0].groups[0].sessions, [
    { day: 0, start: 420, end: 540 },
    { day: 0, start: 840, end: 960 },
  ]);
});

test('advierte si las líneas de inicio y fin no coinciden', () => {
  const r1 = row({ code: 1, name: 'A', days: {} });
  r1[16] = '7:00\n11:00';
  r1[17] = t(9);
  const offer = parseOffer(wb([HEADER, r1]));
  assert.equal(offer.warnings.length, 1);
  assert.equal(offer.subjects[0].components[0].groups[0].sessions.length, 0);
});

test('unifica la mayúscula inicial del área', () => {
  const offer = parseOffer(wb([HEADER, row({ code: 1, name: 'A', area: 'ciclo básico matemáticas 1' })]));
  assert.equal(offer.subjects[0].area, 'Ciclo básico matemáticas 1');
});

// ---------------------------------------------------------------- monitorías

const RED = 'C00000';
const red = (cell) => ({ v: cell, color: RED });
/** Marca en rojo las horas de un día (0 = lunes) de una fila creada con row(). */
const markRed = (r, day) => {
  r[10 + day * 2] = red(r[10 + day * 2]);
  r[11 + day * 2] = red(r[11 + day * 2]);
  return r;
};
const readXlsx = async (rows) => parseOffer(await readWorkbook(makeXlsx(rows)));

test('isMonitoriaColor reconoce tonos de rojo', () => {
  assert.equal(isMonitoriaColor('C00000'), true);
  assert.equal(isMonitoriaColor('FF0000'), true);
  assert.equal(isMonitoriaColor('00B050'), false);
  assert.equal(isMonitoriaColor('000000'), false);
  assert.equal(isMonitoriaColor(null), false);
});

test('las horas en rojo son monitoría y se pueden planificar solas', async () => {
  const offer = await readXlsx([
    HEADER,
    markRed(row({ code: 1, name: 'CÁLCULO 1', group: 1, days: { 0: [11, 13], 2: [13, [14, 30]] } }), 0),
    row({ code: 2, name: 'TOPOLOGÍA', group: 1, days: { 1: [9, [10, 30]] } }),
  ]);
  const calc = offer.subjects.find((s) => s.code === '1');
  assert.deepEqual(calc.components[0].groups[0].sessions, [
    { day: 0, start: 660, end: 780, kind: 'monitoria' },
    { day: 2, start: 780, end: 870 },
  ]);
  assert.equal(offer.stats.monitorias, 1);
  assert.equal(offer.subjects.find((s) => s.code === '2').monitoria, null);

  const mon = subjectView(calc, 'monitoria');
  assert.equal(mon.mode, 'monitoria');
  assert.deepEqual(mon.components[0].groups.map((g) => [g.id, g.sessions, g.minutes]), [
    ['c:1|CALCULO 1|1|monitoria', [{ day: 0, start: 660, end: 780, kind: 'monitoria' }], 120],
  ]);
  assert.equal(subjectView(calc), calc);
  assert.match(groupWhen(calc.components[0].groups[0]), /0@660-780m/);
  assert.ok(calc.search.includes('MONITORIA'));
});

test('grupos con la misma monitoría se unen y los tramos de texto conservan su color', async () => {
  const g2 = row({ code: 3, name: 'MODELING', group: 2, days: { 1: [11, 13] } });
  // Jueves: "7:00⏎11:00" con 7:00 en rojo (hereda de la celda) y 11:00 en negro.
  g2[16] = { color: RED, runs: [{ text: '7:00\r\n' }, { text: '11:00', color: null }] };
  g2[17] = { color: RED, runs: [{ text: '9:00\r\n' }, { text: '13:00', color: null }] };
  const offer = await readXlsx([HEADER, markRed(row({ code: 3, name: 'MODELING', group: 1, days: { 0: [9, 11], 3: [7, 9] } }), 3), g2]);
  assert.deepEqual(offer.warnings, []);
  const s = offer.subjects[0];
  assert.deepEqual(s.components[0].groups[1].sessions, [
    { day: 1, start: 660, end: 780 },
    { day: 3, start: 420, end: 540, kind: 'monitoria' },
    { day: 3, start: 660, end: 780 },
  ]);
  const monGroups = s.monitoria.components[0].groups;
  assert.equal(monGroups.length, 1);
  assert.equal(monGroups[0].label, '1, 2');
  assert.deepEqual(monGroups[0].labels, ['1', '2']);

  // Solo monitoría: una sola opción con el jueves 7:00–9:00.
  const result = plan([{ subject: subjectView(s, 'monitoria'), pins: {} }]);
  assert.equal(result.total, 1);
  assert.deepEqual(result.options[0].picks[0].group.sessions, [{ day: 3, start: 420, end: 540, kind: 'monitoria' }]);
});
