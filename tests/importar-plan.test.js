'use strict';
/**
 * Excel con PLAN DE FABRICACION: los pedidos que ya arrancaron quedan con su plan de etapas
 * (completadas, en curso y pendientes) y el taller los sigue como si se hubieran cargado a mano.
 */
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

process.emitWarning = () => {};
const { crearServidor } = require('../src/servidor');
const { crearLibro } = require('../src/excel');
const { leerPlan } = require('../src/importar');

const AHORA = new Date('2026-12-01T15:00:00Z');
const OPERARIO = 4;
const COMPRAS = 2;
let base;
let carpeta;
let servidor;

test.before(async () => {
  carpeta = fs.mkdtempSync(path.join(os.tmpdir(), 'lima-plan-'));
  ({ servidor } = crearServidor({ rutaBase: path.join(carpeta, 'pruebas.db'), ahora: () => AHORA, conIngreso: false }));
  await new Promise((listo) => servidor.listen(0, '127.0.0.1', listo));
  base = `http://127.0.0.1:${servidor.address().port}`;
});

test.after(async () => {
  servidor.closeAllConnections();
  await new Promise((listo) => servidor.close(listo));
  fs.rmSync(carpeta, { recursive: true, force: true });
});

async function pedir(metodo, ruta, cuerpo, extra = {}) {
  const r = await fetch(base + ruta, {
    method: metodo,
    headers: { 'Content-Type': cuerpo instanceof Buffer ? 'application/octet-stream' : 'application/json', ...extra },
    body: cuerpo instanceof Buffer ? cuerpo : cuerpo && JSON.stringify(cuerpo),
  });
  return { estado: r.status, datos: await r.json() };
}

const ev = (tipo, fecha_hora, extra = {}) => ({ tipo, fecha_hora, ...extra });
const PLAN = 'Corte → Soldadura → Pintura';

function libro() {
  const filas = [
    // Finalizado: todo el plan completo
    ['0801-ABC-E-01', '2026-11-02', '2026-11-20', 'Cliente Prueba', 'Terminado', PLAN, JSON.stringify([
      ev('alta', '2026-11-02T09:00:00-03:00'), ev('recepcion', '2026-11-03T10:00:00-03:00'),
      ev('inicio', '2026-11-03T11:00:00-03:00', { etapa: 'Corte', detalle: `Plan: ${PLAN}`, usuario: 'Operario 2' }),
      ev('etapa_fin', '2026-11-03T15:00:00-03:00', { etapa: 'Corte' }),
      ev('etapa_inicio', '2026-11-04T08:30:00-03:00', { etapa: 'Soldadura' }),
      ev('pausa', '2026-11-04T10:00:00-03:00', { etapa: 'Soldadura', causa: 'Falta de material', detalle: 'Faltan electrodos' }),
      ev('recepcion_parcial', '2026-11-05T09:00:00-03:00', { detalle: 'Electrodos' }),
      ev('continuar', '2026-11-05T09:30:00-03:00', { etapa: 'Soldadura' }),
      ev('etapa_fin', '2026-11-05T16:00:00-03:00', { etapa: 'Soldadura' }),
      ev('etapa_inicio', '2026-11-06T08:00:00-03:00', { etapa: 'Pintura' }),
      ev('etapa_fin', '2026-11-06T12:00:00-03:00', { etapa: 'Pintura' }),
      ev('finalizar', '2026-11-06T12:10:00-03:00', { etapa: 'Pintura' }),
    ])],
    // En proceso: Corte completa, Soldadura en curso
    ['0802-ABC-E-01', '2026-11-25', '2026-12-10', 'Cliente Prueba', 'En curso', PLAN, JSON.stringify([
      ev('alta', '2026-11-25T09:00:00-03:00'), ev('recepcion', '2026-11-26T10:00:00-03:00'),
      ev('inicio', '2026-11-26T11:00:00-03:00', { etapa: 'Corte', detalle: `Plan: ${PLAN}` }),
      ev('etapa_fin', '2026-11-27T10:00:00-03:00', { etapa: 'Corte' }),
      ev('etapa_inicio', '2026-11-27T11:00:00-03:00', { etapa: 'Soldadura' }),
    ])],
    // Pausado por falta de material en Corte (sin la llegada todavía)
    ['0803-ABC-U-01', '2026-11-26', '2026-12-05', 'Cliente Prueba', 'Pausado', '', JSON.stringify([
      ev('alta', '2026-11-26T09:00:00-03:00'), ev('recepcion', '2026-11-26T10:00:00-03:00'),
      ev('inicio', '2026-11-27T08:00:00-03:00', { etapa: 'Corte', detalle: `Plan: ${PLAN}` }),
      ev('pausa', '2026-11-27T09:00:00-03:00', { etapa: 'Corte', causa: 'Falta de material', detalle: 'Falta chapa' }),
    ])],
    // Etapa que empieza sin terminar la anterior: se omite
    ['0804-ABC-E-01', '2026-11-26', '2026-12-05', 'Cliente Prueba', 'Mal armado', PLAN, JSON.stringify([
      ev('alta', '2026-11-26T09:00:00-03:00'), ev('recepcion', '2026-11-26T10:00:00-03:00'),
      ev('inicio', '2026-11-27T08:00:00-03:00', { etapa: 'Corte' }),
      ev('etapa_inicio', '2026-11-27T09:00:00-03:00', { etapa: 'Soldadura' }),
    ])],
  ];
  return crearLibro([{
    nombre: 'Proyectos',
    columnas: ['ID', 'FECHA IN', 'PLAZO ENTREGA', 'CLIENTE', 'NOMBRE PROYECTO', 'PLAN DE FABRICACION', 'HISTORIAL EVENTOS (JSON)'].map((titulo) => ({ titulo })),
    filas,
  }]);
}

test('leerPlan: acepta flechas, punto y coma y el prefijo "Plan:"', () => {
  assert.deepEqual(leerPlan('Plan: Corte → Plegado →  Soldadura'), ['Corte', 'Plegado', 'Soldadura']);
  assert.deepEqual(leerPlan('Corte; Pintura'), ['Corte', 'Pintura']);
  assert.equal(leerPlan(''), null);
});

test('importar con plan: etapas, estados, operarios y el taller sigue funcionando', async () => {
  const { datos: r } = await pedir('POST', '/api/planilla/importar', libro(), { 'X-Usuario': '1', 'X-Confirmar': 'si' });
  assert.equal(r.guardado, true);
  assert.equal(r.nuevos, 3);
  assert.equal(r.omitidos.length, 1);
  assert.match(r.omitidos[0].motivo, /empieza antes de completar "Corte"/);

  const { datos: fin } = await pedir('GET', '/api/proyectos/0801-ABC-E-01');
  assert.equal(fin.estado, 'finalizado');
  assert.equal(fin.todas_completadas, true);
  assert.deepEqual(fin.plan.map((e) => e.estado), ['completada', 'completada', 'completada']);
  assert.equal(fin.eventos.find((e) => e.tipo === 'inicio').usuario, 'Operario 2');
  assert.ok(fin.eventos.some((e) => e.tipo === 'etapa_fin'), 'los eventos de etapa se guardan tal cual');

  const { datos: curso } = await pedir('GET', '/api/proyectos/0802-ABC-E-01');
  assert.equal(curso.etapa_actual, 'Soldadura');
  assert.deepEqual(curso.plan.map((e) => e.estado), ['completada', 'en_curso', 'pendiente']);
  assert.equal((await pedir('POST', '/api/proyectos/0802-ABC-E-01/completar-etapa', { id_usuario: OPERARIO })).estado, 200);
  assert.equal((await pedir('POST', '/api/proyectos/0802-ABC-E-01/iniciar-etapa', { id_usuario: OPERARIO })).datos.etapa_actual, 'Pintura');

  // El plan sale del detalle "Plan: …" del inicio aunque falte la columna.
  const { datos: pausado } = await pedir('GET', '/api/proyectos/0803-ABC-U-01');
  assert.equal(pausado.tiene_plan, true);
  assert.equal(pausado.pausa_actual.causa, 'Falta de material');
  assert.equal((await pedir('POST', '/api/proyectos/0803-ABC-U-01/continuar', { id_usuario: OPERARIO })).estado, 409);
  await pedir('POST', '/api/proyectos/0803-ABC-U-01/recepcion-parcial', { id_usuario: COMPRAS, material: 'Chapa' });
  assert.equal((await pedir('POST', '/api/proyectos/0803-ABC-U-01/continuar', { id_usuario: OPERARIO })).estado, 200);

  const etapas = (await pedir('GET', '/api/etapas')).datos;
  assert.deepEqual(etapas, ['Corte', 'Soldadura', 'Pintura']);
});
