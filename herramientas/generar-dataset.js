'use strict';
/**
 * Genera el Excel de demostración (30 proyectos) para "Planilla → Cargar Excel".
 * Cada proyecto trae su historial completo, armado con las mismas reglas del sistema:
 * alta → recepción → inicio con plan → etapas (con pausas y reanudaciones) → finalización.
 *
 *   node herramientas/generar-dataset.js            → crea el Excel en la carpeta actual
 *   node herramientas/generar-dataset.js . salida.xlsx
 */
const path = require('node:path');
const fs = require('node:fs');
const PROTO = path.resolve(process.argv[2] || path.join(__dirname, '..'));
const SALIDA = process.argv[3] || 'Lima-dataset-presentacion-30-proyectos.xlsx';
const { crearLibro, fechaExcel } = require(path.join(PROTO, 'src', 'excel.js'));
const reglas = require(path.join(PROTO, 'src', 'reglas.js'));

// Momento máximo de los eventos: todo tiene que haber pasado antes de cargar el Excel.
const LIMITE = local('2026-12-01', 9, 40);

// ---------- Fechas y horario de trabajo (Argentina, UTC-3; lunes a viernes de 8 a 17) ----------
function local(fecha, h = 0, m = 0) { const [a, me, d] = fecha.split('-').map(Number); return Date.UTC(a, me - 1, d, h + 3, m); }
const H = 3600000;
const diaSemana = (t) => new Date(t - 3 * H).getUTCDay();
const horaLocal = (t) => { const d = new Date(t - 3 * H); return d.getUTCHours() + d.getUTCMinutes() / 60; };
const fechaDe = (t) => new Date(t - 3 * H).toISOString().slice(0, 10);
function iso(t) { const d = new Date(t - 3 * H).toISOString().slice(0, 16); return `${d}:00-03:00`; }
function aLaboral(t) { // lleva el instante al próximo momento de trabajo
  for (;;) {
    const ds = diaSemana(t), h = horaLocal(t);
    if (ds === 0 || ds === 6 || h >= 17) { t = local(fechaDe(t + 24 * H), 8) ; while ([0, 6].includes(diaSemana(t))) t = local(fechaDe(t + 24 * H), 8); continue; }
    if (h < 8) { t = local(fechaDe(t), 8); continue; }
    return t;
  }
}
function sumarLaborales(t, horas) { // suma horas de trabajo (saltea noches y fines de semana)
  t = aLaboral(t);
  let resto = horas * H;
  while (resto > 0) {
    const finDia = local(fechaDe(t), 17);
    const disponible = finDia - t;
    if (resto <= disponible) return t + resto;
    resto -= disponible;
    t = aLaboral(finDia + 60000);
  }
  return t;
}
const redondear = (t) => Math.round(t / (5 * 60000)) * 5 * 60000; // minutos "humanos" (múltiplos de 5)
const sumarDias = (fecha, n) => fechaDe(local(fecha, 12) + n * 24 * H);

// ---------- Azar con semilla (el Excel sale igual cada vez) ----------
function semilla(texto) { let h = 2166136261; for (const c of texto) h = Math.imul(h ^ c.charCodeAt(0), 16777619); return h >>> 0; }
function azar(texto) { let a = semilla(texto); return (min, max) => { a |= 0; a = (a + 0x6D2B79F5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; const r = ((t ^ (t >>> 14)) >>> 0) / 4294967296; return min + r * (max - min); }; }

const HORAS_ETAPA = { Corte: [3, 8], Plegado: [2, 6], Soldadura: [7, 16], Pintura: [3, 7], Armado: [3, 8], 'Terminación': [2, 5] };
const HORAS_PAUSA = { 'Falta de material': [6, 18], 'Máquina o herramienta': [3, 9], 'Espera de otro proceso': [4, 12], Otro: [1, 4] };

const CLIENTES = {
  MPA: 'Minera Puna Austral', LSG: 'Litio Salar Grande', MCB: 'Minera Cerro Blanco', CQU: 'Constructora Quebrada',
  AGV: 'Agroindustrial del Valle', TNO: 'Transportes del Norte', EPU: 'Energía Puna',
};

// ---------- Los 30 proyectos ----------
// estado: fin (finalizado), proc (en proceso), pausa (pausado), listo, pend (pendiente de materiales), canc (cancelado)
// pausas: [etapa, causa, descripción, material que llega (solo falta de material)]
const P = [
  // ----- Finalizados (14) -----
  { id: '0701-MPA-U-01', n: 'Tanque inoxidable 2000 L', d: 'Tanque de acero inoxidable AISI 304 con boca de inspección y patas regulables', m: ['Chapa inoxidable AISI 304 de 3 mm', 'Caño inoxidable 2"', 'Electrodos inoxidables 308L'], in: '2026-09-02', e: 'fin', plan: ['Corte', 'Plegado', 'Soldadura', 'Terminación'], op: 'Operario 1', pausas: [['Soldadura', 'Falta de material', 'Se terminaron los electrodos inoxidables 308L', 'Electrodos inoxidables 308L (2 cajas)']] },
  { id: '0702-LSG-E-01', n: 'Estructura soporte de cinta transportadora', d: 'Bastidor de perfiles UPN para cinta de 18 m, con fondo antióxido y esmalte', m: ['Perfil UPN 120', 'Planchuela 2"x1/4"', 'Fondo antióxido y esmalte'], in: '2026-09-04', e: 'fin', plan: ['Corte', 'Soldadura', 'Pintura', 'Armado'], op: 'Operario 2', pausas: [['Pintura', 'Espera de otro proceso', 'Esperando el secado del fondo antióxido']] },
  { id: '0703-MCB-E-01', n: 'Chute de descarga con revestimiento antidesgaste', d: 'Chute de 1,2 m con placas de desgaste abulonadas', m: ['Chapa SAE 1010 de 6 mm', 'Placas antidesgaste', 'Bulones M16'], in: '2026-09-09', e: 'fin', tarde: true, plan: ['Corte', 'Plegado', 'Soldadura', 'Terminación'], op: 'Operario 3', pausas: [['Corte', 'Máquina o herramienta', 'Pantógrafo de plasma fuera de servicio, se espera al técnico'], ['Soldadura', 'Falta de material', 'Faltan bulones M16 para fijar las placas', 'Bulones M16 con tuerca y arandela']] },
  { id: '0704-CQU-E-01', n: 'Baranda perimetral para pasarela (40 m)', d: 'Baranda de caño estructural con rodapié, pintada', m: ['Caño estructural 40x40', 'Planchuela para rodapié', 'Pintura epoxi amarilla'], in: '2026-09-15', e: 'fin', plan: ['Corte', 'Soldadura', 'Pintura'], op: 'Operario 1', pausas: [] },
  { id: '0705-MPA-U-01', n: 'Tolva de alimentación 5 m³', d: 'Tolva de chapa de 8 mm con refuerzos y compuerta', m: ['Chapa SAE 1010 de 8 mm', 'Perfil ángulo 2"', 'Fondo antióxido'], in: '2026-09-21', e: 'fin', tarde: true, plan: ['Corte', 'Plegado', 'Soldadura', 'Pintura'], op: 'Operario 2', pausas: [['Soldadura', 'Falta de material', 'No alcanzó la chapa de 8 mm para los refuerzos', 'Chapa SAE 1010 de 8 mm (2 hojas)'], ['Pintura', 'Otro', 'Corte de luz en la planta toda la tarde']] },
  { id: '0705-MPA-U-02', n: 'Tapa abisagrada para tolva', d: 'Tapa con bisagras y manija, a juego con la tolva 0705-01', m: ['Chapa SAE 1010 de 3 mm', 'Bisagras pesadas'], in: '2026-09-21', e: 'fin', plan: ['Corte', 'Plegado', 'Soldadura'], op: 'Operario 3', pausas: [] },
  { id: '0706-AGV-E-01', n: 'Carro porta-bobinas', d: 'Carro con ruedas de poliuretano y freno para bobinas de 500 kg', m: ['Tubo estructural 60x60', 'Ruedas de poliuretano con freno', 'Eje de acero SAE 1045'], in: '2026-10-01', e: 'fin', plan: ['Corte', 'Soldadura', 'Armado', 'Pintura'], op: 'Operario 1', pausas: [['Armado', 'Falta de material', 'Faltan las ruedas de poliuretano con freno', 'Ruedas de poliuretano con freno (4 u.)']] },
  { id: '0707-TNO-E-01', n: 'Plataforma de mantenimiento para camiones', d: 'Plataforma con escalera y baranda, desarmable', m: ['Perfil IPN 160', 'Metal desplegado', 'Caño para baranda'], in: '2026-10-06', e: 'fin', plan: ['Corte', 'Soldadura', 'Pintura', 'Armado'], op: 'Operario 2', pausas: [['Soldadura', 'Máquina o herramienta', 'La soldadora MIG tiene una falla en el alimentador de alambre']] },
  { id: '0708-LSG-U-01', n: 'Soportes para cañería de salmuera (24 u.)', d: 'Soportes tipo U con abrazadera, galvanizado en frío', m: ['Planchuela 3"x3/8"', 'Varilla roscada 1/2"', 'Galvanizado en frío'], in: '2026-10-09', e: 'fin', plan: ['Corte', 'Plegado', 'Soldadura', 'Pintura'], op: 'Operario 3', pausas: [['Plegado', 'Espera de otro proceso', 'La plegadora está ocupada con otro pedido urgente']] },
  { id: '0709-EPU-E-01', n: 'Escalera marinera con jaula (12 m)', d: 'Escalera vertical con jaula de protección y descansos', m: ['Planchuela 2"x3/8"', 'Redondo liso 3/4"', 'Pintura epoxi'], in: '2026-10-15', e: 'fin', plan: ['Corte', 'Soldadura', 'Pintura'], op: 'Operario 1', pausas: [] },
  { id: '0710-MCB-E-01', n: 'Rejillas de piso tipo grating (18 u.)', d: 'Rejillas de 1 x 1 m para pasarelas de planta', m: ['Planchuela 25x3', 'Redondo 6 mm'], in: '2026-10-20', e: 'fin', plan: ['Corte', 'Soldadura', 'Terminación'], op: 'Operario 2', pausas: [['Soldadura', 'Falta de material', 'No alcanzó la planchuela de 25x3', 'Planchuela 25x3 (12 barras)']] },
  { id: '0711-MPA-E-01', n: 'Skid para bomba centrífuga', d: 'Base para bomba y motor con bandeja antiderrame', m: ['Perfil UPN 100', 'Chapa de 4 mm para bandeja', 'Bulones de anclaje'], in: '2026-10-23', e: 'fin', tarde: true, plan: ['Corte', 'Soldadura', 'Armado', 'Pintura', 'Terminación'], op: 'Operario 3', pausas: [['Soldadura', 'Máquina o herramienta', 'Se rompió la amoladora grande, se espera el repuesto'], ['Armado', 'Espera de otro proceso', 'Esperando la bomba que envía el cliente para presentar']] },
  { id: '0712-CQU-U-01', n: 'Portón corredizo para obrador', d: 'Portón de 6 m con riel y carro, con malla', m: ['Tubo 80x40', 'Malla romboidal', 'Riel y ruedas para portón'], in: '2026-10-28', e: 'fin', plan: ['Corte', 'Soldadura', 'Pintura', 'Armado'], op: 'Operario 1', pausas: [] },
  { id: '0713-AGV-E-01', n: 'Cajón de herramientas para camioneta', d: 'Cajón de chapa con cerradura y burlete', m: ['Chapa galvanizada de 1,6 mm', 'Cerradura y bisagras', 'Burlete de goma'], in: '2026-10-30', e: 'fin', plan: ['Corte', 'Plegado', 'Soldadura', 'Pintura'], op: 'Operario 2', pausas: [['Pintura', 'Otro', 'Llovió y no se pudo pintar en el patio']] },
  // ----- Cancelado (1) -----
  { id: '0714-TNO-E-01', n: 'Defensa frontal para camión', d: 'Defensa tubular con soportes al chasis', m: ['Caño 3"', 'Chapa de 6 mm'], in: '2026-11-04', e: 'canc', motivo: 'El cliente cambió el modelo del camión y pidió dar de baja el pedido' },
  // ----- En proceso (5) -----
  { id: '0715-MPA-U-01', n: 'Estanque de agua 10.000 L', d: 'Estanque cilíndrico con boca de inspección, escalera y tapa', m: ['Chapa SAE 1010 de 4 mm', 'Caño 3" para conexiones', 'Pintura epoxi interior'], e: 'proc', hasta: local('2026-12-01', 9, 30), corte: { etapa: 'Soldadura' }, plan: ['Corte', 'Plegado', 'Soldadura', 'Pintura', 'Terminación'], op: 'Operario 1', pausas: [['Plegado', 'Espera de otro proceso', 'La plegadora estaba ocupada con el pedido 0716']], plazo: '2026-12-03', reprogramar: { de: '2026-11-28', motivo: 'El cliente pidió agregar una segunda boca de inspección' } },
  { id: '0716-LSG-E-01', n: 'Separador de sólidos', d: 'Separador con malla de acero inoxidable y bandeja de descarga', m: ['Chapa inoxidable de 2 mm', 'Malla inoxidable', 'Perfil ángulo 1 1/2"'], e: 'proc', hasta: local('2026-12-01', 8, 45), corte: { etapa: 'Corte' }, plan: ['Corte', 'Soldadura', 'Armado', 'Terminación'], op: 'Operario 2', pausas: [], plazo: '2026-12-18' },
  { id: '0717-MCB-U-01', n: 'Reparación de balde de pala cargadora', d: 'Recambio de cuchilla y refuerzo de laterales del balde', m: ['Cuchilla de acero antidesgaste', 'Electrodos de recargue', 'Chapa de 12 mm'], e: 'proc', hasta: local('2026-11-30', 16, 10), corte: { etapa: 'Terminación' }, plan: ['Corte', 'Soldadura', 'Terminación'], op: 'Operario 3', pausas: [['Soldadura', 'Falta de material', 'Se terminaron los electrodos de recargue', 'Electrodos de recargue (1 caja)']], plazo: '2026-11-27' },
  { id: '0718-EPU-E-01', n: 'Bastidor para tablero eléctrico', d: 'Bastidor de perfil C con placa de montaje', m: ['Perfil C 80x40', 'Chapa de 2 mm para placa'], e: 'proc', hasta: local('2026-11-30', 15, 20), corte: { entreEtapas: 'Plegado' }, plan: ['Corte', 'Plegado', 'Soldadura', 'Pintura'], op: 'Operario 1', pausas: [], plazo: '2026-12-10' },
  { id: '0719-CQU-E-01', n: 'Pasarela peatonal 15 m', d: 'Pasarela con piso de metal desplegado y barandas', m: ['Perfil UPN 140', 'Metal desplegado pesado', 'Caño para baranda'], e: 'proc', hasta: local('2026-12-01', 9, 0), corte: { etapa: 'Pintura' }, plan: ['Corte', 'Soldadura', 'Pintura', 'Armado'], op: 'Operario 2', pausas: [['Soldadura', 'Otro', 'Faltó el soldador por trámite personal']], plazo: '2026-12-09' },
  // ----- Pausados (3) -----
  { id: '0720-MPA-U-01', n: 'Chute de transferencia', d: 'Chute de transferencia entre cintas con placas Hardox', m: ['Chapa SAE 1010 de 8 mm', 'Placas de desgaste Hardox 450', 'Bulones M20'], e: 'pausa', hasta: local('2026-11-30', 11, 20), plan: ['Corte', 'Plegado', 'Soldadura', 'Terminación'], op: 'Operario 3', pausas: [['Soldadura', 'Falta de material', 'Faltan las placas de desgaste Hardox 450 para el interior']], plazo: '2026-12-04' },
  { id: '0721-TNO-E-01', n: 'Rampa de carga para playón', d: 'Rampa de 4 m con piso antideslizante', m: ['Perfil IPN 200', 'Chapa semilla de melón 6 mm'], e: 'pausa', hasta: local('2026-11-27', 14, 30), plan: ['Corte', 'Soldadura', 'Pintura'], op: 'Operario 1', pausas: [['Corte', 'Máquina o herramienta', 'La sierra sin fin tiene la hoja rota']], plazo: '2026-11-30' },
  { id: '0722-LSG-E-01', n: 'Soportes para paneles solares (30 u.)', d: 'Soportes regulables para paneles del campamento', m: ['Perfil C galvanizado', 'Bulonería galvanizada'], e: 'pausa', hasta: local('2026-11-30', 10, 5), plan: ['Corte', 'Plegado', 'Soldadura', 'Pintura'], op: 'Operario 2', pausas: [['Pintura', 'Espera de otro proceso', 'Las piezas están en el galvanizado, vuelven el jueves']], plazo: '2026-12-15' },
  // ----- Listos para iniciar (3) -----
  { id: '0723-AGV-E-01', n: 'Mesa de trabajo reforzada', d: 'Mesa de 2 x 1 m con tapa de chapa de 6 mm y estante', m: ['Tubo 60x60', 'Chapa de 6 mm'], in: '2026-11-25', e: 'listo', recibido: local('2026-11-27', 11, 15), plazo: '2026-12-12' },
  { id: '0723-AGV-E-02', n: 'Estantería para depósito', d: 'Estantería de 4 niveles, 2 m de alto, a juego con la mesa', m: ['Perfil ángulo ranurado', 'Estantes de chapa'], in: '2026-11-25', e: 'listo', recibido: local('2026-11-27', 11, 15), plazo: '2026-12-12' },
  { id: '0724-MCB-U-01', n: 'Bridas y contrabridas a medida (8 u.)', d: 'Bridas de 6" para línea de relaves', m: ['Chapa de 19 mm', 'Bulones grado 8'], in: '2026-11-26', e: 'listo', recibido: local('2026-11-30', 9, 40), plazo: '2026-12-07' },
  // ----- Pendientes de materiales (4) -----
  { id: '0725-EPU-E-01', n: 'Gabinete metálico para inversor', d: 'Gabinete estanco IP55 con ventilación', m: ['Chapa galvanizada de 1,6 mm', 'Burlete y cerradura', 'Rejillas de ventilación'], in: '2026-11-27', e: 'pend', plazo: '2026-12-16' },
  { id: '0725-EPU-E-02', n: 'Soportes para bandeja portacables', d: 'Ménsulas para bandeja de 300 mm (40 u.)', m: ['Perfil C 40x20', 'Bulonería galvanizada'], in: '2026-11-27', e: 'pend', plazo: '2026-12-16' },
  { id: '0726-CQU-E-01', n: 'Cerramiento lateral de galpón', d: 'Estructura y chapas para cerrar el lateral del galpón', m: ['Perfil C 100x50', 'Chapa trapezoidal', 'Tornillos autoperforantes'], in: '2026-11-30', e: 'pend', plazo: '2026-12-22' },
  { id: '0727-MPA-U-01', n: 'Reparación de tapa de celda de flotación', d: 'Reparación de bisagras y refuerzo de la tapa', m: ['Chapa inoxidable de 4 mm', 'Bisagras inoxidables'], in: '2026-12-01', e: 'pend', plazo: '2026-12-09' },
];

// ---------- Historial de cada proyecto ----------
function historial(p, ingreso) {
  const r = azar(p.id);
  const ev = [];
  const agregar = (t, tipo, extra = {}) => { ev.push({ t: redondear(t), tipo, ...extra }); return redondear(t); };
  let t = agregar(local(ingreso, 8, 0) + r(10, 110) * 60000, 'alta', { detalle: `${p.m.length} materiales indispensables`, usuario: 'Gerencia General' });
  if (p.e === 'pend') return ev;
  if (p.e === 'listo') { agregar(p.recibido, 'recepcion', { detalle: p.m.join(', '), usuario: 'Encargado de Compras' }); return ev; }
  t = agregar(sumarLaborales(t, r(9, 30)), 'recepcion', { detalle: p.m.join(', '), usuario: 'Encargado de Compras' });
  if (p.e === 'canc') { agregar(sumarLaborales(t, r(6, 14)), 'cancelar', { detalle: p.motivo, usuario: 'Gerencia General' }); return ev; }
  if (p.reprogramar) t = agregar(sumarLaborales(t, r(2, 6)), 'reprogramar', { detalle: `${p.reprogramar.de} → ${p.plazo}: ${p.reprogramar.motivo}`, usuario: 'Gerencia General' });
  t = agregar(sumarLaborales(t, r(2, 10)), 'inicio', { etapa: p.plan[0], detalle: `Plan: ${p.plan.join(' → ')}`, usuario: p.op });
  for (const [i, etapa] of p.plan.entries()) {
    if (i > 0) t = agregar(sumarLaborales(t, r(0.3, 2.5)), 'etapa_inicio', { etapa, usuario: p.op });
    const [hmin, hmax] = HORAS_ETAPA[etapa];
    let trabajo = r(hmin, hmax);
    for (const [etapaPausa, causa, detalle, material] of p.pausas.filter((x) => x[0] === etapa)) {
      const antes = trabajo * r(0.3, 0.7);
      trabajo -= antes;
      t = agregar(sumarLaborales(t, antes), 'pausa', { etapa: etapaPausa, causa, detalle, usuario: p.op });
      if (p.e === 'pausa') return ev; // queda pausado
      const [pmin, pmax] = HORAS_PAUSA[causa];
      const horasPausa = r(pmin, pmax);
      const fin = sumarLaborales(t, horasPausa);
      if (causa === 'Falta de material') agregar(sumarLaborales(t, horasPausa - r(0.4, 1)), 'recepcion_parcial', { detalle: material, usuario: 'Encargado de Compras' });
      t = agregar(fin, 'continuar', { etapa: etapaPausa, usuario: p.op });
    }
    if (p.corte?.etapa === etapa) { // queda trabajando en esta etapa
      if (i > 0 || p.pausas.some((x) => x[0] === etapa)) return ev;
      return ev;
    }
    t = agregar(sumarLaborales(t, trabajo), 'etapa_fin', { etapa, usuario: p.op });
    if (p.corte?.entreEtapas === etapa) return ev; // completó la etapa; la próxima espera "Iniciar etapa"
  }
  agregar(t + r(5, 25) * 60000, 'finalizar', { etapa: p.plan[p.plan.length - 1], usuario: p.op });
  return ev;
}

/** Para los pedidos abiertos: busca la fecha de ingreso para que el último movimiento quede justo antes de "hasta". */
function historialHasta(p) {
  for (let dias = 1; dias < 60; dias++) {
    const ingreso = fechaDe(p.hasta - dias * 24 * H);
    if ([0, 6].includes(diaSemana(local(ingreso, 12)))) continue;
    const ev = historial(p, ingreso);
    if (ev[ev.length - 1].t <= p.hasta) return { ingreso, ev };
  }
  throw new Error(`No se pudo ubicar ${p.id}`);
}

// ---------- Armado de las filas ----------
const filas = [];
const control = { estados: {}, pausas: {}, etapasPausa: {}, aTiempo: 0, tarde: 0 };
for (const p of P) {
  let ingreso = p.in, ev;
  if (p.hasta) ({ ingreso, ev } = historialHasta(p)); else ev = historial(p, ingreso);
  if (ev.some((e) => e.t > LIMITE)) throw new Error(`${p.id} tiene eventos después del límite`);
  for (let i = 1; i < ev.length; i++) if (ev[i].t < ev[i - 1].t) throw new Error(`${p.id}: eventos desordenados`);
  // Pedidos de varias piezas: mismo día de ingreso para todas.
  const fin = ev.find((e) => e.tipo === 'finalizar');
  let plazo = p.plazo;
  if (!plazo) {
    const r = azar(p.id + 'plazo');
    if (fin) plazo = p.tarde ? sumarDias(fechaDe(fin.t), -Math.round(r(1, 4))) : sumarDias(fechaDe(fin.t), Math.round(r(1, 5)));
    else plazo = sumarDias(ingreso, Math.round(r(12, 20)));
    if (plazo < sumarDias(ingreso, 5)) plazo = sumarDias(ingreso, 5);
  }
  if (fin) (fechaDe(fin.t) <= plazo ? control.aTiempo++ : control.tarde++);
  const estado = { fin: 'finalizado', canc: 'cancelado', proc: 'en_proceso', pausa: 'pausado', listo: 'listo', pend: 'pendiente_mat' }[p.e];
  control.estados[reglas.ESTADOS[estado]] = (control.estados[reglas.ESTADOS[estado]] || 0) + 1;
  for (const e of ev.filter((x) => x.tipo === 'pausa')) {
    control.pausas[e.causa] = (control.pausas[e.causa] || 0) + 1;
    control.etapasPausa[e.etapa] = (control.etapasPausa[e.etapa] || 0) + 1;
  }
  const etapaActual = ['pendiente_mat', 'listo', 'cancelado'].includes(estado) ? ''
    : [...ev].reverse().find((e) => ['inicio', 'etapa_inicio', 'pausa', 'continuar', 'finalizar'].includes(e.tipo))?.etapa || '';
  const json = JSON.stringify(ev.map(({ t, tipo, etapa, causa, detalle, usuario }) => ({
    tipo, fecha_hora: iso(t), ...(etapa ? { etapa } : {}), ...(causa ? { causa } : {}), ...(detalle ? { detalle } : {}), usuario,
  })));
  const pausaAbierta = estado === 'pausado' ? ev[ev.length - 1] : null;
  filas.push([
    p.id, fechaExcel(ingreso), fechaExcel(plazo), CLIENTES[p.id.slice(5, 8)], p.n, p.d, p.id[9],
    reglas.ESTADOS[estado], estado === 'pausado' || estado === 'en_proceso' || estado === 'finalizado' ? (p.corte?.entreEtapas ? p.plan[p.plan.indexOf(p.corte.entreEtapas) + 1] : etapaActual) : '',
    p.plan && ev.some((e) => e.tipo === 'inicio') ? p.plan.join(' → ') : '',
    fin ? fechaExcel(fechaDe(fin.t)) : null,
    pausaAbierta ? pausaAbierta.causa : '', pausaAbierta ? pausaAbierta.detalle : '',
    p.m.join('\n'), json,
  ]);
}

const libro = crearLibro([
  {
    nombre: 'Proyectos',
    columnas: [
      { titulo: 'ID', ancho: 16 }, { titulo: 'FECHA IN', ancho: 11 }, { titulo: 'PLAZO ENTREGA', ancho: 14 },
      { titulo: 'CLIENTE', ancho: 24 }, { titulo: 'NOMBRE PROYECTO', ancho: 40 }, { titulo: 'DESCRIPCION', ancho: 50 },
      { titulo: 'URG', ancho: 6 }, { titulo: 'ESTADO OPERATIVO', ancho: 22 }, { titulo: 'ETAPA ACTUAL', ancho: 14 },
      { titulo: 'PLAN DE FABRICACION', ancho: 48 }, { titulo: 'FECHA FIN', ancho: 11 },
      { titulo: 'ULTIMA CAUSA DE PAUSA', ancho: 22 }, { titulo: 'ULTIMA DESCRIPCION DE PAUSA', ancho: 44 },
      { titulo: 'MATERIALES', ancho: 40 }, { titulo: 'HISTORIAL EVENTOS (JSON)', ancho: 60 },
    ],
    filas,
  },
  {
    nombre: 'Leeme',
    columnas: [{ titulo: 'Dataset de demostración · Lima Mecanizados (30 proyectos)', ancho: 120 }],
    filas: [
      ['Cómo cargarlo: entrar como Gerencia → Planilla → "Cargar Excel" → elegir este archivo → confirmar. Reemplaza todos los proyectos del sistema.'],
      ['Estados: ' + Object.entries(control.estados).map(([k, v]) => `${v} ${k}`).join(' · ')],
      ['Pausas por causa: ' + Object.entries(control.pausas).map(([k, v]) => `${k}: ${v}`).join(' · ')],
      ['Pausas por etapa: ' + Object.entries(control.etapasPausa).map(([k, v]) => `${k}: ${v}`).join(' · ')],
      [`Finalizados a tiempo: ${control.aTiempo} de ${control.aTiempo + control.tarde}`],
      ['Los proyectos en proceso, pausados y finalizados traen su plan de fabricación con la hora de inicio y fin de cada etapa.'],
      ['Para la demo: 3 pedidos listos para iniciar (el operario arma el plan), 4 esperando materiales (Compras registra la recepción) y 1 pausado por falta de material (Compras registra la llegada y el operario continúa).'],
      ['Clientes y pedidos ficticios, creados para la presentación.'],
    ],
  },
]);
fs.writeFileSync(SALIDA, libro);
console.log('Excel generado:', SALIDA);
console.log(JSON.stringify(control, null, 1));
