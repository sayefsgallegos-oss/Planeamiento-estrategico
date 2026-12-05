// Presentación del proyecto final, 10 láminas, con el estilo de los avances.
const path = require('path');
const fs = require('fs');
const pptxgen = require('pptxgenjs');
const { applyTheme } = require(process.env.PPTX_SKILL + '/scripts/apply_theme.js');

const DIR = path.join(__dirname, '..');
const IMG = (f) => path.join(DIR, 'figuras', f);
const OUT = path.join(DIR, 'Proyecto_Final_Presentacion_MatLab_Peru.pptx');

const THEME = {
  name: 'MatLab Final',
  headFontFace: 'Arial',
  bodyFontFace: 'Arial',
  colors: {
    dk1: '102A43', lt1: 'FFFFFF', dk2: '071D36', lt2: 'F4F9FC',
    accent1: '65C7E8', accent2: '2E86C1', accent3: 'DFF3FA', accent4: '5B7083',
    accent5: 'C9D6DF', accent6: 'E8F1F6', hlink: '2E86C1', folHlink: '5B7083',
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = 'LAYOUT_WIDE'; // 13.333 x 7.5
pres.author = 'Pierre Gallegos Mallqui';
pres.title = 'Plan estratégico de MatLab Perú';
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const LOGO_W = 2.0;
const LOGO_R = (() => { const b = fs.readFileSync(IMG('logo_utp_banda.png')); return b.readUInt32BE(20) / b.readUInt32BE(16); })();

const FOOT = 'PLANEAMIENTO ESTRATÉGICO  ·  MATLAB PERÚ';
const layout = (name, bg, titleColor, footColor) => pres.defineSlideMaster({
  title: name,
  background: { color: bg },
  objects: [
    { text: { text: FOOT, options: { x: 0.6, y: 6.95, w: 6, h: 0.3, fontSize: 9, color: footColor, charSpacing: 1, margin: 0 } } },
    { placeholder: { options: { name: 'title', type: 'title', x: 0.6, y: 0.72, w: 12.1, h: 0.75, fontSize: 30, bold: true, color: titleColor, margin: 0, valign: 'top', align: 'left' }, text: '' } },
  ],
  slideNumber: { x: 12.2, y: 6.95, w: 0.5, h: 0.3, fontSize: 9, color: footColor, align: 'right' },
});
layout('CLARO', C.background2, C.text1, C.accent4);
layout('OSCURO', C.text2, C.background1, C.accent1);

const kicker = (s, t, dark) => s.addText(t, { x: 0.6, y: 0.4, w: 8, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: dark ? C.accent1 : C.accent2, margin: 0, isTextBox: true, objectName: 'kicker' });
const card = (s, x, y, w, h, fill, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name });
const txt = (s, t, o) => s.addText(t, { margin: 0, isTextBox: true, valign: 'top', ...o });
const slide = (master, section) => pres.addSlide({ masterName: master, sectionTitle: section });
const circ = (s, x, y, d, t, fill, color, size, name) => {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: name });
  txt(s, t, { x, y, w: d, h: d, align: 'center', valign: 'middle', fontSize: size, bold: true, color });
};

// ---------- 1. Portada ----------
pres.addSection({ title: 'Inicio' });
{
  const s = slide('OSCURO', 'Inicio');
  s.addImage({ path: IMG('portada.jpg'), x: 7.6, y: 0, w: 5.733, h: 7.5, sizing: { type: 'cover', w: 5.733, h: 7.5 }, objectName: 'foto' });
  txt(s, 'PLANEAMIENTO ESTRATÉGICO  ·  SECCIÓN 20726', { x: 0.7, y: 1.0, w: 6.6, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent1 });
  txt(s, 'Proyecto Final', { x: 0.7, y: 1.55, w: 6.6, h: 0.45, fontSize: 18, color: C.background1 });
  txt(s, 'Plan estratégico de MatLab Perú', { x: 0.7, y: 2.05, w: 6.6, h: 2.0, fontSize: 36, bold: true, color: C.background1 });
  s.addImage({ path: IMG('logo_utp_banda.png'), x: 0.7, y: 4.35, w: LOGO_W, h: LOGO_W * LOGO_R, objectName: 'logo' });
  txt(s, 'Pierre Gallegos Mallqui  ·  Código U23211135', { x: 0.7, y: 5.45, w: 6.6, h: 0.35, fontSize: 14, color: C.background1 });
  txt(s, 'Docente: Zeyla Casaverde Warthon', { x: 0.7, y: 5.85, w: 6.6, h: 0.35, fontSize: 14, color: C.accent5 });
  s.addNotes('Presento el proyecto final completo sobre MatLab Perú: la empresa, el diagnóstico, las estrategias elegidas, cómo se implementan y cómo se controla el plan.');
}

// ---------- 2. La empresa ----------
pres.addSection({ title: 'Empresa y diagnóstico' });
{
  const s = slide('CLARO', 'Empresa y diagnóstico');
  kicker(s, '01 / LA EMPRESA');
  s.addText('MatLab Perú enseña matemáticas 1 a 1 y de forma virtual', { placeholder: 'title' });
  const stats = [['2012', 'Año de fundación'], ['2020', 'Todas las clases pasan a ser virtuales'], ['40', 'Personas, con 27 profesores'], ['S/55 a S/65', 'Por clase individual de 50 minutos']];
  stats.forEach(([n, l], i) => {
    const x = 0.6 + i * 3.075;
    card(s, x, 1.75, 2.9, 1.75, C.background1, `dato-${i}`);
    txt(s, n, { x: x + 0.25, y: 1.95, w: 2.5, h: 0.65, fontSize: i === 3 ? 26 : 34, bold: true, color: C.text1 });
    txt(s, l, { x: x + 0.25, y: 2.7, w: 2.5, h: 0.6, fontSize: 13, color: C.accent4 });
  });
  const B = [
    ['MISIÓN', 'Enseñamos matemáticas y educación financiera de forma personalizada y virtual, al ritmo de cada persona, para que entienda los números y los use en su vida.'],
    ['VISIÓN', 'Ser la academia virtual más reconocida del Perú en matemáticas y educación financiera, y que cada alumno pierda el miedo a los números.'],
    ['VALORES', 'Personalización, cercanía y confianza, comprensión, compromiso y puntualidad, innovación e integridad.'],
  ];
  B.forEach(([t, d], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 3.75, 3.9, 2.95, i === 1 ? C.accent3 : C.background1, `identidad-${i}`);
    txt(s, t, { x: x + 0.3, y: 3.98, w: 3.3, h: 0.3, fontSize: 12, bold: true, charSpacing: 2, color: C.accent2 });
    txt(s, d, { x: x + 0.3, y: 4.4, w: 3.35, h: 2.1, fontSize: 15, color: C.text1 });
  });
  s.addNotes('MatLab Perú es una academia fundada en 2012 por Marco Loret de Mola. Desde 2020 todas las clases son virtuales. Somos 40 personas con 27 profesores. Como la empresa no tenía misión, visión ni valores escritos, los propuse yo en el primer avance.');
}

// ---------- 2. Diagnóstico ----------
{
  const s = slide('CLARO', 'Empresa y diagnóstico');
  kicker(s, '02 / DIAGNÓSTICO');
  s.addText('Partimos de un diagnóstico débil por dentro y por fuera', { placeholder: 'title' });
  const stats = [['2.34', 'MEFE', 'No aprovecha del todo el entorno'], ['2.40', 'MEFI', 'Pesan más las debilidades'], ['2.68', 'MPC', 'Segunda detrás de las plataformas'], ['5 altas', 'PORTER', 'Las cinco fuerzas son altas']];
  stats.forEach(([n, l, d], i) => {
    const x = 0.6 + i * 3.075;
    card(s, x, 1.75, 2.9, 2.0, C.background1, `stat-${i}`);
    txt(s, n, { x: x + 0.25, y: 1.95, w: 2.5, h: 0.75, fontSize: 36, bold: true, color: C.text1 });
    txt(s, l, { x: x + 0.25, y: 2.75, w: 2.5, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent2 });
    txt(s, d, { x: x + 0.25, y: 3.08, w: 2.5, h: 0.55, fontSize: 13, color: C.accent4 });
  });
  card(s, 0.6, 4.0, 6.0, 2.7, C.background1, 'fortalezas');
  txt(s, 'LO QUE HACE BIEN', { x: 0.9, y: 4.2, w: 5.4, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent2 });
  txt(s, [{ text: 'Enseñanza personalizada 1 a 1', options: { breakLine: true } }, { text: 'Experiencia en clases 100 % virtuales desde 2020', options: { breakLine: true } }, { text: 'Seguimiento y reportes a los padres' }], { x: 0.9, y: 4.6, w: 5.5, h: 1.9, fontSize: 16, color: C.text1, paraSpaceAfter: 8 });
  card(s, 6.75, 4.0, 5.95, 2.7, C.text2, 'debilidades');
  txt(s, 'LO QUE DEBE CORREGIR', { x: 7.05, y: 4.2, w: 5.4, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent1 });
  txt(s, [{ text: 'Faltas, tardanzas y cámara apagada', options: { breakLine: true } }, { text: 'Desorden comercial y pocas inscripciones', options: { breakLine: true } }, { text: 'Ingresos de S/400 000 a S/230 000 al mes' }], { x: 7.05, y: 4.6, w: 5.45, h: 1.9, fontSize: 16, color: C.background1, paraSpaceAfter: 8 });
  s.addNotes('En el primer avance la MEFE dio 2.34 y la MEFI 2.40, los dos debajo de 2.5. Quedamos segundos en la MPC y las cinco fuerzas son altas. Hacemos bien la enseñanza personalizada, pero fallamos en el cumplimiento de los profesores y en la captación.');
}

// ---------- 3. Estrategias elegidas ----------
pres.addSection({ title: 'Plan estratégico' });
{
  const s = slide('OSCURO', 'Plan estratégico');
  kicker(s, '03 / DISEÑO DEL PLAN', true);
  s.addText('De diez estrategias quedaron cuatro', { placeholder: 'title' });
  const steps = [['10', 'FODA cruzado'], ['6', 'Matriz de Decisión'], ['4', 'MCPE y Ética']];
  steps.forEach(([n, l], i) => {
    const x = 0.6 + i * 1.75;
    circ(s, x + 0.15, 1.9, 1.2, n, i === 2 ? C.accent1 : '0F3256', i === 2 ? C.text2 : C.background1, 30, `paso-${i}`);
    txt(s, l, { x, y: 3.2, w: 1.5, h: 0.6, fontSize: 13, align: 'center', color: C.accent5 });
  });
  txt(s, 'MIE celda V, retener y mantener · PEYEA agresiva · BCG con dos vacas y un interrogante', { x: 0.6, y: 4.2, w: 5.1, h: 1.2, fontSize: 15, color: C.background1 });
  txt(s, 'Objetivo: 500 alumnos en octubre y noviembre de 2028', { x: 0.6, y: 5.55, w: 5.1, h: 0.9, fontSize: 16, bold: true, color: C.accent1 });
  const E = [['E5', '5.48', 'Medir y premiar el cumplimiento docente'], ['E10', '5.40', 'Clases en grupos de tres o cuatro alumnos'], ['E1', '5.29', 'Programas de nivelación por grado escolar'], ['E2', '4.94', 'Campañas en redes con diagnóstico gratuito']];
  E.forEach(([c, p, t], i) => {
    const y = 1.75 + i * 1.22;
    card(s, 6.2, y, 6.5, 1.07, '0F3256', `estrategia-${c}`);
    circ(s, 6.4, y + 0.18, 0.7, c, C.accent1, C.text2, 13, `cod-${c}`);
    txt(s, t, { x: 7.35, y: y + 0.18, w: 4.2, h: 0.7, fontSize: 16, color: C.background1, valign: 'middle' });
    txt(s, p, { x: 11.55, y: y + 0.18, w: 0.95, h: 0.7, fontSize: 18, bold: true, color: C.accent1, valign: 'middle', align: 'right' });
  });
  s.addNotes('En el segundo avance el FODA cruzado dio diez estrategias. La Matriz de Decisión retuvo seis y la MCPE eligió cuatro, que pasaron la Matriz de Ética. Estas cuatro son las que ahora implementamos.');
}

// ---------- 5. Objetivos ----------
pres.addSection({ title: 'Implementación' });
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '04 / OBJETIVOS DE LARGO Y CORTO PLAZO');
  s.addText('Tres objetivos para 2028, cada uno con tres pasos', { placeholder: 'title' });
  const O = [
    ['OLP1 · ALUMNOS', '288 → 500', 'en octubre y noviembre · 31.8 % al año', ['380 alumnos en 2027', 'Compras de 3 a 4 y 5.2 por cada 100 interesados', '50 en nivelación y 40 en grupos en 2027']],
    ['OLP2 · INGRESOS', '230 → 300', 'miles de soles al mes · 14.2 % al año', ['S/262 700 al mes en 2027', 'Nuevos programas: 10 % y luego 20 % de ingresos', 'S/25 por alumno en grupo: S/75 a S/100 por clase']],
    ['OLP3 · CUMPLIMIENTO', '25 → 5', 'clases con problemas de cada 100 · factor 0.447', ['11 de cada 100 en 2027', 'Los 27 profesores con tablero desde marzo', 'Profesores que se van: de 10 a 6 y a 4']],
  ];
  O.forEach(([t, n, d, ocp], i) => {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.7, 3.9, 5.05, i === 2 ? C.accent3 : C.background1, `olp-${i}`);
    txt(s, t, { x: x + 0.3, y: 1.9, w: 3.3, h: 0.3, fontSize: 12, bold: true, charSpacing: 2, color: C.accent2 });
    txt(s, n, { x: x + 0.3, y: 2.3, w: 3.3, h: 0.7, fontSize: 34, bold: true, color: C.text1 });
    txt(s, d, { x: x + 0.3, y: 3.0, w: 3.35, h: 0.55, fontSize: 12, color: C.accent4 });
    txt(s, ocp.map((o, k) => ({ text: o, options: { bullet: true, breakLine: k < ocp.length - 1 } })), { x: x + 0.3, y: 3.75, w: 3.35, h: 2.85, fontSize: 14, color: C.text1, paraSpaceAfter: 8 });
  });
  s.addNotes('Planteé tres objetivos para 2028 y los calculé con una tasa fija por año. Para pasar de 288 a 500 alumnos hay que crecer 31.8 por ciento cada año. Cada objetivo tiene tres objetivos de corto plazo, que son los pasos para llegar.');
}


// ---------- 6. MEOLP y MEPCS ----------
{
  const s = slide('OSCURO', 'Implementación');
  kicker(s, '05 / MEOLP Y MEPCS', true);
  s.addText('MEOLP y MEPCS: E5 es la más difícil de copiar', { placeholder: 'title' });
  const head = ['MEOLP', 'OLP1', 'OLP2', 'OLP3'].map((t) => ({ text: t, options: { bold: true, color: HEX.dk2, fill: { color: HEX.accent1 }, align: 'center' } }));
  const rows = [['E5', 1, 0, 1], ['E10', 1, 1, 0], ['E1', 1, 1, 0], ['E2', 1, 1, 0]].map((r) => [
    { text: r[0], options: { bold: true, color: HEX.lt1, fill: { color: '0F3256' }, align: 'center' } },
    ...r.slice(1).map((x) => ({ text: x ? '●' : '', options: { color: HEX.accent1, fill: { color: '0F3256' }, align: 'center' } })),
  ]);
  s.addTable([head, ...rows], { x: 0.6, y: 1.75, w: 5.2, colW: [1.6, 1.2, 1.2, 1.2], fontSize: 15, rowH: 0.55, border: { type: 'solid', pt: 0.5, color: HEX.dk2 }, valign: 'middle', objectName: 'tabla-meolp' });
  txt(s, 'OLP3 depende solo de E5. Por eso salió primera en la MCPE.', { x: 0.6, y: 4.75, w: 5.2, h: 0.9, fontSize: 15, color: C.background1 });
  const lv = { A: ['Alta', HEX.accent1, HEX.dk2], M: ['Media', HEX.accent4, HEX.lt1], B: ['Baja', '0F3256', HEX.lt1], N: ['No aplica', '0F3256', HEX.accent5] };
  const hd = ['MEPCS', 'Plataformas', 'Academias', 'Tutores', 'IA gratis', 'Nuevos'].map((t) => ({ text: t, options: { bold: true, color: HEX.dk2, fill: { color: HEX.accent1 }, align: 'center' } }));
  const mp = [['E5', 'B', 'M', 'B', 'N', 'B'], ['E10', 'M', 'A', 'M', 'A', 'M'], ['E1', 'M', 'A', 'B', 'M', 'M'], ['E2', 'A', 'M', 'B', 'A', 'M']].map((r) => [
    { text: r[0], options: { bold: true, color: HEX.lt1, fill: { color: '0F3256' }, align: 'center' } },
    ...r.slice(1).map((k) => ({ text: lv[k][0], options: { color: lv[k][2], fill: { color: lv[k][1] }, align: 'center' } })),
  ]);
  s.addTable([hd, ...mp], { x: 6.3, y: 1.75, w: 6.4, colW: [0.9, 1.3, 1.2, 0.95, 1.05, 1.0], fontSize: 12, rowH: 0.55, border: { type: 'solid', pt: 0.5, color: HEX.dk2 }, valign: 'middle', objectName: 'tabla-mepcs' });
  txt(s, 'Qué tanto puede responder cada competidor. E10 y E2 son las más expuestas, así que E10 no debe competir solo por precio.', { x: 6.3, y: 4.75, w: 6.4, h: 1.2, fontSize: 15, color: C.background1 });
  s.addNotes('En la MEOLP las cuatro estrategias cubren los tres objetivos, y el cumplimiento depende solo de E5. En la MEPCS vimos que E5 es la más difícil de copiar, porque nadie más tiene datos por clase y seguimiento a los padres. E10 y E2 son las más expuestas a precios bajos y contenido gratis.');
}

// ---------- 7. Balanced Scorecard ----------
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '06 / BALANCED SCORECARD · MAPA Y TABLERO');
  s.addText('Todo empieza en los profesores', { placeholder: 'title' });
  card(s, 0.6, 1.65, 6.4, 5.1, C.background1, 'marco-mapa');
  s.addImage({ path: IMG('mapa_bsc_ppt.png'), x: 0.75, y: 2.0, w: 6.1, h: 4.27, objectName: 'mapa' });
  const rows = [
    ['Alumnos en octubre y noviembre', '288', '380', '500'],
    ['Ingresos promedio al mes', 'S/230 mil', 'S/262.7 mil', 'S/300 mil'],
    ['Clases con problemas por cada 100', '25', '11', '5'],
    ['Compras por cada 100 interesados', '3', '4', '5.2'],
    ['Profesores que se van al año', '10', '6', '4'],
    ['Ingresos de nivelación y grupos', '0 %', '10 %', '20 %'],
  ];
  const head = ['Indicador clave', '2026', '2027', '2028'].map((t) => ({ text: t, options: { bold: true, color: HEX.lt1, fill: { color: HEX.dk2 }, align: 'center' } }));
  const body = rows.map((r, i) => r.map((c, k) => ({ text: c, options: { color: HEX.dk1, fill: { color: i % 2 ? HEX.lt1 : HEX.accent6 }, align: k ? 'center' : 'left', bold: k === 3 } })));
  s.addTable([head, ...body], { x: 7.2, y: 1.65, w: 5.5, colW: [2.5, 0.95, 1.05, 1.0], fontSize: 12, rowH: 0.55, border: { type: 'solid', pt: 0.5, color: HEX.accent5 }, valign: 'middle', objectName: 'tablero' });
  txt(s, 'El tablero completo tiene 11 indicadores con responsable y se revisa una vez al mes.', { x: 7.2, y: 5.85, w: 5.5, h: 0.8, fontSize: 13, color: C.accent4 });
  s.addNotes('El mapa estratégico se lee de abajo hacia arriba: si los profesores tienen su tablero y se quedan, mejoran las clases, llegan más alumnos y suben los ingresos. El tablero tiene once indicadores con base, metas y responsable. Aquí muestro los seis más importantes.');
}


// ---------- 9. Estructura ----------
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '07 / ESTRUCTURA ORGANIZACIONAL');
  s.addText('Mismas 13 personas, con un dueño para cada estrategia', { placeholder: 'title' });
  txt(s, '¿LA ESTRUCTURA ACTUAL SIRVE?', { x: 0.6, y: 1.65, w: 4.5, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent2 });
  const P = [['E5', 'En parte', 'Revisan, pero nadie responde por el resultado'], ['E10', 'En parte', 'Nadie llena los grupos'], ['E1', 'Sí', 'Talleres y capacitación ya tienen responsables'], ['E2', 'En parte', 'Falta quien maneje campañas y datos']];
  P.forEach(([c, v, d], i) => {
    const y = 2.05 + i * 1.18;
    card(s, 0.6, y, 4.6, 1.05, i === 2 ? C.accent3 : C.background1, `pert-${c}`);
    circ(s, 0.75, y + 0.17, 0.7, c, C.text2, C.accent1, 12, `pc-${c}`);
    txt(s, v, { x: 1.6, y: y + 0.12, w: 3.4, h: 0.35, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d, { x: 1.6, y: y + 0.48, w: 3.5, h: 0.5, fontSize: 12, color: C.accent4 });
  });
  card(s, 5.5, 1.65, 7.2, 5.1, C.background1, 'marco-org');
  s.addImage({ path: IMG('organigrama_nuevo_ppt.png'), x: 6.04, y: 1.75, w: 6.125, h: 4.9, objectName: 'organigrama' });
  s.addNotes('La estructura actual sirve para E1 y solo en parte para las otras. En académica cada persona es responsable de un tema, pero nadie une ese trabajo ni responde por el resultado. Propongo una coordinación académica fija, una unidad de calidad docente para E5 y una función de marketing y datos para E2, sin contratar a nadie.');
}

// ---------- 9. Plan de contingencia ----------
pres.addSection({ title: 'Control' });
{
  const s = slide('OSCURO', 'Control');
  kicker(s, '08 / EVALUACIÓN Y PLAN DE CONTINGENCIA', true);
  s.addText('Si un indicador se queda corto, ya sabemos qué hacer', { placeholder: 'title' });
  txt(s, 'Revisión de junio de 2027. La señal de alerta es la mitad del camino entre la base y la meta de 2027.', { x: 0.6, y: 1.6, w: 12.1, h: 0.45, fontSize: 14, color: C.accent5 });
  const R = [
    ['Clases con problemas', 'más de 18 de cada 100', 'E9', 'Profesores suplentes'],
    ['Profesores que se van', 'más de 3 en el semestre', 'E8', 'Línea de carrera docente'],
    ['Compras por cada 100', 'menos de 3.5', 'E4', 'Orden comercial en el CRM'],
    ['Inscritos en nivelación y grupos', 'menos de 45 en septiembre', 'E7 · E6', 'Diferenciación y alianzas'],
    ['Ingresos al mes', 'menos de S/246 000', 'E3', 'Familias de otras ciudades'],
  ];
  R.forEach(([ind, alerta, cod, est], i) => {
    const y = 2.2 + i * 0.9;
    card(s, 0.6, y, 12.1, 0.78, '0F3256', `cont-${i}`);
    txt(s, ind, { x: 0.85, y, w: 3.8, h: 0.78, fontSize: 15, bold: true, color: C.background1, valign: 'middle' });
    txt(s, alerta, { x: 4.7, y, w: 3.2, h: 0.78, fontSize: 15, color: C.accent1, valign: 'middle' });
    txt(s, '→', { x: 7.9, y, w: 0.5, h: 0.78, fontSize: 18, color: C.accent5, valign: 'middle', align: 'center' });
    txt(s, cod, { x: 8.5, y, w: 1.1, h: 0.78, fontSize: 15, bold: true, color: C.accent1, valign: 'middle' });
    txt(s, est, { x: 9.6, y, w: 3.0, h: 0.78, fontSize: 15, color: C.background1, valign: 'middle' });
  });
  s.addNotes('El plan se evalúa cada mes con el tablero. En junio de 2027 reviso si cada indicador clave pasó su señal de alerta, que es la mitad del camino a la meta de 2027. Si no la pasa, se activa una estrategia de reserva de la Matriz de Decisión. Por ejemplo, si las clases con problemas siguen sobre 18 de cada 100, se arma el grupo de profesores suplentes.');
}


// ---------- 10. Conclusiones generales ----------
pres.addSection({ title: 'Cierre' });
{
  const s = slide('OSCURO', 'Cierre');
  kicker(s, '09 / CONCLUSIONES GENERALES', true);
  s.addText('El primer paso es que los profesores cumplan', { placeholder: 'title' });
  const F = [
    'Buen método, pero falla el cumplimiento docente y la captación: MEFE 2.34 y MEFI 2.40',
    'De diez estrategias quedaron cuatro: E5, E10, E1 y E2, todas éticas',
    'Metas 2028: 500 alumnos, S/300 000 al mes y 5 de cada 100 clases con problemas',
    'Evaluación mensual con el Balanced Scorecard y sus indicadores clave',
    'Contingencias listas si en junio de 2027 un indicador no llega a su señal',
    'Empezar por E5 con la nueva estructura: todo depende de que los profesores cumplan',
  ];
  F.forEach((t, i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.6 + col * 6.1, y = 1.65 + row * 1.15;
    circ(s, x, y + 0.08, 0.6, String(i + 1), C.accent1, C.text2, 16, `concl-${i}`);
    txt(s, t, { x: x + 0.8, y, w: 5.1, h: 0.95, fontSize: 15, color: C.background1, valign: 'middle' });
  });
  txt(s, 'REFERENCIAS', { x: 0.6, y: 5.25, w: 4, h: 0.25, fontSize: 10, bold: true, charSpacing: 2, color: C.accent1 });
  txt(s, [
    { text: 'David, F. R. (2017). Conceptos de administración estratégica (15.ª ed.). Pearson Educación.', options: { breakLine: true } },
    { text: 'Forbes Perú. (2026, 20 de mayo). Hogares peruanos con acceso a internet fijo o móvil se elevó a 96 % en el 2025, según Erestel. https://forbes.pe/actualidad/2026-05-20/hogares-peruanos-con-acceso-a-internet-fijo-o-movil-se-elevo-a-96-en-el-2025-segun-erestel/', options: { breakLine: true } },
    { text: 'MatLab Perú. (s. f.). Inicio [Sitio web]. https://matlab.com.pe/', options: { breakLine: true } },
    { text: 'Ministerio de Educación. (2026). ENLA 2025: resumen ejecutivo. https://repositorio.minedu.gob.pe/handle/20.500.12799/12773' },
  ], { x: 0.6, y: 5.55, w: 12.1, h: 1.25, fontSize: 10, color: C.accent5, paraSpaceAfter: 2 });
  s.addNotes('En resumen: MatLab tiene un buen método, pero debe mejorar el cumplimiento de los profesores y la captación. Elegí cuatro estrategias, fijé metas para 2028, las mido cada mes con el Balanced Scorecard y tengo contingencias si algo falla. El primer paso es E5. Gracias.');
}


pres.writeFile({ fileName: OUT }).then(async () => { await applyTheme(OUT, THEME); console.log('ok', OUT); });
