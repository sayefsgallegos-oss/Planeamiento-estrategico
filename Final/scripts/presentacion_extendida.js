// Presentación extendida del proyecto final, una matriz por lámina.
const path = require('path');
const fs = require('fs');
const pptxgen = require('pptxgenjs');
const { applyTheme } = require(process.env.PPTX_SKILL + '/scripts/apply_theme.js');

const DIR = path.join(__dirname, '..');
const IMG = (f) => path.join(DIR, 'figuras', f);
const OUT = path.join(DIR, 'Proyecto_Final_Presentacion_Extendida_MatLab_Peru.pptx');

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

// ---------- 3. Diagnóstico externo ----------
{
  const s = slide('OSCURO', 'Empresa y diagnóstico');
  kicker(s, '02 / DIAGNÓSTICO EXTERNO', true);
  s.addText('El entorno tiene demanda, pero mucha competencia', { placeholder: 'title' });
  const P = [
    ['POLÍTICO', 'Cambios de gobierno y nuevas normas', 'A3'], ['ECONÓMICO', 'Economía de las familias y alza de precios', 'O3 · A1'],
    ['SOCIOCULTURAL', 'Solo 12.8 % logra el nivel en matemática', 'O2 · O4'], ['TECNOLÓGICO', '96 % de hogares con internet, y la IA', 'O1 · O5 · A5'],
    ['ECOLÓGICO', 'El Niño puede cortar luz o internet', 'A2'], ['LEGAL', 'Protección de datos de menores', 'A4'],
  ];
  P.forEach(([t, d, c], i) => {
    const x = 0.6 + (i % 3) * 2.62, y = 1.75 + Math.floor(i / 3) * 2.05;
    card(s, x, y, 2.47, 1.9, '0F3256', `pestel-${i}`);
    txt(s, t, { x: x + 0.2, y: y + 0.18, w: 2.1, h: 0.3, fontSize: 10, bold: true, charSpacing: 1, color: C.accent1 });
    txt(s, d, { x: x + 0.2, y: y + 0.52, w: 2.1, h: 0.9, fontSize: 14, color: C.background1 });
    txt(s, c, { x: x + 0.2, y: y + 1.5, w: 2.1, h: 0.25, fontSize: 11, bold: true, color: C.accent5 });
  });
  txt(s, 'PESTEL', { x: 0.6, y: 5.9, w: 3, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent5 });
  card(s, 8.6, 1.75, 4.1, 1.45, C.accent1, 'mefe');
  txt(s, '2.34', { x: 8.85, y: 1.9, w: 1.6, h: 0.75, fontSize: 36, bold: true, color: C.text2 });
  txt(s, 'MEFE, debajo de 2.5. No aprovecha del todo el entorno.', { x: 10.35, y: 1.95, w: 2.2, h: 1.1, fontSize: 13, color: C.text2 });
  card(s, 8.6, 3.35, 4.1, 0.95, '0F3256', 'porter');
  txt(s, [{ text: 'Porter  ', options: { bold: true, color: C.accent1 } }, { text: 'las cinco fuerzas son altas', options: { color: C.background1 } }], { x: 8.85, y: 3.6, w: 3.7, h: 0.45, fontSize: 15 });
  card(s, 8.6, 4.45, 4.1, 2.25, '0F3256', 'mpc');
  txt(s, 'MPC', { x: 8.85, y: 4.6, w: 3, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent1 });
  [['Plataformas de tutorías', '2.84'], ['MatLab Perú', '2.68'], ['Academias virtuales', '2.62'], ['Tutores independientes', '2.32']].forEach(([n, v], i) => {
    const on = i === 1;
    txt(s, n, { x: 8.85, y: 4.98 + i * 0.4, w: 2.8, h: 0.35, fontSize: 14, bold: on, color: on ? C.accent1 : C.background1 });
    txt(s, v, { x: 11.7, y: 4.98 + i * 0.4, w: 0.8, h: 0.35, fontSize: 14, bold: on, align: 'right', color: on ? C.accent1 : C.background1 });
  });
  s.addNotes('En el entorno hay oportunidades claras: casi todos los hogares tienen internet y pocos alumnos logran el nivel esperado en matemática. Pero las cinco fuerzas de Porter son altas. La MEFE dio 2.34 y en la MPC quedamos segundos, detrás de las plataformas de tutorías.');
}


// ---------- MEFE detalle ----------
{
  const s = slide('CLARO', 'Empresa y diagnóstico');
  kicker(s, '03 / MEFE');
  s.addText('MEFE: no aprovechamos del todo el entorno', { placeholder: 'title' });
  const f = [['O1 Conectividad', 0.40], ['O2 Bajo logro en matemática', 0.36], ['O3 Mejora económica', 0.14], ['O4 Demanda de empresas', 0.24], ['O5 Tecnología e IA', 0.24], ['A1 Alza de precios', 0.16], ['A2 Clima', 0.10], ['A3 Cambios de gobierno', 0.10], ['A4 Datos de menores', 0.16], ['A5 Bajo costo y sustitutos', 0.30], ['A6 Disputa por docentes', 0.14]];
  card(s, 0.6, 1.65, 7.6, 5.1, C.background1, 'marco-mefe');
  s.addChart(pres.charts.BAR, [{ name: 'Peso × valor', labels: f.map((x) => x[0]).reverse(), values: f.map((x) => x[1]).reverse() }], {
    x: 0.75, y: 1.8, w: 7.3, h: 4.85, barDir: 'bar', chartColors: f.map((x) => (x[0][0] === 'O' ? HEX.accent2 : 'C0392B')).reverse(),
    valAxisMinVal: 0, valAxisMaxVal: 0.5, showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0.00', dataLabelFontSize: 11, dataLabelColor: HEX.dk1, dataLabelFontFace: '+mn-lt',
    catAxisLabelFontSize: 11, catAxisLabelColor: HEX.dk1, catAxisLabelFontFace: '+mn-lt', valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, showLegend: false, barGapWidthPct: 45, objectName: 'grafico-mefe',
  });
  card(s, 8.5, 1.65, 4.2, 2.3, C.text2, 'total-mefe');
  txt(s, '2.34', { x: 8.75, y: 1.85, w: 3.7, h: 0.9, fontSize: 48, bold: true, color: C.accent1 });
  txt(s, 'Total MEFE. Debajo del promedio de 2.5', { x: 8.75, y: 2.85, w: 3.7, h: 0.9, fontSize: 15, color: C.background1 });
  card(s, 8.5, 4.1, 4.2, 2.65, C.accent3, 'como-mefe');
  txt(s, 'Cómo se halla', { x: 8.75, y: 4.25, w: 3.7, h: 0.35, fontSize: 15, bold: true, color: C.text1 });
  txt(s, 'Peso de 0 a 1, que suma 1, por valor de 1 a 4 según cómo responde la empresa. En azul las oportunidades y en rojo las amenazas. Ejemplo: A5 = 0.15 × 2 = 0.30.', { x: 8.75, y: 4.65, w: 3.75, h: 2.0, fontSize: 13, color: C.text1 });
  s.addNotes('La MEFE evalúa el entorno. Cada factor tiene un peso y un valor de 1 a 4 según qué tan bien responde la empresa. Sumamos 2.34, debajo de 2.5. Solo respondemos muy bien a la conectividad, y nos va peor con las amenazas de más peso: la competencia barata y la disputa por docentes.');
}


// ---------- 4. Diagnóstico interno ----------
{
  const s = slide('CLARO', 'Empresa y diagnóstico');
  kicker(s, '04 / DIAGNÓSTICO INTERNO');
  s.addText('Adentro, el problema es el cumplimiento docente', { placeholder: 'title' });
  card(s, 0.6, 1.75, 3.6, 1.6, C.text2, 'mefi');
  txt(s, '2.40', { x: 0.85, y: 1.9, w: 1.6, h: 0.75, fontSize: 36, bold: true, color: C.accent1 });
  txt(s, 'MEFI, debajo de 2.5. Pesan más las debilidades.', { x: 2.35, y: 1.95, w: 1.7, h: 1.25, fontSize: 13, color: C.background1 });
  card(s, 0.6, 3.5, 3.6, 3.2, C.background1, 'amofhit');
  txt(s, 'AMOFHIT Y CADENA DE VALOR', { x: 0.85, y: 3.7, w: 3.2, h: 0.3, fontSize: 11, bold: true, charSpacing: 1, color: C.accent2 });
  txt(s, [
    { text: 'Crea valor en las clases y en el seguimiento a las familias.', options: { breakLine: true } },
    { text: 'Fallan recursos humanos y marketing y ventas.', options: { breakLine: true } },
    { text: 'Algunos profesores faltan, llegan tarde o no prenden la cámara.' },
  ], { x: 0.85, y: 4.1, w: 3.15, h: 2.5, fontSize: 14, color: C.text1, paraSpaceAfter: 8 });
  const Q = [
    ['FORTALEZAS', ['F1 Enseñanza 1 a 1', 'F2 Trayectoria y marca', 'F3 Experiencia virtual', 'F4 Seguimiento a padres', 'F5 Oferta variada', 'F6 Innovación'], C.background1],
    ['DEBILIDADES', ['D1 Dependencia docente', 'D2 Faltas y tardanzas', 'D3 Malas prácticas', 'D4 Desorden comercial', 'D5 Pocas inscripciones', 'D6 Datos e IA en proceso'], C.accent3],
    ['OPORTUNIDADES', ['O1 Conectividad 96 %', 'O2 Bajo logro en matemática', 'O3 Mejora económica', 'O4 Demanda de empresas', 'O5 Tecnología e IA'], C.accent3],
    ['AMENAZAS', ['A1 Alza de precios', 'A2 Clima', 'A3 Cambios de gobierno', 'A4 Datos de menores', 'A5 Bajo costo e IA gratis', 'A6 Disputa por docentes'], C.background1],
  ];
  Q.forEach(([t, items, fill], i) => {
    const x = 4.4 + (i % 2) * 4.2, y = 1.75 + Math.floor(i / 2) * 2.55;
    card(s, x, y, 4.05, 2.4, fill, `foda-${i}`);
    txt(s, t, { x: x + 0.25, y: y + 0.18, w: 3.5, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent2 });
    const half = Math.ceil(items.length / 2);
    [items.slice(0, half), items.slice(half)].forEach((col, k) => {
      txt(s, col.map((it, j) => ({ text: it, options: { breakLine: j < col.length - 1 } })), { x: x + 0.25 + k * 1.95, y: y + 0.6, w: 1.85, h: 1.65, fontSize: 12, color: C.text1, paraSpaceAfter: 5 });
    });
  });
  s.addNotes('Por dentro, la MEFI dio 2.40. La empresa crea valor en sus clases y en el seguimiento a los padres, pero depende mucho de los profesores y algunos no cumplen. El área comercial también está desordenada. Con todo esto armé el FODA, que es la base de las estrategias.');
}

// ---------- MEFI detalle ----------
{
  const s = slide('CLARO', 'Empresa y diagnóstico');
  kicker(s, '05 / MEFI');
  s.addText('MEFI: el método es bueno, pero solo si el profesor cumple', { placeholder: 'title' });
  const f = [['F1 Enseñanza 1 a 1', 0.48], ['F2 Trayectoria y marca', 0.18], ['F3 Experiencia virtual', 0.40], ['F4 Seguimiento a padres', 0.24], ['F5 Oferta variada', 0.18], ['F6 Innovación', 0.18], ['D1 Dependencia docente', 0.11], ['D2 Faltas y tardanzas', 0.11], ['D3 Malas prácticas', 0.16], ['D4 Desorden comercial', 0.18], ['D5 Pocas inscripciones', 0.08], ['D6 Datos e IA en proceso', 0.10]];
  card(s, 0.6, 1.65, 7.6, 5.1, C.background1, 'marco-mefi');
  s.addChart(pres.charts.BAR, [{ name: 'Peso × valor', labels: f.map((x) => x[0]).reverse(), values: f.map((x) => x[1]).reverse() }], {
    x: 0.75, y: 1.8, w: 7.3, h: 4.85, barDir: 'bar', chartColors: f.map((x) => (x[0][0] === 'F' ? HEX.accent2 : 'C0392B')).reverse(),
    valAxisMinVal: 0, valAxisMaxVal: 0.55, showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0.00', dataLabelFontSize: 11, dataLabelColor: HEX.dk1, dataLabelFontFace: '+mn-lt',
    catAxisLabelFontSize: 11, catAxisLabelColor: HEX.dk1, catAxisLabelFontFace: '+mn-lt', valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, showLegend: false, barGapWidthPct: 45, objectName: 'grafico-mefi',
  });
  card(s, 8.5, 1.65, 4.2, 2.3, C.text2, 'total-mefi');
  txt(s, '2.40', { x: 8.75, y: 1.85, w: 3.7, h: 0.9, fontSize: 48, bold: true, color: C.accent1 });
  txt(s, 'Total MEFI. Debajo del promedio de 2.5', { x: 8.75, y: 2.85, w: 3.7, h: 0.9, fontSize: 15, color: C.background1 });
  card(s, 8.5, 4.1, 4.2, 2.65, C.accent3, 'como-mefi');
  txt(s, 'Cómo se halla', { x: 8.75, y: 4.25, w: 3.7, h: 0.35, fontSize: 15, bold: true, color: C.text1 });
  txt(s, 'Las fortalezas y debilidades salen del AMOFHIT. Valor 4 fortaleza mayor, 3 menor, 2 debilidad menor y 1 mayor. D1 y D2 tienen 1: son las más graves.', { x: 8.75, y: 4.65, w: 3.75, h: 2.0, fontSize: 13, color: C.text1 });
  s.addNotes('La MEFI evalúa la empresa por dentro, con las fortalezas y debilidades del AMOFHIT. Sumamos 2.40, debajo de 2.5. Nuestras fortalezas más altas son la enseñanza 1 a 1 y la experiencia virtual, pero las debilidades más graves son la dependencia de los profesores y sus faltas.');
}

// ---------- 3. FODA cruzado ----------
pres.addSection({ title: 'Plan estratégico' });
{
  const s = slide('CLARO', 'Plan estratégico');
  kicker(s, '06 / FODA CRUZADO');
  s.addText('El FODA cruzado dio diez estrategias', { placeholder: 'title' });
  const Q = [
    ['FO · EXPLOTAR', [['E1', 'Nivelación por grado escolar', 'F1, F4, O2'], ['E2', 'Campañas y diagnóstico gratuito con IA', 'F3, F6, O1, O5'], ['E3', 'Familias de otras ciudades', 'F2, F3, O1, O2']]],
    ['DO · BUSCAR', [['E4', 'Orden comercial en el CRM', 'D4, D5, O5'], ['E5', 'Medir y premiar el cumplimiento docente', 'D2, D3, D6, O5'], ['E6', 'Alianzas con colegios y empresas', 'D5, O2, O4']]],
    ['FA · CONFRONTAR', [['E7', 'Destacar profesor fijo, asesor y reporte', 'F1, F4, A5'], ['E8', 'Línea de carrera docente', 'F2, F6, A6']]],
    ['DA · EVITAR', [['E9', 'Profesores suplentes', 'D1, D2, A6'], ['E10', 'Grupos de tres o cuatro alumnos', 'D5, A1, A5']]],
  ];
  Q.forEach(([t, items], i) => {
    const x = 0.6 + (i % 2) * 6.15, y = 1.75 + Math.floor(i / 2) * 2.6;
    card(s, x, y, 5.95, 2.4, i % 3 === 0 ? C.accent3 : C.background1, `cuadrante-${i}`);
    txt(s, t, { x: x + 0.3, y: y + 0.2, w: 5.4, h: 0.3, fontSize: 12, bold: true, charSpacing: 2, color: C.accent2 });
    s.addText(items.flatMap(([c, n, f], k) => [
      { text: `${c}  `, options: { bold: true, color: C.text1 } },
      { text: n, options: { color: C.text1 } },
      { text: `   ${f}`, options: { color: C.accent4, fontSize: 11, breakLine: k < items.length - 1 } },
    ]), { x: x + 0.3, y: y + 0.6, w: 5.45, h: 1.65, fontSize: 15, valign: 'top', margin: 0, paraSpaceAfter: 6, isTextBox: true });
  });
  s.addNotes('Crucé fortalezas, debilidades, oportunidades y amenazas. Salieron diez estrategias, cada una con los factores que la sostienen. Las FO aprovechan lo que hacemos bien, las DO corrigen debilidades, las FA enfrentan amenazas y las DA nos protegen.');
}

// ---------- 4. MIE ----------
{
  const s = slide('OSCURO', 'Plan estratégico');
  kicker(s, '07 / MATRIZ INTERNA EXTERNA', true);
  s.addText('La MIE ubica a MatLab en la celda V: retener y mantener', { placeholder: 'title' });
  const gx = 1.9, gy = 2.05, cw = 1.55, ch = 1.25;
  const cells = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX'];
  const zone = { I: 'g', II: 'g', IV: 'g', III: 'y', V: 'y', VII: 'y', VI: 'r', VIII: 'r', IX: 'r' };
  cells.forEach((c, i) => {
    const x = gx + (i % 3) * (cw + 0.08), y = gy + Math.floor(i / 3) * (ch + 0.08);
    const on = c === 'V';
    const fill = on ? C.accent1 : zone[c] === 'g' ? C.accent2 : zone[c] === 'y' ? C.accent4 : C.text1;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: cw, h: ch, fill: { color: fill }, line: { color: fill }, objectName: `celda-${c}` });
    txt(s, on ? [{ text: 'V', options: { bold: true, fontSize: 22, breakLine: true } }, { text: 'MatLab', options: { fontSize: 13, bold: true } }] : c,
      { x, y, w: cw, h: ch, align: 'center', valign: 'middle', fontSize: 18, color: on ? C.text2 : C.background1 });
  });
  ['Fuerte', 'Promedio', 'Débil'].forEach((t, i) => txt(s, t, { x: gx + i * (cw + 0.08), y: gy - 0.4, w: cw, h: 0.3, align: 'center', fontSize: 12, color: C.accent5 }));
  ['Alto', 'Medio', 'Bajo'].forEach((t, i) => txt(s, t, { x: gx - 0.95, y: gy + i * (ch + 0.08) + 0.45, w: 0.85, h: 0.3, align: 'right', fontSize: 12, color: C.accent5 }));
  txt(s, 'MEFI 2.40 en el eje horizontal  ·  MEFE 2.34 en el vertical', { x: 1.0, y: 6.2, w: 5.8, h: 0.3, fontSize: 12, color: C.accent5 });
  txt(s, 'Qué recomienda', { x: 7.6, y: 2.0, w: 5, h: 0.4, fontSize: 20, bold: true, color: C.accent1 });
  txt(s, 'Penetración de mercado y desarrollo de productos. La empresa no debe arriesgarse con negocios nuevos, sino vender más de lo que ya hace bien.', { x: 7.6, y: 2.5, w: 5.0, h: 1.5, fontSize: 16, color: C.background1 });
  txt(s, 'Estrategias del FODA que coinciden', { x: 7.6, y: 4.2, w: 5, h: 0.4, fontSize: 20, bold: true, color: C.accent1 });
  ['E1', 'E2', 'E4', 'E7', 'E10'].forEach((c, i) => {
    s.addShape(pres.shapes.OVAL, { x: 7.6 + i * 0.95, y: 4.8, w: 0.8, h: 0.8, fill: { color: C.accent1 }, line: { color: C.accent1 }, objectName: `chip-${c}` });
    txt(s, c, { x: 7.6 + i * 0.95, y: 4.8, w: 0.8, h: 0.8, align: 'center', valign: 'middle', fontSize: 14, bold: true, color: C.text2 });
  });
  s.addNotes('Con MEFI 2.40 y MEFE 2.34, MatLab cae en la celda V, que es de retener y mantener. Ahí se recomienda penetración de mercado y desarrollo de productos. Eso coincide con cinco estrategias del FODA: E1, E2, E4, E7 y E10.');
}

// ---------- 5. PEYEA ----------
{
  const s = slide('CLARO', 'Plan estratégico');
  kicker(s, '08 / MATRIZ PEYEA');
  s.addText('PEYEA: agresiva, pero frenada por el cumplimiento', { placeholder: 'title' });
  card(s, 0.6, 1.75, 4.95, 4.95, C.background1, 'marco-peyea');
  s.addImage({ path: IMG('peyea_ppt.png'), x: 0.75, y: 1.9, w: 4.65, h: 4.65, objectName: 'grafico-peyea' });
  const D = [['+4.40', 'Fuerza financiera', 'Sin deudas, pagos a tiempo y ahorro'], ['−3.33', 'Ventaja competitiva', 'Puntualidad docente con −6'], ['−3.33', 'Estabilidad del entorno', 'La IA cambia rápido el estudio'], ['+3.50', 'Fuerza de la industria', 'Conectividad y demanda de refuerzo']];
  D.forEach(([n, l, d], i) => {
    const x = 5.95 + (i % 2) * 3.45, y = 1.75 + Math.floor(i / 2) * 1.55;
    card(s, x, y, 3.25, 1.4, i === 1 ? C.accent3 : C.background1, `dim-${i}`);
    txt(s, n, { x: x + 0.25, y: y + 0.15, w: 1.5, h: 0.55, fontSize: 26, bold: true, color: C.text1 });
    txt(s, l, { x: x + 0.25, y: y + 0.72, w: 2.85, h: 0.3, fontSize: 13, bold: true, color: C.accent2 });
    txt(s, d, { x: x + 0.25, y: y + 1.0, w: 2.85, h: 0.3, fontSize: 11, color: C.accent4 });
  });
  card(s, 5.95, 4.95, 6.7, 1.75, C.text2, 'resultado-peyea');
  txt(s, 'Vector X = 0.17 · Y = 1.07  →  cuadrante agresivo', { x: 6.2, y: 5.12, w: 6.3, h: 0.4, fontSize: 16, bold: true, color: C.accent1 });
  txt(s, 'Estrategias: E1, E2, E3, E4, E5 y E10. Crecer con lo que ya hace bien y corregir la puntualidad, que es lo que más la debilita.', { x: 6.2, y: 5.6, w: 6.3, h: 0.95, fontSize: 14, color: C.background1 });
  s.addNotes('La fuerza financiera es buena: la empresa no tiene deudas, paga a tiempo y tiene ahorro. La industria también tiene demanda. Lo débil es la ventaja competitiva, sobre todo por la puntualidad de los profesores. El vector cae en el cuadrante agresivo, pero muy cerca del eje. De aquí salen seis estrategias.');
}

// ---------- 6. BCG ----------
{
  const s = slide('CLARO', 'Plan estratégico');
  kicker(s, '09 / MATRIZ BCG');
  s.addText('En la BCG, dos vacas sostienen el 90 % de los ingresos', { placeholder: 'title' });
  card(s, 0.6, 1.75, 5.6, 4.95, C.background1, 'marco-bcg');
  s.addImage({ path: IMG('bcg_ppt.png'), x: 0.8, y: 1.95, w: 5.2, h: 4.5, objectName: 'grafico-bcg' });
  const L = [['Vaca', 'Clases individuales · 60 %', 'Asesores académicos y jefe de seguimiento. Estrategias: E1, E2, E5 y E7.'], ['Vaca', 'Programas de verano · 30 %', 'Muchos alumnos y metodología dinámica. Estrategia: E10.'], ['Interrogante', 'Talleres y empresas · 10 %', 'Hay demanda, pero la línea está en pausa. Estrategia: E6.']];
  L.forEach(([q, t, d], i) => {
    const y = 1.75 + i * 1.7;
    card(s, 6.6, y, 6.05, 1.5, i === 2 ? C.accent3 : C.background1, `linea-${i}`);
    txt(s, q.toUpperCase(), { x: 6.9, y: y + 0.18, w: 5.5, h: 0.3, fontSize: 11, bold: true, charSpacing: 2, color: C.accent2 });
    txt(s, t, { x: 6.9, y: y + 0.48, w: 5.5, h: 0.4, fontSize: 17, bold: true, color: C.text1 });
    txt(s, d, { x: 6.9, y: y + 0.9, w: 5.55, h: 0.5, fontSize: 13, color: C.accent4 });
  });
  s.addNotes('Las clases individuales y los programas de verano son vacas: tienen buena participación, pero ya no crecen. Hay que cuidarlas, porque financian al resto. Talleres y empresas es un interrogante: hay demanda, pero hoy casi no participamos. La participación y el crecimiento son estimaciones mías, porque no hay datos públicos del mercado.');
}

// ---------- 7. MDE ----------
{
  const s = slide('OSCURO', 'Plan estratégico');
  kicker(s, '10 / MATRIZ DE DECISIÓN', true);
  s.addText('Seis estrategias se repiten tres veces o más', { placeholder: 'title' });
  const rows = [
    ['E1', 'Nivelación por grado escolar', 1, 1, 1, 1], ['E2', 'Campañas y diagnóstico gratuito', 1, 1, 1, 1], ['E10', 'Grupos de tres o cuatro alumnos', 1, 1, 1, 1],
    ['E4', 'Orden comercial en el CRM', 1, 1, 1, 0], ['E5', 'Medir y premiar el cumplimiento docente', 1, 0, 1, 1], ['E7', 'Destacar profesor fijo, asesor y reporte', 1, 1, 0, 1],
    ['E3', 'Familias de otras ciudades', 1, 0, 1, 0], ['E6', 'Alianzas con colegios y empresas', 1, 0, 0, 1], ['E8', 'Línea de carrera docente', 1, 0, 0, 0], ['E9', 'Profesores suplentes', 1, 0, 0, 0],
  ];
  const head = ['Cód.', 'Estrategia', 'FODA', 'MIE', 'PEYEA', 'BCG', 'Total'].map((t) => ({ text: t, options: { bold: true, color: HEX.dk2, fill: { color: HEX.accent1 }, align: 'center' } }));
  const body = rows.map((r, i) => {
    const tot = r.slice(2).reduce((a, b) => a + b, 0);
    const keep = tot >= 3;
    const o = { color: keep ? HEX.lt1 : HEX.accent5, fill: { color: keep ? '0F3256' : HEX.dk2 } };
    return [
      { text: r[0], options: { ...o, bold: true, align: 'center' } },
      { text: r[1], options: { ...o } },
      ...r.slice(2).map((x) => ({ text: x ? '●' : '', options: { ...o, align: 'center', color: HEX.accent1 } })),
      { text: String(tot), options: { ...o, bold: true, align: 'center' } },
    ];
  });
  s.addTable([head, ...body], { x: 0.6, y: 1.7, w: 8.4, colW: [0.75, 3.6, 0.8, 0.7, 0.9, 0.75, 0.9], fontSize: 13, rowH: 0.42, border: { type: 'solid', pt: 0.5, color: HEX.dk2 }, valign: 'middle', objectName: 'tabla-mde' });
  card(s, 9.4, 1.7, 3.3, 2.2, '0F3256', 'retenidas');
  txt(s, '6 retenidas', { x: 9.65, y: 1.9, w: 2.9, h: 0.55, fontSize: 26, bold: true, color: C.accent1 });
  txt(s, 'E1, E2, E10, E4, E5 y E7 pasan a la MCPE.', { x: 9.65, y: 2.55, w: 2.85, h: 1.1, fontSize: 15, color: C.background1 });
  card(s, 9.4, 4.1, 3.3, 2.2, C.text1, 'contingencia');
  txt(s, '4 de contingencia', { x: 9.65, y: 4.3, w: 2.9, h: 0.5, fontSize: 20, bold: true, color: C.background1 });
  txt(s, 'E3, E6, E8 y E9 se usan si las primeras no bastan.', { x: 9.65, y: 4.9, w: 2.85, h: 1.1, fontSize: 15, color: C.accent5 });
  s.addNotes('Junté las estrategias de las cuatro matrices y conté cuántas veces aparece cada una. Me quedé con las que aparecen tres veces o más. Son seis, y cubren las dos partes del objetivo: más alumnos y profesores que cumplen. Las otras cuatro quedan como contingencia.');
}

// ---------- 8. MCPE ----------
{
  const s = slide('CLARO', 'Plan estratégico');
  kicker(s, '11 / MATRIZ CUANTITATIVA MCPE');
  s.addText('La MCPE elige cuatro estrategias', { placeholder: 'title' });
  const data = [['E4 Orden comercial', 4.21], ['E7 Profesor fijo y asesor', 4.73], ['E2 Campañas y diagnóstico', 4.94], ['E1 Nivelación por grado', 5.29], ['E10 Grupos de 3 o 4', 5.40], ['E5 Cumplimiento docente', 5.48]];
  card(s, 0.6, 1.75, 8.1, 4.95, C.background1, 'marco-mcpe');
  s.addChart(pres.charts.BAR, [{ name: 'Total', labels: data.map((d) => d[0]), values: data.map((d) => d[1]) }], {
    x: 0.8, y: 1.9, w: 7.7, h: 4.65, barDir: 'bar', chartColors: [HEX.accent5, HEX.accent5, HEX.accent2, HEX.accent2, HEX.accent2, HEX.accent2],
    valAxisMinVal: 2, valAxisMaxVal: 6, valAxisMajorUnit: 1, showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0.00',
    dataLabelFontSize: 13, dataLabelColor: HEX.dk1, dataLabelFontFace: '+mn-lt', catAxisLabelFontSize: 13, catAxisLabelColor: HEX.dk1, catAxisLabelFontFace: '+mn-lt',
    valAxisLabelFontSize: 11, valAxisLabelColor: HEX.accent4, valAxisLabelFontFace: '+mn-lt', valGridLine: { color: 'E1E8ED', size: 0.5 }, catGridLine: { style: 'none' },
    showLegend: false, barGapWidthPct: 60, objectName: 'grafico-mcpe',
  });
  card(s, 9.1, 1.75, 3.6, 2.35, C.text2, 'regla');
  txt(s, 'Cómo se lee', { x: 9.35, y: 1.95, w: 3.1, h: 0.4, fontSize: 18, bold: true, color: C.accent1 });
  txt(s, '23 factores de la MEFE y la MEFI, con sus mismos pesos. El total va de 2 a 8 y desde 5 es aceptable.', { x: 9.35, y: 2.4, w: 3.15, h: 1.55, fontSize: 14, color: C.background1 });
  card(s, 9.1, 4.3, 3.6, 2.4, C.accent3, 'nota-e2');
  txt(s, 'E2 con 4.94', { x: 9.35, y: 4.5, w: 3.1, h: 0.4, fontSize: 18, bold: true, color: C.text1 });
  txt(s, 'Queda apenas debajo de 5. La mantengo porque es la que más ayuda a conseguir inscripciones.', { x: 9.35, y: 4.95, w: 3.15, h: 1.6, fontSize: 14, color: C.text1 });
  s.addNotes('En la MCPE califiqué qué tan atractiva es cada estrategia frente a cada factor de la MEFE y la MEFI. Gana E5, el cumplimiento de los profesores, porque ataca las debilidades que más pesan. Las cuatro primeras pasan a la Matriz de Ética. E7 y E4 quedan como contingencia.');
}

// ---------- 9. Ética ----------
{
  const s = slide('CLARO', 'Plan estratégico');
  kicker(s, '12 / MATRIZ DE ÉTICA');
  s.addText('Las cuatro estrategias pasan la Matriz de Ética', { placeholder: 'title' });
  const E = [
    ['E5', '5.48', 'Medir y premiar el cumplimiento docente', 'Promueve el debido proceso: reglas claras y cada profesor ve sus datos. Es justa porque el bono sigue la misma regla para todos.'],
    ['E10', '5.40', 'Grupos de tres o cuatro alumnos', 'Es justa en la distribución: baja el precio y llega a familias que no pagan una clase individual.'],
    ['E1', '5.29', 'Nivelación por grado escolar', 'Es justa en la distribución: acerca el refuerzo en matemática a más familias.'],
    ['E2', '4.94', 'Campañas y diagnóstico gratuito', 'Neutral en privacidad solo con autorización de los padres y cumpliendo la ley de datos.'],
  ];
  E.forEach(([c, p, t, d], i) => {
    const x = 0.6 + i * 3.075;
    card(s, x, 1.75, 2.9, 4.95, i === 3 ? C.accent3 : C.background1, `etica-${c}`);
    s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: 2.0, w: 0.85, h: 0.85, fill: { color: C.text2 }, line: { color: C.text2 }, objectName: `codigo-${c}` });
    txt(s, c, { x: x + 0.25, y: 2.0, w: 0.85, h: 0.85, align: 'center', valign: 'middle', fontSize: 16, bold: true, color: C.accent1 });
    txt(s, p, { x: x + 1.3, y: 2.15, w: 1.4, h: 0.55, fontSize: 22, bold: true, color: C.accent2 });
    txt(s, t, { x: x + 0.25, y: 3.1, w: 2.45, h: 0.95, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d, { x: x + 0.25, y: 4.1, w: 2.45, h: 1.75, fontSize: 13, color: C.accent4 });
    txt(s, 'SE ACEPTA', { x: x + 0.25, y: 6.1, w: 2.45, h: 0.35, fontSize: 12, bold: true, charSpacing: 2, color: C.accent2 });
  });
  s.addNotes('La Matriz de Ética revisa derechos, justicia y utilitarismo. Ninguna estrategia viola derechos ni es injusta. E2 tiene una condición: el examen recoge datos de menores, así que solo se aplica con autorización de los padres y cumpliendo la ley de datos, como dice nuestro código de ética.');
}

// ---------- 5. Objetivos ----------
pres.addSection({ title: 'Implementación' });
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '13 / OBJETIVOS DE LARGO Y CORTO PLAZO');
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
  kicker(s, '14 / MEOLP Y MEPCS', true);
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

// ---------- 7. Mapa estratégico ----------
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '15 / BALANCED SCORECARD · MAPA');
  s.addText('Todo empieza en los profesores', { placeholder: 'title' });
  card(s, 0.6, 1.65, 8.3, 5.1, C.background1, 'marco-mapa');
  s.addImage({ path: IMG('mapa_bsc_ppt.png'), x: 1.25, y: 1.75, w: 7.0, h: 4.9, objectName: 'mapa' });
  card(s, 9.2, 1.65, 3.5, 5.1, C.text2, 'lectura-mapa');
  txt(s, 'Cómo se lee', { x: 9.45, y: 1.9, w: 3.0, h: 0.4, fontSize: 18, bold: true, color: C.accent1 });
  txt(s, [
    { text: 'Si los profesores tienen su tablero y se quedan,', options: { breakLine: true } },
    { text: 'las clases salen sin faltas ni tardanzas.', options: { breakLine: true } },
    { text: 'Con mejores clases y nuevos programas llegan más alumnos,', options: { breakLine: true } },
    { text: 'y con más alumnos suben los ingresos.' },
  ], { x: 9.45, y: 2.45, w: 3.05, h: 4.0, fontSize: 15, color: C.background1, paraSpaceAfter: 8 });
  s.addNotes('El mapa estratégico tiene once objetivos en las cuatro perspectivas. Se lee de abajo hacia arriba: todo empieza en los profesores. Si cumplen y se quedan, mejoran las clases, llegan más alumnos y suben los ingresos.');
}

// ---------- 8. Tablero ----------
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '16 / BALANCED SCORECARD · TABLERO');
  s.addText('Cada objetivo tiene indicador, meta y responsable', { placeholder: 'title' });
  const rows = [
    ['Financiera', 'Ingresos promedio al mes', 'S/230 000', 'S/262 700', 'S/300 000', 'Gerencia general'],
    ['Financiera', 'Ingresos de nivelación y grupos', '0 %', '10 %', '20 %', 'Coordinación académica'],
    ['Clientes', 'Alumnos en octubre y noviembre', '288', '380', '500', 'Gerencia general'],
    ['Clientes', 'Compras por cada 100 interesados', '3', '4', '5.2', 'Ventas'],
    ['Procesos', 'Clases con problemas por cada 100', '25', '11', '5', 'Calidad docente'],
    ['Procesos', 'Grados con programa listo', '0', '5', '11', 'Diseño de programas'],
    ['Procesos', 'Interesados que hacen el diagnóstico', '0 %', '30 %', '50 %', 'Marketing y datos'],
    ['Aprendizaje', 'Profesores con tablero mensual', '0', '27', '27', 'Calidad docente'],
    ['Aprendizaje', 'Profesores que se van al año', '10', '6', '4', 'Calidad docente'],
    ['Aprendizaje', 'Profesores capacitados en grupo y nivelación', '0', '10', '20', 'Capacitación'],
  ];
  const head = ['Perspectiva', 'Indicador', 'Base 2026', 'Meta 2027', 'Meta 2028', 'Responsable'].map((t) => ({ text: t, options: { bold: true, color: HEX.lt1, fill: { color: HEX.dk2 }, align: 'center' } }));
  const body = rows.map((r, i) => r.map((c, k) => ({ text: c, options: { color: HEX.dk1, fill: { color: i % 2 ? HEX.lt1 : HEX.accent6 }, align: k >= 2 && k <= 4 ? 'center' : 'left', bold: k === 4 } })));
  s.addTable([head, ...body], { x: 0.6, y: 1.65, w: 12.1, colW: [1.6, 4.3, 1.35, 1.35, 1.35, 2.15], fontSize: 13, rowH: 0.45, border: { type: 'solid', pt: 0.5, color: HEX.accent5 }, valign: 'middle', objectName: 'tablero' });
  s.addNotes('El tablero pone a cada objetivo un indicador, la base de 2026, las metas de 2027 y 2028 y un responsable. Se revisa una vez al mes en la reunión de áreas que ya existe, así que no hace falta crear reuniones nuevas.');
}

// ---------- 9. Estructura ----------
{
  const s = slide('CLARO', 'Implementación');
  kicker(s, '17 / ESTRUCTURA ORGANIZACIONAL');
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
  kicker(s, '18 / EVALUACIÓN Y PLAN DE CONTINGENCIA', true);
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
  kicker(s, '19 / CONCLUSIONES GENERALES', true);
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
