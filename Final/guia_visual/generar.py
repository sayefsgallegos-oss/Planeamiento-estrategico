# Genera la guía visual en HTML. Luego Chromium la imprime a PDF.
import os

AQUI = os.path.dirname(os.path.abspath(__file__))

MEFE = [
    ('O1', 'Conectividad de los hogares, 96 %', 0.10, 4), ('O2', 'Bajo logro en matemática', 0.12, 3),
    ('O3', 'Posible mejora de la economía', 0.07, 2), ('O4', 'Empresas que buscan educación financiera', 0.08, 3),
    ('O5', 'Tecnología e inteligencia artificial', 0.08, 3), ('A1', 'Alza de precios y costos', 0.08, 2),
    ('A2', 'Fenómenos climáticos', 0.05, 2), ('A3', 'Cambios de gobierno', 0.05, 2),
    ('A4', 'Protección de datos de menores', 0.08, 2), ('A5', 'Competencia de bajo costo y sustitutos', 0.15, 2),
    ('A6', 'Disputa por docentes', 0.14, 1),
]
MEFI = [
    ('F1', 'Enseñanza personalizada 1 a 1', 0.12, 4), ('F2', 'Trayectoria y marca', 0.06, 3),
    ('F3', 'Experiencia 100 % virtual', 0.10, 4), ('F4', 'Seguimiento a padres', 0.08, 3),
    ('F5', 'Oferta variada', 0.06, 3), ('F6', 'Innovación y mejora', 0.06, 3),
    ('D1', 'Dependencia de los profesores', 0.11, 1), ('D2', 'Faltas, tardanzas y cámara apagada', 0.11, 1),
    ('D3', 'Malas prácticas de algunos docentes', 0.08, 2), ('D4', 'Desorden comercial', 0.09, 2),
    ('D5', 'Falta de inscripciones', 0.08, 1), ('D6', 'Datos e IA en proceso', 0.05, 2),
]


def barra_factor(rows):
    h = ['<table class="t"><tr><th>Cód.</th><th>Factor</th><th>Peso</th><th>Valor</th><th>Peso × valor</th><th></th></tr>']
    for c, n, w, v in rows:
        tipo = 'pos' if c[0] in 'OF' else 'neg'
        h.append(f'<tr><td><b>{c}</b></td><td>{n}</td><td>{w:.2f}</td><td>{v}</td><td><b>{w*v:.2f}</b></td>'
                 f'<td style="width:28%"><div class="bar {tipo}" style="width:{w*v/0.5*100:.0f}%"></div></td></tr>')
    tot = sum(w * v for _, _, w, v in rows)
    h.append(f'<tr class="tot"><td></td><td>TOTAL</td><td>1.00</td><td></td><td>{tot:.2f}</td><td></td></tr></table>')
    return '\n'.join(h)


def termometro(valor, etiqueta):
    pos = (valor - 1) / 3 * 100
    return f'''<div class="termo"><div class="escala"><span>1</span><span>2</span><span>2.5</span><span>3</span><span>4</span></div>
<div class="riel"><div class="mitad"></div><div class="marca" style="left:{pos:.1f}%"><div class="globo">{etiqueta} {valor:.2f}</div></div></div>
<div class="leyenda"><span>Débil</span><span>Promedio 2.5</span><span>Fuerte</span></div></div>'''


def pagina(num, titulo, sub, cuerpo):
    return f'''<section class="pg"><div class="kick">{num:02d} · {sub}</div><h1>{titulo}</h1>{cuerpo}
<div class="pie">Guía visual · Planeamiento Estratégico · MatLab Perú</div></section>'''


def pasos(items):
    return '<ol class="pasos">' + ''.join(f'<li>{i}</li>' for i in items) + '</ol>'


P = []

# 0 Portada
P.append(f'''<section class="pg portada"><div class="kick">PLANEAMIENTO ESTRATÉGICO · SECCIÓN 20726</div>
<h1 style="font-size:40px;margin-top:10px">Guía visual: cómo hallamos cada cosa</h1>
<p class="lead">Proyecto final de MatLab Perú · Pierre Gallegos Mallqui · Docente Zeyla Casaverde Warthon</p>
<div class="flujo">
<div class="etapa"><b>1. Diagnóstico</b><br>PESTEL · MEFE · Porter · MPC · AMOFHIT · MEFI · Cadena de valor · FODA</div><div class="flecha">→</div>
<div class="etapa"><b>2. Decisión</b><br>FODA cruzado · MIE · PEYEA · BCG · MDE · MCPE · Ética</div><div class="flecha">→</div>
<div class="etapa"><b>3. Implementación</b><br>Objetivos · MEOLP · MEPCS · Balanced Scorecard · Estructura</div><div class="flecha">→</div>
<div class="etapa"><b>4. Control</b><br>Tablero mensual · Señales de alerta · Plan de contingencia</div></div>
<div class="caja oscura" style="margin-top:26px"><b>La idea que une todo:</b> MatLab tiene un buen método, la enseñanza personalizada, pero falla en el cumplimiento de los profesores y en la captación de alumnos. Todo el plan gira alrededor de eso.</div>
<p class="nota">Cada página explica qué es la herramienta, cómo se calcula paso a paso, qué número salió y qué significa.</p></section>''')

# 1 MEFE
P.append(pagina(1, 'MEFE: ¿aprovechamos el entorno?', 'MATRIZ DE EVALUACIÓN DE FACTORES EXTERNOS', f'''
<div class="dos"><div>{barra_factor(MEFE)}</div><div>
<h3>Cómo se halla</h3>{pasos(['Listar oportunidades y amenazas, que salen del PESTEL.', 'Dar a cada factor un <b>peso</b> según su importancia. Todos suman <b>1.00</b>.', 'Dar un <b>valor de 1 a 4</b> según qué tan bien responde la empresa: 4 muy bien, 1 mal.', 'Multiplicar <b>peso × valor</b> y sumar todo.'])}
<div class="formula">Ejemplo: A5 → 0.15 × 2 = 0.30</div>
<h3>Resultado</h3>{termometro(2.34, 'MEFE')}
<div class="caja">2.34 está <b>debajo de 2.5</b>. La empresa no aprovecha del todo las oportunidades ni se protege de las amenazas de más peso, que son la competencia barata y la disputa por docentes.</div></div></div>'''))

# 2 MEFI
P.append(pagina(2, 'MEFI: ¿cómo estamos por dentro?', 'MATRIZ DE EVALUACIÓN DE FACTORES INTERNOS', f'''
<div class="dos"><div>{barra_factor(MEFI)}</div><div>
<h3>Cómo se halla</h3>{pasos(['Las fortalezas y debilidades salen del <b>AMOFHIT</b>, que revisa las 7 áreas.', 'Pesos que suman <b>1.00</b>.', 'Valor: <b>4</b> fortaleza mayor, <b>3</b> fortaleza menor, <b>2</b> debilidad menor, <b>1</b> debilidad mayor.', 'Multiplicar <b>peso × valor</b> y sumar.'])}
<div class="formula">Ejemplo: F1 → 0.12 × 4 = 0.48</div>
<h3>Resultado</h3>{termometro(2.40, 'MEFI')}
<div class="caja">2.40 está <b>debajo de 2.5</b>. Las debilidades pesan más de la mitad. Las peores son la dependencia de los profesores y sus faltas: el método es bueno, pero solo sirve si el profesor cumple.</div></div></div>'''))

# 3 MPC
mpc = [('Plataformas de tutorías', 2.84), ('MatLab Perú', 2.68), ('Academias virtuales', 2.62), ('Tutores independientes', 2.32)]
barras = ''.join(f'<div class="hb"><span class="lab">{n}</span><div class="hbar {"yo" if "MatLab" in n else ""}" style="width:{(v-1.5)/1.6*100:.0f}%">{v:.2f}</div></div>' for n, v in mpc)
P.append(pagina(3, 'MPC: ¿cómo estamos frente a la competencia?', 'MATRIZ DE PERFIL COMPETITIVO', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Elegir los <b>factores críticos de éxito</b>: lo que mira una familia al elegir academia.', 'Dar un <b>peso</b> a cada factor. Suman 1.00.', 'Calificar a cada competidor de <b>1 a 4</b> en cada factor.', 'Multiplicar peso × calificación y sumar por competidor.'])}
<h3>Los 8 factores críticos de éxito</h3>
<div class="chips"><span>Calidad y personalización 0.20</span><span>Puntualidad 0.14</span><span>Marca 0.12</span><span>Precio 0.12</span><span>Seguimiento a padres 0.12</span><span>Captación 0.12</span><span>Tecnología 0.10</span><span>Cobertura 0.08</span></div>
<p class="nota">Truco: ¿enseñan bien? ¿son conocidos? ¿cuánto cuesta? ¿llegan a la hora? ¿enseñan mi curso? ¿me avisan cómo va mi hijo? ¿la plataforma funciona? ¿me atienden rápido?</p></div><div>
<h3>Resultado</h3><div class="hbars">{barras}</div>
<table class="t"><tr><th>Factor</th><th>Peso</th><th>MatLab</th><th>Plataformas</th></tr>
<tr><td>Calidad y personalización</td><td>0.20</td><td class="ok">4 → 0.80</td><td>2 → 0.40</td></tr>
<tr><td>Puntualidad y cumplimiento</td><td>0.14</td><td class="mal">1 → 0.14</td><td>2 → 0.28</td></tr>
<tr><td>Precio</td><td>0.12</td><td class="mal">2 → 0.24</td><td>4 → 0.48</td></tr>
<tr><td>Captación comercial</td><td>0.12</td><td class="mal">2 → 0.24</td><td>4 → 0.48</td></tr>
<tr><td>Seguimiento a padres</td><td>0.12</td><td class="ok">3 → 0.36</td><td>1 → 0.12</td></tr></table>
<div class="caja">Somos <b>segundos</b>. Ganamos en personalización y seguimiento, y perdemos en <b>puntualidad, precio y captación</b>.</div></div></div>'''))

# 4 Cualitativos
P.append(pagina(4, 'PESTEL, Porter, AMOFHIT y cadena de valor', 'HERRAMIENTAS DESCRIPTIVAS DEL DIAGNÓSTICO', '''
<div class="cuatro">
<div class="tarjeta"><h3>PESTEL: entorno lejano</h3><table class="t mini">
<tr><td>Político</td><td>Nuevas normas en educación</td><td>A3</td></tr><tr><td>Económico</td><td>Economía familiar y alza de precios</td><td>O3 · A1</td></tr>
<tr><td>Sociocultural</td><td>Solo 12.8 % logra el nivel en matemática</td><td>O2 · O4</td></tr><tr><td>Tecnológico</td><td>96 % de hogares con internet, e IA gratis</td><td>O1 · O5 · A5</td></tr>
<tr><td>Ecológico</td><td>El Niño corta luz o internet</td><td>A2</td></tr><tr><td>Legal</td><td>Datos de menores</td><td>A4</td></tr></table>
<p class="nota">De aquí salen las oportunidades y amenazas de la MEFE.</p></div>
<div class="tarjeta"><h3>5 fuerzas de Porter: las 5 son ALTAS</h3><table class="t mini">
<tr><td>Rivalidad</td><td>Muchas academias, tutores y plataformas</td></tr><tr><td>Nuevos competidores</td><td>Empezar cuesta poco</td></tr>
<tr><td>Sustitutos</td><td>Videos, apps, IA y el colegio</td></tr><tr><td>Clientes</td><td>Los padres comparan y cambian fácil</td></tr>
<tr><td><b>Proveedores</b></td><td><b>Los profesores: la clase depende de ellos y pueden irse</b></td></tr></table>
<p class="nota">La fuerza que más nos afecta es la de los proveedores, es decir, los profesores.</p></div>
<div class="tarjeta"><h3>AMOFHIT: revisión de 7 áreas</h3><p><b>A</b>dministración · <b>M</b>arketing · <b>O</b>peraciones · <b>F</b>inanzas · recursos <b>H</b>umanos · <b>I</b>nformática · <b>T</b>ecnología</p>
<p class="nota">De aquí salen las fortalezas y debilidades, y la MEFI les pone peso y valor.</p></div>
<div class="tarjeta"><h3>Cadena de valor</h3><div class="chips"><span class="v">Crea valor: las clases</span><span class="v">Crea valor: seguimiento a familias</span><span class="r">Falla: recursos humanos</span><span class="r">Falla: marketing y ventas</span></div></div>
</div>'''))

# 5 FODA cruzado
P.append(pagina(5, 'FODA cruzado: de factores a estrategias', 'MATRIZ FODA CRUZADA', '''
<div class="dos"><div>
<h3>Cómo se halla</h3>{p}
<div class="formula">E1 = F1 personalización + O2 bajo logro escolar → programas de nivelación</div>
<div class="formula">E9 = D1 dependencia de profesores + A6 disputa por docentes → profesores suplentes</div>
<p class="nota">Una estrategia es lo que hace la empresa, no un riesgo. "Un profesor se va" es un riesgo, y "armar suplentes" es la estrategia.</p></div><div>
<div class="foda"><div class="q fo"><b>FO · EXPLOTAR</b><br>E1 Nivelación por grado<br>E2 Campañas con diagnóstico IA<br>E3 Familias de otras ciudades</div>
<div class="q do"><b>DO · BUSCAR</b><br>E4 Orden comercial en el CRM<br><u>E5 Medir y premiar cumplimiento</u><br>E6 Alianzas con colegios</div>
<div class="q fa"><b>FA · CONFRONTAR</b><br>E7 Destacar profesor fijo y asesor<br>E8 Línea de carrera docente</div>
<div class="q da"><b>DA · EVITAR</b><br>E9 Profesores suplentes<br>E10 Grupos de 3 o 4 alumnos</div></div>
<div class="caja">Salieron <b>10 estrategias</b>. Pasan a las otras matrices para ver cuáles se repiten.</div></div></div>'''.replace('{p}', pasos(['<b>FO:</b> fortaleza + oportunidad, para aprovechar.', '<b>DO:</b> mejorar una debilidad para aprovechar una oportunidad.', '<b>FA:</b> fortaleza para enfrentar una amenaza.', '<b>DA:</b> reducir una debilidad para evitar una amenaza.']))))

# 6 MIE
celdas = [('I', 'g'), ('II', 'g'), ('III', 'y'), ('IV', 'g'), ('V', 'yo'), ('VI', 'r'), ('VII', 'y'), ('VIII', 'r'), ('IX', 'r')]
grid = ''.join(f'<div class="c {z}">{c}{"<br><small>MatLab</small>" if z == "yo" else ""}</div>' for c, z in celdas)
P.append(pagina(6, 'MIE: ¿en qué celda estamos?', 'MATRIZ INTERNA EXTERNA', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Tomar el total de la <b>MEFI</b>, que va en el eje horizontal: 2.40.', 'Tomar el total de la <b>MEFE</b>, que va en el eje vertical: 2.34.', 'Ver en qué tramo cae cada uno: de 1 a 1.99 débil, de 2 a 2.99 promedio, de 3 a 4 fuerte.', 'Buscar la celda donde se cruzan.'])}
<div class="formula">MEFI 2.40 → promedio · MEFE 2.34 → medio · Cruce = celda V</div>
<table class="t"><tr><th>Región</th><th>Celdas</th><th>Qué hacer</th></tr><tr><td>Crecer y construir</td><td>I, II, IV</td><td>Intensivas e integración</td></tr>
<tr class="hl"><td>Retener y mantener</td><td>III, V, VII</td><td>Penetración de mercado y desarrollo de productos</td></tr><tr><td>Cosechar o reducir</td><td>VI, VIII, IX</td><td>Reducir, desinvertir o liquidar</td></tr></table></div><div>
<div class="mie"><div class="ejx"><span>Fuerte</span><span>Promedio</span><span>Débil</span></div><div class="mgrid">{grid}</div></div>
<div class="caja">Celda <b>V: retener y mantener</b>. Hay que vender más de lo que ya hacemos bien, sin arriesgarse. Coinciden <b>E1, E2, E4, E7 y E10</b>.</div></div></div>'''))

# 7 PEYEA
P.append(pagina(7, 'PEYEA: ¿qué postura tomamos?', 'MATRIZ DE POSICIÓN ESTRATÉGICA Y EVALUACIÓN DE LA ACCIÓN', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Calificar variables en 4 dimensiones. <b>FF y FI de +1 a +6</b>, donde 6 es lo mejor. <b>VC y EE de −1 a −6</b>, donde −1 es lo mejor.', 'Promediar cada dimensión: suma ÷ cantidad de variables.', '<b>X = VC + FI</b> · <b>Y = FF + EE</b>', 'Trazar la flecha desde el origen hasta el punto X, Y.'])}
<table class="t"><tr><th>Dimensión</th><th>Notas</th><th>Promedio</th></tr>
<tr><td>FF Fuerza financiera</td><td>4 + 6 + 5 + 4 + 3 = 22 ÷ 5</td><td><b>+4.40</b></td></tr>
<tr><td>VC Ventaja competitiva</td><td>−1 −2 −3 <b>−6</b> −4 −4 = −20 ÷ 6</td><td><b>−3.33</b></td></tr>
<tr><td>EE Estabilidad del entorno</td><td>−4 −4 −3 −5 −2 −2 = −20 ÷ 6</td><td><b>−3.33</b></td></tr>
<tr><td>FI Fuerza de la industria</td><td>6 + 5 + 4 + 2 + 2 + 2 = 21 ÷ 6</td><td><b>+3.50</b></td></tr></table>
<div class="formula">X = −3.33 + 3.50 = <b>0.17</b> &nbsp;·&nbsp; Y = 4.40 − 3.33 = <b>1.07</b></div>
<p class="nota">Truco: la competencia va de lado, X con VC y FI. El dinero va para arriba, Y con FF y EE.</p></div><div>
<img src="img/peyea_ppt.png" style="width:88%;display:block;margin:auto">
<div class="caja">Cuadrante <b>agresivo</b>, pero pegado al eje. Tenemos dinero, porque no hay deudas, se paga a tiempo y hay ahorro, pero la <b>puntualidad, con −6,</b> debilita la ventaja competitiva.</div></div></div>'''))

# 8 BCG
P.append(pagina(8, 'BCG: ¿qué línea de negocio es qué?', 'MATRIZ BOSTON CONSULTING GROUP', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Listar las líneas de negocio y cuánto aportan a los ingresos.', 'Preguntar: ¿<b>el mercado crece</b>? Eso va en el eje vertical.', 'Preguntar: ¿<b>tenemos buena parte del mercado</b> frente al competidor? Eso va en el eje horizontal.', 'Ubicar cada línea en su cuadrante.'])}
<table class="t"><tr><th>Cuadrante</th><th>Crece</th><th>Participación</th></tr><tr><td>Estrella</td><td>Sí</td><td>Alta</td></tr><tr class="hl"><td>Vaca</td><td>No</td><td>Alta</td></tr><tr class="hl2"><td>Interrogante</td><td>Sí</td><td>Baja</td></tr><tr><td>Perro</td><td>No</td><td>Baja</td></tr></table>
<table class="t"><tr><th>Línea</th><th>%</th><th>Cuadrante</th></tr><tr><td>Clases individuales</td><td>60 %</td><td><b>Vaca</b></td></tr><tr><td>Programas de verano</td><td>30 %</td><td><b>Vaca</b></td></tr><tr><td>Talleres y empresas</td><td>10 %</td><td><b>Interrogante</b></td></tr></table></div><div>
<img src="img/bcg_ppt.png" style="width:90%;display:block;margin:auto">
<div class="caja">Dos vacas dan el <b>90 %</b> de los ingresos, pero ya no crecen. Hay que cuidarlas, con E1, E2, E5, E7 y E10, e invertir con cuidado en el interrogante, con E6.</div></div></div>'''))

# 9 MDE
mde = [('E1', 1, 1, 1, 1), ('E2', 1, 1, 1, 1), ('E10', 1, 1, 1, 1), ('E4', 1, 1, 1, 0), ('E5', 1, 0, 1, 1), ('E7', 1, 1, 0, 1), ('E3', 1, 0, 1, 0), ('E6', 1, 0, 0, 1), ('E8', 1, 0, 0, 0), ('E9', 1, 0, 0, 0)]
filas = ''.join(f'<tr class="{"hl" if sum(r[1:]) >= 3 else ""}"><td><b>{r[0]}</b></td>' + ''.join(f'<td>{"●" if x else ""}</td>' for x in r[1:]) + f'<td><b>{sum(r[1:])}</b></td></tr>' for r in mde)
P.append(pagina(9, 'Matriz de Decisión: ¿cuáles se repiten?', 'MATRIZ DE DECISIÓN ESTRATÉGICA', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Poner las 10 estrategias del FODA cruzado en filas.', 'Marcar en cuál matriz aparece cada una: FODA, MIE, PEYEA y BCG.', 'Sumar las marcas.', '<b>Retener las que se repiten 3 veces o más.</b> Las demás quedan de reserva, como contingencia.'])}
<div class="caja oscura">Frase para memorizar: "se retienen las que se repiten <b>3 veces o más</b>".</div></div><div>
<table class="t centro"><tr><th>Estrategia</th><th>FODA</th><th>MIE</th><th>PEYEA</th><th>BCG</th><th>Total</th></tr>{filas}</table>
<div class="caja"><b>6 retenidas:</b> E1, E2, E10, E4, E5 y E7. <b>Contingencia:</b> E3, E6, E8 y E9.</div></div></div>'''))

# 10 MCPE
mc = [('E5 Cumplimiento docente', 5.48), ('E10 Grupos de 3 o 4', 5.40), ('E1 Nivelación por grado', 5.29), ('E2 Campañas y diagnóstico', 4.94), ('E7 Profesor fijo y asesor', 4.73), ('E4 Orden comercial', 4.21)]
bars = ''.join(f'<div class="hb"><span class="lab">{n}</span><div class="hbar {"yo" if v > 4.9 else "gris"}" style="width:{(v-3.5)/2.2*100:.0f}%">{v:.2f}</div></div>' for n, v in mc)
P.append(pagina(10, 'MCPE: ¿cuál estrategia es más atractiva?', 'MATRIZ CUANTITATIVA DEL PLANEAMIENTO ESTRATÉGICO', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Poner los <b>23 factores</b> de la MEFE y la MEFI con sus mismos pesos. Por eso suman <b>2.00</b>, porque 1 + 1.', 'Para cada factor, dar a cada estrategia un <b>puntaje de atractivo, PA, de 1 a 4</b>.', 'Multiplicar <b>peso × PA = TPA</b>.', 'Sumar los TPA de cada estrategia. El total va de 2 a 8. <b>Desde 5 es aceptable.</b>'])}
<div class="formula">Ejemplo, E5 frente a D2 faltas y tardanzas: 0.11 × 4 = 0.44</div>
<div class="formula">El mismo factor para E4 orden comercial: 0.11 × 1 = 0.11</div>
<p class="nota">Por eso gana E5: saca 4 en las debilidades que más pesan, que son las de los profesores.</p></div><div>
<h3>Resultado</h3><div class="hbars">{bars}</div>
<div class="caja">Pasan las <b>4 primeras</b>. E2 tiene 4.94, casi 5, y se mantiene porque es clave para captar alumnos. E4 no se descarta: queda como <b>contingencia</b>.</div></div></div>'''))

# 11 Ética
P.append(pagina(11, 'Matriz de Ética: el último filtro', 'MATRIZ DE ÉTICA', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Revisar cada estrategia en <b>12 criterios</b>.', '<b>Derechos, 7:</b> vida, propiedad, pensamiento, privacidad, conciencia, hablar y debido proceso. Se marca promueve, neutral o viola.', '<b>Justicia, 3:</b> distribución, equidad y compensación. Se marca justo, neutral o injusto.', '<b>Utilitarismo, 2:</b> fines y medios. Se marca excelente, neutral o perjudicial.', 'Si una estrategia viola, es injusta o es perjudicial, se descarta.'])}</div><div>
<table class="t"><tr><th>Estrategia</th><th>Lo que destaca</th><th>Decisión</th></tr>
<tr><td><b>E5</b></td><td>Promueve el debido proceso: reglas claras y cada profesor ve sus datos. Bono justo, con la misma regla para todos</td><td class="ok">Se acepta</td></tr>
<tr><td><b>E10</b></td><td>Justa en la distribución: más familias acceden con menor precio</td><td class="ok">Se acepta</td></tr>
<tr><td><b>E1</b></td><td>Justa en la distribución: el refuerzo llega a más familias</td><td class="ok">Se acepta</td></tr>
<tr><td><b>E2</b></td><td>Privacidad neutral <b>solo con autorización de los padres</b>, porque recoge datos de menores</td><td class="ok">Se acepta</td></tr></table>
<div class="caja oscura"><b>Las 4 estrategias finales: E5, E10, E1 y E2.</b></div></div></div>'''))

# 12 Objetivos
def linea(nombre, a, b, c, tasa, formula, invert=False):
    return f'''<div class="obj"><div class="on">{nombre}</div><div class="tl"><div class="hito"><small>2026</small><b>{a}</b></div><div class="ar">→</div><div class="hito"><small>2027</small><b>{b}</b></div><div class="ar">→</div><div class="hito meta"><small>2028</small><b>{c}</b></div></div>
<div class="formula" style="margin:6px 0 0">{formula} = <b>{tasa}</b></div></div>'''
P.append(pagina(12, 'Objetivos de largo plazo: cómo calculamos las metas', 'OLP CON CÁLCULOS', f'''
<div class="dos"><div>
<h3>Cómo se halla</h3>{pasos(['Tomar el dato de hoy, la <b>base</b>, y la <b>meta</b> a 2028.', 'Queremos avanzar <b>lo mismo cada año</b> durante 2 años.', 'Dividir meta ÷ base y sacar <b>raíz cuadrada</b>, porque son 2 años.', 'Restar 1 para tener la tasa anual.', 'Multiplicar la base por ese factor para obtener el hito de 2027.'])}
<div class="caja">Fórmula: <b>tasa anual = √(meta ÷ base) − 1</b><br><br>500 ÷ 288 = 1.736 → √1.736 = 1.318 → <b>31.8 %</b> al año<br>288 × 1.318 = 380 → 380 × 1.318 = 500 ✔</div>
<p class="nota">Los ingresos crecen menos que los alumnos porque las clases en grupo cobran S/25 por alumno en vez de S/55 a S/65.</p></div><div>
{linea('OLP1 · Alumnos en octubre y noviembre', '288', '380', '500', '31.8 % al año', '√(500 ÷ 288) − 1')}
{linea('OLP2 · Ingresos al mes', 'S/230 000', 'S/262 700', 'S/300 000', '14.2 % al año', '√(300 000 ÷ 230 000) − 1')}
{linea('OLP3 · Clases con problemas de cada 100', '25', '11', '5', '× 0.447 por año', '√(5 ÷ 25)')}
<p class="nota">La base 288 es el promedio de octubre, 280, y noviembre, 296. Las 25 clases con problemas son 12 o 13 faltas, 10 tardanzas y unas 3 de cámara apagada.</p></div></div>'''))

# 13 OCP
P.append(pagina(13, 'Objetivos de corto plazo: los pasos para llegar', 'OCP · 3 POR CADA OLP', '''
<table class="t"><tr><th>OLP</th><th>Objetivo de corto plazo</th><th>Cálculo</th><th>Estrategia</th></tr>
<tr><td rowspan="3"><b>OLP1</b><br>500 alumnos</td><td>380 alumnos en 2027</td><td>288 × 1.318 = 380</td><td>E1, E2, E10</td></tr>
<tr><td>Compras: de 3 a 4 por cada 100 interesados en 2027 y a 5.2 en 2028</td><td>3 × 1.318 = 4 · 4 × 1.318 = 5.2</td><td>E2</td></tr>
<tr><td>50 en nivelación y 40 en grupos en 2027, y 100 y 80 en 2028</td><td>Faltan 92: 50 + 40 = 90 · 2028: 320 + 100 + 80 = 500</td><td>E1, E10</td></tr>
<tr><td rowspan="3"><b>OLP2</b><br>S/300 000 al mes</td><td>S/262 700 al mes en 2027</td><td>230 000 × 1.142</td><td>E1, E2, E10</td></tr>
<tr><td>Nivelación y grupos: 10 % y luego 20 % de los ingresos</td><td>0.10 × 262 700 = 26 270 · 0.20 × 300 000 = 60 000</td><td>E1, E10</td></tr>
<tr><td>S/25 por alumno en grupo</td><td>3 × 25 = 75 · 4 × 25 = 100, más que S/55 a S/65. Ya probamos S/35 y no funcionó</td><td>E10</td></tr>
<tr><td rowspan="3"><b>OLP3</b><br>5 de cada 100</td><td>11 de cada 100 clases con problemas en 2027</td><td>25 × 0.447 = 11</td><td>E5</td></tr>
<tr><td>Los 27 profesores con tablero desde marzo de 2027</td><td>27 ÷ 27 = 100 %</td><td>E5</td></tr>
<tr><td>Profesores que se van: de 10 a 6 y luego a 4</td><td>10/27 = 37 % · 6/27 = 22 % · 4/27 = 15 %</td><td>E5</td></tr></table>
<div class="caja">El OLP es <b>a dónde llegamos</b>, a 2028. Los OCP son <b>los pasos medibles</b> de un año o menos. La suma de los OCP da el OLP.</div>'''))

# 14 MEOLP y MEPCS
lv = {'A': ('Alta', 'alta'), 'M': ('Media', 'media'), 'B': ('Baja', 'baja'), 'N': ('No aplica', 'na')}
mp = [('E5', 'BMBNB'), ('E10', 'MAMAM'), ('E1', 'MABMM'), ('E2', 'AMBAM')]
mpf = ''.join(f'<tr><td><b>{e}</b></td>' + ''.join(f'<td class="{lv[k][1]}">{lv[k][0]}</td>' for k in s) + '</tr>' for e, s in mp)
P.append(pagina(14, 'MEOLP y MEPCS: ¿las estrategias logran los objetivos y resisten a la competencia?', 'VALIDACIÓN DE ESTRATEGIAS', f'''
<div class="dos"><div>
<h3>MEOLP: estrategias contra objetivos</h3>{pasos(['Poner las 4 estrategias en filas y los 3 OLP en columnas.', 'Marcar con X qué estrategia empuja qué objetivo.', 'Revisar que <b>ningún objetivo quede sin estrategia</b> y que ninguna estrategia sobre.'])}
<table class="t centro"><tr><th></th><th>OLP1 alumnos</th><th>OLP2 ingresos</th><th>OLP3 cumplimiento</th></tr>
<tr><td><b>E5</b></td><td>●</td><td></td><td>●</td></tr><tr><td><b>E10</b></td><td>●</td><td>●</td><td></td></tr><tr><td><b>E1</b></td><td>●</td><td>●</td><td></td></tr><tr><td><b>E2</b></td><td>●</td><td>●</td><td></td></tr></table>
<div class="caja">Todos cubiertos. El <b>OLP3 depende solo de E5</b>.</div></div><div>
<h3>MEPCS: ¿qué tanto pueden responder?</h3>{pasos(['Poner las estrategias en filas y los competidores, sustitutos y nuevos en columnas.', 'Calificar alta, media o baja según qué tanto pueden copiar o responder.'])}
<table class="t centro"><tr><th></th><th>Plataformas</th><th>Academias</th><th>Tutores</th><th>IA gratis</th><th>Nuevos</th></tr>{mpf}</table>
<div class="caja"><b>E5 es la más difícil de copiar.</b> E10 y E2 son las más expuestas, así que E10 mantiene el seguimiento y no compite solo por precio.</div></div></div>'''))

# 15 BSC
P.append(pagina(15, 'Balanced Scorecard: mapa y tablero', 'KAPLAN Y NORTON · 4 PERSPECTIVAS', '''
<div class="dos"><div>
<img src="img/mapa_bsc_ppt.png" style="width:100%">
<div class="caja"><b>Mapa = el porqué.</b> Se lee de abajo hacia arriba, con flechas de causa y efecto. Profesores con tablero y que se quedan → clases sin problemas → más alumnos → más ingresos. <b>Todo empieza en los profesores.</b></div></div><div>
<table class="t"><tr><th>Perspectiva</th><th>Indicador</th><th>2026</th><th>2027</th><th>2028</th></tr>
<tr><td>Financiera</td><td>Ingresos al mes</td><td>230 mil</td><td>262.7 mil</td><td><b>300 mil</b></td></tr>
<tr><td>Financiera</td><td>% de ingresos de nivelación y grupos</td><td>0 %</td><td>10 %</td><td><b>20 %</b></td></tr>
<tr><td>Clientes</td><td>Alumnos en octubre y noviembre</td><td>288</td><td>380</td><td><b>500</b></td></tr>
<tr><td>Clientes</td><td>Compras por cada 100 interesados</td><td>3</td><td>4</td><td><b>5.2</b></td></tr>
<tr><td>Procesos</td><td>Clases con problemas por cada 100</td><td>25</td><td>11</td><td><b>5</b></td></tr>
<tr><td>Procesos</td><td>Grados con programa listo</td><td>0</td><td>5</td><td><b>11</b></td></tr>
<tr><td>Procesos</td><td>% de interesados que hacen el diagnóstico</td><td>0 %</td><td>30 %</td><td><b>50 %</b></td></tr>
<tr><td>Aprendizaje</td><td>Profesores con tablero</td><td>0</td><td>27</td><td><b>27</b></td></tr>
<tr><td>Aprendizaje</td><td>Profesores que se van al año</td><td>10</td><td>6</td><td><b>4</b></td></tr>
<tr><td>Aprendizaje</td><td>Profesores capacitados</td><td>0</td><td>10</td><td><b>20</b></td></tr></table>
<div class="caja"><b>Tablero = el cuánto.</b> Tiene indicador, base, metas y responsable, y se revisa cada mes. Truco para las perspectivas: <b>Fi-Cli-Pro-Apre</b>.</div></div></div>'''))

# 16 Estructura
P.append(pagina(16, 'Estructura organizacional: actual frente a propuesta', 'DISEÑO ORGANIZACIONAL', '''
<div class="dos"><div>
<h3>¿La estructura actual sirve para cada estrategia?</h3>
<table class="t"><tr><th>Estrategia</th><th>¿Sirve?</th><th>Por qué</th></tr>
<tr><td><b>E5</b></td><td class="media">En parte</td><td>Revisan clases, pero nadie junta los datos ni responde por el resultado</td></tr>
<tr><td><b>E10</b></td><td class="media">En parte</td><td>Talleres diseña, pero nadie llena los grupos</td></tr>
<tr><td><b>E1</b></td><td class="baja">Sí</td><td>Talleres y capacitación ya tienen responsables</td></tr>
<tr><td><b>E2</b></td><td class="media">En parte</td><td>Marketing depende del fundador y nadie une datos con ventas</td></tr></table>
<h3>Qué cambia, con las mismas 13 personas</h3>
<div class="chips"><span class="v">Coordinación académica fija</span><span class="v">Calidad docente → E5</span><span class="v">Diseño de programas → E1 y E10</span><span class="v">Marketing y datos → E2</span><span>Ventas, con 5 personas → E2</span></div></div><div>
<img src="img/organigrama_nuevo_ppt.png" style="width:95%;display:block;margin:auto">
<div class="caja">No contratamos a nadie. El problema no es que falte gente, sino que nadie coordina ni responde por cada resultado.</div></div></div>'''))

# 17 Contingencia
P.append(pagina(17, 'Plan de contingencia: la señal de alerta', 'EVALUACIÓN Y CONTROL', f'''
<div class="dos"><div>
<h3>Cómo se halla la señal</h3>{pasos(['Tomar la <b>base de 2026</b> y la <b>meta de 2027</b>.', 'Calcular la <b>mitad del camino</b>: (base + meta 2027) ÷ 2.', 'En <b>junio de 2027</b>, comparar el indicador real con la señal.', 'Si no llega a la señal, se activa una <b>estrategia de reserva</b> de la Matriz de Decisión.'])}
<div class="regla"><div class="pt"><b>25</b><small>base 2026</small></div><div class="pt alerta"><b>18</b><small>señal en junio de 2027</small></div><div class="pt"><b>11</b><small>meta 2027</small></div></div>
<div class="formula">(25 + 11) ÷ 2 = 18 → si seguimos sobre 18, se activa E9</div></div><div>
<table class="t"><tr><th>Indicador</th><th>Señal</th><th>Cálculo</th><th>Plan B</th></tr>
<tr><td>Clases con problemas</td><td>Más de 18</td><td>(25 + 11) ÷ 2</td><td><b>E9</b> suplentes</td></tr>
<tr><td>Profesores que se van</td><td>Más de 3 en el semestre</td><td>6 ÷ 2</td><td><b>E8</b> línea de carrera</td></tr>
<tr><td>Compras por cada 100</td><td>Menos de 3.5</td><td>(3 + 4) ÷ 2</td><td><b>E4</b> orden comercial</td></tr>
<tr><td>Inscritos en nivelación y grupos</td><td>Menos de 45 en septiembre</td><td>90 ÷ 2</td><td><b>E7</b> y <b>E6</b></td></tr>
<tr><td>Ingresos al mes</td><td>Menos de S/246 000</td><td>(230 000 + 262 700) ÷ 2</td><td><b>E3</b> otras ciudades</td></tr></table>
<div class="caja">Por eso E4 no es una contradicción: sacó el último lugar en la MCPE, pero queda lista como plan B si las compras no suben.</div></div></div>'''))

# 18 Resumen
P.append(pagina(18, 'Los números de oro', 'RESUMEN PARA MEMORIZAR', '''
<div class="oro">
<div><b>2.34</b><small>MEFE · debajo de 2.5</small></div><div><b>2.40</b><small>MEFI · debajo de 2.5</small></div><div><b>2.68</b><small>MPC · segundos tras 2.84</small></div>
<div><b>Celda V</b><small>MIE · retener y mantener</small></div><div><b>0.17 · 1.07</b><small>PEYEA · agresivo</small></div><div><b>2 vacas</b><small>BCG · 90 % de ingresos</small></div>
<div><b>3 o más</b><small>MDE · regla para retener</small></div><div><b>5.48</b><small>MCPE · E5 es la mejor</small></div><div><b>E5 · E10 · E1 · E2</b><small>Estrategias finales</small></div>
<div><b>288 → 380 → 500</b><small>Alumnos · 31.8 % al año</small></div><div><b>230 → 300 mil</b><small>Ingresos · 14.2 % al año</small></div><div><b>25 → 11 → 5</b><small>Clases con problemas</small></div>
</div>
<div class="caja oscura" style="margin-top:18px">Frases clave: "se retienen las que se repiten 3 veces o más" · "MEFE 1 + MEFI 1 = 2" · "la competencia va de lado, el dinero va para arriba" · "el mapa es el porqué, el tablero es el cuánto" · "la señal es la mitad del camino" · "todo empieza en los profesores".</div>'''))

CSS = '''
@page { size: A4 landscape; margin: 0; }
* { box-sizing: border-box; }
body { margin: 0; font-family: Arial, "Liberation Sans", "DejaVu Sans", sans-serif; color: #102A43; font-size: 15px; }
.pg { width: 297mm; height: 210mm; padding: 13mm 15mm 12mm; position: relative; page-break-after: always; background: #F4F9FC; overflow: hidden; }
.portada { background: #071D36; color: #fff; }
.portada .lead { color: #C9D6DF; font-size: 15px; }
.kick { font-size: 10.5px; font-weight: bold; letter-spacing: 2px; color: #2E86C1; }
.portada .kick { color: #65C7E8; }
h1 { font-size: 29px; margin: 4px 0 12px; }
h3 { font-size: 16.5px; margin: 10px 0 6px; color: #071D36; }
.dos { display: grid; grid-template-columns: 1fr 1fr; gap: 18px; }
.cuatro { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; }
.tarjeta { background: #fff; border-radius: 8px; padding: 10px 14px; }
.t { width: 100%; border-collapse: collapse; background: #fff; font-size: 13.5px; margin-bottom: 8px; }
.t th { background: #071D36; color: #fff; padding: 6px 7px; text-align: left; font-size: 13px; }
.t td { padding: 5px 7px; border-bottom: 1px solid #E1E8ED; vertical-align: middle; }
.t.mini td { font-size: 13px; padding: 4px 6px; }
.t.centro td, .t.centro th { text-align: center; }
.t tr.tot td { font-weight: bold; background: #DFF3FA; }
.t tr.hl td { background: #DFF3FA; font-weight: bold; }
.t tr.hl2 td { background: #EEF6FB; }
.bar { height: 9px; border-radius: 4px; }
.bar.pos { background: #2E86C1; } .bar.neg { background: #C0392B; }
.pasos { margin: 0 0 8px 18px; padding: 0; } .pasos li { margin-bottom: 4px; line-height: 1.35; }
.formula { background: #fff; border-left: 0; border-radius: 6px; padding: 7px 10px; margin: 6px 0; font-family: "DejaVu Sans Mono", monospace; font-size: 13.5px; box-shadow: 0 0 0 1px #C9D6DF inset; }
.caja { background: #DFF3FA; border-radius: 8px; padding: 9px 12px; margin-top: 8px; line-height: 1.4; }
.caja.oscura { background: #071D36; color: #fff; }
.nota { color: #5B7083; font-size: 13px; line-height: 1.35; }
.portada .nota { color: #C9D6DF; }
.pie { position: absolute; bottom: 6mm; left: 15mm; font-size: 9px; color: #5B7083; letter-spacing: 1px; }
.portada .pie { color: #65C7E8; }
.flujo { display: flex; align-items: stretch; gap: 8px; margin-top: 30px; }
.etapa { flex: 1; background: #0F3256; border-radius: 10px; padding: 16px; font-size: 15px; line-height: 1.45; }
.etapa b { color: #65C7E8; font-size: 16px; }
.flecha { color: #65C7E8; font-size: 26px; align-self: center; }
.termo { margin: 8px 0; }
.escala, .leyenda { display: flex; justify-content: space-between; font-size: 12px; color: #5B7083; }
.riel { position: relative; height: 16px; border-radius: 8px; background: linear-gradient(90deg, #E8B4AE 0%, #F3E6B5 50%, #B9DDF0 100%); margin: 4px 0; }
.mitad { position: absolute; left: 50%; top: -4px; bottom: -4px; border-left: 2px dashed #071D36; }
.marca { position: absolute; top: -6px; width: 4px; height: 28px; background: #071D36; border-radius: 2px; }
.globo { position: absolute; top: -26px; left: -30px; background: #071D36; color: #fff; padding: 2px 8px; border-radius: 6px; font-size: 11px; font-weight: bold; white-space: nowrap; }
.chips { display: flex; flex-wrap: wrap; gap: 6px; }
.chips span { background: #fff; border: 1px solid #C9D6DF; border-radius: 14px; padding: 5px 11px; font-size: 13.5px; }
.chips span.v { background: #DFF3FA; border-color: #2E86C1; } .chips span.r { background: #FBE3E0; border-color: #C0392B; }
.hbars { margin: 6px 0 10px; }
.hb { display: flex; align-items: center; margin: 6px 0; }
.hb .lab { width: 42%; font-size: 14px; }
.hbar { height: 30px; background: #9FB3C2; color: #fff; font-weight: bold; text-align: right; padding: 5px 8px; border-radius: 4px; }
.hbar.yo { background: #2E86C1; } .hbar.gris { background: #9FB3C2; }
.ok { color: #1E7E34; font-weight: bold; } .mal { color: #C0392B; font-weight: bold; }
.foda { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
.q { border-radius: 8px; padding: 12px; line-height: 1.6; font-size: 15px; }
.q.fo { background: #DFF3FA; } .q.do { background: #fff; } .q.fa { background: #fff; } .q.da { background: #DFF3FA; }
.mie { width: 92%; margin: 0 auto; }
.ejx { display: grid; grid-template-columns: repeat(3, 1fr); text-align: center; font-size: 11px; color: #5B7083; margin-bottom: 4px; }
.mgrid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 5px; }
.c { height: 80px; border-radius: 6px; display: flex; align-items: center; justify-content: center; flex-direction: column; color: #fff; font-weight: bold; font-size: 18px; }
.c.g { background: #2E86C1; } .c.y { background: #5B7083; } .c.r { background: #0F3256; } .c.yo { background: #65C7E8; color: #071D36; font-size: 22px; box-shadow: 0 0 0 3px #071D36; }
.obj { background: #fff; border-radius: 8px; padding: 10px 12px; margin-bottom: 10px; }
.on { font-weight: bold; color: #2E86C1; font-size: 14px; margin-bottom: 6px; }
.tl { display: flex; align-items: center; }
.hito { flex: 1; text-align: center; background: #F4F9FC; border-radius: 6px; padding: 5px; }
.hito small { display: block; color: #5B7083; font-size: 10px; } .hito b { font-size: 20px; }
.hito.meta { background: #071D36; color: #fff; } .hito.meta small { color: #65C7E8; }
.ar { padding: 0 8px; color: #2E86C1; font-size: 18px; }
td.alta { background: #65C7E8; } td.media { background: #E6EDF2; } td.baja { background: #fff; } td.na { color: #9FB3C2; }
.regla { display: flex; justify-content: space-between; align-items: center; background: #fff; border-radius: 8px; padding: 12px 20px; margin: 8px 0; }
.pt { text-align: center; } .pt b { font-size: 24px; display: block; } .pt small { color: #5B7083; font-size: 10.5px; }
.pt.alerta b { color: #C0392B; font-size: 30px; }
.oro { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; margin-top: 6px; }
.oro div { background: #fff; border-radius: 8px; padding: 18px; text-align: center; }
.oro b { display: block; font-size: 30px; color: #071D36; } .oro small { color: #2E86C1; font-size: 14px; font-weight: bold; }
'''

html = f'<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Guía visual MatLab Perú</title><style>{CSS}</style></head><body>{"".join(P)}</body></html>'
open(os.path.join(AQUI, 'guia_visual.html'), 'w', encoding='utf-8').write(html)
print('ok', len(P), 'páginas')
