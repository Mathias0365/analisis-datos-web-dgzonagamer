# -*- coding: utf-8 -*-
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from PIL import Image

BASE = r'C:\Users\Usuario\Desktop\CURSOS\CURSO MARTES\PROYECTO_DGZONAGAMER'
GRAF = os.path.join(BASE, '03_Reportes_GA4', 'graficos')
IMG = os.path.join(BASE, '04_Presentacion', 'img')
OUT = os.path.join(BASE, '04_Presentacion', 'Exposicion_DGZONAGAMER_10min.pptx')

DARK   = RGBColor(0x0F, 0x1B, 0x2D)
ACCENT = RGBColor(0x00, 0xE5, 0xFF)
GREEN  = RGBColor(0x7C, 0xFF, 0x6B)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DIM    = RGBColor(0xB0, 0xC4, 0xDE)

SW, SH = Inches(13.333), Inches(7.5)
prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]

def bg(slide):
    r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    r.fill.solid(); r.fill.fore_color.rgb = DARK
    r.line.fill.background(); r.shadow.inherit = False

def txt(slide, l, t, w, h, text, size, color=WHITE, bold=False, align=PP_ALIGN.LEFT,
        font='Calibri', anchor=MSO_ANCHOR.TOP, space_after=6):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(space_after)
    run = p.add_run()
    run.text = text
    f = run.font
    f.size = Pt(size); f.bold = bold; f.color.rgb = color; f.name = font
    return tb

def bullets(slide, l, t, w, h, items, size=17, color=WHITE, space=8, line_spacing=1.08):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for it in items:
        if isinstance(it, tuple):
            text, lvl = it
        else:
            text, lvl = it, 0
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.line_spacing = line_spacing
        p.space_after = Pt(space)
        glyph = '\u25aa ' if lvl == 0 else '      \u2013 '
        r1 = p.add_run(); r1.text = glyph
        r1.font.size = Pt(size); r1.font.color.rgb = ACCENT if lvl == 0 else GREEN
        r1.font.bold = True; r1.font.name = 'Calibri'
        r2 = p.add_run(); r2.text = text
        r2.font.size = Pt(size); r2.font.color.rgb = color; r2.font.name = 'Calibri'
    return tb

def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text

def title_bar(slide, num, title, subtitle=None):
    txt(slide, Inches(0.55), Inches(0.35), Inches(12.2), Inches(0.55), title, 30, ACCENT, True)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(0.98), Inches(1.6), Inches(0.055))
    bar.fill.solid(); bar.fill.fore_color.rgb = GREEN
    bar.line.fill.background(); bar.shadow.inherit = False
    if subtitle:
        txt(slide, Inches(0.6), Inches(1.14), Inches(12.0), Inches(0.4), subtitle, 15, DIM, False)
    txt(slide, Inches(12.35), Inches(7.02), Inches(0.85), Inches(0.4), str(num), 13, DIM, False, PP_ALIGN.RIGHT)

def add_image_fit(slide, path, l, t, w, h):
    iw, ih = Image.open(path).size
    ar = iw / ih
    if w / h > ar:
        nw = h * ar; nh = h; nl = l + (w - nw) / 2; nt = t
    else:
        nh = w / ar; nl = l; nt = t + (h - nh) / 2; nw = w
    pic = slide.shapes.add_picture(path, Emu(int(nl)), Emu(int(nt)), Emu(int(nw)), Emu(int(nh)))
    pic.line.color.rgb = ACCENT
    pic.line.width = Pt(1.2)
    return pic

def add_overlay(slide, pct):
    ov = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SW, SH)
    ov.fill.solid(); ov.fill.fore_color.rgb = DARK
    ov.line.fill.background(); ov.shadow.inherit = False
    clr = ov.fill._xPr.find(qn('a:solidFill')).find(qn('a:srgbClr'))
    a = clr.makeelement(qn('a:alpha'), {'val': str(int(pct * 1000))})
    clr.append(a)
    return ov

MIEMBROS = ('Sebastian Matias Candela Ortiz', 'Roger Arnold Cabanillas Yovera',
            'Walter Salazar Cristobal', 'Josue Isaias Quispe Mendoza',
            'Anthony Dimos Solano Torres')
DOCENTE = 'Purizaca Pingo Jonathan Joel'
PERIODO = '05/05/2026 - 10/08/2026'
ENLACE = 'https://datastudio.google.com/reporting/738de23b-6732-4d89-9f6d-af5fd557539c'

# ---------------- Slide 1: Portada ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
pic = s.shapes.add_picture(os.path.join(IMG, 'controller_xbox.jpg'), Inches(0), Inches(0.8), width=Inches(13.333))
add_overlay(s, 72)
txt(s, Inches(1.0), Inches(1.45), Inches(11.3), Inches(0.5),
    'PROYECTO INTEGRADOR - CURSO ANALISIS DE DATOS WEB', 16, GREEN, True, PP_ALIGN.CENTER)
txt(s, Inches(0.8), Inches(2.2), Inches(11.7), Inches(1.2), 'ANALISIS DE DATOS WEB:', 42, WHITE, True, PP_ALIGN.CENTER)
txt(s, Inches(0.8), Inches(2.95), Inches(11.7), Inches(1.0), 'DGZONAGAMER', 56, ACCENT, True, PP_ALIGN.CENTER)
line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.17), Inches(3.95), Inches(3.0), Inches(0.06))
line.fill.solid(); line.fill.fore_color.rgb = GREEN; line.line.fill.background(); line.shadow.inherit = False
m = '\n'.join('   ' + x for x in MIEMBROS)
txt(s, Inches(1.0), Inches(4.2), Inches(11.3), Inches(1.6), m, 15, DIM, False, PP_ALIGN.CENTER, space_after=2)
txt(s, Inches(1.0), Inches(5.9), Inches(11.3), Inches(0.6),
    'Docente: %s   |   Lima - Peru - 2026' % DOCENTE, 14, WHITE, True, PP_ALIGN.CENTER)
notes(s, ('Buenos dias. Somos el equipo DGZONAGAMER. Hoy presentaremos nuestro proyecto integrador de Analisis '
          'de Datos Web: la creacion, optimizacion y monitoreo de la fan page y la landing page de una marca de '
          'videojuegos. En 10 minutos explicaremos que herramientas usamos, como aplicamos SEO y SEM, como '
          'configuramos Google Analytics 4, que resultados obtuvimos y que recomendaciones dejamos.'))

# ---------------- Slide 2: Contexto ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 2, 'Contexto del proyecto', 'Que se hizo y para que')
items = [
    'El startup DGZONAGAMER (contenido de videojuegos) nos contrato para fortalecer su presencia digital.',
    'Se desarrollo una landing page en WordPress (hosting alwaysdata) y una fan page en Facebook.',
    'Objetivo: incrementar la interaccion y medir el impacto antes y despues con Google Analytics 4.',
    'Periodo de monitoreo: %s.' % PERIODO,
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(4.5), items, 19, WHITE, 14)
add_image_fit(s, os.path.join(IMG, 'controller_nintendo.jpg'), Inches(8.1), Inches(2.0), Inches(4.4), Inches(4.2))
notes(s, ('DGZONAGAMER es un proyecto de contenido y promocion de videojuegos. Nuestro trabajo fue doble: por un '
          'lado construir los canales digitales, una fan page en Facebook y una landing page en WordPress con '
          'hosting gratuito alwaysdata; y por otro lado medir su rendimiento. El objetivo central fue fortalecer '
          'la presencia online y evaluar, con datos, que tan efectivas fueron las estrategias SEO y SEM aplicadas '
          'entre el 5 de mayo y el 10 de agosto de 2026.'))

# ---------------- Slide 3: Herramientas ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 3, 'Herramientas utilizadas', 'Stack tecnologico del proyecto')
items = [
    'WordPress + hosting alwaysdata: landing page.',
    'Google Analytics 4 (GA4): medicion de trafico y eventos.',
    'Google Search Console: impresiones y posicion (media 3,4).',
    'PageSpeed Insights: evaluacion de Core Web Vitals.',
    'Google Looker Studio: dashboard de monitoreo.',
    'Plugins SEO: Yoast, Smush y WP Super Cache.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(11.5), Inches(4.5), items, 19, WHITE, 14)
notes(s, ('Trabajamos con una cadena completa de herramientas. WordPress fue la base de la landing page. Google '
          'Analytics 4 registro usuarios, sesiones y eventos personalizados. Search Console mostro las '
          'impresiones organicas y una posicion media de 3,4. PageSpeed Insights evaluo el rendimiento en movil, '
          'y Looker Studio concentro todos los indicadores en un dashboard. Ademas usamos plugins de SEO como '
          'Yoast, Smush para optimizar imagenes y WP Super Cache para velocidad.'))

# ---------------- Slide 4: Fan page ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 4, 'Fan page y metricas iniciales', 'Punto de partida')
items = [
    'Creacion de la fan page DGZONAGAMER en Facebook.',
    'Metricas iniciales: 0 seguidores, 0 alcance, 0 interacciones.',
    'Tras SEO/SEM: alcance 15, visitas 15 y seguidores en crecimiento.',
    'Contenido informativo sobre videojuegos publicado de forma constante.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(3.6), items, 19, WHITE, 14)
add_image_fit(s, os.path.join(IMG, 'like_button.png'), Inches(8.1), Inches(2.2), Inches(4.4), Inches(3.6))
notes(s, ('El proyecto empezo desde cero: la fan page no tenia seguidores, alcance ni interacciones. Con las '
          'publicaciones informativas y las campanas de prueba logramos que el alcance pasara de 0 a 15 y que '
          'las visitas tambien llegaran a 15, con seguidores en crecimiento. Este punto de partida en cero fue '
          'clave porque nos permitio medir el impacto real de cada estrategia.'))

# ---------------- Slide 6: SEO y SEM ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 5, 'Ajustes SEO y SEM', 'Estrategias de posicionamiento y campanas')
items = [
    ('SEO: keywords gamer, Yoast, sitemap, indexacion.', 0),
    ('Core Web Vitals: 64/100; LCP 7,5s; FCP 3,4s; CLS 0.', 1),
    ('SEM: Meta Ads segmentadas a jovenes gamers, 3 publicaciones/semana.', 0),
    ('Antes -> Despues: sesiones +1400%, eventos +842%.', 1),
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(4.2), items, 18, WHITE, 10)
add_image_fit(s, os.path.join(GRAF, 'pagespeed_evidencia.png'), Inches(8.0), Inches(2.0), Inches(4.6), Inches(3.9))
notes(s, ('En SEO optimizamos titulos y descripciones con Yoast, trabajamos palabras clave gamer como "juegos" o '
          '"resident evil", generamos el sitemap y mejoramos la indexacion. PageSpeed mostro 64 de rendimiento, '
          'con CLS perfecto de 0 y TBT aceptable, aunque el LCP de 7,5 segundos es nuestra principal deuda. En '
          'SEM hicimos campanas de prueba en Facebook Ads segmentadas a jovenes interesados en videojuegos. El '
          'resultado: las sesiones crecieron 1400% y los eventos 842% respecto al inicio.'))

# ---------------- Slide 6: GA4 y eventos ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 6, 'Implementacion de GA4 y eventos', 'Medicion y conversion')
items = [
    'Propiedad GA4 "Blog de Videojuegos" vinculada a la landing via Site Kit / Yoast.',
    'Resultado: 42 usuarios, 71 sesiones y 397 eventos en el periodo.',
    'Eventos personalizados: visita_certificado_itse (25), form_submit (1), clic_redes_sociales (7).',
    'Conversion minima registrada: 1 formulario enviado.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(4.5), items, 19, WHITE, 14)
add_image_fit(s, os.path.join(IMG, 'ga_logo.png'), Inches(8.1), Inches(2.3), Inches(4.4), Inches(1.5))
notes(s, ('Creamos la propiedad GA4 "Blog de Videojuegos" e instalamos la etiqueta en la landing mediante los '
          'plugins Site Kit y Yoast. En el periodo registramos 42 usuarios, 71 sesiones y 397 eventos. '
          'Configuramos eventos personalizados como la visita al certificado ITSE con 25 eventos, el envio de '
          'formulario con un form_submit y los clics a redes sociales. Solo se registro una conversion, lo que '
          'muestra que el embudo todavia tiene margen de mejora.'))

# ---------------- Slide 8: Adquisicion ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 7, 'Reporte de adquisicion', 'Canales y fuente de trafico')
items = [
    'Direct 22 usuarios (52,4%) | Paid Search 18 (42,9%) | Referral y Unassigned 1 (2,4%).',
    'Fuente/medio: (direct) 21 usuarios nuevos y google 17.',
    'Pico de campana 06/05-02/06: 30 sesiones (15 Direct + 15 Paid).',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(3.6), items, 18, WHITE, 12)
add_image_fit(s, os.path.join(GRAF, 'canales_trafico.png'), Inches(8.0), Inches(2.0), Inches(4.6), Inches(3.9))
notes(s, ('El trafico llego por dos canales principales: Direct con 22 usuarios, el 52,4%, y Paid Search con 18 '
          'usuarios, el 42,9%. El pico de la campana, entre el 6 de mayo y el 2 de junio, concentro 30 sesiones: '
          '15 directas y 15 pagadas. El detalle por fuente/medio confirma 21 usuarios directos y 17 de Google. '
          'Aqui notamos un dato importante: el trafico pago fue casi la mitad, pero no se convirtio bien.'))

# ---------------- Slide 9: Comportamiento y conversion ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 8, 'Comportamiento y conversion', 'Interaccion, rebote y objetivos')
items = [
    'Paginas top: DG GAMEZONE (42), JUEGOS (24) e inicio (18).',
    'Direct: 299 s promedio, 38,5% sesiones con interaccion (20/52), rebote 61,5%.',
    'Paid Search: rebote 100% - trafico poco cualificado.',
    'Conversion: 1 form_submit y 25 visitas al contenido certificado ITSE.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(4.2), items, 18, WHITE, 12)
add_image_fit(s, os.path.join(GRAF, 'paginas_top.png'), Inches(8.0), Inches(2.0), Inches(4.6), Inches(3.9))
notes(s, ('En comportamiento, los usuarios Direct mostraron interes genuino: 299 segundos de duracion media de '
          'sesion, 20 de 52 sesiones con interaccion y rebote del 61,5%. Las paginas mas vistas fueron DG '
          'GAMEZONE con 42 visitas, JUEGOS con 24 y el inicio con 18. En cambio, el trafico de Paid Search '
          'reboto el 100%: no interactuo con el sitio. Esto evidencia que el mensaje del anuncio no coincidia '
          'con el contenido de destino.'))

# ---------------- Slide 10: Dashboard ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 9, 'Dashboard en Google Looker Studio', 'Publicado y disponible')
txt(s, Inches(0.9), Inches(1.7), Inches(11.5), Inches(0.6),
    'Dashboard publico "Dashboard DGZONAGAMER": usuarios, sesiones, paginas vistas e interaccion de GA4.',
    18, WHITE, False)
txt(s, Inches(0.9), Inches(2.25), Inches(11.5), Inches(0.5), ENLACE, 14, ACCENT, False)
add_image_fit(s, os.path.join(GRAF, 'dashboard_kpis.png'), Inches(2.4), Inches(3.0), Inches(8.5), Inches(4.0))
notes(s, ('El dashboard fue elaborado en Google Looker Studio y publicado de forma publica. Consolida los KPIs '
          'extraidos de GA4 por API: usuarios, sesiones, paginas vistas e interaccion, y permite filtrar por '
          'fecha y canal. Es nuestra herramienta de monitoreo ejecutivo y cumple el requisito de reporte '
          'analitico visual. La captura que se muestra corresponde al dashboard real publicado.'))

# ---------------- Slide 11: Publico y bitacora ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 10, 'Publico objetivo y bitacora', 'Quien visito y como evoluciono')
items = [
    'Peru: 46 sesiones, 16 usuarios y 113 page views.',
    'Paises Bajos: 1 sesion.',
    'Bitacora: pico en la semana 3 (15 usuarios / 15 sesiones).',
    '7 impresiones organicas con posicion media 3,4.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(3.6), items, 18, WHITE, 12)
add_image_fit(s, os.path.join(GRAF, 'paises.png'), Inches(8.0), Inches(2.0), Inches(4.6), Inches(3.9))
notes(s, ('El publico principal fue peruano: 46 sesiones, 16 usuarios y 113 page views; hubo una sesion de '
          'Paises Bajos. En la bitacora semanal, el pico se registro en la semana 3 de la campana, con 15 '
          'usuarios y 15 sesiones. A nivel organico, Search Console registro 7 impresiones con posicion media '
          '3,4: el contenido ya aparece, aunque con poco volumen.'))

# ---------------- Slide 11: Conclusiones ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 11, 'Conclusiones', 'Que aprendimos con los datos')
items = [
    'El sitio paso de 0 a 15 en alcance y visitas; 42 usuarios y 397 eventos.',
    'El SEO impulso las sesiones +1400% y los eventos +842%; el SEM atrajo trafico poco cualificado (rebote 100%).',
    'Aprendizajes: alinear anuncios con la landing, trabajar keywords, sitemap y monitoreo continuo.',
    'Valor: visibilidad inicial y datos accionables para priorizar contenido y mejorar el funnel.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(6.9), Inches(4.5), items, 18, WHITE, 13)
add_image_fit(s, os.path.join(GRAF, 'evolucion_semanal.png'), Inches(8.1), Inches(2.2), Inches(4.4), Inches(4.0))
notes(s, ('En conclusion, el proyecto demostro que con estrategias basicas de SEO el sitio paso de cero a tener '
          'alcance y visitas, acumulando 42 usuarios y 397 eventos. El SEO fue el motor del crecimiento, con '
          'sesiones y eventos multiplicados; el SEM amplio el alcance pero trajo trafico que reboto al 100%, por '
          'eso debe corregirse la segmentacion. Los aprendizajes principales fueron alinear el anuncio con la '
          'landing y monitorear las metricas de forma continua.'))

# ---------------- Slide 13: Recomendaciones ----------------
s = prs.slides.add_slide(BLANK)
bg(s)
title_bar(s, 12, 'Recomendaciones', 'Siguientes pasos')
items = [
    'Optimizar la landing para el trafico pagado y anadir palabras clave negativas.',
    'Implementar Email Marketing (Brevo/MailerLite) y publicidad display.',
    'Redisenar CTA y formularios, definir eventos clave y mejorar los Core Web Vitals.',
    'Mantener el sitemap y dar seguimiento a la posicion media (3,4) para sostener el crecimiento.',
]
bullets(s, Inches(0.9), Inches(1.7), Inches(11.5), Inches(4.0), items, 18, WHITE, 13)
txt(s, Inches(0.9), Inches(6.0), Inches(11.5), Inches(0.6), 'Gracias por su atencion - Preguntas',
    22, GREEN, True, PP_ALIGN.CENTER)
notes(s, ('Para cerrar, recomendamos cuatro acciones: alinear la landing page con el mensaje de los anuncios y '
          'agregar palabras clave negativas; implementar Email Marketing con Brevo o MailerLite y publicidad '
          'display; redisenar los CTA y formularios, definir eventos clave en GA4 y mejorar los Core Web Vitals; '
          'y dar continuidad al sitemap y a la posicion media de 3,4 para sostener el crecimiento. Muchas '
          'gracias, quedamos atentos a sus preguntas.'))

prs.save(OUT)
print('PPT generado:', OUT)
print('Diapositivas:', len(prs.slides._sldIdLst))
