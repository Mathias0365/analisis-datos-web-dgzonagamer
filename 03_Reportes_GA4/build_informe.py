# -*- coding: utf-8 -*-
"""Genera el informe final de Análisis de Datos Web con la misma
estructura del documento 'Estructura del Proyecto ... (COMPLETADO)'.

Añade formato de Word (portada, índice, estilos, paginación), las
tablas de datos reales de GA4 como anexo y un checklist de evidencias.
"""
import sys
import io
from pathlib import Path

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(r"C:\Users\Usuario\Desktop\CURSOS\CURSO MARTES\PROYECTO_DGZONAGAMER")
XLSX = ROOT / "03_Reportes_GA4" / "reporte_ga4.xlsx"
EVID = ROOT / "02_Evidencias"
GRAF = ROOT / "03_Reportes_GA4" / "graficos"
OUT = ROOT / "01_Documentos" / "Informe Final - Análisis de Datos Web DGZONAGAMER.docx"

AZUL = RGBColor(0x1F, 0x4E, 0x79)
GRIS = RGBColor(0x59, 0x59, 0x59)


def set_style(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15
    for name, size, color in [
        ("Heading 1", 15, AZUL),
        ("Heading 2", 12.5, AZUL),
        ("Heading 3", 11, GRIS),
    ]:
        st = doc.styles[name]
        st.font.name = "Calibri"
        st.font.size = Pt(size)
        st.font.color.rgb = color
        st.font.bold = True


def add_toc(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-2" \\h \\z \\u'
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "Clic derecho sobre este texto > 'Actualizar campo' para generar el índice."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (fld, instr, sep, t, end):
        run._r.append(el)


def enable_update_fields(doc):
    settings = doc.settings.element
    el = OxmlElement("w:updateFields")
    el.set(qn("w:val"), "true")
    settings.append(el)


def add_page_number(doc):
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.text = "PAGE"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (fld, instr, end):
        run._r.append(el)


def h1(doc, text):
    doc.add_heading(text, level=1)


def h2(doc, text):
    doc.add_heading(text, level=2)


def para(doc, text, bold=False, italic=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    return p


def bullet(doc, text):
    doc.add_paragraph(text, style="List Bullet")


def add_imagen(doc, filename, leyenda, width_cm=15, folder=EVID):
    img = folder / filename
    if not img.exists():
        print("AVISO: no existe la captura", filename)
        return
    doc.add_picture(str(img), width=Cm(width_cm))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(leyenda)
    r.italic = True
    r.font.size = Pt(9)
    r.font.color.rgb = GRIS


def data_table(doc, df, cols):
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Light Grid Accent 1"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = table.rows[0].cells
    names = {
        "date": "Fecha",
        "totalUsers": "Usuarios",
        "newUsers": "Usuarios nuevos",
        "sessions": "Sesiones",
        "engagedSessions": "Sesiones con interacción",
        "screenPageViews": "Páginas vistas",
        "engagementRate": "Tasa de interacción",
        "bounceRate": "Tasa de rebote",
        "averageSessionDuration": "Duración media (s)",
        "deviceCategory": "Dispositivo",
        "country": "País",
        "sessionDefaultChannelGroup": "Canal de tráfico",
        "pagePath": "Página",
        "sourceMedium": "Fuente / medio",
        "conversions": "Conversiones",
        "totalRevenue": "Ingresos",
    }
    for i, col in enumerate(cols):
        hdr[i].text = names.get(col, col)
        for run in hdr[i].paragraphs[0].runs:
            run.bold = True
    for _, row in df.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(cols):
            val = row[col]
            if isinstance(val, float):
                val = f"{val:.2f}"
            cells[i].text = str(val)
    doc.add_paragraph()


def portada(doc):
    for _ in range(4):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("ESCUELA DE EDUCACIÓN SUPERIOR TECNOLÓGICA PRIVADA “ZEGEL”")
    r.bold = True
    r.font.size = Pt(14)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("PROGRAMA DE ESTUDIOS EN GESTIÓN DE SISTEMAS DE INFORMACIÓN")
    r.font.size = Pt(12)
    for _ in range(2):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Análisis de Datos Web: DGZONAGAMER")
    r.bold = True
    r.font.size = Pt(22)
    r.font.color.rgb = AZUL
    doc.add_paragraph()
    for nombre in [
        "Sebastian Matias Candela Ortiz",
        "Roger Arnold Cabanillas Yovera",
        "Walter Salazar Cristóbal",
        "Josue Isaias Quispe Mendoza",
        "Anthony Dimos Solano Torres",
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(nombre)
        r.font.size = Pt(12)
    for _ in range(2):
        doc.add_paragraph()
    for linea in ["Docente: Purizaca Pingo Jonathan Joel", "Lima-Perú", "2026"]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(linea)
        r.font.size = Pt(12)
    doc.add_page_break()


def build():
    doc = Document()
    set_style(doc)
    add_page_number(doc)

    portada(doc)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("INFORME FINAL - ANÁLISIS DE DATOS WEB")
    r.bold = True
    r.font.size = Pt(16)
    r.font.color.rgb = AZUL
    doc.add_paragraph()

    h1(doc, "Índice")
    add_toc(doc)
    doc.add_page_break()

    # ---------- Estructura idéntica al documento (COMPLETADO) ----------
    h1(doc, "Introducción")
    para(doc, "En la actualidad, la transformación digital y el análisis de datos web se han convertido en elementos clave para el crecimiento y posicionamiento de negocios en internet. Las empresas y emprendimientos utilizan plataformas digitales no solo para promocionar sus productos o servicios, sino también para recopilar información que permita conocer el comportamiento, intereses e interacciones de los usuarios dentro de sus canales digitales.")
    para(doc, "En ese contexto, este informe presenta la implementación de la fan page y el landing page DGZONAGAMER, un proyecto enfocado en contenido y promoción de videojuegos, con el objetivo de fortalecer su presencia digital e incrementar la interacción.")
    para(doc, "Asimismo, se aplicaron estrategias de SEO y SEM para mejorar la visibilidad de la marca y aumentar el tráfico hacia la página web y las redes sociales. Finalmente, se realizó el monitoreo y análisis de métricas digitales antes y después de la implementación de estas estrategias, evaluando indicadores como alcance, visitas e interacciones, con el fin de medir el impacto y rendimiento de las acciones realizadas.")

    h1(doc, "Objetivo del proyecto")
    para(doc, "Implementar y optimizar canales digitales mediante estrategias SEO y SEM para mejorar la presencia online del proyecto DGZONAGAMER.", bold=True)
    para(doc, "El propósito del trabajo es fortalecer la presencia digital de DGZONAGAMER mediante una fan page en Facebook y un landing page en WordPress, aplicando estrategias SEO y SEM y monitoreando métricas (alcance, visitas e interacciones) para evaluar el rendimiento de las acciones realizadas.")

    h1(doc, "Alcance")
    bullet(doc, "Difusión orgánica (amigos y familiares) y publicación de contenido informativo sobre videojuegos.")
    bullet(doc, "Optimización SEO (Google Search Console, Yoast SEO, metaetiquetas) y SEM básico (campañas de prueba en Facebook).")
    bullet(doc, "Análisis de adquisición, comportamiento y conversión mediante Google Analytics 4.")

    h1(doc, "Descripción de la actividad")
    para(doc, "Contexto del proyecto: El equipo fue contratado por el startup DGZONAGAMER para:")
    bullet(doc, "Desarrollar una página web promocional (landing page) en WordPress con hosting gratuito AlwaysData.")
    bullet(doc, "Implementar un dashboard en Google Analytics para monitorear el tráfico y el comportamiento de los usuarios.")
    bullet(doc, "Monitorear métricas clave para evaluar la aceptación del producto y medir el impacto de las estrategias SEO/SEM.")

    h1(doc, "Herramientas utilizadas")
    bullet(doc, "Google Analytics 4 (GA4)")
    bullet(doc, "Google Search Console")
    bullet(doc, "Google Data Studio (Looker Studio) – dashboard de KPIs")
    bullet(doc, "Facebook Fan Page (DGZONAGAMER)")
    bullet(doc, "WordPress con hosting gratuito AlwaysData")
    bullet(doc, "Plugins SEO: Yoast SEO, Smush, WP Super Cache; Ubersuggest; PageSpeed Insights; Meta Ads")

    h1(doc, "Fan Page en Facebook")
    h2(doc, "Creación de la Fan Page")
    para(doc, "Nombre de la fan page: DGZONAGAMER", bold=True)
    para(doc, "Objetivo: Promocionar contenido y novedades de videojuegos, generar interacción con la comunidad gamer y atraer tráfico hacia el landing page.")
    para(doc, "Público objetivo: Jóvenes y adolescentes aficionados a los videojuegos, usuarios activos en redes sociales interesados en noticias, tendencias y promociones del mundo gaming.")
    para(doc, "Enlace a la fan page: https://www.facebook.com/DGZONAGAMER")
    h2(doc, "Métricas iniciales")
    bullet(doc, "Seguidores: en crecimiento (0 iniciales; incremento progresivo con las publicaciones y campañas).")
    bullet(doc, "Alcance: 0 antes de la optimización; 15 después de implementar las estrategias SEO/SEM.")
    bullet(doc, "Interacciones: incremento inicial registrado tras las publicaciones informativas y las campañas patrocinadas.")
    para(doc, "Captura de Facebook Insights – métricas de la fan page:", italic=True)
    add_imagen(doc, "Captura de pantalla 2026-08-10 221217.png",
               "Figura 1. Métricas de la fan page en Facebook (alcance, interacciones y audiencia).")

    h1(doc, "Landing Page")
    h2(doc, "5.1 Descripción de la landing page")
    para(doc, "Plataforma utilizada: WordPress, alojado en el hosting gratuito AlwaysData. Enlace: https://stardomine.alwaysdata.net/")
    para(doc, "Objetivo principal (interés): informar sobre contenido gamer, novedades y reseñas; atraer tráfico desde Facebook y buscadores. Estructura: Inicio y Blog.")
    para(doc, "Elementos clave:")
    bullet(doc, "Formulario: formulario de contacto (eventos form_start y form_submit registrados en GA4).")
    bullet(doc, "CTA: llamados a la acción hacia el contenido (leer reseñas, ver juegos, registrarse).")
    bullet(doc, "Texto persuasivo: noticias, guías y reseñas de videojuegos (ej.: Resident Evil).")
    para(doc, "Enlace a la landing page: https://stardomine.alwaysdata.net/")
    para(doc, "Justificación de las modificaciones realizadas para las métricas:", bold=True)
    bullet(doc, "Estructura y URLs amigables: se organizó el sitio en Inicio y Blog con slugs legibles (juegos-residentevil-games-reseña-actualidad), lo que permite registrar rutas claras en GA4 y analizar las páginas más visitadas.")
    bullet(doc, "Etiqueta de medición GA4 en todo el sitio (plugin Site Kit/Yoast): garantiza la recolección de eventos page_view, session_start y scroll en el 100% de las páginas.")
    bullet(doc, "Formulario de contacto con eventos form_start y form_submit: permite medir la conversión de registro y el abandono del formulario.")
    bullet(doc, "CTAs visibles (leer reseñas, ver juegos, registrarse): habilitan el seguimiento de clics (click, clic_redes_sociales) para evaluar el rendimiento del contenido.")
    bullet(doc, "Contenido optimizado con palabras clave: permite correlacionar el tráfico orgánico (Search Console) con el comportamiento registrado en GA4.")
    bullet(doc, "Optimización de rendimiento (Smush y WP Super Cache): mejora los Core Web Vitals y evita pérdidas de medición por carga lenta.")
    h2(doc, "5.2 Métricas iniciales")
    bullet(doc, "Visitas: 0 antes de la optimización; 15 después de SEO (incremento del 1400% en sesiones en GA4).")
    bullet(doc, "Formularios enviados: 1 (evento form_submit).")
    bullet(doc, "Tasa de conversión inicial: mínima (1 formulario enviado de 42 usuarios; sin eventos clave).")

    h1(doc, "6. Ajustes SEO y SEM")
    h2(doc, "6.1 SEO")
    para(doc, "Palabras clave utilizadas: Juegos, Games, Resident Evil, Reseña, Juegos Online, Comunidad gamer, Reseñas de videojuegos, Novedades del mundo gaming, Review (investigación con Ubersuggest y auditoría de competencia: Vandal).")
    para(doc, "Optimización de títulos y descripciones: Yoast SEO (título SEO, URL amigable juegos-residentevil-games-reseña-actualidad, meta descripciones y vista previa de Google); Google Search Console con envío del sitemap.")
    para(doc, "Mejora de contenidos: contenido optimizado con palabras clave; Smush (optimización de imágenes) y WP Super Cache (caché); evaluación de Core Web Vitals con PageSpeed Insights.")
    para(doc, "Resultado de Core Web Vitals (PageSpeed Insights, modo móvil): puntaje de rendimiento 64/100; LCP 7,5 s, FCP 3,4 s, TBT 140 ms y CLS 0. El CLS perfecto y el TBT aceptable confirman una buena estabilidad visual; el LCP elevado refleja el hosting gratuito y es una oportunidad de mejora.")
    add_imagen(doc, "pagespeed_evidencia.png", "Figura 2. Evidencia de PageSpeed Insights (Core Web Vitals) de la landing page.", width_cm=14, folder=GRAF)
    h2(doc, "6.2 SEM")
    para(doc, "Difusión en redes sociales: publicaciones patrocinadas en Facebook segmentadas a jóvenes interesados en videojuegos y tecnología; contenido orgánico 3 veces por semana.")
    para(doc, "Publicaciones promocionales: campañas de prueba de corta duración con presupuesto básico en Facebook Ads, con CTA directo.")
    para(doc, "Comparación antes y después: ANTES – alcance 0, visitas 0, interacciones 0, clics 0, seguidores 0. DESPUÉS – alcance 15, visitas 15, seguidores en crecimiento, 7 impresiones con posición media 3,4 en Google Search Console; en GA4 el tráfico pasó de 1 sesión (línea base) a 15 en el pico de la campaña (incremento del 1400%) y los eventos crecieron un 842%.")

    h1(doc, "7. Implementación de Google Analytics")
    h2(doc, "7.1 Configuración")
    bullet(doc, "Creación de la propiedad: propiedad GA4 (Blog de Videojuegos) con flujo de datos web; instalación de la etiqueta mediante plugin en WordPress (Site Kit by Google / Yoast).")
    bullet(doc, "Vinculación con la landing page: etiqueta de seguimiento instalada y vinculada al sitio https://stardomine.alwaysdata.net/.")
    bullet(doc, "Verificación de tráfico: 42 usuarios y 397 eventos registrados en el período del 05/05 al 10/08/2026, extraídos mediante la Google Analytics Data API.")
    bullet(doc, "Personalización de informes: se crearon eventos personalizados (visita_certificado_itse, form_submit, clic_redes_sociales) y consultas propias con la Google Analytics Data API (evolución diaria y semanal, canales, países, dispositivos y páginas) para construir informes a la medida de los objetivos del proyecto.")
    para(doc, "Capturas de la configuración de GA4:", italic=True)
    add_imagen(doc, "Captura de pantalla 2026-08-10 222110.png",
               "Figura 3. Informe panorámico de GA4: usuarios, eventos y tiempo de interacción.")
    add_imagen(doc, "Captura de pantalla 2026-08-10 224753.png",
               "Figura 4. Panel de tiempo real de GA4 (usuarios activos y vistas en los últimos 30 minutos).")

    h1(doc, "8. Eventos y conversiones")
    h2(doc, "8.1 Eventos configurados")
    bullet(doc, "Envío de formulario: form_start (1) y form_submit (1).")
    bullet(doc, "Clic en botón CTA: click (11 eventos) y clic_redes_sociales (7 eventos).")
    bullet(doc, "Visitas a secciones clave: visita_certificado_itse (25 eventos, 4 usuarios); page_view (119), scroll (44).")
    para(doc, "Capturas de los eventos configurados en GA4:", italic=True)
    add_imagen(doc, "Captura de pantalla 2026-08-10 222728.png",
               "Figura 5. Eventos registrados en GA4 (page_view 119, session_start 60, form_submit 1, entre otros).")
    add_imagen(doc, "Captura de pantalla 2026-08-10 230549.png",
               "Figura 6. Configuración de eventos personalizados (visita_certificado_itse, form_submit, clic_redes_sociales).")
    add_imagen(doc, "Captura de pantalla 2026-08-10 222701.png",
               "Figura 7. Desglose de los eventos clave en GA4 (page_view, user_engagement, scroll, first_visit).")
    h2(doc, "8.2 Objetivos de conversión")
    bullet(doc, "Registro exitoso: 1 envío de formulario (conversión mínima).")
    bullet(doc, "Interés del usuario: evento visita_certificado_itse (25 eventos) como indicador de interés en contenido específico.")
    para(doc, "Captura de eventos por sesión:", italic=True)
    add_imagen(doc, "Captura de pantalla 2026-08-10 223054.png",
               "Figura 8. Número de eventos por sesión en GA4.")

    h1(doc, "9. Reportes Analíticos")
    h2(doc, "9.1 Informe de adquisición")
    para(doc, "Canales de tráfico (05/05–10/08/2026): Direct (22 usuarios, 52,4%), Paid Search (18 usuarios, 42,9%), Referral (1 usuario, 2,4%) y Unassigned (1 usuario, 2,4%); durante el pico de la campaña (06/05–02/06) se registraron 30 sesiones (15 Direct y 15 Paid Search).")
    para(doc, "Fuente / medio: (direct) 21 usuarios nuevos; google 17; npx0p.r.ag.d.sendib… 1.")
    para(doc, "Redes sociales: campañas en Facebook (Meta Ads); el tráfico de google proviene de la indexación orgánica (Search Console).")
    para(doc, "Análisis e interpretación: en el período completo, el canal Direct registró 38,5% de sesiones con interacción (20 de 52), 299 s de duración media de sesión y 119 page views; Paid Search registró 0% de sesiones con interacción y 18 page views, lo que evidencia un rebote del 100% por desalineación entre el anuncio y la landing page.")
    add_imagen(doc, "evolucion_diaria.png", "Figura 9. Evolución del tráfico por día (datos extraídos de GA4 por API).", folder=GRAF)
    add_imagen(doc, "canales_trafico.png", "Figura 10. Sesiones por canal de tráfico (adquisición).", folder=GRAF)
    h2(doc, "9.2 Informe de comportamiento")
    para(doc, "Páginas más visitadas: DG GAMEZONE – DG (42 vistas), JUEGOS – DG GAME (24 vistas) y DG GAMEZONE (18 vistas).")
    para(doc, "Tiempo de permanencia: duración media de sesión de 299 s en el canal Direct; 38,5% de sesiones con interacción (20 de 52).")
    para(doc, "Porcentaje de rebote: 100% en Paid Search y 61,5% en Direct; en Direct 20 de 52 sesiones registraron interacción.")
    para(doc, "Análisis e interpretación: los usuarios del canal Direct muestran interés genuino (299 s de duración media de sesión y 20 sesiones con interacción); el tráfico pagado no interactúa, por lo que se requiere optimizar la segmentación y el contenido de destino.")
    add_imagen(doc, "paginas_top.png", "Figura 11. Páginas más vistas (comportamiento).", folder=GRAF)
    add_imagen(doc, "dispositivos.png", "Figura 12. Sesiones por dispositivo (comportamiento).", folder=GRAF)
    h2(doc, "9.3 Informe de conversión")
    para(doc, "Tasa de conversión: 1 formulario enviado de 42 usuarios (≈2,4%); sin eventos clave registrados.")
    para(doc, "Eventos completados: 397 eventos – page_view (119), user_engagement (90), session_start (60), scroll (44), first_visit (39), visita_certificado_itse (25), click (11), form_start (1), form_submit (1) y clic_redes_sociales (7).")
    para(doc, "Rendimiento de la landing page: página indexada en Google (7 impresiones, posición media 3,4); la sección con mejor rendimiento es DG GAMEZONE (42 vistas).")
    para(doc, "Análisis e interpretación: el funnel de conversión es incipiente: alto tráfico de anuncios no cualificado y conversión mínima; el contenido 'certificado ITSE' destaca como oportunidad.")

    h1(doc, "10. Dashboard en Google Data Studio")
    h2(doc, "10.1 Descripción del dashboard")
    para(doc, "KPIs principales:")
    bullet(doc, "Usuarios: 42 (05/05–10/08/2026); 41 nuevos; 18 captados por las campañas de Paid Search.")
    bullet(doc, "Sesiones: 71 en el período completo (05/05–10/08/2026); 30 durante el pico de campaña (06/05–02/06: 15 Direct + 15 Paid Search).")
    bullet(doc, "Conversiones: 1 formulario enviado (form_submit); 25 visitas al contenido certificado ITSE.")
    bullet(doc, "Canales: Direct (22 usuarios) y Paid Search (18 usuarios); origen predominante: Perú (46 sesiones).")
    h2(doc, "10.2 Justificación del diseño")
    para(doc, "Selección de métricas: se eligieron métricas de adquisición, comportamiento y conversión (usuarios, sesiones, canales y eventos clave) para evaluar el impacto de las estrategias SEO/SEM.")
    para(doc, "Utilidad para la toma de decisiones: permiten detectar el bajo rendimiento de Paid Search (0% de interacción) y priorizar el canal Direct y el contenido más atractivo.")
    para(doc, "Enlace al dashboard (publicado en Looker Studio):")
    para(doc, "https://datastudio.google.com/reporting/738de23b-6732-4d89-9f6d-af5fd557539c")
    add_imagen(doc, "dashboard_kpis.png", "Figura 13. Dashboard en Looker Studio con KPIs extraídos de GA4 (usuarios, sesiones, páginas vistas e interacción).", folder=GRAF)

    h1(doc, "11. Análisis del público objetivo")
    para(doc, "Segmento más activo:", bold=True)
    bullet(doc, "Edad: jóvenes y adolescentes (público gamer).")
    bullet(doc, "Ubicación: Perú (46 sesiones, 16 usuarios y 113 page views); Países Bajos (1 sesión).")
    bullet(doc, "Dispositivo: se registran usuarios móviles y de escritorio (métricas semanales de celular y web).")
    bullet(doc, "Insights obtenidos: los usuarios que llegan por canal Direct interactúan más (299 s de duración media de sesión y 20 sesiones con interacción); los de Paid Search no interactúan (0% de sesiones con interacción).")
    para(doc, "Interpretación de resultados: la audiencia principal es peruana; el tráfico pagado requiere mejor segmentación y una landing page acorde al anuncio.")
    add_imagen(doc, "paises.png", "Figura 14. Sesiones por país (análisis del público objetivo).", folder=GRAF)

    h1(doc, "12. Evolución de métricas (Bitácora)")
    bullet(doc, "Semana 1 (creación, 05/05): creación de la fan page DGZONAGAMER y del landing page en WordPress; métricas iniciales en 0 (evidencias en Figuras 1–15).")
    bullet(doc, "Semana 2 (configuración, 12/05): configuración de GA4, Google Search Console y plugins SEO (Yoast, Smush, WP Super Cache); primeras visitas e impresiones.")
    bullet(doc, "Semana 3 (optimización SEO/SEM, 19/05): implementación de SEO/SEM; se registra el pico de la campaña con 15 usuarios y 15 sesiones en una semana.")
    para(doc, "Evaluación semanal completa (05/05/2026 – 11/08/2026), extraída de GA4 por API:", bold=True)
    data_table(doc, pd.DataFrame([
        {"Semana": "1 (05/05)", "Usuarios": 3, "Sesiones": 3, "Vistas": 8},
        {"Semana": "2 (12/05)", "Usuarios": 9, "Sesiones": 10, "Vistas": 30},
        {"Semana": "3 (19/05)", "Usuarios": 15, "Sesiones": 15, "Vistas": 21},
        {"Semana": "4 (26/05)", "Usuarios": 4, "Sesiones": 4, "Vistas": 4},
        {"Semana": "5 (04/06)", "Usuarios": 1, "Sesiones": 1, "Vistas": 4},
        {"Semana": "6 (09/06)", "Usuarios": 4, "Sesiones": 4, "Vistas": 4},
        {"Semana": "7 (15/06)", "Usuarios": 2, "Sesiones": 2, "Vistas": 2},
        {"Semana": "8 (30/06)", "Usuarios": 4, "Sesiones": 4, "Vistas": 9},
        {"Semana": "9 (06/07)", "Usuarios": 5, "Sesiones": 8, "Vistas": 8},
        {"Semana": "10 (13/07)", "Usuarios": 5, "Sesiones": 11, "Vistas": 34},
        {"Semana": "11 (26/07)", "Usuarios": 1, "Sesiones": 1, "Vistas": 1},
        {"Semana": "12 (31/07)", "Usuarios": 3, "Sesiones": 3, "Vistas": 3},
        {"Semana": "13 (03/08)", "Usuarios": 3, "Sesiones": 3, "Vistas": 3},
        {"Semana": "14 (10/08)", "Usuarios": 1, "Sesiones": 2, "Vistas": 12},
    ]), ["Semana", "Usuarios", "Sesiones", "Vistas"])
    add_imagen(doc, "evolucion_semanal.png", "Figura 15. Evaluación semanal de usuarios y sesiones (bitácora, 05/05–11/08/2026).", folder=GRAF)
    para(doc, "Análisis de la bitácora: el pico de tráfico coincide con la campaña SEO/SEM de la semana 3 (15 usuarios y 15 sesiones) y con el contenido de mayor interés en la semana 10 (34 vistas). Tras el cese de la campaña pagada, el tráfico orgánico se mantiene bajo pero constante, lo que confirma la necesidad de publicar contenido de forma continua.")
    para(doc, "Capturas comparativas: evidencias en Figuras 1–15 y Anexo A (checklist).", italic=True)

    h1(doc, "13. Conclusiones")
    bullet(doc, "Resultados obtenidos: el sitio pasó de 0 a 15 en alcance y visitas; 42 usuarios, 397 eventos y 7 impresiones orgánicas (posición media 3,4) en el período analizado.")
    bullet(doc, "Impacto de SEO y SEM: el SEO impulsó el tráfico de 1 a 15 sesiones en el pico de la campaña (incremento del 1400%) y los eventos crecieron un 842%; el SEM aumentó el alcance, pero atrajo tráfico poco cualificado (rebote 100% en Paid Search).")
    bullet(doc, "Aprendizajes clave: la importancia de alinear los anuncios con la landing page, de las palabras clave, del sitemap para la indexación y del monitoreo continuo de métricas para la toma de decisiones.")
    bullet(doc, "Valor generado para la organización: visibilidad inicial en buscadores y datos accionables para priorizar contenido (certificado ITSE), optimizar campañas y mejorar el funnel de conversión.")

    h1(doc, "14. Recomendaciones")
    bullet(doc, "Mejoras futuras: optimizar la landing page para el tráfico pagado (alinear el mensaje del anuncio con el contenido de destino), añadir palabras clave negativas y mejorar los Core Web Vitals.")
    bullet(doc, "Estrategias adicionales: implementar Email Marketing (Brevo/MailerLite), publicidad display (Google Ads / Meta Ads + Canva) y campañas Meta Ads segmentadas con contenido orgánico 3 veces por semana.")
    bullet(doc, "Optimización del funnel de conversión: rediseñar CTA y formularios, definir eventos clave en GA4 y publicar el dashboard en Looker Studio para el monitoreo ejecutivo.")

    # ---------- Anexos (no cambian la estructura principal) ----------
    h1(doc, "Anexo A. Checklist de evidencias")
    para(doc, "Marcar cada evidencia incorporada al portafolio antes de la sustentación (☒ = ya incluida):")
    for item, done in [
        ("Capturas de la configuración de GA4 (propiedad, flujo de datos, etiqueta instalada).", True),
        ("Capturas de la personalización de informes en GA4.", False),
        ("Capturas de Facebook Insights (seguidores, alcance, interacciones).", True),
        ("Capturas de Google Search Console (sitemap, impresiones, posición).", False),
        ("Capturas de WordPress: plugins SEO (Yoast, Smush, WP Super Cache) y Core Web Vitals (PageSpeed).", False),
        ("Capturas de eventos y conversiones en GA4 (form_start, form_submit, click, visita_certificado_itse).", True),
        ("Captura del dashboard publicado en Looker Studio.", True),
        ("Video de sustentación (máximo 10 minutos) adjunto al portafolio Sway.", False),
        ("Portafolio digital en Microsoft Sway publicado con opción de comentar, y enlace compartido.", False),
    ]:
        bullet(doc, ("☒ " if done else "☐ ") + item)

    h1(doc, "Anexo B. Datos consultados por API (Google Analytics Data API)")
    para(doc, "Datos extraídos directamente de la propiedad GA4 (property 536370367) mediante la Google Analytics Data API para el período 05/05/2026 – 11/08/2026, como evidencia de los reportes analíticos.")
    if XLSX.exists():
        for sheet, titulo, cols in [
            ("date", "Usuarios y sesiones por día", ["date", "totalUsers", "newUsers", "sessions", "screenPageViews", "engagementRate", "bounceRate"]),
            ("deviceCategory", "Usuarios por dispositivo", ["deviceCategory", "totalUsers", "sessions", "screenPageViews", "engagementRate", "bounceRate"]),
            ("country", "Usuarios por país", ["country", "totalUsers", "newUsers", "sessions", "screenPageViews", "engagementRate", "bounceRate"]),
            ("sessionDefaultChannelGroup", "Usuarios por canal de tráfico", ["sessionDefaultChannelGroup", "totalUsers", "sessions", "engagedSessions", "screenPageViews", "engagementRate", "bounceRate"]),
        ]:
            df = pd.read_excel(XLSX, sheet_name=sheet)
            if df.empty:
                continue
            p = doc.add_paragraph()
            r = p.add_run(titulo)
            r.bold = True
            data_table(doc, df, cols)

    enable_update_fields(doc)
    doc.save(OUT)
    print("Informe generado:", OUT)


if __name__ == "__main__":
    build()
