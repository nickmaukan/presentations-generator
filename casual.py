#!/usr/bin/env python3
"""VERSION CASUAL - Balance profesional/relajado, moderno"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

C = {
    'primary': RGBColor(0, 150, 199),
    'secondary': RGBColor(0, 199, 130),
    'accent': RGBColor(255, 152, 0),
    'dark': RGBColor(33, 37, 41),
    'white': RGBColor(255, 255, 255),
    'light': RGBColor(245, 248, 250),
    'g1': RGBColor(52, 152, 219),
    'g2': RGBColor(46, 204, 113),
}

def bg(slide, color): 
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def header(slide, title, subtitle=""):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    
    t = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    if subtitle:
        s = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(12), Inches(0.5))
        tf = s.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(18)
        p.font.color.rgb = RGBColor(200, 230, 255)

def box(slide, left, top, w, h, color, text, size=14):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    tf = s.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = True
    p.font.color.rgb = C['white']
    p.alignment = PP_ALIGN.CENTER

def stat_box(slide, left, top, w, h, num, label):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = C['primary']
    s.line.fill.background()
    
    n = slide.shapes.add_textbox(left, top + Inches(0.3), w, Inches(h.inches * 0.5))
    tf = n.text_frame
    p = tf.paragraphs[0]
    p.text = num
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = C['white']
    p.alignment = PP_ALIGN.CENTER
    
    l = slide.shapes.add_textbox(left, top + Inches(h.inches * 0.6), w, Inches(h.inches * 0.3))
    tf = l.text_frame
    p = tf.paragraphs[0]
    p.text = label
    p.font.size = Pt(12)
    p.font.color.rgb = RGBColor(200, 230, 255)
    p.alignment = PP_ALIGN.CENTER

def table(slide, headers, rows, left, top, w, h):
    cols = len(headers)
    table = slide.shapes.add_table(len(rows)+1, cols, left, top, w, h).table
    
    for i, h_ in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h_
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['primary']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(12)
    
    for row_idx, row_data in enumerate(rows):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = str(cell_data)
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(11)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C['light']

def create_all_casual():
    base = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v/casual"
    os.makedirs(base, exist_ok=True)
    
    # =====================
    # 1. SISTEMA AI COMPANY
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Sistema AI Company", "Arquitectura Multi-Agente | OpenClaw v2026.3.13")
    
    stats = [("8", "Agentes"), ("200K", "Tokens"), ("MiniMax M2.7", "Modelo")]
    for i, (n, l) in enumerate(stats):
        stat_box(s, Inches(1 + i*4), Inches(2.8), Inches(3.5), Inches(2), n, l)
    
    # Info boxes
    infos = [("Gateway: localhost:18789",), ("Canal: Telegram",), ("8 Agentes configurados",)]
    for i, (info,) in enumerate(infos):
        t = s.shapes.add_textbox(Inches(1 + i*4), Inches(5.2), Inches(3.5), Inches(0.5))
        tf = t.text_frame
        p = tf.paragraphs[0]
        p.text = info
        p.font.size = Pt(14)
        p.font.color.rgb = C['dark']
        p.alignment = PP_ALIGN.CENTER
    
    # Slide 2: Agentes
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Red de Agentes", "Cada agente con rol específico")
    
    table(s, ["Agente", "Modelo", "Rol", "Workspace"],
          [["main", "MiniMax-M2.7", "Interface", "workspace"],
           ["ceo", "MiniMax-M2.7", "Strategic", "agents/ceo"],
           ["planner", "MiniMax-M2.7", "Planning", "agents/planner"],
           ["research", "MiniMax-M2.7", "Research", "agents/research"],
           ["dev", "Gemini Flash", "Development", "agents/dev"],
           ["landing", "Gemini Flash", "Marketing", "agents/landing"],
           ["reviewer", "MiniMax-M2.7", "Quality", "agents/reviewer"],
           ["trading", "MiniMax-M2.7", "Trading", "agents/trading"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(4.5))
    
    # Slide 3: Workflow
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Company Flow", "Workflow principal de ejecución")
    
    flow_box = s.shapes.add_textbox(Inches(0.5), Inches(2.3), Inches(12.3), Inches(0.8))
    tf = flow_box.text_frame
    p = tf.paragraphs[0]
    p.text = "CEO → Planner → Research → Dev/Landing/Trading → Reviewer → CEO → Memory"
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = C['primary']
    p.alignment = PP_ALIGN.CENTER
    
    steps = [
        ("1_INITIATE", "CEO interpreta request"),
        ("2_PLAN", "Planner descompone tareas"),
        ("3_RESEARCH", "Investigación previa"),
        ("4_EXECUTE", "Implementación"),
        ("5_REVIEW", "Validación"),
        ("6_ITERATE", "Correcciones"),
        ("7_FINALIZE", "Aprobación CEO"),
        ("8_MEMORY", "Actualiza MEMORY.md")
    ]
    
    for i, (num, desc) in enumerate(steps):
        row, col = i // 4, i % 4
        left = Inches(0.5 + col * 3.2)
        top = Inches(3.3 + row * 1.8)
        
        box(s, left, top, Inches(3), Inches(1.5), C['g1'] if i%2==0 else C['g2'], 
            f"{num}\n\n{desc}", 12)
    
    # Slide 4: Cron Jobs
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Tareas Programadas", "Jobs activos en el sistema")
    
    table(s, ["Job", "Schedule", "Estado", "Próxima"],
          [["BoletinInversionDiario", "9am L-V", "ACTIVO", "Lunes 9am"],
           ["Trading Bot Session", "cada 1h", "DISABLED", "-"],
           ["Trading Bot Reanudar", "Mar 23 14:00", "ACTIVO", "Mar 23"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(2))
    
    # Slide 5: Memory
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Sistema de Memoria", "Continuidad entre sesiones")
    
    mems = [
        ("MEMORY.md", "Long-term curated memory", "Decisiones, contexto, lecciones"),
        ("CURRENT.md", "Active project state", "Estado actual de proyectos"),
        ("CORE.md", "System identity", "Quién soy, mis reglas"),
        ("Daily logs", "Session recordings", "Qué hicimos cada día")
    ]
    
    for i, (name, purpose, detail) in enumerate(mems):
        top = Inches(2.3 + i * 1.2)
        
        box(s, Inches(0.5), top, Inches(2.5), Inches(1), C['primary'], name, 12)
        
        p_box = s.shapes.add_textbox(Inches(3.2), top, Inches(4), Inches(0.5))
        tf = p_box.text_frame
        p = tf.paragraphs[0]
        p.text = purpose
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = C['dark']
        
        d_box = s.shapes.add_textbox(Inches(3.2), top + Inches(0.4), Inches(9), Inches(0.6))
        tf = d_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = detail
        p.font.size = Pt(12)
        p.font.color.rgb = C['dark']
    
    # Slide 6: Mejoras
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Mejoras Implementadas", "Optimizaciones recientes del sistema")
    
    imps = [
        ("MEMORY.md creado", "Continuidad garantizada"),
        ("BOOTSTRAP.md eliminado", "Setup completo"),
        ("IDENTITY.md (Aurus)", "Identidad establecida"),
        ("Agentes → M2.7", "Mejor rendimiento"),
        ("Git commit (56 archivos)", "Versionado completo")
    ]
    
    for i, (title, detail) in enumerate(imps):
        top = Inches(2.3 + i * 0.95)
        
        check = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.6), top + Inches(0.15), Inches(0.3), Inches(0.3))
        check.fill.solid()
        check.fill.fore_color.rgb = C['secondary']
        check.line.fill.background()
        
        t_box = s.shapes.add_textbox(Inches(1.1), top, Inches(4), Inches(0.5))
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = C['dark']
        
        d_box = s.shapes.add_textbox(Inches(5), top + Inches(0.1), Inches(7.5), Inches(0.5))
        tf = d_box.text_frame
        p = tf.paragraphs[0]
        p.text = detail
        p.font.size = Pt(14)
        p.font.color.rgb = C['dark']
    
    prs.save(f"{base}/01_Sistema_AI_Company.pptx")
    print("✅ 01_Sistema_AI_Company.pptx (CASUAL)")
    
    # =====================
    # 2. 5 AGENCIAS
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "5 Agencias de Ingresos", "Sistema Autonomous | Generación rápida de cashflow")
    
    table(s, ["#", "Agencia", "Nicho", "Setup", "Mensual"],
          [["1", "Automatización", "Restaurantes Ecuador", "$297-797", "$47"],
           ["2", "WhatsApp Bots", "E-commerce Ecuador", "$197-997", "$39"],
           ["3", "SEO Local", "Clínicas Dentales", "$197-497", "$47"],
           ["4", "Video Editing", "Restaurantes", "$97-297", "$97"],
           ["5", "Social Media", "Salones Belleza", "$197-497", "$197"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(3))
    
    # Slide: Plan 7 días
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Plan 7 Días", "Primer cliente en una semana")
    
    days = [("DÍA 1", "Setup + Landing"), ("DÍA 2", "Demo + Outreach"), ("DÍA 3", "Leads + Calls"),
            ("DÍA 4-5", "Demo + Close"), ("DÍA 6-7", "Testimonial + Referrals")]
    for i, (d, t) in enumerate(days):
        left = Inches(0.5 + i * 2.5)
        box(s, left, Inches(2.5), Inches(2.3), Inches(1.5), C['g1'] if i%2==0 else C['g2'], f"{d}\n{t}", 14)
    
    # Escalamiento
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Plan de Escalamiento", "Cómo crecer mes a mes")
    
    table(s, ["Etapa", "Clientes", "Revenue", "Estrategia"],
          [["$1K/mes", "3-5", "$1K-2.5K", "Outreach + Fiverr"],
           ["$3K/mes", "8-10", "$3K-5K", "Partnerships"],
           ["$10K/mes", "20+", "$10K+", "Team + Servicios"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(2))
    
    prs.save(f"{base}/02_5_Agencias.pptx")
    print("✅ 02_5_Agencias.pptx (CASUAL)")
    
    # =====================
    # 3. LUMIVERO
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Lumivero", "Software de Análisis de Riesgo | Inspirado en @RISK")
    
    # Stats comparison
    stats = [("$99-299", "Precio Lumivero"), ("$1,500+", "Precio @RISK"), ("1 mes", "MVP Timeline")]
    for i, (n, l) in enumerate(stats):
        stat_box(s, Inches(1 + i*4), Inches(2.5), Inches(3.5), Inches(2), n, l)
    
    # Features
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Funcionalidades MVP", "Core features para mes 1")
    
    feats = [
        ("Simulación Monte Carlo", "Ejecuta miles de iteraciones"),
        ("10 Distribuciones", "Normal, Triangular, Uniforme, PERT..."),
        ("Dashboard Riesgos", "Indicadores visuales"),
        ("Alertas", "Notificaciones configurables"),
        ("Análisis Sensibilidad", "Diagrama tornado"),
        ("Export Excel", "Reportes externos")
    ]
    
    for i, (f, d) in enumerate(feats):
        row, col = i // 3, i % 3
        left = Inches(0.5 + col * 4.2)
        top = Inches(2.3 + row * 2.3)
        
        box(s, left, top, Inches(4), Inches(2), C['primary'], f, 14)
        
        d_box = s.shapes.add_textbox(left, top + Inches(0.8), Inches(4), Inches(1))
        tf = d_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = d
        p.font.size = Pt(12)
        p.font.color.rgb = C['dark']
    
    prs.save(f"{base}/03_Lumivero.pptx")
    print("✅ 03_Lumivero.pptx (CASUAL)")
    
    # =====================
    # 4. TRADING BOT
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Trading Bot", "Automatización de Trading | Script: auto_trader.py")
    
    stats = [("auto_trader.py", "Script"), ("15 min", "Intervalo"), ("1 hora", "Por sesión")]
    for i, (n, l) in enumerate(stats):
        stat_box(s, Inches(1 + i*4), Inches(2.5), Inches(3.5), Inches(2), n, l)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Estado del Sistema", "Configuración de cron jobs")
    
    table(s, ["Job", "Schedule", "Estado", "Última/Ejecución"],
          [["BoletinInversionDiario", "0 9 * * 1-5", "ACTIVO", "L-V 9am"],
           ["Trading Bot Session", "cada 1h", "DISABLED", "-"],
           ["Trading Bot Reanudar", "2026-03-23 14:00", "ACTIVO", "Mar 23"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(2))
    
    prs.save(f"{base}/04_Trading_Bot.pptx")
    print("✅ 04_Trading_Bot.pptx (CASUAL)")
    
    # =====================
    # 5. PLAN DE ACCIÓN
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Plan de Acción 2026", "Prioridades | Proyectos | Siguientes Pasos")
    
    table(s, ["Proyecto", "Estado", "Próxima Acción"],
          [["Lumivero", "En desarrollo", "Continuar MVP"],
           ["5 Agencias", "Documentado", "Elegir #1 y ejecutar"],
           ["Trading Bot", "Pausado", "Reanudar Mar 23"],
           ["Entramado", "En ejecución", "Automatizaciones"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(2.5))
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['light'])
    header(s, "Cronograma Sugerido", "Semanas de ejecución")
    
    table(s, ["Semana", "Acción", "Entregable"],
          [["Esta semana", "Elegir agencia #1", "Decisión"],
           ["Esta semana", "Setup herramientas", "Botpress + Cuenta"],
           ["Semana 2", "Landing + Outreach", "10 leads"],
           ["Semana 3", "Cerrar primer cliente", "$297-797"],
           ["Mes 2", "3-5 clientes", "$1K-3K/mes"]],
          Inches(0.5), Inches(2.3), Inches(12.3), Inches(3.5))
    
    prs.save(f"{base}/05_Plan_Accion.pptx")
    print("✅ 05_Plan_Accion.pptx (CASUAL)")
    
    print(f"\n🎉 ¡Todas las versiones CASUALES creadas!")
    print(f"📁 {base}/")

if __name__ == "__main__":
    create_all_casual()
