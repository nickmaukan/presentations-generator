#!/usr/bin/env python3
"""VERSION INFORMAL CORREGIDA - Arregladas slides vacías"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

C = {'primary': RGBColor(255, 107, 107), 'secondary': RGBColor(78, 205, 196),
     'accent': RGBColor(255, 230, 109), 'dark': RGBColor(45, 52, 54),
     'white': RGBColor(255, 255, 255), 'g1': RGBColor(102, 126, 234), 'g2': RGBColor(118, 75, 162)}

def bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def card(slide, left, top, w, h, color, text, size=16, bold=True):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    tf = s.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = C['white']
    p.alignment = PP_ALIGN.CENTER

def title_slide(slide, emoji, title, subtitle=""):
    e = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(1.5), Inches(1.5))
    tf = e.text_frame
    p = tf.paragraphs[0]
    p.text = emoji
    p.font.size = Pt(60)
    
    t = slide.shapes.add_textbox(Inches(2), Inches(0.5), Inches(10), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = C['dark']
    
    if subtitle:
        s = slide.shapes.add_textbox(Inches(2), Inches(1.2), Inches(10), Inches(0.5))
        tf = s.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(18)
        p.font.color.rgb = C['secondary']

def bullet_item(slide, left, top, emoji, text):
    e = slide.shapes.add_textbox(left, top, Inches(0.5), Inches(0.5))
    tf = e.text_frame
    p = tf.paragraphs[0]
    p.text = emoji
    p.font.size = Pt(24)
    
    t = slide.shapes.add_textbox(Inches(left.inches + 0.6), top, Inches(11), Inches(1))
    tf = t.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(18)
    p.font.color.rgb = C['dark']

def create_all():
    base = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v/informal"
    os.makedirs(base, exist_ok=True)
    
    # =====================
    # 1. SISTEMA AI COMPANY
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Intro
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "🤖 ¡Hey! Te presento...", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1.2), C['g2'], "Mi AI Company System ⚡", 36)
    
    # Stats
    for i, (n, l) in enumerate([("8", "Agentes"), ("200K", "Tokens"), ("24/7", "Activo")]):
        card(s, Inches(1 + i*4), Inches(4.5), Inches(2.5), Inches(1.8), C['secondary'], f"{n}\n\n{l}", 32)
    
    # Slide 2: Value prop
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "💡", "¿Por qué esto es LEGÁL?", "Básicamente tengo una startup funcionando en mi laptop...")
    
    bullets = [
        ("⏰", "Trabajo mientras duermo - 8 agentes 24/7"),
        ("🧠", "Nunca olvido nada - MEMORY.md tiene TODO"),
        ("🚀", "Ejecución rápida - del idea al código en minutos"),
        ("💰", "Múltiples fuentes de ingreso - agencias, trading, productos"),
    ]
    for i, (em, t) in enumerate(bullets):
        bullet_item(s, Inches(0.5), Inches(2 + i*1.1), em, t)
    
    # Slide 3: Agentes con TABLA (ARREGLADA)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "👥", "¡Conoce al Equipo!", "Cada uno con su superpoder")
    
    table = s.shapes.add_table(9, 3, Inches(0.5), Inches(2), Inches(12.3), Inches(5)).table
    
    headers = ["Agente", "Rol", "Lo que hace"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['g1']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(14)
    
    data = [
        ("🤖 main", "Interface", "Yo, tu asistente personal"),
        ("👔 CEO", "Strategic", "El que PIENSA, no ejecuta"),
        ("📋 Planner", "Planning", "Descompone tareas en pasos"),
        ("🔍 Research", "Research", "Investiga antes de actuar"),
        ("💻 Dev", "Code", "El que programa sin quejarse"),
        ("🎨 Landing", "Marketing", "Landing pages y copy"),
        ("✅ Reviewer", "QA", "Dice 'eso está mal' 😏"),
        ("📈 Trading", "Trading", "Análisis de mercados"),
    ]
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(12)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(245, 240, 255)
    
    # Slide 4: Flujo
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "⚙️", "¿Cómo Funciona?", "El flujo mágico")
    
    steps = [("💡", "Pides"), ("📋", "Plan"), ("🔍", "Research"), ("💻", "Code"), ("👀", "Review"), ("✨", "Iter"), ("🎉", "Done")]
    for i, (em, t) in enumerate(steps):
        left = Inches(0.3 + i*1.85)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, left, Inches(2.5), Inches(1.2), Inches(1.2))
        c.fill.solid()
        c.fill.fore_color.rgb = C['g1'] if i%2==0 else C['g2']
        c.line.fill.background()
        
        em_box = s.shapes.add_textbox(left, Inches(2.8), Inches(1.2), Inches(0.7))
        tf = em_box.text_frame
        tf.paragraphs[0].text = em
        tf.paragraphs[0].font.size = Pt(32)
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        
        t_box = s.shapes.add_textbox(left - Inches(0.3), Inches(3.9), Inches(1.8), Inches(0.6))
        tf = t_box.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = t
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = C['dark']
        p.alignment = PP_ALIGN.CENTER
        
        if i < 6:
            arr = s.shapes.add_textbox(Inches(left.inches + 1.2), Inches(2.9), Inches(0.6), Inches(0.5))
            tf = arr.text_frame
            p = tf.paragraphs[0]
            p.text = "→"
            p.font.size = Pt(28)
            p.font.color.rgb = C['secondary']
    
    # Slide 5: Memoria
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "🧠", "Memoria de Elefante", "Nunca olvido nada")
    
    mems = [("📝", "MEMORY.md", "Mi memoria a largo plazo"), ("📋", "CURRENT.md", "Qué pasa ahora"),
            ("⚙️", "CORE.md", "Quién soy"), ("📅", "Daily logs", "Historial diario")]
    for i, (em, t, d) in enumerate(mems):
        top = Inches(2 + i*1.3)
        card(s, Inches(0.5), top, Inches(0.8), Inches(0.8), C['secondary'], em, 30)
        
        t_box = s.shapes.add_textbox(Inches(1.5), top + Inches(0.1), Inches(5), Inches(0.4))
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = t
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = C['dark']
        
        d_box = s.shapes.add_textbox(Inches(1.5), top + Inches(0.5), Inches(10), Inches(0.5))
        tf = d_box.text_frame
        p = tf.paragraphs[0]
        p.text = d
        p.font.size = Pt(16)
        p.font.color.rgb = C['dark']
    
    # Slide 6: Mejoras (ARREGLADA - sin bullets vacíos)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    title_slide(s, "✅", "¡Mejoras de Hoy!", "Estuvimos ocupados...")
    
    imps = [
        "Creamos MEMORY.md → ¡Memoria permanente!",
        "BOOTSTRAP.md deleted → Setup 100% completo",
        "IDENTITY.md actualizado → Me llamo AURUS ⚡",
        "Migramos a MiniMax M2.7 → ¡Más rápido que nunca!",
        "Git commit → Todo seguro y versionado",
    ]
    for i, imp in enumerate(imps):
        top = Inches(2 + i*1)
        card(s, Inches(0.5), top, Inches(0.5), Inches(0.5), C['secondary'], "✓", 20)
        
        t_box = s.shapes.add_textbox(Inches(1.2), top + Inches(0.1), Inches(11), Inches(0.6))
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = imp
        p.font.size = Pt(18)
        p.font.color.rgb = C['white']
    
    # Slide 7: Next
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "🚀", "¿Qué Sigue?", "")
    
    nexts = [("AHORA", "Test M2.7"), ("ESTA SEMANA", "Decidir disenador"), ("PRÓXIMO", "Integrar flow")]
    for i, (w, t) in enumerate(nexts):
        card(s, Inches(0.5 + i*4.2), Inches(2.5), Inches(3.8), Inches(2), C['primary'], f"{w}\n\n{t}", 18)
    
    prs.save(f"{base}/01_Sistema_AI_Company.pptx")
    print("✅ 01_Sistema_AI_Company.pptx (INFORMAL CORREGIDA)")
    
    # =====================
    # 2. 5 AGENCIAS (CORREGIDA)
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "💰 ¡5 Agencias de Ingresos!", 44)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Genera cashflow rápido 💸", 28)
    
    # Slide 2: Las 5 agencias (ARREGLADA - con tabla)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "📊", "Las 5 Agencias", "Overview completo")
    
    table = s.shapes.add_table(6, 4, Inches(0.5), Inches(2), Inches(12.3), Inches(4.5)).table
    
    headers = ["Agencia", "Nicho", "Setup", "Monthly"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['g1']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(12)
    
    data = [
        ("🤖 Automatización", "Restaurantes Ecuador", "$297-797", "$47"),
        ("💬 WhatsApp Bots", "E-commerce Ecuador", "$197-997", "$39"),
        ("🔍 SEO Local", "Clínicas Dentales", "$197-497", "$47"),
        ("🎬 Video Editing", "Restaurantes", "$97-297", "$97"),
        ("📱 Social Media", "Salones Belleza", "$197-497", "$197"),
    ]
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(11)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(245, 240, 255)
    
    # Slide 3: Agencia #1
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "🥇", "Agencia #1: Automatización", "Restaurantes Ecuador")
    
    bullets = [
        ("💬", "Problema: 2-4 horas/día respondiendo WhatsApp"),
        ("🤖", "Solución: Bot de pedidos automático 24/7"),
        ("💵", "Básico $297 | Pro $497 | Premium $797"),
    ]
    for i, (em, t) in enumerate(bullets):
        bullet_item(s, Inches(0.5), Inches(2 + i*1.1), em, t)
    
    # Slide 4: Agencia #2
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "🥈", "Agencia #2: WhatsApp Bots", "E-commerce Ecuador")
    
    bullets = [
        ("💬", "Problema: 50-100 consultas/día, mismas preguntas"),
        ("🤖", "Solución: Bot que responde, vende y recupera carritos"),
        ("💵", "Starter $197 | Professional $397 | Enterprise $997"),
    ]
    for i, (em, t) in enumerate(bullets):
        bullet_item(s, Inches(0.5), Inches(2 + i*1.1), em, t)
    
    # Slide 5: Plan 7 días
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "📅", "Plan 7 Días", "Primer cliente = 7 días")
    
    days = [("D1", "Setup tools"), ("D2", "Landing + Demo"), ("D3", "Outreach"), ("D4-5", "Calls + Close"), ("D6-7", "Testimonial")]
    for i, (d, t) in enumerate(days):
        left = Inches(0.3 + i*2.6)
        card(s, left, Inches(2.5), Inches(2.3), Inches(1.5), C['g1'] if i%2==0 else C['g2'], f"{d}\n{t}", 18)
    
    # Slide 6: Escalamiento
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    title_slide(s, "📈", "Plan de Escalamiento", "Cómo crecer mes a mes")
    
    goals = [("$1K/mes", "3-5 clientes"), ("$3K/mes", "8-10"), ("$10K/mes", "20+ + team")]
    for i, (m, c) in enumerate(goals):
        card(s, Inches(0.5 + i*4.2), Inches(2.5), Inches(3.8), Inches(2), C['secondary'], f"{m}\n\n{c}", 24)
    
    prs.save(f"{base}/02_5_Agencias.pptx")
    print("✅ 02_5_Agencias.pptx (INFORMAL CORREGIDA)")
    
    # =====================
    # 3. LUMIVERO (CORREGIDA)
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "📊 Lumivero", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Software análisis de riesgo | Inspirado en @RISK", 24)
    
    for i, (n, l) in enumerate([("$99-299", "vs $1,500+"), ("10", "distribuciones"), ("1", "mes para MVP")]):
        card(s, Inches(1 + i*4), Inches(4), Inches(2.5), Inches(1.8), C['secondary'], f"{n}\n\n{l}", 32)
    
    # Slide 2: Comparativa (ARREGLADA - con tabla)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "💰", "Comparativa de Precios", "@RISK vs Lumivero")
    
    table = s.shapes.add_table(3, 3, Inches(0.5), Inches(2), Inches(12.3), Inches(2)).table
    
    headers = ["Característica", "@RISK", "Lumivero"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['g1']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(14)
    
    data = [("Precio", "$1,500+", "$99-299"), ("Interfaz", "Excel Add-in", "Web moderna")]
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(12)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(245, 240, 255)
    
    # Slide 3: Features
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "✨", "MVP Features", "")
    
    feats = ["🎲 Simulación Monte Carlo", "📈 10 distribuciones de probabilidad", 
             "📊 Dashboard de riesgos", "🔔 Alertas configurables", "📉 Análisis de sensibilidad", "📥 Export Excel"]
    for i, f in enumerate(feats):
        bullet_item(s, Inches(0.5), Inches(2 + i*0.9), "✅", f)
    
    # Slide 4: Tech Stack
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "🛠️", "Tech Stack", "")
    
    techs = [("Frontend", "React + TypeScript + Tailwind"), ("Backend", "NestJS + Prisma + SQLite"),
             ("Charts", "Recharts"), ("Auth", "JWT")]
    for i, (t, d) in enumerate(techs):
        top = Inches(2 + (i//2)*2)
        left = Inches(0.5 + (i%2)*6.5)
        card(s, left, top, Inches(6), Inches(1.8), C['primary'], f"{t}\n\n{d}", 18)
    
    # Slide 5: Timeline (ARREGLADA - con tabla)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "📅", "Roadmap", "Evolución del producto")
    
    table = s.shapes.add_table(5, 3, Inches(0.5), Inches(2), Inches(12.3), Inches(4)).table
    
    headers = ["Fase", "Timeline", "Features"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['g1']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(12)
    
    data = [
        ("MVP", "Mes 1", "Simulación básica + 5 distribuciones"),
        ("Basic", "Mes 2-3", "10 distribuciones + Dashboard + Export"),
        ("Pro", "Mes 4-6", "API + Multi-usuario + Analytics"),
        ("Enterprise", "Mes 7-12", "Excel Add-in + Cloud + Integrations"),
    ]
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(11)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(245, 240, 255)
    
    prs.save(f"{base}/03_Lumivero.pptx")
    print("✅ 03_Lumivero.pptx (INFORMAL CORREGIDA)")
    
    # =====================
    # 4. TRADING BOT
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "📈 Trading Bot", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Automatización de trading 24/7", 24)
    
    stats = [("auto_trader.py", "Script"), ("15min", "Intervalo"), ("1hr", "Por sesión")]
    for i, (n, l) in enumerate(stats):
        card(s, Inches(1 + i*4), Inches(4), Inches(2.5), Inches(1.8), C['secondary'], f"{n}\n\n{l}", 32)
    
    # Slide 2: Estado
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "⏰", "Estado del Sistema", "")
    
    estado = [("BoletinInversionDiario", "ACTIVO ✅", "9am L-V"), 
              ("Trading Bot Session", "DISABLED ❌", "cada 1h"),
              ("Reanudar Lunes", "ACTIVO ✅", "Mar 23 14:00")]
    for i, (n, st, t) in enumerate(estado):
        top = Inches(2 + i*1.6)
        card(s, Inches(0.5), top, Inches(2), Inches(0.8), C['secondary'], st, 14)
        
        t_box = s.shapes.add_textbox(Inches(2.7), top + Inches(0.2), Inches(8), Inches(0.5))
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{n} — {t}"
        p.font.size = Pt(18)
        p.font.color.rgb = C['dark']
    
    # Slide 3: Estrategia
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "🎯", "Estrategia de Trading", "")
    
    bullets = [
        ("📈", "Largo plazo - no especulación"),
        ("🏛️", "Empresas tecnológicas y líderes"),
        ("📉", "Caídas = Oportunidades de compra"),
        ("🌎", "Mercado Ecuador/Latam"),
    ]
    for i, (em, t) in enumerate(bullets):
        bullet_item(s, Inches(0.5), Inches(2 + i*1.1), em, t)
    
    prs.save(f"{base}/04_Trading_Bot.pptx")
    print("✅ 04_Trading_Bot.pptx (INFORMAL CORREGIDA)")
    
    # =====================
    # 5. PLAN DE ACCIÓN (CORREGIDA)
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['g1']
    shape.line.fill.background()
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "🚀 Plan 2026", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Prioridades | Proyectos | Dinero", 24)
    
    # Slide 2: Overview proyectos (ARREGLADA - con tabla)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "📋", "Proyectos Activos", "")
    
    table = s.shapes.add_table(5, 3, Inches(0.5), Inches(2), Inches(12.3), Inches(4)).table
    
    headers = ["Proyecto", "Estado", "Próxima Acción"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['g1']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(12)
    
    data = [
        ("Lumivero", "En desarrollo", "Continuar MVP"),
        ("5 Agencias", "Documentado", "Elegir #1 y ejecutar"),
        ("Trading Bot", "Pausado", "Reanudar Mar 23"),
        ("Entramado", "En ejecución", "Automatizaciones"),
    ]
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(11)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(245, 240, 255)
    
    # Slide 3: Quick wins
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "💰", "Quick Wins", "Empieza a generar AHORA")
    
    wins = [("Ejecutar Agencia #1", "Esta semana"), ("Setup Trading Bot", "Hoy"), 
            ("Landing + Outreach", "2-3 días"), ("Dashboard", "3 horas")]
    for i, (t, when) in enumerate(wins):
        top = Inches(2 + i*1.2)
        card(s, Inches(0.5), top, Inches(5.5), Inches(1), C['primary'], t, 16)
        
        w_box = s.shapes.add_textbox(Inches(6.2), top + Inches(0.3), Inches(6), Inches(0.5))
        tf = w_box.text_frame
        p = tf.paragraphs[0]
        p.text = when
        p.font.size = Pt(16)
        p.font.color.rgb = C['secondary']
    
    # Slide 4: Cronograma (ARREGLADA - con tabla)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    title_slide(s, "📅", "Cronograma", "")
    
    table = s.shapes.add_table(6, 3