#!/usr/bin/env python3
"""Generador de 3 Versiones de Presentaciones: Informal, Casual, Formal"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
import copy

# ============================================
# PALETAS DE COLORES POR ESTILO
# ============================================

# VERSIÓN INFORMAL: Colores vibrantes, amigables
INFORMAL_COLORS = {
    'primary': RGBColor(255, 107, 107),      # Coral
    'secondary': RGBColor(78, 205, 196),     # Turquesa
    'accent': RGBColor(255, 230, 109),        # Amarillo
    'dark': RGBColor(45, 52, 54),            # Gris oscuro
    'light': RGBColor(255, 255, 255),
    'gradient1': RGBColor(102, 126, 234),    # Púrpura
    'gradient2': RGBColor(118, 75, 162),     # Púrpura oscuro
}

# VERSIÓN CASUAL: Colores modernos pero profesionales
CASUAL_COLORS = {
    'primary': RGBColor(0, 150, 199),        # Azul
    'secondary': RGBColor(0, 199, 130),       # Verde
    'accent': RGBColor(255, 152, 0),          # Naranja
    'dark': RGBColor(33, 37, 41),             # Gris oscuro
    'light': RGBColor(255, 255, 255),
    'gradient1': RGBColor(52, 152, 219),     # Azul
    'gradient2': RGBColor(46, 204, 113),     # Verde
}

# VERSIÓN FORMAL: Colores corporativos
FORMAL_COLORS = {
    'primary': RGBColor(0, 51, 102),          # Azul marino
    'secondary': RGBColor(0, 112, 192),       # Azul corporativo
    'accent': RGBColor(192, 80, 77),          # Rojo discreto
    'dark': RGBColor(0, 0, 0),
    'light': RGBColor(250, 250, 250),
    'gradient1': RGBColor(0, 51, 102),       # Azul marino
    'gradient2': RGBColor(0, 82, 165),        # Azul medio
}

# ============================================
# FUNCIONES UTILITARIAS
# ============================================

def set_slide_background(slide, color):
    """Establece el fondo de la diapositiva"""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_gradient_shape(slide, left, top, width, height, color1, color2):
    """Añade una forma con gradiente"""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color1
    shape.line.fill.background()
    return shape

def add_rounded_rect(slide, left, top, width, height, color, text, font_size=18, text_color=None):
    """Añade un rectángulo redondeado con texto"""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    # Text
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = True
    if text_color:
        p.font.color.rgb = text_color
    else:
        p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    tf.paragraphs[0].alignment = PP_ALIGN.CENTER
    return shape

def add_icon_text(slide, left, top, width, height, icon, title, subtitle, colors):
    """Añade un bloque con icono y texto"""
    # Icon circle
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, width/3, width/3)
    circle.fill.solid()
    circle.fill.fore_color.rgb = colors['secondary']
    circle.line.fill.background()
    tf = circle.text_frame
    p = tf.paragraphs[0]
    p.text = icon
    p.font.size = Pt(24)
    p.alignment = PP_ALIGN.CENTER
    
    # Title
    title_box = slide.shapes.add_textbox(left + width/3 + 0.1, top, width - width/3 - 0.1, Pt(24))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(18)
    p.font.bold = True
    p.font.color.rgb = colors['dark']
    
    # Subtitle
    sub_box = slide.shapes.add_textbox(left + width/3 + 0.1, top + Pt(24).pt, width - width/3 - 0.1, Pt(36))
    tf = sub_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(12)
    p.font.color.rgb = colors['dark']

def add_stat_box(slide, left, top, width, height, number, label, colors):
    """Añade una caja de estadística"""
    # Background
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = colors['primary']
    shape.line.fill.background()
    
    # Number
    num_box = slide.shapes.add_textbox(left, top + height/4, width, height/2)
    tf = num_box.text_frame
    p = tf.paragraphs[0]
    p.text = number
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    
    # Label
    label_box = slide.shapes.add_textbox(left, top + height*0.65, width, height/3)
    tf = label_box.text_frame
    p = tf.paragraphs[0]
    p.text = label
    p.font.size = Pt(12)
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER
    
    return shape

def add_timeline_item(slide, left, top, week, title, desc, colors, is_last=False):
    """Añade un item de timeline"""
    # Circle
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, Inches(0.4), Inches(0.4))
    circle.fill.solid()
    circle.fill.fore_color.rgb = colors['secondary']
    circle.line.fill.background()
    
    # Line (except for last)
    if not is_last:
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left + Inches(0.18), top + Inches(0.4), Inches(0.04), Inches(0.8))
        line.fill.solid()
        line.fill.fore_color.rgb = colors['secondary']
        line.line.fill.background()
    
    # Week
    week_box = slide.shapes.add_textbox(left + Inches(0.5), top, Inches(1), Inches(0.3))
    tf = week_box.text_frame
    p = tf.paragraphs[0]
    p.text = week
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = colors['primary']
    
    # Title
    title_box = slide.shapes.add_textbox(left + Inches(0.5), top + Inches(0.3), Inches(3.5), Inches(0.4))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = colors['dark']
    
    # Desc
    desc_box = slide.shapes.add_textbox(left + Inches(0.5), top + Inches(0.6), Inches(3.5), Inches(0.5))
    tf = desc_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = desc
    p.font.size = Pt(11)
    p.font.color.rgb = colors['dark']

def add_progress_bar(slide, left, top, width, height, percentage, colors):
    """Añade barra de progreso"""
    # Background bar
    bg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(230, 230, 230)
    bg.line.fill.background()
    
    # Progress bar
    progress_width = width * percentage / 100
    progress = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, progress_width, height)
    progress.fill.solid()
    progress.fill.fore_color.rgb = colors['secondary']
    progress.line.fill.background()
    
    # Percentage text
    pct_box = slide.shapes.add_textbox(left + width + 0.1, top, Inches(0.5), height)
    tf = pct_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"{percentage}%"
    p.font.size = Pt(10)
    p.font.bold = True
    p.font.color.rgb = colors['dark']

def add_emoji_header(slide, emoji, title, subtitle, colors):
    """Header con emoji grande"""
    # Emoji
    emoji_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(1), Inches(1))
    tf = emoji_box.text_frame
    p = tf.paragraphs[0]
    p.text = emoji
    p.font.size = Pt(60)
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(1.5), Inches(0.5), Inches(8), Inches(0.8))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = colors['dark']
    
    # Subtitle
    sub_box = slide.shapes.add_textbox(Inches(1.5), Inches(1.2), Inches(8), Inches(0.5))
    tf = sub_box.text_frame
    p = tf.paragraphs[0]
    p.text = subtitle
    p.font.size = Pt(18)
    p.font.color.rgb = colors['secondary']

def add_testimonial(slide, left, top, width, quote, author, colors):
    """Añade testimonio/quote"""
    # Quote marks
    quote_mark = slide.shapes.add_textbox(left, top, Inches(0.5), Inches(0.5))
    tf = quote_mark.text_frame
    p = tf.paragraphs[0]
    p.text = '"'
    p.font.size = Pt(60)
    p.font.color.rgb = colors['secondary']
    
    # Quote text
    quote_box = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(0.4), width - Inches(0.3), Inches(1))
    tf = quote_box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = quote
    p.font.size = Pt(16)
    p.font.italic = True
    p.font.color.rgb = colors['dark']
    
    # Author
    author_box = slide.shapes.add_textbox(left + Inches(0.3), top + Inches(1.5), width - Inches(0.3), Inches(0.3))
    tf = author_box.text_frame
    p = tf.paragraphs[0]
    p.text = f"— {author}"
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = colors['primary']

# ============================================
# FUNCIÓN PRINCIPAL DE GENERACIÓN
# ============================================

def create_all_versions():
    """Crea las 3 versiones de todas las presentaciones"""
    
    # Crear estructura de carpetas
    import os
    base_path = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v"
    os.makedirs(f"{base_path}/informal", exist_ok=True)
    os.makedirs(f"{base_path}/casual", exist_ok=True)
    os.makedirs(f"{base_path}/formal", exist_ok=True)
    
    print("🎨 Generando 3 versiones de 5 presentaciones cada una...")
    print("=" * 60)
    
    # VERSIÓN 1: SISTEMA AI COMPANY
    print("\n📊 Generando: Sistema AI Company (3 versiones)")
    create_ai_company_informal(f"{base_path}/informal")
    create_ai_company_casual(f"{base_path}/casual")
    create_ai_company_formal(f"{base_path}/formal")
    
    # VERSIÓN 2: 5 AGENCIAS
    print("\n💰 Generando: 5 Agencias (3 versiones)")
    create_agencias_informal(f"{base_path}/informal")
    create_agencias_casual(f"{base_path}/casual")
    create_agencias_formal(f"{base_path}/formal")
    
    # VERSIÓN 3: LUMIVERO
    print("\n📋 Generando: Lumivero (3 versiones)")
    create_lumivero_informal(f"{base_path}/informal")
    create_lumivero_casual(f"{base_path}/casual")
    create_lumivero_formal(f"{base_path}/formal")
    
    # VERSIÓN 4: TRADING BOT
    print("\n📈 Generando: Trading Bot (3 versiones)")
    create_trading_informal(f"{base_path}/informal")
    create_trading_casual(f"{base_path}/casual")
    create_trading_formal(f"{base_path}/formal")
    
    # VERSIÓN 5: PLAN DE ACCIÓN
    print("\n🚀 Generando: Plan de Acción (3 versiones)")
    create_plan_informal(f"{base_path}/informal")
    create_plan_casual(f"{base_path}/casual")
    create_plan_formal(f"{base_path}/formal")
    
    print("\n" + "=" * 60)
    print("✅ ¡Todas las presentaciones generadas!")
    print(f"📁 Ubicación: {base_path}/")

# ============================================
# PRESENTACIÓN 1: SISTEMA AI COMPANY
# ============================================

def create_ai_company_informal(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: ¡Hola! Título impactante
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_gradient_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(3), 
                       INFORMAL_COLORS['gradient1'], INFORMAL_COLORS['gradient2'])
    
    title = slide.shapes.add_textbox(Inches(0.5), Inches(0.8), Inches(12), Inches(1.5))
    tf = title.text_frame
    p = tf.paragraphs[0]
    p.text = "🤖 ¡Hey! Te presento..."
    p.font.size = Pt(48)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    
    subtitle = slide.shapes.add_textbox(Inches(0.5), Inches(2.2), Inches(12), Inches(1))
    tf = subtitle.text_frame
    p = tf.paragraphs[0]
    p.text = "Mi AI Company System ⚡"
    p.font.size = Pt(36)
    p.font.color.rgb = RGBColor(255, 255, 255)
    
    # Emoji grande
    emoji = slide.shapes.add_textbox(Inches(10), Inches(3.5), Inches(3), Inches(3))
    tf = emoji.text_frame
    p = tf.paragraphs[0]
    p.text = "🚀"
    p.font.size = Pt(150)
    
    # Info box
    add_rounded_rect(slide, Inches(0.5), Inches(4.5), Inches(5), Inches(0.8), 
                     INFORMAL_COLORS['secondary'], "OpenClaw v2026.3.13", 20)
    add_rounded_rect(slide, Inches(5.8), Inches(4.5), Inches(5), Inches(0.8), 
                     INFORMAL_COLORS['accent'], "8 Agentes trabajando 24/7", 20)
    
    # Slide 2: Los Agentes (cards)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_emoji_header(slide, "👥", "¡Conoce al Equipo!", "Mis 8 agentes, cada uno con su superpoder", INFORMAL_COLORS)
    
    # Cards de agentes
    agents = [
        ("🤖", "main", "Yo, tu asistente"),
        ("👔", "ceo", "El jefe"),
        ("📋", "planner", "Planificador"),
        ("🔍", "research", "Investigador"),
        ("💻", "dev", "El técnico"),
        ("🎨", "landing", "Marketing"),
        ("✅", "reviewer", "QA"),
        ("📈", "trading", "Trading"),
    ]
    
    for i, (emoji, name, desc) in enumerate(agents):
        row = i // 4
        col = i % 4
        left = Inches(0.5 + col * 3.2)
        top = Inches(2.2 + row * 2.3)
        
        # Card background
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(3), Inches(2))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(255, 255, 255)
        card.line.color.rgb = INFORMAL_COLORS['secondary']
        
        # Emoji
        em = slide.shapes.add_textbox(left + Inches(1.1), top + Inches(0.2), Inches(1), Inches(1))
        tf = em.text_frame
        p = tf.paragraphs[0]
        p.text = emoji
        p.font.size = Pt(40)
        
        # Name
        nm = slide.shapes.add_textbox(left, top + Inches(1.1), Inches(3), Inches(0.4))
        tf = nm.text_frame
        p = tf.paragraphs[0]
        p.text = name.upper()
        p.font.size = Pt(14)
        p.font.bold = True
        p.font.color.rgb = INFORMAL_COLORS['primary']
        p.alignment = PP_ALIGN.CENTER
        
        # Desc
        ds = slide.shapes.add_textbox(left, top + Inches(1.5), Inches(3), Inches(0.4))
        tf = ds.text_frame
        p = tf.paragraphs[0]
        p.text = desc
        p.font.size = Pt(12)
        p.font.color.rgb = INFORMAL_COLORS['dark']
        p.alignment = PP_ALIGN.CENTER
    
    # Slide 3: Cómo funciona (flow visual)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_emoji_header(slide, "⚙️", "¿Cómo Funciona?", "El flujo mágico que hace todo posible", INFORMAL_COLORS)
    
    steps = ["💡", "📝", "🔍", "💪", "👀", "✨", "🎯"]
    titles = ["Tú pides", "CEO planifica", "Research investiga", "Dev ejecuta", "Reviewer revisa", "Iteramos", "¡Listo!"]
    
    for i, (emoji, title) in enumerate(zip(steps, titles)):
        left = Inches(0.3 + i * 1.85)
        top = Inches(2.5)
        
        # Circle
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top, Inches(1.2), Inches(1.2))
        circle.fill.solid()
        circle.fill.fore_color.rgb = INFORMAL_COLORS['gradient1'] if i % 2 == 0 else INFORMAL_COLORS['gradient2']
        circle.line.fill.background()
        
        # Emoji
        em = slide.shapes.add_textbox(left, top + Inches(0.3), Inches(1.2), Inches(0.7))
        tf = em.text_frame
        p = tf.paragraphs[0]
        p.text = emoji
        p.font.size = Pt(32)
        p.alignment = PP_ALIGN.CENTER
        
        # Title
        ti = slide.shapes.add_textbox(left - Inches(0.3), top + Inches(1.4), Inches(1.8), Inches(0.6))
        tf = ti.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = INFORMAL_COLORS['dark']
        p.alignment = PP_ALIGN.CENTER
        
        # Arrow (except last)
        if i < 6:
            arr = slide.shapes.add_textbox(left + Inches(1.2), top + Inches(0.4), Inches(0.6), Inches(0.5))
            tf = arr.text_frame
            p = tf.paragraphs[0]
            p.text = "→"
            p.font.size = Pt(28)
            p.font.color.rgb = INFORMAL_COLORS['secondary']
    
    # Slide 4: Estadísticas cool
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_gradient_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(2.5), 
                       INFORMAL_COLORS['gradient1'], INFORMAL_COLORS['gradient2'])
    add_emoji_header(slide, "📊", "Los Números", "¡Somos una máquina bien aceitada!", INFORMAL_COLORS)
    
    stats = [
        ("8", "Agentes"),
        ("200K", "Tokens ctx"),
        ("24/7", "Activo"),
        ("5", "Proyectos"),
    ]
    
    for i, (num, label) in enumerate(stats):
        left = Inches(0.8 + i * 3.1)
        add_stat_box(slide, left, Inches(3), Inches(2.8), Inches(2), num, label, INFORMAL_COLORS)
    
    # Slide 5: Memory System
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_emoji_header(slide, "🧠", "Memoria de Elefante", "Nunca olvido nada importante", INFORMAL_COLORS)
    
    mem_items = [
        ("📝", "MEMORY.md", "Mi memoria a largo plazo"),
        ("📋", "CURRENT.md", "Qué está pasando ahora"),
        ("⚙️", "CORE.md", "Quién soy y mis reglas"),
        ("📅", "Daily logs", "Qué hicimos cada día"),
    ]
    
    for i, (emoji, title, desc) in enumerate(mem_items):
        top = Inches(2 + i * 1.3)
        add_rounded_rect(slide, Inches(0.5), top, Inches(0.8), Inches(0.8), INFORMAL_COLORS['secondary'], emoji, 30)
        
        ti = slide.shapes.add_textbox(Inches(1.5), top + Inches(0.1), Inches(5), Inches(0.4))
        tf = ti.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(20)
        p.font.bold = True
        p.font.color.rgb = INFORMAL_COLORS['dark']
        
        ds = slide.shapes.add_textbox(Inches(1.5), top + Inches(0.5), Inches(10), Inches(0.5))
        tf = ds.text_frame
        p = tf.paragraphs[0]
        p.text = desc
        p.font.size = Pt(16)
        p.font.color.rgb = INFORMAL_COLORS['dark']
    
    # Slide 6: Lo que hicimos hoy
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_emoji_header(slide, "✅", "¡Mejoras Implementadas!", "Hoy estuvimos ocupados...", INFORMAL_COLORS)
    
    improvements = [
        "Creamos MEMORY.md → ¡Ahora tengo memoria!",
        "Eliminamos BOOTSTRAP.md → Setup completo ✅",
        "Actualizamos IDENTITY.md → ¡Me llamo Aurus! ⚡",
        "Migramos a MiniMax M2.7 → ¡Más rápido!",
        "Git commit → Todo versionado",
    ]
    
    for i, imp in enumerate(improvements):
        top = Inches(2 + i * 1)
        # Checkmark
        add_rounded_rect(slide, Inches(0.5), top, Inches(0.5), Inches(0.5), 
                         INFORMAL_COLORS['secondary'], "✓", 20, RGBColor(255,255,255))
        # Text
        ti = slide.shapes.add_textbox(Inches(1.2), top + Inches(0.1), Inches(11), Inches(0.6))
        tf = ti.text_frame
        p = tf.paragraphs[0]
        p.text = imp
        p.font.size = Pt(18)
        p.font.color.rgb = INFORMAL_COLORS['dark']
    
    # Slide 7: Próximos pasos
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, INFORMAL_COLORS['light'])
    add_gradient_shape(slide, Inches(0), Inches(5.5), Inches(13.333), Inches(2), 
                       INFORMAL_COLORS['gradient1'], INFORMAL_COLORS['gradient2'])
    add_emoji_header(slide, "🚀", "¿Qué Sigue?", "¡Esto se pone interesante!", INFORMAL_COLORS)
    
    next_steps = [
        ("INMEDIATO", "Testear M2.7 en todos"),
        ("ESTA SEMANA", "Decidir sobre disenador"),
        ("PRÓXIMO MES", "Integrar company-flow"),
    ]
    
    for i, (when, what) in enumerate(next_steps):
        left = Inches(0.5 + i * 4.2)
        add_rounded_rect(slide, left, Inches(3), Inches(3.8), Inches(2.2), 
                         INFORMAL_COLORS['primary'], f"{when}\n\n{what}", 16)
    
    prs.save(f"{path}/01_Sistema_AI_Company.pptx")
    print(f"   ✅ informal/01_Sistema_AI_Company.pptx")

def create_ai_company_casual(path):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título limpio
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, CASUAL_COLORS['light'])
    add_gradient_shape(slide, Inches(0), Inches(0), Inches(13.333), Inches(3.5), 
                       CASUAL_COLORS['gradient1'], CASUAL_COLORS['gradient2'])
    
    title = slide.shapes.add_textbox(Inches(0.5), Inches(1), Inches(12), Inches(1.5))
    tf = title.text_frame
    p = tf.paragraphs[0]
    p.text = "Sistema AI Company"
    p.font.size = Pt(52)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    
    subtitle = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(12), Inches(1))
    tf = subtitle.text_frame
    p = tf.paragraphs[0]
    p.text = "Arquitectura Multi-Agente | OpenClaw v2026.3.13"
    p.font.size = Pt(24)
    p.font.color.rgb = RGBColor(220, 235, 255)
    
    # Stats bar
    stats = [("8 Agentes", "Configurados"), ("200K Tokens", "Context"), ("MiniMax M2.7", "Modelo")]
    for i, (val, label) in enumerate(stats):
        left = Inches(1 + i * 4)
        add_stat_box(slide, left, Inches(4.2), Inches(3.5), Inches(1.8), val, label, CASUAL_COLORS)
    
    # Slide 2: Overview
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, CASUAL_COLORS['light'])
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "📋 Overview del Sistema"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = CASUAL_COLORS['primary']
    
    overview = [
        "Plataforma: OpenClaw v2026.3.13 — Gateway local en localhost:18789",
        "Canal principal: Telegram con 8 agentes activos",
        "Modelos disponibles: MiniMax M2.5, M2.7 (200k ctx), Ollama (qwen2.5-coder, qwen3-4b)",
        "Sistema de memoria con MEMORY.md y daily logs activo",
    ]
    
    for i, item in enumerate(overview):
        top = Inches(1.5 + i * 1.2)
        # Bullet
        bull = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.7), top + Inches(0.15), Inches(0.2), Inches(0.2))
        bull.fill.solid()
        bull.fill.fore_color.rgb = CASUAL_COLORS['secondary']
        bull.line.fill.background()
        # Text
        ti = slide.shapes.add_textbox(Inches(1.1), top, Inches(11.5), Inches(1))
        tf = ti.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = item
        p.font.size = Pt(18)
        p.font.color.rgb = CASUAL_COLORS['dark']
    
    # Slide 3: Agentes
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, CASUAL_COLORS['light'])
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "🤖 Red de Agentes"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = CASUAL_COLORS['primary']
    
    # Table
    cols = 4
    table = slide.shapes.add_table(9, cols, Inches(0.5), Inches(1.3), Inches(12.3), Inches(5.5)).table
    
    headers = ["Agente", "Modelo", "Rol", "Workspace"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = CASUAL_COLORS['primary']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.bold = True
        p.font.size = Pt(14)
    
    data = [
        ["main", "MiniMax-M2.7", "Interface Telegram", "workspace"],
        ["ceo", "MiniMax-M2.7", "Strategic", "agents/ceo"],
        ["planner", "MiniMax-M2.7", "Planning", "agents/planner"],
        ["research", "MiniMax-M2.7", "Research", "agents/research"],
        ["dev", "Gemini Flash", "Development", "agents/dev"],
        ["landing", "Gemini Flash", "Marketing", "agents/landing"],
        ["reviewer", "MiniMax-M2.7", "Quality", "agents/reviewer"],
        ["trading", "MiniMax-M2.7", "Trading", "agents/trading"],
    ]
    
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(12)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(240, 248, 255)
    
    # Slide 4: Workflow
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, CASUAL_COLORS['light'])
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = "⚙️ Company Flow"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = CASUAL_COLORS['primary']
    
    workflow = "CEO → Planner → Research → Dev/Landing/Trading → Reviewer → CEO → Memory"
    flow_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.2), Inches(12.3), Inches(0.8))
