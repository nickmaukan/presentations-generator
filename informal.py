#!/usr/bin/env python3
"""VERSION INFORMAL - Estilo casual, emojis, historias, moderno"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

# Colores vibrantes
C = {
    'primary': RGBColor(255, 107, 107),      # Coral
    'secondary': RGBColor(78, 205, 196),     # Turquesa  
    'accent': RGBColor(255, 230, 109),       # Amarillo
    'dark': RGBColor(45, 52, 54),
    'white': RGBColor(255, 255, 255),
    'g1': RGBColor(102, 126, 234),           # Púrpura
    'g2': RGBColor(118, 75, 162),
}

def bg(slide, color): 
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def gradient(slide, color1, color2):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color1
    shape.line.fill.background()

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

def stat(slide, left, top, num, label):
    card(slide, left, top, Inches(2.5), Inches(1.8), C['secondary'], f"{num}\n\n{label}", 32)

def emoji_title(slide, emoji, title, sub):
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
    
    s = slide.shapes.add_textbox(Inches(2), Inches(1.2), Inches(10), Inches(0.5))
    tf = s.text_frame
    p = tf.paragraphs[0]
    p.text = sub
    p.font.size = Pt(18)
    p.font.color.rgb = C['secondary']

def bullet(slide, left, top, emoji, text):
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

def create_all_informal():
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
    gradient(s, C['g1'], C['g2'])
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "🤖 ¡Hey! Te presento...", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1.2), C['g2'], "Mi AI Company System ⚡", 36)
    
    # Stats
    for i, (n, l) in enumerate([("8", "Agentes"), ("200K", "Tokens"), ("24/7", "Activo")]):
        stat(s, Inches(1 + i*4), Inches(4.5), n, l)
    
    # Slide 2: Agentes
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "👥", "¡Conoce al Equipo!", "8 agentes, cada uno con su superpoder")
    
    agents = [("🤖", "main", "Yo"), ("👔", "CEO", "Jefe"), ("📋", "Planner", "Planes"), ("🔍", "Research", "Info"),
              ("💻", "Dev", "Código"), ("🎨", "Landing", "Marketing"), ("✅", "Reviewer", "QA"), ("📈", "Trading", "Bolsas")]
    for i, (em, n, d) in enumerate(agents):
        row, col = i//4, i%4
        left, top = Inches(0.5 + col*3.2), Inches(2.2 + row*2.4)
        c = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(3), Inches(2.2))
        c.fill.solid()
        c.fill.fore_color.rgb = C['white']
        c.line.color.rgb = C['secondary']
        
        em_box = s.shapes.add_textbox(left + Inches(1.1), top + Inches(0.2), Inches(1), Inches(1))
        tf = em_box.text_frame
        tf.paragraphs[0].text = em
        tf.paragraphs[0].font.size = Pt(44)
        
        nm = s.shapes.add_textbox(left, top + Inches(1.2), Inches(3), Inches(0.4))
        tf = nm.text_frame
        p = tf.paragraphs[0]
        p.text = n
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = C['primary']
        p.alignment = PP_ALIGN.CENTER
        
        ds = s.shapes.add_textbox(left, top + Inches(1.6), Inches(3), Inches(0.4))
        tf = ds.text_frame
        p = tf.paragraphs[0]
        p.text = d
        p.font.size = Pt(14)
        p.font.color.rgb = C['dark']
        p.alignment = PP_ALIGN.CENTER
    
    # Slide 3: Flujo
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "⚙️", "¿Cómo Funciona?", "El flujo mágico")
    
    steps = [("💡", "Pides"), ("📋", "Plan"), ("🔍", "Research"), ("💻", "Code"), ("👀", "Review"), ("✨", "Iter"), ("🎉", "Done")]
    for i, (em, t) in enumerate(steps):
        left = Inches(0.3 + i*1.85)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, left, Inches(2.5), Inches(1.2), Inches(1.2))
        c.fill.solid()
        c.fill.fore_color.rgb = C['g1'] if i%2==0 else C['g2']
        c.line.fill.background()
        
        em_box = s.shapes.add_textbox(left, top + Inches(0.3), Inches(1.2), Inches(0.7))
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
            arr = s.shapes.add_textbox(left + Inches(1.2), Inches(2.9), Inches(0.6), Inches(0.5))
            tf = arr.text_frame
            p = tf.paragraphs[0]
            p.text = "→"
            p.font.size = Pt(28)
            p.font.color.rgb = C['secondary']
    
    # Slide 4: Memoria
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "🧠", "Memoria de Elefante", "Nunca olvido nada")
    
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
    
    # Slide 5: Mejoras
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    gradient(s, C['g1'], C['g2'])
    emoji_title(s, "✅", "¡Mejoras de Hoy!", "Estuvimos ocupados...")
    
    imps = ["Creamos MEMORY.md → ¡Memoria!", "BOOTSTRAP.md deleted → Setup done", 
            "Me llamo AURUS ⚡", "Migrados a M2.7 → Faster!", "Git commit → Todo safe"]
    for i, imp in enumerate(imps):
        top = Inches(2 + i*1)
        card(s, Inches(0.5), top, Inches(0.5), Inches(0.5), C['secondary'], "✓", 20)
        
        t_box = s.shapes.add_textbox(Inches(1.2), top + Inches(0.1), Inches(11), Inches(0.6))
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = imp
        p.font.size = Pt(18)
        p.font.color.rgb = C['white']
    
    # Slide 6: Next
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "🚀", "¿Qué Sigue?", "")
    
    nexts = [("AHORA", "Test M2.7"), ("ESTA SEMANA", "Decidir disenador"), ("PRÓXIMO", "Integrar flow")]
    for i, (w, t) in enumerate(nexts):
        card(s, Inches(0.5 + i*4.2), Inches(2.5), Inches(3.8), Inches(2), C['primary'], f"{w}\n\n{t}", 18)
    
    prs.save(f"{base}/01_Sistema_AI_Company.pptx")
    print("✅ 01_Sistema_AI_Company.pptx (INFORMAL)")
    
    # =====================
    # 2. 5 AGENCIAS
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    gradient(s, C['g1'], C['g2'])
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "💰 ¡5 Agencias de Ingresos!", 44)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Genera cashflow rápido 💸", 28)
    
    ags = [("🤖", "Agencia Automatización", "$297-797"), ("💬", "WhatsApp Bots", "$197-997"),
           ("🔍", "SEO Local", "$197-497"), ("🎬", "Video Editing", "$97-297/mes"), ("📱", "Social Media", "$197-497/mes")]
    for i, (em, t, p) in enumerate(ags):
        top = Inches(4 + (i//3)*1.5)
        left = Inches(0.5 + (i%3)*4.2)
        card(s, left, top, Inches(4), Inches(1.3), C['secondary'], f"{em} {t}\n\n{p}", 16)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "📅", "Plan 7 Días", "Primer cliente = 7 días")
    
    days = [("D1", "Setup tools"), ("D2", "Landing + Demo"), ("D3", "Outreach"), ("D4-5", "Calls + Close"), ("D6-7", "Testimonial")]
    for i, (d, t) in enumerate(days):
        left = Inches(0.3 + i*2.6)
        card(s, left, Inches(2.5), Inches(2.3), Inches(1.5), C['g1'] if i%2==0 else C['g2'], f"{d}\n{t}", 18)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    gradient(s, C['g1'], C['g2'])
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.2), C['g1'], "🎯 ¿Cuál ejecutamos PRIMERO?", 36)
    
    goals = [("$1K/mes", "3-5 clientes"), ("$3K/mes", "8-10"), ("$10K/mes", "20+ + team")]
    for i, (m, c) in enumerate(goals):
        card(s, Inches(0.5 + i*4.2), Inches(2.5), Inches(3.8), Inches(2), C['secondary'], f"{m}\n\n{c}", 24)
    
    prs.save(f"{base}/02_5_Agencias.pptx")
    print("✅ 02_5_Agencias.pptx (INFORMAL)")
    
    # =====================
    # 3. LUMIVERO
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    gradient(s, C['g1'], C['g2'])
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "📊 Lumivero", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Software análisis de riesgo | Inspirado en @RISK", 24)
    
    for i, (n, l) in enumerate([("$99-299", "vs $1,500+"), ("10", "distribuciones"), ("1", "mes para MVP")]):
        stat(s, Inches(1 + i*4), Inches(4), n, l)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "✨", "MVP Features", "")
    
    feats = ["🎲 Simulación Monte Carlo", "📈 10 distribuciones de probabilidad", 
             "📊 Dashboard de riesgos", "🔔 Alertas configurables", "📉 Análisis de sensibilidad", "📥 Export Excel"]
    for i, f in enumerate(feats):
        bullet(s, Inches(0.5), Inches(2 + i*0.9), "✅", f)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "🛠️", "Tech Stack", "")
    
    techs = [("Frontend", "React + TypeScript + Tailwind"), ("Backend", "NestJS + Prisma + SQLite"),
             ("Charts", "Recharts"), ("Auth", "JWT")]
    for i, (t, d) in enumerate(techs):
        top = Inches(2 + (i//2)*2)
        left = Inches(0.5 + (i%2)*6.5)
        card(s, left, top, Inches(6), Inches(1.8), C['primary'], f"{t}\n\n{d}", 18)
    
    prs.save(f"{base}/03_Lumivero.pptx")
    print("✅ 03_Lumivero.pptx (INFORMAL)")
    
    # =====================
    # 4. TRADING BOT
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    gradient(s, C['g1'], C['g2'])
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "📈 Trading Bot", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Automatización de trading 24/7", 24)
    
    stats = [("auto_trader.py", "Script"), ("15min", "Intervalo"), ("1hr", "Por sesión")]
    for i, (n, l) in enumerate(stats):
        stat(s, Inches(1 + i*4), Inches(4), n, l)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "⏰", "Estado", "")
    
    estado = [("BoletinInversionDiario", "ACTIVO", "9am L-V"), 
              ("Trading Bot Session", "DISABLED", "cada 1h"),
              ("Reanudar Lunes", "ACTIVO", "Mar 23 14:00")]
    for i, (n, st, t) in enumerate(estado):
        top = Inches(2 + i*1.6)
        card(s, Inches(0.5), top, Inches(2), Inches(0.8), C['secondary'] if st=="ACTIVO" else RGBColor(150,150,150), st, 14)
        
        t_box = s.shapes.add_textbox(Inches(2.7), top + Inches(0.2), Inches(8), Inches(0.5))
        tf = t_box.text_frame
        p = tf.paragraphs[0]
        p.text = f"{n} — {t}"
        p.font.size = Pt(18)
        p.font.color.rgb = C['dark']
    
    prs.save(f"{base}/04_Trading_Bot.pptx")
    print("✅ 04_Trading_Bot.pptx (INFORMAL)")
    
    # =====================
    # 5. PLAN DE ACCIÓN
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    gradient(s, C['g1'], C['g2'])
    card(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), C['g1'], "🚀 Plan 2026", 48)
    card(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), C['g2'], "Prioridades | Proyectos | Dinero", 24)
    
    projs = [("Lumivero", "En desarrollo"), ("5 Agencias", "Documentado"), ("Trading Bot", "Pausado"), ("Entramado", "En ejecución")]
    for i, (n, s_) in enumerate(projs):
        top = Inches(4 + (i//2)*1.5)
        left = Inches(0.5 + (i%2)*6.5)
        card(s, left, top, Inches(6), Inches(1.3), C['secondary'], f"{n}\n\n{s_}", 18)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    emoji_title(s, "💰", "Quick Wins", "Empieza a generar AHORA")
    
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
    
    prs.save(f"{base}/05_Plan_Accion.pptx")
    print("✅ 05_Plan_Accion.pptx (INFORMAL)")
    
    print(f"\n🎉 ¡Todas las versiones INFORMALES creadas!")
    print(f"📁 {base}/")

if __name__ == "__main__":
    create_all_informal()
