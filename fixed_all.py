#!/usr/bin/env python3
"""CORREGIDO: 3 versiones con slides llenas"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

# Colores
INF_C = {'g1': RGBColor(102, 126, 234), 'g2': RGBColor(118, 75, 162), 'sec': RGBColor(78, 205, 196), 'white': RGBColor(255, 255, 255), 'dark': RGBColor(45, 52, 54)}
CAS_C = {'g1': RGBColor(52, 152, 219), 'g2': RGBColor(46, 204, 113), 'pri': RGBColor(0, 150, 199), 'sec': RGBColor(0, 199, 130), 'white': RGBColor(255, 255, 255), 'light': RGBColor(245, 248, 250), 'dark': RGBColor(33, 37, 41)}
FOR_C = {'pri': RGBColor(0, 51, 102), 'sec': RGBColor(0, 112, 192), 'white': RGBColor(255, 255, 255), 'gray': RGBColor(240, 240, 240), 'dark': RGBColor(0, 0, 0)}

def make_table(slide, headers, data, left, top, w, h, color_fn):
    rows = len(data) + 1
    cols = len(headers)
    t = slide.shapes.add_table(rows, cols, left, top, w, h).table
    for i, h_ in enumerate(headers):
        c = t.cell(0, i)
        c.text = h_
        c.fill.solid()
        c.fill.fore_color.rgb = color_fn(0)
        p = c.text_frame.paragraphs[0]
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.bold = True
        p.font.size = Pt(11)
    for ri, row in enumerate(data):
        for ci, val in enumerate(row):
            c = t.cell(ri+1, ci)
            c.text = str(val)
            p = c.text_frame.paragraphs[0]
            p.font.size = Pt(10)
            if ri % 2 == 0:
                c.fill.solid()
                c.fill.fore_color.rgb = color_fn(1)

def box(slide, l, t, w, h, color, text, size=14):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    tf = s.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER

def txt(slide, l, t, w, h, text, size=16, bold=False, color=None, align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(l, t, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.bold = bold
    if color:
        p.font.color.rgb = color
    p.alignment = align

def bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

# ==================== VERSION INFORMAL ====================
def create_informal():
    base = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v/informal"
    os.makedirs(base, exist_ok=True)
    
    # 1. AI COMPANY
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    
    # Slide 1: Intro
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    box(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), INF_C['g1'], "🤖 ¡Hey! Te presento...", 48)
    box(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1.2), INF_C['g2'], "Mi AI Company System ⚡", 36)
    for i, (n, l) in enumerate([("8", "Agentes"), ("200K", "Tokens"), ("24/7", "Activo")]):
        box(s, Inches(1+i*4), Inches(4.5), Inches(2.5), Inches(1.8), INF_C['sec'], f"{n}\n\n{l}", 32)
    
    # Slide 2: Value
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "💡 ¿Por qué esto es LEGÁL?", 36, True, INF_C['dark'])
    txt(s, Inches(2), Inches(1.2), Inches(10), Inches(0.5), "Básicamente tengo una startup funcionando en mi laptop...", 18, False, INF_C['sec'])
    for i, (em, t) in enumerate([("⏰", "Trabajo mientras duermo - 8 agentes 24/7"), ("🧠", "Nunca olvido nada - MEMORY.md tiene TODO"), ("🚀", "Ejecución rápida - del idea al código en minutos"), ("💰", "Múltiples fuentes de ingreso")]):
        txt(s, Inches(1), Inches(2+i*1.1), Inches(0.5), Inches(0.5), em, 24)
        txt(s, Inches(1.6), Inches(2+i*1.1), Inches(11), Inches(1), t, 18, False, INF_C['dark'])
    
    # Slide 3: Agentes TABLE
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "👥 ¡Conoce al Equipo!", 36, True, INF_C['dark'])
    txt(s, Inches(2), Inches(1.2), Inches(10), Inches(0.5), "Cada uno con su superpoder", 18, False, INF_C['sec'])
    make_table(s, ["Agente", "Rol", "Lo que hace"], [
        ("🤖 main", "Interface", "Yo, tu asistente"),
        ("👔 CEO", "Strategic", "El que PIENSA"),
        ("📋 Planner", "Planning", "Descompone tareas"),
        ("🔍 Research", "Research", "Investiga"),
        ("💻 Dev", "Code", "Programa sin quejarse"),
        ("🎨 Landing", "Marketing", "Landing + copy"),
        ("✅ Reviewer", "QA", "Dice 'está mal' 😏"),
        ("📈 Trading", "Trading", "Análisis mercados"),
    ], Inches(0.5), Inches(2), Inches(12.3), Inches(4.8), lambda i: INF_C['g1'] if i==0 else RGBColor(245,240,255))
    
    # Slide 4: Flujo
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "⚙️ ¿Cómo Funciona?", 36, True, INF_C['dark'])
    steps = [("💡","Pides"),("📋","Plan"),("🔍","Research"),("💻","Code"),("👀","Review"),("✨","Iter"),("🎉","Done")]
    for i, (em, t) in enumerate(steps):
        lft = Inches(0.3+i*1.85)
        c = s.shapes.add_shape(MSO_SHAPE.OVAL, lft, Inches(2.5), Inches(1.2), Inches(1.2))
        c.fill.solid(); c.fill.fore_color.rgb = INF_C['g1'] if i%2==0 else INF_C['g2']; c.line.fill.background()
        txt(s, lft, Inches(2.8), Inches(1.2), Inches(0.7), em, 32, False, None, PP_ALIGN.CENTER)
        txt(s, lft-Inches(0.3), Inches(3.9), Inches(1.8), Inches(0.6), t, 12, True, INF_C['dark'], PP_ALIGN.CENTER)
    
    # Slide 5: Memoria
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "🧠 Memoria de Elefante", 36, True, INF_C['dark'])
    for i, (em, t, d) in enumerate([("📝","MEMORY.md","Mi memoria largo plazo"),("📋","CURRENT.md","Qué pasa ahora"),("⚙️","CORE.md","Quién soy"),("📅","Daily logs","Historial diario")]):
        box(s, Inches(0.5), Inches(2+i*1.3), Inches(0.8), Inches(0.8), INF_C['sec'], em, 30)
        txt(s, Inches(1.5), Inches(2+i*1.3), Inches(5), Inches(0.4), t, 20, True, INF_C['dark'])
        txt(s, Inches(1.5), Inches(2.4+i*1.3), Inches(10), Inches(0.5), d, 16, False, INF_C['dark'])
    
    # Slide 6: Mejoras
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(2))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "✅ ¡Mejoras de Hoy!", 36, True, INF_C['white'])
    for i, imp in enumerate(["Creamos MEMORY.md → ¡Memoria permanente!", "BOOTSTRAP.md deleted → Setup 100% completo", "Me llamo AURUS ⚡", "Migramos a MiniMax M2.7 → ¡Más rápido!", "Git commit → Todo seguro"]):
        box(s, Inches(0.5), Inches(2+i*0.95), Inches(0.5), Inches(0.5), INF_C['sec'], "✓", 20)
        txt(s, Inches(1.2), Inches(2+i*0.95), Inches(11), Inches(0.6), imp, 18, False, INF_C['dark'])
    
    # Slide 7: Next
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "🚀 ¿Qué Sigue?", 36, True, INF_C['dark'])
    for i, (w, t) in enumerate([("AHORA","Test M2.7"),("ESTA SEMANA","Decidir disenador"),("PRÓXIMO","Integrar flow")]):
        box(s, Inches(0.5+i*4.2), Inches(2.5), Inches(3.8), Inches(2), INF_C['g1'], f"{w}\n\n{t}", 18)
    
    prs.save(f"{base}/01_Sistema_AI_Company.pptx")
    print("✅ 01_Sistema_AI_Company.pptx (INF CORREGIDA)")
    
    # 2. 5 AGENCIAS
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    box(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), INF_C['g1'], "💰 ¡5 Agencias de Ingresos!", 44)
    box(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), INF_C['g2'], "Genera cashflow rápido 💸", 28)
    
    # Slide 2: Tabla agencies (ARREGLADA)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "📊 Las 5 Agencias", 36, True, INF_C['dark'])
    txt(s, Inches(2), Inches(1.2), Inches(10), Inches(0.5), "Overview completo", 18, False, INF_C['sec'])
    make_table(s, ["Agencia", "Nicho", "Setup", "Monthly"], [
        ("🤖 Automatización", "Restaurantes EC", "$297-797", "$47"),
        ("💬 WhatsApp Bots", "E-commerce EC", "$197-997", "$39"),
        ("🔍 SEO Local", "Clínicas Dentales", "$197-497", "$47"),
        ("🎬 Video Editing", "Restaurantes", "$97-297", "$97"),
        ("📱 Social Media", "Salones Belleza", "$197-497", "$197"),
    ], Inches(0.5), Inches(2), Inches(12.3), Inches(3.5), lambda i: INF_C['g1'] if i==0 else RGBColor(245,240,255))
    
    # Slide 3: Plan 7 dias
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "📅 Plan 7 Días", 36, True, INF_C['dark'])
    txt(s, Inches(2), Inches(1.2), Inches(10), Inches(0.5), "Primer cliente = 7 días", 18, False, INF_C['sec'])
    for i, (d, t) in enumerate([("D1","Setup"),("D2","Demo"),("D3","Outreach"),("D4-5","Close"),("D6-7","Referral")]):
        box(s, Inches(0.3+i*2.6), Inches(2.5), Inches(2.3), Inches(1.5), INF_C['g1'] if i%2==0 else INF_C['g2'], f"{d}\n{t}", 18)
    
    # Slide 4: Escalamiento
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(2))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "📈 Plan de Escalamiento", 36, True, INF_C['white'])
    for i, (m, c) in enumerate([("$1K/mes","3-5 clientes"),("$3K/mes","8-10"),("$10K/mes","20+ + team")]):
        box(s, Inches(0.5+i*4.2), Inches(2.5), Inches(3.8), Inches(2), INF_C['sec'], f"{m}\n\n{c}", 24)
    
    prs.save(f"{base}/02_5_Agencias.pptx")
    print("✅ 02_5_Agencias.pptx (INF CORREGIDA)")
    
    # 3. LUMIVERO
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    box(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), INF_C['g1'], "📊 Lumivero", 48)
    box(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), INF_C['g2'], "Software análisis de riesgo | vs @RISK $1,500+", 24)
    for i, (n, l) in enumerate([("$99-299","Precio"),("10","Distribuciones"),("1 mes","MVP")]):
        box(s, Inches(1+i*4), Inches(4), Inches(2.5), Inches(1.8), INF_C['sec'], f"{n}\n\n{l}", 32)
    
    # Slide 2: Comparativa TABLE (ARREGLADA)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "💰 Comparativa @RISK vs Lumivero", 36, True, INF_C['dark'])
    make_table(s, ["Característica", "@RISK", "Lumivero"], [
        ("Precio", "$1,500+", "$99-299"),
        ("Interfaz", "Excel Add-in", "Web moderna"),
        ("Curva aprendizaje", "Alta", "Baja"),
    ], Inches(0.5), Inches(2), Inches(12.3), Inches(2), lambda i: INF_C['g1'] if i==0 else RGBColor(245,240,255))
    
    # Slide 3: Features
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "✨ MVP Features", 36, True, INF_C['dark'])
    for i, f in enumerate(["🎲 Simulación Monte Carlo","📈 10 distribuciones","📊 Dashboard riesgos","🔔 Alertas","📉 Análisis sensibilidad","📥 Export Excel"]):
        txt(s, Inches(1), Inches(2+i*0.9), Inches(0.5), Inches(0.5), "✅", 24)
        txt(s, Inches(1.6), Inches(2+i*0.9), Inches(11), Inches(1), f, 18, False, INF_C['dark'])
    
    # Slide 4: Roadmap TABLE (ARREGLADA)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "📅 Roadmap", 36, True, INF_C['dark'])
    make_table(s, ["Fase", "Timeline", "Features"], [
        ("MVP", "Mes 1", "Simulación básica"),
        ("Basic", "Mes 2-3", "10 distribuciones + Dashboard"),
        ("Pro", "Mes 4-6", "API + Multi-user"),
        ("Enterprise", "Mes 7-12", "Excel + Cloud"),
    ], Inches(0.5), Inches(2), Inches(12.3), Inches(3.5), lambda i: INF_C['g1'] if i==0 else RGBColor(245,240,255))
    
    prs.save(f"{base}/03_Lumivero.pptx")
    print("✅ 03_Lumivero.pptx (INF CORREGIDA)")
    
    # 4. TRADING BOT
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    box(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), INF_C['g1'], "📈 Trading Bot", 48)
    box(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), INF_C['g2'], "Automatización 24/7", 24)
    for i, (n, l) in enumerate([("auto_trader.py","Script"),("15min","Intervalo"),("1hr","Por sesión")]):
        box(s, Inches(1+i*4), Inches(4), Inches(2.5), Inches(1.8), INF_C['sec'], f"{n}\n\n{l}", 32)
    
    # Slide 2: Estado
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "⏰ Estado del Sistema", 36, True, INF_C['dark'])
    for i, (n, st, t) in enumerate([("BoletinInversionDiario","ACTIVO ✅","9am L-V"),("Trading Bot Session","DISABLED ❌","cada 1h"),("Reanudar Lunes","ACTIVO ✅","Mar 23 14:00")]):
        box(s, Inches(0.5), Inches(2+i*1.6), Inches(2), Inches(0.8), INF_C['sec'], st, 14)
        txt(s, Inches(2.7), Inches(2.2+i*1.6), Inches(8), Inches(0.5), f"{n} — {t}", 18, False, INF_C['dark'])
    
    prs.save(f"{base}/04_Trading_Bot.pptx")
    print("✅ 04_Trading_Bot.pptx (INF CORREGIDA)")
    
    # 5. PLAN ACCION
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    
    # Slide 1
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = INF_C['g1']; sh.line.fill.background()
    box(s, Inches(0.5), Inches(0.8), Inches(12.3), Inches(1.5), INF_C['g1'], "🚀 Plan 2026", 48)
    box(s, Inches(0.5), Inches(2.5), Inches(12.3), Inches(1), INF_C['g2'], "Prioridades | Proyectos | Dinero", 24)
    
    # Slide 2: Proyectos TABLE (ARREGLADA)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "📋 Proyectos Activos", 36, True, INF_C['dark'])
    make_table(s, ["Proyecto", "Estado", "Próxima Acción"], [
        ("Lumivero", "En desarrollo", "Continuar MVP"),
        ("5 Agencias", "Documentado", "Elegir #1"),
        ("Trading Bot", "Pausado", "Reanudar Mar 23"),
        ("Entramado", "En ejecución", "Automatizaciones"),
    ], Inches(0.5), Inches(2), Inches(12.3), Inches(3), lambda i: INF_C['g1'] if i==0 else RGBColor(245,240,255))
    
    # Slide 3: Quick wins
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "💰 Quick Wins", 36, True, INF_C['dark'])
    for i, (t, w) in enumerate([("Ejecutar Agencia #1","Esta semana"),("Setup Trading Bot","Hoy"),("Landing + Outreach","2-3 días"),("Dashboard","3 horas")]):
        box(s, Inches(0.5), Inches(2+i*1.2), Inches(5.5), Inches(1), INF_C['g1'], t, 16)
        txt(s, Inches(6.2), Inches(2.3+i*1.2), Inches(6), Inches(0.5), w, 16, False, INF_C['sec'])
    
    # Slide 4: Cronograma TABLE (ARREGLADA)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, INF_C['white'])
    txt(s, Inches(2), Inches(0.5), Inches(10), Inches(0.8), "📅 Cronograma", 36, True, INF_C['dark'])
    make_table(s, ["Semana", "Acción", "Entregable"], [
        ("Esta semana", "Elegir agencia #1", "Decisión"),
        ("Esta semana", "Setup herramientas", "Botpress + Cuenta"),
        ("Semana 2", "Landing + Outreach", "10 leads"),
        ("Semana 3", "Cerrar primer cliente", "$297-797"),
        ("Mes 2", "3-5 clientes", "$1K-3K/mes"),
    ], Inches(0.5), Inches(2), Inches(12.3), Inches(4.5), lambda i: INF_C['g1'] if i==0 else RGBColor(245,240,255))
    
    prs.save(f"{base}/05_Plan_Accion.pptx")
    print("✅ 05_Plan_Accion.pptx (INF CORREGIDA)")
    
    print(f"\n🎉 VERSION INFORMAL CORREGIDA lista!")
    print(f"📁 {base}/")

if __name__ == "__main__":
    create_informal()
