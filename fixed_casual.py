#!/usr/bin/env python3
"""CASUAL CORREGIDO"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

C = {'g1': RGBColor(52, 152, 219), 'g2': RGBColor(46, 204, 113), 'pri': RGBColor(0, 150, 199), 'sec': RGBColor(0, 199, 130), 'white': RGBColor(255, 255, 255), 'light': RGBColor(245, 248, 250), 'dark': RGBColor(33, 37, 41)}

def make_table(slide, headers, data, left, top, w, h):
    t = slide.shapes.add_table(len(data)+1, len(headers), left, top, w, h).table
    for i, h_ in enumerate(headers):
        c = t.cell(0, i); c.text = h_; c.fill.solid(); c.fill.fore_color.rgb = C['pri']
        p = c.text_frame.paragraphs[0]; p.font.color.rgb = RGBColor(255,255,255); p.font.bold = True; p.font.size = Pt(11)
    for ri, row in enumerate(data):
        for ci, val in enumerate(row):
            c = t.cell(ri+1, ci); c.text = str(val); p = c.text_frame.paragraphs[0]; p.font.size = Pt(10)
            if ri % 2 == 0: c.fill.solid(); c.fill.fore_color.rgb = C['light']

def hdr(slide, title, sub=""):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.8))
    sh.fill.solid(); sh.fill.fore_color.rgb = C['g1']; sh.line.fill.background()
    t = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12), Inches(0.8))
    tf = t.text_frame; p = tf.paragraphs[0]; p.text = title; p.font.size = Pt(32); p.font.bold = True; p.font.color.rgb = C['white']
    if sub:
        s = slide.shapes.add_textbox(Inches(0.5), Inches(1.15), Inches(12), Inches(0.5))
        tf = s.text_frame; p = tf.paragraphs[0]; p.text = sub; p.font.size = Pt(16); p.font.color.rgb = RGBColor(200,230,255)

def box(slide, l, t, w, h, color, text, size=14):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = color; s.line.fill.background()
    tf = s.text_frame; tf.word_wrap = True; p = tf.paragraphs[0]; p.text = text; p.font.size = Pt(size)
    p.font.bold = True; p.font.color.rgb = RGBColor(255,255,255); p.alignment = PP_ALIGN.CENTER

def stat(slide, l, t, num, label):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, Inches(3.5), Inches(2))
    s.fill.solid(); s.fill.fore_color.rgb = C['pri']; s.line.fill.background()
    n = slide.shapes.add_textbox(l, t+Inches(0.3), Inches(3.5), Inches(0.8))
    tf = n.text_frame; p = tf.paragraphs[0]; p.text = num; p.font.size = Pt(32); p.font.bold = True
    p.font.color.rgb = C['white']; p.alignment = PP_ALIGN.CENTER
    lb = slide.shapes.add_textbox(l, t+Inches(0.9), Inches(3.5), Inches(0.4))
    tf = lb.text_frame; p = tf.paragraphs[0]; p.text = label; p.font.size = Pt(12)
    p.font.color.rgb = RGBColor(200,230,255); p.alignment = PP_ALIGN.CENTER

def bg(slide, color): slide.background.fill.solid(); slide.background.fill.fore_color.rgb = color

def create_casual():
    base = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v/casual"
    os.makedirs(base, exist_ok=True)
    
    # 1. AI COMPANY
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Sistema AI Company", "Arquitectura Multi-Agente | OpenClaw v2026.3.13")
    for i, (n, l) in enumerate([("8","Agentes"),("200K","Tokens"),("MiniMax M2.7","Modelo")]):
        stat(s, Inches(1+i*4), Inches(2.8), n, l)
    prs.save(f"{base}/01_Sistema_AI_Company.pptx"); print("✅ 01_Sistema_AI_Company.pptx (CASUAL)")
    
    # 2. Agentes TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Red de Agentes", "Cada agente con rol específico")
    make_table(s, ["Agente","Modelo","Rol","Workspace"], [
        ("main","MiniMax-M2.7","Interface","workspace"),
        ("ceo","MiniMax-M2.7","Strategic","agents/ceo"),
        ("planner","MiniMax-M2.7","Planning","agents/planner"),
        ("research","MiniMax-M2.7","Research","agents/research"),
        ("dev","Gemini Flash","Development","agents/dev"),
        ("landing","Gemini Flash","Marketing","agents/landing"),
        ("reviewer","MiniMax-M2.7","Quality","agents/reviewer"),
        ("trading","MiniMax-M2.7","Trading","agents/trading"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(4.5))
    prs.save(f"{base}/01_Sistema_AI_Company.pptx"); print("✅ 01 (2) Agentes (CASUAL)")
    
    # 3. Workflow
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Company Flow", "Workflow principal de ejecución")
    t = s.shapes.add_textbox(Inches(0.5), Inches(2.3), Inches(12.3), Inches(0.6))
    tf = t.text_frame; p = tf.paragraphs[0]
    p.text = "CEO → Planner → Research → Dev/Landing/Trading → Reviewer → CEO → Memory"
    p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = C['pri']
    steps = [("1_INITIATE","CEO interpreta"),("2_PLAN","Planner descompone"),("3_RESEARCH","Investigación"),("4_EXECUTE","Implementación"),("5_REVIEW","Validación"),("6_ITERATE","Correcciones"),("7_FINALIZE","Aprobación"),("8_MEMORY","Actualiza MEM")]
    for i, (n, d) in enumerate(steps):
        row, col = i//4, i%4
        box(s, Inches(0.5+col*3.2), Inches(3.3+row*1.8), Inches(3), Inches(1.5), C['g1'] if i%2==0 else C['g2'], f"{n}\n\n{d}", 11)
    prs.save(f"{base}/01_Sistema_AI_Company.pptx"); print("✅ 01 (3) Workflow (CASUAL)")
    
    # 2. 5 AGENCIAS
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "5 Agencias de Ingresos", "Sistema Autonomous | Generación rápida de cashflow")
    make_table(s, ["#","Agencia","Nicho","Setup","Mensual","Revenue"], [
        ("1","Automatización","Restaurantes EC","$297-797","$47","$3K-10K/mes"),
        ("2","WhatsApp Bots","E-commerce EC","$197-997","$39","$2K-4K/mes"),
        ("3","SEO Local","Clínicas Dentales","$197-497","$47","$1K-3K/mes"),
        ("4","Video Editing","Restaurantes","$97-297","$97","$500-2K/mes"),
        ("5","Social Media","Salones Belleza","$197-497","$197","$1K-2K/mes"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(3.5))
    prs.save(f"{base}/02_5_Agencias.pptx"); print("✅ 02_5_Agencias.pptx (CASUAL)")
    
    # Plan 7 dias
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Plan 7 Días", "Primer cliente en una semana")
    for i, (d, t) in enumerate([("DÍA 1","Setup + Landing"),("DÍA 2","Demo + Outreach"),("DÍA 3","Leads + Calls"),("DÍA 4-5","Demo + Close"),("DÍA 6-7","Testimonial")]):
        box(s, Inches(0.5+i*2.5), Inches(2.5), Inches(2.3), Inches(1.5), C['g1'] if i%2==0 else C['g2'], f"{d}\n{t}", 12)
    prs.save(f"{base}/02_5_Agencias.pptx"); print("✅ 02 (2) Plan 7dias (CASUAL)")
    
    # Escalamiento
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Plan de Escalamiento", "Cómo crecer mes a mes")
    make_table(s, ["Etapa","Clientes","Revenue","Estrategia"], [
        ("$1K/mes","3-5","$1K-2.5K","Outreach directo"),
        ("$3K/mes","8-10","$3K-5K","Partnerships"),
        ("$10K/mes","20+","$10K+","Team + Automatización"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(2))
    prs.save(f"{base}/02_5_Agencias.pptx"); print("✅ 02 (3) Escalamiento (CASUAL)")
    
    # 3. LUMIVERO
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Lumivero", "Software de Análisis de Riesgo | MVP Development Plan")
    for i, (v, l, sl) in enumerate([("$99-299","Precio objetivo","vs $1,500+ @RISK"),("10","Distribuciones","Principales"),("1 mes","MVP Timeline","4 semanas")]):
        stat(s, Inches(0.5+i*4.2), Inches(2.2), v, l)
    prs.save(f"{base}/03_Lumivero.pptx"); print("✅ 03_Lumivero.pptx (CASUAL)")
    
    # Comparativa TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Especificaciones Técnicas", "Stack tecnológico del MVP")
    make_table(s, ["Característica","@RISK","Lumivero"], [
        ("Precio","$1,500+","$99-299"),
        ("Interfaz","Excel Add-in","Web moderna"),
        ("Curva aprendizaje","Alta","Baja"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(2))
    prs.save(f"{base}/03_Lumivero.pptx"); print("✅ 03 (2) Especificaciones (CASUAL)")
    
    # Roadmap TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Roadmap de Desarrollo", "Fases de evolución del producto")
    make_table(s, ["Fase","Timeline","Features"], [
        ("MVP","Mes 1","Simulación básica + 5 distribuciones"),
        ("Basic","Mes 2-3","10 distribuciones + Dashboard + Export"),
        ("Pro","Mes 4-6","API + Multi-user + Analytics"),
        ("Enterprise","Mes 7-12","Excel Add-in + Cloud + Integrations"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(3.5))
    prs.save(f"{base}/03_Lumivero.pptx"); print("✅ 03 (3) Roadmap (CASUAL)")
    
    # 4. TRADING BOT
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Trading Bot", "Automatización de Trading | auto_trader.py")
    for i, (n, l) in enumerate([("auto_trader.py","Script"),("15 min","Intervalo"),("1 hora","Por sesión")]):
        stat(s, Inches(1+i*4), Inches(2.5), n, l)
    prs.save(f"{base}/04_Trading_Bot.pptx"); print("✅ 04_Trading_Bot.pptx (CASUAL)")
    
    # Estado TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Estado del Sistema", "Jobs activos y métricas")
    make_table(s, ["Job","Schedule","Estado","Última/Ejecución"], [
        ("BoletinInversionDiario","0 9 * * 1-5","ACTIVO","Lunes 9am"),
        ("Trading Bot Session","cada 1h","DISABLED","-"),
        ("Trading Bot Reanudar","2026-03-23 14:00","ACTIVO","Mar 23 14:00"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(2.5))
    prs.save(f"{base}/04_Trading_Bot.pptx"); print("✅ 04 (2) Estado (CASUAL)")
    
    # 5. PLAN ACCION
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Plan de Acción 2026", "Prioridades | Proyectos | Cronograma")
    make_table(s, ["Proyecto","Estado","Priority","Próxima Acción"], [
        ("Lumivero","En desarrollo","ALTA","Continuar MVP"),
        ("5 Agencias","Documentado","ALTA","Elegir #1 y ejecutar"),
        ("Trading Bot","Pausado","MEDIA","Reanudar Mar 23"),
        ("Entramado","En ejecución","MEDIA","Automatizaciones"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(3))
    prs.save(f"{base}/05_Plan_Accion.pptx"); print("✅ 05_Plan_Accion.pptx (CASUAL)")
    
    # Cronograma TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['light'])
    hdr(s, "Cronograma Sugerido", "Semanas de ejecución")
    make_table(s, ["Semana","Acción","Entregable"], [
        ("Esta semana","Elegir agencia #1","Decisión"),
        ("Esta semana","Setup herramientas","Botpress + Cuenta"),
        ("Semana 2","Landing + Outreach","10 leads"),
        ("Semana 3","Cerrar primer cliente","$297-797"),
        ("Mes 2","3-5 clientes","$1K-3K/mes"),
    ], Inches(0.5), Inches(2.2), Inches(12.3), Inches(3.5))
    prs.save(f"{base}/05_Plan_Accion.pptx"); print("✅ 05 (2) Cronograma (CASUAL)")
    
    print(f"\n🎉 VERSION CASUAL CORREGIDA lista!"); print(f"📁 {base}/")

if __name__ == "__main__": create_casual()
