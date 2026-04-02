#!/usr/bin/env python3
"""FORMAL CORREGIDO"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

C = {'pri': RGBColor(0, 51, 102), 'sec': RGBColor(0, 112, 192), 'white': RGBColor(255, 255, 255), 'gray': RGBColor(240, 240, 240), 'dark': RGBColor(0, 0, 0), 'dg': RGBColor(100, 100, 100)}

def make_table(slide, headers, data, left, top, w, h):
    t = slide.shapes.add_table(len(data)+1, len(headers), left, top, w, h).table
    for i, h_ in enumerate(headers):
        c = t.cell(0, i); c.text = h_; c.fill.solid(); c.fill.fore_color.rgb = C['pri']
        p = c.text_frame.paragraphs[0]; p.font.color.rgb = RGBColor(255,255,255); p.font.bold = True; p.font.size = Pt(10)
    for ri, row in enumerate(data):
        for ci, val in enumerate(row):
            c = t.cell(ri+1, ci); c.text = str(val); p = c.text_frame.paragraphs[0]; p.font.size = Pt(9)
            if ri % 2 == 0: c.fill.solid(); c.fill.fore_color.rgb = C['gray']

def sec_box(slide, l, t, w, h, title, items):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = C['gray']; s.line.color.rgb = C['pri']
    tb = slide.shapes.add_textbox(l+Inches(0.1), t+Inches(0.1), w-Inches(0.2), Inches(0.4))
    tf = tb.text_frame; p = tf.paragraphs[0]; p.text = title; p.font.size = Pt(12); p.font.bold = True; p.font.color.rgb = C['pri']
    content = "\n".join([f"• {item}" for item in items])
    cb = slide.shapes.add_textbox(l+Inches(0.15), t+Inches(0.5), w-Inches(0.3), h-Inches(0.6))
    tf = cb.text_frame; tf.word_wrap = True; p = tf.paragraphs[0]; p.text = content; p.font.size = Pt(10); p.font.color.rgb = C['dark']

def metric_box(slide, l, t, value, label, sub=""):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, Inches(2.8), Inches(1.8))
    s.fill.solid(); s.fill.fore_color.rgb = C['pri']; s.line.fill.background()
    v = slide.shapes.add_textbox(l, t+Inches(0.2), Inches(2.8), Inches(0.8))
    tf = v.text_frame; p = tf.paragraphs[0]; p.text = value; p.font.size = Pt(28); p.font.bold = True
    p.font.color.rgb = C['white']; p.alignment = PP_ALIGN.CENTER
    lb = slide.shapes.add_textbox(l, t+Inches(0.9), Inches(2.8), Inches(0.4))
    tf = lb.text_frame; p = tf.paragraphs[0]; p.text = label; p.font.size = Pt(11); p.font.bold = True
    p.font.color.rgb = RGBColor(200,220,240); p.alignment = PP_ALIGN.CENTER

def footer(slide, page, total):
    f = slide.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = f.text_frame; p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | {page}/{total}"; p.font.size = Pt(9); p.font.color.rgb = C['dg']

def bg(slide, color): slide.background.fill.solid(); slide.background.fill.fore_color.rgb = color

def hdr(slide, title, sub=""):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = C['pri']; sh.line.fill.background()
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.5), Inches(13.333), Inches(0.06))
    line.fill.solid(); line.fill.fore_color.rgb = C['sec']; line.line.fill.background()
    t = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame; p = tf.paragraphs[0]; p.text = title; p.font.size = Pt(28); p.font.bold = True; p.font.color.rgb = C['white']
    if sub:
        s = slide.shapes.add_textbox(Inches(0.5), Inches(1.05), Inches(12), Inches(0.4))
        tf = s.text_frame; p = tf.paragraphs[0]; p.text = sub; p.font.size = Pt(14); p.font.color.rgb = RGBColor(180,200,220)

def create_formal():
    base = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v/formal"
    os.makedirs(base, exist_ok=True)
    total = 5
    
    # 1. AI COMPANY - Title
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    sh.fill.solid(); sh.fill.fore_color.rgb = C['pri']; sh.line.fill.background()
    t = s.shapes.add_textbox(Inches(0.5), Inches(1), Inches(12), Inches(1)); tf = t.text_frame; p = tf.paragraphs[0]
    p.text = "SISTEMA AI COMPANY"; p.font.size = Pt(44); p.font.bold = True; p.font.color.rgb = C['white']
    sub = s.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.6)); tf = sub.text_frame; p = tf.paragraphs[0]
    p.text = "Arquitectura Multi-Agente | OpenClaw v2026.3.13"; p.font.size = Pt(20); p.font.color.rgb = RGBColor(180,200,220)
    for i, (v, l) in enumerate([("8","Agentes"),("200K","Tokens"),("MiniMax M2.7","Modelo")]):
        metric_box(s, Inches(0.5+i*4.2), Inches(4), v, l)
    footer(s, 1, total)
    prs.save(f"{base}/01_Sistema_AI_Company.pptx"); print("✅ 01 (1) Title (FORMAL)")
    
    # Executive Summary
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Resumen Ejecutivo", "Arquitectura general del sistema")
    sec_box(s, Inches(0.5), Inches(1.8), Inches(6), Inches(2.3), "PLATAFORMA", ["OpenClaw v2026.3.13","Gateway: localhost:18789","Canal: Telegram","Modo: Local loopback"])
    sec_box(s, Inches(6.8), Inches(1.8), Inches(6), Inches(2.3), "SEGURIDAD", ["Auth: Token mode","Allowlist: 1804498712","Tailscale: OFF","Trusted proxies: Empty"])
    sec_box(s, Inches(0.5), Inches(4.3), Inches(6), Inches(2.3), "MODELOS", ["MiniMax M2.7 (primary)","MiniMax M2.5 (backup)","Ollama qwen2.5-coder","Ollama qwen3-4b"])
    sec_box(s, Inches(6.8), Inches(4.3), Inches(6), Inches(2.3), "CANALES", ["Telegram: ACTIVO","Token: Configurado","DM Policy: Pairing","Streaming: Partial"])
    footer(s, 2, total)
    prs.save(f"{base}/01_Sistema_AI_Company.pptx"); print("✅ 01 (2) Executive (FORMAL)")
    
    # Agentes TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Red de Agentes", "Configuración de agentes del sistema")
    make_table(s, ["ID","Nombre","Modelo","Rol","Workspace"], [
        ("main","Main Agent","MiniMax-M2.7","Interface","workspace"),
        ("ceo","CEO Agent","MiniMax-M2.7","Strategic","agents/ceo"),
        ("planner","Planner Agent","MiniMax-M2.7","Planning","agents/planner"),
        ("research","Research Agent","MiniMax-M2.7","Research","agents/research"),
        ("dev","Dev Agent","Gemini Flash","Development","agents/dev"),
        ("landing","Landing Agent","Gemini Flash","Marketing","agents/landing"),
        ("reviewer","Reviewer Agent","MiniMax-M2.7","Quality","agents/reviewer"),
        ("trading","Trading Agent","MiniMax-M2.7","Trading","agents/trading"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(5))
    footer(s, 3, total)
    prs.save(f"{base}/01_Sistema_AI_Company.pptx"); print("✅ 01 (3) Agentes (FORMAL)")
    
    # 2. 5 AGENCIAS
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "5 Agencias de Ingresos", "Sistema Autonomous | Plan de monetización")
    make_table(s, ["#","Agencia","Nicho","Setup","Mensual","Revenue"], [
        ("1","Automatización","Restaurantes EC","$297-797","$47","$3K-10K/mes"),
        ("2","WhatsApp Bots","E-commerce EC","$197-997","$39","$2K-4K/mes"),
        ("3","SEO Local","Clínicas Dentales","$197-497","$47","$1K-3K/mes"),
        ("4","Video Editing","Restaurantes","$97-297","$97","$500-2K/mes"),
        ("5","Social Media","Salones Belleza","$197-497","$197","$1K-2K/mes"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(3.5))
    footer(s, 1, total)
    prs.save(f"{base}/02_5_Agencias.pptx"); print("✅ 02 (1) Agencias (FORMAL)")
    
    # Plan TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Plan de Implementación", "Semanas 1-4 para primer cliente")
    make_table(s, ["Semana","Días","Actividad","Entregable"], [
        ("1","D1-D2","Setup herramientas + Landing","Cuentas creadas"),
        ("1","D3-D4","Video demo + Outreach","Demo + 10 mensajes"),
        ("2","D5-D7","Respuesta leads + Calls","Leads + 3-5 calls"),
        ("3","D8-D14","Demo + Cierre","PRIMER CLIENTE"),
        ("4","D15-D21","Implementación + Testimonial","Caso éxito + Referrals"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(4.5))
    footer(s, 2, total)
    prs.save(f"{base}/02_5_Agencias.pptx"); print("✅ 02 (2) Plan (FORMAL)")
    
    # Escalamiento TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Modelo de Escalamiento", "Proyección de crecimiento mensual")
    make_table(s, ["Etapa","Meses","Clientes","Revenue","Estrategia"], [
        ("$1K/mes","Mes 1","3-5","$1K-2.5K","Outreach directo"),
        ("$3K/mes","Mes 2-3","8-10","$3K-5K","Partnerships"),
        ("$10K/mes","Mes 4-6","20+","$10K+","Team + Automatización"),
        ("$25K/mes","Mes 7-12","50+","$25K+","Agencia completa"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(3.5))
    footer(s, 3, total)
    prs.save(f"{base}/02_5_Agencias.pptx"); print("✅ 02 (3) Escalamiento (FORMAL)")
    
    # 3. LUMIVERO
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Lumivero", "Software de Análisis de Riesgo | MVP Development Plan")
    for i, (v, l, sl) in enumerate([("$99-299","Precio objetivo","vs $1,500+ @RISK"),("10","Distribuciones","Principales"),("1 mes","MVP Timeline","4 semanas")]):
        metric_box(s, Inches(0.5+i*4.2), Inches(1.8), v, l, sl)
    footer(s, 1, total)
    prs.save(f"{base}/03_Lumivero.pptx"); print("✅ 03 (1) Lumivero (FORMAL)")
    
    # Tech specs
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Especificaciones Técnicas", "Stack tecnológico del MVP")
    sec_box(s, Inches(0.5), Inches(1.8), Inches(6), Inches(2.3), "FRONTEND", ["React + TypeScript","TailwindCSS","Recharts","Vite","Luckysheet"])
    sec_box(s, Inches(6.8), Inches(1.8), Inches(6), Inches(2.3), "BACKEND", ["NestJS","Prisma ORM","SQLite","JWT Auth","REST API"])
    sec_box(s, Inches(0.5), Inches(4.3), Inches(6), Inches(2.3), "INFRA", ["Vercel/Netlify","Domain: lumivero.io","CI/CD: GitHub Actions"])
    sec_box(s, Inches(6.8), Inches(4.3), Inches(6), Inches(2.3), "SPREADSHEET", ["Luckysheet (seleccionado)","localhost:5173","~3.2MB bundle"])
    footer(s, 2, total)
    prs.save(f"{base}/03_Lumivero.pptx"); print("✅ 03 (2) Tech (FORMAL)")
    
    # Roadmap TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Roadmap de Desarrollo", "Fases de evolución del producto")
    make_table(s, ["Fase","Timeline","Features","Objetivo"], [
        ("MVP","Mes 1","Simulación básica + 5 distribuciones","Producto mínimo"),
        ("Basic","Mes 2-3","10 distribuciones + Dashboard","Versión comercial"),
        ("Pro","Mes 4-6","API + Multi-user","Clientes pagados"),
        ("Enterprise","Mes 7-12","Excel Add-in + Cloud","Mercado enterprise"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(3.5))
    footer(s, 3, total)
    prs.save(f"{base}/03_Lumivero.pptx"); print("✅ 03 (3) Roadmap (FORMAL)")
    
    # 4. TRADING BOT
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Trading Bot", "Automatización de Trading | Especificaciones")
    sec_box(s, Inches(0.5), Inches(1.8), Inches(6), Inches(2.3), "SCRIPT", ["auto_trader.py","~/Proyectos/TradingBot/scripts/","Intervalo: 15 min","Status: PAUSADO"])
    sec_box(s, Inches(6.8), Inches(1.8), Inches(6), Inches(2.3), "CONFIG", ["python3 auto_trader.py","--interval 15 --hours 1","Model: M2.5","Timeout: 1800s"])
    sec_box(s, Inches(0.5), Inches(4.3), Inches(6), Inches(2.3), "RIESGO", ["Safety first","No trading sin confirmación","Research previo obligatorio"])
    footer(s, 1, total)
    prs.save(f"{base}/04_Trading_Bot.pptx"); print("✅ 04 (1) Trading (FORMAL)")
    
    # Estado TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Estado del Sistema", "Métricas de rendimiento")
    make_table(s, ["Job","Schedule","Estado","Last Run","Duration","Status"], [
        ("BoletinInversionDiario","0 9 * * 1-5","ACTIVO","-","-","-"),
        ("Trading Bot Session","every 1h","DISABLED","1773877225360","268s","OK"),
        ("Trading Bot Reanudar","2026-03-23 14:00","ACTIVO","-","-","-"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(2.5))
    footer(s, 2, total)
    prs.save(f"{base}/04_Trading_Bot.pptx"); print("✅ 04 (2) Estado (FORMAL)")
    
    # 5. PLAN ACCION
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Plan de Acción 2026", "Prioridades | Proyectos | Cronograma")
    make_table(s, ["Proyecto","Estado","Priority","Próxima Acción","Timeline"], [
        ("Lumivero","En desarrollo","ALTA","Continuar MVP","1 mes"),
        ("5 Agencias","Documentado","ALTA","Elegir #1","Esta semana"),
        ("Trading Bot","Pausado","MEDIA","Reanudar Mar 23","Mar 23"),
        ("Entramado","En ejecución","MEDIA","Automatizaciones","Continuo"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(3))
    footer(s, 1, total)
    prs.save(f"{base}/05_Plan_Accion.pptx"); print("✅ 05 (1) Plan (FORMAL)")
    
    # Mejoras TABLE
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    s = prs.slides.add_slide(prs.slide_layouts[6]); bg(s, C['white'])
    hdr(s, "Mejoras Implementadas", "Optimizaciones 2026-03-21")
    make_table(s, ["Mejora","Descripción","Impacto","Estado"], [
        ("MEMORY.md","Memoria largo plazo","Continuidad","COMPLETADO"),
        ("BOOTSTRAP.md","Setup flag","Sistema limpio","COMPLETADO"),
        ("IDENTITY.md","Nombre: Aurus","Identidad","COMPLETADO"),
        ("Agentes → M2.7","Migración","Mejor rendimiento","COMPLETADO"),
        ("Git commit","56 archivos","Historial seguro","COMPLETADO"),
        ("Disenador","Pendiente","Recurso","PENDIENTE"),
    ], Inches(0.5), Inches(1.8), Inches(12.3), Inches(4.5))
    footer(s, 2, total)
    prs.save(f"{base}/05_Plan_Accion.pptx"); print("✅ 05 (2) Mejoras (FORMAL)")
    
    print(f"\n🎉 VERSION FORMAL CORREGIDA lista!"); print(f"📁 {base}/")

if __name__ == "__main__": create_formal()
