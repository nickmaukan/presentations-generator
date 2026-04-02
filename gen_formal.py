#!/usr/bin/env python3
"""VERSION FORMAL - Simple and correct"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

C = {'primary': RGBColor(0, 51, 102), 'secondary': RGBColor(0, 112, 192), 
     'accent': RGBColor(192, 80, 77), 'dark': RGBColor(0, 0, 0),
     'white': RGBColor(255, 255, 255), 'gray': RGBColor(240, 240, 240), 'darkgray': RGBColor(100, 100, 100)}

def bg(slide, color): 
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color

def create_formal():
    base = "/Users/nickmaukan/.openclaw/workspace/presentaciones_3v/formal"
    os.makedirs(base, exist_ok=True)
    total = 5
    
    # =====================
    # 1. SISTEMA AI COMPANY
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(3.5))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['primary']
    shape.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1), Inches(12), Inches(1))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "SISTEMA AI COMPANY"
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    sub = s.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.6))
    tf = sub.text_frame
    p = tf.paragraphs[0]
    p.text = "Arquitectura Multi-Agente | OpenClaw v2026.3.13"
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    # Metrics
    for i, (v, l) in enumerate([("8", "Agentes"), ("200K", "Tokens"), ("MiniMax M2.7", "Modelo")]):
        box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5 + i*4.2), Inches(4), Inches(2.8), Inches(1.8))
        box.fill.solid()
        box.fill.fore_color.rgb = C['primary']
        box.line.fill.background()
        
        num = s.shapes.add_textbox(Inches(0.5 + i*4.2), Inches(4.2), Inches(2.8), Inches(0.8))
        tf = num.text_frame
        p = tf.paragraphs[0]
        p.text = v
        p.font.size = Pt(28)
        p.font.bold = True
        p.font.color.rgb = C['white']
        p.alignment = PP_ALIGN.CENTER
        
        lab = s.shapes.add_textbox(Inches(0.5 + i*4.2), Inches(5), Inches(2.8), Inches(0.4))
        tf = lab.text_frame
        p = tf.paragraphs[0]
        p.text = l
        p.font.size = Pt(11)
        p.font.color.rgb = RGBColor(200, 220, 240)
        p.alignment = PP_ALIGN.CENTER
    
    # Footer
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 1/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    # Slide 2: Executive Summary
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    # Header
    hdr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = C['primary']
    hdr.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Resumen Ejecutivo"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(12), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Arquitectura general del sistema"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    # Sections
    sections = [
        ("PLATAFORMA", ["OpenClaw v2026.3.13", "Gateway: localhost:18789", "Canal: Telegram"]),
        ("SEGURIDAD", ["Auth: Token mode", "Allowlist: 1804498712", "Tailscale: OFF"]),
        ("MODELOS", ["MiniMax M2.7 (primary)", "MiniMax M2.5 (backup)", "Ollama qwen2.5-coder"]),
        ("CANALES", ["Telegram: ACTIVO", "DM Policy: Pairing", "Streaming: Partial"])
    ]
    
    for i, (title, items) in enumerate(sections):
        row, col = i // 2, i % 2
        left = Inches(0.5 + col * 6.5)
        top = Inches(1.8 + row * 2.5)
        
        box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(6), Inches(2.3))
        box.fill.solid()
        box.fill.fore_color.rgb = C['gray']
        box.line.color.rgb = C['primary']
        
        t = s.shapes.add_textbox(left + Inches(0.2), top + Inches(0.1), Inches(5.6), Inches(0.4))
        tf = t.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = C['primary']
        
        content = "\n".join([f"• {item}" for item in items])
        c = s.shapes.add_textbox(left + Inches(0.2), top + Inches(0.5), Inches(5.6), Inches(1.8))
        tf = c.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = content
        p.font.size = Pt(11)
        p.font.color.rgb = C['dark']
    
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 2/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    # Slide 3: Agentes Table
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    hdr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = C['primary']
    hdr.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Red de Agentes"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(12), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Configuración de agentes del sistema"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    table = s.shapes.add_table(9, 5, Inches(0.5), Inches(1.8), Inches(12.3), Inches(5)).table
    
    headers = ["ID", "Nombre", "Modelo", "Rol", "Workspace"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['primary']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(11)
    
    data = [["main", "Main Agent", "MiniMax-M2.7", "Interface", "workspace"],
            ["ceo", "CEO Agent", "MiniMax-M2.7", "Strategic", "agents/ceo"],
            ["planner", "Planner Agent", "MiniMax-M2.7", "Planning", "agents/planner"],
            ["research", "Research Agent", "MiniMax-M2.7", "Research", "agents/research"],
            ["dev", "Dev Agent", "Gemini Flash", "Development", "agents/dev"],
            ["landing", "Landing Agent", "Gemini Flash", "Marketing", "agents/landing"],
            ["reviewer", "Reviewer Agent", "MiniMax-M2.7", "Quality", "agents/reviewer"],
            ["trading", "Trading Agent", "MiniMax-M2.7", "Trading", "agents/trading"]]
    
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(10)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C['gray']
    
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 3/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    prs.save(f"{base}/01_Sistema_AI_Company.pptx")
    print("✅ 01_Sistema_AI_Company.pptx (FORMAL)")
    
    # =====================
    # 2. 5 AGENCIAS
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    hdr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = C['primary']
    hdr.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "5 Agencias de Ingresos"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(12), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Sistema Autonomous | Plan de monetización"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    table = s.shapes.add_table(6, 6, Inches(0.5), Inches(1.8), Inches(12.3), Inches(3.5)).table
    
    headers = ["#", "Agencia", "Nicho", "Setup", "Mensual", "Revenue"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['primary']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(10)
    
    data = [["1", "Automatización", "Restaurantes EC", "$297-797", "$47", "$3K-10K/mes"],
            ["2", "WhatsApp Bots", "E-commerce EC", "$197-997", "$39", "$2K-4K/mes"],
            ["3", "SEO Local", "Clínicas Dentales", "$197-497", "$47", "$1K-3K/mes"],
            ["4", "Video Editing", "Restaurantes", "$97-297", "$97", "$500-2K/mes"],
            ["5", "Social Media", "Salones Belleza", "$197-497", "$197", "$1K-2K/mes"]]
    
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(9)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C['gray']
    
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 1/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    prs.save(f"{base}/02_5_Agencias.pptx")
    print("✅ 02_5_Agencias.pptx (FORMAL)")
    
    # =====================
    # 3. LUMIVERO
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    hdr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = C['primary']
    hdr.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Lumivero"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(12), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Software de Análisis de Riesgo | MVP Development Plan"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    for i, (v, l, sl) in enumerate([("$99-299", "Precio objetivo", "vs $1,500+ @RISK"), ("10", "Distribuciones", "Principales"), ("1 mes", "MVP Timeline", "4 semanas")]):
        left = Inches(0.5 + i*4.2)
        
        box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, Inches(2), Inches(2.8), Inches(1.8))
        box.fill.solid()
        box.fill.fore_color.rgb = C['primary']
        box.line.fill.background()
        
        num = s.shapes.add_textbox(left, Inches(2.2), Inches(2.8), Inches(0.8))
        tf = num.text_frame
        p = tf.paragraphs[0]
        p.text = v
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = C['white']
        p.alignment = PP_ALIGN.CENTER
        
        lab = s.shapes.add_textbox(left, Inches(3), Inches(2.8), Inches(0.4))
        tf = lab.text_frame
        p = tf.paragraphs[0]
        p.text = l
        p.font.size = Pt(11)
        p.font.color.rgb = RGBColor(200, 220, 240)
        p.alignment = PP_ALIGN.CENTER
        
        sub_lab = s.shapes.add_textbox(left, Inches(3.4), Inches(2.8), Inches(0.4))
        tf = sub_lab.text_frame
        p = tf.paragraphs[0]
        p.text = sl
        p.font.size = Pt(9)
        p.font.color.rgb = RGBColor(180, 200, 220)
        p.alignment = PP_ALIGN.CENTER
    
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 1/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    prs.save(f"{base}/03_Lumivero.pptx")
    print("✅ 03_Lumivero.pptx (FORMAL)")
    
    # =====================
    # 4. TRADING BOT
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    hdr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = C['primary']
    hdr.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Trading Bot"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(12), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Automatización de Trading | Especificaciones"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    sections = [
        ("SCRIPT", ["auto_trader.py", "~/Proyectos/TradingBot/scripts/", "Intervalo: 15 min", "Status: PAUSADO"]),
        ("CONFIG", ["python3 auto_trader.py", "--interval 15 --hours 1", "Model: M2.5", "Timeout: 1800s"]),
        ("RIESGO", ["Safety first", "No trading sin confirmación", "Research previo obligatorio"])
    ]
    
    for i, (title, items) in enumerate(sections):
        left = Inches(0.5 + i*4.2)
        top = Inches(2)
        
        box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(4), Inches(3))
        box.fill.solid()
        box.fill.fore_color.rgb = C['gray']
        box.line.color.rgb = C['primary']
        
        t = s.shapes.add_textbox(left + Inches(0.2), top + Inches(0.1), Inches(3.6), Inches(0.4))
        tf = t.text_frame
        p = tf.paragraphs[0]
        p.text = title
        p.font.size = Pt(12)
        p.font.bold = True
        p.font.color.rgb = C['primary']
        
        content = "\n".join([f"• {item}" for item in items])
        c = s.shapes.add_textbox(left + Inches(0.2), top + Inches(0.5), Inches(3.6), Inches(2.5))
        tf = c.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = content
        p.font.size = Pt(11)
        p.font.color.rgb = C['dark']
    
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 1/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    prs.save(f"{base}/04_Trading_Bot.pptx")
    print("✅ 04_Trading_Bot.pptx (FORMAL)")
    
    # =====================
    # 5. PLAN DE ACCIÓN
    # =====================
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    
    hdr = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.5))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = C['primary']
    hdr.line.fill.background()
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Plan de Acción 2026"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    t = s.shapes.add_textbox(Inches(0.5), Inches(1.1), Inches(12), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = "Prioridades | Proyectos | Cronograma"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    table = s.shapes.add_table(5, 5, Inches(0.5), Inches(1.8), Inches(12.3), Inches(3)).table
    
    headers = ["Proyecto", "Estado", "Priority", "Próxima Acción", "Timeline"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['primary']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(10)
    
    data = [["Lumivero", "En desarrollo", "ALTA", "Continuar MVP", "1 mes"],
            ["5 Agencias", "Documentado", "ALTA", "Elegir #1", "Esta semana"],
            ["Trading Bot", "Pausado", "MEDIA", "Reanudar Mar 23", "Mar 23"],
            ["Entramado", "En ejecución", "MEDIA", "Automatizaciones", "Continuo"]]
    
    for row_idx, row_data in enumerate(data):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = cell_data
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(10)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C['gray']
    
    foot = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = foot.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | 1/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']
    
    prs.save(f"{base}/05_Plan_Accion.pptx")
    print("✅ 05_Plan_Accion.pptx (FORMAL)")
    
    print(f"\n🎉 ¡Todas las versiones FORMALES creadas!")
    print(f"📁 {base}/")

if __name__ == "__main__":
    create_formal()
