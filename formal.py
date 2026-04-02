#!/usr/bin/env python3
"""VERSION FORMAL - Corporativo, datos, charts, serio"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import os

C = {
    'primary': RGBColor(0, 51, 102),       # Navy
    'secondary': RGBColor(0, 112, 192),    # Corporate blue
    'accent': RGBColor(192, 80, 77),        # Muted red
    'dark': RGBColor(0, 0, 0),
    'white': RGBColor(255, 255, 255),
    'gray': RGBColor(240, 240, 240),
    'darkgray': RGBColor(100, 100, 100),
}

def bg(slide, color): 
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = color

def header(slide, title, subtitle=""):
    # Header bar
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.8))
    shape.fill.solid()
    shape.fill.fore_color.rgb = C['primary']
    shape.line.fill.background()
    
    # Accent line
    line = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.8), Inches(13.333), Inches(0.08))
    line.fill.solid()
    line.fill.fore_color.rgb = C['secondary']
    line.line.fill.background()
    
    # Title
    t = s.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(12), Inches(0.8))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = C['white']
    
    # Subtitle
    if subtitle:
        s = s.shapes.add_textbox(Inches(0.5), Inches(1.15), Inches(12), Inches(0.5))
        tf = s.text_frame
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(180, 200, 220)

def footer(slide, page_num, total):
    f = s.shapes.add_textbox(Inches(0.5), Inches(7.1), Inches(12.3), Inches(0.3))
    tf = f.text_frame
    p = tf.paragraphs[0]
    p.text = f"CONFIDENTIAL | AI Company System | {page_num}/{total}"
    p.font.size = Pt(9)
    p.font.color.rgb = C['darkgray']

def section_box(slide, left, top, w, h, title, items):
    # Box
    s = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = C['gray']
    s.line.color.rgb = C['primary']
    
    # Title
    t = s.shapes.add_textbox(left + Inches(0.1), top + Inches(0.1), w - Inches(0.2), Inches(0.4))
    tf = t.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C['primary']
    
    # Items
    item_text = "\n".join([f"• {item}" for item in items])
    i = s.shapes.add_textbox(left + Inches(0.15), top + Inches(0.5), w - Inches(0.3), h - Inches(0.6))
    tf = i.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = item_text
    p.font.size = Pt(10)
    p.font.color.rgb = C['dark']

def metric_box(slide, left, top, value, label, sublabel=""):
    # Box
    s = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(2.8), Inches(1.8))
    s.fill.solid()
    s.fill.fore_color.rgb = C['primary']
    s.line.fill.background()
    
    # Value
    v = s.shapes.add_textbox(left, top + Inches(0.2), Inches(2.8), Inches(0.8))
    tf = v.text_frame
    p = tf.paragraphs[0]
    p.text = value
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = C['white']
    p.alignment = PP_ALIGN.CENTER
    
    # Label
    l = s.shapes.add_textbox(left, top + Inches(0.9), Inches(2.8), Inches(0.4))
    tf = l.text_frame
    p = tf.paragraphs[0]
    p.text = label
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = RGBColor(200, 220, 240)
    p.alignment = PP_ALIGN.CENTER
    
    if sublabel:
        sl = s.shapes.add_textbox(left, top + Inches(1.25), Inches(2.8), Inches(0.4))
        tf = sl.text_frame
        p = tf.paragraphs[0]
        p.text = sublabel
        p.font.size = Pt(9)
        p.font.color.rgb = RGBColor(180, 200, 220)
        p.alignment = PP_ALIGN.CENTER

def data_table(slide, headers, rows, left, top, w, h):
    cols = len(headers)
    table = s.shapes.add_table(len(rows)+1, cols, left, top, w, h).table
    
    # Header
    for i, h_ in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h_
        cell.fill.solid()
        cell.fill.fore_color.rgb = C['primary']
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = C['white']
        p.font.bold = True
        p.font.size = Pt(10)
    
    # Data
    for row_idx, row_data in enumerate(rows):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = str(cell_data)
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(9)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = C['gray']

def create_all_formal():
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
    
    # Big header
    shape = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(4))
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
    
    s_box = s.shapes.add_textbox(Inches(0.5), Inches(2), Inches(12), Inches(0.6))
    tf = s_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Arquitectura Multi-Agente | OpenClaw v2026.3.13"
    p.font.size = Pt(20)
    p.font.color.rgb = RGBColor(180, 200, 220)
    
    # Metrics
    metrics = [("8", "Agentes"), ("200K", "Tokens"), ("MiniMax M2.7", "Modelo")]
    for i, (v, l) in enumerate(metrics):
        metric_box(s, Inches(0.5 + i*4.2), Inches(4.5), v, l)
    
    footer(s, 1, total)
    
    # Slide 2: Executive Summary
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Resumen Ejecutivo", "Arquitectura general del sistema")
    
    section_box(s, Inches(0.5), Inches(2.2), Inches(6), Inches(2.3), "PLATAFORMA", 
                ["OpenClaw v2026.3.13", "Gateway: localhost:18789", "Canal: Telegram", "Modo: Local loopback"])
    
    section_box(s, Inches(6.8), Inches(2.2), Inches(6), Inches(2.3), "SEGURIDAD",
                ["Auth: Token mode", "Allowlist: 1804498712", "Tailscale: OFF", "Trusted proxies: Empty"])
    
    section_box(s, Inches(0.5), Inches(4.7), Inches(6), Inches(2.3), "MODELOS",
                ["MiniMax M2.7 (primary)", "MiniMax M2.5 (backup)", "Ollama qwen2.5-coder", "Ollama qwen3-4b"])
    
    section_box(s, Inches(6.8), Inches(4.7), Inches(6), Inches(2.3), "CANALES",
                ["Telegram: ACTIVO", "Token: Configurado", "DM Policy: Pairing", "Streaming: Partial"])
    
    footer(s, 2, total)
    
    # Slide 3: Agentes
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Red de Agentes", "Configuración de agentes del sistema")
    
    data_table(s, ["ID", "Nombre", "Modelo", "Rol", "Workspace"],
               [["main", "Main Agent", "MiniMax-M2.7", "Interface", "workspace"],
                ["ceo", "CEO Agent", "MiniMax-M2.7", "Strategic", "agents/ceo"],
                ["planner", "Planner Agent", "MiniMax-M2.7", "Planning", "agents/planner"],
                ["research", "Research Agent", "MiniMax-M2.7", "Research", "agents/research"],
                ["dev", "Dev Agent", "Gemini Flash", "Development", "agents/dev"],
                ["landing", "Landing Agent", "Gemini Flash", "Marketing", "agents/landing"],
                ["reviewer", "Reviewer Agent", "MiniMax-M2.7", "Quality", "agents/reviewer"],
                ["trading", "Trading Agent", "MiniMax-M2.7", "Trading", "agents/trading"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(4.5))
    
    footer(s, 3, total)
    
    # Slide 4: Workflow
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Company Flow", "Workflow de orquestación de agentes")
    
    # Flow description
    flow = s.shapes.add_textbox(Inches(0.5), Inches(2.2), Inches(12.3), Inches(0.6))
    tf = flow.text_frame
    p = tf.paragraphs[0]
    p.text = "CEO → Planner → Research → Dev/Landing/Trading → Reviewer → CEO → Memory Update"
    p.font.size = Pt(14)
    p.font.bold = True
    p.font.color.rgb = C['primary']
    
    steps = [
        ("1_INITIATE", "CEO interpreta request y delega"),
        ("2_PLAN", "Planner descompone tareas"),
        ("3_RESEARCH", "Investigación previa a ejecución"),
        ("4_EXECUTE", "Implementación técnica"),
        ("5_REVIEW", "Validación por Reviewer"),
        ("6_ITERATE", "Correcciones si necesario"),
        ("7_FINALIZE", "Aprobación final CEO"),
        ("8_MEMORY", "Actualización MEMORY.md")
    ]
    
    for i, (num, desc) in enumerate(steps):
        row, col = i // 4, i % 4
        left = Inches(0.5 + col * 3.2)
        top = Inches(3 + row * 2)
        
        s_box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(3), Inches(1.8))
        s_box.fill.solid()
        s_box.fill.fore_color.rgb = C['gray']
        s_box.line.color.rgb = C['primary']
        
        n = s.shapes.add_textbox(left + Inches(0.1), top + Inches(0.1), Inches(2.8), Inches(0.4))
        tf = n.text_frame
        p = tf.paragraphs[0]
        p.text = num
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C['secondary']
        
        d = s.shapes.add_textbox(left + Inches(0.1), top + Inches(0.5), Inches(2.8), Inches(1.2))
        tf = d.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = desc
        p.font.size = Pt(10)
        p.font.color.rgb = C['dark']
    
    footer(s, 4, total)
    
    # Slide 5: Cron Jobs
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Tareas Programadas", "Jobs activos y configuración cron")
    
    data_table(s, ["Job ID", "Nombre", "Schedule", "Estado", "Próxima Ejecución"],
               [["bd54db35", "BoletinInversionDiario", "0 9 * * 1-5", "ACTIVO", "Lunes 9am"],
                ["77d37065", "Trading Bot Session", "cada 1h", "DISABLED", "-"],
                ["570e90ee", "Trading Bot Reanudar", "2026-03-23 14:00", "ACTIVO", "Mar 23 14:00"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(2))
    
    footer(s, 5, total)
    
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
    header(s, "5 Agencias de Ingresos", "Sistema Autonomous | Plan de monetización")
    
    data_table(s, ["#", "Agencia", "Nicho Objetivo", "Precio Setup", "Precio Mensual", "Revenue Esperado"],
               [["1", "Automatización", "Restaurantes Ecuador", "$297-797", "$47", "$3K-10K/mes"],
                ["2", "WhatsApp Bots", "E-commerce Ecuador", "$197-997", "$39", "$2K-4K/mes"],
                ["3", "SEO Local", "Clínicas Dentales", "$197-497", "$47", "$1K-3K/mes"],
                ["4", "Video Editing", "Restaurantes/Food", "$97-297", "$97", "$500-2K/mes"],
                ["5", "Social Media", "Salones Belleza", "$197-497", "$197", "$1K-2K/mes"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(3.5))
    
    footer(s, 1, total)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Plan de Implementación", "Semanas 1-4 para primer cliente")
    
    data_table(s, ["Semana", "Días", "Actividad", "Entregable"],
               [["1", "D1-D2", "Setup herramientas + Landing", "Cuentas creadas + Landing online"],
                ["1", "D3-D4", "Video demo + Outreach inicial", "Demo grabado + 10 mensajes enviados"],
                ["2", "D5-D7", "Respuesta leads + Agendar calls", "Leads cualificados + 3-5 calls"],
                ["3", "D8-D10", "Demo calls + Propuestas", "2-3 demos realizados"],
                ["3", "D11-D14", "Negociación + Cierre", "PRIMER CLIENTE"],
                ["4", "D15-D21", "Implementación + Testimonial", "Caso de éxito + Referrals"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(4.5))
    
    footer(s, 2, total)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Modelo de Escalamiento", "Proyección de crecimiento mensual")
    
    data_table(s, ["Etapa", "Meses", "Clientes", "Revenue", "Inversión Temps", "Estrategia"],
               [["$1K/mes", "Mes 1", "3-5", "$1K-2.5K", "20h/sem", "Outreach directo"],
                ["$3K/mes", "Mes 2-3", "8-10", "$3K-5K", "30h/sem", "Partnerships"],
                ["$10K/mes", "Mes 4-6", "20+", "$10K+", "40h/sem", "Team + Automatización"],
                ["$25K/mes", "Mes 7-12", "50+", "$25K+", "Team dedicado", "Agencia completa"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(3.5))
    
    footer(s, 3, total)
    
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
    header(s, "Lumivero", "Software de Análisis de Riesgo | MVP Development Plan")
    
    metrics = [("$99-299", "Precio objetivo", "vs $1,500+ @RISK"), ("10", "Distribuciones", "Principales"), ("1 mes", "MVP Timeline", "4 semanas")]
    for i, (v, l, sl) in enumerate(metrics):
        metric_box(s, Inches(0.5 + i*4.2), Inches(2.2), v, l, sl)
    
    footer(s, 1, total)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Especificaciones Técnicas", "Stack tecnológico del MVP")
    
    section_box(s, Inches(0.5), Inches(2.2), Inches(6), Inches(2.3), "FRONTEND",
                ["React + TypeScript", "TailwindCSS", "Recharts (visualización)", "Vite (build)", "Lucide Icons"])
    
    section_box(s, Inches(6.8), Inches(2.2), Inches(6), Inches(2.3), "BACKEND",
                ["NestJS", "Prisma ORM", "SQLite DB", "JWT Authentication", "REST API"])
    
    section_box(s, Inches(0.5), Inches(4.7), Inches(6), Inches(2.3), "INFRAESTRUCTURA",
                ["Hosting: Vercel/Netlify", "Domain: lumivero.io", "CI/CD: GitHub Actions", "Monitoring: Ready"])
    
    section_box(s, Inches(6.8), Inches(4.7), Inches(6), Inches(2.3), "SPREADSHEET",
                ["Luckysheet (seleccionado)", "Working: localhost:5173", "Features: Toolbar + Edit", "Bundle: ~3.2MB"])
    
    footer(s, 2, total)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Roadmap de Desarrollo", "Fases de evolución del producto")
    
    data_table(s, ["Fase", "Timeline", "Features", "Objetivo"],
               [["MVP", "Mes 1", "Simulación básica + 5 distribuciones", "Producto mínimo viable"],
                ["Basic", "Mes 2-3", "10 distribuciones + Dashboard + Export", "Versión comercial"],
                ["Pro", "Mes 4-6", "API + Multi-user + Analytics", "Clientes pagados"],
                ["Enterprise", "Mes 7-12", "Excel Add-in + Cloud + Integrations", "Mercado enterprise"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(3.5))
    
    footer(s, 3, total)
    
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
    header(s, "Trading Bot", "Automatización de Trading | Especificaciones técnicas")
    
    section_box(s, Inches(0.5), Inches(2.2), Inches(6), Inches(2.3), "SCRIPT",
                ["auto_trader.py", "Ubicación: ~/Proyectos/TradingBot/scripts/", "Intervalo: 15 minutos", "Duración: 1 hora por sesión", "Status: PAUSADO"])
    
    section_box(s, Inches(6.8), Inches(2.2), Inches(6), Inches(2.3), "CONFIGURACIÓN",
                ["Command: python3 auto_trader.py", "Flags: --interval 15 --hours 1", "Model: minimax/MiniMax-M2.5", "Timeout: 1800 seconds"])
    
    section_box(s, Inches(0.5), Inches(4.7), Inches(6), Inches(2.3), "INTERESES USUARIO",
                ["Largo plazo", "Empresas tecnológicas y líderes", "Oportunidades en caídas", "Mercado Ecuador/Latam"])
    
    section_box(s, Inches(6.8), Inches(4.7), Inches(6), Inches(2.3), "RIESGO",
                ["Safety first", "No trading sin confirmación", "Research previo obligatorio", "Risk management activo"])
    
    footer(s, 1, total)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Estado del Sistema", "Métricas de rendimiento y configuración")
    
    data_table(s, ["Job", "Schedule", "Estado", "Last Run", "Duration", "Status"],
               [["BoletinInversionDiario", "0 9 * * 1-5", "ACTIVO", "-", "-", "-"],
                ["Trading Bot Session", "every 1h", "DISABLED", "1773877225360", "268,521ms", "OK"],
                ["Trading Bot Reanudar", "2026-03-23 14:00", "ACTIVO", "-", "-", "-"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(2.5))
    
    footer(s, 2, total)
    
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
    header(s, "Plan de Acción 2026", "Prioridades | Proyectos | Cronograma")
    
    data_table(s, ["Proyecto", "Estado", "Priority", "Próxima Acción", "Timeline"],
               [["Lumivero", "En desarrollo", "ALTA", "Continuar MVP", "1 mes"],
                ["5 Agencias", "Documentado", "ALTA", "Elegir #1 y ejecutar", "Esta semana"],
                ["Trading Bot", "Pausado", "MEDIA", "Reanudar Mar 23", "Mar 23"],
                ["Entramado", "En ejecución", "MEDIA", "Automatizaciones", "Continuo"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(3))
    
    footer(s, 1, total)
    
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg(s, C['white'])
    header(s, "Mejoras del Sistema Implementadas", "Optimizaciones realizadas 2026-03-21")
    
    data_table(s, ["Mejora", "Descripción", "Impacto", "Estado"],
               [["MEMORY.md", "Memoria a largo plazo", "Continuidad sesiones", "COMPLETADO"],
                ["BOOTSTRAP.md", "Setup flag eliminado", "Sistema limpio", "COMPLETADO"],
                ["IDENTITY.md", "Nombre: Aurus + personalidad", "Identidad establecida", "COMPLETADO"],
                ["Agentes → M2.7", "Migración CEO/Planner/Research", "Mejor rendimiento", "COMPLETADO"],
                ["Git commit", "56 archivos versionados", "Historial seguro", "COMPLETADO"],
                ["Disenador", "Pendiente decisión", "Recurso huérfano", "PENDIENTE"]],
               Inches(0.5), Inches(2.2), Inches(12.3), Inches(4.5))
    
    footer(s, 2, total)
    
    prs.save(f"{base}/05_Plan_Accion.pptx")
    print("✅ 05_Plan_Accion.pptx (FORMAL)")
    
    print(f"\n🎉 ¡Todas las versiones FORMALES creadas!")
    print(f"📁 {base}/")

if __name__ == "__main__":
    create_all_formal()
