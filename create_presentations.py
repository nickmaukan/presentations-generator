#!/usr/bin/env python3
"""Generador de Presentaciones Profesionales"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor as RgbColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import nsmap
from pptx.oxml import parse_xml

# Colores profesionales
DARK_BLUE = RgbColor(0, 51, 102)
ACCENT_BLUE = RgbColor(0, 112, 192)
LIGHT_GRAY = RgbColor(240, 240, 240)
WHITE = RgbColor(255, 255, 255)
BLACK = RgbColor(0, 0, 0)
SUCCESS_GREEN = RgbColor(0, 128, 0)
WARNING_ORANGE = RgbColor(255, 153, 0)

def add_title_slide(prs, title, subtitle):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.5), Inches(9), Inches(1.5))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = DARK_BLUE
    p.alignment = PP_ALIGN.CENTER
    # Subtitle
    sub_box = slide.shapes.add_textbox(Inches(0.5), Inches(4), Inches(9), Inches(1))
    tf2 = sub_box.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = subtitle
    p2.font.size = Pt(24)
    p2.font.color.rgb = ACCENT_BLUE
    p2.alignment = PP_ALIGN.CENTER
    return slide

def add_section_slide(prs, title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Background shape
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(2.5), Inches(10), Inches(2))
    shape.fill.solid()
    shape.fill.fore_color.rgb = DARK_BLUE
    shape.line.fill.background()
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2.8), Inches(9), Inches(1))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER
    return slide

def add_content_slide(prs, title, bullets):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = DARK_BLUE
    # Bullets
    content_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.3), Inches(8.6), Inches(5.5))
    tf2 = content_box.text_frame
    tf2.word_wrap = True
    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = "• " + bullet
        p.font.size = Pt(18)
        p.font.color.rgb = BLACK
        p.space_after = Pt(12)
    return slide

def add_two_column_slide(prs, title, left_content, right_content):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = DARK_BLUE
    # Left column
    left_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.3), Inches(4.3), Inches(5.5))
    tf2 = left_box.text_frame
    tf2.word_wrap = True
    for i, item in enumerate(left_content):
        if i == 0:
            p = tf2.paragraphs[0]
        else:
            p = tf2.add_paragraph()
        p.text = "• " + item
        p.font.size = Pt(16)
        p.font.color.rgb = BLACK
        p.space_after = Pt(8)
    # Right column
    right_box = slide.shapes.add_textbox(Inches(5.2), Inches(1.3), Inches(4.3), Inches(5.5))
    tf3 = right_box.text_frame
    tf3.word_wrap = True
    for i, item in enumerate(right_content):
        if i == 0:
            p = tf3.paragraphs[0]
        else:
            p = tf3.add_paragraph()
        p.text = "• " + item
        p.font.size = Pt(16)
        p.font.color.rgb = BLACK
        p.space_after = Pt(8)
    return slide

def add_table_slide(prs, title, headers, rows):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = DARK_BLUE
    # Table
    cols = len(headers)
    table_rows = len(rows) + 1
    table = slide.shapes.add_table(table_rows, cols, Inches(0.5), Inches(1.3), Inches(9), Inches(0.5 * table_rows)).table
    # Headers
    for i, header in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = DARK_BLUE
        p = cell.text_frame.paragraphs[0]
        p.font.color.rgb = WHITE
        p.font.bold = True
        p.font.size = Pt(14)
    # Data
    for row_idx, row_data in enumerate(rows):
        for col_idx, cell_data in enumerate(row_data):
            cell = table.cell(row_idx + 1, col_idx)
            cell.text = str(cell_data)
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(12)
    return slide

# ============================================
# PRESENTACIÓN 1: SISTEMA AI COMPANY
# ============================================
def create_presentation_1():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título
    add_title_slide(prs, "AI Company System", "Arquitectura Multi-Agente | OpenClaw v2026.3.13")
    
    # Slide 2: Overview
    add_content_slide(prs, "📋 Overview del Sistema", [
        "Plataforma: OpenClaw v2026.3.13",
        "Gateway: localhost:18789 (loopback local)",
        "Canal principal: Telegram",
        "Modelos: MiniMax M2.5, M2.7 (200k ctx), Ollama",
        "8 agentes configurados + 1 huérfano (disenador)",
        "Memory system activo con MEMORY.md y daily logs"
    ])
    
    # Slide 3: Agentes
    add_table_slide(prs, "🤖 Red de Agentes", 
        ["Agente", "Modelo", "Rol", "Workspace"],
        [
            ["main", "MiniMax-M2.7", "Interface Telegram", "workspace"],
            ["ceo", "MiniMax-M2.7", "Strategic", "agents/ceo"],
            ["planner", "MiniMax-M2.7", "Planning", "agents/planner"],
            ["research", "MiniMax-M2.7", "Research", "agents/research"],
            ["dev", "Gemini Flash", "Development", "agents/dev"],
            ["landing", "Gemini Flash", "Marketing", "agents/landing"],
            ["reviewer", "MiniMax-M2.7", "Quality", "agents/reviewer"],
            ["trading", "MiniMax-M2.7", "Trading", "agents/trading"],
        ]
    )
    
    # Slide 4: Workflow
    add_content_slide(prs, "⚙️ Company Flow (Workflow Principal)", [
        "CEO → Planner → Research → Dev/Landing/Trading → Reviewer → CEO → Memory",
        "",
        "1_INITIATE: CEO interpreta request y delega a Planner",
        "2_PLAN: Planner descompone en tareas",
        "3_RESEARCH: Investigación antes de ejecución",
        "4_EXECUTE: Implementación técnica",
        "5_REVIEW: Reviewer valida",
        "6_ITERATE: Correcciones",
        "7_FINALIZE: CEO aprueba",
        "8_MEMORY_UPDATE: Actualiza MEMORY.md"
    ])
    
    # Slide 5: Cron Jobs
    add_content_slide(prs, "⏰ Tareas Programadas", [
        "BoletinInversionDiario: 9am L-V (ACTIVO)",
        "Trading Bot Session: cada 1h (DISABLED)",
        "Trading Bot - Reanudar: 2026-03-23 14:00 (ACTIVO)"
    ])
    
    # Slide 6: Memory System
    add_content_slide(prs, "🧠 Sistema de Memoria", [
        "MEMORY.md: Long-term curated memory",
        "CURRENT.md: Active project state",
        "CORE.md: System identity and rules",
        "memory/YYYY-MM-DD.md: Daily session logs",
        "",
        "MEJORA RECIENTE: MEMORY.md creado el 2026-03-21",
        "BOOTSTRAP.md eliminado (setup completo)"
    ])
    
    # Slide 7: Métricas
    add_two_column_slide(prs, "📊 Estado del Sistema",
        ["✅ MEMORY.md creado", "✅ BOOTSTRAP.md eliminado", "✅ IDENTITY.md (Aurus ⚡)", "✅ USER.md completado", "✅ CURRENT.md actualizado"],
        ["✅ CEO/Planner/Research/Reviewer → M2.7", "✅ Git commit (56 archivos)", "✅ AGENTS.md mejorado", "✅ HEARTBEAT.md configurado", "⚠️ Disenador pendiente decisión"]
    )
    
    # Slide 8: Próximos Pasos
    add_content_slide(prs, "🎯 Próximos Pasos", [
        "INMEDIATO: Testear M2.7 en todos los agentes",
        "CORTO PLAZO: Decidir sobre agente disenador",
        "CORTO PLAZO: Integrar company-flow con triggers",
        "MEDIANO: Setup CI/CD para Lumivero",
        "MEDIANO: Dashboard de proyectos"
    ])
    
    prs.save("/Users/nickmaukan/.openclaw/workspace/presentations/01_Sistema_AI_Company.pptx")
    print("✅ 01_Sistema_AI_Company.pptx creado")

# ============================================
# PRESENTACIÓN 2: 5 AGENCIAS DE INGRESOS
# ============================================
def create_presentation_2():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título
    add_title_slide(prs, "5 Agencias de Ingresos", "Sistema Autonomous | Generación Rápida de Cashflow")
    
    # Slide 2: Overview
    add_content_slide(prs, "🎯 Concepto", [
        "5 negocios digitales listos para ejecutar",
        "Enfoque: Generación de ingresos rápidos",
        "Cada agencia tiene: Landing, Outreach, Script de ventas",
        "Stack tecnológico definido",
        "Plan día a día de 7 días para primer cliente"
    ])
    
    # Slide 3: Tabla Agencies
    add_table_slide(prs, "📊 Las 5 Agencias",
        ["#", "Agencia", "Nicho", "Precio Setup", "Precio Mensual"],
        [
            ["1", "Automatización", "Restaurantes Ecuador", "$297-797", "$47"],
            ["2", "WhatsApp Bots", "E-commerce Ecuador", "$197-997", "$39"],
            ["3", "SEO Local", "Clínicas Dentales", "$197-497", "$47"],
            ["4", "Video Editing", "Restaurantes/Food", "$97-297", "$97"],
            ["5", "Social Media", "Salones Belleza", "$197-497", "$197"],
        ]
    )
    
    # Slide 4: Agencia #1
    add_content_slide(prs, "🥇 Agencia #1: Automatización (Restaurantes)", [
        "Nicho: Restaurantes Ecuador que usan WhatsApp para pedidos",
        "Problema: 2-4 horas diarias respondiendo mensajes",
        "Solución: Bot de pedidos automático 24/7",
        "",
        "Paquetes:",
        "  • Básico ($297): Bot pedidos + 1 mes soporte",
        "  • Profesional ($497): Bot + 3 automatizaciones + 3 meses",
        "  • Premium ($797): Todo + integraciones + 6 meses"
    ])
    
    # Slide 5: Agencia #2
    add_content_slide(prs, "🥈 Agencia #2: WhatsApp Bots (E-commerce)", [
        "Nicho: Tiendas online Ecuador que venden por WhatsApp",
        "Problema: 50-100 consultas/día, mismas preguntas",
        "Solución: Bot que responde, vende y recupera carritos",
        "",
        "Stack: Botpress + Chatfuel + WhatsApp Business",
        "Automatizaciones: FAQ, Catálogo, Carrito, Seguimiento, Recuperación"
    ])
    
    # Slide 6: Agencia #3
    add_content_slide(prs, "🥉 Agencia #3: SEO Local (Clínicas Dentales)", [
        "Nicho: Clínicas dentales Ecuador",
        "Problema: Sin presencia digital efectiva",
        "Solución: Posicionamiento local + Google Business optimizado",
        "",
        "Servicios:",
        "  • Optimización Google Business",
        "  • Website profesional",
        "  • SEO local (keywords + reviews)"
    ])
    
    # Slide 7: Agencias #4 y #5
    add_two_column_slide(prs, "🏅 Agencias #4 y #5",
        ["VIDEO EDITING (Restaurantes)", "Pitch: 8 videos/mes por $97", "Stack: CapCut + Premiere", "Ideal: Food business"],
        ["SOCIAL MEDIA (Salones)", "Pitch: 12 posts + stories por $197", "Stack: Later + Canva", "Ideal: Belleza estética"]
    )
    
    # Slide 8: Plan 7 Días
    add_content_slide(prs, "📅 Plan 7 Días para Primer Cliente", [
        "DÍA 1: Setup herramientas + Landing page",
        "DÍA 2: Video demo + Primeros outreach",
        "DÍA 3: Responder leads + Llamadas",
        "DÍA 4-5: Demo calls + Cerrar cliente",
        "DÍA 6-7: Testimonial + Referrals"
    ])
    
    # Slide 9: Escalamiento
    add_table_slide(prs, "📈 Plan de Escalamiento",
        ["Etapa", "Meta Mes", "Revenue", "Cómo"],
        [
            ["$1K/mes", "3-5 clientes", "$1,000-2,500", "Outreach + Fiverr"],
            ["$3K/mes", "8-10 clientes", "$3,000-5,000", "Partnerships"],
            ["$10K/mes", "20+ clientes", "$10,000+", "Team + Más servicios"],
        ]
    )
    
    # Slide 10: Próximos Pasos
    add_content_slide(prs, "🚀 Próximos Pasos Inmediatos", [
        "1. Elegir LA agencia a ejecutar primero",
        "2. Setup Botpress/Cuenta necesaria",
        "3. Personalizar landing para Ecuador",
        "4. Outreach a 10 negocios objetivo",
        "5. Agendar llamadas",
        "",
        "El primer cliente está a 7 días de distancia."
    ])
    
    prs.save("/Users/nickmaukan/.openclaw/workspace/presentations/02_5_Agencias_Ingresos.pptx")
    print("✅ 02_5_Agencias_Ingresos.pptx creado")

# ============================================
# PRESENTACIÓN 3: LUMIVERO
# ============================================
def create_presentation_3():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título
    add_title_slide(prs, "Lumivero", "Software de Análisis de Riesgo | Inspirado en @RISK")
    
    # Slide 2: Qué es
    add_content_slide(prs, "📋 Qué es Lumivero", [
        "Software de análisis de riesgo usando simulación Monte Carlo",
        "Inspirado en @RISK (líder del mercado, $1,500+)",
        "Accesible para PYMES y profesionales",
        "No requiere Excel ni licencias costosas",
        "",
        "Diferenciador clave:",
        "  @RISK: $1,500+  →  Lumivero: $99-299"
    ])
    
    # Slide 3: Comparativa
    add_table_slide(prs, "💰 Comparativa de Precios",
        ["Característica", "@RISK", "Lumivero"],
        [
            ["Precio", "$1,500+", "$99-299"],
            ["Interfaz", "Excel Add-in", "Web moderna"],
            ["Distribuciones", "90+", "10 principales"],
            ["Curva aprendizaje", "Alta", "Baja"],
            ["Soporte", "Inglés", "Español"],
        ]
    )
    
    # Slide 4: Features MVP
    add_content_slide(prs, "✅ Funcionalidades MVP (Mes 1)", [
        "1. Simulación Monte Carlo (miles de iteraciones)",
        "2. 10 distribuciones: Normal, Triangular, Uniforme, PERT, LogNormal, etc.",
        "3. Dashboard de riesgos con indicadores visuales",
        "4. Alertas y notificaciones configurables",
        "5. Análisis de sensibilidad (diagrama tornado)",
        "6. Exportación a Excel"
    ])
    
    # Slide 5: Features Futuras
    add_content_slide(prs, "🔮 Roadmap de Evolución", [
        "FASE 1 (Mes 1): MVP - Simulación básica + 5 distribuciones",
        "FASE 2 (Mes 2-3): 10 distribuciones + Gráficos + Export",
        "FASE 3 (Mes 4-6): API + Multi-usuario + Análisis avanzado",
        "FASE 4 (Mes 7-12): Add-in Excel + Cloud + Integraciones"
    ])
    
    # Slide 6: Tech Stack
    add_content_slide(prs, "🛠️ Tech Stack", [
        "FRONTEND:",
        "  • React + TypeScript",
        "  • TailwindCSS",
        "  • Recharts (gráficos)",
        "  • Vite + Lucide Icons",
        "",
        "BACKEND:",
        "  • NestJS",
        "  • Prisma + SQLite",
        "  • JWT Auth + REST API"
    ])
    
    # Slide 7: Timeline
    add_table_slide(prs, "📅 Timeline de Desarrollo",
        ["Semana", "Fase", "Entregable"],
        [
            ["1", "Setup + Auth", "Proyecto base, login, estructura"],
            ["2", "Motor Monte Carlo", "Lógica simulación, 10 distribuciones"],
            ["3", "Dashboard + UI", "Gráficos, análisis, alertas"],
            ["4", "UI/UX + Deploy", "Testing, producción, mejoras"],
        ]
    )
    
    # Slide 8: Modelo Precios
    add_content_slide(prs, "💵 Modelo de Precios", [
        "Versión única: $99",
        "Suscripción mensual: $19/mes",
        "Lifetime: $299",
        "",
        "Mercado objetivo:",
        "  • Analistas financieros",
        "  • Project managers",
        "  • Consultores de riesgo",
        "  • Estudiantes y académicos"
    ])
    
    # Slide 9: Status
    add_content_slide(prs, "📊 Estado Actual", [
        "✅ PLAN.md creado (14KB)",
        "✅ FUNCIONALIDADES_ATRISK.md (documentación completa)",
        "✅ INVESTIGACION_ATRISK.md (benchmarking)",
        "✅ PLAN_LUMIVERO.md (plan detallado)",
        "✅ Spreadsheet editor: Luckysheet seleccionado",
        "",
        "EN PROCESO: Desarrollo MVP"
    ])
    
    prs.save("/Users/nickmaukan/.openclaw/workspace/presentations/03_Lumivero_Plan.pptx")
    print("✅ 03_Lumivero_Plan.pptx creado")

# ============================================
# PRESENTACIÓN 4: TRADING BOT
# ============================================
def create_presentation_4():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título
    add_title_slide(prs, "Trading Bot", "Automatización de Trading | Script: auto_trader.py")
    
    # Slide 2: Overview
    add_content_slide(prs, "📋 Overview", [
        "Script: auto_trader.py",
        "Ubicación: ~/Proyectos/TradingBot/scripts/",
        "Frecuencia: Cada 1 hora (configurable)",
        "Intervalo por sesión: 15 minutos",
        "",
        "Estado: PAUSADO",
        "Próxima ejecución: 2026-03-23 14:00 UTC"
    ])
    
    # Slide 3: Funcionalidad
    add_content_slide(prs, "⚙️ Funcionalidad", [
        "Ejecuta operaciones automáticas de trading",
        "Intervalos de 15 minutos configurables",
        "Duración por sesión: 1 hora (default)",
        "Análisis de mercado en tiempo real",
        "Gestión de riesgo integrada"
    ])
    
    # Slide 4: Intereses
    add_content_slide(prs, "🎯 Intereses del Usuario (Mauri)", [
        "Largo plazo",
        "Empresas tecnológicas y líderes",
        "Buscar oportunidades en caídas",
        "Generar ingresos adicionales",
        "Mercado: Ecuador/Latam"
    ])
    
    # Slide 5: Cron Jobs
    add_content_slide(prs, "⏰ Configuración Cron", [
        "Trading Bot Session: DISABLED (cada 1h)",
        "Trading Bot - Reanudar: ACTIVO (Mar 23, 14:00 UTC)",
        "",
        "Comando manual:",
        "python3 auto_trader.py --interval 15 --hours 1"
    ])
    
    # Slide 6: Métricas
    add_content_slide(prs, "📊 Métricas de Rendimiento", [
        "Last run: 1773877225360 (ok)",
        "Last duration: 268,521 ms (~4.5 min)",
        "Last status: ok",
        "Consecutive errors: 0",
        "Last delivery: delivered ✅"
    ])
    
    # Slide 7: Plan Reanudación
    add_content_slide(prs, "📅 Plan de Reanudación (2026-03-23)", [
        "1. Verificar estado del mercado",
        "2. Revisar parámetros de riesgo",
        "3. Ejecutar bot con --interval 15 --hours 1",
        "4. Monitorear primeras operaciones",
        "5. Ajustar según resultados"
    ])
    
    # Slide 8: Risk Management
    add_content_slide(prs, "⚠️ Risk Management", [
        "Safety first: Focus en risk management",
        "No trading real sin confirmación explícita",
        "Research condiciones de mercado ANTES de formular plan",
        "Actualizar parámetros de riesgo regularmente"
    ])
    
    prs.save("/Users/nickmaukan/.openclaw/workspace/presentations/04_Trading_Bot.pptx")
    print("✅ 04_Trading_Bot.pptx creado")

# ============================================
# PRESENTACIÓN 5: PLAN DE ACCIÓN
# ============================================
def create_presentation_5():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Título
    add_title_slide(prs, "Plan de Acción 2026", "Prioridades | Proyectos | Próximos Pasos")
    
    # Slide 2: Priorities
    add_content_slide(prs, "🎯 Prioridades de Mauri", [
        "1. GENERAR INGRESOS (no solo planificar)",
        "2. Automatización y sistemas que trabajen solos",
        "3. Tech: Comfortable con código y herramientas",
        "4. Speed: Ejecución > Análisis prolongado",
        "5. Mercado: Ecuador/Latam"
    ])
    
    # Slide 3: Proyectos Overview
    add_table_slide(prs, "📊 Overview de Proyectos",
        ["Proyecto", "Estado", "Próxima Acción"],
        [
            ["Lumivero", "En desarrollo", "Continuar MVP"],
            ["5 Agencias", "Documentado", "Elegir #1 y ejecutar"],
            ["Trading Bot", "Pausado", "Reanudar Mar 23"],
            ["entramado", "En ejecución", "Automatizaciones"],
        ]
    )
    
    # Slide 4: Ingresos Rápidos
    add_content_slide(prs, "💰 Plan de Ingresos Rápidos", [
        "OPCIONES INMEDIATAS:",
        "",
        "1. EJECUTAR AGENCIA #1 (Automatización)",
        "   → Setup hoy, primer cliente en 7 días",
        "   → Potencial: $500-2K/mes",
        "",
        "2. LANDING + OUTREACH 5 AGENCIAS",
        "   → 2-3 días de trabajo",
        "   → Potencial: $1K+ si ejecutas bien"
    ])
    
    # Slide 5: Tech/Productos
    add_content_slide(prs, "💻 Tech / Productos", [
        "LUMIVERO:",
        "  → MVP en desarrollo (React + NestJS)",
        "  → Timeline: 1 mes para MVP funcional",
        "",
        "LANDING PAGE:",
        "  → 1-2 días para profesional",
        "  → Necesaria para vender agencias"
    ])
    
    # Slide 6: Cronograma
    add_table_slide(prs, "📅 Cronograma Sugerido",
        ["Semana", "Acción", "Entregable"],
        [
            ["Esta semana", "Elegir agencia #1", "Decisión"],
            ["Esta semana", "Setup herramientas", "Botpress/Cuenta"],
            ["Semana 2", "Landing + Outreach", "10 leads"],
            ["Semana 3", "Cerrar primer cliente", "$297-797"],
            ["Mes 2", "3-5 clientes", "$1K-3K/mes"],
        ]
    )
    
    # Slide 7: Sistema
    add_content_slide(prs, "⚙️ Mejoras Sistema (Completadas)", [
        "✅ MEMORY.md creado",
        "✅ BOOTSTRAP.md eliminado",
        "✅ IDENTITY.md (Aurus ⚡)",
        "✅ USER.md + CURRENT.md actualizados",
        "✅ Agentes → MiniMax M2.7",
        "✅ Git commit (56 archivos)",
        "⚠️ Pendiente: Decidir sobre disenador"
    ])
    
    # Slide 8: Quick Wins
    add_content_slide(prs, "⚡ Quick Wins Disponibles", [
        "1. Setup newsletter inversión (1 hora)",
        "   → Boletín ya activo: 9am L-V",
        "",
        "2. Automatizar reportes (2 horas)",
        "",
        "3. Dashboard proyectos (3 horas)",
        "",
        "4. Análisis mercado Ecuador (1-2 horas)"
    ])
    
    # Slide 9: Conclusión
    add_content_slide(prs, "🚀 Resumen: Qué Hacer AHORA", [
        "1. Elegir LA agencia a ejecutar",
        "2. Setup Botpress + Landing",
        "3. Outreach a 10 negocios",
        "4. Agendar llamadas",
        "5. Cerrar primer cliente",
        "",
        "¿Cuál es tu siguiente movimiento?"
    ])
    
    prs.save("/Users/nickmaukan/.openclaw/workspace/presentations/05_Plan_Accion_2026.pptx")
    print("✅ 05_Plan_Accion_2026.pptx creado")

# ============================================
# EJECUTAR TODAS
# ============================================
if __name__ == "__main__":
    import os
    os.makedirs("/Users/nickmaukan/.openclaw/workspace/presentations", exist_ok=True)
    
    print("🎨 Generando presentaciones profesionales...")
    print()
    
    create_presentation_1()
    create_presentation_2()
    create_presentation_3()
    create_presentation_4()
    create_presentation_5()
    
    print()
    print("🎉 ¡Todas las presentaciones creadas!")
    print("📁 Ubicación: /Users/nickmaukan/.openclaw/workspace/presentations/")
