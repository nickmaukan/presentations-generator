# 📊 Presentations Generator

Sistema automatizado para generar presentaciones profesionales de PowerPoint usando Python.

## 📋 Descripción

Generador de presentaciones PPTX con templates personalizables, automatizando la creación de decks para ventas, pitches e informes.

## 🎯 Características

- ⚡ **Generación automática** - Crea PPTX desde templates
- 📝 **Contenido dinámico** - Personaliza texto e imágenes
- 🎨 **Múltiples templates** - Elige entre diferentes estilos
- 🔄 **Lotes** - Genera múltiples presentaciones a la vez
- 📊 **Datos estructurados** - Lee de JSON/CSV

## 🛠️ Tecnologías

- **Python 3.x** - Lenguaje principal
- **python-pptx** - Manipulación de PowerPoint
- **python-docx** - Generación de documentos (opcional)

## 📦 Instalación

```bash
# Clonar repositorio
git clone https://github.com/nickmaukan/presentations-generator.git
cd presentations-generator

# Crear entorno virtual
python3 -m venv venv
source venv/bin/activate

# Instalar dependencias
pip install python-pptx

# O instalar desde requirements.txt
pip install -r requirements.txt
```

## 🚀 Uso

### Uso Básico

```bash
# Generar presentación
python create_presentations.py

# Generar múltiples versiones
python create_3_versions.py
```

### Ejemplo de Código

```python
from pptx import Presentation
from pptx.util import Inches, Pt

# Crear presentación
prs = Presentation()

# Agregar slide
slide = prs.slides.add_slide(prs.slide_layouts[1])

# Agregar título
title = slide.shapes.title
title.text = "Mi Presentación"

# Agregar contenido
content = slide.placeholders[1]
content.text = "Contenido de ejemplo"

# Guardar
prs.save('presentacion.pptx')
```

## 📁 Estructura

```
presentations-generator/
├── create_presentations.py    # Generador principal
├── create_3_versions.py       # Genera 3 estilos
├── casual.py                  # Template casual
├── fixed_all.py               # Fixes y utilidades
├── ANALISIS_REVISOR.md        # Análisis de calidad
└── README.md
```

## 📊 Presentaciones Incluidas

| Archivo | Descripción |
|---------|-------------|
| 01_Sistema_AI_Company.pptx | Sistema de AI Company |
| 02_5_Agencias_Ingresos.pptx | Plan de 5 agencias |
| 03_Lumivero_Plan.pptx | Plan de Lumivero |
| 04_Trading_Bot.pptx | Estrategia Trading Bot |
| 05_Plan_Accion_2026.pptx | Plan de acción 2026 |

## 🎨 Templates Disponibles

### Casual
Estilo relajado, ideal para presentaciones informales.

### Formal
Estilo corporativo, ideal para clientes enterprise.

### Informal
Estilo intermedio, balance entre profesional y cercano.

## 📝 Personalización

### Modificar Template

Editar `casual.py` para cambiar:
- Colores
- Fuentes
- Logos
- Posiciones

### Agregar Nuevos Slides

```python
def add_custom_slide(prs, title_text, content_text):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    # ... personalizar
    return slide
```

## 🔧 Configuración

### Variables de Entorno

```env
COMPANY_NAME="Tu Empresa"
COMPANY_LOGO="logo.png"
DEFAULT_FONT="Arial"
```

## 🤖 Automatización

Para automatizar con cron:

```bash
# Editar crontab
crontab -e

# Agregar línea (ej: cada lunes 9am)
0 9 * * 1 cd /path/to/project && python create_presentations.py
```

## 📄 Licencia

MIT License

## 👨‍💻 Autor

**Mauri Esp** - [@Maukanx](https://t.me/Maukanx)
