# Sistema de Generación de Presentaciones PPT con IA

Este sistema permite crear presentaciones PowerPoint de manera sistemática usando archivos de entrada (TXT, JSON, MD) y opcionalmente plantillas.

## 📋 Características Principales

- ✅ **Soporte para múltiples formatos**: TXT, JSON, Markdown
- ✅ **Plantillas personalizables**: Usa tus propias plantillas PPTX
- ✅ **Procesamiento con IA**: Extrae estructura automáticamente del texto
- ✅ **Modo interactivo y línea de comandos**
- ✅ **Fácil integración con APIs de IA** (OpenAI, Anthropic, etc.)

## 🚀 Instalación

```bash
pip install python-pptx
```

## 💡 Uso Básico

### Modo Línea de Comandos

```bash
# Con archivo JSON
python ppt_generator.py mi_contenido.json presentacion.pptx

# Con archivo de texto
python ppt_generator.py documento.txt presentacion.pptx

# Con plantilla personalizada
python ppt_generator.py --template plantilla.pptx contenido.json salida.pptx

# Múltiples archivos
python ppt_generator.py archivo1.txt archivo2.json presentacion_final.pptx
```

### Modo Interactivo

```bash
python ppt_generator.py
```

El sistema te guiará paso a paso para:
1. Seleccionar archivos de entrada
2. Elegir plantilla (opcional)
3. Definir nombre de salida
4. Activar/desactivar procesamiento con IA

## 📁 Formato de Archivos

### Archivo JSON (Recomendado)

```json
{
  "title": "Título de la Presentación",
  "subtitle": "Subtítulo opcional",
  "slides": [
    {
      "title": "Título del Slide 1",
      "content": [
        "Punto 1",
        "Punto 2",
        "Punto 3"
      ]
    },
    {
      "title": "Título del Slide 2",
      "content": [
        "Otro punto",
        "Más información"
      ]
    }
  ]
}
```

### Archivo de Texto

El sistema detecta automáticamente la estructura:
- Primera línea: Título principal
- Segunda línea: Subtítulo
- Líneas en MAYÚSCULAS o que terminan con `:`: Títulos de slides
- Líneas con `-`, `*` o `•`: Contenido con bullets

Ejemplo:
```
Inteligencia Artificial
Introducción al tema

CONCEPTOS BÁSICOS:
- Machine Learning
- Deep Learning
- NLP

APLICACIONES:
- Salud
- Finanzas
- Educación
```

## 🔧 Personalización Avanzada

### Integración con IA Real

Para usar APIs de IA reales (OpenAI, Anthropic), modifica la clase `AIContentProcessor`:

```python
from openai import OpenAI

class AIContentProcessor:
    def __init__(self, api_key: str, provider: str = "openai"):
        self.api_key = api_key
        self.provider = provider
        if provider == "openai":
            self.client = OpenAI(api_key=api_key)
    
    def extract_structure_from_text(self, text: str) -> Dict:
        # Implementación con API real
        response = self.client.chat.completions.create(
            model="gpt-4",
            messages=[
                {"role": "system", "content": "Extrae estructura para PPT"},
                {"role": "user", "content": text}
            ]
        )
        return json.loads(response.choices[0].message.content)
```

### Crear Plantillas Personalizadas

1. Abre PowerPoint
2. Diseña tu plantilla con:
   - Colores corporativos
   - Logotipos
   - Fuentes específicas
   - Diseños de slide personalizados
3. Guarda como `.pptx`
4. Úsala con el parámetro `--template`

## 📊 Ejemplos Incluidos

El repositorio incluye:
- `ejemplo_contenido.json`: Ejemplo completo en formato JSON
- `ejemplo_contenido.txt`: Ejemplo en formato texto
- `presentacion_ejemplo.pptx`: Resultado del ejemplo JSON
- `presentacion_txt.pptx`: Resultado del ejemplo TXT

## 🎯 Flujo de Trabajo Recomendado

1. **Prepara tu contenido** en JSON o TXT
2. **Diseña una plantilla** (opcional pero recomendado)
3. **Ejecuta el generador**:
   ```bash
   python ppt_generator.py --template corporate.pptx contenido.json output.pptx
   ```
4. **Revisa y ajusta** en PowerPoint si es necesario

## ⚙️ API del Sistema

### Clase `PPTGenerator`

```python
from ppt_generator import PPTGenerator

# Inicializar
generator = PPTGenerator(template_path="plantilla.pptx")

# O crear sin plantilla
generator = PPTGenerator()

# Agregar slides manualmente
generator.add_title_slide("Mi Título", "Subtítulo")
generator.add_content_slide("Tema", ["punto 1", "punto 2"])
generator.add_section_slide("Sección")

# Guardar
generator.save("resultado.pptx")
```

### Clase `AIContentProcessor`

```python
from ppt_generator import AIContentProcessor

processor = AIContentProcessor()

# Extraer estructura de texto
estructura = processor.extract_structure_from_text(texto_largo)

# Resumir contenido
puntos_clave = processor.summarize_content(texto, max_points=5)

# Generar contenido para slide
slide_content = processor.generate_slide_content("Tema específico")
```

## 🛠️ Solución de Problemas

### Error: "No module named 'pptx'"
```bash
pip install python-pptx
```

### Error: "Plantilla no encontrada"
Verifica que la ruta sea correcta y el archivo existe.

### El PPT se ve diferente a la plantilla
Asegúrate de que la plantilla tenga los layouts estándar de PowerPoint.

## 📝 Notas Importantes

- Las imágenes deben estar en rutas accesibles
- El formato JSON ofrece mayor control sobre la estructura
- El procesamiento con IA local es básico; para mejores resultados integra APIs reales
- PowerPoint 2007+ requerido para abrir los archivos generados

## 🤝 Contribuciones

Este sistema está diseñado para ser extendido. Puedes:
- Agregar más proveedores de IA
- Crear nuevos tipos de slides
- Mejorar el procesamiento de texto
- Añadir soporte para más formatos de entrada

## 📄 Licencia

Uso libre para proyectos personales y comerciales.

---

**¡Crea presentaciones impactantes en minutos!** 🚀
