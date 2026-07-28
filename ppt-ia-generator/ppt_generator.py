#!/usr/bin/env python3
"""
Sistema de Generación de Presentaciones PPT con IA
Permite subir archivos y generar presentaciones basadas en plantillas
"""

import os
import json
from pathlib import Path
from typing import List, Dict, Optional
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import re

class PPTGenerator:
    """Generador de presentaciones PPT con soporte para plantillas y IA"""
    
    def __init__(self, template_path: Optional[str] = None):
        """
        Inicializa el generador de PPT
        
        Args:
            template_path: Ruta a la plantilla PPTX (opcional)
        """
        self.template_path = template_path
        self.presentation = None
        self.content_data = {}
        
    def load_template(self, template_path: str) -> bool:
        """
        Carga una plantilla PPT existente
        
        Args:
            template_path: Ruta a la plantilla
            
        Returns:
            True si se cargó exitosamente, False en caso contrario
        """
        try:
            if os.path.exists(template_path):
                self.presentation = Presentation(template_path)
                self.template_path = template_path
                return True
            else:
                print(f"Plantilla no encontrada: {template_path}")
                return False
        except Exception as e:
            print(f"Error al cargar plantilla: {e}")
            return False
    
    def create_default_presentation(self):
        """Crea una presentación predeterminada sin plantilla"""
        self.presentation = Presentation()
        # Configurar relación de aspecto 16:9
        self.presentation.slide_width = Inches(13.333)
        self.presentation.slide_height = Inches(7.5)
    
    def add_title_slide(self, title: str, subtitle: str = ""):
        """
        Agrega una diapositiva de título
        
        Args:
            title: Título principal
            subtitle: Subtítulo opcional
        """
        if not self.presentation:
            self.create_default_presentation()
        
        slide_layout = self.presentation.slide_layouts[0]  # Title Slide
        slide = self.presentation.slides.add_slide(slide_layout)
        
        title_placeholder = slide.shapes.title
        subtitle_placeholder = slide.placeholders[1]
        
        title_placeholder.text = title
        if subtitle:
            subtitle_placeholder.text = subtitle
    
    def add_content_slide(self, title: str, content: List[str], 
                         image_path: Optional[str] = None):
        """
        Agrega una diapositiva de contenido
        
        Args:
            title: Título de la diapositiva
            content: Lista de puntos/bullets
            image_path: Ruta opcional a imagen
        """
        if not self.presentation:
            self.create_default_presentation()
        
        slide_layout = self.presentation.slide_layouts[1]  # Title and Content
        slide = self.presentation.slides.add_slide(slide_layout)
        
        # Establecer título
        title_placeholder = slide.shapes.title
        title_placeholder.text = title
        
        # Establecer contenido
        body_placeholder = slide.placeholders[1]
        text_frame = body_placeholder.text_frame
        text_frame.clear()  # Limpiar texto predeterminado
        
        for i, point in enumerate(content):
            if i == 0:
                paragraph = text_frame.paragraphs[0]
            else:
                paragraph = text_frame.add_paragraph()
            
            paragraph.text = point
            paragraph.level = 0
            paragraph.font.size = Pt(18)
            
            # Si el punto comienza con guión o asterisco, mantenerlo como bullet
            if point.strip().startswith('-') or point.strip().startswith('*'):
                paragraph.text = point.strip()[1:].strip()
                paragraph.level = 1
        
        # Agregar imagen si existe
        if image_path and os.path.exists(image_path):
            left = Inches(8)
            top = Inches(2)
            width = Inches(4)
            height = Inches(4)
            slide.shapes.add_picture(image_path, left, top, width, height)
    
    def add_section_slide(self, title: str):
        """
        Agrega una diapositiva de sección/división
        
        Args:
            title: Título de la sección
        """
        if not self.presentation:
            self.create_default_presentation()
        
        slide_layout = self.presentation.slide_layouts[2]  # Section Header
        slide = self.presentation.slides.add_slide(slide_layout)
        
        title_placeholder = slide.shapes.title
        title_placeholder.text = title
    
    def process_text_file(self, file_path: str) -> Dict:
        """
        Procesa un archivo de texto y extrae estructura para PPT
        
        Args:
            file_path: Ruta al archivo de texto
            
        Returns:
            Diccionario con la estructura extraída
        """
        structure = {
            'title': '',
            'subtitle': '',
            'slides': []
        }
        
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                content = f.read()
            
            lines = content.split('\n')
            current_slide = {'title': '', 'content': []}
            
            for line in lines:
                line = line.strip()
                if not line:
                    continue
                
                # Detectar título principal (primera línea no vacía)
                if not structure['title']:
                    structure['title'] = line
                    continue
                
                # Detectar subtítulo (segunda línea)
                if not structure['subtitle'] and len(structure['slides']) == 0:
                    structure['subtitle'] = line
                    continue
                
                # Detectar nuevo slide (líneas que terminan con : o son mayúsculas)
                if line.endswith(':') or (line.isupper() and len(line) < 50):
                    if current_slide['title'] and current_slide['content']:
                        structure['slides'].append(current_slide)
                    current_slide = {'title': line.rstrip(':'), 'content': []}
                else:
                    # Agregar contenido al slide actual
                    if line.startswith('-') or line.startswith('*') or line.startswith('•'):
                        current_slide['content'].append(line)
                    elif current_slide['title']:
                        current_slide['content'].append(line)
            
            # Agregar último slide
            if current_slide['title'] and current_slide['content']:
                structure['slides'].append(current_slide)
            
            return structure
            
        except Exception as e:
            print(f"Error al procesar archivo de texto: {e}")
            return structure
    
    def process_json_file(self, file_path: str) -> Dict:
        """
        Procesa un archivo JSON con estructura para PPT
        
        Args:
            file_path: Ruta al archivo JSON
            
        Returns:
            Diccionario con la estructura del PPT
        """
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            return data
        except Exception as e:
            print(f"Error al procesar archivo JSON: {e}")
            return {}
    
    def generate_from_structure(self, structure: Dict, output_path: str):
        """
        Genera PPT desde una estructura de datos
        
        Args:
            structure: Diccionario con la estructura del PPT
            output_path: Ruta de salida para el PPT
        """
        if not self.presentation:
            self.create_default_presentation()
        
        # Diapositiva de título
        title = structure.get('title', 'Presentación')
        subtitle = structure.get('subtitle', '')
        self.add_title_slide(title, subtitle)
        
        # Diapositivas de contenido
        slides = structure.get('slides', [])
        for slide_data in slides:
            if isinstance(slide_data, dict):
                slide_title = slide_data.get('title', '')
                content = slide_data.get('content', [])
                image = slide_data.get('image', None)
                
                if slide_title:
                    self.add_content_slide(slide_title, content, image)
            elif isinstance(slide_data, str):
                # Si es solo texto, crear slide simple
                self.add_content_slide("", [slide_data])
        
        # Guardar presentación
        self.save(output_path)
    
    def save(self, output_path: str):
        """
        Guarda la presentación
        
        Args:
            output_path: Ruta donde guardar el PPT
        """
        if self.presentation:
            # Asegurar que el directorio existe
            os.makedirs(os.path.dirname(output_path) if os.path.dirname(output_path) else '.', exist_ok=True)
            self.presentation.save(output_path)
            print(f"Presentación guardada en: {output_path}")
        else:
            print("No hay presentación para guardar")
    
    def reset(self):
        """Reinicia la presentación actual"""
        self.presentation = None
        self.content_data = {}


class AIContentProcessor:
    """
    Procesador de contenido con IA simulada
    (Se puede integrar con APIs reales como OpenAI, Anthropic, etc.)
    """
    
    def __init__(self, api_key: Optional[str] = None, provider: str = "local"):
        """
        Inicializa el procesador de IA
        
        Args:
            api_key: Clave de API para el proveedor de IA
            provider: Proveedor de IA ('openai', 'anthropic', 'local')
        """
        self.api_key = api_key
        self.provider = provider
        self.model = "gpt-3.5-turbo"  # Default model
    
    def extract_structure_from_text(self, text: str) -> Dict:
        """
        Extrae estructura de PPT desde texto usando IA
        
        Args:
            text: Texto de entrada
            
        Returns:
            Estructura para PPT
        """
        # Implementación local básica (se puede mejorar con API real)
        lines = text.split('\n')
        structure = {
            'title': lines[0].strip() if lines else 'Presentación',
            'subtitle': '',
            'slides': []
        }
        
        current_slide = None
        
        for line in lines[1:]:
            line = line.strip()
            if not line:
                continue
            
            # Detectar títulos de secciones
            if line.endswith(':') or (line.isupper() and len(line) < 60):
                if current_slide:
                    structure['slides'].append(current_slide)
                current_slide = {
                    'title': line.rstrip(':'),
                    'content': []
                }
            elif current_slide:
                current_slide['content'].append(line)
        
        if current_slide:
            structure['slides'].append(current_slide)
        
        return structure
    
    def summarize_content(self, text: str, max_points: int = 5) -> List[str]:
        """
        Resume contenido en puntos clave
        
        Args:
            text: Texto a resumir
            max_points: Número máximo de puntos
            
        Returns:
            Lista de puntos clave
        """
        # Implementación básica de resumen
        sentences = re.split(r'[.!?]+', text)
        sentences = [s.strip() for s in sentences if s.strip()]
        
        # Tomar las oraciones más relevantes (básico)
        key_points = sentences[:max_points]
        return [f"- {point}" for point in key_points]
    
    def generate_slide_content(self, topic: str, context: str = "") -> Dict:
        """
        Genera contenido para una diapositiva sobre un tema
        
        Args:
            topic: Tema de la diapositiva
            context: Contexto adicional
            
        Returns:
            Diccionario con título y contenido
        """
        # Implementación básica (se puede mejorar con IA real)
        return {
            'title': topic,
            'content': [
                f"Punto clave 1 sobre {topic}",
                f"Punto clave 2 sobre {topic}",
                f"Punto clave 3 sobre {topic}",
                "Información relevante adicional",
                "Conclusión o recomendación"
            ]
        }


def create_ppt_from_files(input_files: List[str], 
                         output_path: str,
                         template_path: Optional[str] = None,
                         use_ai: bool = True):
    """
    Función principal para crear PPT desde archivos
    
    Args:
        input_files: Lista de archivos de entrada
        output_path: Ruta de salida del PPT
        template_path: Plantilla opcional
        use_ai: Usar procesamiento con IA
    """
    generator = PPTGenerator(template_path)
    processor = AIContentProcessor() if use_ai else None
    
    all_structures = []
    
    for file_path in input_files:
        if not os.path.exists(file_path):
            print(f"Archivo no encontrado: {file_path}")
            continue
        
        ext = os.path.splitext(file_path)[1].lower()
        
        if ext == '.txt':
            if processor:
                with open(file_path, 'r', encoding='utf-8') as f:
                    text = f.read()
                structure = processor.extract_structure_from_text(text)
            else:
                structure = generator.process_text_file(file_path)
            all_structures.append(structure)
            
        elif ext == '.json':
            structure = generator.process_json_file(file_path)
            all_structures.append(structure)
            
        elif ext in ['.md', '.rst']:
            # Tratar como texto
            if processor:
                with open(file_path, 'r', encoding='utf-8') as f:
                    text = f.read()
                structure = processor.extract_structure_from_text(text)
            else:
                structure = generator.process_text_file(file_path)
            all_structures.append(structure)
    
    # Combinar estructuras
    combined_structure = {
        'title': all_structures[0].get('title', 'Presentación') if all_structures else 'Presentación',
        'subtitle': all_structures[0].get('subtitle', '') if all_structures else '',
        'slides': []
    }
    
    for struct in all_structures:
        combined_structure['slides'].extend(struct.get('slides', []))
    
    # Generar PPT
    generator.generate_from_structure(combined_structure, output_path)
    print(f"✓ Presentación creada exitosamente: {output_path}")


# Ejemplo de uso interactivo
def interactive_mode():
    """Modo interactivo para crear presentaciones"""
    print("=" * 60)
    print("SISTEMA DE GENERACIÓN DE PPT CON IA")
    print("=" * 60)
    
    files = []
    while True:
        file_path = input("\nIngrese ruta del archivo (o 'fin' para terminar): ").strip()
        if file_path.lower() in ['fin', 'exit', 'q']:
            break
        if os.path.exists(file_path):
            files.append(file_path)
            print(f"✓ Archivo agregado: {file_path}")
        else:
            print(f"✗ Archivo no encontrado: {file_path}")
    
    if not files:
        print("No se ingresaron archivos")
        return
    
    template = input("\nRuta de plantilla (opcional, Enter para saltar): ").strip()
    if not template or not os.path.exists(template):
        template = None
    
    output = input("Nombre del archivo de salida (default: presentacion.pptx): ").strip()
    if not output:
        output = "presentacion.pptx"
    if not output.endswith('.pptx'):
        output += '.pptx'
    
    use_ai = input("¿Usar procesamiento con IA? (s/n, default: s): ").strip().lower()
    use_ai = use_ai != 'n'
    
    print("\n" + "=" * 60)
    print("Generando presentación...")
    print("=" * 60)
    
    create_ppt_from_files(files, output, template, use_ai)


if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        # Modo línea de comandos
        output_file = sys.argv[-1] if sys.argv[-1].endswith('.pptx') else 'presentacion.pptx'
        input_files = sys.argv[1:-1] if sys.argv[-1].endswith('.pptx') else sys.argv[1:]
        template = None
        
        if '--template' in sys.argv:
            idx = sys.argv.index('--template')
            if idx + 1 < len(sys.argv):
                template = sys.argv[idx + 1]
        
        create_ppt_from_files(input_files, output_file, template)
    else:
        # Modo interactivo
        interactive_mode()
