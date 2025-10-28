import json
import os
from datetime import datetime
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

class PresentationGenerator:
    def __init__(self):
        self.prs = None
        self.slide_layouts = {}
        
    def load_layouts(self, config_file='config.json'):
        # Макеты слайдов
        try:
            with open(config_file, 'r', encoding='utf-8') as f:
                config = json.load(f)
            return config.get('slide_layouts', {})
        except FileNotFoundError:
            # Слайды по умолчанию
            return {
                "title_slide": {
                    "title": {"x": 1, "y": 2, "width": 8, "height": 1.5, "font_size": 44, "bold": True},
                    "subtitle": {"x": 1, "y": 4, "width": 8, "height": 1, "font_size": 24}
                },
                "content_slide": {
                    "title": {"x": 0.5, "y": 0.5, "width": 9, "height": 1, "font_size": 32, "bold": True},
                    "content": {"x": 1, "y": 1.5, "width": 7, "height": 5, "font_size": 18}
                },
                "two_column_slide": {
                    "title": {"x": 0.5, "y": 0.5, "width": 9, "height": 1, "font_size": 32, "bold": True},
                    "left_column": {"x": 0.5, "y": 1.5, "width": 4, "height": 5, "font_size": 16},
                    "right_column": {"x": 5, "y": 1.5, "width": 4, "height": 5, "font_size": 16}
                }
            }
    
    def create_presentation(self):
        # новая презент
        self.prs = Presentation()
        self.slide_layouts = self.load_layouts()
        
    def add_title_slide(self, title, subtitle=None):
        # титульный
        layout = self.slide_layouts['title_slide']
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[0])  # Title slide layout
        
        # заголовок
        title_box = slide.shapes.add_textbox(
            Inches(layout['title']['x']), Inches(layout['title']['y']),
            Inches(layout['title']['width']), Inches(layout['title']['height'])
        )
        title_frame = title_box.text_frame
        title_frame.text = title
        self._format_text(title_frame, layout['title'])
        
        # подзаголовок если есть
        if subtitle:
            subtitle_box = slide.shapes.add_textbox(
                Inches(layout['subtitle']['x']), Inches(layout['subtitle']['y']),
                Inches(layout['subtitle']['width']), Inches(layout['subtitle']['height'])
            )
            subtitle_frame = subtitle_box.text_frame
            subtitle_frame.text = subtitle
            self._format_text(subtitle_frame, layout['subtitle'])
    
    def add_content_slide(self, title, content):
        # слайд с текстом
        layout = self.slide_layouts['content_slide']
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[1])  # Content slide layout
        
        # Заголовок
        title_box = slide.shapes.add_textbox(
            Inches(layout['title']['x']), Inches(layout['title']['y']),
            Inches(layout['title']['width']), Inches(layout['title']['height'])
        )
        title_frame = title_box.text_frame
        title_frame.text = title
        self._format_text(title_frame, layout['title'])
        
        # текст
        content_box = slide.shapes.add_textbox(
            Inches(layout['content']['x']), Inches(layout['content']['y']),
            Inches(layout['content']['width']), Inches(layout['content']['height'])
        )
        content_frame = content_box.text_frame
        self._add_nested_content(content_frame, content, layout['content']['font_size'])
    
    def add_two_column_slide(self, title, left_content, right_content):
        # слайд где две колонки текста
        layout = self.slide_layouts['two_column_slide']
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[3])  # Two content layout
        
        # Заголовок
        title_box = slide.shapes.add_textbox(
            Inches(layout['title']['x']), Inches(layout['title']['y']),
            Inches(layout['title']['width']), Inches(layout['title']['height'])
        )
        title_frame = title_box.text_frame
        title_frame.text = title
        self._format_text(title_frame, layout['title'])
        
        # текст слева
        left_box = slide.shapes.add_textbox(
            Inches(layout['left_column']['x']), Inches(layout['left_column']['y']),
            Inches(layout['left_column']['width']), Inches(layout['left_column']['height'])
        )
        left_frame = left_box.text_frame
        self._add_nested_content(left_frame, left_content, layout['left_column']['font_size'])
        
        # текст справа
        right_box = slide.shapes.add_textbox(
            Inches(layout['right_column']['x']), Inches(layout['right_column']['y']),
            Inches(layout['right_column']['width']), Inches(layout['right_column']['height'])
        )
        right_frame = right_box.text_frame
        self._add_nested_content(right_frame, right_content, layout['right_column']['font_size'])
    
    def _format_text(self, text_frame, style):
        # стиль
        for paragraph in text_frame.paragraphs:
            paragraph.alignment = PP_ALIGN.CENTER
            run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
            font = run.font
            font.size = Pt(style.get('font_size', 18))
            font.bold = style.get('bold', False)
            font.name = 'Arial'
    
    def _add_nested_content(self, text_frame, content, base_font_size):
        """Добавляет вложенный контент с разными уровнями"""
        if isinstance(content, str):
            # Простой текст
            p = text_frame.paragraphs[0] if text_frame.paragraphs else text_frame.add_paragraph()
            p.text = content
            p.font.size = Pt(base_font_size)
        elif isinstance(content, list):
            # Список элементов
            for item in content:
                if isinstance(item, dict):
                    # Вложенная структура
                    level = item.get('level', 0)
                    text = item.get('text', '')
                    p = text_frame.add_paragraph()
                    p.text = text
                    p.level = level
                    p.font.size = Pt(max(base_font_size - level * 2, 10))
                else:
                    # Простой пункт списка
                    p = text_frame.add_paragraph()
                    p.text = str(item)
                    p.font.size = Pt(base_font_size)
    
    def generate_from_json(self, json_file):
        """Генерирует презентацию из JSON-файла"""
        with open(json_file, 'r', encoding='utf-8') as f:
            data = json.load(f)
        
        self.create_presentation()
        
        for slide_data in data.get('slides', []):
            slide_type = slide_data.get('type', 'content_slide')
            
            if slide_type == 'title_slide':
                self.add_title_slide(
                    slide_data.get('title', ''),
                    slide_data.get('subtitle', '')
                )
            elif slide_type == 'content_slide':
                self.add_content_slide(
                    slide_data.get('title', ''),
                    slide_data.get('content', [])
                )
            elif slide_type == 'two_column_slide':
                self.add_two_column_slide(
                    slide_data.get('title', ''),
                    slide_data.get('left_content', []),
                    slide_data.get('right_content', [])
                )
        
        # Сохраняем с timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"presentation_{timestamp}.pptx"
        self.prs.save(filename)
        print(f"Презентация сохранена как: {filename}")
        return filename

def main():
    generator = PresentationGenerator()
    
    # Генерируем из example_data.json
    try:
        generator.generate_from_json('example_data.json')
    except FileNotFoundError:
        print("Файл example_data.json не найден. Создайте файл с данными.")


if __name__ == "__main__":
    main()