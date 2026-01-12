import os
import sys
import argparse
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from jinja2 import Environment, FileSystemLoader

class PPTX2Beamer:
    def __init__(self, pptx_path, output_dir, template_dir):
        self.pptx_path = pptx_path
        self.output_dir = output_dir
        self.template_dir = template_dir
        self.images_dir = os.path.join(output_dir, 'images')
        os.makedirs(self.images_dir, exist_ok=True)
        
        self.prs = Presentation(pptx_path)
        self.slides_data = []
        
        # PPT dimensions in EMU (English Metric Units)
        self.width_emu = self.prs.slide_width
        self.height_emu = self.prs.slide_height
        
        # Beamer default is often 128mm x 96mm (4:3) or 160mm x 90mm (16:9)
        # We will normalize coordinates to [0, 1] for the template
        
    def emu_to_rel(self, emu, total_emu):
        return emu / total_emu

    def process_slides(self):
        for i, slide in enumerate(self.prs.slides):
            slide_info = {
                'index': i + 1,
                'title': '',
                'elements': []
            }
            
            if slide.shapes.title:
                slide_info['title'] = slide.shapes.title.text
            
            for shape in slide.shapes:
                # Skip title as it's handled separately or can be treated as text box
                if shape == slide.shapes.title:
                    continue
                
                element = {
                    'x': self.emu_to_rel(shape.left, self.width_emu),
                    'y': self.emu_to_rel(shape.top, self.height_emu),
                    'w': self.emu_to_rel(shape.width, self.width_emu),
                    'h': self.emu_to_rel(shape.height, self.height_emu),
                }
                
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    image_filename = f'slide_{i+1}_image_{shape.shape_id}.png'
                    image_path = os.path.join(self.images_dir, image_filename)
                    with open(image_path, 'wb') as f:
                        f.write(shape.image.blob)
                    element['type'] = 'image'
                    element['content'] = f'images/{image_filename}'
                    slide_info['elements'].append(element)
                    
                elif shape.has_text_frame:
                    element['type'] = 'text'
                    element['content'] = shape.text_frame.text.replace('&', '\\&').replace('%', '\\%').replace('$', '\\$')
                    # Basic font size estimation
                    if shape.text_frame.paragraphs and shape.text_frame.paragraphs[0].font.size:
                        element['font_size'] = shape.text_frame.paragraphs[0].font.size.pt
                    else:
                        element['font_size'] = 12
                    slide_info['elements'].append(element)
                
                elif shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                    element['type'] = 'shape'
                    element['shape_name'] = shape.name
                    slide_info['elements'].append(element)
            
            self.slides_data.append(slide_info)

    def render(self):
        env = Environment(loader=FileSystemLoader(self.template_dir))
        template = env.get_template('beamer_template.tex.j2')
        
        aspect_ratio = "169" if abs(self.width_emu / self.height_emu - 16/9) < 0.1 else "43"
        
        output_content = template.render(
            slides=self.slides_data,
            aspect_ratio=aspect_ratio
        )
        
        tex_path = os.path.join(self.output_dir, 'presentation.tex')
        with open(tex_path, 'w', encoding='utf-8') as f:
            f.write(output_content)
        print(f"Generated LaTeX file at: {tex_path}")

def main():
    parser = argparse.ArgumentParser(description='Convert PPTX to LaTeX Beamer')
    parser.add_argument('input', help='Path to input .pptx file')
    parser.add_argument('--output', default='output', help='Output directory')
    parser.add_argument('--templates', default='templates', help='Templates directory')
    
    args = parser.parse_args()
    
    if not os.path.exists(args.input):
        print(f"Error: File {args.input} not found.")
        sys.exit(1)
        
    converter = PPTX2Beamer(args.input, args.output, args.templates)
    converter.process_slides()
    converter.render()

if __name__ == '__main__':
    main()
