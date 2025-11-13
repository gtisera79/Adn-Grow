#!/usr/bin/env python3
"""
PowerPoint Presentation Generator with 3D Model Placeholders
For Adn Growshop - Tienda de Cultivo
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def create_gradient_background(slide, color1, color2):
    """Add a gradient background to a slide"""
    background = slide.background
    fill = background.fill
    fill.gradient()
    fill.gradient_angle = 90.0
    fill.gradient_stops[0].color.rgb = color1
    fill.gradient_stops[1].color.rgb = color2

def add_title_slide(prs):
    """Create title slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Gradient background - Green theme for grow shop
    create_gradient_background(slide, RGBColor(34, 139, 34), RGBColor(0, 100, 0))
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "ADN GROWSHOP"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(60)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(3.8), Inches(8), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Tienda de Cultivo Profesional"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(32)
    subtitle_para.font.color.rgb = RGBColor(200, 255, 200)
    subtitle_para.alignment = PP_ALIGN.CENTER
    
    # Location
    location_box = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(8), Inches(0.5))
    location_frame = location_box.text_frame
    location_frame.text = "Tacuari 238, Baigorria, Santa Fe"
    location_para = location_frame.paragraphs[0]
    location_para.font.size = Pt(18)
    location_para.font.color.rgb = RGBColor(255, 255, 255)
    location_para.alignment = PP_ALIGN.CENTER

def add_3d_model_slide(prs, title, description):
    """Create a slide with 3D model placeholder"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout
    
    # Gradient background
    create_gradient_background(slide, RGBColor(240, 248, 255), RGBColor(176, 224, 230))
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = title
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 100, 0)
    title_para.alignment = PP_ALIGN.CENTER
    
    # 3D Model Placeholder (large rectangle with text)
    placeholder = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1.5), Inches(1.5), Inches(7), Inches(4)
    )
    placeholder.fill.solid()
    placeholder.fill.fore_color.rgb = RGBColor(220, 255, 220)
    placeholder.line.color.rgb = RGBColor(0, 150, 0)
    placeholder.line.width = Pt(3)
    
    # Text in placeholder
    text_frame = placeholder.text_frame
    text_frame.text = "🎯 MODELO 3D AQUÍ\n\n"
    text_frame.paragraphs[0].font.size = Pt(36)
    text_frame.paragraphs[0].font.bold = True
    text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 100, 0)
    text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Add instruction text
    p = text_frame.add_paragraph()
    p.text = "Insertar → Modelos 3D → Desde archivo"
    p.font.size = Pt(18)
    p.font.color.rgb = RGBColor(50, 50, 50)
    p.alignment = PP_ALIGN.CENTER
    
    # Description box
    desc_box = slide.shapes.add_textbox(Inches(1), Inches(5.8), Inches(8), Inches(1))
    desc_frame = desc_box.text_frame
    desc_frame.text = description
    desc_frame.word_wrap = True
    desc_para = desc_frame.paragraphs[0]
    desc_para.font.size = Pt(16)
    desc_para.font.color.rgb = RGBColor(50, 50, 50)
    desc_para.alignment = PP_ALIGN.CENTER

def add_product_showcase_slide(prs):
    """Create product showcase slide with multiple 3D model placeholders"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Gradient background
    create_gradient_background(slide, RGBColor(255, 250, 240), RGBColor(240, 255, 240))
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Nuestros Productos"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 100, 0)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Create 3 product placeholders
    products = [
        ("Iluminación LED", Inches(0.5)),
        ("Sistemas de Riego", Inches(3.5)),
        ("Nutrientes", Inches(6.5))
    ]
    
    for product_name, left_pos in products:
        # Product placeholder
        placeholder = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            left_pos, Inches(1.5), Inches(2.8), Inches(3)
        )
        placeholder.fill.solid()
        placeholder.fill.fore_color.rgb = RGBColor(230, 255, 230)
        placeholder.line.color.rgb = RGBColor(0, 150, 0)
        placeholder.line.width = Pt(2)
        
        # Text in placeholder
        text_frame = placeholder.text_frame
        text_frame.text = "🎯\n3D"
        text_frame.paragraphs[0].font.size = Pt(48)
        text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        
        # Product name
        name_box = slide.shapes.add_textbox(left_pos, Inches(4.7), Inches(2.8), Inches(0.5))
        name_frame = name_box.text_frame
        name_frame.text = product_name
        name_para = name_frame.paragraphs[0]
        name_para.font.size = Pt(18)
        name_para.font.bold = True
        name_para.font.color.rgb = RGBColor(0, 100, 0)
        name_para.alignment = PP_ALIGN.CENTER

def add_instructions_slide(prs):
    """Create instructions slide for adding 3D models"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Gradient background
    create_gradient_background(slide, RGBColor(255, 255, 240), RGBColor(240, 248, 255))
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Cómo Agregar Modelos 3D"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 100, 0)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Instructions box
    instructions_box = slide.shapes.add_textbox(Inches(1.5), Inches(1.5), Inches(7), Inches(4.5))
    text_frame = instructions_box.text_frame
    text_frame.word_wrap = True
    
    instructions = [
        "1. Abrir PowerPoint y seleccionar la diapositiva",
        "",
        "2. Ir a: Insertar → Modelos 3D → Desde archivo",
        "",
        "3. Seleccionar archivo 3D (formatos: .glb, .fbx, .obj, .3mf)",
        "",
        "4. Ajustar tamaño y posición del modelo",
        "",
        "5. Rotar el modelo usando los controles 3D",
        "",
        "6. Aplicar animaciones si lo deseas",
        "",
        "💡 Tip: Puedes descargar modelos 3D gratuitos de:",
        "   • Sketchfab.com",
        "   • TurboSquid.com",
        "   • Free3D.com"
    ]
    
    for i, instruction in enumerate(instructions):
        if i == 0:
            text_frame.text = instruction
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
            p.text = instruction
        
        if instruction.startswith("💡"):
            p.font.size = Pt(16)
            p.font.bold = True
            p.font.color.rgb = RGBColor(255, 140, 0)
        elif instruction.startswith("   •"):
            p.font.size = Pt(14)
            p.font.color.rgb = RGBColor(100, 100, 100)
            p.level = 1
        elif instruction.strip() == "":
            p.font.size = Pt(8)
        else:
            p.font.size = Pt(18)
            p.font.color.rgb = RGBColor(50, 50, 50)

def add_contact_slide(prs):
    """Create contact/closing slide"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    
    # Gradient background
    create_gradient_background(slide, RGBColor(34, 139, 34), RGBColor(0, 100, 0))
    
    # Title
    title_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "¡Gracias!"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    
    # Contact info
    contact_box = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(3))
    text_frame = contact_box.text_frame
    text_frame.word_wrap = True
    
    contact_info = [
        "ADN GROWSHOP",
        "Tienda de Cultivo Profesional",
        "",
        "📍 Tacuari 238, Baigorria, Santa Fe",
        "📱 WhatsApp: +54 9 341 650 0875",
        "📷 Instagram: @adn_grow",
        "",
        "www.adngrowshop.com"
    ]
    
    for i, line in enumerate(contact_info):
        if i == 0:
            text_frame.text = line
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
            p.text = line
        
        if i < 2:
            p.font.size = Pt(28)
            p.font.bold = True
        elif line.strip() == "":
            p.font.size = Pt(8)
        else:
            p.font.size = Pt(20)
        
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

def main():
    """Main function to create the presentation"""
    print("🎨 Creando presentación PowerPoint con modelos 3D...")
    
    # Create presentation
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Add slides
    print("📄 Agregando diapositiva de título...")
    add_title_slide(prs)
    
    print("📄 Agregando diapositivas con placeholders para modelos 3D...")
    add_3d_model_slide(
        prs,
        "Sistema de Cultivo Indoor",
        "Modelo 3D interactivo de un sistema completo de cultivo interior"
    )
    
    add_3d_model_slide(
        prs,
        "Iluminación LED Profesional",
        "Visualización 3D de nuestros sistemas de iluminación LED de última generación"
    )
    
    add_3d_model_slide(
        prs,
        "Sistema de Ventilación",
        "Modelo 3D del sistema de ventilación y control de clima"
    )
    
    print("📄 Agregando diapositiva de productos...")
    add_product_showcase_slide(prs)
    
    print("📄 Agregando diapositiva de instrucciones...")
    add_instructions_slide(prs)
    
    print("📄 Agregando diapositiva de contacto...")
    add_contact_slide(prs)
    
    # Save presentation
    filename = "adn_growshop_presentation.pptx"
    prs.save(filename)
    
    print(f"\n✅ ¡Presentación creada exitosamente!")
    print(f"📁 Archivo: {filename}")
    print(f"📊 Total de diapositivas: {len(prs.slides)}")
    print("\n💡 Próximos pasos:")
    print("   1. Abre el archivo en PowerPoint o LibreOffice Impress")
    print("   2. Reemplaza los placeholders con modelos 3D reales")
    print("   3. Usa: Insertar → Modelos 3D → Desde archivo")
    print("   4. Formatos compatibles: .glb, .fbx, .obj, .3mf")
    print("\n🌐 Recursos para modelos 3D gratuitos:")
    print("   • https://sketchfab.com")
    print("   • https://www.turbosquid.com/Search/3D-Models/free")
    print("   • https://free3d.com")

if __name__ == "__main__":
    main()
