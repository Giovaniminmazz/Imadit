#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import sys
from pathlib import Path
from docx import Document

def test_headers_footers(docx_file):
    """Test script to check headers and footers in a document"""
    try:
        doc = Document(docx_file)
        file_name = Path(docx_file).name
        
        print(f"\n🔍 ANALIZANDO ESTRUCTURA DE ENCABEZADOS/PIES DE PÁGINA: {file_name}")
        print(f"   📄 Total de secciones: {len(doc.sections)}")
        
        has_headers = False
        has_footers = False
        header_content = []
        footer_content = []
        
        for section_idx, section in enumerate(doc.sections):
            print(f"   🔍 Sección {section_idx + 1}:")
            
            # Verificar encabezados
            if hasattr(section, 'header') and section.header is not None:
                has_headers = True
                print(f"      ✅ Tiene encabezado")
                print(f"      📝 Párrafos en encabezado: {len(section.header.paragraphs)}")
                
                for para_idx, paragraph in enumerate(section.header.paragraphs):
                    if paragraph.text.strip():
                        header_content.append(paragraph.text.strip())
                        print(f"      📝 Párrafo {para_idx + 1}: '{paragraph.text[:50]}...'")
                    else:
                        print(f"      📝 Párrafo {para_idx + 1}: (vacío)")
            else:
                print(f"      ❌ NO tiene encabezado")
            
            # Verificar pies de página
            if hasattr(section, 'footer') and section.footer is not None:
                has_footers = True
                print(f"      ✅ Tiene pie de página")
                print(f"      📝 Párrafos en pie de página: {len(section.footer.paragraphs)}")
                
                for para_idx, paragraph in enumerate(section.footer.paragraphs):
                    if paragraph.text.strip():
                        footer_content.append(paragraph.text.strip())
                        print(f"      📝 Párrafo {para_idx + 1}: '{paragraph.text[:50]}...'")
                    else:
                        print(f"      📝 Párrafo {para_idx + 1}: (vacío)")
            else:
                print(f"      ❌ NO tiene pie de página")
        
        # Resumen
        print(f"\n📊 RESUMEN PARA {file_name}:")
        print(f"   📄 Encabezados: {'✅ SÍ' if has_headers else '❌ NO'}")
        print(f"   📄 Pies de página: {'✅ SÍ' if has_footers else '❌ NO'}")
        
        if has_headers:
            print(f"   📝 Contenido de encabezados: {len(header_content)} elementos")
            for i, content in enumerate(header_content[:3]):  # Mostrar solo los primeros 3
                print(f"      {i+1}. '{content[:50]}...'")
        
        if has_footers:
            print(f"   📝 Contenido de pies de página: {len(footer_content)} elementos")
            for i, content in enumerate(footer_content[:3]):  # Mostrar solo los primeros 3
                print(f"      {i+1}. '{content[:50]}...'")
        
        return has_headers, has_footers
        
    except Exception as e:
        print(f"❌ Error analizando estructura: {str(e)}")
        return False, False

if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Uso: python test_headers.py <archivo.docx>")
        sys.exit(1)
    
    docx_file = sys.argv[1]
    if not Path(docx_file).exists():
        print(f"❌ El archivo {docx_file} no existe")
        sys.exit(1)
    
    test_headers_footers(docx_file) 