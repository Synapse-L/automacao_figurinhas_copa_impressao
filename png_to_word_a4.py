#!/usr/bin/env python
# -*- coding: utf-8 -*-

import os
import sys
import argparse
from PIL import Image

try:
    from docx import Document
    from docx.shared import Cm, Pt
    from docx.enum.section import WD_ORIENT
    from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
except ImportError:
    print("Erro: A biblioteca 'python-docx' não está instalada.")
    print("Por favor, instale usando: pip install python-docx")
    sys.exit(1)

def remove_table_borders(table):
    """Remove todas as bordas da tabela modificando o XML subjacente."""
    tblPr = table._tbl.tblPr
    tblBorders = tblPr.first_child_found_in("w:tblBorders")
    if tblBorders is not None:
        tblPr.remove(tblBorders)
    
    new_borders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        new_borders.append(border)
    tblPr.append(new_borders)

def set_table_margins_to_zero(table):
    """Define as margens internas (padding) de todas as células da tabela para zero."""
    tblPr = table._tbl.tblPr
    tblCellMar = tblPr.first_child_found_in("w:tblCellMar")
    if tblCellMar is not None:
        tblPr.remove(tblCellMar)
        
    tblCellMar = OxmlElement('w:tblCellMar')
    for side in ['top', 'left', 'bottom', 'right']:
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), '0')
        m.set(qn('w:type'), 'dxa')
        tblCellMar.append(m)
    tblPr.append(tblCellMar)

def create_double_image_doc(image_path, output_path, margin_cm=0.0, preserve_aspect=False):
    # Verificar se a imagem existe
    if not os.path.exists(image_path):
        print(f"Erro: O arquivo de imagem '{image_path}' não foi encontrado.")
        sys.exit(1)
        
    print(f"Processando imagem: {image_path}")
    
    # Abrir imagem com Pillow para ler dimensões
    try:
        with Image.open(image_path) as img:
            img_width_px, img_height_px = img.size
            img_format = img.format
            print(f"Dimensões da imagem original: {img_width_px}x{img_height_px} px ({img_format})")
    except Exception as e:
        print(f"Erro ao abrir a imagem: {e}")
        sys.exit(1)

    # Iniciar documento Word
    doc = Document()
    
    # Obter a primeira seção
    section = doc.sections[0]
    
    # Configurar tamanho do papel para A4 em modo Paisagem
    # A4: 29.7cm (largura) x 21.0cm (altura)
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    
    # Definir margens da página
    section.top_margin = Cm(margin_cm)
    section.bottom_margin = Cm(margin_cm)
    section.left_margin = Cm(margin_cm)
    section.right_margin = Cm(margin_cm)
    
    # Calcular espaço disponível para a tabela
    available_width_cm = 29.7 - (2 * margin_cm)
    available_height_cm = 21.0 - (2 * margin_cm)
    
    # Largura de cada célula da tabela (metade do espaço disponível)
    cell_width_cm = available_width_cm / 2.0
    
    # Altura da linha (com uma margem de segurança de 0.2cm para evitar que a
    # quebra de parágrafo final empurre para uma segunda página em branco)
    row_height_cm = available_height_cm - 0.2
    if row_height_cm < 1.0:
        row_height_cm = available_height_cm  # fallback se a margem for muito grande
        
    print(f"Configuração do Layout:")
    print(f"  - Largura total disponível: {available_width_cm:.2f} cm")
    print(f"  - Altura total disponível: {available_height_cm:.2f} cm")
    print(f"  - Largura de cada metade: {cell_width_cm:.2f} cm")
    print(f"  - Altura da imagem de saída: {row_height_cm:.2f} cm")
    
    # Criar tabela com 1 linha e 2 colunas
    table = doc.add_table(rows=1, cols=2)
    table.autofit = False
    table.allow_autofit = False
    
    # Remover bordas e margens das células
    remove_table_borders(table)
    set_table_margins_to_zero(table)
    
    # Configurar altura da linha
    row = table.rows[0]
    row.height = Cm(row_height_cm)
    row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    
    # Configurar largura das células e inserir a imagem em cada uma
    for i, cell in enumerate(row.cells):
        cell.width = Cm(cell_width_cm)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        
        # Obter o parágrafo padrão na célula
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        
        # Calcular dimensões da imagem dentro da célula
        if preserve_aspect:
            # Preservar proporção da imagem
            # Converter cm para pixels equivalentes para cálculo de proporção (razão)
            ratio_img = img_width_px / img_height_px
            ratio_cell = cell_width_cm / row_height_cm
            
            if ratio_img > ratio_cell:
                # Limitado pela largura
                final_width = Cm(cell_width_cm)
                final_height = Cm(cell_width_cm / ratio_img)
            else:
                # Limitado pela altura
                final_height = Cm(row_height_cm)
                final_width = Cm(row_height_cm * ratio_img)
        else:
            # Esticar a imagem para cobrir exatamente a metade da folha
            final_width = Cm(cell_width_cm)
            final_height = Cm(row_height_cm)
            
        # Adicionar imagem na célula
        run = p.add_run()
        run.add_picture(image_path, width=final_width, height=final_height)
        
    # Adicionar o parágrafo obrigatório final APÓS a tabela
    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(0)
    p_end.paragraph_format.space_after = Pt(0)
    p_end.paragraph_format.line_spacing = Pt(1)
    
    # Forçar o tamanho da fonte a ser o menor possível (1pt)
    run_end = p_end.add_run()
    run_end.font.size = Pt(1)
    run_end.text = ""
    
    # Remover o primeiro parágrafo vazio (que é criado por padrão antes da tabela)
    # para que a tabela fique exatamente no topo da página
    if len(doc.paragraphs) > 1:
        p_first = doc.paragraphs[0]
        p_first._element.getparent().remove(p_first._element)
    
    # Salvar o documento
    try:
        doc.save(output_path)
        print(f"\nSucesso! Documento Word criado em: {output_path}")
    except Exception as e:
        print(f"Erro ao salvar o arquivo Word: {e}")
        sys.exit(1)

def main():
    parser = argparse.ArgumentParser(
        description="Gera um documento Word A4 Paisagem com uma imagem PNG duplicada lado a lado."
    )
    parser.add_argument("imagem", help="Caminho para a imagem .png de entrada")
    parser.add_argument("-o", "--output", help="Caminho do arquivo .docx de saída (opcional)")
    parser.add_argument(
        "-m", "--margin", type=float, default=0.0,
        help="Margem da página em cm (padrão: 0.0 para cobrir toda a folha)"
    )
    parser.add_argument(
        "--aspect", action="store_true",
        help="Preserva a proporção da imagem original (padrão: estica para cobrir exatamente a metade)"
    )
    
    args = parser.parse_args()
    
    image_path = os.path.abspath(args.imagem)
    
    # Determinar caminho de saída
    if args.output:
        output_path = os.path.abspath(args.output)
    else:
        base, _ = os.path.splitext(image_path)
        output_path = f"{base}_lado_a_lado.docx"
        
    create_double_image_doc(
        image_path=image_path,
        output_path=output_path,
        margin_cm=args.margin,
        preserve_aspect=args.aspect
    )

if __name__ == "__main__":
    main()
