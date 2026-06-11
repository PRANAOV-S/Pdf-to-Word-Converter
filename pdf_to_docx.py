"""
pdf_to_docx.py - Enhanced PDF to DOCX with high-accuracy layout preservation
"""

import logging
import os
import io
from pathlib import Path
from typing import Optional, Tuple, List, Dict
import numpy as np

import pdfplumber
from pdf2image import convert_from_path
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT

try:
    # pyrefly: ignore [missing-import]
    from paddleocr import PaddleOCR
    PADDLEOCR_AVAILABLE = True
except ImportError:
    PADDLEOCR_AVAILABLE = False
    logging.warning("PaddleOCR not installed. Run: pip install paddlepaddle paddleocr")


def parse_font_properties(fontname: Optional[str]) -> Tuple[str, bool, bool]:
    """Extract font family name, bold, and italic flags from PDF font name."""
    if not fontname:
        return "Arial", False, False
    
    # Strip subset prefix like 'AAAAAC+'
    if '+' in fontname:
        fontname = fontname.split('+', 1)[1]
        
    lower_name = fontname.lower()
    is_bold = "bold" in lower_name or "bd" in lower_name or "-bold" in lower_name
    is_italic = "italic" in lower_name or "oblique" in lower_name or "it" in lower_name
    
    # Clean font family name
    clean_name = fontname
    for suffix in [
        "PS-BoldItalicMT", "PS-BoldMT", "PS-ItalicMT", "PSMT", 
        "-BoldItalic", "-Bold", "-Italic", "-Regular", 
        "BoldItalic", "Bold", "Italic", "MT"
    ]:
        if clean_name.endswith(suffix):
            clean_name = clean_name[:-len(suffix)]
            break
            
    clean_name = clean_name.strip("-").strip()
    if not clean_name:
        clean_name = "Arial"
        
    return clean_name, is_bold, is_italic


def is_in_any_bbox(x0: float, top: float, x1: float, bottom: float, bboxes: List[Tuple[float, float, float, float]], tolerance: float = 1.0) -> bool:
    """Check if the given box is inside any of the provided bounding boxes."""
    for bx0, btop, bx1, bbottom in bboxes:
        if (x0 >= bx0 - tolerance and 
            x1 <= bx1 + tolerance and 
            top >= btop - tolerance and 
            bottom <= bbottom + tolerance):
            return True
    return False


def detect_gutter(page_width: float, non_table_chars: List[Dict]) -> Optional[float]:
    """Detect if page has two columns separated by a vertical gutter in the middle."""
    if not non_table_chars:
        return None
    
    mid_start = page_width * 0.4
    mid_end = page_width * 0.6
    
    step = 2.0
    x_coords = []
    curr_x = mid_start
    while curr_x <= mid_end:
        x_coords.append(curr_x)
        curr_x += step
        
    free_x = []
    for x in x_coords:
        intersect = False
        for c in non_table_chars:
            if c['x0'] < x < c['x1']:
                intersect = True
                break
        if not intersect:
            free_x.append(x)
            
    if not free_x:
        return None
        
    segments = []
    curr_seg = [free_x[0]]
    for x in free_x[1:]:
        if x - curr_seg[-1] <= step * 1.05:
            curr_seg.append(x)
        else:
            segments.append(curr_seg)
            curr_seg = [x]
    if curr_seg:
        segments.append(curr_seg)
        
    valid_segments = [s for s in segments if (s[-1] - s[0]) >= 15.0]
    if valid_segments:
        valid_segments.sort(key=lambda s: abs((s[0] + s[-1])/2 - page_width/2))
        best_segment = valid_segments[0]
        return (best_segment[0] + best_segment[-1]) / 2
        
    return None


def group_lines_into_paragraphs(lines: List[Dict], page_width: float) -> List[Dict]:
    """Group horizontal text lines into structured paragraphs with layout metadata."""
    if not lines:
        return []
    
    lines.sort(key=lambda l: l['top'])
    
    paragraphs = []
    current_para_lines = []
    
    for line in lines:
        if not current_para_lines:
            current_para_lines.append(line)
        else:
            prev_line = current_para_lines[-1]
            vertical_gap = line['top'] - prev_line['bottom']
            
            # Determine threshold based on line font size to support different line heights (e.g. 1.5 spacing)
            prev_size = prev_line['runs'][0].get('size', 11.0) if prev_line.get('runs') else 11.0
            curr_size = line['runs'][0].get('size', 11.0) if line.get('runs') else 11.0
            max_size = max(prev_size, curr_size)
            threshold = max(11.5, max_size * 0.9)
            
            # Prevent merging if font sizes differ significantly (e.g. title/subtitle) or if lines contain tab stops (e.g. student list)
            size_diff = abs(prev_size - curr_size)
            has_tabs = len(prev_line.get('tab_stops', [])) > 0 or len(line.get('tab_stops', [])) > 0
            
            # Prevent merging if they lie on different sides of the page center
            page_center = page_width / 2.0
            prev_is_left = prev_line['x1'] <= page_center + 15
            prev_is_right = prev_line['x0'] >= page_center - 15
            curr_is_left = line['x1'] <= page_center + 15
            curr_is_right = line['x0'] >= page_center - 15
            col_mismatch = (prev_is_left and curr_is_right) or (prev_is_right and curr_is_left)
            
            if vertical_gap <= threshold and size_diff <= 1.5 and not has_tabs and not col_mismatch:
                current_para_lines.append(line)
            else:
                paragraphs.append(current_para_lines)
                current_para_lines = [line]
                
    if current_para_lines:
        paragraphs.append(current_para_lines)
        
    para_objects = []
    page_center = page_width / 2
    
    for para_lines in paragraphs:
        min_x = min(l['x0'] for l in para_lines)
        max_x = max(l['x1'] for l in para_lines)
        top_y = min(l['top'] for l in para_lines)
        bottom_y = max(l['bottom'] for l in para_lines)
        line_center = (min_x + max_x) / 2
        
        alignment = WD_ALIGN_PARAGRAPH.LEFT
        if len(para_lines) > 1:
            last_line = para_lines[-1]
            last_center = (last_line['x0'] + last_line['x1']) / 2
            last_width = last_line['x1'] - last_line['x0']
            # Center if the last line center matches page center AND it starts inside the paragraph left margin
            if (abs(last_center - page_center) < 25 and 
                last_width < page_width * 0.8 and 
                (last_line['x0'] - min_x) > 15.0):
                alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            line = para_lines[0]
            line_center = (line['x0'] + line['x1']) / 2
            line_width = line['x1'] - line['x0']
            if abs(line_center - page_center) < 25 and line_width < page_width * 0.8:
                alignment = WD_ALIGN_PARAGRAPH.CENTER
                
        if alignment == WD_ALIGN_PARAGRAPH.LEFT:
            last_line = para_lines[-1]
            if last_line['x0'] > page_width * 0.4 and last_line['x1'] > page_width * 0.8:
                alignment = WD_ALIGN_PARAGRAPH.RIGHT
            
        para_runs = []
        for i, line in enumerate(para_lines):
            if i > 0 and para_runs and not para_runs[-1]['text'].endswith(" "):
                para_runs[-1]['text'] += " "
            para_runs.extend(line['runs'])
            
        cleaned_runs = []
        for run in para_runs:
            if not cleaned_runs:
                cleaned_runs.append(run.copy())
            else:
                prev = cleaned_runs[-1]
                if run['fontname'] == prev['fontname'] and run['size'] == prev['size']:
                    prev['text'] += run['text']
                else:
                    cleaned_runs.append(run.copy())
                    
        # Collect all custom tab stops for this paragraph
        para_tab_stops = []
        for l in para_lines:
            para_tab_stops.extend(l.get('tab_stops', []))
        para_tab_stops = sorted(list(set(para_tab_stops)))
        
        # Calculate original line spacing if there are multiple lines
        original_line_spacings = []
        if len(para_lines) > 1:
            for i in range(1, len(para_lines)):
                prev_line = para_lines[i-1]
                line = para_lines[i]
                baseline_dist = line['top'] - prev_line['top']
                
                prev_size = prev_line['runs'][0].get('size', 11.0) if prev_line.get('runs') else 11.0
                curr_size = line['runs'][0].get('size', 11.0) if line.get('runs') else 11.0
                avg_size = (prev_size + curr_size) / 2.0
                if avg_size > 0:
                    spacing_mult = baseline_dist / avg_size
                    # Limit the line spacing to reasonable values to avoid weird OCR/PDF anomalies
                    spacing_mult = max(0.8, min(2.5, spacing_mult))
                    original_line_spacings.append(spacing_mult)
        
        avg_line_spacing = float(np.mean(original_line_spacings)) if original_line_spacings else 1.15
                    
        para_objects.append({
            'type': 'paragraph',
            'runs': cleaned_runs,
            'alignment': alignment,
            'top': top_y,
            'bottom': bottom_y,
            'x0': min_x,
            'x1': max_x,
            'tab_stops': para_tab_stops,
            'original_line_spacing': avg_line_spacing
        })
        
    return para_objects


def sort_page_elements_two_column(elements: List[Dict], gutter_x: float) -> List[Dict]:
    """Sort mixed paragraph, table, and image elements correctly using vertical bands for multi-column pages."""
    span_elements = []
    column_elements = []
    
    for e in elements:
        if e['type'] in ('paragraph', 'image'):
            min_x, max_x = e['x0'], e['x1']
        else:
            bbox = e['bbox']
            min_x, max_x = bbox[0], bbox[2]
            
        if min_x < gutter_x - 10 and max_x > gutter_x + 10:
            span_elements.append(e)
        else:
            column_elements.append(e)
            
    span_elements.sort(key=lambda x: x['top'])
    sorted_elements = []
    curr_top = 0.0
    
    for span in span_elements:
        span_top = span['top']
        span_bottom = span.get('bottom', span_top + 10)
        
        band_cols = [c for c in column_elements if curr_top <= c['top'] < span_top]
        left_cols = []
        right_cols = []
        for c in band_cols:
            if c['type'] in ('paragraph', 'image'):
                center = (c['x0'] + c['x1']) / 2
            else:
                bbox = c['bbox']
                center = (bbox[0] + bbox[2]) / 2
                
            if center < gutter_x:
                left_cols.append(c)
            else:
                right_cols.append(c)
                
        left_cols.sort(key=lambda x: x['top'])
        right_cols.sort(key=lambda x: x['top'])
        
        sorted_elements.extend(left_cols)
        sorted_elements.extend(right_cols)
        sorted_elements.append(span)
        curr_top = span_bottom
        
    band_cols = [c for c in column_elements if c['top'] >= curr_top]
    left_cols = []
    right_cols = []
    for c in band_cols:
        if c['type'] in ('paragraph', 'image'):
            center = (c['x0'] + c['x1']) / 2
        else:
            bbox = c['bbox']
            center = (bbox[0] + bbox[2]) / 2
            
        if center < gutter_x:
            left_cols.append(c)
        else:
            right_cols.append(c)
            
    left_cols.sort(key=lambda x: x['top'])
    right_cols.sort(key=lambda x: x['top'])
    
    sorted_elements.extend(left_cols)
    sorted_elements.extend(right_cols)
    
    return sorted_elements


def classify_element_columns(elements: List[Dict], page_width: float) -> List[Dict]:
    """Group elements that are side-by-side on the page into side_by_side elements."""
    if not elements:
        return []
        
    page_center = page_width / 2.0
    
    # First, sort all elements by top coordinate
    elements.sort(key=lambda e: e['top'])
    
    # Assign each element a classification: 'left', 'right', or 'span'
    classified = []
    for e in elements:
        if e['type'] == 'side_by_side':
            classified.append({
                'element': e,
                'class': 'span',
                'top': e['top'],
                'bottom': e.get('bottom', e['top'] + 10.0)
            })
            continue
            
        x0 = e['bbox'][0] if e['type'] == 'table' else e['x0']
        x1 = e['bbox'][2] if e['type'] == 'table' else e['x1']
        
        center = (x0 + x1) / 2.0
        width = x1 - x0
        
        is_span = False
        if width > page_width * 0.65:
            is_span = True
        elif x0 < page_center - 30 and x1 > page_center + 30:
            is_span = True
        elif e['type'] == 'table':
            is_span = True
            
        if is_span:
            classification = 'span'
        elif x1 <= page_center + 15:
            classification = 'left'
        elif x0 >= page_center - 15:
            classification = 'right'
        else:
            classification = 'span'
            
        classified.append({
            'element': e,
            'class': classification,
            'top': e['top'],
            'bottom': e.get('bottom', e['top'] + 10.0)
        })
        
    grouped_elements = []
    i = 0
    n = len(classified)
    
    while i < n:
        curr = classified[i]
        
        if curr['class'] == 'span':
            grouped_elements.append(curr['element'])
            i += 1
            continue
            
        sub_group = [curr]
        j = i + 1
        while j < n and classified[j]['class'] != 'span':
            sub_group.append(classified[j])
            j += 1
            
        has_left = any(item['class'] == 'left' for item in sub_group)
        has_right = any(item['class'] == 'right' for item in sub_group)
        
        if has_left and has_right:
            left_col_elems = [item['element'] for item in sub_group if item['class'] == 'left']
            right_col_elems = [item['element'] for item in sub_group if item['class'] == 'right']
            
            left_col_elems.sort(key=lambda x: x['top'])
            right_col_elems.sort(key=lambda x: x['top'])
            
            min_top = min(item['top'] for item in sub_group)
            max_bottom = max(item['bottom'] for item in sub_group)
            
            grouped_elements.append({
                'type': 'side_by_side',
                'left_elements': left_col_elems,
                'right_elements': right_col_elems,
                'top': min_top,
                'bottom': max_bottom,
                'x0': min(item['element']['bbox'][0] if item['element']['type'] == 'table' else item['element']['x0'] for item in sub_group),
                'x1': max(item['element']['bbox'][2] if item['element']['type'] == 'table' else item['element']['x1'] for item in sub_group),
            })
        else:
            for item in sub_group:
                grouped_elements.append(item['element'])
                
        i = j
        
    return grouped_elements


def write_side_by_side_to_doc(doc: Document, sbs_obj: Dict, last_p=None, default_font_name="Arial", default_font_size=10.0):
    """Insert a side-by-side two-column block as a borderless table in the document."""
    # Apply spacing before table
    space_before_pts = sbs_obj.get('space_before', 0.0)
    if space_before_pts > 0:
        if last_p is not None:
            last_p.paragraph_format.space_after = Pt(space_before_pts)
        else:
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_before = Pt(space_before_pts)
            p_space.paragraph_format.line_spacing = Pt(1.0)
            p_space.paragraph_format.space_after = Pt(0.0)
            run = p_space.add_run()
            run.font.size = Pt(1.0)
            
    # Create a 1-row, 2-column table
    table = doc.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    # Remove borders using XML manipulation
    tblPr = table._tbl.tblPr
    tblBorders = tblPr.first_child_found_in("w:tblBorders")
    if tblBorders is not None:
        tblPr.remove(tblBorders)
        
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Twips
    
    borders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        borders.append(border)
    tblPr.append(borders)
    
    # Set cell margins to 0 top/bottom and a small value left/right to save vertical height
    tblCellMar = OxmlElement('w:tblCellMar')
    for margin_side in ['top', 'bottom']:
        node = OxmlElement(f'w:{margin_side}')
        node.set(qn('w:w'), '0')
        node.set(qn('w:type'), 'dxa')
        tblCellMar.append(node)
    for margin_side in ['left', 'right']:
        node = OxmlElement(f'w:{margin_side}')
        node.set(qn('w:w'), '100')
        node.set(qn('w:type'), 'dxa')
        tblCellMar.append(node)
    tblPr.append(tblCellMar)
    
    # Calculate column width
    try:
        section = doc.sections[-1]
        left_margin_pt = section.left_margin.pt
        right_margin_pt = section.right_margin.pt
        page_width_pt = section.page_width.pt
        printable_width_pt = page_width_pt - left_margin_pt - right_margin_pt
        printable_width_dxa = int(round(printable_width_pt * 20.0))
        col_width_dxa = int(printable_width_dxa / 2)
        col_width = Twips(col_width_dxa)
    except:
        printable_width_dxa = 9360
        col_width_dxa = 4680
        col_width = Twips(col_width_dxa)
        
    # Set overall table width to printable width in twips (dxa)
    tblW = tblPr.first_child_found_in("w:tblW")
    if tblW is not None:
        tblPr.remove(tblW)
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:type'), 'dxa')
    tblW.set(qn('w:w'), str(col_width_dxa * 2))
    tblPr.append(tblW)
    
    row = table.rows[0]
    row.cells[0].width = col_width
    row.cells[1].width = col_width
    
    # Left Column
    left_cell = row.cells[0]
    for idx, elem in enumerate(sbs_obj['left_elements']):
        if elem['type'] == 'paragraph':
            write_paragraph_to_doc(doc, elem, parent=left_cell, is_first_in_cell=(idx == 0))
        elif elem['type'] == 'image':
            width_val = col_width.pt if hasattr(col_width, 'pt') else 234.0
            write_image_to_doc(doc, elem, width_val, parent=left_cell, is_first_in_cell=(idx == 0))
            
    # Right Column
    right_cell = row.cells[1]
    for idx, elem in enumerate(sbs_obj['right_elements']):
        if elem['type'] == 'paragraph':
            write_paragraph_to_doc(doc, elem, parent=right_cell, is_first_in_cell=(idx == 0))
        elif elem['type'] == 'image':
            width_val = col_width.pt if hasattr(col_width, 'pt') else 234.0
            write_image_to_doc(doc, elem, width_val, parent=right_cell, is_first_in_cell=(idx == 0))
            
    return None


def configure_section_layout(section, sorted_elements: List[Dict], page_width: float, page_height: float):
    """Configure section dimensions, margins, header/footer distances, and element spacings to fit page height."""
    # Set the section dimensions to match the PDF page size exactly
    section.page_width = Pt(page_width)
    section.page_height = Pt(page_height)

    if not sorted_elements:
        # Default fallback margins
        section.top_margin = Pt(36.0)
        section.bottom_margin = Pt(36.0)
        section.left_margin = Pt(36.0)
        section.right_margin = Pt(36.0)
        section.header_distance = Pt(18.0)
        section.footer_distance = Pt(18.0)
        return
        
    # Calculate margins dynamically based on content bounding box
    min_x0 = min((e['bbox'][0] if e['type'] == 'table' else e['x0']) for e in sorted_elements)
    max_x1 = max((e['bbox'][2] if e['type'] == 'table' else e['x1']) for e in sorted_elements)
    min_top = min(e['top'] for e in sorted_elements)
    max_bottom = max(e.get('bottom', e['top'] + 10.0) for e in sorted_elements)
    
    left_margin_pts = min_x0
    right_margin_pts = page_width - max_x1
    top_margin_pts = min_top
    bottom_margin_pts = page_height - max_bottom
    
    # Apply dynamic safety bounds (top/bottom max/min modified to avoid page break triggers)
    left_margin_pts = max(36.0, min(100.0, left_margin_pts))
    right_margin_pts = max(36.0, min(100.0, right_margin_pts))
    top_margin_pts = max(20.0, min(100.0, top_margin_pts))
    bottom_margin_pts = max(20.0, min(36.0, bottom_margin_pts))
    
    section.top_margin = Pt(top_margin_pts)
    section.bottom_margin = Pt(bottom_margin_pts)
    section.left_margin = Pt(left_margin_pts)
    section.right_margin = Pt(right_margin_pts)
    
    # Set header/footer distances safely inside the margins
    section.header_distance = Pt(top_margin_pts * 0.5)
    section.footer_distance = Pt(bottom_margin_pts * 0.5)
    
    printable_height_pts = page_height - top_margin_pts - bottom_margin_pts
    
    # Calculate total height of elements in PDF
    total_element_height = 0.0
    original_gaps = []
    
    for idx, element in enumerate(sorted_elements):
        element_top = element['top']
        element_bottom = element.get('bottom', element_top + 10.0)
        element_height = element_bottom - element_top
        total_element_height += element_height
        
        if idx == 0:
            gap = max(0.0, element_top - top_margin_pts)
        else:
            prev_element = sorted_elements[idx-1]
            prev_bottom = prev_element.get('bottom', prev_element['top'] + 10.0)
            gap = max(0.0, element_top - prev_bottom)
        original_gaps.append(gap)
        
    sum_gaps = sum(original_gaps)
    
    # Count estimated lines and tables to calculate a dynamic safety buffer
    num_lines = 0
    num_tables = 0
    for element in sorted_elements:
        if element['type'] == 'paragraph':
            para_height = element.get('bottom', element['top'] + 10.0) - element['top']
            avg_size = 11.0
            if element.get('runs'):
                sizes = [r.get('size', 11.0) for r in element['runs'] if r.get('size')]
                if sizes:
                    avg_size = sum(sizes) / len(sizes)
            if avg_size > 0:
                est_lines = max(1, int(round(para_height / (avg_size * 1.15))))
                num_lines += est_lines
        elif element['type'] == 'table':
            num_tables += 1
            num_rows = len(element.get('data', []))
            num_lines += num_rows * 2
        elif element['type'] == 'side_by_side':
            num_tables += 1
            left_lines = 0
            for sub_el in element.get('left_elements', []):
                if sub_el['type'] == 'paragraph':
                    para_height = sub_el.get('bottom', sub_el['top'] + 10.0) - sub_el['top']
                    left_lines += max(1, int(round(para_height / 12.0)))
            right_lines = 0
            for sub_el in element.get('right_elements', []):
                if sub_el['type'] == 'paragraph':
                    para_height = sub_el.get('bottom', sub_el['top'] + 10.0) - sub_el['top']
                    right_lines += max(1, int(round(para_height / 12.0)))
            num_lines += max(left_lines, right_lines)
            
    # Safety buffer scales with complexity to prevent cumulative errors
    safety_buffer = 15.0 + (num_lines * 1.5) + (num_tables * 10.0)
    # Cap safety buffer between 20pt and 90pt
    safety_buffer = max(20.0, min(90.0, safety_buffer))
    
    # Estimate Word height: use a conservative 1.12 multiplier to account for potential word wrapping differences in Word
    estimated_word_element_height = total_element_height * 1.12
    
    needed_space = printable_height_pts - safety_buffer
    total_required_height = estimated_word_element_height + sum_gaps
    
    if total_required_height > needed_space and total_required_height > 0:
        # Content is too tall for the page, we need to compress line spacing and scale gaps proportionally
        compression_factor = needed_space / total_required_height
        compression_factor = max(0.65, compression_factor)
        scale_factor = compression_factor
    else:
        compression_factor = 1.0
        # Content fits, scale gaps to fill the page properly
        available_gaps_space = needed_space - estimated_word_element_height
        scale_factor = min(1.0, available_gaps_space / sum_gaps) if sum_gaps > 0 else 1.0
        scale_factor = max(0.05, scale_factor)
            
    # Apply scaled gaps
    for idx, element in enumerate(sorted_elements):
        element['space_before'] = original_gaps[idx] * scale_factor
        
    # Apply paragraph line spacing and internal column gaps with compression factor
    for element in sorted_elements:
        if element['type'] == 'paragraph':
            orig_ls = element.get('original_line_spacing', 1.15)
            new_ls = orig_ls * compression_factor
            element['line_spacing'] = max(0.8, min(2.5, new_ls))
        elif element['type'] == 'side_by_side':
            for col_list in [element['left_elements'], element['right_elements']]:
                for sub_idx, sub_el in enumerate(col_list):
                    if sub_idx == 0:
                        sub_el['space_before'] = 0.0
                    else:
                        prev_el = col_list[sub_idx-1]
                        prev_bottom = prev_el.get('bottom', prev_el['top'] + 10.0)
                        gap = max(0.0, sub_el['top'] - prev_bottom)
                        sub_el['space_before'] = gap * scale_factor
                        
                    if sub_el['type'] == 'paragraph':
                        orig_ls = sub_el.get('original_line_spacing', 1.15)
                        new_ls = orig_ls * compression_factor
                        sub_el['line_spacing'] = max(0.8, min(2.5, new_ls))


def write_paragraph_to_doc(doc: Document, para_obj: Dict, parent=None, is_first_in_cell=False):
    """Append a structured paragraph to the docx file or a table cell."""
    runs = para_obj['runs']
    if not runs:
        return None
        
    if parent is not None:
        if is_first_in_cell:
            p = parent.paragraphs[0]
        else:
            p = parent.add_paragraph()
    else:
        p = doc.add_paragraph()
        
    p.alignment = para_obj['alignment']
    
    line_spacing = para_obj.get('line_spacing', 1.15)
    p.paragraph_format.line_spacing = line_spacing
    
    # Set spacing before paragraph
    space_before_pts = para_obj.get('space_before', 0.0)
    p.paragraph_format.space_before = Pt(space_before_pts)
    
    # Force space_after to 0.0 to prevent Word's default padding from breaking single-page flow
    p.paragraph_format.space_after = Pt(0.0)
        
    # Apply custom tab stops to align side-by-side elements
    tab_stops = para_obj.get('tab_stops', [])
    try:
        left_margin_pts = doc.sections[-1].left_margin.pt
    except:
        left_margin_pts = 36.0
        
    for ts_val in tab_stops:
        ts_inches = (ts_val - left_margin_pts) / 72.0
        if ts_inches > 0:
            try:
                p.paragraph_format.tab_stops.add_tab_stop(Inches(ts_inches))
            except:
                pass
    
    for run_data in runs:
        text = run_data['text']
        r = p.add_run(text)
        
        fontname = run_data.get('fontname')
        size = run_data.get('size')
        
        if fontname:
            clean_font, is_bold, is_italic = parse_font_properties(fontname)
            r.font.name = clean_font
            r.bold = is_bold
            r.italic = is_italic
            
        if size and size > 0:
            try:
                r.font.size = Pt(float(size))
            except:
                pass
                
    return p


def detect_cell_alignment(cell_bbox, words):
    """Detect horizontal alignment of cell text."""
    if not words:
        return WD_ALIGN_PARAGRAPH.LEFT
    
    cx0, ctop, cx1, cbottom = cell_bbox
    cell_width = cx1 - cx0
    cell_center = (cx0 + cx1) / 2.0
    
    # Group words into lines
    words.sort(key=lambda w: w['top'])
    lines = []
    current_line = []
    for w in words:
        if not current_line:
            current_line.append(w)
        else:
            if abs(w['top'] - current_line[0]['top']) <= 3.0:
                current_line.append(w)
            else:
                lines.append(current_line)
                current_line = [w]
    if current_line:
        lines.append(current_line)
        
    alignments = []
    for line in lines:
        line_x0 = min(w['x0'] for w in line)
        line_x1 = max(w['x1'] for w in line)
        line_center = (line_x0 + line_x1) / 2.0
        
        left_gap = line_x0 - cx0
        right_gap = cx1 - line_x1
        
        # If gaps on both sides are very similar relative to cell width, it's centered
        if abs(left_gap - right_gap) < max(5.0, cell_width * 0.08):
            alignments.append(WD_ALIGN_PARAGRAPH.CENTER)
        elif right_gap > left_gap + 5.0:
            alignments.append(WD_ALIGN_PARAGRAPH.LEFT)
        elif left_gap > right_gap + 5.0:
            alignments.append(WD_ALIGN_PARAGRAPH.RIGHT)
        else:
            alignments.append(WD_ALIGN_PARAGRAPH.LEFT)
            
    from collections import Counter
    if alignments:
        return Counter(alignments).most_common(1)[0][0]
    return WD_ALIGN_PARAGRAPH.LEFT


def detect_cell_vertical_alignment(cell_bbox, words):
    """Detect vertical alignment of cell text."""
    if not words:
        return "center"
        
    cx0, ctop, cx1, cbottom = cell_bbox
    cell_height = cbottom - ctop
    
    min_w_top = min(w['top'] for w in words)
    max_w_bottom = max(w['bottom'] for w in words)
    text_height = max_w_bottom - min_w_top
    
    # If text fills most of the cell, top alignment is standard
    if cell_height - text_height < 12.0:
        return "top"
        
    text_center = (min_w_top + max_w_bottom) / 2.0
    cell_center = (ctop + cbottom) / 2.0
    
    # If the text center matches cell center vertically
    if abs(text_center - cell_center) < 8.0:
        return "center"
        
    if cbottom - max_w_bottom < min_w_top - ctop:
        return "bottom"
        
    return "top"


def extract_cell_paragraphs(page, cell_bbox):
    """Extract and reconstruct paragraphs with font formatting inside a cell."""
    if cell_bbox is None:
        return [], "center"
        
    try:
        cropped = page.crop(cell_bbox)
        words = cropped.extract_words(extra_attrs=['fontname', 'size'])
    except Exception:
        return [], "center"
        
    if not words:
        return [], "center"
        
    alignment = detect_cell_alignment(cell_bbox, words)
    vertical_alignment = detect_cell_vertical_alignment(cell_bbox, words)
    
    # Reconstruct lines
    words.sort(key=lambda w: w['top'])
    raw_lines = []
    current_line = []
    for w in words:
        if not current_line:
            current_line.append(w)
        else:
            if abs(w['top'] - current_line[0]['top']) <= 3.0:
                current_line.append(w)
            else:
                raw_lines.append(current_line)
                current_line = [w]
    if current_line:
        raw_lines.append(current_line)
        
    # Reconstruct runs for each line
    reconstructed_lines = []
    for line in raw_lines:
        line.sort(key=lambda w: w['x0'])
        runs = []
        current_run_text = ""
        current_run_font = None
        current_run_size = None
        
        for i, w in enumerate(line):
            char_text = w['text']
            font = w.get('fontname')
            size = w.get('size')
            
            separator = ""
            if i > 0:
                prev_w = line[i-1]
                gap = w['x0'] - prev_w['x1']
                if gap > 15.0:
                    separator = "\t"
                else:
                    separator = " "
                    
            if current_run_font is None:
                current_run_text = char_text
                current_run_font = font
                current_run_size = size
            elif font == current_run_font and size == current_run_size:
                current_run_text += separator + char_text
            else:
                if current_run_text:
                    runs.append({
                        'text': current_run_text,
                        'fontname': current_run_font,
                        'size': current_run_size
                    })
                current_run_text = separator + char_text
                current_run_font = font
                current_run_size = size
                
        if current_run_text:
            runs.append({
                'text': current_run_text,
                'fontname': current_run_font,
                'size': current_run_size
            })
            
        min_x = min(w['x0'] for w in line)
        max_x = max(w['x1'] for w in line)
        top_y = min(w['top'] for w in line)
        bottom_y = max(w['bottom'] for w in line)
        
        reconstructed_lines.append({
            'runs': runs,
            'x0': min_x,
            'x1': max_x,
            'top': top_y,
            'bottom': bottom_y
        })
        
    # Group lines into paragraphs inside the cell
    paragraphs = []
    current_para_lines = []
    for line in reconstructed_lines:
        if not current_para_lines:
            current_para_lines.append(line)
        else:
            prev_line = current_para_lines[-1]
            vertical_gap = line['top'] - prev_line['bottom']
            
            prev_size = prev_line['runs'][0].get('size', 10.0) if prev_line.get('runs') else 10.0
            curr_size = line['runs'][0].get('size', 10.0) if line.get('runs') else 10.0
            max_size = max(prev_size, curr_size)
            threshold = max(8.5, max_size * 0.9)
            
            # Check if we should split these lines into separate paragraphs
            prev_text = "".join(r['text'] for r in prev_line['runs']).strip()
            curr_text = "".join(r['text'] for r in line['runs']).strip()
            
            import re
            numbering_pattern = r'^(\d+(\.\d+)*\.?|\d+\)|[A-Za-z]\.|[A-Za-z]\)|[•\-\*])'
            should_split = False
            
            if re.match(numbering_pattern, curr_text):
                should_split = True
            elif prev_text.isupper() and len(prev_text) > 2:
                should_split = True
            elif curr_text.isupper() and len(curr_text) > 2:
                should_split = True
            elif prev_text and prev_text[-1] in ('.', '!', '?', ':') and curr_text and curr_text[0].isupper():
                should_split = True
                
            if vertical_gap <= threshold and not should_split:
                current_para_lines.append(line)
            else:
                paragraphs.append(current_para_lines)
                current_para_lines = [line]
                
    if current_para_lines:
        paragraphs.append(current_para_lines)
        
    cell_paras = []
    for para_lines in paragraphs:
        runs = []
        for i, line in enumerate(para_lines):
            if i > 0 and runs and not runs[-1]['text'].endswith(" "):
                runs[-1]['text'] += " "
            runs.extend(line['runs'])
            
        cleaned_runs = []
        for run in runs:
            if not cleaned_runs:
                cleaned_runs.append(run.copy())
            else:
                prev = cleaned_runs[-1]
                if run['fontname'] == prev['fontname'] and run['size'] == prev['size']:
                    prev['text'] += run['text']
                else:
                    cleaned_runs.append(run.copy())
                    
        cell_paras.append({
            'runs': cleaned_runs,
            'alignment': alignment
        })
        
    return cell_paras, vertical_alignment


def write_table_to_doc(doc: Document, table_obj: Dict, last_p=None, default_font_name="Arial", default_font_size=10.0):
    """Append a structured table to the docx file, setting exact column widths and centering alignment."""
    from docx.shared import Twips
    
    rows_structure = table_obj.get('rows_structure', [])
    col_widths = table_obj.get('col_widths', [])
    
    # Calculate printable area
    try:
        section = doc.sections[-1]
        left_margin_pt = section.left_margin.pt
        right_margin_pt = section.right_margin.pt
        page_width_pt = section.page_width.pt
        printable_width_pt = page_width_pt - left_margin_pt - right_margin_pt
    except Exception:
        printable_width_pt = 468.0
        
    if not col_widths:
        cols_count = len(rows_structure[0]) if rows_structure else (len(table_obj.get('data', [[]])[0]) if table_obj.get('data') else 1)
        if cols_count < 1:
            cols_count = 1
        col_widths = [printable_width_pt / cols_count] * cols_count
        
    col_widths_dxa = [int(round(w * 20.0)) for w in col_widths]
    total_width_dxa = sum(col_widths_dxa)
    
    # Apply spacing before table
    space_before_pts = table_obj.get('space_before', 0.0)
    if space_before_pts > 0:
        if last_p is not None:
            last_p.paragraph_format.space_after = Pt(space_before_pts)
        else:
            p_space = doc.add_paragraph()
            p_space.paragraph_format.space_before = Pt(space_before_pts)
            p_space.paragraph_format.line_spacing = Pt(1.0)
            p_space.paragraph_format.space_after = Pt(0.0)
            run = p_space.add_run()
            run.font.size = Pt(1.0)

    # Fallback to plain table data if rows_structure is not present
    if not rows_structure:
        table_data = table_obj.get('data', [])
        if not table_data or not table_data[0]:
            return
            
        rows = len(table_data)
        cols = len(table_data[0])
        
        table = doc.add_table(rows=rows, cols=cols)
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        
        # Set cell margins (padding) to a small value (2pt top/bottom, 5pt left/right) to save space
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        tblPr = table._tbl.tblPr
        
        tblW = tblPr.first_child_found_in("w:tblW")
        if tblW is not None:
            tblPr.remove(tblW)
        tblW = OxmlElement('w:tblW')
        tblW.set(qn('w:type'), 'dxa')
        tblW.set(qn('w:w'), str(total_width_dxa))
        tblPr.append(tblW)
        
        tblCellMar = OxmlElement('w:tblCellMar')
        for margin_side in ['top', 'bottom']:
            node = OxmlElement(f'w:{margin_side}')
            node.set(qn('w:w'), '40')
            node.set(qn('w:type'), 'dxa')
            tblCellMar.append(node)
        for margin_side in ['left', 'right']:
            node = OxmlElement(f'w:{margin_side}')
            node.set(qn('w:w'), '100')
            node.set(qn('w:type'), 'dxa')
            tblCellMar.append(node)
        tblPr.append(tblCellMar)
        
        if col_widths_dxa:
            for col_idx, w_dxa in enumerate(col_widths_dxa):
                if col_idx < cols:
                    table.columns[col_idx].width = Twips(w_dxa)
        
        for row_idx, row_data in enumerate(table_data):
            row = table.rows[row_idx]
            for col_idx, cell_text in enumerate(row_data):
                if col_idx < cols:
                    cell = row.cells[col_idx]
                    cell.text = str(cell_text) if cell_text else ""
                    
                    if col_idx < len(col_widths_dxa):
                        cell.width = Twips(col_widths_dxa[col_idx])
                    
                    for paragraph in cell.paragraphs:
                        paragraph.paragraph_format.space_after = Pt(0.0)
                        paragraph.paragraph_format.space_before = Pt(0.0)
                        paragraph.paragraph_format.line_spacing = 1.0
                        
                        for run in paragraph.runs:
                            run.font.name = default_font_name
                            run.font.size = Pt(default_font_size)
                            if row_idx == 0:
                                run.bold = True
        return

    # Structured path preserving alignments, vertical centering, and formatting
    rows = len(rows_structure)
    cols = len(col_widths) if col_widths else len(rows_structure[0])
    
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    
    # Set cell margins (padding) to a small value (2pt top/bottom, 5pt left/right) to save space
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    
    tblPr = table._tbl.tblPr
    
    tblW = tblPr.first_child_found_in("w:tblW")
    if tblW is not None:
        tblPr.remove(tblW)
    tblW = OxmlElement('w:tblW')
    tblW.set(qn('w:type'), 'dxa')
    tblW.set(qn('w:w'), str(total_width_dxa))
    tblPr.append(tblW)
    
    tblCellMar = OxmlElement('w:tblCellMar')
    for margin_side in ['top', 'bottom']:
        node = OxmlElement(f'w:{margin_side}')
        node.set(qn('w:w'), '40')
        node.set(qn('w:type'), 'dxa')
        tblCellMar.append(node)
    for margin_side in ['left', 'right']:
        node = OxmlElement(f'w:{margin_side}')
        node.set(qn('w:w'), '100')
        node.set(qn('w:type'), 'dxa')
        tblPr.append(tblCellMar)
    
    if col_widths_dxa:
        for col_idx, w_dxa in enumerate(col_widths_dxa):
            if col_idx < cols:
                table.columns[col_idx].width = Twips(w_dxa)
                
    for row_idx, row_cells in enumerate(rows_structure):
        row = table.rows[row_idx]
        for col_idx, cell_data in enumerate(row_cells):
            if col_idx < cols:
                cell = row.cells[col_idx]
                if col_idx < len(col_widths_dxa):
                    cell.width = Twips(col_widths_dxa[col_idx])
                    
                cell_paras, vertical_alignment = cell_data
                
                # Apply vertical alignment
                if vertical_alignment == "center":
                    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                elif vertical_alignment == "bottom":
                    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
                else:
                    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                    
                # Write paragraphs in the cell
                if not cell_paras:
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_before = Pt(0.0)
                    p.paragraph_format.space_after = Pt(0.0)
                    p.paragraph_format.line_spacing = 1.0
                else:
                    for p_idx, para_data in enumerate(cell_paras):
                        if p_idx == 0:
                            p = cell.paragraphs[0]
                        else:
                            p = cell.add_paragraph()
                            
                        p.alignment = para_data['alignment']
                        p.paragraph_format.space_before = Pt(0.0)
                        p.paragraph_format.space_after = Pt(0.0)
                        p.paragraph_format.line_spacing = 1.0
                        
                        for run_data in para_data['runs']:
                            r = p.add_run(run_data['text'])
                            fontname = run_data.get('fontname')
                            size = run_data.get('size')
                            
                            if fontname:
                                clean_font, is_bold, is_italic = parse_font_properties(fontname)
                                r.font.name = clean_font
                                r.bold = is_bold
                                r.italic = is_italic
                            else:
                                r.font.name = default_font_name
                                
                            if size and size > 0:
                                r.font.size = Pt(float(size))
                            else:
                                r.font.size = Pt(default_font_size)
                                
                            # Bold header row
                            if row_idx == 0:
                                r.bold = True


def write_image_to_doc(doc: Document, img_obj: Dict, page_width: float = 612.0, parent=None, is_first_in_cell=False):
    """Insert an image into the document, matching its width and alignment."""
    if parent is not None:
        if is_first_in_cell:
            p = parent.paragraphs[0]
        else:
            p = parent.add_paragraph()
    else:
        p = doc.add_paragraph()
    
    # Set spacing before image paragraph
    space_before_pts = img_obj.get('space_before', 0.0)
    p.paragraph_format.space_before = Pt(space_before_pts)
    p.paragraph_format.space_after = Pt(0.0)
        
    page_center = page_width / 2
    img_center = (img_obj['x0'] + img_obj['x1']) / 2
    
    if abs(img_center - page_center) < 25:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif img_obj['x0'] > page_width * 0.4:
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
    r = p.add_run()
    width_inches = img_obj['width'] / 72.0
    
    try:
        r.add_picture(img_obj['data'], width=Inches(width_inches))
    except Exception as e:
        logging.error(f"Failed to add picture to Word document: {e}")
        
    return p


def extract_header_footer(page_height: float, non_table_chars: List[Dict]) -> Tuple[List[Dict], List[Dict], List[Dict]]:
    """Separate header, footer, and body characters."""
    header_words = []
    footer_words = []
    body_chars = []
    
    for c in non_table_chars:
        # Footer: bottom 10% of the page
        if c['top'] > page_height * 0.90:
            footer_words.append(c)
        # Header: top 10% of the page
        elif c['bottom'] < page_height * 0.10:
            header_words.append(c)
        else:
            body_chars.append(c)
            
    return header_words, footer_words, body_chars


def reconstruct_text_simple(words_list: List[Dict]) -> str:
    """Reconstruct text from isolated word coordinates."""
    if not words_list:
        return ""
    words_list.sort(key=lambda w: (w['top'], w['x0']))
    
    text_parts = []
    for i, w in enumerate(words_list):
        if i > 0:
            prev_w = words_list[i-1]
            gap = w['x0'] - prev_w['x1']
            if gap > 30.0:
                text_parts.append("\t")
            else:
                text_parts.append(" ")
        text_parts.append(w['text'])
    return "".join(text_parts)


def has_selectable_text(input_pdf: str) -> bool:
    """Check if PDF has selectable text."""
    try:
        with pdfplumber.open(input_pdf) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text and len(text.strip()) > 50:
                    return True
        return False
    except Exception:
        return False


def pdf_to_docx(input_pdf: str, output_docx: str, use_ocr: bool = False) -> bool:
    """Convert PDF to DOCX preserving original layout, alignments, fonts, and tables."""
    needs_ocr = use_ocr
    if not needs_ocr and not has_selectable_text(input_pdf):
        logging.info("No selectable text found, will use OCR")
        needs_ocr = True
        
    use_paddle = needs_ocr and PADDLEOCR_AVAILABLE
    
    try:
        doc = Document()
        
        # Set first section margins to 0.5 inches
        first_section = doc.sections[0]
        first_section.top_margin = Inches(0.5)
        first_section.bottom_margin = Inches(0.5)
        first_section.left_margin = Inches(0.5)
        first_section.right_margin = Inches(0.5)
        
        if use_paddle:
            logging.info("Using PaddleOCR for conversion")
            ocr_engine = PaddleOCR(use_textline_orientation=True, lang='en', show_log=False)
            images = convert_from_path(input_pdf)
            
            is_first_page = True
            for page_num, image in enumerate(images, 1):
                img_width, img_height = image.size
                result = ocr_engine.ocr(np.array(image), cls=True)
                
                ocr_lines = []
                if result and result[0]:
                    for line in result[0]:
                        if not line:
                            continue
                        box = line[0]
                        text, confidence = line[1]
                        if confidence < 0.5:
                            continue
                            
                        x0 = min(p[0] for p in box)
                        x1 = max(p[0] for p in box)
                        top = min(p[1] for p in box)
                        bottom = max(p[1] for p in box)
                        
                        ocr_lines.append({
                            'runs': [{'text': text, 'fontname': 'Arial', 'size': 11.0}],
                            'x0': x0,
                            'x1': x1,
                            'top': top,
                            'bottom': bottom
                        })
                
                if not ocr_lines:
                    continue
                
                if not is_first_page:
                    new_section = doc.add_section()
                    new_section.header.is_linked_to_previous = False
                    new_section.footer.is_linked_to_previous = False
                    new_section.top_margin = Inches(0.5)
                    new_section.bottom_margin = Inches(0.5)
                    new_section.left_margin = Inches(0.5)
                    new_section.right_margin = Inches(0.5)
                else:
                    is_first_page = False
                    
                section = doc.sections[-1]
                
                # Separate header and footer in OCR
                header_words, footer_words, body_chars = extract_header_footer(img_height, ocr_lines)
                ocr_lines = body_chars
                
                header_text = ""
                if header_words:
                    header_words.sort(key=lambda w: (w['top'], w['x0']))
                    header_text = " ".join(run['text'] for w in header_words for run in w['runs'])
                
                footer_text = ""
                if footer_words:
                    footer_words.sort(key=lambda w: (w['top'], w['x0']))
                    footer_text = " ".join(run['text'] for w in footer_words for run in w['runs'])
                    
                if header_text:
                    header_p = section.header.paragraphs[0]
                    header_p.text = header_text
                    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if footer_text:
                    footer_p = section.footer.paragraphs[0]
                    footer_p.text = footer_text
                    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    
                # Group characters/runs into vertical lines
                ocr_lines.sort(key=lambda l: l['top'])
                raw_lines = []
                current_line = []
                for line in ocr_lines:
                    if not current_line:
                        current_line.append(line)
                    else:
                        if abs(line['top'] - current_line[0]['top']) <= 8.0:
                            current_line.append(line)
                        else:
                            raw_lines.append(current_line)
                            current_line = [line]
                if current_line:
                    raw_lines.append(current_line)
                    
                grouped_lines = []
                page_center = img_width / 2.0
                for line_group in raw_lines:
                    line_group.sort(key=lambda l: l['x0'])
                    
                    split_idx = -1
                    for k in range(1, len(line_group)):
                        item_prev = line_group[k-1]
                        item_curr = line_group[k]
                        gap = item_curr['x0'] - item_prev['x1']
                        if gap > 30.0 and item_prev['x1'] < page_center + 15 and item_curr['x0'] > page_center - 15:
                            split_idx = k
                            break
                            
                    if split_idx != -1:
                        grouped_lines.append(line_group[:split_idx])
                        grouped_lines.append(line_group[split_idx:])
                    else:
                        grouped_lines.append(line_group)
                    
                reconstructed_lines = []
                for line_group in grouped_lines:
                    line_group.sort(key=lambda l: l['x0'])
                    line_runs = []
                    line_tab_stops = []
                    
                    for i, item in enumerate(line_group):
                        text = item['runs'][0]['text']
                        separator = ""
                        if i > 0:
                            prev_item = line_group[i-1]
                            gap = item['x0'] - prev_item['x1']
                            if gap > 30.0:
                                separator = "\t"
                                line_tab_stops.append(item['x0'])
                            else:
                                separator = " "
                            
                        if separator:
                            line_runs.append({'text': separator + text, 'fontname': 'Arial', 'size': 11.0})
                        else:
                            line_runs.append({'text': text, 'fontname': 'Arial', 'size': 11.0})
                        
                    min_x = min(l['x0'] for l in line_group)
                    max_x = max(l['x1'] for l in line_group)
                    top_y = min(l['top'] for l in line_group)
                    bottom_y = max(l['bottom'] for l in line_group)
                    
                    reconstructed_lines.append({
                        'runs': line_runs,
                        'x0': min_x,
                        'x1': max_x,
                        'top': top_y,
                        'bottom': bottom_y,
                        'tab_stops': line_tab_stops
                    })
                    
                # Detect multi-column gutter
                gutter_x = detect_gutter(img_width, ocr_lines)
                
                page_elements = []
                if gutter_x:
                    span_lines = []
                    left_lines = []
                    right_lines = []
                    for line in reconstructed_lines:
                        if line['x0'] < gutter_x - 15 and line['x1'] > gutter_x + 15:
                            span_lines.append(line)
                        elif (line['x0'] + line['x1']) / 2 < gutter_x:
                            left_lines.append(line)
                        else:
                            right_lines.append(line)
                            
                    span_paras = group_lines_into_paragraphs(span_lines, img_width)
                    left_paras = group_lines_into_paragraphs(left_lines, img_width)
                    right_paras = group_lines_into_paragraphs(right_lines, img_width)
                    
                    page_elements.extend(span_paras)
                    page_elements.extend(left_paras)
                    page_elements.extend(right_paras)
                    
                    sorted_elements = sort_page_elements_two_column(page_elements, gutter_x)
                    sorted_elements = classify_element_columns(sorted_elements, img_width)
                else:
                    sorted_elements = group_lines_into_paragraphs(reconstructed_lines, img_width)
                    sorted_elements.sort(key=lambda e: e['top'])
                    sorted_elements = classify_element_columns(sorted_elements, img_width)
                    
                configure_section_layout(section, sorted_elements, img_width, img_height)
                
                last_p = None
                for element in sorted_elements:
                    if element['type'] == 'paragraph':
                        last_p = write_paragraph_to_doc(doc, element)
                    elif element['type'] == 'table':
                        write_table_to_doc(doc, element, last_p)
                        last_p = None
                    elif element['type'] == 'image':
                        last_p = write_image_to_doc(doc, element, img_width)
                    elif element['type'] == 'side_by_side':
                        write_side_by_side_to_doc(doc, element, last_p)
                        last_p = None
                    
        else:
            logging.info("Using enhanced pdfplumber structural parser")
            is_first_page = True
            with pdfplumber.open(input_pdf) as pdf:
                for page_num, page in enumerate(pdf.pages, 1):
                    # Skip empty pages that only contain layout spaces
                    text = page.extract_text()
                    if not text or len(text.strip()) == 0:
                        if not page.images:
                            continue
                    
                    if not is_first_page:
                        new_section = doc.add_section()
                        new_section.header.is_linked_to_previous = False
                        new_section.footer.is_linked_to_previous = False
                        new_section.top_margin = Inches(0.5)
                        new_section.bottom_margin = Inches(0.5)
                        new_section.left_margin = Inches(0.5)
                        new_section.right_margin = Inches(0.5)
                    else:
                        is_first_page = False
                        
                    section = doc.sections[-1]
                        
                    tables = page.find_tables()
                    table_bboxes = [t.bbox for t in tables]
                    
                    table_objects = []
                    for table in tables:
                        bbox = table.bbox
                        table_data = table.extract()
                        if table_data:
                            cleaned_data = []
                            for row in table_data:
                                cleaned_row = [str(cell).strip() if cell else "" for cell in row]
                                cleaned_data.append(cleaned_row)
                                
                            # Extract exact cell structure (paragraphs, font runs, alignments)
                            rows_structure = []
                            for row in table.rows:
                                row_cells = []
                                for cell_bbox in row.cells:
                                    if cell_bbox is not None:
                                        cell_paras, vertical_align = extract_cell_paragraphs(page, cell_bbox)
                                        row_cells.append((cell_paras, vertical_align))
                                    else:
                                        row_cells.append(([], "center"))
                                rows_structure.append(row_cells)
                                
                            # Extract column divide coordinates for exact width setting
                            col_widths = []
                            cols = table.columns
                            for col in cols:
                                col_widths.append(col.bbox[2] - col.bbox[0])
                                
                            table_objects.append({
                                'type': 'table',
                                'data': cleaned_data,
                                'rows_structure': rows_structure,
                                'top': bbox[1],
                                'bottom': bbox[3],
                                'bbox': bbox,
                                'col_widths': col_widths
                            })
                            
                    # Extract page images
                    image_objects = []
                    for idx, img in enumerate(page.images):
                        x0, top, x1, bottom = img['x0'], img['top'], img['x1'], img['bottom']
                        if x1 > x0 and bottom > top:
                            try:
                                cropped = page.crop((x0, top, x1, bottom))
                                im = cropped.to_image(resolution=150)
                                pil_img = im.original
                                
                                img_byte_arr = io.BytesIO()
                                pil_img.save(img_byte_arr, format='PNG')
                                img_byte_arr.seek(0)
                                
                                image_objects.append({
                                    'type': 'image',
                                    'data': img_byte_arr,
                                    'top': top,
                                    'bottom': bottom,
                                    'x0': x0,
                                    'x1': x1,
                                    'width': x1 - x0,
                                    'height': bottom - top
                                })
                            except Exception as e:
                                logging.warning(f"Failed to extract image {idx}: {e}")
                                
                    # Extract non-table characters with font name & size
                    chars = page.extract_words(extra_attrs=['fontname', 'size'])
                    non_table_chars = []
                    for c in chars:
                        if not is_in_any_bbox(c['x0'], c['top'], c['x1'], c['bottom'], table_bboxes):
                            non_table_chars.append(c)
                            
                    # Separate header and footer characters
                    header_words, footer_words, body_chars = extract_header_footer(page.height, non_table_chars)
                    non_table_chars = body_chars
                    
                    header_text = reconstruct_text_simple(header_words)
                    footer_text = reconstruct_text_simple(footer_words)
                    
                    # Write to section headers and footers
                    section = doc.sections[-1]
                    if header_text:
                        header_p = section.header.paragraphs[0]
                        header_p.text = header_text
                        header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    if footer_text:
                        footer_p = section.footer.paragraphs[0]
                        footer_p.text = footer_text
                        footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            
                    if not non_table_chars and not table_objects and not image_objects:
                        continue
                        
                    # Reconstruct lines of text
                    non_table_chars.sort(key=lambda c: c['top'])
                    raw_lines = []
                    current_line = []
                    for c in non_table_chars:
                        if not current_line:
                            current_line.append(c)
                        else:
                            if abs(c['top'] - current_line[0]['top']) <= 3.0:
                                current_line.append(c)
                            else:
                                raw_lines.append(current_line)
                                current_line = [c]
                    if current_line:
                        raw_lines.append(current_line)
                        
                    grouped_lines = []
                    page_center = page.width / 2.0
                    for line in raw_lines:
                        line.sort(key=lambda c: c['x0'])
                        
                        split_idx = -1
                        for k in range(1, len(line)):
                            c_prev = line[k-1]
                            c_curr = line[k]
                            gap = c_curr['x0'] - c_prev['x1']
                            if gap > 30.0 and c_prev['x1'] < page_center + 15 and c_curr['x0'] > page_center - 15:
                                split_idx = k
                                break
                                
                        if split_idx != -1:
                            grouped_lines.append(line[:split_idx])
                            grouped_lines.append(line[split_idx:])
                        else:
                            grouped_lines.append(line)
                        
                    reconstructed_lines = []
                    for line in grouped_lines:
                        line.sort(key=lambda c: c['x0'])
                        runs = []
                        current_run_text = ""
                        current_run_font = None
                        current_run_size = None
                        line_tab_stops = []
                        
                        for i, c in enumerate(line):
                            char_text = c['text']
                            font = c.get('fontname')
                            size = c.get('size')
                            
                            separator = ""
                            if i > 0:
                                prev_c = line[i-1]
                                gap = c['x0'] - prev_c['x1']
                                if gap > 30.0:
                                    separator = "\t"
                                    line_tab_stops.append(c['x0'])
                                else:
                                    separator = " "
                                
                            if current_run_font is None:
                                current_run_text = char_text
                                current_run_font = font
                                current_run_size = size
                            elif font == current_run_font and size == current_run_size:
                                current_run_text += separator + char_text
                            else:
                                if current_run_text:
                                    runs.append({
                                        'text': current_run_text,
                                        'fontname': current_run_font,
                                        'size': current_run_size
                                    })
                                current_run_text = separator + char_text
                                current_run_font = font
                                current_run_size = size
                                
                        if current_run_text:
                            runs.append({
                                'text': current_run_text,
                                'fontname': current_run_font,
                                'size': current_run_size
                            })
                            
                        min_x = min(c['x0'] for c in line)
                        max_x = max(c['x1'] for c in line)
                        top_y = min(c['top'] for c in line)
                        bottom_y = max(c['bottom'] for c in line)
                        
                        reconstructed_lines.append({
                            'runs': runs,
                            'x0': min_x,
                            'x1': max_x,
                            'top': top_y,
                            'bottom': bottom_y,
                            'tab_stops': line_tab_stops
                        })
                        
                    gutter_x = detect_gutter(page.width, non_table_chars)
                    
                    page_elements = []
                    if gutter_x:
                        span_lines = []
                        left_lines = []
                        right_lines = []
                        for line in reconstructed_lines:
                            if line['x0'] < gutter_x - 15 and line['x1'] > gutter_x + 15:
                                span_lines.append(line)
                            elif (line['x0'] + line['x1']) / 2 < gutter_x:
                                left_lines.append(line)
                            else:
                                right_lines.append(line)
                                
                        span_paras = group_lines_into_paragraphs(span_lines, page.width)
                        left_paras = group_lines_into_paragraphs(left_lines, page.width)
                        right_paras = group_lines_into_paragraphs(right_lines, page.width)
                        
                        page_elements.extend(span_paras)
                        page_elements.extend(left_paras)
                        page_elements.extend(right_paras)
                        page_elements.extend(table_objects)
                        page_elements.extend(image_objects)
                        
                        sorted_elements = sort_page_elements_two_column(page_elements, gutter_x)
                        sorted_elements = classify_element_columns(sorted_elements, page.width)
                    else:
                        paras = group_lines_into_paragraphs(reconstructed_lines, page.width)
                        page_elements.extend(paras)
                        page_elements.extend(table_objects)
                        page_elements.extend(image_objects)
                        
                        sorted_elements = page_elements
                        sorted_elements.sort(key=lambda e: e['top'])
                        sorted_elements = classify_element_columns(sorted_elements, page.width)
                        
                    configure_section_layout(section, sorted_elements, page.width, page.height)
                    
                    # Determine default page font name and size
                    page_fonts = [c.get('fontname') for c in body_chars if c.get('fontname')]
                    default_page_font = "Arial"
                    if page_fonts:
                        from collections import Counter
                        most_common_font = Counter(page_fonts).most_common(1)[0][0]
                        default_page_font, _, _ = parse_font_properties(most_common_font)
                        
                    page_sizes = [c.get('size') for c in body_chars if c.get('size')]
                    default_page_size = 11.0
                    if page_sizes:
                        from collections import Counter
                        default_page_size = float(Counter(page_sizes).most_common(1)[0][0])
                    default_table_size = max(9.5, min(11.0, default_page_size))
                    
                    last_p = None
                    for element in sorted_elements:
                        if element['type'] == 'paragraph':
                            last_p = write_paragraph_to_doc(doc, element)
                        elif element['type'] == 'table':
                            write_table_to_doc(doc, element, last_p, default_page_font, default_table_size)
                            last_p = None
                        elif element['type'] == 'image':
                            last_p = write_image_to_doc(doc, element, page.width)
                        elif element['type'] == 'side_by_side':
                            write_side_by_side_to_doc(doc, element, last_p, default_page_font, default_table_size)
                            last_p = None
                            
        doc.save(output_docx)
        return Path(output_docx).exists() and Path(output_docx).stat().st_size > 0
        
    except Exception as e:
        logging.error(f"Conversion error: {e}")
        import traceback
        traceback.print_exc()
        return False


def main():
    import argparse
    
    parser = argparse.ArgumentParser(description="PDF to DOCX Converter")
    parser.add_argument("input_pdf", help="Input PDF file")
    parser.add_argument("output_docx", nargs="?", default="output.docx", help="Output DOCX")
    parser.add_argument("--ocr", action="store_true", help="Force OCR mode")
    args = parser.parse_args()

    logging.basicConfig(level=logging.INFO)
    print(f"Converting: {args.input_pdf} -> {args.output_docx}")

    success = pdf_to_docx(args.input_pdf, args.output_docx, use_ocr=args.ocr)

    if success:
        print(f"Done: {args.output_docx}")
    else:
        print("Conversion failed")
        exit(1)


if __name__ == "__main__":
    main()