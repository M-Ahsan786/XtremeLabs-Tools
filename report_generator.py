import os
import re
import difflib
import logging
import copy
import tempfile
import uuid
from docx import Document
from docx.shared import RGBColor, Pt, Inches
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.text.paragraph import Paragraph
from docx.table import Table

logger = logging.getLogger(__name__)

class ReportGenerator:
    def __init__(self, old_file_path, new_file_path, output_file_path, tester_name=""):
        self.old_file_path = old_file_path
        self.new_file_path = new_file_path
        self.output_file_path = output_file_path
        self.tester_name = tester_name

        self.stats = {
            "total_steps": 0,
            "unchanged": 0,
            "minor_updates": 0,
            "major_updates": 0,
            "added": 0,
            "deleted": 0
        }

    def _extract_blocks(self, doc):
        blocks = []
        for child in doc._body._body.iterchildren():
            if child.tag.endswith('p'):
                blocks.append(Paragraph(child, doc._body))
            elif child.tag.endswith('tbl'):
                blocks.append(Table(child, doc._body))
        return blocks

    def _get_block_text(self, block):
        if isinstance(block, Paragraph):
            return block.text.strip()
        elif isinstance(block, Table):
            texts = []
            for row in block.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        texts.append(p.text.strip())
            return " ".join(texts).strip()
        return ""

    def _has_image(self, block):
        if isinstance(block, Paragraph):
            for run in block.runs:
                if run._r.xpath('.//w:drawing') or run._r.xpath('.//v:shape'):
                    return True
            return False
        elif isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if self._has_image(p):
                            return True
            return False
        return False

    def _add_label_before_element(self, ref_element, text, parent):
        p_xml = OxmlElement('w:p')
        ref_element.addprevious(p_xml)
        label_para = Paragraph(p_xml, parent)
        label_run = label_para.add_run(text)
        label_run.font.bold = True
        label_run.font.size = Pt(10)
        label_run.font.color.rgb = RGBColor(75, 75, 75)
        label_para.paragraph_format.space_before = Pt(6)
        label_para.paragraph_format.space_after = Pt(2)
        return label_para

    def _add_label_at_end(self, parent, text):
        p_xml = OxmlElement('w:p')
        parent._body.append(p_xml)
        label_para = Paragraph(p_xml, parent)
        label_run = label_para.add_run(text)
        label_run.font.bold = True
        label_run.font.size = Pt(10)
        label_run.font.color.rgb = RGBColor(75, 75, 75)
        label_para.paragraph_format.space_before = Pt(6)
        label_para.paragraph_format.space_after = Pt(2)
        return label_para

    def _apply_run_formatting_xml(self, r_xml, color_rgb, highlight, strike):
        rPr = r_xml.get_or_add_rPr()
        for c in rPr.xpath('.//w:color'): rPr.remove(c)
        for h in rPr.xpath('.//w:highlight'): rPr.remove(h)
        for s in rPr.xpath('.//w:strike'): rPr.remove(s)
        
        if color_rgb:
            color_elm = OxmlElement('w:color')
            hex_color = f'{color_rgb[0]:02x}{color_rgb[1]:02x}{color_rgb[2]:02x}'
            color_elm.set(qn('w:val'), hex_color)
            rPr.append(color_elm)
            
        if highlight:
            highlight_elm = OxmlElement('w:highlight')
            highlight_elm.set(qn('w:val'), highlight)
            rPr.append(highlight_elm)
            
        if strike:
            strike_elm = OxmlElement('w:strike')
            strike_elm.set(qn('w:val'), '1')
            rPr.append(strike_elm)

    def _color_paragraph(self, p, color_rgb=None, highlight=None, strike=False):
        full_text = p.text
        match = re.match(r'^(\d+\.\s+)', full_text)
        num_prefix = match.group(1) if match else ""
        prefix_len_to_skip = len(num_prefix)

        runs = list(p.runs)
        for run in runs:
            if not run.text:
                self._apply_run_formatting_xml(run._r, color_rgb, highlight, strike)
                continue
                
            run_len = len(run.text)
            
            if prefix_len_to_skip >= run_len:
                self._apply_run_formatting_xml(run._r, RGBColor(0,0,0), None, False)
                prefix_len_to_skip -= run_len
            elif prefix_len_to_skip > 0:
                original_text = run.text
                
                run.text = original_text[:prefix_len_to_skip]
                self._apply_run_formatting_xml(run._r, RGBColor(0,0,0), None, False)
                
                new_r = copy.deepcopy(run._r)
                for t in new_r.xpath('.//w:t'): t.getparent().remove(t)
                t_element = OxmlElement('w:t')
                t_element.set(qn('xml:space'), 'preserve')
                t_element.text = original_text[prefix_len_to_skip:]
                new_r.append(t_element)
                
                self._apply_run_formatting_xml(new_r, color_rgb, highlight, strike)
                
                run._r.addnext(new_r)
                prefix_len_to_skip = 0
            else:
                self._apply_run_formatting_xml(run._r, color_rgb, highlight, strike)

    def _color_block(self, block, color_rgb=None, highlight=None, strike=False):
        if isinstance(block, Paragraph):
            self._color_paragraph(block, color_rgb, highlight, strike)
        elif isinstance(block, Table):
            for row in block.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        self._color_paragraph(p, color_rgb, highlight, strike)

    def align_blocks(self, old_blocks, new_blocks, old_texts, new_texts):
        n, m = len(old_texts), len(new_texts)
        dp = [[0.0] * (m + 1) for _ in range(n + 1)]
        sim_cache = {}
        
        W = max(50, abs(n - m) + 20)
        
        for i in range(1, n + 1):
            start_j = max(1, i - W)
            end_j = min(m + 1, i + W)
            for j in range(start_j, end_j):
                t1 = old_texts[i-1]
                t2 = new_texts[j-1]
                
                if not t1 and not t2:
                    is_match = self._has_image(old_blocks[i-1]) == self._has_image(new_blocks[j-1])
                    sim = 1.0 if is_match else 0.0
                elif t1 == t2:
                    sim = 1.0
                    is_match = True
                else:
                    len1, len2 = len(t1), len(t2)
                    max_possible_ratio = 2 * min(len1, len2) / (len1 + len2) if (len1 + len2) > 0 else 0
                    if max_possible_ratio < 0.55:
                        sim = 0.0
                        is_match = False
                    else:
                        sim = difflib.SequenceMatcher(None, t1, t2).ratio()
                        is_match = sim >= 0.55
                
                sim_cache[(i-1, j-1)] = sim
                
                opt_match = dp[i-1][j-1] + sim if is_match else 0
                opt_del = dp[i-1][j]
                opt_ins = dp[i][j-1]
                dp[i][j] = max(opt_match, opt_del, opt_ins)
                    
        matches = []
        i, j = n, m
        while i > 0 and j > 0:
            sim = sim_cache.get((i-1, j-1), 0.0)
            is_match = sim >= 0.55
                
            if is_match and abs(dp[i][j] - (dp[i-1][j-1] + sim)) < 1e-9:
                matches.append((i-1, j-1, sim))
                i -= 1
                j -= 1
            elif dp[i-1][j] >= dp[i][j-1]:
                i -= 1
            else:
                j -= 1
                
        matches.reverse()
        
        actions = []
        last_i, last_j = -1, -1
        
        for i, j, sim in matches:
            for del_i in range(last_i + 1, i):
                actions.append(('delete', del_i, None))
            for ins_j in range(last_j + 1, j):
                actions.append(('insert', None, ins_j))
                
            if sim >= 0.99:
                actions.append(('equal', i, j))
            else:
                actions.append(('replace', i, j))
                
            last_i, last_j = i, j
            
        for del_i in range(last_i + 1, n):
            actions.append(('delete', del_i, None))
        for ins_j in range(last_j + 1, m):
            actions.append(('insert', None, ins_j))
            
        return actions

    def generate_report(self):
        try:
            old_doc = Document(self.old_file_path)
            new_doc = Document(self.new_file_path)

            all_old_blocks = self._extract_blocks(old_doc)
            all_new_blocks = self._extract_blocks(new_doc)

            old_blocks = [b for b in all_old_blocks if self._get_block_text(b) or self._has_image(b)]
            new_blocks = [b for b in all_new_blocks if self._get_block_text(b) or self._has_image(b)]

            old_texts = [self._get_block_text(b) for b in old_blocks]
            new_texts = [self._get_block_text(b) for b in new_blocks]

            self.stats["total_steps"] = len(new_texts)
            
            alignment = self.align_blocks(old_blocks, new_blocks, old_texts, new_texts)
            
            next_j = len(new_blocks)
            insert_before_map = {}
            for action, i, j in reversed(alignment):
                if j is not None:
                    next_j = j
                if i is not None:
                    insert_before_map[i] = next_j

            for action, i, j in alignment:
                if action == 'equal':
                    self.stats["unchanged"] += 1
                    
                elif action == 'replace':
                    old_b = old_blocks[i]
                    new_b = new_blocks[j]
                    old_text = old_texts[i]
                    new_text = new_texts[j]

                    ratio = difflib.SequenceMatcher(None, old_text, new_text).ratio()
                    change_percent = (1.0 - ratio) * 100

                    is_minor = change_percent <= 40
                    if is_minor:
                        self.stats["minor_updates"] += 1
                    else:
                        self.stats["major_updates"] += 1

                    if old_text or self._has_image(old_b):
                        self._add_label_before_element(new_b._element, "Old Step", new_b._parent)
                        old_b_xml = copy.deepcopy(old_b._element)
                        new_b._element.addprevious(old_b_xml)
                        
                        old_step_block = Paragraph(old_b_xml, new_b._parent) if isinstance(old_b, Paragraph) else Table(old_b_xml, new_b._parent)
                        self._color_block(old_step_block, RGBColor(255, 0, 0))

                    if new_text or self._has_image(new_b):
                        label_p = self._add_label_before_element(new_b._element, "Updated/Customized Step", new_b._parent)
                        self._color_block(new_b, RGBColor(0, 128, 0))
                        
                        if new_text:
                            comment_run = label_p.add_run(f" [{change_percent:.1f}% change]")
                            comment_run.font.color.rgb = RGBColor(128, 128, 128)
                            comment_run.font.bold = True

                elif action == 'insert':
                    new_b = new_blocks[j]
                    if new_texts[j] or self._has_image(new_b):
                        is_image_only = not new_texts[j].strip() and self._has_image(new_b)
                        label_text = "Updated Image" if is_image_only else "Additional Steps"
                        self._add_label_before_element(new_b._element, label_text, new_b._parent)
                        self._color_block(new_b, RGBColor(0, 0, 255))
                        self.stats["added"] += 1

                elif action == 'delete':
                    old_b = old_blocks[i]
                    if old_texts[i] or self._has_image(old_b):
                        is_image_only = not old_texts[i].strip() and self._has_image(old_b)
                        label_text = "Removed Image" if is_image_only else "Removed Words/Step"
                        
                        target_j = insert_before_map[i]
                        if target_j < len(new_blocks):
                            target_block = new_blocks[target_j]
                            self._add_label_before_element(target_block._element, label_text, target_block._parent)
                            
                            old_b_xml = copy.deepcopy(old_b._element)
                            target_block._element.addprevious(old_b_xml)
                            del_block = Paragraph(old_b_xml, target_block._parent) if isinstance(old_b, Paragraph) else Table(old_b_xml, target_block._parent)
                        else:
                            self._add_label_at_end(new_doc, label_text)
                            
                            old_b_xml = copy.deepcopy(old_b._element)
                            new_doc._body._body.append(old_b_xml)
                            del_block = Paragraph(old_b_xml, new_doc._body) if isinstance(old_b, Paragraph) else Table(old_b_xml, new_doc._body)
                            
                        self._color_block(del_block, None, highlight='yellow', strike=True)
                        self.stats["deleted"] += 1

            new_doc.add_page_break()
            summary_heading = new_doc.add_heading('Comparison Summary', level=1)
            summary_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

            total = self.stats["total_steps"]
            if total > 0:
                changed = self.stats["minor_updates"] + self.stats["major_updates"] + self.stats["added"]
                overall_percent = (changed / total) * 100
                minor_percent = (self.stats["minor_updates"] / total) * 100
                major_percent = (self.stats["major_updates"] / total) * 100
            else:
                overall_percent = minor_percent = major_percent = 0

            # Add professional table
            table = new_doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = 'Metric'
            hdr_cells[1].text = 'Value'
            
            # Style header
            for cell in hdr_cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.font.bold = True
            
            row_cells = table.add_row().cells
            row_cells[0].text = 'Overall Change'
            row_cells[1].text = f"{overall_percent:.1f}%"
            
            row_cells = table.add_row().cells
            row_cells[0].text = 'Minor Updates'
            row_cells[1].text = f"{minor_percent:.1f}% ({self.stats['minor_updates']} steps)"
            
            row_cells = table.add_row().cells
            row_cells[0].text = 'Major Updates'
            row_cells[1].text = f"{major_percent:.1f}% ({self.stats['major_updates']} steps)"
            
            row_cells = table.add_row().cells
            row_cells[0].text = 'Steps Added'
            row_cells[1].text = f"{self.stats['added']} steps"
            
            row_cells = table.add_row().cells
            row_cells[0].text = 'Steps Removed'
            row_cells[1].text = f"{self.stats['deleted']} steps"

            if self.tester_name:
                row_cells = table.add_row().cells
                row_cells[0].text = 'Tester Name'
                row_cells[1].text = self.tester_name
                
            new_doc.add_paragraph() # Spacing
            
            # Generate Graph
            try:
                import matplotlib
                matplotlib.use('Agg') # non-interactive backend
                import matplotlib.pyplot as plt
                
                labels = ['Unchanged', 'Minor Updates', 'Major Updates', 'Added', 'Removed']
                sizes = [
                    self.stats["unchanged"],
                    self.stats["minor_updates"],
                    self.stats["major_updates"],
                    self.stats["added"],
                    self.stats["deleted"]
                ]
                
                sizes_filtered = []
                labels_filtered = []
                for l, s in zip(labels, sizes):
                    if s > 0:
                        sizes_filtered.append(s)
                        labels_filtered.append(l)

                if sizes_filtered:
                    fig, ax = plt.subplots(figsize=(7, 4))
                    
                    colors = []
                    for label in labels_filtered:
                        if label == 'Unchanged': colors.append('#808080')
                        elif label == 'Minor Updates': colors.append('#90EE90')
                        elif label == 'Major Updates': colors.append('#006400')
                        elif label == 'Added': colors.append('#4169E1')
                        elif label == 'Removed': colors.append('#FFD700')
                    
                    # Reverse so 'Unchanged' appears at the top of the bar chart
                    labels_filtered.reverse()
                    sizes_filtered.reverse()
                    colors.reverse()
                    
                    bars = ax.barh(labels_filtered, sizes_filtered, color=colors)
                    
                    # Add data labels to bars
                    for bar in bars:
                        width = bar.get_width()
                        ax.text(width + (max(sizes_filtered)*0.01), 
                                bar.get_y() + bar.get_height()/2, 
                                f'{int(width)}', 
                                ha='left', va='center')
                    
                    ax.set_xlabel('Number of Steps')
                    plt.title('Distribution of Changes')
                    plt.tight_layout()
                    
                    temp_img = os.path.join(tempfile.gettempdir(), f"chart_{uuid.uuid4().hex}.png")
                    plt.savefig(temp_img, bbox_inches='tight', dpi=150)
                    plt.close(fig)
                    
                    pic_p = new_doc.add_paragraph()
                    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    pic_p.add_run().add_picture(temp_img, width=Inches(6.0))
                    
                    try:
                        os.remove(temp_img)
                    except:
                        pass
            except Exception as e:
                logger.error(f"Failed to generate graph: {e}")

            new_doc.save(self.output_file_path)
            return True

        except Exception as e:
            logger.error(f"Report Generation Error: {str(e)}")
            import traceback
            traceback.print_exc()
            return False

if __name__ == "__main__":
    pass
