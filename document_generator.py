"""
Document Generator Module
Creates comprehensive documentation from database analysis
"""

from typing import Dict, List, Any
from pathlib import Path
from datetime import datetime
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


class DocumentGenerator:
    """Generates documentation in various formats from database analysis"""
    
    def __init__(self, analysis_results: Dict[str, Any]):
        self.analysis = analysis_results
        self.db_name = analysis_results.get('database_name', 'Database')
    
    def _add_heading(self, doc: Document, text: str, level: int = 1):
        """Add a formatted heading to the document"""
        doc.add_heading(text, level=level)
    
    def _add_paragraph(self, doc: Document, text: str, bold: bool = False, 
                       italic: bool = False):
        """Add a formatted paragraph to the document"""
        p = doc.add_paragraph(text)
        if bold or italic:
            for run in p.runs:
                run.bold = bold
                run.italic = italic
        return p
    
    def _add_table(self, doc: Document, headers: List[str], rows: List[List[str]]) -> None:
        """Add a formatted table to the document"""
        table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
        table.style = 'Light Grid Accent 1'
        
        # Add headers
        header_cells = table.rows[0].cells
        for i, header in enumerate(headers):
            header_cells[i].text = header
            # Format header
            for paragraph in header_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
            # Set header background color
            shading_elm = OxmlElement('w:shd')
            shading_elm.set(qn('w:fill'), '366092')
            header_cells[i]._element.get_or_add_tcPr().append(shading_elm)
        
        # Add rows
        for i, row_data in enumerate(rows):
            row_cells = table.rows[i + 1].cells
            for j, cell_text in enumerate(row_data):
                row_cells[j].text = str(cell_text)
    
    def _format_header(self, doc: Document):
        """Add document header with title and metadata"""
        title = doc.add_heading(f'{self.db_name} - Database Documentation', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Add metadata
        metadata = doc.add_paragraph()
        metadata.alignment = WD_ALIGN_PARAGRAPH.CENTER
        metadata.add_run(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n").italic = True
        metadata.add_run(f"Database Path: {self.analysis.get('database_path', 'Unknown')}\n").italic = True
        
        doc.add_paragraph()  # Blank line
    
    def _add_tables_section(self, doc: Document):
        """Add tables documentation section"""
        tables = self.analysis.get('tables', [])
        
        self._add_heading(doc, 'Tables', level=1)
        
        if not tables:
            doc.add_paragraph("No tables found in the database.")
            return
        
        doc.add_paragraph(f"Total Tables: {len(tables)}")
        
        for table in tables:
            self._add_heading(doc, f"Table: {table['name']}", level=2)
            
            # Table info
            info_para = doc.add_paragraph()
            info_para.add_run(f"Columns: ").bold = True
            info_para.add_run(f"{table['column_count']}\n")
            info_para.add_run(f"Rows: ").bold = True
            info_para.add_run(f"{table['row_count']}")
            
            # Columns table
            if table['columns']:
                headers = ['Column Name', 'Data Type', 'Size']
                rows = [
                    [col['name'], col['type'], str(col['size'])]
                    for col in table['columns']
                ]
                self._add_table(doc, headers, rows)
            
            doc.add_paragraph()  # Blank line
    
    def _add_queries_section(self, doc: Document):
        """Add queries documentation section"""
        queries = self.analysis.get('queries', [])
        
        self._add_heading(doc, 'Queries', level=1)
        
        if not queries:
            doc.add_paragraph("No queries found in the database.")
            return
        
        doc.add_paragraph(f"Total Queries: {len(queries)}")
        
        for query in queries:
            self._add_heading(doc, f"Query: {query['name']}", level=2)
            self._add_paragraph(doc, query.get('description', 'No description available.'))
            doc.add_paragraph()
    
    def _add_forms_section(self, doc: Document):
        """Add forms documentation section"""
        forms = self.analysis.get('forms', [])
        
        self._add_heading(doc, 'Forms', level=1)
        
        if not forms:
            doc.add_paragraph("No forms found in the database.")
            return
        
        doc.add_paragraph(f"Total Forms: {len(forms)}")
        
        for form in forms:
            self._add_heading(doc, f"Form: {form['name']}", level=2)
            self._add_paragraph(doc, form.get('description', 'No description available.'))
            
            if form.get('controls'):
                doc.add_paragraph("Controls:").bold = True
                for control in form['controls']:
                    doc.add_paragraph(f"  • {control}", style='List Bullet')
            
            doc.add_paragraph()
    
    def _add_reports_section(self, doc: Document):
        """Add reports documentation section"""
        reports = self.analysis.get('reports', [])
        
        self._add_heading(doc, 'Reports', level=1)
        
        if not reports:
            doc.add_paragraph("No reports found in the database.")
            return
        
        doc.add_paragraph(f"Total Reports: {len(reports)}")
        
        for report in reports:
            self._add_heading(doc, f"Report: {report['name']}", level=2)
            self._add_paragraph(doc, report.get('description', 'No description available.'))
            doc.add_paragraph()
    
    def _add_modules_section(self, doc: Document):
        """Add VBA modules documentation section"""
        modules = self.analysis.get('modules', [])
        
        self._add_heading(doc, 'VBA Modules', level=1)
        
        if not modules:
            doc.add_paragraph("No VBA modules found in the database.")
            return
        
        doc.add_paragraph(f"Total Modules: {len(modules)}")
        
        for module in modules:
            self._add_heading(doc, f"Module: {module['name']}", level=2)
            
            info = doc.add_paragraph()
            info.add_run(f"Type: ").bold = True
            info.add_run(f"{module.get('type', 'Unknown')}\n")
            info.add_run(f"Code Size: ").bold = True
            info.add_run(f"{module.get('code_size', 'N/A')}")
            
            self._add_paragraph(doc, module.get('description', 'No description available.'))
            doc.add_paragraph()
    
    def _add_relationships_section(self, doc: Document):
        """Add relationships documentation section"""
        relationships = self.analysis.get('relationships', [])
        
        self._add_heading(doc, 'Relationships', level=1)
        
        if not relationships:
            doc.add_paragraph("No relationships found in the database.")
            return
        
        doc.add_paragraph(f"Total Relationships: {len(relationships)}")
        
        for rel in relationships:
            self._add_heading(doc, f"Relationship: {rel['name']}", level=2)
            self._add_paragraph(doc, rel.get('description', 'No description available.'))
            doc.add_paragraph()
    
    def _add_summary_section(self, doc: Document):
        """Add summary section at the beginning"""
        doc.insert_paragraph_at(0, '')  # Blank line
        
        # Summary statistics
        summary_para = doc.paragraphs[0]._element
        parent = summary_para.getparent()
        
        summary_items = [
            ('Tables', len(self.analysis.get('tables', []))),
            ('Queries', len(self.analysis.get('queries', []))),
            ('Forms', len(self.analysis.get('forms', []))),
            ('Reports', len(self.analysis.get('reports', []))),
            ('VBA Modules', len(self.analysis.get('modules', []))),
            ('Relationships', len(self.analysis.get('relationships', [])))
        ]
        
        # Find position to insert summary
        for i, para in enumerate(doc.paragraphs):
            if 'Database Documentation' in para.text:
                insert_point = i + 2
                break
        
        summary_para = doc.paragraphs[insert_point]._element
        parent = summary_para.getparent()
        
        p = doc.add_paragraph()
        p.add_run('Summary').bold = True
        
        for item, count in summary_items:
            doc.add_paragraph(f"{item}: {count}", style='List Bullet')
        
        doc.add_paragraph()  # Blank line
    
    def generate_docx(self, output_path: str) -> None:
        """Generate Word document (.docx)"""
        doc = Document()
        
        # Set margins
        sections = doc.sections
        for section in sections:
            section.top_margin = Inches(1)
            section.bottom_margin = Inches(1)
            section.left_margin = Inches(1)
            section.right_margin = Inches(1)
        
        # Add content
        self._format_header(doc)
        
        # Add summary
        self._add_summary_section(doc)
        
        # Add sections
        self._add_tables_section(doc)
        self._add_queries_section(doc)
        self._add_forms_section(doc)
        self._add_reports_section(doc)
        self._add_modules_section(doc)
        self._add_relationships_section(doc)
        
        # Save document
        doc.save(output_path)
    
    def generate_html(self, output_path: str) -> None:
        """Generate HTML documentation"""
        html_content = self._generate_html_content()
        
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(html_content)
    
    def _generate_html_content(self) -> str:
        """Generate HTML content"""
        html = f"""<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>{self.db_name} - Database Documentation</title>
    <style>
        body {{
            font-family: Arial, sans-serif;
            line-height: 1.6;
            margin: 20px;
            background-color: #f4f4f4;
        }}
        .container {{
            max-width: 1000px;
            margin: 0 auto;
            background-color: white;
            padding: 20px;
            border-radius: 5px;
            box-shadow: 0 0 10px rgba(0,0,0,0.1);
        }}
        h1 {{
            color: #333;
            border-bottom: 3px solid #366092;
            padding-bottom: 10px;
        }}
        h2 {{
            color: #366092;
            margin-top: 30px;
            border-left: 4px solid #366092;
            padding-left: 10px;
        }}
        h3 {{
            color: #555;
            margin-top: 20px;
        }}
        table {{
            width: 100%;
            border-collapse: collapse;
            margin: 15px 0;
        }}
        th {{
            background-color: #366092;
            color: white;
            padding: 12px;
            text-align: left;
        }}
        td {{
            padding: 10px;
            border-bottom: 1px solid #ddd;
        }}
        tr:hover {{
            background-color: #f9f9f9;
        }}
        .summary {{
            background-color: #e8f4f8;
            padding: 15px;
            border-radius: 5px;
            margin: 20px 0;
        }}
        .metadata {{
            color: #888;
            font-size: 0.9em;
            text-align: center;
            margin: 20px 0;
        }}
        .section {{
            margin: 30px 0;
        }}
        ul {{
            list-style-type: none;
            padding-left: 20px;
        }}
        ul li:before {{
            content: "• ";
            color: #366092;
            font-weight: bold;
            margin-right: 10px;
        }}
    </style>
</head>
<body>
    <div class="container">
        <h1>{self.db_name} - Database Documentation</h1>
        <div class="metadata">
            <p>Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}</p>
            <p>Database Path: {self.analysis.get('database_path', 'Unknown')}</p>
        </div>
        
        <div class="summary">
            <h2>Summary</h2>
            <ul>
                <li><strong>Tables:</strong> {len(self.analysis.get('tables', []))}</li>
                <li><strong>Queries:</strong> {len(self.analysis.get('queries', []))}</li>
                <li><strong>Forms:</strong> {len(self.analysis.get('forms', []))}</li>
                <li><strong>Reports:</strong> {len(self.analysis.get('reports', []))}</li>
                <li><strong>VBA Modules:</strong> {len(self.analysis.get('modules', []))}</li>
                <li><strong>Relationships:</strong> {len(self.analysis.get('relationships', []))}</li>
            </ul>
        </div>
        
        {self._generate_html_tables_section()}
        {self._generate_html_queries_section()}
        {self._generate_html_forms_section()}
        {self._generate_html_reports_section()}
        {self._generate_html_modules_section()}
        {self._generate_html_relationships_section()}
    </div>
</body>
</html>
"""
        return html
    
    def _generate_html_tables_section(self) -> str:
        """Generate HTML for tables section"""
        tables = self.analysis.get('tables', [])
        
        if not tables:
            return '<div class="section"><h2>Tables</h2><p>No tables found.</p></div>'
        
        html = '<div class="section"><h2>Tables</h2>'
        
        for table in tables:
            html += f'<h3>Table: {table["name"]}</h3>'
            html += f'<p><strong>Columns:</strong> {table["column_count"]} | '
            html += f'<strong>Rows:</strong> {table["row_count"]}</p>'
            
            if table['columns']:
                html += '<table><thead><tr><th>Column Name</th><th>Data Type</th><th>Size</th></tr></thead><tbody>'
                for col in table['columns']:
                    html += f'<tr><td>{col["name"]}</td><td>{col["type"]}</td><td>{col["size"]}</td></tr>'
                html += '</tbody></table>'
        
        html += '</div>'
        return html
    
    def _generate_html_queries_section(self) -> str:
        """Generate HTML for queries section"""
        queries = self.analysis.get('queries', [])
        
        if not queries:
            return '<div class="section"><h2>Queries</h2><p>No queries found.</p></div>'
        
        html = '<div class="section"><h2>Queries</h2>'
        
        for query in queries:
            html += f'<h3>Query: {query["name"]}</h3>'
            html += f'<p>{query.get("description", "No description available.")}</p>'
        
        html += '</div>'
        return html
    
    def _generate_html_forms_section(self) -> str:
        """Generate HTML for forms section"""
        forms = self.analysis.get('forms', [])
        
        if not forms:
            return '<div class="section"><h2>Forms</h2><p>No forms found.</p></div>'
        
        html = '<div class="section"><h2>Forms</h2>'
        
        for form in forms:
            html += f'<h3>Form: {form["name"]}</h3>'
            html += f'<p>{form.get("description", "No description available.")}</p>'
        
        html += '</div>'
        return html
    
    def _generate_html_reports_section(self) -> str:
        """Generate HTML for reports section"""
        reports = self.analysis.get('reports', [])
        
        if not reports:
            return '<div class="section"><h2>Reports</h2><p>No reports found.</p></div>'
        
        html = '<div class="section"><h2>Reports</h2>'
        
        for report in reports:
            html += f'<h3>Report: {report["name"]}</h3>'
            html += f'<p>{report.get("description", "No description available.")}</p>'
        
        html += '</div>'
        return html
    
    def _generate_html_modules_section(self) -> str:
        """Generate HTML for modules section"""
        modules = self.analysis.get('modules', [])
        
        if not modules:
            return '<div class="section"><h2>VBA Modules</h2><p>No modules found.</p></div>'
        
        html = '<div class="section"><h2>VBA Modules</h2>'
        
        for module in modules:
            html += f'<h3>Module: {module["name"]}</h3>'
            html += f'<p><strong>Type:</strong> {module.get("type", "Unknown")}</p>'
            html += f'<p>{module.get("description", "No description available.")}</p>'
        
        html += '</div>'
        return html
    
    def _generate_html_relationships_section(self) -> str:
        """Generate HTML for relationships section"""
        relationships = self.analysis.get('relationships', [])
        
        if not relationships:
            return '<div class="section"><h2>Relationships</h2><p>No relationships found.</p></div>'
        
        html = '<div class="section"><h2>Relationships</h2>'
        
        for rel in relationships:
            html += f'<h3>Relationship: {rel["name"]}</h3>'
            html += f'<p>{rel.get("description", "No description available.")}</p>'
        
        html += '</div>'
        return html
