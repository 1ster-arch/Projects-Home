from flask import Flask, render_template, request, send_file
from markupsafe import escape
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import re, io

app = Flask(__name__)

BLUE = RGBColor(0x1F, 0x4E, 0x79)

def set_cell_shading(cell, color):
    shading_elm = cell._tc.get_or_add_tcPr()
    shading = shading_elm.makeelement(qn('w:shd'), {
        qn('w:fill'): color,
        qn('w:color'): 'auto',
        qn('w:val'): 'clear'
    })
    shading_elm.append(shading)

def add_info_table(doc, rows):
    table = doc.add_table(rows=len(rows), cols=2)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (label, value) in enumerate(rows):
        cell_label = table.rows[i].cells[0]
        cell_value = table.rows[i].cells[1]
        cell_label.text = ''
        cell_value.text = ''
        p = cell_label.paragraphs[0]
        run = p.add_run(label)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = BLUE
        set_cell_shading(cell_label, 'D6E4F0')
        p2 = cell_value.paragraphs[0]
        run2 = p2.add_run(value or '—')
        run2.font.size = Pt(10)
    return table

def add_section_heading(doc, text):
    p = doc.add_paragraph()
    p.space_before = Pt(14)
    p.space_after = Pt(6)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(13)
    run.font.color.rgb = BLUE

@app.route("/", methods=["GET"])
def index():
    return render_template("code.html")

@app.route("/generate", methods=["POST"])
def generate():
    data = {
        "org": request.form.get("org", ""),
        "assessor": request.form.get("assessor", ""),
        "date": request.form.get("date", ""),
        "scope": request.form.get("scope", ""),
        "finding_id": request.form.get("finding_id", ""),
        "system": request.form.get("system", ""),
        "severity": request.form.get("severity", ""),
        "cvss": request.form.get("cvss", ""),
        "description": request.form.get("description", ""),
        "remediation_owner": request.form.get("remediation_owner", ""),
        "target_date": request.form.get("target_date", ""),
        "status": request.form.get("status", ""),
        "iso_control": request.form.get("iso_control", ""),
        "evidence": request.form.get("evidence", ""),
    }

    doc = Document()

    # Title
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run('VAPT ISO 27001 Compliance Report')
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = BLUE

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = subtitle.add_run('Vulnerability Assessment and Penetration Testing Finding Record')
    run2.font.size = Pt(10)
    run2.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    # Section 1: Engagement Details
    add_section_heading(doc, '1. Engagement Details')
    add_info_table(doc, [
        ('Organization', data['org']),
        ('Lead Assessor', data['assessor']),
        ('Assessment Date', data['date']),
        ('Scope / Target', data['scope']),
    ])

    # Section 2: Finding Identification
    add_section_heading(doc, '2. Finding Identification')
    add_info_table(doc, [
        ('Finding ID', data['finding_id']),
        ('System / Asset', data['system']),
        ('ISO 27001 Control', data['iso_control']),
        ('Severity', data['severity']),
        ('CVSS Score', data['cvss']),
    ])

    # Section 3: Description
    add_section_heading(doc, '3. Vulnerability Description')
    desc_table = doc.add_table(rows=1, cols=1)
    desc_table.style = 'Table Grid'
    cell = desc_table.rows[0].cells[0]
    cell.text = data['description'] or 'No description provided.'

    # Section 4: Remediation
    add_section_heading(doc, '4. Remediation Details')
    add_info_table(doc, [
        ('Remediation Owner', data['remediation_owner']),
        ('Target Completion', data['target_date']),
        ('Current Status', data['status']),
    ])

    # Section 5: Evidence
    add_section_heading(doc, '5. Compliance Evidence')
    ev_table = doc.add_table(rows=1, cols=1)
    ev_table.style = 'Table Grid'
    cell = ev_table.rows[0].cells[0]
    cell.text = data['evidence'] or 'No evidence noted.'

    # Footer
    footer = doc.add_paragraph()
    footer.space_before = Pt(24)
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_f = footer.add_run(
        'Classification: Confidential – Internal Use Only  |  ISO 27001 Reference: A.12.6.1, A.14.2.1, A.14.2.5'
    )
    run_f.font.size = Pt(8)
    run_f.font.color.rgb = RGBColor(0x77, 0x77, 0x77)

    # Save to in-memory buffer
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    safe_id = re.sub(r'[^\w\-]', '_', data['finding_id']) if data['finding_id'] else 'draft'

    return send_file(buf, as_attachment=True,
                     download_name=f"VAPT-Report-{safe_id}.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

if __name__ == "__main__":
    app.run(debug=True, port=5050)