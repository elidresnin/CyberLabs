#!/usr/bin/env python3

import os
from docx import Document
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.enums import TA_JUSTIFY, TA_LEFT, TA_CENTER, TA_RIGHT
import glob

def convert_docx_to_pdf(docx_path, pdf_path):
    """Convert a DOCX file to PDF."""
    try:
        # Read the DOCX file
        doc = Document(docx_path)

        # Create PDF
        pdf = SimpleDocTemplate(
            pdf_path,
            pagesize=letter,
            rightMargin=72,
            leftMargin=72,
            topMargin=72,
            bottomMargin=18,
        )

        # Container for the 'Flowable' objects
        elements = []

        # Define styles
        styles = getSampleStyleSheet()
        styles.add(ParagraphStyle(name='Justify', alignment=TA_JUSTIFY))

        # Process paragraphs
        for para in doc.paragraphs:
            if para.text.strip():
                # Determine style based on paragraph properties
                style = styles['Normal']

                # Check if it's a heading
                if para.style.name.startswith('Heading'):
                    if '1' in para.style.name:
                        style = styles['Heading1']
                    elif '2' in para.style.name:
                        style = styles['Heading2']
                    elif '3' in para.style.name:
                        style = styles['Heading3']
                    else:
                        style = styles['Heading4']

                # Create paragraph
                text = para.text
                p = Paragraph(text, style)
                elements.append(p)
                elements.append(Spacer(1, 0.2*inch))

        # Process tables
        for table in doc.tables:
            data = []
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    row_data.append(Paragraph(cell.text, styles['Normal']))
                data.append(row_data)

            if data:
                t = Table(data)
                t.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, 0), 10),
                    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                    ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black)
                ]))
                elements.append(t)
                elements.append(Spacer(1, 0.3*inch))

        # Build PDF
        pdf.build(elements)
        print(f"✓ Converted: {os.path.basename(docx_path)} -> {os.path.basename(pdf_path)}")
        return True

    except Exception as e:
        print(f"✗ Error converting {os.path.basename(docx_path)}: {str(e)}")
        return False

def main():
    # Get all DOCX files in the current directory
    docx_files = glob.glob('/home/user/CyberLabs/*.docx')

    total = len(docx_files)
    successful = 0
    failed = 0

    print(f"Found {total} DOCX files to convert\n")

    for docx_file in docx_files:
        # Create PDF filename
        pdf_file = docx_file.replace('.docx', '.pdf')

        # Convert
        if convert_docx_to_pdf(docx_file, pdf_file):
            successful += 1
        else:
            failed += 1

    print(f"\n{'='*50}")
    print(f"Conversion complete!")
    print(f"Successful: {successful}")
    print(f"Failed: {failed}")
    print(f"{'='*50}")

if __name__ == "__main__":
    main()
