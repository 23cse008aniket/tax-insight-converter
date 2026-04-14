import os
import io
import markdown
import requests
import traceback
from flask import Flask, request, render_template, send_file
import pdfplumber
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from bs4 import BeautifulSoup

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024

GROQ_API_KEY = os.environ.get('GROQ_API_KEY', '')
print(f"API Key loaded: {'SET' if GROQ_API_KEY else 'NOT SET'}")

SYSTEM_PROMPT = "You are a legal document extractor. Copy the judgment text exactly. Never add or omit anything."

USER_PROMPT_TEMPLATE = """Convert this ITAT judgment into a Tax Insight document. Follow this EXACT structure:

**Tribunal holds that** [copy main holding]

**TAX INSIGHTS**
India | Direct Tax | [date from judgment] | Volume 01/2026

1. Executive Summary: [copy conclusion verbatim]
2. Facts of the case: [copy all facts verbatim]
3. Assessee's contentions: [copy all assessee arguments]
4. Revenue's contentions: [copy all revenue arguments]
5. Observations of Hon'ble ITAT: [copy tribunal observations]
6. Conclusion: [copy final order]
7. Our Comments: [leave blank]

--- JUDGMENT TEXT ---
{judgment_text}
"""

def extract_pdf_text(pdf_bytes):
    text = ""
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for i, page in enumerate(pdf.pages):
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
            print(f"Page {i+1} extracted: {len(page_text) if page_text else 0} chars")
    if not text.strip():
        raise ValueError("No text extracted")
    print(f"Total extracted text length: {len(text)} chars")
    return text

def call_llama(raw_text):
    max_chars = 12000
    if len(raw_text) > max_chars:
        raw_text = raw_text[:max_chars] + "\n...[TRUNCATED]"
    prompt = USER_PROMPT_TEMPLATE.format(judgment_text=raw_text)
    print(f"Prompt length: {len(prompt)} chars")
    
    url = "https://api.groq.com/openai/v1/chat/completions"
    headers = {"Authorization": f"Bearer {GROQ_API_KEY}", "Content-Type": "application/json"}
    data = {
        "model": "llama-3.3-70b-versatile",
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.0,
        "max_tokens": 4096
    }
    print("Sending request to Groq...")
    response = requests.post(url, headers=headers, json=data, timeout=180)
    print(f"Response status: {response.status_code}")
    if response.status_code != 200:
        print(f"Error response: {response.text}")
        raise Exception(f"API error {response.status_code}: {response.text}")
    result = response.json()
    return result['choices'][0]['message']['content']

def clean_markdown(md_text):
    # Remove duplicate lines
    lines = md_text.split('\n')
    seen = set()
    cleaned = []
    for line in lines:
        stripped = line.strip()
        if stripped and stripped in seen:
            continue
        if stripped:
            seen.add(stripped)
        cleaned.append(line)
    return '\n'.join(cleaned)

def apply_styling(doc):
    style = doc.styles['Normal']
    style.font.name = 'Verdana'
    style.font.size = Pt(12)
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    style.paragraph_format.line_spacing = 1.2
    
    h1 = doc.styles.add_style('InsightHeading1', WD_STYLE_TYPE.PARAGRAPH)
    h1.base_style = doc.styles['Heading 1']
    h1.font.name = 'Verdana'
    h1.font.size = Pt(12)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor(0, 0, 255)
    
    table_style = doc.styles.add_style('InsightTable', WD_STYLE_TYPE.TABLE)
    table_style.font.name = 'Verdana'
    table_style.font.size = Pt(10)

def markdown_to_docx(md_text, output_path):
    md_text = clean_markdown(md_text)
    html = markdown.markdown(md_text, extensions=['tables'])
    doc = Document()
    apply_styling(doc)
    soup = BeautifulSoup(html, 'html.parser')
    
    for element in soup.recursiveChildGenerator():
        if element.name == 'h1':
            p = doc.add_paragraph(style='InsightHeading1')
            p.add_run(element.get_text())
        elif element.name == 'p':
            p = doc.add_paragraph()
            for child in element.children:
                if child.name == 'strong':
                    run = p.add_run(child.get_text())
                    run.bold = True
                elif child.name == 'em':
                    run = p.add_run(child.get_text())
                    run.italic = True
                elif child.string:
                    p.add_run(child.string)
        elif element.name == 'table':
            rows = element.find_all('tr')
            if rows:
                num_cols = max(len(row.find_all(['td','th'])) for row in rows)
                table = doc.add_table(rows=len(rows), cols=num_cols)
                table.style = 'InsightTable'
                for i, row in enumerate(rows):
                    cells = row.find_all(['td','th'])
                    for j, cell in enumerate(cells):
                        if j < num_cols:
                            table.cell(i, j).text = cell.get_text(strip=True)
            doc.add_paragraph()
    
    doc.save(output_path)
    print(f"DOCX saved to {output_path}")

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/convert', methods=['POST'])
def convert():
    if 'file' not in request.files:
        return "No file uploaded", 400
    file = request.files['file']
    if file.filename == '':
        return "No file selected", 400
    
    try:
        print(f"Processing file: {file.filename}")
        pdf_bytes = file.read()
        raw_text = extract_pdf_text(pdf_bytes)
        formatted_md = call_llama(raw_text)
        print(f"AI response length: {len(formatted_md)} chars")
        temp_path = "/tmp/output_tax_insight.docx"
        markdown_to_docx(formatted_md, temp_path)
        return send_file(temp_path, as_attachment=True, download_name="Tax_Insight.docx",
                         mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    except Exception as e:
        traceback.print_exc()
        return f"Conversion failed: {str(e)}", 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)))