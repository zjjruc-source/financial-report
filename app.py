from flask import Flask, render_template, request, send_file
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
# import matplotlib.pyplot as plt
# import numpy as np
from datetime import datetime
import os
import io

app = Flask(__name__)

class FinancialReportGenerator:
    def __init__(self, company_name, industry="08 - Commodities Trading", country="China (C+)"):
        self.company_name = company_name
        self.industry = industry
        self.country = country
        self.doc = Document()

    def set_font(self, run, font='SimSun', size=10, bold=False, color=RGBColor(0,0,0)):
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font)

    def set_shading(self, cell, color):
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), color)
        cell._tc.get_or_add_tcPr().append(shading)

    def add_title_section(self):
        title = self.doc.add_heading('', 0)
        run = title.add_run('COUNTERPARTY CREDIT ANALYSIS REPORT')
        self.set_font(run, 'Times New Roman', 20, True, RGBColor(0,51,102))
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.doc.add_paragraph('_' * 80)

    def add_info_table(self):
        table = self.doc.add_table(6, 4)
        table.style = 'Table Grid'
        data = [
            ['NAME:', self.company_name, 'ANALYSIS CODE:', f'CRA-{datetime.now().year}-001'],
            ['INDUSTRY:', self.industry, 'DATE:', datetime.now().strftime('%d/%m/%Y')],
            ['CURRENCY:', 'USD (M)', 'ACCOUNTING:', 'CAS/IFRS'],
            ['AUDITED:', 'QUALIFIED', 'RATING REASON:', 'Annual Review'],
            ['SPREADSHEET:', 'IASC Enhanced', 'PAGE:', '1/3'],
            ['COUNTRY RISK:', self.country, 'BRANCH:', 'Corporate Banking']
        ]
        for i, row in enumerate(data):
            for j, text in enumerate(row):
                run = table.rows[i].cells[j].paragraphs[0].add_run(text)
                if j % 2 == 0:
                    self.set_font(run, 'SimHei', 9, True, RGBColor(64,64,64))
                    self.set_shading(table.rows[i].cells[j], 'F2F2F2')
                else:
                    self.set_font(run, 'SimSun', 9)

    def add_key_figures(self, data):
        self.doc.add_paragraph()
        h = self.doc.add_heading('', 2)
        self.set_font(h.add_run('KEY FINANCIAL FIGURES'), 'Times New Roman', 14, True, RGBColor(0,51,102))

        table = self.doc.add_table(8, 6)
        table.style = 'Table Grid'
        headers = ['METRICS', '2022', '2023', '2024', '2024H1', 'YoY']
        for i, h_text in enumerate(headers):
            run = table.rows[0].cells[i].paragraphs[0].add_run(h_text)
            self.set_font(run, 'SimHei', 9, True, RGBColor(255,255,255))
            self.set_shading(table.rows[0].cells[i], '2E5090')
            table.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

        for i, row in enumerate(data):
            for j, text in enumerate(row):
                run = table.rows[i+1].cells[j].paragraphs[0].add_run(text)
                self.set_font(run, 'SimHei' if j==0 else 'SimSun', 9, bold=(j==0))
                if j==5 and '+' in text:
                    run.font.color.rgb = RGBColor(0,128,0)

    def add_ratios(self, ratios):
        self.doc.add_page_break()
        h = self.doc.add_heading('', 2)
        self.set_font(h.add_run('FINANCIAL RATIOS'), 'Times New Roman', 14, True, RGBColor(0,51,102))

        table = self.doc.add_table(len(ratios)+1, 5)
        table.style = 'Table Grid'
        headers = ['RATIOS', '2022', '2023', '2024', 'TREND']
        for i, h_text in enumerate(headers):
            run = table.rows[0].cells[i].paragraphs[0].add_run(h_text)
            self.set_font(run, 'SimHei', 9, True, RGBColor(255,255,255))
            self.set_shading(table.rows[0].cells[i], '2E5090')

        for i, row in enumerate(ratios):
            for j, text in enumerate(row):
                run = table.rows[i+1].cells[j].paragraphs[0].add_run(text)
                self.set_font(run, 'SimHei' if j==0 else 'SimSun', 9)
                if j==4:
                    if text == '↑': run.font.color.rgb = RGBColor(0,128,0)
                    elif text == '↓': run.font.color.rgb = RGBColor(192,0,0)

    def add_rating(self, rating_data):
        self.doc.add_paragraph()
        h = self.doc.add_heading('', 2)
        self.set_font(h.add_run('CREDIT RATING'), 'Times New Roman', 14, True, RGBColor(0,51,102))

        table = self.doc.add_table(4, 4)
        table.style = 'Table Grid'
        for i, row in enumerate(rating_data):
            for j, text in enumerate(row):
                run = table.rows[i].cells[j].paragraphs[0].add_run(text)
                is_header = (i==0) or (j==0)
                self.set_font(run, 'SimHei', 11 if i==3 else 10, bold=is_header)
                if i==3:
                    self.set_shading(table.rows[i].cells[j], 'FFD966')
                    run.font.color.rgb = RGBColor(192,0,0)

    def generate(self):
        buffer = io.BytesIO()
        self.doc.save(buffer)
        buffer.seek(0)
        return buffer

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    company_name = request.form['company_name']
    industry = request.form.get('industry', '08 - Commodities Trading')
    country = request.form.get('country', 'China (C+)')
    
    # Key Figures数据
    key_figures = [
        ['REVENUES', request.form['r22'], request.form['r23'], request.form['r24'], request.form['r24h1'], request.form['ryoy']],
        ['EBITDA', request.form['e22'], request.form['e23'], request.form['e24'], request.form['e24h1'], request.form['eyoy']],
        ['NET PROFIT', request.form['np22'], request.form['np23'], request.form['np24'], request.form['np24h1'], request.form['npyoy']],
        ['TOTAL ASSETS', request.form['ta22'], request.form['ta23'], request.form['ta24'], request.form['ta24h1'], request.form['tayoy']],
        ['EQUITY', request.form['eq22'], request.form['eq23'], request.form['eq24'], request.form['eq24h1'], request.form['eqyoy']],
        ['INTEREST DEBT', request.form['id22'], request.form['id23'], request.form['id24'], request.form['id24h1'], request.form['idyoy']],
        ['CASH', request.form['c22'], request.form['c23'], request.form['c24'], request.form['c24h1'], request.form['cyoy']]
    ]
    
    # Ratios数据
    ratios = [
        ['Equity / Assets', request.form['ea22'], request.form['ea23'], request.form['ea24'], request.form['eat']],
        ['Debt / Equity', request.form['de22'], request.form['de23'], request.form['de24'], request.form['det']],
        ['Debt / EBITDA', request.form['deb22'], request.form['deb23'], request.form['deb24'], request.form['debt']],
        ['Current Ratio', request.form['cr22'], request.form['cr23'], request.form['cr24'], request.form['crt']],
        ['ROE', request.form['roe22'], request.form['roe23'], request.form['roe24'], request.form['roet']],
        ['Net Margin', request.form['nm22'], request.form['nm23'], request.form['nm24'], request.form['nmt']],
        ['Cash Coverage', request.form['cc22'], request.form['cc23'], request.form['cc24'], request.form['cct']]
    ]
    
    # Rating数据
    rating_data = [
        ['COMPONENTS', '2022', '2023', '2024'],
        ['Financial Rating (ROF)', request.form['rof22'], request.form['rof23'], request.form['rof24']],
        ['Qualitative Rating (ROQ)', request.form['roq22'], request.form['roq23'], request.form['roq24']],
        ['CREDIT GRADE', request.form['grade22'], request.form['grade23'], request.form['grade24']]
    ]
    
    generator = FinancialReportGenerator(company_name, industry, country)
    generator.add_title_section()
    generator.add_info_table()
    generator.add_key_figures(key_figures)
    generator.add_ratios(ratios)
    generator.add_rating(rating_data)
    
    buffer = generator.generate()
    filename = f"{company_name}_财务分析报告_{datetime.now().strftime('%Y%m%d')}.docx"
    
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
