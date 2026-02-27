from flask import Flask, request, send_file, jsonify, render_template_string
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import datetime
import io
import requests
import re

app = Flask(__name__)

# OCR.space API - 免费，无需API Key
OCR_SPACE_API_URL = "https://api.ocr.space/parse/image"

def ocr_pdf_or_image(file_data, filename):
    """使用OCR.space识别PDF或图片"""
    try:
        is_pdf = filename.lower().endswith('.pdf')
        payload = {
            'language': 'chs',
            'isOverlayRequired': False,
            'filetype': 'PDF' if is_pdf else 'Auto',
            'detectOrientation': True,
            'scale': True,
            'OCREngine': 2
        }
        files = {'file': (filename, io.BytesIO(file_data), 
                         'application/pdf' if is_pdf else 'image/jpeg')}
        response = requests.post(OCR_SPACE_API_URL, data=payload, files=files, timeout=60)
        result = response.json()
        if result.get('IsErroredOnProcessing'):
            return {'success': False, 'error': result.get('ErrorMessage', 'Unknown error')}
        text = ''
        for parsed in result.get('ParsedResults', []):
            text += parsed.get('ParsedText', '') + '\n'
        return {'success': True, 'text': text}
    except Exception as e:
        return {'success': False, 'error': str(e)}

def extract_financial_data(text):
    """从OCR文字中提取财务数据"""
    data = {'company_name': '', 'revenue': [], 'profit': []}
    match = re.search(r'(?:公司名称|企业名称)[:：]\s*(.+?)(?:\n|$)', text)
    if match:
        data['company_name'] = match.group(1).strip()
    revenue_matches = re.findall(r'(?:营业收入|营业总收入).*?(\d[\d,\.]+).*?(\d[\d,\.]+).*?(\d[\d,\.]+)', text)
    if revenue_matches:
        data['revenue'] = list(revenue_matches[0])
    profit_matches = re.findall(r'(?:净利润|归属于).*?(\d[\d,\.]+).*?(\d[\d,\.]+).*?(\d[\d,\.]+)', text)
    if profit_matches:
        data['profit'] = list(profit_matches[0])
    return data

# HTML模板（简化版）
HTML_TEMPLATE = '''
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>财报分析报告生成器</title>
    <style>
        body { font-family: Microsoft YaHei, sans-serif; background: #f5f7fa; padding: 20px; }
        .container { max-width: 1000px; margin: 0 auto; background: white; border-radius: 12px; 
                     box-shadow: 0 2px 20px rgba(0,0,0,0.1); padding: 40px; }
        h1 { color: #1a5276; text-align: center; }
        .section { margin-bottom: 30px; border: 1px solid #e0e0e0; border-radius: 8px; }
        .section-header { background: #1a5276; color: white; padding: 15px; font-weight: bold; }
        .section-body { padding: 20px; }
        .upload-area { border: 2px dashed #1a5276; border-radius: 8px; padding: 40px; 
                       text-align: center; background: #f8f9fa; cursor: pointer; }
        .upload-area input { display: none; }
        input[type="text"] { width: 100%; padding: 8px; border: 1px solid #ddd; border-radius: 4px; }
        .submit-btn { background: #1a5276; color: white; border: none; padding: 15px 60px; 
                      font-size: 18px; border-radius: 8px; cursor: pointer; display: block; 
                      margin: 40px auto 0; }
        .grid { display: grid; grid-template-columns: repeat(6, 1fr); gap: 10px; margin: 10px 0; }
        .loading { display: none; text-align: center; padding: 20px; color: #1a5276; }
        .success { color: #155724; padding: 10px; background: #d4edda; border-radius: 4px; }
        .error { color: #dc3545; padding: 10px; background: #f8d7da; border-radius: 4px; }
    </style>
</head>
<body>
    <div class="container">
        <h1>📊 企业财务分析报告生成器</h1>
        <form id="reportForm" action="/generate" method="POST">
            <div class="section">
                <div class="section-header">📄 自动识别（上传财报PDF/图片）</div>
                <div class="section-body">
                    <div class="upload-area" onclick="document.getElementById('fileInput').click()">
                        <input type="file" id="fileInput" accept=".pdf,.png,.jpg,.jpeg" 
                               onchange="handleFileUpload(this)">
                        <p>📎 点击上传财报PDF或图片</p>
                        <p style="color: #666; font-size: 14px;">支持 PDF、PNG、JPG 格式，自动识别财务数据</p>
                    </div>
                    <div id="ocrStatus" class="loading">🔄 正在识别，请稍候...</div>
                    <div id="ocrResult"></div>
                </div>
            </div>

            <div class="section">
                <div class="section-header">📋 基本信息</div>
                <div class="section-body">
                    <p>企业名称：<input type="text" id="company_name" name="company_name" value="测试公司" required></p>
                </div>
            </div>

            <div class="section">
                <div class="section-header">💰 Key Financial Figures</div>
                <div class="section-body">
                    <div class="grid">
                        <div><strong>指标</strong></div>
                        <div><strong>2022</strong></div>
                        <div><strong>2023</strong></div>
                        <div><strong>2024</strong></div>
                        <div><strong>2024H1</strong></div>
                        <div><strong>YoY</strong></div>
                    </div>
                    <div class="grid">
                        <div>营业收入</div>
                        <input type="text" id="r22" name="r22" value="4,350.8">
                        <input type="text" id="r23" name="r23" value="4,800.5">
                        <input type="text" id="r24" name="r24" value="5,200.3">
                        <input type="text" name="r24h1" value="2,800.8">
                        <input type="text" name="ryoy" value="+19.5%">
                    </div>
                    <div class="grid">
                        <div>净利润</div>
                        <input type="text" id="np22" name="np22" value="380.5">
                        <input type="text" id="np23" name="np23" value="450.8">
                        <input type="text" id="np24" name="np24" value="520.6">
                        <input type="text" name="np24h1" value="285.3">
                        <input type="text" name="npyoy" value="+36.8%">
                    </div>
                </div>
            </div>

            <button type="submit" class="submit-btn">🚀 生成Word报告</button>
        </form>
    </div>

    <script>
        async function handleFileUpload(input) {
            const file = input.files[0];
            if (!file) return;
            
            document.getElementById('ocrStatus').style.display = 'block';
            document.getElementById('ocrResult').innerHTML = '';
            
            const formData = new FormData();
            formData.append('file', file);
            
            try {
                const response = await fetch('/ocr', { method: 'POST', body: formData });
                const result = await response.json();
                
                document.getElementById('ocrStatus').style.display = 'none';
                
                if (result.success) {
                    document.getElementById('ocrResult').innerHTML = 
                        '<div class="success">✅ 识别成功！数据已自动填充</div>';
                    
                    if (result.data.company_name) {
                        document.getElementById('company_name').value = result.data.company_name;
                    }
                    if (result.data.revenue.length >= 3) {
                        document.getElementById('r22').value = result.data.revenue[0];
                        document.getElementById('r23').value = result.data.revenue[1];
                        document.getElementById('r24').value = result.data.revenue[2];
                    }
                    if (result.data.profit.length >= 3) {
                        document.getElementById('np22').value = result.data.profit[0];
                        document.getElementById('np23').value = result.data.profit[1];
                        document.getElementById('np24').value = result.data.profit[2];
                    }
                } else {
                    document.getElementById('ocrResult').innerHTML = 
                        '<div class="error">❌ ' + result.error + '</div>';
                }
            } catch (error) {
                document.getElementById('ocrStatus').style.display = 'none';
                document.getElementById('ocrResult').innerHTML = 
                    '<div class="error">❌ 上传失败</div>';
            }
        }
    </script>
</body>
</html>
'''

class FinancialReportGenerator:
    def __init__(self, company_name):
        self.company_name = company_name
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

    def add_info_table(self):
        table = self.doc.add_table(3, 4)
        table.style = 'Table Grid'
        data = [
            ['NAME:', self.company_name, 'DATE:', datetime.now().strftime('%d/%m/%Y')],
            ['CURRENCY:', 'USD (M)', 'ACCOUNTING:', 'CAS/IFRS'],
            ['COUNTRY RISK:', 'China (C+)', 'BRANCH:', 'Corporate Banking']
        ]
        for i, row in enumerate(data):
            for j, text in enumerate(row):
                run = table.rows[i].cells[j].paragraphs[0].add_run(text)
                if j % 2 == 0:
                    self.set_font(run, 'SimHei', 9, True)
                    self.set_shading(table.rows[i].cells[j], 'F2F2F2')
                else:
                    self.set_font(run, 'SimSun', 9)

    def generate(self):
        buffer = io.BytesIO()
        self.doc.save(buffer)
        buffer.seek(0)
        return buffer

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/ocr', methods=['POST'])
def ocr():
    if 'file' not in request.files:
        return jsonify({'success': False, 'error': 'No file uploaded'})
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'error': 'No file selected'})
    
    file_data = file.read()
    result = ocr_pdf_or_image(file_data, file.filename)
    
    if result['success']:
        data = extract_financial_data(result['text'])
        return jsonify({'success': True, 'data': data})
    else:
        return jsonify(result)

@app.route('/generate', methods=['POST'])
def generate():
    company_name = request.form.get('company_name', '测试公司')
    
    generator = FinancialReportGenerator(company_name)
    generator.add_title_section()
    generator.add_info_table()
    
    buffer = generator.generate()
    filename = f"{company_name}_财务分析报告_{datetime.now().strftime('%Y%m%d')}.docx"
    
    return send_file(buffer, as_attachment=True, download_name=filename,
                     mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document')

if __name__ == '__main__':
    app.run(debug=True)
