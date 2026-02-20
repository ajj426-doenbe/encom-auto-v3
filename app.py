import os
import io
import pandas as pd
import pdfplumber
from flask import Flask, request, send_file, render_template_string

app = Flask(__name__)

HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="ko">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>YOON & AHN Customs - 인보이스 변환기</title>
    <style>
        body {
            background-image: url('/static/background.jpg');
            background-size: cover;
            background-position: center;
            background-repeat: no-repeat;
            background-color: #5a3a22; 
            height: 100vh;
            margin: 0;
            display: flex;
            flex-direction: column;
            justify-content: flex-end; 
            align-items: center;
            padding-bottom: 15vh; 
            font-family: 'Malgun Gothic', sans-serif;
        }
        .container {
            background-color: rgba(255, 255, 255, 0.9); 
            padding: 40px;
            border-radius: 12px;
            box-shadow: 0 8px 16px rgba(0,0,0,0.3);
            text-align: center;
            max-width: 500px;
            width: 90%;
        }
        h1 { 
            color: #5a3a22; 
            margin-top: 0;
            font-size: 24px;
        }
        p { color: #333; }
        .upload-btn {
            background-color: #5a3a22;
            color: white;
            padding: 12px 24px;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-size: 16px;
            font-weight: bold;
            margin-top: 20px;
            transition: background-color 0.3s ease;
        }
        .upload-btn:hover { background-color: #3e2615; }
        input[type="file"] { 
            margin-top: 20px; 
            font-size: 15px;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>📄 ENCOM 엑셀 자동 변환</h1>
        <p>인보이스 PDF 파일을 업로드하시면<br>데이터가 추출되어 엑셀 파일로 바로 다운로드됩니다.</p>
        <form action="/upload" method="post" enctype="multipart/form-data">
            <input type="file" name="file" accept=".pdf" required>
            <br>
            <button type="submit" class="upload-btn">변환 및 다운로드</button>
        </form>
    </div>
</body>
</html>
"""

@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return "파일이 업로드되지 않았습니다.", 400
    file = request.files['file']
    if file.filename == '':
        return "선택된 파일이 없습니다.", 400
    
    if file and file.filename.lower().endswith('.pdf'):
        items_list = []
        file_bytes = file.read()
        
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if not text:
                    continue
                    
                lines = text.split('\n')
                temp_desc_buffer = ""
                
                for line in lines:
                    line_upper = line.upper()
                    
                    if "TOTAL AMOUNT" in line_upper or "WEIGHT" in line_upper or "DIMENSION" in line_upper:
                        continue
                        
                    if "PC" not in line_upper:
                        if "PHOTOMASK" in line_upper or "EB6X" in line_upper or "ASM" in line_upper:
                            temp_desc_buffer += line.strip() + " "
                        continue
                        
                    if "PC" in line_upper:
                        clean_line = line.replace("USD", "").replace(",", "").strip()
                        parts = clean_line.split("PC")
                        
                        if len(parts) >= 2:
                            left_part = parts[0].strip().split()
                            right_part = parts[1].strip().split()
                            
                            if not left_part or not right_part:
                                continue
                                
                            prices = [p for p in right_part if p.replace('.', '', 1).isdigit()]
                            if len(prices) >= 2:
                                up_val = prices[0]
                                amount_val = prices[1]
                            elif len(prices) == 1:
                                up_val = prices[0]
                                amount_val = prices[0]
                            else:
                                continue
                                
                            qty_val = left_part.pop(-1)
                            if not qty_val.isdigit():
                                continue
                                
                            mask_name_val = ""
                            if left_part:
                                mask_name_val = left_part.pop(-1)
                                
                            item_no = "1"
                            if left_part and left_part[0].isdigit():
                                item_no = left_part.pop(0)
                                
                            item_code = (temp_desc_buffer + " ".join(left_part)).strip()
                            if not item_code:
                                item_code = "PHOTOMASK"
                                
                            # 올려주신 엑셀 구조와 동일하게 열 구성
                            items_list.append({
                                "Unnamed: 0": "", 
                                "ITEM": item_no,
                                "Item Code(Pre PR) / DESCRIPTION": item_code,
                                "MASK NAME": mask_name_val,
                                "Unnamed: 4": "",
                                "Q'TY": qty_val,
                                "U/M": "PC",
                                "U/P (USD)": up_val,
                                "AMOUNT (USD)": amount_val,
                                "Term": ""
                            })
                            temp_desc_buffer = "" 

        if not items_list:
            return "<script>alert('PDF에서 추출할 품목 데이터를 찾지 못했습니다. (지정된 양식이 아닐 수 있습니다.)'); history.back();</script>", 400
            
        df = pd.DataFrame(items_list)
        
        # 보기 싫은 Unnamed 열 이름은 빈칸으로 변경
        df.columns = [col if not col.startswith('Unnamed') else '' for col in df.columns]
        
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Sheet1')
        
        output.seek(0)
        
        download_name = file.filename.replace('.pdf', '.xlsx')
        return send_file(
            output,
            as_attachment=True,
            download_name=download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    return "<script>alert('잘못된 파일 형식입니다. PDF 파일을 업로드해주세요.'); history.back();</script>", 400

if __name__ == '__main__':
    app.run(debug=True, port=5000)