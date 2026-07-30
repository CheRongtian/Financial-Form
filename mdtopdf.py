import json
import markdown2
from xhtml2pdf import pisa
import sys
import os
import reportlab
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

def markdown_to_pdf(json_input, output_pdf):
    try:
        data = json.loads(json_input)
        
        if 'markdown' in data:
            markdown_content = data['markdown']
        elif 'value' in data:
            inner_data = json.loads(data['value'])
            if 'content' in inner_data:
                markdown_content = inner_data['content']
            elif 'markdown' in inner_data:
                markdown_content = inner_data['markdown']
            else:
                raise ValueError("value字段中的JSON缺少'content'或'markdown'字段")
        elif 'content' in data:
            markdown_content = data['content']
        else:
            raise ValueError("JSON中缺少'markdown'、'content'或'value'字段")
        
        pdfmetrics.registerFont(TTFont('SimHei', 'C:/Windows/Fonts/simhei.ttf'))
        pdfmetrics.registerFontFamily('SimHei', normal='SimHei', bold='SimHei', italic='SimHei', boldItalic='SimHei')
        
        html_content = markdown2.markdown(markdown_content)
        
        styled_html = '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>body{font-family:SimHei,Arial,sans-serif;line-height:1.6;margin:20px;padding:20px;background-color:#f5f5f5}.container{background-color:white;padding:40px;border-radius:8px;box-shadow:0 2px 4px rgba(0,0,0,0.1)}h1,h2,h3,h4,h5,h6{font-family:SimHei,Arial,sans-serif;color:#333;margin-top:1.5em;margin-bottom:0.5em}p{font-family:SimHei,Arial,sans-serif;margin-bottom:1em}code{font-family:SimHei,Arial,monospace;background-color:#f4f4f4;padding:2px 4px;border-radius:3px}pre{font-family:SimHei,Arial,monospace;background-color:#f4f4f4;padding:10px;border-radius:3px;overflow-x:auto}pre code{background-color:transparent;padding:0}ul,ol{margin-bottom:1em;padding-left:2em}li{font-family:SimHei,Arial,sans-serif;margin-bottom:0.5em}blockquote{font-family:SimHei,Arial,sans-serif;border-left:4px solid #ddd;padding-left:1em;margin-left:0;color:#666}table{font-family:SimHei,Arial,sans-serif;border-collapse:collapse;width:100%;margin-bottom:1em}th,td{font-family:SimHei,Arial,sans-serif;border:1px solid #ddd;padding:8px;text-align:left}th{background-color:#f2f2f2}</style></head><body><div class="container">' + html_content + '</div></body></html>'
        
        with open(output_pdf, 'wb') as pdf_file:
            pisa.CreatePDF(styled_html, dest=pdf_file)
        
        print(f"成功生成PDF文件: {output_pdf}")
        return True
        
    except json.JSONDecodeError as e:
        print(f"JSON解析错误: {e}")
        return False
    except Exception as e:
        print(f"转换过程中出错: {e}")
        return False

def main():
    if len(sys.argv) != 3:
        print("用法: python mdtopdf.py <input_json> <output_pdf>")
        print("或者从标准输入读取JSON:")
        print('echo "{\"markdown\": \"# Hello\"}" | python mdtopdf.py - output.pdf')
        sys.exit(1)
    
    input_arg = sys.argv[1]
    output_pdf = sys.argv[2]
    
    if input_arg == '-':
        json_input = sys.stdin.read()
    else:
        if not os.path.exists(input_arg):
            print(f"输入文件不存在: {input_arg}")
            sys.exit(1)
        with open(input_arg, 'r', encoding='utf-8') as f:
            json_input = f.read()
    
    success = markdown_to_pdf(json_input, output_pdf)
    sys.exit(0 if success else 1)

if __name__ == "__main__":
    main()