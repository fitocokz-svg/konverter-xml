from flask import Flask, render_template, request, send_file, jsonify
import csv
import openpyxl
import os
from datetime import datetime
from io import StringIO
import re
from typing import Tuple, Dict, List, Any

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # 10MB max file size
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['RESULTS_FOLDER'] = 'results'

# Создаем папки при запуске
def create_folders():
    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
    os.makedirs(app.config['RESULTS_FOLDER'], exist_ok=True)

create_folders()

def detect_delimiter(file_path: str) -> str:
    """Определяет разделитель в CSV файле"""
    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
        first_line = f.readline()
    
    for delimiter in [';', ',', '\t', '|']:
        if delimiter in first_line:
            return delimiter
    return ','

def read_csv_file(file_path: str) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Читает CSV файл с автоматическим определением разделителя"""
    delimiter = detect_delimiter(file_path)
    
    with open(file_path, 'r', encoding='utf-8', errors='ignore') as f:
        content = f.read()
    
    if content.startswith('\ufeff'):
        content = content[1:]
    
    reader = csv.DictReader(StringIO(content), delimiter=delimiter)
    rows = list(reader)
    headers = reader.fieldnames or []
    
    return rows, headers

def read_excel_file(file_path: str) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Читает Excel файл"""
    wb = openpyxl.load_workbook(file_path, read_only=True)
    sheet = wb.active
    
    headers = []
    for cell in sheet[1]:
        headers.append(str(cell.value) if cell.value else f"Column_{cell.column}")
    
    rows = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        row_dict = {}
        for i, value in enumerate(row):
            header = headers[i] if i < len(headers) else f"Column_{i+1}"
            row_dict[header] = value
        rows.append(row_dict)
    
    wb.close()
    return rows, headers

def normalize_column_name(name: str) -> str:
    """Нормализует название колонки"""
    if not name:
        return ""
    return re.sub(r'[^a-zA-Z0-9а-яА-Я]', '', str(name).lower())

def find_column(rows: List[Dict[str, Any]], possible_names: List[str]) -> str:
    """Находит колонку по возможным названиям"""
    if not rows:
        return None
    
    for col_name in rows[0].keys():
        normalized_col = normalize_column_name(col_name)
        for name in possible_names:
            if name in normalized_col:
                return col_name
    return None

def analyze_certificate_chains(rows: List[Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """Анализирует цепочки перевыпуска сертификатов"""
    expert_names = ['эксперт', 'expert', 'заключение', 'номерэкспертного', 'expertnumber']
    cert_names = ['сертификат', 'certificate', 'номер', 'number', 'certificatenumber']
    date_names = ['дата', 'date', 'выдачи', 'issuedate', 'датавыдачи']
    
    expert_col = find_column(rows, expert_names)
    cert_col = find_column(rows, cert_names)
    date_col = find_column(rows, date_names)
    
    if not expert_col or not cert_col:
        raise Exception("Не найдены необходимые колонки. Нужны колонки с номерами экспертных заключений и сертификатов.")
    
    groups = {}
    for row in rows:
        expert_val = str(row.get(expert_col, '')).strip()
        cert_val = str(row.get(cert_col, '')).strip()
        
        if expert_val and expert_val.lower() not in ['', 'nan', 'none', 'null'] and cert_val:
            if expert_val not in groups:
                groups[expert_val] = []
            
            date_val = str(row.get(date_col, '')).strip() if date_col else ''
            groups[expert_val].append({
                'certificate': cert_val,
                'date': date_val
            })
    
    chains = []
    total_reissues = 0
    
    for expert_num, certificates in groups.items():
        if len(certificates) > 1:
            try:
                certificates_sorted = sorted(certificates, key=lambda x: x['date'])
            except:
                certificates_sorted = certificates
            
            cert_numbers = [c['certificate'] for c in certificates_sorted]
            dates = [c['date'] for c in certificates_sorted]
            
            chain_info = {
                'Тип анализа': 'По экспертному заключению',
                'Ключ анализа': expert_num,
                'Количество сертификатов': len(certificates),
                'Цепочка сертификатов': ' -> '.join(cert_numbers),
                'Даты выдачи': ' -> '.join(dates),
                'Первый сертификат': cert_numbers[0],
                'Последний сертификат': cert_numbers[-1],
                'Первая дата': dates[0] if dates else '',
                'Последняя дата': dates[-1] if dates else ''
            }
            
            chains.append(chain_info)
            total_reissues += len(certificates) - 1
    
    stats = {
        'total_chains': len(chains),
        'total_reissues': total_reissues,
        'max_chain_length': max([c['Количество сертификатов'] for c in chains]) if chains else 0,
        'avg_chain_length': sum([c['Количество сертификатов'] for c in chains]) / len(chains) if chains else 0
    }
    
    return chains, stats

def save_to_excel(data: List[Dict[str, Any]], file_path: str):
    """Сохраняет данные в Excel файл"""
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Анализ перевыпусков"
    
    if data:
        headers = list(data[0].keys())
        for col_idx, header in enumerate(headers, 1):
            sheet.cell(row=1, column=col_idx, value=header)
        
        for row_idx, row_data in enumerate(data, 2):
            for col_idx, header in enumerate(headers, 1):
                value = row_data.get(header, '')
                sheet.cell(row=row_idx, column=col_idx, value=value)
    
    wb.save(file_path)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'Файл не загружен'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'error': 'Файл не выбран'}), 400
        
        filename = file.filename.lower()
        if not (filename.endswith('.csv') or filename.endswith('.xlsx') or filename.endswith('.xls')):
            return jsonify({'error': 'Поддерживаются только CSV и Excel файлы'}), 400
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        file_extension = '.xlsx' if filename.endswith(('.xlsx', '.xls')) else '.csv'
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], f'upload_{timestamp}{file_extension}')
        file.save(filepath)
        
        if file_extension == '.csv':
            rows, headers = read_csv_file(filepath)
        else:
            rows, headers = read_excel_file(filepath)
        
        results, stats = analyze_certificate_chains(rows)
        
        result_filename = f'results_{timestamp}.xlsx'
        result_path = os.path.join(app.config['RESULTS_FOLDER'], result_filename)
        save_to_excel(results, result_path)
        
        try:
            os.remove(filepath)
        except:
            pass
        
        return jsonify({
            'success': True,
            'stats': stats,
            'download_url': f'/download/{result_filename}',
            'result_count': len(results)
        })
        
    except Exception as e:
        return jsonify({'error': f'Ошибка обработки: {str(e)}'}), 500

@app.route('/download/<filename>')
def download_file(filename):
    try:
        return send_file(
            os.path.join(app.config['RESULTS_FOLDER'], filename),
            as_attachment=True,
            download_name=f'certificate_chains_{datetime.now().strftime("%Y%m%d")}.xlsx'
        )
    except FileNotFoundError:
        return jsonify({'error': 'Файл не найден'}), 404

@app.errorhandler(413)
def too_large(e):
    return jsonify({'error': 'Файл слишком большой. Максимальный размер: 10MB'}), 413

if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5000)