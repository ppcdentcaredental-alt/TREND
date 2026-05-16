import os
import openpyxl
from flask import Flask, render_template, request, jsonify, send_file
import io
import xlsxwriter
from werkzeug.utils import secure_filename
import traceback
from datetime import datetime, timedelta

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

DEPARTMENTS_ORDER = [
    "REGISTRATION", "MODEL PREPARATION", "WAX WORK", "CAD MLS", "CAD MF",
    "CASTING", "PPS", "CAD CIO", "3D-PRINTING (Job Cards)", "AI CAD",
    "CAD EMAX", "CAM MILLING", "LASERING", "CAD CUTBACK",
    "FRAME CUTTING & DIPPING", "SINTERING", "FRAME GRINDING", "METAL",
    "OPAQUE", "CERAMIC LAYERING", "CONTOURING", "GLAZING",
    "FINAL CHECKING", "TEMPORARY"
]

def parse_trend_data(file_path):
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    sheet_name = 'C&B Base' if 'C&B Base' in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]
    
    rows = list(ws.iter_rows(values_only=True))
    if not rows: return {}
    
    headers = [str(h).upper().strip() for h in rows[0]]
    data_rows = rows[1:]
    
    col_idx = {h: i for i, h in enumerate(headers)}
    
    # Required columns
    for col in ['DATE', 'DEPARTMENT', 'TARGET', 'ACHIEVED']:
        if col not in col_idx:
            raise ValueError(f"Missing column: {col}")
            
    parsed_data = []
    available_dates = set()
    
    for row in data_rows:
        if not row: continue
        dept = row[col_idx['DEPARTMENT']]
        dt = row[col_idx['DATE']]
        if dept is None or dt is None: continue
        
        if isinstance(dt, str):
            try: dt = datetime.strptime(dt, '%Y-%m-%d %H:%M:%S')
            except: 
                try: dt = datetime.strptime(dt, '%d-%m-%Y')
                except: continue
        
        if not isinstance(dt, datetime): continue
        dt = dt.replace(hour=0, minute=0, second=0, microsecond=0)
        
        shift = row[col_idx.get('SHIFT', -1)] if 'SHIFT' in col_idx else 'Total'
        if shift is None: shift = 'Total'
        
        target = float(row[col_idx['TARGET']] or 0)
        achieved = float(row[col_idx['ACHIEVED']] or 0)
        
        parsed_data.append({
            'date': dt,
            'department': str(dept).strip().upper(),
            'shift': str(shift).strip().upper(),
            'target': target,
            'achieved': achieved
        })
        available_dates.add(dt)
        
    # Find last 3 weeks with data
    sorted_dates = sorted(list(available_dates), reverse=True)
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    
    target_dates = []
    for i in range(1, 13): # Look back 12 weeks
        check_date = today - timedelta(days=7 * i)
        # Find closest date in sorted_dates if not exact? No, original logic used exact match
        if check_date in available_dates:
            # Check if there is data
            if any(r['date'] == check_date and r['achieved'] > 0 for r in parsed_data):
                target_dates.append(check_date)
        if len(target_dates) == 3: break
        
    if len(target_dates) < 3:
        # Fallback to last 3 available dates if week-back fails
        target_dates = sorted_dates[:3]
        while len(target_dates) < 3:
            target_dates.append(today) # Should not happen with real data
            
    # Group by shift
    shifts = sorted(list(set(r['shift'] for r in parsed_data)))
    results = {}
    
    for shift in shifts:
        shift_rows = [r for r in parsed_data if r['shift'] == shift and r['date'] in target_dates]
        
        # Group by Dept and Date
        dept_date_map = {}
        for r in shift_rows:
            key = (r['department'], r['date'])
            if key not in dept_date_map:
                dept_date_map[key] = {'target': 0, 'achieved': 0}
            dept_date_map[key]['target'] += r['target']
            dept_date_map[key]['achieved'] += r['achieved']
            
        shift_results = []
        all_depts = sorted(list(set(r['department'] for r in shift_rows)))
        
        for dept in all_depts:
            # Check if dept is in order
            is_valid = any(o.upper() in dept.upper() for o in DEPARTMENTS_ORDER)
            if not is_valid: continue
            
            trends = []
            for t_date in target_dates:
                val = dept_date_map.get((dept, t_date), {'target': 0, 'achieved': 0})
                trends.append({
                    'date': t_date.strftime('%d-%m-%Y'),
                    'target': val['target'],
                    'achieved': val['achieved']
                })
            
            avg_target = sum(t['target'] for t in trends) / 3
            avg_achieved = sum(t['achieved'] for t in trends) / 3
            
            shift_results.append({
                'department': dept,
                'trends': trends,
                'avg_target': avg_target,
                'avg_achieved': avg_achieved
            })
            
        # Sort by DEPARTMENTS_ORDER
        def sort_key(item):
            d_name = item['department'].upper()
            for i, o in enumerate(DEPARTMENTS_ORDER):
                if o.upper() in d_name: return i
            return len(DEPARTMENTS_ORDER)
        
        shift_results.sort(key=sort_key)
        results[shift] = shift_results
        
    wb.close()
    return results

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files: return jsonify({'error': 'No file part'}), 400
    file = request.files['file']
    if file.filename == '': return jsonify({'error': 'No selected file'}), 400
    if file:
        filename = secure_filename(file.filename)
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(file_path)
        try:
            data = parse_trend_data(file_path)
            return jsonify({'success': True, 'data': data})
        except Exception as e:
            traceback.print_exc()
            return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/export', methods=['POST'])
def export_excel():
    try:
        req_data = request.json
        data = req_data.get('data')
        shift_name = req_data.get('shift', 'Unknown')
        if not data: return jsonify({'error': 'No data provided'}), 400
        
        output = io.BytesIO()
        workbook = xlsxwriter.Workbook(output)
        worksheet = workbook.add_worksheet(f'Shift {shift_name}')
        
        # Formats
        header_fmt = workbook.add_format({
            'bold': True, 'bg_color': '#2d3e33', 'font_color': 'white',
            'border': 1, 'align': 'center', 'valign': 'vcenter'
        })
        avg_header_fmt = workbook.add_format({
            'bold': True, 'bg_color': '#0096c7', 'font_color': 'white',
            'border': 1, 'align': 'center', 'valign': 'vcenter'
        })
        cell_fmt = workbook.add_format({'border': 1, 'align': 'center'})
        dept_fmt = workbook.add_format({'border': 1, 'align': 'left', 'bold': True})
        
        # Headers
        headers = ['Department']
        trends = data[0]['trends']
        for t in trends:
            headers.append(f"{t['date']} (T)")
            headers.append(f"{t['date']} (A)")
        headers.extend(['Avg Target', 'Avg Achieved'])
        
        for col, h in enumerate(headers):
            fmt = avg_header_fmt if 'Avg' in h else header_fmt
            worksheet.write(0, col, h, fmt)
            
        # Data
        for row_idx, item in enumerate(data, 1):
            worksheet.write(row_idx, 0, item['department'], dept_fmt)
            col = 1
            for t in item['trends']:
                worksheet.write(row_idx, col, t['target'], cell_fmt)
                worksheet.write(row_idx, col+1, t['achieved'], cell_fmt)
                col += 2
            worksheet.write(row_idx, col, round(item['avg_target']), cell_fmt)
            worksheet.write(row_idx, col+1, round(item['avg_achieved']), cell_fmt)
            
        worksheet.set_column(0, 0, 35)
        worksheet.set_column(1, len(headers)-1, 15)
        
        workbook.close()
        output.seek(0)
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'Trend_Report_Shift_{shift_name}_{datetime.now().strftime("%d-%m-%Y")}.xlsx'
        )
    except Exception as e:
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=False, host='0.0.0.0', port=5007)
