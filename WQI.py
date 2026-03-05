from flask import Flask, render_template, jsonify, request, send_file
import pandas as pd
import os
import json
import urllib.request
import urllib.error
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io

app = Flask(__name__)
UPLOAD_FOLDER = 'uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

WHO_STANDARDS = {
    'pH':        (6.5,   7.5,   8.5),
    'TDS':       (0,     250,   500),
    'EC':        (0,     750,   1500),
    'Turbidity': (0,     0.5,   1),
    'Turb':      (0,     0.5,   1),
    'Temp':      (0,     20,    25),
    'Alkalinity':(0,     120,   200),
    'Alk':       (0,     120,   200),
    'Ca':        (0,     75,    200),
    'Mg':        (0,     30,    50),
    'Na':        (0,     100,   200),
    'K':         (0,     6,     12),
    'Cl':        (0,     125,   250),
    'SO4':       (0,     125,   250),
    'HCO3':      (0,     250,   500),
    'CO3':       (0,     0,     0),
    'NO3':       (0,     25,    50),
    'Fe':        (0,     0.15,  0.3),
    'Mn':        (0,     0.05,  0.1),
    'Pb':        (0,     0.005, 0.01),
    'Cd':        (0,     0.002, 0.003),
    'Cu':        (0,     1,     2),
    'Zn':        (0,     3,     5),
    'Cr':        (0,     0.025, 0.05),
    'As':        (0,     0.005, 0.01),
    'B':         (0,     1.2,   2.4),
    'F':         (0,     0.75,  1.5),
}

def classify(val, mn, mid, mx):
    if mx == 0 and mid == 0:
        return 'No Standard', 'unknown'
    if mn > 0 and val < mn:
        return 'Exceeds Limit', 'bad'
    if val > mx:
        return 'Exceeds Limit', 'bad'
    elif val > mid:
        return 'Above Average', 'warn'
    else:
        return 'Within Limit', 'ok'

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/upload_excel', methods=['POST'])
def upload_excel():
    file = request.files.get('file')
    if not file:
        return jsonify({'success': False, 'message': 'لم يتم إرسال ملف'})
    filepath = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(filepath)
    try:
        df = pd.read_excel(filepath)
        df.columns = [str(c).strip() for c in df.columns]
        sample_col = None
        for col in df.columns:
            if col.lower() in ['sample', 'عينة', 'sample no', 'sample_no', 'no', 'رقم', 'id', 'رقم العينة']:
                sample_col = col
                break
        if sample_col is None:
            sample_col = df.columns[0]
        param_cols = [c for c in df.columns if c != sample_col]
        results = []
        summary = {}
        for _, row in df.iterrows():
            sample_id = str(row[sample_col])
            sample_results = {'sample': sample_id, 'params': []}
            for param in param_cols:
                raw_val = row.get(param)
                if pd.isna(raw_val):
                    continue
                try:
                    val = float(raw_val)
                except:
                    continue
                std = WHO_STANDARDS.get(param)
                if std is None:
                    for key in WHO_STANDARDS:
                        if key.lower() == param.lower():
                            std = WHO_STANDARDS[key]
                            break
                if std:
                    mn, mid, mx = std
                    label, status = classify(val, mn, mid, mx)
                else:
                    label, status = 'No Standard', 'unknown'
                sample_results['params'].append({
                    'param': param, 'value': val,
                    'label': label, 'status': status
                })
                if param not in summary:
                    summary[param] = {'ok': 0, 'warn': 0, 'bad': 0, 'unknown': 0, 'total': 0}
                summary[param][status] += 1
                summary[param]['total'] += 1
            results.append(sample_results)
        return jsonify({
            'success': True,
            'message': f'تم استيراد {len(results)} عينة بنجاح!',
            'results': results, 'summary': summary, 'params': param_cols
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ: {str(e)}'})

@app.route('/export_excel', methods=['POST'])
def export_excel():
    data = request.json
    results = data.get('results', [])
    params = data.get('params', [])
    summary = data.get('summary', {})

    wb = Workbook()

    # ===== ورقة 1: نتائج التحليل =====
    ws1 = wb.active
    ws1.title = "Analysis Results"

    # الألوان
    header_fill  = PatternFill("solid", fgColor="1A237E")  # أزرق غامق
    ok_fill      = PatternFill("solid", fgColor="E8F5E9")  # أخضر فاتح
    warn_fill    = PatternFill("solid", fgColor="FFF8E1")  # أصفر فاتح
    bad_fill     = PatternFill("solid", fgColor="FFEBEE")  # أحمر فاتح
    unknown_fill = PatternFill("solid", fgColor="F5F5F5")  # رمادي
    sample_fill  = PatternFill("solid", fgColor="E8EAF6")  # بنفسجي فاتح

    header_font  = Font(bold=True, color="FFFFFF", size=11)
    sample_font  = Font(bold=True, color="1A237E", size=11)
    ok_font      = Font(bold=True, color="2E7D32")
    warn_font    = Font(bold=True, color="F57F17")
    bad_font     = Font(bold=True, color="C62828")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border  = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )

    # رأس الجدول
    headers = ['Sample'] + params
    for col_idx, h in enumerate(headers, 1):
        cell = ws1.cell(row=1, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align
        cell.border = thin_border
        ws1.column_dimensions[get_column_letter(col_idx)].width = max(12, len(str(h)) + 4)

    # صفوف البيانات
    for row_idx, s in enumerate(results, 2):
        # عمود العينة
        cell = ws1.cell(row=row_idx, column=1, value=s['sample'])
        cell.fill = sample_fill
        cell.font = sample_font
        cell.alignment = center_align
        cell.border = thin_border

        pmap = {p['param']: p for p in s['params']}
        for col_idx, param in enumerate(params, 2):
            info = pmap.get(param)
            cell = ws1.cell(row=row_idx, column=col_idx)
            cell.alignment = center_align
            cell.border = thin_border
            if info:
                cell.value = f"{info['value']:.3f}\n({info['label']})"
                if info['status'] == 'ok':
                    cell.fill = ok_fill
                    cell.font = ok_font
                elif info['status'] == 'warn':
                    cell.fill = warn_fill
                    cell.font = warn_font
                elif info['status'] == 'bad':
                    cell.fill = bad_fill
                    cell.font = bad_font
                else:
                    cell.fill = unknown_fill
            else:
                cell.value = '-'
                cell.fill = unknown_fill

        ws1.row_dimensions[row_idx].height = 35

    ws1.freeze_panes = 'B2'

    # ===== ورقة 2: الملخص الإحصائي =====
    ws2 = wb.create_sheet("Statistical Summary")

    sum_headers = ['Parameter', 'Total Samples', 'Within Limit', 'Within %',
                   'Above Average', 'Above %', 'Exceeds Limit', 'Exceeds %']
    sum_fills = ['1A237E','1A237E','2E7D32','2E7D32','F57F17','F57F17','C62828','C62828']

    for col_idx, (h, fc) in enumerate(zip(sum_headers, sum_fills), 1):
        cell = ws2.cell(row=1, column=col_idx, value=h)
        cell.fill = PatternFill("solid", fgColor=fc)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.alignment = center_align
        cell.border = thin_border
        ws2.column_dimensions[get_column_letter(col_idx)].width = 16

    for row_idx, (param, s) in enumerate(summary.items(), 2):
        total = s.get('total', 1)
        ok = s.get('ok', 0)
        warn = s.get('warn', 0)
        bad = s.get('bad', 0)

        vals = [param, total, ok, f"{ok/total*100:.1f}%",
                warn, f"{warn/total*100:.1f}%", bad, f"{bad/total*100:.1f}%"]
        fills = [None, None, 'E8F5E9','E8F5E9','FFF8E1','FFF8E1','FFEBEE','FFEBEE']
        fonts_color = [None, None, '2E7D32','2E7D32','F57F17','F57F17','C62828','C62828']

        for col_idx, (v, f, fc) in enumerate(zip(vals, fills, fonts_color), 1):
            cell = ws2.cell(row=row_idx, column=col_idx, value=v)
            cell.alignment = center_align
            cell.border = thin_border
            if f:
                cell.fill = PatternFill("solid", fgColor=f)
            if fc:
                cell.font = Font(bold=True, color=fc)

        # لون الصف الأول
        ws2.cell(row=row_idx, column=1).font = Font(bold=True, color="1A237E")

    # ===== ورقة 3: مفتاح الألوان =====
    ws3 = wb.create_sheet("Legend")
    legend = [
        ("Color Legend / مفتاح الألوان", "1A237E", "FFFFFF"),
        ("", "", ""),
        ("Within Limit / ضمن الحد", "E8F5E9", "2E7D32"),
        ("Above Average / فوق المتوسط", "FFF8E1", "F57F17"),
        ("Exceeds Limit / تجاوز الحد", "FFEBEE", "C62828"),
        ("No Standard / لا يوجد معيار", "F5F5F5", "757575"),
    ]
    for row_idx, (text, bg, fg) in enumerate(legend, 1):
        cell = ws3.cell(row=row_idx, column=1, value=text)
        if bg:
            cell.fill = PatternFill("solid", fgColor=bg)
        cell.font = Font(bold=True, color=fg if fg else "000000", size=12)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws3.row_dimensions[row_idx].height = 25
    ws3.column_dimensions['A'].width = 40

    # حفظ الملف
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='WQI_Colored_Results.xlsx'
    )

@app.route('/ai_analyze', methods=['POST'])
def ai_analyze():
    data = request.json
    summary = data.get('summary', {})
    total_samples = data.get('total_samples', 0)
    api_key = data.get('api_key', '').strip()
    if not api_key:
        return jsonify({'success': False, 'message': 'الرجاء إدخال Gemini API Key'})
    lines = []
    for param, s in summary.items():
        total = s.get('total', 1)
        vals = s.get('values', [])
        avg = sum(vals)/len(vals) if vals else 0
        lines.append(f"{param}: avg={avg:.2f}, within_limit={s['ok']}/{total}, above_average={s.get('warn',0)}/{total}, exceeds_limit={s['bad']}/{total}")
    summary_text = "\n".join(lines)
    prompt = f"""You are an expert hydrogeologist. Analyze the following water quality dataset and write a bilingual scientific report in both Arabic and English.
Dataset: Total Samples: {total_samples}
{summary_text}

Format:
# تقرير جودة المياه / Water Quality Report
## 1. التقييم العام / Overall Assessment
## 2. المؤشرات الحرجة / Critical Parameters  
## 3. الصلاحية للشرب / Drinking Water Suitability
## 4. التوصيات / Recommendations
## 5. المصادر العلمية / Scientific References
1. WHO (2022). Guidelines for Drinking-water Quality. 4th Ed.
[4 more real references]"""
    try:
        url = f'https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={api_key}'
        payload = json.dumps({
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {"maxOutputTokens": 3000, "temperature": 0.3}
        }).encode('utf-8')
        req = urllib.request.Request(url, data=payload, headers={'Content-Type': 'application/json'})
        with urllib.request.urlopen(req, timeout=60) as resp:
            result = json.loads(resp.read().decode('utf-8'))
            text = result['candidates'][0]['content']['parts'][0]['text']
            return jsonify({'success': True, 'report': text})
    except urllib.error.HTTPError as e:
        err = e.read().decode()
        return jsonify({'success': False, 'message': f'خطأ: {e.code} - {err[:200]}'})
    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ: {str(e)}'})



# ===== معايير FAO لمياه الري =====
FAO_STANDARDS = {
    'pH':        (6.0, 7.0, 8.5),
    'TDS':       (0,   1000, 2000),
    'EC':        (0,   1500, 3000),
    'Turbidity': (0,   25,   50),
    'Temp':      (0,   20,   30),
    'Ca':        (0,   10,   20),
    'Mg':        (0,   5,    10),
    'Na':        (0,   5,    10),
    'K':         (0,   1,    2),
    'k':         (0,   1,    2),
    'Cl':        (0,   5,    10),
    'SO4':       (0,   5,    10),
    'HCO3':      (0,   4,    8.5),
    'Hco3':      (0,   4,    8.5),
    'CO3':       (0,   0,    0),
    'Co3':       (0,   0,    0),
    'NO3':       (0,   5,    10),
    'Fe':        (0,   2.5,  5),
    'Mn':        (0,   0.1,  0.2),
    'B':         (0,   1,    2),
    'Cd':        (0,   0.005,0.01),
    'Pb':        (0,   2.5,  5),
    'Cu':        (0,   0.1,  0.2),
    'Zn':        (0,   1,    2),
    'Cr':        (0,   0.05, 0.1),
    'As':        (0,   0.05, 0.1),
    'F':         (0,   1,    2),
    'T.D.S':     (0,   1000, 2000),
}


# ===== معايير WHO لحساب WQI =====
WHO_WQI_STANDARDS = {
    'pH':        {'Si': 8.5,   'Vo': 7.0},
    'TDS':       {'Si': 500,   'Vo': 0},
    'T.D.S':     {'Si': 500,   'Vo': 0},
    'EC':        {'Si': 1500,  'Vo': 0},
    'Turbidity': {'Si': 1,     'Vo': 0},
    'Turb':      {'Si': 1,     'Vo': 0},
    'Temp':      {'Si': 25,    'Vo': 0},
    'Alkalinity':{'Si': 200,   'Vo': 0},
    'Alk':       {'Si': 200,   'Vo': 0},
    'Hco3':      {'Si': 500,   'Vo': 0},
    'HCO3':      {'Si': 500,   'Vo': 0},
    'Ca':        {'Si': 200,   'Vo': 0},
    'Mg':        {'Si': 50,    'Vo': 0},
    'Na':        {'Si': 200,   'Vo': 0},
    'K':         {'Si': 12,    'Vo': 0},
    'k':         {'Si': 12,    'Vo': 0},
    'Cl':        {'Si': 250,   'Vo': 0},
    'SO4':       {'Si': 250,   'Vo': 0},
    'Co3':       {'Si': 0,     'Vo': 0},
    'CO3':       {'Si': 0,     'Vo': 0},
    'NO3':       {'Si': 50,    'Vo': 0},
    'Fe':        {'Si': 0.3,   'Vo': 0},
    'Mn':        {'Si': 0.1,   'Vo': 0},
    'Pb':        {'Si': 0.01,  'Vo': 0},
    'Cd':        {'Si': 0.003, 'Vo': 0},
    'Cu':        {'Si': 2,     'Vo': 0},
    'Zn':        {'Si': 5,     'Vo': 0},
    'Cr':        {'Si': 0.05,  'Vo': 0},
    'As':        {'Si': 0.01,  'Vo': 0},
    'B':         {'Si': 2.4,   'Vo': 0},
    'F':         {'Si': 1.5,   'Vo': 0},
}

def classify_wqi(wqi):
    if wqi <= 25:  return 'Excellent', '#2e7d32'
    if wqi <= 50:  return 'Good', '#f9a825'
    if wqi <= 75:  return 'Poor', '#e65100'
    if wqi <= 100: return 'Very Poor', '#c62828'
    return 'Unsuitable', '#212121'

# ===== CCME WQI =====
CCME_GUIDELINES = {
    'pH':        {'min': 6.5, 'max': 8.5},
    'TDS':       {'max': 500},
    'EC':        {'max': 1500},
    'Turbidity': {'max': 1},
    'Turb':      {'max': 1},
    'Ca':        {'max': 200},
    'Mg':        {'max': 50},
    'Na':        {'max': 200},
    'K':         {'max': 12},
    'k':         {'max': 12},
    'Cl':        {'max': 250},
    'SO4':       {'max': 250},
    'HCO3':      {'max': 500},
    'Hco3':      {'max': 500},
    'NO3':       {'max': 50},
    'Fe':        {'max': 0.3},
    'Mn':        {'max': 0.1},
    'Pb':        {'max': 0.01},
    'Cd':        {'max': 0.003},
    'Cu':        {'max': 2},
    'Zn':        {'max': 5},
    'Cr':        {'max': 0.05},
    'As':        {'max': 0.01},
    'B':         {'max': 2.4},
    'F':         {'max': 1.5},
    'Alkalinity':{'max': 200},
    'Alk':       {'max': 200},
}

def calc_ccme_for_sample(data):
    """
    data: list of dicts {'param': p, 'Vi': value, 'guideline': g, 'has_min': bool, 'guideline_min': gmin}
    Returns: ccme_wqi, ccme_class, ccme_color, details
    """
    import math
    n_vars = len(data)
    if n_vars == 0:
        return 0, 'Poor', '#212121', []
    
    failed_vars = set()
    n_failed_tests = 0
    nse = 0.0
    details = []
    
    for d in data:
        Vi = d['Vi']
        gl = d['guideline']
        has_min = d.get('has_min', False)
        gl_min = d.get('guideline_min', 6.5)
        param = d['param']
        
        failed = False
        exc = 0.0
        
        if has_min:
            # pH range check
            if Vi < gl_min:
                failed = True
                exc = (gl_min - Vi) / gl_min if gl_min > 0 else 0
            elif Vi > gl:
                failed = True
                exc = (Vi - gl) / gl if gl > 0 else 0
        else:
            if gl > 0 and Vi > gl:
                failed = True
                exc = (Vi - gl) / gl
        
        if failed:
            failed_vars.add(param)
            n_failed_tests += 1
            nse += exc * 100  # percentage exceedance
        
        details.append({
            'param': param,
            'Vi': round(Vi, 3),
            'guideline': gl,
            'failed': failed,
            'exceedance_pct': round(exc * 100, 2)
        })
    
    n_total_tests = n_vars
    F1 = (len(failed_vars) / n_vars) * 100
    F2 = (n_failed_tests / n_total_tests) * 100
    F3 = (nse / (nse + 1)) * 100 if nse > 0 else 0
    
    ccme = 100 - (math.sqrt(F1**2 + F2**2 + F3**2) / 1.732)
    ccme = max(0, min(100, round(ccme, 2)))
    
    if ccme >= 95:   return ccme, 'Excellent', '#2e7d32', details
    elif ccme >= 80: return ccme, 'Good', '#558b2f', details
    elif ccme >= 60: return ccme, 'Fair', '#f9a825', details
    elif ccme >= 45: return ccme, 'Marginal', '#e65100', details
    else:            return ccme, 'Poor', '#c62828', details

def classify_ccme(wqi):
    if wqi >= 95: return 'Excellent', '#2e7d32'
    if wqi >= 80: return 'Good', '#558b2f'
    if wqi >= 60: return 'Fair', '#f9a825'
    if wqi >= 45: return 'Marginal', '#e65100'
    return 'Poor', '#c62828'

# ===== NSF WQI =====
NSF_WEIGHTS = {
    'DO':   0.17,
    'FC':   0.16,
    'pH':   0.11,
    'BOD':  0.11,
    'NO3':  0.10,
    'PO4':  0.10,
    'Temp': 0.10,
    'Turbidity': 0.08,
    'TDS':  0.07,
}
# Aliases
NSF_ALIASES = {
    'Turb': 'Turbidity',
    'T': 'Temp',
    'Nitrate': 'NO3',
    'Phosphate': 'PO4',
    'Fecal': 'FC',
    'FecalColiform': 'FC',
    'DO': 'DO',
    'BOD5': 'BOD',
    'BOD_5': 'BOD',
}

# Piecewise linear Q-value curves: list of (x, Q) sorted by x
NSF_Q_CURVES = {
    'DO':   [(0,2),(1,10),(2,20),(4,45),(6,70),(8,87),(9,95),(10,98),(12,100)],
    'FC':   [(0,100),(1,98),(10,82),(100,52),(1000,24),(10000,5),(100000,2)],
    'pH':   [(2,2),(4,10),(5,30),(6,50),(6.5,72),(7,90),(7.5,100),(8,90),(8.5,72),(9,40),(10,20),(12,2)],
    'BOD':  [(0,100),(1,92),(3,72),(5,55),(10,32),(20,15),(30,7)],
    'NO3':  [(0,97),(5,90),(10,82),(25,65),(50,44),(100,20)],
    'PO4':  [(0,100),(0.5,80),(1,65),(2,47),(5,27),(10,12)],
    'Temp': [(0,60),(5,70),(10,83),(15,95),(17,100),(20,92),(25,77),(30,55),(35,35)],
    'Turbidity': [(0,100),(0.5,98),(1,95),(2,90),(5,80),(10,65),(20,47),(50,22),(100,10)],
    'TDS':  [(0,80),(100,78),(250,74),(500,63),(1000,44),(1500,28),(2000,20)],
}

def nsf_q_value(param, value):
    """Interpolate Q-value from NSF curve"""
    curve = NSF_Q_CURVES.get(param)
    if not curve:
        return None
    if value <= curve[0][0]:
        return curve[0][1]
    if value >= curve[-1][0]:
        return curve[-1][1]
    for i in range(len(curve)-1):
        x1, q1 = curve[i]
        x2, q2 = curve[i+1]
        if x1 <= value <= x2:
            t = (value - x1) / (x2 - x1)
            return q1 + t * (q2 - q1)
    return None

def classify_nsf(wqi):
    if wqi >= 91: return 'Excellent', '#2e7d32'
    if wqi >= 71: return 'Good', '#558b2f'
    if wqi >= 51: return 'Medium', '#f9a825'
    if wqi >= 26: return 'Bad', '#e65100'
    return 'Very Bad', '#c62828'

@app.route('/calc_wqi_excel', methods=['POST'])
def calc_wqi_excel():
    file = request.files.get('file')
    if not file:
        return jsonify({'success': False, 'message': 'لم يتم إرسال ملف'})
    filepath = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(filepath)
    try:
        df = pd.read_excel(filepath)
        df.columns = [str(c).strip() for c in df.columns]

        # تحديد عمود رقم العينة
        sample_col = df.columns[0]
        param_cols = [c for c in df.columns if c != sample_col]

        # فلترة الأعمدة التي لها معايير WHO فقط
        valid_params = []
        for p in param_cols:
            std = WHO_WQI_STANDARDS.get(p)
            if std and std['Si'] > 0:
                valid_params.append(p)

        if not valid_params:
            return jsonify({'success': False, 'message': 'لا توجد مؤشرات معتمدة WHO في الملف'})

        results = []
        for _, row in df.iterrows():
            sample_id = str(row[sample_col])
            data = []
            for p in valid_params:
                val = row.get(p)
                if pd.isna(val): continue
                try:
                    if isinstance(val, str):
                        val = val.replace(',', '.').strip()
                    Vi = float(val)
                except: continue
                std = WHO_WQI_STANDARDS[p]
                Si = std['Si']
                Vo = std['Vo']
                qi = max(0, ((Vi - Vo) / (Si - Vo)) * 100)
                data.append({'param': p, 'Vi': round(Vi, 3), 'Si': Si, 'qi': round(qi, 2)})

            if not data:
                continue

            # ===== Brown WQI =====
            sum_wi = sum(1/d['Si'] for d in data)
            for d in data:
                d['wi'] = round(1/d['Si'], 6)
                d['Wi'] = round(d['wi'] / sum_wi, 4)
            brown_wqi = round(sum(d['Wi'] * d['qi'] for d in data), 2)
            brown_class, brown_color = classify_wqi(brown_wqi)

            # ===== Entropy WQI =====
            sum_q = sum(d['qi'] if d['qi'] > 0 else 0.0001 for d in data)
            import math
            n = len(data)
            K = 1 / math.log(n) if n > 1 else 1
            sum_1_Ej = 0
            for d in data:
                qi_safe = d['qi'] if d['qi'] > 0 else 0.0001
                Pij = qi_safe / sum_q
                Ej = -K * Pij * math.log(Pij)
                d['Pij'] = round(Pij, 4)
                d['Ej'] = round(Ej, 4)
                sum_1_Ej += (1 - Ej)
            for d in data:
                d['Wj'] = round((1 - d['Ej']) / sum_1_Ej, 4)
            entropy_wqi = round(sum(d['Wj'] * d['qi'] for d in data), 2)
            entropy_class, entropy_color = classify_wqi(entropy_wqi)

            # ===== CCME WQI =====
            ccme_data = []
            for p in valid_params:
                val_raw = row.get(p)
                if pd.isna(val_raw): continue
                try:
                    val_f = float(val_raw)
                except: continue
                gl_info = CCME_GUIDELINES.get(p)
                if not gl_info:
                    for k in CCME_GUIDELINES:
                        if k.lower() == p.lower():
                            gl_info = CCME_GUIDELINES[k]
                            break
                if gl_info:
                    gl_max = gl_info.get('max', 0)
                    has_min = 'min' in gl_info
                    gl_min = gl_info.get('min', 0)
                    ccme_data.append({'param': p, 'Vi': val_f, 'guideline': gl_max,
                                      'has_min': has_min, 'guideline_min': gl_min})

            ccme_wqi_val, ccme_class, ccme_color, ccme_details = (0, 'Poor', '#c62828', [])
            if ccme_data:
                ccme_wqi_val, ccme_class, ccme_color, ccme_details = calc_ccme_for_sample(ccme_data)

            # ===== NSF WQI =====
            nsf_params_used = []
            nsf_total_w = 0.0
            nsf_wqi_val = 0.0
            for col in [c for c in df.columns if c != sample_col]:
                nsf_param = None
                if col in NSF_WEIGHTS:
                    nsf_param = col
                elif col in NSF_ALIASES:
                    nsf_param = NSF_ALIASES[col]
                else:
                    for k in NSF_WEIGHTS:
                        if k.lower() == col.lower():
                            nsf_param = k
                            break
                    if not nsf_param:
                        for k, v in NSF_ALIASES.items():
                            if k.lower() == col.lower():
                                nsf_param = v
                                break
                if nsf_param and nsf_param in NSF_WEIGHTS:
                    val_raw = row.get(col)
                    if pd.isna(val_raw): continue
                    try:
                        val_f = float(val_raw)
                    except: continue
                    q = nsf_q_value(nsf_param, val_f)
                    if q is not None:
                        w = NSF_WEIGHTS[nsf_param]
                        nsf_wqi_val += w * q
                        nsf_total_w += w
                        nsf_params_used.append({'param': nsf_param, 'Vi': round(val_f, 3),
                                                'Q': round(q, 2), 'W': w, 'WQ': round(w*q, 4)})

            if nsf_total_w > 0 and nsf_total_w < 0.99:
                nsf_wqi_val = nsf_wqi_val / nsf_total_w
            nsf_wqi_val = round(nsf_wqi_val, 2)
            nsf_class, nsf_color = classify_nsf(nsf_wqi_val) if nsf_total_w > 0 else ('N/A', '#888888')

            results.append({
                'sample': sample_id,
                'brown_wqi': brown_wqi,
                'brown_class': brown_class,
                'brown_color': brown_color,
                'entropy_wqi': entropy_wqi,
                'entropy_class': entropy_class,
                'entropy_color': entropy_color,
                'ccme_wqi': ccme_wqi_val,
                'ccme_class': ccme_class,
                'ccme_color': ccme_color,
                'ccme_details': ccme_details,
                'nsf_wqi': nsf_wqi_val if nsf_total_w > 0 else None,
                'nsf_class': nsf_class,
                'nsf_color': nsf_color,
                'nsf_params': nsf_params_used,
                'nsf_total_w': round(nsf_total_w, 4),
                'params': data,
                'n_params': len(data)
            })

        return jsonify({
            'success': True,
            'message': f'تم حساب WQI لـ {len(results)} عينة بنجاح!',
            'results': results,
            'valid_params': valid_params,
            'total': len(results)
        })

    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ: {str(e)}'})



@app.route('/export_wqi_excel', methods=['POST'])
def export_wqi_excel():
    data = request.json
    results = data.get('results', [])
    wqi_type = data.get('type', 'brown')
    
    wb = Workbook()
    ws = wb.active
    ws.title = "WQI Results"
    
    # ألوان
    header_fill  = PatternFill("solid", fgColor="1A237E")
    excellent_fill = PatternFill("solid", fgColor="E8F5E9")
    good_fill    = PatternFill("solid", fgColor="F1F8E9")
    poor_fill    = PatternFill("solid", fgColor="FFF8E1")
    vpoor_fill   = PatternFill("solid", fgColor="FFF3E0")
    unsuit_fill  = PatternFill("solid", fgColor="FFEBEE")
    
    excellent_font = Font(bold=True, color="2E7D32")
    good_font    = Font(bold=True, color="558B2F")
    poor_font    = Font(bold=True, color="F57F17")
    vpoor_font   = Font(bold=True, color="E65100")
    unsuit_font  = Font(bold=True, color="C62828")
    header_font  = Font(bold=True, color="FFFFFF", size=11)
    center = Alignment(horizontal="center", vertical="center")
    thin = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )
    
    # Map type to keys and labels
    type_config = {
        'brown':   {'wqi_key': 'brown_wqi',   'class_key': 'brown_class',   'label': 'Brown WQI',   'hdr': '1A237E'},
        'entropy': {'wqi_key': 'entropy_wqi', 'class_key': 'entropy_class', 'label': 'Entropy WQI', 'hdr': '00695C'},
        'ccme':    {'wqi_key': 'ccme_wqi',    'class_key': 'ccme_class',    'label': 'CCME WQI',    'hdr': '4A148C'},
        'nsf':     {'wqi_key': 'nsf_wqi',     'class_key': 'nsf_class',     'label': 'NSF WQI',     'hdr': 'BF360C'},
    }
    cfg = type_config.get(wqi_type, type_config['brown'])
    wqi_key = cfg['wqi_key']
    class_key = cfg['class_key']
    label = cfg['label']
    hdr_color = cfg['hdr']

    if wqi_type in ('brown', 'entropy'):
        class_map = {
            'Excellent': (excellent_fill, excellent_font, '🟢 Excellent / ممتاز'),
            'Good':      (good_fill, good_font, '🟡 Good / جيد'),
            'Poor':      (poor_fill, poor_font, '🟠 Poor / ضعيف'),
            'Very Poor': (vpoor_fill, vpoor_font, '🔴 Very Poor / ضعيف جداً'),
            'Unsuitable':(unsuit_fill, unsuit_font, '⚫ Unsuitable / غير صالح'),
        }
        all_classes = ['Excellent', 'Good', 'Poor', 'Very Poor', 'Unsuitable']
    elif wqi_type == 'ccme':
        fair_fill2 = PatternFill("solid", fgColor="FFF8E1")
        marginal_fill2 = PatternFill("solid", fgColor="FFF3E0")
        fair_font2 = Font(bold=True, color="F9A825")
        marginal_font2 = Font(bold=True, color="E65100")
        class_map = {
            'Excellent': (excellent_fill, excellent_font, '🟢 Excellent (95-100)'),
            'Good':      (good_fill, good_font, '🟡 Good (80-94)'),
            'Fair':      (fair_fill2, fair_font2, '🟠 Fair (60-79)'),
            'Marginal':  (marginal_fill2, marginal_font2, '🔴 Marginal (45-59)'),
            'Poor':      (unsuit_fill, unsuit_font, '⚫ Poor (0-44)'),
        }
        all_classes = ['Excellent', 'Good', 'Fair', 'Marginal', 'Poor']
    else:  # nsf
        medium_fill2 = PatternFill("solid", fgColor="FFF8E1")
        bad_fill2 = PatternFill("solid", fgColor="FFF3E0")
        medium_font2 = Font(bold=True, color="F9A825")
        bad_font2 = Font(bold=True, color="E65100")
        class_map = {
            'Excellent': (excellent_fill, excellent_font, '🟢 Excellent (91-100)'),
            'Good':      (good_fill, good_font, '🟡 Good (71-90)'),
            'Medium':    (medium_fill2, medium_font2, '🟠 Medium (51-70)'),
            'Bad':       (bad_fill2, bad_font2, '🔴 Bad (26-50)'),
            'Very Bad':  (unsuit_fill, unsuit_font, '⚫ Very Bad (0-25)'),
        }
        all_classes = ['Excellent', 'Good', 'Medium', 'Bad', 'Very Bad']

    header_fill = PatternFill("solid", fgColor=hdr_color)

    # رأس الجدول
    headers = ['#', 'Sample', label, 'Classification', 'N Parameters']
    col_widths = [6, 12, 14, 22, 16]
    for i, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = thin
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 25

    # إضافة عنوان في أعلى
    ws.insert_rows(1)
    title_cell = ws.cell(row=1, column=1, value=f"Hydrogeology WQI - {label} Results")
    title_cell.font = Font(bold=True, color=hdr_color, size=13)
    title_cell.alignment = center
    ws.merge_cells('A1:E1')
    ws.row_dimensions[1].height = 28

    for i, r in enumerate(results, 3):
        wqi_val = r.get(wqi_key) or 0
        cls = r.get(class_key, 'Poor')
        fill, font, cls_label = class_map.get(cls, (poor_fill, poor_font, cls))
        n_p = len(r.get('nsf_params', [])) if wqi_type == 'nsf' else r.get('n_params', '-')

        row_data = [i-2, r['sample'], wqi_val, cls_label, n_p]
        for j, val in enumerate(row_data, 1):
            cell = ws.cell(row=i, column=j, value=val)
            cell.fill = fill
            cell.font = font if j > 1 else Font(bold=True, color=hdr_color)
            cell.alignment = center
            cell.border = thin
        ws.row_dimensions[i].height = 20

    # ورقة إحصائيات
    ws2 = wb.create_sheet("Statistics")
    stats = {c: 0 for c in all_classes}
    total = len(results)
    wqi_values = [r.get(wqi_key) or 0 for r in results]
    for r in results:
        cls = r.get(class_key, '')
        if cls in stats: stats[cls] += 1

    ws2.cell(row=1, column=1, value=f"Statistics - {label}").font = Font(bold=True, color=hdr_color, size=12)
    ws2.merge_cells('A1:C1')

    stat_rows = [
        ("Total Samples", total),
        ("Average WQI", round(sum(wqi_values)/len(wqi_values), 2) if wqi_values else 0),
        ("Min WQI", min(wqi_values) if wqi_values else 0),
        ("Max WQI", max(wqi_values) if wqi_values else 0),
        ("", ""),
        ("Classification", "Count", "Percentage"),
    ]
    for cls in all_classes:
        cnt = stats.get(cls, 0)
        stat_rows.append((cls, cnt, f"{round(cnt/total*100,1) if total else 0}%"))

    fill_map2 = {c: class_map.get(c, (poor_fill,))[0] for c in all_classes}

    for ri, row_d in enumerate(stat_rows, 2):
        for ci, val in enumerate(row_d if isinstance(row_d, tuple) else (row_d,), 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            cell.alignment = center
            cell.border = thin
            if isinstance(row_d, tuple) and len(row_d) >= 3 and row_d[0] in fill_map2:
                cell.fill = fill_map2[row_d[0]]
        ws2.column_dimensions[get_column_letter(1)].width = 20
        ws2.column_dimensions[get_column_letter(2)].width = 14
        ws2.column_dimensions[get_column_letter(3)].width = 14

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    fname_map = {'brown': 'Brown', 'entropy': 'Entropy', 'ccme': 'CCME', 'nsf': 'NSF'}
    filename = f"{fname_map.get(wqi_type,'WQI')}_WQI_Results.xlsx"
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=filename)

@app.route('/export_conv_excel', methods=['POST'])
def export_conv_excel():
    data = request.json
    rows = data.get('rows', [])

    wb = Workbook()
    ws = wb.active
    ws.title = "mg/L to meq/L Converter"

    # Color mapping by type
    type_colors = {
        'كاتيون':  'E3F2FD',
        'أنيون':   'E8F5E9',
        'فيزيائي': 'FFF8E1',
        'عنصر ثقيل': 'FCE4EC'
    }
    hdr_fill = PatternFill("solid", fgColor="1A237E")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    center   = Alignment(horizontal="center", vertical="center")
    thin     = Border(left=Side(style='thin',color='DDDDDD'),right=Side(style='thin',color='DDDDDD'),
                      top=Side(style='thin',color='DDDDDD'),bottom=Side(style='thin',color='DDDDDD'))

    # Title
    ws.merge_cells('A1:F1')
    t = ws['A1']
    t.value = "Hydrogeology WQI — Unit Converter: mg/L → meq/L"
    t.font = Font(bold=True, color="1A237E", size=13)
    t.alignment = center
    ws.row_dimensions[1].height = 28

    # Headers
    for ci, h in enumerate(rows[0] if rows else [], 1):
        cell = ws.cell(row=2, column=ci, value=h)
        cell.fill = hdr_fill; cell.font = hdr_font
        cell.alignment = center; cell.border = thin
        ws.column_dimensions[get_column_letter(ci)].width = 18
    ws.row_dimensions[2].height = 22

    # Data rows
    for ri, row in enumerate(rows[1:], 3):
        type_val = row[3] if len(row) > 3 else ''
        bg = type_colors.get(type_val, 'FFFFFF')
        row_fill = PatternFill("solid", fgColor=bg)
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.fill = row_fill
            cell.alignment = center; cell.border = thin
            if ci == 6 and val:  # meq/L result column
                cell.font = Font(bold=True, color="2E7D32")
        ws.row_dimensions[ri].height = 20

    # Legend
    legend_row = len(rows) + 2
    ws.merge_cells(start_row=legend_row, start_column=1, end_row=legend_row, end_column=6)
    leg = ws.cell(row=legend_row, column=1,
        value="meq/L = mg/L ÷ EW  |  🔵 كاتيون  🟢 أنيون  🟡 فيزيائي  🔴 عنصر ثقيل")
    leg.fill = PatternFill("solid", fgColor="E8EAF6")
    leg.font = Font(italic=True, color="1A237E", size=10)
    leg.alignment = center

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name='UnitConverter_mgL_to_meqL.xlsx')


@app.route('/convert_to_meq', methods=['POST'])
def convert_to_meq():
    """Convert entire Excel file columns from mg/L to meq/L"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': 'لم يتم إرسال ملف'})
    file = request.files['file']

    # Equivalent weights
    EW = {
        'Ca':20.04,'Mg':12.15,'Na':22.99,'K':39.10,
        'HCO3':61.02,'CO3':30.00,'Cl':35.45,'SO4':48.03,
        'NO3':62.00,'F':19.00,'Alk':50.00,
        'Fe':27.92,'Mn':27.45,'Pb':103.60,'Cd':56.20,
        'Cu':31.77,'Zn':32.69,'Cr':17.33,'As':24.97
    }
    NO_CONV = {'pH','TDS','EC','Turb','Turbidity','Temp','B','Temperature','Hardness'}

    try:
        df = pd.read_excel(file)
        wb_out = Workbook()

        # Sheet 1: Original mg/L
        ws1 = wb_out.active
        ws1.title = "Original mg/L"
        hdr_fill1 = PatternFill("solid", fgColor="1A237E")
        hf = Font(bold=True, color="FFFFFF")
        center = Alignment(horizontal="center", vertical="center")

        for ci, col in enumerate(df.columns, 1):
            cell = ws1.cell(row=1, column=ci, value=str(col))
            cell.fill = hdr_fill1; cell.font = hf; cell.alignment = center
            ws1.column_dimensions[get_column_letter(ci)].width = 14
        for ri, row in df.iterrows():
            for ci, val in enumerate(row, 1):
                ws1.cell(row=ri+2, column=ci, value=val).alignment = center

        # Sheet 2: Converted meq/L
        ws2 = wb_out.create_sheet("Converted meq/L")
        hdr_fill2 = PatternFill("solid", fgColor="2E7D32")

        # Build header row with units
        headers_meq = []
        for col in df.columns:
            col_str = str(col)
            if col_str in EW:
                headers_meq.append(col_str + ' (meq/L)')
            elif col_str in NO_CONV:
                headers_meq.append(col_str)
            else:
                headers_meq.append(col_str)

        for ci, h in enumerate(headers_meq, 1):
            cell = ws2.cell(row=1, column=ci, value=h)
            cell.fill = hdr_fill2; cell.font = hf; cell.alignment = center
            ws2.column_dimensions[get_column_letter(ci)].width = 16

        ok_fill  = PatternFill("solid", fgColor="E8F5E9")
        num_font = Font(color="1B5E20", bold=True)

        for ri, row in df.iterrows():
            for ci, (col, val) in enumerate(zip(df.columns, row), 1):
                col_str = str(col)
                cell = ws2.cell(row=ri+2, column=ci)
                cell.alignment = center
                if col_str in EW:
                    try:
                        converted = float(val) / EW[col_str]
                        cell.value = round(converted, 4)
                        cell.fill = ok_fill
                        cell.font = num_font
                    except:
                        cell.value = val
                else:
                    cell.value = val

        # Sheet 3: Side-by-side comparison
        ws3 = wb_out.create_sheet("Comparison")
        ws3.cell(row=1, column=1, value="Parameter").font = Font(bold=True)
        ws3.cell(row=1, column=2, value="mg/L").font = Font(bold=True)
        ws3.cell(row=1, column=3, value="meq/L").font = Font(bold=True)
        ws3.cell(row=1, column=4, value="EW Used").font = Font(bold=True)

        r = 2
        for col in df.columns:
            col_str = str(col)
            if col_str in EW:
                ws3.cell(row=r, column=1, value=col_str)
                ws3.cell(row=r, column=4, value=EW[col_str])
                # Average of column
                try:
                    avg_mg = df[col].mean()
                    avg_meq = avg_mg / EW[col_str]
                    ws3.cell(row=r, column=2, value=round(avg_mg, 3))
                    ws3.cell(row=r, column=3, value=round(avg_meq, 4))
                except:
                    pass
                r += 1

        output = io.BytesIO()
        wb_out.save(output); output.seek(0)
        return send_file(output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True, download_name='Converted_meqL.xlsx')
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})


@app.route('/export_irr_index_excel', methods=['POST'])
def export_irr_index_excel():
    data    = request.json
    index   = data.get('index', 'Index')
    headers = data.get('headers', [])
    rows    = data.get('rows', [])
    color   = data.get('color', '1A237E')

    wb = Workbook()
    ws = wb.active
    ws.title = index

    hdr_fill = PatternFill("solid", fgColor=color)
    ok_fill  = PatternFill("solid", fgColor="E8F5E9")
    warn_fill= PatternFill("solid", fgColor="FFF8E1")
    bad_fill = PatternFill("solid", fgColor="FFEBEE")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    ok_font  = Font(bold=True, color="2E7D32")
    warn_font= Font(bold=True, color="F57F17")
    bad_font = Font(bold=True, color="C62828")
    center   = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin     = Border(left=Side(style='thin',color='DDDDDD'),right=Side(style='thin',color='DDDDDD'),
                      top=Side(style='thin',color='DDDDDD'),bottom=Side(style='thin',color='DDDDDD'))

    # Title
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(len(headers),1))
    t = ws.cell(row=1, column=1, value=f"Hydrogeology WQI — Irrigation Index: {index}")
    t.font = Font(bold=True, color=color, size=13)
    t.alignment = center
    ws.row_dimensions[1].height = 28

    # Headers
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=2, column=ci, value=h)
        cell.fill = hdr_fill; cell.font = hdr_font
        cell.alignment = center; cell.border = thin
        ws.column_dimensions[get_column_letter(ci)].width = max(14, len(str(h))+4)
    ws.row_dimensions[2].height = 22

    # Data rows
    GOOD = {'Excellent','Suitable','Good','Safe','Soft','Moderate','Permissible'}
    WARN = {'Doubtful','Marginal','Hard','Permissible'}
    BAD  = {'Unsuitable','Harmful','Very Hard','Harmful to Soil'}

    for ri, row in enumerate(rows, 3):
        cls_label = str(row[-1]) if row else ''
        if cls_label in BAD:
            rfill, rfont = bad_fill, bad_font
        elif cls_label in WARN:
            rfill, rfont = warn_fill, warn_font
        else:
            rfill, rfont = ok_fill, ok_font

        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.fill = rfill
            cell.font = rfont if ci > 1 else Font(bold=True, color=color)
            cell.alignment = center; cell.border = thin
        ws.row_dimensions[ri].height = 20

    # Stats row
    stats_row = len(rows) + 3
    good_c = sum(1 for r in rows if str(r[-1]) in GOOD)
    warn_c = sum(1 for r in rows if str(r[-1]) in WARN)
    bad_c  = sum(1 for r in rows if str(r[-1]) in BAD)
    total  = len(rows)

    ws.merge_cells(start_row=stats_row, start_column=1, end_row=stats_row, end_column=len(headers))
    sc = ws.cell(row=stats_row, column=1,
        value=f"Total: {total} | ✅ Suitable: {good_c} | ⚠️ Marginal: {warn_c} | ❌ Unsuitable: {bad_c}")
    sc.fill = hdr_fill; sc.font = Font(bold=True, color="FFFFFF", size=11)
    sc.alignment = center; sc.border = thin
    ws.row_dimensions[stats_row].height = 22

    output = io.BytesIO()
    wb.save(output); output.seek(0)
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name=f"{index}_Irrigation.xlsx")


@app.route('/export_irr_excel', methods=['POST'])
def export_irr_excel():
    data    = request.json
    results = data.get('results', [])
    params  = data.get('params', [])
    limits  = data.get('limits', [])   # list of {param, min, mid, max}

    # Build limits lookup
    lim_map = {}
    for lim in limits:
        lim_map[lim['param']] = lim

    # Exclude computed indices from the table
    COMPUTED = {'SAR','NaPct','MAR','KR','PI','CBE','SSP','NPI','KellyR','RSC','TH','PS','MH'}
    display_params = [p for p in params if p not in COMPUTED]

    wb = Workbook()

    # ===== Sheet 1: Analysis Results =====
    ws1 = wb.active
    ws1.title = "FAO Irrigation Analysis"

    header_fill  = PatternFill("solid", fgColor="1B5E20")
    ok_fill      = PatternFill("solid", fgColor="E8F5E9")
    warn_fill    = PatternFill("solid", fgColor="FFF8E1")
    bad_fill     = PatternFill("solid", fgColor="FFEBEE")
    unknown_fill = PatternFill("solid", fgColor="F5F5F5")
    sample_fill  = PatternFill("solid", fgColor="E8F5E9")
    stats_fill   = PatternFill("solid", fgColor="1B5E20")

    header_font  = Font(bold=True, color="FFFFFF", size=11)
    sample_font  = Font(bold=True, color="1B5E20", size=11)
    ok_font      = Font(bold=True, color="2E7D32")
    warn_font    = Font(bold=True, color="F57F17")
    bad_font     = Font(bold=True, color="C62828")
    stats_font   = Font(bold=True, color="FFFFFF", size=10)
    center       = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin         = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )

    # Title row
    title_cell = ws1.cell(row=1, column=1,
        value="Hydrogeology WQI - Irrigation Water Analysis (FAO Standards)")
    title_cell.font = Font(bold=True, color="1B5E20", size=13)
    title_cell.alignment = center
    ws1.merge_cells(start_row=1, start_column=1,
                    end_row=1, end_column=len(display_params)+1)
    ws1.row_dimensions[1].height = 28

    # Header row
    headers = ['Sample'] + display_params
    for ci, h in enumerate(headers, 1):
        cell = ws1.cell(row=2, column=ci, value=h)
        cell.fill  = header_fill
        cell.font  = header_font
        cell.alignment = center
        cell.border = thin
        ws1.column_dimensions[get_column_letter(ci)].width = max(12, len(str(h))+4)

    # Data rows
    stats_count = {p: {'ok':0,'warn':0,'bad':0,'total':0} for p in display_params}

    for ri, s in enumerate(results, 3):
        pmap = {p['param']: p for p in s['params']}
        # Sample column
        c = ws1.cell(row=ri, column=1, value=s['sample'])
        c.fill = sample_fill; c.font = sample_font
        c.alignment = center; c.border = thin

        for ci, param in enumerate(display_params, 2):
            info = pmap.get(param)
            cell = ws1.cell(row=ri, column=ci)
            cell.alignment = center; cell.border = thin
            if info:
                val = info['value']
                lim = lim_map.get(param, {})
                mn  = lim.get('min', 0)
                mid = lim.get('mid', 0)
                mx  = lim.get('max', 999999)
                if mx == 999999:
                    label  = 'N/A'; fill = unknown_fill; font = Font(color="555555")
                    status = 'unknown'
                elif mn > 0 and val < mn:
                    label  = 'Below Min'; fill = bad_fill; font = bad_font; status = 'bad'
                elif val > mx:
                    label  = 'Exceeds'; fill = bad_fill; font = bad_font; status = 'bad'
                elif val > mid:
                    label  = 'Above Avg'; fill = warn_fill; font = warn_font; status = 'warn'
                else:
                    label  = 'Within'; fill = ok_fill; font = ok_font; status = 'ok'

                cell.value = f"{val:.3f}\n({label})"
                cell.fill = fill; cell.font = font
                if status in stats_count.get(param, {}):
                    stats_count[param][status] += 1
                    stats_count[param]['total'] += 1
            else:
                cell.value = '-'; cell.fill = unknown_fill
        ws1.row_dimensions[ri].height = 35

    # Stats row
    stats_row = len(results) + 3
    c = ws1.cell(row=stats_row, column=1, value='Statistics')
    c.fill = stats_fill; c.font = stats_font
    c.alignment = center; c.border = thin

    for ci, param in enumerate(display_params, 2):
        st = stats_count.get(param, {})
        total = st.get('total', 0)
        if total == 0:
            txt = '-'
        else:
            txt = (f"✅ {st['ok']}  ⚠️ {st['warn']}  ❌ {st['bad']}\n"
                   f"Total: {total}")
        cell = ws1.cell(row=stats_row, column=ci, value=txt)
        cell.fill = PatternFill("solid", fgColor="E8EAF6")
        cell.font = Font(bold=True, size=9)
        cell.alignment = center; cell.border = thin
        ws1.row_dimensions[stats_row].height = 35

    ws1.freeze_panes = 'B3'

    # ===== Sheet 2: Summary =====
    ws2 = wb.create_sheet("Parameter Summary")
    ws2_headers = ['Parameter', 'Total Samples', '✅ Within', '⚠️ Above Avg',
                   '❌ Exceeds', '% Exceed', 'FAO Min', 'FAO Mid', 'FAO Max']
    for ci, h in enumerate(ws2_headers, 1):
        cell = ws2.cell(row=1, column=ci, value=h)
        cell.fill = header_fill; cell.font = header_font
        cell.alignment = center; cell.border = thin
        ws2.column_dimensions[get_column_letter(ci)].width = 14

    for ri, param in enumerate(display_params, 2):
        st  = stats_count.get(param, {})
        lim = lim_map.get(param, {})
        tot = st.get('total', 0)
        bad = st.get('bad', 0)
        pct = round(bad/tot*100, 1) if tot > 0 else 0
        row_data = [
            param, tot, st.get('ok',0), st.get('warn',0), bad,
            f"{pct}%",
            lim.get('min','-'), lim.get('mid','-'), lim.get('max','-')
        ]
        for ci, val in enumerate(row_data, 1):
            cell = ws2.cell(row=ri, column=ci, value=val)
            cell.alignment = center; cell.border = thin
            if ci == 6:  # % Exceed
                if pct > 50:
                    cell.fill = bad_fill; cell.font = bad_font
                elif pct > 0:
                    cell.fill = warn_fill; cell.font = warn_font
                else:
                    cell.fill = ok_fill; cell.font = ok_font

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True, download_name='Irrigation_FAO_Analysis.xlsx')



@app.route('/plot_piper', methods=['POST'])
def plot_piper_route():
    try:
        import matplotlib; matplotlib.use('Agg')
        import matplotlib.pyplot as plt
        import matplotlib.patches as mpatches
        from matplotlib.patches import Polygon as MPoly
        import numpy as np, io as _io, base64 as _b64

        samples = request.json.get('samples', [])
        if not samples:
            return jsonify({'success':False,'message':'لا توجد بيانات'})

        fig, ax = plt.subplots(figsize=(11,10), facecolor='white')
        ax.set_aspect('equal'); ax.axis('off')
        S=1.0; h=S*np.sqrt(3)/2; gap=0.2
        ox_L,oy_L=0.0,0.0; ox_R,oy_R=S+gap,0.0

        def tern(a,b,c,ox=0,oy=0):
            t=a+b+c or 1; a,b,c=a/t,b/t,c/t
            return np.array([ox+b+c*0.5,oy+c*h])

        DL=tern(0,0,100,ox_L,oy_L); DR=tern(0,0,100,ox_R,oy_R)
        hw=(DR[0]-DL[0])/2
        DT=np.array([(DL[0]+DR[0])/2,DL[1]+hw*np.sqrt(3)])
        DB=np.array([(DL[0]+DR[0])/2,DL[1]-hw*np.sqrt(3)])

        def dpnt(pNaK,pSO4Cl):
            s=pNaK/100; t=pSO4Cl/100
            return (1-t)*((1-s)*DB+s*DL)+t*((1-s)*DR+s*DT)

        def fp(pts,c,a=0.52):
            ax.add_patch(MPoly(pts,closed=True,facecolor=c,edgecolor='none',alpha=a,zorder=1))
        def sp(pts,c='#333',lw=1.8):
            ax.add_patch(MPoly(pts,closed=True,facecolor='none',edgecolor=c,linewidth=lw,zorder=4))

        V=lambda a,b,c:tern(a,b,c,ox_L,oy_L)
        BL_L=V(100,0,0);BR_L=V(0,100,0);T_L=V(0,0,100)
        M_L=V(50,50,0);ML_L=V(50,0,50);MR_L=V(0,50,50)
        fp([BL_L,M_L,ML_L],'#f4a9a9'); fp([BR_L,M_L,MR_L],'#d7bde2')
        fp([T_L,ML_L,MR_L],'#a9dfbf'); fp([M_L,ML_L,MR_L],'#aed6f1'); sp([BL_L,BR_L,T_L])

        W=lambda a,b,c:tern(a,b,c,ox_R,oy_R)
        BL_R=W(100,0,0);BR_R=W(0,100,0);T_R=W(0,0,100)
        M_R=W(50,50,0);ML_R=W(50,0,50);MR_R=W(0,50,50)
        fp([BL_R,M_R,ML_R],'#aed6f1'); fp([BR_R,M_R,MR_R],'#f9e79f')
        fp([T_R,ML_R,MR_R],'#a9dfbf'); fp([M_R,ML_R,MR_R],'#d6eaf8'); sp([BL_R,BR_R,T_R])

        Dc=(DL+DR+DT+DB)/4
        fp([DL,DB,Dc],'#f4a9a9'); fp([DR,DB,Dc],'#f9e79f')
        fp([DL,DT,Dc],'#aed6f1'); fp([DR,DT,Dc],'#a9dfbf'); sp([DL,DB,DR,DT])

        for ox,oy in [(ox_L,oy_L),(ox_R,oy_R)]:
            for i in range(1,5):
                f=i*20
                for axis in range(3):
                    if axis==0: p1=tern(f,100-f,0,ox,oy);p2=tern(f,0,100-f,ox,oy)
                    elif axis==1: p1=tern(100-f,f,0,ox,oy);p2=tern(0,f,100-f,ox,oy)
                    else: p1=tern(0,100-f,f,ox,oy);p2=tern(100-f,0,f,ox,oy)
                    ax.plot([p1[0],p2[0]],[p1[1],p2[1]],color='#bbb',lw=0.5,zorder=2)
        for i in range(1,5):
            f=i*25
            for fn in [lambda f=f:(dpnt(f,0),dpnt(f,100)), lambda f=f:(dpnt(0,f),dpnt(100,f))]:
                p1,p2=fn(); ax.plot([p1[0],p2[0]],[p1[1],p2[1]],color='#ccc',lw=0.4,zorder=2)

        for pct in [20,40,60,80]:
            p=tern(100-pct,pct,0,ox_L,oy_L); ax.text(p[0],p[1]-0.06,str(pct),ha='center',va='top',fontsize=8,color='#555')
            p2=tern(pct,0,100-pct,ox_L,oy_L); ax.text(p2[0]-0.05,p2[1],str(pct),ha='right',va='center',fontsize=8,color='#555')
            p=tern(100-pct,pct,0,ox_R,oy_R); ax.text(p[0],p[1]-0.06,str(pct),ha='center',va='top',fontsize=8,color='#555')
            p2=tern(0,pct,100-pct,ox_R,oy_R); ax.text(p2[0]+0.05,p2[1],str(pct),ha='left',va='center',fontsize=8,color='#555')

        ax.text(ox_L+0.5,oy_L-0.17,'Ca',ha='center',fontsize=12,fontweight='bold')
        ax.text(BR_L[0]+0.05,oy_L-0.17,'Mg',ha='left',fontsize=12,fontweight='bold')
        ax.text(tern(50,0,50,ox_L,oy_L)[0]-0.12,tern(50,0,50,ox_L,oy_L)[1],'Na+K',ha='right',fontsize=11,fontweight='bold',rotation=60,va='center')
        ax.text(ox_R+0.5,oy_R-0.17,'Cl',ha='center',fontsize=12,fontweight='bold')
        ax.text(tern(50,0,50,ox_R,oy_R)[0]-0.12,tern(50,0,50,ox_R,oy_R)[1],'HCO3+CO3',ha='right',fontsize=9,fontweight='bold',rotation=60,va='center')
        ax.text(tern(0,50,50,ox_R,oy_R)[0]+0.12,tern(0,50,50,ox_R,oy_R)[1],'SO4',ha='left',fontsize=11,fontweight='bold',rotation=-60,va='center')
        ax.text(DT[0],DT[1]+0.08,'SO4+Cl',ha='center',fontsize=11,fontweight='bold')
        ax.text(DB[0],DB[1]-0.11,'Ca+Mg',ha='center',fontsize=11,fontweight='bold')
        ax.text(DL[0]-0.06,DL[1]+0.04,'Na+K',ha='right',fontsize=10,fontweight='bold',rotation=45)
        ax.text(DR[0]+0.06,DR[1]+0.04,'HCO3+CO3',ha='left',fontsize=9,fontweight='bold',rotation=-45)
        ax.text((BL_L[0]+BR_R[0])/2,DT[1]+0.19,'Piper Plot',ha='center',fontsize=17,fontweight='bold',color='#1a237e')

        colors20=['#1a237e','#c62828','#2e7d32','#e65100','#6a1b9a','#0288d1',
                  '#558b2f','#ad1457','#00695c','#f57f17','#37474f','#4527a0',
                  '#1565c0','#283593','#6d4c41','#0277bd','#388e3c','#880e4f','#4a148c','#bf360c']
        handles=[]
        for i,s in enumerate(samples):
            col=colors20[i%len(colors20)]
            Ca=s.get('Ca',0);Mg=s.get('Mg',0);Na=s.get('Na',0);K=s.get('K',0)
            HCO3=s.get('HCO3',0);CO3=s.get('CO3',0);Cl=s.get('Cl',0);SO4=s.get('SO4',0)
            sumC=Ca+Mg+Na+K or 1; sumA=HCO3+CO3+Cl+SO4 or 1
            pCa=(Ca/sumC)*100;pMg=(Mg/sumC)*100;pNaK=((Na+K)/sumC)*100
            pHCO3=((HCO3+CO3)/sumA)*100;pCl=(Cl/sumA)*100;pSO4=(SO4/sumA)*100
            lp=tern(pCa,pMg,pNaK,ox_L,oy_L)
            rp=tern(pHCO3,pCl,pSO4,ox_R,oy_R)
            dp_=dpnt(pNaK,pSO4+pCl)
            for pt in [lp,rp,dp_]:
                ax.scatter(pt[0],pt[1],s=65,color=col,edgecolors='white',linewidths=1.3,zorder=10)
            handles.append(mpatches.Patch(color=col,label=s.get('sample','S'+str(i+1))))

        ax.legend(handles=handles,loc='lower center',bbox_to_anchor=(0.5,-0.06),
                  ncol=min(len(samples),10),fontsize=8.5,framealpha=0.85,title='Samples',title_fontsize=9)
        ax.set_xlim(BL_L[0]-0.3,BR_R[0]+0.3); ax.set_ylim(oy_L-0.28,DT[1]+0.26)
        plt.tight_layout(pad=0.5)

        buf=_io.BytesIO(); fig.savefig(buf,dpi=130,bbox_inches='tight',facecolor='white',format='png')
        buf.seek(0); img=_b64.b64encode(buf.read()).decode(); plt.close(fig)
        return jsonify({'success':True,'image':img})
    except Exception as e:
        return jsonify({'success':False,'message':str(e)})


@app.route('/upload_irr_excel', methods=['POST'])
def upload_irr_excel():
    file = request.files.get('file')
    if not file:
        return jsonify({'success': False, 'message': 'لم يتم إرسال ملف'})
    filepath = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(filepath)
    try:
        df = pd.read_excel(filepath)
        df.columns = [str(c).strip() for c in df.columns]
        sample_col = df.columns[0]
        param_cols = [c for c in df.columns if c != sample_col]
        results = []
        summary = {}
        for _, row in df.iterrows():
            sample_id = str(row[sample_col])
            sample_results = {'sample': sample_id, 'params': []}
            for param in param_cols:
                raw_val = row.get(param)
                if pd.isna(raw_val):
                    continue
                try:
                    if isinstance(raw_val, str):
                        raw_val = raw_val.replace(',', '.').strip()
                    val = float(raw_val)
                except:
                    continue
                # البحث في FAO_STANDARDS
                std = FAO_STANDARDS.get(param)
                if std is None:
                    for key in FAO_STANDARDS:
                        if key.lower() == param.lower():
                            std = FAO_STANDARDS[key]
                            break
                if std:
                    mn, mid, mx = std
                    label, status = classify(val, mn, mid, mx)
                else:
                    label, status = 'No Standard', 'unknown'
                sample_results['params'].append({
                    'param': param, 'value': val,
                    'label': label, 'status': status
                })
                if param not in summary:
                    summary[param] = {'ok': 0, 'warn': 0, 'bad': 0, 'unknown': 0, 'total': 0}
                summary[param][status] += 1
                summary[param]['total'] += 1
            results.append(sample_results)
        return jsonify({
            'success': True,
            'message': f'✅ تم استيراد {len(results)} عينة بنجاح!',
            'results': results, 'summary': summary, 'params': param_cols
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ: {str(e)}'})



# ═══════════════════════════════════════════════════════════════════════════
@app.route('/plot_charts', methods=['POST'])
def plot_charts_route():
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import matplotlib.patches as mpatches
    import numpy as np, io as _io, base64 as _b64, traceback as _tb

    # ── الأوزان المكافئة ─────────────────────────────────────────────────
    EW = {'ca':20.04,'mg':12.15,'na':22.99,'k':39.10,
          'hco3':61.02,'co3':30.00,'cl':35.45,'so4':48.03}

    def _meq(row, key):
        """يُحوّل mg/L → meq/L تلقائياً"""
        for k in row.index:
            if k.lower() == key:
                try:
                    v = float(row[k])
                    return v / EW[key]
                except: return 0.0
        return 0.0

    def _raw(row, key):
        for k in row.index:
            if k.lower() == key:
                try: return float(row[k])
                except: return 0.0
        return 0.0

    def fig_to_b64(fig):
        buf = _io.BytesIO()
        fig.savefig(buf, format='png', dpi=150, bbox_inches='tight',
                    facecolor=fig.get_facecolor())
        plt.close(fig)
        buf.seek(0)
        return _b64.b64encode(buf.read()).decode('utf-8')

    try:
        file = request.files.get('file')
        if not file:
            return jsonify({'success': False, 'message': 'لم يُرسل أي ملف'})

        filepath = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(filepath)
        df = pd.read_excel(filepath)
        df.columns = [str(c).strip() for c in df.columns]

        # تحديد عمود Sample
        sample_col = df.columns[0]
        for c in df.columns:
            if c.lower() in ['sample','sample id','sample_id','id','no','رقم العينة']:
                sample_col = c; break

        # ── حساب القيم لكل عينة ──────────────────────────────────────────
        rows_data = []
        for _, row in df.iterrows():
            Ca   = _meq(row,'ca');  Mg  = _meq(row,'mg')
            Na   = _meq(row,'na');  K   = _meq(row,'k')
            HCO3 = _meq(row,'hco3'); CO3 = _meq(row,'co3')
            Cl   = _meq(row,'cl');  SO4 = _meq(row,'so4')
            sumC = Ca+Mg+Na+K  or 1
            sumA = HCO3+CO3+Cl+SO4 or 1
            ca_mg_raw = _raw(row,'ca'); na_raw = _raw(row,'na')
            cl_raw    = _raw(row,'cl'); hco3_raw= _raw(row,'hco3')
            tds_val = _raw(row,'tds')
            if tds_val == 0:
                tds_val = (sumC + sumA) * 50  # تقريبي
            rows_data.append({
                'sample': str(row[sample_col]),
                'pCa':   Ca/sumC*100,  'pMg':  Mg/sumC*100,
                'pNaK':  (Na+K)/sumC*100,
                'pHCO3': (HCO3+CO3)/sumA*100,
                'pCl':   Cl/sumA*100,  'pSO4': SO4/sumA*100,
                'tds':   tds_val,
                'gNa':   na_raw/(na_raw+ca_mg_raw)   if (na_raw+ca_mg_raw)>0 else 0,
                'gCl':   cl_raw/(cl_raw+hco3_raw)    if (cl_raw+hco3_raw)>0  else 0,
            })

        n = len(rows_data)

        # ════════════════════════════════════════════════════════════════
        # رسم مخطط PIPER
        # ════════════════════════════════════════════════════════════════
        fig_p, ax = plt.subplots(figsize=(12,10), facecolor='#f8f9ff')
        ax.set_aspect('equal'); ax.axis('off')
        ax.set_xlim(-0.18, 2.28); ax.set_ylim(-0.18, 1.90)

        S=1.0; H=S*np.sqrt(3)/2; GAP=0.5
        LBL=np.array([0.,0.]); LBR=np.array([S,0.]); LTP=np.array([S/2,H])
        RBL=np.array([S+GAP,0.]); RBR=np.array([S+GAP+S,0.]); RTP=np.array([S+GAP+S/2,H])
        DL=LTP.copy(); DR=RTP.copy()
        midX=(DL[0]+DR[0])/2
        DT=np.array([midX,2*H]); DB=np.array([midX,0.])

        def DP(pNaK,pSO4Cl):
            s=pNaK/100; t=pSO4Cl/100
            return DB+s*(DL-DB)+t*(DR-DB)

        def fpoly(pts,col,a=0.60):
            ax.add_patch(mpatches.Polygon(pts,closed=True,
                facecolor=col,edgecolor='none',alpha=a,zorder=1))

        # مناطق مثلث أيسر
        LM=LBL*.5+LBR*.5; LML=LBL*.5+LTP*.5; LMR=LBR*.5+LTP*.5
        fpoly([LBL,LM,LML],'#ff6b6b',0.55)
        fpoly([LBR,LM,LMR],'#51cf66',0.55)
        fpoly([LTP,LML,LMR],'#20c997',0.55)
        fpoly([LM,LML,LMR],'#dee2e6',0.65)

        # مناطق مثلث أيمن
        RM=RBL*.5+RBR*.5; RML=RBL*.5+RTP*.5; RMR=RBR*.5+RTP*.5
        fpoly([RBL,RM,RML],'#ffa8a8',0.60)
        fpoly([RBR,RM,RMR],'#ff8787',0.60)
        fpoly([RTP,RML,RMR],'#da77f2',0.55)
        fpoly([RM,RML,RMR],'#dee2e6',0.65)

        # مناطق المعين
        DHL=DP(100,50); DHR=DP(0,50); DVB=DP(50,0); DVT=DP(50,100)
        fpoly([DL,DHL,DVT,DT],'#7950f2',0.55)
        fpoly([DVT,DHR,DR,DT],'#f783ac',0.55)
        fpoly([DHL,DVT,DHR,DVB],'#fd7e14',0.45)
        fpoly([DL,DB,DVB,DHL],'#22b8cf',0.55)
        fpoly([DVB,DB,DR,DHR],'#38d9a9',0.50)

        # شبكة داخلية
        GKW=dict(color='gray',lw=0.4,alpha=0.35,zorder=2)
        for pct in [20,40,60,80]:
            f=pct/100
            for (BL,BR,TP) in [(LBL,LBR,LTP),(RBL,RBR,RTP)]:
                ax.plot(*zip(BL*(1-f)+BR*f, BL*f+TP*(1-f)),**GKW)
                ax.plot(*zip(BR*(1-f)+BL*f, BR*f+TP*(1-f)),**GKW)
                ax.plot(*zip(TP*(1-f)+BL*f, TP*f+BR*(1-f)),**GKW)
            p1=DP(pct,0); p2=DP(pct,100)
            ax.plot([p1[0],p2[0]],[p1[1],p2[1]],**GKW)
            p1=DP(0,pct); p2=DP(100,pct)
            ax.plot([p1[0],p2[0]],[p1[1],p2[1]],**GKW)

        # خطوط تقسيم 50%
        DKW=dict(color='#666',lw=0.9,alpha=0.6,zorder=3)
        for l in [[LM,LML],[LM,LMR],[LML,LMR],[RM,RML],[RM,RMR],[RML,RMR],
                   [DHL,DHR],[DVB,DVT]]:
            ax.plot([l[0][0],l[1][0]],[l[0][1],l[1][1]],**DKW)

        # حدود خارجية سميكة
        for pts,kw in [([LBL,LBR,LTP],{}),([RBL,RBR,RTP],{}),([DL,DB,DR,DT],{})]:
            ax.add_patch(mpatches.Polygon(pts,closed=True,facecolor='none',
                edgecolor='#111111',linewidth=2.2,zorder=5))

        # أرقام المحاور
        TKW=dict(ha='center',va='center',fontsize=7.5,color='#555',zorder=6)
        for pct in [20,40,60,80]:
            f=pct/100
            ax.text(*(LBL*(1-f)+LBR*f+np.array([0,-0.04])),str(pct),**TKW)
            ax.text(*(LBL*(1-f)+LTP*f+np.array([-0.05,0.02])),str(pct),**TKW)
            ax.text(*(RBL*(1-f)+RBR*f+np.array([0,-0.04])),str(pct),**TKW)
            ax.text(*(RBL*(1-f)+RTP*f+np.array([-0.05,0.02])),str(pct),**TKW)

        # تسميات الزوايا
        LKW=dict(ha='center',va='center',fontsize=10,fontweight='bold',color='#111',zorder=6)
        ax.text(LBL[0]-.08,LBL[1]-.06,'Ca',**LKW)
        ax.text(LBR[0]+.07,LBR[1]-.06,'Mg',**LKW)
        ax.text(LTP[0],LTP[1]+.07,'Na+K',**LKW)
        ax.text(RBL[0]-.12,RBL[1]-.06,'HCO₃+CO₃',**LKW,fontsize=8)
        ax.text(RBR[0]+.06,RBR[1]-.06,'Cl',**LKW)
        ax.text(RTP[0],RTP[1]+.07,'SO₄',**LKW)
        ax.text(DB[0],DB[1]-.08,'Ca+Mg',**LKW,fontsize=9)
        ax.text(DT[0],DT[1]+.07,'SO₄+Cl',**LKW,fontsize=9)
        ax.text((LBL[0]+LBR[0])/2,-0.12,'CATIONS  %meq/L',
                ha='center',fontsize=10,fontweight='bold',color='#1a237e',zorder=6)
        ax.text((RBL[0]+RBR[0])/2,-0.12,'ANIONS  %meq/L',
                ha='center',fontsize=10,fontweight='bold',color='#1a237e',zorder=6)

        # تسميات المناطق
        ZKW=dict(ha='center',va='center',fontsize=8.5,fontweight='bold',zorder=7)
        ax.text(*(LBL*.76+LBR*.12+LTP*.12),'Calcium\ntype',color='#c0392b',**ZKW)
        ax.text(*(LBL*.12+LBR*.76+LTP*.12),'Magnesium',color='#1a6b3c',**ZKW)
        ax.text(*(LBL*.12+LBR*.12+LTP*.76),'Sodium &\npotassium',color='#0a4d68',**ZKW)
        ax.text(*(LBL/3+LBR/3+LTP/3),'No dominant\ntype',color='#555',**ZKW)
        ax.text(*(RBL*.76+RBR*.12+RTP*.12),'Bicarbonate\ntype',color='#922b21',**ZKW)
        ax.text(*(RBL*.12+RBR*.76+RTP*.12),'Chloride\ntype',color='#7d1a1a',**ZKW)
        ax.text(*(RBL*.12+RBR*.12+RTP*.76),'Sulphate\ntype',color='#5b2c6f',**ZKW)
        ax.text(*(RBL/3+RBR/3+RTP/3),'No dominant\ntype',color='#555',**ZKW)
        ax.text(*((DL+DT)/2+np.array([.08,0])),'Mg-bicarbonate\ntype',color='#4a235a',**ZKW,fontsize=8)
        ax.text(*((DR+DT)/2+np.array([-.08,0])),'Na-chloride\ntype',color='#78281f',**ZKW,fontsize=8)
        ax.text(*((DVT*.4+DVB*.6)),'Mixed\ntype',color='#6e2c00',**ZKW,fontsize=8)
        ax.text(*((DL+DB)/2+np.array([.14,0])),'Na-bicarbonate\ntype',color='#0e6655',**ZKW,fontsize=8)
        ax.text(*((DR+DB)/2+np.array([-.14,0])),'Na-bicarbonate\ntype',color='#0e6655',**ZKW,fontsize=8)

        # عنوان
        ax.set_title('Piper Diagram — Piper (1944) & Hill (1940) | %meq/L',
                     fontsize=13,fontweight='bold',color='#1a237e',pad=8)

        # نقاط العينات
        COLS=plt.cm.tab20.colors
        cL={'Ca':0,'Mg':0,'NaK':0,'Mix':0}
        cR={'HCO3':0,'Cl':0,'SO4':0,'Mix':0}
        summary={}

        for i,r in enumerate(rows_data):
            pCa=r['pCa']; pMg=r['pMg']; pNaK=r['pNaK']
            pH=r['pHCO3']; pCl=r['pCl']; pSO4=r['pSO4']
            if pCa+pMg+pNaK==0 or pH+pCl+pSO4==0: continue
            col=COLS[i%len(COLS)]
            lx=LBL[0]*pCa/100+LBR[0]*pMg/100+LTP[0]*pNaK/100
            ly=LBL[1]*pCa/100+LBR[1]*pMg/100+LTP[1]*pNaK/100
            rx=RBL[0]*pH/100+RBR[0]*pCl/100+RTP[0]*pSO4/100
            ry=RBL[1]*pH/100+RBR[1]*pCl/100+RTP[1]*pSO4/100
            dp=DP(pNaK,pSO4+pCl)
            for pt in [(lx,ly),(rx,ry),(dp[0],dp[1])]:
                ax.scatter(pt[0],pt[1],c=[col],s=28,zorder=9,edgecolors='white',linewidths=0.8)
            # عداد
            if pCa>=50:   cL['Ca']+=1
            elif pMg>=50: cL['Mg']+=1
            elif pNaK>=50:cL['NaK']+=1
            else:         cL['Mix']+=1
            if pH>=50:    cR['HCO3']+=1
            elif pCl>=50: cR['Cl']+=1
            elif pSO4>=50:cR['SO4']+=1
            else:         cR['Mix']+=1
            cat=('Ca' if pCa>=50 else 'Mg' if pMg>=50 else 'Na/K' if pNaK>=50 else 'Mixed')
            an =('HCO₃' if pH>=50 else 'Cl' if pCl>=50 else 'SO₄' if pSO4>=50 else 'Mixed')
            wt=cat+'-'+an+' Type'
            summary[wt]=summary.get(wt,0)+1

        # بادجات العدد
        def badge(pt,cnt,color):
            if not cnt: return
            pct=round(cnt/n*100)
            ax.text(pt[0],pt[1],f'({pct}%) {cnt}',ha='center',va='center',
                    fontsize=7.5,fontweight='bold',color=color,zorder=10,
                    bbox=dict(boxstyle='round,pad=0.25',facecolor='white',
                              edgecolor=color,alpha=0.92,linewidth=1.2))
        badge(LBL*.75+LBR*.13+LTP*.12,cL['Ca'],'#c0392b')
        badge(LBL*.12+LBR*.75+LTP*.13,cL['Mg'],'#1a6b3c')
        badge(LBL*.12+LBR*.13+LTP*.75,cL['NaK'],'#0a4d68')
        badge(LBL/3+LBR/3+LTP/3,cL['Mix'],'#555')
        badge(RBL*.75+RBR*.13+RTP*.12,cR['HCO3'],'#922b21')
        badge(RBL*.12+RBR*.75+RTP*.13,cR['Cl'],'#7d1a1a')
        badge(RBL*.12+RBR*.13+RTP*.75,cR['SO4'],'#5b2c6f')
        badge(RBL/3+RBR/3+RTP/3,cR['Mix'],'#555')

        piper_b64 = fig_to_b64(fig_p)

        # ════════════════════════════════════════════════════════════════
        # رسم مخطط GIBBS
        # ════════════════════════════════════════════════════════════════
        fig_g,(ax1,ax2)=plt.subplots(1,2,figsize=(13,7),facecolor='#f8f9ff')
        fig_g.suptitle('Gibbs Diagram  —  Gibbs (1970)',
                       fontsize=13,fontweight='bold',color='#1a237e')

        for ax_,xl,ti in [(ax1,'Na/(Na+Ca)','TDS vs Na/(Na+Ca)'),
                          (ax2,'Cl/(Cl+HCO₃)','TDS vs Cl/(Cl+HCO₃)')]:
            ax_.set_yscale('log'); ax_.set_xlim(0,1); ax_.set_ylim(1,1e5)
            ax_.set_xlabel(xl,fontsize=11,fontweight='bold')
            ax_.set_ylabel('TDS (mg/L)',fontsize=11,fontweight='bold')
            ax_.set_title(ti,fontsize=11,fontweight='bold')
            ax_.grid(True,which='both',ls='--',alpha=0.30,color='gray')
            ax_.set_facecolor('#fdfdff')
            ax_.spines[['top','right']].set_visible(False)
            # مناطق Gibbs
            ax_.fill_betweenx([1,150],[0,0],[1,1],alpha=0.18,color='#74b9ff')
            ax_.fill_betweenx([100,15000],[0.1,0.1],[0.8,0.8],alpha=0.20,color='#55efc4')
            ax_.fill_betweenx([5000,1e5],[0.5,0.5],[1,1],alpha=0.22,color='#fdcb6e')
            for (y,lbl,col,ec) in [(50,'Precipitation\nDominance','#0984e3','#74b9ff'),
                                    (1500,'Rock Weathering\nDominance','#00b894','#55efc4'),
                                    (30000,'Evaporation\nDominance','#e17055','#fdcb6e')]:
                ax_.text(0.50,y,lbl,ha='center',fontsize=8.5,color=col,
                         bbox=dict(boxstyle='round',facecolor='white',
                                   alpha=0.75,edgecolor=ec))

        for i,r in enumerate(rows_data):
            col=COLS[i%len(COLS)]
            tds=max(r['tds'],1)
            if r['gNa']>=0: ax1.scatter(r['gNa'],tds,c=[col],s=35,zorder=8,
                                         edgecolors='white',linewidths=0.8)
            if r['gCl']>=0: ax2.scatter(r['gCl'],tds,c=[col],s=35,zorder=8,
                                         edgecolors='white',linewidths=0.8)

        handles=[mpatches.Patch(color='#74b9ff',alpha=0.7,label='Precipitation'),
                 mpatches.Patch(color='#55efc4',alpha=0.7,label='Rock Weathering'),
                 mpatches.Patch(color='#fdcb6e',alpha=0.7,label='Evaporation')]
        fig_g.legend(handles=handles,loc='lower center',ncol=3,fontsize=10,
                     bbox_to_anchor=(0.5,-0.04))
        plt.tight_layout()
        gibbs_b64 = fig_to_b64(fig_g)

        return jsonify({
            'success': True,
            'piper':   piper_b64,
            'gibbs':   gibbs_b64,
            'n':       n,
            'summary': summary
        })

    except Exception as e:
        return jsonify({'success': False,
                        'message': str(e),
                        'trace':   _tb.format_exc()})

# ═══════════════════════════════════════════════════════════════════════════
# مخطط SCHOELLER (اللوغاريتمي متعدد الأيونات)
# ═══════════════════════════════════════════════════════════════════════════
@app.route('/plot_schoeller', methods=['POST'])
def plot_schoeller():
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import matplotlib.ticker as mticker
    import numpy as np, io as _io, base64 as _b64

    EW = {'ca':20.04,'mg':12.15,'na':22.99,'k':39.10,
          'hco3':61.02,'co3':30.00,'cl':35.45,'so4':48.03}

    def _meq(row, key):
        for k in row.index:
            if k.lower() == key:
                try:
                    v = float(str(row[k]).replace(',','.').strip())
                    return max(v / EW[key], 1e-5)
                except: return 1e-5
        return 1e-5

    try:
        file = request.files.get('file')
        if not file:
            return jsonify({'success': False, 'message': 'لم يُرسل أي ملف'})
        filepath = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(filepath)
        df = pd.read_excel(filepath)
        df.columns = [str(c).strip() for c in df.columns]
        sample_col = df.columns[0]
        for c in df.columns:
            if c.lower() in ['sample','sample id','sample_id','id','no','رقم العينة']:
                sample_col = c; break

        IONS = ['ca','mg','na+k','hco3','so4','cl']
        LABELS = ['Ca²⁺','Mg²⁺','Na⁺+K⁺','HCO₃⁻','SO₄²⁻','Cl⁻']
        x = np.arange(len(IONS))

        COLORS = ['#e74c3c','#e67e22','#f1c40f','#2ecc71','#3498db','#9b59b6',
                  '#1abc9c','#e91e63','#00bcd4','#8bc34a','#ff5722','#607d8b',
                  '#795548','#9c27b0','#03a9f4','#4caf50','#ff9800','#673ab7',
                  '#f44336','#009688']

        fig, ax = plt.subplots(figsize=(13, 7), facecolor='#f8f9ff')
        ax.set_facecolor('#fdfdff')
        ax.set_yscale('log')
        ax.set_xlim(-0.3, len(IONS)-0.7)
        ax.set_xticks(x)
        ax.set_xticklabels(LABELS, fontsize=12, fontweight='bold')
        ax.set_ylabel('Concentration (meq/L)', fontsize=12, fontweight='bold')
        ax.set_title('Schoeller Diagram — Hydrochemical Comparison',
                     fontsize=14, fontweight='bold', color='#1a237e', pad=15)
        ax.yaxis.set_major_formatter(mticker.FuncFormatter(
            lambda v, _: f'{v:.4g}'))
        ax.grid(True, which='both', linestyle='--', alpha=0.30, color='gray')
        ax.spines[['top','right']].set_visible(False)

        # WHO حدود توجيهية (meq/L)
        who_meq = {
            0: 200/EW['ca'],   # Ca
            1: 50/EW['mg'],    # Mg
            2: 200/EW['na'],   # Na+K
            3: 500/EW['hco3'], # HCO3
            4: 250/EW['so4'],  # SO4
            5: 250/EW['cl'],   # Cl
        }
        who_vals = [who_meq[i] for i in range(len(IONS))]
        ax.plot(x, who_vals, 'r--', linewidth=2, alpha=0.7, zorder=3,
                label='WHO Limit (mg/L)')

        handles_legend = []
        max_samples = min(len(df), 30)  # حد أقصى 30 عينة للوضوح
        for i, (_, row) in enumerate(df.head(max_samples).iterrows()):
            ca   = _meq(row,'ca')
            mg   = _meq(row,'mg')
            na   = _meq(row,'na')
            k    = _meq(row,'k')
            hco3 = _meq(row,'hco3')
            so4  = _meq(row,'so4')
            cl   = _meq(row,'cl')
            vals = [ca, mg, na+k, hco3, so4, cl]
            col  = COLORS[i % len(COLORS)]
            lbl  = str(row[sample_col])
            line, = ax.plot(x, vals, 'o-', color=col, linewidth=1.8,
                            markersize=6, alpha=0.85, zorder=5)
            handles_legend.append((line, lbl))

        # legend
        lines  = [h[0] for h in handles_legend]
        labels = [h[1] for h in handles_legend]
        # WHO line
        who_line, = ax.plot([], [], 'r--', linewidth=2, alpha=0.7)
        lines.insert(0, who_line); labels.insert(0, 'WHO Guideline')

        ncol = min(6, max(1, len(labels)//4 + 1))
        ax.legend(lines, labels, loc='upper center', bbox_to_anchor=(0.5, -0.12),
                  ncol=ncol, fontsize=8.5, framealpha=0.85,
                  title='Samples', title_fontsize=9)

        plt.tight_layout(rect=[0, 0.08, 1, 1])
        buf = _io.BytesIO()
        fig.savefig(buf, format='png', dpi=150, bbox_inches='tight', facecolor='#f8f9ff')
        plt.close(fig)
        buf.seek(0)
        img = _b64.b64encode(buf.read()).decode('utf-8')
        return jsonify({'success': True, 'image': img, 'n': max_samples})
    except Exception as e:
        import traceback
        return jsonify({'success': False, 'message': str(e), 'trace': traceback.format_exc()})


# ═══════════════════════════════════════════════════════════════════════════
# مخطط STIFF (بوليغوني لكل عينة)
# ═══════════════════════════════════════════════════════════════════════════
@app.route('/plot_stiff', methods=['POST'])
def plot_stiff():
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import matplotlib.patches as mpatches
    import numpy as np, io as _io, base64 as _b64

    EW = {'ca':20.04,'mg':12.15,'na':22.99,'k':39.10,
          'hco3':61.02,'co3':30.00,'cl':35.45,'so4':48.03}

    def _meq(row, key):
        for k in row.index:
            if k.lower() == key:
                try:
                    v = float(str(row[k]).replace(',','.').strip())
                    return max(v / EW[key], 0.0)
                except: return 0.0
        return 0.0

    try:
        file = request.files.get('file')
        if not file:
            return jsonify({'success': False, 'message': 'لم يُرسل أي ملف'})
        filepath = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(filepath)
        df = pd.read_excel(filepath)
        df.columns = [str(c).strip() for c in df.columns]
        sample_col = df.columns[0]
        for c in df.columns:
            if c.lower() in ['sample','sample id','sample_id','id','no','رقم العينة']:
                sample_col = c; break

        COLORS = ['#e74c3c','#e67e22','#f1c40f','#2ecc71','#3498db','#9b59b6',
                  '#1abc9c','#e91e63','#00bcd4','#8bc34a','#ff5722','#607d8b',
                  '#795548','#9c27b0','#03a9f4','#4caf50','#ff9800','#673ab7',
                  '#f44336','#009688']

        max_samples = min(len(df), 20)
        df_sub = df.head(max_samples)

        # تحديد عدد الصفوف والأعمدة للعرض
        ncols = 5
        nrows = int(np.ceil(max_samples / ncols))

        fig, axes = plt.subplots(nrows, ncols,
                                 figsize=(ncols*3.2, nrows*3.0),
                                 facecolor='#f8f9ff')
        fig.suptitle('Stiff Diagram — Hydrochemical Fingerprint',
                     fontsize=15, fontweight='bold', color='#1a237e', y=1.01)

        if nrows == 1:
            axes = [axes] if ncols == 1 else list(axes)
        else:
            axes = [ax for row in axes for ax in row]

        # ترتيب Stiff: Na+K (أعلى أيسر) | HCO3 (أعلى أيمن)
        #              Ca   (وسط أيسر)  | SO4   (وسط أيمن)
        #              Mg   (أسفل أيسر) | Cl    (أسفل أيمن)
        Y_POS = [2, 1, 0]  # مستويات y

        for i, (_, row) in enumerate(df_sub.iterrows()):
            ax = axes[i]
            col = COLORS[i % len(COLORS)]
            lbl = str(row[sample_col])

            ca   = _meq(row,'ca');  mg   = _meq(row,'mg')
            na   = _meq(row,'na');  k    = _meq(row,'k')
            hco3 = _meq(row,'hco3'); so4 = _meq(row,'so4')
            cl   = _meq(row,'cl')

            cations  = [na+k, ca, mg]   # يسار (سالب)
            anions   = [hco3, so4, cl]  # يمين (موجب)

            # رسم Stiff polygon
            stiff_x = []
            stiff_y = []
            for j in range(3):
                stiff_x.append(-cations[j])
                stiff_y.append(Y_POS[j])
            for j in range(2, -1, -1):
                stiff_x.append(anions[j])
                stiff_y.append(Y_POS[j])
            stiff_x.append(stiff_x[0]); stiff_y.append(stiff_y[0])

            ax.fill(stiff_x, stiff_y, alpha=0.45, color=col)
            ax.plot(stiff_x, stiff_y, '-', color=col, linewidth=2)
            ax.axvline(0, color='#555', linewidth=1.5, linestyle='--', alpha=0.7)

            mx = max(max(cations), max(anions), 0.5)
            ax.set_xlim(-mx*1.3, mx*1.3)
            ax.set_ylim(-0.5, 2.5)
            ax.set_yticks(Y_POS)
            ax.set_yticklabels(['Mg²⁺|Cl⁻','Ca²⁺|SO₄²⁻','Na⁺K⁺|HCO₃⁻'],
                               fontsize=8)
            ax.set_xlabel('meq/L', fontsize=8)
            ax.set_title(lbl, fontsize=9, fontweight='bold', color=col)
            ax.grid(True, axis='x', linestyle=':', alpha=0.4)
            ax.spines[['top','right']].set_visible(False)

        # إخفاء المحاور الفارغة
        for j in range(i+1, len(axes)):
            axes[j].set_visible(False)

        plt.tight_layout(rect=[0, 0, 1, 0.97])
        buf = _io.BytesIO()
        fig.savefig(buf, format='png', dpi=130, bbox_inches='tight', facecolor='#f8f9ff')
        plt.close(fig)
        buf.seek(0)
        img = _b64.b64encode(buf.read()).decode('utf-8')
        return jsonify({'success': True, 'image': img, 'n': max_samples})
    except Exception as e:
        import traceback
        return jsonify({'success': False, 'message': str(e), 'trace': traceback.format_exc()})


# ═══════════════════════════════════════════════════════════════════════════
# مخطط توزيع WQI لكل عينة (Bar Chart)
# ═══════════════════════════════════════════════════════════════════════════
@app.route('/plot_wqi_dist', methods=['POST'])
def plot_wqi_dist():
    import matplotlib; matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import matplotlib.patches as mpatches
    import numpy as np, io as _io, base64 as _b64

    try:
        data = request.json
        wqi_data = data.get('wqi_data', [])  # list of {sample, wqi, label, color}
        if not wqi_data:
            return jsonify({'success': False, 'message': 'لا توجد بيانات WQI'})

        samples = [d['sample'] for d in wqi_data]
        wqis    = [d['wqi']    for d in wqi_data]
        labels  = [d.get('label','') for d in wqi_data]

        def get_color(wqi):
            if wqi <= 25:  return '#2e7d32'
            if wqi <= 50:  return '#f9a825'
            if wqi <= 75:  return '#e65100'
            if wqi <= 100: return '#c62828'
            return '#212121'

        colors = [get_color(w) for w in wqis]

        fig, ax = plt.subplots(figsize=(max(12, len(samples)*0.55), 7),
                               facecolor='#f8f9ff')
        ax.set_facecolor('#fdfdff')

        bars = ax.bar(range(len(samples)), wqis, color=colors,
                      edgecolor='white', linewidth=1.2, width=0.7, zorder=3)

        # خطوط تصنيف
        class_lines = [
            (25,  'Excellent ≤25', '#2e7d32'),
            (50,  'Good ≤50',      '#f9a825'),
            (75,  'Poor ≤75',      '#e65100'),
            (100, 'Very Poor ≤100','#c62828'),
        ]
        for yval, clabel, col in class_lines:
            ax.axhline(yval, color=col, linewidth=1.5, linestyle='--', alpha=0.6, zorder=2)
            ax.text(len(samples)-0.3, yval+1, clabel, color=col,
                    fontsize=8.5, fontweight='bold', ha='right', va='bottom')

        # قيم فوق الأعمدة
        for bar, wqi, lbl in zip(bars, wqis, labels):
            ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 1.5,
                    f'{wqi:.1f}', ha='center', va='bottom',
                    fontsize=8, fontweight='bold', color='#333')

        ax.set_xticks(range(len(samples)))
        ax.set_xticklabels(samples, rotation=45, ha='right', fontsize=9)
        ax.set_ylabel('WQI Value', fontsize=12, fontweight='bold')
        ax.set_title('Water Quality Index — Distribution per Sample (Brown Method)',
                     fontsize=13, fontweight='bold', color='#1a237e', pad=12)
        ax.set_ylim(0, max(max(wqis)*1.15, 110))
        ax.grid(True, axis='y', linestyle='--', alpha=0.3, color='gray')
        ax.spines[['top','right']].set_visible(False)

        legend_patches = [
            mpatches.Patch(color='#2e7d32', label='Excellent (0–25)'),
            mpatches.Patch(color='#f9a825', label='Good (25–50)'),
            mpatches.Patch(color='#e65100', label='Poor (50–75)'),
            mpatches.Patch(color='#c62828', label='Very Poor (75–100)'),
            mpatches.Patch(color='#212121', label='Unsuitable (>100)'),
        ]
        ax.legend(handles=legend_patches, loc='upper left', fontsize=9,
                  framealpha=0.85, title='WQI Classification')

        plt.tight_layout()
        buf = _io.BytesIO()
        fig.savefig(buf, format='png', dpi=150, bbox_inches='tight', facecolor='#f8f9ff')
        plt.close(fig)
        buf.seek(0)
        img = _b64.b64encode(buf.read()).decode('utf-8')
        return jsonify({'success': True, 'image': img})
    except Exception as e:
        import traceback
        return jsonify({'success': False, 'message': str(e), 'trace': traceback.format_exc()})


if __name__ == '__main__':
    app.run(debug=True)
