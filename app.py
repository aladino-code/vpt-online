import os, json, shutil, datetime
from flask import Flask, render_template, request, send_file, jsonify
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(__file__), 'uploads')
app.config['OUTPUT_FOLDER'] = os.path.join(os.path.dirname(__file__), 'output')
VPT_FILE = os.path.join(os.path.dirname(__file__), '220719_Herramienta_SVPT NUEVA 2024.xlsm')

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['OUTPUT_FOLDER'], exist_ok=True)


@app.route('/')
def index():
    return render_template('formulario.html')


@app.route('/descargar-plantilla')
def descargar_plantilla():
    wb = Workbook()
    ws = wb.active
    ws.title = "Plantilla Personal"

    header_fill = PatternFill('solid', fgColor='1F4E79')
    header_font = Font(bold=True, color='FFFFFF', size=11, name='Arial')
    locked = Protection(locked=True)
    unlocked = Protection(locked=False)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    headers = [
        ("Nombre y Apellidos", 30),
        ("Sexo (M/H)", 14),
        ("Puesto de Trabajo", 30),
        ("Categoría Profesional", 28),
        ("Grupo Profesional", 22),
        ("Convenio de Aplicación", 26),
        ("Tipo de Contrato", 22),
        ("Jornada (Completa/Parcial)", 28),
        ("% Jornada", 14),
        ("Antigüedad (años)", 18),
        ("Salario Base Anual (€)", 24),
        ("Complementos Salariales Anuales (€)", 36),
        ("Salario Bruto Anual Total (€)", 30),
        ("Pluses Extrasalariales Anuales (€)", 34),
        ("Departamento / Zona", 24),
        ("Centro de Trabajo", 22),
    ]

    # Instructions row
    ws.merge_cells('A1:P1')
    ws['A1'] = "PLANTILLA DE DATOS DE PERSONAL - Rellene los datos de cada persona trabajadora en las filas inferiores. NO modifique las cabeceras."
    ws['A1'].font = Font(bold=True, size=12, color='1F4E79', name='Arial')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.row_dimensions[1].height = 40

    ws.merge_cells('A2:P2')
    ws['A2'] = "Sexo: M = Mujer, H = Hombre | Tipo contrato: Indefinido, Temporal, Formación, Prácticas | Jornada: Completa, Parcial"
    ws['A2'].font = Font(italic=True, size=10, color='666666', name='Arial')
    ws['A2'].alignment = Alignment(horizontal='center', wrap_text=True)
    ws.row_dimensions[2].height = 25

    for col_idx, (header, width) in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border
        cell.protection = locked
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.row_dimensions[3].height = 35

    # Data validation lists
    from openpyxl.worksheet.datavalidation import DataValidation
    dv_sexo = DataValidation(type="list", formula1='"M,H"', allow_blank=False)
    dv_sexo.error = "Solo se permite M (Mujer) o H (Hombre)"
    dv_sexo.errorTitle = "Valor no válido"
    ws.add_data_validation(dv_sexo)

    dv_contrato = DataValidation(type="list", formula1='"Indefinido,Temporal,Formación,Prácticas"', allow_blank=False)
    ws.add_data_validation(dv_contrato)

    dv_jornada = DataValidation(type="list", formula1='"Completa,Parcial"', allow_blank=False)
    ws.add_data_validation(dv_jornada)

    alt_fill = PatternFill('solid', fgColor='F2F7FB')
    for row in range(4, 504):
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row, column=col_idx)
            cell.border = thin_border
            cell.protection = unlocked
            cell.font = Font(name='Arial', size=10)
            if row % 2 == 0:
                cell.fill = alt_fill
            if col_idx in (9, 10, 11, 12, 13, 14):
                cell.number_format = '#,##0.00'
            cell.alignment = Alignment(horizontal='center')

        dv_sexo.add(f'B{row}')
        dv_contrato.add(f'G{row}')
        dv_jornada.add(f'H{row}')

    ws.sheet_properties.tabColor = '1F4E79'
    ws.protection.sheet = True
    ws.protection.password = 'vpt2024'
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.insertRows = True
    ws.protection.deleteRows = True

    # Example row
    example_data = [
        "Juan Pérez García", "H", "Administrativo/a", "Oficial Administrativo",
        "Grupo 3", "Oficinas y Despachos", "Indefinido", "Completa", 100,
        5, 18000, 3500, 21500, 1200, "Administración", "Oficina Central"
    ]
    for col_idx, val in enumerate(example_data, 1):
        cell = ws.cell(row=4, column=col_idx, value=val)
        cell.font = Font(name='Arial', size=10, italic=True, color='999999')
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center')

    filepath = os.path.join(app.config['UPLOAD_FOLDER'], 'Plantilla_Personal_VPT.xlsx')
    wb.save(filepath)
    return send_file(filepath, as_attachment=True, download_name='Plantilla_Personal_VPT.xlsx')


@app.route('/subir-plantilla', methods=['POST'])
def subir_plantilla():
    if 'archivo' not in request.files:
        return jsonify({'error': 'No se ha enviado ningún archivo'}), 400
    f = request.files['archivo']
    if not f.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'error': 'El archivo debe ser .xlsx'}), 400

    filepath = os.path.join(app.config['UPLOAD_FOLDER'], 'plantilla_subida.xlsx')
    f.save(filepath)

    try:
        wb = load_workbook(filepath, data_only=True)
        ws = wb.active
        empleados = []
        for row in ws.iter_rows(min_row=4, values_only=True):
            if row[0] and str(row[0]).strip() and not all(
                c is None or str(c).strip() == '' for c in row[:3]
            ):
                nombre = str(row[0]).strip() if row[0] else ''
                if nombre and nombre != 'Juan Pérez García':
                    empleados.append({
                        'nombre': nombre,
                        'sexo': str(row[1]).strip() if row[1] else '',
                        'puesto': str(row[2]).strip() if row[2] else '',
                        'categoria': str(row[3]).strip() if row[3] else '',
                        'grupo': str(row[4]).strip() if row[4] else '',
                        'convenio': str(row[5]).strip() if row[5] else '',
                        'contrato': str(row[6]).strip() if row[6] else '',
                        'jornada': str(row[7]).strip() if row[7] else '',
                        'pct_jornada': row[8] if row[8] else 100,
                        'antiguedad': row[9] if row[9] else 0,
                        'salario_base': row[10] if row[10] else 0,
                        'complementos': row[11] if row[11] else 0,
                        'salario_bruto': row[12] if row[12] else 0,
                        'extrasalariales': row[13] if row[13] else 0,
                        'departamento': str(row[14]).strip() if row[14] else '',
                        'centro': str(row[15]).strip() if row[15] else '',
                    })
        return jsonify({'ok': True, 'empleados': empleados, 'total': len(empleados)})
    except Exception as e:
        return jsonify({'error': f'Error al leer el archivo: {str(e)}'}), 400


@app.route('/generar-vpt', methods=['POST'])
def generar_vpt():
    data = request.get_json()
    if not data:
        return jsonify({'error': 'No se han recibido datos'}), 400

    timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    output_name = f"VPT_{data.get('razon_social', 'empresa').replace(' ', '_')}_{timestamp}.xlsm"
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_name)
    shutil.copy2(VPT_FILE, output_path)

    wb = load_workbook(output_path, keep_vba=True)

    # 1. Inicio
    ws_inicio = wb['Inicio']
    ws_inicio['C12'] = data.get('razon_social', '')
    ws_inicio['C14'] = data.get('fecha_referencia', '')

    # 2. Listado de Puestos
    ws_puestos = wb['Listado de Puestos']
    puestos = data.get('puestos', [])
    for i, puesto in enumerate(puestos):
        row = 11 + i
        ws_puestos.cell(row=row, column=3, value=puesto.get('titulo', ''))
        ws_puestos.cell(row=row, column=4, value=puesto.get('convenio', ''))
        ws_puestos.cell(row=row, column=5, value=puesto.get('area', ''))
        ws_puestos.cell(row=row, column=6, value=puesto.get('departamento', ''))
        ws_puestos.cell(row=row, column=7, value=puesto.get('centro', ''))
        ws_puestos.cell(row=row, column=8, value=puesto.get('responsable', ''))
        ws_puestos.cell(row=row, column=9, value=puesto.get('observaciones', ''))

    # 3. Distribución de puestos - Nº Mujeres y Hombres por puesto
    ws_dist = wb['Distribuci\u00f3n de puestos']
    for i, puesto in enumerate(puestos):
        row = 8 + i
        ws_dist.cell(row=row, column=5, value=puesto.get('num_mujeres', 0))
        ws_dist.cell(row=row, column=6, value=puesto.get('num_hombres', 0))

    # 4. Save employee data in a separate sheet for reference
    empleados = data.get('empleados', [])
    if empleados:
        if 'Datos Personal' in wb.sheetnames:
            del wb['Datos Personal']
        ws_emp = wb.create_sheet('Datos Personal')
        emp_headers = ['Nombre', 'Sexo', 'Puesto', 'Categoría', 'Grupo',
                       'Convenio', 'Contrato', 'Jornada', '% Jornada',
                       'Antigüedad', 'Salario Base', 'Complementos',
                       'Salario Bruto', 'Extrasalariales', 'Departamento', 'Centro']
        hfont = Font(bold=True, color='FFFFFF', name='Arial')
        hfill = PatternFill('solid', fgColor='1F4E79')
        for ci, h in enumerate(emp_headers, 1):
            c = ws_emp.cell(row=1, column=ci, value=h)
            c.font = hfont
            c.fill = hfill

        for ri, emp in enumerate(empleados, 2):
            ws_emp.cell(row=ri, column=1, value=emp.get('nombre', ''))
            ws_emp.cell(row=ri, column=2, value=emp.get('sexo', ''))
            ws_emp.cell(row=ri, column=3, value=emp.get('puesto', ''))
            ws_emp.cell(row=ri, column=4, value=emp.get('categoria', ''))
            ws_emp.cell(row=ri, column=5, value=emp.get('grupo', ''))
            ws_emp.cell(row=ri, column=6, value=emp.get('convenio', ''))
            ws_emp.cell(row=ri, column=7, value=emp.get('contrato', ''))
            ws_emp.cell(row=ri, column=8, value=emp.get('jornada', ''))
            ws_emp.cell(row=ri, column=9, value=emp.get('pct_jornada', 100))
            ws_emp.cell(row=ri, column=10, value=emp.get('antiguedad', 0))
            ws_emp.cell(row=ri, column=11, value=emp.get('salario_base', 0))
            ws_emp.cell(row=ri, column=12, value=emp.get('complementos', 0))
            ws_emp.cell(row=ri, column=13, value=emp.get('salario_bruto', 0))
            ws_emp.cell(row=ri, column=14, value=emp.get('extrasalariales', 0))
            ws_emp.cell(row=ri, column=15, value=emp.get('departamento', ''))
            ws_emp.cell(row=ri, column=16, value=emp.get('centro', ''))

        # Calculate distribution from employees per puesto
        from collections import Counter
        mujeres_por_puesto = Counter()
        hombres_por_puesto = Counter()
        for emp in empleados:
            p = emp.get('puesto', '').strip().lower()
            if emp.get('sexo', '').upper() == 'M':
                mujeres_por_puesto[p] += 1
            else:
                hombres_por_puesto[p] += 1

        for i, puesto in enumerate(puestos):
            titulo = puesto.get('titulo', '').strip().lower()
            row = 8 + i
            m = mujeres_por_puesto.get(titulo, puesto.get('num_mujeres', 0))
            h = hombres_por_puesto.get(titulo, puesto.get('num_hombres', 0))
            ws_dist.cell(row=row, column=5, value=m)
            ws_dist.cell(row=row, column=6, value=h)

    wb.save(output_path)
    return jsonify({'ok': True, 'archivo': output_name})


@app.route('/descargar-vpt/<filename>')
def descargar_vpt(filename):
    filepath = os.path.join(app.config['OUTPUT_FOLDER'], filename)
    if os.path.exists(filepath):
        return send_file(filepath, as_attachment=True, download_name=filename)
    return jsonify({'error': 'Archivo no encontrado'}), 404


if __name__ == '__main__':
    print("\n" + "="*60)
    print("  FORMULARIO VPT - Plan de Igualdad")
    print("  Abra su navegador en: http://localhost:5000")
    print("="*60 + "\n")
    app.run(debug=True, port=5000)
