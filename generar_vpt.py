"""
GENERADOR DE EXCEL VPT
======================
Ejecuta este script cuando recibas el email del cliente.
Copia los datos del email en el archivo 'datos_cliente.json' y ejecuta:

    py generar_vpt.py

Se generará el Excel VPT rellenado en la carpeta 'output/'.
"""
import os, sys, json, shutil, datetime, re
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from collections import Counter

BASE = os.path.dirname(os.path.abspath(__file__))
VPT_FILE = os.path.join(BASE, '220719_Herramienta_SVPT NUEVA 2024.xlsm')
OUTPUT_DIR = os.path.join(BASE, 'output')
DATOS_FILE = os.path.join(BASE, 'datos_cliente.json')
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ============================================================
# FACTOR ORDER matching columns J-BK in 'Lista Puestos Valorados'
# Row 10 = headers, data starts at row 11
# Column J=10, K=11, ... BK=63 (54 columns total)
# Verified against actual Excel headers 2024-04-12
# ============================================================
FACTOR_COLUMN_MAP = [
    ('A1',   ['level', 'freq', 'int']),        # J(10), K(11), L(12)
    ('A2_1', ['level', 'freq', 'int']),        # M(13), N(14), O(15)
    ('A2_2', ['level', 'freq', 'int']),        # P(16), Q(17), R(18)
    ('A2_3', ['level', 'freq', 'int']),        # S(19), T(20), U(21)
    ('A2_4', ['level', 'freq', 'int']),        # V(22), W(23), X(24)
    ('A2_5', ['level', 'freq', 'int']),        # Y(25), Z(26), AA(27)
    ('A3',   ['level', 'freq', 'int']),        # AB(28), AC(29), AD(30)
    ('A4',   ['level']),                        # AE(31) - no freq/int in Lista
    ('A5_1', ['level']),                        # AF(32)
    ('A5_2', ['level']),                        # AG(33)
    ('A6_1', ['level']),                        # AH(34)
    ('A6_2', ['level']),                        # AI(35)
    ('A6_3', ['level']),                        # AJ(36)
    ('A7',   ['level']),                        # AK(37)
    ('A8',   ['level']),                        # AL(38) - OTROS
    ('B1',   ['level']),                        # AM(39)
    ('C1_1', ['level']),                        # AN(40)
    ('C1_2', ['level']),                        # AO(41)
    ('C1_3', ['level']),                        # AP(42)
    ('C1_4', ['level']),                        # AQ(43)
    ('C1_5', ['level']),                        # AR(44)
    ('C1_6', ['level']),                        # AS(45)
    ('C1_7', ['level']),                        # AT(46)
    ('C2_1', ['level']),                        # AU(47)
    ('C2_2', ['level']),                        # AV(48)
    ('C2_3', ['level']),                        # AW(49)
    ('C2_4', ['level']),                        # AX(50)
    ('C3_1', ['level']),                        # AY(51)
    ('C3_2', ['level']),                        # AZ(52)
    ('C3_3', ['level']),                        # BA(53)
    ('C4',   ['level']),                        # BB(54) - OTROS
    ('D1_1', ['prob', 'sev', 'level']),         # BC(55), BD(56), BE(57)
    ('D1_2', ['prob', 'sev', 'level']),         # BF(58), BG(59), BH(60)
    ('D2_1', ['level']),                        # BI(61)
    ('D2_2', ['level']),                        # BJ(62)
    ('D3',   ['level']),                        # BK(63) - OTROS
]
# Total: 7×3 + 1 + 6×1 + 1 + 1 + 14×1 + 1 + 2×3 + 2×1 + 1 = 54 cols (J through BK)

FIRST_FACTOR_COL = 10  # Column J = 10 (1-indexed)


def crear_json_ejemplo():
    ejemplo = {
        "razon_social": "Empresa Ejemplo SL",
        "cif": "B12345678",
        "fecha_referencia": "2024-06-01",
        "sector": "Servicios",
        "convenio": "Oficinas y Despachos",
        "contacto": "Maria Lopez",
        "email": "maria@empresa.com",
        "telefono": "912345678",
        "puestos": [
            {
                "titulo": "Director/a General",
                "area": "Direccion",
                "departamento": "Direccion",
                "centro": "Oficina Central",
                "responsable": "Consejo",
                "observaciones": ""
            },
            {
                "titulo": "Administrativo/a",
                "area": "Administracion",
                "departamento": "Administracion",
                "centro": "Oficina Central",
                "responsable": "Director/a General",
                "observaciones": ""
            }
        ],
        "distribucion": [
            {"puesto": "Director/a General", "mujeres": 0, "hombres": 1},
            {"puesto": "Administrativo/a", "mujeres": 3, "hombres": 1}
        ],
        "valoracion": {
            "Director/a General": {
                "A1": {"level": "3"},
                "A2_1": {"level": "1", "freq": "1", "int": "1"},
                "A2_2": {"level": "0", "freq": "0", "int": "0"},
                "A2_3": {"level": "3", "freq": "2", "int": "2"},
                "A2_4": {"level": "2", "freq": "1", "int": "1"},
                "A2_5": {"level": "0", "freq": "0", "int": "0"},
                "A3": {"level": "5", "freq": "3", "int": "3"},
                "A4": {"level": "3", "freq": "2", "int": "2"},
                "A5_1": {"level": "5"},
                "A5_2": {"level": "3"},
                "A6_1": {"level": "2"},
                "A6_2": {"level": "7"},
                "A6_3": {"level": "3"},
                "A7": {"level": "7"},
                "B1": {"level": "6"},
                "C1_1": {"level": "2"},
                "C1_2": {"level": "2"},
                "C1_3": {"level": "3"},
                "C1_4": {"level": "3"},
                "C1_5": {"level": "3"},
                "C1_6": {"level": "5"},
                "C1_7": {"level": "3"},
                "C2_1": {"level": "1"},
                "C2_2": {"level": "2"},
                "C2_3": {"level": "1"},
                "C2_4": {"level": "3"},
                "C3_1": {"level": "3"},
                "C3_2": {"level": "3"},
                "C3_3": {"level": "3"},
                "D1_1": {"level": "1", "prob": "1", "sev": "1"},
                "D1_2": {"level": "3", "prob": "2", "sev": "2"},
                "D2_1": {"level": "3"},
                "D2_2": {"level": "3"}
            }
        },
        "empleados": [
            {
                "nombre": "Juan Perez",
                "sexo": "H",
                "puesto": "Director/a General",
                "categoria": "Director",
                "grupo": "Grupo 1",
                "convenio": "Oficinas y Despachos",
                "contrato": "Indefinido",
                "jornada": "Completa",
                "pct_jornada": 100,
                "antiguedad": 10,
                "salario_base": 45000,
                "complementos": 8000,
                "salario_bruto": 53000,
                "extrasalariales": 2000,
                "departamento": "Direccion",
                "centro": "Oficina Central"
            }
        ]
    }
    with open(DATOS_FILE, 'w', encoding='utf-8') as f:
        json.dump(ejemplo, f, ensure_ascii=False, indent=2)
    print(f"Archivo de ejemplo creado: {DATOS_FILE}")
    print("Editalo con los datos del cliente y vuelve a ejecutar este script.")


def parsear_email_a_json(texto_email):
    """Intenta parsear el texto del email en formato estructurado."""
    data = {
        "razon_social": "", "cif": "", "fecha_referencia": "",
        "sector": "", "convenio": "", "contacto": "", "email": "",
        "puestos": [], "distribucion": [], "valoracion": {}, "empleados": []
    }
    lines = texto_email.strip().split('\n')
    section = None

    for line in lines:
        line = line.strip()
        if not line or line.startswith('=') or line.startswith('-'):
            continue
        if 'PUESTOS DE TRABAJO' in line:
            section = 'puestos'; continue
        if 'DISTRIBUCION POR SEXO' in line or 'DISTRIBUCI\u00d3N POR SEXO' in line:
            section = 'dist'; continue
        if 'VALORACION DE PUESTOS' in line:
            section = 'val'; continue
        if 'DATOS DE PERSONAL' in line:
            section = 'emp'; continue
        if '--- JSON VALORACION DATA ---' in line:
            section = 'json_val'; continue
        if '--- END JSON ---' in line:
            section = None; continue

        if section is None:
            if line.startswith('Razon Social:') or line.startswith('Raz\u00f3n Social:'):
                data['razon_social'] = line.split(':', 1)[1].strip()
            elif line.startswith('CIF:'):
                data['cif'] = line.split(':', 1)[1].strip()
            elif line.startswith('Fecha Referencia:'):
                data['fecha_referencia'] = line.split(':', 1)[1].strip()
            elif line.startswith('Sector:'):
                data['sector'] = line.split(':', 1)[1].strip()
            elif line.startswith('Convenio:'):
                data['convenio'] = line.split(':', 1)[1].strip()
            elif line.startswith('Contacto:'):
                data['contacto'] = line.split(':', 1)[1].strip()
            elif line.startswith('Email:'):
                data['email'] = line.split(':', 1)[1].strip()

        elif section == 'puestos':
            if line[0].isdigit() and '.' in line:
                parts = line.split('|')
                titulo = parts[0].split('.', 1)[1].strip() if '.' in parts[0] else parts[0].strip()
                puesto = {"titulo": titulo, "area": "", "departamento": "", "centro": "", "responsable": "", "observaciones": ""}
                for p in parts[1:]:
                    p = p.strip()
                    if p.startswith('Area:') or p.startswith('\u00c1rea:'):
                        puesto['area'] = p.split(':', 1)[1].strip()
                    elif p.startswith('Depto:'):
                        puesto['departamento'] = p.split(':', 1)[1].strip()
                    elif p.startswith('Centro:'):
                        puesto['centro'] = p.split(':', 1)[1].strip()
                    elif p.startswith('Resp:'):
                        puesto['responsable'] = p.split(':', 1)[1].strip()
                data['puestos'].append(puesto)

        elif section == 'dist':
            if 'Mujeres' in line and 'Hombres' in line and 'TOTAL' not in line:
                nombre = line.split(':')[0].strip()
                try:
                    parts = line.split(':')[1]
                    m = int(parts.split('Mujeres')[0].strip())
                    h = int(parts.split('/')[1].split('Hombres')[0].strip())
                    data['distribucion'].append({"puesto": nombre, "mujeres": m, "hombres": h})
                except (ValueError, IndexError):
                    pass

        elif section == 'val':
            # Parse valoracion lines like:
            # >> Puesto Name
            #    A.1 Polivalencia: Nivel=3
            #    A.2.1 Posicion...: Nivel=2 | Freq=1 | Int=2
            if line.startswith('>>'):
                current_val_puesto = line[2:].strip()
                if current_val_puesto not in data['valoracion']:
                    data['valoracion'][current_val_puesto] = {}
            elif line.startswith('(Sin valorar)'):
                pass
            else:
                # Try to parse factor line
                m = re.match(r'([A-D]\.\d+(?:\.\d+)?)\s+.*?:\s+Nivel=(\d+)(.*)', line)
                if m:
                    code = m.group(1)
                    level = m.group(2)
                    rest = m.group(3)
                    # Convert code to factor_id: A.1 -> A1, A.2.1 -> A2_1, etc.
                    fid = code.replace('.', '_').replace('__', '_')
                    # Normalize: A_1 -> A1, A_2_1 -> A2_1
                    fid = fid[0] + fid[1:].lstrip('_')
                    # Actually, let's be more careful
                    parts = code.split('.')
                    if len(parts) == 2:
                        fid = parts[0] + parts[1]
                    elif len(parts) == 3:
                        fid = parts[0] + parts[1] + '_' + parts[2]
                    else:
                        fid = code.replace('.', '')

                    fd = {'level': level}
                    freq_m = re.search(r'Freq=(\d+)', rest)
                    int_m = re.search(r'Int=(\d+)', rest)
                    prob_m = re.search(r'Prob=(\d+)', rest)
                    sev_m = re.search(r'Sev=(\d+)', rest)
                    if freq_m: fd['freq'] = freq_m.group(1)
                    if int_m: fd['int'] = int_m.group(1)
                    if prob_m: fd['prob'] = prob_m.group(1)
                    if sev_m: fd['sev'] = sev_m.group(1)
                    if 'current_val_puesto' in dir() and current_val_puesto:
                        data['valoracion'][current_val_puesto][fid] = fd

        elif section == 'json_val':
            # The entire line should be the JSON blob
            try:
                data['valoracion'] = json.loads(line)
            except json.JSONDecodeError:
                pass

        elif section == 'emp':
            if line[0].isdigit() and '.' in line:
                parts = line.split('|')
                nombre = parts[0].split('.', 1)[1].strip() if len(parts) > 0 else ''
                emp = {"nombre": nombre, "sexo": "", "puesto": "", "categoria": "",
                       "contrato": "", "jornada": "", "salario_bruto": 0, "salario_base": 0,
                       "complementos": 0, "extrasalariales": 0, "antiguedad": 0, "departamento": ""}
                for p in parts[1:]:
                    p = p.strip()
                    if p in ('M', 'H'):
                        emp['sexo'] = p
                    elif p.startswith('Sal.Bruto:'):
                        try: emp['salario_bruto'] = float(p.split(':')[1].replace('EUR', '').replace('\u20ac', '').strip())
                        except: pass
                    elif p.startswith('Base:'):
                        try: emp['salario_base'] = float(p.split(':')[1].replace('EUR', '').replace('\u20ac', '').strip())
                        except: pass
                    elif p.startswith('Compl:'):
                        try: emp['complementos'] = float(p.split(':')[1].replace('EUR', '').replace('\u20ac', '').strip())
                        except: pass
                    elif p.startswith('Extras:'):
                        try: emp['extrasalariales'] = float(p.split(':')[1].replace('EUR', '').replace('\u20ac', '').strip())
                        except: pass
                    elif p.startswith('Ant:'):
                        try: emp['antiguedad'] = float(p.split(':')[1].replace('anos', '').replace('a\u00f1os', '').strip())
                        except: pass
                    elif p.startswith('Depto:'):
                        emp['departamento'] = p.split(':', 1)[1].strip()
                    elif not emp['sexo'] and p in ('M', 'H'):
                        emp['sexo'] = p
                    elif not emp['puesto']:
                        emp['puesto'] = p
                    elif not emp['categoria']:
                        emp['categoria'] = p
                    elif not emp['contrato']:
                        emp['contrato'] = p
                    elif not emp['jornada']:
                        emp['jornada'] = p
                data['empleados'].append(emp)

    return data


def write_valoracion(wb, data):
    """Write valoracion data to 'Lista Puestos Valorados' sheet.

    Maps factor data to columns J-BK (col 10 onwards), row 11 onwards.
    Row 10 has headers. Each puesto gets one row.
    """
    sheet_name = 'Lista Puestos Valorados'
    if sheet_name not in wb.sheetnames:
        print(f"  AVISO: No se encuentra la hoja '{sheet_name}' - se omite la valoracion.")
        return

    ws = wb[sheet_name]
    puestos = data.get('puestos', [])
    valoracion = data.get('valoracion', {})

    if not valoracion:
        print("  No hay datos de valoracion para escribir.")
        return

    for i, p in enumerate(puestos):
        row = 11 + i
        titulo = p.get('titulo', '')
        val_data = valoracion.get(titulo, {})

        if not val_data:
            continue

        col = FIRST_FACTOR_COL  # Start at column J (10)

        for factor_id, fields in FACTOR_COLUMN_MAP:
            fd = val_data.get(factor_id, {})
            for field in fields:
                value = fd.get(field, '0')
                try:
                    value = int(value)
                except (ValueError, TypeError):
                    value = 0
                ws.cell(row=row, column=col, value=value)
                col += 1

    print(f"  Valoracion escrita para {len(puestos)} puesto(s).")


def generar_vpt(data):
    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    nombre = data.get('razon_social', 'empresa').replace(' ', '_').replace('/', '_')
    out_name = f"VPT_{nombre}_{ts}.xlsm"
    out_path = os.path.join(OUTPUT_DIR, out_name)
    shutil.copy2(VPT_FILE, out_path)

    wb = load_workbook(out_path, keep_vba=True)

    # Inicio
    ws = wb['Inicio']
    ws['C12'] = data.get('razon_social', '')
    ws['C14'] = data.get('fecha_referencia', '')

    # Listado de Puestos
    ws_p = wb['Listado de Puestos']
    puestos = data.get('puestos', [])
    for i, p in enumerate(puestos):
        row = 11 + i
        ws_p.cell(row=row, column=3, value=p.get('titulo', ''))
        ws_p.cell(row=row, column=4, value=p.get('convenio', data.get('convenio', '')))
        ws_p.cell(row=row, column=5, value=p.get('area', ''))
        ws_p.cell(row=row, column=6, value=p.get('departamento', ''))
        ws_p.cell(row=row, column=7, value=p.get('centro', ''))
        ws_p.cell(row=row, column=8, value=p.get('responsable', ''))
        ws_p.cell(row=row, column=9, value=p.get('observaciones', ''))

    # Distribucion de puestos
    ws_d = wb['Distribuci\u00f3n de puestos']
    dist = data.get('distribucion', [])
    if dist:
        for i, d in enumerate(dist):
            row = 8 + i
            ws_d.cell(row=row, column=5, value=d.get('mujeres', 0))
            ws_d.cell(row=row, column=6, value=d.get('hombres', 0))
    else:
        # Calcular desde empleados
        empleados = data.get('empleados', [])
        mc = Counter()
        hc = Counter()
        for e in empleados:
            p = e.get('puesto', '').strip().lower()
            if e.get('sexo', '').upper() == 'M':
                mc[p] += 1
            else:
                hc[p] += 1
        for i, p in enumerate(puestos):
            t = p.get('titulo', '').strip().lower()
            row = 8 + i
            ws_d.cell(row=row, column=5, value=mc.get(t, 0))
            ws_d.cell(row=row, column=6, value=hc.get(t, 0))

    # Valoracion de puestos
    write_valoracion(wb, data)

    # Hoja de datos de personal
    empleados = data.get('empleados', [])
    if empleados:
        if 'Datos Personal' in wb.sheetnames:
            del wb['Datos Personal']
        ws_e = wb.create_sheet('Datos Personal')
        hdrs = ['Nombre', 'Sexo', 'Puesto', 'Categoria', 'Grupo', 'Convenio',
                'Contrato', 'Jornada', '% Jornada', 'Antiguedad', 'Salario Base',
                'Complementos', 'Salario Bruto', 'Extrasalariales', 'Departamento', 'Centro']
        hf = Font(bold=True, color='FFFFFF', name='Arial')
        hfill = PatternFill('solid', fgColor='1F4E79')
        border = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))

        for ci, h in enumerate(hdrs, 1):
            c = ws_e.cell(row=1, column=ci, value=h)
            c.font = hf
            c.fill = hfill
            c.border = border

        for ri, emp in enumerate(empleados, 2):
            vals = [
                emp.get('nombre', ''), emp.get('sexo', ''), emp.get('puesto', ''),
                emp.get('categoria', ''), emp.get('grupo', ''), emp.get('convenio', ''),
                emp.get('contrato', ''), emp.get('jornada', ''),
                emp.get('pct_jornada', 100), emp.get('antiguedad', 0),
                emp.get('salario_base', 0), emp.get('complementos', 0),
                emp.get('salario_bruto', 0), emp.get('extrasalariales', 0),
                emp.get('departamento', ''), emp.get('centro', '')
            ]
            for ci, val in enumerate(vals, 1):
                c = ws_e.cell(row=ri, column=ci, value=val)
                c.border = border
                if ci >= 9:
                    c.number_format = '#,##0.00'

    wb.save(out_path)
    print(f"\nExcel VPT generado: {out_path}")
    print(f"Empresa: {data.get('razon_social', '?')}")
    print(f"Puestos: {len(puestos)}")
    print(f"Empleados: {len(empleados)}")
    return out_path


def main():
    print("=" * 50)
    print("  GENERADOR DE EXCEL VPT - Plan de Igualdad")
    print("=" * 50)

    if not os.path.exists(VPT_FILE):
        print(f"\nERROR: No se encuentra el archivo VPT base:\n  {VPT_FILE}")
        sys.exit(1)

    if not os.path.exists(DATOS_FILE):
        print(f"\nNo se encuentra '{DATOS_FILE}'.")
        print("Opciones:")
        print("  1. Crear archivo de ejemplo (datos_cliente.json)")
        print("  2. Pegar texto del email recibido")
        op = input("\nElige (1/2): ").strip()
        if op == '1':
            crear_json_ejemplo()
            return
        elif op == '2':
            print("\nPega el contenido del email y pulsa Enter dos veces al terminar:\n")
            lines = []
            empty_count = 0
            while True:
                try:
                    line = input()
                    if line == '':
                        empty_count += 1
                        if empty_count >= 2:
                            break
                    else:
                        empty_count = 0
                    lines.append(line)
                except EOFError:
                    break
            texto = '\n'.join(lines)
            data = parsear_email_a_json(texto)
            with open(DATOS_FILE, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            print(f"\nDatos parseados y guardados en {DATOS_FILE}")
            print("Revisa el archivo y vuelve a ejecutar para generar el VPT.")
            return
        else:
            print("Opcion no valida.")
            return

    with open(DATOS_FILE, 'r', encoding='utf-8') as f:
        data = json.load(f)

    print(f"\nCliente: {data.get('razon_social', '?')}")
    print(f"Puestos: {len(data.get('puestos', []))}")
    print(f"Valoracion: {len(data.get('valoracion', {}))} puesto(s) valorados")
    print(f"Empleados: {len(data.get('empleados', []))}")

    confirm = input("\nGenerar Excel VPT? (s/n): ").strip().lower()
    if confirm in ('s', 'si', 'si', 'y', 'yes', ''):
        path = generar_vpt(data)
        print(f"\nListo. Abre el archivo en Excel para revisarlo.")
    else:
        print("Cancelado.")


if __name__ == '__main__':
    main()
