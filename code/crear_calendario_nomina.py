import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import DataBarRule, CellIsRule
import calendar
import datetime

wb = openpyxl.Workbook()

# ============================================================
# COLORES Y ESTILOS
# ============================================================
AZUL_OSCURO = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
AZUL_MEDIO = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
AZUL_CLARO = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
VERDE = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
ROJO_CLARO = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
AMARILLO = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
NARANJA = PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid")
GRIS_CLARO = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
BLANCO = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
VERDE_OSCURO = PatternFill(start_color="548235", end_color="548235", fill_type="solid")

FONT_TITULO = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_SUBHEADER = Font(name="Calibri", size=10, bold=True, color="1F4E79")
FONT_NORMAL = Font(name="Calibri", size=10)
FONT_SMALL = Font(name="Calibri", size=9)
FONT_BOLD = Font(name="Calibri", size=10, bold=True)
FONT_VERDE = Font(name="Calibri", size=10, bold=True, color="548235")
FONT_ROJO = Font(name="Calibri", size=10, bold=True, color="C00000")

BORDER_THIN = Border(
    left=Side(style="thin", color="B4C6E7"),
    right=Side(style="thin", color="B4C6E7"),
    top=Side(style="thin", color="B4C6E7"),
    bottom=Side(style="thin", color="B4C6E7")
)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

# ============================================================
# HOJA 1: DATOS DE EMPLEADOS (NOMINA)
# ============================================================
ws_emp = wb.active
ws_emp.title = "Nomina Empleados"
ws_emp.sheet_properties.tabColor = "1F4E79"

# Titulo
ws_emp.merge_cells("A1:L1")
ws_emp["A1"] = "REGISTRO DE NOMINA - EMPLEADOS"
ws_emp["A1"].font = FONT_TITULO
ws_emp["A1"].fill = AZUL_OSCURO
ws_emp["A1"].alignment = CENTER

ws_emp.merge_cells("A2:L2")
ws_emp["A2"] = "Complete los datos de cada empleado. Esta informacion se usa en las demas hojas."
ws_emp["A2"].font = Font(name="Calibri", size=9, italic=True, color="1F4E79")
ws_emp["A2"].fill = AZUL_CLARO
ws_emp["A2"].alignment = LEFT

# Encabezados
headers_emp = [
    "No.", "Cedula / ID", "Apellidos", "Nombres", "Cargo",
    "Departamento", "Fecha Ingreso", "Tipo Contrato",
    "Salario Basico", "Telefono", "Email", "Estado"
]

for col, header in enumerate(headers_emp, 1):
    cell = ws_emp.cell(row=4, column=col, value=header)
    cell.font = FONT_HEADER
    cell.fill = AZUL_MEDIO
    cell.alignment = CENTER
    cell.border = BORDER_THIN

# Anchos de columna
col_widths_emp = [6, 16, 18, 18, 20, 18, 14, 16, 16, 14, 25, 12]
for i, w in enumerate(col_widths_emp, 1):
    ws_emp.column_dimensions[get_column_letter(i)].width = w

# Datos de ejemplo (5 empleados)
empleados = [
    [1, "V-12345678", "Garcia Lopez", "Juan Carlos", "Gerente General", "Gerencia", "15/01/2020", "Indefinido", 2500, "0414-1234567", "jgarcia@empresa.com", "Activo"],
    [2, "V-23456789", "Martinez Perez", "Maria Elena", "Contadora", "Administracion", "01/03/2021", "Indefinido", 1800, "0424-2345678", "mmartinez@empresa.com", "Activo"],
    [3, "V-34567890", "Rodriguez Silva", "Pedro Jose", "Vendedor", "Ventas", "15/06/2022", "Contrato", 1200, "0412-3456789", "prodriguez@empresa.com", "Activo"],
    [4, "V-45678901", "Hernandez Diaz", "Ana Lucia", "Asistente Admin", "Administracion", "01/09/2023", "Indefinido", 1000, "0416-4567890", "ahernandez@empresa.com", "Activo"],
    [5, "V-56789012", "Gonzalez Ramos", "Carlos Alberto", "Tecnico", "Operaciones", "10/02/2024", "Contrato", 1100, "0426-5678901", "cgonzalez@empresa.com", "Activo"],
]

for row_idx, emp in enumerate(empleados, 5):
    for col_idx, val in enumerate(emp, 1):
        cell = ws_emp.cell(row=row_idx, column=col_idx, value=val)
        cell.font = FONT_NORMAL
        cell.alignment = CENTER
        cell.border = BORDER_THIN
        if row_idx % 2 == 0:
            cell.fill = GRIS_CLARO

# Filas vacias para agregar mas empleados
for row_idx in range(10, 30):
    for col_idx in range(1, 13):
        cell = ws_emp.cell(row=row_idx, column=col_idx)
        cell.border = BORDER_THIN
        cell.alignment = CENTER
        cell.font = FONT_NORMAL
        if row_idx % 2 == 0:
            cell.fill = GRIS_CLARO
    ws_emp.cell(row=row_idx, column=1, value=row_idx - 4)

# Validacion de estado
from openpyxl.worksheet.datavalidation import DataValidation
dv_estado = DataValidation(type="list", formula1='"Activo,Inactivo,Vacaciones,Suspendido"', allow_blank=True)
dv_estado.error = "Seleccione un estado valido"
dv_estado.errorTitle = "Estado invalido"
ws_emp.add_data_validation(dv_estado)
dv_estado.add(f"L5:L30")

dv_contrato = DataValidation(type="list", formula1='"Indefinido,Contrato,Temporal,Pasantia"', allow_blank=True)
ws_emp.add_data_validation(dv_contrato)
dv_contrato.add(f"H5:H30")

# Leyenda
ws_emp.merge_cells("A32:D32")
ws_emp["A32"] = "LEYENDA DE ESTADOS:"
ws_emp["A32"].font = FONT_BOLD

estados_leyenda = [
    ("A33", "Activo", VERDE, FONT_VERDE),
    ("A34", "Inactivo", ROJO_CLARO, FONT_ROJO),
    ("A35", "Vacaciones", AMARILLO, FONT_BOLD),
    ("A36", "Suspendido", NARANJA, FONT_BOLD),
]
for cell_ref, texto, fill, font in estados_leyenda:
    ws_emp[cell_ref] = texto
    ws_emp[cell_ref].fill = fill
    ws_emp[cell_ref].font = font

# Formato condicional para estado
ws_emp.conditional_formatting.add("L5:L30",
    CellIsRule(operator="equal", formula=['"Activo"'], fill=VERDE))
ws_emp.conditional_formatting.add("L5:L30",
    CellIsRule(operator="equal", formula=['"Inactivo"'], fill=ROJO_CLARO))
ws_emp.conditional_formatting.add("L5:L30",
    CellIsRule(operator="equal", formula=['"Vacaciones"'], fill=AMARILLO))
ws_emp.conditional_formatting.add("L5:L30",
    CellIsRule(operator="equal", formula=['"Suspendido"'], fill=NARANJA))

# Congelar paneles
ws_emp.freeze_panes = "A5"

# ============================================================
# HOJA 2: CALENDARIO MENSUAL DE ASISTENCIA (Febrero 2026)
# ============================================================
year = 2026
month = 2

ws_cal = wb.create_sheet("Asistencia Mensual")
ws_cal.sheet_properties.tabColor = "2E75B6"

# Titulo
num_days = calendar.monthrange(year, month)[1]
last_col = num_days + 6  # Columnas: Nombre + dias + resumen cols

ws_cal.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
nombres_meses = {1:"Enero",2:"Febrero",3:"Marzo",4:"Abril",5:"Mayo",6:"Junio",
                 7:"Julio",8:"Agosto",9:"Septiembre",10:"Octubre",11:"Noviembre",12:"Diciembre"}
ws_cal["A1"] = f"CONTROL DE ASISTENCIA - {nombres_meses[month].upper()} {year}"
ws_cal["A1"].font = FONT_TITULO
ws_cal["A1"].fill = AZUL_OSCURO
ws_cal["A1"].alignment = CENTER

ws_cal.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
ws_cal["A2"] = "P = Presente  |  F = Falta  |  A = Ausencia justificada  |  V = Vacaciones  |  PE = Permiso  |  FE = Feriado  |  FI = Festivo"
ws_cal["A2"].font = Font(name="Calibri", size=9, bold=True, color="1F4E79")
ws_cal["A2"].fill = AZUL_CLARO
ws_cal["A2"].alignment = CENTER

# Encabezado: Nombre del empleado
cell = ws_cal.cell(row=4, column=1, value="EMPLEADO")
cell.font = FONT_HEADER
cell.fill = AZUL_OSCURO
cell.alignment = CENTER
cell.border = BORDER_THIN
ws_cal.column_dimensions["A"].width = 25

# Dias del mes con nombre del dia
dias_semana_es = {0: "Lu", 1: "Ma", 2: "Mi", 3: "Ju", 4: "Vi", 5: "Sa", 6: "Do"}

for day in range(1, num_days + 1):
    col = day + 1
    fecha = datetime.date(year, month, day)
    dia_semana = dias_semana_es[fecha.weekday()]

    cell = ws_cal.cell(row=3, column=col, value=dia_semana)
    cell.font = Font(name="Calibri", size=8, bold=True, color="FFFFFF")
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    cell_day = ws_cal.cell(row=4, column=col, value=day)
    cell_day.font = FONT_HEADER
    cell_day.alignment = CENTER
    cell_day.border = BORDER_THIN

    # Fines de semana en color diferente
    if fecha.weekday() >= 5:  # Sabado o Domingo
        cell.fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
        cell_day.fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    else:
        cell.fill = AZUL_MEDIO
        cell_day.fill = AZUL_MEDIO

    ws_cal.column_dimensions[get_column_letter(col)].width = 5

# Columnas de resumen
resumen_headers = ["Presentes", "Faltas", "Ausencias", "Permisos", "Vacaciones"]
resumen_fills = [
    PatternFill(start_color="548235", end_color="548235", fill_type="solid"),
    PatternFill(start_color="C00000", end_color="C00000", fill_type="solid"),
    NARANJA,
    PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid"),
    PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid"),
]

for i, (header, fill) in enumerate(zip(resumen_headers, resumen_fills)):
    col = num_days + 2 + i
    cell = ws_cal.cell(row=4, column=col, value=header)
    cell.font = FONT_HEADER
    cell.fill = fill
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    ws_cal.column_dimensions[get_column_letter(col)].width = 12

# Filas de empleados con formulas
nombres_empleados = [
    "Garcia Lopez, Juan Carlos",
    "Martinez Perez, Maria Elena",
    "Rodriguez Silva, Pedro Jose",
    "Hernandez Diaz, Ana Lucia",
    "Gonzalez Ramos, Carlos Alberto",
]

# Datos de ejemplo para el mes
import random
random.seed(42)

for emp_idx, nombre in enumerate(nombres_empleados):
    row = 5 + emp_idx
    cell = ws_cal.cell(row=row, column=1, value=nombre)
    cell.font = FONT_BOLD
    cell.alignment = LEFT
    cell.border = BORDER_THIN
    if emp_idx % 2 == 0:
        cell.fill = GRIS_CLARO

    for day in range(1, num_days + 1):
        col = day + 1
        fecha = datetime.date(year, month, day)
        cell = ws_cal.cell(row=row, column=col)
        cell.alignment = CENTER
        cell.border = BORDER_THIN
        cell.font = FONT_SMALL

        if fecha.weekday() >= 5:
            cell.value = ""
            cell.fill = PatternFill(start_color="E6E6E6", end_color="E6E6E6", fill_type="solid")
        elif fecha > datetime.date.today():
            cell.value = ""
        else:
            # Asignar valores de ejemplo
            r = random.random()
            if r < 0.80:
                cell.value = "P"
            elif r < 0.88:
                cell.value = "F"
            elif r < 0.93:
                cell.value = "A"
            elif r < 0.97:
                cell.value = "PE"
            else:
                cell.value = "V"

    # Formulas de resumen usando COUNTIF
    day_range_start = get_column_letter(2)
    day_range_end = get_column_letter(num_days + 1)
    rng = f"{day_range_start}{row}:{day_range_end}{row}"

    # Presentes
    col_p = num_days + 2
    cell = ws_cal.cell(row=row, column=col_p, value=f'=COUNTIF({rng},"P")')
    cell.font = FONT_VERDE
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    cell.fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    # Faltas
    col_f = num_days + 3
    cell = ws_cal.cell(row=row, column=col_f, value=f'=COUNTIF({rng},"F")')
    cell.font = FONT_ROJO
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    cell.fill = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")

    # Ausencias
    col_a = num_days + 4
    cell = ws_cal.cell(row=row, column=col_a, value=f'=COUNTIF({rng},"A")')
    cell.font = Font(name="Calibri", size=10, bold=True, color="E65100")
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    cell.fill = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")

    # Permisos
    col_pe = num_days + 5
    cell = ws_cal.cell(row=row, column=col_pe, value=f'=COUNTIF({rng},"PE")')
    cell.font = Font(name="Calibri", size=10, bold=True, color="7030A0")
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    cell.fill = PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid")

    # Vacaciones
    col_v = num_days + 6
    cell = ws_cal.cell(row=row, column=col_v, value=f'=COUNTIF({rng},"V")')
    cell.font = Font(name="Calibri", size=10, bold=True, color="0070C0")
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    cell.fill = PatternFill(start_color="E3F2FD", end_color="E3F2FD", fill_type="solid")

# Filas vacias para mas empleados
for extra_row in range(5 + len(nombres_empleados), 25):
    cell = ws_cal.cell(row=extra_row, column=1)
    cell.border = BORDER_THIN
    cell.alignment = LEFT
    for day in range(1, num_days + 1):
        col = day + 1
        cell = ws_cal.cell(row=extra_row, column=col)
        cell.border = BORDER_THIN
        cell.alignment = CENTER
        fecha = datetime.date(year, month, day)
        if fecha.weekday() >= 5:
            cell.fill = PatternFill(start_color="E6E6E6", end_color="E6E6E6", fill_type="solid")

    # Formulas de resumen
    rng = f"{day_range_start}{extra_row}:{day_range_end}{extra_row}"
    for offset, code in enumerate(["P", "F", "A", "PE", "V"]):
        col_s = num_days + 2 + offset
        ws_cal.cell(row=extra_row, column=col_s, value=f'=COUNTIF({rng},"{code}")').border = BORDER_THIN
        ws_cal.cell(row=extra_row, column=col_s).alignment = CENTER

# Fila TOTAL
total_row = 25
cell = ws_cal.cell(row=total_row, column=1, value="TOTALES")
cell.font = FONT_HEADER
cell.fill = AZUL_OSCURO
cell.alignment = CENTER
cell.border = BORDER_THIN

for day in range(1, num_days + 1):
    col = day + 1
    cell = ws_cal.cell(row=total_row, column=col)
    cell.fill = AZUL_OSCURO
    cell.border = BORDER_THIN

for offset in range(5):
    col_s = num_days + 2 + offset
    col_letter = get_column_letter(col_s)
    cell = ws_cal.cell(row=total_row, column=col_s, value=f"=SUM({col_letter}5:{col_letter}24)")
    cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cell.fill = AZUL_OSCURO
    cell.alignment = CENTER
    cell.border = BORDER_THIN

# Validacion de datos para las celdas de asistencia
dv_asistencia = DataValidation(type="list", formula1='"P,F,A,V,PE,FE,FI"', allow_blank=True)
dv_asistencia.error = "Use: P, F, A, V, PE, FE o FI"
dv_asistencia.errorTitle = "Codigo invalido"
dv_asistencia.prompt = "P=Presente, F=Falta, A=Ausencia, V=Vacaciones, PE=Permiso, FE=Feriado, FI=Festivo"
dv_asistencia.promptTitle = "Codigo de asistencia"
ws_cal.add_data_validation(dv_asistencia)
dv_asistencia.add(f"B5:{get_column_letter(num_days+1)}24")

# Formato condicional para codigos
ws_cal.conditional_formatting.add(f"B5:{get_column_letter(num_days+1)}24",
    CellIsRule(operator="equal", formula=['"P"'], fill=VERDE))
ws_cal.conditional_formatting.add(f"B5:{get_column_letter(num_days+1)}24",
    CellIsRule(operator="equal", formula=['"F"'], fill=ROJO_CLARO))
ws_cal.conditional_formatting.add(f"B5:{get_column_letter(num_days+1)}24",
    CellIsRule(operator="equal", formula=['"A"'], fill=NARANJA))
ws_cal.conditional_formatting.add(f"B5:{get_column_letter(num_days+1)}24",
    CellIsRule(operator="equal", formula=['"PE"'], fill=PatternFill(start_color="E1BEE7", end_color="E1BEE7", fill_type="solid")))
ws_cal.conditional_formatting.add(f"B5:{get_column_letter(num_days+1)}24",
    CellIsRule(operator="equal", formula=['"V"'], fill=PatternFill(start_color="BBDEFB", end_color="BBDEFB", fill_type="solid")))
ws_cal.conditional_formatting.add(f"B5:{get_column_letter(num_days+1)}24",
    CellIsRule(operator="equal", formula=['"FE"'], fill=AMARILLO))

ws_cal.freeze_panes = "B5"

# ============================================================
# HOJA 3: REGISTRO DE PERMISOS Y AUSENCIAS
# ============================================================
ws_perm = wb.create_sheet("Permisos y Ausencias")
ws_perm.sheet_properties.tabColor = "7030A0"

ws_perm.merge_cells("A1:I1")
ws_perm["A1"] = "REGISTRO DETALLADO DE PERMISOS Y AUSENCIAS"
ws_perm["A1"].font = FONT_TITULO
ws_perm["A1"].fill = PatternFill(start_color="4A148C", end_color="4A148C", fill_type="solid")
ws_perm["A1"].alignment = CENTER

ws_perm.merge_cells("A2:I2")
ws_perm["A2"] = "Registre aqui el detalle de cada permiso, ausencia o falta con su justificacion"
ws_perm["A2"].font = Font(name="Calibri", size=9, italic=True, color="4A148C")
ws_perm["A2"].fill = PatternFill(start_color="E8D5F5", end_color="E8D5F5", fill_type="solid")
ws_perm["A2"].alignment = LEFT

headers_perm = [
    "No.", "Empleado", "Fecha", "Tipo", "Motivo",
    "Dias", "Aprobado por", "Estado", "Observaciones"
]

for col, header in enumerate(headers_perm, 1):
    cell = ws_perm.cell(row=4, column=col, value=header)
    cell.font = FONT_HEADER
    cell.fill = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")
    cell.alignment = CENTER
    cell.border = BORDER_THIN

col_widths_perm = [6, 28, 14, 18, 30, 8, 20, 14, 30]
for i, w in enumerate(col_widths_perm, 1):
    ws_perm.column_dimensions[get_column_letter(i)].width = w

# Datos de ejemplo
permisos_ejemplo = [
    [1, "Rodriguez Silva, Pedro Jose", "03/02/2026", "Permiso Personal", "Cita medica", 1, "Garcia Lopez, Juan", "Aprobado", "Presento constancia"],
    [2, "Hernandez Diaz, Ana Lucia", "07/02/2026", "Ausencia Justificada", "Enfermedad", 2, "Garcia Lopez, Juan", "Aprobado", "Reposo medico"],
    [3, "Martinez Perez, Maria Elena", "10/02/2026", "Falta Injustificada", "No se presento", 1, "-", "Pendiente", "Sin justificacion"],
    [4, "Gonzalez Ramos, Carlos Alberto", "12/02/2026", "Permiso Personal", "Tramite bancario", 0.5, "Garcia Lopez, Juan", "Aprobado", "Medio dia"],
    [5, "Rodriguez Silva, Pedro Jose", "14/02/2026", "Vacaciones", "Vacaciones programadas", 5, "Garcia Lopez, Juan", "Aprobado", "Del 14 al 20 Feb"],
]

for row_idx, perm in enumerate(permisos_ejemplo, 5):
    for col_idx, val in enumerate(perm, 1):
        cell = ws_perm.cell(row=row_idx, column=col_idx, value=val)
        cell.font = FONT_NORMAL
        cell.alignment = CENTER if col_idx != 5 and col_idx != 9 else LEFT
        cell.border = BORDER_THIN
        if row_idx % 2 == 0:
            cell.fill = GRIS_CLARO

# Filas vacias
for row_idx in range(10, 50):
    for col_idx in range(1, 10):
        cell = ws_perm.cell(row=row_idx, column=col_idx)
        cell.border = BORDER_THIN
        cell.alignment = CENTER
        if row_idx % 2 == 0:
            cell.fill = GRIS_CLARO
    ws_perm.cell(row=row_idx, column=1, value=row_idx - 4)

# Validaciones
dv_tipo = DataValidation(type="list", formula1='"Permiso Personal,Ausencia Justificada,Falta Injustificada,Vacaciones,Licencia Medica,Duelo,Maternidad/Paternidad"', allow_blank=True)
ws_perm.add_data_validation(dv_tipo)
dv_tipo.add("D5:D50")

dv_estado_perm = DataValidation(type="list", formula1='"Aprobado,Pendiente,Rechazado"', allow_blank=True)
ws_perm.add_data_validation(dv_estado_perm)
dv_estado_perm.add("H5:H50")

# Formato condicional estado
ws_perm.conditional_formatting.add("H5:H50",
    CellIsRule(operator="equal", formula=['"Aprobado"'], fill=VERDE))
ws_perm.conditional_formatting.add("H5:H50",
    CellIsRule(operator="equal", formula=['"Pendiente"'], fill=AMARILLO))
ws_perm.conditional_formatting.add("H5:H50",
    CellIsRule(operator="equal", formula=['"Rechazado"'], fill=ROJO_CLARO))

# Formato condicional tipo
ws_perm.conditional_formatting.add("D5:D50",
    CellIsRule(operator="equal", formula=['"Falta Injustificada"'], fill=ROJO_CLARO))

ws_perm.freeze_panes = "A5"

# ============================================================
# HOJA 4: RESUMEN / DASHBOARD
# ============================================================
ws_dash = wb.create_sheet("Resumen Dashboard")
ws_dash.sheet_properties.tabColor = "548235"

ws_dash.merge_cells("A1:H1")
ws_dash["A1"] = f"RESUMEN GENERAL - {nombres_meses[month].upper()} {year}"
ws_dash["A1"].font = FONT_TITULO
ws_dash["A1"].fill = VERDE_OSCURO
ws_dash["A1"].alignment = CENTER

# Resumen por empleado
ws_dash.merge_cells("A3:H3")
ws_dash["A3"] = "RESUMEN POR EMPLEADO"
ws_dash["A3"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
ws_dash["A3"].fill = AZUL_MEDIO
ws_dash["A3"].alignment = CENTER

dash_headers = ["Empleado", "Dias Laborables", "Presentes", "Faltas",
                "Ausencias", "Permisos", "Vacaciones", "% Asistencia"]

for col, header in enumerate(dash_headers, 1):
    cell = ws_dash.cell(row=5, column=col, value=header)
    cell.font = FONT_HEADER
    cell.fill = AZUL_OSCURO
    cell.alignment = CENTER
    cell.border = BORDER_THIN

col_widths_dash = [28, 16, 12, 12, 12, 12, 14, 14]
for i, w in enumerate(col_widths_dash, 1):
    ws_dash.column_dimensions[get_column_letter(i)].width = w

# Referencia a la hoja de asistencia para calcular
cal_sheet = "'Asistencia Mensual'"
for emp_idx, nombre in enumerate(nombres_empleados):
    row = 6 + emp_idx
    cal_row = 5 + emp_idx

    cell = ws_dash.cell(row=row, column=1, value=nombre)
    cell.font = FONT_BOLD
    cell.alignment = LEFT
    cell.border = BORDER_THIN

    # Dias laborables (dias del mes - fines de semana)
    dias_lab = sum(1 for d in range(1, num_days+1) if datetime.date(year, month, d).weekday() < 5)
    cell = ws_dash.cell(row=row, column=2, value=dias_lab)
    cell.font = FONT_NORMAL
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    # Referencias a la hoja de asistencia
    col_pres = get_column_letter(num_days + 2)
    col_falt = get_column_letter(num_days + 3)
    col_aus = get_column_letter(num_days + 4)
    col_perm = get_column_letter(num_days + 5)
    col_vac = get_column_letter(num_days + 6)

    # Presentes
    cell = ws_dash.cell(row=row, column=3, value=f"={cal_sheet}!{col_pres}{cal_row}")
    cell.font = FONT_VERDE
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    # Faltas
    cell = ws_dash.cell(row=row, column=4, value=f"={cal_sheet}!{col_falt}{cal_row}")
    cell.font = FONT_ROJO
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    # Ausencias
    cell = ws_dash.cell(row=row, column=5, value=f"={cal_sheet}!{col_aus}{cal_row}")
    cell.font = Font(name="Calibri", size=10, bold=True, color="E65100")
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    # Permisos
    cell = ws_dash.cell(row=row, column=6, value=f"={cal_sheet}!{col_perm}{cal_row}")
    cell.font = Font(name="Calibri", size=10, bold=True, color="7030A0")
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    # Vacaciones
    cell = ws_dash.cell(row=row, column=7, value=f"={cal_sheet}!{col_vac}{cal_row}")
    cell.font = Font(name="Calibri", size=10, bold=True, color="0070C0")
    cell.alignment = CENTER
    cell.border = BORDER_THIN

    # % Asistencia
    cell = ws_dash.cell(row=row, column=8, value=f"=IF(B{row}>0,C{row}/B{row},0)")
    cell.font = FONT_BOLD
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    cell.number_format = '0.0%'

# Formato condicional para % asistencia
ws_dash.conditional_formatting.add(f"H6:H{5+len(nombres_empleados)}",
    CellIsRule(operator="greaterThanOrEqual", formula=["0.9"], fill=VERDE))
ws_dash.conditional_formatting.add(f"H6:H{5+len(nombres_empleados)}",
    CellIsRule(operator="between", formula=["0.7", "0.89"], fill=AMARILLO))
ws_dash.conditional_formatting.add(f"H6:H{5+len(nombres_empleados)}",
    CellIsRule(operator="lessThan", formula=["0.7"], fill=ROJO_CLARO))

# Seccion de estadisticas generales
stat_row = 6 + len(nombres_empleados) + 2
ws_dash.merge_cells(f"A{stat_row}:H{stat_row}")
ws_dash[f"A{stat_row}"] = "ESTADISTICAS GENERALES"
ws_dash[f"A{stat_row}"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
ws_dash[f"A{stat_row}"].fill = VERDE_OSCURO
ws_dash[f"A{stat_row}"].alignment = CENTER

stats = [
    ("Total empleados activos:", f"=COUNTIF('Nomina Empleados'!L5:L30,\"Activo\")"),
    ("Promedio de asistencia:", f"=AVERAGE(H6:H{5+len(nombres_empleados)})"),
    ("Total faltas del mes:", f"=SUM(D6:D{5+len(nombres_empleados)})"),
    ("Total permisos del mes:", f"=SUM(F6:F{5+len(nombres_empleados)})"),
    ("Total ausencias del mes:", f"=SUM(E6:E{5+len(nombres_empleados)})"),
]

for i, (label, formula) in enumerate(stats):
    r = stat_row + 1 + i
    cell = ws_dash.cell(row=r, column=1, value=label)
    cell.font = FONT_BOLD
    cell.alignment = LEFT
    cell.border = BORDER_THIN
    ws_dash.merge_cells(f"A{r}:B{r}")

    cell = ws_dash.cell(row=r, column=3, value=formula)
    cell.font = Font(name="Calibri", size=12, bold=True, color="1F4E79")
    cell.alignment = CENTER
    cell.border = BORDER_THIN
    if "AVERAGE" in formula:
        cell.number_format = '0.0%'

ws_dash.freeze_panes = "A6"

# ============================================================
# HOJA 5: INSTRUCCIONES
# ============================================================
ws_inst = wb.create_sheet("Instrucciones")
ws_inst.sheet_properties.tabColor = "FFC000"

ws_inst.merge_cells("A1:F1")
ws_inst["A1"] = "INSTRUCCIONES DE USO"
ws_inst["A1"].font = FONT_TITULO
ws_inst["A1"].fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
ws_inst["A1"].alignment = CENTER

ws_inst.column_dimensions["A"].width = 5
ws_inst.column_dimensions["B"].width = 80

instrucciones = [
    ("", ""),
    ("HOJA: Nomina Empleados", ""),
    ("1.", "Ingrese los datos de cada empleado en las filas disponibles."),
    ("2.", "Use las listas desplegables para 'Tipo Contrato' y 'Estado'."),
    ("3.", "Los colores del estado cambian automaticamente segun el valor seleccionado."),
    ("", ""),
    ("HOJA: Asistencia Mensual", ""),
    ("1.", "Cada columna representa un dia del mes. Los fines de semana estan marcados en rojo."),
    ("2.", "Use los codigos: P (Presente), F (Falta), A (Ausencia), V (Vacaciones), PE (Permiso), FE (Feriado), FI (Festivo)."),
    ("3.", "Las celdas tienen lista desplegable con los codigos validos."),
    ("4.", "Los colores cambian automaticamente segun el codigo ingresado."),
    ("5.", "Las columnas de resumen al final calculan automaticamente los totales por empleado."),
    ("", ""),
    ("HOJA: Permisos y Ausencias", ""),
    ("1.", "Registre el detalle de cada permiso, ausencia o falta."),
    ("2.", "Use las listas desplegables para 'Tipo' y 'Estado'."),
    ("3.", "Incluya el motivo y la persona que aprueba."),
    ("", ""),
    ("HOJA: Resumen Dashboard", ""),
    ("1.", "Esta hoja se actualiza automaticamente con los datos de Asistencia Mensual."),
    ("2.", "El % de asistencia se calcula como: Dias Presentes / Dias Laborables."),
    ("3.", "Verde = 90%+, Amarillo = 70-89%, Rojo = menos de 70%."),
    ("4.", "Las estadisticas generales se calculan automaticamente."),
    ("", ""),
    ("PARA CAMBIAR DE MES:", ""),
    ("", "Puede duplicar la hoja 'Asistencia Mensual' y modificar los dias para cada mes."),
    ("", "O ejecute nuevamente el script cambiando el mes y anio."),
]

for i, (num, texto) in enumerate(instrucciones, 3):
    if num and not num[0].isdigit():
        # Es titulo de seccion
        ws_inst.merge_cells(f"A{i}:B{i}")
        cell = ws_inst.cell(row=i, column=1, value=num)
        cell.font = Font(name="Calibri", size=11, bold=True, color="1F4E79")
        cell.fill = AZUL_CLARO
    else:
        ws_inst.cell(row=i, column=1, value=num).font = FONT_BOLD
        ws_inst.cell(row=i, column=2, value=texto).font = FONT_NORMAL

# ============================================================
# GUARDAR ARCHIVO
# ============================================================
output_path = r"C:\Users\USUARIO\code\Calendario_Nomina_2026.xlsx"
wb.save(output_path)
print(f"Archivo creado exitosamente: {output_path}")
