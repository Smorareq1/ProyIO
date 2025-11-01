import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Crear nuevo workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Costos Caucho Optimizado"

# Estilos
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
subheader_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
formula_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
white_font = Font(color="FFFFFF", bold=True)
bold_font = Font(bold=True)
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

print("=" * 120)
print("GENERANDO ARCHIVO EXCEL: Problema de Maximización de Ganancia")
print("=" * 120)

# FILA 1: Título principal
ws.merge_cells('B1:R1')
ws['B1'] = 'OPTIMIZACIÓN DE PRODUCCIÓN - MAXIMIZAR GANANCIA'
ws['B1'].font = Font(size=14, bold=True)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
print("\nFila 1: Título principal configurado")

# FILA 2: Espaciado
print("Fila 2: Espaciado")

# FILA 3: Header "Recetas"
ws['B3'] = 'Recetas'
ws['B3'].font = bold_font
print("Fila 3: Header 'Recetas'")

# FILA 4: Header "Materiales" y "FÓRMULAS"
ws.merge_cells('C4:R4')
ws['C4'] = 'Materiales'
ws['C4'].font = bold_font
ws['C4'].alignment = Alignment(horizontal='center')
ws['S4'] = 'FÓRMULAS'
ws['S4'].font = white_font
ws['S4'].fill = header_fill
ws['T4'] = 'RECURSOS DISPONIBLES'
ws['T4'].font = white_font
ws['T4'].fill = header_fill
print("Fila 4: Headers configurados")

# FILA 5: Nombres de variables (X1, X2, ..., X16)
variables = ['X1', 'X2', 'X3', 'X4', 'X5', 'X6', 'X7', 'X8', 'X9',
             'X10', 'X11', 'X12', 'X13', 'X14', 'X15', 'X16']
for i, var in enumerate(variables, start=3):  # Columna C = 3
    ws.cell(row=5, column=i).value = var
    ws.cell(row=5, column=i).font = bold_font
    ws.cell(row=5, column=i).alignment = Alignment(horizontal='center')

# Headers para columnas de restricciones
ws['S5'] = 'Que representa'
ws['U5'] = 'Restricción'
ws['U5'].font = bold_font
ws['U5'].alignment = Alignment(horizontal='center')

print(f"Fila 5: Variables configuradas: {', '.join(variables)}")

# FILA 6: Signos de restricciones
signos = ['<=', '<=', '<=', '<=', '<=', '<=', '<=', '<=', '<=',
          '>=', '>=', '>=', '>=', '>=', '>=', '>=']
for i, signo in enumerate(signos, start=3):
    ws.cell(row=6, column=i).value = signo
    ws.cell(row=6, column=i).alignment = Alignment(horizontal='center')
print("Fila 6: Signos de restricciones configurados")

# FILA 7: Límites
limites = [10, 10, 10, 10, 10, 10, 10, 10, 10,
           840, 10000, 0, 0, 0, 0, 0]
ws['S7'] = 'Que representa'
ws['U7'] = 'Restricción'
for i, limite in enumerate(limites, start=3):
    ws.cell(row=7, column=i).value = limite
    ws.cell(row=7, column=i).alignment = Alignment(horizontal='center')
print("Fila 7: Límites configurados")
print(f"  - λ1-λ9: máximo 10 máquinas cada una")
print(f"  - X10 (Oil): 840 disponible")
print(f"  - X11 (Water): 10000 disponible")

# FILA 8: Nombres completos de las variables
nombres = [
    'Refineria de rubber normal',
    'Refineria de rubber residual',
    'Refineria de rubber reciclado',
    'Refineria de plastico normal',
    'Refineria de plastico residual',
    'Refineria de plastico reciclado',
    'Refineria de fuel normal',
    'Refineria de fuel residual',
    'Refineria de fuel diluido',
    'Oil',
    'Water',
    'Polymer resin',
    'Plastic',
    'Fuel',
    'Rubber',
    'Residuo'
]
for i, nombre in enumerate(nombres, start=3):
    ws.cell(row=8, column=i).value = nombre
    ws.cell(row=8, column=i).alignment = Alignment(horizontal='center', wrap_text=True)
print("Fila 8: Nombres completos configurados")

# FILAS 9-15: Restricciones de balance
restricciones = [
    {
        'nombre': 'Flujo neto de crude oil',
        'coeficientes': [-30, 0, 0, -30, 0, 0, -60, 0, 0, -1, 0, 0, 0, 0, 0, 0],
        'rhs': 0,
        'signo': '>='
    },
    {
        'nombre': 'Flujo neto de water',
        'coeficientes': [0, -40, 0, 0, -20, 0, 0, 0, -100, 0, -1, 0, 0, 0, 0, 0],
        'rhs': 0,
        'signo': '>='
    },
    {
        'nombre': 'Flujo neto de polymer resin',
        'coeficientes': [0, -40, 0, 0, -60, 0, 30, 0, 0, 0, 0, -1, 0, 0, 0, 0],
        'rhs': 0,
        'signo': '>='
    },
    {
        'nombre': 'Flujo neto de plastic',
        'coeficientes': [0, 0, -30, 20, 20, 60, 0, 0, 0, 0, 0, 0, -1, 0, 0, 0],
        'rhs': 0,
        'signo': '>='
    },
    {
        'nombre': 'Flujo neto de fuel',
        'coeficientes': [0, 0, -30, 0, 0, -30, 40, 40, 100, 0, 0, 0, 0, -1, 0, 0],
        'rhs': 0,
        'signo': '>='
    },
    {
        'nombre': 'Flujo neto de rubber',
        'coeficientes': [20, 20, 60, 0, 0, -30, 0, 0, 0, 0, 0, 0, 0, 0, -1, 0],
        'rhs': 0,
        'signo': '>='
    },
    {
        'nombre': 'Flujo neto de residuo',
        'coeficientes': [20, 0, 0, 10, 0, 0, 0, -60, -50, 0, 0, 0, 0, 0, 0, -1],
        'rhs': 0,
        'signo': '>='
    }
]

print("\nFilas 9-15: Restricciones de balance")
for i, rest in enumerate(restricciones, start=9):
    # Nombre de la restricción (columna B)
    ws.cell(row=i, column=2).value = rest['nombre']
    ws.cell(row=i, column=2).alignment = Alignment(horizontal='left')

    # Coeficientes (columnas C-R)
    for j, coef in enumerate(rest['coeficientes'], start=3):
        ws.cell(row=i, column=j).value = coef
        ws.cell(row=i, column=j).alignment = Alignment(horizontal='center')

    # Fórmula SUMPRODUCT (columna S)
    ws.cell(row=i, column=19).value = f"=SUMPRODUCT(C{i}:R{i},C$17:R$17)"

    # RHS (columna U) - CORREGIDO
    ws.cell(row=i, column=21).value = rest['rhs']
    ws.cell(row=i, column=21).alignment = Alignment(horizontal='center')
    ws.cell(row=i, column=21).border = thin_border

    # Signo (columna T) - CORREGIDO
    ws.cell(row=i, column=20).value = rest['signo']
    ws.cell(row=i, column=20).alignment = Alignment(horizontal='center')
    ws.cell(row=i, column=20).font = bold_font

    print(f"  Fila {i}: {rest['nombre']} | Fórmula: S{i} | Signo: T{i} ({rest['signo']}) | RHS: U{i} ({rest['rhs']})")

# FILA 16: Función objetivo (coeficientes de ganancia)
ws['B16'] = 'Z'
ws['B16'].font = Font(bold=True, size=12)

coeficientes_ganancia = [
    0, 0, 0, 0, 0, 0, 0, 0, 0,  # λ1 a λ9 (no tienen costo directo)
    -10,  # X10: Oil (costo)
    -0.1,  # X11: Water (costo)
    20,  # X12: Polymer Resin (venta)
    40,  # X13: Plastic (venta)
    30,  # X14: Fuel (venta)
    50,  # X15: Rubber (venta)
    5  # X16: Residuo (venta)
]

print("\nFila 16: Función objetivo (Maximizar Ganancia)")
print("Coeficientes:")
for i, coef in enumerate(coeficientes_ganancia, start=3):
    ws.cell(row=16, column=i).value = coef
    ws.cell(row=16, column=i).alignment = Alignment(horizontal='center')
    ws.cell(row=16, column=i).fill = subheader_fill
    var_name = variables[i - 3]
    if coef != 0:
        print(f"  {var_name}: {coef}")

ws['S16'] = 'Costos'
ws['S16'].font = bold_font

# FILA 17: Celdas de variables (valores a encontrar por Solver)
print("\nFila 17: Celdas de variables (para Solver)")
for i in range(3, 19):  # C17 a R17
    ws.cell(row=17, column=i).value = 0  # Valor inicial
    ws.cell(row=17, column=i).border = thin_border
    ws.cell(row=17, column=i).fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

# Fórmula de objetivo (columna S17)
ws['S17'] = "=SUMPRODUCT(C16:R16,C17:R17)"
ws['S17'].fill = formula_fill
ws['S17'].font = Font(color="FFFFFF", bold=True, size=12)

ws['T17'] = 'MAX'
ws['T17'].fill = formula_fill
ws['T17'].font = white_font
ws['T17'].alignment = Alignment(horizontal='center')

ws['U17'] = 'FUNCIÓN OBJETIVO'
ws['U17'].fill = formula_fill
ws['U17'].font = white_font
print("  Celda S17: Fórmula de ganancia total configurada")
print("  Objetivo: MAXIMIZAR")

# Ajustar anchos de columnas
ws.column_dimensions['B'].width = 30
for col in ['C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R']:
    ws.column_dimensions[col].width = 12
ws.column_dimensions['S'].width = 15
ws.column_dimensions['T'].width = 12
ws.column_dimensions['U'].width = 20

# Ajustar altura de fila 8
ws.row_dimensions[8].height = 40

print("\n" + "=" * 120)
print("RESUMEN DE LA CONFIGURACIÓN")
print("=" * 120)
print("\n### INPUTS DISPONIBLES ###")
print("  - Crude Oil: 840/min")
print("  - Water: 10,000/min")

print("\n### PRECIOS DE VENTA ###")
print("  - Rubber: $50/unidad")
print("  - Plastic: $40/unidad")
print("  - Fuel: $30/unidad")
print("  - Polymer Resin: $20/unidad")
print("  - Heavy Oil Residue: $5/unidad")

print("\n### COSTOS DE INPUTS ###")
print("  - Crude Oil: $10/unidad")
print("  - Water: $0.1/unidad")

print("\n### VARIABLES DE DECISIÓN ###")
print("  - X1-X9: Número de máquinas de cada receta (0-10)")
print("  - X10-X16: Flujos netos de materiales")

print("\n### RESTRICCIONES ###")
print("  - 7 restricciones de balance de materiales (≥ 0)")
print("  - Límites de capacidad de máquinas (≤ 10)")
print("  - Límites de recursos disponibles")

print("\n### OBJETIVO ###")
print("  MAXIMIZAR: Ganancia Total")
print("  Z = Ingresos por ventas - Costos de inputs")

print("\n" + "=" * 120)
print("CONFIGURACIÓN DE SOLVER RECOMENDADA")
print("=" * 120)
print("""
Variables de decisión: $C$17:$R$17
Objetivo: MAX $S$17

Restricciones:
  $S$9:$S$15 >= $U$9:$U$15   (Balance de materiales)

  $C$17:$K$17 <= $C$7:$K$7   (Capacidad máquinas)
  $L$17 >= -840              (Oil disponible)
  $M$17 >= -10000            (Water disponible)

  $N$17 >= 0   (Polymer Resin ≥ 0)
  $O$17 >= 0   (Plastic ≥ 0)
  $P$17 >= 0   (Fuel ≥ 0)
  $Q$17 >= 0   (Rubber ≥ 0)
  $R$17 >= 0   (Residuo ≥ 0)

  Opcional: $C$17:$K$17 = entero
""")

# Guardar archivo
filename = 'Optimizacion_Ganancia_Satisfactory.xlsx'
wb.save(filename)
print(f"\n✓ Archivo guardado: {filename}")
print("=" * 120)
