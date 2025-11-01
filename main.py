import openpyxl

# Cargar el archivo
wb = openpyxl.load_workbook('Optimizacion_Ganancia_Satisfactory.xlsx', data_only=True)
ws = wb["Costos Caucho Optimizado"]

print("=" * 140)
print("ANÁLISIS COMPLETO DE LA HOJA 'Costos Caucho Optimizado'")
print("=" * 140)

# 1. ESTRUCTURA DE VARIABLES (Fila 5 y 8)
print("\n### 1. VARIABLES ###")
print("Col | Variable | Nombre Completo")
print("-" * 80)
for col in range(3, 24):  # Extendido hasta columna W
    var = ws.cell(row=5, column=col).value
    nombre = ws.cell(row=8, column=col).value
    if var or nombre:
        print(f"{chr(64 + col):3} | {str(var):8} | {nombre}")

# 2. LÍMITES DE VARIABLES (Filas 6 y 7)
print("\n### 2. LÍMITES DE VARIABLES ###")
print("Variable | Signo | Límite")
print("-" * 40)
for col in range(3, 24):
    var = ws.cell(row=5, column=col).value
    signo = ws.cell(row=6, column=col).value
    limite = ws.cell(row=7, column=col).value
    if var:
        print(f"{str(var):8} | {str(signo):5} | {limite}")

# 3. MATRIZ DE COEFICIENTES (Filas 9-15)
print("\n### 3. MATRIZ DE COEFICIENTES ###")
# Headers
headers = ["Restricción (fila)"]
for col in range(3, 19):  # C a R (columnas 3 a 18)
    var = ws.cell(row=5, column=col).value
    if var:
        headers.append(str(var)[:6])

print(" | ".join([f"{h:12}" for h in headers]))
print("-" * 180)

# Coeficientes
for row in range(9, 16):
    nombre = ws.cell(row=row, column=2).value
    row_data = [f"{nombre[:12] if nombre else ''}"]

    for col in range(3, 19):  # C a R
        var = ws.cell(row=5, column=col).value
        if var:  # Solo si hay variable
            val = ws.cell(row=row, column=col).value
            if val is None or val == "":
                row_data.append("0")
            else:
                row_data.append(str(val))

    print(" | ".join([f"{d:12}" for d in row_data]))

# 4. RHS Y TIPO DE RESTRICCIÓN
print("\n### 4. RHS Y TIPO DE RESTRICCIÓN ###")
print("Fila | Restricción                    | S (Fórmula) | T (Signo) | U (RHS)")
print("-" * 100)
for row in range(9, 16):
    nombre = ws.cell(row=row, column=2).value

    # Columna S (19): Fórmula SUMPRODUCT
    formula_val = ws.cell(row=row, column=19).value

    # Columna T (20): Signo
    signo_val = ws.cell(row=row, column=20).value

    # Columna U (21): RHS
    rhs_val = ws.cell(row=row, column=21).value

    print(f"{row:4} | {nombre:30} | {str(formula_val)[:11]:11} | {str(signo_val):9} | {rhs_val}")

# 5. FUNCIÓN OBJETIVO (Fila 16)
print("\n### 5. FUNCIÓN OBJETIVO (Fila 16) ###")
print("Variable | Coeficiente")
print("-" * 30)
for col in range(3, 19):  # C a R
    var = ws.cell(row=5, column=col).value
    coef = ws.cell(row=16, column=col).value
    if var and coef not in [None, "", 0]:
        print(f"{str(var):8} | {coef}")

# 6. VALORES ACTUALES (Fila 17)
print("\n### 6. VALORES DE VARIABLES (Fila 17) ###")
print("Variable | Valor Actual")
print("-" * 30)
for col in range(3, 19):  # C a R
    var = ws.cell(row=5, column=col).value
    valor = ws.cell(row=17, column=col).value
    if var:
        print(f"{str(var):8} | {valor}")

# 7. CELDA OBJETIVO
print("\n### 7. CELDA OBJETIVO ###")
objetivo_val = ws.cell(row=17, column=19).value  # S17
objetivo_tipo = ws.cell(row=17, column=20).value  # T17
print(f"Celda S17 (Valor objetivo): {objetivo_val}")
print(f"Celda T17 (Tipo): {objetivo_tipo}")

# 8. VERIFICAR SI HAY FÓRMULAS
print("\n### 8. VERIFICAR FÓRMULAS (load sin data_only) ###")
wb_formulas = openpyxl.load_workbook('Optimizacion_Ganancia_Satisfactory.xlsx', data_only=False)
ws_formulas = wb_formulas["Costos Caucho Optimizado"]

print("Fila | Columna | Fórmula/Valor")
print("-" * 80)

# Fórmulas en columna S (filas 9-15)
print("\n--- Fórmulas SUMPRODUCT (Columna S) ---")
for row in range(9, 16):
    cell = ws_formulas.cell(row=row, column=19)  # Columna S
    nombre = ws_formulas.cell(row=row, column=2).value
    if cell.value:
        print(f"{row:4} | S       | {cell.value}")

# Fórmula objetivo (S17)
print("\n--- Fórmula Objetivo (S17) ---")
cell_obj = ws_formulas.cell(row=17, column=19)
print(f"  17 | S       | {cell_obj.value}")

# 9. VERIFICACIÓN DE ESTRUCTURA PARA SOLVER
print("\n" + "=" * 140)
print("### 9. VERIFICACIÓN PARA SOLVER ###")
print("=" * 140)

print("\n✓ Variables de decisión: $C$17:$R$17")
print("✓ Objetivo: MAX $S$17")
print("\n✓ Restricciones que debes configurar:")
print("   1. $S$9:$S$15 >= $U$9:$U$15   (Balance de materiales)")
print("      Esto compara:")
for row in range(9, 16):
    nombre = ws.cell(row=row, column=2).value
    rhs = ws.cell(row=row, column=21).value
    print(f"      - S{row} (fórmula) >= U{row} ({rhs}) [{nombre}]")

print("\n   2. $C$17:$K$17 <= $C$7:$K$7   (Capacidad de máquinas)")
for col in range(3, 12):  # C a K
    var = ws.cell(row=5, column=col).value
    limite = ws.cell(row=7, column=col).value
    print(f"      - {chr(64 + col)}17 ({var}) <= {limite}")

print("\n   3. Límites de recursos:")
print(f"      - $L$17 >= -840          (Oil disponible)")
print(f"      - $M$17 >= -10000        (Water disponible)")

print("\n   4. No negatividad de productos:")
for col in range(14, 19):  # N a R
    var = ws.cell(row=5, column=col).value
    print(f"      - ${chr(64 + col)}$17 >= 0   ({var})")

print("\n   5. Opcional: $C$17:$K$17 = entero")

print("\n" + "=" * 140)
print("ANÁLISIS COMPLETADO")
print("=" * 140)