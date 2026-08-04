import sys
import os
import openpyxl

def obtener_siguiente_mes(mes_actual):
    # Diccionario circular para calcular la transición secuencial de meses
    meses_ciclo = {
        "ene": "feb", "feb": "mar", "mar": "abr", "abr": "may", "may": "jun", "jun": "jul",
        "jul": "ago", "ago": "sep", "sep": "oct", "oct": "nov", "nov": "dic", "dic": "ene",
        "enero": "agosto", # Mapeo directo solicitado para nombres de archivos
        "julio": "agosto",
        "agosto": "septiembre",
        "diciembre": "enero"
    }
    
    # Normalizar para buscar coincidencias
    mes_clean = mes_actual.lower().strip()
    if mes_clean in meses_ciclo:
        return meses_ciclo[mes_clean]
    
    # Búsqueda por subcadena por seguridad
    for k, v in meses_ciclo.items():
        if k in mes_clean:
            return v
    return "siguiente"

def generar_reporte_interes_mensual(archivo_entrada):
    if not os.path.exists(archivo_entrada):
        print(f"Error: El archivo '{archivo_entrada}' no existe.")
        return

    # 1. Determinar el nombre del archivo de salida dinámicamente
    nombre_base, ext = os.path.splitext(archivo_entrada)
    nombre_base_lower = nombre_base.lower()
    
    # Identificar el mes del archivo origen para calcular el consecutivo
    mes_origen = "julio" # valor por defecto
    for m in ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre", "julio_intereses"]:
        if m in nombre_base_lower:
            mes_origen = m.split("_")[0]
            break
            
    mes_destino = obtener_siguiente_mes(mes_origen)
    archivo_salida = f"{mes_destino}_intereses{ext}"

    print(f"Detectado mes origen: '{mes_origen}'. Generando reporte para: '{mes_destino}'...")

    # 2. Cargar el archivo en modo VALORES (data_only=True) para extraer números consolidados
    wb_valores = openpyxl.load_workbook(archivo_entrada, data_only=True)
    ws_valores = wb_valores.active

    # 3. Cargar el archivo en modo FÓRMULAS (data_only=False) para clonar el texto y formato intactos
    wb_formulas = openpyxl.load_workbook(archivo_entrada, data_only=False)
    ws_formulas = wb_formulas.active
    ws_formulas.title = f"{mes_destino}Interes"

    max_row = ws_formulas.max_row

    # 4. Procesar iterativamente el documento en bloques de 4 filas partiendo de la fila 5
    for start_row in range(5, max_row + 1, 4):
        row_5 = start_row
        row_6 = start_row + 1
        row_7 = start_row + 2
        row_8 = start_row + 3

        if row_8 > max_row:
            break

        # Actualizar dinámicamente las etiquetas de texto de los periodos en la columna D
        h1_cell = ws_formulas.cell(row=row_5, column=4)
        if h1_cell.value and isinstance(h1_cell.value, str):
            # Ejemplo: "May-Jun" -> "Jun-Jul"
            h1_cell.value = h1_cell.value.replace("May-Jun", "Jun-Jul").replace("May-Abr", "Jun-Jul")

        h2_cell = ws_formulas.cell(row=row_7, column=4)
        if h2_cell.value and isinstance(h2_cell.value, str):
            # Ejemplo: "Jun-Jul" -> "Jul-Ago"
            h2_cell.value = h2_cell.value.replace("Jun-Jul", "Jul-Ago").replace("Jul-Ago", "Ago-Sep")

        # =========================================================================
        # EXTRACCIÓN DINÁMICA DEL DESGLOSE DE TEXTO ANTERIOR (D6)
        # =========================================================================
        celda_d6_formula = ws_formulas.cell(row=row_6, column=4).value
        
        if celda_d6_formula is not None:
            str_d6 = str(celda_d6_formula).strip()
            desglose_base = str_d6[1:] if str_d6.startswith("=") else str_d6
        else:
            desglose_base = "0"

        # =========================================================================
        # EXTRACCIÓN DE LOS VALORES REALES CALCULADOS DEL PERIODO ANTERIOR
        # =========================================================================
        num_e6 = ws_valores.cell(row=row_6, column=5).value or 0
        num_g6 = ws_valores.cell(row=row_6, column=7).value or 0
        num_e8 = ws_valores.cell(row=row_8, column=5).value or 0

        # Convertir a enteros limpios para concatenar sin decimales flotantes como texto
        num_e6 = int(round(num_e6)) if isinstance(num_e6, (int, float)) else 0
        num_g6 = int(round(num_g6)) if isinstance(num_g6, (int, float)) else 0
        num_e8 = int(round(num_e8)) if isinstance(num_e8, (int, float)) else 0

        # =========================================================================
        # DETECCIÓN Y CLONACIÓN ESTRICTA DE LA FÓRMULA DE INTERÉS ORIGINAL
        # =========================================================================
        form_e6_org = ws_formulas.cell(row=row_6, column=5).value
        form_e8_org = ws_formulas.cell(row=row_8, column=5).value

        # =========================================================================
        # RECONSTRUCCIÓN RIGUROSA PRESERVANDO FORMATOS Y AUSENCIA DE FÓRMULAS
        # =========================================================================
        
        # FILA 6: Saldo Inicial extiende analíticamente la cadena sumando los valores numéricos
        ws_formulas.cell(row=row_6, column=4).value = f"={desglose_base}+{num_e6}+{num_g6}+{num_e8}"
        
        # FILA 6 RENDIMIENTO: Conservar la fórmula original exacta sólo si existía (Evita inyectar en 12% y 14%)
        if isinstance(form_e6_org, str) and form_e6_org.startswith("="):
            ws_formulas.cell(row=row_6, column=5).value = form_e6_org
        else:
            ws_formulas.cell(row=row_6, column=5).value = form_e6_org

        ws_formulas.cell(row=row_6, column=6).value = f"=D{row_6}+E{row_6}"
        ws_formulas.cell(row=row_6, column=7).value = ws_formulas.cell(row=row_8, column=7).value
        ws_formulas.cell(row=row_6, column=8).value = f"=F{row_6}+G{row_6}"

        # FILA 8 (Nuevo Mes): Enlace dinámico al Saldo Final de la fila 6 (H6)
        ws_formulas.cell(row=row_8, column=4).value = f"=H{row_6}"
        
        # FILA 8 RENDIMIENTO: Mismo criterio riguroso de replicación
        if isinstance(form_e8_org, str) and form_e8_org.startswith("="):
            ws_formulas.cell(row=row_8, column=5).value = form_e8_org
        else:
            ws_formulas.cell(row=row_8, column=5).value = form_e8_org

        ws_formulas.cell(row=row_8, column=6).value = f"=D{row_8}+E{row_8}"
        ws_formulas.cell(row=row_8, column=7).value = 0  # El nuevo mes en curso se inicializa en 0 ahorros
        ws_formulas.cell(row=row_8, column=8).value = f"=F{row_8}+G{row_8}"

    # 5. Guardar el archivo clonado con su nuevo nombre secuencial
    wb_formulas.save(archivo_salida)
    print(f"¡Éxito total! Archivo generado y guardado como: '{archivo_salida}'")

if __name__ == "__main__":
    # Validar que se haya pasado el argumento por consola
    if len(sys.argv) < 2:
        print("Uso correcto: python calculoIntereses.py <nombre_del_archivo.xlsx>")
        print("Ejemplo: python calculoIntereses.py \"julio_intereses.xlsx\"")
        sys.exit(1)
        
    archivo_input = sys.argv[1]
    generar_reporte_interes_mensual(archivo_input)