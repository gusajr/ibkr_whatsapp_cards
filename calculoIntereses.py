import sys
import os
import openpyxl

def calcular_siguiente_rango_meses(texto_original):
    """
    Toma un texto como 'Saldo inicial\nMay-Jun' o 'Jun-Jul' y avanza ambos meses de forma dinámica.
    Ejemplo: 'May-Jun' -> 'Jun-Jul'
             'Jun-Jul' -> 'Jul-Ago'
    """
    if not texto_original or not isinstance(texto_original, str):
        return texto_original
        
    # Lista circular de meses cortos tal como aparecen en tus encabezados
    meses_cortos = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    
    # Intentar buscar un patrón tipo 'Mes-Mes' dentro del texto (incluso con saltos de línea)
    lineas = texto_original.split('\n')
    linea_a_cambiar = lineas[-1] # Normalmente el rango está en la última línea o es la cadena completa
    
    if "-" in linea_a_cambiar:
        partes = linea_a_cambiar.split("-")
        if len(partes) == 2:
            mes_ini_org = partes[0].strip().capitalize()
            mes_fin_org = partes[1].strip().capitalize()
            
            # Avanzar dinámicamente en la lista circular
            if mes_ini_org in meses_cortos and mes_fin_org in meses_cortos:
                idx_ini = (meses_cortos.index(mes_ini_org) + 1) % 12
                idx_fin = (meses_cortos.index(mes_fin_org) + 1) % 12
                
                nueva_linea_rango = f"{meses_cortos[idx_ini]}-{meses_cortos[idx_fin]}"
                
                # Reconstruir el texto si tenía un prefijo como 'Saldo inicial\n'
                lineas[-1] = nueva_linea_rango
                return '\n'.join(lineas)
                
    return texto_original

def obtener_siguiente_mes_archivo(mes_actual):
    meses_ciclo = {
        "ene": "febrero", "feb": "marzo", "mar": "abril", "abr": "mayo", "may": "junio", "jun": "julio",
        "jul": "agosto", "ago": "septiembre", "sep": "octubre", "oct": "noviembre", "nov": "diciembre", "dic": "enero",
        "enero": "agosto", "julio": "agosto", "agosto": "septiembre", "diciembre": "enero"
    }
    mes_clean = mes_actual.lower().strip()
    return meses_ciclo.get(mes_clean, "siguiente")

def generar_reporte_interes_mensual(archivo_entrada):
    if not os.path.exists(archivo_entrada):
        print(f"Error: El archivo '{archivo_entrada}' no existe.")
        return

    # 1. Determinar el nombre del archivo de salida dinámicamente por el argumento
    nombre_base, ext = os.path.splitext(archivo_entrada)
    nombre_base_lower = nombre_base.lower()
    
    mes_origen = "julio" 
    for m in ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]:
        if m in nombre_base_lower:
            mes_origen = m
            break
            
    mes_destino = obtener_siguiente_mes_archivo(mes_origen)
    archivo_salida = f"{mes_destino}_intereses{ext}"

    print(f"Detectado mes origen: '{mes_origen}'. Generando reporte automático para: '{mes_destino}'...")

    # 2. Cargar el archivo en modo VALORES (data_only=True) para extraer números consolidados
    wb_valores = openpyxl.load_workbook(archivo_entrada, data_only=True)
    ws_valores = wb_valores.active

    # 3. Cargar el archivo en modo FÓRMULAS (data_only=False) para clonar el texto y formato intactos
    wb_formulas = openpyxl.load_workbook(archivo_entrada, data_only=False)
    ws_formulas = wb_formulas.active
    ws_formulas.title = f"{mes_destino}Interes"

    max_row = ws_formulas.max_row
    
    isManual = False

    # 4. Procesar iterativamente el documento en bloques de 4 filas partiendo de la fila 5
    for start_row in range(5, max_row + 1, 4):
        row_5 = start_row
        row_6 = start_row + 1
        row_7 = start_row + 2
        row_8 = start_row + 3
        
        val_tasa = ws_valores.cell(row=row_5, column=1).value
        tasa_str = str(val_tasa).strip() if val_tasa is not None else ""
        
        if tasa_str in ['14%', '12%', '14.0%', '12.0%', '0.14', '0.12']:
            isManual = True

        if row_8 > max_row:
            break

        # =========================================================================
        # ACTUALIZACIÓN 100% DINÁMICA DE LOS PERIODOS DE TIEMPO
        # =========================================================================
        h1_cell = ws_formulas.cell(row=row_5, column=4)
        if h1_cell.value:
            # Lee el valor que tenga (ej. 'Saldo inicial\nMay-Jun') y lo avanza dinámicamente a 'Saldo inicial\nJun-Jul'
            h1_cell.value = calcular_siguiente_rango_meses(h1_cell.value)

        h2_cell = ws_formulas.cell(row=row_7, column=4)
        if h2_cell.value:
            # Lee el valor que tenga (ej. 'Jun-Jul') y lo avanza dinámicamente a 'Jul-Ago'
            h2_cell.value = calcular_siguiente_rango_meses(h2_cell.value)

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
        # ws_formulas.cell(row=row_6, column=4).value = f"={desglose_base}+{num_e6}+{num_g6}+{num_e8}"
        ws_formulas.cell(row=row_6, column=4).value = f"={desglose_base}+{num_e6}+{num_g6}"
        
        # FILA 6 RENDIMIENTO
        ws_formulas.cell(row=row_6, column=5).value = form_e6_org
        
        if(isManual):
            ws_formulas.cell(row=row_6, column=5).value = num_e8

        ws_formulas.cell(row=row_6, column=6).value = f"=D{row_6}+E{row_6}"
        ws_formulas.cell(row=row_6, column=7).value = ws_formulas.cell(row=row_8, column=7).value
        ws_formulas.cell(row=row_6, column=8).value = f"=F{row_6}+G{row_6}"

        # FILA 8 (Nuevo Mes): Enlace dinámico al Saldo Final de la fila 6 (H6)
        ws_formulas.cell(row=row_8, column=4).value = f"=H{row_6}"
        
        # FILA 8 RENDIMIENTO
        ws_formulas.cell(row=row_8, column=5).value = form_e8_org

        ws_formulas.cell(row=row_8, column=6).value = f"=D{row_8}+E{row_8}"
        ws_formulas.cell(row=row_8, column=7).value = 0  
        ws_formulas.cell(row=row_8, column=8).value = f"=F{row_8}+G{row_8}"

    # 5. Guardar el archivo clonado con su nuevo nombre secuencial
    wb_formulas.save(archivo_salida)
    print(f"¡Éxito total! Archivo generado y guardado de manera dinámica como: '{archivo_salida}'")

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso correcto: python calculoIntereses.py <nombre_del_archivo.xlsx>")
        sys.exit(1)
        
    archivo_input = sys.argv[1]
    generar_reporte_interes_mensual(archivo_input)