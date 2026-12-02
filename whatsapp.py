import os
import sys
import time
import xlwings as xw
import matplotlib.pyplot as plt
import pywhatkit as kit
import pyperclip  # PARCHE DE ESTABILIDAD: Evita que el teclado falle al escribir la ruta

# Diccionario global para mapear las abreviaturas a nombres largos elegantes
MAPEO_MESES = {
    "ene": "Enero", "feb": "Febrero", "mar": "Marzo", "abr": "Abril",
    "may": "Mayo", "jun": "Junio", "jul": "Julio", "ago": "Agosto",
    "sep": "Septiembre", "oct": "Octubre", "nov": "Noviembre", "dic": "Diciembre"
}

def obtener_mes_anterior(texto_mes):
    txt = str(texto_mes).strip().lower()[:3]
    current_month = MAPEO_MESES.get(txt, texto_mes)
    months_list = list(MAPEO_MESES.values())
    current_index = months_list.index(current_month)
    previous_index = (current_index - 1) % len(months_list)
    return months_list[previous_index]

def obtener_mes_elegante(texto_mes):
    txt = str(texto_mes).strip().lower()[:3]
    return MAPEO_MESES.get(txt, texto_mes)

def generar_tarjeta_visual(name, rate, saldo_ini, rendimiento, ahorro_mov, saldo_fin, periodo_nombre, path_salida, 
                           saldo_periodo_anterior, rendimiento_periodo_anterior):
    
    # Si la imagen ya existe, se elimina preventivamente para evitar bloqueos de Windows
    if os.path.exists(path_salida):
        try:
            os.remove(path_salida)
        except Exception as e:
            print(f"⚠️ Aviso al limpiar archivo previo: {e}")
    
    fig, ax = plt.subplots(figsize=(6, 5), dpi=200)
    fig.patch.set_facecolor('#1F497D') 
    ax.set_facecolor('#1F497D')
    ax.axis('off')
    
    from datetime import date

    # Obtiene el año como un número entero (int)
    ano_actual = date.today().year
    print(ano_actual) 
    
    p1, p2 = [p.strip() for p in periodo_nombre.split("-")]
    
    p0 = obtener_mes_anterior(p1)
    
    # Textos principales escalados (Tus modificaciones guardadas)
    plt.text(0.5, 0.90, "REPORTE MENSUAL DE RENDIMIENTO", color='white', fontsize=16, fontweight='bold', ha='center')
    plt.text(0.5, 0.81, f"{p1} {ano_actual}", color='#A6C1EE', fontsize=14, ha='center')
    
    plt.text(0.5, 0.72, f"Inversionista: {name}", color='white', fontsize=16, fontweight='bold', ha='center')
    
    # Valores intermedios
    plt.text(0.1, 0.62, "Saldo del Periodo Anterior:", color='white', fontsize=12)
    plt.text(0.9, 0.62, f"${saldo_periodo_anterior:,.0f}", color='white', fontsize=16, ha='right')
    
    plt.text(0.1, 0.55, f"Rendimiento Mensual de {p0}:", color='#40FF40', fontsize=12)
    plt.text(0.9, 0.55, f"+ ${rendimiento_periodo_anterior:,.0f}", color='#40FF40', fontsize=16, ha='right')
    
    # Bloque dinámico: Ahorro Verde / Retiro Rojo
    y_linea_corte = 0.48
    if ahorro_mov > 0:
        plt.text(0.1, 0.48, f"Ahorro de {p0}:", color='#FFFFFF', fontsize=12)
        plt.text(0.9, 0.48, f"+ ${ahorro_mov:,.0f}", color='#FFFFFF', fontsize=16, ha='right')
        y_linea_corte = y_linea_corte-0.06
    elif ahorro_mov < 0:
        plt.text(0.1, 0.48, f"Retiro de {p0}:", color='#FFFFFF', fontsize=12)
        plt.text(0.9, 0.48, f"- ${abs(ahorro_mov):,.0f}", color='#FFFFFF', fontsize=16, ha='right')
        y_linea_corte = y_linea_corte-0.06
    
    ax.plot([0.1, 0.9], [y_linea_corte, y_linea_corte], color='#A6C1EE', lw=1.2)
    
    # Valores intermedios
    plt.text(0.1, y_linea_corte-0.1, f"Saldo Inicial de {p1}:", color='white', fontsize=13)
    plt.text(0.9, y_linea_corte-0.1, f"${saldo_ini:,.0f}", color='white', fontsize=16, ha='right')
    
    plt.text(0.1, y_linea_corte-0.2, f"Rendimiento Mensual Esperado:", color='#FFFFFF', fontsize=13, fontweight='bold')
    plt.text(0.9, y_linea_corte-0.2, f"+ ${rendimiento:,.0f}", color='#FFFFFF', fontsize=16, fontweight='bold', ha='right')

    ax.plot([0.1, 0.9], [y_linea_corte-0.27, y_linea_corte-0.27], color='#A6C1EE', lw=1.2)
    
    # Resultado Final: Blanco destacado en negrita y más grande
    plt.text(0.1, y_linea_corte-0.35, f"Saldo al Final de {p1}:", color='#FFFFFF', fontsize=13, fontweight='bold')
    plt.text(0.9, y_linea_corte-0.35, f"${saldo_fin:,.0f}", color='#FFFFFF', fontsize=16, fontweight='bold', ha='right')
    
    plt.xlim(0, 1)
    plt.ylim(0, 1)
    plt.tight_layout()
    
    os.makedirs(os.path.dirname(path_salida), exist_ok=True)
    plt.savefig(path_salida, facecolor=fig.get_facecolor(), edgecolor='none', bbox_inches='tight')
    plt.close()

def enviar_mensaje(excel_datos, es_prueba):
    if not os.path.exists(excel_datos):
        print(f"❌ Error: No se encuentra el archivo de Excel '{excel_datos}'.")
        return

    print(f"🔄 [XLWINGS] Conectando con Excel y forzando recálculo global de fórmulas...")
    
    app = xw.App(visible=False)
    book = app.books.open(os.path.abspath(excel_datos))
    sheet = book.sheets.active

    app.calculate()
    
    max_row = sheet.range('B' + str(sheet.cells.last_cell.row)).end('up').row
    if max_row < 5:
        max_row = 100

    print(f"🚀 [TEST ACTIVO] Procesando datos leídos en tiempo real por el motor de Excel...")
    time.sleep(1)
    
    coincidencia_encontrada = False
    
    row = 1
    while row <= max_row:
        celda_b = str(sheet.range((row, 2)).value or '').strip().lower()
        
        if celda_b not in ['alias', 'inversionista']:
            row += 1
            continue

        row_datos_viejos = row + 1
        row_encabezado_nuevo = row + 2
        row_datos_nuevos = row + 3

        alias_str = str(sheet.range((row_datos_viejos, 2)).value or '').strip()
        name = str(sheet.range((row_datos_viejos, 3)).value or '').strip()
        
        if not name or name.lower() in ['none', '']:
            row = row_datos_nuevos + 1
            continue

        # --- CORRECCIÓN AQUÍ: Filtro inclusivo flexible usando minúsculas ---
        nombre_normalizado = name.lower()
        

        if es_prueba:
            print(f"⚠️ MODO PRUEBA: Se detectó el nombre '{name}' (alias: '{alias_str}'). No se enviará mensaje real.")
            # Definimos quiénes califican como "Gerar", "Ma" o "Pa" basándonos en cómo se llamen en tu Excel
            es_gerar = "gustavo" == nombre_normalizado or "gustavo" == nombre_normalizado
            #es_ma = "soco" in nombre_normalizado or "socorro" in nombre_normalizado or "ma" == nombre_normalizado
            #es_pa = "gustavo" in nombre_normalizado or "pa" == nombre_normalizado
        
            if not (es_gerar):# or es_ma or es_pa):
                row = row_datos_nuevos + 1
                continue
            
        coincidencia_encontrada = True
        
        # Lectura de los importes reales calculados por Excel
        saldo_ini = round(float(sheet.range((row_datos_nuevos, 4)).value or 0.0), 2)
        rendimiento = round(float(sheet.range((row_datos_nuevos, 5)).value or 0.0), 2)
        saldo_fin = round(float(sheet.range((row_datos_nuevos, 6)).value or 0.0), 2)
        saldo_periodo_anterior = round(float(sheet.range((row_datos_viejos, 4)).value or 0.0), 2)
        rendimiento_periodo_anterior = round(float(sheet.range((row_datos_viejos, 5)).value or 0.0), 2)
        
        # Lectura de la columna 7 para el movimiento de ahorro o retiro del mes
        ahorro_mov = round(float(sheet.range((row_datos_viejos, 7)).value or 0.0), 2)
        
        rate_str = str(sheet.range((row, 1)).value or '').strip()
        
        val = sheet.range((row_datos_viejos, 9)).value
        phone = str(int(val) if isinstance(val, (int, float)) else (val or '')).strip()
        periodo_nombre = str(sheet.range((row_encabezado_nuevo, 4)).value or 'Julio - Agosto').strip()
        
        if '\n' in periodo_nombre:
            periodo_nombre = periodo_nombre.split('\n')[-1].strip()
        else:
            periodo_nombre = periodo_nombre.replace('Saldo inicial', '').strip()

        # Conversión elegante a nombres de meses largos
        if "-" in periodo_nombre:
            p1, p2 = [p.strip() for p in periodo_nombre.split("-")]
            p0 = obtener_mes_anterior(p1)
            periodo_elegante = f"{obtener_mes_elegante(p1)} - {obtener_mes_elegante(p2)}"
            mes_inicio_elegante = obtener_mes_elegante(p1)
            mes_fin_elegante = obtener_mes_elegante(p2)
        else:
            periodo_elegante = periodo_nombre
            mes_inicio_elegante = obtener_mes_elegante(p1)
            mes_fin_elegante = obtener_mes_elegante(periodo_nombre)

        if not phone or phone in ["", "None"]:
            print(f"❌ Error: {name} no tiene un número telefónico asignado en el Excel.")
            row = row_datos_nuevos + 1
            continue
            
        if not phone.startswith('52') and len(phone) == 10:
            phone = "+52"+str(phone)
        elif not phone.startswith('+'):
            phone = "+"+str(phone)

        # TU LÓGICA DE LIMPIEZA DE SLUG ORIGINAL INTACTA
        periodo_slug = periodo_nombre.replace(" ", "").replace("-", "_").replace("\n","_").replace("SaldoInicial","")
        nombre_archivo_img = f"tarjetas_rendimiento/{name.replace(' ', '_')}_{periodo_slug}.png"
        img_path = os.path.abspath(nombre_archivo_img)
        
        # Generar tarjeta visual
        generar_tarjeta_visual(name, rate_str, saldo_ini, rendimiento, ahorro_mov, saldo_fin, periodo_elegante, img_path,
                               saldo_periodo_anterior,rendimiento_periodo_anterior)
        
        # Formatear el mensaje en Negritas usando asteriscos (*texto*) (Tus modificaciones incorporadas)
        mensaje = (
            f"Hola {alias_str}, inicias el periodo de *{mes_inicio_elegante}* con un saldo de *${saldo_ini:,.0f}* "
            f"y el rendimiento esperado es el siguiente: *${rendimiento:,.0f}*.\n\n"
            f"El saldo al final del mes de {mes_inicio_elegante.lower()} sería de *${saldo_fin:,.0f}*."
        )
        
        print(f"📋 DATOS VIVOS DE EXCEL -> Inversionista: {name} | Saldo Periodo Anterior: ${saldo_periodo_anterior:,.0f} | Rendimiento Periodo Anterior: ${rendimiento_periodo_anterior:,.0f}"
              f" | Saldo Inicial: ${saldo_ini:,.0f} | Rendimiento: ${rendimiento:,.0f} | Saldo Final: ${saldo_fin:,.0f}"
              f" | Ahorro/Retiro: ${ahorro_mov:,.0f} | Periodo: {periodo_elegante} | Teléfono: {phone}")
        print(f"📱 Despachando prueba automatizada a: {name} ({phone})...")
        try:
            print(img_path)
            
            # PARCHE DEFINITIVO: Cargamos la ruta directo al portapapeles global de Windows antes de lanzar la automatización.
            pyperclip.copy(img_path)
            
            # Tus pausas físicas conservadas (8 segundos de estabilidad)
            time.sleep(8)
            
            # Lanzamos con tiempos estables calibrados para WhatsApp Web
            kit.sendwhats_image(phone, img_path, caption=mensaje, wait_time=25, tab_close=False, close_time=6)
            print(f"✅ ¡Prueba ejecutada con éxito para {name}!")
        except Exception as e:
            print(f"❌ Error al enviar el WhatsApp: {e}")
        
        row = row_datos_nuevos + 1
            
    book.close()
    app.quit()

    if not coincidencia_encontrada:
        print("⚠️ No se encontró ningún registro que se llame exactamente 'Gerar', 'Ma' o 'Pa' en la base de datos.")

if __name__ == "__main__":
    if len(sys.argv) >= 2:
        archivo_objetivo = sys.argv[1]
        if(len(sys.argv) >= 3):
            es_prueba = True if str(sys.argv[2].lower()) == "prueba" else False
            print(sys.argv[2].lower())
            print(es_prueba)
        else:
            es_prueba = False

    enviar_mensaje(archivo_objetivo, es_prueba)