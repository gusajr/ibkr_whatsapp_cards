import os
import time
import openpyxl
import matplotlib.pyplot as plt
import pywhatkit as kit

def generar_tarjeta_visual(name, rate, saldo_ini, rendimiento, saldo_fin, periodo_nombre, path_salida):
    # Aumentamos ligeramente el tamaño vertical de la figura (4.5) para dar espacio a letras más grandes
    fig, ax = plt.subplots(figsize=(6, 4.5), dpi=200)
    fig.patch.set_facecolor('#1F497D') 
    ax.set_facecolor('#1F497D')
    ax.axis('off')
    
    # --- TEXTOS CON TIPOGRAFÍA AGRANDADA (Perfecto para adultos mayores) ---
    plt.text(0.5, 0.88, "REPORTE MENSUAL DE RENDIMIENTO", color='white', fontsize=13, fontweight='bold', ha='center')
    plt.text(0.5, 0.79, f"Periodo: {periodo_nombre}", color='#A6C1EE', fontsize=11, ha='center')
    
    plt.text(0.1, 0.61, f"Inversionista: {name}", color='white', fontsize=13, fontweight='bold')
    plt.text(0.1, 0.52, f"Esquema de Rendimiento: {rate} anual", color='#A6C1EE', fontsize=10)
    
    ax.plot([0.1, 0.9], [0.45, 0.45], color='#A6C1EE', lw=1.2)
    
    # Datos financieros con tipografía aumentada y alto contraste
    plt.text(0.1, 0.32, "Saldo Inicial del Periodo:", color='white', fontsize=11)
    plt.text(0.9, 0.32, f"${saldo_ini:,.2f}", color='white', fontsize=11, ha='right')
    
    # Verde más brillante (#40FF40) y letra más grande para la ganancia
    plt.text(0.1, 0.21, "Rendimiento Mensual:", color='#40FF40', fontsize=11, fontweight='bold')
    plt.text(0.9, 0.21, f"+ ${rendimiento:,.2f}", color='#40FF40', fontsize=11, fontweight='bold', ha='right')
    
    ax.plot([0.1, 0.9], [0.15, 0.15], color='#A6C1EE', lw=1.2)
    
    # Saldo final destacado en tamaño grande (14) para máxima legibilidad
    plt.text(0.1, 0.05, "Saldo al Final del Periodo:", color='white', fontsize=12, fontweight='bold')
    plt.text(0.9, 0.05, f"${saldo_fin:,.2f}", color='#FFFF40', fontsize=14, fontweight='bold', ha='right')
    
    plt.xlim(0, 1)
    plt.ylim(0, 1)
    plt.tight_layout()
    
    os.makedirs(os.path.dirname(path_salida), exist_ok=True)
    plt.savefig(path_salida, facecolor=fig.get_facecolor(), edgecolor='none', bbox_inches='tight')
    plt.close()

def enviar_prueba_gerar(excel_datos):
    if not os.path.exists(excel_datos):
        print("❌ Error: No se encuentra la base de datos interna. Ejecuta primero el Trabajo 1.")
        return
        
    wb = openpyxl.load_workbook(excel_datos, data_only=True)
    ws = wb.active
    
    print("🚀 [TEST ACTIVO] Despachando formato de letra grande exclusivamente para GERAR...")
    print("⚠️ Recuerda verificar que WhatsApp Web esté activo en tu pantalla principal.")
    time.sleep(3)
    
    coincidencia_encontrada = False
    
    for row in range(2, ws.max_row + 1):
        rate_str = str(ws.cell(row=row, column=1).value or '').strip()
        name = str(ws.cell(row=row, column=2).value or '').strip()
        
        # Filtro estricto: Si no es exactamente "Gerar", lo brincamos
        if name != "Gerar":
            continue
            
        coincidencia_encontrada = True
        
        # Extraer montos y aplicar ROUND para limpiar fracciones flotantes decimales infinitas
        saldo_ini = round(float(ws.cell(row=row, column=3).value or 0.0), 2)
        rendimiento = round(float(ws.cell(row=row, column=4).value or 0.0), 2)
        saldo_fin = round(float(ws.cell(row=row, column=5).value or 0.0), 2)
        
        phone = str(ws.cell(row=row, column=6).value or '').strip()
        periodo_nombre = str(ws.cell(row=row, column=7).value or 'Junio - Julio').strip()
        
        if not phone or phone in ["", "None"]:
            print(f"❌ Error: Gerar no tiene un número telefónico asignado en el Excel.")
            break
            
        if not phone.startswith('52') and len(phone) == 10:
            phone = "+52" + phone
        elif not phone.startswith('+'):
            phone = "+" + phone

        periodo_slug = periodo_nombre.replace(" ", "")
        nombre_archivo_img = f"tarjetas_rendimiento/{name.replace(' ', '_')}_{periodo_slug}.png"
        img_path = os.path.abspath(nombre_archivo_img)
        
        # Generar imagen con la data redondeada y letra grande
        generar_tarjeta_visual(name, rate_str, saldo_ini, rendimiento, saldo_fin, periodo_nombre, img_path)
        
        # Redactar mensaje de WhatsApp con formato numérico limpio redondeado
        mes_inicio = periodo_nombre.split(" - ")[0].lower()
        mensaje = (f"Hola {name}, inicias el mes de {mes_inicio} con un saldo de ${saldo_ini:,.2f} "
                   f"y el rendimiento esperado es el siguiente: ${rendimiento:,.2f}, dando un saldo final de ${saldo_fin:,.2f}.")
        
        print(f"📱 Despachando prueba automatizada a: {name} ({phone})...")
        try:
            kit.sendwhats_image(phone, img_path, caption=mensaje, wait_time=15, tab_close=True, close_time=4)
            print(f"✅ ¡Prueba ejecutada con éxito para {name} con el formato de letra grande!")
        except Exception as e:
            print(f"❌ Error al enviar el WhatsApp: {e}")
            
    if not coincidencia_encontrada:
        print("⚠️ No se encontró ningún registro que se llame exactamente 'Gerar' en la base de datos.")

if __name__ == "__main__":
    enviar_prueba_gerar(".datos_envio_internos.xlsx")