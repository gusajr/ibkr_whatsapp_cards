import os
import csv
import time
import matplotlib.pyplot as plt
import pywhatkit as kit  # Recuerda: pip install pywhatkit matplotlib pandas openpyxl

# 1. FILTRADO EXCLUSIVO DEL ARCHIVO ORIGINAL
def parse_original_csv(file_path):
    with open(file_path, 'r', encoding='utf-8') as f:
        reader = list(csv.reader(f))
    
    investor_records = {}
    phone_map = {}
    blocks = [(1, 8, "10%"), (10, 17, "13%"), (19, 26, "14%")]
    
    for r in range(5, len(reader)):
        row = reader[r]
        for col_start, col_end, rate_label in blocks:
            if len(row) > col_start + 1 and row[col_start+1] != '' and row[col_start+1] != 'Inversionista':
                name = row[col_start+1].strip()
                
                # --- AQUÍ LIMITAMOS LA PRUEBA ÚNICAMENTE A GUSTAVO ---
                if "Gerar" not in name:
                    continue
                    
                alias = row[col_start].strip()
                headers = [h.strip() for h in reader[4][col_start:col_end+1]]
                saldo_final = ""
                if "Saldo al final del periodo" in headers:
                    saldo_final = row[col_start + headers.index("Saldo al final del periodo")].strip()
                elif "Total" in headers:
                    saldo_final = row[col_start + headers.index("Total")].strip()
                    
                phone = row[col_start+7].strip() if len(row) > col_start + 7 else ""
                
                key = (rate_label, name)
                if phone:
                    phone_map[key] = phone
                
                if key not in investor_records:
                    investor_records[key] = []
                investor_records[key].append({'alias': alias, 'name': name, 'saldo_final': saldo_final})
                
    return investor_records, phone_map

# 2. GENERADOR DE LA TARJETA VISUAL DE PRUEBA
def generate_visual_card(name, rate, saldo_ini, rendimiento, saldo_fin, output_path):
    fig, ax = plt.subplots(figsize=(6, 4), dpi=200)
    fig.patch.set_facecolor('#1F497D') # Fondo azul oscuro
    ax.set_facecolor('#1F497D')
    ax.axis('off')
    
    plt.text(0.5, 0.85, "PRUEBA DE RENDIMIENTO AUTOMATIZADA", color='white', fontsize=12, fontweight='bold', ha='center')
    plt.text(0.5, 0.76, "Periodo Test: Junio - Julio", color='#A6C1EE', fontsize=10, ha='center')
    
    plt.text(0.1, 0.58, f"Inversionista: {name}", color='white', fontsize=11, fontweight='bold')
    plt.text(0.1, 0.50, f"Esquema de Rendimiento: {rate} anual", color='#A6C1EE', fontsize=9)
    
    ax.plot([0.1, 0.9], [0.44, 0.44], color='#A6C1EE', lw=1)
    
    plt.text(0.1, 0.32, "Saldo Inicial (Junio):", color='white', fontsize=10)
    plt.text(0.9, 0.32, f"${saldo_ini:,.2f}", color='white', fontsize=10, ha='right')
    
    plt.text(0.1, 0.22, "Rendimiento Mensual:", color='#55FF55', fontsize=10, fontweight='bold')
    plt.text(0.9, 0.22, f"+ ${rendimiento:,.2f}", color='#55FF55', fontsize=10, fontweight='bold', ha='right')
    
    ax.plot([0.1, 0.9], [0.16, 0.16], color='#A6C1EE', lw=1)
    
    plt.text(0.1, 0.06, "Saldo al Final del Periodo:", color='white', fontsize=11, fontweight='bold')
    plt.text(0.9, 0.06, f"${saldo_fin:,.2f}", color='#FFFF55', fontsize=12, fontweight='bold', ha='right')
    
    plt.xlim(0, 1)
    plt.ylim(0, 1)
    plt.tight_layout()
    
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    plt.savefig(output_path, facecolor=fig.get_facecolor(), edgecolor='none', bbox_inches='tight')
    plt.close()

# 3. EJECUCIÓN DEL TEST
def main():
    csv_file = "julioInteres.xlsx - Sheet1.csv" # Asegúrate de que el archivo esté en la misma carpeta
    records, phone_map = parse_original_csv(csv_file)
    
    print("🚀 Iniciando PRUEBA ÚNICA para GERARDO...")
    print("Por favor, asegúrate de tener WhatsApp Web ya iniciado en tu navegador principal.")
    time.sleep(3)
    
    for key, entries in records.items():
        rate_str, name = key
        rate_val = float(rate_str.replace('%','')) / 100.0
        latest = entries[-1]
        phone = phone_map.get(key, '').strip().replace('.0','')
        
        if not phone.startswith('52') and len(phone) == 10:
            phone = "+52" + phone
        elif not phone.startswith('+'):
            phone = "+" + phone

        try:
            saldo_inicial = float(latest['saldo_final'].replace(',','').replace('$','').strip())
        except:
            saldo_inicial = 0.0
            
        rendimiento = round(saldo_inicial * rate_val / 12.0)
        saldo_final = saldo_inicial + rendimiento
        
        # Generar ruta absoluta de la imagen (requerido por WhatsApp)
        img_path = os.path.abspath(f"tarjetas_rendimiento/{name.replace(' ', '_')}_Jun_Jul.png")
        generate_visual_card(name, rate_str, saldo_inicial, rendimiento, saldo_final, img_path)
        
        mensaje = f"Hola {name}, esta es una prueba de envío automatizado de rendimientos. Saldo Inicial: ${saldo_inicial:,.2f} -> Rendimiento ganado: ${rendimiento:,.2f} -> Saldo Estimado Final: ${saldo_final:,.2f}."
        
        print(f"Abriendo chat de WhatsApp para: {name} ({phone})...")
        try:
            # wait_time=15 abre el navegador y espera 15 segundos a que cargue la interfaz antes de presionar enviar.
            kit.sendwhats_image(phone, img_path, caption=mensaje, wait_time=15, tab_close=True, close_time=3)
            print("✅ ¡Prueba ejecutada con éxito! Revisa tu WhatsApp.")
        except Exception as e:
            print(f"❌ Error en la prueba automatizada: {e}")

if __name__ == "__main__":
    main()