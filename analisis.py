"""
Script de Diagnóstico - Inspección de Estructura de Excel
"""

import pandas as pd
import os
import glob

print("\n" + "="*80)
print("DIAGNÓSTICO DE ARCHIVO EXCEL")
print("="*80 + "\n")

# Buscar archivo Excel
current_dir = os.path.dirname(os.path.abspath(__file__))
if not current_dir:
    current_dir = os.getcwd()

excel_files = glob.glob(os.path.join(current_dir, "*.xlsx"))
excel_files = [f for f in excel_files if not os.path.basename(f).startswith('~$')]

if not excel_files:
    print("❌ No se encontró archivo Excel")
    input("Presiona ENTER para salir...")
    exit(1)

EXCEL_FILE = excel_files[0]
print(f"📂 Analizando: {os.path.basename(EXCEL_FILE)}\n")

# Probar diferentes configuraciones
print("="*80)
print("PROBANDO DIFERENTES CONFIGURACIONES DE CARGA")
print("="*80 + "\n")

for skip in range(0, 15):
    try:
        df = pd.read_excel(EXCEL_FILE, sheet_name=0, skiprows=skip, engine='openpyxl')
        
        print(f"\n{'─'*80}")
        print(f"⚙️  CONFIGURACIÓN: skiprows={skip}")
        print(f"{'─'*80}")
        print(f"📊 Forma del DataFrame: {df.shape[0]} filas x {df.shape[1]} columnas")
        print(f"\n📋 COLUMNAS DETECTADAS:")
        for i, col in enumerate(df.columns, 1):
            print(f"   {i:2d}. {col}")
        
        print(f"\n📄 PRIMERAS 5 FILAS:")
        print(df.head(5).to_string())
        
        # Buscar columna que podría ser empresa
        empresa_keywords = ['empresa', 'titular', 'minero', 'nombre', 'razon']
        empresa_col = None
        for col in df.columns:
            if any(keyword in str(col).lower() for keyword in empresa_keywords):
                empresa_col = col
                break
        
        if empresa_col:
            print(f"\n✅ Posible columna de empresa: '{empresa_col}'")
            print(f"   Primeros valores:")
            for val in df[empresa_col].head(3).values:
                print(f"   - {val}")
        
        print("\n" + "="*80)
        
        # Si encontramos datos válidos, guardamos la configuración
        if df.shape[0] > 10 and df.shape[1] > 10:
            print(f"\n💡 RECOMENDACIÓN: Usar skiprows={skip}")
            
            # Guardar información para referencia
            with open('columnas_detectadas.txt', 'w', encoding='utf-8') as f:
                f.write(f"Configuración óptima: skiprows={skip}\n\n")
                f.write("Lista de columnas:\n")
                for i, col in enumerate(df.columns, 1):
                    f.write(f"{i}. {col}\n")
            
            print(f"📝 Información guardada en: columnas_detectadas.txt")
            break
            
    except Exception as e:
        print(f"\n❌ Error con skiprows={skip}: {e}")
        continue

print("\n" + "="*80)
print("DIAGNÓSTICO COMPLETADO")
print("="*80)
print("\n💡 SIGUIENTE PASO:")
print("   Revisa el archivo 'columnas_detectadas.txt' y comparte su contenido")
print("   para que pueda ajustar el código de análisis correctamente.")
input("\nPresiona ENTER para salir...")