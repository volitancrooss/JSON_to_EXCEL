import pandas as pd
import json
import os

RUTA_JSON_ENTRADA = 'datos_de_informe.json'
RUTA_EXCEL_SALIDA = 'Informe_API_Convertido.xlsx'


def crear_json_de_ejemplo():
    datos_ejemplo = [
        {"id": 1, "nombre": "Producto A", "precio": 10.50, "disponible": True, "categoria": "Electrónica"},
        {"id": 2, "nombre": "Producto B", "precio": 5.99, "disponible": False, "categoria": "Alimentos"},
        {"id": 3, "nombre": "Producto C", "precio": 25.00, "disponible": True, "categoria": "Hogar"},
        {"id": 4, "nombre": "Producto D", "precio": 100.00, "disponible": True, "categoria": "Electrónica"}
    ]
    
    api_response_simulada = {
        "status": "success",
        "total_items": len(datos_ejemplo),
        "productos": datos_ejemplo  
    }
    
    try:
        with open(RUTA_JSON_ENTRADA, 'w', encoding='utf-8') as f:
            json.dump(api_response_simulada, f, indent=4, ensure_ascii=False)
        print(f"✅ Archivo JSON de ejemplo ('{RUTA_JSON_ENTRADA}') creado para la prueba.")
    except Exception as e:
        print(f"Error al crear el archivo JSON de ejemplo: {e}")


def generar_excel_desde_json(ruta_json, ruta_excel, clave_principal='productos'):
    
    
    print(f"\n--- Iniciando conversión de '{ruta_json}' a '{ruta_excel}' ---")
    
    try:
        with open(ruta_json, 'r', encoding='utf-8') as f:
            datos = json.load(f)
            
    except FileNotFoundError:
        print(f"❌ ERROR: El archivo JSON no se encuentra en la ruta: {ruta_json}")
        return
    except json.JSONDecodeError:
        print(f"❌ ERROR: No se pudo decodificar el archivo JSON. Verifica que el formato sea válido.")
        return
    except Exception as e:
        print(f"❌ ERROR: Ocurrió un error al cargar el JSON: {e}")
        return

    datos_para_df = []
    
    if isinstance(datos, dict) and clave_principal in datos:
        datos_para_df = datos[clave_principal]
        print(f"-> Extrayendo datos de la clave principal: '{clave_principal}'")
    elif isinstance(datos, list):
        datos_para_df = datos
        print("-> El JSON es una lista directa de registros.")
    else:
        print("-> Estructura JSON no estándar (no es lista directa ni usa la clave principal). Intentando usar el diccionario completo.")
        datos_para_df = datos

    if not datos_para_df:
        print("❌ ERROR: No se encontraron datos para procesar o la estructura JSON es incompatible.")
        return
        
    try:
        df = pd.json_normalize(datos_para_df)
    except Exception as e:
        print(f"❌ ERROR: No se pudo convertir la estructura a DataFrame. Revisar los datos. Error: {e}")
        return

    try:
        
        df.to_excel(ruta_excel, index=False, engine='openpyxl')
        
        print(f"\n✅ ÉXITO: El informe Excel se ha generado correctamente.")
        print(f"   Archivo creado: {os.path.abspath(ruta_excel)}")
        print(f"   Total de registros exportados: {len(df)}")
        
    except Exception as e:
        print(f"❌ ERROR: Ocurrió un error al escribir el archivo Excel: {e}")


if __name__ == "__main__":
    
    # 1. Crea el JSON de ejemplo si no existe
    if not os.path.exists(RUTA_JSON_ENTRADA):
        crear_json_de_ejemplo()

   
    generar_excel_desde_json(
        ruta_json=RUTA_JSON_ENTRADA, 
        ruta_excel=RUTA_EXCEL_SALIDA,
        clave_principal='productos' 
    )