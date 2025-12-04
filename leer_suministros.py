import pandas as pd
import os

# --- CONFIGURACIÓN ---
# Nombre del archivo que vamos a leer.
# Python lo buscará en la misma carpeta donde ejecutes el script.
NOMBRE_ARCHIVO = 'SGC.txt'

# --- CÓDIGO PRINCIPAL ---
print("--- Iniciando el Lector de Suministros SGC ---")

# Comprobamos si el archivo existe en la carpeta actual
if not os.path.exists(NOMBRE_ARCHIVO):
    print(f"\n[ERROR] ¡No encuentro el archivo '{NOMBRE_ARCHIVO}'!")
    print("Por favor, asegúrate de que has copiado el archivo SGC.txt en la misma carpeta que este script.")
else:
    try:
        # Usamos pandas para leer el archivo. Le decimos que el separador es '|'
        # Esto convierte tu archivo de texto en una tabla de datos (DataFrame)
        df_suministros = pd.read_csv(NOMBRE_ARCHIVO, delimiter='|', encoding='utf-8')

        print(f"\n¡Éxito! Se ha leído el archivo '{NOMBRE_ARCHIVO}' correctamente.")
        
        # Verificamos si la columna 'Número' existe
        if 'Número' in df_suministros.columns:
            # Mostramos el número total de registros (filas) encontrados
            total_registros = len(df_suministros)
            print(f"Se encontraron {total_registros} registros de suministros.")

            # Mostramos los primeros 5 números de suministro para verificar
            print("\nAquí tienes un vistazo a los primeros 5 suministros:")
            print(df_suministros['Número'].head())
        else:
            print("[ERROR] No se encontró la columna 'Número'. Revisa el formato del archivo SGC.txt")

    except Exception as e:
        print(f"\n[ERROR] Ocurrió un problema al leer el archivo: {e}")

print("\n--- Fin del programa ---")