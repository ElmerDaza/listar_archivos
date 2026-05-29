import os
import win32com.client
import pandas as pd

def listar_emb_con_pywin32(ruta_carpeta):
    # Inicializar el objeto Shell de Windows
    shell = win32com.client.Dispatch("Shell.Application")
    folder = shell.NameSpace(os.path.abspath(ruta_carpeta))
    
    # Buscar en qué columna está la propiedad "Stitches" o "Puntadas"
    # Windows varía el índice de columna según el idioma y software instalado
    columnas = {}
    for i in range(3000): # Escaneamos los primeros 300 metadatos posibles
        nombre_columna = folder.GetDetailsOf(None, i)
        if nombre_columna:
            columnas[nombre_columna] = i
    
    # Identificar el índice de la propiedad deseada
    # Wilcom suele registrarla como "Stitches" o "Puntadas"
    indice_puntadas = columnas.get("Stitches") or columnas.get("Puntadas")
    
    if indice_puntadas is None:
        print("No se encontró la propiedad 'Stitches' en el sistema.")
        print("Asegúrate de que puedes ver esa columna en el Explorador de Windows.")
        return

    datos_archivos = []
    
    # Procesar archivos
    for item in folder.Items():
        nombre_archivo = os.path.basename(item.Path)
        
        if nombre_archivo.lower().endswith(".emb"):
            # Extraer metadatos usando los índices de Windows
            puntadas = folder.GetDetailsOf(item, indice_puntadas)
            tamaño = folder.GetDetailsOf(item, 1) # 1 suele ser tamaño
            tipo = folder.GetDetailsOf(item, 2)   # 2 suele ser tipo
            fecha = folder.GetDetailsOf(item, 3)  # 3 suele ser fecha mod.

            datos_archivos.append({
                "Nombre": nombre_archivo,
                "Stitches": puntadas,
                "Tamaño": tamaño,
                "Fecha": fecha
            })

    # Crear Excel
    if datos_archivos:
        df = pd.DataFrame(datos_archivos)
        df.to_excel("Reporte_Wilcom_Final.xlsx", index=False)
        print(f"Reporte generado con {len(datos_archivos)} archivos.")
    else:
        print("No se encontraron archivos .emb en la ruta.")

# Ejecutar (usa '.' para la carpeta actual o pon la ruta completa)
ruta = r"C:\Users\Cesar Cotes\Documents\ERDM\BORDADOS"
listar_emb_con_pywin32(ruta)