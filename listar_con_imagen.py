import os
import win32com.client
import pandas as pd
import olefile

#creado por mi e ia
import ver_o


import zlib

# Los bytes que pegaste (omitimos los primeros 4 bytes que son metadatos del contenedor)
datos_binarios = b'\xc9 \x00\x00x\x9c...'[4:] 
def guardar_imagen_descomprimida(datos_binarios, path_imagen):
    try:
        # Descomprimir los datos
        imagen_bmp = zlib.decompress(datos_binarios)
        
        # Guardar como imagen
        with open(path_imagen, "wb") as f:
            f.write(imagen_bmp)
        print(f"Imagen extraída con éxito como '{path_imagen}'")
    except Exception as e:
        print(f"Error al descomprimir: {e}")

def listar_emb_con_imagenes(ruta_carpeta):
    # 1. Configuración de Windows Shell (Tu código base)
    ruta_abs = os.path.abspath(ruta_carpeta)
    shell = win32com.client.Dispatch("Shell.Application")
    folder = shell.NameSpace(ruta_abs)
    
    # Mapeo de columnas
    columnas = {}
    for i in range(1000): # Reducido a 300 para velocidad, suele ser suficiente
        nombre = folder.GetDetailsOf(None, i)
        if nombre: columnas[nombre] = i
    
    indice_puntadas = columnas.get("Stitches") or columnas.get("Puntadas")
    height_index = columnas.get("Height") or columnas.get("Alto")
    width_index = columnas.get("Width") or columnas.get("Ancho")
    if indice_puntadas is None:
        print("No se detectó la columna de puntadas. Revisa la configuración de Wilcom.")
        return

    # Carpeta temporal para las imágenes
    img_temp_dir = "temp_thumbs"
    if not os.path.exists(img_temp_dir):
        os.makedirs(img_temp_dir)

    datos_archivos = []
    
    # 2. Procesar archivos
    items = folder.Items()
    for item in items:
        nombre_archivo = os.path.basename(item.Path)
        
        if nombre_archivo.lower().endswith(".emb"):
            ruta_completa = os.path.join(ruta_abs, nombre_archivo)
            
            # Extraer Metadatos
            puntadas = folder.GetDetailsOf(item, indice_puntadas)
            fecha = folder.GetDetailsOf(item, 3)
            
            # Extraer Imagen Previsualización (Thumbnail)
            img_path = None
            try:
                if olefile.isOleFile(ruta_completa):
                    with olefile.OleFileIO(ruta_completa) as ole:
                        # Wilcom guarda la vista previa en un stream llamado 'Contents' o 'Preview'
                        # Intentamos extraer el BMP interno
                        if ole.exists('TRUEVIEW_ICON'):
                            
                            data = ole.openstream('TRUEVIEW_ICON').read()
                            ver_o.create_txt_file(os.path.join(img_temp_dir, f"{nombre_archivo}_img.txt"), repr(data))
                            ver_o.decode_img_txt_to_png(os.path.join(img_temp_dir, f"{nombre_archivo}_img.txt"), os.path.join(img_temp_dir, f"{nombre_archivo}_prevew"))
                            img_path = os.path.join(img_temp_dir, f"{nombre_archivo}_prevew")
                            ver_o.delete_file(os.path.join(img_temp_dir, f"{nombre_archivo}_img.txt"))
                            
            except Exception as e:
                print(f"No se pudo extraer imagen de {nombre_archivo}: {e}")

            datos_archivos.append({
                "Nombre": nombre_archivo,
                "Vista Previa": img_path, # Guardamos la ruta local para el Excel
                "Stitches": puntadas,
                "Alto": folder.GetDetailsOf(item, height_index) if height_index is not None else "N/A",
                "Ancho": folder.GetDetailsOf(item, width_index) if width_index is not None else "N/A",
                "Fecha": fecha
            })

    # 3. Crear el Excel con XlsxWriter
    if not datos_archivos:
        print("No hay archivos para procesar.")
        return

    df = pd.DataFrame(datos_archivos)
    nombre_excel = "Reporte_Wilcom_con_Fotos.xlsx"
    
    # Usamos XlsxWriter como motor
    writer = pd.ExcelWriter(nombre_excel, engine='xlsxwriter')
    df.to_excel(writer, sheet_name='Diseños', index=False)
    
    workbook  = writer.book
    worksheet = writer.sheets['Diseños']

    # Formato para columnas A y C: negrita y centrado
    format_ac = workbook.add_format({'bold': True, 'align': 'center', 'valign': 'vcenter'})
    worksheet.set_column('A:A', 35, format_ac)  # Ancho de columna A
    worksheet.set_column('C:C', 15, format_ac)  # Ancho de columna C
    worksheet.set_column('D:D', 20)  # Ancho de columna D (Fecha)

    # Ajustar tamaño de celdas para que quepa la imagen
    worksheet.set_column('B:B', 20) # Columna de la imagen
    for row_num in range(1, len(datos_archivos) + 1):
        worksheet.set_row(row_num, 80) # Altura de la fila

    # Insertar las imágenes en las celdas
    for i, dato in enumerate(datos_archivos):
        if dato['Vista Previa'] and os.path.exists(dato['Vista Previa']):
            # Insertar imagen (ajustando escala para que entre en la celda)
            worksheet.insert_image(i + 1, 1, dato['Vista Previa'], {
                'x_scale': 0.359, 
                'y_scale': 0.359, 
                'x_offset': 5, 
                'y_offset': 5,
                'positioning': 1 # Mover y cambiar tamaño con las celdas
            })

    writer.close()
    ver_o.delete_folder(img_temp_dir) # Limpiar carpeta temporal
    print(f"¡Listo! Reporte generado: {nombre_excel}")

# --- EJECUCIÓN ---
ruta_disenos = r"C:\Users\Cesar Cotes\Desktop\BORDADOS" 
listar_emb_con_imagenes(ruta_disenos)