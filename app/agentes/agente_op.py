import pandas as pd
from docx import Document
import os

# Rutas
BASE_DIR = os.getcwd()
DATA_DIR = os.path.join(BASE_DIR, "data")
OUTPUT_DIR = os.path.join(BASE_DIR, "app", "static", "descargas")

# Usamos el documento ORIGINAL LLENO como base, no una plantilla vacía
EXCEL_PATH = os.path.join(DATA_DIR, "Orden de Proyecto - CORPA.xlsx")
# Nota: Aquí deberíamos usar el Word original 'OP 4713...docx', pero lo renombramos/copiamos a Plantilla_OP_Maestra.docx antes.
# Asumimos que Plantilla_OP_Maestra.docx TIENE los datos "4713", "Colmena", etc.
PLANTILLA_PATH = os.path.join(DATA_DIR, "Plantilla_OP_Maestra.docx")

def generar_documento_op(numero_proyecto):
    print(f"[Agente OP] Procesando proyecto {numero_proyecto}...")
    
    if not os.path.exists(EXCEL_PATH): return {"error": "Falta Excel."}
    if not os.path.exists(PLANTILLA_PATH): return {"error": "Falta Documento Base."}

    try:
        # 1. Obtener datos del NUEVO proyecto (Excel)
        df = pd.read_excel(EXCEL_PATH)
        df.columns = [c.strip() for c in df.columns]
        
        col_proyecto = next((c for c in df.columns if "Proyecto" in c), None)
        df[col_proyecto] = df[col_proyecto].astype(str)
        
        fila = df[df[col_proyecto] == str(numero_proyecto)]
        if len(fila) == 0:
            return {"error": f"Proyecto {numero_proyecto} no encontrado en Excel."}
            
        datos_nuevos = fila.iloc[0].to_dict()

        # 2. Definir el MAPA DE REEMPLAZO
        # (Texto Viejo en el Word Ejemplo) -> (Nombre Columna en Excel con el dato nuevo)
        # TÚ debes verificar que estos textos existan realmente en 'Plantilla_OP_Maestra.docx'
        mapa_reemplazo = {
            "4713": col_proyecto, # Reemplaza el número de proyecto antiguo
            "Colmena": "Cliente",   # Reemplaza el cliente antiguo
            # Agrega aquí más mapeos si conoces los valores del texto original
            # "Juan Perez": "Director de Estudio", 
            # "01/01/2023": "Fecha inicio campo",
        }
        
        # 3. Abrir el documento base
        doc = Document(PLANTILLA_PATH)
        reemplazos_totales = 0

        # 4. Ejecutar reemplazos
        for texto_viejo, nombre_columna in mapa_reemplazo.items():
            if nombre_columna not in datos_nuevos:
                continue
                
            valor_nuevo = str(datos_nuevos[nombre_columna])
            if pd.isna(datos_nuevos[nombre_columna]): valor_nuevo = ""
            
            # Reemplazar en todo el documento
            for p in doc.paragraphs:
                if texto_viejo in p.text:
                    p.text = p.text.replace(texto_viejo, valor_nuevo)
                    reemplazos_totales += 1
            
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            if texto_viejo in p.text:
                                p.text = p.text.replace(texto_viejo, valor_nuevo)
                                reemplazos_totales += 1

        # 5. Guardar
        if not os.path.exists(OUTPUT_DIR): os.makedirs(OUTPUT_DIR)
        nombre_archivo = f"OP_{numero_proyecto}.docx"
        ruta_guardado = os.path.join(OUTPUT_DIR, nombre_archivo)
        doc.save(ruta_guardado)

        return {
            "success": True,
            "filename": nombre_archivo,
            "download_url": f"/static/descargas/{nombre_archivo}",
            "msg": f"Documento generado. Se actualizaron {reemplazos_totales} campos."
        }

    except Exception as e:
        return {"error": str(e)}
