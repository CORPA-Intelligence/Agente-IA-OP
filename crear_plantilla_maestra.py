import pandas as pd
from docx import Document
import os

# Rutas
BASE_DIR = 'c:/Users/corpa/OneDrive/Escritorio/Agente IA OP/Documentos referencia formato'
EXCEL_SRC = os.path.join(BASE_DIR, 'Orden de Proyecto - CORPA.xlsx')
WORD_SRC = os.path.join(BASE_DIR, 'OP 4713 - Colmena - Desarrolo Planes No Afiliados - Conjoint.docx')
PLANTILLA_DEST = os.path.join(BASE_DIR, 'Plantilla_OP_Maestra.docx')

# ID del proyecto base para crear la plantilla
PROYECTO_BASE_ID = "4713" 

def crear_plantilla():
    print("--- Creando Plantilla Maestra Automática ---")
    
    # 1. Obtener datos del proyecto base del Excel
    df = pd.read_excel(EXCEL_SRC)
    # Limpieza básica
    df.columns = [c.strip() for c in df.columns]
    
    # Buscar la fila del proyecto 4713
    # Buscamos la columna de proyecto
    col_proy = 'N° Proyecto (sin espacios, usar "-" si corresponde)'
    if col_proy not in df.columns:
         # Intento de fallback si el nombre cambió
         col_proy = [c for c in df.columns if "Proyecto" in c][0]

    df[col_proy] = df[col_proy].astype(str)
    fila = df[df[col_proy] == PROYECTO_BASE_ID]
    
    if len(fila) == 0:
        print(f"Error: No encontré el proyecto {PROYECTO_BASE_ID} en el Excel para usar de referencia.")
        return

    datos_base = fila.iloc[0].to_dict()
    print("Datos de referencia cargados.")

    # 2. Abrir Word de ejemplo
    doc = Document(WORD_SRC)
    
    reemplazos = 0
    
    # 3. Buscar y crear variables
    # Ordenamos por longitud de valor (descendente) para evitar reemplazar substrings partiales primero
    # Ej: reemplazar "Juan Perez" antes que "Juan"
    items_ordenados = sorted(datos_base.items(), key=lambda x: len(str(x[1])), reverse=True)

    for col, valor in items_ordenados:
        if pd.isna(valor) or str(valor).strip() == "":
            continue
            
        valor_str = str(valor).strip()
        marcador = f"{{{{{col}}}}}" # {{Cliente}}
        
        # Evitar reemplazar cosas muy cortas que pueden ser coincidencias falsas (ej: "1", "a")
        if len(valor_str) < 2: 
            continue

        # Reemplazar en párrafos
        for p in doc.paragraphs:
            if valor_str in p.text:
                # Reemplazo directo (mantiene estilo del run si el texto está en un solo run, 
                # si está partido python-docx puede perder formato, pero replace simple suele funcionar bien para textos cortos)
                if valor_str in p.text:
                    p.text = p.text.replace(valor_str, marcador)
                    reemplazos += 1
        
        # Reemplazar en tablas
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if valor_str in p.text:
                            p.text = p.text.replace(valor_str, marcador)
                            reemplazos += 1

    # Guardar plantilla
    doc.save(PLANTILLA_DEST)
    print(f"Plantilla guardada en: {PLANTILLA_DEST}")
    print(f"Se crearon {reemplazos} marcadores dinámicos.")

if __name__ == "__main__":
    crear_plantilla()
