import pandas as pd
from docx import Document
import os
import sys

# Configuración de archivos
CARPETA_BASE = os.path.dirname(os.path.abspath(__file__))
CARPETA_DOCS = os.path.join(CARPETA_BASE, "Documentos referencia formato")
EXCEL_PATH = os.path.join(CARPETA_DOCS, "Orden de Proyecto - CORPA.xlsx")
# Usaremos una plantilla maestra que debemos crear
PLANTILLA_PATH = os.path.join(CARPETA_DOCS, "Plantilla_OP_Maestra.docx") 
OUTPUT_DIR = os.path.join(CARPETA_BASE, "OP_Generadas")

def generar_op(numero_proyecto):
    print(f"--- Iniciando búsqueda del Proyecto: {numero_proyecto} ---")
    
    # 1. Cargar Excel
    if not os.path.exists(EXCEL_PATH):
        print(f"ERROR: No se encuentra el Excel en: {EXCEL_PATH}")
        return

    try:
        df = pd.read_excel(EXCEL_PATH)
        # Normalizar nombres de columnas (eliminar espacios extra)
        df.columns = [c.strip() for c in df.columns]
        
        # Convertir la columna de proyecto a string para buscar
        # Ajusta 'N° Proyecto' si el nombre real es diferente
        col_proyecto = 'N° Proyecto' 
        
        if col_proyecto not in df.columns:
            print(f"ERROR: No encuentro la columna '{col_proyecto}'. Columnas disponibles:")
            print(df.columns.tolist())
            return

        df[col_proyecto] = df[col_proyecto].astype(str)
        
    except Exception as e:
        print(f"Error al leer el Excel: {e}")
        return

    # 2. Buscar fila
    fila = df[df[col_proyecto] == str(numero_proyecto)]

    if len(fila) == 0:
        print(f"❌ No se encontró el proyecto '{numero_proyecto}' en el Excel.")
        return
    
    print(f"✅ Proyecto encontrado. Datos cargados.")
    datos = fila.iloc[0].to_dict() # Convertir a diccionario

    # 3. Cargar Plantilla
    if not os.path.exists(PLANTILLA_PATH):
        print(f"⚠️  ADVERTENCIA: No encuentro la plantilla maestra.")
        print(f"Ubicación esperada: {PLANTILLA_PATH}")
        print("Por favor, crea la plantilla copiando tu Word de ejemplo y reemplazando los textos variables por {{Columna}}.")
        return

    try:
        doc = Document(PLANTILLA_PATH)
        
        # 4. Reemplazar datos
        contador_reemplazos = 0
        for key, value in datos.items():
            marcador = f"{{{{{key}}}}}" # Ejemplo: {{Cliente}}
            valor_str = str(value)
            if pd.isna(value): valor_str = ""
            
            # Reemplazo en párrafos
            for p in doc.paragraphs:
                if marcador in p.text:
                    p.text = p.text.replace(marcador, valor_str)
                    contador_reemplazos += 1
            
            # Reemplazo en tablas
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            if marcador in p.text:
                                p.text = p.text.replace(marcador, valor_str)
                                contador_reemplazos += 1
        
        print(f"Se realizaron {contador_reemplazos} reemplazos en el documento.")

        # 5. Guardar resultado
        if not os.path.exists(OUTPUT_DIR):
            os.makedirs(OUTPUT_DIR)
            
        nombre_salida = f"OP_{numero_proyecto}.docx"
        path_salida = os.path.join(OUTPUT_DIR, nombre_salida)
        
        doc.save(path_salida)
        print(f"🎉 Documento generado exitosamente: {path_salida}")
        
    except Exception as e:
        print(f"Error al procesar el Word: {e}")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        n_proy = sys.argv[1]
    else:
        n_proy = input("Ingrese el N° de Proyecto a generar: ")
    
    generar_op(n_proy)
