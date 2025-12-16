import pandas as pd

excel_path = 'c:/Users/corpa/OneDrive/Escritorio/Agente IA OP/Documentos referencia formato/Orden de Proyecto - CORPA.xlsx'
try:
    df = pd.read_excel(excel_path)
    with open('info_columnas.txt', 'w', encoding='utf-8') as f:
        f.write("Columnas detectadas:\n")
        for col in df.columns:
            f.write(f"- {col}\n")
            
    print("Columnas guardadas en info_columnas.txt")
except Exception as e:
    print(f"Error: {e}")
