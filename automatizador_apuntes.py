

import os
from docx import Document

def txt_a_word(txt_file, word_file):
    doc = Document()

    with open(txt_file, "r", encoding="utf-8") as f:
        table_mode = False
        table_data = []

        for line in f:
            line = line.strip()

            if line.startswith("TÍTULO"):
                doc.add_heading(line.replace("TÍTULO", "").strip(), level=0)

            elif line.startswith("ENCABEZADO"):
                doc.add_heading(line.replace("ENCABEZADO", "").strip(), level=1)

            elif line.startswith("SUBTITULO"):
                doc.add_heading(line.replace("SUBTITULO", "").strip(), level=2)

            elif line.startswith("-"):
                doc.add_paragraph(line.replace("-", "").strip(), style="List Bullet")

            elif line.startswith("NUMERO"):
                doc.add_paragraph(line.replace("NUMERO", "").strip(), style="List Number")

            elif line.startswith("CITA"):
                doc.add_paragraph(line.replace("CITA", "").strip(), style="Intense Quote")

            elif line.startswith("TEXTO"):
                doc.add_paragraph(line.replace("TEXTO", "").strip())

            elif line == "TABLA":
                table_mode = True
                table_data = []

            elif line == "FIN_TABLA":
                if table_data:
                    rows, cols = len(table_data), len(table_data[0])
                    table = doc.add_table(rows=rows, cols=cols)
                    for i, row in enumerate(table_data):
                        for j, cell in enumerate(row):
                            table.cell(i, j).text = cell
                table_mode = False
                table_data = []

            elif table_mode:
                table_data.append([c.strip() for c in line.split("|")])

            elif line == "SALTO":
                doc.add_paragraph("")

            elif line == "PAGINA":
                doc.add_page_break()

    doc.save(word_file)


def procesar_carpeta(carpeta_entrada, carpeta_salida):
    carpeta_entrada = os.path.abspath(carpeta_entrada)
    carpeta_salida = os.path.abspath(carpeta_salida)

    os.makedirs(carpeta_salida, exist_ok=True)

    for archivo in os.listdir(carpeta_entrada):
        if archivo.endswith(".txt"):
            ruta_txt = os.path.join(carpeta_entrada, archivo)
            nombre_sin_ext = os.path.splitext(archivo)[0]
            ruta_docx = os.path.join(carpeta_salida, f"{nombre_sin_ext}.docx")

            txt_a_word(ruta_txt, ruta_docx)
            print(f"Convertido: {ruta_txt} -> {ruta_docx}")


# ------------------------------
# 🔹 EJEMPLO DE USO:
# ------------------------------
# Crea dos carpetas:
# - "entrada_txt"  (guarda aquí los .txt)
# - "salida_word"  (aquí se guardarán los .docx)
#
# Ejecuta:
procesar_carpeta("apuntestxt", "apuntesdocx")