import os
import win32com.client

# Ruta principal
base_path = r"D:\test"

# Inicializamos Word
word = win32com.client.Dispatch("Word.Application")
word.Visible = False

# Recorremos carpeta raíz y subcarpetas
carpetas = [base_path]
for folder in os.listdir(base_path):
    ruta = os.path.join(base_path, folder)
    if os.path.isdir(ruta):
        carpetas.append(ruta)

for class_path in carpetas:
    for file in os.listdir(class_path):
        if file.lower().endswith(".docx") and not file.startswith("~$"):
            docx_path = os.path.join(class_path, file)
            pdf_name = os.path.splitext(file)[0] + ".pdf"
            pdf_path = os.path.join(class_path, pdf_name)  # PDF en misma carpeta

            if not os.path.exists(docx_path):
                print(f"❌ Archivo no encontrado: {docx_path}")
                continue

            if len(docx_path) > 250:
                print(f"⚠️ Ruta demasiado larga: {docx_path}")
                continue

            if not os.path.exists(pdf_path):
                try:
                    doc = word.Documents.Open(docx_path)
                    doc.SaveAs(pdf_path, FileFormat=17)
                    doc.Close()
                    print(f"✔️ Converted: {docx_path} -> {pdf_path}")
                except Exception as e:
                    print(f"❌ Error converting {docx_path}: {e}")
            else:
                print(f"⏩ Ya existe: {pdf_path}")

word.Quit()
print("✅ All conversions completed.")
