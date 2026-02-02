import os
from docx2pdf import convert

FOLDER = "output_pdf"

for file in os.listdir(FOLDER):
    if file.endswith(".docx"):
        convert(os.path.join(FOLDER, file))
