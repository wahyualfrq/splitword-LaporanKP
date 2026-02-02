import os
import shutil
import fitz
from docx2pdf import convert

PATH_INPUT = "input.pdf"
PATH_PEMBATAS_DOCX = "Pembatas.docx"
PATH_PEMBATAS_PDF = "Pembatas.pdf"
OUTPUT_DIR = "output_pdf"

BUTUH_PEMBATAS = {
    "Bab 1",
    "Bab 2",
    "Bab 3",
    "Bab 4",
    "Daftar Pustaka"
}

os.makedirs(OUTPUT_DIR, exist_ok=True)

if not os.path.exists(PATH_PEMBATAS_PDF):
    convert(PATH_PEMBATAS_DOCX, PATH_PEMBATAS_PDF)

doc = fitz.open(PATH_INPUT)
total_pages = len(doc)

page_map = {
    "Cover": 0,
    "Halaman Pengesahan": 1,
    "Kata Pengantar": 2,
    "Daftar Isi": 4,
    "Daftar Tabel": 6,
    "Daftar Gambar": 7,
    "Bab 1": 8,
    "Bab 2": 22,
    "Bab 3": 37,
    "Bab 4": 44,
}

for page_idx in range(45, total_pages):
    text = doc[page_idx].get_text().lower()

    if "daftar pustaka" in text and "Daftar Pustaka" not in page_map:
        page_map["Daftar Pustaka"] = page_idx

    if "lampiran" in text and "Lampiran" not in page_map:
        page_map["Lampiran"] = page_idx

# =====================================================
# STEP 2. SUSUN SECTION FINAL BERURUT
# =====================================================
ORDER = [
    "Cover",
    "Halaman Pengesahan",
    "Kata Pengantar",
    "Daftar Isi",
    "Daftar Tabel",
    "Daftar Gambar",
    "Bab 1",
    "Bab 2",
    "Bab 3",
    "Bab 4",
    "Daftar Pustaka",
    "Lampiran"
]

sections = []
for title in ORDER:
    if title in page_map:
        sections.append((title, page_map[title]))

sections.append(("END", total_pages))

# =====================================================
# STEP 3. SPLIT PDF SESUAI SECTION
# =====================================================
output_index = 1

for i in range(len(sections) - 1):
    title, start = sections[i]
    _, end = sections[i + 1]

    # Tambahkan Pembatas sebelum section tertentu
    if title in BUTUH_PEMBATAS:
        shutil.copy(
            PATH_PEMBATAS_PDF,
            os.path.join(OUTPUT_DIR, f"{output_index}. Pembatas.pdf")
        )
        output_index += 1

    new_pdf = fitz.open()
    new_pdf.insert_pdf(doc, from_page=start, to_page=end - 1)
    new_pdf.save(os.path.join(OUTPUT_DIR, f"{output_index}. {title}.pdf"))
    new_pdf.close()

    output_index += 1

doc.close()

print(f"Selesai. Total file output: {len(os.listdir(OUTPUT_DIR))}")
