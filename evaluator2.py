# buat_template_evaluator2.py
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from config import REPOS, MODELS, BASE_DIR

OUT = BASE_DIR / "penilaian_evaluator2.xlsx"
wb = Workbook()
ws = wb.active
ws.title = "Penilaian_Evaluator2"

headers = [
    "no", "repo_name", "ecosystem", "model_type",
    "kelengkapan_E2", "kejelasan_E2", "struktur_E2", "akurasi_E2", "kegunaan_E2",
    "catatan_evaluator2"
]
ws.append(headers)

# Style header
fill = PatternFill("solid", fgColor="4472C4")
font = Font(color="FFFFFF", bold=True)
thin = Side(style="thin", color="999999")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for c in range(1, len(headers)+1):
    cell = ws.cell(row=1, column=c)
    cell.fill = fill
    cell.font = font
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border
ws.freeze_panes = "A2"

no = 0
for repo in REPOS:
    for model in ["manusia"] + MODELS:
        no += 1
        ws.append([no, repo["name"], repo["ecosystem"], model, "", "", "", "", "", ""])

# Lebar kolom
for i, w in enumerate([5, 18, 10, 12, 16, 16, 16, 16, 16, 40], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

wb.save(OUT)
print("Template Evaluator 2 dibuat:", OUT)