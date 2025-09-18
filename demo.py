from pptx import Presentation
from pptx.util import Pt
import re, random, string
from pathlib import Path
import win32com.client  # pip install pywin32

INPUT = "suh_final_pp.pptx"
VARS = {
    "endereco_full": "QNM 25 CONJUNTO F CASA 39, Ceilândia/DF",
    "tipo_imovel": "CASA",
    "qnt_quartos": "5 QUARTO(S)",
    "qnt_suites": "1 SUÍTE(S)",
    "qnt_vagas": "2 VAGA(S)",
    "metragem": "250 M²",
    "padrao_imovel": "IMÓVEL PADRÃO, COM MANUTENÇÃO EM DIA",
    "bairro": "Ceilândia Sul",
    "cidade": "Ceilândia/DF",
    "valor_m2": "1.200,00",
    "qnt_anuncio": "350",
    "qnt_vendido": "150",
    "valorizacao": "5.4",
    "populacao": "300.000",
    "renda_media": "R$ 2.500,00",
    "faixa_etaria": "35 a 54",
    "qnt_imoveis": "20.000",
    "valor_laudo": "R$ 300.000,00",
}

Path("tmp").mkdir(exist_ok=True)
rand = "".join(random.choices(string.ascii_lowercase + string.digits, k=6))
OUTPUT = f"tmp/{rand}_dil.pptx"

REX = re.compile(r"\{\{([A-Za-z0-9_]+)\}\}")

def replace_in_run(run):
    text = run.text
    if "{{" not in text:
        return
    def repl(m): return VARS.get(m.group(1), m.group(0))
    new_text = REX.sub(repl, text)
    if new_text != text:
        font = run.font
        name, size, bold, italic, color = font.name, font.size, font.bold, font.italic, font.color.rgb if font.color and font.color.rgb else None
        run.text = new_text
        if name: font.name = name
        if size: font.size = size
        if bold is not None: font.bold = bold
        if italic is not None: font.italic = italic
        if color:
            from pptx.dml.color import RGBColor
            font.color.rgb = RGBColor(color[0], color[1], color[2])

def walk_shape(shape):
    if hasattr(shape, "text_frame") and shape.text_frame:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                replace_in_run(run)
    if shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            replace_in_run(r)
    if hasattr(shape, "shapes"):  # grupos
        for s in shape.shapes:
            walk_shape(s)

prs = Presentation(INPUT)
for slide in prs.slides:
    for shape in slide.shapes:
        walk_shape(shape)
prs.save(OUTPUT)
print(f"✅ PPTX gerado: {OUTPUT}")

# Converte para PDF via PowerPoint
PDF_OUT = OUTPUT.replace(".pptx", ".pdf")
powerpoint = win32com.client.Dispatch("PowerPoint.Application")
powerpoint.Visible = 1
presentation = powerpoint.Presentations.Open(str(Path(OUTPUT).resolve()))
presentation.SaveAs(str(Path(PDF_OUT).resolve()), 32)  # 32 = PDF
presentation.Close()
powerpoint.Quit()
print(f"✅ PDF gerado: {PDF_OUT}")
