# fill_pptx.py
from pptx import Presentation
from pptx.util import Pt
import re, random, string
from pathlib import Path

INPUT = "template_pp.pptx"  # seu arquivo de entrada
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
    "qnt_anuncios": "350",
    "qnt_vendido": "150",
    "valorizacao": "5.4",
}

# gera nome aleatório em tmp/
Path("tmp").mkdir(exist_ok=True)
rand = "".join(random.choices(string.ascii_lowercase + string.digits, k=6))
OUTPUT = f"tmp/{rand}_dil.pptx"

# regex para pegar {{chave}}
REX = re.compile(r"\{\{([A-Za-z0-9_]+)\}\}")

def replace_in_run(run):
    """Substitui {{chave}} dentro de um run, preservando formatação do run."""
    text = run.text
    # se não tem placeholder, sai rápido
    if "{{" not in text:
        return

    def repl(m):
        key = m.group(1)
        return VARS.get(key, m.group(0))  # se não tiver valor, mantém placeholder

    new_text = REX.sub(repl, text)
    if new_text != text:
        # mantém fonte/tamanho/cor originais do run
        font = run.font
        name, size, bold, italic, color = font.name, font.size, font.bold, font.italic, font.color.rgb if font.color and font.color.rgb else None
        run.text = new_text
        # re-aplica estilo (python-pptx às vezes “perde” ao trocar o texto)
        if name:  font.name = name
        if size:  font.size = size
        if bold is not None: font.bold = bold
        if italic is not None: font.italic = italic
        if color: 
            from pptx.dml.color import RGBColor
            font.color.rgb = RGBColor(color[0], color[1], color[2])

def walk_shape(shape):
    """Percorre shape; se tiver text_frame ou tabela, processa internamente."""
    # Caixa de texto
    if hasattr(shape, "text_frame") and shape.text_frame:
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                replace_in_run(run)

    # Tabela
    if shape.has_table:
        table = shape.table
        for row in table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            replace_in_run(r)

    # Grupo de shapes
    if hasattr(shape, "shapes"):  # GroupShape
        for s in shape.shapes:
            walk_shape(s)

prs = Presentation(INPUT)

for slide in prs.slides:
    for shape in slide.shapes:
        walk_shape(shape)

prs.save(OUTPUT)
print(f"OK -> {OUTPUT}")
