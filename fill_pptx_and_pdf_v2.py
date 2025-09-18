# fill_pptx_and_pdf_v2.py  (corrigido p/ SchemeColor)
from pptx import Presentation
from pptx.dml.color import RGBColor, MSO_COLOR_TYPE
import re, random, string, os, subprocess
from pathlib import Path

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
    "valor_m2": "1.200,00",   # o slide já tem "R$"
    "qnt_anuncios": "350",    # alias p/ qnt_anuncio
    "qnt_vendido": "150",
    "valorizacao": "5.4",
    "populacao": "300.000",
    "renda_media": "2.500,00",# o slide já tem "R$"
    "faixas_etarias": "35-54",# alias p/ faixa_etaria
    "qnt_imoveis": "20.000",
    "valor_laudo": "R$ 300.000,00",
}

ALIASES = {
    "qnt_anuncio": "qnt_anuncios",
    "faixa_etaria": "faixas_etarias",
}

# aceita {{ chave }} com espaços
REX = re.compile(r"\{\{\s*([A-Za-z0-9_]+)\s*\}\}")

def get_value(key):
    if key in VARS:
        return VARS[key]
    if key in ALIASES and ALIASES[key] in VARS:
        return VARS[ALIASES[key]]
    return None  # mantém placeholder se não houver valor

def snapshot_font(run_font):
    """Captura nome, tamanho, negrito, itálico e cor (RGB ou Scheme+brightness)."""
    name = run_font.name
    size = run_font.size
    bold = run_font.bold
    italic = run_font.italic
    color_info = None
    cf = run_font.color
    if cf is not None and cf.type is not None:
        try:
            if cf.type == MSO_COLOR_TYPE.RGB and cf.rgb:
                color_info = ("rgb", cf.rgb, None)
            elif cf.type == MSO_COLOR_TYPE.SCHEME and cf.theme_color is not None:
                # brightness pode existir (float -1.0..+1.0) — preserve se houver
                br = None
                try:
                    br = cf.brightness
                except Exception:
                    pass
                color_info = ("scheme", cf.theme_color, br)
            # (Outros tipos raros serão ignorados; o tema do slide cuidará)
        except Exception:
            pass
    return (name, size, bold, italic, color_info)

def restore_font(run_font, snap):
    """Restaura nome/tamanho/estilo e cor preservando RGB ou SchemeColor."""
    name, size, bold, italic, color_info = snap
    if name: run_font.name = name
    if size: run_font.size = size
    if bold is not None: run_font.bold = bold
    if italic is not None: run_font.italic = italic
    if color_info:
        kind, val, br = color_info
        try:
            if kind == "rgb" and val:
                run_font.color.rgb = RGBColor(val[0], val[1], val[2])
            elif kind == "scheme" and val is not None:
                run_font.color.theme_color = val
                if br is not None:
                    run_font.color.brightness = br
        except Exception:
            # Se não conseguir aplicar, deixa o tema cuidar
            pass

def replace_in_run(run):
    text = run.text
    if "{{" not in text:
        return
    snap = snapshot_font(run.font)

    def repl(m):
        k = m.group(1)
        v = get_value(k)
        return v if v is not None else m.group(0)

    new_text = REX.sub(repl, text)
    if new_text != text:
        run.text = new_text
        restore_font(run.font, snap)

def walk_shape(shape):
    # Caixas de texto
    if hasattr(shape, "text_frame") and shape.text_frame:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                replace_in_run(r)
    # Tabelas
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            replace_in_run(r)
    # Grupos
    if hasattr(shape, "shapes"):
        for s in shape.shapes:
            walk_shape(s)

def export_pdf_with_powerpoint(pptx_path, pdf_path):
    import win32com.client  # pip install pywin32
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    ppt.Visible = 1
    pres = ppt.Presentations.Open(str(Path(pptx_path).resolve()))
    pres.SaveAs(str(Path(pdf_path).resolve()), 32)  # 32 = PDF
    pres.Close()
    ppt.Quit()

# def export_pdf_with_libreoffice(pptx_path):
#     subprocess.run(["soffice","--headless","--convert-to","pdf","--outdir",
#                     str(Path(pptx_path).parent), str(pptx_path)], check=True)

def main():
    prs = Presentation(INPUT)
    for slide in prs.slides:
        for shape in slide.shapes:
            walk_shape(shape)

    Path("tmp").mkdir(exist_ok=True)
    rand = "".join(random.choices(string.ascii_lowercase + string.digits, k=6))
    out_pptx = Path(f"tmp/{rand}_dil.pptx")
    prs.save(out_pptx)
    print(f"✅ PPTX: {out_pptx}")

    out_pdf = out_pptx.with_suffix(".pdf")
    try:
        export_pdf_with_powerpoint(out_pptx, out_pdf)  # Windows + PowerPoint
        print(f"✅ PDF:  {out_pdf}")
    except Exception as e:
        print(f"⚠️ Exportar via PowerPoint falhou: {e}")
        print("↳ Alternativa: LibreOffice (descomente export_pdf_with_libreoffice e instale o soffice)")

if __name__ == "__main__":
    main()
