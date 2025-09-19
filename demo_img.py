# fill_pptx_images_and_pdf_full.py
from pptx import Presentation
from pptx.dml.color import RGBColor, MSO_COLOR_TYPE
from pptx.util import Inches, Pt
from PIL import Image
import re, random, string, os, subprocess
from pathlib import Path

# ========= CONFIG =========
INPUT = "suh_final_pp.pptx"   # seu template PPTX

# -------- VARIÁVEIS DE TEXTO --------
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
    "valor_m2": "1.200,00",     # o slide já tem "R$ " antes
    "qnt_anuncios": "350",       # alias p/ qnt_anuncio
    "qnt_vendido": "150",
    "valorizacao": "5.4",
    "populacao": "300.000",
    "renda_media": "2.500,00",   # o slide já tem "R$ " antes
    "faixas_etarias": "35-54",   # alias p/ faixa_etaria
    "qnt_imoveis": "20.000",
    "valor_laudo": "R$ 300.000,00",
}

# -------- VARIÁVEIS DE IMAGEM --------
# Use string para auto-fit ("contain" na caixa do placeholder),
# ou tupla (arquivo, largura, altura) para tamanho fixo.
# Largura/altura devem ser EMUs; use Inches(...) para facilitar.
IMG_VARS = {
    # auto-fit (contain) dentro do shape:
    # "grafico_01": "demo.png",

    # tamanho fixo ~300x400 px (≈4.17" x 5.56"):
    "grafico_01": ("demo.png", Inches(3.5), Inches(1.5)),
    # exemplos:
    # "foto_01": ("foto.jpg", Inches(3), Inches(2.25)),
    "foto_02": ("img/map/default.png", Inches(2.5), Inches(3.4)),
}

# -------- ALIASES (NOMES DIFERENTES ENTRE PPT E VARS) --------
ALIASES = {
    "qnt_anuncio": "qnt_anuncios",
    "faixa_etaria": "faixas_etarias",
}

# aceita {{ chave }} com ou sem espaços
REX = re.compile(r"\{\{\s*([A-Za-z0-9_]+)\s*\}\}")

# ========= FUNÇÕES DE SUPORTE =========
def get_value(key: str):
    if key in VARS:
        return VARS[key]
    if key in ALIASES and ALIASES[key] in VARS:
        return VARS[ALIASES[key]]
    return None  # mantém placeholder se não tiver valor

def snapshot_font(run_font):
    """Captura nome, tamanho, estilos e cor (RGB ou SchemeColor + brilho)."""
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
                br = None
                try:
                    br = cf.brightness
                except Exception:
                    pass
                color_info = ("scheme", cf.theme_color, br)
        except Exception:
            pass
    return (name, size, bold, italic, color_info)

def restore_font(run_font, snap):
    """Restaura nome/tamanho/estilos e cor (RGB ou SchemeColor + brilho)."""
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
            pass

def replace_text_placeholders_in_textframe(text_frame):
    """Substitui placeholders de TEXTO dentro de um text_frame (caixa/célula)."""
    for p in text_frame.paragraphs:
        for r in p.runs:
            txt = r.text
            if "{{" not in txt:
                continue
            # se o run for exatamente {{chave}} e a chave for de imagem, não troca aqui
            full = REX.fullmatch(txt.strip())
            if full and full.group(1) in IMG_VARS:
                continue
            snap = snapshot_font(r.font)
            def repl(m):
                k = m.group(1)
                v = get_value(k)
                return v if v is not None else m.group(0)
            new_txt = REX.sub(repl, txt)
            if new_txt != txt:
                r.text = new_txt
                restore_font(r.font, snap)

def find_image_placeholders(shape):
    """
    Retorna chaves de imagem presentes quando o shape é APENAS {{chave}}.
    Isso nos dá uma caixa clara para posicionar a imagem.
    """
    keys = []
    if hasattr(shape, "text_frame") and shape.text_frame:
        text = "".join(r.text for p in shape.text_frame.paragraphs for r in p.runs).strip()
        m = REX.fullmatch(text)
        if m:
            key = m.group(1)
            if key in IMG_VARS:
                keys.append(key)
    return keys

def add_image(slide, image_path, box, target_size=None):
    """
    Insere imagem.
    - Se target_size=(w,h) for passado, usa tamanho fixo (EMUs) e centraliza no 'box'.
    - Caso contrário, faz auto-fit "contain" para caber no 'box' mantendo proporção.
    """
    image_path = str(image_path)
    if not Path(image_path).exists():
        raise FileNotFoundError(f"Imagem não encontrada: {image_path}")

    box_l, box_t, box_w, box_h = box
    if target_size:
        target_w, target_h = target_size
        left = int(box_l + (box_w - target_w) / 2)
        top  = int(box_t + (box_h - target_h) / 2)
        slide.shapes.add_picture(image_path, left, top, width=int(target_w), height=int(target_h))
        return

    # auto-fit (contain)
    img_w, img_h = Image.open(image_path).size  # px
    # 1 inch = 914400 EMUs; python-pptx espera EMUs nas dimensões
    scale = min(box_w / img_w, box_h / img_h)
    new_w = int(img_w * scale)
    new_h = int(img_h * scale)
    left = int(box_l + (box_w - new_w) / 2)
    top  = int(box_t + (box_h - new_h) / 2)
    slide.shapes.add_picture(image_path, left, top, width=new_w, height=new_h)

def walk_shape(slide, shape, images_to_place):
    # Tabela
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    replace_text_placeholders_in_textframe(cell.text_frame)

    # Caixa de texto
    if hasattr(shape, "text_frame") and shape.text_frame:
        img_keys = find_image_placeholders(shape)
        if img_keys:
            images_to_place.append((slide, shape, img_keys))
        else:
            replace_text_placeholders_in_textframe(shape.text_frame)

    # Grupo
    if hasattr(shape, "shapes"):
        for s in shape.shapes:
            walk_shape(slide, s, images_to_place)

def export_pdf_with_powerpoint(pptx_path, pdf_path):
    """Windows + PowerPoint instalado (COM)."""
    import win32com.client  # pip install pywin32
    ppt = win32com.client.Dispatch("PowerPoint.Application")
    ppt.Visible = 1
    pres = ppt.Presentations.Open(str(Path(pptx_path).resolve()))
    pres.SaveAs(str(Path(pdf_path).resolve()), 32)  # 32 = PDF
    pres.Close()
    ppt.Quit()

# Alternativa (Linux/Mac): LibreOffice headless
# def export_pdf_with_libreoffice(pptx_path):
#     subprocess.run([
#         "soffice", "--headless", "--convert-to", "pdf", "--outdir",
#         str(Path(pptx_path).parent), str(pptx_path)
#     ], check=True)

# ========= MAIN =========
def main():
    prs = Presentation(INPUT)

    # 1) Substitui textos e coleta os shapes de imagem
    images_to_place = []  # (slide, shape, [keys])
    for slide in prs.slides:
        for shape in slide.shapes:
            walk_shape(slide, shape, images_to_place)

    # 2) Para cada placeholder de imagem, limpa texto e insere imagem
    for slide, shape, keys in images_to_place:
        key = keys[0]   # 1 por caixa
        info = IMG_VARS[key]
        if isinstance(info, tuple):
            img_path, w, h = info
            target_size = (w, h)
        else:
            img_path = info
            target_size = None

        # caixa do placeholder (em EMUs)
        box = (shape.left, shape.top, shape.width, shape.height)

        # limpa o texto da caixinha (mantém shape para preservar posição)
        if hasattr(shape, "text_frame") and shape.text_frame:
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    r.text = ""

        # insere a imagem
        add_image(slide, img_path, box, target_size)

    # 3) Salva PPTX
    Path("tmp").mkdir(exist_ok=True)
    rand = "".join(random.choices(string.ascii_lowercase + string.digits, k=6))
    out_pptx = Path(f"tmp/{rand}_dil.pptx")
    prs.save(out_pptx)
    print(f"✅ PPTX: {out_pptx}")

    # 4) Exporta PDF
    out_pdf = out_pptx.with_suffix(".pdf")
    try:
        export_pdf_with_powerpoint(out_pptx, out_pdf)  # Windows + PowerPoint
        print(f"✅ PDF:  {out_pdf}")
    except Exception as e:
        print(f"⚠️ Exportar via PowerPoint falhou: {e}")
        print("↳ Alternativa: LibreOffice — descomente export_pdf_with_libreoffice e instale o soffice.")
        # export_pdf_with_libreoffice(out_pptx)

if __name__ == "__main__":
    main()
