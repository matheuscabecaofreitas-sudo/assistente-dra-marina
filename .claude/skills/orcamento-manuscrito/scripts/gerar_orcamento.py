#!/usr/bin/env python3
"""
Gera orçamento em DOCX (editável) e PDF no modelo padrão.
Antes de usar, preencha EMPRESA e TELEFONE (e, se quiser, coloque uma logo em assets/logo.png).

Uso:
    python gerar_orcamento.py dados.json [pasta_saida]

JSON de entrada (valores numéricos com ponto decimal, ex.: 83.0):
{
  "cliente": "Cliente Exemplo",
  "data": "01/01/2026",
  "descricao_servico": "Serviço — ...",   (caso de um único serviço)
  "unidade": "m",
  "quantidade": 850,
  "valor_unitario": 83.0,
  "valor_total": 70550.0,                  (opcional; se diferente do cálculo, o cálculo prevalece e um aviso é impresso)
  "materiais": ["Material A", "..."],   (opcional)
  "nome_arquivo": "Orcamento_Exemplo"     (opcional)
}

Para mais de um serviço, use "itens": [{"descricao", "unidade", "quantidade", "valor_unitario", "valor_total"?}, ...]
no lugar de descricao_servico/unidade/quantidade/valor_unitario.
"""
import json
import os
import subprocess
import sys
from decimal import Decimal, ROUND_HALF_UP

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Logo opcional: se o arquivo não existir, o cabeçalho sai sem imagem.
LOGO = os.path.join(SKILL_DIR, "assets", "logo.png")

# ---------- Dados da empresa (preencher antes de usar; vazios = não aparecem) ----------
EMPRESA = ""
TELEFONE = ""
RODAPE_VALIDADE = "Proposta válida conforme condições acordadas com o cliente."

NAVY = RGBColor(0x1F, 0x2B, 0x4D)
GREY = RGBColor(0x44, 0x44, 0x44)
LIGHT_GREY = RGBColor(0x88, 0x88, 0x88)
HEAD_HEX = "F3F5FA"
GRID_HEX = "D9DEE8"


def dec(v):
    return Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def brl(v):
    s = f"{dec(v):,.2f}"  # 70,550.00
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def num(v):
    return f"{v:g}".replace(".", ",")


def validar_itens(itens):
    """Recalcula cada item. Devolve a lista corrigida e os avisos."""
    avisos, corrigidos = [], []
    for i, it in enumerate(itens, 1):
        q, vu = it["quantidade"], it["valor_unitario"]
        calc = dec(Decimal(str(q)) * Decimal(str(vu)))
        informado = it.get("valor_total")
        if informado is not None and dec(informado) != calc:
            avisos.append(
                f"Item {i}: total informado {brl(informado)} difere do cálculo "
                f"({num(q)} x {brl(vu)} = {brl(calc)}). Usado {brl(calc)}."
            )
        corrigidos.append({**it, "valor_total": calc})
    return corrigidos, avisos


def set_cell_shading(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def set_borders(table, top=True, bottom=True, color=GRID_HEX):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        on = (edge == "top" and top) or (edge == "bottom" and bottom)
        if on:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "6")
            el.set(qn("w:color"), color)
        else:
            el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)


def run(p, text, bold=False, size=9.5, color=GREY):
    r = p.add_run(text)
    r.bold = bold
    r.font.size = Pt(size)
    r.font.color.rgb = color
    r.font.name = "Arial"
    return r


def para(container, text="", bold=False, size=9.5, color=GREY, align=None, before=0, after=0):
    p = container.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    if text:
        run(p, text, bold=bold, size=size, color=color)
    return p


def cell_text(cell, text, bold=False, size=9, color=GREY, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(3)
    run(p, text, bold=bold, size=size, color=color)


def build_docx(path, dados, itens, total):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)  # A4
    sec.left_margin = sec.right_margin = Mm(20)
    sec.top_margin, sec.bottom_margin = Mm(14), Mm(16)
    sec.footer_distance = Mm(8)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(9.5)

    # Rodapé fixo
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run(fp, RODAPE_VALIDADE, size=7.5, color=LIGHT_GREY)

    # Logo (cabeçalho fixo)
    if os.path.isfile(LOGO):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(6)
        p.add_run().add_picture(LOGO, width=Mm(150))

    para(doc, "ORÇAMENTO DE SERVIÇOS", bold=True, size=18, color=NAVY, before=4, after=4)
    p = para(doc)
    run(p, "CLIENTE: ", bold=True)
    run(p, dados["cliente"])
    p = para(doc)
    run(p, "DATA DO ORÇAMENTO: ", bold=True)
    run(p, dados["data"])
    para(doc, "Conforme solicitado, apresentamos proposta para execução dos serviços descritos abaixo:",
         before=6, after=8)

    # Tabela de serviços
    headers = ["ITEM", "DESCRIÇÃO DOS SERVIÇOS", "UND", "QTD", "VALOR UNIT.", "VALOR"]
    widths = [Mm(13), Mm(79), Mm(14), Mm(14), Mm(27), Mm(23)]  # soma = 170 mm (largura útil)
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_borders(table, top=True, bottom=True)
    for i, w in enumerate(widths):
        table.columns[i].width = w
    for i, h in enumerate(headers):
        c = table.rows[0].cells[i]
        c.width = widths[i]
        set_cell_shading(c, HEAD_HEX)
        al = WD_ALIGN_PARAGRAPH.LEFT if i == 1 else WD_ALIGN_PARAGRAPH.CENTER
        cell_text(c, h, bold=True, size=8.5, color=NAVY, align=al)

    for n, it in enumerate(itens, 1):
        row = table.add_row().cells
        vals = [
            (f"{n:02d}", WD_ALIGN_PARAGRAPH.CENTER),
            (it["descricao"], WD_ALIGN_PARAGRAPH.LEFT),
            (it.get("unidade", "un"), WD_ALIGN_PARAGRAPH.CENTER),
            (num(it["quantidade"]), WD_ALIGN_PARAGRAPH.CENTER),
            (brl(it["valor_unitario"]), WD_ALIGN_PARAGRAPH.RIGHT),
            (brl(it["valor_total"]), WD_ALIGN_PARAGRAPH.RIGHT),
        ]
        for i, (txt, al) in enumerate(vals):
            row[i].width = widths[i]
            cell_text(row[i], txt, size=9, align=al)

    # Materiais inclusos
    if dados.get("materiais"):
        para(doc, "Materiais inclusos no valor", bold=True, size=10, color=NAVY, before=10, after=3)
        for m in dados["materiais"]:
            p = doc.add_paragraph(style="List Bullet")
            p.paragraph_format.space_after = Pt(1)
            run(p, m, size=9)

    # Total
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    t2 = doc.add_table(rows=1, cols=2)
    t2.alignment = WD_TABLE_ALIGNMENT.CENTER
    t2.autofit = False
    set_borders(t2, top=True, bottom=True, color="1F2B4D")
    t2.columns[0].width, t2.columns[1].width = Mm(90), Mm(80)
    c0, c1 = t2.rows[0].cells
    c0.width, c1.width = Mm(90), Mm(80)
    cell_text(c0, "VALOR TOTAL DA PROPOSTA", bold=True, size=10, color=NAVY)
    cell_text(c1, brl(total), bold=True, size=17, color=NAVY, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # Assinatura fixa
    if EMPRESA:
        para(doc, EMPRESA, bold=True, size=11, color=NAVY, before=10)
    if TELEFONE:
        para(doc, TELEFONE, size=9.5)

    doc.core_properties.title = f"Orçamento - {dados['cliente']}"
    doc.core_properties.author = EMPRESA or "Orçamento"
    doc.save(path)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    with open(sys.argv[1], encoding="utf-8") as f:
        dados = json.load(f)
    out_dir = sys.argv[2] if len(sys.argv) > 2 else "/mnt/user-data/outputs"
    os.makedirs(out_dir, exist_ok=True)

    itens_in = dados.get("itens") or [{
        "descricao": dados["descricao_servico"],
        "unidade": dados.get("unidade", "un"),
        "quantidade": dados["quantidade"],
        "valor_unitario": dados["valor_unitario"],
        "valor_total": dados.get("valor_total"),
    }]
    itens, avisos = validar_itens(itens_in)
    total = sum(dec(it["valor_total"]) for it in itens)

    if dados.get("itens") is None and dados.get("valor_total") is not None \
            and dec(dados["valor_total"]) != total:
        avisos.append(f"Total geral informado {brl(dados['valor_total'])} difere do cálculo "
                      f"({brl(total)}). Usado {brl(total)}.")

    base = dados.get("nome_arquivo") or f"Orcamento_{dados['cliente']}".replace(" ", "_").replace(".", "")
    docx_path = os.path.join(out_dir, base + ".docx")
    pdf_path = os.path.join(out_dir, base + ".pdf")

    build_docx(docx_path, dados, itens, total)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
                   check=True, capture_output=True)

    for a in avisos:
        print("AVISO:", a)
    print("DOCX:", docx_path)
    print("PDF:", pdf_path)


if __name__ == "__main__":
    main()
