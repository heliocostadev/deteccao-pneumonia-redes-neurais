# -*- coding: utf-8 -*-
"""Gera a versão ABNT (padrão Católica SC) da Tarefa 1 em .docx e .pdf.

Formatação baseada na skill "relatorio-abnt" usada no PAC Extensionista VIII:
A4, margens 3/3/2/2 cm, Arial 12, espaçamento 1,5, recuo de 1,25 cm,
seções primárias em caixa alta e negrito, capa sem número de página e
numeração no canto superior direito a partir da Introdução.

Uso:  python gerar_tarefa1_abnt.py
Saída: Tarefa1_DefinicaoProblema_ABNT.docx e .pdf (o PDF é exportado pelo Word).
Texto entre *asteriscos* sai em itálico; entre **dois asteriscos**, em negrito.
"""
import re
import subprocess
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

AQUI = Path(__file__).resolve().parent
DOCX = AQUI / "Tarefa1_DefinicaoProblema_ABNT.docx"
PDF = DOCX.with_suffix(".pdf")

PROFESSOR = "Gilsiley Henrique Daru"
INTEGRANTES = ["HÉLIO COSTA", "VICTOR MOY", "VINICIUS ZANATTA"]
TITULO = ("Detecção de pneumonia em radiografias de tórax pediátricas "
          "com redes neurais convolucionais")

# ------------------------------------------------------------------ textos
SECOES = [
    ("1 INTRODUÇÃO", [
        "A pneumonia é a principal causa infecciosa de morte em crianças. Em "
        "2019, foi responsável por 14% dos óbitos de menores de cinco anos no "
        "mundo (WORLD HEALTH ORGANIZATION, 2022). A radiografia de tórax é o "
        "exame de imagem mais utilizado para confirmar o diagnóstico, mas sua "
        "leitura depende de radiologistas, que são escassos em muitas regiões.",

        "Este trabalho trata da classificação automática de radiografias de "
        "tórax pediátricas em normais ou com pneumonia, como apoio à triagem, "
        "sem substituir o diagnóstico médico. Serão comparadas uma regressão "
        "logística, usada como *baseline*, uma CNN treinada do zero e uma rede "
        "pré-treinada na ImageNet (MobileNetV2 ou ResNet50) ajustada por "
        "*fine-tuning*, para verificar se as redes neurais superam o "
        "classificador tradicional.",
    ]),
    ("2 JUSTIFICATIVA PARA O USO DE REDES NEURAIS", [
        "Mesmo reduzida a 224 × 224 pixels, cada radiografia tem mais de 50 mil "
        "valores, e os sinais de pneumonia, como opacidades e consolidações, são "
        "padrões locais que mudam de posição, tamanho e intensidade de um exame "
        "para outro. Um classificador tradicional aplicado aos pixels achatados "
        "não considera a vizinhança entre eles e dependeria de atributos "
        "construídos manualmente. As camadas convolucionais aprendem esses "
        "padrões diretamente das imagens. Como a base tem cerca de 5,9 mil imagens, o "
        "*transfer learning* a partir de uma rede pré-treinada na ImageNet "
        "permite reaproveitar representações visuais já aprendidas e reduz o "
        "risco de *overfitting*. Kermany et al. (2018) aplicaram aprendizado "
        "profundo a esta base.",
    ]),
    ("3 TIPO DE TAREFA E FONTE DOS DADOS", [
        "A tarefa é de classificação binária supervisionada de imagens. A "
        "entrada é uma radiografia em escala de cinza, redimensionada e "
        "normalizada, e a saída é a probabilidade de pneumonia, convertida em "
        "classe por um limiar de decisão.",

        "Os dados vêm da base pública *Chest X-Ray Images (Pneumonia)*, "
        "disponível no Kaggle (MOONEY, [2018?]) e derivada do estudo de Kermany "
        "et al. (2018), sob licença CC BY 4.0. As imagens são de pacientes de um "
        "a cinco anos do Guangzhou Women and Children's Medical Center, na "
        "China, já anonimizadas e com rótulos revisados por dois médicos. A "
        "Tabela 1 mostra a distribuição original das imagens.",

        "@TABELA",

        "As classes são desbalanceadas e a validação original tem apenas 16 "
        "imagens. Por isso, o teste original será mantido e usado uma única "
        "vez, e o treino será redividido em treino e validação de forma "
        "estratificada, mantendo cada paciente em uma só partição.",
    ]),
    ("4 MÉTRICA PRINCIPAL", [
        "A métrica principal será a acurácia balanceada, média entre a "
        "sensibilidade (casos de pneumonia detectados) e a especificidade "
        "(exames normais reconhecidos como normais). A acurácia simples não serve para esta "
        "base: um modelo que responde sempre pneumonia acerta 62,5% do teste "
        "(390 de 624 imagens), mas tem acurácia balanceada de 50%. "
        "Sensibilidade, especificidade, F1, AUC-ROC e matriz de confusão serão "
        "métricas complementares, com atenção maior à sensibilidade, porque "
        "deixar de detectar uma pneumonia é o erro mais grave.",
    ]),
]

TABELA = {
    "titulo": "Tabela 1 – Distribuição das imagens por partição e classe",
    "cabecalho": ["Partição", "Normal", "Pneumonia", "Total"],
    "linhas": [
        ["Treino", "1.341", "3.875", "5.216"],
        ["Validação", "8", "8", "16"],
        ["Teste", "234", "390", "624"],
        ["Total", "1.583 (27%)", "4.273 (73%)", "5.856"],
    ],
    "fonte": "Fonte: elaborada pelos autores com base em Mooney ([2018?]).",
}

REFERENCIAS = [
    "KERMANY, D. S. *et al.* Identifying medical diagnoses and treatable "
    "diseases by image-based deep learning. **Cell**, Cambridge, v. 172, n. 5, "
    "p. 1122-1131.e9, 2018. DOI: 10.1016/j.cell.2018.02.010.",

    "MOONEY, P. **Chest X-Ray Images (Pneumonia)**. Kaggle, [2018?]. "
    "Disponível em: https://www.kaggle.com/datasets/paultimothymooney/"
    "chest-xray-pneumonia. Acesso em: 17 nov. 2026.",

    "WORLD HEALTH ORGANIZATION. **Pneumonia in children**. Genebra: WHO, 11 "
    "nov. 2022. Disponível em: https://www.who.int/news-room/fact-sheets/"
    "detail/pneumonia. Acesso em: 17 nov. 2026.",
]

# ------------------------------------------------------------------ helpers
PRETO = RGBColor(0, 0, 0)


def runs(par, texto, tamanho=12, negrito=False):
    """Adiciona texto com *itálico* e **negrito** simples."""
    for parte in re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", texto):
        if not parte:
            continue
        b, i = negrito, False
        if parte.startswith("**"):
            parte, b = parte[2:-2], True
        elif parte.startswith("*"):
            parte, i = parte[1:-1], True
        r = par.add_run(parte)
        r.bold, r.italic = b, i
        r.font.size = Pt(tamanho)
        r.font.name = "Arial"
        r.font.color.rgb = PRETO


def formato(par, alinhamento=WD_ALIGN_PARAGRAPH.JUSTIFY, espaco=1.5,
            recuo=0.0, antes=0):
    pf = par.paragraph_format
    pf.alignment = alinhamento
    pf.line_spacing = espaco
    pf.space_before = Pt(antes)
    pf.space_after = Pt(0)
    pf.first_line_indent = Cm(recuo)
    pf.widow_control = True


def paragrafo(doc, texto="", **kw):
    tamanho = kw.pop("tamanho", 12)
    negrito = kw.pop("negrito", False)
    p = doc.add_paragraph()
    formato(p, **kw)
    if texto:
        runs(p, texto, tamanho, negrito)
    return p


def borda(celula, **lados):
    tcPr = celula._tc.get_or_add_tcPr()
    bordas = OxmlElement("w:tcBorders")
    for lado in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{lado}")
        if lados.get(lado):
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "8")
            el.set(qn("w:color"), "000000")
        else:
            el.set(qn("w:val"), "nil")
        bordas.append(el)
    tcPr.append(bordas)


def campo_pagina(par):
    r = par.add_run()
    r.font.name, r.font.size = "Arial", Pt(11)
    for tipo, texto in (("begin", None), (None, "PAGE"), ("end", None)):
        if tipo:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), tipo)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = texto
        r._r.append(el)


# ------------------------------------------------------------------ documento
doc = Document()
estilo = doc.styles["Normal"]
estilo.font.name = "Arial"
estilo.font.size = Pt(12)
estilo.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")

sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin, sec.left_margin = Cm(3), Cm(3)
sec.bottom_margin, sec.right_margin = Cm(2), Cm(2)
sec.header_distance = Cm(2)

# Capa (texto simples, centralizado, espaçamento simples)
C = WD_ALIGN_PARAGRAPH.CENTER
paragrafo(doc, "CENTRO UNIVERSITÁRIO CATÓLICA SC – CAMPI JOINVILLE",
          alinhamento=C, espaco=1.0)
paragrafo(doc, "CURSO DE ENGENHARIA DE SOFTWARE", alinhamento=C, espaco=1.0)
for n, nome in enumerate(INTEGRANTES):
    paragrafo(doc, nome, alinhamento=C, espaco=1.0, antes=130 if n == 0 else 0)
paragrafo(doc, "APRENDIZAGEM DE MÁQUINAS", alinhamento=C, espaco=1.0,
          antes=150)
paragrafo(doc, "TRABALHO FINAL – TAREFA 1: DEFINIÇÃO DO PROBLEMA",
          alinhamento=C, espaco=1.0, antes=12, negrito=True)
paragrafo(doc, TITULO, alinhamento=C, espaco=1.0, negrito=True)
paragrafo(doc, f"Professor: {PROFESSOR}", alinhamento=C, espaco=1.0, antes=48)
paragrafo(doc, "JOINVILLE – SC", alinhamento=C, espaco=1.0, antes=150)
paragrafo(doc, "2026", alinhamento=C, espaco=1.0)

# Nova seção: texto, com numeração reiniciando em 1 no canto superior direito
corpo = doc.add_section(WD_SECTION.NEW_PAGE)
corpo.header.is_linked_to_previous = False
pg = OxmlElement("w:pgNumType")
pg.set(qn("w:start"), "1")
corpo._sectPr.append(pg)
cab = corpo.header.paragraphs[0]
cab.alignment = WD_ALIGN_PARAGRAPH.RIGHT
campo_pagina(cab)
doc.sections[0].header.is_linked_to_previous = False

primeira = True
for titulo, paragrafos in SECOES:
    if not primeira:
        paragrafo(doc)                      # linha em branco antes do título
    primeira = False
    t = paragrafo(doc, titulo, alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
                  negrito=True)
    t.paragraph_format.keep_with_next = True
    branco = paragrafo(doc)                 # linha em branco após o título
    branco.paragraph_format.keep_with_next = True
    for texto in paragrafos:
        if texto != "@TABELA":
            paragrafo(doc, texto, recuo=1.25)
            continue
        cap = paragrafo(doc, TABELA["titulo"], alinhamento=C, espaco=1.0,
                        tamanho=11, antes=6)
        cap.paragraph_format.keep_with_next = True
        tab = doc.add_table(rows=1 + len(TABELA["linhas"]), cols=4)
        tab.alignment = WD_TABLE_ALIGNMENT.CENTER
        larguras = [Cm(3.6), Cm(3.0), Cm(3.0), Cm(2.4)]
        dados = [TABELA["cabecalho"]] + TABELA["linhas"]
        ultima = len(dados) - 1
        for i, linha in enumerate(dados):
            for j, valor in enumerate(linha):
                cel = tab.cell(i, j)
                cel.width = larguras[j]
                cp = cel.paragraphs[0]
                formato(cp, alinhamento=WD_ALIGN_PARAGRAPH.LEFT if j == 0
                        else WD_ALIGN_PARAGRAPH.CENTER, espaco=1.0)
                runs(cp, valor, 11, negrito=(i == 0 or i == ultima))
                borda(cel, top=(i in (0, 1, ultima)), bottom=(i == ultima))
        paragrafo(doc, TABELA["fonte"], alinhamento=WD_ALIGN_PARAGRAPH.LEFT,
                  espaco=1.0, tamanho=10)
        paragrafo(doc)

# Referências (título sem número, centralizado; entradas em espaço simples)
paragrafo(doc)
r = paragrafo(doc, "REFERÊNCIAS", alinhamento=C, negrito=True)
r.paragraph_format.keep_with_next = True
paragrafo(doc).paragraph_format.keep_with_next = True
for n, ref in enumerate(REFERENCIAS):
    p = paragrafo(doc, ref, alinhamento=WD_ALIGN_PARAGRAPH.LEFT, espaco=1.0,
                  antes=12 if n else 0)

doc.core_properties.title = "Tarefa 1 – Definição do problema"
doc.core_properties.author = ", ".join(n.title() for n in INTEGRANTES)
doc.save(DOCX)
print(f"DOCX gerado: {DOCX}")

# Exporta para PDF com o próprio Word (mesma aparência de um "Salvar como PDF")
ps = (
    "$w = New-Object -ComObject Word.Application; $w.Visible = $false; "
    f"$d = $w.Documents.Open('{DOCX}'); "
    f"$d.SaveAs([ref]'{PDF}', [ref]17); $d.Close(); $w.Quit()"
)
subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
print(f"PDF gerado: {PDF}")
