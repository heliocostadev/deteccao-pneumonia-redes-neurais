# -*- coding: utf-8 -*-
"""Gera o PDF da Tarefa 1 (Definição do problema) do Trabalho Final.

Uso:  python gerar_tarefa1.py
Saída: tarefa1_definicao_problema.pdf (mesma pasta deste script)

Para alterar o texto, edite as strings abaixo e rode o script de novo.
O documento deve continuar com no máximo 2 páginas.
"""
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.enums import TA_JUSTIFY, TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

AQUI = Path(__file__).resolve().parent
SAIDA = AQUI / "tarefa1_definicao_problema.pdf"

# Fonte: Arial do Windows (acentuação completa); Helvetica como alternativa.
try:
    pdfmetrics.registerFont(TTFont("Corpo", "C:/Windows/Fonts/arial.ttf"))
    pdfmetrics.registerFont(TTFont("Corpo-B", "C:/Windows/Fonts/arialbd.ttf"))
    pdfmetrics.registerFont(TTFont("Corpo-I", "C:/Windows/Fonts/ariali.ttf"))
    pdfmetrics.registerFont(TTFont("Corpo-BI", "C:/Windows/Fonts/arialbi.ttf"))
    pdfmetrics.registerFontFamily("Corpo", normal="Corpo", bold="Corpo-B",
                                  italic="Corpo-I", boldItalic="Corpo-BI")
    FONTE, FONTE_B = "Corpo", "Corpo-B"
except Exception:
    FONTE, FONTE_B = "Helvetica", "Helvetica-Bold"

AZUL = colors.HexColor("#1F3A5F")
CINZA = colors.HexColor("#555555")

corpo = ParagraphStyle("corpo", fontName=FONTE, fontSize=9.6, leading=12.6,
                       alignment=TA_JUSTIFY, spaceAfter=4)
item = ParagraphStyle("item", parent=corpo, leftIndent=11, bulletIndent=2,
                      spaceAfter=2)
titulo = ParagraphStyle("titulo", fontName=FONTE_B, fontSize=14, leading=17,
                        alignment=TA_CENTER, textColor=AZUL, spaceAfter=4)
sub = ParagraphStyle("sub", fontName=FONTE, fontSize=9, leading=12,
                     alignment=TA_CENTER, textColor=CINZA)
secao = ParagraphStyle("secao", fontName=FONTE_B, fontSize=10.8, leading=13,
                       textColor=AZUL, spaceBefore=7, spaceAfter=3)
celula = ParagraphStyle("celula", fontName=FONTE, fontSize=8.8, leading=11)
celula_b = ParagraphStyle("celula_b", parent=celula, fontName=FONTE_B)
ref = ParagraphStyle("ref", fontName=FONTE, fontSize=8.2, leading=10.4,
                     leftIndent=10, firstLineIndent=-10, spaceAfter=1.5)


def p(texto, estilo=corpo):
    return Paragraph(texto, estilo)


def lista(itens):
    return [Paragraph(t, item, bulletText="•") for t in itens]


story = []

# ---------------------------------------------------------------- Cabeçalho
story += [
    p("Detecção de pneumonia em radiografias de tórax pediátricas "
      "com redes neurais convolucionais", titulo),
    p("Aprendizagem de Máquinas — Trabalho Final — <b>Tarefa 1: Definição do "
      "problema</b>", sub),
    p("<b>Grupo:</b> Helio Costa, Victor Moy e Vinicius Zanatta"
      " &nbsp;|&nbsp; Novembro de 2026", sub),
    Spacer(1, 6),
]

# ---------------------------------------------------------------- 1. Problema
story += [
    p("1. Contexto e problema", secao),
    p("A pneumonia é a principal causa infecciosa de morte em crianças: segundo "
      "a Organização Mundial da Saúde, respondeu por 14% dos óbitos de menores "
      "de 5 anos em 2019 (740.180 crianças). A radiografia de tórax é o exame de "
      "imagem mais usado para confirmar o diagnóstico, mas sua leitura depende de "
      "radiologistas, profissionais escassos em muitas regiões, e os achados em "
      "crianças podem ser sutis. Atrasos ou erros de interpretação retardam o "
      "tratamento."),
    p("<b>Problema:</b> dada uma radiografia de tórax de um paciente pediátrico, "
      "classificá-la automaticamente como <b>Normal</b> ou <b>Pneumonia</b>, como "
      "ferramenta de apoio à triagem (sem substituir o diagnóstico médico). "
      "<b>Pergunta central:</b> redes neurais convolucionais — treinadas do zero "
      "e com <i>transfer learning</i> — identificam pneumonia com desempenho "
      "superior ao de um classificador tradicional de aprendizagem de máquinas?"),
]

# ---------------------------------------------------------------- 2. Por que RN
story += [
    p("2. Por que redes neurais fazem sentido", secao),
] + lista([
    "<b>Entrada de alta dimensão e com estrutura espacial:</b> mesmo reduzida a "
    "224 × 224 pixels, cada imagem tem mais de 50 mil valores. Os sinais de "
    "pneumonia (opacidades, consolidações, padrões difusos) são padrões locais "
    "que variam em posição, tamanho e intensidade.",
    "<b>Limite dos modelos tradicionais:</b> um classificador aplicado aos pixels "
    "achatados ignora a vizinhança entre eles e dependeria de atributos "
    "construídos manualmente.",
    "<b>Vantagem das CNNs:</b> camadas convolucionais aprendem uma hierarquia de "
    "características (bordas → texturas → estruturas) diretamente dos dados, com "
    "compartilhamento de pesos e tolerância a deslocamentos.",
    "<b>Transfer learning:</b> com cerca de 5,9 mil imagens, partir de uma rede "
    "pré-treinada na ImageNet permite reaproveitar representações visuais "
    "genéricas e reduzir o risco de <i>overfitting</i>. Kermany et al. (2018) "
    "demonstraram o uso de aprendizado profundo nesta mesma base.",
])

# ---------------------------------------------------------------- 3. Tarefa
story += [
    p("3. Tipo de tarefa", secao),
    p("<b>Classificação binária supervisionada de imagens.</b> "
      "<b>Entrada:</b> radiografia de tórax em escala de cinza (JPEG, tamanhos "
      "variados), redimensionada para um tamanho fixo (ex.: 224 × 224) e "
      "normalizada. <b>Saída:</b> probabilidade de pneumonia, convertida em uma "
      "das classes Normal ou Pneumonia por meio de um limiar de decisão."),
]

# ---------------------------------------------------------------- 4. Dados
tabela = [
    [p("Partição original", celula_b), p("Normal", celula_b),
     p("Pneumonia", celula_b), p("Total", celula_b)],
    [p("Treino", celula), p("1.341", celula), p("3.875", celula),
     p("5.216", celula)],
    [p("Validação", celula), p("8", celula), p("8", celula), p("16", celula)],
    [p("Teste", celula), p("234", celula), p("390", celula), p("624", celula)],
    [p("<b>Total</b>", celula), p("<b>1.583 (27%)</b>", celula),
     p("<b>4.273 (73%)</b>", celula), p("<b>5.856</b>", celula)],
]
t = Table(tabela, colWidths=[4.2 * cm, 3.2 * cm, 3.2 * cm, 2.6 * cm],
          hAlign="CENTER")
t.setStyle(TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E3EAF3")),
    ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#F4F6F9")),
    ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#9AA8B8")),
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("TOPPADDING", (0, 0), (-1, -1), 2),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
]))

story += [
    p("4. Fonte dos dados", secao),
    p("<b>Chest X-Ray Images (Pneumonia)</b>, base pública disponível no Kaggle "
      "(Mooney, ver referências), derivada do "
      "estudo de Kermany et al. (2018), licença CC BY 4.0. As imagens são de "
      "pacientes de 1 a 5 anos do Guangzhou Women and Children's Medical Center "
      "(China), já anonimizadas, com rótulos revisados por dois médicos "
      "especialistas. A distribuição original é:"),
    t,
    Spacer(1, 5),
    p("<b>Pontos de atenção para a Tarefa 2:</b> (i) as classes são "
      "desbalanceadas (73% pneumonia); (ii) a validação original tem apenas 16 "
      "imagens, insuficiente para comparar modelos — por isso, o teste original "
      "(624 imagens) será preservado e o treino será redividido em treino e "
      "validação de forma estratificada, com semente fixa; (iii) será verificado "
      "se os nomes dos arquivos identificam o paciente, para que imagens de um "
      "mesmo paciente não fiquem em partições diferentes (vazamento de dados)."),
]

# ---------------------------------------------------------------- 5. Métrica
story += [
    p("5. Métrica principal e justificativa", secao),
    p("<b>Métrica principal: acurácia balanceada</b>, isto é, a média entre a "
      "<b>sensibilidade</b> (proporção de casos de pneumonia detectados) e a "
      "<b>especificidade</b> (proporção de exames normais corretamente "
      "reconhecidos)."),
] + lista([
    "<b>A acurácia simples é enganosa nesta base:</b> um modelo que responde "
    "sempre “pneumonia” obtém 62,5% de acurácia no teste (390/624) sem aprender "
    "nada; sua acurácia balanceada é 50%, o que expõe a falha.",
    "<b>É interpretável clinicamente:</b> combina diretamente as duas taxas que "
    "importam em um exame de triagem, e ambas serão reportadas separadamente.",
    "<b>Métricas complementares:</b> sensibilidade (destacada, pois o falso "
    "negativo — deixar de detectar uma pneumonia — é o erro mais grave), "
    "especificidade, F1, AUC-ROC e matriz de confusão. O limiar de decisão "
    "poderá ser ajustado na validação para priorizar a sensibilidade, com a "
    "escolha documentada.",
])

# ---------------------------------------------------------------- 6. Método
story += [
    p("6. Metodologia prevista", secao),
] + lista([
    "<b>Baseline (fora de redes neurais):</b> regressão logística (scikit-learn) "
    "sobre os pixels de imagens reduzidas e achatadas.",
    "<b>Rede neural 1:</b> CNN treinada do zero (blocos convolução + pooling, "
    "dropout e camada de saída sigmoide).",
    "<b>Rede neural 2:</b> <i>transfer learning</i> com uma rede pré-treinada na "
    "ImageNet (ex.: MobileNetV2 ou ResNet50), com <i>fine-tuning</i>.",
    "<b>Treinamento:</b> pesos de classe para o desbalanceamento; <i>data "
    "augmentation</i> leve apenas no treino (pequenas rotações, zoom e "
    "deslocamentos, sem espelhamento horizontal, que inverteria a anatomia do "
    "tórax); hiperparâmetros da melhor rede ajustados na validação.",
    "<b>Avaliação final:</b> o conjunto de teste será usado uma única vez, com "
    "todos os modelos congelados, sem ajustes posteriores.",
    "<b>Ferramentas:</b> Python, Google Colab (GPU), TensorFlow/Keras, "
    "scikit-learn, NumPy, Matplotlib e GitHub.",
])

# ---------------------------------------------------------------- 7. Limites
story += [
    p("7. Limitações", secao),
    p("Os dados vêm de uma única instituição e de crianças de 1 a 5 anos; os "
      "resultados não devem ser generalizados para adultos, outros hospitais ou "
      "outros equipamentos. O projeto tem finalidade acadêmica e não constitui "
      "ferramenta de diagnóstico validada clinicamente."),
]

# ---------------------------------------------------------------- Referências
story += [
    p("Referências", secao),
    p("KERMANY, D. S. et al. Identifying Medical Diagnoses and Treatable Diseases "
      "by Image-Based Deep Learning. <i>Cell</i>, v. 172, n. 5, p. 1122-1131.e9, "
      "2018. DOI: 10.1016/j.cell.2018.02.010.", ref),
    p("MOONEY, P. <i>Chest X-Ray Images (Pneumonia)</i>. Kaggle. Disponível em: "
      "https://www.kaggle.com/datasets/paultimothymooney/chest-xray-pneumonia.",
      ref),
    p("WORLD HEALTH ORGANIZATION. <i>Pneumonia in children</i> (fact sheet), "
      "11 nov. 2022. Disponível em: "
      "https://www.who.int/news-room/fact-sheets/detail/pneumonia.", ref),
]


def rodape(canvas, doc):
    canvas.saveState()
    canvas.setFont(FONTE, 7.5)
    canvas.setFillColor(CINZA)
    canvas.drawString(2 * cm, 1.1 * cm,
                      "Trabalho Final — Aprendizagem de Máquinas — Tarefa 1")
    canvas.drawRightString(A4[0] - 2 * cm, 1.1 * cm, f"Página {doc.page}")
    canvas.restoreState()


doc = SimpleDocTemplate(
    str(SAIDA), pagesize=A4,
    leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.7 * cm,
    bottomMargin=1.7 * cm,
    title="Tarefa 1 — Detecção de pneumonia em radiografias pediátricas",
    author="Helio Costa, Victor Moy e Vinicius Zanatta",
)
doc.build(story, onFirstPage=rodape, onLaterPages=rodape)
print(f"PDF gerado: {SAIDA}")
