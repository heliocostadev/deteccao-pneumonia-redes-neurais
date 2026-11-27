# -*- coding: utf-8 -*-
"""Gera a apresentação final (PPTX) e exporta o PDF pelo PowerPoint.

Os números vêm dos arquivos em resultados/ (gerados pelos notebooks 02-04).
Uso: python entregas/gerar_slides.py
"""
import json
import subprocess
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from PIL import Image

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))
from src import projeto as P  # noqa: E402

FIG = P.FIGURAS
SAIDA = RAIZ / "entregas" / "apresentacao_final.pptx"

# ------------------------------------------------------------------ paleta
ESCURO = RGBColor(0x14, 0x21, 0x3D)     # filme de raio-X
TEXTO = RGBColor(0x1F, 0x29, 0x37)
SUAVE = RGBColor(0x5B, 0x67, 0x78)
CLARO = RGBColor(0xC9, 0xD6, 0xE3)
FUNDO_CARD = RGBColor(0xF1, 0xF4, 0xF8)
NORMAL = RGBColor(0x3B, 0x7D, 0xD8)      # mesmas cores das figuras
PNEU = RGBColor(0xD8, 0x61, 0x3B)
PNEU_CLARO = RGBColor(0xFB, 0xEA, 0xE4)
BRANCO = RGBColor(0xFF, 0xFF, 0xFF)
FONTE = "Calibri"

# ------------------------------------------------------------------ dados
val = pd.read_csv(P.RESULTADOS / "comparacao_validacao.csv", index_col=0)
teste = pd.read_csv(P.RESULTADOS / "comparacao_teste.csv")
exp = pd.read_csv(P.RESULTADOS / "experimentos_hiperparametros.csv", index_col=0)
final = P.ler_json(P.RESULTADOS / "modelo_final.json")
part = P.carregar_particoes()


def t(modelo, limiar_ini="0,5"):
    linha = teste[(teste.modelo == modelo) & (teste.limiar.str.startswith(limiar_ini))].iloc[0]
    return linha


principal = t("CNN do zero", "validação")
info = part[part.particao == "teste"].sort_values("arquivo").reset_index(drop=True)
prob = np.load(P.RESULTADOS / "predicoes_teste.npz")["CNN_do_zero"]
info["pred"] = (prob >= final["limiar_validacao"]).astype(int)
info["prop"] = info.largura / info.altura
normais = info[info.rotulo == 0].copy()
normais["q"] = pd.qcut(normais.prop, 4, labels=["Q1 mais quadradas", "Q2", "Q3", "Q4 mais largas"])
fp_quartil = (normais.groupby("q", observed=True)["pred"].mean() * 100).round(0)
corr_normais = float(np.corrcoef(normais.prop, prob[info.rotulo == 0])[0, 1])


def br(x, casas=3):
    return f"{x:.{casas}f}".replace(".", ",")


# ------------------------------------------------------------------ helpers
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
W, H = 13.333, 7.5
total_slides = 10


def fundo(slide, cor):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = cor


def texto(slide, x, y, w, h, conteudo, tam=16, cor=TEXTO, negrito=False, alinh=PP_ALIGN.LEFT,
          ancora=MSO_ANCHOR.TOP, nome=None, espaco=6):
    """conteudo: str ou lista de parágrafos; cada parágrafo str ou lista de (texto, {opções})."""
    caixa = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if nome:
        caixa.name = nome
    tf = caixa.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = ancora
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    paragrafos = conteudo if isinstance(conteudo, list) else [conteudo]
    for i, par in enumerate(paragrafos):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = alinh
        p.space_after = Pt(espaco)
        runs = par if isinstance(par, list) else [(par, {})]
        for trecho, op in runs:
            r = p.add_run()
            r.text = trecho
            r.font.name = FONTE
            r.font.size = Pt(op.get("tam", tam))
            r.font.bold = op.get("negrito", negrito)
            r.font.italic = op.get("italico", False)
            r.font.color.rgb = op.get("cor", cor)
    return caixa


def bullets(slide, x, y, w, h, itens, tam=15, cor=TEXTO, espaco=8):
    caixa = texto(slide, x, y, w, h, [it if isinstance(it, list) else [(it, {})] for it in itens],
                  tam=tam, cor=cor, espaco=espaco)
    for p in caixa.text_frame.paragraphs:
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.22))))
        pPr.set("indent", str(-int(Inches(0.22))))
        bu = pPr.makeelement("{http://schemas.openxmlformats.org/drawingml/2006/main}buChar", {"char": "•"})
        pPr.append(bu)
    return caixa


def card(slide, x, y, w, h, cor=FUNDO_CARD, nome=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = 0.06
    s.fill.solid()
    s.fill.fore_color.rgb = cor
    s.line.fill.background()
    s.shadow.inherit = False
    if nome:
        s.name = nome
    return s


def pill(slide, x, y, w, rotulo, cor):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(0.36))
    s.adjustments[0] = 0.5
    s.fill.solid(); s.fill.fore_color.rgb = cor
    s.line.fill.background(); s.shadow.inherit = False
    tf = s.text_frame
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = rotulo
    r.font.name, r.font.size, r.font.bold, r.font.color.rgb = FONTE, Pt(12), True, BRANCO
    return s


def imagem(slide, caminho, x, y, w=None, h=None, nome=None):
    """Insere a imagem cabendo em (w, h) e centralizada nessa área."""
    with Image.open(caminho) as im:
        proporcao = im.width / im.height
    if w and h:
        if w / h > proporcao:
            ww, hh = h * proporcao, h
        else:
            ww, hh = w, w / proporcao
        x, y = x + (w - ww) / 2, y + (h - hh) / 2
    elif w:
        ww, hh = w, w / proporcao
    else:
        ww, hh = h * proporcao, h
    pic = slide.shapes.add_picture(str(caminho), Inches(x), Inches(y), Inches(ww), Inches(hh))
    if nome:
        pic.name = nome
    return pic


def novo_slide(titulo, numero, escuro=False):
    s = prs.slides.add_slide(BLANK)
    fundo(s, ESCURO if escuro else BRANCO)
    if titulo:
        texto(s, 0.6, 0.38, W - 1.2, 0.8, titulo, tam=32, negrito=True, cor=BRANCO if escuro else ESCURO,
              nome="Título")
    rod = texto(s, 0.6, H - 0.45, 8, 0.3, "Trabalho Final — Aprendizagem de Máquinas · Católica SC",
                tam=10, cor=CLARO if escuro else SUAVE)
    rod.name = "Rodapé"
    texto(s, W - 1.6, H - 0.45, 1.0, 0.3, f"{numero}/{total_slides}", tam=10,
          cor=CLARO if escuro else SUAVE, alinh=PP_ALIGN.RIGHT, nome="Número")
    return s


def estilo_grafico(chart, tam=12):
    chart.font.name = FONTE
    chart.font.size = Pt(tam)
    chart.font.color.rgb = TEXTO


def tabela(slide, x, y, w, linhas, larguras, tam=13, destaque=None, altura_linha=0.42):
    nl, nc = len(linhas), len(linhas[0])
    shp = slide.shapes.add_table(nl, nc, Inches(x), Inches(y), Inches(w), Inches(altura_linha * nl))
    tb = shp.table
    for j, lw in enumerate(larguras):
        tb.columns[j].width = Inches(lw)
    for i, linha in enumerate(linhas):
        tb.rows[i].height = Inches(altura_linha)
        for j, valor in enumerate(linha):
            c = tb.cell(i, j)
            c.fill.solid()
            if i == 0:
                c.fill.fore_color.rgb = ESCURO
            elif destaque is not None and i == destaque:
                c.fill.fore_color.rgb = PNEU_CLARO
            else:
                c.fill.fore_color.rgb = BRANCO if i % 2 else FUNDO_CARD
            c.margin_left = c.margin_right = Inches(0.08)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 or (j == 1 and nc > 4) else PP_ALIGN.CENTER
            r = p.add_run(); r.text = str(valor)
            r.font.name, r.font.size = FONTE, Pt(tam)
            r.font.bold = i == 0 or (destaque is not None and i == destaque)
            r.font.color.rgb = BRANCO if i == 0 else TEXTO
    return shp


# ================================================================== slide 1
s = novo_slide(None, 1, escuro=True)
texto(s, 0.7, 1.1, 6.6, 0.4, "TRABALHO FINAL · APRENDIZAGEM DE MÁQUINAS", tam=13, negrito=True, cor=CLARO)
texto(s, 0.7, 1.6, 6.6, 2.4, "Detecção de pneumonia em radiografias de tórax pediátricas", tam=40, negrito=True,
      cor=BRANCO, nome="Título")
texto(s, 0.7, 3.95, 6.6, 0.9, "Regressão logística, MLP, CNN do zero e transfer learning comparados na mesma base",
      tam=18, cor=CLARO)
texto(s, 0.7, 5.15, 6.6, 1.2, [[("Hélio Costa · Victor Moy · Vinicius Zanatta", {"negrito": True, "cor": BRANCO})],
                               "Prof. Gilsiley Henrique Daru · Católica SC · 03/12/2026"], tam=15, cor=CLARO)
imagem(s, FIG / "slide_xray_normal.png", 7.75, 1.0, w=2.45, h=4.9, nome="Raio-X normal")
imagem(s, FIG / "slide_xray_pneumonia.png", 10.35, 1.0, w=2.45, h=4.9, nome="Raio-X pneumonia")
pill(s, 8.22, 5.05, 1.5, "NORMAL", NORMAL)
pill(s, 10.72, 5.05, 1.7, "PNEUMONIA", PNEU)
s.notes_slide.notes_text_frame.text = (
    "HÉLIO (≈45 s). Apresentar o grupo e o tema: classificar radiografias de tórax de crianças em normal ou pneumonia. "
    "Mostrar as duas imagens: à esquerda uma normal (pulmões escuros e bem delimitados), à direita uma pneumonia (áreas mais claras). "
    "Adiantar que comparamos um modelo tradicional com três redes neurais.")

# ================================================================== slide 2
s = novo_slide("O problema: apoiar a triagem de pneumonia em crianças", 2)
texto(s, 0.6, 1.55, 4.6, 1.4, "14%", tam=88, negrito=True, cor=PNEU)
texto(s, 0.6, 2.95, 4.4, 1.2, "dos óbitos de crianças menores de 5 anos em 2019 foram causados por pneumonia (OMS, 2022)",
      tam=17, cor=TEXTO)
texto(s, 0.6, 4.35, 4.4, 1.8, "A radiografia de tórax é o exame de imagem mais usado no diagnóstico, mas a leitura depende "
      "de radiologistas, escassos em muitas regiões.", tam=15, cor=SUAVE)
blocos = [
    ("Tarefa", "Classificação binária supervisionada de imagens: Normal × Pneumonia, como apoio à triagem — sem substituir o médico."),
    ("Pergunta", "Redes neurais (MLP, CNN do zero, transfer learning) superam um classificador tradicional?"),
    ("Métrica principal: acurácia balanceada", "Média entre sensibilidade e especificidade. Um modelo que sempre responde "
     "“pneumonia” teria 62,6% de acurácia no teste, mas só 50% de acurácia balanceada."),
]
for i, (tit, corpo) in enumerate(blocos):
    y = 1.5 + i * 1.78
    card(s, 5.7, y, 7.0, 1.58)
    texto(s, 5.95, y + 0.17, 6.5, 1.3, [[(tit, {"negrito": True, "tam": 18, "cor": ESCURO})], corpo], tam=15)
s.notes_slide.notes_text_frame.text = (
    "HÉLIO (≈1 min). Contexto da OMS. Explicar por que redes neurais fazem sentido: os sinais da doença são padrões espaciais "
    "(opacidades) que variam de posição e tamanho. Justificar a métrica: as classes são desbalanceadas, então a acurácia simples engana.")

# ================================================================== slide 3
s = novo_slide("Dados: 5.856 radiografias de Kermany et al. (2018)", 3)
stats = [("5.824", "imagens após remover 32 cópias duplicadas"), ("74%", "de pneumonia no treino (63% no teste)"),
         ("0", "pacientes em comum entre treino e validação"), ("283", "imagens RGB convertidas para tons de cinza")]
for i, (num, rot) in enumerate(stats):
    x = 0.6 + i * 3.08
    card(s, x, 1.4, 2.88, 1.55)
    texto(s, x + 0.15, 1.45, 2.6, 0.8, num, tam=36, negrito=True, cor=PNEU if i == 1 else ESCURO)
    texto(s, x + 0.15, 2.2, 2.6, 0.7, rot, tam=13, cor=SUAVE)
tabela(s, 0.6, 3.35, 6.1, [["Partição", "Imagens", "% pneumonia", "Uso"],
                           ["Treino", "4.164", "74,1%", "ajustar os pesos"],
                           ["Validação", "1.042", "74,1%", "escolher modelo e hiperparâmetros"],
                           ["Teste", "618", "62,6%", "avaliação final, uma vez"]],
       [1.2, 1.05, 1.3, 2.55], tam=13, altura_linha=0.5)
texto(s, 0.6, 5.5, 6.1, 0.6, "Fonte: Mendeley Data (mesmas imagens do Kaggle), SHA-256 conferido; licença CC BY 4.0.",
      tam=11, cor=SUAVE)
bullets(s, 7.15, 3.3, 5.6, 3.2, [
    "Divisão 80/20 do treino original por paciente e estratificada (StratifiedGroupKFold, semente 42)",
    "Três resoluções: 64 px (baseline e MLP), 128 px (CNN) e 224 px (MobileNetV2)",
    "Normalização dentro do modelo; StandardScaler ajustado só no treino",
    "Pesos de classe do treino: normal 1,93 · pneumonia 0,68",
    "Augmentation só no treino: rotação ±5°, zoom ±10%, deslocamento ±5% — sem espelhar (inverteria o coração)",
], tam=14)
s.notes_slide.notes_text_frame.text = (
    "HÉLIO (≈1 min). Fonte e limpeza: duplicatas removidas, imagens RGB convertidas. Divisão por paciente porque pacientes com pneumonia "
    "têm até 31 imagens — sem isso a validação ficaria otimista. Teste original preservado e usado uma única vez.")

# ================================================================== slide 4
s = novo_slide("Análise exploratória: sinal clínico e um risco de atalho", 4)
imagem(s, FIG / "eda_imagem_media.png", 0.6, 1.3, w=7.4, h=2.55, nome="Imagem média")
card(s, 0.6, 4.2, 3.6, 2.0)
texto(s, 0.8, 4.35, 3.25, 2.2, [[("Sinal clínico", {"negrito": True, "tam": 18, "cor": ESCURO})],
      "Na média das pneumonias, os campos pulmonares são mais claros (opacidades) e o contraste é menor "
      "(desvio padrão 55 × 61)."], tam=14)
card(s, 4.4, 4.2, 3.6, 2.0, cor=PNEU_CLARO)
texto(s, 4.6, 4.35, 3.25, 2.2, [[("Risco de atalho", {"negrito": True, "tam": 18, "cor": PNEU})],
      "As classes vêm com formatos e enquadramentos diferentes: o modelo pode aprender o formato em vez da doença."],
      tam=14)
texto(s, 8.5, 1.35, 4.3, 0.5, "Resolução média original", tam=16, negrito=True, cor=ESCURO)
tabela(s, 8.5, 1.9, 4.25, [["Classe", "Largura × altura", "Proporção"],
                           ["Normal", "1.686 × 1.378 px", "1,25"],
                           ["Pneumonia", "1.194 × 818 px", "1,52"]], [1.25, 1.85, 1.15], tam=13, altura_linha=0.48)
bullets(s, 8.5, 3.55, 4.3, 3.0, [
    "Imagens de pneumonia são menores e mais largas",
    "Ao redimensionar para um quadrado, elas ficam “achatadas” de um jeito diferente das normais",
    "Pacientes com pneumonia têm em média 2,5 imagens (até 31): divisão por paciente",
], tam=14)
s.notes_slide.notes_text_frame.text = (
    "VICTOR (≈1 min). A diferença das médias mostra o sinal esperado (pulmão mais claro na pneumonia), mas também diferenças nas bordas "
    "e no topo, que são de enquadramento. Destacar a tabela de resolução: isso é um possível atalho, e vamos voltar a ele na análise de erros.")

# ================================================================== slide 5
s = novo_slide("Quatro modelos treinados nas mesmas partições", 5)
mod = [
    ("Regressão logística", "Baseline fora de redes neurais", "64 × 64 → 4.096 pixels\nC = 0,001", "4 mil", "Regressão logística"),
    ("MLP", "Rede neural 1 · densa 256-128, dropout 0,3", "64 × 64", "1,08 milhão", "MLP"),
    ("CNN do zero", "Rede neural 2 · 4 blocos conv + BatchNorm, dropout 0,5, augmentation", "128 × 128", "258 mil", "CNN do zero"),
    ("MobileNetV2", "Rede neural 3 · pré-treinada na ImageNet + fine-tuning de 30 camadas", "224 × 224", "2,26 milhões",
     "MobileNetV2 (TL)"),
]
for i, (nome, tipo, entrada, params, chave) in enumerate(mod):
    x = 0.6 + i * 3.08
    melhor = chave == "CNN do zero"
    card(s, x, 1.4, 2.88, 4.55, cor=PNEU_CLARO if melhor else FUNDO_CARD)
    texto(s, x + 0.18, 1.55, 2.55, 0.5, nome, tam=20, negrito=True, cor=ESCURO)
    texto(s, x + 0.18, 2.1, 2.55, 1.1, tipo, tam=13, cor=SUAVE)
    texto(s, x + 0.18, 3.2, 2.55, 1.0, [[("Entrada  ", {"negrito": True}), (entrada.replace("\n", " · "), {})],
                                        [("Parâmetros  ", {"negrito": True}), (params, {})]], tam=13)
    texto(s, x + 0.18, 4.35, 2.55, 0.35, "Acurácia balanceada (validação)", tam=12, cor=SUAVE)
    texto(s, x + 0.18, 4.7, 2.55, 0.8, br(val.loc[chave, "acurácia balanceada"]), tam=36, negrito=True,
          cor=PNEU if melhor else ESCURO)
    if melhor:
        pill(s, x + 0.18, 5.45, 2.0, "melhor na validação", PNEU)
texto(s, 0.6, 6.2, 12.1, 0.7, "Protocolo comum: Adam · binary cross-entropy · pesos de classe · early stopping em val_loss "
      "(restaura os melhores pesos) · semente 42 · seleção pela acurácia balanceada na validação", tam=13, cor=SUAVE)
s.notes_slide.notes_text_frame.text = (
    "VICTOR (≈1 min 30 s). Explicar cada modelo em uma frase. A MLP trata pixels como atributos soltos; a CNN aprende padrões locais; "
    "a MobileNetV2 reaproveita filtros aprendidos na ImageNet. Na validação, os quatro ficaram muito próximos; a CNN venceu por pouco "
    "e foi para o ajuste de hiperparâmetros.")

# ================================================================== slide 6
s = novo_slide("Ajuste da CNN: nenhuma variação superou a configuração inicial", 6)
linhas = [["Exp.", "Alteração (um fator por vez)", "Acur. bal.", "Sensib.", "Especif.", "AUC", "Melhor época"]]
for e, r in exp.iterrows():
    linhas.append([e, r["alteração"].replace(" (notebook 02)", ""), br(r["acurácia balanceada"]),
                   br(r["sensibilidade"]), br(r["especificidade"]), br(r["AUC"]), f"{int(r['melhor época'])} de {int(r['épocas rodadas'])}"])
tabela(s, 0.6, 1.4, 8.3, linhas, [0.65, 3.35, 0.95, 0.85, 0.85, 0.75, 0.9], tam=12, destaque=1, altura_linha=0.55)
texto(s, 0.6, 4.85, 8.3, 0.5, "Valores na validação, limiar 0,5. Linha destacada = configuração escolhida.", tam=11, cor=SUAVE)
card(s, 0.6, 5.45, 8.3, 1.25, cor=PNEU_CLARO)
texto(s, 0.8, 5.55, 7.9, 1.1, [[("Modelo final: ", {"negrito": True, "cor": PNEU}),
      ("CNN do zero, configuração E1, limiar de decisão 0,35 (o que maximizou a acurácia balanceada na validação). "
       "Tudo congelado antes de abrir o teste.", {})]], tam=15, ancora=MSO_ANCHOR.MIDDLE)
bullets(s, 9.25, 1.4, 3.5, 5.2, [
    [("Taxa menor (E2) ", {"negrito": True}), ("não estabilizou a validação e deixou o modelo inclinado a “pneumonia”", {})],
    [("Mais capacidade (E4) ", {"negrito": True}), ("não trouxe ganho e custou 12% mais tempo", {})],
    [("E5 ", {"negrito": True}), ("teve a maior AUC (0,996), mas a regra definida antes usava limiar 0,5", {})],
    [("Diferenças ≈ 1 ponto ", {"negrito": True}), ("— poucas imagens normais da validação", {})],
], tam=14, espaco=12)
s.notes_slide.notes_text_frame.text = (
    "VICTOR (≈1 min 30 s). Mudamos um fator por vez e avaliamos só na validação. Nenhuma variação superou o E1. "
    "Ser honesto sobre o E5: com limiar ajustado ele chegaria a 0,973, mas mantivemos o critério definido antes para não escolher "
    "o modelo de forma otimista. Final: CNN do zero, E1, limiar 0,35 ajustado na validação.")

# ================================================================== slide 7
s = novo_slide("Curvas de treino e validação", 7)
imagem(s, FIG / "curvas_cnn.png", 0.5, 1.25, w=8.4, h=2.75, nome="Curvas CNN")
imagem(s, FIG / "curvas_transfer.png", 0.5, 4.1, w=8.4, h=2.75, nome="Curvas MobileNetV2")
card(s, 9.2, 1.3, 3.55, 2.6)
texto(s, 9.4, 1.42, 3.2, 2.4, [[("CNN do zero (modelo final)", {"negrito": True, "tam": 16, "cor": ESCURO})],
      "Treino cai de forma suave; a validação oscila (picos acima de 3). É instabilidade, não overfitting clássico. "
      "Early stopping recuperou a época 11."], tam=13)
card(s, 9.2, 4.15, 3.55, 2.6)
texto(s, 9.4, 4.27, 3.2, 2.4, [[("MobileNetV2", {"negrito": True, "tam": 16, "cor": ESCURO})],
      "Curvas estáveis. No fine-tuning (faixa laranja) o treino continua caindo e a validação não: início de overfitting. "
      "Melhor época: 15."], tam=13)
s.notes_slide.notes_text_frame.text = (
    "VICTOR (≈1 min). Curvas reais do histórico de treino. Comparar a instabilidade da CNN com a estabilidade da MobileNetV2. "
    "Mostrar a linha tracejada da melhor época e explicar o early stopping.")

# ================================================================== slide 8
s = novo_slide("No teste, as redes convolucionais generalizam muito melhor", 8)
nomes = ["Regressão logística", "MLP", "CNN do zero", "MobileNetV2 (TL)"]
cd = CategoryChartData()
cd.categories = ["Regressão\nlogística", "MLP", "CNN do zero", "MobileNetV2"]
cd.add_series("Validação", [round(float(val.loc[n, "acurácia balanceada"]), 3) for n in nomes])
cd.add_series("Teste", [round(float(t(n)["acurácia balanceada"]), 3) for n in nomes])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.3), Inches(7.3), Inches(5.35), cd)
gf.name = "Gráfico validação x teste"
ch = gf.chart
estilo_grafico(ch, 12)
ch.has_title = True
ch.chart_title.text_frame.text = "Acurácia balanceada (limiar 0,5)"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.legend.include_in_layout = False
va = ch.value_axis
va.minimum_scale, va.maximum_scale, va.major_unit = 0.5, 1.0, 0.1
va.has_major_gridlines = True
va.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xEC)
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = "0.0", False
va.format.line.fill.background()
for serie, cor in zip(ch.series, [CLARO, ESCURO]):
    serie.format.fill.solid(); serie.format.fill.fore_color.rgb = cor
    serie.data_labels.show_value = True
    serie.data_labels.number_format, serie.data_labels.number_format_is_linked = "0.000", False
    serie.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    serie.data_labels.font.size = Pt(11)
ch.plots[0].gap_width = 70
card(s, 8.2, 1.3, 4.55, 2.15)
texto(s, 8.4, 1.38, 4.2, 0.4, "Modelo principal: CNN do zero, limiar 0,35", tam=14, negrito=True, cor=ESCURO)
texto(s, 8.4, 1.78, 2.2, 0.9, br(principal["acurácia balanceada"]), tam=40, negrito=True, cor=PNEU)
texto(s, 8.4, 2.62, 2.2, 0.4, "acurácia balanceada", tam=12, cor=SUAVE)
texto(s, 10.55, 1.9, 2.1, 1.3, [[(f"{100 * principal['sensibilidade']:.1f}%".replace(".", ","), {"negrito": True, "tam": 20, "cor": ESCURO}),
                                 ("  sensibilidade", {"tam": 12, "cor": SUAVE})],
                                [(f"{100 * principal['especificidade']:.1f}%".replace(".", ","), {"negrito": True, "tam": 20, "cor": ESCURO}),
                                 ("  especificidade", {"tam": 12, "cor": SUAVE})]], tam=12)
tabela(s, 8.2, 3.7, 4.55, [["Real \\ previsto", "Normal", "Pneumonia"],
                           ["Normal (231)", str(231 - int(principal["FP"])), str(int(principal["FP"]))],
                           ["Pneumonia (387)", str(int(principal["FN"])), str(387 - int(principal["FN"]))]],
       [1.85, 1.3, 1.4], tam=13, altura_linha=0.48)
texto(s, 8.2, 5.25, 4.55, 1.4, f"MobileNetV2 teve a maior AUC ({br(t('MobileNetV2 (TL)')['AUC'])}). Todas as quedas vêm da "
      "especificidade: o problema no teste são os falsos positivos.", tam=13, cor=SUAVE)
s.notes_slide.notes_text_frame.text = (
    "VINICIUS (≈2 min). Na validação os quatro pareciam empatados; no teste, regressão logística e MLP caem mais de 20 pontos, "
    "as CNNs só cerca de 12. O teste foi usado uma vez, com todos os modelos congelados. O modelo principal acerta 98% das "
    "pneumonias, mas classifica 81 das 231 normais como pneumonia. O limiar 0,35 ajustado na validação piorou o resultado no teste "
    "(0,840 com 0,5): a validação não representava bem o teste.")

# ================================================================== slide 9
s = novo_slide("Análise de erros: o formato da imagem virou atalho", 9)
cd = CategoryChartData()
cd.categories = ["Q1\nmais quadradas", "Q2", "Q3", "Q4\nmais largas"]
cd.add_series("% de normais previstas como pneumonia", [float(v) for v in fp_quartil.values])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.3), Inches(5.6), Inches(3.75), cd)
gf.name = "Gráfico falsos positivos por proporção"
ch = gf.chart
estilo_grafico(ch, 12)
ch.has_title = True
ch.chart_title.text_frame.text = "Normais do teste: falso positivo por quartil de proporção"
ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13)
ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
ch.has_legend = False
va = ch.value_axis
va.minimum_scale, va.maximum_scale, va.major_unit = 0, 100, 25
va.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xE7, 0xEC)
va.tick_labels.number_format, va.tick_labels.number_format_is_linked = '0"%"', False
va.format.line.fill.background()
serie = ch.series[0]
serie.format.fill.solid(); serie.format.fill.fore_color.rgb = NORMAL
serie.data_labels.show_value = True
serie.data_labels.number_format, serie.data_labels.number_format_is_linked = '0"%"', False
serie.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
serie.data_labels.font.size = Pt(12); serie.data_labels.font.bold = True
ch.plots[0].gap_width = 60
bullets(s, 0.6, 5.25, 5.5, 1.7, [
    [("35% ", {"negrito": True}), ("das normais erradas, contra 1,2% das bacterianas e 2,7% das virais", {})],
    [("Correlação ", {"negrito": True}), (f"entre proporção e probabilidade nas normais: {br(corr_normais, 2)}", {})],
], tam=14)
imagem(s, FIG / "gradcam.png", 6.4, 1.3, w=6.4, h=3.6, nome="Grad-CAM")
card(s, 6.4, 5.05, 6.35, 1.3)
texto(s, 6.6, 5.15, 6.0, 1.5, [[("Grad-CAM: ", {"negrito": True, "cor": ESCURO}),
      ("nas pneumonias certas, a atenção está no pulmão. Nos falsos positivos vai para o mediastino e as bordas; "
       "nos falsos negativos, para o coração. Parte das decisões não vem do sinal clínico.", {})]], tam=14)
s.notes_slide.notes_text_frame.text = (
    "VINICIUS (≈1 min 30 s). Retomar o atalho da EDA: no treino, as pneumonias eram as imagens mais largas. No teste, quanto mais larga "
    "a radiografia normal, maior a chance de ser chamada de pneumonia: de 12% a 74%. O Grad-CAM confirma que, nos erros, a rede olha "
    "para fora do pulmão.")

# ================================================================== slide 10
s = novo_slide("Conclusões", 10, escuro=True)
pontos = [
    ("1", "As CNNs superaram o baseline no teste: 0,840 (CNN) e 0,845 (MobileNetV2) contra 0,727 da regressão logística — "
          "na validação, todos pareciam empatados."),
    ("2", "Modelo principal: 98,2% de sensibilidade, mas 64,9% de especificidade — útil para não deixar pneumonias passarem, "
          "com muitos alarmes falsos."),
    ("3", "Mais parâmetros não bastam: a MLP foi o pior modelo; o ganho veio das convoluções e do transfer learning."),
    ("4", "Principal limitação: o modelo aprendeu parte do formato da imagem. Dados de uma única instituição e uma única semente."),
]
for i, (n, frase) in enumerate(pontos):
    y = 1.4 + i * 1.12
    c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.7), Inches(y + 0.05), Inches(0.6), Inches(0.6))
    c.fill.solid(); c.fill.fore_color.rgb = PNEU; c.line.fill.background(); c.shadow.inherit = False
    tf = c.text_frame; tf.margin_left = tf.margin_right = 0
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = n; r.font.name, r.font.size, r.font.bold, r.font.color.rgb = FONTE, Pt(18), True, BRANCO
    texto(s, 1.55, y, 6.6, 1.05, frase, tam=15, cor=BRANCO)
texto(s, 8.75, 1.4, 4.0, 0.5, "Próximos passos", tam=20, negrito=True, cor=BRANCO)
bullets(s, 8.75, 2.0, 4.0, 4.6, [
    "Recortar a região dos pulmões ou preservar a proporção com padding",
    "Treinar e validar com dados de outros hospitais",
    "Calibrar o limiar em dados parecidos com o uso real",
    "Repetir com várias sementes e estabilizar a CNN (ReduceLROnPlateau, lotes maiores)",
], tam=15, cor=CLARO, espaco=12)
s.notes_slide.notes_text_frame.text = (
    "VINICIUS (≈1 min). Responder à pergunta da Tarefa 1: sim, as redes convolucionais foram melhores, e a diferença só apareceu no "
    "teste. Fechar com as limitações e os próximos passos. Lembrar que o projeto é acadêmico e não é ferramenta clínica.")

prs.core_properties.title = "Detecção de pneumonia em radiografias pediátricas"
prs.core_properties.author = "Hélio Costa, Victor Moy e Vinicius Zanatta"
prs.save(SAIDA)
print("PPTX:", SAIDA)

pdf = SAIDA.with_suffix(".pdf")
ps = ("$p = New-Object -ComObject PowerPoint.Application; "
      f"$d = $p.Presentations.Open('{SAIDA}', $true, $false, $false); "
      f"$d.SaveAs('{pdf}', 32); $d.Close(); $p.Quit()")
subprocess.run(["powershell", "-NoProfile", "-Command", ps], check=True)
print("PDF:", pdf)
