# Detecção de pneumonia em radiografias de tórax pediátricas com redes neurais

Trabalho Final de Aprendizagem de Máquinas — Centro Universitário Católica SC (Joinville), 2026
**Grupo:** Hélio Costa, Victor Moy e Vinicius Zanatta · **Professor:** Gilsiley Henrique Daru

Classificação binária de radiografias de tórax de crianças de 1 a 5 anos em **Normal** ou **Pneumonia**, como apoio à triagem. Comparamos um baseline fora de redes neurais (regressão logística) com três redes: MLP, CNN treinada do zero e MobileNetV2 com *transfer learning*. **Métrica principal:** acurácia balanceada (média entre sensibilidade e especificidade), escolhida porque as classes são desbalanceadas.

## Dados

*Chest X-Ray Images (Pneumonia)* — Kermany et al. (2018), *Cell* 172(5). Baixado do [Mendeley Data](https://data.mendeley.com/datasets/rscbjbr9sj/2) (`ChestXRay2017.zip`, 1,24 GB, CC BY 4.0), que tem as mesmas imagens da versão do Kaggle sem exigir login. O notebook 01 baixa o arquivo, confere o SHA-256 e extrai.

| Partição | Imagens | % pneumonia | Uso |
|---|---|---|---|
| Treino | 4.164 | 74,1% | ajustar os pesos |
| Validação | 1.042 | 74,1% | escolher modelos, hiperparâmetros e limiar |
| Teste | 618 | 62,6% | avaliação final, uma única vez |

32 cópias duplicadas foram removidas (5.856 → 5.824 imagens). Treino e validação foram separados por paciente (`StratifiedGroupKFold`, semente 42); o teste original foi preservado.

## Resultados

| Modelo | Acurácia balanceada (validação) | Acurácia balanceada (teste) | AUC (teste) |
|---|---|---|---|
| Regressão logística (baseline) | 0,954 | 0,727 | 0,913 |
| MLP | 0,923 | 0,669 | 0,912 |
| CNN do zero | **0,961** | 0,840 | 0,945 |
| MobileNetV2 (transfer learning) | 0,958 | **0,845** | **0,968** |

Valores com limiar 0,5. **Modelo principal** (escolhido na validação antes do teste): CNN do zero com limiar 0,35 → acurácia balanceada **0,816** no teste, sensibilidade 98,2% e especificidade 64,9%.

Principais conclusões: as redes convolucionais generalizam muito melhor que o baseline e a MLP quando avaliadas no teste, embora todos parecessem empatados na validação; os erros são quase todos falsos positivos, e a análise mostrou que o modelo aprendeu em parte o **formato da imagem** (as pneumonias do treino são mais largas), não só os sinais clínicos — a taxa de falso positivo das normais vai de 12% a 74% conforme a proporção da imagem.

## Estrutura

```
notebooks/
  01_eda_preparacao.ipynb     Tarefa 2: download, qualidade, EDA, divisão e pré-processamento
  02_modelos.ipynb            Tarefa 3: baseline, MLP, CNN do zero e MobileNetV2 (validação)
  03_hiperparametros.ipynb    Tarefa 3: 5 experimentos na melhor rede + curvas
  04_avaliacao_final.ipynb    Tarefa 3: teste (uma vez), matriz de confusão, erros e Grad-CAM
src/
  projeto.py                  caminhos, constantes e leitura dos dados
  modelos.py                  redes, treino e métricas
resultados/                   figuras, históricos de treino, tabelas CSV e modelos
entregas/                     PDFs da Tarefa 1, slides (PPTX/PDF), notebooks em HTML e geradores
dados/                        (gerado pelo notebook 01; não versionado)
```

## Como executar

```bash
pip install -r requirements.txt
cd notebooks
jupyter nbconvert --to notebook --execute --inplace 01_eda_preparacao.ipynb
```

Repita para 02, 03 e 04, nessa ordem. Em CPU (8 threads), o notebook 01 leva cerca de 6 minutos, o 02 cerca de 50 minutos e o 03 cerca de 1h30; o 04 só faz inferência. No **Google Colab** com GPU, envie a pasta do projeto para o Drive, abra os notebooks a partir da pasta `notebooks/` e ative *Ambiente de execução → Alterar tipo → GPU*; o treino fica cerca de 5 a 10 vezes mais rápido.

Os modelos treinados estão em `resultados/modelos/`. Para conferir só a avaliação final, basta rodar o notebook 01 (que baixa e prepara os dados) e depois o 04, sem treinar nada.

O notebook 03 reaproveita experimentos já concluídos (se os arquivos existirem em `resultados/`), para não repetir horas de treino caso a execução seja interrompida.

## Reprodutibilidade e cuidados

- Semente 42 em todas as etapas; mesmas partições para todos os modelos.
- Normalização feita dentro dos modelos; `StandardScaler` ajustado só no treino.
- *Data augmentation* só no treino (rotação ±5°, zoom ±10%, deslocamento ±5%), sem espelhamento horizontal.
- Arquitetura, hiperparâmetros e limiar escolhidos apenas na validação; o teste foi usado uma vez, com todos os modelos congelados, e nenhum resultado do teste alterou decisões.
- Pequenas variações numéricas entre máquinas são esperadas (operações oneDNN/GPU não são totalmente determinísticas).

## Referências

- KERMANY, D. S. *et al.* Identifying medical diagnoses and treatable diseases by image-based deep learning. **Cell**, v. 172, n. 5, p. 1122-1131.e9, 2018.
- WORLD HEALTH ORGANIZATION. **Pneumonia in children**. Fact sheet, 2022.
- SANDLER, M. *et al.* MobileNetV2: Inverted residuals and linear bottlenecks. **CVPR**, 2018.
- SELVARAJU, R. R. *et al.* Grad-CAM: Visual explanations from deep networks via gradient-based localization. **ICCV**, 2017.

O projeto tem finalidade acadêmica e não é uma ferramenta de diagnóstico.
