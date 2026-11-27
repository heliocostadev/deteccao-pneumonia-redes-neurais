"""Constantes e funções compartilhadas pelos notebooks do trabalho final.

Detecção de pneumonia em radiografias de tórax pediátricas.
Grupo: Hélio Costa, Victor Moy e Vinicius Zanatta.
"""
from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path

import numpy as np
import pandas as pd

# ------------------------------------------------------------------ caminhos
RAIZ = Path(__file__).resolve().parents[1]
DADOS = RAIZ / "dados"
DOWNLOAD = DADOS / "download"
BRUTO = DADOS / "bruto"
PROCESSADOS = DADOS / "processados"
RESULTADOS = RAIZ / "resultados"
FIGURAS = RESULTADOS / "figuras"
MODELOS = RESULTADOS / "modelos"

# ------------------------------------------------------------------ dataset
URL_ZIP = ("https://data.mendeley.com/public-files/datasets/rscbjbr9sj/files/"
           "f12eaf6d-6023-432f-acc9-80c9d7393433/file_downloaded")
SHA256_ZIP = "13efc055629733dbab07877f8b3c9f81097840dbcdaa326a8542322c2281ce36"
ARQUIVO_ZIP = DOWNLOAD / "ChestXRay2017.zip"

CLASSES = ["NORMAL", "PNEUMONIA"]          # 0 = normal, 1 = pneumonia
SEMENTE = 42
TAMANHOS = {"baseline": 64, "cnn": 128, "tl": 224}


def sha256(caminho: Path, bloco: int = 1 << 20) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        while parte := f.read(bloco):
            h.update(parte)
    return h.hexdigest()


def paciente_do_arquivo(nome: str, classe: str) -> str:
    """Extrai o identificador do paciente a partir do nome do arquivo.

    Exemplos: 'person1_bacteria_1.jpeg' -> 'person1';
    'IM-0115-0001.jpeg' -> 'IM-0115'; 'NORMAL2-IM-0927-0001.jpeg' -> 'NORMAL2-IM-0927'.
    O prefixo da classe evita colisão entre numerações independentes.
    """
    m = re.match(r"(person\d+)_", nome)
    if m:
        return f"{classe}:{m.group(1)}"
    m = re.match(r"((?:NORMAL2-)?IM-\d+)-", nome)
    if m:
        return f"{classe}:{m.group(1)}"
    return f"{classe}:{Path(nome).stem}"


def carregar_particoes() -> pd.DataFrame:
    return pd.read_csv(PROCESSADOS / "particoes.csv")


def carregar_arrays(tamanho: int, particao: str):
    """Retorna (X uint8 [n, t, t], y int, caminhos) de uma partição."""
    dados = np.load(PROCESSADOS / f"{particao}_{tamanho}.npz", allow_pickle=False)
    return dados["X"], dados["y"], dados["arquivo"]


def salvar_json(obj, caminho: Path):
    caminho.parent.mkdir(parents=True, exist_ok=True)
    caminho.write_text(json.dumps(obj, indent=2, ensure_ascii=False), encoding="utf-8")


def ler_json(caminho: Path):
    return json.loads(Path(caminho).read_text(encoding="utf-8"))
