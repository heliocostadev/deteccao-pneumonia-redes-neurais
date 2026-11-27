"""Construção das redes, treinamento e métricas usados nas Tarefas 3.

Todas as redes recebem imagens uint8 com 1 canal e fazem a normalização
internamente, para que o mesmo array sirva para treino, validação e teste.
"""
from __future__ import annotations

import os
import time

os.environ.setdefault("TF_CPP_MIN_LOG_LEVEL", "2")

import numpy as np
import tensorflow as tf
from sklearn.metrics import (balanced_accuracy_score, confusion_matrix, f1_score,
                             roc_auc_score)

from . import projeto as P

L = tf.keras.layers


# ------------------------------------------------------------------ métricas
def metricas(y, prob, limiar=0.5) -> dict:
    pred = (np.asarray(prob) >= limiar).astype(int)
    tn, fp, fn, tp = confusion_matrix(y, pred, labels=[0, 1]).ravel()
    return {
        "acuracia_balanceada": balanced_accuracy_score(y, pred),
        "sensibilidade": tp / (tp + fn),
        "especificidade": tn / (tn + fp),
        "f1": f1_score(y, pred),
        "auc": roc_auc_score(y, prob),
        "acuracia": (tp + tn) / len(y),
        "vp": int(tp), "fn": int(fn), "vn": int(tn), "fp": int(fp),
        "limiar": float(limiar),
    }


def melhor_limiar(y_val, prob_val) -> float:
    """Limiar que maximiza a acurácia balanceada na VALIDAÇÃO."""
    grade = np.round(np.arange(0.05, 0.96, 0.01), 2)
    notas = [balanced_accuracy_score(y_val, (prob_val >= t).astype(int)) for t in grade]
    return float(grade[int(np.argmax(notas))])


# ------------------------------------------------------------------ dados
def dataset(X, y, lote, embaralhar):
    ds = tf.data.Dataset.from_tensor_slices((X[..., None], y.astype("float32")))
    if embaralhar:
        ds = ds.shuffle(len(X), seed=P.SEMENTE, reshuffle_each_iteration=True)
    return ds.batch(lote).prefetch(tf.data.AUTOTUNE)


def aumento():
    """Data augmentation leve, ativa só em training=True (sem espelhamento)."""
    return tf.keras.Sequential([
        L.RandomRotation(5 / 360, fill_mode="constant", seed=P.SEMENTE),
        L.RandomZoom(0.10, fill_mode="constant", seed=P.SEMENTE),
        L.RandomTranslation(0.05, 0.05, fill_mode="constant", seed=P.SEMENTE),
    ], name="aumento")


# ------------------------------------------------------------------ redes
def mlp(tamanho=64, camadas=(256, 128), dropout=0.3):
    ent = L.Input((tamanho, tamanho, 1))
    x = L.Rescaling(1 / 255.0)(ent)
    x = L.Flatten()(x)
    for n in camadas:
        x = L.Dense(n, activation="relu")(x)
        x = L.Dropout(dropout)(x)
    sai = L.Dense(1, activation="sigmoid")(x)
    return tf.keras.Model(ent, sai, name="mlp")


def cnn(tamanho=128, filtros=(32, 64, 128, 128), densa=128, dropout=0.5, aumentar=True):
    ent = L.Input((tamanho, tamanho, 1))
    x = aumento()(ent) if aumentar else ent
    x = L.Rescaling(1 / 255.0)(x)
    for f in filtros:
        x = L.Conv2D(f, 3, padding="same", activation="relu")(x)
        x = L.BatchNormalization()(x)
        x = L.MaxPooling2D()(x)
    x = L.GlobalAveragePooling2D()(x)
    x = L.Dense(densa, activation="relu")(x)
    x = L.Dropout(dropout)(x)
    sai = L.Dense(1, activation="sigmoid")(x)
    return tf.keras.Model(ent, sai, name="cnn_do_zero")


def transfer(tamanho=224, dropout=0.2, densa=0, aumentar=True):
    """MobileNetV2 pré-treinada na ImageNet, base congelada (fase 1)."""
    base = tf.keras.applications.MobileNetV2(input_shape=(tamanho, tamanho, 3),
                                             include_top=False, weights="imagenet")
    base.trainable = False
    ent = L.Input((tamanho, tamanho, 1))
    x = aumento()(ent) if aumentar else ent
    x = L.Concatenate()([x, x, x])                      # cinza -> 3 canais
    x = L.Rescaling(1 / 127.5, offset=-1.0)(x)          # mesmo que preprocess_input
    x = base(x, training=False)                         # BatchNorm em modo inferência
    x = L.GlobalAveragePooling2D()(x)
    if densa:
        x = L.Dense(densa, activation="relu")(x)
    x = L.Dropout(dropout)(x)
    sai = L.Dense(1, activation="sigmoid")(x)
    modelo = tf.keras.Model(ent, sai, name="mobilenetv2_transfer")
    modelo.base = base
    return modelo


def liberar_topo(modelo, n_camadas):
    """Fase 2 (fine-tuning): libera as últimas n camadas da base, exceto BatchNorm."""
    base = modelo.base
    base.trainable = True
    for camada in base.layers[:-n_camadas]:
        camada.trainable = False
    for camada in base.layers[-n_camadas:]:
        if isinstance(camada, L.BatchNormalization):
            camada.trainable = False


# ------------------------------------------------------------------ treino
def compilar(modelo, taxa):
    modelo.compile(optimizer=tf.keras.optimizers.Adam(taxa),
                   loss="binary_crossentropy",
                   metrics=["accuracy", tf.keras.metrics.AUC(name="auc")])


def treinar(modelo, X_tr, y_tr, X_val, y_val, pesos, taxa=1e-3, epocas=20, lote=64,
            paciencia=5, compilar_antes=True, verbose=2):
    if compilar_antes:
        compilar(modelo, taxa)
    parada = tf.keras.callbacks.EarlyStopping(monitor="val_loss", patience=paciencia,
                                              restore_best_weights=True)
    inicio = time.time()
    hist = modelo.fit(dataset(X_tr, y_tr, lote, True), validation_data=dataset(X_val, y_val, lote, False),
                      epochs=epocas, class_weight=pesos, callbacks=[parada], verbose=verbose)
    historico = {k: [float(v) for v in vals] for k, vals in hist.history.items()}
    historico["melhor_epoca"] = int(np.argmin(historico["val_loss"])) + 1
    historico["segundos"] = round(time.time() - inicio, 1)
    return historico


def prever(modelo, X, lote=64):
    return modelo.predict(dataset(X, np.zeros(len(X)), lote, False), verbose=0).ravel()


def juntar_historicos(h1, h2):
    """Concatena o histórico das duas fases do transfer learning."""
    chaves = [k for k in h1 if isinstance(h1[k], list)]
    junto = {k: h1[k] + h2.get(k, []) for k in chaves}
    junto["fim_fase1"] = len(h1["loss"])
    junto["melhor_epoca"] = int(np.argmin(junto["val_loss"])) + 1
    junto["segundos"] = h1["segundos"] + h2["segundos"]
    return junto
