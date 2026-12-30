# -*- coding: utf-8 -*-
"""Ponte entre o site (Pyodide) e o pacote `cortes`.

analisar(pasta, progresso) -> JSON com as bases do painel
excel()                    -> grava /dados/Base_Cortes.xlsx (aba Dados, botão de baixar)
"""
import json
import math
import sys
import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")   # "Workbook contains no default style": só polui o log

sys.path.insert(0, "/app")

try:
    from cortes import Analise  # noqa: E402
except ModuleNotFoundError as erro:  # worker antigo guardado no cache do navegador
    raise ModuleNotFoundError(
        "Os arquivos do programa não foram carregados (versão antiga em cache no navegador). "
        "Pressione Ctrl+F5 para recarregar a página e tente de novo.") from erro

_estado = {}


_SIMPLES = {str, int, bool, type(None)}


def _limpa(v):
    """NaN/Infinito viram null (o JSON do navegador não aceita NaN) e números do numpy viram números comuns."""
    if isinstance(v, dict):
        return {k: _limpa(x) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        if all(type(x) in _SIMPLES for x in v):         # caso comum (colunas de texto): nada a limpar
            return v
        return [_limpa(x) for x in v]
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):
        try:
            v = v.item()
        except (ValueError, TypeError):
            return str(v)
    if isinstance(v, float) and not math.isfinite(v):
        return None
    return v


def _grava(obj, destino):
    texto = json.dumps(_limpa(obj), ensure_ascii=False, allow_nan=False, default=str)
    if not destino:
        return texto
    with open(destino, "w", encoding="utf-8") as f:     # o resultado vai por arquivo: uma string enorme do Python
        f.write(texto)                                  # para o JavaScript pode chegar corrompida
    return len(texto)


def analisar(pasta, progresso, destino=None):
    analise = Analise(pasta, progresso=progresso)
    _estado["analise"] = analise
    return _grava(analise.executar(), destino)


def procura(mat):
    return _grava(_estado["analise"].procura(mat), None)


def excel(destino):
    with open(destino, "wb") as f:
        f.write(_estado["analise"].excel())
