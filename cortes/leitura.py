# -*- coding: utf-8 -*-
"""Leitura da pasta: acha os arquivos de atividades, o cadastro e (se houver) o catálogo de serviços.

- Atividades: todo arquivo cujo nome começa com "Atividades-" (em qualquer subpasta).
- Cadastro: planilha com as colunas NUM_LIGACAO, SIT_LIG e TOTAL_ECO.
- Catálogo: planilha com as colunas SERVICO e CATEGORIA (a "Descrição serviço"); sem ela vale a cópia do site.
- Religação LISC: relatório de O.S. com as colunas Matrícula, Serviço Executado e Dt. Execução (vem em arquivos separados).
Cada arquivo é reduzido às colunas usadas; o resultado pode vir guardado de uma análise anterior (cache_arquivos).
"""
import html
import io
import os
import re
import unicodedata
import zipfile

import pandas as pd

from . import cache_arquivos, excel_rapido
from .config import REGRAS

EXTENSOES = (".xlsx", ".xlsm", ".xlsb", ".xls", ".csv")
COLUNAS_CADASTRO = ["REFERENCIA", "NUM_LIGACAO", "NOM_CLIENTE", "SIT_LIG", "SUB_CATEGORIA", "TOTAL_ECO",
                    "CIDADE", "NOM_BAIRRO"]
COLUNAS_CATALOGO = ["CODIGO/DESCRICAO", "SERVICO", "CATEGORIA", "Abertura"]


def normaliza(texto):
    """Maiúsculas, sem acento e com espaços simples (para comparar nomes de colunas e descrições)."""
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", t).strip().upper()


def chave(texto):
    """Nome de coluna para comparar: como `normaliza`, mas também sem pontos, espaços e símbolos ('Dt Execução' = 'Dt. Execução')."""
    return re.sub(r"[^A-Z0-9]", "", normaliza(texto))


def _apelidos(nomes):
    return [nomes] if isinstance(nomes, str) else list(nomes)


def lista_arquivos(pasta):
    """Todos os arquivos de planilha da pasta e subpastas (ignora temporários do Excel '~$')."""
    achados = []
    for raiz, _, nomes in os.walk(pasta):
        for nome in nomes:
            if nome.startswith("~$") or not nome.lower().endswith(EXTENSOES):
                continue
            achados.append(os.path.join(raiz, nome))
    return sorted(achados)


def _fonte(caminho):
    """Caminho do arquivo — ou, se for um .xlsx com nomes internos fora do padrão (começando com "/" ou usando "\\",
    comum em arquivos gravados por certos sistemas), uma cópia em memória com os nomes corrigidos."""
    if not caminho.lower().endswith((".xlsx", ".xlsm")):
        return caminho
    try:
        with zipfile.ZipFile(caminho) as z:
            nomes = z.namelist()
            limpos = [n.replace("\\", "/").lstrip("/") for n in nomes]
            if limpos == nomes:
                return caminho
            saida = io.BytesIO()
            with zipfile.ZipFile(saida, "w", zipfile.ZIP_DEFLATED) as nova:
                for original, limpo in zip(nomes, limpos):
                    if limpo and not limpo.endswith("/"):
                        nova.writestr(limpo, z.read(original))
    except zipfile.BadZipFile:
        return caminho                                   # o pandas dá a mensagem; o diagnóstico explica
    saida.seek(0)
    return saida


def _motor(caminho):
    """Motor de leitura explícito: o pandas adivinha o formato procurando "xl/workbook.xml" e falha em .xlsx gravados
    por alguns sistemas, que guardam workbook.xml e sheet1.xml soltos na raiz do zip (sem a pasta "xl/")."""
    c = caminho.lower() if isinstance(caminho, str) else ""
    if c.endswith((".xlsx", ".xlsm")):
        return "openpyxl"
    if c.endswith(".xlsb"):
        return "pyxlsb"                             # Excel binário (precisa do pacote pyxlsb)
    return "xlrd" if c.endswith(".xls") else None


# ===== leitura rápida de .xlsx "plano" =====
# Alguns sistemas gravam o .xlsx com workbook.xml e sheet1.xml soltos na raiz do zip (sem a pasta "xl/") e todas as
# células como texto (t="str"). São arquivos de ~20 MB de XML (centenas de colunas) dos quais só usamos algumas colunas:
# ler só elas é muito mais rápido que carregar tudo no pandas. Qualquer coisa fora do padrão volta para a leitura normal.
_CEL_CAB = re.compile(rb'<c r="([A-Z]+)1"[^>]*?(?:/>|>(.*?)</c>)', re.S)       # aceita célula vazia <c r="B1" s="1"/>
_VALOR = re.compile(rb"<v>(.*?)</v>|<t[^>]*>(.*?)</t>", re.S)


def _texto_celula(interno):
    m = _VALOR.search(interno or b"")
    if not m:
        return None
    v = (m.group(1) if m.group(1) is not None else m.group(2)).decode("utf-8", "replace")
    v = html.unescape(v) if "&" in v else v
    return v if v != "" else None


def _le_excel(caminho, **opcoes):
    """pd.read_excel: pelo leitor rápido quando o resultado é garantidamente o mesmo; senão, pelo motor de sempre."""
    rapido = excel_rapido.le(caminho, **opcoes)
    return rapido if rapido is not None else pd.read_excel(_fonte(caminho), engine=_motor(caminho), **opcoes)


_ULTIMO_PLANO = {"chave": None, "xml": None}        # (não usado mais: a leitura plana vai em partes)
_BLOCO = 4 << 20                                     # 4 MB do XML descompactado por vez
_LINHA = re.compile(rb'<row\b[^>]*?\br="(\d+)"[^>]*>(.*?)</row>', re.S)
_CEL = re.compile(rb'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
_SI = re.compile(rb"<si>(.*?)</si>", re.S)
_T = re.compile(rb"<t[^>]*>(.*?)</t>", re.S)


def _valor_celula(attrs, interno, sst):
    """Texto da célula: índice da sharedStrings (t="s"), texto em linha ou o próprio valor."""
    v = _texto_celula(interno)
    if v is not None and sst is not None and b't="s"' in attrs:
        try:
            return sst[int(v)]
        except (ValueError, IndexError):
            return None
    return v


_SST = {"chave": None, "lista": None}


def _membro_plano(caminho):
    """Nome interno da planilha que dá para ler em partes, ou None (vai para a leitura normal):
    - .xlsx "plano" do sistema (workbook.xml e sheet1.xml soltos na raiz, células como texto);
    - .xlsx normal (salvo pelo Excel) com uma aba só — os textos vêm da tabela sharedStrings."""
    if not caminho.lower().endswith((".xlsx", ".xlsm")):
        return None
    try:
        with zipfile.ZipFile(caminho) as z:
            nomes = {n.replace("\\", "/").lstrip("/").lower(): n for n in z.namelist()}
            if "xl/workbook.xml" in nomes:
                folhas = [n for n in nomes if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n)]
                return nomes[folhas[0]] if len(folhas) == 1 else None     # várias abas: a escolha fica com a leitura normal
            if "workbook.xml" not in nomes or "sharedstrings.xml" in nomes:
                return None
            folhas = sorted(n for n in nomes if re.fullmatch(r"sheet\d+\.xml", n))
            return nomes[folhas[0]] if folhas else None
    except (zipfile.BadZipFile, KeyError, OSError):
        return None


def _textos_compartilhados(caminho):
    """Lista dos textos de xl/sharedStrings.xml (células t="s" guardam só o índice), lida em partes."""
    try:
        st = os.stat(caminho); ch = (os.path.abspath(caminho), st.st_size, st.st_mtime)
    except OSError:
        ch = None
    if ch is not None and _SST["chave"] == ch:
        return _SST["lista"]
    lista = []
    with zipfile.ZipFile(caminho) as z:
        nome = next((n for n in z.namelist() if n.replace("\\", "/").lstrip("/").lower() == "xl/sharedstrings.xml"), None)
        if nome:
            with z.open(nome) as f:
                resto = b""
                while True:
                    bloco = f.read(_BLOCO)
                    buf = resto + bloco
                    fim = buf.rfind(b"</si>")
                    if fim >= 0:
                        corte = fim + 5
                        for si in _SI.findall(buf, 0, corte):
                            t = b"".join(_T.findall(si)).decode("utf-8", "replace")
                            lista.append(html.unescape(t) if "&" in t else t)
                        resto = buf[corte:]
                    else:
                        resto = buf
                    if not bloco:
                        break
    _SST.update(chave=ch, lista=lista)
    return lista


def _linhas_plano(caminho, membro):
    """(número da linha, XML da linha), lendo o XML em partes: arquivos de 150 MB viram mais de 1 GB de XML,
    que não cabe de uma vez na memória do navegador ("Unable to allocate output buffer")."""
    with zipfile.ZipFile(caminho) as z, z.open(membro) as f:
        resto = b""
        while True:
            bloco = f.read(_BLOCO)
            buf = resto + bloco
            fim = buf.rfind(b"</row>")
            if fim < 0:
                if not bloco:
                    return
                resto = buf
                continue
            corte = fim + len(b"</row>")
            for m in _LINHA.finditer(buf, 0, corte):
                yield int(m.group(1)), m.group(2)
            resto = buf[corte:]
            if not bloco:
                return


def _blocos_plano(caminho, membro):
    """Pedaços do XML (~4 MB) que terminam sempre no fim de uma linha (</row>)."""
    with zipfile.ZipFile(caminho) as z, z.open(membro) as f:
        resto = b""
        while True:
            bloco = f.read(_BLOCO)
            buf = resto + bloco
            fim = buf.rfind(b"</row>")
            if fim >= 0:
                corte = fim + len(b"</row>")
                yield buf[:corte]
                resto = buf[corte:]
            else:
                resto = buf
            if not bloco:
                return


def _valor_rapido(attrs, interno, sst):
    """Como _valor_celula, com atalho para o caso comum <v>…</v> (milhões de células)."""
    if not interno:
        return None
    if interno[:3] == b"<v>" and interno[-4:] == b"</v>":
        v = interno[3:-4]
    else:
        m = _VALOR.search(interno)
        if not m:
            return None
        v = m.group(1) if m.group(1) is not None else m.group(2)
    if not v:
        return None
    if sst is not None and b't="s"' in attrs:
        try:
            return sst[int(v)]
        except (ValueError, IndexError):
            return None
    t = v.decode("utf-8", "replace")
    return html.unescape(t) if "&" in t else t


def _cabecalho_plano(caminho, membro):
    """{letra da coluna: nome} da linha 1 (lê só o começo do arquivo)."""
    sst = _textos_compartilhados(caminho) if membro.lower().startswith("xl/") else None
    for numero, linha in _linhas_plano(caminho, membro):
        if numero == 1:
            return {letra.decode(): (_valor_celula(attrs, interno, sst) or "").strip() for letra, attrs, interno in _CEL.findall(linha)}
        break
    return {}


def _le_colunas_plano(caminho, colunas):
    """DataFrame (texto) só com `colunas` — ou None se o arquivo não é plano ou não tem o cabeçalho esperado."""
    membro = _membro_plano(caminho)
    if membro is None:
        return None
    cab = _cabecalho_plano(caminho, membro)
    por_nome = {}
    for letra, nome in cab.items():
        por_nome.setdefault(chave(nome), letra)
    alvo = {c: por_nome.get(chave(c)) for c in colunas}
    if not any(alvo.values()):
        return None
    letras = sorted({l for l in alvo.values() if l}, key=lambda l: (len(l), l))
    # procura direto as células das colunas usadas (a linha vem na referência: r="F123") — sem passar linha a linha
    celula = re.compile(rb'<c r="(' + "|".join(letras).encode() + rb')(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
    sst = _textos_compartilhados(caminho) if membro.lower().startswith("xl/") else None
    linhas = {}
    for bloco in _blocos_plano(caminho, membro):
        for letra, numero, attrs, interno in celula.findall(bloco):
            if numero != b"1":
                linhas.setdefault(numero, {})[letra] = _valor_rapido(attrs, interno, sst)
    ordem = sorted(linhas, key=int)
    alvo_b = {c: (l.encode() if l else None) for c, l in alvo.items()}
    dados = {c: [linhas[n].get(alvo_b[c]) if alvo_b[c] else None for n in ordem] for c in colunas}
    return pd.DataFrame(dados, columns=list(colunas), dtype=object)


def diagnostico(caminho):
    """Texto curto para entender um arquivo que não abriu: tamanho, início e nomes internos."""
    try:
        tamanho = os.path.getsize(caminho)
        with open(caminho, "rb") as f:
            inicio = f.read(8)
        partes = [f"{tamanho} bytes", "início " + inicio.hex()]
        if zipfile.is_zipfile(caminho):
            with zipfile.ZipFile(caminho) as z:
                nomes = z.namelist()
            partes.append(f"{len(nomes)} partes: " + ", ".join(nomes[:6]))
        else:
            partes.append("não é um arquivo zip/.xlsx válido (vazio, cortado ou ainda não baixado do OneDrive?)")
        return "; ".join(partes)
    except OSError as erro:
        return f"não foi possível abrir: {erro}"


def _separador(caminho, enc):
    """; , ou tab: o que aparece em mais linhas entre as 30 primeiras (a 1ª pode ser um título)."""
    with open(caminho, encoding=enc) as f:
        linhas = [f.readline() for _ in range(30)]
    return max([";", ",", "\t"], key=lambda sep: (sum(1 for l in linhas if sep in l), sum(l.count(sep) for l in linhas)))


def _amostra_csv(caminho, max_linhas):
    """Primeiras linhas do CSV como tabela, mesmo com um título de uma coluna só acima do cabeçalho."""
    import csv
    for enc in ("utf-8-sig", "latin-1"):
        try:
            sep = _separador(caminho, enc)
            with open(caminho, encoding=enc, newline="") as f:
                linhas = [l for _, l in zip(range(max_linhas), csv.reader(f, delimiter=sep))]
            largura = max((len(l) for l in linhas), default=0)
            return pd.DataFrame([[(c if c.strip() else None) for c in l] + [None] * (largura - len(l)) for l in linhas])
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Não foi possível ler o CSV {os.path.basename(caminho)}")


def _le_csv(caminho, **kw):
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(caminho, sep=_separador(caminho, enc), engine="python", dtype=str, encoding=enc, **kw)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Não foi possível ler o CSV {os.path.basename(caminho)}")


def _cabecalho(caminho, max_linhas=30):
    """(linha do cabeçalho, nomes das colunas) — o cabeçalho pode estar abaixo de um título."""
    membro = None if caminho.lower().endswith(".csv") else _membro_plano(caminho)
    cab = _cabecalho_plano(caminho, membro) if membro else {}
    if sum(1 for n in cab.values() if n) >= 3:          # cabeçalho na linha 1 (sem título acima)
        return 0, [n for _, n in sorted(cab.items(), key=lambda kv: (len(kv[0]), kv[0]))]
    if caminho.lower().endswith(".csv"):
        df = _amostra_csv(caminho, max_linhas)
    else:
        df = _le_excel(caminho, header=None, dtype=str, nrows=max_linhas)
    conhecidos = _nomes_conhecidos()
    melhor, nota = 0, (-1, -1)
    for i in range(len(df)):
        valores = df.iloc[i]
        n = (sum(1 for v in valores.dropna() if chave(v) in conhecidos), int(valores.notna().sum()))
        if n > nota:
            melhor, nota = i, n
    return melhor, [str(c).strip() for c in df.iloc[melhor].tolist()] if len(df) else []


def _le_colunas(caminho, linha, colunas):
    """Lê só as colunas pedidas (pelo nome normalizado) e devolve com os nomes de `colunas`."""
    if linha == 0:
        rapido = _le_colunas_plano(caminho, colunas)
        if rapido is not None:
            return rapido
    alvo = {chave(c): c for c in colunas}
    usar = lambda c: chave(c) in alvo  # noqa: E731
    if caminho.lower().endswith(".csv"):
        df = _le_csv(caminho, skiprows=linha, header=0, usecols=usar)     # pula o título acima do cabeçalho
    else:
        df = _le_excel(caminho, header=linha, dtype=str, usecols=usar)
    df.columns = [alvo[chave(c)] for c in df.columns]
    df = df.loc[:, ~df.columns.duplicated()]
    for c in colunas:
        if c not in df.columns:
            df[c] = None
    return df[colunas]


def _nomes_conhecidos():
    """Nomes de coluna que o painel procura (para achar a linha do cabeçalho)."""
    arq = REGRAS["arquivos"]
    nomes = list(REGRAS["colunas_atividades"].values()) + [n for v in REGRAS["religacao_lisc"]["colunas"].values() for n in _apelidos(v)]
    nomes += arq["colunas_cadastro"] + arq["colunas_catalogo"] + COLUNAS_CADASTRO + COLUNAS_CATALOGO
    return {chave(n) for n in nomes}


def _colunas_lisc(nomes):
    """({campo: nome da coluna achada}, [campos obrigatórios que faltam]) para a planilha de religação LISC."""
    nomes = {chave(n): n for n in nomes if n is not None and str(n).strip() and str(n) != "nan"}
    achadas = {}
    for campo, apelidos in REGRAS["religacao_lisc"]["colunas"].items():
        for a in _apelidos(apelidos):
            if chave(a) in nomes:
                achadas[campo] = nomes[chave(a)]
                break
    return achadas, [c for c in REGRAS["religacao_lisc"]["obrigatorias"] if c not in achadas]


def motivo_nao_usado(caminho):
    """Por que um arquivo não foi reconhecido (para a aba Dados)."""
    _, nomes = _cabecalho(caminho)
    preenchidos = [n for n in nomes if n is not None and str(n).strip() and str(n) != "nan"]
    if not preenchidos:
        return "planilha vazia: nenhuma célula preenchida (abra no Excel e salve de novo com os dados, ou exporte outra vez)"
    _, faltam = _colunas_lisc(preenchidos)
    if "RELIG" in chave(os.path.basename(caminho)) or len(faltam) < len(REGRAS["religacao_lisc"]["obrigatorias"]):
        nomes_campo = {"matricula": "Matrícula", "servico": "Serviço Executado", "data": "Dt. Execução"}
        return "parece religação LISC/autoreligação, mas falta a coluna " + ", ".join(nomes_campo.get(c, c) for c in faltam)
    return "não é atividades, religação LISC, cadastro nem catálogo"


def tipo_arquivo(caminho):
    """'atividades', 'religacao_lisc', 'cadastro', 'catalogo' ou None (arquivo que não é usado)."""
    arq = REGRAS["arquivos"]
    if os.path.basename(caminho).lower().startswith(arq["prefixo_atividades"].lower()):
        return "atividades"
    if chave(REGRAS["conferencia"]["nome_contem"]) in chave(os.path.basename(caminho)):
        return "conferencia"
    _, nomes = _cabecalho(caminho)
    nomes = {chave(n) for n in nomes}
    if all(chave(c) in nomes for c in arq.get("colunas_atividades_minimas", [])) and arq.get("colunas_atividades_minimas"):
        return "atividades"                         # base do dia com outro nome, mas com as colunas das atividades
    if not _colunas_lisc(nomes)[1]:
        return "religacao_lisc"
    if all(chave(c) in nomes for c in arq["colunas_cadastro"]):
        return "cadastro"
    if arq.get("colunas_compulsoria") and all(chave(c) in nomes for c in arq["colunas_compulsoria"]):
        return "compulsoria"
    if all(chave(c) in nomes for c in arq["colunas_catalogo"]):
        return "catalogo"
    return None


def le_atividades(caminho):
    linha, _ = _cabecalho(caminho)
    colunas = list(REGRAS["colunas_atividades"].values())
    df = _le_colunas(caminho, linha, colunas)
    df.columns = list(REGRAS["colunas_atividades"].keys())
    df = df.dropna(how="all")
    df["fonte"] = "atividades"
    return df


def le_religacao_lisc(caminho):
    """Relatório de religação LISC no mesmo formato das atividades: cada O.S. com Dt. Execução é uma religação Finalizada."""
    linha, nomes = _cabecalho(caminho)
    achadas, _ = _colunas_lisc(nomes)
    campos = list(REGRAS["religacao_lisc"]["colunas"])
    df = _le_colunas(caminho, linha, list(achadas.values()))
    df.columns = list(achadas.keys())
    for c in campos:
        if c not in df.columns:
            df[c] = None
    df = df.dropna(subset=["matricula"])
    os_ = df["os"].astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    ano = df["ano"].astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    data_ok = df["data"].notna() & (df["data"].astype("string").str.strip() != "")
    saida = pd.DataFrame({c: None for c in REGRAS["colunas_atividades"]}, index=df.index)
    saida["id"] = ("OS " + os_ + "/" + ano.fillna("")).where(os_.notna() & (os_ != ""))
    for c in ("recurso", "matricula", "servico", "data", "cidade"):
        saida[c] = df[c]
    saida["status"] = pd.Series("Finalizada", index=df.index).where(data_ok)
    saida["fonte"] = "religacao_lisc"
    return saida.reset_index(drop=True)


def le_cadastro(caminho):
    linha, _ = _cabecalho(caminho)
    return _le_colunas(caminho, linha, COLUNAS_CADASTRO).dropna(subset=["NUM_LIGACAO"])


def le_compulsoria(caminho):
    """Planilha de religa compulsória: só as matrículas (NUM_LIGACAO)."""
    linha, _ = _cabecalho(caminho)
    return _le_colunas(caminho, linha, ["NUM_LIGACAO"]).dropna(subset=["NUM_LIGACAO"])


def le_catalogo(caminho):
    linha, _ = _cabecalho(caminho)
    return _le_colunas(caminho, linha, COLUNAS_CATALOGO).dropna(subset=["SERVICO"])


def le_conferencia(caminho):
    """Planilha de conferência (base antiga do Excel): entre as abas com NUM_LIGACAO e DATA_CONCLUSAO, a que tem mais
    colunas da conferência (religação, pós-corte, régua…) e, empatando, mais linhas. Para ser rápido mesmo em pastas
    de trabalho grandes, escolhe a aba só pelo cabeçalho e pelo tamanho gravado no arquivo, e lê só ela e só as colunas usadas."""
    col = REGRAS["conferencia"]["colunas"]
    acha = lambda nomes, campo: next((n for a in _apelidos(col[campo]) for n in nomes if chave(n) == chave(a)), None)  # noqa: E731
    nota = lambda nomes: sum(1 for c in col if acha(nomes, c))  # noqa: E731
    if caminho.lower().endswith(".csv"):
        linha, nomes = _cabecalho(caminho)
        df = _le_csv(caminho, skiprows=linha, header=0)
        aba = ""
    else:
        candidatas = []                                   # (nota, linhas, aba, linha do cabeçalho)
        if _motor(caminho) == "openpyxl":
            import openpyxl
            wb = openpyxl.load_workbook(_fonte(caminho), read_only=True, data_only=True)
            try:
                for ws in wb.worksheets:
                    for i, valores in enumerate(ws.iter_rows(max_row=15, values_only=True)):
                        nomes = [str(v).strip() for v in valores if isinstance(v, str)]
                        if acha(nomes, "matricula") and acha(nomes, "data"):
                            candidatas.append((nota(nomes), ws.max_row or 0, ws.title, i))
                            break
            finally:
                wb.close()
        else:
            xl = pd.ExcelFile(_fonte(caminho), engine=_motor(caminho))
            for aba in xl.sheet_names:
                topo = xl.parse(aba, header=None, nrows=15, dtype=str)
                for i in range(len(topo)):
                    nomes = [str(v).strip() for v in topo.iloc[i].tolist() if isinstance(v, str)]
                    if acha(nomes, "matricula") and acha(nomes, "data"):
                        candidatas.append((nota(nomes), 0, aba, i))
                        break
        if not candidatas:
            raise ValueError("planilha de conferência sem as colunas NUM_LIGACAO e DATA_CONCLUSAO")
        alvo = {chave(a) for c in col for a in _apelidos(col[c])}
        melhor = None
        # a maior aba primeiro; se ela vier quase vazia (fórmulas sem o valor gravado), tenta as próximas (no máximo 3 leituras)
        for n, declaradas, aba_c, linha in sorted(candidatas, key=lambda c: (c[0], c[1]), reverse=True)[:3]:
            lida = _le_excel(caminho, sheet_name=aba_c, header=linha, usecols=lambda nome: chave(nome) in alvo).dropna(how="all")
            m = acha([str(x) for x in lida.columns], "matricula")
            cheias = int(lida[m].notna().sum()) if m else 0
            if melhor is None or (n, cheias) > (melhor[0], melhor[1]):
                melhor = (n, cheias, aba_c, lida)
            if not declaradas or cheias >= 0.5 * max(declaradas - linha - 1, 1):
                break
        _, _, aba, df = melhor
    df = df.dropna(how="all")
    nomes = [str(c) for c in df.columns]
    saida = pd.DataFrame(index=df.index)
    for campo in col:
        achado = acha(nomes, campo)
        saida[campo] = df[achado].astype(object) if achado else None
    saida["aba"] = aba or ""
    return saida.dropna(subset=["matricula"]).reset_index(drop=True)


LEITORES = {"atividades": le_atividades, "religacao_lisc": le_religacao_lisc, "cadastro": le_cadastro, "catalogo": le_catalogo, "conferencia": le_conferencia, "compulsoria": le_compulsoria}
DESTINO = {"atividades": "atividades", "religacao_lisc": "atividades", "cadastro": "cadastro", "catalogo": "catalogo", "conferencia": "conferencia", "compulsoria": "compulsoria"}


def le_pasta(pasta, progresso=None):
    """Lê a pasta inteira. Devolve {'atividades': df, 'cadastro': df|None, 'catalogo': df|None, 'arquivos': [...]}."""
    cache_arquivos.configura(pasta)
    arquivos = lista_arquivos(pasta)
    partes = {"atividades": [], "cadastro": [], "catalogo": [], "conferencia": [], "compulsoria": []}
    relatorio = []
    for i, caminho in enumerate(arquivos):
        rel = os.path.relpath(caminho, pasta).replace(os.sep, "/")
        if progresso:
            progresso(5 + int(60 * i / max(len(arquivos), 1)), f"Lendo {rel} ({i + 1} de {len(arquivos)})")
        try:
            guardado = cache_arquivos.carrega(caminho)
            if guardado is not None:
                tipo, df = guardado
            elif cache_arquivos.em_cache(caminho):           # a leitura guardada não abriu e o arquivo não veio
                raise ValueError("a leitura guardada deste arquivo não abriu; ela foi descartada — clique em ↻ Atualizar")
            else:
                cache_arquivos.materializa(caminho)
                tipo = tipo_arquivo(caminho)
                df = LEITORES[tipo](caminho) if tipo else motivo_nao_usado(caminho)   # sem tipo: guarda o motivo
                cache_arquivos.guarda(caminho, (tipo, df))
        except Exception as erro:  # um arquivo com problema não para a análise
            relatorio.append({"arquivo": rel, "tipo": "erro", "linhas": 0,
                              "obs": f"{str(erro)[:150]} | {diagnostico(caminho)}"[:400]})
            continue
        finally:
            cache_arquivos.libera(caminho)
            _ULTIMO_PLANO.update(chave=None, xml=None)
            _SST.update(chave=None, lista=None)
            excel_rapido.solta()
        if tipo is None:
            obs = df if isinstance(df, str) else "não é atividades, religação LISC, cadastro nem catálogo"
            relatorio.append({"arquivo": rel, "tipo": "não usado", "linhas": 0, "obs": obs})
            continue
        df = df.assign(arquivo=rel)
        partes[DESTINO[tipo]].append(df)
        relatorio.append({"arquivo": rel, "tipo": tipo, "linhas": int(len(df)),
                          "obs": "já lido antes" if cache_arquivos.em_cache(caminho) else ""})
    junta = lambda lista: pd.concat(lista, ignore_index=True) if lista else None  # noqa: E731
    return {"atividades": junta(partes["atividades"]), "cadastro": junta(partes["cadastro"]),
            "catalogo": junta(partes["catalogo"]), "conferencia": junta(partes["conferencia"]),
            "compulsoria": junta(partes["compulsoria"]), "arquivos": relatorio}
