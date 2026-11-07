# -*- coding: utf-8 -*-
"""
============================================================================
PNCP - VALIDAÇÃO FINAL DO MODELO - VERSÃO DEFESA (PYTHON)
============================================================================
Tradução para Python do script R "Validacao.final.modelo_defesa_05.10.2026_AJUSTADO.r",
com um bloco adicional de checagens de integridade e de robustez.

PARTE A - RÉPLICA DO SCRIPT R (mesmas etapas, mesmos arquivos de saída)
   1. Estatística descritiva completa
   2. Tabelas por grupos (ente, região, pregão, faixa populacional)
   3. Correlações de Spearman e Pearson
   4. Testes não paramétricos (Mann-Whitney e Kruskal-Wallis)
   5. VIF, Breusch-Pagan, RESET e sensibilidade de forma funcional
   6. OLS robusto x cluster x efeitos fixos municipais
   7. Modelos municipais com controles de heterogeneidade
   8. Multinível (intercepto aleatório municipal) e ICC
   9. Hausman (FE x RE)
  10. Robustez com log e winsorização
  11. Economicidade: validação monetária, outliers e modelos

PARTE B - EXTENSÕES (desligue com RODAR_EXTENSOES = False)
  17. Checagens de integridade da base (códigos IBGE, UF, região, IDH, datas)
  18. Robustez adicional: log e winsor com erro clusterizado, Pregão x Ente,
      Pregão por faixa populacional, teste de Mundlak, multinível com região,
      ICC em outras escalas e análise por coorte de divulgação (truncamento)
  19. Planilha única com os coeficientes de todos os modelos

COMO RODAR
   pip install numpy pandas scipy matplotlib openpyxl
   python Validacao_final_modelo_defesa_PNCP.py
   (ou)  python Validacao_final_modelo_defesa_PNCP.py "C:/caminho/base.xlsx"

Testado com Python 3.13 e dois conjuntos de bibliotecas: pandas 2.2 / numpy 2.2 /
scipy 1.15 / matplotlib 3.9 e pandas 3.0 / numpy 2.5 / scipy 1.18 / matplotlib 3.11.

Não depende de statsmodels, linearmodels nem de R: os estimadores estão
escritos em numpy, seguindo as convenções dos pacotes usados no script R
(fixest, lmtest, car, lme4, plm, performance), o que permite conferir os
resultados casa a casa.

DIFERENÇAS CONHECIDAS EM RELAÇÃO AO SCRIPT R
   a) Nas linhas da União, o "-" das colunas municipais é tratado como dado
      ausente. O R o contava como categoria. Por isso, na aba "01 Validacao
      Base", códigos e clusters municipais distintos aparecem com uma unidade
      a menos (4.665 em vez de 4.666) e as faixas populacionais são 7, não 8.
      Pela mesma razão, a aba "03 Missing" mostra essas colunas como ausentes
      nas linhas da União. Nenhum modelo é afetado.
   b) O multinível é estimado por máxima verossimilhança perfilada (exata
      para intercepto aleatório). Os resultados coincidem com os do lme4 até
      a precisão do otimizador dele.
   c) Os arquivos .html e .txt têm rótulos em português e leiaute próprio.
      Os números são os mesmos.
============================================================================
"""

import csv
import hashlib
import json
import math
import os
import platform
import re
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime

import numpy as np
import pandas as pd
import scipy
from scipy import optimize, stats

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker

# ============================================================================
# 0. CONFIGURAÇÃO
# ============================================================================

# Caminho da base. Aceita .xlsx ou .csv (o script usa exatamente o arquivo indicado).
ARQUIVO_DADOS = r"C:/Users/jviei/Downloads/Dados.contratacoes.Uniao.Munic_conc.pregao_2022.2025_05.10.2026.xlsx"

# Pasta de saída. None = subpasta criada ao lado do arquivo de dados.
PASTA_RESULTADOS = None
NOME_PASTA_PADRAO = "Resultados_PY_PNCP_DEFESA_INCT_IDH_PIB"

# Data em que os dados foram baixados do PNCP (usada na análise por coorte).
DATA_COLETA = "2026-05-19"

# Liga ou desliga a Parte B.
RODAR_EXTENSOES = True

# Ao ler um .xlsx grande, grava uma cópia em CSV na pasta de resultados e a
# reutiliza nas próximas execuções, enquanto o .xlsx não mudar.
USAR_CACHE = True

# Limites usados nas checagens de integridade.
IDH_MIN_PLAUSIVEL, IDH_MAX_PLAUSIVEL = 0.40, 0.90
TEMPORALIDADE_MINIMA = 10

COR_GRAFICO = "#2a78d6"
DPI_GRAFICOS = 300
# True desenha os boxplots com eixo vertical em escala logarítmica (as caixas ficam legíveis).
BOXPLOT_ESCALA_LOG = False

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Arial", "Liberation Sans", "DejaVu Sans"]

# ============================================================================
# 1. FUNÇÕES AUXILIARES
# ============================================================================

T0 = time.time()
LOG = []


def log(msg):
    linha = f"[{time.time() - T0:7.1f}s] {msg}"
    print(linha, flush=True)
    LOG.append(linha)


def limpar_nome(nome):
    """Equivalente a janitor::clean_names para um nome de coluna."""
    s = unicodedata.normalize("NFKD", str(nome).strip())
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"([a-z0-9])([A-Z])", r"\1_\2", s)
    s = re.sub(r"([A-Z]+)([A-Z][a-z])", r"\1_\2", s)
    s = re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_").lower()
    return s or "x"


def limpar_nomes(colunas):
    vistos, saida = {}, []
    for c in colunas:
        n = limpar_nome(c)
        vistos[n] = vistos.get(n, 0) + 1
        saida.append(n if vistos[n] == 1 else f"{n}_{vistos[n]}")
    return saida


def converter_numero(s):
    """Converte texto em número, aceitando formato brasileiro (1.234,56) e '-' como ausente."""
    if pd.api.types.is_bool_dtype(s):
        return s.astype(float)
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    x = s.astype("string").str.strip()
    x = x.mask(x.isin(["", "NA", "NaN", "NULL", "null", "-", "--"]))
    x = x.str.replace("R$", "", regex=False).str.replace("%", "", regex=False)
    x = x.str.replace(r"\s+", "", regex=True)
    tem_v = x.str.contains(",", regex=False).fillna(False).astype(bool)
    tem_p = x.str.contains(".", regex=False).fillna(False).astype(bool)
    ambos, so_v = tem_v & tem_p, tem_v & ~tem_p
    if ambos.any():
        x = x.where(~ambos, x.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    if so_v.any():
        x = x.where(~so_v, x.str.replace(",", ".", regex=False))
    return pd.to_numeric(x, errors="coerce").astype(float)


def texto_categoria(s):
    """Texto limpo para variáveis categóricas: '2022.0' vira '2022'; vazio e '-' viram ausente."""
    if pd.api.types.is_numeric_dtype(s):
        v = pd.to_numeric(s, errors="coerce")
        inteiro = v.dropna().mod(1).eq(0).all()
        t = (v.astype("Int64").astype("string") if inteiro else v.astype("string"))
        return t.astype(object).where(v.notna(), np.nan)
    x = s.astype("string").str.strip()
    x = x.str.replace(r"^(-?\d+)\.0+$", r"\1", regex=True)
    x = x.mask(x.isin(["", "-", "--", "NA", "NaN", "NULL", "null"]))
    return x.astype(object).where(x.notna(), np.nan)


def como_fator(s, referencia=None):
    """Equivalente a as.factor + relevel: níveis em ordem alfabética, referência em primeiro."""
    t = texto_categoria(s)
    niveis = sorted(pd.unique(t[pd.notna(t)]))
    if referencia is not None and referencia in niveis:
        niveis = [referencia] + [n for n in niveis if n != referencia]
    return pd.Categorical(t, categories=niveis)


def converter_data(s):
    """Lê datas em ISO (2025-10-07), formato brasileiro (07/10/2025) ou número de série do Excel."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    x = s.astype("string").str.strip()
    melhor = pd.to_datetime(x.str.slice(0, 10), format="%Y-%m-%d", errors="coerce")
    if melhor.notna().mean() < 0.9:
        alt = pd.to_datetime(x.str.slice(0, 10), format="%d/%m/%Y", errors="coerce")
        if alt.notna().mean() > melhor.notna().mean():
            melhor = alt
    if melhor.notna().mean() < 0.9:
        n = pd.to_numeric(x, errors="coerce")
        alt = pd.to_datetime("1899-12-30") + pd.to_timedelta(n, unit="D")
        if alt.notna().mean() > melhor.notna().mean():
            melhor = alt
    return melhor


def winsorizar(x, p=0.01):
    x = np.asarray(x, dtype=float).copy()
    if np.all(np.isnan(x)):
        return x
    q1, q2 = np.nanquantile(x, [p, 1 - p])
    x[x < q1] = q1
    x[x > q2] = q2
    return x


def log1p_seguro(x):
    x = np.asarray(x, dtype=float)
    y = np.full(len(x), np.nan)
    ok = ~np.isnan(x) & (x >= 0)
    y[ok] = np.log1p(x[ok])
    return y


def zscore(x):
    x = np.asarray(x, dtype=float)
    if np.all(np.isnan(x)):
        return np.full(len(x), np.nan)
    dp = np.nanstd(x, ddof=1)
    if np.isnan(dp) or dp == 0:
        return np.full(len(x), np.nan)
    return (x - np.nanmean(x)) / dp


def buscar_coluna(df, candidatos, obrigatoria=True, nome_variavel=""):
    candidatos = [limpar_nome(c) for c in candidatos]
    for c in candidatos:
        if c in df.columns:
            return c
    if obrigatoria:
        raise KeyError(
            f"Coluna obrigatória não encontrada para '{nome_variavel}'. "
            f"Candidatos testados: {', '.join(candidatos)}. Colunas da base: {', '.join(df.columns)}"
        )
    return None


def descritiva_variavel(x):
    x = np.asarray(x, dtype=float)
    x = x[~np.isnan(x)]
    chaves = ["n", "media", "mediana", "desvio_padrao", "minimo", "p01", "p25", "p50", "p75", "p99",
              "maximo", "assimetria", "curtose"]
    if len(x) == 0:
        return dict(zip(chaves, [0] + [np.nan] * 12))
    q = np.quantile(x, [0.01, 0.25, 0.50, 0.75, 0.99])
    return dict(zip(chaves, [
        len(x), x.mean(), np.median(x), x.std(ddof=1) if len(x) > 1 else np.nan, x.min(),
        q[0], q[1], q[2], q[3], q[4], x.max(),
        stats.skew(x, bias=True), stats.kurtosis(x, fisher=False, bias=True),
    ]))


def resumo_grupo(df, chave, com_extremos=True):
    """Tabela de temporalidade e economicidade por grupo (equivale aos summarise do R)."""
    linhas = []
    for nivel, g in df.groupby(chave, observed=True, sort=True):
        t, e = g["temporalidade_modelo"], g["economicidade_modelo"]
        linha = {chave: nivel, "n": len(g), "media_temporalidade": t.mean(),
                 "mediana_temporalidade": t.median(), "dp_temporalidade": t.std(ddof=1)}
        if com_extremos:
            linha.update({"min_temporalidade": t.min(), "max_temporalidade": t.max()})
        linha.update({"media_economicidade": e.mean(), "mediana_economicidade": e.median(),
                      "dp_economicidade": e.std(ddof=1)})
        linhas.append(linha)
    return pd.DataFrame(linhas)


# ============================================================================
# 2. LEITURA DA BASE
# ============================================================================

ERROS_EXCEL = ["#DIV/0!", "#N/A", "#N/D", "#VALUE!", "#VALOR!", "#REF!", "#NAME?", "#NOME?",
               "#NUM!", "#NÚM!", "#NULL!", "#NULO!"]


def assinatura_arquivo(caminho):
    st = os.stat(caminho)
    return {"tamanho": st.st_size, "modificado": int(st.st_mtime)}


def sha256_arquivo(caminho):
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        for bloco in iter(lambda: f.read(1 << 20), b""):
            h.update(bloco)
    return h.hexdigest()


def ler_csv(caminho, sep=None):
    ultimo_erro = None
    for codificacao in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with open(caminho, "r", encoding=codificacao) as f:
                cabecalho = f.readline()
            separador = sep or max([";", ",", "\t", "|"], key=cabecalho.count)
            return pd.read_csv(caminho, sep=separador, encoding=codificacao, low_memory=False,
                               na_values=ERROS_EXCEL)
        except UnicodeDecodeError as e:
            ultimo_erro = e
    raise ultimo_erro


def xlsx_para_csv(caminho_xlsx, caminho_csv):
    """Converte a primeira aba do .xlsx em CSV, linha a linha, sem carregar tudo na memória."""
    from openpyxl import load_workbook
    wb = load_workbook(caminho_xlsx, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    n = 0
    with open(caminho_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for linha in ws.iter_rows(values_only=True):
            w.writerow(["" if v is None else (v.isoformat(sep=" ") if isinstance(v, datetime) else v)
                        for v in linha])
            n += 1
            if n % 100000 == 0:
                log(f"   ... {n:,} linhas convertidas".replace(",", "."))
    wb.close()
    return n - 1


def ler_base(caminho, pasta_resultados):
    if not os.path.exists(caminho):
        raise FileNotFoundError(
            f"Arquivo não encontrado: {caminho}\nAjuste ARQUIVO_DADOS no início do script "
            f"ou passe o caminho como argumento."
        )
    ext = os.path.splitext(caminho)[1].lower()
    if ext in (".csv", ".txt"):
        log(f"Lendo CSV: {caminho}")
        return ler_csv(caminho)
    if ext not in (".xlsx", ".xlsm"):
        raise ValueError("Formato não suportado. Use .xlsx ou .csv.")

    base_nome = os.path.splitext(os.path.basename(caminho))[0]
    cache_csv = os.path.join(pasta_resultados, f"_cache_{base_nome}.csv")
    cache_meta = os.path.join(pasta_resultados, f"_cache_{base_nome}.json")
    assinatura = assinatura_arquivo(caminho)
    if USAR_CACHE and os.path.exists(cache_csv) and os.path.exists(cache_meta):
        try:
            with open(cache_meta, "r", encoding="utf-8") as f:
                if json.load(f) == assinatura:
                    log("Lendo a cópia em CSV gerada em execução anterior (o .xlsx não mudou).")
                    return ler_csv(cache_csv, sep=",")
        except Exception:
            pass
    log(f"Lendo XLSX (primeira aba), o que pode levar alguns minutos: {caminho}")
    destino = cache_csv if USAR_CACHE else os.path.join(pasta_resultados, "_tmp_leitura.csv")
    n = xlsx_para_csv(caminho, destino)
    log(f"   {n:,} linhas lidas do XLSX".replace(",", "."))
    df = ler_csv(destino, sep=",")
    if USAR_CACHE:
        with open(cache_meta, "w", encoding="utf-8") as f:
            json.dump(assinatura, f)
    else:
        os.remove(destino)
    return df


# ============================================================================
# 3. MOTOR DE ESTIMAÇÃO
# ============================================================================

def separar_termos(formula):
    """Lê o lado direito de uma fórmula no estilo do R: 'a + b*c + I(d^2)'."""
    principais, interacoes = [], []
    for t in [p.strip() for p in formula.split("+") if p.strip()]:
        if "*" in t:
            a, b = [p.strip() for p in t.split("*")]
            principais += [a, b]
            interacoes.append((a, b))
        elif ":" in t:
            interacoes.append(tuple(p.strip() for p in t.split(":")))
        else:
            principais.append(t)
    return list(dict.fromkeys(principais)), list(dict.fromkeys(interacoes))


def variaveis_da_formula(formula):
    return list(dict.fromkeys(v for v in re.findall(r"[A-Za-z_][A-Za-z0-9_]*", formula) if v != "I"))


def _bloco(df, termo):
    m = re.fullmatch(r"I\((\w+)\^2\)", termo)
    if m:
        return [termo], (df[m.group(1)].to_numpy(dtype=float) ** 2)[:, None]
    col = df[termo]
    if isinstance(col.dtype, pd.CategoricalDtype):
        col = col.cat.remove_unused_categories()
        niveis = list(col.cat.categories)[1:]
        codigos = col.cat.codes.to_numpy()
        M = np.zeros((len(df), len(niveis)))
        for j in range(len(niveis)):
            M[:, j] = codigos == j + 1
        return [f"{termo}{n}" for n in niveis], M
    return [termo], col.to_numpy(dtype=float)[:, None]


def montar_matriz(df, formula, intercepto=True):
    """Devolve (X, nomes das colunas, termo de origem de cada coluna)."""
    principais, interacoes = separar_termos(formula)
    partes, nomes, atrib = [], [], []
    if intercepto:
        partes.append(np.ones((len(df), 1)))
        nomes.append("(Intercept)")
        atrib.append("(Intercept)")
    for t in principais:
        ns, M = _bloco(df, t)
        partes.append(M)
        nomes += ns
        atrib += [t] * len(ns)
    for a, b in interacoes:
        na, Ma = _bloco(df, a)
        nb, Mb = _bloco(df, b)
        for i in range(Ma.shape[1]):
            for j in range(Mb.shape[1]):
                partes.append((Ma[:, i] * Mb[:, j])[:, None])
                nomes.append(f"{na[i]}:{nb[j]}")
                atrib.append(f"{a}:{b}")
    return np.hstack(partes), nomes, atrib


def colunas_colineares(XtX, tol=1e-10):
    """Detecta colunas linearmente dependentes por Cholesky sequencial (como o fixest)."""
    K = XtX.shape[0]
    R = np.zeros((K, K))
    excl = np.zeros(K, dtype=bool)
    for j in range(K):
        r = XtX[j, j] - np.sum(R[:j, j] ** 2)
        if XtX[j, j] <= 0 or r < tol * XtX[j, j]:
            excl[j] = True
            continue
        R[j, j] = math.sqrt(r)
        if j + 1 < K:
            R[j, j + 1:] = (XtX[j, j + 1:] - R[:j, j] @ R[:j, j + 1:]) / R[j, j]
    return excl


def soma_por_grupo(M, codigos, G):
    S = np.empty((G, M.shape[1]))
    for j in range(M.shape[1]):
        S[:, j] = np.bincount(codigos, weights=M[:, j], minlength=G)
    return S


def media_por_grupo(v, codigos, contagem):
    return np.bincount(codigos, weights=v, minlength=len(contagem)) / contagem


@dataclass
class Ajuste:
    nome: str
    dep: str
    formula: str
    termos: list
    atrib: list
    coef: np.ndarray
    ep: np.ndarray
    vcov: np.ndarray
    n: int
    gl: float
    tipo_ep: str
    r2: float
    r2_aj: float
    rmse: float
    ef: str = None
    n_ef: int = None
    r2_within: float = None
    r2_within_aj: float = None
    cluster: str = None
    n_cluster: int = None
    removidas: list = field(default_factory=list)
    singletons: int = 0
    tipo: str = "OLS"

    @property
    def t(self):
        return self.coef / self.ep

    @property
    def p(self):
        return 2 * stats.t.sf(np.abs(self.t), self.gl)

    def tabela(self):
        tc = stats.t.ppf(0.975, self.gl)
        return pd.DataFrame({
            "termo": self.termos, "estimativa": self.coef, "erro_padrao": self.ep,
            "estatistica": self.t, "p_valor": self.p,
            "ic95_inf": self.coef - tc * self.ep, "ic95_sup": self.coef + tc * self.ep,
        })

    def linha(self, termo, nome_modelo=None):
        vazio = {"modelo": nome_modelo or self.nome, "termo": termo, "estimativa": np.nan,
                 "erro_padrao": np.nan, "estatistica": np.nan, "p_valor": np.nan}
        if termo not in self.termos:
            return vazio
        i = self.termos.index(termo)
        vazio.update({"estimativa": self.coef[i], "erro_padrao": self.ep[i],
                      "estatistica": self.t[i], "p_valor": self.p[i]})
        return vazio

    def combinacao(self, pesos):
        """Estimativa e erro-padrão de uma combinação linear de coeficientes: {termo: peso}."""
        a = np.zeros(len(self.coef))
        for termo, w in pesos.items():
            a[self.termos.index(termo)] = w
        est = float(a @ self.coef)
        ep = float(math.sqrt(a @ self.vcov @ a))
        return est, ep, 2 * stats.t.sf(abs(est / ep), self.gl)

    def descricao_ep(self):
        return {"iid": "IID (clássico)", "hetero": "Robusto à heterocedasticidade (HC1)",
                "cluster": f"Clusterizado ({self.cluster})"}[self.tipo_ep]


def ajustar(df, dep, formula, ep="iid", cluster=None, ef=None, nome=""):
    """
    MQO com três opções de erro-padrão, seguindo as convenções do fixest:
      ep="iid"      -> clássico (como lm)
      ep="hetero"   -> HC1: n/(n-k)
      cluster="x"   -> G/(G-1) * (n-1)/(n-k), com t de G-1 graus de liberdade
    ef="x" estima efeitos fixos pela transformação within, descartando grupos com
    uma única observação (singletons), como faz o fixest.
    """
    usadas = [dep] + variaveis_da_formula(formula) + ([cluster] if cluster else []) + ([ef] if ef else [])
    usadas = list(dict.fromkeys(usadas))
    d = df.loc[df[usadas].notna().all(axis=1)]
    singletons = 0
    if ef:
        cod = pd.factorize(d[ef])[0]
        manter = np.bincount(cod)[cod] > 1
        singletons = int((~manter).sum())
        d = d.loc[manter]
    y = d[dep].to_numpy(dtype=float)
    X, nomes, atrib = montar_matriz(d, formula, intercepto=(ef is None))
    n = len(y)

    n_ef = None
    if ef:
        cod_ef = pd.factorize(d[ef])[0]
        n_ef = int(cod_ef.max()) + 1
        cont = np.bincount(cod_ef, minlength=n_ef).astype(float)
        y_orig = y
        y = y - media_por_grupo(y, cod_ef, cont)[cod_ef]
        X = np.column_stack([X[:, j] - media_por_grupo(X[:, j], cod_ef, cont)[cod_ef]
                             for j in range(X.shape[1])])

    XtX = X.T @ X
    excl = colunas_colineares(XtX)
    removidas = [nomes[j] for j in np.where(excl)[0]]
    if excl.any():
        X = X[:, ~excl]
        nomes = [m for m, e in zip(nomes, excl) if not e]
        atrib = [m for m, e in zip(atrib, excl) if not e]
        XtX = X.T @ X
    XtXi = np.linalg.inv(XtX)
    beta = XtXi @ (X.T @ y)
    res = y - X @ beta
    rss = float(res @ res)
    k = X.shape[1]

    if ef:
        tss = float(np.sum((y_orig - y_orig.mean()) ** 2))
        tss_w = float(y @ y)
        k_total = k + n_ef
        r2_within = 1 - rss / tss_w
        r2_within_aj = 1 - (rss / (n - n_ef - k)) / (tss_w / (n - n_ef))
    else:
        tss = float(np.sum((y - y.mean()) ** 2))
        k_total = k
        r2_within = r2_within_aj = None
    r2 = 1 - rss / tss
    r2_aj = 1 - (rss / (n - k_total)) / (tss / (n - 1))

    # Efeitos fixos aninhados no cluster não entram na correção de pequenas amostras.
    k_cor = k + 1 if (ef and cluster == ef) else k_total
    n_cluster = None
    if cluster:
        codc = pd.factorize(d[cluster])[0]
        n_cluster = int(codc.max()) + 1
        S = soma_por_grupo(X * res[:, None], codc, n_cluster)
        V = (n_cluster / (n_cluster - 1)) * ((n - 1) / (n - k_cor)) * (XtXi @ (S.T @ S) @ XtXi)
        gl, tipo_ep = n_cluster - 1, "cluster"
    elif ep == "hetero":
        Xe = X * res[:, None]
        V = (n / (n - k_cor)) * (XtXi @ (Xe.T @ Xe) @ XtXi)
        gl, tipo_ep = n - k_cor, "hetero"
    else:
        V = rss / (n - k_total) * XtXi
        gl, tipo_ep = n - k_total, "iid"

    return Ajuste(nome=nome, dep=dep, formula=formula, termos=nomes, atrib=atrib, coef=beta,
                  ep=np.sqrt(np.diag(V)), vcov=V, n=n, gl=gl, tipo_ep=tipo_ep, r2=r2, r2_aj=r2_aj,
                  rmse=math.sqrt(rss / n), ef=ef, n_ef=n_ef, r2_within=r2_within,
                  r2_within_aj=r2_within_aj, cluster=cluster, n_cluster=n_cluster,
                  removidas=removidas, singletons=singletons)


def ajustar_seguro(*args, **kwargs):
    try:
        return ajustar(*args, **kwargs)
    except Exception as e:
        log(f"Modelo não estimado - {kwargs.get('nome', '')}: {e}")
        return None


def diagnosticos_lm(df, dep, formula, nome=""):
    """Modelo linear clássico com VIF (car::vif), Breusch-Pagan studentizado e RESET (potências 2 e 3)."""
    usadas = list(dict.fromkeys([dep] + variaveis_da_formula(formula)))
    d = df.loc[df[usadas].notna().all(axis=1)]
    y = d[dep].to_numpy(dtype=float)
    X, nomes, atrib = montar_matriz(d, formula)
    excl = colunas_colineares(X.T @ X)
    if excl.any():
        X = X[:, ~excl]
        nomes = [m for m, e in zip(nomes, excl) if not e]
        atrib = [m for m, e in zip(atrib, excl) if not e]
    n, k = X.shape
    XtXi = np.linalg.inv(X.T @ X)
    beta = XtXi @ (X.T @ y)
    ajustado = X @ beta
    res = y - ajustado
    rss0 = float(res @ res)
    tss = float(np.sum((y - y.mean()) ** 2))
    V = rss0 / (n - k) * XtXi
    modelo = Ajuste(nome=nome, dep=dep, formula=formula, termos=nomes, atrib=atrib, coef=beta,
                    ep=np.sqrt(np.diag(V)), vcov=V, n=n, gl=n - k, tipo_ep="iid", r2=1 - rss0 / tss,
                    r2_aj=1 - (rss0 / (n - k)) / (tss / (n - 1)), rmse=math.sqrt(rss0 / n), tipo="LM")

    # VIF generalizado (Fox e Monette), como em car::vif
    v = V[1:, 1:]
    dp = np.sqrt(np.diag(v))
    R = v / np.outer(dp, dp)
    termos_sem_int = atrib[1:]
    _, logdet_R = np.linalg.slogdet(R)
    linhas = []
    for termo in dict.fromkeys(termos_sem_int):
        idx = np.array([t == termo for t in termos_sem_int])
        _, l1 = np.linalg.slogdet(R[np.ix_(idx, idx)])
        l2 = np.linalg.slogdet(R[np.ix_(~idx, ~idx)])[1] if (~idx).any() else 0.0
        gvif = math.exp(l1 + l2 - logdet_R)
        gl = int(idx.sum())
        linhas.append({"modelo": nome, "variavel": termo, "GVIF": gvif, "Df": gl,
                       "GVIF^(1/(2*Df))": gvif ** (1 / (2 * gl))})
    vif = pd.DataFrame(linhas)

    # Breusch-Pagan studentizado (Koenker), como em lmtest::bptest
    e2 = res ** 2
    b2 = np.linalg.lstsq(X, e2, rcond=None)[0]
    r2_aux = 1 - np.sum((e2 - X @ b2) ** 2) / np.sum((e2 - e2.mean()) ** 2)
    bp = n * r2_aux
    bp_p = stats.chi2.sf(bp, k - 1)

    # RESET com potências 2 e 3 dos valores ajustados, como em lmtest::resettest
    z = (ajustado - ajustado.mean()) / ajustado.std()
    Xr = np.column_stack([X, z ** 2, z ** 3])
    br = np.linalg.lstsq(Xr, y, rcond=None)[0]
    rss1 = float(np.sum((y - Xr @ br) ** 2))
    reset = ((rss0 - rss1) / 2) / (rss1 / (n - k - 2))
    reset_p = stats.f.sf(reset, 2, n - k - 2)
    return modelo, vif, (bp, bp_p), (reset, reset_p)


@dataclass
class Multinivel:
    nome: str
    dep: str
    formula: str
    grupo: str
    termos: list
    coef: np.ndarray
    ep: np.ndarray
    vcov: np.ndarray
    var_grupo: float
    var_residual: float
    var_fixa: float
    loglik: float
    n: int
    n_grupos: int
    singular: bool
    quantis_residuos: np.ndarray

    @property
    def t(self):
        return self.coef / self.ep

    @property
    def icc_ajustado(self):
        return self.var_grupo / (self.var_grupo + self.var_residual)

    @property
    def icc_nao_ajustado(self):
        return self.var_grupo / (self.var_grupo + self.var_residual + self.var_fixa)

    @property
    def n_param(self):
        return len(self.coef) + 2

    @property
    def aic(self):
        return -2 * self.loglik + 2 * self.n_param

    @property
    def bic(self):
        return -2 * self.loglik + math.log(self.n) * self.n_param

    def tabela(self):
        p = 2 * stats.norm.sf(np.abs(self.t))
        return pd.DataFrame({"termo": self.termos, "estimativa": self.coef, "erro_padrao": self.ep,
                             "estatistica": self.t, "p_valor": p,
                             "ic95_inf": self.coef - 1.959964 * self.ep,
                             "ic95_sup": self.coef + 1.959964 * self.ep})


def multinivel(df, dep, formula, grupo, nome=""):
    """
    Modelo linear com intercepto aleatório por grupo, estimado por máxima verossimilhança
    (equivalente a lme4::lmer(..., REML = FALSE)). A verossimilhança é perfilada em
    lambda = var_grupo / var_residual, o que torna a otimização unidimensional e exata.
    Fórmula "1" estima o modelo nulo.
    """
    variaveis = [] if formula.strip() == "1" else variaveis_da_formula(formula)
    usadas = list(dict.fromkeys([dep, grupo] + variaveis))
    d = df.loc[df[usadas].notna().all(axis=1)]
    y = d[dep].to_numpy(dtype=float)
    if formula.strip() == "1":
        X, nomes = np.ones((len(d), 1)), ["(Intercept)"]
    else:
        X, nomes, _ = montar_matriz(d, formula)
        excl = colunas_colineares(X.T @ X)
        if excl.any():
            X = X[:, ~excl]
            nomes = [m for m, e in zip(nomes, excl) if not e]
    n, k = X.shape
    cod = pd.factorize(d[grupo])[0]
    G = int(cod.max()) + 1
    nj = np.bincount(cod, minlength=G).astype(float)
    Z = np.column_stack([X, y])
    ZtZ = Z.T @ Z
    Mz = soma_por_grupo(Z, cod, G) / nj[:, None]

    def partes(lam):
        w = nj * nj * lam / (1 + nj * lam)
        A = ZtZ - (Mz * w[:, None]).T @ Mz
        XtX, Xty, yty = A[:k, :k], A[:k, k], A[k, k]
        beta = np.linalg.solve(XtX, Xty)
        rss = yty - Xty @ beta
        s2 = rss / n
        ll = -0.5 * n * (math.log(2 * math.pi * s2) + 1) - 0.5 * np.sum(np.log1p(nj * lam))
        return ll, beta, s2, XtX

    def derivada(u):
        """Derivada da log-verossimilhança perfilada em relação a lambda (teorema do envelope)."""
        lam = math.exp(u)
        _, beta, s2, _ = partes(lam)
        rbar = Mz[:, k] - Mz[:, :k] @ beta
        return 0.5 * np.sum(nj ** 2 * rbar ** 2 / (1 + nj * lam) ** 2) / s2 - 0.5 * np.sum(nj / (1 + nj * lam))

    r = optimize.minimize_scalar(lambda u: -partes(math.exp(u))[0], bounds=(-25, 12),
                                 method="bounded", options={"xatol": 1e-10})
    u_otimo = r.x
    # Refina o ponto de máximo zerando a derivada, para que o resultado não dependa do otimizador.
    try:
        if derivada(u_otimo - 0.5) > 0 > derivada(u_otimo + 0.5):
            u_otimo = optimize.brentq(derivada, u_otimo - 0.5, u_otimo + 0.5, xtol=1e-14, rtol=1e-14)
    except Exception:
        pass
    lam = math.exp(u_otimo)
    ll, beta, s2, XtX = partes(lam)
    ll0 = partes(0.0)[0]
    singular = bool(ll0 >= ll - 1e-9)
    if singular:
        lam = 0.0
        ll, beta, s2, XtX = partes(lam)
    V = s2 * np.linalg.inv(XtX)
    fixo = X @ beta
    bruto = y - fixo
    encolhimento = nj * lam / (1 + nj * lam)
    u = encolhimento * media_por_grupo(bruto, cod, nj)
    cond = (bruto - u[cod]) / math.sqrt(s2)
    return Multinivel(nome=nome, dep=dep, formula=formula, grupo=grupo, termos=nomes, coef=beta,
                      ep=np.sqrt(np.diag(V)), vcov=V, var_grupo=lam * s2, var_residual=s2,
                      var_fixa=float(np.var(fixo, ddof=1)) if k > 1 else 0.0, loglik=ll, n=n,
                      n_grupos=G, singular=singular,
                      quantis_residuos=np.quantile(cond, [0, 0.25, 0.5, 0.75, 1]))


def hausman(df, dep, formula, grupo):
    """
    Teste de Hausman entre efeitos fixos (within) e efeitos aleatórios, como em
    plm::phtest(plm(model="within"), plm(model="random")): componentes de variância de
    Swamy-Arora na versão para painéis desbalanceados (Baltagi e Chang, 1994).
    """
    usadas = list(dict.fromkeys([dep, grupo] + variaveis_da_formula(formula)))
    d = df.loc[df[usadas].notna().all(axis=1)]
    y = d[dep].to_numpy(dtype=float)
    X, nomes, _ = montar_matriz(d, formula)
    N, K1 = X.shape
    K = K1 - 1
    cod = pd.factorize(d[grupo])[0]
    n = int(cod.max()) + 1
    Ti = np.bincount(cod, minlength=n).astype(float)
    Xm = soma_por_grupo(X, cod, n) / Ti[:, None]
    ym = media_por_grupo(y, cod, Ti)

    # Within
    Xw = (X - Xm[cod])[:, 1:]
    yw = y - ym[cod]
    XwXwi = np.linalg.inv(Xw.T @ Xw)
    b_w = XwXwi @ (Xw.T @ yw)
    rss_w = float(np.sum((yw - Xw @ b_w) ** 2))
    s2_nu = rss_w / (N - n - K)
    V_w = s2_nu * XwXwi

    # Between (médias repetidas para cada observação, ou seja, ponderadas por T_i)
    ZPZ = (Xm * Ti[:, None]).T @ Xm
    b_b = np.linalg.solve(ZPZ, (Xm * Ti[:, None]).T @ ym)
    rss_b = float(np.sum(Ti * (ym - Xm @ b_b) ** 2))
    ZZmuZ = (Xm * (Ti ** 2)[:, None]).T @ Xm
    traco = float(np.trace(np.linalg.solve(ZPZ, ZZmuZ)))
    s2_mu = max((rss_b - (n - K - 1) * s2_nu) / (N - traco), 0.0)

    # Efeitos aleatórios por quase-diferença
    theta = 1 - np.sqrt(s2_nu / (s2_nu + Ti * s2_mu))
    Xr = X - theta[cod][:, None] * Xm[cod]
    yr = y - theta[cod] * ym[cod]
    XrXri = np.linalg.inv(Xr.T @ Xr)
    b_r = XrXri @ (Xr.T @ yr)
    rss_r = float(np.sum((yr - Xr @ b_r) ** 2))
    V_r = rss_r / (N - K - 1) * XrXri

    dif = b_w - b_r[1:]
    estat = float(dif @ np.linalg.solve(V_w - V_r[1:, 1:], dif))
    return {"estatistica": estat, "gl": K, "p_valor": stats.chi2.sf(estat, K),
            "coef_fe": dict(zip(nomes[1:], b_w)), "coef_re": dict(zip(nomes[1:], b_r[1:])),
            "var_idiossincratica": s2_nu, "var_individual": s2_mu, "n": N, "grupos": n}


# ============================================================================
# 4. SAÍDAS: RÓTULOS, TXT, HTML, EXCEL
# ============================================================================

FAIXAS_POP = {"1": "até 5 mil hab.", "2": "5 a 10 mil hab.", "3": "10 a 20 mil hab.",
              "4": "20 a 50 mil hab.", "5": "50 a 100 mil hab.", "6": "100 a 500 mil hab.",
              "7": "acima de 500 mil hab."}
ROTULOS = {
    "(Intercept)": "Intercepto", "municipio_dummy": "Município (ref.: União)",
    "pregao_modelo": "Pregão (ref.: concorrência)", "i_gem_inct_z": "i-GeM/INCT (z)",
    "i_gm_cfa_z": "i-GM/CFA (z)", "pib_per_capta_log_z": "PIB per capita, log (z)",
    "idh_z": "IDH-M (z)", "media_pregao": "Média municipal de Pregão",
}


def rotulo(termo):
    if termo in ROTULOS:
        return ROTULOS[termo]
    if ":" in termo:
        return " × ".join(rotulo(p) for p in termo.split(":"))
    m = re.fullmatch(r"I\((\w+)\^2\)", termo)
    if m:
        return rotulo(m.group(1)) + "²"
    if termo.startswith("ano_modelo"):
        return "Ano " + termo[len("ano_modelo"):]
    if termo.startswith("media_ano"):
        return "Média municipal de Ano " + termo[len("media_ano"):]
    for prefixo in ("regiao_modelo", "regiao_uf"):
        if termo.startswith(prefixo):
            return "Região " + termo[len(prefixo):].replace("Centro Oeste", "Centro-Oeste")
    if termo.startswith("populacao_modelo"):
        f = termo[len("populacao_modelo"):]
        return f"Faixa {f}: {FAIXAS_POP.get(f, f)}"
    return termo


def fmt_p(p):
    if p is None or (isinstance(p, float) and np.isnan(p)):
        return ""
    if p < 2.2e-16:
        return "< 2.2e-16"
    return f"{p:.4e}" if p < 1e-4 else f"{p:.6f}"


def estrelas_r(p):
    return "***" if p < 0.001 else "**" if p < 0.01 else "*" if p < 0.05 else "." if p < 0.1 else ""


def estrelas_tabela(p):
    return "***" if p < 0.001 else "**" if p < 0.01 else "*" if p < 0.05 else "+" if p < 0.1 else ""


def br(x, casas=3):
    """Número com vírgula decimal e ponto de milhar."""
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    s = f"{x:,.{casas}f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def texto_ajuste(m):
    if isinstance(m, Multinivel):
        return texto_multinivel(m)
    linhas = [f"Estimação por MQO. Variável dependente: {m.dep}",
              f"Observações: {m.n:,}".replace(",", ".")]
    if m.ef:
        linhas.append(f"Efeitos fixos: {m.ef}: {m.n_ef:,}".replace(",", "."))
        if m.singletons:
            linhas.append(f"Observações descartadas por serem únicas no grupo: {m.singletons}")
    desc = m.descricao_ep()
    if m.cluster:
        desc += f", {m.n_cluster:,} clusters".replace(",", ".")
    linhas.append(f"Erros-padrão: {desc}")
    if m.removidas:
        linhas.append("Removidas por colinearidade: " + ", ".join(m.removidas))
    larg = max(len(t) for t in m.termos) + 1
    linhas.append(f"{'':<{larg}} {'Estimativa':>13} {'Erro-padrão':>12} {'Estat. t':>11} {'p-valor':>12}")
    for termo, b, e, t, p in zip(m.termos, m.coef, m.ep, m.t, m.p):
        linhas.append(f"{termo:<{larg}} {b:>13.6f} {e:>12.6f} {t:>11.5f} {fmt_p(p):>12} {estrelas_r(p)}")
    linhas.append("---")
    linhas.append("Significância: 0 '***' 0.001 '**' 0.01 '*' 0.05 '.' 0.1 ' ' 1")
    linhas.append(f"RMSE: {m.rmse:.6g}   R2: {m.r2:.6f}   R2 ajustado: {m.r2_aj:.6f}")
    if m.ef:
        linhas.append(f"R2 within: {m.r2_within:.6f}   R2 within ajustado: {m.r2_within_aj:.6f}")
    return "\n".join(linhas)


def texto_multinivel(m):
    q = m.quantis_residuos
    linhas = [
        "Modelo linear misto estimado por máxima verossimilhança",
        f"Fórmula: {m.dep} ~ {m.formula} + (1 | {m.grupo})",
        f"AIC: {m.aic:.2f}   BIC: {m.bic:.2f}   logLik: {m.loglik:.2f}   -2*logLik: {-2 * m.loglik:.2f}"
        f"   gl residual: {m.n - m.n_param}",
        "Resíduos padronizados (mín, 1Q, mediana, 3Q, máx): " + "  ".join(f"{v:.4f}" for v in q),
        "Efeitos aleatórios:",
        f"  {m.grupo:<26} (Intercepto)  variância {m.var_grupo:12.4f}   desvio-padrão {math.sqrt(m.var_grupo):.4f}",
        f"  {'Residual':<26}              variância {m.var_residual:12.4f}   desvio-padrão {math.sqrt(m.var_residual):.4f}",
        f"Observações: {m.n}, grupos ({m.grupo}): {m.n_grupos}",
        "Efeitos fixos:",
    ]
    larg = max(len(t) for t in m.termos) + 1
    linhas.append(f"{'':<{larg}} {'Estimativa':>12} {'Erro-padrão':>12} {'Estat. t':>10}")
    for termo, b, e, t in zip(m.termos, m.coef, m.ep, m.t):
        linhas.append(f"{termo:<{larg}} {b:>12.4f} {e:>12.4f} {t:>10.3f}")
    linhas.append(f"ICC ajustado: {m.icc_ajustado:.6f}   ICC não ajustado: {m.icc_nao_ajustado:.6f}"
                  f"   Ajuste singular: {'sim' if m.singular else 'não'}")
    return "\n".join(linhas)


def salvar_sumarios(modelos, caminho, titulo):
    with open(caminho, "w", encoding="utf-8") as f:
        if not modelos:
            f.write(f"Nenhum modelo estimado para: {titulo}\n")
            return
        f.write(f"{titulo}\n\nQuantidade de modelos estimados: {len(modelos)}\n")
        for nome, m in modelos.items():
            f.write("\n" + "=" * 60 + f"\n{nome}\n" + "=" * 60 + "\n\n")
            f.write(texto_ajuste(m) + "\n")


CSS_TABELA = """
body{font-family:Arial,Helvetica,sans-serif;font-size:10pt;color:#111;margin:24px}
table{border-collapse:collapse;border-top:1.5px solid #111;border-bottom:1.5px solid #111}
caption{caption-side:top;text-align:left;font-weight:bold;padding-bottom:6px}
th{border-bottom:1px solid #111;padding:4px 10px;text-align:center;font-weight:bold;vertical-align:bottom}
td{padding:1px 10px;text-align:center;white-space:nowrap}
td.rot,th.rot{text-align:left}
tr.ep td{color:#333;padding-bottom:4px}
tr.sep td{border-top:1px solid #111}
p.nota{font-size:9pt;max-width:1100px}
"""


def salvar_tabela_html(modelos, caminho, titulo, nota=""):
    """Tabela comparativa no formato de artigo: coeficiente com asteriscos e erro-padrão entre parênteses."""
    if not modelos:
        with open(caminho, "w", encoding="utf-8") as f:
            f.write(f"<p>Nenhum modelo estimado para: {titulo}</p>")
        return
    termos = list(dict.fromkeys(t for m in modelos.values() for t in m.termos))
    h = ["<!DOCTYPE html><html lang='pt-BR'><head><meta charset='utf-8'>",
         f"<title>{titulo}</title><style>{CSS_TABELA}</style></head><body>",
         f"<table><caption>{titulo}</caption><tr><th class='rot'></th>"]
    h += [f"<th>{nome}</th>" for nome in modelos] + ["</tr>"]
    for termo in termos:
        l1, l2 = [f"<tr><td class='rot'>{rotulo(termo)}</td>"], ["<tr class='ep'><td></td>"]
        for m in modelos.values():
            if termo in m.termos:
                i = m.termos.index(termo)
                p = m.tabela()["p_valor"].iloc[i]
                l1.append(f"<td>{br(m.coef[i])}{estrelas_tabela(p)}</td>")
                l2.append(f"<td>({br(m.ep[i])})</td>")
            else:
                l1.append("<td></td>")
                l2.append("<td></td>")
        h += l1 + ["</tr>"] + l2 + ["</tr>"]

    def linha(rot, valores, classe=""):
        cl = f" class='{classe}'" if classe else ""
        return [f"<tr{cl}><td class='rot'>{rot}</td>"] + [f"<td>{v}</td>" for v in valores] + ["</tr>"]

    ms = list(modelos.values())
    h += linha("Observações", [br(m.n, 0) for m in ms], "sep")
    if any(isinstance(m, Ajuste) for m in ms):
        h += linha("R²", [br(m.r2) if isinstance(m, Ajuste) else "" for m in ms])
        h += linha("R² ajustado", [br(m.r2_aj) if isinstance(m, Ajuste) else "" for m in ms])
    if any(isinstance(m, Ajuste) and m.ef for m in ms):
        h += linha("R² within", [br(m.r2_within) if isinstance(m, Ajuste) and m.ef else "" for m in ms])
        h += linha("Efeitos fixos municipais", ["Sim" if isinstance(m, Ajuste) and m.ef else "Não" for m in ms])
    if any(isinstance(m, Multinivel) for m in ms):
        h += linha("Municípios", [br(m.n_grupos, 0) if isinstance(m, Multinivel) else "" for m in ms])
        h += linha("ICC", [br(m.icc_ajustado) if isinstance(m, Multinivel) else "" for m in ms])
    h += linha("Erro-padrão", [
        "máx. verossimilhança" if isinstance(m, Multinivel) else
        {"iid": "clássico", "hetero": "robusto (HC1)", "cluster": "cluster"}[m.tipo_ep] for m in ms])
    if any(isinstance(m, Ajuste) and m.cluster for m in ms):
        h += linha("Nº de clusters", [br(m.n_cluster, 0) if isinstance(m, Ajuste) and m.cluster else "" for m in ms])
    h.append("</table>")
    h.append("<p class='nota'>Nota: erros-padrão entre parênteses. + p &lt; 0,1; * p &lt; 0,05; "
             "** p &lt; 0,01; *** p &lt; 0,001. " + nota + "</p></body></html>")
    with open(caminho, "w", encoding="utf-8") as f:
        f.write("\n".join(h))


def salvar_excel(caminho, abas, com_indice=()):
    """Grava um dicionário {nome da aba: DataFrame} com cabeçalho formatado."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    with pd.ExcelWriter(caminho, engine="openpyxl") as w:
        for nome, df in abas.items():
            if df is None or len(df.columns) == 0:
                df = pd.DataFrame({"mensagem": ["Objeto não disponível"]})
            df.to_excel(w, sheet_name=nome[:31], index=nome in com_indice)
        for ws in w.book.worksheets:
            for c in ws[1]:
                c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F3864")
                c.alignment = Alignment(wrap_text=True, vertical="center")
            ws.freeze_panes = "A2"
            for i, coluna in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 60)), 1):
                larg = max(len(str(c.value)) if c.value is not None else 0 for c in coluna)
                ws.column_dimensions[get_column_letter(i)].width = min(max(10, larg + 2), 60)


COLUNAS_COEFICIENTES = ["arquivo", "modelo", "rotulo", "termo", "estimativa", "erro_padrao", "estatistica",
                        "p_valor", "ic95_inf", "ic95_sup", "variavel_dependente", "observacoes",
                        "erro_padrao_tipo", "clusters", "efeitos_fixos", "r2", "r2_ajustado", "r2_within", "icc"]


def registros_coeficientes(modelos, arquivo):
    """Uma linha por coeficiente de cada modelo, pronta para montar tabelas da dissertação."""
    registros = []
    for nome, m in modelos.items():
        if isinstance(m, Ajuste):
            extra = {"erro_padrao_tipo": m.descricao_ep(), "clusters": m.n_cluster, "efeitos_fixos": m.ef or "",
                     "r2": m.r2, "r2_ajustado": m.r2_aj, "r2_within": m.r2_within, "icc": None}
        else:
            extra = {"erro_padrao_tipo": "Máxima verossimilhança (modelo misto)", "clusters": m.n_grupos,
                     "efeitos_fixos": "", "r2": None, "r2_ajustado": None, "r2_within": None,
                     "icc": m.icc_ajustado}
        for linha in m.tabela().to_dict("records"):
            registros.append({"arquivo": arquivo, "modelo": nome, "rotulo": rotulo(linha["termo"]), **linha,
                              "variavel_dependente": m.dep, "observacoes": m.n, **extra})
    return registros


def coeficientes_em_tabela(registros):
    return pd.DataFrame(registros, columns=COLUNAS_COEFICIENTES)


# ============================================================================
# 5. GRÁFICOS
# ============================================================================

def _eixos(titulo, xlabel, ylabel):
    fig, ax = plt.subplots(figsize=(10, 6))
    ax.set_title(titulo, loc="left", fontsize=13, fontweight="bold", color="#0b0b0b")
    ax.set_xlabel(xlabel, color="#52514e")
    ax.set_ylabel(ylabel, color="#52514e")
    for lado in ("top", "right"):
        ax.spines[lado].set_visible(False)
    for lado in ("left", "bottom"):
        ax.spines[lado].set_color("#b5b4ae")
    ax.tick_params(colors="#52514e")
    ax.grid(axis="y", color="#e6e5e0", linewidth=0.8)
    ax.set_axisbelow(True)
    return fig, ax


def _numeros_br(ax):
    """Eixos com ponto de milhar e vírgula decimal."""
    def f(v, _):
        return f"{v:,.10g}".replace(",", "§").replace(".", ",").replace("§", ".")
    ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(f))
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(f))


def grafico_histograma(valores, titulo, xlabel, caminho):
    v = np.asarray(valores, dtype=float)
    v = v[~np.isnan(v)]
    fig, ax = _eixos(titulo, xlabel, "Frequência")
    ax.hist(v, bins=100, color=COR_GRAFICO, edgecolor="white", linewidth=0.3)
    _numeros_br(ax)
    fig.tight_layout()
    fig.savefig(caminho, dpi=DPI_GRAFICOS)
    plt.close(fig)


def grafico_boxplot(df, coluna_grupo, rotulos, titulo, xlabel, caminho, coluna_valor="temporalidade_modelo"):
    grupos, nomes = [], []
    for chave, nome in rotulos.items():
        v = df.loc[df[coluna_grupo] == chave, coluna_valor].dropna().to_numpy()
        if len(v):
            grupos.append(v)
            nomes.append(f"{nome}\n(n = {len(v):,})".replace(",", "."))
    fig, ax = _eixos(titulo, xlabel, "Temporalidade (dias)")
    bp = ax.boxplot(grupos, patch_artist=True, widths=0.55,
                    flierprops=dict(marker="o", markersize=2.5, markerfacecolor="#52514e",
                                    markeredgecolor="none", alpha=0.1),
                    medianprops=dict(color="#0b0b0b", linewidth=1.6),
                    whiskerprops=dict(color="#52514e"), capprops=dict(color="#52514e"))
    for caixa in bp["boxes"]:
        caixa.set(facecolor=COR_GRAFICO, edgecolor="#184f95", alpha=0.85)
    for colecao in bp["fliers"]:
        colecao.set_rasterized(True)
    if BOXPLOT_ESCALA_LOG:
        ax.set_yscale("log")
        ax.set_ylabel("Temporalidade (dias, escala logarítmica)", color="#52514e")
    _numeros_br(ax)
    ax.set_xticks(range(1, len(nomes) + 1))
    ax.set_xticklabels(nomes)
    fig.tight_layout()
    fig.savefig(caminho, dpi=DPI_GRAFICOS)
    plt.close(fig)


# ============================================================================
# 6. PROGRAMA PRINCIPAL
# ============================================================================

UF_POR_CODIGO = {"11": "RO", "12": "AC", "13": "AM", "14": "RR", "15": "PA", "16": "AP", "17": "TO",
                 "21": "MA", "22": "PI", "23": "CE", "24": "RN", "25": "PB", "26": "PE", "27": "AL",
                 "28": "SE", "29": "BA", "31": "MG", "32": "ES", "33": "RJ", "35": "SP", "41": "PR",
                 "42": "SC", "43": "RS", "50": "MS", "51": "MT", "52": "GO", "53": "DF"}
REGIAO_POR_DIGITO = {"1": "Norte", "2": "Nordeste", "3": "Sudeste", "4": "Sul", "5": "Centro Oeste"}
REGIAO_POR_UF = {uf: REGIAO_POR_DIGITO[c[0]] for c, uf in UF_POR_CODIGO.items()}

F_GERAL = "ano_modelo + municipio_dummy + pregao_modelo"
F_MUN = "ano_modelo + pregao_modelo + regiao_modelo"
F_FE = "ano_modelo + pregao_modelo"
F_CONTROLES = ("ano_modelo + pregao_modelo + regiao_modelo + i_gem_inct_z + i_gm_cfa_z + "
               "populacao_modelo + pib_per_capta_log_z + idh_z")
F_QUADRATICO = ("ano_modelo + pregao_modelo + regiao_modelo + i_gem_inct_z + I(i_gem_inct_z^2) + "
                "i_gm_cfa_z + I(i_gm_cfa_z^2) + populacao_modelo + pib_per_capta_log_z + "
                "I(pib_per_capta_log_z^2) + idh_z + I(idh_z^2)")
F_INTERACAO = ("ano_modelo + pregao_modelo*populacao_modelo + regiao_modelo + i_gem_inct_z + "
               "i_gm_cfa_z + pib_per_capta_log_z + idh_z")
F_COMPLETO = ("ano_modelo + pregao_modelo*populacao_modelo + regiao_modelo + i_gem_inct_z + "
              "I(i_gem_inct_z^2) + i_gm_cfa_z + I(i_gm_cfa_z^2) + pib_per_capta_log_z + "
              "I(pib_per_capta_log_z^2) + idh_z + I(idh_z^2)")
F_MULTINIVEL = ("ano_modelo + pregao_modelo + i_gem_inct_z + i_gm_cfa_z + populacao_modelo + "
                "pib_per_capta_log_z + idh_z")
MUNICIPIO = "codigo_municipio_modelo"


def preparar_base(bruta):
    base = bruta.copy()
    base.columns = limpar_nomes(base.columns)
    n_originais = base.shape[1]
    log(f"Base carregada com {len(base):,} observações e {n_originais} variáveis.".replace(",", "."))

    c = {
        "homologacao": buscar_coluna(base, ["homologacao"], True, "homologacao"),
        "divulgacao": buscar_coluna(base, ["divulgacao"], True, "divulgacao"),
        "id_contratacao": buscar_coluna(base, ["id_contratacao", "IdContratacao"], False),
        "cnpj": buscar_coluna(base, ["cnpj"], True, "cnpj"),
        "ano": buscar_coluna(base, ["ano"], True, "ano"),
        "cidade": buscar_coluna(base, ["cidade"], False),
        "uf": buscar_coluna(base, ["uf"], False),
        "ente": buscar_coluna(base, ["ente"], False),
        "municipio_dummy": buscar_coluna(base, ["municipio"], True, "municipio_dummy"),
        "uniao_dummy": buscar_coluna(base, ["uniao"], True, "uniao_dummy"),
        "regiao": buscar_coluna(base, ["regiao"], True, "regiao"),
        "i_gem_inct": buscar_coluna(base, ["i_GeM.INCT", "i_gem_inct", "i_ge_m_inct", "igem_inct"], True, "i_GeM.INCT"),
        "i_gm_cfa": buscar_coluna(base, ["i_GM.CFA", "i_gm_cfa", "igm_cfa"], True, "i_GM.CFA"),
        "populacao": buscar_coluna(base, ["Populacao", "populacao", "faixa_populacao", "faixa_populacional"], True, "Populacao"),
        "pib_per_capta": buscar_coluna(base, ["PIB.per.capta", "pib_per_capta", "pib_per_capita", "pib_per_capita_municipal"], True, "PIB.per.capta"),
        "idh": buscar_coluna(base, ["IDH", "idh", "idhm"], True, "IDH"),
        "temporalidade": buscar_coluna(base, ["temporalidade"], True, "temporalidade"),
        "pregao": buscar_coluna(base, ["pregao"], True, "pregao"),
        "concorrencia": buscar_coluna(base, ["concorrencia"], False),
        "economicidade": buscar_coluna(base, ["economicidade"], True, "economicidade"),
        "codigo_municipio_modelo": buscar_coluna(base, ["codigo_municipio_modelo", "cod_mun_ibge", "codigo_municipio", "codigo_ibge"], True, "codigo_municipio_modelo"),
        "municipio_uf": buscar_coluna(base, ["municipio_uf"], True, "municipio_uf"),
        "cluster_municipio": buscar_coluna(base, ["cluster_municipio"], True, "cluster_municipio"),
        "cluster_geral": buscar_coluna(base, ["cluster_geral"], True, "cluster_geral"),
        "modalidade": buscar_coluna(base, ["modalidade"], False),
        "total_estimado": buscar_coluna(base, ["total_estimado"], True, "total_estimado"),
        "total_homologado": buscar_coluna(base, ["total_homologado"], True, "total_homologado"),
        "situacao_compra": buscar_coluna(base, ["situacao_compra"], False),
        "situacao": buscar_coluna(base, ["situacao"], False),
    }

    # --- Variáveis monetárias e economicidade validada -----------------------
    # A economicidade só é válida quando: estimado > 0; homologado >= 0; homologado <= estimado.
    # Registros que violam essas condições ficam na base, com economicidade ausente.
    te = converter_numero(base[c["total_estimado"]])
    th = converter_numero(base[c["total_homologado"]])
    base["total_estimado_modelo"] = te
    base["total_homologado_modelo"] = th
    base["economicidade_original"] = converter_numero(base[c["economicidade"]])
    base["econ_estimado_zero"] = ((te == 0) & te.notna()).astype(int)
    base["econ_estimado_negativo"] = ((te < 0) & te.notna()).astype(int)
    base["econ_homologado_negativo"] = ((th < 0) & th.notna()).astype(int)
    base["econ_homologado_maior_estimado"] = (te.notna() & th.notna() & (te > 0) & (th > te)).astype(int)
    base["economicidade_registro_invalido"] = (
        (base["econ_estimado_zero"] == 1) | (base["econ_estimado_negativo"] == 1) |
        (base["econ_homologado_negativo"] == 1) | (base["econ_homologado_maior_estimado"] == 1)
    ).astype(int)
    valido = te.notna() & th.notna() & (te > 0) & (th >= 0) & (th <= te)
    base["economicidade_modelo"] = np.where(valido, 100 * (te - th) / te.where(te != 0), np.nan)

    # --- Temporalidade ---------------------------------------------------------
    t = converter_numero(base[c["temporalidade"]])
    base["temporalidade_modelo"] = t
    base["temporalidade_negativa"] = ((t < 0) & t.notna()).astype(int)
    base["temporalidade_log"] = log1p_seguro(t)
    base["temporalidade_winsor_1"] = winsorizar(t, 0.01)
    base["economicidade_winsor_1"] = winsorizar(base["economicidade_modelo"], 0.01)
    base["economicidade_winsor_5"] = winsorizar(base["economicidade_modelo"], 0.05)

    # --- Fatores, dummies e controles municipais --------------------------------
    base["ano_modelo"] = como_fator(base[c["ano"]], "2022")
    base["regiao_modelo"] = como_fator(base[c["regiao"]], "Sul")
    base["municipio_dummy"] = converter_numero(base[c["municipio_dummy"]])
    base["uniao_dummy"] = converter_numero(base[c["uniao_dummy"]])
    base["pregao_modelo"] = converter_numero(base[c["pregao"]])
    base["i_gem_inct_modelo"] = converter_numero(base[c["i_gem_inct"]])
    base["i_gm_cfa_modelo"] = converter_numero(base[c["i_gm_cfa"]])
    base["populacao_modelo"] = como_fator(base[c["populacao"]], "1")
    base["populacao_ord"] = converter_numero(base[c["populacao"]])
    base["pib_per_capta_modelo"] = converter_numero(base[c["pib_per_capta"]])
    base["pib_per_capta_log"] = log1p_seguro(base["pib_per_capta_modelo"])
    base["idh_modelo"] = converter_numero(base[c["idh"]])
    base["codigo_municipio_modelo"] = texto_categoria(base[c["codigo_municipio_modelo"]])
    base["municipio_uf_modelo"] = texto_categoria(base[c["municipio_uf"]])
    base["cluster_municipio"] = texto_categoria(base[c["cluster_municipio"]])
    base["cluster_geral"] = texto_categoria(base[c["cluster_geral"]])
    base["cnpj_cluster"] = texto_categoria(base[c["cnpj"]])

    # Colunas auxiliares (prefixo "_"): não entram nas contagens de variáveis.
    base["_dt_divulgacao"] = converter_data(base[c["divulgacao"]])
    base["_dt_homologacao"] = converter_data(base[c["homologacao"]])
    return base, c, n_originais


def colunas_publicas(base):
    return [x for x in base.columns if not x.startswith("_")]


def main():
    try:  # evita erro de acentuação em terminais antigos do Windows
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass
    caminho = ARQUIVO_DADOS
    pasta = PASTA_RESULTADOS
    extensoes = RODAR_EXTENSOES
    args = sys.argv[1:]
    if "--sem-extensoes" in args:
        extensoes = False
        args.remove("--sem-extensoes")
    if "--saida" in args:
        i = args.index("--saida")
        pasta = args[i + 1]
        del args[i:i + 2]
    if args:
        caminho = args[0]
    if pasta is None:
        pasta = os.path.join(os.path.dirname(os.path.abspath(caminho)), NOME_PASTA_PADRAO)
    os.makedirs(pasta, exist_ok=True)
    P = lambda nome: os.path.join(pasta, nome)

    log(f"Arquivo analisado: {caminho}")
    log(f"Resultados serão salvos em: {pasta}")
    bruta = ler_base(caminho, pasta)
    colunas_originais = list(bruta.columns)
    base, col, n_originais = preparar_base(bruta)
    del bruta
    pub = colunas_publicas(base)

    salvar_excel(P("00_lista_variaveis_base.xlsx"),
                 {"variaveis": pd.DataFrame({"variaveis": limpar_nomes(colunas_originais),
                                             "nome_original": colunas_originais})})
    colunas_usadas = pd.DataFrame({"variavel_modelo": list(col.keys()),
                                   "coluna_na_base_limpa": list(col.values())})
    salvar_excel(P("00_colunas_usadas_pelo_script.xlsx"), {"colunas": colunas_usadas})

    mun = base["municipio_dummy"] == 1
    uni = base["uniao_dummy"] == 1

    # ------------------------------------------------------------------------
    # 7. VALIDAÇÃO INICIAL DA BASE
    # ------------------------------------------------------------------------
    log("Validação da base e estatística descritiva")
    completos = (mun & base[MUNICIPIO].notna() & base["temporalidade_modelo"].notna() &
                 base["ano_modelo"].notna() & base["pregao_modelo"].notna() & base["regiao_modelo"].notna() &
                 base["i_gem_inct_modelo"].notna() & base["i_gm_cfa_modelo"].notna() &
                 base["populacao_modelo"].notna() & base["pib_per_capta_log"].notna() &
                 base["idh_modelo"].notna())
    validacao_base = pd.DataFrame({
        "indicador": [
            "Observações totais", "Variáveis totais", "Observações com Temporalidade válida",
            "Observações com Temporalidade negativa", "Observações com log(1 + Temporalidade) válido",
            "Observações com Economicidade válida", "Observações Município", "Observações União",
            "Observações municipais com código", "Observações municipais com i_GeM.INCT",
            "Observações municipais com i_GM.CFA", "Observações municipais com faixa populacional",
            "Observações municipais com PIB per capita", "Observações municipais com IDH",
            "Observações municipais com controles completos", "Códigos municipais distintos",
            "Clusters municipais distintos", "Clusters gerais distintos", "CNPJs distintos",
            "Faixas populacionais distintas"],
        "resultado": [
            len(base), len(pub), int(base["temporalidade_modelo"].notna().sum()),
            int((base["temporalidade_negativa"] == 1).sum()), int(base["temporalidade_log"].notna().sum()),
            int(base["economicidade_modelo"].notna().sum()), int(mun.sum()), int(uni.sum()),
            int((mun & base[MUNICIPIO].notna()).sum()), int((mun & base["i_gem_inct_modelo"].notna()).sum()),
            int((mun & base["i_gm_cfa_modelo"].notna()).sum()), int((mun & base["populacao_modelo"].notna()).sum()),
            int((mun & base["pib_per_capta_modelo"].notna()).sum()), int((mun & base["idh_modelo"].notna()).sum()),
            int(completos.sum()), base[MUNICIPIO].nunique(), base["cluster_municipio"].nunique(),
            base["cluster_geral"].nunique(), base["cnpj_cluster"].nunique(), base["populacao_modelo"].nunique()],
    })

    te, th = base["total_estimado_modelo"], base["total_homologado_modelo"]
    validacao_econ = pd.DataFrame({
        "indicador": ["Observações totais", "Valor estimado ausente", "Valor homologado ausente",
                      "Valor estimado igual a zero", "Valor estimado negativo", "Valor homologado negativo",
                      "Valor homologado maior que o estimado", "Registros inválidos para economicidade",
                      "Economicidade válida após validação", "Percentual válido da amostra"],
        "resultado": [len(base), int(te.isna().sum()), int(th.isna().sum()),
                      int(base["econ_estimado_zero"].sum()), int(base["econ_estimado_negativo"].sum()),
                      int(base["econ_homologado_negativo"].sum()), int(base["econ_homologado_maior_estimado"].sum()),
                      int(base["economicidade_registro_invalido"].sum()),
                      int(base["economicidade_modelo"].notna().sum()),
                      100 * base["economicidade_modelo"].notna().mean()],
    })

    inval = base[(base["economicidade_registro_invalido"] == 1) | te.isna() | th.isna()]
    motivo = np.select(
        [inval["total_estimado_modelo"].isna(), inval["total_homologado_modelo"].isna(),
         inval["econ_estimado_zero"] == 1, inval["econ_estimado_negativo"] == 1,
         inval["econ_homologado_negativo"] == 1, inval["econ_homologado_maior_estimado"] == 1],
        ["Valor estimado ausente", "Valor homologado ausente", "Valor estimado igual a zero",
         "Valor estimado negativo", "Valor homologado negativo", "Valor homologado maior que o estimado"],
        default="Outro motivo")

    def texto_ou_vazio(chave):
        return inval[col[chave]].astype("string") if col[chave] else pd.Series(pd.NA, index=inval.index, dtype="string")

    registros_invalidos = pd.DataFrame({
        "id_contratacao": texto_ou_vazio("id_contratacao"), "ano": inval[col["ano"]].astype("string"),
        "ente": texto_ou_vazio("ente"), "cidade": texto_ou_vazio("cidade"), "uf": texto_ou_vazio("uf"),
        "pregao": inval["pregao_modelo"], "total_estimado": inval["total_estimado_modelo"],
        "total_homologado": inval["total_homologado_modelo"],
        "economicidade_original": inval["economicidade_original"], "motivo": motivo})

    faltas = base[pub].isna().sum()
    missing = pd.DataFrame({"variavel": faltas.index, "missing": faltas.values})
    missing["percentual_missing"] = missing["missing"] / len(base)
    missing = missing.sort_values("missing", ascending=False, kind="stable").reset_index(drop=True)

    # ------------------------------------------------------------------------
    # 8-9. DESCRITIVAS E TABELAS POR GRUPOS
    # ------------------------------------------------------------------------
    quantitativas = ["temporalidade_modelo", "temporalidade_log", "temporalidade_winsor_1",
                     "economicidade_modelo", "economicidade_winsor_1", "economicidade_winsor_5",
                     "pregao_modelo", "municipio_dummy", "uniao_dummy", "i_gem_inct_modelo",
                     "i_gm_cfa_modelo", "populacao_ord", "pib_per_capta_modelo", "pib_per_capta_log",
                     "idh_modelo"]
    descritiva = pd.DataFrame([{"variavel": v, **descritiva_variavel(base[v])} for v in quantitativas])

    base["_grupo_ente"] = np.select([mun, uni], ["Municípios", "União"], default="Não classificado")
    tabela_ente = resumo_grupo(base, "_grupo_ente").rename(columns={"_grupo_ente": "grupo_ente"})
    tabela_regiao = resumo_grupo(base[mun], "regiao_modelo")
    base["_grupo_pregao"] = np.select([base["pregao_modelo"] == 1, base["pregao_modelo"] == 0],
                                      ["Pregão", "Não Pregão"], default="Não classificado")
    tabela_pregao = resumo_grupo(base, "_grupo_pregao").rename(columns={"_grupo_pregao": "grupo_pregao"})
    linhas = []
    for nivel, g in base[mun].groupby("populacao_modelo", observed=True, sort=True):
        linhas.append({"populacao_modelo": nivel, "n": len(g),
                       "municipios_distintos": g[MUNICIPIO].nunique(),
                       "media_temporalidade": g["temporalidade_modelo"].mean(),
                       "mediana_temporalidade": g["temporalidade_modelo"].median(),
                       "dp_temporalidade": g["temporalidade_modelo"].std(ddof=1),
                       "media_pib_per_capta": g["pib_per_capta_modelo"].mean(),
                       "media_idh": g["idh_modelo"].mean(),
                       "media_i_gem_inct": g["i_gem_inct_modelo"].mean(),
                       "media_i_gm_cfa": g["i_gm_cfa_modelo"].mean()})
    tabela_populacao = pd.DataFrame(linhas)

    # ------------------------------------------------------------------------
    # 10. CORRELAÇÕES
    # ------------------------------------------------------------------------
    log("Correlações e testes não paramétricos")
    vars_cor = ["temporalidade_modelo", "temporalidade_log", "temporalidade_winsor_1",
                "economicidade_modelo", "economicidade_winsor_1", "pregao_modelo", "municipio_dummy",
                "i_gem_inct_modelo", "i_gm_cfa_modelo", "populacao_ord", "pib_per_capta_log", "idh_modelo"]
    matriz_spearman = base[vars_cor].corr(method="spearman")
    matriz_pearson = base[vars_cor].corr(method="pearson")

    # ------------------------------------------------------------------------
    # 11. TESTES DE DIFERENÇA ENTRE GRUPOS
    # ------------------------------------------------------------------------
    def teste_mw(coluna, nome):
        try:
            d = base[base[coluna].isin([0, 1]) & base["temporalidade_modelo"].notna()]
            r = stats.mannwhitneyu(d.loc[d[coluna] == 0, "temporalidade_modelo"],
                                   d.loc[d[coluna] == 1, "temporalidade_modelo"],
                                   alternative="two-sided", use_continuity=True, method="asymptotic")
            return {"teste": nome, "estatistica": r.statistic, "p_valor": r.pvalue,
                    "metodo": "Wilcoxon rank sum test with continuity correction", "erro": None}
        except Exception as e:
            return {"teste": nome, "estatistica": np.nan, "p_valor": np.nan, "metodo": None, "erro": str(e)}

    def teste_kw(d, coluna, nome):
        try:
            d = d[d[coluna].notna() & d["temporalidade_modelo"].notna()]
            grupos = [g["temporalidade_modelo"].to_numpy() for _, g in d.groupby(coluna, observed=True)]
            r = stats.kruskal(*grupos)
            return {"teste": nome, "estatistica": r.statistic, "p_valor": r.pvalue,
                    "metodo": "Kruskal-Wallis rank sum test", "erro": None}
        except Exception as e:
            return {"teste": nome, "estatistica": np.nan, "p_valor": np.nan, "metodo": None, "erro": str(e)}

    testes = pd.DataFrame([
        teste_mw("municipio_dummy", "Mann-Whitney - União x Municípios"),
        teste_mw("pregao_modelo", "Mann-Whitney - Pregão x Não Pregão"),
        teste_kw(base[mun], "regiao_modelo", "Kruskal-Wallis - Região"),
        teste_kw(base, "ano_modelo", "Kruskal-Wallis - Ano"),
        teste_kw(base[mun], "populacao_modelo", "Kruskal-Wallis - Faixa populacional"),
    ])

    # ------------------------------------------------------------------------
    # 12. BASES DE MODELAGEM
    # ------------------------------------------------------------------------
    ok_basico = base["temporalidade_modelo"].notna() & base["ano_modelo"].notna() & base["pregao_modelo"].notna()
    base_geral = base[ok_basico & base["municipio_dummy"].notna()]
    base_geral_cluster = base_geral[base_geral["cluster_geral"].notna()]
    base_municipios = base[mun & base[MUNICIPIO].notna() & ok_basico]
    base_mun_ind = base_municipios[base_municipios["i_gem_inct_modelo"].notna() &
                                   base_municipios["i_gm_cfa_modelo"].notna()]
    bmc = base_municipios[
        base_municipios["i_gem_inct_modelo"].notna() & base_municipios["i_gm_cfa_modelo"].notna() &
        base_municipios["populacao_modelo"].notna() & base_municipios["pib_per_capta_log"].notna() &
        base_municipios["idh_modelo"].notna() & base_municipios["regiao_modelo"].notna()].copy()
    # Padronização feita sobre as contratações da base municipal com controles, como no R.
    bmc["i_gem_inct_z"] = zscore(bmc["i_gem_inct_modelo"])
    bmc["i_gm_cfa_z"] = zscore(bmc["i_gm_cfa_modelo"])
    bmc["pib_per_capta_log_z"] = zscore(bmc["pib_per_capta_log"])
    bmc["idh_z"] = zscore(bmc["idh_modelo"])
    base_uniao = base[uni & ok_basico]

    bases_modelagem = pd.DataFrame({
        "base": ["Geral", "Geral com cluster", "Municípios com código",
                 "Municípios com código e indicadores", "Municípios com controles completos", "União"],
        "observacoes": [len(base_geral), len(base_geral_cluster), len(base_municipios), len(base_mun_ind),
                        len(bmc), len(base_uniao)],
        "clusters": [base_geral["cluster_geral"].nunique(), base_geral_cluster["cluster_geral"].nunique(),
                     base_municipios[MUNICIPIO].nunique(), base_mun_ind[MUNICIPIO].nunique(),
                     bmc[MUNICIPIO].nunique(), base_uniao["cnpj_cluster"].nunique()],
    })

    # ------------------------------------------------------------------------
    # 13. MODELOS COMPARATIVOS: OLS ROBUSTO x CLUSTER x EFEITOS FIXOS
    # ------------------------------------------------------------------------
    log("Modelos comparativos de temporalidade")
    T = "temporalidade_modelo"
    modelos_temp = {}

    def incluir(dic, nome, modelo):
        if modelo is not None:
            modelo.nome = nome
            dic[nome] = modelo

    incluir(modelos_temp, "OLS robusto geral", ajustar_seguro(base_geral, T, F_GERAL, ep="hetero"))
    incluir(modelos_temp, "Cluster geral Município/CNPJ",
            ajustar_seguro(base_geral_cluster, T, F_GERAL, cluster="cluster_geral"))
    incluir(modelos_temp, "Municípios OLS robusto", ajustar_seguro(base_municipios, T, F_MUN, ep="hetero"))
    incluir(modelos_temp, "Municípios cluster municipal",
            ajustar_seguro(base_municipios, T, F_MUN, cluster=MUNICIPIO))
    incluir(modelos_temp, "Municípios efeitos fixos",
            ajustar_seguro(base_municipios, T, F_FE, cluster=MUNICIPIO, ef=MUNICIPIO))
    incluir(modelos_temp, "Robustez log", ajustar_seguro(base_geral, "temporalidade_log", F_GERAL, ep="hetero"))
    incluir(modelos_temp, "Robustez winsor 1%",
            ajustar_seguro(base_geral, "temporalidade_winsor_1", F_GERAL, ep="hetero"))

    # ------------------------------------------------------------------------
    # 14. MODELOS MUNICIPAIS COM CONTROLES DE HETEROGENEIDADE
    # ------------------------------------------------------------------------
    log("Modelos municipais com controles")
    modelos_ctrl = {}
    incluir(modelos_ctrl, "Municípios controles OLS robusto", ajustar_seguro(bmc, T, F_CONTROLES, ep="hetero"))
    incluir(modelos_ctrl, "Municípios controles cluster municipal",
            ajustar_seguro(bmc, T, F_CONTROLES, cluster=MUNICIPIO))
    incluir(modelos_ctrl, "Municípios controles log",
            ajustar_seguro(bmc, "temporalidade_log", F_CONTROLES, ep="hetero"))
    incluir(modelos_ctrl, "Municípios controles winsor 1%",
            ajustar_seguro(bmc, "temporalidade_winsor_1", F_CONTROLES, ep="hetero"))
    modelo_ctrl_cluster = modelos_ctrl.get("Municípios controles cluster municipal")

    # ------------------------------------------------------------------------
    # 15. MODELOS MULTINÍVEL E ICC
    # ------------------------------------------------------------------------
    log("Modelos multinível e ICC")
    mn_nulo = mn_completo = None
    diag_multinivel = varcomp = pd.DataFrame()
    pode_multinivel = len(bmc) > 100 and bmc[MUNICIPIO].nunique() > 30
    if pode_multinivel:
        try:
            mn_nulo = multinivel(bmc, T, "1", MUNICIPIO, "Multinível nulo")
        except Exception as e:
            log(f"Modelo multinível nulo não estimado: {e}")
        try:
            mn_completo = multinivel(bmc, T, F_MULTINIVEL, MUNICIPIO, "Multinível completo")
        except Exception as e:
            log(f"Modelo multinível completo não estimado: {e}")

        def v(m, f):
            return f(m) if m is not None else np.nan

        diag_multinivel = pd.DataFrame({
            "indicador": ["Observações usadas", "Municípios usados", "ICC nulo ajustado",
                          "ICC nulo não ajustado", "ICC completo ajustado", "ICC completo não ajustado",
                          "Singular fit - modelo nulo", "Singular fit - modelo completo",
                          "AIC - modelo nulo", "BIC - modelo nulo", "LogLik - modelo nulo",
                          "AIC - modelo completo", "BIC - modelo completo", "LogLik - modelo completo"],
            "resultado": [len(bmc), bmc[MUNICIPIO].nunique(),
                          v(mn_nulo, lambda m: m.icc_ajustado), v(mn_nulo, lambda m: m.icc_nao_ajustado),
                          v(mn_completo, lambda m: m.icc_ajustado), v(mn_completo, lambda m: m.icc_nao_ajustado),
                          v(mn_nulo, lambda m: int(m.singular)), v(mn_completo, lambda m: int(m.singular)),
                          v(mn_nulo, lambda m: m.aic), v(mn_nulo, lambda m: m.bic), v(mn_nulo, lambda m: m.loglik),
                          v(mn_completo, lambda m: m.aic), v(mn_completo, lambda m: m.bic),
                          v(mn_completo, lambda m: m.loglik)]})
        if mn_completo is not None:
            varcomp = pd.DataFrame({
                "grp": [MUNICIPIO, "Residual"], "var1": ["(Intercept)", ""], "var2": ["", ""],
                "vcov": [mn_completo.var_grupo, mn_completo.var_residual],
                "sdcor": [math.sqrt(mn_completo.var_grupo), math.sqrt(mn_completo.var_residual)]})

    # ------------------------------------------------------------------------
    # 16. TESTE DE HAUSMAN - DIAGNÓSTICO FE x RE
    # ------------------------------------------------------------------------
    log("Teste de Hausman")
    haus = None
    tabela_hausman = pd.DataFrame([{"teste": "Hausman - FE x RE municipal", "estatistica": np.nan,
                                    "p_valor": np.nan, "metodo": None, "observacao": "Teste não estimado"}])
    if pode_multinivel:
        try:
            haus = hausman(bmc, T, F_FE, MUNICIPIO)
            tabela_hausman = pd.DataFrame([{
                "teste": "Hausman - FE x RE municipal", "estatistica": haus["estatistica"],
                "p_valor": haus["p_valor"], "metodo": "Hausman Test",
                "observacao": "Comparação diagnóstica entre FE e RE para os coeficientes comuns: ano e "
                              "pregão. Variáveis municipais invariantes não entram no FE."}])
        except Exception as e:
            tabela_hausman.loc[0, "observacao"] = str(e)

    # ------------------------------------------------------------------------
    # 17. VIF, BREUSCH-PAGAN, RESET E SENSIBILIDADE DE FORMA FUNCIONAL
    # ------------------------------------------------------------------------
    log("VIF, Breusch-Pagan, RESET e sensibilidade de forma funcional")
    lm_geral, vif_g, bp_g, rs_g = diagnosticos_lm(base_geral, T, F_GERAL, "Modelo geral")
    lm_mun, vif_m, bp_m, rs_m = diagnosticos_lm(base_municipios, T, F_MUN, "Modelo municipal")
    lm_ctrl, vif_c, bp_c, rs_c = diagnosticos_lm(bmc, T, F_CONTROLES, "Modelo municipal com controles")
    # O RESET original é preservado. As especificações abaixo verificam se os achados
    # se mantêm quando a linearidade é relaxada de forma teoricamente plausível.
    lm_quad, _, _, rs_q = diagnosticos_lm(bmc, T, F_QUADRATICO, "Controles + termos quadráticos")
    lm_int, _, _, rs_i = diagnosticos_lm(bmc, T, F_INTERACAO, "Controles + Pregão x População")
    lm_comp, _, _, rs_t = diagnosticos_lm(bmc, T, F_COMPLETO, "Controles + quadráticos + interação")

    tabela_vif = pd.concat([vif_g, vif_m, vif_c], ignore_index=True)

    def linha_teste(nome, par, metodo):
        return {"teste": nome, "estatistica": par[0], "p_valor": par[1], "metodo": metodo, "erro": None}

    BP, RS = "studentized Breusch-Pagan test", "RESET test"
    tabela_bp = pd.DataFrame([linha_teste("Breusch-Pagan - Modelo Geral", bp_g, BP),
                              linha_teste("Breusch-Pagan - Modelo Municipal", bp_m, BP),
                              linha_teste("Breusch-Pagan - Modelo Municipal com Controles", bp_c, BP)])
    tabela_reset = pd.DataFrame([linha_teste("RESET - Modelo Geral", rs_g, RS),
                                 linha_teste("RESET - Modelo Municipal", rs_m, RS),
                                 linha_teste("RESET - Modelo Municipal com Controles", rs_c, RS)])
    tabela_reset_sens = pd.DataFrame([linha_teste("Modelo original com controles", rs_c, RS),
                                      linha_teste("Controles + termos quadráticos", rs_q, RS),
                                      linha_teste("Controles + Pregão x População", rs_i, RS),
                                      linha_teste("Controles + quadráticos + interação", rs_t, RS)])
    comp_pregao_lm = pd.DataFrame([
        lm_ctrl.linha("pregao_modelo", "LM original com controles"),
        lm_quad.linha("pregao_modelo", "LM com termos quadráticos"),
        lm_int.linha("pregao_modelo", "LM com Pregão x População (efeito na faixa 1)"),
        lm_comp.linha("pregao_modelo", "LM quadráticos + interação (efeito na faixa 1)")])

    modelo_sens_cluster = ajustar_seguro(bmc, T, F_QUADRATICO, cluster=MUNICIPIO)
    modelos_sens = {}
    incluir(modelos_sens, "Modelo original clusterizado", modelo_ctrl_cluster)
    incluir(modelos_sens, "Modelo não linear clusterizado", modelo_sens_cluster)
    if modelo_ctrl_cluster is not None:
        modelo_ctrl_cluster.nome = "Municípios controles cluster municipal"
    vazio = {"termo": "pregao_modelo", "estimativa": np.nan, "erro_padrao": np.nan,
             "estatistica": np.nan, "p_valor": np.nan}
    comp_pregao_cluster = pd.DataFrame([
        modelo_ctrl_cluster.linha("pregao_modelo", "Original clusterizado") if modelo_ctrl_cluster
        else {"modelo": "Original clusterizado", **vazio},
        modelo_sens_cluster.linha("pregao_modelo", "Não linear clusterizado") if modelo_sens_cluster
        else {"modelo": "Não linear clusterizado", **vazio}])

    # ------------------------------------------------------------------------
    # 18. ECONOMICIDADE: DESCRITIVA, OUTLIERS E MODELOS
    # ------------------------------------------------------------------------
    log("Economicidade")
    desc_econ = pd.DataFrame([{"variavel": v, **descritiva_variavel(base[v])}
                              for v in ["economicidade_modelo", "economicidade_winsor_1", "economicidade_winsor_5"]])
    cols_out = [x for x in ["id_contratacao", "ano", "ente", "cidade", "uf", "municipio_uf",
                            "codigo_municipio_modelo", "regiao", "pregao", "economicidade_modelo"]
                if x in base.columns]
    econ_menores = base.sort_values("economicidade_modelo", kind="stable", na_position="last")[cols_out].head(50)
    econ_maiores = base.sort_values("economicidade_modelo", ascending=False, kind="stable",
                                    na_position="last")[cols_out].head(50)

    E = "economicidade_winsor_1"
    base_econ_mun = base_municipios[base_municipios[E].notna()]
    base_econ_ctrl = bmc[bmc[E].notna()]
    modelos_econ = {}
    incluir(modelos_econ, "Economicidade cluster municipal",
            ajustar_seguro(base_econ_mun, E, F_MUN, cluster=MUNICIPIO))
    incluir(modelos_econ, "Economicidade efeitos fixos",
            ajustar_seguro(base_econ_mun, E, F_FE, cluster=MUNICIPIO, ef=MUNICIPIO))
    incluir(modelos_econ, "Economicidade controles cluster municipal",
            ajustar_seguro(base_econ_ctrl, E, F_CONTROLES, cluster=MUNICIPIO))

    # ------------------------------------------------------------------------
    # 19. TABELAS EM EXCEL
    # ------------------------------------------------------------------------
    log("Gravando tabelas, sumários e tabelas comparativas")
    salvar_excel(P("01_tabelas_validacao_modelo_DEFESA.xlsx"), {
        "01 Validacao Base": validacao_base, "02 Colunas Usadas": colunas_usadas, "03 Missing": missing,
        "04 Descritiva Completa": descritiva, "05 Por Ente": tabela_ente, "06 Por Regiao": tabela_regiao,
        "07 Por Pregao": tabela_pregao, "08 Por Populacao": tabela_populacao,
        "09 Spearman": matriz_spearman, "10 Pearson": matriz_pearson, "11 Testes Diferenca": testes,
        "12 Bases Modelagem": bases_modelagem, "13 VIF": tabela_vif, "14 Breusch Pagan": tabela_bp,
        "15 RESET": tabela_reset, "15B RESET Sensib": tabela_reset_sens,
        "15C Pregao RESET": comp_pregao_lm, "15D Pregao Cluster": comp_pregao_cluster,
        "15E Valid Econ": validacao_econ, "15F Econ Invalidos": registros_invalidos,
        "16 Hausman": tabela_hausman, "17 Multinivel ICC": diag_multinivel,
        "18 VarComp Multinivel": varcomp, "19 Econ Descritiva": desc_econ,
        "20 Econ Menores": econ_menores, "21 Econ Maiores": econ_maiores,
    }, com_indice=("09 Spearman", "10 Pearson"))

    # ------------------------------------------------------------------------
    # 20. MODELOS: TABELAS HTML E SUMÁRIOS TXT
    # ------------------------------------------------------------------------
    nota_ep = ("O tipo de erro-padrão de cada coluna está indicado na própria tabela. "
               "Categorias de referência: ano de 2022, região Sul, faixa populacional 1 e concorrência.")
    salvar_tabela_html(modelos_temp, P("02_modelos_comparativos_temporalidade.html"),
                       "Modelos comparativos de temporalidade", nota_ep)
    salvar_sumarios(modelos_temp, P("04_sumarios_modelos_temporalidade.txt"),
                    "MODELOS COMPARATIVOS - TEMPORALIDADE")
    salvar_tabela_html(modelos_ctrl, P("02B_modelos_controles_municipais_temporalidade.html"),
                       "Modelos municipais com controles - temporalidade", nota_ep)
    salvar_sumarios(modelos_ctrl, P("04B_sumarios_controles_municipais_temporalidade.txt"),
                    "MODELOS MUNICIPAIS COM CONTROLES - TEMPORALIDADE")
    salvar_tabela_html(modelos_sens, P("02C_sensibilidade_forma_funcional.html"),
                       "Análise de sensibilidade da forma funcional", nota_ep)
    salvar_sumarios(modelos_sens, P("04C_sumarios_sensibilidade_forma_funcional.txt"),
                    "ANÁLISE DE SENSIBILIDADE DA FORMA FUNCIONAL")
    salvar_tabela_html(modelos_econ, P("03_modelos_economicidade_complementar.html"),
                       "Modelos complementares de economicidade (winsorizada a 1%)", nota_ep)
    salvar_sumarios(modelos_econ, P("07_sumarios_economicidade.txt"),
                    "MODELOS COMPLEMENTARES DE ECONOMICIDADE")

    with open(P("05_modelo_multinivel_icc.txt"), "w", encoding="utf-8") as f:
        f.write("MODELO MULTINÍVEL - TEMPORALIDADE\n\n")
        if mn_nulo is not None:
            f.write("MODELO NULO\n\n" + texto_multinivel(mn_nulo) + "\n\n")
        else:
            f.write("Modelo multinível nulo não foi estimado.\n\n")
        if mn_completo is not None:
            f.write("\nMODELO COMPLETO COM CONTROLES MUNICIPAIS\n\n" + texto_multinivel(mn_completo) + "\n\n")
            f.write("\nCOMPONENTES DE VARIÂNCIA - MODELO COMPLETO\n\n" + varcomp.to_string(index=False) + "\n\n")
            f.write("\nDIAGNÓSTICO MULTINÍVEL\n\n" + diag_multinivel.to_string(index=False) + "\n")
        else:
            f.write("Modelo multinível completo não foi estimado.\n")

    with pd.option_context("display.width", 250, "display.max_columns", 30, "display.max_colwidth", 120,
                           "display.float_format", lambda x: f"{x:.8g}"):
        with open(P("06_diagnosticos_vif_bp_reset_hausman.txt"), "w", encoding="utf-8") as f:
            for titulo, tab in [("VIF - MODELO GERAL", vif_g), ("VIF - MODELO MUNICIPAL", vif_m),
                                ("VIF - MODELO MUNICIPAL COM CONTROLES", vif_c)]:
                f.write(f"{titulo}\n\n{tab.drop(columns='modelo').to_string(index=False)}\n\n\n")
            for titulo, tab in [("BREUSCH-PAGAN", tabela_bp), ("RESET - ESPECIFICAÇÕES ORIGINAIS", tabela_reset),
                                ("RESET - ANÁLISE DE SENSIBILIDADE FUNCIONAL", tabela_reset_sens),
                                ("COMPARAÇÃO DO COEFICIENTE DO PREGÃO - LM", comp_pregao_lm),
                                ("COMPARAÇÃO DO COEFICIENTE DO PREGÃO - CLUSTER MUNICIPAL", comp_pregao_cluster),
                                ("VALIDAÇÃO DA ECONOMICIDADE", validacao_econ), ("HAUSMAN", tabela_hausman)]:
                f.write(f"{titulo}\n\n{tab.to_string(index=False)}\n\n\n")
            if haus:
                f.write("COEFICIENTES COMPARADOS NO HAUSMAN\n\n")
                f.write(pd.DataFrame({"FE": haus["coef_fe"], "RE": haus["coef_re"]}).to_string() + "\n")

    # ------------------------------------------------------------------------
    # 21. GRÁFICOS
    # ------------------------------------------------------------------------
    log("Gráficos")
    grafico_histograma(base["temporalidade_modelo"], "Distribuição da Temporalidade",
                       "Temporalidade (dias)", P("08_histograma_temporalidade.png"))
    grafico_histograma(base["temporalidade_log"], "Distribuição do log(1 + Temporalidade)",
                       "log(1 + Temporalidade)", P("09_histograma_temporalidade_log.png"))
    grafico_boxplot(base, "pregao_modelo", {0: "Concorrência", 1: "Pregão"}, "Temporalidade por modalidade",
                    "Modalidade", P("10_boxplot_temporalidade_pregao.png"))
    grafico_boxplot(base, "municipio_dummy", {0: "União", 1: "Municípios"}, "Temporalidade por ente",
                    "Ente", P("11_boxplot_temporalidade_ente.png"))
    grafico_boxplot(base[mun], "regiao_modelo",
                    {r: r.replace("Centro Oeste", "Centro-Oeste") for r in base["regiao_modelo"].cat.categories},
                    "Temporalidade por região (municípios)", "Região", P("12_boxplot_temporalidade_regiao.png"))
    grafico_boxplot(base[mun], "populacao_modelo",
                    {f: f"Faixa {f}" for f in base["populacao_modelo"].cat.categories},
                    "Temporalidade por faixa populacional (municípios)", "Faixa populacional (IBGE)",
                    P("13_boxplot_temporalidade_populacao.png"))
    grafico_histograma(base["economicidade_modelo"], "Distribuição da Economicidade original",
                       "Economicidade (%)", P("14_histograma_economicidade_original.png"))
    grafico_histograma(base["economicidade_winsor_1"], "Distribuição da Economicidade winsorizada a 1%",
                       "Economicidade winsorizada (%)", P("15_histograma_economicidade_winsor.png"))

    # ------------------------------------------------------------------------
    # PARTE B - EXTENSÕES
    # ------------------------------------------------------------------------
    alertas, resumo_ext = [], []
    todos = [("02/04 Temporalidade", modelos_temp), ("02B/04B Controles", modelos_ctrl),
             ("02C/04C Sensibilidade", {"Modelo não linear clusterizado": modelo_sens_cluster}
              if modelo_sens_cluster else {}),
             ("03/07 Economicidade", modelos_econ),
             ("05 Multinível", {k: m for k, m in [("Multinível nulo", mn_nulo),
                                                  ("Multinível completo", mn_completo)] if m is not None})]
    if extensoes:
        log("Extensões: checagens de integridade da base")
        alertas = checar_integridade(base, col, P)
        log("Extensões: robustez adicional")
        mod_ext, resumo_ext = extensoes_robustez(base, base_geral_cluster, base_municipios, bmc, P,
                                                 modelos_temp, mn_nulo)
        todos.append(("18 Extensões", mod_ext))
    tabelao = coeficientes_em_tabela([r for arq, m in todos for r in registros_coeficientes(m, arq)])
    salvar_excel(P("19_coeficientes_todos_modelos.xlsx"), {"Coeficientes": tabelao})

    # ------------------------------------------------------------------------
    # 22. RELATÓRIO FINAL
    # ------------------------------------------------------------------------
    assin = assinatura_arquivo(caminho)
    rel = [
        "RELATÓRIO DE VALIDAÇÃO FINAL DOS MODELOS - PNCP - VERSÃO DEFESA (PYTHON)", "",
        f"Arquivo analisado: {caminho}",
        f"Tamanho: {assin['tamanho']:,} bytes".replace(",", "."),
        f"Última modificação do arquivo: {datetime.fromtimestamp(assin['modificado']):%d/%m/%Y %H:%M}",
        f"SHA-256 do arquivo: {sha256_arquivo(caminho)}",
        f"Execução: {datetime.now():%d/%m/%Y %H:%M}",
        f"Python {platform.python_version()}, numpy {np.__version__}, pandas {pd.__version__}, "
        f"scipy {scipy.__version__}, matplotlib {matplotlib.__version__}",
        f"Observações totais: {len(base)}", f"Variáveis totais: {len(pub)}", "",
        "1. Estatística descritiva",
        "Foram geradas estatísticas descritivas completas, incluindo n, média, mediana, desvio padrão, "
        "mínimo, máximo, percentis, assimetria e curtose.", "",
        "2. Tabelas por grupos",
        "Foram geradas tabelas por União/Municípios, Região, Pregão/não Pregão e faixa populacional.", "",
        "3. Correlação",
        "Foi calculada matriz de correlação de Spearman como principal. A matriz de Pearson foi gerada como complemento.", "",
        "4. Testes de diferença",
        "Foram realizados testes Mann-Whitney para União versus Municípios e Pregão versus não Pregão.",
        "Foram realizados testes Kruskal-Wallis para Região, Ano e Faixa Populacional.", "",
        "5. Diagnósticos econométricos",
        "Foram realizados VIF, Breusch-Pagan, RESET e teste de Hausman diagnóstico para FE x RE.",
        "Como o RESET indicou possível inadequação da forma funcional das especificações lineares iniciais, "
        "foram estimadas análises de sensibilidade com termos quadráticos para as variáveis contínuas e "
        "interação entre Pregão e faixa populacional.",
        "Também foi estimado modelo não linear com erros clusterizados por município, e a estabilidade do "
        "coeficiente do Pregão foi comparada entre as especificações original e alternativa.", "",
        "6. Modelos comparativos",
        "Foram estimados modelos OLS robustos, modelos com cluster, efeitos fixos municipais, robustez com "
        "log e robustez com winsorização.", "",
        "7. Controles municipais",
        "O i_GeM.INCT substitui o antigo i_EGM. O i_GM.CFA foi preservado. Ambos foram padronizados por "
        "z-score na base municipal.",
        "A faixa populacional foi tratada como variável categórica. O PIB per capita foi convertido para "
        "log(1 + PIB per capita) e padronizado por z-score. O IDH foi padronizado por z-score.", "",
        "8. Multinível",
        "Foram estimados um modelo multinível nulo e um modelo completo com controles municipais, por "
        "máxima verossimilhança. O ICC mede a proporção da variância atribuível ao nível municipal.", "",
        "9. Economicidade",
        "A Economicidade foi tratada como análise complementar e recalculada a partir dos valores estimado "
        "e homologado. São válidos somente registros com valor estimado estritamente positivo, valor "
        "homologado não negativo e valor homologado não superior ao estimado.", "",
        "10. Observação metodológica",
        "As variáveis municipais agregadas são invariantes dentro do município e, por isso, não são "
        "estimadas no modelo de efeitos fixos. Elas são exploradas nos modelos com cluster e no multinível.", "",
        "11. Diferenças em relação ao script R",
        "O '-' das colunas municipais nas linhas da União é tratado como ausente. Por isso, códigos e "
        "clusters municipais distintos e faixas populacionais aparecem com uma unidade a menos do que no R.", "",
    ]
    if extensoes:
        rel += ["12. Checagens de integridade da base (arquivo 17)"]
        rel += [f"ATENÇÃO: {a}" for a in alertas] if alertas else ["Nenhuma inconsistência encontrada."]
        rel += ["", "13. Robustez adicional (arquivo 18)"] + resumo_ext + [""]
    rel += ["Arquivos gerados:"] + sorted(x for x in os.listdir(pasta) if not x.startswith("_")) + [
        "", f"Resultados salvos em: {pasta}", f"Tempo total: {time.time() - T0:.0f} segundos"]
    with open(P("16_relatorio_validacao_modelos_DEFESA.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(rel) + "\n")

    log("Validação final concluída com sucesso.")
    if alertas:
        print("\n" + "!" * 76)
        print("ATENÇÃO: as checagens de integridade encontraram problemas na base:")
        for a in alertas:
            print("  - " + a)
        print("Detalhes em 17_checagens_integridade_base.xlsx")
        print("!" * 76)
    print(f"\nResultados salvos em:\n{pasta}")


# ============================================================================
# 7. PARTE B - EXTENSÕES
# ============================================================================

def checar_integridade(base, col, P):
    """Confere a coerência interna da base antes de confiar nos modelos."""
    linhas, detalhes, alertas = [], {}, []
    n = len(base)
    mun = base["municipio_dummy"] == 1

    def registrar(indicador, valor, problema, observacao="", alerta=None):
        linhas.append({"checagem": indicador, "resultado": valor,
                       "situacao": "ATENÇÃO" if problema else "OK", "observacao": observacao})
        if problema and alerta:
            alertas.append(alerta)

    def fmt(v):
        return f"{int(v):,}".replace(",", ".")

    # 1. Identificador duplicado
    if col["id_contratacao"]:
        dup = int(base[col["id_contratacao"]].duplicated().sum())
        registrar("Contratações com identificador repetido", dup, dup > 0,
                  alerta=f"{fmt(dup)} contratações com identificador repetido.")

    # 2-3. Datas, temporalidade e ano
    dd, dh = base["_dt_divulgacao"], base["_dt_homologacao"]
    datas_ok = dd.notna().mean() > 0.9 and dh.notna().mean() > 0.9
    if datas_ok:
        dif = (dh - dd).dt.days
        div = int((dif != base["temporalidade_modelo"]).sum())
        registrar("Temporalidade diferente de homologação menos divulgação (dias corridos)", div, div > 0,
                  alerta=f"{fmt(div)} linhas com temporalidade diferente de homologação menos divulgação.")
        ano_num = pd.to_numeric(base[col["ano"]], errors="coerce")
        div = int((dd.dt.year != ano_num).sum())
        registrar("Ano diferente do ano da divulgação", div, div > 0,
                  alerta=f"{fmt(div)} linhas com ano diferente do ano da divulgação.")
    else:
        registrar("Datas de divulgação e homologação legíveis", "não", True,
                  "As checagens de datas e a análise por coorte foram puladas.",
                  "não foi possível ler as datas de divulgação e homologação.")
    curta = int((base["temporalidade_modelo"] < TEMPORALIDADE_MINIMA).sum())
    registrar(f"Temporalidade abaixo de {TEMPORALIDADE_MINIMA} dias", curta, curta > 0,
              "Regra de exclusão descrita no tratamento dos dados.",
              f"{fmt(curta)} linhas com temporalidade abaixo de {TEMPORALIDADE_MINIMA} dias.")

    # 4. Dummies
    soma = int(((base["municipio_dummy"] + base["uniao_dummy"]) != 1).sum())
    registrar("Linhas em que Município + União é diferente de 1", soma, soma > 0,
              alerta=f"{fmt(soma)} linhas sem classificação única de ente.")
    if col["concorrencia"]:
        conc = converter_numero(base[col["concorrencia"]])
        soma = int(((base["pregao_modelo"] + conc) != 1).sum())
        registrar("Linhas em que Pregão + Concorrência é diferente de 1", soma, soma > 0,
                  alerta=f"{fmt(soma)} linhas sem classificação única de modalidade.")

    # 5. Código IBGE x UF: detecta municípios homônimos cruzados com o código errado
    cod = base["codigo_municipio_modelo"].astype("string")
    uf_cod = cod.str.slice(0, 2).map(UF_POR_CODIGO)
    if col["uf"]:
        uf = base[col["uf"]].astype("string").str.strip().str.upper()
        errado = mun & uf_cod.notna() & (uf != uf_cod)
        k = int(errado.sum())
        tab = pd.DataFrame()
        if k:
            aux = pd.DataFrame({
                "cidade": base.loc[errado, col["cidade"]] if col["cidade"] else "",
                "uf_informada": uf[errado], "codigo_ibge_na_base": cod[errado], "uf_do_codigo": uf_cod[errado],
                "regiao_na_base": base.loc[errado, "regiao_modelo"].astype("string"),
                "regiao_da_uf_informada": uf[errado].map(REGIAO_POR_UF),
                "faixa_populacional_na_base": base.loc[errado, "populacao_modelo"].astype("string")})
            tab = (aux.groupby(list(aux.columns), dropna=False).size().reset_index(name="n_contratos")
                   .sort_values("n_contratos", ascending=False))
            detalhes["Codigo IBGE x UF"] = tab
        registrar("Linhas municipais em que a UF informada não é a UF do código IBGE", k, k > 0,
                  "Indício de código de município homônimo de outro estado. Nessas linhas, região, "
                  "índices, PIB, IDH e faixa populacional pertencem a outro município.",
                  f"{fmt(k)} contratações municipais ({br(100 * k / max(int(mun.sum()), 1), 1)}%) de "
                  f"{len(tab)} municípios têm código IBGE de outra UF.")
        varias = base[mun].groupby("codigo_municipio_modelo")[col["uf"]].nunique()
        k = int((varias > 1).sum())
        registrar("Códigos municipais associados a mais de uma UF", k, k > 0,
                  "Um mesmo código (e, portanto, um mesmo cluster e efeito fixo) reúne municípios distintos.",
                  f"{fmt(k)} códigos municipais reúnem municípios de UFs diferentes.")
        reg_uf = uf.map(REGIAO_POR_UF)
        reg = base["regiao_modelo"].astype("string").str.replace("-", " ", regex=False)
        k_m = int((mun & reg_uf.notna() & (reg != reg_uf)).sum())
        k_u = int((~mun & reg_uf.notna() & (reg != reg_uf)).sum())
        registrar("Linhas municipais com região diferente da região da UF informada", k_m, k_m > 0,
                  alerta=f"{fmt(k_m)} contratações municipais com região incompatível com a UF.")
        registrar("Linhas da União com região diferente da região da UF informada", k_u, k_u > 0,
                  "A região não entra nos modelos gerais, mas afeta tabelas descritivas que a usem.",
                  f"{fmt(k_u)} contratações da União com região incompatível com a UF.")

    # 6. Covariáveis municipais constantes dentro do código
    for v, nome in [("i_gem_inct_modelo", "i_GeM.INCT"), ("i_gm_cfa_modelo", "i_GM.CFA"),
                    ("pib_per_capta_modelo", "PIB per capita"), ("idh_modelo", "IDH"),
                    ("populacao_ord", "faixa populacional")]:
        k = int((base[mun].groupby("codigo_municipio_modelo")[v].nunique() > 1).sum())
        registrar(f"Códigos municipais com mais de um valor de {nome}", k, k > 0,
                  alerta=f"{fmt(k)} códigos municipais com mais de um valor de {nome}.")

    # 7. Faixas plausíveis dos indicadores
    idh = base["idh_modelo"]
    fora = mun & idh.notna() & ((idh < IDH_MIN_PLAUSIVEL) | (idh > IDH_MAX_PLAUSIVEL))
    k = int(fora.sum())
    n_mun_fora = 0
    if k:
        aux = pd.DataFrame({"codigo_ibge": base.loc[fora, "codigo_municipio_modelo"],
                            "municipio_uf": base.loc[fora, "municipio_uf_modelo"], "idh_na_base": idh[fora]})
        tab = (aux.groupby(["codigo_ibge", "idh_na_base"], dropna=False)
               .agg(municipio_uf=("municipio_uf", lambda x: " | ".join(sorted(set(x.dropna().astype(str))))),
                    n_contratos=("idh_na_base", "size"))
               .reset_index().sort_values("n_contratos", ascending=False))
        tab = tab[["codigo_ibge", "municipio_uf", "idh_na_base", "n_contratos"]]
        milesimos = (tab["idh_na_base"] * 1000).round()
        tab["idh_provavel_a_conferir"] = np.where(milesimos < 10, milesimos / 10,
                                                  np.where(milesimos < 100, milesimos / 100, np.nan))
        detalhes["IDH fora da faixa"] = tab
        n_mun_fora = len(tab)
    registrar(f"Contratações municipais com IDH fora de [{IDH_MIN_PLAUSIVEL}; {IDH_MAX_PLAUSIVEL}]", k, k > 0,
              "O IDH-M de 2010 varia de 0,418 a 0,862. Valores como 0,069 ou 0,008 indicam perda do zero "
              "final (0,690 e 0,800).",
              f"{fmt(k)} contratações de {n_mun_fora} municípios têm IDH fora da faixa possível.")
    for v, nome, lo, hi in [("i_gem_inct_modelo", "i_GeM.INCT", 0, 1), ("i_gm_cfa_modelo", "i_GM.CFA", 0, 10)]:
        k = int((mun & base[v].notna() & ((base[v] < lo) | (base[v] > hi))).sum())
        registrar(f"Contratações municipais com {nome} fora de [{lo}; {hi}]", k, k > 0,
                  alerta=f"{fmt(k)} contratações com {nome} fora da escala.")
    k = int((mun & (base["pib_per_capta_modelo"] <= 0)).sum())
    registrar("Contratações municipais com PIB per capita menor ou igual a zero", k, k > 0,
              alerta=f"{fmt(k)} contratações com PIB per capita não positivo.")

    # 8. Estrutura que limita a identificação
    por_mun = base[mun].groupby("codigo_municipio_modelo")
    tam = por_mun.size()
    registrar("Municípios (códigos) na base", int(len(tam)), False)
    registrar("Municípios com uma única contratação", int((tam == 1).sum()), False,
              "São descartados do modelo de efeitos fixos.")
    registrar("Municípios sem variação de modalidade", int((por_mun["pregao_modelo"].nunique() == 1).sum()), False,
              "Não contribuem para o coeficiente do Pregão no modelo de efeitos fixos.")
    ref = base["ano_modelo"].cat.categories[0]
    n_ref = int((base["ano_modelo"] == ref).sum())
    registrar(f"Contratações no ano de referência ({ref})", n_ref, n_ref / n < 0.02,
              f"{br(100 * n_ref / n, 2)}% da base. Com tão poucas observações, as dummies de ano ficam imprecisas.",
              f"o ano de referência ({ref}) tem só {br(100 * n_ref / n, 2)}% das contratações; "
              f"interprete as dummies de ano apenas como controle.")

    abas = {"Resumo": pd.DataFrame(linhas)}
    abas.update(detalhes)
    salvar_excel(P("17_checagens_integridade_base.xlsx"), abas)
    return alertas


def extensoes_robustez(base, base_geral_cluster, base_municipios, bmc, P, modelos_temp, mn_nulo):
    T = "temporalidade_modelo"
    modelos, abas, txt, resumo = {}, {}, [], []

    def incluir(nome, m):
        if m is not None:
            m.nome = nome
            modelos[nome] = m
        return m

    # E1. Log e winsor com erro clusterizado
    e1 = {}
    for nome, d, dep, f, cl in [
        ("Geral em log, cluster", base_geral_cluster, "temporalidade_log", F_GERAL, "cluster_geral"),
        ("Geral winsor 1%, cluster", base_geral_cluster, "temporalidade_winsor_1", F_GERAL, "cluster_geral"),
        ("Controles em log, cluster", bmc, "temporalidade_log", F_CONTROLES, MUNICIPIO),
        ("Controles winsor 1%, cluster", bmc, "temporalidade_winsor_1", F_CONTROLES, MUNICIPIO)]:
        m = incluir(nome, ajustar_seguro(d, dep, f, cluster=cl))
        if m is not None:
            e1[nome] = m
    salvar_tabela_html(e1, P("18B_robustez_log_winsor_cluster.html"),
                       "Robustez em log e com winsorização, com erros-padrão clusterizados",
                       "Mesmas especificações dos arquivos 02 e 02B, trocando o erro-padrão robusto (HC1) "
                       "pelo clusterizado.")
    m = e1.get("Geral em log, cluster")
    if m is not None:
        l = m.linha("municipio_dummy")
        resumo.append(f"Em log e com cluster, a dummy de Município vale {br(l['estimativa'], 4)} "
                      f"(EP {br(l['erro_padrao'], 4)}; p = {br(l['p_valor'])}).")

    # E2. Pregão x Ente
    m = incluir("Geral com Pregão x Ente, cluster",
                ajustar_seguro(base_geral_cluster, T, "ano_modelo + municipio_dummy*pregao_modelo",
                               cluster="cluster_geral"))
    if m is not None:
        t_i = "municipio_dummy:pregao_modelo"
        combos = [("Pregão na União", {"pregao_modelo": 1}),
                  ("Pregão nos Municípios", {"pregao_modelo": 1, t_i: 1}),
                  ("Município x União nas concorrências", {"municipio_dummy": 1}),
                  ("Município x União nos pregões", {"municipio_dummy": 1, t_i: 1})]
        tab = pd.DataFrame([dict(zip(["comparacao", "estimativa", "erro_padrao", "p_valor"],
                                     (nome,) + m.combinacao(w))) for nome, w in combos])
        abas["E2 Pregao x Ente"] = tab
        txt.append("E2. PREGÃO x ENTE (cluster geral)\n\n" + texto_ajuste(m) + "\n\n" + tab.to_string(index=False))
        resumo.append(f"O Pregão se associa a {br(tab.estimativa[0], 1)} dias na União e a "
                      f"{br(tab.estimativa[1], 1)} dias nos Municípios.")

    # E3. Pregão por faixa populacional
    m = incluir("Controles com Pregão x Faixa, cluster", ajustar_seguro(bmc, T, F_INTERACAO, cluster=MUNICIPIO))
    if m is not None:
        linhas = []
        for f in bmc["populacao_modelo"].cat.remove_unused_categories().cat.categories:
            w = {"pregao_modelo": 1}
            t_i = f"pregao_modelo:populacao_modelo{f}"
            if t_i in m.termos:
                w[t_i] = 1
            est, ep, p = m.combinacao(w)
            linhas.append({"faixa_populacional": f, "descricao": FAIXAS_POP.get(f, ""),
                           "n": int((bmc["populacao_modelo"] == f).sum()),
                           "pregao_dias": est, "erro_padrao_cluster": ep, "p_valor": p})
        tab = pd.DataFrame(linhas)
        abas["E3 Pregao por faixa"] = tab
        txt.append("E3. ASSOCIAÇÃO DO PREGÃO POR FAIXA POPULACIONAL (cluster municipal)\n\n" + tab.to_string(index=False))
        resumo.append(f"Por faixa populacional, o coeficiente do Pregão varia de {br(tab.pregao_dias.max(), 1)} "
                      f"a {br(tab.pregao_dias.min(), 1)} dias.")

    # E4. Teste de Mundlak (alternativa ao Hausman robusta a heterocedasticidade e cluster)
    d = bmc.copy()
    medias = ["media_pregao"]
    d["media_pregao"] = d.groupby(MUNICIPIO)["pregao_modelo"].transform("mean")
    for a in d["ano_modelo"].cat.remove_unused_categories().cat.categories[1:]:
        d[f"media_ano{a}"] = (d["ano_modelo"] == a).astype(float).groupby(d[MUNICIPIO]).transform("mean")
        medias.append(f"media_ano{a}")
    m = incluir("Mundlak (médias municipais), cluster",
                ajustar_seguro(d, T, F_FE + " + " + " + ".join(medias), cluster=MUNICIPIO))
    if m is not None:
        idx = [m.termos.index(x) for x in medias if x in m.termos]
        b = m.coef[idx]
        wald = float(b @ np.linalg.solve(m.vcov[np.ix_(idx, idx)], b))
        p = stats.chi2.sf(wald, len(idx))
        abas["E4 Mundlak"] = pd.DataFrame([{
            "teste": "Mundlak - médias municipais conjuntamente nulas", "estatistica_wald": wald,
            "gl": len(idx), "p_valor": p,
            "leitura": "Rejeitar indica que efeitos aleatórios são inconsistentes; preferir efeitos fixos."}])
        txt.append("E4. TESTE DE MUNDLAK (cluster municipal)\n\n" + texto_ajuste(m) +
                   f"\n\nWald conjunto das médias municipais: {wald:.3f} ({len(idx)} gl), p = {fmt_p(p)}")
        resumo.append(f"Mundlak com cluster: Wald = {br(wald, 1)} ({len(idx)} gl), p = {fmt_p(p)}.")
    del d

    # E5. Multinível com região e ICC em outras escalas
    linhas = []
    if mn_nulo is not None:
        linhas.append({"modelo": "Nulo, em dias", "icc": mn_nulo.icc_ajustado, "var_municipio": mn_nulo.var_grupo,
                       "var_residual": mn_nulo.var_residual})
    for nome, dep in [("Nulo, em log", "temporalidade_log"), ("Nulo, winsorizado a 1%", "temporalidade_winsor_1")]:
        try:
            mm = multinivel(bmc, dep, "1", MUNICIPIO, nome)
            linhas.append({"modelo": nome, "icc": mm.icc_ajustado, "var_municipio": mm.var_grupo,
                           "var_residual": mm.var_residual})
        except Exception as e:
            log(f"{nome} não estimado: {e}")
    try:
        mm = multinivel(bmc, T, F_CONTROLES, MUNICIPIO, "Multinível completo com região")
        incluir("Multinível completo com região", mm)
        linhas.append({"modelo": "Completo com região, em dias", "icc": mm.icc_ajustado,
                       "var_municipio": mm.var_grupo, "var_residual": mm.var_residual})
        if mn_nulo is not None:
            red = 100 * (1 - mm.var_grupo / mn_nulo.var_grupo)
            resumo.append(f"Os controles e a região reduzem em {br(red, 1)}% a variância entre municípios.")
        txt.append("E5. MULTINÍVEL COMPLETO COM REGIÃO\n\n" + texto_multinivel(mm))
    except Exception as e:
        log(f"Multinível com região não estimado: {e}")
    linhas_icc = linhas
    if linhas_icc:
        tab = pd.DataFrame(linhas_icc)
        txt.append("E5. ICC POR ESCALA E ESPECIFICAÇÃO\n\n" + tab.to_string(index=False))
        nulos = tab[tab.modelo.str.startswith("Nulo")]
        resumo.append(f"ICC nulo entre {br(nulos.icc.min())} e {br(nulos.icc.max())}, conforme a escala.")

    # E6. Coortes de divulgação e truncamento
    dd = base["_dt_divulgacao"]
    if dd.notna().mean() > 0.9:
        coleta = pd.Timestamp(DATA_COLETA)
        janela = (coleta - dd).dt.days
        sem = dd.dt.year.astype("Int64").astype("string") + np.where(dd.dt.month <= 6, "-S1", "-S2")
        aux = pd.DataFrame({"semestre": sem, "t": base[T], "janela": janela})
        tab = aux.groupby("semestre").agg(
            n=("t", "size"), media=("t", "mean"), mediana=("t", "median"),
            p90=("t", lambda x: x.quantile(0.9)), p99=("t", lambda x: x.quantile(0.99)), maximo=("t", "max"),
            janela_minima_dias=("janela", "min")).reset_index()
        abas["E6 Coortes"] = tab
        curto = janela < 365
        resumo.append(f"{br(100 * curto.mean(), 1)}% das contratações foram divulgadas a menos de 365 dias da "
                      f"coleta ({coleta:%d/%m/%Y}); processos longos dessas coortes ainda não aparecem.")
        txt.append("E6. TEMPORALIDADE POR SEMESTRE DE DIVULGAÇÃO\n\n" + tab.to_string(index=False))
        ok = janela >= 365
        m1 = incluir("Geral, janela de 365 dias ou mais, cluster",
                     ajustar_seguro(base_geral_cluster[ok.reindex(base_geral_cluster.index)], T, F_GERAL,
                                    cluster="cluster_geral"))
        m2 = incluir("Efeitos fixos, janela de 365 dias ou mais",
                     ajustar_seguro(base_municipios[ok.reindex(base_municipios.index)], T, F_FE,
                                    cluster=MUNICIPIO, ef=MUNICIPIO))
        try:
            m3 = multinivel(bmc[ok.reindex(bmc.index)], T, "1", MUNICIPIO, "Nulo, janela de 365 dias ou mais")
            linhas_icc.append({"modelo": "Nulo, em dias, janela de 365 dias ou mais", "icc": m3.icc_ajustado,
                               "var_municipio": m3.var_grupo, "var_residual": m3.var_residual})
            resumo.append(f"Nas coortes com janela completa, o ICC nulo é {br(m3.icc_ajustado)}.")
        except Exception as e:
            log(f"ICC na janela completa não estimado: {e}")
        for m in (m1, m2):
            if m is not None:
                txt.append(f"E6. {m.nome.upper()}\n\n" + texto_ajuste(m))
    else:
        resumo.append("Análise por coorte não realizada: datas de divulgação ilegíveis.")

    if linhas_icc:
        abas["E5 ICC por escala"] = pd.DataFrame(linhas_icc)
    abas = {"Resumo": pd.DataFrame({"achado": resumo}), **abas,
            "Coeficientes": coeficientes_em_tabela(registros_coeficientes(modelos, "18 Extensões"))}
    salvar_excel(P("18_extensoes_robustez.xlsx"), abas)
    with open(P("18_extensoes_robustez.txt"), "w", encoding="utf-8") as f:
        f.write("EXTENSÕES - ROBUSTEZ ADICIONAL\n\nE1. LOG E WINSOR COM ERRO CLUSTERIZADO\n")
        for nome, m in e1.items():
            f.write("\n" + "-" * 60 + f"\n{nome}\n" + "-" * 60 + "\n" + texto_ajuste(m) + "\n")
        for bloco in txt:
            f.write("\n" + "=" * 60 + "\n" + bloco + "\n")
    return modelos, resumo


if __name__ == "__main__":
    main()
