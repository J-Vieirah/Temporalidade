# -*- coding: utf-8 -*-
"""
BAIXADOR IGM-CFA - VERSÃO 5.0
=============================

Esta versão corrige definitivamente a decodificação de Município e UF no
formato compacto do Power BI (ValueDicts) e acrescenta, quando aceito pelo
endpoint, as colunas Ano e Código IBGE à consulta.

Saída:
    IGM_CFA.xlsx
    IGM_CFA.csv

Colunas esperadas:
    Ano
    Codigo_IBGE
    UF
    Municipio
    IGM_CFA
    Financas
    Gestao
    Desempenho

Requisitos:
    pip install pandas openpyxl playwright
    python -m playwright install chromium

Execução:
    python baixar_igm_cfa_v5.py
"""

from __future__ import annotations

import copy
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional

import pandas as pd
from playwright.sync_api import sync_playwright


# ---------------------------------------------------------------------------
# CONFIGURAÇÃO
# ---------------------------------------------------------------------------

PAGINA_CONSULTA_ESTADO = "ReportSectionc458aba5db47a150b0a0"

URL_BASE = (
    "https://app.powerbi.com/view?"
    "r=eyJrIjoiYjFjMDcwM2YtZDU2MS00ODcyLWExMDUtOTVjZTQ4OGY2ZTMyIiwidCI6"
    "IjUyYjRhYmQwLWE5MjktNGJkMC05NTMwLTMzMDQzM2JkNDllNCJ9"
)

URL_ALVO = URL_BASE + "&pageName=" + PAGINA_CONSULTA_ESTADO

PASTA = Path(__file__).resolve().parent
XLSX = PASTA / "IGM_CFA.xlsx"
CSV = PASTA / "IGM_CFA.csv"
DIAG = PASTA / "IGM_CFA_diagnostico_v5"
DIAG.mkdir(exist_ok=True)

MOSTRAR_NAVEGADOR = True
TEMPO_CARREGAMENTO = 45
LIMITE_REGISTROS = 6000


# ---------------------------------------------------------------------------
# UTILIDADES
# ---------------------------------------------------------------------------

def log(msg=""):
    print(msg, flush=True)


def barra():
    print("=" * 78)


def iter_dicts(obj: Any) -> Iterable[dict]:
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from iter_dicts(v)
    elif isinstance(obj, list):
        for item in obj:
            yield from iter_dicts(item)


def salvar_json(nome: str, obj: Any):
    try:
        with open(DIAG / nome, "w", encoding="utf-8") as f:
            json.dump(obj, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# IDENTIFICAÇÃO E MODIFICAÇÃO DA CONSULTA
# ---------------------------------------------------------------------------

TERMOS_ALVO = [
    "IGM CFA.nome",
    "estado (sigla)",
    "IGM/CFA",
    "Finanças - Dimensão",
    "Gestão - Dimensão",
    "Desempenho - Dimensão",
]


def eh_consulta_municipios(body: Any) -> bool:
    try:
        txt = json.dumps(body, ensure_ascii=False)
    except Exception:
        txt = str(body)
    return all(t in txt for t in TERMOS_ALVO)


def aumentar_janela(obj: Any, limite: int = LIMITE_REGISTROS):
    if isinstance(obj, dict):
        if "Window" in obj and isinstance(obj["Window"], dict):
            if "Count" in obj["Window"]:
                obj["Window"]["Count"] = limite
        for v in obj.values():
            aumentar_janela(v, limite)
    elif isinstance(obj, list):
        for item in obj:
            aumentar_janela(item, limite)


def acrescentar_ano_codigo_ibge(body: dict) -> dict:
    """
    Acrescenta Ano e Código IBGE à consulta original do visual.

    O esquema do modelo IGM CFA possui as propriedades:
      - ano
      - Código IBGE
    """

    novo = copy.deepcopy(body)

    try:
        qentry = novo["queries"][0]
        cmd = (
            qentry["Query"]["Commands"][0]
            ["SemanticQueryDataShapeCommand"]
        )

        query = cmd["Query"]
        selects = query["Select"]

        existentes = {
            s.get("Column", {}).get("Property")
            for s in selects
            if isinstance(s, dict)
        }

        adicionais = []

        if "ano" not in existentes:
            adicionais.append({
                "Column": {
                    "Expression": {
                        "SourceRef": {"Source": "i"}
                    },
                    "Property": "ano"
                },
                "Name": "IGM CFA.ano"
            })

        if "Código IBGE" not in existentes:
            adicionais.append({
                "Column": {
                    "Expression": {
                        "SourceRef": {"Source": "i"}
                    },
                    "Property": "Código IBGE"
                },
                "Name": "IGM CFA.Código IBGE"
            })

        selects.extend(adicionais)

        # Atualiza as projeções para incluir todas as colunas.
        grouping = cmd["Binding"]["Primary"]["Groupings"][0]
        grouping["Projections"] = list(range(len(selects)))

        aumentar_janela(cmd["Binding"], LIMITE_REGISTROS)

        # Atualiza a chave de cache para refletir a consulta modificada.
        qentry["CacheKey"] = json.dumps(
            qentry["Query"],
            ensure_ascii=False,
            separators=(",", ":"),
        )

    except Exception as e:
        log(f"  [aviso] não foi possível acrescentar Ano/Código IBGE: {e}")
        aumentar_janela(novo, LIMITE_REGISTROS)

    return novo


# ---------------------------------------------------------------------------
# PARSER CORRETO DO FORMATO COMPACTO DO POWER BI
# ---------------------------------------------------------------------------

def bit(mask: int, pos: int) -> bool:
    return isinstance(mask, int) and bool(mask & (1 << pos))


def maior_dm0(payload: Any):
    candidatos = []
    for d in iter_dicts(payload):
        dm0 = d.get("DM0")
        if isinstance(dm0, list) and dm0:
            candidatos.append(dm0)
    if not candidatos:
        return None
    return max(candidatos, key=len)


def localizar_ds_com_dm0(payload: Any):
    """
    Localiza o objeto DS que contém PH/DM0 e ValueDicts.
    """
    for d in iter_dicts(payload):
        if not isinstance(d.get("PH"), list):
            continue

        tem_dm0 = any(
            isinstance(p, dict)
            and isinstance(p.get("DM0"), list)
            and p.get("DM0")
            for p in d["PH"]
        )

        if tem_dm0:
            return d

    return None


def descritor_select(payload: Any) -> List[dict]:
    try:
        return payload["results"][0]["result"]["data"]["descriptor"]["Select"]
    except Exception:
        pass

    melhor = []
    for d in iter_dicts(payload):
        sel = d.get("Select")
        if isinstance(sel, list) and len(sel) > len(melhor):
            melhor = sel
    return melhor


def metadados_colunas(dm0: List[dict]) -> Optional[List[dict]]:
    for row in dm0:
        if isinstance(row, dict) and isinstance(row.get("S"), list):
            return row["S"]
    return None


def expandir_linha(
    row: dict,
    anterior: Optional[List[Any]],
    ncols: int
) -> List[Any]:

    valores = row.get("C", [])
    if not isinstance(valores, list):
        valores = [valores]

    repetidos = row.get("R", 0) or 0
    nulos = row.get("Ø", row.get("O", 0)) or 0

    out = []
    idx = 0

    for pos in range(ncols):
        if bit(repetidos, pos) and anterior is not None:
            val = anterior[pos]
        elif bit(nulos, pos):
            val = None
        else:
            val = valores[idx] if idx < len(valores) else None
            idx += 1
        out.append(val)

    return out


def nome_amigavel(nome: str) -> str:
    n = str(nome or "")

    if "Código IBGE" in n or "codigo_municipio" in n:
        return "Codigo_IBGE"
    if n.endswith(".ano") or n == "ano" or "IGM CFA.ano" in n:
        return "Ano"
    if ".nome" in n:
        return "Municipio"
    if "estado (sigla)" in n:
        return "UF"
    if "IGM/CFA" in n:
        return "IGM_CFA"
    if "Finanças - Dimensão" in n:
        return "Financas"
    if "Gestão - Dimensão" in n:
        return "Gestao"
    if "Desempenho - Dimensão" in n:
        return "Desempenho"

    return n or "Campo"


def querydata_para_dataframe(payload: Any) -> pd.DataFrame:
    ds = localizar_ds_com_dm0(payload)
    if ds is None:
        return pd.DataFrame()

    dm0 = max(
        (
            p["DM0"]
            for p in ds.get("PH", [])
            if isinstance(p, dict)
            and isinstance(p.get("DM0"), list)
            and p["DM0"]
        ),
        key=len,
    )

    smeta = metadados_colunas(dm0)
    if smeta is None:
        return pd.DataFrame()

    ncols = len(smeta)
    value_dicts = ds.get("ValueDicts", {}) or {}

    # Nomes vêm do descriptor Select, na mesma ordem das projeções.
    desc = descritor_select(payload)
    nomes = []

    for item in desc[:ncols]:
        if isinstance(item, dict):
            nomes.append(nome_amigavel(
                item.get("Name")
                or item.get("DisplayName")
                or item.get("Value")
            ))
        else:
            nomes.append("Campo")

    # Fallback para os seis campos originais.
    if len(nomes) != ncols:
        if ncols == 6:
            nomes = [
                "Municipio", "UF", "IGM_CFA",
                "Financas", "Gestao", "Desempenho"
            ]
        elif ncols == 8:
            # A posição exata será confirmada pelo descriptor na prática.
            nomes = [
                "Municipio", "UF", "IGM_CFA",
                "Financas", "Gestao", "Desempenho",
                "Ano", "Codigo_IBGE"
            ]
        else:
            nomes = [f"Campo_{i+1}" for i in range(ncols)]

    linhas = []
    anterior = None

    for row in dm0:
        raw = expandir_linha(row, anterior, ncols)
        anterior = raw

        decodificada = []

        for pos, val in enumerate(raw):
            dn = smeta[pos].get("DN") if pos < len(smeta) else None

            # CORREÇÃO CENTRAL DA V5:
            # se a coluna usa ValueDict, inteiros são índices do dicionário.
            if (
                dn
                and dn in value_dicts
                and isinstance(val, int)
                and not isinstance(val, bool)
                and 0 <= val < len(value_dicts[dn])
            ):
                val = value_dicts[dn][val]

            decodificada.append(val)

        linhas.append(decodificada)

    return pd.DataFrame(linhas, columns=nomes)


# ---------------------------------------------------------------------------
# LIMPEZA E VALIDAÇÃO
# ---------------------------------------------------------------------------

def limpar_numero(s: pd.Series) -> pd.Series:
    if pd.api.types.is_numeric_dtype(s):
        return pd.to_numeric(s, errors="coerce")

    txt = s.astype(str).str.strip()
    tem_virg = txt.str.contains(",", regex=False)
    tmp = txt.copy()

    tmp.loc[tem_virg] = (
        tmp.loc[tem_virg]
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )

    return pd.to_numeric(tmp, errors="coerce")


def validar_df(df: pd.DataFrame):
    alertas = []

    if df.empty:
        return df, ["Nenhum registro foi reconstruído."]

    # Remove eventuais nomes de coluna duplicados.
    df = df.loc[:, ~df.columns.duplicated()].copy()

    for c in ["IGM_CFA", "Financas", "Gestao", "Desempenho"]:
        if c in df:
            df[c] = limpar_numero(df[c])

    if "Ano" in df:
        df["Ano"] = pd.to_numeric(df["Ano"], errors="coerce").astype("Int64")

    if "Codigo_IBGE" in df:
        codigo = pd.to_numeric(df["Codigo_IBGE"], errors="coerce").astype("Int64")
        df["Codigo_IBGE"] = codigo.astype("string")

    if "UF" in df:
        df["UF"] = df["UF"].astype("string").str.strip().str.upper()

    if "Municipio" in df:
        df["Municipio"] = df["Municipio"].astype("string").str.strip()

    # Elimina duplicatas exatas.
    df = df.drop_duplicates()

    if "UF" in df and "Municipio" in df:
        dup = int(df.duplicated(["UF", "Municipio"]).sum())
        if dup:
            alertas.append(
                f"Foram encontradas {dup} duplicidades por UF + Município."
            )

    # 26 UFs é esperado numa base estritamente municipal:
    # o Distrito Federal não é município.
    if "UF" in df:
        qtd_ufs = int(df["UF"].nunique(dropna=True))
        if qtd_ufs != 26:
            alertas.append(
                f"Foram identificadas {qtd_ufs} UFs. "
                "Para uma base exclusivamente municipal, espera-se normalmente 26."
            )

    if len(df) < 5000:
        alertas.append(
            f"Foram obtidos apenas {len(df)} registros; a extração pode estar parcial."
        )

    # Consistência matemática do IGM com a média das três dimensões.
    necessarias = {"IGM_CFA", "Financas", "Gestao", "Desempenho"}
    if necessarias.issubset(df.columns):
        media = (df["Financas"] + df["Gestao"] + df["Desempenho"]) / 3
        maior_dif = (df["IGM_CFA"] - media).abs().max()

        if pd.notna(maior_dif) and maior_dif > 0.002:
            alertas.append(
                f"Maior diferença entre IGM-CFA e média das dimensões = "
                f"{maior_dif:.6f}; revisar."
            )

    ordem = [
        "Ano",
        "Codigo_IBGE",
        "UF",
        "Municipio",
        "IGM_CFA",
        "Financas",
        "Gestao",
        "Desempenho",
    ]
    cols = [c for c in ordem if c in df.columns]
    cols += [c for c in df.columns if c not in cols]
    df = df[cols]

    ordenar = [c for c in ["UF", "Municipio"] if c in df]
    if ordenar:
        df = df.sort_values(ordenar, kind="stable")

    return df.reset_index(drop=True), alertas


# ---------------------------------------------------------------------------
# EXCEL
# ---------------------------------------------------------------------------

def salvar_excel(
    df: pd.DataFrame,
    alertas: List[str],
    endpoint: str,
):
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    media_dif = None
    if {"IGM_CFA", "Financas", "Gestao", "Desempenho"}.issubset(df.columns):
        m = (df["Financas"] + df["Gestao"] + df["Desempenho"]) / 3
        media_dif = float((df["IGM_CFA"] - m).abs().max())

    pares = None
    if "UF" in df and "Municipio" in df:
        pares = int(df.drop_duplicates(["UF", "Municipio"]).shape[0])

    meta = pd.DataFrame([
        ["Fonte", "Conselho Federal de Administração - IGM-CFA"],
        ["Painel", URL_BASE],
        ["Página utilizada", "Consulta por Estado"],
        ["Data/hora da extração", datetime.now().strftime("%d/%m/%Y %H:%M:%S")],
        ["Registros", len(df)],
        ["Municípios únicos por UF + Município", pares],
        ["UFs", int(df["UF"].nunique()) if "UF" in df else None],
        ["Maior diferença IGM x média dimensões", media_dif],
        ["Endpoint", endpoint],
        [
            "Observação",
            "Município e UF foram decodificados a partir dos ValueDicts do Power BI."
        ],
    ], columns=["Item", "Valor"])

    valid = pd.DataFrame({
        "Validacao": alertas if alertas else ["Nenhum alerta automático."]
    })

    with pd.ExcelWriter(XLSX, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="IGM_CFA", index=False)
        meta.to_excel(w, sheet_name="Metadados", index=False)
        valid.to_excel(w, sheet_name="Validacao", index=False)

    wb = load_workbook(XLSX)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="D9EAF7")
            c.alignment = Alignment(horizontal="center")

        for idx, cells in enumerate(ws.columns, start=1):
            tam = 10
            for cell in list(cells)[:500]:
                tam = max(tam, len(str(cell.value or "")) + 2)
            ws.column_dimensions[get_column_letter(idx)].width = min(tam, 50)

    ws = wb["IGM_CFA"]
    cab = {c.value: c.column for c in ws[1]}

    for nome in ["IGM_CFA", "Financas", "Gestao", "Desempenho"]:
        if nome in cab:
            letra = get_column_letter(cab[nome])
            for c in ws[letra][1:]:
                c.number_format = "0.000"

    wb.save(XLSX)


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    barra()
    log("BAIXADOR IGM-CFA - VERSÃO 5.0")
    barra()
    log("\nCorreções:")
    log("  - Município/UF decodificados corretamente pelos ValueDicts")
    log("  - inclusão de Ano e Código IBGE na consulta")
    log("  - limite ampliado para 6.000 registros")

    consultas_alvo = []

    with sync_playwright() as p:
        log("\nEtapa 1/5 - Abrindo a página 'Consulta por Estado'...")

        browser = p.chromium.launch(
            headless=not MOSTRAR_NAVEGADOR,
            args=["--start-maximized"],
        )

        context = browser.new_context(
            viewport={"width": 1920, "height": 1080},
            locale="pt-BR",
            service_workers="block",
        )

        page = context.new_page()

        def on_request(req):
            try:
                if req.method != "POST":
                    return

                if "querydata" not in req.url.lower():
                    return

                try:
                    body = req.post_data_json
                except Exception:
                    body = None

                if body is None:
                    return

                if eh_consulta_municipios(body):
                    consultas_alvo.append({
                        "url": req.url,
                        "body": body,
                        "headers": req.headers,
                    })
                    log("  [ALVO] consulta municipal encontrada")
            except Exception as e:
                log(f"  [aviso] {e}")

        context.on("request", on_request)

        page.goto(
            URL_ALVO,
            wait_until="domcontentloaded",
            timeout=120000,
        )

        for i in range(TEMPO_CARREGAMENTO // 5):
            page.wait_for_timeout(5000)
            log(
                f"  carregamento: {(i+1)*5:2d}s | "
                f"consultas-alvo: {len(consultas_alvo)}"
            )
            if consultas_alvo:
                # Mais alguns segundos são suficientes após encontrar a consulta.
                if i >= 2:
                    break

        if not consultas_alvo:
            log("\nERRO: a consulta municipal não foi capturada.")
            browser.close()
            input("\nPressione ENTER para fechar...")
            return

        alvo = consultas_alvo[0]

        log("\nEtapa 2/5 - Preparando consulta ampliada + Ano + Código IBGE...")

        body = acrescentar_ano_codigo_ibge(alvo["body"])
        aumentar_janela(body, LIMITE_REGISTROS)
        salvar_json("request_municipios_v5.json", body)

        headers = {}
        for k, v in alvo["headers"].items():
            if k.lower() in {
                "content-type",
                "origin",
                "referer",
                "activityid",
                "requestid",
                "x-powerbi-resourcekey",
                "user-agent",
            }:
                headers[k] = v

        headers["content-type"] = "application/json"

        log("\nEtapa 3/5 - Executando consulta...")

        resp = context.request.post(
            alvo["url"],
            headers=headers,
            data=json.dumps(body, ensure_ascii=False),
            timeout=120000,
        )

        log(f"Resposta: HTTP {resp.status}")

        if not resp.ok:
            texto = resp.text()
            (DIAG / "erro_v5.txt").write_text(texto, encoding="utf-8")
            browser.close()
            log("A consulta foi rejeitada. Diagnóstico salvo em erro_v5.txt.")
            input("\nPressione ENTER para fechar...")
            return

        payload = resp.json()
        salvar_json("response_municipios_v5.json", payload)

        log("\nEtapa 4/5 - Decodificando Município/UF e validando...")

        df = querydata_para_dataframe(payload)

        # Se o acréscimo de Ano/Código IBGE tiver alterado a resposta de modo
        # incompatível, tentamos novamente apenas com os 6 campos originais.
        if df.empty:
            log("  Consulta enriquecida não pôde ser reconstruída.")
            log("  Repetindo com a consulta original de 6 campos...")

            body2 = copy.deepcopy(alvo["body"])
            aumentar_janela(body2, LIMITE_REGISTROS)

            resp2 = context.request.post(
                alvo["url"],
                headers=headers,
                data=json.dumps(body2, ensure_ascii=False),
                timeout=120000,
            )

            if resp2.ok:
                payload2 = resp2.json()
                salvar_json("response_municipios_fallback.json", payload2)
                df = querydata_para_dataframe(payload2)

        df, alertas = validar_df(df)

        log(f"Registros finais: {len(df)}")

        if "UF" in df:
            log(f"UFs: {df['UF'].nunique(dropna=True)}")

        if "Municipio" in df and "UF" in df:
            log(
                "Municípios únicos (UF + Município): "
                f"{df.drop_duplicates(['UF','Municipio']).shape[0]}"
            )

        if "Codigo_IBGE" in df:
            log(
                "Códigos IBGE preenchidos: "
                f"{df['Codigo_IBGE'].notna().sum()}"
            )

        if "Ano" in df:
            anos = df["Ano"].dropna().unique().tolist()
            log(f"Ano(s): {anos}")

        if alertas:
            log("\nAlertas:")
            for a in alertas:
                log(f"  - {a}")

        if df.empty:
            browser.close()
            log(f"\nNão foi possível construir a base. Veja: {DIAG}")
            input("\nPressione ENTER para fechar...")
            return

        log("\nEtapa 5/5 - Gerando Excel e CSV...")

        df.to_csv(
            CSV,
            index=False,
            sep=";",
            decimal=",",
            encoding="utf-8-sig",
        )

        salvar_excel(df, alertas, alvo["url"])

        browser.close()

    barra()
    log("CONCLUÍDO")
    barra()
    log(f"Excel: {XLSX}")
    log(f"CSV:   {CSV}")
    log(f"Diagnóstico: {DIAG}")

    input("\nPressione ENTER para fechar...")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nExecução cancelada pelo usuário.")
    except Exception as e:
        print("\nERRO NÃO TRATADO:")
        print(repr(e))
        print(f"\nPreserve a pasta: {DIAG}")
        input("\nPressione ENTER para fechar...")
        raise
