# Primeira versão do CNPJ.contratante.py: incorpora os dados do CNPJ do contratante

import re
import time
import json
import argparse
from pathlib import Path
from datetime import datetime

import pandas as pd
import requests

# Prints de diagnóstico (pode comentar depois)
print(">>> SCRIPT INICIADO")
print(">>> CAMINHO DO SCRIPT:", __file__, flush=True)

OPENCNPJ_URL = "https://api.opencnpj.org/{cnpj}"
BRASILAPI_URL = "https://brasilapi.com.br/api/cnpj/v1/{cnpj}"

# Tabela CNAE (opcional) - se falhar, o script continua e deixa descrição do CNAE em branco
IBGE_CNAE_23_XLSX_URL = (
    "https://concla.ibge.gov.br/images/concla/documentacao/"
    "CNAE_Subclasses_2_3_Estrutura_Detalhada.xlsx"
)


# ------------------------
# Utils
# ------------------------
def now_iso_local() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def safe_str(x) -> str:
    if x is None:
        return ""
    return str(x).strip()


def normalize_cnpj(value: str) -> str:
    """Keep only digits, return 14-digit string or ''."""
    digits = re.sub(r"\D", "", safe_str(value))
    if not digits:
        return ""
    if len(digits) > 14:
        return ""
    return digits.zfill(14)


def get_with_retries(
    url: str,
    session: requests.Session,
    max_retries: int = 5,
    base_sleep: float = 0.8,
):
    """HTTP GET with retries for transient errors and rate limit (429)."""
    last = None
    for attempt in range(max_retries):
        try:
            resp = session.get(url, timeout=30)
            last = resp
        except requests.RequestException as e:
            last = e
            time.sleep(base_sleep * (2**attempt))
            continue

        if resp.status_code == 200:
            return resp

        # Erros transitórios / rate limit
        if resp.status_code in (429, 500, 502, 503, 504):
            time.sleep(base_sleep * (2**attempt))
            continue

        return resp

    return last


def is_cloudflare_challenge(resp: requests.Response) -> bool:
    """Detecta challenge/bloqueio Cloudflare (ex.: HTML 'Just a moment...')."""
    if not isinstance(resp, requests.Response):
        return False
    if resp.status_code != 403:
        return False
    txt = resp.text or ""
    return ("Just a moment" in txt) or ("__cf_chl_" in txt) or ("cf-chl" in txt)


def fetch_cnpj_with_fallback(cnpj: str, session: requests.Session):
    """
    Tenta OpenCNPJ. Se houver bloqueio Cloudflare 403, faz fallback para BrasilAPI.
    Retorna: (provider, resp)
      provider: "opencnpj" | "brasilapi"
      resp: requests.Response ou Exception
    """
    # 1) OpenCNPJ
    url1 = OPENCNPJ_URL.format(cnpj=cnpj)
    resp1 = get_with_retries(url1, session=session)

    if isinstance(resp1, requests.Response):
        if resp1.status_code == 200:
            return "opencnpj", resp1

        # fallback só no caso típico de Cloudflare
        if is_cloudflare_challenge(resp1):
            url2 = BRASILAPI_URL.format(cnpj=cnpj)
            resp2 = get_with_retries(url2, session=session)
            return "brasilapi", resp2

        # outros erros do OpenCNPJ não forçam fallback
        return "opencnpj", resp1

    # Se deu exception/erro de rede no OpenCNPJ, tenta BrasilAPI
    url2 = BRASILAPI_URL.format(cnpj=cnpj)
    resp2 = get_with_retries(url2, session=session)
    return "brasilapi", resp2


# ------------------------
# CNAE map (opcional / cache)
# ------------------------
def load_cnae_map(cache_dir: Path) -> dict:
    """
    Tenta montar dict { '1234567': 'Descrição...' } a partir do XLSX do IBGE/CONCLA.
    Se falhar (layout muda), retorna {} e o script continua (descrição do CNAE ficará em branco).
    """
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_file = cache_dir / "cnae_23_map.json"

    if cache_file.exists():
        try:
            with open(cache_file, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass

    try:
        print("Baixando tabela CNAE (IBGE/CONCLA) para mapear código -> descrição...")
        df = pd.read_excel(IBGE_CNAE_23_XLSX_URL, dtype=str)

        # Heurística: tentar achar uma coluna com códigos 7 dígitos em amostras
        possible_code_cols = []
        for c in df.columns:
            sample = df[c].astype(str).head(60).tolist()
            if any(re.fullmatch(r"\d{7}", re.sub(r"\D", "", str(s))) for s in sample):
                possible_code_cols.append(c)

        if not possible_code_cols:
            raise RuntimeError(f"Layout inesperado. Colunas: {list(df.columns)}")

        code_col = possible_code_cols[0]
        idx = list(df.columns).index(code_col)
        desc_col = df.columns[idx + 1] if idx + 1 < len(df.columns) else None
        if desc_col is None:
            raise RuntimeError("Não achei coluna de descrição ao lado do código.")

        cnae_map = {}
        df2 = df[[code_col, desc_col]].dropna()
        for _, row in df2.iterrows():
            code_raw = re.sub(r"\D", "", safe_str(row[code_col]))
            if not code_raw:
                continue
            code = code_raw[:7] if len(code_raw) >= 7 else code_raw.zfill(7)
            desc = safe_str(row[desc_col])
            if code and desc:
                cnae_map[code] = desc

        if not cnae_map:
            raise RuntimeError("Mapa CNAE vazio após parse.")

        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump(cnae_map, f, ensure_ascii=False)

        return cnae_map

    except Exception as e:
        print(f"AVISO: não consegui montar mapa CNAE (descrição ficará em branco). Motivo: {e}")
        return {}


# ------------------------
# Parsing (OpenCNPJ / BrasilAPI)
# ------------------------
def extract_fields_opencnpj(data: dict, cnae_map: dict) -> dict:
    razao_social = data.get("razao_social") or data.get("nome_empresarial") or ""
    nome_fantasia = data.get("nome_fantasia") or data.get("titulo_estabelecimento") or ""
    municipio = data.get("municipio") or ""
    uf = data.get("uf") or ""

    cnae_code = data.get("cnae_principal") or data.get("cnae_fiscal") or ""
    cnae_code = re.sub(r"\D", "", safe_str(cnae_code)) if cnae_code else ""
    if cnae_code and len(cnae_code) > 7:
        cnae_code = cnae_code[:7]
    if cnae_code and len(cnae_code) < 7:
        cnae_code = cnae_code.zfill(7)
    cnae_desc = cnae_map.get(cnae_code, "") if cnae_code else ""

    nat_code = (
        data.get("codigo_natureza_juridica")
        or data.get("natureza_juridica_codigo")
        or data.get("natureza_juridica_code")
        or ""
    )
    nat_code = re.sub(r"\D", "", safe_str(nat_code)) if nat_code else ""
    nat_desc = data.get("natureza_juridica") or data.get("natureza_juridica_descricao") or ""

    return {
        "nome_empresarial": safe_str(razao_social),
        "nome_fantasia": safe_str(nome_fantasia),
        "cnae_principal_codigo": safe_str(cnae_code),
        "cnae_principal_descricao": safe_str(cnae_desc),
        "natureza_juridica_codigo": safe_str(nat_code),
        "natureza_juridica_descricao": safe_str(nat_desc),
        "municipio": safe_str(municipio),
        "uf": safe_str(uf),
    }


def extract_fields_brasilapi(data: dict) -> dict:
    razao = data.get("razao_social") or ""
    fantasia = data.get("nome_fantasia") or ""
    municipio = data.get("municipio") or ""
    uf = data.get("uf") or ""

    # CNAE: BrasilAPI costuma trazer código e descrição
    cnae_code = data.get("cnae_fiscal") or ""
    cnae_code = re.sub(r"\D", "", safe_str(cnae_code)) if cnae_code else ""
    if cnae_code and len(cnae_code) > 7:
        cnae_code = cnae_code[:7]
    if cnae_code and len(cnae_code) < 7:
        cnae_code = cnae_code.zfill(7)
    cnae_desc = data.get("cnae_fiscal_descricao") or ""

    # Natureza jurídica: a BrasilAPI fornece descrição e código.
    nat_desc = data.get("natureza_juridica") or ""
    nat_code = data.get("codigo_natureza_juridica") or ""
    nat_code = re.sub(r"\D", "", safe_str(nat_code)) if nat_code else ""

    return {
        "nome_empresarial": safe_str(razao),
        "nome_fantasia": safe_str(fantasia),
        "cnae_principal_codigo": safe_str(cnae_code),
        "cnae_principal_descricao": safe_str(cnae_desc),
        "natureza_juridica_codigo": safe_str(nat_code),
        "natureza_juridica_descricao": safe_str(nat_desc),
        "municipio": safe_str(municipio),
        "uf": safe_str(uf),
    }


def supplement_fields_from_brasilapi(
    cnpj: str,
    fields: dict,
    session: requests.Session,
    cnae_desc_cache: dict,
    natureza_code_cache: dict,
) -> dict:
    """
    Completa, quando necessário, a descrição do CNAE principal e o código da
    natureza jurídica usando a BrasilAPI.

    A consulta suplementar só ocorre se os dados não estiverem disponíveis
    no retorno da OpenCNPJ/cache local. Os resultados são armazenados em cache
    por código para evitar chamadas repetidas para CNAEs/naturezas já resolvidos.
    """
    cnae_code = safe_str(fields.get("cnae_principal_codigo"))
    nat_desc = safe_str(fields.get("natureza_juridica_descricao"))

    # Usa caches já conhecidos antes de fazer nova chamada HTTP.
    if not safe_str(fields.get("cnae_principal_descricao")) and cnae_code in cnae_desc_cache:
        fields["cnae_principal_descricao"] = cnae_desc_cache[cnae_code]

    if not safe_str(fields.get("natureza_juridica_codigo")) and nat_desc in natureza_code_cache:
        fields["natureza_juridica_codigo"] = natureza_code_cache[nat_desc]

    needs_cnae = bool(cnae_code) and not safe_str(fields.get("cnae_principal_descricao"))
    needs_nat = bool(nat_desc) and not safe_str(fields.get("natureza_juridica_codigo"))

    if not (needs_cnae or needs_nat):
        return fields

    url = BRASILAPI_URL.format(cnpj=cnpj)
    resp = get_with_retries(url, session=session)

    if not isinstance(resp, requests.Response) or resp.status_code != 200:
        return fields

    try:
        data = resp.json()
    except Exception:
        return fields

    # CNAE principal: BrasilAPI fornece código e descrição.
    api_cnae_code = re.sub(r"\D", "", safe_str(data.get("cnae_fiscal")))
    api_cnae_desc = safe_str(data.get("cnae_fiscal_descricao"))

    if api_cnae_code and api_cnae_desc:
        cnae_desc_cache[api_cnae_code] = api_cnae_desc
        if cnae_code == api_cnae_code and not safe_str(fields.get("cnae_principal_descricao")):
            fields["cnae_principal_descricao"] = api_cnae_desc

    # Natureza jurídica: BrasilAPI fornece também o respectivo código.
    api_nat_code = re.sub(r"\D", "", safe_str(data.get("codigo_natureza_juridica")))
    api_nat_desc = safe_str(data.get("natureza_juridica"))

    if api_nat_code and api_nat_desc:
        natureza_code_cache[api_nat_desc] = api_nat_code

    if not safe_str(fields.get("natureza_juridica_codigo")) and api_nat_code:
        fields["natureza_juridica_codigo"] = api_nat_code

    # Se porventura a descrição estiver ausente na fonte principal, aproveita a BrasilAPI.
    if not safe_str(fields.get("natureza_juridica_descricao")) and api_nat_desc:
        fields["natureza_juridica_descricao"] = api_nat_desc

    return fields


# ------------------------
# Incremental + output columns
# ------------------------
OUTPUT_COLUMNS = [
    "nome_empresarial",
    "nome_fantasia",
    "cnae_principal_codigo",
    "cnae_principal_descricao",
    "natureza_juridica_codigo",
    "natureza_juridica_descricao",
    "municipio",
    "uf",
    "opencnpj_status",
    "opencnpj_erro",
]


def ensure_output_columns(df: pd.DataFrame) -> pd.DataFrame:
    for c in OUTPUT_COLUMNS:
        if c not in df.columns:
            df[c] = ""
    return df


def row_already_filled(row: pd.Series) -> bool:
    """
    Incremental seguro:
    só pula se opencnpj_status == OK
    """
    status = safe_str(row.get("opencnpj_status")).upper()
    return status == "OK"


# ------------------------
# Main routine
# ------------------------
def enrich_excel_incremental(
    input_path: Path,
    output_path: Path,
    log_csv_path: Path,
    sheet_name: str,
    cnpj_column: str,
    sleep_between: float = 0.05,
    force: bool = False,
    only_missing: bool = True,
):
    df = pd.read_excel(input_path, sheet_name=sheet_name, dtype=str)
    if cnpj_column not in df.columns:
        raise ValueError(f"Coluna '{cnpj_column}' não encontrada. Colunas: {list(df.columns)}")

    df = ensure_output_columns(df)

    cache_dir = Path(".cache_opencnpj")
    cnae_map = load_cnae_map(cache_dir)

    # Caches em memória para reduzir chamadas suplementares à BrasilAPI.
    # O cache de CNAE começa com o que eventualmente foi carregado do IBGE.
    cnae_desc_cache = dict(cnae_map)
    natureza_code_cache = {}

    session = requests.Session()
    session.headers.update({"Accept": "application/json", "User-Agent": "cnpj-enricher/2.0"})

    logs = []
    total = len(df)
    consulted = 0
    skipped = 0

    for i, row in df.iterrows():
        raw_cnpj = row.get(cnpj_column, "")
        cnpj = normalize_cnpj(raw_cnpj)

        # incremental: se a linha já está OK, não reconsulta a OpenCNPJ.
        # Porém, se a descrição do CNAE ou o código da natureza jurídica estiverem
        # ausentes, tenta completar somente esses campos pela BrasilAPI.
        if (not force) and only_missing and row_already_filled(row):
            existing_fields = {
                "nome_empresarial": safe_str(row.get("nome_empresarial")),
                "nome_fantasia": safe_str(row.get("nome_fantasia")),
                "cnae_principal_codigo": safe_str(row.get("cnae_principal_codigo")),
                "cnae_principal_descricao": safe_str(row.get("cnae_principal_descricao")),
                "natureza_juridica_codigo": safe_str(row.get("natureza_juridica_codigo")),
                "natureza_juridica_descricao": safe_str(row.get("natureza_juridica_descricao")),
                "municipio": safe_str(row.get("municipio")),
                "uf": safe_str(row.get("uf")),
            }

            needs_supplement = (
                bool(existing_fields["cnae_principal_codigo"])
                and not existing_fields["cnae_principal_descricao"]
            ) or (
                bool(existing_fields["natureza_juridica_descricao"])
                and not existing_fields["natureza_juridica_codigo"]
            )

            if needs_supplement and cnpj:
                before_cnae = existing_fields["cnae_principal_descricao"]
                before_nat = existing_fields["natureza_juridica_codigo"]

                existing_fields = supplement_fields_from_brasilapi(
                    cnpj=cnpj,
                    fields=existing_fields,
                    session=session,
                    cnae_desc_cache=cnae_desc_cache,
                    natureza_code_cache=natureza_code_cache,
                )

                for k, v in existing_fields.items():
                    if v:
                        df.at[i, k] = v

                completed = (
                    (not before_cnae and bool(existing_fields["cnae_principal_descricao"]))
                    or (not before_nat and bool(existing_fields["natureza_juridica_codigo"]))
                )

                logs.append({
                    "fonte": "brasilapi_suplementar" if completed else "",
                    "url_consultada": BRASILAPI_URL.format(cnpj=cnpj) if completed else "",
                    "timestamp": now_iso_local(),
                    "row_index": int(i),
                    "cnpj_original": safe_str(raw_cnpj),
                    "cnpj_normalizado": cnpj,
                    "acao": "COMPLEMENTO" if completed else "SKIP",
                    "motivo": "campos complementares preenchidos sem reconsultar OpenCNPJ" if completed else "já preenchido; complemento indisponível",
                    "http_status": "",
                    "opencnpj_status": safe_str(row.get("opencnpj_status")),
                    "duracao_ms": "",
                    "erro": "",
                })
            else:
                logs.append({
                    "fonte": "",
                    "url_consultada": "",
                    "timestamp": now_iso_local(),
                    "row_index": int(i),
                    "cnpj_original": safe_str(raw_cnpj),
                    "cnpj_normalizado": cnpj,
                    "acao": "SKIP",
                    "motivo": "já preenchido (incremental)",
                    "http_status": "",
                    "opencnpj_status": safe_str(row.get("opencnpj_status")),
                    "duracao_ms": "",
                    "erro": "",
                })

            skipped += 1
            continue

        # invalid/empty CNPJ
        if not cnpj:
            df.at[i, "opencnpj_status"] = "CNPJ inválido/ausente"
            df.at[i, "opencnpj_erro"] = ""
            logs.append({
                "fonte": "",
                "url_consultada": "",
                "timestamp": now_iso_local(),
                "row_index": int(i),
                "cnpj_original": safe_str(raw_cnpj),
                "cnpj_normalizado": "",
                "acao": "ERRO",
                "motivo": "CNPJ inválido/ausente",
                "http_status": "",
                "opencnpj_status": "CNPJ inválido/ausente",
                "duracao_ms": "",
                "erro": "",
            })
            continue

        # consult with fallback
        t0 = time.perf_counter()
        provider, resp = fetch_cnpj_with_fallback(cnpj, session=session)
        dt_ms = int((time.perf_counter() - t0) * 1000)

        url_used = OPENCNPJ_URL.format(cnpj=cnpj) if provider == "opencnpj" else BRASILAPI_URL.format(cnpj=cnpj)
        consulted += 1

        if isinstance(resp, requests.Response):
            http_status = resp.status_code

            if resp.status_code == 200:
                data = resp.json()

                if provider == "opencnpj":
                    fields = extract_fields_opencnpj(data, cnae_desc_cache)
                    fields = supplement_fields_from_brasilapi(
                        cnpj=cnpj,
                        fields=fields,
                        session=session,
                        cnae_desc_cache=cnae_desc_cache,
                        natureza_code_cache=natureza_code_cache,
                    )
                else:
                    fields = extract_fields_brasilapi(data)

                    # Alimenta caches com os dados que já vieram da BrasilAPI.
                    _cnae_code = safe_str(fields.get("cnae_principal_codigo"))
                    _cnae_desc = safe_str(fields.get("cnae_principal_descricao"))
                    _nat_code = safe_str(fields.get("natureza_juridica_codigo"))
                    _nat_desc = safe_str(fields.get("natureza_juridica_descricao"))

                    if _cnae_code and _cnae_desc:
                        cnae_desc_cache[_cnae_code] = _cnae_desc
                    if _nat_code and _nat_desc:
                        natureza_code_cache[_nat_desc] = _nat_code

                for k, v in fields.items():
                    df.at[i, k] = v

                df.at[i, "opencnpj_status"] = "OK"
                df.at[i, "opencnpj_erro"] = ""

                logs.append({
                    "fonte": provider,
                    "url_consultada": url_used,
                    "timestamp": now_iso_local(),
                    "row_index": int(i),
                    "cnpj_original": safe_str(raw_cnpj),
                    "cnpj_normalizado": cnpj,
                    "acao": "CONSULTA",
                    "motivo": "OK",
                    "http_status": http_status,
                    "opencnpj_status": "OK",
                    "duracao_ms": dt_ms,
                    "erro": "",
                })

            elif resp.status_code == 404:
                df.at[i, "opencnpj_status"] = "Não encontrado (404)"
                df.at[i, "opencnpj_erro"] = ""

                logs.append({
                    "fonte": provider,
                    "url_consultada": url_used,
                    "timestamp": now_iso_local(),
                    "row_index": int(i),
                    "cnpj_original": safe_str(raw_cnpj),
                    "cnpj_normalizado": cnpj,
                    "acao": "CONSULTA",
                    "motivo": "Não encontrado (404)",
                    "http_status": http_status,
                    "opencnpj_status": "Não encontrado (404)",
                    "duracao_ms": dt_ms,
                    "erro": "",
                })

            else:
                msg = safe_str(resp.text)[:500]
                df.at[i, "opencnpj_status"] = f"Erro HTTP {resp.status_code}"
                df.at[i, "opencnpj_erro"] = msg

                logs.append({
                    "fonte": provider,
                    "url_consultada": url_used,
                    "timestamp": now_iso_local(),
                    "row_index": int(i),
                    "cnpj_original": safe_str(raw_cnpj),
                    "cnpj_normalizado": cnpj,
                    "acao": "CONSULTA",
                    "motivo": f"Erro HTTP {resp.status_code}",
                    "http_status": http_status,
                    "opencnpj_status": f"Erro HTTP {resp.status_code}",
                    "duracao_ms": dt_ms,
                    "erro": msg,
                })

        else:
            # Exception case
            err = safe_str(resp)
            df.at[i, "opencnpj_status"] = "Erro de rede"
            df.at[i, "opencnpj_erro"] = err[:500]

            logs.append({
                "fonte": provider,
                "url_consultada": url_used,
                "timestamp": now_iso_local(),
                "row_index": int(i),
                "cnpj_original": safe_str(raw_cnpj),
                "cnpj_normalizado": cnpj,
                "acao": "CONSULTA",
                "motivo": "Erro de rede",
                "http_status": "",
                "opencnpj_status": "Erro de rede",
                "duracao_ms": dt_ms,
                "erro": err[:500],
            })

        time.sleep(sleep_between)

        if (consulted % 50 == 0) or (i + 1 == total):
            print(f"Linhas: {i+1}/{total} | Consultas: {consulted} | Puladas: {skipped}")

    # Save Excel (copy)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)

    # Save log CSV
    log_df = pd.DataFrame(logs)
    log_df.to_csv(log_csv_path, index=False, encoding="utf-8-sig")

    print("\n=== Concluído ===")
    print(f"Entrada: {input_path.resolve()}")
    print(f"Saída:   {output_path.resolve()}")
    print(f"Log:     {log_csv_path.resolve()}")
    print(f"Total linhas: {total} | Consultas feitas: {consulted} | Puladas: {skipped}")


# ------------------------
# CLI
# ------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Preenche planilha Excel com dados por CNPJ (OpenCNPJ com fallback BrasilAPI), incremental + log."
    )
    parser.add_argument("--input", required=True, help="Caminho do Excel de entrada (xlsx).")
    parser.add_argument(
        "--output",
        help="Caminho do Excel de saída (opcional). Sempre será um arquivo diferente do input."
    )
    parser.add_argument(
        "--log",
        help="Caminho do CSV de log (opcional). Se omitido, cria ao lado do output."
    )
    parser.add_argument("--sheet", default="Contratante", help="Nome da aba. Padrão: Contratante")
    parser.add_argument(
        "--cnpj-col",
        default="CNPJ-Id-Contratacao",
        help="Nome da coluna do CNPJ. Padrão: CNPJ-Id-Contratacao"
    )
    parser.add_argument("--sleep", type=float, default=0.05, help="Pausa entre requisições (segundos). Padrão: 0.05")
    parser.add_argument("--force", action="store_true", help="Força reconsulta mesmo se já estiver OK (desliga incremental).")
    args = parser.parse_args()

    input_path = Path(args.input)

    # output sempre cópia
    if args.output:
        output_path = Path(args.output)
    else:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = input_path.with_name(f"{input_path.stem}_enriquecido_{timestamp}{input_path.suffix}")

    if output_path.resolve() == input_path.resolve():
        raise RuntimeError("Arquivo de saída não pode ser o mesmo que o de entrada.")

    if args.log:
        log_path = Path(args.log)
    else:
        log_path = output_path.with_suffix("")
        log_path = Path(str(log_path) + "_log.csv")

    enrich_excel_incremental(
        input_path=input_path,
        output_path=output_path,
        log_csv_path=log_path,
        sheet_name=args.sheet,
        cnpj_column=args.cnpj_col,
        sleep_between=args.sleep,
        force=args.force,
        only_missing=True,
    )


if __name__ == "__main__":
    main()