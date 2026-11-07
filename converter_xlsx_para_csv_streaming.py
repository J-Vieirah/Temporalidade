# -*- coding: utf-8 -*-
"""
Conversor XLSX -> CSV para bases grandes.
Uso no Windows, no Prompt/PowerShell:

python converter_xlsx_para_csv_streaming.py "C:\\Users\\jviei\\Downloads\\PNCP.Contratacoes.homolocadas.U.M_conc.pregao_2022.2025.xlsx" "C:\\Users\\jviei\\Downloads\\PNCP.Contratacoes.homolocadas.U.M_conc.pregao_2022.2025.csv"

O script usa apenas bibliotecas padrão do Python.
Ele lê o XLSX em modo streaming e evita carregar a planilha inteira na memória.
"""

import csv
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def coluna_para_indice(ref):
    letras = re.sub(r"[^A-Z]", "", ref.upper())
    n = 0
    for ch in letras:
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n - 1


def ler_shared_strings(zf):
    try:
        with zf.open("xl/sharedStrings.xml") as f:
            root = ET.parse(f).getroot()
    except KeyError:
        return []

    valores = []
    for si in root.findall(NS + "si"):
        partes = []
        for t in si.iter(NS + "t"):
            partes.append(t.text or "")
        valores.append("".join(partes))
    return valores


def valor_celula(celula, shared_strings):
    tipo = celula.attrib.get("t")

    if tipo == "inlineStr":
        partes = []
        for t in celula.iter(NS + "t"):
            partes.append(t.text or "")
        return "".join(partes)

    v = celula.find(NS + "v")
    if v is None or v.text is None:
        return ""

    texto = v.text
    if tipo == "s":
        try:
            return shared_strings[int(texto)]
        except Exception:
            return texto

    return texto


def converter_xlsx_para_csv(xlsx_path, csv_path, sheet_xml="xl/worksheets/sheet1.xml"):
    if not os.path.exists(xlsx_path):
        raise FileNotFoundError(f"Arquivo XLSX não encontrado: {xlsx_path}")

    os.makedirs(os.path.dirname(os.path.abspath(csv_path)), exist_ok=True)

    with zipfile.ZipFile(xlsx_path) as zf:
        print("Lendo sharedStrings.xml...")
        shared_strings = ler_shared_strings(zf)
        print(f"Shared strings carregadas: {len(shared_strings):,}".replace(",", "."))

        print(f"Convertendo {sheet_xml} para CSV...")
        with zf.open(sheet_xml) as sheet, open(csv_path, "w", newline="", encoding="utf-8-sig") as out:
            writer = csv.writer(out, delimiter=",", quoting=csv.QUOTE_MINIMAL)
            max_cols = None
            linhas = 0

            for event, elem in ET.iterparse(sheet, events=("end",)):
                if elem.tag != NS + "row":
                    continue

                celulas = elem.findall(NS + "c")

                if max_cols is None:
                    max_idx = 0
                    for c in celulas:
                        ref = c.attrib.get("r", "")
                        if ref:
                            max_idx = max(max_idx, coluna_para_indice(ref))
                    max_cols = max_idx + 1

                linha = [""] * max_cols
                for c in celulas:
                    ref = c.attrib.get("r", "")
                    if not ref:
                        continue
                    idx = coluna_para_indice(ref)
                    if idx >= len(linha):
                        linha.extend([""] * (idx + 1 - len(linha)))
                        max_cols = len(linha)
                    linha[idx] = valor_celula(c, shared_strings)

                writer.writerow(linha)
                linhas += 1

                if linhas % 50000 == 0:
                    print(f"Linhas convertidas: {linhas:,}".replace(",", "."))

                elem.clear()

    print("Conversão concluída.")
    print(f"Linhas gravadas: {linhas:,}".replace(",", "."))
    print(f"CSV gerado em: {csv_path}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python converter_xlsx_para_csv_streaming.py <entrada.xlsx> [saida.csv]")
        sys.exit(1)

    entrada = sys.argv[1]
    if len(sys.argv) >= 3:
        saida = sys.argv[2]
    else:
        raiz, _ = os.path.splitext(entrada)
        saida = raiz + ".csv"

    converter_xlsx_para_csv(entrada, saida)
