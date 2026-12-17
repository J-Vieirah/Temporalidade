# -*- coding: utf-8 -*-
"""Teste de Wald conjunto das regiões nas três escalas da temporalidade — dissertação PNCP.

Complementa Verificacoes_H3_H5_PNCP_08_10_2026.py. Usa exatamente a mesma amostra
municipal (330.090 contratações; 4.885 municípios), os mesmos controles (F_CONTROLES),
a mesma padronização e o mesmo erro-padrão clusterizado por município do script principal.
Estima o modelo municipal ampliado em três escalas e testa H0: coeficientes de
Centro-Oeste, Nordeste, Norte e Sudeste conjuntamente iguais a zero.

  - temporalidade_modelo   (dias)          -> deve reproduzir Wald = 4,2259; p = 0,3763
  - temporalidade_log      (ln(1 + dias))
  - temporalidade_winsor_1 (winsorizada a 1%)

REQUISITOS:
  - Salve este arquivo NA MESMA PASTA que Validacao_final_modelo_defesa_PNCP.py.
  - python -m pip install numpy pandas scipy matplotlib openpyxl

EXECUÇÃO (PowerShell / CMD):
  python Wald_regioes_escalas_PNCP.py "C:\\caminho\\base_corrigida.xlsx"
  python Wald_regioes_escalas_PNCP.py "C:\\caminho\\base_corrigida.xlsx" --saida "C:\\caminho\\resultados_wald"

A execução não altera a base nem os scripts originais.
"""
import argparse
import importlib.util
import json
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats

NOME_PRINCIPAL = 'Validacao_final_modelo_defesa_PNCP.py'

ESCALAS = [
    ('temporalidade_modelo', 'Dias'),
    ('temporalidade_log', 'ln(1 + Temporalidade)'),
    ('temporalidade_winsor_1', 'Winsorizada a 1%'),
]

# Valores já reportados no capítulo 4, usados como conferência automática.
CONFERENCIA = {
    'temporalidade_modelo': {'regiao_modeloSudeste': 4.484678828, 'wald': 4.225935},
    'temporalidade_log': {'regiao_modeloNorte': 0.108775, 'regiao_modeloSudeste': 0.106579},
    'temporalidade_winsor_1': {'regiao_modeloSudeste': 4.976364},
}


def carregar_principal():
    arq = Path(__file__).resolve().parent / NOME_PRINCIPAL
    if not arq.exists():
        raise FileNotFoundError(f'Coloque {NOME_PRINCIPAL} na mesma pasta deste script: {arq.parent}')
    spec = importlib.util.spec_from_file_location('pncp_original_2026', arq)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod


def montar_amostra(mod, base):
    """Reproduz a amostra BMC do script principal e seus z-scores (idêntico ao script H3/H5)."""
    mun = base['municipio_dummy'].eq(1)
    basico = (base['temporalidade_modelo'].notna() & base['ano_modelo'].notna() &
              base['pregao_modelo'].notna() & base[mod.MUNICIPIO].notna())
    amostra = base.loc[mun & basico & base['i_gem_inct_modelo'].notna() &
                       base['i_gm_cfa_modelo'].notna() & base['populacao_modelo'].notna() &
                       base['pib_per_capta_log'].notna() & base['idh_modelo'].notna() &
                       base['regiao_modelo'].notna()].copy()
    for destino, origem in [('i_gem_inct_z', 'i_gem_inct_modelo'),
                            ('i_gm_cfa_z', 'i_gm_cfa_modelo'),
                            ('pib_per_capta_log_z', 'pib_per_capta_log'),
                            ('idh_z', 'idh_modelo')]:
        amostra[destino] = mod.zscore(amostra[origem])
    campos = ['temporalidade_modelo', 'temporalidade_log', 'temporalidade_winsor_1', mod.MUNICIPIO,
              'ano_modelo', 'pregao_modelo', 'regiao_modelo', 'populacao_modelo',
              'i_gem_inct_z', 'i_gm_cfa_z', 'pib_per_capta_log_z', 'idh_z']
    if amostra[campos].isna().any().any():
        raise ValueError('Valores ausentes na amostra BMC. Não prosseguir sem corrigir.')
    n, g = len(amostra), amostra[mod.MUNICIPIO].nunique()
    if (n, g) != (330090, 4885):
        raise ValueError(f'A amostra não coincide com a base de defesa (330090 e 4885): {n}, {g}.')
    return amostra, n, g


def wald_regioes(ols):
    pos = [i for i, nome in enumerate(ols.termos) if nome.startswith('regiao_modelo')]
    if len(pos) != 4:
        raise ValueError(f'Esperavam-se 4 dummies regionais; encontradas {len(pos)}: {ols.termos}')
    b = np.asarray(ols.coef)[pos]
    V = np.asarray(ols.vcov)[np.ix_(pos, pos)]
    chi2 = float(b @ np.linalg.solve(V, b))
    gl = len(pos)
    F = chi2 / gl
    return {
        'termos': [ols.termos[i] for i in pos],
        'coeficientes': [float(x) for x in b],
        'erros_padrao': [float(np.sqrt(V[i, i])) for i in range(gl)],
        'wald_chi2': chi2, 'gl': gl, 'p_chi2': float(stats.chi2.sf(chi2, gl)),
        'F': F, 'gl_denominador': int(ols.n_cluster - 1),
        'p_F': float(stats.f.sf(F, gl, ols.n_cluster - 1)),
        'n': int(ols.n), 'clusters': int(ols.n_cluster),
    }


def conferir(dep, res):
    alvo = CONFERENCIA.get(dep, {})
    avisos = []
    for termo, valor in alvo.items():
        if termo == 'wald':
            obtido = res['wald_chi2']
        else:
            obtido = res['coeficientes'][res['termos'].index(termo)]
        if abs(obtido - valor) > 1e-3 * max(1.0, abs(valor)):
            avisos.append(f'ATENÇÃO: {termo} = {obtido:.6f}, esperado {valor:.6f}. Verifique a versão da base.')
    return avisos


def executar(arquivo, saida):
    mod = carregar_principal()
    saida.mkdir(parents=True, exist_ok=True)
    print('Lendo base corrigida (o Excel grande pode levar alguns minutos)...', flush=True)
    bruto = mod.ler_base(str(arquivo), str(saida))
    base, _, _ = mod.preparar_base(bruto)
    amostra, n, g = montar_amostra(mod, base)
    print(f'Amostra comum: {n:,} contratações, {g:,} municípios.', flush=True)

    resultados, linhas_csv = {}, []
    linhas = ['TESTE DE WALD CONJUNTO DAS REGIÕES NAS TRÊS ESCALAS — PNCP 08/10/2026',
              f'Base: {arquivo.resolve()}', f'Amostra: {n:,} contratações; {g:,} municípios',
              'Modelo: municipal ampliado (F_CONTROLES), OLS com erro-padrão clusterizado por município.',
              'H0: Centro-Oeste = Nordeste = Norte = Sudeste = 0 (Sul como referência).', '']
    for dep, rotulo in ESCALAS:
        print(f'Estimando escala: {rotulo}...', flush=True)
        ols = mod.ajustar(amostra, dep, mod.F_CONTROLES, cluster=mod.MUNICIPIO)
        res = wald_regioes(ols)
        avisos = conferir(dep, res)
        res['avisos'] = avisos
        resultados[dep] = res
        ols.tabela().to_csv(saida / f'Wald_coeficientes_{dep}.csv', index=False, sep=';',
                            decimal=',', encoding='utf-8-sig')
        linhas.append(f'[{rotulo}]')
        for t, c, e in zip(res['termos'], res['coeficientes'], res['erros_padrao']):
            linhas.append(f'  {t.replace("regiao_modelo", ""):<14} coef = {c:10.6f}   EP cluster = {e:9.6f}')
        linhas.append(f'  Wald Chi2({res["gl"]}) = {res["wald_chi2"]:.6f}; p = {res["p_chi2"]:.9g}')
        linhas.append(f'  F({res["gl"]},{res["gl_denominador"]}) = {res["F"]:.6f}; p = {res["p_F"]:.9g}')
        linhas.extend('  ' + a for a in avisos)
        linhas.append('')
        linhas_csv.append({'escala': rotulo, 'variavel_dependente': dep,
                           'wald_chi2': res['wald_chi2'], 'gl': res['gl'], 'p_chi2': res['p_chi2'],
                           'F': res['F'], 'gl_denominador': res['gl_denominador'], 'p_F': res['p_F'],
                           'observacoes': res['n'], 'clusters': res['clusters']})

    pd.DataFrame(linhas_csv).to_csv(saida / 'Wald_regioes_resumo.csv', index=False, sep=';',
                                    decimal=',', encoding='utf-8-sig')
    with open(saida / 'Wald_regioes_resultados.json', 'w', encoding='utf-8') as f:
        json.dump({'arquivo': str(arquivo.resolve()),
                   'executado_em': datetime.now().isoformat(timespec='seconds'),
                   'amostra': {'observacoes': n, 'municipios': g}, 'resultados': resultados},
                  f, ensure_ascii=False, indent=2)
    linhas += ['A estatística Wald usa a matriz de covariância clusterizada do próprio ajuste.',
               'Na escala logarítmica, os coeficientes indicam diferenças aproximadamente proporcionais:',
               '100 x [exp(b) - 1] por cento em relação ao Sul.']
    (saida / 'RELATORIO_WALD_REGIOES.txt').write_text('\n'.join(linhas) + '\n', encoding='utf-8-sig')
    print('\n'.join(linhas), flush=True)
    print(f'\nArquivos salvos em: {saida.resolve()}', flush=True)


def main():
    parser = argparse.ArgumentParser(description='Wald conjunto das regiões em dias, log e winsorizada')
    parser.add_argument('base', type=Path, help='XLSX ou CSV da base corrigida de 08/10/2026')
    parser.add_argument('--saida', type=Path, default=None, help='Pasta dos resultados')
    args = parser.parse_args()
    if not args.base.is_file():
        parser.error(f'Arquivo da base inexistente: {args.base}')
    destino = args.saida or args.base.resolve().parent / 'Wald_regioes_escalas_08_10_2026'
    executar(args.base, destino)


if __name__ == '__main__':
    main()
