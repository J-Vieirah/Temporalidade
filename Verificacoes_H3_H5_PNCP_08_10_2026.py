# -*- coding: utf-8 -*-
"""Verificações complementares H3 e antiga H5 — dissertação PNCP.

REQUISITOS:
  - Salve este arquivo NA MESMA PASTA que Validacao_final_modelo_defesa_PNCP.py.
  - python -m pip install numpy pandas scipy matplotlib openpyxl

EXECUÇÃO (PowerShell / CMD):
  python Verificacoes_H3_H5_PNCP_08_10_2026.py "C:\\caminho\\base_corrigida.xlsx"
  python Verificacoes_H3_H5_PNCP_08_10_2026.py "C:\\caminho\\base_corrigida.xlsx" --saida "C:\\caminho\\resultados_h3_h5"

A execução não altera a base nem o script original.
"""
import argparse
import importlib.util
import json
from pathlib import Path
from datetime import datetime
import numpy as np
from scipy import stats
import pandas as pd

NOME_PRINCIPAL = 'Validacao_final_modelo_defesa_PNCP.py'


def carregar_principal():
    arq = Path(__file__).resolve().parent / NOME_PRINCIPAL
    if not arq.exists():
        raise FileNotFoundError(f'Coloque {NOME_PRINCIPAL} na mesma pasta deste script: {arq.parent}')
    spec = importlib.util.spec_from_file_location('pncp_original_2026', arq)
    mod = importlib.util.module_from_spec(spec)
    import sys
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod


def simples(v):
    if isinstance(v, (np.integer,)): return int(v)
    if isinstance(v, (np.floating,)): return float(v)
    if isinstance(v, (np.bool_,)): return bool(v)
    if isinstance(v, (Path,)): return str(v)
    raise TypeError(type(v).__name__)


def executar(arquivo, saida):
    mod = carregar_principal()
    saida.mkdir(parents=True, exist_ok=True)
    print('Lendo base corrigida (o Excel grande pode levar alguns minutos)...', flush=True)
    bruto = mod.ler_base(str(arquivo), str(saida))
    base, _, _ = mod.preparar_base(bruto)

    # Reproduz rigorosamente a amostra BMC do script principal e seus z-scores.
    mun = base['municipio_dummy'].eq(1)
    basico = (base['temporalidade_modelo'].notna() & base['ano_modelo'].notna() &
              base['pregao_modelo'].notna() & base[mod.MUNICIPIO].notna())
    amostra = base.loc[mun & basico & base['i_gem_inct_modelo'].notna() &
                       base['i_gm_cfa_modelo'].notna() & base['populacao_modelo'].notna() &
                       base['pib_per_capta_log'].notna() & base['idh_modelo'].notna() &
                       base['regiao_modelo'].notna()].copy()
    for destino, origem in [('i_gem_inct_z','i_gem_inct_modelo'),
                             ('i_gm_cfa_z','i_gm_cfa_modelo'),
                             ('pib_per_capta_log_z','pib_per_capta_log'),
                             ('idh_z','idh_modelo')]:
        amostra[destino] = mod.zscore(amostra[origem])
    campos = ['temporalidade_modelo', mod.MUNICIPIO, 'ano_modelo','pregao_modelo',
              'regiao_modelo', 'populacao_modelo','i_gem_inct_z','i_gm_cfa_z',
              'pib_per_capta_log_z','idh_z']
    if amostra[campos].isna().any().any():
        raise ValueError('Valores ausentes nos controles da amostra BMC. Não prosseguir sem corrigir.')
    n, g = len(amostra), amostra[mod.MUNICIPIO].nunique()
    print(f'Amostra comum: {n:,} contratações, {g:,} municípios.', flush=True)
    if (n, g) != (330090, 4885):
        raise ValueError(f'A amostra não coincide com a base de defesa (330090 e 4885): {n}, {g}. Confirme versão do arquivo.')

    # H3: restrição conjunta em OLS com matriz de covariância clusterizada.
    print('H3: regressão municipal ampliada e Wald conjunto das regiões...', flush=True)
    ols = mod.ajustar(amostra, 'temporalidade_modelo', mod.F_CONTROLES,
                      cluster=mod.MUNICIPIO)
    pos_reg = [i for i, nome in enumerate(ols.termos) if nome.startswith('regiao_modelo')]
    if len(pos_reg) != 4:
        raise ValueError(f'Esperavam-se 4 dummies regionais, mas foram encontrados {len(pos_reg)}: {ols.termos}')
    b = np.asarray(ols.coef)[pos_reg]
    V = np.asarray(ols.vcov)[np.ix_(pos_reg,pos_reg)]
    chi2 = float(b @ np.linalg.solve(V,b))
    df = len(pos_reg)
    p_chi2 = float(stats.chi2.sf(chi2, df))
    # A matriz é clusterizada; teste conjunto F assintótico conservador com gl2 = G-1.
    F = chi2 / df
    p_F = float(stats.f.sf(F, df, ols.n_cluster - 1))
    h3 = {'n':int(ols.n),'clusters':int(ols.n_cluster),'restricoes':df,
          'estatistica_wald_chi2':chi2,'p_chi2_assintotico':p_chi2,
          'estatistica_F_wald':F,'gl_numerador':df,'gl_denominador_aproximado':int(ols.n_cluster-1),
          'p_F_aproximado':p_F,
          'hipotese_nula':'Coeficientes das quatro dummies regionais conjuntamente iguais a zero',
          'matriz_covar':'Cluster por código municipal, idêntico ao modelo municipal ampliado do script original'}
    ols.tabela().to_csv(saida/'H3_coeficientes_modelo_municipal.csv', index=False, sep=';', decimal=',', encoding='utf-8-sig')

    # H5: modelos aninhados e MESMA amostra, ambos ML (não REML).
    # Comparação correta isola APENAS os indicadores: controles e região iguais.
    print('H5: multinível reduzido e completo por máxima verossimilhança...', flush=True)
    completo = mod.F_CONTROLES
    reduzido = ('ano_modelo + pregao_modelo + regiao_modelo + populacao_modelo + '
               'pib_per_capta_log_z + idh_z')
    m0 = mod.multinivel(amostra,'temporalidade_modelo',reduzido,mod.MUNICIPIO,
                         'ML sem os dois indicadores (mesma amostra)')
    m1 = mod.multinivel(amostra,'temporalidade_modelo',completo,mod.MUNICIPIO,
                         'ML com i_GeM.INCT e i_GM.CFA (mesma amostra)')
    if not (m0.n == m1.n == n and m0.n_grupos == m1.n_grupos == g):
        raise ValueError('Amostras multinível distintas: comparação inválida!')
    # Teste LR válido para dois coeficientes fixos adicionais; hipóteses regulares.
    lr = max(0., 2*(m1.loglik - m0.loglik))
    gl_lr = m1.n_param - m0.n_param
    if gl_lr != 2: raise ValueError(f'Esperavam-se 2 parâmetros adicionais; foram {gl_lr}.')
    p_lr = float(stats.chi2.sf(lr, gl_lr))
    delta_var_abs = m0.var_grupo-m1.var_grupo
    delta_var_pct = 100*delta_var_abs/m0.var_grupo if m0.var_grupo>0 else float('nan')
    h5 = {'n':n,'municipios':g,'estimacao':'ML por máxima verossimilhança, intercepto aleatório municipal',
          'controles_iguais':'Ano, Pregão, Região (Sul ref.), faixas populacionais (1 ref.), PIBpc log(z), IDH(z)',
          'indicadores_adicionados':['i_gem_inct_z','i_gm_cfa_z'],
          'LR_chi2':float(lr),'LR_gl':int(gl_lr),'LR_p':p_lr,
          'reduzido':{'logLik':m0.loglik,'AIC':m0.aic,'BIC':m0.bic,'var_municipio':m0.var_grupo,
                      'var_residual':m0.var_residual,'ICC_ajustado':m0.icc_ajustado},
          'completo':{'logLik':m1.loglik,'AIC':m1.aic,'BIC':m1.bic,'var_municipio':m1.var_grupo,
                      'var_residual':m1.var_residual,'ICC_ajustado':m1.icc_ajustado},
          'diferenca_AIC_completo_menos_reduzido':m1.aic-m0.aic,
          'diferenca_BIC_completo_menos_reduzido':m1.bic-m0.bic,
          'reducao_var_municipio_absoluta':delta_var_abs,
          'reducao_var_municipio_percentual':delta_var_pct,
          'diferenca_ICC_ajustado_completo_menos_reduzido':m1.icc_ajustado-m0.icc_ajustado,
          'aviso':'LR testa contribuição conjunta dos coeficientes; variação da variância municipal é descritiva, não fração causal explicada pelos índices.'}
    m0.tabela().to_csv(saida/'H5_coeficientes_multinivel_sem_indices.csv', index=False, sep=';', decimal=',',encoding='utf-8-sig')
    m1.tabela().to_csv(saida/'H5_coeficientes_multinivel_com_indices.csv', index=False, sep=';', decimal=',',encoding='utf-8-sig')
    resultado={'arquivo':str(arquivo.resolve()),'executado_em':datetime.now().isoformat(timespec='seconds'),
               'amostra':{'observacoes':n,'municipios':g},'H3':h3,'H5':h5}
    with open(saida/'resultados_H3_H5.json','w',encoding='utf-8') as f:
        json.dump(resultado,f,ensure_ascii=False,indent=2,default=simples)
    linhas=[
        'VERIFICAÇÕES H3 E ANTIGA H5 — PNCP 08/10/2026',
        f'Base: {arquivo.resolve()}', f'Amostra: {n:,} contratações; {g:,} municípios', '',
        'H3 — TESTE CONJUNTO DE REGIÃO (OLS CLUSTERIZADO)',
        'H0: coeficientes de Centro-Oeste, Nordeste, Norte e Sudeste = 0, simultaneamente.',
        f'Wald Chi2({df}) = {chi2:.6f}; p assintótico = {p_chi2:.9g}',
        f'F Wald({df},{ols.n_cluster-1}) = {F:.6f}; p F aproximado = {p_F:.9g}',
        'Rejeição da H0 indica associação regional conjunta nesta especificação, mesmo que dummies isoladas não sejam significativas.',
        '', 'ANTIGA H5 — CONTRIBUIÇÃO INCREMENTAL DOS DOIS ÍNDICES (ML ANINHADO)',
        'Modelo reduzido: ano + pregão + região + faixa + PIBpc log(z) + IDH(z).',
        'Modelo completo: reduzido + i_GeM.INCT(z) + i_GM.CFA(z).',
        f'LR Chi2({gl_lr}) = {lr:.6f}; p = {p_lr:.9g}',
        f'AIC reduzido = {m0.aic:.4f}; AIC completo = {m1.aic:.4f}; delta = {m1.aic-m0.aic:.4f}',
        f'BIC reduzido = {m0.bic:.4f}; BIC completo = {m1.bic:.4f}; delta = {m1.bic-m0.bic:.4f}',
        f'Variância municipal reduzido = {m0.var_grupo:.6f}; completo = {m1.var_grupo:.6f}',
        f'Redução relativa da variância municipal = {delta_var_pct:.4f}%',
        f'ICC ajustado reduzido = {m0.icc_ajustado:.6f}; completo = {m1.icc_ajustado:.6f}',
        'Não interpretar variação da variância como porcentagem causalmente explicada pelos indicadores.',
        '', 'ATENÇÃO: H3 e H5 usam a MESMA amostra municipal, os MESMOS controles e a MESMA padronização do script principal.',
        'Os modelos multinível comparados são ambos ML (e não REML).',
        'A interpretação depende dos pressupostos do modelo de intercepto aleatório.',
    ]
    (saida/'RELATORIO_H3_H5.txt').write_text('\n'.join(linhas)+'\n',encoding='utf-8-sig')
    print('\n'.join(linhas[-20:]),flush=True)
    print(f'\nArquivos salvos em: {saida.resolve()}',flush=True)


def main():
    parser=argparse.ArgumentParser(description='Wald regional conjunto e teste incremental dos indicadores institucionais')
    parser.add_argument('base',type=Path,help='XLSX ou CSV da base corrigida de 08/10/2026')
    parser.add_argument('--saida',type=Path,default=None,help='Pasta dos resultados')
    args=parser.parse_args()
    if not args.base.is_file(): parser.error(f'Arquivo da base inexistente: {args.base}')
    destino=args.saida or args.base.resolve().parent/'Verificacoes_H3_H5_08_10_2026'
    executar(args.base,destino)

if __name__=='__main__': main()
