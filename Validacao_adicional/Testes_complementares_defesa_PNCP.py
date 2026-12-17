# -*- coding: utf-8 -*-
"""Testes complementares para dissertação PNCP (18/10/2026).
Não modifica a base nem o script principal.
Saídas: resumo.txt, resultados.json e coeficientes_*.csv.
Requisitos: numpy, pandas, scipy, matplotlib, openpyxl.
Uso: python Testes_complementares_defesa_PNCP.py "base_corrigida.xlsx" --saida "Testes_complementares"
"""
import argparse, importlib.util, json, sys
from pathlib import Path
import numpy as np
import pandas as pd
from scipy import stats

def carregar_principal():
    pasta = Path(__file__).resolve().parent
    arquivos = [pasta/"Validacao_final_modelo_defesa_PNCP.py",
                pasta/"Validacao_final_modelo_defesa_PNCP(1).py"]
    arq = next((p for p in arquivos if p.exists()), None)
    if arq is None:
        raise FileNotFoundError("Coloque o script principal na mesma pasta (com ou sem '(1)').")
    spec = importlib.util.spec_from_file_location("principal_pncp", str(arq))
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod

def amostra_municipal(mod, base):
    campos = ["temporalidade_modelo", "ano_modelo", "pregao_modelo", mod.MUNICIPIO,
              "i_gem_inct_modelo", "i_gm_cfa_modelo", "populacao_modelo",
              "pib_per_capta_log", "idh_modelo", "regiao_modelo"]
    d = base.loc[base["municipio_dummy"].eq(1) & base[campos].notna().all(axis=1)].copy()
    for destino, origem in [("i_gem_inct_z","i_gem_inct_modelo"),
                            ("i_gm_cfa_z","i_gm_cfa_modelo"),
                            ("pib_per_capta_log_z","pib_per_capta_log"),
                            ("idh_z","idh_modelo")]:
        d[destino] = mod.zscore(d[origem])
    return d

def teste_wald_interacoes(mod, d):
    fit = mod.ajustar(d, "temporalidade_modelo", mod.F_INTERACAO,
                      cluster=mod.MUNICIPIO, nome="Pregao x porte")
    ids = [i for i,t in enumerate(fit.termos)
           if t.startswith("pregao_modelo:populacao_modelo")]
    if len(ids) != 6:
        raise ValueError(f"Esperadas 6 interações, encontradas {len(ids)}. Termos: {fit.termos}")
    beta = fit.coef[ids]
    vcov = fit.vcov[np.ix_(ids,ids)]
    chi2 = float(beta @ np.linalg.solve(vcov,beta))
    gl = len(ids)
    p = float(stats.chi2.sf(chi2,gl))
    f = chi2/gl
    p_f = float(stats.f.sf(f,gl,fit.n_cluster-1))
    return {"n":fit.n, "municipios":fit.n_cluster,"termos":[fit.termos[i] for i in ids],
            "wald_chi2":chi2, "gl":gl, "p_chi2":p, "F_aproximado":f,
            "p_F_aproximado":p_f, "gl_denominador":fit.n_cluster-1},fit.tabela()

def calcular_economicidade_alternativa(mod, base):
    # Independentemente da regra original para th>te; continua exigindo te>0 e th>=0.
    te = mod.converter_numero(base["total_estimado"])
    th = mod.converter_numero(base["total_homologado"])
    ok = te.gt(0) & th.ge(0) & te.notna() & th.notna()
    raw = np.where(ok,100*(te-th)/te.where(te.ne(0)),np.nan)
    return np.asarray(raw,dtype=float), np.asarray(ok,dtype=bool), np.asarray(th.eq(0)&ok,dtype=bool)

def teste_economicidade(mod, base, d):
    raw, ok, zero = calcular_economicidade_alternativa(mod,base)
    # Preserva o índice original; o índice da base preparada é mantido na amostra municipal.
    d = d.copy()
    d["econ_alt"] = raw[d.index.to_numpy()]
    d["econ_alt_sem_zero"] = np.where(zero[d.index.to_numpy()],np.nan,d["econ_alt"])
    # Winsorização global em 1% entre observações monetariamente válidas,
    # com limites recalculados para a nova definição; não é idêntica ao original.
    raw_w = mod.winsorizar(raw,0.01)
    d["econ_alt_winsor_global"] = raw_w[d.index.to_numpy()]
    modelos = {
      "principal_original_winsor": ("economicidade_winsor_1",d),
      "alternativa_com_negativos": ("econ_alt",d),
      "alternativa_sem_zeros": ("econ_alt_sem_zero",d),
      "alternativa_winsor_global": ("econ_alt_winsor_global",d),
    }
    resumo, tabs = {},{}
    for nome,(dep,df) in modelos.items():
        f = mod.ajustar(df,dep,mod.F_CONTROLES,cluster=mod.MUNICIPIO,nome=nome)
        row = f.linha("pregao_modelo")
        resumo[nome]={"n":int(f.n),"clusters":int(f.n_cluster),
                     "coef_pregao":float(row["estimativa"]),
                     "ep_cluster":float(row["erro_padrao"]),
                     "p_valor":float(row["p_valor"])}
        tabs[nome]=f.tabela()
    resumo["quantidades_monetarias_gerais"]={
      "validas_permitindo_negativos":int(ok.sum()),
      "homologacao_zero_valida":int(zero.sum()),
      "homologado_acima_estimado":int(np.sum(np.isfinite(raw)&(raw<0))),
      "economicidade_original_valida":int(base["economicidade_modelo"].notna().sum())}
    return resumo,tabs

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("base",type=Path)
    ap.add_argument("--saida",type=Path,default=Path("Testes_complementares_PNCP"))
    args=ap.parse_args()
    if not args.base.exists(): ap.error("Arquivo da base não encontrado.")
    args.saida.mkdir(parents=True,exist_ok=True)
    mod=carregar_principal()
    bruto=mod.ler_base(str(args.base),str(args.saida))
    base,_,_=mod.preparar_base(bruto)
    del bruto
    mun=amostra_municipal(mod,base)
    if (len(mun), mun[mod.MUNICIPIO].nunique()) != (330090,4885):
        raise ValueError("A amostra não corresponde à base final de 08/10/2026; não prosseguir.")
    wald, tw=teste_wald_interacoes(mod,mun)
    tw.to_csv(args.saida/"coeficientes_interacoes.csv",sep=";",decimal=",",index=False,encoding="utf-8-sig")
    econ, tabs=teste_economicidade(mod,base,mun)
    for nome,tab in tabs.items():
        tab.to_csv(args.saida/f"coeficientes_{nome}.csv",sep=";",decimal=",",index=False,encoding="utf-8-sig")
    resultados={"teste_conjunto_interacoes":wald,"sensibilidade_economicidade":econ,
        "limitacao_filtro_10_dias":"Não pode ser testado com a base final que já excluiu observações inferiores a dez dias. Necessária base pré-filtro.",
        "aviso":"Resultados observacionais; testes não demonstram relações causais."}
    (args.saida/"resultados.json").write_text(json.dumps(resultados,ensure_ascii=False,indent=2),encoding="utf-8")
    linhas=["TESTES COMPLEMENTARES PARA DEFESA — PNCP",
            f"Amostra municipal: {len(mun):,}; municípios: {mun[mod.MUNICIPIO].nunique():,}",
            f"Wald interações Pregão × Porte: chi2({wald['gl']})={wald['wald_chi2']:.5f}; p={wald['p_chi2']:.6g}",
            f"F aproximado: {wald['F_aproximado']:.5f}; p={wald['p_F_aproximado']:.6g}","",
            "ECONOMICIDADE — coeficiente Pregão (pontos percentuais):"]
    for nome,dados in econ.items():
        if nome=="quantidades_monetarias_gerais":continue
        linhas.append(f"{nome}: n={dados['n']}, b={dados['coef_pregao']:.5f}, EP={dados['ep_cluster']:.5f}, p={dados['p_valor']:.6g}")
    linhas += ["","ATENÇÃO: diferentes definições da variável dependente alteram a população e os limites de winsorização.",
              "Não interpretar diferenças entre modelos como efeito causal.",
              "Filtro <10 dias: necessária a base anterior ao filtro para análise honesta."]
    texto="\n".join(linhas)+"\n"
    (args.saida/"resumo.txt").write_text(texto,encoding="utf-8")
    print(texto)

if __name__=="__main__":
    main()
