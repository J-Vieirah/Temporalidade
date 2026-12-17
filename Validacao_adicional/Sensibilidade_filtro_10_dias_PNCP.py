# -*- coding: utf-8 -*-
"""Sensibilidade do filtro temporalidade >=10; preserva arquivos de origem.
Uso: python Sensibilidade_filtro_10_dias_PNCP.py BASE_PRE_FILTRO.xlsx --saida RESULTADOS
Coloque o script principal Validacao_final_modelo_defesa_PNCP.py na mesma pasta.
"""
import argparse, importlib.util, json, sys
from pathlib import Path
import numpy as np
import pandas as pd

def load_core():
    src=Path(__file__).parent/"Validacao_final_modelo_defesa_PNCP.py"
    if not src.exists():
        raise FileNotFoundError(f"Renomeie/copie o script principal para {src.name}, na mesma pasta.")
    spec=importlib.util.spec_from_file_location("pncp_core_filter",src)
    mod=importlib.util.module_from_spec(spec)
    sys.modules[spec.name]=mod
    spec.loader.exec_module(mod)
    return mod

def fit(mod,frame,dep,formula,cluster,name):
    m=mod.ajustar(frame,dep,formula,cluster=cluster,nome=name)
    x=m.tabela()
    x.insert(0,"modelo",name)
    return m,x

def main():
    ap=argparse.ArgumentParser()
    ap.add_argument("base",type=Path)
    ap.add_argument("--saida",type=Path,default=Path("resultados_filtro_10"))
    args=ap.parse_args()
    args.saida.mkdir(parents=True,exist_ok=True)
    mod=load_core()
    raw=mod.ler_base(str(args.base),str(args.saida))
    b,_,_=mod.preparar_base(raw)
    del raw
    y=b["temporalidade_modelo"]
    if (y<10).sum()==0:
        raise ValueError("Base não contém licitações com menos de 10 dias; arquivo pré-filtro necessário.")
    # Repetir exatamente as demais restrições e usar mesmas especificações.
    b=b.loc[y.notna() & (y>=0)].copy()
    b["amostra"] = np.where(b["temporalidade_modelo"]<10,"0_a_9_dias","10_dias_ou_mais")
    resumo=b.groupby(["amostra","municipio_dummy","pregao_modelo"],dropna=False,observed=True).size().reset_index(name="n")
    resumo.to_csv(args.saida/"contagens_por_ente_modalidade.csv",index=False,sep=";",encoding="utf-8-sig")
    fits=[]; infos=[]
    for label,d in [("sem_filtro",b),("com_filtro_10",b.loc[b["temporalidade_modelo"]>=10].copy())]:
        # Modelo geral: cluster_geral, mesma especificação da dissertação.
        dgen=d.loc[d["cluster_geral"].notna()].copy()
        for target,formula,cluster,frame in [
            ("geral",mod.F_GERAL,"cluster_geral",dgen),
            ("municipal_basico",mod.F_MUN,mod.MUNICIPIO,d.loc[d["municipio_dummy"].eq(1) & d[mod.MUNICIPIO].notna()].copy())
        ]:
            nm=f"{label}_{target}"
            model,t=fit(mod,frame,"temporalidade_modelo",formula,cluster,nm)
            fits.append(t)
            infos.append({"modelo":nm,"n":model.n,"clusters":model.n_cluster,"r2":model.r2})
        # Modelo ampliado: z-scores recalculados em cada amostra de controles completos
        mun=d.loc[d["municipio_dummy"].eq(1) & d[mod.MUNICIPIO].notna()].copy()
        control_cols=["i_gem_inct_modelo","i_gm_cfa_modelo","populacao_modelo",
                      "pib_per_capta_log","idh_modelo","regiao_modelo",
                      "ano_modelo","pregao_modelo","temporalidade_modelo"]
        mun=mun.loc[mun[control_cols].notna().all(axis=1)].copy()
        for dest,src in [("i_gem_inct_z","i_gem_inct_modelo"),("i_gm_cfa_z","i_gm_cfa_modelo"),
                         ("pib_per_capta_log_z","pib_per_capta_log"),("idh_z","idh_modelo")]:
            mun[dest]=mod.zscore(mun[src])
        nm=f"{label}_municipal_ampliado"
        fm,t=fit(mod,mun,"temporalidade_modelo",mod.F_CONTROLES,mod.MUNICIPIO,nm)
        fits.append(t)
        infos.append({"modelo":nm,"n":fm.n,"clusters":fm.n_cluster,"r2":fm.r2})
    coef=pd.concat(fits,ignore_index=True)
    coef.to_csv(args.saida/"coeficientes_comparados.csv",sep=";",decimal=",",index=False,encoding="utf-8-sig")
    pd.DataFrame(infos).to_csv(args.saida/"modelos_contagens.csv",sep=";",index=False,encoding="utf-8-sig")
    names=["municipio_dummy","pregao_modelo"]
    lines=["SENSIBILIDADE AO FILTRO DE DEZ DIAS — resultados associativos",
           f"Base pré-filtro: {args.base}",f"Linhas com temporalidade de 0 a 9: {int((b.temporalidade_modelo<10).sum())}",
           f"Linhas com temporalidade >= 10: {int((b.temporalidade_modelo>=10).sum())}",""]
    for name in coef.modelo.unique():
        lines.append(name)
        d=coef[(coef.modelo==name)&coef.termo.isin(names)]
        for _,r in d.iterrows():
            lines.append(f"  {r.termo}: beta={r.estimativa:.6f}; EP cluster={r.erro_padrao:.6f}; p={r.p_valor:.6g}")
    lines.append("ATENÇÃO: não interprete diferenças entre amostras como efeitos causais do filtro.")
    (args.saida/"resumo_filtro_10_dias.txt").write_text("\n".join(lines),encoding="utf-8")
    print("\n".join(lines))

if __name__=="__main__":
    main()
