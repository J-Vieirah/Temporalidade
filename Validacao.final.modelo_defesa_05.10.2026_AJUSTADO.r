############################################################
# PNCP - VALIDAÇÃO FINAL DO MODELO - VERSÃO DEFESA
# i_GeM.INCT substitui i_EGM; i_GM_CFA permanece
# Novos controles municipais: faixa populacional, PIB per capita e IDH
# Base com código municipal já inserido
# Objetivo:
# 1. Estatística descritiva completa
# 2. Tabelas por grupos
# 3. Correlações
# 4. Testes não paramétricos
# 5. VIF, Breusch-Pagan, RESET e sensibilidade funcional
# 6. OLS robusto x cluster x efeitos fixos
# 7. Modelos municipais com controles de heterogeneidade
# 8. Multinível e ICC
# 9. Hausman como diagnóstico FE x RE
# 10. Robustez com log e winsorização
# 11. Economicidade: validação monetária, outliers e tratamento robusto
############################################################

############################################################
# 0. LIMPAR AMBIENTE
############################################################

rm(list = ls())

############################################################
# 1. PACOTES
############################################################

pacotes <- c(
  "readxl", "data.table", "dplyr", "tidyr", "janitor", "stringr",
  "openxlsx", "moments", "ggplot2", "fixest",
  "lmtest", "car", "sandwich", "performance",
  "lme4", "modelsummary", "broom", "plm"
)

instalar <- pacotes[!(pacotes %in% installed.packages()[, "Package"])]

if (length(instalar) > 0) {
  install.packages(instalar)
}

lapply(pacotes, library, character.only = TRUE)

############################################################
# 2. CAMINHO DA PLANILHA
############################################################

# Ajuste o caminho abaixo caso a planilha esteja em outra pasta.
# Em bases grandes, o script prioriza CSV, porque a leitura direta do XLSX pode gerar std::bad_alloc no readxl.
arquivo_xlsx <- "C:/Users/jviei/Downloads/Dados.contratacoes.Uniao.Munic_conc.pregao_2022.2025_02.10.2026.xlsx"
arquivo_csv <- sub("\\.xlsx$", ".csv", arquivo_xlsx, ignore.case = TRUE)

# O objeto arquivo é mantido para compatibilidade com os relatórios.
arquivo <- arquivo_xlsx

if (!file.exists(arquivo_xlsx) && !file.exists(arquivo_csv)) {
  stop("Arquivo não encontrado. Verifique o caminho informado em 'arquivo_xlsx' ou gere o CSV correspondente em 'arquivo_csv'.")
}

pasta_saida <- dirname(ifelse(file.exists(arquivo_xlsx), arquivo_xlsx, arquivo_csv))

pasta_resultados <- file.path(
  pasta_saida,
  "Resultados_R_PNCP_DEFESA_INCT_IDH_PIB"
)

if (!dir.exists(pasta_resultados)) {
  dir.create(pasta_resultados, recursive = TRUE)
}

cat("Arquivo analisado:\n")
cat(arquivo, "\n\n")

cat("Resultados serão salvos em:\n")
cat(pasta_resultados, "\n\n")

############################################################
# 3. FUNÇÕES AUXILIARES
############################################################

converter_numero <- function(x) {
  if (is.numeric(x)) {
    return(x)
  }

  x <- as.character(x)
  x <- stringr::str_trim(x)
  x[x %in% c("", "NA", "NaN", "NULL", "null", "-", "--")] <- NA_character_

  x <- stringr::str_replace_all(x, "R\\$", "")
  x <- stringr::str_replace_all(x, "%", "")
  x <- stringr::str_replace_all(x, "\\s+", "")

  # Se houver ponto e vírgula, assume formato brasileiro: 1.234,56 -> 1234.56
  x <- ifelse(
    stringr::str_detect(x, ",") & stringr::str_detect(x, "\\."),
    stringr::str_replace_all(stringr::str_replace_all(x, "\\.", ""), ",", "."),
    x
  )

  # Se houver apenas vírgula, assume vírgula decimal: 0,734 -> 0.734
  x <- ifelse(
    stringr::str_detect(x, ",") & !stringr::str_detect(x, "\\."),
    stringr::str_replace_all(x, ",", "."),
    x
  )

  suppressWarnings(as.numeric(x))
}

winsorizar <- function(x, p = 0.01) {
  x <- as.numeric(x)

  if (all(is.na(x))) {
    return(x)
  }

  q <- quantile(x, probs = c(p, 1 - p), na.rm = TRUE)
  x[x < q[1]] <- q[1]
  x[x > q[2]] <- q[2]
  return(x)
}


log1p_seguro <- function(x) {
  x <- as.numeric(x)
  y <- rep(NA_real_, length(x))
  ok <- !is.na(x) & x >= 0
  y[ok] <- log1p(x[ok])
  return(y)
}

zscore <- function(x) {
  x <- as.numeric(x)

  if (all(is.na(x))) {
    return(rep(NA_real_, length(x)))
  }

  desvio <- sd(x, na.rm = TRUE)

  if (is.na(desvio) || desvio == 0) {
    return(rep(NA_real_, length(x)))
  }

  as.numeric(scale(x))
}

relevel_se_existir <- function(x, ref) {
  x <- as.factor(x)

  if (ref %in% levels(x)) {
    x <- relevel(x, ref = ref)
  }

  return(x)
}

buscar_coluna <- function(df, candidatos, obrigatoria = TRUE, nome_variavel = "") {
  candidatos <- janitor::make_clean_names(candidatos)
  encontrados <- candidatos[candidatos %in% names(df)]

  if (length(encontrados) > 0) {
    return(encontrados[1])
  }

  if (obrigatoria) {
    stop(
      paste0(
        "Coluna obrigatória não encontrada para '", nome_variavel, "'. Candidatos testados: ",
        paste(candidatos, collapse = ", ")
      )
    )
  }

  return(NA_character_)
}

descritiva_variavel <- function(x) {
  x <- as.numeric(x)

  if (all(is.na(x))) {
    return(
      data.frame(
        n = 0,
        media = NA_real_,
        mediana = NA_real_,
        desvio_padrao = NA_real_,
        minimo = NA_real_,
        p01 = NA_real_,
        p25 = NA_real_,
        p50 = NA_real_,
        p75 = NA_real_,
        p99 = NA_real_,
        maximo = NA_real_,
        assimetria = NA_real_,
        curtose = NA_real_
      )
    )
  }

  data.frame(
    n = sum(!is.na(x)),
    media = mean(x, na.rm = TRUE),
    mediana = median(x, na.rm = TRUE),
    desvio_padrao = sd(x, na.rm = TRUE),
    minimo = min(x, na.rm = TRUE),
    p01 = quantile(x, 0.01, na.rm = TRUE),
    p25 = quantile(x, 0.25, na.rm = TRUE),
    p50 = quantile(x, 0.50, na.rm = TRUE),
    p75 = quantile(x, 0.75, na.rm = TRUE),
    p99 = quantile(x, 0.99, na.rm = TRUE),
    maximo = max(x, na.rm = TRUE),
    assimetria = moments::skewness(x, na.rm = TRUE),
    curtose = moments::kurtosis(x, na.rm = TRUE)
  )
}

extrair_teste <- function(teste, nome) {
  data.frame(
    teste = nome,
    estatistica = unname(teste$statistic),
    p_valor = teste$p.value,
    metodo = teste$method,
    erro = NA_character_
  )
}

extrair_teste_seguro <- function(expr, nome) {
  tryCatch(
    {
      teste <- eval.parent(substitute(expr))
      extrair_teste(teste, nome)
    },
    error = function(e) {
      data.frame(
        teste = nome,
        estatistica = NA_real_,
        p_valor = NA_real_,
        metodo = NA_character_,
        erro = e$message
      )
    }
  )
}

modelo_seguro_feols <- function(formula, data, vcov = "hetero", cluster = NULL, nome = "") {
  tryCatch(
    {
      if (!is.null(cluster)) {
        fixest::feols(
          formula,
          data = data,
          cluster = cluster
        )
      } else {
        fixest::feols(
          formula,
          data = data,
          vcov = vcov
        )
      }
    },
    error = function(e) {
      message("Modelo não estimado - ", nome, ": ", e$message)
      return(NULL)
    }
  )
}

salvar_modelos <- function(modelos, html, txt, titulo) {
  if (length(modelos) > 0) {
    modelsummary(
      modelos,
      output = html,
      statistic = "({std.error})",
      stars = TRUE,
      gof_omit = "AIC|BIC|Log|RMSE"
    )

    sink(txt)
    cat(titulo, "\n\n")
    cat("Quantidade de modelos estimados:", length(modelos), "\n\n")

    for (nome in names(modelos)) {
      cat("\n============================================================\n")
      cat(nome, "\n")
      cat("============================================================\n\n")
      print(summary(modelos[[nome]]))
    }

    sink()
  } else {
    writeLines(
      paste("Nenhum modelo estimado para:", titulo),
      txt
    )
  }
}

vif_para_df <- function(vif_obj, nome_modelo) {
  if (is.null(vif_obj)) {
    return(data.frame(modelo = nome_modelo, variavel = NA_character_, vif = NA_real_, observacao = "VIF não calculado"))
  }

  if (is.character(vif_obj)) {
    return(data.frame(modelo = nome_modelo, variavel = NA_character_, vif = NA_real_, observacao = vif_obj))
  }

  if (is.matrix(vif_obj)) {
    return(
      data.frame(
        modelo = nome_modelo,
        variavel = rownames(vif_obj),
        as.data.frame(vif_obj),
        row.names = NULL,
        check.names = FALSE
      )
    )
  }

  data.frame(
    modelo = nome_modelo,
    variavel = names(vif_obj),
    vif = as.numeric(vif_obj),
    observacao = NA_character_,
    row.names = NULL
  )
}

objeto_para_planilha <- function(obj, mensagem = "Objeto não disponível") {
  if (is.null(obj)) {
    return(data.frame(mensagem = mensagem))
  }

  if (is.data.frame(obj)) {
    if (nrow(obj) == 0) {
      return(data.frame(mensagem = mensagem))
    }
    return(obj)
  }

  return(as.data.frame(obj))
}

############################################################
# 4. LEITURA DA BASE
############################################################

ler_base_pncp <- function(arquivo_xlsx, arquivo_csv = NULL) {
  # 1) Caminho preferencial: CSV.
  # Para bases grandes, CSV é muito mais estável e econômico em memória do que XLSX.
  if (!is.null(arquivo_csv) && file.exists(arquivo_csv)) {
    cat("Lendo base em CSV, caminho recomendado para arquivo grande:\n")
    cat(arquivo_csv, "\n\n")

    return(
      data.table::fread(
        arquivo_csv,
        encoding = "UTF-8",
        data.table = FALSE,
        showProgress = TRUE
      )
    )
  }

  # 2) Caminho alternativo: XLSX.
  # Mantido para bases menores ou computadores com bastante memória.
  if (!file.exists(arquivo_xlsx)) {
    stop("Arquivo XLSX não encontrado e CSV também não existe. Gere o CSV e rode novamente.", call. = FALSE)
  }

  cat("CSV não encontrado. Tentando ler diretamente o XLSX.\n")
  cat("Se aparecer erro std::bad_alloc, o problema é memória na leitura do Excel, não nos modelos.\n\n")

  tentativa <- tryCatch(
    {
      readxl::read_excel(
        arquivo_xlsx,
        .name_repair = "minimal",
        guess_max = 1000
      )
    },
    error = function(e) e
  )

  if (inherits(tentativa, "error")) {
    stop(
      paste0(
        "Falha ao ler o XLSX: ", tentativa$message, "\n\n",
        "Diagnóstico provável: a planilha é grande demais para leitura direta pelo readxl neste ambiente. ",
        "O Excel compacta o arquivo, mas o R precisa descompactar e materializar a planilha em memória.\n\n",
        "Solução recomendada:\n",
        "1. Converta o arquivo XLSX para CSV UTF-8.\n",
        "2. Salve o CSV no mesmo diretório, com este nome:\n",
        arquivo_csv, "\n",
        "3. Rode novamente este script. Ele dará prioridade automática ao CSV.\n"
      ),
      call. = FALSE
    )
  }

  return(as.data.frame(tentativa))
}

base_raw <- ler_base_pncp(arquivo_xlsx, arquivo_csv)

base <- base_raw %>%
  janitor::clean_names()

cat("Base carregada com", nrow(base), "observações e", ncol(base), "variáveis.\n\n")

write.xlsx(
  data.frame(variaveis = names(base)),
  file.path(pasta_resultados, "00_lista_variaveis_base.xlsx"),
  overwrite = TRUE
)

############################################################
# 5. MAPEAMENTO DE COLUNAS DA PLANILHA
############################################################

col_homologacao <- buscar_coluna(base, c("homologacao"), TRUE, "homologacao")
col_divulgacao <- buscar_coluna(base, c("divulgacao"), TRUE, "divulgacao")
col_id_contratacao <- buscar_coluna(base, c("id_contratacao", "IdContratacao"), FALSE, "id_contratacao")
col_cnpj <- buscar_coluna(base, c("cnpj"), TRUE, "cnpj")
col_ano <- buscar_coluna(base, c("ano"), TRUE, "ano")
col_cidade <- buscar_coluna(base, c("cidade"), FALSE, "cidade")
col_uf <- buscar_coluna(base, c("uf"), FALSE, "uf")
col_ente <- buscar_coluna(base, c("ente"), FALSE, "ente")
col_municipio <- buscar_coluna(base, c("municipio"), TRUE, "municipio_dummy")
col_uniao <- buscar_coluna(base, c("uniao"), TRUE, "uniao_dummy")
col_regiao <- buscar_coluna(base, c("regiao"), TRUE, "regiao")
col_i_gem_inct <- buscar_coluna(base, c("i_GeM.INCT", "i_gem_inct", "i_ge_m_inct", "igem_inct"), TRUE, "i_GeM.INCT")
col_i_gm_cfa <- buscar_coluna(base, c("i_GM.CFA", "i_gm_cfa", "igm_cfa"), TRUE, "i_GM.CFA")
col_populacao <- buscar_coluna(base, c("Populacao", "populacao", "faixa_populacao", "faixa_populacional"), TRUE, "Populacao")
col_pib_per_capta <- buscar_coluna(base, c("PIB.per.capta", "pib_per_capta", "pib_per_capita", "pib_per_capita_municipal"), TRUE, "PIB.per.capta")
col_idh <- buscar_coluna(base, c("IDH", "idh", "idhm"), TRUE, "IDH")
col_temporalidade <- buscar_coluna(base, c("temporalidade"), TRUE, "temporalidade")
col_pregao <- buscar_coluna(base, c("pregao"), TRUE, "pregao")
col_concorrencia <- buscar_coluna(base, c("concorrencia"), FALSE, "concorrencia")
col_economicidade <- buscar_coluna(base, c("economicidade"), TRUE, "economicidade")
col_codigo_municipio_modelo <- buscar_coluna(base, c("codigo_municipio_modelo", "cod_mun_ibge", "codigo_municipio", "codigo_ibge"), TRUE, "codigo_municipio_modelo")
col_municipio_uf <- buscar_coluna(base, c("municipio_uf"), TRUE, "municipio_uf")
col_cluster_municipio <- buscar_coluna(base, c("cluster_municipio"), TRUE, "cluster_municipio")
col_cluster_geral <- buscar_coluna(base, c("cluster_geral"), TRUE, "cluster_geral")
col_modalidade <- buscar_coluna(base, c("modalidade"), FALSE, "modalidade")
col_total_estimado <- buscar_coluna(base, c("total_estimado"), TRUE, "total_estimado")
col_total_homologado <- buscar_coluna(base, c("total_homologado"), TRUE, "total_homologado")
col_situacao_compra <- buscar_coluna(base, c("situacao_compra"), FALSE, "situacao_compra")
col_situacao <- buscar_coluna(base, c("situacao"), FALSE, "situacao")

colunas_usadas <- data.frame(
  variavel_modelo = c(
    "homologacao", "divulgacao", "id_contratacao", "cnpj", "ano", "cidade", "uf", "ente",
    "municipio_dummy", "uniao_dummy", "regiao", "i_gem_inct", "i_gm_cfa", "populacao",
    "pib_per_capta", "idh", "temporalidade", "pregao", "concorrencia", "economicidade",
    "codigo_municipio_modelo", "municipio_uf", "cluster_municipio", "cluster_geral",
    "modalidade", "total_estimado", "total_homologado", "situacao_compra", "situacao"
  ),
  coluna_na_base_limpa = c(
    col_homologacao, col_divulgacao, col_id_contratacao, col_cnpj, col_ano, col_cidade, col_uf, col_ente,
    col_municipio, col_uniao, col_regiao, col_i_gem_inct, col_i_gm_cfa, col_populacao,
    col_pib_per_capta, col_idh, col_temporalidade, col_pregao, col_concorrencia, col_economicidade,
    col_codigo_municipio_modelo, col_municipio_uf, col_cluster_municipio, col_cluster_geral,
    col_modalidade, col_total_estimado, col_total_homologado, col_situacao_compra, col_situacao
  )
)

write.xlsx(
  colunas_usadas,
  file.path(pasta_resultados, "00_colunas_usadas_pelo_script.xlsx"),
  overwrite = TRUE
)

############################################################
# 6. PREPARAÇÃO DAS VARIÁVEIS
############################################################

base <- base %>%
  mutate(
    # ---------------------------------------------------------
    # VARIÁVEIS MONETÁRIAS E ECONOMICIDADE VALIDADA
    # ---------------------------------------------------------
    # A economicidade originalmente existente na planilha é preservada
    # apenas para auditoria. A variável usada nos modelos é recalculada
    # a partir dos valores monetários e somente é considerada válida quando:
    #   (1) total_estimado > 0;
    #   (2) total_homologado >= 0;
    #   (3) total_homologado <= total_estimado.
    # Registros que violem essas condições permanecem na base geral, mas
    # recebem NA apenas na variável de economicidade.

    total_estimado_modelo = converter_numero(.data[[col_total_estimado]]),
    total_homologado_modelo = converter_numero(.data[[col_total_homologado]]),
    economicidade_original = converter_numero(.data[[col_economicidade]]),

    econ_estimado_zero = ifelse(
      !is.na(total_estimado_modelo) & total_estimado_modelo == 0, 1, 0
    ),
    econ_estimado_negativo = ifelse(
      !is.na(total_estimado_modelo) & total_estimado_modelo < 0, 1, 0
    ),
    econ_homologado_negativo = ifelse(
      !is.na(total_homologado_modelo) & total_homologado_modelo < 0, 1, 0
    ),
    econ_homologado_maior_estimado = ifelse(
      !is.na(total_estimado_modelo) &
        !is.na(total_homologado_modelo) &
        total_estimado_modelo > 0 &
        total_homologado_modelo > total_estimado_modelo,
      1, 0
    ),
    economicidade_registro_invalido = ifelse(
      econ_estimado_zero == 1 |
        econ_estimado_negativo == 1 |
        econ_homologado_negativo == 1 |
        econ_homologado_maior_estimado == 1,
      1, 0
    ),

    economicidade_modelo = ifelse(
      !is.na(total_estimado_modelo) &
        !is.na(total_homologado_modelo) &
        total_estimado_modelo > 0 &
        total_homologado_modelo >= 0 &
        total_homologado_modelo <= total_estimado_modelo,
      100 * (total_estimado_modelo - total_homologado_modelo) / total_estimado_modelo,
      NA_real_
    ),

    # ---------------------------------------------------------
    # TEMPORALIDADE
    # ---------------------------------------------------------
    temporalidade_modelo = converter_numero(.data[[col_temporalidade]]),
    temporalidade_negativa = ifelse(!is.na(temporalidade_modelo) & temporalidade_modelo < 0, 1, 0),
    temporalidade_log = log1p_seguro(temporalidade_modelo),
    temporalidade_winsor_1 = winsorizar(temporalidade_modelo, p = 0.01),

    # Winsorização calculada somente após a validação substantiva dos
    # registros monetários.
    economicidade_winsor_1 = winsorizar(economicidade_modelo, p = 0.01),
    economicidade_winsor_5 = winsorizar(economicidade_modelo, p = 0.05),

    ano_modelo = relevel_se_existir(.data[[col_ano]], "2022"),
    regiao_modelo = relevel_se_existir(.data[[col_regiao]], "Sul"),

    municipio_dummy = as.numeric(.data[[col_municipio]]),
    uniao_dummy = as.numeric(.data[[col_uniao]]),
    pregao_modelo = as.numeric(.data[[col_pregao]]),

    i_gem_inct_modelo = converter_numero(.data[[col_i_gem_inct]]),
    i_gm_cfa_modelo = converter_numero(.data[[col_i_gm_cfa]]),

    populacao_modelo = relevel(as.factor(.data[[col_populacao]]), ref = "1"),
    populacao_ord = converter_numero(.data[[col_populacao]]),

    pib_per_capta_modelo = converter_numero(.data[[col_pib_per_capta]]),
    pib_per_capta_log = log1p_seguro(pib_per_capta_modelo),

    idh_modelo = converter_numero(.data[[col_idh]]),

    codigo_municipio_modelo = as.factor(.data[[col_codigo_municipio_modelo]]),
    municipio_uf_modelo = as.factor(.data[[col_municipio_uf]]),
    cluster_municipio = as.factor(.data[[col_cluster_municipio]]),
    cluster_geral = as.factor(.data[[col_cluster_geral]]),
    cnpj_cluster = as.factor(.data[[col_cnpj]])
  )

############################################################
# 7. VALIDAÇÃO INICIAL DA BASE
############################################################

validacao_base <- data.frame(
  indicador = c(
    "Observações totais",
    "Variáveis totais",
    "Observações com Temporalidade válida",
    "Observações com Temporalidade negativa",
    "Observações com log(1 + Temporalidade) válido",
    "Observações com Economicidade válida",
    "Observações Município",
    "Observações União",
    "Observações municipais com código",
    "Observações municipais com i_GeM.INCT",
    "Observações municipais com i_GM.CFA",
    "Observações municipais com faixa populacional",
    "Observações municipais com PIB per capita",
    "Observações municipais com IDH",
    "Observações municipais com controles completos",
    "Códigos municipais distintos",
    "Clusters municipais distintos",
    "Clusters gerais distintos",
    "CNPJs distintos",
    "Faixas populacionais distintas"
  ),
  resultado = c(
    nrow(base),
    ncol(base),
    sum(!is.na(base$temporalidade_modelo)),
    sum(base$temporalidade_negativa == 1, na.rm = TRUE),
    sum(!is.na(base$temporalidade_log)),
    sum(!is.na(base$economicidade_modelo)),
    sum(base$municipio_dummy == 1, na.rm = TRUE),
    sum(base$uniao_dummy == 1, na.rm = TRUE),
    sum(base$municipio_dummy == 1 & !is.na(base$codigo_municipio_modelo), na.rm = TRUE),
    sum(base$municipio_dummy == 1 & !is.na(base$i_gem_inct_modelo), na.rm = TRUE),
    sum(base$municipio_dummy == 1 & !is.na(base$i_gm_cfa_modelo), na.rm = TRUE),
    sum(base$municipio_dummy == 1 & !is.na(base$populacao_modelo), na.rm = TRUE),
    sum(base$municipio_dummy == 1 & !is.na(base$pib_per_capta_modelo), na.rm = TRUE),
    sum(base$municipio_dummy == 1 & !is.na(base$idh_modelo), na.rm = TRUE),
    sum(
      base$municipio_dummy == 1 &
        !is.na(base$codigo_municipio_modelo) &
        !is.na(base$temporalidade_modelo) &
        !is.na(base$ano_modelo) &
        !is.na(base$pregao_modelo) &
        !is.na(base$regiao_modelo) &
        !is.na(base$i_gem_inct_modelo) &
        !is.na(base$i_gm_cfa_modelo) &
        !is.na(base$populacao_modelo) &
        !is.na(base$pib_per_capta_log) &
        !is.na(base$idh_modelo),
      na.rm = TRUE
    ),
    n_distinct(base$codigo_municipio_modelo, na.rm = TRUE),
    n_distinct(base$cluster_municipio, na.rm = TRUE),
    n_distinct(base$cluster_geral, na.rm = TRUE),
    n_distinct(base$cnpj_cluster, na.rm = TRUE),
    n_distinct(base$populacao_modelo, na.rm = TRUE)
  )
)

############################################################
# 7A. VALIDAÇÃO ESPECÍFICA DA ECONOMICIDADE
############################################################

validacao_economicidade <- data.frame(
  indicador = c(
    "Observações totais",
    "Valor estimado ausente",
    "Valor homologado ausente",
    "Valor estimado igual a zero",
    "Valor estimado negativo",
    "Valor homologado negativo",
    "Valor homologado maior que o estimado",
    "Registros inválidos para economicidade",
    "Economicidade válida após validação",
    "Percentual válido da amostra"
  ),
  resultado = c(
    nrow(base),
    sum(is.na(base$total_estimado_modelo)),
    sum(is.na(base$total_homologado_modelo)),
    sum(base$econ_estimado_zero == 1, na.rm = TRUE),
    sum(base$econ_estimado_negativo == 1, na.rm = TRUE),
    sum(base$econ_homologado_negativo == 1, na.rm = TRUE),
    sum(base$econ_homologado_maior_estimado == 1, na.rm = TRUE),
    sum(base$economicidade_registro_invalido == 1, na.rm = TRUE),
    sum(!is.na(base$economicidade_modelo)),
    100 * mean(!is.na(base$economicidade_modelo))
  )
)

# Mantém uma trilha de auditoria dos registros monetários que não podem
# compor a proxy de economicidade. Eles não são excluídos da base geral.
registros_economicidade_invalidos <- base %>%
  filter(
    economicidade_registro_invalido == 1 |
      is.na(total_estimado_modelo) |
      is.na(total_homologado_modelo)
  ) %>%
  transmute(
    id_contratacao = if (!is.na(col_id_contratacao)) as.character(.data[[col_id_contratacao]]) else NA_character_,
    ano = as.character(.data[[col_ano]]),
    ente = if (!is.na(col_ente)) as.character(.data[[col_ente]]) else NA_character_,
    cidade = if (!is.na(col_cidade)) as.character(.data[[col_cidade]]) else NA_character_,
    uf = if (!is.na(col_uf)) as.character(.data[[col_uf]]) else NA_character_,
    pregao = pregao_modelo,
    total_estimado = total_estimado_modelo,
    total_homologado = total_homologado_modelo,
    economicidade_original = economicidade_original,
    motivo = case_when(
      is.na(total_estimado_modelo) ~ "Valor estimado ausente",
      is.na(total_homologado_modelo) ~ "Valor homologado ausente",
      econ_estimado_zero == 1 ~ "Valor estimado igual a zero",
      econ_estimado_negativo == 1 ~ "Valor estimado negativo",
      econ_homologado_negativo == 1 ~ "Valor homologado negativo",
      econ_homologado_maior_estimado == 1 ~ "Valor homologado maior que o estimado",
      TRUE ~ "Outro motivo"
    )
  )

missing_variaveis <- base %>%
  summarise(across(everything(), ~ sum(is.na(.)))) %>%
  tidyr::pivot_longer(
    cols = everything(),
    names_to = "variavel",
    values_to = "missing"
  ) %>%
  mutate(
    percentual_missing = missing / nrow(base)
  ) %>%
  arrange(desc(missing))

############################################################
# 8. TABELA DESCRITIVA COMPLETA
############################################################

variaveis_quantitativas <- c(
  "temporalidade_modelo",
  "temporalidade_log",
  "temporalidade_winsor_1",
  "economicidade_modelo",
  "economicidade_winsor_1",
  "economicidade_winsor_5",
  "pregao_modelo",
  "municipio_dummy",
  "uniao_dummy",
  "i_gem_inct_modelo",
  "i_gm_cfa_modelo",
  "populacao_ord",
  "pib_per_capta_modelo",
  "pib_per_capta_log",
  "idh_modelo"
)

descritiva_completa <- lapply(
  variaveis_quantitativas,
  function(v) {
    cbind(
      variavel = v,
      descritiva_variavel(base[[v]])
    )
  }
) %>%
  bind_rows()

############################################################
# 9. TABELAS POR GRUPOS
############################################################

tabela_ente <- base %>%
  mutate(
    grupo_ente = case_when(
      municipio_dummy == 1 ~ "Municípios",
      uniao_dummy == 1 ~ "União",
      TRUE ~ "Não classificado"
    )
  ) %>%
  group_by(grupo_ente) %>%
  summarise(
    n = n(),
    media_temporalidade = mean(temporalidade_modelo, na.rm = TRUE),
    mediana_temporalidade = median(temporalidade_modelo, na.rm = TRUE),
    dp_temporalidade = sd(temporalidade_modelo, na.rm = TRUE),
    min_temporalidade = min(temporalidade_modelo, na.rm = TRUE),
    max_temporalidade = max(temporalidade_modelo, na.rm = TRUE),
    media_economicidade = mean(economicidade_modelo, na.rm = TRUE),
    mediana_economicidade = median(economicidade_modelo, na.rm = TRUE),
    dp_economicidade = sd(economicidade_modelo, na.rm = TRUE),
    .groups = "drop"
  )

tabela_regiao <- base %>%
  filter(municipio_dummy == 1) %>%
  group_by(regiao_modelo) %>%
  summarise(
    n = n(),
    media_temporalidade = mean(temporalidade_modelo, na.rm = TRUE),
    mediana_temporalidade = median(temporalidade_modelo, na.rm = TRUE),
    dp_temporalidade = sd(temporalidade_modelo, na.rm = TRUE),
    min_temporalidade = min(temporalidade_modelo, na.rm = TRUE),
    max_temporalidade = max(temporalidade_modelo, na.rm = TRUE),
    media_economicidade = mean(economicidade_modelo, na.rm = TRUE),
    mediana_economicidade = median(economicidade_modelo, na.rm = TRUE),
    dp_economicidade = sd(economicidade_modelo, na.rm = TRUE),
    .groups = "drop"
  )

tabela_pregao <- base %>%
  mutate(
    grupo_pregao = case_when(
      pregao_modelo == 1 ~ "Pregão",
      pregao_modelo == 0 ~ "Não Pregão",
      TRUE ~ "Não classificado"
    )
  ) %>%
  group_by(grupo_pregao) %>%
  summarise(
    n = n(),
    media_temporalidade = mean(temporalidade_modelo, na.rm = TRUE),
    mediana_temporalidade = median(temporalidade_modelo, na.rm = TRUE),
    dp_temporalidade = sd(temporalidade_modelo, na.rm = TRUE),
    min_temporalidade = min(temporalidade_modelo, na.rm = TRUE),
    max_temporalidade = max(temporalidade_modelo, na.rm = TRUE),
    media_economicidade = mean(economicidade_modelo, na.rm = TRUE),
    mediana_economicidade = median(economicidade_modelo, na.rm = TRUE),
    dp_economicidade = sd(economicidade_modelo, na.rm = TRUE),
    .groups = "drop"
  )

tabela_populacao <- base %>%
  filter(municipio_dummy == 1) %>%
  group_by(populacao_modelo) %>%
  summarise(
    n = n(),
    municipios_distintos = n_distinct(codigo_municipio_modelo, na.rm = TRUE),
    media_temporalidade = mean(temporalidade_modelo, na.rm = TRUE),
    mediana_temporalidade = median(temporalidade_modelo, na.rm = TRUE),
    dp_temporalidade = sd(temporalidade_modelo, na.rm = TRUE),
    media_pib_per_capta = mean(pib_per_capta_modelo, na.rm = TRUE),
    media_idh = mean(idh_modelo, na.rm = TRUE),
    media_i_gem_inct = mean(i_gem_inct_modelo, na.rm = TRUE),
    media_i_gm_cfa = mean(i_gm_cfa_modelo, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  arrange(populacao_modelo)

############################################################
# 10. MATRIZES DE CORRELAÇÃO
############################################################

vars_correlacao <- c(
  "temporalidade_modelo",
  "temporalidade_log",
  "temporalidade_winsor_1",
  "economicidade_modelo",
  "economicidade_winsor_1",
  "pregao_modelo",
  "municipio_dummy",
  "i_gem_inct_modelo",
  "i_gm_cfa_modelo",
  "populacao_ord",
  "pib_per_capta_log",
  "idh_modelo"
)

base_cor <- base %>%
  select(all_of(vars_correlacao)) %>%
  mutate(across(everything(), as.numeric))

matriz_spearman <- cor(
  base_cor,
  use = "pairwise.complete.obs",
  method = "spearman"
)

matriz_pearson <- cor(
  base_cor,
  use = "pairwise.complete.obs",
  method = "pearson"
)

############################################################
# 11. TESTES DE DIFERENÇA ENTRE GRUPOS
############################################################

tabela_testes_diferenca <- bind_rows(
  extrair_teste_seguro(
    wilcox.test(
      temporalidade_modelo ~ municipio_dummy,
      data = base %>% filter(municipio_dummy %in% c(0, 1)),
      exact = FALSE
    ),
    "Mann-Whitney - União x Municípios"
  ),
  extrair_teste_seguro(
    wilcox.test(
      temporalidade_modelo ~ pregao_modelo,
      data = base %>% filter(pregao_modelo %in% c(0, 1)),
      exact = FALSE
    ),
    "Mann-Whitney - Pregão x Não Pregão"
  ),
  extrair_teste_seguro(
    kruskal.test(
      temporalidade_modelo ~ regiao_modelo,
      data = base %>% filter(municipio_dummy == 1, !is.na(regiao_modelo))
    ),
    "Kruskal-Wallis - Região"
  ),
  extrair_teste_seguro(
    kruskal.test(
      temporalidade_modelo ~ ano_modelo,
      data = base %>% filter(!is.na(ano_modelo))
    ),
    "Kruskal-Wallis - Ano"
  ),
  extrair_teste_seguro(
    kruskal.test(
      temporalidade_modelo ~ populacao_modelo,
      data = base %>% filter(municipio_dummy == 1, !is.na(populacao_modelo))
    ),
    "Kruskal-Wallis - Faixa populacional"
  )
)

############################################################
# 12. BASES DE MODELAGEM
############################################################

base_geral <- base %>%
  filter(
    !is.na(temporalidade_modelo),
    !is.na(ano_modelo),
    !is.na(municipio_dummy),
    !is.na(pregao_modelo)
  )

base_geral_cluster <- base_geral %>%
  filter(!is.na(cluster_geral))

base_municipios <- base %>%
  filter(
    municipio_dummy == 1,
    !is.na(codigo_municipio_modelo),
    !is.na(temporalidade_modelo),
    !is.na(ano_modelo),
    !is.na(pregao_modelo)
  )

base_municipios_indicadores <- base_municipios %>%
  filter(
    !is.na(i_gem_inct_modelo),
    !is.na(i_gm_cfa_modelo)
  ) %>%
  mutate(
    i_gem_inct_z = zscore(i_gem_inct_modelo),
    i_gm_cfa_z = zscore(i_gm_cfa_modelo)
  )

base_municipios_controles <- base_municipios %>%
  filter(
    !is.na(i_gem_inct_modelo),
    !is.na(i_gm_cfa_modelo),
    !is.na(populacao_modelo),
    !is.na(pib_per_capta_log),
    !is.na(idh_modelo),
    !is.na(regiao_modelo)
  ) %>%
  mutate(
    i_gem_inct_z = zscore(i_gem_inct_modelo),
    i_gm_cfa_z = zscore(i_gm_cfa_modelo),
    pib_per_capta_log_z = zscore(pib_per_capta_log),
    idh_z = zscore(idh_modelo)
  )

base_uniao <- base %>%
  filter(
    uniao_dummy == 1,
    !is.na(temporalidade_modelo),
    !is.na(ano_modelo),
    !is.na(pregao_modelo)
  )

diagnostico_bases_modelagem <- data.frame(
  base = c(
    "Geral",
    "Geral com cluster",
    "Municípios com código",
    "Municípios com código e indicadores",
    "Municípios com controles completos",
    "União"
  ),
  observacoes = c(
    nrow(base_geral),
    nrow(base_geral_cluster),
    nrow(base_municipios),
    nrow(base_municipios_indicadores),
    nrow(base_municipios_controles),
    nrow(base_uniao)
  ),
  clusters = c(
    n_distinct(base_geral$cluster_geral, na.rm = TRUE),
    n_distinct(base_geral_cluster$cluster_geral, na.rm = TRUE),
    n_distinct(base_municipios$codigo_municipio_modelo, na.rm = TRUE),
    n_distinct(base_municipios_indicadores$codigo_municipio_modelo, na.rm = TRUE),
    n_distinct(base_municipios_controles$codigo_municipio_modelo, na.rm = TRUE),
    n_distinct(base_uniao$cnpj_cluster, na.rm = TRUE)
  )
)

############################################################
# 13. MODELOS COMPARATIVOS: OLS ROBUSTO x CLUSTER x FE
############################################################

modelos_temporalidade <- list()

modelo_ols_geral <- modelo_seguro_feols(
  temporalidade_modelo ~ ano_modelo + municipio_dummy + pregao_modelo,
  data = base_geral,
  vcov = "hetero",
  nome = "OLS robusto geral"
)

if (!is.null(modelo_ols_geral)) {
  modelos_temporalidade[["OLS robusto geral"]] <- modelo_ols_geral
}

modelo_cluster_geral <- modelo_seguro_feols(
  temporalidade_modelo ~ ano_modelo + municipio_dummy + pregao_modelo,
  data = base_geral_cluster,
  cluster = ~ cluster_geral,
  nome = "Cluster geral"
)

if (!is.null(modelo_cluster_geral)) {
  modelos_temporalidade[["Cluster geral Município/CNPJ"]] <- modelo_cluster_geral
}

modelo_mun_ols <- modelo_seguro_feols(
  temporalidade_modelo ~ ano_modelo + pregao_modelo + regiao_modelo,
  data = base_municipios,
  vcov = "hetero",
  nome = "Municípios OLS robusto"
)

if (!is.null(modelo_mun_ols)) {
  modelos_temporalidade[["Municípios OLS robusto"]] <- modelo_mun_ols
}

modelo_mun_cluster <- modelo_seguro_feols(
  temporalidade_modelo ~ ano_modelo + pregao_modelo + regiao_modelo,
  data = base_municipios,
  cluster = ~ codigo_municipio_modelo,
  nome = "Municípios cluster"
)

if (!is.null(modelo_mun_cluster)) {
  modelos_temporalidade[["Municípios cluster municipal"]] <- modelo_mun_cluster
}

modelo_mun_fe <- modelo_seguro_feols(
  temporalidade_modelo ~ ano_modelo + pregao_modelo | codigo_municipio_modelo,
  data = base_municipios,
  cluster = ~ codigo_municipio_modelo,
  nome = "Municípios FE"
)

if (!is.null(modelo_mun_fe)) {
  modelos_temporalidade[["Municípios efeitos fixos"]] <- modelo_mun_fe
}

modelo_log <- modelo_seguro_feols(
  temporalidade_log ~ ano_modelo + municipio_dummy + pregao_modelo,
  data = base_geral,
  vcov = "hetero",
  nome = "Robustez log"
)

if (!is.null(modelo_log)) {
  modelos_temporalidade[["Robustez log"]] <- modelo_log
}

modelo_winsor <- modelo_seguro_feols(
  temporalidade_winsor_1 ~ ano_modelo + municipio_dummy + pregao_modelo,
  data = base_geral,
  vcov = "hetero",
  nome = "Robustez winsor"
)

if (!is.null(modelo_winsor)) {
  modelos_temporalidade[["Robustez winsor 1%"]] <- modelo_winsor
}

############################################################
# 14. MODELOS MUNICIPAIS COM CONTROLES DE HETEROGENEIDADE
############################################################

modelos_controles_municipais <- list()

formula_controles_temporalidade <- temporalidade_modelo ~ ano_modelo + pregao_modelo + regiao_modelo +
  i_gem_inct_z + i_gm_cfa_z + populacao_modelo + pib_per_capta_log_z + idh_z

modelo_controles_ols <- modelo_seguro_feols(
  formula_controles_temporalidade,
  data = base_municipios_controles,
  vcov = "hetero",
  nome = "Municípios controles OLS"
)

if (!is.null(modelo_controles_ols)) {
  modelos_controles_municipais[["Municípios controles OLS robusto"]] <- modelo_controles_ols
}

modelo_controles_cluster <- modelo_seguro_feols(
  formula_controles_temporalidade,
  data = base_municipios_controles,
  cluster = ~ codigo_municipio_modelo,
  nome = "Municípios controles cluster"
)

if (!is.null(modelo_controles_cluster)) {
  modelos_controles_municipais[["Municípios controles cluster municipal"]] <- modelo_controles_cluster
}

modelo_controles_log <- modelo_seguro_feols(
  temporalidade_log ~ ano_modelo + pregao_modelo + regiao_modelo +
    i_gem_inct_z + i_gm_cfa_z + populacao_modelo + pib_per_capta_log_z + idh_z,
  data = base_municipios_controles,
  vcov = "hetero",
  nome = "Municípios controles log"
)

if (!is.null(modelo_controles_log)) {
  modelos_controles_municipais[["Municípios controles log"]] <- modelo_controles_log
}

modelo_controles_winsor <- modelo_seguro_feols(
  temporalidade_winsor_1 ~ ano_modelo + pregao_modelo + regiao_modelo +
    i_gem_inct_z + i_gm_cfa_z + populacao_modelo + pib_per_capta_log_z + idh_z,
  data = base_municipios_controles,
  vcov = "hetero",
  nome = "Municípios controles winsor"
)

if (!is.null(modelo_controles_winsor)) {
  modelos_controles_municipais[["Municípios controles winsor 1%"]] <- modelo_controles_winsor
}

############################################################
# 15. MODELOS MULTINÍVEL E ICC
############################################################

modelo_multinivel_nulo <- NULL
modelo_multinivel <- NULL
icc_multinivel_nulo <- NULL
icc_multinivel <- NULL
varcomp_multinivel <- NULL
diagnostico_multinivel <- data.frame()

if (
  nrow(base_municipios_controles) > 100 &&
  n_distinct(base_municipios_controles$codigo_municipio_modelo) > 30
) {

  modelo_multinivel_nulo <- tryCatch(
    {
      lmer(
        temporalidade_modelo ~ 1 + (1 | codigo_municipio_modelo),
        data = base_municipios_controles,
        REML = FALSE,
        control = lme4::lmerControl(optimizer = "bobyqa", optCtrl = list(maxfun = 200000))
      )
    },
    error = function(e) {
      message("Modelo multinível nulo não estimado: ", e$message)
      return(NULL)
    }
  )

  modelo_multinivel <- tryCatch(
    {
      lmer(
        temporalidade_modelo ~ ano_modelo + pregao_modelo +
          i_gem_inct_z + i_gm_cfa_z + populacao_modelo + pib_per_capta_log_z + idh_z +
          (1 | codigo_municipio_modelo),
        data = base_municipios_controles,
        REML = FALSE,
        control = lme4::lmerControl(optimizer = "bobyqa", optCtrl = list(maxfun = 200000))
      )
    },
    error = function(e) {
      message("Modelo multinível completo não estimado: ", e$message)
      return(NULL)
    }
  )

  if (!is.null(modelo_multinivel_nulo)) {
    icc_multinivel_nulo <- performance::icc(modelo_multinivel_nulo)
  }

  if (!is.null(modelo_multinivel)) {
    icc_multinivel <- performance::icc(modelo_multinivel)
    varcomp_multinivel <- as.data.frame(VarCorr(modelo_multinivel))
  }

  diagnostico_multinivel <- data.frame(
    indicador = c(
      "Observações usadas",
      "Municípios usados",
      "ICC nulo ajustado",
      "ICC nulo não ajustado",
      "ICC completo ajustado",
      "ICC completo não ajustado",
      "Singular fit - modelo nulo",
      "Singular fit - modelo completo",
      "AIC - modelo nulo",
      "BIC - modelo nulo",
      "LogLik - modelo nulo",
      "AIC - modelo completo",
      "BIC - modelo completo",
      "LogLik - modelo completo"
    ),
    resultado = c(
      nrow(base_municipios_controles),
      n_distinct(base_municipios_controles$codigo_municipio_modelo),
      ifelse(!is.null(icc_multinivel_nulo), as.numeric(icc_multinivel_nulo$ICC_adjusted), NA_real_),
      ifelse(!is.null(icc_multinivel_nulo), as.numeric(icc_multinivel_nulo$ICC_unadjusted), NA_real_),
      ifelse(!is.null(icc_multinivel), as.numeric(icc_multinivel$ICC_adjusted), NA_real_),
      ifelse(!is.null(icc_multinivel), as.numeric(icc_multinivel$ICC_unadjusted), NA_real_),
      ifelse(!is.null(modelo_multinivel_nulo), lme4::isSingular(modelo_multinivel_nulo), NA),
      ifelse(!is.null(modelo_multinivel), lme4::isSingular(modelo_multinivel), NA),
      ifelse(!is.null(modelo_multinivel_nulo), AIC(modelo_multinivel_nulo), NA_real_),
      ifelse(!is.null(modelo_multinivel_nulo), BIC(modelo_multinivel_nulo), NA_real_),
      ifelse(!is.null(modelo_multinivel_nulo), as.numeric(logLik(modelo_multinivel_nulo)), NA_real_),
      ifelse(!is.null(modelo_multinivel), AIC(modelo_multinivel), NA_real_),
      ifelse(!is.null(modelo_multinivel), BIC(modelo_multinivel), NA_real_),
      ifelse(!is.null(modelo_multinivel), as.numeric(logLik(modelo_multinivel)), NA_real_)
    )
  )
}

############################################################
# 16. TESTE DE HAUSMAN - DIAGNÓSTICO FE x RE
############################################################

hausman_teste <- NULL
tabela_hausman <- data.frame(
  teste = "Hausman - FE x RE municipal",
  estatistica = NA_real_,
  p_valor = NA_real_,
  metodo = NA_character_,
  observacao = "Teste não estimado"
)

if (
  nrow(base_municipios_controles) > 100 &&
  n_distinct(base_municipios_controles$codigo_municipio_modelo) > 30
) {

  hausman_teste <- tryCatch(
    {
      dados_plm <- base_municipios_controles %>%
        select(
          codigo_municipio_modelo,
          temporalidade_modelo,
          ano_modelo,
          pregao_modelo
        ) %>%
        mutate(codigo_municipio_modelo = as.factor(codigo_municipio_modelo))

      pdata <- plm::pdata.frame(
        dados_plm,
        index = "codigo_municipio_modelo",
        drop.index = FALSE,
        row.names = FALSE
      )

      modelo_plm_fe <- plm::plm(
        temporalidade_modelo ~ ano_modelo + pregao_modelo,
        data = pdata,
        model = "within"
      )

      modelo_plm_re <- plm::plm(
        temporalidade_modelo ~ ano_modelo + pregao_modelo,
        data = pdata,
        model = "random"
      )

      plm::phtest(modelo_plm_fe, modelo_plm_re)
    },
    error = function(e) {
      message("Teste de Hausman não estimado: ", e$message)
      return(e)
    }
  )

  if (inherits(hausman_teste, "htest")) {
    tabela_hausman <- data.frame(
      teste = "Hausman - FE x RE municipal",
      estatistica = unname(hausman_teste$statistic),
      p_valor = hausman_teste$p.value,
      metodo = hausman_teste$method,
      observacao = "Comparação diagnóstica entre FE e RE para os coeficientes comuns: ano e pregão. Variáveis municipais invariantes não entram no FE."
    )
  } else if (inherits(hausman_teste, "error")) {
    tabela_hausman <- data.frame(
      teste = "Hausman - FE x RE municipal",
      estatistica = NA_real_,
      p_valor = NA_real_,
      metodo = NA_character_,
      observacao = hausman_teste$message
    )
  }
}

############################################################
# 17. VIF, BREUSCH-PAGAN E RESET
############################################################

modelo_lm_geral <- lm(
  temporalidade_modelo ~ ano_modelo + municipio_dummy + pregao_modelo,
  data = base_geral
)

modelo_lm_municipal <- lm(
  temporalidade_modelo ~ ano_modelo + pregao_modelo + regiao_modelo,
  data = base_municipios
)

modelo_lm_municipal_controles <- lm(
  temporalidade_modelo ~ ano_modelo + pregao_modelo + regiao_modelo +
    i_gem_inct_z + i_gm_cfa_z + populacao_modelo + pib_per_capta_log_z + idh_z,
  data = base_municipios_controles
)

vif_geral <- tryCatch(
  {
    car::vif(modelo_lm_geral)
  },
  error = function(e) {
    paste("Erro no VIF geral:", e$message)
  }
)

vif_municipal <- tryCatch(
  {
    car::vif(modelo_lm_municipal)
  },
  error = function(e) {
    paste("Erro no VIF municipal:", e$message)
  }
)

vif_municipal_controles <- tryCatch(
  {
    car::vif(modelo_lm_municipal_controles)
  },
  error = function(e) {
    paste("Erro no VIF municipal com controles:", e$message)
  }
)

tabela_vif <- bind_rows(
  vif_para_df(vif_geral, "Modelo geral"),
  vif_para_df(vif_municipal, "Modelo municipal"),
  vif_para_df(vif_municipal_controles, "Modelo municipal com controles")
)

bp_geral <- lmtest::bptest(modelo_lm_geral)
bp_municipal <- lmtest::bptest(modelo_lm_municipal)
bp_municipal_controles <- lmtest::bptest(modelo_lm_municipal_controles)

tabela_breusch_pagan <- bind_rows(
  extrair_teste(bp_geral, "Breusch-Pagan - Modelo Geral"),
  extrair_teste(bp_municipal, "Breusch-Pagan - Modelo Municipal"),
  extrair_teste(bp_municipal_controles, "Breusch-Pagan - Modelo Municipal com Controles")
)

reset_geral <- lmtest::resettest(
  modelo_lm_geral,
  power = 2:3,
  type = "fitted"
)

reset_municipal <- lmtest::resettest(
  modelo_lm_municipal,
  power = 2:3,
  type = "fitted"
)

reset_municipal_controles <- lmtest::resettest(
  modelo_lm_municipal_controles,
  power = 2:3,
  type = "fitted"
)

tabela_reset <- bind_rows(
  extrair_teste(reset_geral, "RESET - Modelo Geral"),
  extrair_teste(reset_municipal, "RESET - Modelo Municipal"),
  extrair_teste(reset_municipal_controles, "RESET - Modelo Municipal com Controles")
)

############################################################
# 17A. SENSIBILIDADE DE FORMA FUNCIONAL - RESET
############################################################

# O RESET original é preservado. As especificações abaixo não têm o objetivo
# de "forçar" um p-valor não significativo, mas verificar se os principais
# achados permanecem estáveis quando a linearidade é relaxada de maneira
# teoricamente plausível.

# Especificação alternativa 1: termos quadráticos para as variáveis contínuas.
modelo_lm_controles_quadratico <- lm(
  temporalidade_modelo ~
    ano_modelo +
    pregao_modelo +
    regiao_modelo +
    i_gem_inct_z + I(i_gem_inct_z^2) +
    i_gm_cfa_z + I(i_gm_cfa_z^2) +
    populacao_modelo +
    pib_per_capta_log_z + I(pib_per_capta_log_z^2) +
    idh_z + I(idh_z^2),
  data = base_municipios_controles
)

# Especificação alternativa 2: interação entre Pregão e faixa populacional.
# Como populacao_modelo é fator, o coeficiente isolado de pregao_modelo passa
# a representar a associação do Pregão na faixa populacional de referência (1).
modelo_lm_controles_interacao <- lm(
  temporalidade_modelo ~
    ano_modelo +
    pregao_modelo * populacao_modelo +
    regiao_modelo +
    i_gem_inct_z +
    i_gm_cfa_z +
    pib_per_capta_log_z +
    idh_z,
  data = base_municipios_controles
)

# Especificação alternativa 3: termos quadráticos + interação.
modelo_lm_controles_completo <- lm(
  temporalidade_modelo ~
    ano_modelo +
    pregao_modelo * populacao_modelo +
    regiao_modelo +
    i_gem_inct_z + I(i_gem_inct_z^2) +
    i_gm_cfa_z + I(i_gm_cfa_z^2) +
    pib_per_capta_log_z + I(pib_per_capta_log_z^2) +
    idh_z + I(idh_z^2),
  data = base_municipios_controles
)

reset_quadratico <- lmtest::resettest(
  modelo_lm_controles_quadratico,
  power = 2:3,
  type = "fitted"
)

reset_interacao <- lmtest::resettest(
  modelo_lm_controles_interacao,
  power = 2:3,
  type = "fitted"
)

reset_completo <- lmtest::resettest(
  modelo_lm_controles_completo,
  power = 2:3,
  type = "fitted"
)

tabela_reset_sensibilidade <- bind_rows(
  extrair_teste(
    reset_municipal_controles,
    "Modelo original com controles"
  ),
  extrair_teste(
    reset_quadratico,
    "Controles + termos quadráticos"
  ),
  extrair_teste(
    reset_interacao,
    "Controles + Pregão x População"
  ),
  extrair_teste(
    reset_completo,
    "Controles + quadráticos + interação"
  )
)

############################################################
# 17B. COMPARAÇÃO DOS PRINCIPAIS COEFICIENTES
############################################################

extrair_coeficiente <- function(modelo, termo, nome_modelo) {
  if (is.null(modelo)) {
    return(
      data.frame(
        modelo = nome_modelo,
        termo = termo,
        estimativa = NA_real_,
        erro_padrao = NA_real_,
        estatistica = NA_real_,
        p_valor = NA_real_
      )
    )
  }

  tab <- tryCatch(
    broom::tidy(modelo),
    error = function(e) NULL
  )

  if (is.null(tab)) {
    return(
      data.frame(
        modelo = nome_modelo,
        termo = termo,
        estimativa = NA_real_,
        erro_padrao = NA_real_,
        estatistica = NA_real_,
        p_valor = NA_real_
      )
    )
  }

  linha <- tab %>% filter(term == termo)

  if (nrow(linha) == 0) {
    return(
      data.frame(
        modelo = nome_modelo,
        termo = termo,
        estimativa = NA_real_,
        erro_padrao = NA_real_,
        estatistica = NA_real_,
        p_valor = NA_real_
      )
    )
  }

  data.frame(
    modelo = nome_modelo,
    termo = termo,
    estimativa = linha$estimate[1],
    erro_padrao = linha$std.error[1],
    estatistica = if ("statistic" %in% names(linha)) linha$statistic[1] else NA_real_,
    p_valor = linha$p.value[1]
  )
}

comparacao_pregao_reset_lm <- bind_rows(
  extrair_coeficiente(
    modelo_lm_municipal_controles,
    "pregao_modelo",
    "LM original com controles"
  ),
  extrair_coeficiente(
    modelo_lm_controles_quadratico,
    "pregao_modelo",
    "LM com termos quadráticos"
  ),
  extrair_coeficiente(
    modelo_lm_controles_interacao,
    "pregao_modelo",
    "LM com Pregão x População (efeito na faixa 1)"
  ),
  extrair_coeficiente(
    modelo_lm_controles_completo,
    "pregao_modelo",
    "LM quadráticos + interação (efeito na faixa 1)"
  )
)

############################################################
# 17C. SENSIBILIDADE NÃO LINEAR COM CLUSTER MUNICIPAL
############################################################

modelo_sensibilidade_cluster <- modelo_seguro_feols(
  temporalidade_modelo ~
    ano_modelo +
    pregao_modelo +
    regiao_modelo +
    i_gem_inct_z + I(i_gem_inct_z^2) +
    i_gm_cfa_z + I(i_gm_cfa_z^2) +
    populacao_modelo +
    pib_per_capta_log_z + I(pib_per_capta_log_z^2) +
    idh_z + I(idh_z^2),
  data = base_municipios_controles,
  cluster = ~ codigo_municipio_modelo,
  nome = "Sensibilidade funcional cluster"
)

modelos_sensibilidade_reset <- list()

if (!is.null(modelo_controles_cluster)) {
  modelos_sensibilidade_reset[["Modelo original clusterizado"]] <- modelo_controles_cluster
}

if (!is.null(modelo_sensibilidade_cluster)) {
  modelos_sensibilidade_reset[["Modelo não linear clusterizado"]] <- modelo_sensibilidade_cluster
}

comparacao_pregao_cluster <- bind_rows(
  extrair_coeficiente(
    modelo_controles_cluster,
    "pregao_modelo",
    "Original clusterizado"
  ),
  extrair_coeficiente(
    modelo_sensibilidade_cluster,
    "pregao_modelo",
    "Não linear clusterizado"
  )
)

############################################################
# 18. ECONOMICIDADE: DESCRITIVA, OUTLIERS E MODELOS
############################################################

desc_economicidade_comparada <- bind_rows(
  descritiva_variavel(base$economicidade_modelo) %>%
    mutate(variavel = "economicidade_modelo") %>%
    select(variavel, everything()),

  descritiva_variavel(base$economicidade_winsor_1) %>%
    mutate(variavel = "economicidade_winsor_1") %>%
    select(variavel, everything()),

  descritiva_variavel(base$economicidade_winsor_5) %>%
    mutate(variavel = "economicidade_winsor_5") %>%
    select(variavel, everything())
)

outliers_econ_menores <- base %>%
  arrange(economicidade_modelo) %>%
  select(
    any_of(c(
      "id_contratacao",
      "ano",
      "ente",
      "cidade",
      "uf",
      "municipio_uf",
      "codigo_municipio_modelo",
      "regiao",
      "pregao",
      "economicidade_modelo"
    ))
  ) %>%
  head(50)

outliers_econ_maiores <- base %>%
  arrange(desc(economicidade_modelo)) %>%
  select(
    any_of(c(
      "id_contratacao",
      "ano",
      "ente",
      "cidade",
      "uf",
      "municipio_uf",
      "codigo_municipio_modelo",
      "regiao",
      "pregao",
      "economicidade_modelo"
    ))
  ) %>%
  head(50)

modelos_economicidade <- list()

base_econ_mun <- base_municipios %>%
  filter(!is.na(economicidade_winsor_1))

base_econ_mun_controles <- base_municipios_controles %>%
  filter(!is.na(economicidade_winsor_1))

modelo_econ_cluster <- modelo_seguro_feols(
  economicidade_winsor_1 ~ ano_modelo + pregao_modelo + regiao_modelo,
  data = base_econ_mun,
  cluster = ~ codigo_municipio_modelo,
  nome = "Economicidade cluster"
)

if (!is.null(modelo_econ_cluster)) {
  modelos_economicidade[["Economicidade cluster municipal"]] <- modelo_econ_cluster
}

modelo_econ_fe <- modelo_seguro_feols(
  economicidade_winsor_1 ~ ano_modelo + pregao_modelo | codigo_municipio_modelo,
  data = base_econ_mun,
  cluster = ~ codigo_municipio_modelo,
  nome = "Economicidade FE"
)

if (!is.null(modelo_econ_fe)) {
  modelos_economicidade[["Economicidade efeitos fixos"]] <- modelo_econ_fe
}

modelo_econ_controles <- modelo_seguro_feols(
  economicidade_winsor_1 ~ ano_modelo + pregao_modelo + regiao_modelo +
    i_gem_inct_z + i_gm_cfa_z + populacao_modelo + pib_per_capta_log_z + idh_z,
  data = base_econ_mun_controles,
  cluster = ~ codigo_municipio_modelo,
  nome = "Economicidade controles cluster"
)

if (!is.null(modelo_econ_controles)) {
  modelos_economicidade[["Economicidade controles cluster municipal"]] <- modelo_econ_controles
}

############################################################
# 19. SALVAR TABELAS EM EXCEL
############################################################

wb <- createWorkbook()

addWorksheet(wb, "01 Validacao Base")
writeData(wb, "01 Validacao Base", validacao_base)

addWorksheet(wb, "02 Colunas Usadas")
writeData(wb, "02 Colunas Usadas", colunas_usadas)

addWorksheet(wb, "03 Missing")
writeData(wb, "03 Missing", missing_variaveis)

addWorksheet(wb, "04 Descritiva Completa")
writeData(wb, "04 Descritiva Completa", descritiva_completa)

addWorksheet(wb, "05 Por Ente")
writeData(wb, "05 Por Ente", tabela_ente)

addWorksheet(wb, "06 Por Regiao")
writeData(wb, "06 Por Regiao", tabela_regiao)

addWorksheet(wb, "07 Por Pregao")
writeData(wb, "07 Por Pregao", tabela_pregao)

addWorksheet(wb, "08 Por Populacao")
writeData(wb, "08 Por Populacao", tabela_populacao)

addWorksheet(wb, "09 Spearman")
writeData(wb, "09 Spearman", as.data.frame(matriz_spearman), rowNames = TRUE)

addWorksheet(wb, "10 Pearson")
writeData(wb, "10 Pearson", as.data.frame(matriz_pearson), rowNames = TRUE)

addWorksheet(wb, "11 Testes Diferenca")
writeData(wb, "11 Testes Diferenca", tabela_testes_diferenca)

addWorksheet(wb, "12 Bases Modelagem")
writeData(wb, "12 Bases Modelagem", diagnostico_bases_modelagem)

addWorksheet(wb, "13 VIF")
writeData(wb, "13 VIF", tabela_vif)

addWorksheet(wb, "14 Breusch Pagan")
writeData(wb, "14 Breusch Pagan", tabela_breusch_pagan)

addWorksheet(wb, "15 RESET")
writeData(wb, "15 RESET", tabela_reset)

addWorksheet(wb, "15B RESET Sensib")
writeData(wb, "15B RESET Sensib", tabela_reset_sensibilidade)

addWorksheet(wb, "15C Pregao RESET")
writeData(wb, "15C Pregao RESET", comparacao_pregao_reset_lm)

addWorksheet(wb, "15D Pregao Cluster")
writeData(wb, "15D Pregao Cluster", comparacao_pregao_cluster)

addWorksheet(wb, "15E Valid Econ")
writeData(wb, "15E Valid Econ", validacao_economicidade)

addWorksheet(wb, "15F Econ Invalidos")
writeData(wb, "15F Econ Invalidos", registros_economicidade_invalidos)

addWorksheet(wb, "16 Hausman")
writeData(wb, "16 Hausman", tabela_hausman)

addWorksheet(wb, "17 Multinivel ICC")
writeData(wb, "17 Multinivel ICC", objeto_para_planilha(diagnostico_multinivel, "Modelo multinível não estimado"))

addWorksheet(wb, "18 VarComp Multinivel")
writeData(wb, "18 VarComp Multinivel", objeto_para_planilha(varcomp_multinivel, "Componentes de variância não disponíveis"))

addWorksheet(wb, "19 Econ Descritiva")
writeData(wb, "19 Econ Descritiva", desc_economicidade_comparada)

addWorksheet(wb, "20 Econ Menores")
writeData(wb, "20 Econ Menores", outliers_econ_menores)

addWorksheet(wb, "21 Econ Maiores")
writeData(wb, "21 Econ Maiores", outliers_econ_maiores)

saveWorkbook(
  wb,
  file.path(pasta_resultados, "01_tabelas_validacao_modelo_DEFESA.xlsx"),
  overwrite = TRUE
)

############################################################
# 20. SALVAR MODELOS
############################################################

salvar_modelos(
  modelos_temporalidade,
  file.path(pasta_resultados, "02_modelos_comparativos_temporalidade.html"),
  file.path(pasta_resultados, "04_sumarios_modelos_temporalidade.txt"),
  "MODELOS COMPARATIVOS - TEMPORALIDADE"
)

salvar_modelos(
  modelos_controles_municipais,
  file.path(pasta_resultados, "02B_modelos_controles_municipais_temporalidade.html"),
  file.path(pasta_resultados, "04B_sumarios_controles_municipais_temporalidade.txt"),
  "MODELOS MUNICIPAIS COM CONTROLES - TEMPORALIDADE"
)

salvar_modelos(
  modelos_sensibilidade_reset,
  file.path(pasta_resultados, "02C_sensibilidade_forma_funcional.html"),
  file.path(pasta_resultados, "04C_sumarios_sensibilidade_forma_funcional.txt"),
  "ANÁLISE DE SENSIBILIDADE DA FORMA FUNCIONAL"
)

salvar_modelos(
  modelos_economicidade,
  file.path(pasta_resultados, "03_modelos_economicidade_complementar.html"),
  file.path(pasta_resultados, "07_sumarios_economicidade.txt"),
  "MODELOS COMPLEMENTARES DE ECONOMICIDADE"
)

sink(file.path(pasta_resultados, "05_modelo_multinivel_icc.txt"))

cat("MODELO MULTINÍVEL - TEMPORALIDADE\n\n")

if (!is.null(modelo_multinivel_nulo)) {
  cat("MODELO NULO\n\n")
  print(summary(modelo_multinivel_nulo))
  cat("\n\nICC - MODELO NULO\n\n")
  print(icc_multinivel_nulo)
} else {
  cat("Modelo multinível nulo não foi estimado.\n\n")
}

if (!is.null(modelo_multinivel)) {
  cat("\n\nMODELO COMPLETO COM CONTROLES MUNICIPAIS\n\n")
  print(summary(modelo_multinivel))

  cat("\n\nICC - MODELO COMPLETO\n\n")
  print(icc_multinivel)

  cat("\n\nCOMPONENTES DE VARIÂNCIA - MODELO COMPLETO\n\n")
  print(varcomp_multinivel)

  cat("\n\nDIAGNÓSTICO MULTINÍVEL\n\n")
  print(diagnostico_multinivel)
} else {
  cat("Modelo multinível completo não foi estimado.\n")
}

sink()

sink(file.path(pasta_resultados, "06_diagnosticos_vif_bp_reset_hausman.txt"))

cat("VIF - MODELO GERAL\n\n")
print(vif_geral)

cat("\n\nVIF - MODELO MUNICIPAL\n\n")
print(vif_municipal)

cat("\n\nVIF - MODELO MUNICIPAL COM CONTROLES\n\n")
print(vif_municipal_controles)

cat("\n\nBREUSCH-PAGAN\n\n")
print(tabela_breusch_pagan)

cat("\n\nRESET - ESPECIFICAÇÕES ORIGINAIS\n\n")
print(tabela_reset)

cat("\n\nRESET - ANÁLISE DE SENSIBILIDADE FUNCIONAL\n\n")
print(tabela_reset_sensibilidade)

cat("\n\nCOMPARAÇÃO DO COEFICIENTE DO PREGÃO - LM\n\n")
print(comparacao_pregao_reset_lm)

cat("\n\nCOMPARAÇÃO DO COEFICIENTE DO PREGÃO - CLUSTER MUNICIPAL\n\n")
print(comparacao_pregao_cluster)

cat("\n\nVALIDAÇÃO DA ECONOMICIDADE\n\n")
print(validacao_economicidade)

cat("\n\nHAUSMAN\n\n")
print(tabela_hausman)

sink()

############################################################
# 21. GRÁFICOS
############################################################

ggsave(
  file.path(pasta_resultados, "08_histograma_temporalidade.png"),
  ggplot(base, aes(x = temporalidade_modelo)) +
    geom_histogram(bins = 100) +
    labs(
      title = "Distribuição da Temporalidade",
      x = "Temporalidade",
      y = "Frequência"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "09_histograma_temporalidade_log.png"),
  ggplot(base, aes(x = temporalidade_log)) +
    geom_histogram(bins = 100) +
    labs(
      title = "Distribuição do log(1 + Temporalidade)",
      x = "log(1 + Temporalidade)",
      y = "Frequência"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "10_boxplot_temporalidade_pregao.png"),
  ggplot(
    base %>% filter(pregao_modelo %in% c(0, 1)),
    aes(x = as.factor(pregao_modelo), y = temporalidade_modelo)
  ) +
    geom_boxplot(outlier.alpha = 0.1) +
    labs(
      title = "Temporalidade por Pregão",
      x = "Pregão: 0 = Não; 1 = Sim",
      y = "Temporalidade"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "11_boxplot_temporalidade_ente.png"),
  ggplot(
    base %>% filter(municipio_dummy %in% c(0, 1)),
    aes(x = as.factor(municipio_dummy), y = temporalidade_modelo)
  ) +
    geom_boxplot(outlier.alpha = 0.1) +
    labs(
      title = "Temporalidade por Ente",
      x = "0 = União; 1 = Município",
      y = "Temporalidade"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "12_boxplot_temporalidade_regiao.png"),
  ggplot(
    base %>% filter(municipio_dummy == 1, !is.na(regiao_modelo)),
    aes(x = regiao_modelo, y = temporalidade_modelo)
  ) +
    geom_boxplot(outlier.alpha = 0.1) +
    labs(
      title = "Temporalidade por Região",
      x = "Região",
      y = "Temporalidade"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "13_boxplot_temporalidade_populacao.png"),
  ggplot(
    base %>% filter(municipio_dummy == 1, !is.na(populacao_modelo)),
    aes(x = populacao_modelo, y = temporalidade_modelo)
  ) +
    geom_boxplot(outlier.alpha = 0.1) +
    labs(
      title = "Temporalidade por Faixa Populacional",
      x = "Faixa populacional",
      y = "Temporalidade"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "14_histograma_economicidade_original.png"),
  ggplot(base, aes(x = economicidade_modelo)) +
    geom_histogram(bins = 100) +
    labs(
      title = "Distribuição da Economicidade Original",
      x = "Economicidade",
      y = "Frequência"
    ),
  width = 10,
  height = 6
)

ggsave(
  file.path(pasta_resultados, "15_histograma_economicidade_winsor.png"),
  ggplot(base, aes(x = economicidade_winsor_1)) +
    geom_histogram(bins = 100) +
    labs(
      title = "Distribuição da Economicidade Winsorizada a 1%",
      x = "Economicidade Winsorizada",
      y = "Frequência"
    ),
  width = 10,
  height = 6
)

############################################################
# 22. RELATÓRIO FINAL
############################################################

relatorio <- c(
  "RELATÓRIO DE VALIDAÇÃO FINAL DOS MODELOS - PNCP - VERSÃO DEFESA",
  "",
  paste0("Arquivo analisado: ", arquivo),
  paste0("Observações totais: ", nrow(base)),
  paste0("Variáveis totais: ", ncol(base)),
  "",
  "1. Estatística descritiva",
  "Foram geradas estatísticas descritivas completas, incluindo n, média, mediana, desvio padrão, mínimo, máximo, percentis, assimetria e curtose.",
  "",
  "2. Tabelas por grupos",
  "Foram geradas tabelas por União/Municípios, Região, Pregão/não Pregão e faixa populacional.",
  "",
  "3. Correlação",
  "Foi calculada matriz de correlação de Spearman como principal. A matriz de Pearson foi gerada como complemento.",
  "",
  "4. Testes de diferença",
  "Foram realizados testes Mann-Whitney para União versus Municípios e Pregão versus não Pregão.",
  "Foram realizados testes Kruskal-Wallis para Região, Ano e Faixa Populacional.",
  "",
  "5. Diagnósticos econométricos",
  "Foram realizados VIF, Breusch-Pagan, RESET e teste de Hausman diagnóstico para FE x RE.",
  "Como o RESET indicou possível inadequação da forma funcional das especificações lineares iniciais, foram estimadas análises adicionais de sensibilidade com termos quadráticos para as variáveis contínuas e interação entre Pregão e faixa populacional.",
  "Também foi estimado modelo não linear com erros clusterizados por município, e a estabilidade do coeficiente do Pregão foi comparada entre as especificações original e alternativa.",
  "",
  "6. Modelos comparativos",
  "Foram estimados modelos OLS robustos, modelos com cluster, efeitos fixos municipais, robustez com log e robustez com winsorização.",
  "",
  "7. Controles municipais adicionados",
  "O i_GeM.INCT substitui o antigo i_EGM. O i_GM.CFA foi preservado. Ambos foram padronizados por z-score na base municipal.",
  "A faixa populacional foi tratada como variável categórica. O PIB per capita foi convertido para log(1 + PIB per capita) e padronizado por z-score. O IDH foi padronizado por z-score.",
  "Os controles municipais foram usados em modelos municipais complementares e no modelo multinível.",
  "",
  "8. Multinível",
  "Foram estimados, quando possível, um modelo multinível nulo e um modelo multinível completo com controles municipais. O ICC foi calculado para avaliar a proporção da variância atribuível ao nível municipal.",
  "",
  "9. Economicidade",
  "A Economicidade foi tratada como análise complementar. A variável utilizada nos modelos foi recalculada a partir dos valores estimado e homologado.",
  "Foram considerados válidos somente registros com valor estimado estritamente positivo, valor homologado não negativo e valor homologado não superior ao valor estimado.",
  "Registros incompatíveis com essas condições foram preservados na base geral, mas classificados como ausentes apenas para fins da variável Economicidade.",
  "Foram geradas tabela de auditoria dos registros inválidos, estatísticas descritivas, winsorização e modelos complementares.",
  "",
  "10. Observação metodológica importante",
  "As variáveis municipais agregadas, por serem em regra invariantes no tempo dentro do município, não são estimadas diretamente no modelo de efeitos fixos municipal. Elas são exploradas nos modelos municipais com cluster e no modelo multinível.",
  "",
  "Arquivos principais:",
  "00_lista_variaveis_base.xlsx",
  "00_colunas_usadas_pelo_script.xlsx",
  "01_tabelas_validacao_modelo_DEFESA.xlsx",
  "02_modelos_comparativos_temporalidade.html",
  "02B_modelos_controles_municipais_temporalidade.html",
  "02C_sensibilidade_forma_funcional.html",
  "03_modelos_economicidade_complementar.html",
  "04_sumarios_modelos_temporalidade.txt",
  "04B_sumarios_controles_municipais_temporalidade.txt",
  "04C_sumarios_sensibilidade_forma_funcional.txt",
  "05_modelo_multinivel_icc.txt",
  "06_diagnosticos_vif_bp_reset_hausman.txt",
  "07_sumarios_economicidade.txt",
  "",
  paste0("Resultados salvos em: ", pasta_resultados)
)

writeLines(
  relatorio,
  file.path(pasta_resultados, "16_relatorio_validacao_modelos_DEFESA.txt")
)

############################################################
# 23. MENSAGEM FINAL
############################################################

cat("\nValidação final concluída com sucesso.\n")
cat("Resultados salvos em:\n")
cat(pasta_resultados, "\n")
