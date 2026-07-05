## - Code by: JEAN SOTO - jcsbarbosa@paschoalotto.com.br

#############################
## INSTALAR PACOTES
#############################

# Execute apenas uma vez

# install.packages("readxl")
# install.packages("openxlsx")
# install.packages("ggplot2")
# install.packages("dplyr")
# install.packages("stringr")
# install.packages("scales")

#############################
## BIBLIOTECAS
#############################

library(readxl)
library(openxlsx)
library(ggplot2)
library(dplyr)
library(stringr)
library(scales)

##############################################################
## CONFIGURAÇÕES
##############################################################

# Caminho completo da planilha -> define onde esta o arquivo para analisar

arquivo_entrada <-
  ""

##############################################################

# Nome da aba

aba <- ""

##############################################################

# Nome do novo arquivo -> COLOCAR NOME DO ARQUIVO COM EXTENSÃO

nome_arquivo_saida <-
  ""

##############################################################
#Lista de graficos, aqui ? onde o codigo vai pegar as colunas e cruzar os dados 
#para montar os graficos e dashboard
################################################################################

graficos <- c(
  
  #"TMA;TSF IDEAL",
  
  #"HC;TMA",
  
  #"Volume;TMA",
  
  #"Fila;HC"
  
)

##############################################################
## NÃO ALTERAR DAQUI PARA BAIXO
##############################################################

# Pasta onde ser? salvo o novo Excel

pasta_saida <- dirname(arquivo_entrada)

arquivo_saida <-
  file.path(
    pasta_saida,
    nome_arquivo_saida
  )

##############################################################
## LEITURA DA PLANILHA
##############################################################

cat("--------------------------------------\n")
cat("Lendo planilha...\n")
cat("--------------------------------------\n")

dados <- read_excel(
  
  path = arquivo_entrada,
  
  sheet = aba
  
)

##############################################################
## VALIDAÇÕES
##############################################################

if(nrow(dados)==0){
  
  stop("A planilha est? vazia.")
  
}

if(ncol(dados)==0){
  
  stop("Nenhuma coluna encontrada.")
  
}

##############################################################
## LIMPEZA DOS NOMES DAS COLUNAS
##############################################################

names(dados) <-
  
  str_trim(
    
    names(dados)
    
  )

##############################################################
## CRIA O ARQUIVO EXCEL
##############################################################

wb <- createWorkbook()

addWorksheet(
  
  wb,
  
  "Dados"
  
)

addWorksheet(
  
  wb,
  
  "Dashboard"
  
)

##############################################################
## ESCREVE A BASE
##############################################################

writeData(
  
  wb,
  
  sheet="Dados",
  
  dados
  
)

##############################################################
## ESTILOS
##############################################################

estilo_titulo <-
  
  createStyle(
    
    fontSize=18,
    
    textDecoration="bold",
    
    fontColour="white",
    
    fgFill="#0B5394",
    
    halign="center",
    
    valign="center"
    
  )

##############################################################

estilo_subtitulo <-
  
  createStyle(
    
    fontSize=12,
    
    textDecoration="bold",
    
    fgFill="#D9EAD3",
    
    border="TopBottomLeftRight"
    
  )

##############################################################

estilo_numero <-
  
  createStyle(
    
    numFmt="#,##0.00",
    
    border="TopBottomLeftRight"
    
  )

##############################################################
## TÍTULO
##############################################################

writeData(
  
  wb,
  
  "Dashboard",
  
  "DASHBOARD AUTOM?TICO",
  
  startRow=1,
  
  startCol=2
  
)

mergeCells(
  
  wb,
  
  "Dashboard",
  
  cols=2:8,
  
  rows=1
  
)

addStyle(
  
  wb,
  
  "Dashboard",
  
  estilo_titulo,
  
  rows=1,
  
  cols=2,
  
  gridExpand=TRUE
  
)

##############################################################
## KPI INICIAL
##############################################################

writeData(
  
  wb,
  
  "Dashboard",
  
  "Quantidade de Registros",
  
  startRow=3,
  
  startCol=2
  
)

writeData(
  
  wb,
  
  "Dashboard",
  
  nrow(dados),
  
  startRow=4,
  
  startCol=2
  
)

addStyle(
  
  wb,
  
  "Dashboard",
  
  estilo_subtitulo,
  
  rows=3,
  
  cols=2
  
)

##############################################################
## IDENTIFICA COLUNAS NUMERICAS
##############################################################

colunas_numericas <-
  
  names(dados)[
    
    sapply(
      
      dados,
      
      is.numeric
      
    )
    
  ]

##############################################################
## CRIA PASTA TEMPORARIA PARA GRAFICOS
##############################################################

pasta_graficos <-
  
  file.path(
    
    tempdir(),
    
    "graficos_dashboard"
    
  )

if(!dir.exists(pasta_graficos)){
  
  dir.create(
    
    pasta_graficos,
    
    recursive=TRUE
    
  )
  
}

##############################################################
## LISTA PARA GUARDAR IMAGENS
##############################################################

lista_imagens <- list()

cat("--------------------------------------\n")
cat("Calculando indicadores...\n")
cat("--------------------------------------\n")

##############################################################
## LINHA ONDE COME?AR? A TABELA DE KPIs
##############################################################

linha_kpi <- 7

##############################################################
## CABE?ALHO
##############################################################

writeData(
  wb,
  "Dashboard",
  data.frame(
    Indicador="Indicador",
    Valor="Valor"
  ),
  startRow=linha_kpi,
  startCol=2
)

addStyle(
  wb,
  "Dashboard",
  estilo_subtitulo,
  rows=linha_kpi,
  cols=2:3,
  gridExpand=TRUE
)

linha_kpi <- linha_kpi + 1

##############################################################
## TOTAL DE COLUNAS
##############################################################

writeData(
  wb,
  "Dashboard",
  "Quantidade de Colunas",
  startRow=linha_kpi,
  startCol=2
)

writeData(
  wb,
  "Dashboard",
  ncol(dados),
  startRow=linha_kpi,
  startCol=3
)

linha_kpi <- linha_kpi + 1

##############################################################
## COLUNAS NUM?RICAS
##############################################################

writeData(
  wb,
  "Dashboard",
  "Colunas Num?ricas",
  startRow=linha_kpi,
  startCol=2
)

writeData(
  wb,
  "Dashboard",
  length(colunas_numericas),
  startRow=linha_kpi,
  startCol=3
)

linha_kpi <- linha_kpi + 2

##############################################################
## KPIs PARA TODAS AS COLUNAS NUM?RICAS
##############################################################

for(coluna in colunas_numericas){
  
  vetor <- dados[[coluna]]
  
  soma <- sum(vetor, na.rm=TRUE)
  
  media <- mean(vetor, na.rm=TRUE)
  
  minimo <- min(vetor, na.rm=TRUE)
  
  maximo <- max(vetor, na.rm=TRUE)
  
  writeData(
    wb,
    "Dashboard",
    paste("Soma", coluna),
    startRow=linha_kpi,
    startCol=2
  )
  
  writeData(
    wb,
    "Dashboard",
    soma,
    startRow=linha_kpi,
    startCol=3
  )
  
  linha_kpi <- linha_kpi + 1
  
  writeData(
    wb,
    "Dashboard",
    paste("M?dia", coluna),
    startRow=linha_kpi,
    startCol=2
  )
  
  writeData(
    wb,
    "Dashboard",
    media,
    startRow=linha_kpi,
    startCol=3
  )
  
  linha_kpi <- linha_kpi + 1
  
  writeData(
    wb,
    "Dashboard",
    paste("M?nimo", coluna),
    startRow=linha_kpi,
    startCol=2
  )
  
  writeData(
    wb,
    "Dashboard",
    minimo,
    startRow=linha_kpi,
    startCol=3
  )
  
  linha_kpi <- linha_kpi + 1
  
  writeData(
    wb,
    "Dashboard",
    paste("M?ximo", coluna),
    startRow=linha_kpi,
    startCol=2
  )
  
  writeData(
    wb,
    "Dashboard",
    maximo,
    startRow=linha_kpi,
    startCol=3
  )
  
  linha_kpi <- linha_kpi + 2
  
}

##############################################################
## AJUSTAR LARGURA DAS COLUNAS
##############################################################

setColWidths(
  wb,
  "Dashboard",
  cols=2,
  widths=35
)

setColWidths(
  wb,
  "Dashboard",
  cols=3,
  widths=18
)

##############################################################
## APLICAR FORMATO NUM?RICO
##############################################################

addStyle(
  wb,
  "Dashboard",
  estilo_numero,
  rows=8:(linha_kpi+100),
  cols=3,
  gridExpand=TRUE,
  stack=TRUE
)

##############################################################
## PREPARAR POSI??O DOS GR?FICOS
##############################################################

linha_grafico <- 5

coluna_grafico <- 6

##############################################################
## CONTADOR
##############################################################

contador_grafico <- 1

cat("KPIs calculados com sucesso.\n")

cat("--------------------------------------\n")
cat("Gerando gr?ficos...\n")
cat("--------------------------------------\n")

##############################################################
## FUN??O PARA LIMPAR NOMES
##############################################################

limpar_nome <- function(x){
  x <- trimws(x)
  return(x)
}

##############################################################
## LOOP DOS GR?FICOS
##############################################################

for(i in seq_along(graficos)){
  
  par <- strsplit(graficos[i], ";")[[1]]
  
  if(length(par) != 2){
    warning(paste("Formato inv?lido:", graficos[i]))
    next
  }
  
  x_col <- limpar_nome(par[1])
  y_col <- limpar_nome(par[2])
  
  ##########################################################
  ## VALIDA??O DAS COLUNAS
  ##########################################################
  
  if(!(x_col %in% names(dados))){
    
    warning(paste("Coluna X n?o existe:", x_col))
    next
  }
  
  if(!(y_col %in% names(dados))){
    
    warning(paste("Coluna Y n?o existe:", y_col))
    next
  }
  
  ##########################################################
  ## VERIFICAR SE ? NUM?RICO
  ##########################################################
  
  if(!is.numeric(dados[[y_col]])){
    
    warning(paste("Coluna Y n?o ? num?rica:", y_col))
    next
  }
  
  ##########################################################
  ## CRIAR DATAFRAME AUXILIAR (AGRUPAMENTO AUTOM?TICO)
  ##########################################################
  
  df_temp <- dados %>%
    group_by(.data[[x_col]]) %>%
    summarise(
      valor = sum(.data[[y_col]], na.rm = TRUE)
    ) %>%
    arrange(.data[[x_col]])
  
  ##########################################################
  ## CRIAR GR?FICO
  ##########################################################
  
  grafico <- ggplot(df_temp, aes(
    x = .data[[x_col]],
    y = valor,
    group = 1
  )) +
    geom_line(color = "#1F4E79", linewidth = 1) +
    geom_point(color = "#1F4E79", size = 2) +
    theme_minimal(base_size = 12) +
    labs(
      title = paste(y_col, "x", x_col),
      x = x_col,
      y = y_col
    ) +
    theme(
      plot.title = element_text(
        face = "bold",
        hjust = 0.5
      )
    )
  
  ##########################################################
  ## SALVAR GR?FICO COMO PNG
  ##########################################################
  
  nome_arquivo <- paste0(
    "grafico_",
    i,
    ".png"
  )
  
  caminho_png <- file.path(
    pasta_saida,
    nome_arquivo
  )
  
  ggsave(
    filename = caminho_png,
    plot = grafico,
    width = 8,
    height = 4,
    dpi = 300
  )
  
  ##########################################################
  ## ARMAZENAR PARA USO NO EXCEL
  ##########################################################
  
  lista_imagens[[i]] <- caminho_png
  
  ##########################################################
  ## MENSAGEM
  ##########################################################
  
  cat("Gr?fico gerado:", nome_arquivo, "\n")
}

##############################################################
cat("Todos os gr?ficos foram gerados.\n")

cat("--------------------------------------\n")
cat("Montando dashboard no Excel...\n")
cat("--------------------------------------\n")

##############################################################
## POSI??ES INICIAIS DO DASHBOARD
##############################################################

linha_inicio <- 3
col_inicio <- 2

linha_atual <- 12
col_atual <- 2

##############################################################
## T?TULO PRINCIPAL (REFOR?O VISUAL)
##############################################################

writeData(
  wb,
  "Dashboard",
  "VIS?O ANAL?TICA - DASHBOARD",
  startRow = linha_inicio,
  startCol = col_inicio
)

##############################################################
## ORGANIZA??O DOS GR?FICOS
##############################################################

contador <- 1

for(img in lista_imagens){
  
  if(is.null(img) || !file.exists(img)){
    next
  }
  
  ##########################################################
  ## INSERIR IMAGEM NO EXCEL
  ##########################################################
  
  insertImage(
    wb,
    sheet = "Dashboard",
    file = img,
    startRow = linha_atual,
    startCol = col_atual,
    width = 8,
    height = 4
  )
  
  ##########################################################
  ## AJUSTE DE POSI??O (LAYOUT EM COLUNAS)
  ##########################################################
  
  col_atual <- col_atual + 9
  
  ##########################################################
  ## QUEBRA DE LINHA A CADA 2 GR?FICOS
  ##########################################################
  
  if(contador %% 2 == 0){
    linha_atual <- linha_atual + 22
    col_atual <- 2
  }
  
  contador <- contador + 1
}

##############################################################
## AJUSTE FINAL DE COLUNAS
##############################################################

setColWidths(
  wb,
  "Dashboard",
  cols = 1:10,
  widths = "auto"
)

##############################################################
## AJUSTE VISUAL DO DASHBOARD
##############################################################

writeData(
  wb,
  "Dashboard",
  "Atualizado automaticamente via R",
  startRow = linha_atual + 5,
  startCol = 2
)

##############################################################
## LOG FINAL
##############################################################

cat("Dashboard montado com sucesso.\n")

cat("--------------------------------------\n")
cat("Finalizando e salvando arquivo...\n")
cat("--------------------------------------\n")

##############################################################
## SALVAR ARQUIVO EXCEL FINAL
##############################################################

saveWorkbook(
  wb,
  file = arquivo_saida,
  overwrite = TRUE
)

##############################################################
## LIMPEZA DE ARQUIVOS TEMPOR?RIOS (PNG)
##############################################################

if(exists("lista_imagens")){
  
  for(img in lista_imagens){
    
    if(!is.null(img) && file.exists(img)){
      file.remove(img)
    }
    
  }
  
}

##############################################################
## MENSAGEM FINAL
##############################################################

cat("\n")
cat("=================================================\n")
cat(" DASHBOARD GERADO COM SUCESSO!\n")
cat("=================================================\n")
cat("\nArquivo salvo em:\n")
cat(arquivo_saida)
cat("\n")
cat("=================================================\n")

##############################################################
## ALERTA DE FINALIZA??O
##############################################################

message("Processo conclu?do.")