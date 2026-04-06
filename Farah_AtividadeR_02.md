1 - Criar script que confira para que pasta o projeto está apontando e, caso a pasta não exista, crie a pasta; e caso, a pasta já exista configure para a pasta de trabalho correta.

# Definir caminho
pasta <- "C:/Users/70206995105/Desktop/FARAH"

# Criar pasta se não existir
if (!dir.exists(pasta)) {
  dir.create(pasta, recursive = TRUE)
  cat("Pasta FARAH criada!\n")
} else {
  cat("A pasta FARAH já existe.\n")
}

# Criar segunda pasta
pasta2 <- "C:/Users/70206995105/Desktop/FARAH/FARAH_2"

if (!dir.exists(pasta2)) {
  dir.create(pasta2, recursive = TRUE)
  cat("Pasta FARAH_2 criada!\n")
}

# Definir diretório de trabalho
setwd(pasta)
getwd()

2 - Construção de um prompt para buscar e esclarecer erros em um script R

Language Code: R -> Informa a IA que o código está em R. 
Role: R programmer -> Solicita que a IA faça um papel de programador de R. 
Task: explain the error -> O comando é explicar o erro
Product: script explained line to line -> o produto gerado terá que ser o erro explicado linha por linha.

3 - Propor o else para o script abaixo:

for (pkg in required_packages) {
  if (!require(pkg, character.only = TRUE)) {
    install.packages(pkg, dependencies = TRUE)
    library(pkg, character.only = TRUE)
  }
}

# Adicionando o ELSE

install.packages("googledrive")
install.packages("tidyverse")
install.packages("googlesheets4")

library(googledrive)
library(tidyverse)
library(googlesheets4)

required_packages <- c("googledrive", "tidyverse", "googlesheets4")

for (pkg in required_packages) {
  
  if (!require(pkg, character.only = TRUE)) {
    
    install.packages(pkg, dependencies = TRUE)
    library(pkg, character.only = TRUE)
    cat("Pacote instalado e carregado:", pkg, "\n")
    
  } else {
    
    cat("Pacote já estava instalado:", pkg, "\n")
    
  }
  
}

4 - Refatorar o script de forma tal que o CRUD que funcione de forma modular

## Aqui foi feito um script para execução do CRUD baseado nas anotações em sala de aula e ajuda da IA (chatGPT) para realização da atividade. 

# CRUD

drive_auth()
drive_deauth()
googledrive::drive_auth(cache = FALSE)
pasta_projeto <- drive_mkdir("ProjetoCRUD_R")
project_folder <- as_id(pasta_projeto$id)
drive_ls()
project_folder <- as_id("1tNibVKoOoV_LeYFrTTyezpfbiYRLsR6P")

nome_pasta <- "ProjetoCRUD_R"

pasta <- drive_ls() |> 
  subset(name == nome_pasta)

if(nrow(pasta) == 0){
  pasta <- drive_mkdir(nome_pasta)
  cat("Pasta criada no Drive\n")
} else{
  cat("Pasta já existe\n")
}

project_folder <- as_id(pasta$id[1])

executar_seguro <- function(expr, msg){
  tryCatch(
    expr,
    error = function(e){
      cat("✗", msg, ":", e$message, "\n")
      return(NULL)
    }
  )
}

#Buscar arquivo no drive

buscar_arquivo_drive <- function(project_folder, nome_arquivo){
  arquivos <- drive_ls(project_folder)
  arquivo <- arquivos[grep(nome_arquivo, arquivos$name, ignore.case = TRUE), ]
  
  if(nrow(arquivo) == 0){
    cat("✗ Arquivo não encontrado:", nome_arquivo, "\n")
    return(NULL)
  }
  
  return(arquivo[1, ])
}

# Salvar conteúdo em arquivo temporário

salvar_temp <- function(conteudo){
  temp_file <- tempfile()
  extensao <- ".txt"
  
  if(is.character(conteudo)){
    writeLines(conteudo, temp_file)
    extensao <- ".txt"
    
  } else if(is.data.frame(conteudo)){
    write.csv(conteudo, temp_file, row.names = FALSE)
    extensao <- ".csv"
    
  } else{
    saveRDS(conteudo, temp_file)
    extensao <- ".rds"
  }
  
  return(list(path = temp_file, ext = extensao))
}

# Ler artquivo temporário 

ler_temp <- function(temp_file, nome){
  if(grepl("\\.csv$", nome)){
    read.csv(temp_file)
  } else if(grepl("\\.rds$", nome)){
    readRDS(temp_file)
  } else{
    readLines(temp_file)
  }
}

## FAZER O CÓDIGO FUNCIONAR 

# CRIAR O ARQUIVO
install.packages("officer")
library(officer)
project_folder <- as_id("1KZVz9IMpkAzUbYn2vUQADQ_UJ5l1eDd3")
salvar_temp <- function(conteudo){
  temp_file <- tempfile()
  
  # TEXTO → TXT
  if(is.character(conteudo)){
    writeLines(conteudo, temp_file)
    extensao <- ".txt"
    
    # DATAFRAME → CSV
  } else if(is.data.frame(conteudo)){
    write.csv(conteudo, temp_file, row.names = FALSE)
    extensao <- ".csv"
    
    # NOVO: DOCUMENTO WORD → DOCX
  } else if(inherits(conteudo, "docx_text")){
    
    temp_file <- tempfile(fileext = ".docx")
    
    doc <- read_docx()
    doc <- body_add_par(doc, conteudo$text)
    print(doc, target = temp_file)
    
    extensao <- ".docx"
    
    # OUTROS → RDS
  } else{
    saveRDS(conteudo, temp_file)
    extensao <- ".rds"
  }
  
  return(list(path = temp_file, ext = extensao))
}

criar_docx <- function(texto){
  structure(list(text = texto), class = "docx_text")
}

conteudo_word <- criar_docx("Este arquivo foi criado pelo R e enviado ao Google Drive!")

criar_arquivo(project_folder, "meu_documento", conteudo_word)

## LER O ARQUIVO

ler_docx_drive <- function(project_folder, nome_arquivo){
  executar_seguro({
    
    # procurar arquivo
    arquivo <- buscar_arquivo_drive(project_folder, nome_arquivo)
    if(is.null(arquivo)) return(NULL)
    
    # baixar temporariamente
    temp_file <- tempfile(fileext = ".docx")
    drive_download(arquivo$id, path = temp_file, overwrite = TRUE)
    
    # ler docx
    doc <- read_docx(temp_file)
    texto <- docx_summary(doc)$text
    
    unlink(temp_file)
    
    cat("✓ Documento lido com sucesso\n")
    return(texto)
    
  }, "Erro ao ler DOCX")
}
ler_docx_drive(project_folder, "meu_documento")

# SUBSTITUIR O ARQUIVO CRIADO PARA UM ARQUIVO NOVO ATUALIZADO
atualizar_docx_drive <- function(project_folder, nome_arquivo, novo_texto){
  executar_seguro({
    
    arquivo <- buscar_arquivo_drive(project_folder, nome_arquivo)
    if(is.null(arquivo)) return(NULL)
    
    # criar novo docx temporário
    temp_file <- tempfile(fileext = ".docx")
    
    doc <- read_docx()
    doc <- body_add_par(doc, novo_texto)
    print(doc, target = temp_file)
    
    # atualizar no Drive
    drive_update(
      file  = arquivo$id,
      media = temp_file
    )
    
    unlink(temp_file)
    
    cat("✓ Documento atualizado\n")
    
  }, "Erro ao atualizar DOCX")
}

atualizar_docx_drive(
  project_folder,
  "meu_documento",
  "Este texto foi atualizado pelo R 🚀"
)

# READ
ler_docx_drive(project_folder, "meu_documento")

# UPDATE
atualizar_docx_drive(
  project_folder,
  "meu_documento",
  "Versão FINAL do documento criada pelo R."
)

# READ novamente
ler_docx_drive(project_folder, "meu_documento")

## NÃO FOI TESTADO A FUNÇÃO DE DELETAR PARA QUE EU NÃO PERCA O DOCUEMENTO. 

