# Configurações gerais do evento e análise

# Capacidade por eixo (ingresso)
# Eixo 1 e Eixo 5 compartilham o mesmo ingresso e têm 40 vagas no total
CAPACIDADE_EIXOS = {
    "Eixo 1 e 5": 40,
    "Eixo 2": 20,
    "Eixo 3": 20,
    "Eixo 4": 20,
    "Eixo 6": 20,
}

# Domínios de e-mail considerados "sociedade civil" (não governo)
DOMINIOS_SOCIEDADE_CIVIL = [
    "gmail.com",
    "googlemail.com",
    "outlook.com",
    "outlook.com.br",
    "hotmail.com",
    "hotmail.com.br",
    "live.com",
    "live.com.br",
    "yahoo.com",
    "yahoo.com.br",
    "icloud.com",
    "me.com",
    "mac.com",
    "protonmail.com",
    "proton.me",
    "bol.com.br",
    "uol.com.br",
    "terra.com.br",
    "ig.com.br",
    "globo.com",
    "r7.com",
]

# Caminho para o arquivo de dados
# Coloque a planilha do Sympla nesta pasta com qualquer nome .xlsx ou .csv
PASTA_DADOS = "dados"

# Arquivos de saída
ARQUIVO_RELATORIO = "relatorio_inscritos.txt"
ARQUIVO_PLANILHA = "relatorio_inscritos.xlsx"

# Colunas da planilha Sympla (cabeçalhos reais confirmados)
COLUNA_INGRESSO = "Tipo de ingresso"
COLUNA_EMAIL = "Email"
COLUNA_NOME = "Nome"
COLUNA_SOBRENOME = "Sobrenome"
COLUNA_PAGAMENTO = "Estado de pagamento"

# Valores do campo Estado de pagamento
PAGAMENTO_APROVADO = "Aprovado"
PAGAMENTO_CANCELADO = "Cancelado"

# Coluna de tipo de representação (selecionada pelo inscrito no Sympla)
COLUNA_REPRESENTACAO = "Tipo de Representação"

# Colunas de perfil sociodemográfico
COLUNA_SEXO = "Sexo"
COLUNA_ORIENTACAO = "Orientação sexual"
COLUNA_RACA = "Raça/Etnia"
COLUNA_PCD = "Você é uma pessoa com deficiência?"
COLUNA_PCD_TIPO = 'Caso tenha marcado "Sim", informe qual tipo de deficiência:'
COLUNA_PCD_AUXILIO = "Caso necessite de auxílio, informe no campo abaixo:"

# Valor que indica pessoa com deficiência
PCD_SIM = "Sim"
