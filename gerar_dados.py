#gerando os exemplos de dados.

#importanto as bibliotecas
#'os' é uma pasta que ja existem em python, e 'pandas' é uma biblioteca que precisa ser instalada
#o 'os' fala com os arquivos do computador, e o 'pandas' é uma biblioteca que trabalha com planilhas
#o 'os' a gente vai usar pra criar a pasta "dados"
import os
import pandas as pd

#criando a pasta
#exist_ok=True significa que se a pasta ja existir, não vai dar erro
#makedirs é o comando que cria a pasta
os.makedirs("dados", exist_ok=True)

#simulando dados de marketing por exemplo, trabalhando com dicionarios e listas.

#obs todas as linhas e colunas precisam ter o mesmo tamanho, caso contrario vai dar erro
dados_marketing = {
    "Data": ["2026-02-12", "2026-04-28", "2026-06-15"],
    "Descrição": ["Evento de lançamento", "Campanha de marketing", "Promoção de vendas"],
    "Valor": [1000.00, 2000.00, 2500.50]
}

#agora será transformado em tabelas(DataFrame) e salvo com (to_excel) sera transformado em uma planilha no excel.
#pd = o apelido criado para utilizar a biblioteca pandas

df_marketing = pd.DataFrame(dados_marketing)
df_marketing.to_excel("dados/dados_marketing.xlsx", index=False)
print("Planilha de marketing gerada com sucesso!" )

#criando as outras planilhas

#planilha de rh

dados_rh = {
    "Data de Pagamento": ["2026-01-12", "2026-02-20", "2026-03-25"],
    "Funcionário": ["João Carlos", "Maria Ackerman", "Joaquim Cardinali"],
    "Salário": [5000.00, 7000.00, 3000.00]
}

#dados/dados_rh.xlsx indica que sera salvo dentro da pasta dados, com o nome "dados_rh" no modelo moderno do Excel.
#ja index=False significa que não vai salvar o index da tabela, que é a primeira coluna com os numeros 0,1,2,3...
df_rh = pd.DataFrame(dados_rh)
df_rh.to_excel("dados/dados_rh.xlsx", index=False)
print("Planilha de RH gerada com sucesso!" )

dados_ti = {
    "Data de Início": ["2026-01-01", "2026-02-15", "2026-03-10"],
    "Projetos": ["Automatização de Planilhas", "Controle de Estoque", "Controle de vendas"],
    "Valor gasto": [1200.00, 1000.00, 1000.00]
}

df_ti = pd.DataFrame(dados_ti)
df_ti.to_excel("dados/dados_ti.xlsx", index=False)
print("Planilha de TI gerada com sucesso!" )

#Diquinha de organização: a pasta dadas é criada a partir de onde foi rodada, ou seja para mantê-la dentro da pasta project
#basta roda-la no terminal e garantir q esteja na pasta project com "cd project" e depois rodar o comando "python gerar_dados.py"