#iniciando a automatização

import pandas as pd

#primeiramente, ler as planilhas com pd.read_excel e armazenar em variaveis e depois manipular os dados
                        #sempre referenciando a pasta onde estão os arquivos, no caso a pasta "dados"
marketing = pd.read_excel("dados/dados_marketing.xlsx")
rh = pd.read_excel("dados/dados_rh.xlsx")
ti = pd.read_excel("dados/dados_ti.xlsx")

#padronizar o nome das colunas
#guardar nas variaveis para concatena-las
#adicionar as areas das linhas para facilitar o entendimento do que cada linha representa
marketing = marketing.rename(columns={"Data": "data", "Descrição": "descricao", "Valor": "valor"})
marketing["area"] = "Marketing"
rh = rh.rename(columns={"Funcionário": "descricao", "Data de Pagamento": "data", "Salário": "valor"})
rh["area"] = "RH"
ti = ti.rename(columns={"Projetos": "descricao", "Data de Início": "data", "Valor gasto": "valor"})
ti["area"] = "TI"

#concatenando as planilhas em uma unica planilha
df = pd.concat([marketing, rh, ti], ignore_index=True)

#agora vamos limpar os dados

#inicialmente vamos agrupar por mês

#df["data"] = ... guarda o resultado de volta na mesma coluna, substituindo a antiga
#to_datetime converte a coluna para o formato de data no pandas
#ja o to_numeric converte a coluna para o valor númerico tornando possível fazer contas e etc
df["data"] = pd.to_datetime(df["data"])
df["valor"] = pd.to_numeric(df["valor"], errors="coerce")
#o errors="coerce" em caso de erro ou seja algum valor não seja númerico ao invés de dar erro ele transforma o valor em 'NaN'
#ou seja um valor nulo, mantendo a organização do script.
df["mes"] = df["data"].dt.to_period("M").astype(str)
df["data"] = df["data"].dt.date
#df["data"].dt abre as ferramentas de datas do pandas
#o to_period("M") reduz a data ao mês ex: 2026-02
#astype(str) transforma em strings, para facilitar salvar e mostrar no Excel
# e o df[mes] cria uma nova coluna chamada mês 

#Executando os totais por mês e area
total_por_area = df.groupby("area")["valor"].sum().reset_index()
total_por_mes = df.groupby("mes")["valor"].sum().reset_index()
#df.groupby("mes") ele age como "separe as linhas em grupos de acordo com a coluna mes"
#["valor"].sum() ele soma os valores da coluna valor de cada grupo
#esse reset transforma o indice em coluna cria um indice numerico e arruma a coluna area, fazendo com que fique mais organizado.

#agora vamos salvar os resultados no excel, será um arquivo com 3 abas:
#os dados consolidados, o total por area e o total por mes:

#o 'with' é um gerenciador de contexto temporario, ou seja ele serve que o arquivo seja aberto e fechado automaticamente
#garantindo que não tenha problema com arquivos abertos ou corrompidos
#pd.ExcelWriter("Relatorio Consolidado.xlsx") as writer: cria um arquivo no excel que aceita varias abas
#os outros estão nomeando as abas e salvando os dataframes em cada uma.
#ExcelWriter que escreve dataframes em arquivos no excel
#writer é a variavel q representa esse escritor
#a lógica é 1 arquivo com 3 abas, cada aba com um dataframe diferente
#o index so evita a coluna extra de numeração(o indice)
with pd.ExcelWriter("Relatorio Consolidado.xlsx") as writer:
    df.to_excel(writer, sheet_name="Dados Consolidados", index=False)
    total_por_area.to_excel(writer, sheet_name="Total por Área", index=False)
    total_por_mes.to_excel(writer, sheet_name="Total por Mês", index=False)
    for nome, aba in writer.sheets.items():
        for coluna in aba.columns:
            maior = max(len(str(celula.value)) if celula is not None else 0 for celula in coluna)
            aba.column_dimensions[coluna[0].column_letter].width = maior + 2

#esse ultimo for é para ajustar a largura das colunas de acordo com o tamanho do maior valor, para nao ter que ajustar manualmente
#exemplo em dados consolidados a coluna data não aparecia pela largura
#adicionamos o for para acompanhar a largura das colunas

print("Relatório consolidado gerado com sucesso!" )

