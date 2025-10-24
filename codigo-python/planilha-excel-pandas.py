# Importa a biblioteca pandas
import pandas as pd

# A biblioteca do pandas quando manipula arqquivos Excel perde as formatações e formulas
# link do video: https://www.youtube.com/watch?v=IT7zPluDADk

# Lê o arquivo Excel
tabela = pd.read_excel(
    r"C:\Users\Alexandre Bueno\Bueno\Projetos\projetos-python\python-excel\arquivo-excel\Produtos.xlsx"
)

# Define opções de exibição (opcional)
pd.set_option('display.max_rows', 10)

# Mostra o DataFrame no console
print(tabela)

# atualizar o preço de todos os produtos em 10%
# tabela.loc[linha, coluna] = novo_valor

tabela.loc[tabela["Tipo"] == "Serviço", "Multiplicador Imposto"] = 1.5

# Fazer a conta do novo preço base reais
tabela["Preço Base Reais"] = tabela["Multiplicador Imposto"] * \
    tabela["Preço Base Original"]

# Salva o DataFrame modificado em um novo arquivo Excel
tabela.to_excel(
    r"C:\Users\Alexandre Bueno\Bueno\Projetos\projetos-python\python-excel\arquivo-excel\ProdutosPandas.xlsx", index=False)
