   
import openpyxl

# Abre o arquivo Excel
planilha = openpyxl.load_workbook(
    r"C:\Users\Alexandre Bueno\Bueno\Projetos\projetos-python\python-excel\arquivo-excel\Produtos.xlsx"
)

# Seleciona a aba ativa
aba_ativa = planilha.active  # sem parênteses!

# Percorre a coluna C
for celula in aba_ativa["C"]:  # coluna C
    if celula.value == "Serviço":
        # Atualiza o valor na coluna E (Multiplicador Imposto)
        aba_ativa.cell(row=celula.row, column=4).value = 1.5  # coluna E
        linha = celula.row
        coluna = celula.column
        print("Atualizado na linha", linha)
    print(celula.value)
    
planilha.save(r"C:\Users\Alexandre Bueno\Bueno\Projetos\projetos-python\python-excel\arquivo-excel\ProdutosOpenPy.xlsx")
 