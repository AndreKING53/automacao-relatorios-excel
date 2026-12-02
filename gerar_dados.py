import pandas as pd

dados_loja1 = {
    'Data': ['2026-12-01', '2026-12-01', '2026-12-02', '2026-12-02'],
    'Produto': ['  mouse gamer', 'Teclado Mecânico ', 'mouse gamer', 'Monitor 24"'],
    'Quantidade': list((2, 1, 2, 1)),
    'Valor_Unitario': [120.00, 250.00, 120.00, 890.00]
}

dados_loja2 = {
    'Data': ['2026-12-01', '2026-12-02', '2026-12-02'],
    'Produto': ['TECLADO MECÂNICO', 'Headset USB', '  mouse gamer '],
    'Quantidade': list((3, 2, 1)),
    'Valor_Unitario': [250.00, 180.00, 120.00]
}

pd.DataFrame(dados_loja1).to_excel('vendas_loja1.xlsx', index=False)
pd.DataFrame(dados_loja2).to_excel('vendas_loja2.xlsx', index=False)
print("Planilhas de teste criadas com sucesso!")
