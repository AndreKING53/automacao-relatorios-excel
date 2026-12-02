import pandas as pd
import glob
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# 1. Leitura e limpeza dos dados
arquivos = glob.glob('vendas_*.xlsx')
lista_dfs = [pd.read_excel(arquivo) for arquivo in arquivos]

df_total = pd.concat(lista_dfs, ignore_index=True)
df_total['Produto'] = df_total['Produto'].str.strip().str.title()
df_total = df_total.drop_duplicates()
df_total['Faturamento'] = df_total['Quantidade'] * df_total['Valor_Unitario']

resumo = df_total.groupby('Produto', as_index=False).agg(
    Quantidade_Total=('Quantidade', 'sum'),
    Faturamento_Total=('Faturamento', 'sum'),
    Media_Por_Venda=('Faturamento', 'mean')
).sort_values(by='Faturamento_Total', ascending=False)

# 2. Salvando e aplicando a formatação visual com proteção de erro
arquivo_saida = 'Relatorio_Final_Consolidado.xlsx'

try:
    with pd.ExcelWriter(arquivo_saida, engine='openpyxl') as writer:
        df_total.to_excel(writer, sheet_name='Dados_Limpos', index=False)
        resumo.to_excel(writer, sheet_name='Resumo_Por_Produto', index=False)

        # Estilos visuais
        cor_cabecalho = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        fonte_cabecalho = Font(color="FFFFFF", bold=True, size=11)
        borda_fina = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )

        # Aplica os ajustes nas duas abas
        for nome_aba in writer.sheets:
            aba = writer.sheets[nome_aba]
            
            # Congela a primeira linha
            aba.freeze_panes = "A2"

            # Formata o cabeçalho
            for celula in aba[1]:
                celula.fill = cor_cabecalho
                celula.font = fonte_cabecalho
                celula.alignment = Alignment(horizontal="center", vertical="center")

            # Formata as linhas de dados
            for linha in aba.iter_rows(min_row=2):
                for celula in linha:
                    celula.border = borda_fina
                    nome_coluna = aba.cell(row=1, column=celula.column).value
                    
                    if nome_coluna in ['Valor_Unitario', 'Faturamento', 'Faturamento_Total', 'Media_Por_Venda']:
                        celula.number_format = 'R$ #,##0.00'
                    elif nome_coluna in ['Data', 'Quantidade', 'Quantidade_Total']:
                        celula.alignment = Alignment(horizontal="center")

            # Ajusta a largura das colunas automaticamente
            for coluna in aba.columns:
                maior_texto = 0
                letra_coluna = coluna[0].column_letter
                for celula in coluna:
                    valor = str(celula.value or '')
                    if len(valor) > maior_texto:
                        maior_texto = len(valor)
                aba.column_dimensions[letra_coluna].width = maior_texto + 5

    print("Relatório formatado e gerado com sucesso!")

except PermissionError:
    print(f"ERRO: Feche o arquivo '{arquivo_saida}' no Excel antes de rodar o programa!")
