# automacao-relatorios-excel
<img width="1919" height="1030" alt="image" src="https://github.com/user-attachments/assets/7cfa38ea-c865-43c1-a7dc-8e15ba7526a5" />
<img width="1919" height="1029" alt="image" src="https://github.com/user-attachments/assets/c9350171-571f-43b3-b499-29a28d78c34d" />

#### 📊 Automação de Consolidação e Limpeza de Planilhas (Python)

Script desenvolvido em Python para automatizar a unificação, higienização e formatação visual de múltiplas planilhas de vendas (.xlsx), transformando dados brutos e despadronizados em um relatório gerencial pronto para tomada de decisão. 

#### 🎯 O Problema Resolvido

Empresas e comércios que controlam vendas em várias planilhas separadas costumam gastar horas semanais copiando dados manualmente, corrigindo nomes digitados de formas diferentes e calculando totais. Esse processo manual é lento e sujeito a falhas humanas. 

#### ✨ O Que Esta Automação Faz

* **Unificação Automática:** Lê simultaneamente todos os arquivos de vendas na pasta (vendas_*.xlsx) sem precisar abrir um por um.
* **Higienização de Dados:** Remove espaços em branco extras, padroniza a capitalização dos nomes dos produtos e elimina registros duplicados.
* **Cálculos e Indicadores:** Calcula o faturamento por venda e gera uma aba de resumo executivo agrupado por produto, contendo: 

  * Quantidade total vendida;
  * Faturamento total acumulado;
  * Ticket médio por venda (mean).
* **Formatação Profissional (openpyxl):** Entrega o arquivo final já estilizado com cabeçalho fixo, cores corporativas, bordas, moeda em Real (R$) e ajuste automático da largura das colunas.
* **Tratamento de Erros:** Alerta o usuário caso a planilha de destino esteja aberta no Excel, evitando falhas durante a execução.

#### 🛠️ Tecnologias Utilizadas

* **Python 3**
* **Pandas:** Manipulação, limpeza e agregação de dados.
* **OpenPyXL:** Estilização e formatação avançada de arquivos Excel.
* **Glob:** Varredura automatizada de arquivos no diretório.

#### 🚀 Como Executar o Projeto

#### 1. Clone o repositório

bash

git clone https://github.com/SEU-USUARIO/automacao-relatorios-excel.git
cd automacao-relatorios-excel

Use o código com cuidado.

Copiar o texto do código para a área de transferência.

#### 2. Instale as dependências

bash

pip install pandas openpyxl

Use o código com cuidado.

Copiar o texto do código para a área de transferência.

#### 3. Gere os dados de teste e execute a automação

bash

python gerar_dados.py
python limpar_e_consolidar.py

Use o código com cuidado.

Copiar o texto do código para a área de transferência.

O arquivo **Relatorio_Final_Consolidado.xlsx** será gerado automaticamente na mesma pasta. 

#### 💼 Precisa de uma automação sob medida?

Este projeto é uma demonstração de automação de rotinas administrativas e financeiras. Caso precise automatizar planilhas, relatórios, extração de dados ou geração de documentos para o seu negócio, entre em contato!
