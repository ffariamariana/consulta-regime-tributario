Consolidador de Regime Tributário (Receita Federal)
Processador de dados em Python para cruzar listas de CNPJs contra os arquivos públicos de Regime Tributário da Receita Federal, consolidando o histórico em um relatório Excel.

Este script foi desenvolvido para resolver um problema comum em análises fiscais e de compliance: os dados públicos de regime tributário da Receita Federal (disponíveis no portal de Dados Abertos) são volumosos, segmentados por ano e não incluem optantes do Simples Nacional.

Esta ferramenta automatiza o processo de "garimpar" esses arquivos, cruzando uma lista de entrada (CSV ou XLSX) contra os múltiplos arquivos de dados (CSVs) e gerando um relatório único e formatado.

Principais Funcionalidades
Processamento de Big Data: Utiliza pandas em chunks (lotes) para processar arquivos CSV de múltiplos gigabytes sem esgotar a memória RAM.

Detecção Automática: Identifica automaticamente o encoding (UTF-8, Latin-1, etc.) e o separador (, ou ;) dos arquivos de dados.

Mapeamento Flexível de Colunas: Tolera variações nos nomes dos cabeçalhos (ex: cnpj_scp vs cnpj_da_scp) através de um sistema de aliases.

Entrada Amigável: Aceita a lista de CNPJs via argumento de linha de comando (-i) ou, se omitido, abre uma janela de diálogo (tkinter) para seleção de arquivo.

Relatório Completo: Gera um arquivo Excel formatado com filtros, painéis congelados e três abas:

regimes (histórico completo)

resumo (último ano encontrado)

nao_encontrados

Requisitos
O script requer Python 3.7+ e as seguintes bibliotecas, que podem ser instaladas com pip install -r requirements.txt:

pandas
xlsxwriter
openpyxl
(O módulo tkinter é usado para a seleção de arquivo opcional e geralmente já vem incluído na instalação padrão do Python no Windows).

Como Usar
Baixar os Dados Públicos:

Acesse o Portal de Dados Abertos da Receita Federal (seção "Regime Tributário").

Baixe os arquivos CSV (ex: K3241.K032001K.REGIMETRIB.D...CSV).

Salve-os em uma pasta (ex: ./dados).

Preparar a Entrada:

Crie um arquivo CSV ou Excel (ex: meus_cnpjs.xlsx) com a lista de CNPJs que você deseja consultar.

Importante: Os CNPJs devem estar na primeira coluna da planilha.

Executar o Script: Abra seu terminal e execute o script.

Exemplo básico (lendo meus_cnpjs.xlsx e buscando CSVs na pasta dados):

Bash

python seu_script.py -i meus_cnpjs.xlsx -d ./dados
Exemplo recursivo (buscando CSVs em subpastas de dados):

Bash

python seu_script.py -i meus_cnpjs.xlsx -d ./dados -g "**/*.csv"
O script gerará um arquivo de saída nomeado com base no arquivo de entrada (ex: meus_cnpjs_regimetributario.xlsx).

Estrutura do Relatório de Saída
O arquivo Excel gerado contém três abas para análise:

regimes

Contém todos os registros históricos encontrados para os CNPJs da lista, ordenados por ano (do mais novo para o mais antigo).

Inclui colunas canônicas: ano, cnpj, cnpj_da_scp, forma_de_tributacao, quantidade_de_escrituracoes e fonte_arquivo.

resumo

Apresenta a informação mais recente (último ano) para cada CNPJ.

Caso haja múltiplas formas de tributação no mesmo ano para o mesmo CNPJ, exibe a mais frequente (moda estatística).

nao_encontrados

Lista todos os CNPJs do seu arquivo de entrada que não tiveram nenhum registro encontrado em nenhum dos arquivos de dados públicos.

💡 Insights sobre os Dados
A análise dos resultados deste script fornece mais do que apenas os regimes "Lucro Real" ou "Lucro Presumido". A fonte de dados da Receita Federal não inclui empresas optantes pelo Simples Nacional.

Isso nos permite usar as ausências de dados para inferir o enquadramento:

CNPJ em nao_encontrados: Se um CNPJ válido está na aba nao_encontrados, há uma alta probabilidade de que ele seja (ou tenha sido historicamente) optante pelo Simples Nacional.

CNPJ com Dados Antigos: Se um CNPJ aparece na aba regimes, mas seus registros param (ex: o último registro é de 2017), isso pode ser um forte indicador de que a empresa migrou para o Simples Nacional nos anos seguintes.

CNPJ em resumo: Se um CNPJ é encontrado no resumo com dados recentes, é quase certo que seu enquadramento atual é Lucro Real ou Lucro Presumido.

Por que a Saída é em Excel (.xlsx)?
A escolha do formato .xlsx como saída principal foi uma decisão deliberada de design, focada em quem vai consumir a informação: o usuário de negócios.

Enquanto um CSV é um formato "cru" para desenvolvedores, o Excel é a língua franca no mundo corporativo. A ferramenta foi projetada para entregar um relatório pronto para análise, não um "dump" de dados.

As vantagens técnicas do .xlsx que justificam esta escolha são:

Relatório Multi-Aba: O formato permite consolidar as três visões de dados (regimes, resumo e nao_encontrados) em um único arquivo organizado. A alternativa (gerar três arquivos .csv separados) seria menos prática para o usuário final.

Formatação "Pronta para Uso": O script não apenas exporta dados, ele agrega valor aplicando formatação que economiza tempo. O usuário recebe um arquivo com:

Filtros Automáticos em todas as colunas.

Painéis Congelados para manter os cabeçalhos visíveis ao rolar.

Largura de Coluna ajustada automaticamente ao conteúdo.

Formato de Texto em colunas-chave (como CNPJ), prevenindo a corrupção de dados comum no Excel (ex: notação científica ou remoção de zeros à esquerda).

Acessibilidade: O destinatário do relatório (um analista fiscal, contador ou gestor) pode consumir os dados imediatamente, sem precisar de ferramentas de importação ou conhecimento técnico.