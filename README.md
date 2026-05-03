# RPA Sales Report Automation

Automacao em Python para processar planilhas de vendas e gerar relatorios gerenciais em Excel.

## Visao geral

O projeto le uma planilha de vendas, valida os dados, trata inconsistencias e gera um relatorio final com indicadores consolidados, rankings e historico mensal. O fluxo foi pensado para ser simples de executar no terminal e facil de apresentar em portfolio ou GitHub.

## Funcionalidades

- Leitura de planilhas Excel `.xlsx` e `.xlsm`
- Selecao interativa da planilha quando houver mais de um arquivo em `data/`
- Opcao `--latest` para processar automaticamente a planilha mais recente
- Validacao de arquivo de entrada antes do processamento
- Normalizacao de nomes de colunas com espacos, acentos e variacoes comuns
- Tratamento de campos numericos invalidos preenchendo com `0`
- Remocao controlada de linhas inconsistentes
- Geracao de relatorio Excel com multiplas abas
- Geracao de log completo da execucao

## Estrutura do projeto

```text
.
|-- data
|   |-- exemplo_compras.xlsx
|   `-- exemplo_vendas.xlsx
|-- output
|   |-- execucao_*.log
|   `-- relatorio_vendas_*.xlsx
|-- run.py
|-- requirements.txt
`-- src
    `-- rpa_sales_report
        |-- __init__.py
        `-- automation.py
```

`data/` guarda as planilhas de entrada.

`output/` recebe os logs e os relatorios gerados pelo robo.

## Colunas esperadas

O robo espera as seguintes colunas obrigatorias na planilha:

- `data_venda`
- `vendedor`
- `produto`
- `quantidade`
- `preco_unitario`

O processo tambem aceita variacoes comuns e faz a normalizacao automaticamente. Exemplos:

- `Data Venda`
- `Preco Unitario`
- `Valor Unitario`

## Regras de validacao

- Colunas obrigatorias ausentes interrompem a execucao
- `quantidade` e `preco_unitario` invalidos ou vazios sao preenchidos com `0`
- Linhas sem `data_venda`, `vendedor` ou `produto` sao registradas como inconsistencias e removidas
- Valores negativos em `quantidade` ou `preco_unitario` tambem sao tratados como inconsistencias
- Arquivos temporarios do Excel, extensoes nao suportadas e relatorios gerados pelo proprio robo nao podem ser usados como entrada

## Abas geradas no relatorio

- `Resumo Executivo`
- `Dados Tratados`
- `Ranking Vendedores`
- `Ranking Produtos`
- `Vendas por Mes`
- `Inconsistencias`

## Como executar

1. Crie um ambiente virtual:

```powershell
python -m venv .venv
```

2. Ative o ambiente:

```powershell
.venv\Scripts\Activate.ps1
```

3. Instale as dependencias:

```powershell
python -m pip install -r requirements.txt
```

Se estiver usando um Python gerenciado pelo `uv`, nao instale pacotes diretamente nele. Use o `.venv` do projeto.

4. Execute o robo em modo interativo:

```powershell
python run.py
```

Quando houver mais de uma planilha em `data/`, o robo lista os arquivos disponiveis, permite escolher por numero e oferece a opcao de usar a mais recente.

## Comandos uteis

Processar automaticamente a planilha mais recente:

```powershell
python run.py --latest
```

Processar uma planilha especifica:

```powershell
python run.py --input data/exemplo_vendas.xlsx
```

Buscar planilhas em outra pasta:

```powershell
python run.py --input-dir C:\caminho\para\planilhas
```

Salvar relatorio e log em outra pasta:

```powershell
python run.py --output-dir C:\caminho\para\saida
```

## Saidas geradas

A cada execucao, o projeto salva em `output/`:

- Um arquivo de log `execucao_<timestamp>.log`
- Um relatorio Excel `relatorio_vendas_<timestamp>.xlsx`

## Observacoes

- Os arquivos em `output/` ficam fora do fluxo de entrada para evitar que um relatorio gerado pelo robo seja processado novamente
- O nome do relatorio e do log inclui data e hora para evitar sobrescrita
- O projeto foi organizado para separar claramente dados de entrada e artefatos de saida
