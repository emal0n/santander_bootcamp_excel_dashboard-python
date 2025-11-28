# Dashboard de Vendas - Xbox

![Python](https://img.shields.io/badge/Python-3.7+-blue.svg)
![Pandas](https://img.shields.io/badge/Pandas-1.5+-green.svg)
![OpenPyXL](https://img.shields.io/badge/OpenPyXL-3.0+-orange.svg)
![Status](https://img.shields.io/badge/Status-Concluído-success.svg)
![Santander Bootcamp](https://img.shields.io/badge/Santander-Bootcamp%202025-red.svg)
![License](https://img.shields.io/badge/License-Educacional-lightgrey.svg)

## Sobre o Projeto

Este projeto foi desenvolvido como parte do **Santander Bootcamp 2025**, consistindo na criação de um dashboard de vendas no Excel, com foco na organização e visualização de dados de assinaturas do Xbox. O objetivo é transformar dados brutos em informações visuais claras e úteis, permitindo uma análise eficaz do desempenho de vendas e a tomada de decisões baseadas em dados.

## Estrutura do Repositório

```
santander/
├── README.md                    # Este arquivo
├── base.xlsx                    # Base de dados original
├── dashboard_vendas.xlsx        # Dashboard finalizado
├── dashboard_xbox_finalizado.xlsx  # Dashboard de referência
└── criar_dashboard.py           # Script Python para gerar o dashboard
```

## Dados Utilizados

A base de dados (`base.xlsx`) contém informações sobre **295 assinantes** do Xbox Game Pass, incluindo:

### Colunas do Dataset:
- **Subscriber ID**: Identificador único do assinante
- **Name**: Nome do assinante
- **Plan**: Tipo de plano (Core, Standard, Ultimate)
- **Start Date**: Data de início da assinatura
- **Auto Renewal**: Se a renovação é automática (Yes/No)
- **Subscription Price**: Preço da assinatura
- **Subscription Type**: Tipo de assinatura (Monthly, Quarterly, Annual)
- **EA Play Season Pass**: Se possui EA Play (Yes/No)
- **EA Play Season Pass Price**: Preço do EA Play
- **Minecraft Season Pass**: Se possui Minecraft Season Pass (Yes/No)
- **Minecraft Season Pass Price**: Preço do Minecraft Season Pass
- **Coupon Value**: Valor do cupom de desconto
- **Total Value**: Valor total pago pelo assinante

### Estatísticas Principais:
- **Total de Assinantes**: 295
- **Receita Total**: R$ 7.633,00
- **Receita Média por Assinante**: R$ 25,87

### Distribuição por Plano:
- **Core**: 101 assinantes (R$ 444,00)
- **Standard**: 96 assinantes (R$ 1.801,00)
- **Ultimate**: 98 assinantes (R$ 5.388,00)

### Distribuição por Tipo de Assinatura:
- **Monthly**: 139 assinantes (R$ 3.571,00)
- **Quarterly**: 85 assinantes (R$ 2.308,00)
- **Annual**: 71 assinantes (R$ 1.754,00)

## Estrutura do Dashboard

O arquivo `dashboard_vendas.xlsx` contém as seguintes abas:

### 1. **Dados**
- Contém todos os dados originais da base
- Formatação com cabeçalhos destacados
- Valores numéricos formatados

### 2. **Resumo**
- Métricas principais (Total de Assinantes, Receita Total, Receita Média)
- Tabelas resumidas por Plano
- Tabelas resumidas por Tipo de Assinatura
- Formatação visual com cores da paleta Xbox

### 3. **Dashboard** (Principal)
- **Cards de Métricas**: Visualização destacada das principais métricas
  - Total de Assinantes
  - Receita Total
  - Receita Média
- **Tabelas Analíticas**:
  - Receita por Plano (com percentuais)
  - Receita por Tipo de Assinatura (com percentuais)
  - Estatísticas de Renovação Automática
  - Estatísticas de Season Passes (EA Play e Minecraft)

### 4. **Análises**
- Análise temporal da receita mensal
- Tendências de vendas ao longo do tempo

## Paleta de Cores

O dashboard utiliza a paleta de cores do Xbox:
- **#9BC848**: Verde Xbox (principal)
- **#22C55E**: Verde Xbox (secundário)
- **#2AE6B1**: Verde água (menus)
- **#5BF6A8**: Verde claro (menus)
- **#366092**: Azul (cabeçalhos de tabelas)

## Como Reproduzir

### Pré-requisitos

- Python 3.7 ou superior
- Bibliotecas Python:
  - `pandas`
  - `openpyxl`
  - `numpy`

### Instalação das Dependências

```bash
pip install pandas openpyxl numpy
```

### Execução

1. Certifique-se de que o arquivo `base.xlsx` está no mesmo diretório do script
2. Execute o script Python:

```bash
python3 criar_dashboard.py
```

3. O arquivo `dashboard_vendas.xlsx` será gerado automaticamente

### Abrindo o Dashboard

1. Abra o arquivo `dashboard_vendas.xlsx` no Microsoft Excel ou LibreOffice Calc
2. Navegue pelas abas para visualizar diferentes análises
3. A aba **Dashboard** contém a visualização principal

## Funcionalidades do Dashboard

- Visualização de métricas principais em cards destacados
- Análise de receita por plano de assinatura
- Análise de receita por tipo de assinatura (mensal, trimestral, anual)
- Estatísticas de renovação automática
- Análise de adesão a Season Passes
- Análise temporal da receita mensal
- Formatação profissional com cores da marca Xbox
- Tabelas dinâmicas e cálculos automáticos

## Análises Disponíveis

### Por Plano
- Comparação de receita entre Core, Standard e Ultimate
- Quantidade de assinantes por plano
- Percentual de contribuição de cada plano para a receita total

### Por Tipo de Assinatura
- Comparação entre assinaturas mensais, trimestrais e anuais
- Receita média por tipo de assinatura
- Distribuição de assinantes

### Estatísticas Adicionais
- Taxa de renovação automática
- Adesão a serviços adicionais (EA Play e Minecraft)
- Análise temporal das vendas

## Notas Técnicas

- O dashboard foi criado usando Python e a biblioteca `openpyxl`
- Todos os cálculos são realizados automaticamente a partir dos dados originais
- A formatação é aplicada automaticamente para facilitar a visualização
- Os dados podem ser atualizados substituindo o arquivo `base.xlsx` e executando o script novamente

## Autor

Dashboard criado como parte do desafio de análise de dados do **Santander Bootcamp 2025**.

## Licença

Este projeto é parte de um desafio educacional.

---

**Última atualização**: Dezembro 2024

