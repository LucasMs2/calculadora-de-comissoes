# 📊 Sales & Commission Automator (Automação de Comissões)

![Python](https://img.shields.io/badge/Python-3.8%2B-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Data Analysis](https://img.shields.io/badge/Data%20Analysis-Automated-success?style=for-the-badge)

## 📝 Sobre o Projeto

Este projeto é uma ferramenta de automação desenvolvida em Python para otimizar o processo de fechamento financeiro de comissões e taxas de serviço.

O script foi criado para substituir o cálculo manual de planilhas de vendas, resolvendo problemas de consistência de dados e reduzindo drasticamente o tempo gasto em tarefas repetitivas. Ele é capaz de ler múltiplos arquivos de vendas, aplicar regras de negócio complexas (como dias operacionais estendidos) e gerar relatórios consolidados por período fiscal.

## ⚙️ Principais Funcionalidades

-   **Leitura Inteligente de Arquivos:** Identifica automaticamente arquivos `.xlsx` ou `.csv` no diretório alvo seguindo padrões de nomenclatura.
-   **Consolidação de Dados:** Combina dados de diferentes meses (ex: final de Abril e início de Maio) para compor um período de pagamento específico.
-   **Filtros de Negócio:**
    -   Processa apenas pedidos do tipo **"Salão"**.
    -   Exclui automaticamente pedidos cancelados.
-   **Tratamento de Dados:** Limpeza de strings, padronização de datas e conversão de tipos numéricos.
-   **Log Detalhado:** Feedback visual no console sobre cada etapa do processamento (linhas lidas, linhas filtradas, erros de validação).

## 🧠 Lógica de Negócio (Business Logic)

O grande diferencial deste projeto é a implementação fiel de regras de negócio específicas que planilhas comuns dificilmente tratam de forma automática:

### 1. Dia Operacional (Madrugada) 🌙
No contexto de restaurantes e bares, o dia de trabalho muitas vezes termina após a meia-noite.
-   **Regra:** Vendas ocorridas entre `00:00` e `03:00` da manhã são contabilmente atribuídas ao dia anterior.
-   **Solução:** O script verifica o horário de cada transação e ajusta a data automaticamente antes de realizar as somas.

### 2. Período Fiscal Personalizado 📅
O pagamento de comissões não segue o mês civil (1 a 30).
-   **Regra:** O período de apuração vai do dia **18 do mês anterior** até o dia **17 do mês atual**.
-   **Solução:** O sistema solicita apenas o mês de referência e calcula dinamicamente o intervalo de datas (cruzando anos, se necessário) para filtrar os dados consolidados.

## 🛠️ Tecnologias Utilizadas

* **Python 3**
* **Pandas:** Para manipulação de DataFrames e alta performance em filtragem e agregação.
* **OpenPyXL:** Engine para leitura de arquivos Excel modernos.
* **Glob & OS:** Para navegação e manipulação de arquivos no sistema operacional.
* **Datetime:** Para cálculos de timedelta e manipulação de objetos temporais.
* **Locale:** Para formatação monetária adequada ao padrão brasileiro (R$).

## 🚀 Como Executar o Projeto

### Pré-requisitos

Certifique-se de ter o Python instalado. Em seguida, instale as dependências:

```bash
pip install pandas openpyxl