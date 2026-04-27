# ValidaBI v4.0 — Controle de Validade 📦⏳

O **ValidaBI** é um dashboard interativo e robusto em **Single Page Application (SPA)** projetado para gerenciar e analisar datas de validade de produtos e controle de estoque financeiro. Ele fornece uma visão clara, através de gráficos, indicadores (KPIs) e tabelas detalhadas, de quais itens estão vencidos, próximos do vencimento ou seguros, auxiliando na tomada de decisão rápida e na redução de perdas financeiras (produtos vencidos).

## 🚀 Principais Funcionalidades

*   **📂 Importação Inteligente:** Arraste e solte ou selecione arquivos **Excel (`.xlsx`, `.xls`)**, **CSV** ou **JSON**. O sistema possui um algoritmo inteligente (Robust Parser) que identifica colunas automaticamente mesmo com nomes diferentes (ex: `VALORCUSTO`, `CUSTO`, `PRECO` serão mapeados corretamente para o mesmo campo).
*   **📊 Dashboards e KPIs Dinâmicos:**
    *   Indicadores totais de registros, itens vencidos, valor em risco e valor total de estoque.
    *   Classificação automática em **9 faixas de vencimento** (Vencido, Até 35d, 35-45d, 45-60d, 60-90d, 90-120d, Acima de 120d, Acima de 5 Anos, Sem Validade).
*   **📈 Gráficos Interativos (Chart.js):**
    *   Distribuição de itens por faixa de vencimento (Gráfico de Rosca).
    *   Top produtos por departamento (Gráfico de Barras).
    *   Projeção de vencimentos por dia no curto prazo: –30 dias até +90 dias (Gráfico de Linha).
    *   Análise financeira do valor por departamento e valor por faixa de vencimento.
*   **⚠️ Alertas e Ranking de Criticidade:**
    *   **Painel de Produtos Críticos:** Lista destacada dos itens já vencidos ou vencendo em ≤ 35 dias.
    *   **Ranking de Compradores:** Identifica quais compradores/responsáveis possuem mais itens em estado de alerta. Clique no comprador para filtrar todo o dashboard automaticamente!
*   **🔍 Filtros Avançados:** Filtre todo o dashboard por Faixa de Vencimento, Comprador, Departamento, Fornecedor, Endereço, Bloco e intervalo de Datas de Validade.
*   **📋 Tabela de Dados Completa:** Tabela paginada, ordenável por qualquer coluna e com busca rápida em tempo real.
*   **📤 Exportação Flexível:**
    *   **Baixar PDF:** Gera um relatório executivo em PDF focando nos resumos essenciais.
    *   **Exportar CSV:** Permite baixar a base de dados filtrada no momento ou apenas os resultados da busca ativa na tabela.

## 🛠 Tecnologias Utilizadas

Este projeto foi construído utilizando tecnologias puras (Vanilla Web) para máxima performance, complementadas por bibliotecas consagradas para funcionalidades específicas:

*   **HTML5, CSS3 & JavaScript (ES6+):** Estrutura, visual (Design Tokens em variáveis CSS e tema escuro moderno) e lógica do sistema.
*   **[PapaParse](https://www.papaparse.com/):** Leitura super rápida e eficiente de arquivos CSV.
*   **[SheetJS (xlsx)](https://sheetjs.com/):** Processamento em client-side de planilhas Excel.
*   **[Chart.js](https://www.chartjs.org/):** Renderização de gráficos dinâmicos, bonitos e responsivos.
*   **[html2pdf.js](https://ekoopmans.github.io/html2pdf.js/):** Geração de relatórios PDF a partir do HTML/Canvas gerado na tela.

## 📁 Estrutura do Projeto

A partir da versão 4.0, o sistema adota uma arquitetura limpa e separada:

```text
Validade/
├── index.html                 # Estrutura principal do Dashboard
├── README.md                  # Este arquivo de documentação
└── assets/
    ├── css/
    │   └── style.css          # Estilos, variáveis de cor, layout, responsividade e animações
    └── js/
        └── app.js             # Lógica de negócio, processamento de planilhas, filtros e gráficos
```

## 💻 Como Executar e Usar

Como a aplicação roda inteiramente no navegador do cliente (Client-Side), **não é necessário instalar servidores, Node.js ou bancos de dados**.

1.  Baixe ou clone o repositório.
2.  Abra o arquivo `index.html` em qualquer navegador web moderno (Chrome, Edge, Firefox, Safari).
3.  **Para usar:**
    *   Na aba lateral esquerda, clique ou arraste um arquivo com seus dados de estoque/validade para o campo "Importar".
    *   Os dados não são enviados para nenhum servidor externo; todo o cálculo é feito no seu próprio computador de forma instantânea e segura.
    *   Use os filtros laterais para analisar recortes específicos.

### 💡 Padrão de Planilha Reconhecido
A inteligência do `app.js` tenta ler colunas mesmo se variarem, mas idealmente, sua planilha de origem deve conter colunas similares a:
*   `PRODUTO` ou `DESCRICAO`
*   `VALIDADE` ou `DATAVALIDADE`
*   `DEPARTAMENTO`
*   `COMPRADOR`
*   `FORNECEDOR`
*   `QUANTIDADE`
*   `VALORCUSTO`

## 👨‍💻 Contribuindo ou Customizando

*   **Cores e Estilos:** Vá em `assets/css/style.css`. O topo do arquivo contém todas as variáveis de `:root`, facilitando muito a troca de temas (ex: mudança do background escuro `--bg: #07090f` ou cores das faixas de alerta).
*   **Regras de Faixa de Vencimento:** Vá em `assets/js/app.js` e localize a constante `FAIXAS`. Lá você pode alterar os intervalos em dias (ex: mudar "Até 35 dias" para "Até 30 dias") e as cores representativas de forma centralizada.
