# Excelia — Especificação de Design de Produto & Catálogo de Comandos
**Versão:** 1.0.0  
**Arquitetura de Design:** Nível Apple / Modern Office Fluent Design  
**Foco:** Produtividade inteligente, privacidade total e controle direto no Excel

---

## 1. Princípios de Experiência (UX Principles)

1. **Planilha em Primeiro Lugar (Zero Obstrução):** O painel lateral (Taskpane) é um copiloto, não um concorrente de atenção. Ele complementa o trabalho do usuário sem sobrecarregar a tela.
2. **Prevenção de Erros & Confiança Total:** Qualquer ação destrutiva ou de escrita na planilha requer confirmação ou oferece botão imediato de **"Desfazer"**. O usuário sempre vê a prévia da fórmula ou do gráfico antes de aplicar.
3. **Contexto Automático e Invisível:** O complemento monitora em tempo real a seleção de células (`ActiveRange`). O usuário não precisa copiar e colar dados para o chat: o painel já sabe o que está selecionado (linhas, colunas, tipos e cabeçalhos).
4. **Respostas em Streaming com Ações Prontas:** Enquanto a inteligência responde, blocos de ação (Action Cards) são renderizados para execução em 1 clique no Excel.

---

## 2. Catálogo de Comandos & Matriz de Intenções

O sistema categoriza a linguagem natural do usuário em **3 grandes famílias de intenções**:

### 📊 Família 1: Criação & Recomendação de Gráficos (`ChartEngine`)

| Exemplo de Prompt do Usuário | Intenção Mapeada | Ação Executada via Office.js |
| :--- | :--- | :--- |
| *"Crie um gráfico comparando as vendas por vendedor"* | `CHART_COLUMN_CLUSTERED` | Cria gráfico de colunas agrupadas com série e categorias automáticas. |
| *"Mostre a tendência de faturamento ao longo dos meses"* | `CHART_LINE_MARKERS` | Gráfico de linhas temporais com marcadores. |
| *"Qual a distribuição percentual das despesas?"* | `CHART_PIE` ou `CHART_DOUGHNUT` | Gráfico de rosca/pizza com rótulos de dados em porcentagem. |
| *"Existe correlação entre investimento em ads e novos leads?"* | `CHART_SCATTER` | Gráfico de dispersão X/Y com linha de tendência. |
| *"Faça um gráfico com os 5 maiores clientes"* | `DATA_FILTER_TOP_N + CHART` | Ordena dados temporários ou cria gráfico focado nos top 5. |

**Fluxo de Criação de Gráficos:**
1. Leitura do cabeçalho da tabela selecionada (identifica eixos categóricos e numéricos).
2. O modelo sugere o melhor tipo de gráfico visual com justificativa analítica em 1 linha.
3. Exibição do card: **"Inserir Gráfico nesta planilha"** ou **"Inserir em nova aba"**.
4. Execução instantânea via API nativa do Excel.

---

### ⚡ Família 2: Assistente & Gerador de Fórmulas (`FormulaEngine`)

| Exemplo de Prompt do Usuário | Intenção Mapeada | Fórmula Gerada & Inserção |
| :--- | :--- | :--- |
| *"Calcule a comissão de 5% se o valor for maior que 10.000, senão 2%"* | `FORMULA_CONDITIONAL` | `=SE(B2>10000; B2*0,05; B2*0,02)` |
| *"Procure o preço do produto pelo código da coluna A na tabela de Preços"* | `FORMULA_LOOKUP` | `=PROCX(A2; Precos!$A$2:$A$100; Precos!$B$2:$B$100; "Não encontrado")` |
| *"Some o total vendido apenas para a região Sul no mês de Março"* | `FORMULA_AGGREGATION` | `=SOMASES(C:C; A:A; "Sul"; B:B; "Março")` |
| *"Calcule a taxa composta de crescimento anual (CAGR)"* | `FORMULA_FINANCIAL` | `=((ValorFinal/ValorInicial)^(1/Anos))-1` |
| *"Remova espaços extras e deixe só a primeira letra maiúscula"* | `FORMULA_TEXT` | `=PRI.MAIÚSCULA(ARRUMAR(A2))` |

**Fluxo de Aplicação de Fórmulas:**
1. O usuário seleciona a célula de destino (ou a coluna inteira).
2. O modelo gera a fórmula no idioma correto do Excel do usuário (Português do Brasil ou Inglês).
3. O painel exibe a explicação da fórmula passo a passo.
4. Botão **"Aplicar na célula ativa"** ou **"Preencher coluna inteira"**.

---

### 🧹 Família 3: Limpeza, Auditoria & Transformação de Dados (`DataEngine`)

| Exemplo de Prompt do Usuário | Intenção Mapeada | Ação Executada |
| :--- | :--- | :--- |
| *"Identifique linhas duplicadas ou inconsistências nesta coluna"* | `AUDIT_ANOMALY` | Destaca com formatação condicional as células duplicadas ou discrepantes. |
| *"Separe nome e sobrenome em duas colunas"* | `TRANSFORM_SPLIT` | Cria colunas adjacentes e preenche os dados divididos. |
| *"Padronize todos os telefones para o formato (XX) 9XXXX-XXXX"* | `TRANSFORM_FORMAT` | Aplica máscara e higienização diretamente nos valores. |
| *"Faça um resumo executivo dos números selecionados"* | `ANALYTICS_SUMMARY` | Gera métricas chave (Média, Mediana, Desvio Padrão, Crescimento, Outliers). |

---

## 3. Anatomia Visual do Painel Lateral (Taskpane)

O painel segue uma grade moderna com espaçamento de 8px e tipografia limpa:

```
┌──────────────────────────────────────────────┐
│  [✦] Excelia                [● Conectado] [⚙]│  <-- Header com Status do serviço local
│  Modelo: [ qwen2.5-coder:7b ▼ ]              │  <-- Seletor de modelo instalado
├──────────────────────────────────────────────┤
│  ┌─ SELEÇÃO ATIVA ─────────────────────────┐ │
│  │ ▤ Tabela_Vendas!A1:D35 (4 colunas, 34 l)│ │  <-- Context Bar em tempo real
│  └─────────────────────────────────────────┘ │
├──────────────────────────────────────────────┤
│  SUGESTÕES RÁPIDAS:                          │
│  [ 📊 Gráfico de Desempenho ] [ ⚡ Calcular ] │  <-- Quick Action Pills
│  [ 🧹 Auditar Anomalias    ] [ 📝 Resumir  ] │
├──────────────────────────────────────────────┤
│  ÁREA DE DIÁLOGO / RESPOSTAS STREAMING       │
│                                              │
│  Assistente:                                 │
│  "Analisei as 34 linhas. Recomendo um        │
│   gráfico de colunas comparando o total por  │
│   região."                                   │
│                                              │
│  ┌─ ACTION CARD: GRÁFICO RECOMENDADO ──────┐ │
│  │ Tipo: Colunas Agrupadas                 │ │
│  │ Eixo X: Região | Valores: Total Vendas  │ │
│  │ [ Inserir Gráfico ]  [ Configurar... ]  │ │  <-- Botão de ação direta
│  └─────────────────────────────────────────┘ │
├──────────────────────────────────────────────┤
│  ┌─────────────────────────────────────────┐ │
│  │ Descreva o que deseja fazer...         ↑│ │  <-- Prompt Input Bar
│  └─────────────────────────────────────────┘ │
│  [✓ Dados 100% locais e confidenciais]       │  <-- Badge de Privacidade
└──────────────────────────────────────────────┘
```

---

## 4. Design Tokens & Identidade Visual

- **Paleta de Cores:**
  - `Accent / Brand`: `#107C41` (Verde Excel elegante e contemporâneo) combinado com `#0F6CBD` (Azul corporativo Fluent).
  - `Background`: `#F9FAFB` (Modo Claro) / `#18181B` (Modo Escuro suave).
  - `Surface / Cards`: `#FFFFFF` com bordas sutis `#E4E4E7` e sombras de 4px a 12px.
  - `Status Badge`: `#16A34A` (Verde Esmeralda - Modelo Conectado), `#EAB308` (Processando), `#EF4444` (Desconectado).
- **Tipografia:** Segoe UI / SF Pro / Inter com hierarquia clara (Títulos 14-16px SemiBold, Corpo 13px Regular, Fórmulas em JetBrains Mono 12px).
