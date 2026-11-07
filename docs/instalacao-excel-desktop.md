# Excelia IA — Guia Oficial de Instalação no Excel Desktop & Configuração do Ollama

O **Excelia** agora é um **Suplemento Oficial do Microsoft Excel (Office Add-in)**, rodando de forma nativa na faixa de opções (Ribbon) e abrindo um painel lateral acoplado (Taskpane) que interage em tempo real com as planilhas do seu computador.

---

## 1. Qual o modelo do Ollama mais recomendado?

Para trabalhar com planilhas, o modelo precisa ter 3 características cruciais:
1. **Precisão matemática e sintaxe sem alucinações:** Fórmulas do Excel em Português (`=PROCX`, `=SOMASES`, `=SE`) com separador de ponto e vírgula (`;`).
2. **Capacidade de gerar blocos JSON estruturados:** Para que a interface do suplemento renderize os cards de ação em 1 clique.
3. **Fluência nativa em Português do Brasil.**

### 🏆 Tabela Comparativa de Modelos

| Modelo | Classificação | Por que escolher? | Comando no Terminal |
| :--- | :--- | :--- | :--- |
| **`qwen2.5:7b`** | **🥇 O MAIS RECOMENDADO (#1)** | **O melhor modelo para o Excel.** Treinado com foco altíssimo em matemática, lógica, código e com suporte impecável ao português. Quase nunca erra sintaxe de fórmulas. | `ollama run qwen2.5:7b` |
| **`qwen2.5-coder:7b`** | **🥈 Especialista em Código** | Versão do Qwen refinada especificamente para lógica pura, scripts VBA/Office Scripts e fórmulas aninhadas complexas. | `ollama run qwen2.5-coder:7b` |
| **`llama3.1:8b`** | **⚡ Rápido & Conversacional** | Excelente modelo da Meta, rápido e muito bom para interpretar cenários de negócio, criar resumos de faturamento e insights descritivos. | `ollama run llama3.1:8b` |
| **`deepseek-r1:8b`** | **🧠 Raciocínio & Auditoria** | Modelo de raciocínio passo a passo (Chain-of-Thought). Ideal para auditar planilhas com reconciliações contábeis complexas. | `ollama run deepseek-r1:8b` |

> [!TIP]
> **Recomendação direta:** Se você tem 8GB ou mais de memória RAM (Apple Silicon M1/M2/M3/M4 ou PC com GPU/RAM), instale o **`qwen2.5:7b`**. É a experiência mais consistente e confiável para planilhas.

---

## 2. Como configurar o Ollama (Importante: Permissão de CORS)

Como o suplemento do Excel Desktop roda em um ambiente protegido e faz requisições locais para o Ollama via `fetch`, o Ollama precisa permitir a origem local.

### No macOS:
Abra o Terminal e inicie o Ollama com a variável `OLLAMA_ORIGINS`:
```bash
OLLAMA_ORIGINS="*" ollama serve
```

Ou, se você já usa o app de barra de menus do Ollama no Mac:
```bash
launchctl setenv OLLAMA_ORIGINS "*"
```
*(depois reinicie o Ollama)*.

---

## 3. Onde configurar o Ollama na Interface do Suplemento

Na barra superior do painel lateral do Excelia:
1. Clique no botão de status/engrenagem **⚙️** (no topo direito do painel).
2. Será aberta a tela **"Configurar Conexão do Ollama"**:
   * **Endereço do Servidor:** `http://localhost:11434` (ou o IP da sua rede se o Ollama estiver em outro PC).
   * **Botão "Testar Conexão":** Testa a latência e **carrega automaticamente todos os modelos** que você já tem instalados no Ollama.
   * **Seletor de Modelo:** Escolha o modelo desejado (ou clique em **"Usar este"** em qualquer um dos cards visuais de recomendação).
   * **Temperatura:** Ajuste o rigor (recomendamos 0.2 para fórmulas matemáticas sem alucinações).
   * Clique em **"Salvar Configurações"**.

---

## 4. Como abrir o Excelia no seu Excel Desktop (Mac)

O manifesto oficial (`manifest.xml`) já foi preparado no projeto.

1. **Inicie o servidor local seguro do suplemento:**
   No diretório do projeto, execute:
   ```bash
   npm start
   ```
   *(Ele roda em `https://localhost:3000` com certificado SSL local)*.

2. **Copie o manifesto para o Excel (Sideload automático):**
   Execute no terminal:
   ```bash
   npm run sideload:mac
   ```
   *(Este comando copia o manifesto diretamente para a pasta interna do Excel: `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/`)*.

3. **Abra o Microsoft Excel Desktop:**
   * Abra qualquer pasta de trabalho nova ou existente.
   * Vá no menu superior **Inserir** > clique na seta ao lado de **Meus Suplementos** (ou *My Add-ins*).
   * Na seção **Suplementos do Desenvolvedor** (Developer Add-ins), você verá o **Excelia IA**.
   * Ou procure pela aba dedicada **✦ Excelia IA** que aparece na faixa de opções (Ribbon) no topo do Excel!
   * Clique em **"Abrir Excelia"**: o painel lateral abre instantaneamente dentro da sua planilha!
