/**
 * Excelia — Ollama AI Service
 * Gerencia a comunicação com a API local do Ollama, streaming de respostas,
 * listagem de modelos e engenharia de prompt para o Microsoft Excel.
 */

export const RECOMMENDED_MODELS = [
  {
    id: "qwen3.5:4b",
    name: "Qwen 3.5 (4B)",
    category: "Recomendado #1",
    badge: "Rápido & Preciso (MLX)",
    description: "Excelente velocidade no Mac e altíssima precisão em sintaxe de fórmulas do Excel (=PROCX, =SOMASES) em Português.",
    command: "ollama run qwen3.5:4b",
    isRecommended: true
  },
  {
    id: "qwen2.5:7b",
    name: "Qwen 2.5 (7B)",
    category: "Recomendado #2",
    badge: "Campeão para Planilhas",
    description: "Altíssima precisão em sintaxe de fórmulas do Excel (=PROCX, =SOMASES), raciocínio numérico e excelente domínio do Português.",
    command: "ollama run qwen2.5:7b",
    isRecommended: true
  },
  {
    id: "qwen2.5-coder:7b",
    name: "Qwen 2.5 Coder (7B)",
    category: "Especialista em Código",
    badge: "Fórmulas & Lógica",
    description: "Treinado especificamente para sintaxe lógica, scripts VBA/Office Scripts e fórmulas aninhadas complexas.",
    command: "ollama run qwen2.5-coder:7b",
    isRecommended: true
  },
  {
    id: "llama3.1:8b",
    name: "Llama 3.1 (8B)",
    category: "Equilibrado",
    badge: "Rápido & Analítico",
    description: "Ótimo em interpretação de texto, resumos executivos de dados e geração de insights a partir de tabelas.",
    command: "ollama run llama3.1:8b",
    isRecommended: false
  },
  {
    id: "deepseek-r1:8b",
    name: "DeepSeek R1 (8B)",
    category: "Raciocínio Profundo",
    badge: "Auditoria & Diagnóstico",
    description: "Modelo de raciocínio passo a passo (CoT). Ideal para auditar planilhas com reconciliações contábeis complexas.",
    command: "ollama run deepseek-r1:8b",
    isRecommended: false
  }
];

export class OllamaService {
  constructor() {
    this.storageKey = "excelia_ollama_config";
    this.config = this.loadConfig();
  }

  loadConfig() {
    try {
      const saved = localStorage.getItem(this.storageKey);
      if (saved) {
        return JSON.parse(saved);
      }
    } catch (e) {
      console.warn("Não foi possível carregar do localStorage:", e);
    }
    return {
      serverUrl: "http://localhost:11434",
      model: "qwen3.5:4b",
      temperature: 0.2, // Baixa temperatura para garantir fórmulas determinísticas
      autoDetectSelection: true
    };
  }

  /**
   * Resolve o endpoint usando o proxy HTTPS local (/ollama/...) quando disponível.
   * Isso evita bloqueios de Mixed Content (HTTPS -> HTTP) e CORS no WKWebView do Excel Desktop (macOS).
   */
  resolveRequestTarget(serverUrl, apiPath) {
    const cleanUrl = (serverUrl || this.config.serverUrl || "http://localhost:11434").replace(/\/$/, "");
    const isLocalhostServer =
      typeof window !== "undefined" &&
      (window.location.hostname === "localhost" || window.location.hostname === "127.0.0.1");

    if (isLocalhostServer) {
      return {
        url: `${window.location.origin}/ollama${apiPath}`,
        headers: {
          "Content-Type": "application/json",
          "X-Ollama-Target": cleanUrl
        }
      };
    }

    return {
      url: `${cleanUrl}${apiPath}`,
      headers: {
        "Content-Type": "application/json"
      }
    };
  }

  saveConfig(newConfig) {
    this.config = { ...this.config, ...newConfig };
    // Remove barra final da URL se houver
    if (this.config.serverUrl.endsWith("/")) {
      this.config.serverUrl = this.config.serverUrl.slice(0, -1);
    }
    try {
      localStorage.setItem(this.storageKey, JSON.stringify(this.config));
    } catch (e) {
      console.warn("Erro ao salvar configuração:", e);
    }
    return this.config;
  }

  /**
   * Testa a conexão com o Ollama e retorna a lista de modelos instalados
   */
  async testConnection(serverUrl = this.config.serverUrl) {
    const cleanUrl = serverUrl.replace(/\/$/, "");
    const startTime = performance.now();
    const target = this.resolveRequestTarget(cleanUrl, "/api/tags");

    try {
      const response = await fetch(target.url, {
        method: "GET",
        headers: target.headers,
        signal: AbortSignal.timeout(5000)
      });

      if (!response.ok) {
        let errDetail = `Servidor respondeu com código HTTP ${response.status}`;
        try {
          const errJson = await response.json();
          if (errJson.error) errDetail = errJson.error;
        } catch (_) {}
        throw new Error(errDetail);
      }

      const data = await response.json();
      const latencyMs = Math.round(performance.now() - startTime);
      const models = (data.models || []).map(m => m.name);

      // Se o modelo atual não estiver instalado mas houver modelos disponíveis, seleciona automaticamente o primeiro
      if (models.length > 0 && !models.includes(this.config.model)) {
        this.saveConfig({ model: models[0] });
      }

      return {
        ok: true,
        latencyMs,
        models,
        serverUrl: cleanUrl
      };
    } catch (error) {
      console.error("Falha ao conectar no Ollama:", error);
      let errorType = "NETWORK_ERROR";
      let helpMessage = "Certifique-se de que o Ollama está em execução.";

      if (error.name === "AbortError" || error.name === "TimeoutError") {
        errorType = "TIMEOUT";
        helpMessage = "O tempo limite de conexão expirou (5s). Verifique se o endereço IP e a porta estão corretos.";
      } else if (
        error.message.includes("Failed to fetch") ||
        error.message.includes("Load failed") ||
        error.name === "TypeError"
      ) {
        errorType = "CORS_OR_OFFLINE";
        helpMessage = "Certifique-se de que o servidor local do Excelia (npm start) e o Ollama estão em execução.";
      }

      return {
        ok: false,
        error: error.message,
        errorType,
        helpMessage,
        serverUrl: cleanUrl
      };
    }
  }

  /**
   * Constrói o prompt de sistema especializado para o Excel
   */
  buildSystemPrompt(selectionContext) {
    let contextStr = "Nenhuma célula selecionada no momento.";
    if (selectionContext && selectionContext.address) {
      contextStr = `
- Intervalo Selecionado no Excel: ${selectionContext.address}
- Dimensões: ${selectionContext.rowCount} linhas x ${selectionContext.columnCount} colunas
- Cabeçalhos detectados: ${selectionContext.headers ? selectionContext.headers.join(", ") : "Nenhum"}
- Amostra dos dados: ${selectionContext.preview || "N/A"}
      `.trim();
    }

    return `Você é o Excelia, um copiloto especialista em Microsoft Excel integrado diretamente ao Excel Desktop.
Seu objetivo é ajudar o usuário a criar fórmulas precisas, recomendar e criar gráficos nativos do Excel, e auditar/limpar dados.

IMPORTANTE SOBRE AS FÓRMULAS DO EXCEL:
1. Sempre priorize fórmulas em Português do Brasil com ponto e vírgula (;) como separador de argumentos (ex: =SE(A1>10; "Sim"; "Não"), =PROCX(A2; B:B; C:C), =SOMASES(C:C; A:A; "Sul")).
2. Sempre forneça a explicação sucinta de como a fórmula funciona.
3. Se a intenção do usuário envolver criar uma fórmula ou gráfico, inclua no final da sua resposta um bloco de ação JSON estrito dentro de tags <excel_action>...</excel_action>.

ESTRUTURA DAS TAGS DE AÇÃO:
Para Fórmula:
<excel_action>
{
  "type": "FORMULA",
  "formula": "=PROCX(A2; Precos!$A$2:$A$100; Precos!$B$2:$B$100; \\"Não encontrado\\")",
  "explanation": "Busca o valor da célula A2 na tabela Preços e retorna a coluna B correspondente.",
  "target": "ACTIVE_CELL"
}
</excel_action>

Para Gráfico:
<excel_action>
{
  "type": "CHART",
  "chartType": "ColumnClustered",
  "title": "Vendas por Vendedor",
  "explanation": "Gráfico de colunas agrupadas ideal para comparar os valores por categoria."
}
</excel_action>

Para Formatação / Limpeza:
<excel_action>
{
  "type": "FORMAT",
  "action": "AUTO_FIT",
  "explanation": "Ajusta a largura de todas as colunas automaticamente ao tamanho do conteúdo."
}
</excel_action>

Contexto atual da planilha do usuário:
${contextStr}

Responda sempre em Português do Brasil, de forma clara, educada, elegante e profissional.`;
  }

  /**
   * Envia a mensagem com streaming direto para o Ollama
   */
  async streamChat({ prompt, selectionContext, onToken, onActionDetected, onComplete, onError }) {
    const cleanUrl = this.config.serverUrl.replace(/\/$/, "");
    const systemPrompt = this.buildSystemPrompt(selectionContext);
    const target = this.resolveRequestTarget(cleanUrl, "/api/generate");

    try {
      const response = await fetch(target.url, {
        method: "POST",
        headers: target.headers,
        body: JSON.stringify({
          model: this.config.model,
          prompt: prompt,
          system: systemPrompt,
          stream: true,
          think: false,
          options: {
            temperature: this.config.temperature
          }
        })
      });

      if (!response.ok) {
        throw new Error(`Erro ${response.status} ao comunicar com o modelo ${this.config.model}. Verifique se o modelo está baixado.`);
      }

      const reader = response.body.getReader();
      const decoder = new TextDecoder("utf-8");
      let fullText = "";
      let actionDetected = false;

      while (true) {
        const { done, value } = await reader.read();
        if (done) break;

        const chunkStr = decoder.decode(value, { stream: true });
        const lines = chunkStr.split("\n").filter(l => l.trim() !== "");

        for (const line of lines) {
          try {
            const parsed = JSON.parse(line);
            if (parsed.response) {
              fullText += parsed.response;
              if (onToken) onToken(parsed.response, fullText);

              // Checa se há ação pronta
              if (!actionDetected && fullText.includes("</excel_action>")) {
                const match = fullText.match(/<excel_action>([\s\S]*?)<\/excel_action>/);
                if (match && match[1]) {
                  try {
                    const actionData = JSON.parse(match[1].trim());
                    actionDetected = true;
                    if (onActionDetected) onActionDetected(actionData);
                  } catch (e) {
                    console.warn("Falha ao analisar JSON de ação:", e);
                  }
                }
              }
            }
          } catch (e) {
            // Linha JSON incompleta no chunk, continua
          }
        }
      }

      // Limpeza final do texto para exibição (remover tags de ação do texto visível)
      const cleanVisibleText = fullText.replace(/<excel_action>[\s\S]*?<\/excel_action>/g, "").trim();

      if (onComplete) {
        onComplete({
          fullText,
          cleanVisibleText
        });
      }
    } catch (err) {
      console.error("Erro no streaming do Ollama:", err);
      if (onError) onError(err);
    }
  }
}
