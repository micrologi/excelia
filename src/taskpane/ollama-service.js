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
      (window.location.hostname === "localhost" ||
        window.location.hostname === "127.0.0.1" ||
        /^(10\.|192\.168\.|172\.(1[6-9]|2\d|3[0-1])\.)/.test(window.location.hostname));

    let isTargetPrivateOrLoopback = false;
    try {
      const parsedTarget = new URL(cleanUrl);
      const host = parsedTarget.hostname;
      isTargetPrivateOrLoopback =
        host === "localhost" ||
        host === "127.0.0.1" ||
        host === "::1" ||
        host.endsWith(".local") ||
        /^(10\.|192\.168\.|172\.(1[6-9]|2\d|3[0-1])\.)/.test(host);
    } catch (_) {}

    // Usa o proxy /ollama apenas quando:
    // 1) O próprio painel está rodando em servidor local/LAN (isLocalhostServer), OU
    // 2) O destino do Ollama é um servidor público acessível pela nuvem (!isTargetPrivateOrLoopback)
    if (isLocalhostServer || !isTargetPrivateOrLoopback) {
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
   * Traduz erros de rede/HTTP do Ollama em mensagem clara + instruções de como corrigir
   */
  diagnoseOllamaError(error, serverUrl = this.config.serverUrl, modelName = this.config.model) {
    const rawMsg = String(error?.message || error || "");
    const status = error?.status || 0;

    if (error?.name === "AbortError" || error?.name === "TimeoutError" || rawMsg.includes("timed out")) {
      return {
        errorType: "TIMEOUT",
        title: `O servidor Ollama (${serverUrl}) demorou muito para responder (tempo limite de 5s excedido).`,
        howToFix:
          "Como corrigir: 1) Verifique se o aplicativo Ollama está aberto no computador; 2) Confirme se o endereço e a porta estão corretos (padrão: http://localhost:11434); 3) Se o servidor estiver em outra máquina da rede, verifique se o firewall permite conexões na porta 11434."
      };
    }

    if (status === 404 || rawMsg.includes("404") || rawMsg.toLowerCase().includes("not found")) {
      return {
        errorType: "MODEL_OR_ROUTE_NOT_FOUND",
        title: `O modelo "${modelName}" ou o endereço informado não foi encontrado no servidor Ollama (Erro 404).`,
        howToFix:
          `Como corrigir: 1) Abra o terminal do seu computador e execute "ollama pull ${modelName}" para baixar o modelo; 2) Ou clique no ícone de engrenagem (⚙️) no topo do painel, clique em "Testar Conexão" e escolha um modelo que já esteja instalado.`
      };
    }

    if (status === 401 || status === 403 || rawMsg.includes("403") || rawMsg.includes("401")) {
      return {
        errorType: "CORS_OR_OFFLINE",
        title: "O servidor Ollama recusou a conexão por restrição de permissão (CORS).",
        howToFix:
          "Como corrigir: Habilite a variável OLLAMA_ORIGINS=\"*\" no seu sistema, feche completamente o aplicativo Ollama e abra-o novamente (no Mac: execute 'launchctl setenv OLLAMA_ORIGINS \"*\"'; no Windows PowerShell: '[System.Environment]::SetEnvironmentVariable(\"OLLAMA_ORIGINS\", \"*\", \"User\")')."
      };
    }

    if (status === 500 || rawMsg.includes("500")) {
      return {
        errorType: "SERVER_INTERNAL_ERROR",
        title: `O Ollama encontrou uma falha interna ao executar o modelo "${modelName}" (Erro 500).`,
        howToFix:
          "Como corrigir: 1) Verifique se há memória RAM livre suficiente no computador; 2) Abra as configurações (⚙️) e selecione um modelo mais leve (como qwen3.5:4b); 3) Reinicie o aplicativo Ollama."
      };
    }

    if (
      status === 502 ||
      status === 503 ||
      status === 504 ||
      rawMsg.includes("Failed to fetch") ||
      rawMsg.includes("Load failed") ||
      rawMsg.includes("NetworkError") ||
      error?.name === "TypeError"
    ) {
      return {
        errorType: "CORS_OR_OFFLINE",
        title: `Não foi possível conectar ao servidor Ollama em ${serverUrl}.`,
        howToFix:
          "Como corrigir: 1) Certifique-se de que o aplicativo Ollama está aberto e rodando ('ollama serve'); 2) Configure a permissão OLLAMA_ORIGINS=\"*\" e reinicie o Ollama; 3) Se estiver no Excel Desktop para Mac usando o suplemento remoto via HTTPS, utilize um endereço HTTPS para o Ollama ou inicie o servidor local ('npm start')."
      };
    }

    if (rawMsg.includes("Como corrigir:")) {
      const [mainPart, fixPart] = rawMsg.split("Como corrigir:");
      return {
        errorType: "CUSTOM_ERROR",
        title: mainPart.trim(),
        howToFix: `Como corrigir: ${fixPart.trim()}`
      };
    }

    return {
      errorType: "NETWORK_ERROR",
      title: rawMsg || `Falha inesperada ao comunicar com o Ollama em ${serverUrl}.`,
      howToFix:
        "Como corrigir: Verifique se o Ollama está em execução no endereço configurado, clique na engrenagem (⚙️) no topo do painel e clique em 'Testar Conexão' para validar os modelos disponíveis."
    };
  }

  /**
   * Testa a conexão com o Ollama e retorna a lista de modelos instalados
   */
  async testConnection(serverUrl = this.config.serverUrl) {
    const cleanUrl = (serverUrl || "").trim().replace(/\/$/, "");
    if (!cleanUrl || (!cleanUrl.startsWith("http://") && !cleanUrl.startsWith("https://"))) {
      const msg = "Endereço do servidor Ollama inválido.";
      const fix = "Como corrigir: Informe um endereço completo começando com http:// ou https:// (por exemplo: http://localhost:11434).";
      return {
        ok: false,
        error: msg,
        errorType: "INVALID_URL",
        helpMessage: fix,
        fullMessage: `${msg} ${fix}`,
        serverUrl: cleanUrl
      };
    }

    const startTime = performance.now();
    const target = this.resolveRequestTarget(cleanUrl, "/api/tags");

    try {
      const response = await fetch(target.url, {
        method: "GET",
        headers: target.headers,
        signal: AbortSignal.timeout(5000)
      });

      if (!response.ok) {
        let errDetail = `O servidor respondeu com código HTTP ${response.status}.`;
        try {
          const errJson = await response.json();
          if (errJson.error) errDetail = errJson.error;
          if (errJson.howToFix && !errDetail.includes("Como corrigir:")) {
            errDetail = `${errDetail} Como corrigir: ${errJson.howToFix}`;
          }
        } catch (_) {}
        const httpErr = new Error(errDetail);
        httpErr.status = response.status;
        throw httpErr;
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
      const diagnosis = this.diagnoseOllamaError(error, cleanUrl, this.config.model);

      return {
        ok: false,
        error: diagnosis.title,
        errorType: diagnosis.errorType,
        helpMessage: diagnosis.howToFix,
        fullMessage: `${diagnosis.title} ${diagnosis.howToFix}`,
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
        let errDetail = "";
        try {
          const errJson = await response.json();
          if (errJson.error) errDetail = errJson.error;
          if (errJson.howToFix && !errDetail.includes("Como corrigir:")) {
            errDetail = `${errDetail} Como corrigir: ${errJson.howToFix}`;
          }
        } catch (_) {}
        const httpErr = new Error(
          errDetail ||
            `Erro HTTP ${response.status} ao comunicar com o modelo "${this.config.model}".`
        );
        httpErr.status = response.status;
        throw httpErr;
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
      const diagnosis = this.diagnoseOllamaError(err, cleanUrl, this.config.model);
      const enrichedError = new Error(`${diagnosis.title} ${diagnosis.howToFix}`);
      enrichedError.title = diagnosis.title;
      enrichedError.howToFix = diagnosis.howToFix;
      enrichedError.errorType = diagnosis.errorType;
      if (onError) onError(enrichedError);
    }
  }
}
