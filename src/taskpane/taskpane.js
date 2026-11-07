/**
 * Excelia — Taskpane Controller
 * Orquestrador principal do suplemento do Microsoft Excel Desktop.
 * Integra Office.js, Ollama Service e a interface do usuário.
 */

import { OllamaService, RECOMMENDED_MODELS } from "./ollama-service.js";
import {
  getActiveSelectionContext,
  insertFormulaToActiveCell,
  fillFormulaDownColumn,
  createExcelChart,
  formatSelectedTable,
  undoLastExcelAction
} from "./excel-commands.js";

// Instâncias Globais
const ollama = new OllamaService();
let isInsideExcel = false;
let currentSelection = {
  address: "A1:D8",
  rowCount: 8,
  columnCount: 4,
  headers: ["Vendedor", "Região", "Faturamento", "Comissão"]
};

// Elementos DOM
const elements = {
  ollamaStatusDot: document.getElementById("ollamaStatusDot"),
  lblCurrentModel: document.getElementById("lblCurrentModel"),
  lblActiveSheet: document.getElementById("lblActiveSheet"),
  lblActiveRange: document.getElementById("lblActiveRange"),
  dockContextBadge: document.getElementById("dockContextBadge"),
  btnRefreshSelection: document.getElementById("btnRefreshSelection"),
  
  // Chat
  chatViewport: document.getElementById("chatViewport"),
  welcomeCard: document.getElementById("welcomeCard"),
  messagesContainer: document.getElementById("messagesContainer"),
  userInput: document.getElementById("userInput"),
  btnSend: document.getElementById("btnSend"),
  
  // Undo Toast
  undoToast: document.getElementById("undoToast"),
  undoMessage: document.getElementById("undoMessage"),
  btnUndoAction: document.getElementById("btnUndoAction"),
  
  // Modal de Configuração
  configModal: document.getElementById("configModal"),
  btnOpenConfig: document.getElementById("btnOpenConfig"),
  btnCloseConfigModal: document.getElementById("btnCloseConfigModal"),
  btnCancelConfig: document.getElementById("btnCancelConfig"),
  btnSaveConfig: document.getElementById("btnSaveConfig"),
  
  txtServerUrl: document.getElementById("txtServerUrl"),
  btnTestConnection: document.getElementById("btnTestConnection"),
  connectionFeedback: document.getElementById("connectionFeedback"),
  feedbackIcon: document.getElementById("feedbackIcon"),
  feedbackText: document.getElementById("feedbackText"),
  corsHelpBox: document.getElementById("corsHelpBox"),
  btnCopyCorsCmd: document.getElementById("btnCopyCorsCmd"),
  
  selModel: document.getElementById("selModel"),
  txtCustomModel: document.getElementById("txtCustomModel"),
  lblModelCount: document.getElementById("lblModelCount"),
  rngTemp: document.getElementById("rngTemp"),
  lblTempValue: document.getElementById("lblTempValue")
};

// ==========================================================================
// 1. INICIALIZAÇÃO DO OFFICE.JS & LIFECYCLE
// ==========================================================================
function initApp() {
  // Inicialização do SDK do Office
  if (typeof Office !== "undefined") {
    Office.onReady((info) => {
      if (info && info.host === Office.HostType.Excel) {
        isInsideExcel = true;
        console.log("Excelia rodando dentro do Microsoft Excel Desktop!");
        setupExcelListeners();
      } else {
        console.log("Excelia rodando em modo visualizador de navegador (Mock Mode)");
      }
      refreshSelectionInfo();
    });
  } else {
    refreshSelectionInfo();
  }

  setupEventListeners();
  loadConfigToUI();
  checkOllamaHealthSilently();
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initApp);
} else {
  initApp();
}

/**
 * Configura escutas automáticas de seleção na planilha real do Excel
 */
function setupExcelListeners() {
  try {
    Office.context.document.addHandlerAsync(
      Office.EventType.DocumentSelectionChanged,
      () => {
        refreshSelectionInfo();
      }
    );
  } catch (err) {
    console.warn("Não foi possível registrar DocumentSelectionChanged:", err);
  }
}

/**
 * Atualiza o badge e os dados da seleção atual da planilha
 */
async function refreshSelectionInfo() {
  try {
    const ctx = await getActiveSelectionContext();
    currentSelection = ctx;
    
    if (elements.lblActiveSheet && ctx.sheetName) {
      elements.lblActiveSheet.textContent = ctx.sheetName;
    }
    if (elements.lblActiveRange && ctx.address) {
      elements.lblActiveRange.textContent = ctx.address;
    }
    if (elements.dockContextBadge && ctx.address) {
      elements.dockContextBadge.textContent = `Seleção: ${ctx.address}`;
    }
  } catch (e) {
    console.warn("Erro ao ler seleção ativa:", e);
  }
}

// ==========================================================================
// 2. CONFIGURAÇÃO DO OLLAMA & ESCOLHA DE MODELOS
// ==========================================================================
function loadConfigToUI() {
  const cfg = ollama.config;
  elements.txtServerUrl.value = cfg.serverUrl || "http://localhost:11434";
  elements.lblCurrentModel.textContent = cfg.model || "qwen2.5:7b";
  elements.rngTemp.value = cfg.temperature !== undefined ? cfg.temperature : 0.2;
  elements.lblTempValue.textContent = `${elements.rngTemp.value} (${elements.rngTemp.value <= 0.3 ? "Rigoroso / Fórmulas" : "Criativo"})`;

  // Seta o modelo no select se existir, senão no campo custom
  let found = false;
  for (let i = 0; i < elements.selModel.options.length; i++) {
    if (elements.selModel.options[i].value === cfg.model) {
      elements.selModel.selectedIndex = i;
      found = true;
      break;
    }
  }
  if (!found) {
    elements.txtCustomModel.value = cfg.model;
  }
}

async function checkOllamaHealthSilently() {
  elements.ollamaStatusDot.className = "status-dot checking";
  const result = await ollama.testConnection();
  if (result.ok) {
    elements.ollamaStatusDot.className = "status-dot connected";
    elements.ollamaStatusDot.title = `Conectado ao Ollama (${result.latencyMs}ms)`;
    if (ollama.config.model) {
      elements.lblCurrentModel.textContent = ollama.config.model;
    }
    if (result.models && result.models.length > 0 && elements.selModel) {
      elements.selModel.innerHTML = "";
      result.models.forEach(modelName => {
        const opt = document.createElement("option");
        opt.value = modelName;
        const isRec = RECOMMENDED_MODELS.find(m => m.id === modelName);
        opt.textContent = isRec ? `${modelName} (${isRec.badge})` : modelName;
        elements.selModel.appendChild(opt);
      });
      if (result.models.includes(ollama.config.model)) {
        elements.selModel.value = ollama.config.model;
        elements.txtCustomModel.value = "";
      }
      if (elements.lblModelCount) {
        elements.lblModelCount.textContent = `${result.models.length} instalados`;
      }
    }
  } else {
    elements.ollamaStatusDot.className = "status-dot disconnected";
    elements.ollamaStatusDot.title =
      `${result.error || "Ollama desconectado."} ${result.helpMessage || "Clique na engrenagem (⚙️) para ver como corrigir."}`;
  }
}

async function handleTestConnection() {
  const targetUrl = elements.txtServerUrl.value.trim();
  elements.connectionFeedback.className = "connection-feedback";
  elements.connectionFeedback.classList.remove("hidden");
  elements.feedbackText.textContent = "Conectando ao servidor Ollama...";
  elements.corsHelpBox.classList.add("hidden");

  const result = await ollama.testConnection(targetUrl);

  if (result.ok) {
    elements.connectionFeedback.className = "connection-feedback success";
    elements.feedbackText.textContent = `✓ Conexão bem-sucedida (${result.latencyMs}ms) — ${result.models.length} modelos detectados!`;
    elements.lblModelCount.textContent = `${result.models.length} instalados`;

    // Atualiza opções do select com os modelos reais do usuário
    if (result.models.length > 0) {
      elements.selModel.innerHTML = "";
      result.models.forEach(modelName => {
        const opt = document.createElement("option");
        opt.value = modelName;
        const isRec = RECOMMENDED_MODELS.find(m => m.id === modelName);
        opt.textContent = isRec ? `${modelName} (${isRec.badge})` : modelName;
        elements.selModel.appendChild(opt);
      });

      // Mantém selecionado o atual se estiver na lista
      if (result.models.includes(ollama.config.model)) {
        elements.selModel.value = ollama.config.model;
      }
    }
  } else {
    elements.connectionFeedback.className = "connection-feedback error";
    const fixInstruction =
      result.helpMessage ||
      "Como corrigir: Certifique-se de que o Ollama está aberto e rodando com OLLAMA_ORIGINS=\"*\".";
    elements.feedbackText.textContent = `✕ ${result.error} ${fixInstruction}`;
    
    // Se for erro de rede/CORS, exibe a caixa de ajuda com comando de 1 clique
    if (result.errorType === "CORS_OR_OFFLINE") {
      elements.corsHelpBox.classList.remove("hidden");
    }
  }
}

function saveConfigFromUI() {
  const chosenModel = elements.txtCustomModel.value.trim() || elements.selModel.value;
  const newConfig = {
    serverUrl: elements.txtServerUrl.value.trim(),
    model: chosenModel,
    temperature: parseFloat(elements.rngTemp.value)
  };

  ollama.saveConfig(newConfig);
  elements.lblCurrentModel.textContent = chosenModel;
  elements.configModal.classList.add("hidden");
  checkOllamaHealthSilently();
}

// ==========================================================================
// 3. EVENTOS DA INTERFACE (CHAT & ATALHOS)
// ==========================================================================
function setupEventListeners() {
  // Modal de Configurações
  elements.btnOpenConfig.addEventListener("click", () => {
    elements.configModal.classList.remove("hidden");
  });
  elements.btnCloseConfigModal.addEventListener("click", () => {
    elements.configModal.classList.add("hidden");
  });
  elements.btnCancelConfig.addEventListener("click", () => {
    elements.configModal.classList.add("hidden");
  });
  elements.btnSaveConfig.addEventListener("click", saveConfigFromUI);
  elements.btnTestConnection.addEventListener("click", handleTestConnection);

  // Copiar comando CORS
  elements.btnCopyCorsCmd.addEventListener("click", () => {
    navigator.clipboard.writeText('OLLAMA_ORIGINS="*" ollama serve');
    elements.btnCopyCorsCmd.textContent = "Copiado!";
    setTimeout(() => { elements.btnCopyCorsCmd.textContent = "Copiar"; }, 2000);
  });

  // Botões de aplicar modelo rápido das recomendações
  document.querySelectorAll(".btn-apply-model").forEach(btn => {
    btn.addEventListener("click", (e) => {
      const modelId = e.target.getAttribute("data-model");
      elements.txtCustomModel.value = "";
      
      // Verifica se o modelo já existe no select
      let exists = false;
      for (let i = 0; i < elements.selModel.options.length; i++) {
        if (elements.selModel.options[i].value === modelId) {
          elements.selModel.selectedIndex = i;
          exists = true;
          break;
        }
      }
      if (!exists) {
        const opt = document.createElement("option");
        opt.value = modelId;
        opt.textContent = `${modelId} (Selecionado)`;
        elements.selModel.appendChild(opt);
        elements.selModel.value = modelId;
      }

      // Feedback visual rápido
      const prevText = e.target.textContent;
      e.target.textContent = "✓ Selecionado";
      setTimeout(() => { e.target.textContent = prevText; }, 1500);
    });
  });

  // Slider de temperatura
  elements.rngTemp.addEventListener("input", (e) => {
    const v = parseFloat(e.target.value);
    const label = v <= 0.3 ? "Rigoroso / Fórmulas" : v <= 0.7 ? "Equilibrado" : "Criativo";
    elements.lblTempValue.textContent = `${v.toFixed(2)} (${label})`;
  });

  // Botão de atualizar seleção da planilha
  elements.btnRefreshSelection.addEventListener("click", refreshSelectionInfo);

  // Botão Desfazer Toast
  elements.btnUndoAction.addEventListener("click", async () => {
    const res = await undoLastExcelAction();
    showToast(res.message || "Ação desfeita!");
    setTimeout(() => { elements.undoToast.classList.add("hidden"); }, 2000);
  });

  // Auto-resize do textarea
  elements.userInput.addEventListener("input", () => {
    elements.userInput.style.height = "auto";
    elements.userInput.style.height = Math.min(elements.userInput.scrollHeight, 120) + "px";
  });

  // Tecla Enter para envio
  elements.userInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      handleSendMessage();
    }
  });

  elements.btnSend.addEventListener("click", handleSendMessage);

  // Chips de atalhos rápidos
  document.querySelectorAll(".prompt-chip").forEach(chip => {
    chip.addEventListener("click", () => {
      const prompt = chip.getAttribute("data-prompt");
      elements.userInput.value = prompt;
      handleSendMessage();
    });
  });
}

// ==========================================================================
// 4. ENVIO DE MENSAGENS E PROCESSAMENTO DE AÇÕES
// ==========================================================================
async function handleSendMessage() {
  const text = elements.userInput.value.trim();
  if (!text) return;

  // Esconde boas-vindas na primeira mensagem
  if (elements.welcomeCard) {
    elements.welcomeCard.style.display = "none";
  }

  // Adiciona a mensagem do usuário na tela
  appendUserMessage(text);
  elements.userInput.value = "";
  elements.userInput.style.height = "auto";
  elements.btnSend.disabled = true;

  // Cria o balão de resposta do assistente com indicador de digitação
  const assistantBubble = createAssistantMessage();

  // Executa streaming com Ollama
  await ollama.streamChat({
    prompt: text,
    selectionContext: currentSelection,
    onToken: (token, accumulated) => {
      // Remove tags parciais ou completas de ação do texto que o usuário enxerga
      const visibleText = accumulated.replace(/<excel_action>[\s\S]*?(<\/excel_action>|$)/g, "").trim();
      assistantBubble.contentP.innerHTML = formatMarkdownText(visibleText);
      scrollToBottom();
    },
    onActionDetected: (actionData) => {
      // Quando o modelo gera uma ação pronta (fórmula, gráfico ou formatação)
      renderActionCard(assistantBubble.cardContainer, actionData);
      scrollToBottom();
    },
    onComplete: (result) => {
      elements.btnSend.disabled = false;
      elements.userInput.focus();
    },
    onError: (err) => {
      const errorTitle =
        err?.title ||
        `Não foi possível se comunicar com o Ollama (modelo: ${ollama.config.model}).`;
      const howToFix =
        err?.howToFix ||
        `Como corrigir: 1) Verifique se o aplicativo Ollama está aberto e rodando; 2) Confirme se o modelo "${ollama.config.model}" está instalado executando "ollama pull ${ollama.config.model}" no terminal; 3) Clique no ícone de engrenagem (⚙️) no topo do painel e clique em "Testar Conexão".`;

      assistantBubble.contentP.innerHTML = `
        <span style="color: var(--accent-danger); font-weight: 600;">
          ⚠️ ${escapeHtml(errorTitle)}
        </span>
        <br><br><small style="color: var(--text-secondary); display: block; line-height: 1.5;">
          🛠️ <strong>${escapeHtml(howToFix)}</strong>
        </small>
      `;
      elements.btnSend.disabled = false;
    }
  });
}

function appendUserMessage(text) {
  const row = document.createElement("div");
  row.className = "message-row user-row";
  row.innerHTML = `<div class="user-bubble">${escapeHtml(text)}</div>`;
  elements.messagesContainer.appendChild(row);
  scrollToBottom();
}

function createAssistantMessage() {
  const row = document.createElement("div");
  row.className = "message-row assistant-row";

  const bubble = document.createElement("div");
  bubble.className = "assistant-bubble";

  const contentP = document.createElement("p");
  contentP.innerHTML = `<span style="color: var(--text-muted);">Processando sua planilha...</span>`;
  bubble.appendChild(contentP);

  const cardContainer = document.createElement("div");
  bubble.appendChild(cardContainer);

  row.appendChild(bubble);
  elements.messagesContainer.appendChild(row);
  scrollToBottom();

  return { row, bubble, contentP, cardContainer };
}

/**
 * Renderiza o Action Card executável na planilha
 */
function renderActionCard(container, action) {
  const card = document.createElement("div");
  card.className = "action-card";

  if (action.type === "FORMULA") {
    card.innerHTML = `
      <div class="action-card-header">
        <span class="action-type-badge formula">⚡ Fórmula Pronta</span>
        <span style="font-size: 10px; color: var(--text-muted);">${currentSelection.address || "Célula Ativa"}</span>
      </div>
      <div class="formula-display-box">${escapeHtml(action.formula)}</div>
      <p class="action-explanation">${escapeHtml(action.explanation || "Aplica o cálculo diretamente na sua planilha.")}</p>
      <div class="action-card-buttons">
        <button class="btn-action-primary btn-apply-cell">
          <span>Inserir na Célula</span>
        </button>
        <button class="btn-action-secondary btn-apply-column">
          <span>Preencher Coluna</span>
        </button>
      </div>
    `;

    // Ações dos botões
    const btnCell = card.querySelector(".btn-apply-cell");
    const btnCol = card.querySelector(".btn-apply-column");

    btnCell.addEventListener("click", async () => {
      const labelSpan = btnCell.querySelector("span") || btnCell;
      const origText = labelSpan.textContent;
      btnCell.disabled = true;
      labelSpan.textContent = "Inserindo...";
      try {
        const res = await insertFormulaToActiveCell(action.formula);
        labelSpan.textContent = "✓ Inserido!";
        showToast(`Fórmula inserida na célula ${res.address || ""}`);
        await refreshSelectionInfo();
      } catch (err) {
        console.error("Erro ao inserir fórmula:", err);
        labelSpan.textContent = "Erro ao inserir";
        const msg = err?.message || String(err);
        showToast(
          msg.includes("Como corrigir:")
            ? msg
            : `Erro ao inserir fórmula: ${msg}. Como corrigir: Clique em uma célula desbloqueada fora do modo de edição (pressione ESC) e tente novamente.`,
          true
        );
      } finally {
        setTimeout(() => {
          btnCell.disabled = false;
          labelSpan.textContent = origText;
        }, 1800);
      }
    });

    btnCol.addEventListener("click", async () => {
      const labelSpan = btnCol.querySelector("span") || btnCol;
      const origText = labelSpan.textContent;
      btnCol.disabled = true;
      labelSpan.textContent = "Preenchendo...";
      try {
        const res = await fillFormulaDownColumn(action.formula);
        labelSpan.textContent = "✓ Preenchido!";
        showToast(`Coluna preenchida (${res.rowsApplied || "várias"} linhas em ${res.address || ""})`);
        await refreshSelectionInfo();
      } catch (err) {
        console.error("Erro ao preencher coluna:", err);
        labelSpan.textContent = "Erro ao preencher";
        const msg = err?.message || String(err);
        showToast(
          msg.includes("Como corrigir:")
            ? msg
            : `Erro ao preencher coluna: ${msg}. Como corrigir: Selecione a primeira célula da coluna (pressione ESC se estiver editando) e tente novamente.`,
          true
        );
      } finally {
        setTimeout(() => {
          btnCol.disabled = false;
          labelSpan.textContent = origText;
        }, 1800);
      }
    });

  } else if (action.type === "CHART") {
    card.innerHTML = `
      <div class="action-card-header">
        <span class="action-type-badge chart">📊 Gráfico Nativo</span>
        <span style="font-size: 10px; color: var(--text-muted);">${escapeHtml(action.chartType || "Colunas")}</span>
      </div>
      <p class="action-explanation"><strong>${escapeHtml(action.title || "Análise Gráfica")}</strong>: ${escapeHtml(action.explanation || "Gráfico recomendado para a seleção atual.")}</p>
      <div class="action-card-buttons">
        <button class="btn-action-primary btn-create-chart">
          <span>Criar Gráfico no Excel</span>
        </button>
      </div>
    `;

    const btnChart = card.querySelector(".btn-create-chart");
    btnChart.addEventListener("click", async () => {
      const labelSpan = btnChart.querySelector("span") || btnChart;
      const origText = labelSpan.textContent;
      btnChart.disabled = true;
      labelSpan.textContent = "Criando gráfico...";
      try {
        await createExcelChart({ chartType: action.chartType, title: action.title });
        labelSpan.textContent = "✓ Gráfico criado!";
        showToast("Gráfico inserido com sucesso na planilha!");
      } catch (err) {
        console.error("Erro ao criar gráfico:", err);
        labelSpan.textContent = "Erro ao criar gráfico";
        const msg = err?.message || String(err);
        showToast(
          msg.includes("Como corrigir:")
            ? msg
            : `Erro ao criar gráfico: ${msg}. Como corrigir: Selecione na planilha o intervalo com cabeçalhos e números (ex: A1:B10) e tente novamente.`,
          true
        );
      } finally {
        setTimeout(() => {
          btnChart.disabled = false;
          labelSpan.textContent = origText;
        }, 1800);
      }
    });

  } else if (action.type === "FORMAT") {
    card.innerHTML = `
      <div class="action-card-header">
        <span class="action-type-badge formula">🧹 Limpeza & Formatação</span>
      </div>
      <p class="action-explanation">${escapeHtml(action.explanation || "Ajusta larguras e aplica formatação profissional de tabela.")}</p>
      <div class="action-card-buttons">
        <button class="btn-action-primary btn-apply-format">
          <span>Formatar Tabela Agora</span>
        </button>
      </div>
    `;

    const btnFormat = card.querySelector(".btn-apply-format");
    btnFormat.addEventListener("click", async () => {
      const labelSpan = btnFormat.querySelector("span") || btnFormat;
      const origText = labelSpan.textContent;
      btnFormat.disabled = true;
      labelSpan.textContent = "Formatando...";
      try {
        await formatSelectedTable();
        labelSpan.textContent = "✓ Formatado!";
        showToast("Tabela formatada com sucesso!");
      } catch (err) {
        console.error("Erro ao formatar tabela:", err);
        labelSpan.textContent = "Erro ao formatar";
        const msg = err?.message || String(err);
        showToast(
          msg.includes("Como corrigir:")
            ? msg
            : `Erro ao formatar tabela: ${msg}. Como corrigir: Selecione o intervalo da tabela na planilha, certifique-se de que a aba não está protegida e tente novamente.`,
          true
        );
      } finally {
        setTimeout(() => {
          btnFormat.disabled = false;
          labelSpan.textContent = origText;
        }, 1800);
      }
    });
  }

  container.appendChild(card);
}

function showToast(message, isError = false) {
  elements.undoMessage.textContent = message;
  elements.undoToast.classList.remove("hidden");
  setTimeout(() => {
    elements.undoToast.classList.add("hidden");
  }, isError ? 10000 : 6000);
}

function scrollToBottom() {
  elements.chatViewport.scrollTop = elements.chatViewport.scrollHeight;
}

function escapeHtml(str) {
  return (str || "").replace(/[&<>"']/g, m => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;"
  })[m]);
}

function formatMarkdownText(text) {
  let formatted = escapeHtml(text);
  formatted = formatted.replace(/\*\*(.*?)\*\*/g, "<strong>$1</strong>");
  formatted = formatted.replace(/\*(.*?)\*/g, "<em>$1</em>");
  formatted = formatted.replace(/`([^`]+)`/g, '<code style="background:#F1F5F9;padding:2px 4px;border-radius:3px;font-family:var(--font-mono);font-size:11px;">$1</code>');
  formatted = formatted.replace(/\n\n/g, "</p><p>");
  formatted = formatted.replace(/\n/g, "<br>");
  return `<p>${formatted}</p>`;
}
