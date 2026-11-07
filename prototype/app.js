// ==========================================================================
// Excelia — Lógica Interativa do Protótipo (Simulação de Office.js e Ollama)
// ==========================================================================

let activeChartInstance = null;
let currentChartType = 'bar';

// Dados simulados da planilha
const tableData = {
  headers: ['Região', 'Vendedor', 'Meta', 'Realizado', 'Comissão'],
  rows: [
    { regiao: 'Sudeste', vendedor: 'Ana Silva', meta: 45000, realizado: 52400 },
    { regiao: 'Sul', vendedor: 'Carlos Maia', meta: 38000, realizado: 41200 },
    { regiao: 'Nordeste', vendedor: 'Mariana Costa', meta: 50000, realizado: 63800 },
    { regiao: 'Centro-Oeste', vendedor: 'Lucas Santos', meta: 30000, realizado: 29100 },
    { regiao: 'Norte', vendedor: 'Juliana Lima', meta: 25000, realizado: 34500 },
    { regiao: 'Sudeste', vendedor: 'Pedro Rocha', meta: 42000, realizado: 48900 }
  ]
};

document.addEventListener('DOMContentLoaded', () => {
  setupCellSelection();
  setupQuickActions();
  setupPromptForm();
  setupChartControls();
  setupModelSelect();
});

// --------------------------------------------------------------------------
// 1. Interação com a Planilha (Seleção de Células e Atualização de Contexto)
// --------------------------------------------------------------------------
function setupCellSelection() {
  const cells = document.querySelectorAll('.excel-grid td.cell');
  const nameBox = document.getElementById('nameBox');
  const formulaInput = document.getElementById('formulaInput');
  const contextRange = document.getElementById('contextRange');
  const contextDetails = document.getElementById('contextDetails');

  cells.forEach(cell => {
    cell.addEventListener('click', () => {
      cells.forEach(c => c.classList.remove('selected-range'));
      cell.classList.add('selected-range');

      const coord = cell.getAttribute('data-coord');
      nameBox.textContent = coord;
      
      const formulaAttr = cell.getAttribute('data-formula');
      if (formulaAttr) {
        formulaInput.value = formulaAttr;
      } else {
        formulaInput.value = cell.textContent.trim();
      }

      contextRange.textContent = `Seleção: ${coord}`;
      contextDetails.textContent = `Célula ativa contendo valor "${cell.textContent.trim()}".`;
    });
  });
}

// --------------------------------------------------------------------------
// 2. Ações Rápidas (Pills de 1 Clique)
// --------------------------------------------------------------------------
function setupQuickActions() {
  const pills = document.querySelectorAll('.action-pill');
  pills.forEach(pill => {
    pill.addEventListener('click', () => {
      const promptText = pill.getAttribute('data-prompt');
      executePrompt(promptText);
    });
  });
}

// --------------------------------------------------------------------------
// 3. Formulário de Prompt & Diálogo
// --------------------------------------------------------------------------
function setupPromptForm() {
  const form = document.getElementById('promptForm');
  const input = document.getElementById('promptInput');

  form.addEventListener('submit', (e) => {
    e.preventDefault();
    const query = input.value.trim();
    if (!query) return;
    executePrompt(query);
    input.value = '';
  });

  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      form.dispatchEvent(new Event('submit'));
    }
  });
}

function appendUserMessage(text) {
  const chatFlow = document.getElementById('chatFlow');
  const userDiv = document.createElement('div');
  userDiv.className = 'chat-message user-message';
  userDiv.innerHTML = `<div class="msg-body">${escapeHTML(text)}</div>`;
  chatFlow.appendChild(userDiv);
  chatFlow.scrollTop = chatFlow.scrollHeight;
}

function executePrompt(promptText) {
  appendUserMessage(promptText);

  const model = document.getElementById('modelSelect').value;
  const isChartIntent = /gr[aá]fico|barras|visual|plot/i.test(promptText);
  const isFormulaIntent = /f[oó]rmula|comiss[aã]o|calcular|se\(/i.test(promptText);
  const isRankingIntent = /melhor|destaque|supera[cç][aã]o|top/i.test(promptText);

  // Efeito de pensamento / streaming do modelo local
  const chatFlow = document.getElementById('chatFlow');
  const assistantDiv = document.createElement('div');
  assistantDiv.className = 'chat-message assistant-message';
  
  assistantDiv.innerHTML = `
    <div class="msg-header">
      <span class="msg-author">Excelia (${model.split(':')[0]})</span>
      <span class="msg-time">Pensando<span class="loading-dots"><span></span><span></span><span></span></span></span>
    </div>
    <div class="msg-body" id="loadingText">Analisando o intervalo A1:D8 da planilha...</div>
  `;
  chatFlow.appendChild(assistantDiv);
  chatFlow.scrollTop = chatFlow.scrollHeight;

  setTimeout(() => {
    const timeSpan = assistantDiv.querySelector('.msg-time');
    if (timeSpan) timeSpan.textContent = 'Agora';

    const bodyDiv = assistantDiv.querySelector('.msg-body');

    if (isChartIntent) {
      bodyDiv.innerHTML = `
        <p>Identifiquei os dados de <strong>Meta vs Realizado</strong> para os 6 vendedores. Recomendo um <strong>Gráfico de Colunas Agrupadas</strong> para visualização clara de superação de metas.</p>
        <div class="action-card">
          <div class="action-card-badge">📊 Ação de Gráfico Pronta</div>
          <p style="font-size: 11px; color: #475569;">Eixo X: Vendedores | Séries: Meta (R$) e Realizado (R$)</p>
          <div class="action-btn-row">
            <button class="btn-primary-action" id="btnInsertChartAction">
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M18 20V10M12 20V4M6 20v-6"/></svg>
              Inserir Gráfico na Planilha
            </button>
            <button class="btn-secondary-action" id="btnCopyAnalysis">Copiar Análise</button>
          </div>
        </div>
      `;
      assistantDiv.querySelector('#btnInsertChartAction').addEventListener('click', renderExcelChart);
    } else if (isFormulaIntent) {
      bodyDiv.innerHTML = `
        <p>Aqui está a fórmula condicional em português para calcular a comissão na <strong>Coluna E</strong>:</p>
        <div class="action-card">
          <div class="action-card-badge">⚡ Fórmula do Excel</div>
          <div class="formula-preview-code">=SE(D2>=C2; D2*0,05; D2*0,02)</div>
          <p style="font-size: 11px; color: #475569; margin-top: 4px;">
            <strong>Lógica:</strong> Se o Realizado (D2) for maior ou igual à Meta (C2), aplica 5%; caso contrário, aplica 2%.
          </p>
          <div class="action-btn-row">
            <button class="btn-primary-action" id="btnApplyFormulaAction">
              <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 6L9 17l-5-5"/></svg>
              Aplicar na Coluna E (E2:E7)
            </button>
          </div>
        </div>
      `;
      assistantDiv.querySelector('#btnApplyFormulaAction').addEventListener('click', applyCommissionFormula);
    } else if (isRankingIntent) {
      bodyDiv.innerHTML = `
        <p>🏆 <strong>Mariana Costa</strong> teve o maior percentual de superação da meta:</p>
        <ul style="margin: 6px 0 6px 16px; font-size: 11px; color: #334155;">
          <li><strong>Meta:</strong> R$ 50.000 | <strong>Realizado:</strong> R$ 63.800</li>
          <li><strong>Superação:</strong> +27,6% (R$ 13.800 acima da meta)</li>
          <li><strong>Região:</strong> Nordeste</li>
        </ul>
        <p style="font-size: 11px; color: #475569;">Em 2º lugar: <strong>Juliana Lima</strong> (+38% proporcional, de R$ 25.000 para R$ 34.500).</p>
      `;
    } else {
      bodyDiv.innerHTML = `
        <p><strong>Diagnóstico dos Dados:</strong></p>
        <ul style="margin: 6px 0 6px 16px; font-size: 11px; color: #334155;">
          <li>A meta global era de <strong>R$ 230.000</strong> e o realizado atingiu <strong>R$ 269.900</strong> (117,3% de atingimento geral).</li>
          <li>Apenas 1 vendedor (Lucas Santos - Centro-Oeste) ficou ligeiramente abaixo da meta individual (97%).</li>
        </ul>
        <div class="action-btn-row" style="margin-top: 6px;">
          <button class="btn-secondary-action" onclick="document.querySelector('.action-pill').click()">Gerar Gráfico Deste Resumo</button>
        </div>
      `;
    }

    chatFlow.scrollTop = chatFlow.scrollHeight;
  }, 650);
}

// --------------------------------------------------------------------------
// 4. Execução de Gráfico (Simulando API Excel.run)
// --------------------------------------------------------------------------
function renderExcelChart() {
  const chartCard = document.getElementById('sheetChartCard');
  chartCard.style.display = 'block';
  chartCard.scrollIntoView({ behavior: 'smooth', block: 'nearest' });

  const ctx = document.getElementById('excelCanvasChart').getContext('2d');
  
  if (activeChartInstance) {
    activeChartInstance.destroy();
  }

  const labels = tableData.rows.map(r => r.vendedor);
  const dataMeta = tableData.rows.map(r => r.meta);
  const dataRealizado = tableData.rows.map(r => r.realizado);

  activeChartInstance = new Chart(ctx, {
    type: currentChartType,
    data: {
      labels: labels,
      datasets: [
        {
          label: 'Meta (R$)',
          data: dataMeta,
          backgroundColor: '#94a3b8',
          borderRadius: 4
        },
        {
          label: 'Realizado (R$)',
          data: dataRealizado,
          backgroundColor: '#107c41',
          borderRadius: 4
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: {
          position: 'top',
          labels: { font: { family: 'Inter', size: 11 } }
        },
        tooltip: {
          callbacks: {
            label: function(context) {
              return `${context.dataset.label}: R$ ${context.parsed.y.toLocaleString('pt-BR')}`;
            }
          }
        }
      },
      scales: currentChartType === 'bar' ? {
        y: {
          beginAtZero: true,
          ticks: {
            callback: value => 'R$ ' + (value / 1000) + 'k',
            font: { family: 'JetBrains Mono', size: 10 }
          }
        },
        x: {
          ticks: { font: { family: 'Inter', size: 10 } }
        }
      } : {}
    }
  });

  // Notificação no chat
  appendAssistantNotification('✓ Gráfico nativo inserido com sucesso na planilha!');
}

function setupChartControls() {
  const btnClose = document.getElementById('btnCloseChart');
  const btnToggle = document.getElementById('btnToggleChartType');
  const chartCard = document.getElementById('sheetChartCard');

  btnClose.addEventListener('click', () => {
    chartCard.style.display = 'none';
    if (activeChartInstance) {
      activeChartInstance.destroy();
      activeChartInstance = null;
    }
  });

  btnToggle.addEventListener('click', () => {
    currentChartType = currentChartType === 'bar' ? 'line' : 'bar';
    renderExcelChart();
  });
}

// --------------------------------------------------------------------------
// 5. Aplicação de Fórmulas na Planilha
// --------------------------------------------------------------------------
function applyCommissionFormula() {
  const formulaInput = document.getElementById('formulaInput');
  formulaInput.value = '=SE(D2>=C2; D2*0,05; D2*0,02)';

  let totalComissao = 0;

  tableData.rows.forEach((row, index) => {
    const rowNum = index + 2;
    const cell = document.querySelector(`.cell[data-coord="E${rowNum}"]`);
    if (cell) {
      const bateuMeta = row.realizado >= row.meta;
      const taxa = bateuMeta ? 0.05 : 0.02;
      const valorComissao = row.realizado * taxa;
      totalComissao += valorComissao;

      cell.textContent = valorComissao.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
      cell.setAttribute('data-formula', `=SE(D${rowNum}>=C${rowNum}; D${rowNum}*0,05; D${rowNum}*0,02)`);
      cell.classList.remove('empty-calc');
      cell.classList.add('filled-formula');
    }
  });

  const totalCell = document.getElementById('totalComissao');
  if (totalCell) {
    totalCell.textContent = totalComissao.toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    totalCell.setAttribute('data-formula', '=SOMA(E2:E7)');
    totalCell.classList.add('filled-formula');
  }

  appendAssistantNotification('✓ Fórmula aplicada com sucesso no intervalo E2:E7 e total calculado!');
}

function appendAssistantNotification(msg) {
  const chatFlow = document.getElementById('chatFlow');
  const notif = document.createElement('div');
  notif.style.cssText = 'background: #dcfce7; color: #15803d; padding: 6px 10px; border-radius: 6px; font-size: 11px; font-weight: 600; text-align: center; border: 1px solid #86efac;';
  notif.textContent = msg;
  chatFlow.appendChild(notif);
  chatFlow.scrollTop = chatFlow.scrollHeight;
}

// --------------------------------------------------------------------------
// 6. Seletor de Modelos
// --------------------------------------------------------------------------
function setupModelSelect() {
  const select = document.getElementById('modelSelect');
  select.addEventListener('change', () => {
    appendAssistantNotification(`Modelo alterado para: ${select.value}`);
  });
}

function escapeHTML(str) {
  return str.replace(/[&<>'"]/g, 
    tag => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[tag] || tag)
  );
}
