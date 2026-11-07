/**
 * Excelia — Excel Office.js Commands
 * Executa ações reais na planilha do Microsoft Excel Desktop via API oficial Office.js.
 */

let lastActionState = null;

/**
 * Obtém informações detalhadas sobre a seleção atual do usuário
 */
export async function getActiveSelectionContext() {
  if (typeof Excel === "undefined") {
    // Modo de simulação/desenvolvimento no navegador
    return {
      isMock: true,
      address: "B2:D15",
      rowCount: 14,
      columnCount: 3,
      headers: ["Vendedor", "Região", "Faturamento"],
      preview: "Vendedor: Carlos, Ana... | Faturamento: R$ 15.000, R$ 28.000..."
    };
  }

  return await Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "rowCount", "columnCount", "text", "values"]);
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load(["name"]);

    await context.sync();

    let headers = [];
    let preview = "";

    if (range.values && range.values.length > 0) {
      // Primeira linha como possíveis cabeçalhos
      headers = range.values[0].map(v => String(v || "").trim()).filter(Boolean);
      
      // Amostra das primeiras 3 linhas para dar contexto ao modelo
      const sampleRows = range.values.slice(0, Math.min(3, range.values.length));
      preview = sampleRows.map(row => row.join(" | ")).join(" ; ");
    }

    return {
      isMock: false,
      sheetName: sheet.name,
      address: range.address,
      rowCount: range.rowCount,
      columnCount: range.columnCount,
      headers,
      preview
    };
  });
}

/**
 * Insere uma fórmula diretamente na célula ativa ou seleção atual
 */
export async function insertFormulaToActiveCell(formula) {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Inserir fórmula na célula:", formula);
    return { success: true, isMock: true };
  }

  return await Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["address", "formulas"]);
    await context.sync();

    // Salva estado para botão desfazer
    lastActionState = {
      type: "FORMULA",
      address: range.address,
      previousFormulas: range.formulas
    };

    // Insere a fórmula (garante prefixo =)
    const normalizedFormula = formula.startsWith("=") ? formula : `=${formula}`;
    range.formulas = [[normalizedFormula]];
    range.select();

    await context.sync();
    return { success: true, address: range.address };
  });
}

/**
 * Preenche a coluna inteira com a fórmula até o fim dos dados contíguos
 */
export async function fillFormulaDownColumn(formula) {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Preencher coluna com fórmula:", formula);
    return { success: true, isMock: true };
  }

  return await Excel.run(async (context) => {
    const activeCell = context.workbook.getActiveCell();
    activeCell.load(["address", "rowIndex", "columnIndex"]);
    await context.sync();

    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load(["rowCount"]);
    await context.sync();

    const startRow = activeCell.rowIndex;
    const totalRows = Math.max(1, usedRange.rowCount - startRow);
    const colIndex = activeCell.columnIndex;

    const targetRange = sheet.getRangeByIndexes(startRow, colIndex, totalRows, 1);
    targetRange.load(["address", "formulas"]);
    await context.sync();

    lastActionState = {
      type: "FORMULA_FILL",
      address: targetRange.address,
      previousFormulas: targetRange.formulas
    };

    const normalizedFormula = formula.startsWith("=") ? formula : `=${formula}`;
    targetRange.formulas = Array(totalRows).fill([normalizedFormula]);

    await context.sync();
    return { success: true, address: targetRange.address, rowsApplied: totalRows };
  });
}

/**
 * Cria um gráfico nativo do Excel baseado na seleção atual
 */
export async function createExcelChart({ chartType = "ColumnClustered", title = "Análise Gráfica" }) {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Criar gráfico:", chartType, title);
    return { success: true, isMock: true };
  }

  return await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const range = context.workbook.getSelectedRange();
    range.load(["address"]);
    await context.sync();

    // Mapeamento dos tipos de gráficos da API do Excel
    let apiChartType = Excel.ChartType.columnClustered;
    const typeUpper = (chartType || "").toUpperCase();

    if (typeUpper.includes("BAR")) apiChartType = Excel.ChartType.barClustered;
    else if (typeUpper.includes("LINE")) apiChartType = Excel.ChartType.lineMarkers;
    else if (typeUpper.includes("PIE")) apiChartType = Excel.ChartType.pie;
    else if (typeUpper.includes("DOUGHNUT")) apiChartType = Excel.ChartType.doughnut;
    else if (typeUpper.includes("AREA")) apiChartType = Excel.ChartType.area;

    const chart = sheet.charts.add(apiChartType, range, Excel.ChartSeriesBy.auto);
    chart.title.text = title;
    chart.title.visible = true;
    chart.legend.position = Excel.ChartLegendPosition.right;
    chart.width = 460;
    chart.height = 300;

    // Posiciona o gráfico ao lado da tabela
    chart.top = 20;
    chart.left = 500;

    await context.sync();
    return { success: true, chartTitle: title };
  });
}

/**
 * Formatação profissional de tabela (estilo Apple / Fluent Office)
 */
export async function formatSelectedTable() {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Formatar tabela");
    return { success: true, isMock: true };
  }

  return await Excel.run(async (context) => {
    const range = context.workbook.getSelectedRange();
    range.load(["rowCount", "columnCount"]);
    await context.sync();

    // Auto-ajustar larguras de coluna
    range.format.autofitColumns();

    // Cabeçalho elegante verde escuro
    const headerRow = range.getRow(0);
    headerRow.format.fill.color = "#107C41";
    headerRow.format.font.bold = true;
    headerRow.format.font.color = "#FFFFFF";

    // Linhas alternadas (zebrado sutil)
    for (let i = 1; i < range.rowCount; i++) {
      if (i % 2 === 0) {
        const row = range.getRow(i);
        row.format.fill.color = "#F9FAFB";
      }
    }

    await context.sync();
    return { success: true };
  });
}

/**
 * Desfaz a última alteração realizada na planilha
 */
export async function undoLastExcelAction() {
  if (!lastActionState) return { success: false, message: "Nenhuma ação recente para desfazer." };

  if (typeof Excel === "undefined") {
    lastActionState = null;
    return { success: true, isMock: true };
  }

  return await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();

    if (lastActionState.type === "FORMULA" || lastActionState.type === "FORMULA_FILL") {
      const range = sheet.getRange(lastActionState.address);
      range.formulas = lastActionState.previousFormulas;
      await context.sync();
      lastActionState = null;
      return { success: true, message: "Fórmula desfeita com sucesso!" };
    }

    return { success: false, message: "Tipo de ação não reversível automaticamente." };
  });
}
