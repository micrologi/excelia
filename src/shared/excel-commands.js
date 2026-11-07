/**
 * Excelia — Excel Office.js Commands
 * Executa ações reais na planilha do Microsoft Excel Desktop via API oficial Office.js.
 */

let lastActionState = null;

/**
 * Traduz erros do Office.js / Excel para Português do Brasil com instruções claras de como corrigir
 */
export function formatExcelError(err, actionContext = "executar a ação na planilha") {
  const code = String(err?.code || "");
  const rawMsg = String(err?.message || err || "");

  if (rawMsg.includes("Como corrigir:")) {
    return rawMsg;
  }

  if (
    code === "InvalidOperationInCellEditMode" ||
    rawMsg.toLowerCase().includes("cell edit mode") ||
    rawMsg.toLowerCase().includes("editing")
  ) {
    return `Não foi possível ${actionContext} porque uma célula está em modo de edição no Excel. Como corrigir: Clique na planilha, pressione a tecla ESC ou Enter para sair da edição da célula e tente novamente.`;
  }

  if (
    code === "AccessDenied" ||
    rawMsg.toLowerCase().includes("protected") ||
    rawMsg.toLowerCase().includes("read-only")
  ) {
    return `Não foi possível ${actionContext} porque a planilha está protegida ou somente leitura. Como corrigir: Na faixa de opções do Excel, acesse a aba "Revisão" > clique em "Desproteger Planilha" e tente novamente.`;
  }

  if (code === "InvalidArgument" || code === "InvalidSelection") {
    if (actionContext.includes("fórmula") || actionContext.includes("coluna")) {
      return `O Excel recusou a sintaxe da fórmula ou o intervalo selecionado. Como corrigir: Verifique se as células ou planilhas citadas na fórmula existem no arquivo atual e selecione uma célula válida antes de clicar em inserir.`;
    }
    if (actionContext.includes("gráfico")) {
      return `Não foi possível criar o gráfico com o intervalo selecionado. Como corrigir: Selecione na planilha um intervalo contendo cabeçalhos e valores numéricos (por exemplo, A1:B10) antes de clicar em "Criar Gráfico no Excel".`;
    }
    return `O intervalo selecionado na planilha é inválido para ${actionContext}. Como corrigir: Clique em uma célula ou tabela válida dentro da planilha e tente novamente.`;
  }

  return `Falha ao ${actionContext} (${rawMsg || "erro desconhecido"}). Como corrigir: Certifique-se de que uma célula válida está selecionada na planilha, pressione ESC caso esteja editando uma célula e tente novamente.`;
}

/**
 * Mapa de funções em Português (PT-BR) para Inglês (Invariant Office.js)
 */
const PT_TO_EN_FUNCTIONS = {
  "SOMA": "SUM",
  "SOMASE": "SUMIF",
  "SOMASES": "SUMIFS",
  "SOMARPRODUTO": "SUMPRODUCT",
  "MÉDIA": "AVERAGE",
  "MEDIA": "AVERAGE",
  "MÉDIASE": "AVERAGEIF",
  "MEDIASE": "AVERAGEIF",
  "MÉDIASES": "AVERAGEIFS",
  "MEDIASES": "AVERAGEIFS",
  "SE": "IF",
  "SES": "IFS",
  "SEERRO": "IFERROR",
  "SENÃODISP": "IFNA",
  "SENAODISP": "IFNA",
  "E": "AND",
  "OU": "OR",
  "NÃO": "NOT",
  "NAO": "NOT",
  "PROCX": "XLOOKUP",
  "PROCV": "VLOOKUP",
  "PROCH": "HLOOKUP",
  "ÍNDICE": "INDEX",
  "INDICE": "INDEX",
  "CORRESP": "MATCH",
  "CORRESPX": "XMATCH",
  "DESLOC": "OFFSET",
  "INDIRETO": "INDIRECT",
  "CONT.SE": "COUNTIF",
  "CONT.SES": "COUNTIFS",
  "CONT.VALORES": "COUNTA",
  "CONT.NÚM": "COUNT",
  "CONT.NUM": "COUNT",
  "CONTAR.VAZIO": "COUNTBLANK",
  "MÁXIMO": "MAX",
  "MAXIMO": "MAX",
  "MÁXIMOSES": "MAXIFS",
  "MAXIMOSES": "MAXIFS",
  "MÍNIMO": "MIN",
  "MINIMO": "MIN",
  "MÍNIMOSES": "MINIFS",
  "MINIMOSES": "MINIFS",
  "MAIOR": "LARGE",
  "MENOR": "SMALL",
  "ARRED": "ROUND",
  "ARREDONDAR.PARA.CIMA": "ROUNDUP",
  "ARREDONDAR.PARA.BAIXO": "ROUNDDOWN",
  "INT": "INT",
  "MOD": "MOD",
  "ABS": "ABS",
  "SUBTOTAL": "SUBTOTAL",
  "ÚNICO": "UNIQUE",
  "UNICO": "UNIQUE",
  "FILTRO": "FILTER",
  "CLASSIFICAR": "SORT",
  "TRANSPOR": "TRANSPOSE",
  "CONCAT": "CONCAT",
  "CONCATENAR": "CONCATENATE",
  "UNIRTEXTO": "TEXTJOIN",
  "TEXTO": "TEXT",
  "VALOR": "VALUE",
  "ESQUERDA": "LEFT",
  "DIREITA": "RIGHT",
  "EXT.TEXTO": "MID",
  "NÚM.CARACT": "LEN",
  "NUM.CARACT": "LEN",
  "ARRUMAR": "TRIM",
  "MAIÚSCULA": "UPPER",
  "MAIUSCULA": "UPPER",
  "MINÚSCULA": "LOWER",
  "MINUSCULA": "LOWER",
  "PRI.MAIÚSCULA": "PROPER",
  "PRI.MAIUSCULA": "PROPER",
  "SUBSTITUIR": "SUBSTITUTE",
  " MUDAR": "REPLACE",
  "LOCALIZAR": "SEARCH",
  "PROCURAR": "FIND",
  "HOJE": "TODAY",
  "AGORA": "NOW",
  "DATA": "DATE",
  "ANO": "YEAR",
  "MÊS": "MONTH",
  "MES": "MONTH",
  "DIA": "DAY",
  "DIATRABALHO": "WORKDAY",
  "DIATRABALHOTOTAL": "NETWORKDAYS",
  "DATAM": "EDATE",
  "FIMMÊS": "EOMONTH",
  "FIMMES": "EOMONTH",
  "PGTO": "PMT",
  "VP": "PV",
  "VF": "FV",
  "VPL": "NPV",
  "TIR": "IRR",
  "VERDADEIRO": "TRUE",
  "FALSO": "FALSE"
};

/**
 * Normaliza a string da fórmula garantindo que comece com "=" e sem espaços extras
 */
function normalizeFormulaString(rawFormula) {
  let clean = String(rawFormula || "").trim();
  clean = clean.replace(/^`+|`+$/g, "").trim();
  if (!clean.startsWith("=")) {
    clean = `=${clean}`;
  }
  return clean;
}

/**
 * Converte uma fórmula em Português (ex: =SOMA(A3; B3; C3)) para o formato
 * invariante em Inglês exigido por range.formulas (ex: =SUM(A3, B3, C3))
 */
export function convertFormulaPtBrToEn(formula) {
  const normalized = normalizeFormulaString(formula);

  // Separa trechos dentro de aspas para não alterar textos literais
  const parts = normalized.split(/(".*?")/g);

  return parts
    .map((part, idx) => {
      // Índices ímpares são strings entre aspas
      if (idx % 2 === 1) return part;

      // Substitui ";" por "," e remove espaços desnecessários após separador
      let converted = part.replace(/\s*;\s*/g, ",");

      // Substitui nomes de funções seguidos de "("
      converted = converted.replace(
        /([A-ZÀ-Ú0-9_.]+)\s*(?=\()/gi,
        (match, fnName) => {
          const upper = fnName.toUpperCase();
          return PT_TO_EN_FUNCTIONS[upper] || fnName;
        }
      );

      return converted;
    })
    .join("");
}

/**
 * Aplica a fórmula em um range tentando primeiro formulasLocal (PT-BR)
 * e fazendo fallback automático para formulas (Inglês Invariante)
 */
async function applyFormulaToRange(context, range, rawFormula, rowsCount = 1) {
  const ptFormula = normalizeFormulaString(rawFormula);
  const enFormula = convertFormulaPtBrToEn(ptFormula);

  const buildMatrix = (f) => Array.from({ length: rowsCount }, () => [f]);

  try {
    range.formulasLocal = buildMatrix(ptFormula);
    await context.sync();
    return ptFormula;
  } catch (errLocal) {
    console.warn("formulasLocal falhou, aplicando via formulas (EN):", errLocal);
    range.formulas = buildMatrix(enFormula);
    await context.sync();
    return enFormula;
  }
}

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
 * Insere uma fórmula diretamente na célula ativa
 */
export async function insertFormulaToActiveCell(formula) {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Inserir fórmula na célula:", formula);
    return { success: true, isMock: true, address: "A1" };
  }

  try {
    return await Excel.run(async (context) => {
      const activeCell = context.workbook.getActiveCell();
      activeCell.load(["address", "formulas", "formulasLocal"]);
      await context.sync();

      // Salva estado para botão desfazer
      lastActionState = {
        type: "FORMULA",
        address: activeCell.address,
        previousFormulas: activeCell.formulas
      };

      await applyFormulaToRange(context, activeCell, formula, 1);
      activeCell.select();
      await context.sync();

      return { success: true, address: activeCell.address };
    });
  } catch (err) {
    throw new Error(formatExcelError(err, "inserir a fórmula na célula"));
  }
}

/**
 * Preenche a coluna a partir da célula ativa com a fórmula (ajustando referências relativas via autoFill)
 */
export async function fillFormulaDownColumn(formula) {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Preencher coluna com fórmula:", formula);
    return { success: true, isMock: true, rowsApplied: 10 };
  }

  try {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const selectedRange = context.workbook.getSelectedRange();
      const activeCell = context.workbook.getActiveCell();
      const usedRange = sheet.getUsedRangeOrNullObject();

      selectedRange.load(["rowCount", "rowIndex", "columnIndex"]);
      activeCell.load(["address", "rowIndex", "columnIndex", "formulas"]);
      usedRange.load(["isNullObject", "rowIndex", "rowCount"]);
      await context.sync();

      const startRow = activeCell.rowIndex;
      const colIndex = activeCell.columnIndex;

      // Determina quantas linhas preencher:
      // 1. Se o usuário selecionou várias linhas na coluna, respeita a seleção
      // 2. Caso contrário, preenche até a última linha usada da planilha (ou 10 linhas se estiver no fim/vazia)
      let totalRows = 1;
      if (selectedRange.rowCount > 1) {
        totalRows = selectedRange.rowCount;
      } else if (!usedRange.isNullObject) {
        const lastUsedRowIndex = usedRange.rowIndex + usedRange.rowCount - 1;
        if (lastUsedRowIndex > startRow) {
          totalRows = lastUsedRowIndex - startRow + 1;
        } else {
          totalRows = 10;
        }
      } else {
        totalRows = 10;
      }

      const targetRange = sheet.getRangeByIndexes(startRow, colIndex, totalRows, 1);
      targetRange.load(["address", "formulas"]);
      await context.sync();

      lastActionState = {
        type: "FORMULA_FILL",
        address: targetRange.address,
        previousFormulas: targetRange.formulas
      };

      // 1) Aplica a fórmula na célula inicial
      await applyFormulaToRange(context, activeCell, formula, 1);

      // 2) Se houver mais de 1 linha, usa autoFill para ajustar referências relativas (ex: A3 -> A4 -> A5)
      if (totalRows > 1) {
        try {
          activeCell.autoFill(targetRange, Excel.AutoFillType.fillDefault);
          await context.sync();
        } catch (autoFillErr) {
          console.warn("autoFill falhou, preenchendo diretamente:", autoFillErr);
          await applyFormulaToRange(context, targetRange, formula, totalRows);
        }
      }

      targetRange.select();
      await context.sync();

      return { success: true, address: targetRange.address, rowsApplied: totalRows };
    });
  } catch (err) {
    throw new Error(formatExcelError(err, "preencher a coluna com a fórmula"));
  }
}

/**
 * Cria um gráfico nativo do Excel baseado na seleção atual
 */
export async function createExcelChart({ chartType = "ColumnClustered", title = "Análise Gráfica" }) {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Criar gráfico:", chartType, title);
    return { success: true, isMock: true };
  }

  try {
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
  } catch (err) {
    throw new Error(formatExcelError(err, "criar o gráfico na planilha"));
  }
}

/**
 * Formatação profissional de tabela (estilo Apple / Fluent Office)
 */
export async function formatSelectedTable() {
  if (typeof Excel === "undefined") {
    console.log("[SIMULAÇÃO] Formatar tabela");
    return { success: true, isMock: true };
  }

  try {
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
  } catch (err) {
    throw new Error(formatExcelError(err, "formatar a tabela selecionada"));
  }
}

/**
 * Desfaz a última alteração realizada na planilha
 */
export async function undoLastExcelAction() {
  if (!lastActionState) {
    return {
      success: false,
      message:
        "Nenhuma ação recente registrada para desfazer. Como corrigir: Clique na planilha do Excel e utilize o atalho Ctrl+Z (Windows) ou Cmd+Z (Mac) para desfazer alterações anteriores."
    };
  }

  if (typeof Excel === "undefined") {
    lastActionState = null;
    return { success: true, isMock: true };
  }

  try {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();

      if (lastActionState.type === "FORMULA" || lastActionState.type === "FORMULA_FILL") {
        // Remove o nome da planilha do address se houver (ex: "Planilha1!A1" -> "A1")
        const localAddress = lastActionState.address.includes("!")
          ? lastActionState.address.split("!")[1]
          : lastActionState.address;
        const range = sheet.getRange(localAddress);
        range.formulas = lastActionState.previousFormulas;
        await context.sync();
        lastActionState = null;
        return { success: true, message: "Fórmula desfeita com sucesso!" };
      }

      return {
        success: false,
        message:
          "Este tipo de ação não pode ser revertido automaticamente pelo botão. Como corrigir: Clique diretamente na planilha do Excel e pressione Ctrl+Z (Windows) ou Cmd+Z (Mac)."
      };
    });
  } catch (err) {
    return {
      success: false,
      message: formatExcelError(err, "desfazer a última ação")
    };
  }
}
