/**
 * ============================================================
 *  SISTEMA DE RESUMO DE INSCRIÇÕES — Google Apps Script
 * ============================================================
 *  Atividade 3 — Leitura e resumo dos dados da planilha
 *  de inscrições criada na Atividade 2.
 *
 *  Funcionalidades:
 *    • Lê os dados da aba "Inscrições"
 *    • Gera resumo com total, contagem por campus,
 *      por programa e por status
 *    • Grava o resultado na aba "Resumo_Script"
 *    • Exibe um alerta com os totais no próprio Sheets
 *    • Adiciona um menu personalizado à planilha
 * ============================================================
 */


// ── CONFIGURAÇÕES ─────────────────────────────────────────────
const ABA_DADOS   = "Inscrições";       // Nome da aba com os dados
const ABA_RESUMO  = "Resumo_Script";    // Aba onde o resumo será gravado
const LINHA_INICIO = 4;                 // Primeira linha com dados (pula cabeçalho)

// Índices das colunas na aba Inscrições (base 0)
const COL = {
  ANO:       0,   // A - Ano
  DATA:      1,   // B - Data da Inscrição
  NOME:      2,   // C - Nome do Estudante
  CPF:       3,   // D - CPF
  CAMPUS:    4,   // E - Campus
  CURSO:     5,   // F - Curso
  PROGRAMA:  6,   // G - Programa Solicitado
  TURNO:     7,   // H - Turno
  STATUS:    8,   // I - Status
  OBS:       9,   // J - Observações
};


// ── MENU PERSONALIZADO ────────────────────────────────────────
/**
 * Executado automaticamente ao abrir a planilha.
 * Adiciona o menu "Inscrições" na barra do Google Sheets.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Inscrições")
    .addItem("Gerar Resumo Completo", "gerarResumo")
    .addSeparator()
    .addItem("Ver Total de Inscrições", "mostrarTotalAlert")
    .addItem("Ver Inscrições por Campus", "mostrarCampusAlert")
    .addToUi();
}


// ── FUNÇÃO PRINCIPAL ──────────────────────────────────────────
/**
 * Lê todos os dados da aba de Inscrições, calcula os resumos
 * e grava os resultados na aba Resumo_Script.
 */
function gerarResumo() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const dados  = lerDados(ss);

  if (dados.length === 0) {
    SpreadsheetApp.getUi().alert("Nenhum dado encontrado na aba Inscrições.");
    return;
  }

  const resumo = calcularResumo(dados);
  gravarResumo(ss, resumo);

  SpreadsheetApp.getUi().alert(
    "Resumo gerado com sucesso!\n\n" +
    `Total de inscrições: ${resumo.total}\n` +
    `Campus distintos: ${Object.keys(resumo.porCampus).length}\n\n` +
    "Confira a aba 'Resumo_Script' para o relatório completo."
  );
}


// ── LEITURA DOS DADOS ─────────────────────────────────────────
/**
 * Lê todos os dados válidos da aba de Inscrições.
 * Ignora linhas em branco (sem nome de estudante).
 *
 * @param {Spreadsheet} ss - Objeto da planilha ativa
 * @returns {Array} Array de objetos com os dados de cada inscrição
 */
function lerDados(ss) {
  const aba       = ss.getSheetByName(ABA_DADOS);
  const ultimaLinha = aba.getLastRow();

  if (ultimaLinha < LINHA_INICIO) return [];

  const intervalo = aba.getRange(LINHA_INICIO, 1, ultimaLinha - LINHA_INICIO + 1, 10);
  const valores   = intervalo.getValues();

  return valores
    .filter(linha => linha[COL.NOME] !== "")   // ignora linhas em branco
    .map(linha => ({
      ano:      linha[COL.ANO],
      data:     linha[COL.DATA],
      nome:     linha[COL.NOME],
      cpf:      linha[COL.CPF],
      campus:   linha[COL.CAMPUS],
      curso:    linha[COL.CURSO],
      programa: linha[COL.PROGRAMA],
      turno:    linha[COL.TURNO],
      status:   linha[COL.STATUS],
      obs:      linha[COL.OBS],
    }));
}


// ── CÁLCULO DO RESUMO ─────────────────────────────────────────
/**
 * Recebe o array de inscrições e retorna um objeto
 * com todos os agrupamentos calculados.
 *
 * @param {Array} dados - Array de objetos de inscrição
 * @returns {Object} Objeto com total, porCampus, porPrograma, porStatus, porAno
 */
function calcularResumo(dados) {
  const resumo = {
    total:       dados.length,
    porCampus:   {},
    porPrograma: {},
    porStatus:   {},
    porAno:      {},
    porTurno:    {},
  };

  dados.forEach(inscricao => {
    contabilizar(resumo.porCampus,   inscricao.campus   || "Não informado");
    contabilizar(resumo.porPrograma, inscricao.programa || "Não informado");
    contabilizar(resumo.porStatus,   inscricao.status   || "Não informado");
    contabilizar(resumo.porAno,      inscricao.ano      || "Não informado");
    contabilizar(resumo.porTurno,    inscricao.turno    || "Não informado");
  });

  return resumo;
}

/**
 * Incrementa o contador de uma chave em um objeto de agrupamento.
 * Se a chave não existir, cria com valor 1.
 *
 * @param {Object} obj - Objeto de agrupamento
 * @param {string} chave - Valor a contabilizar
 */
function contabilizar(obj, chave) {
  obj[chave] = (obj[chave] || 0) + 1;
}


// ── GRAVAÇÃO DO RESUMO ────────────────────────────────────────
/**
 * Cria (ou limpa) a aba Resumo_Script e grava todos os
 * agrupamentos calculados com formatação visual.
 *
 * @param {Spreadsheet} ss     - Objeto da planilha ativa
 * @param {Object}      resumo - Objeto com os dados calculados
 */
function gravarResumo(ss, resumo) {
  // Cria a aba se não existir, ou limpa se já existir
  let aba = ss.getSheetByName(ABA_RESUMO);
  if (!aba) {
    aba = ss.insertSheet(ABA_RESUMO);
  } else {
    aba.clearContents();
    aba.clearFormats();
  }

  let linha = 1;

  // ── Título principal
  linha = escreverTitulo(aba, linha,
    "RESUMO DE INSCRIÇÕES — GERADO POR APPS SCRIPT");

  // ── Data e hora de geração
  aba.getRange(linha, 1, 1, 2).setValues([[
    "Gerado em:",
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy 'às' HH:mm:ss")
  ]]).setFontStyle("italic").setFontColor("#555555");
  linha += 2;

  // ── Total geral
  linha = escreverSecao(aba, linha, "TOTAL GERAL DE INSCRIÇÕES");
  aba.getRange(linha, 1).setValue("Total").setFontWeight("bold");
  aba.getRange(linha, 2).setValue(resumo.total).setFontWeight("bold").setFontSize(14);
  linha += 2;

  // ── Por campus
  linha = escreverSecao(aba, linha, "INSCRIÇÕES POR CAMPUS");
  linha = escreverTabela(aba, linha, resumo.porCampus, resumo.total, "Campus");

  // ── Por programa
  linha = escreverSecao(aba, linha, "INSCRIÇÕES POR PROGRAMA");
  linha = escreverTabela(aba, linha, resumo.porPrograma, resumo.total, "Programa");

  // ── Por status
  linha = escreverSecao(aba, linha, "INSCRIÇÕES POR STATUS");
  linha = escreverTabela(aba, linha, resumo.porStatus, resumo.total, "Status");

  // ── Por ano
  linha = escreverSecao(aba, linha, "INSCRIÇÕES POR ANO");
  linha = escreverTabela(aba, linha, resumo.porAno, resumo.total, "Ano");

  // ── Por turno
  linha = escreverSecao(aba, linha, "INSCRIÇÕES POR TURNO");
  linha = escreverTabela(aba, linha, resumo.porTurno, resumo.total, "Turno");

  // Ajusta largura das colunas
  aba.setColumnWidth(1, 220);
  aba.setColumnWidth(2, 120);
  aba.setColumnWidth(3, 120);

  // Navega para a aba gerada
  ss.setActiveSheet(aba);
  aba.setFrozenRows(0);
}


// ── HELPERS DE FORMATAÇÃO ─────────────────────────────────────
/**
 * Grava um título principal com fundo azul escuro e texto branco.
 */
function escreverTitulo(aba, linha, texto) {
  const range = aba.getRange(linha, 1, 1, 3);
  range.merge()
       .setValue(texto)
       .setBackground("#1F3864")
       .setFontColor("#FFFFFF")
       .setFontWeight("bold")
       .setFontSize(13)
       .setHorizontalAlignment("center");
  aba.setRowHeight(linha, 32);
  return linha + 2;
}

/**
 * Grava um cabeçalho de seção com fundo azul médio.
 */
function escreverSecao(aba, linha, texto) {
  const range = aba.getRange(linha, 1, 1, 3);
  range.merge()
       .setValue(texto)
       .setBackground("#2E75B6")
       .setFontColor("#FFFFFF")
       .setFontWeight("bold")
       .setFontSize(10)
       .setHorizontalAlignment("left");
  aba.setRowHeight(linha, 24);
  return linha + 1;
}

/**
 * Grava os cabeçalhos e linhas de uma tabela de agrupamento.
 * Ordena do maior para o menor valor.
 * Inclui coluna de percentual.
 *
 * @param {Sheet}  aba    - Aba destino
 * @param {number} linha  - Linha inicial
 * @param {Object} obj    - Objeto { chave: contagem }
 * @param {number} total  - Total geral para calcular percentual
 * @param {string} rotulo - Rótulo da primeira coluna
 * @returns {number} Próxima linha disponível
 */
function escreverTabela(aba, linha, obj, total, rotulo) {
  // Cabeçalho da tabela
  const cabecalho = aba.getRange(linha, 1, 1, 3);
  cabecalho.setValues([[rotulo, "Quantidade", "% do Total"]])
           .setBackground("#D9E1F2")
           .setFontWeight("bold")
           .setHorizontalAlignment("center");
  linha++;

  // Ordena os itens do maior para o menor
  const itens = Object.entries(obj).sort((a, b) => b[1] - a[1]);

  itens.forEach(([chave, qtd], i) => {
    const percentual = total > 0 ? (qtd / total * 100).toFixed(1) + "%" : "0%";
    const bg = i % 2 === 0 ? "#FFFFFF" : "#EBF0FA";

    aba.getRange(linha, 1).setValue(chave).setBackground(bg);
    aba.getRange(linha, 2).setValue(qtd).setHorizontalAlignment("center").setBackground(bg);
    aba.getRange(linha, 3).setValue(percentual).setHorizontalAlignment("center").setBackground(bg);
    linha++;
  });

  return linha + 1; // espaço entre seções
}


// ── ALERTAS RÁPIDOS ───────────────────────────────────────────
/**
 * Exibe um alerta simples com o total de inscrições.
 * Acessível pelo menu sem gerar a aba de resumo.
 */
function mostrarTotalAlert() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const dados = lerDados(ss);
  SpreadsheetApp.getUi().alert(
    `Total de Inscrições\n\nForam encontradas ${dados.length} inscrição(ões) na planilha.`
  );
}

/**
 * Exibe um alerta com a contagem de inscrições por campus.
 */
function mostrarCampusAlert() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const dados  = lerDados(ss);
  const resumo = calcularResumo(dados);

  const linhas = Object.entries(resumo.porCampus)
    .sort((a, b) => b[1] - a[1])
    .map(([campus, qtd]) => `• ${campus}: ${qtd}`)
    .join("\n");

  SpreadsheetApp.getUi().alert(
    `Inscrições por Campus\n\nTotal: ${resumo.total}\n\n${linhas}`
  );
}
