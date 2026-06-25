/**
 * core.gs
 * Configuração central do sistema — nomes das abas e função utilitária
 * para abrir a planilha. Toda a aplicação depende deste arquivo.
 */

/**
 * Ponto de entrada do webapp. Por enquanto, serve uma página mínima só
 * para validar a autenticação de ponta a ponta, antes de existir qualquer
 * tela de verdade.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('listaDemandas')
    .setTitle('DAPC - Demandas')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Nomes das abas, exatamente como estão na planilha (camelCase, sem espaço/acento)
const ABAS = {
  USUARIOS: 'usuarios',
  UNIDADES: 'unidades',
  CATEGORIAS: 'categorias',
  STATUS: 'status',
  TIPOS_ENTREGA: 'tiposEntrega',
  DEMANDAS: 'demandas',
  HISTORICO_STATUS: 'historicoStatus',
  ENTREGAS: 'entregas',
  OBSERVACOES: 'observacoes',
  PCA: 'PCA-REF' // aba de referência, somente leitura — nunca escrever aqui
};

/**
 * Retorna a planilha à qual este script está vinculado.
 * (Este projeto deve ser criado via Extensões > Apps Script, de dentro da própria planilha PCA 2026.)
 */
function getPlanilha() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Retorna o objeto Sheet de uma aba pelo nome (use as constantes de ABAS).
 * Lança um erro claro se a aba não existir — evita bugs silenciosos por nome digitado errado.
 */
function getAba(nomeAba) {
  const aba = getPlanilha().getSheetByName(nomeAba);
  if (!aba) {
    throw new Error('Aba não encontrada: "' + nomeAba + '". Verifique o nome em ABAS (core.gs).');
  }
  return aba;
}
