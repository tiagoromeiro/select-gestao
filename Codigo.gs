/**
 * Select Máquinas Agrícolas: gestão na nuvem.
 *
 * Execute a função "instalar" uma única vez. Ela cria, na sua conta Google:
 *   1. Saídas Select           (preenchida pela Mafalda)
 *   2. Controle Financeiro     (só Tiago e Douglas)
 *   3. Vendedores Select       (recebe o formulário e guarda metas e senhas)
 * Depois, publique como App da Web para ligar o formulário e o painel.
 */
const ANO_INICIAL = 2027;
const FUSO = 'America/Sao_Paulo';
const ULTIMA_LINHA = 1500; // limite das abas de despesas
const LINHAS_INVESTIMENTOS = 100;
const LINHAS_RECEITAS = 500;
const ANOS = [2026, 2027, 2028, 2029, 2030];
const L0 = 5; // primeira linha de lançamento em todas as abas (cabeçalho na linha 4)
const VERDE = '#37634c', VERDE_CLARO = '#e3ede7', LARANJA = '#de5c28', CINZA = '#f3f5f3';
const MOEDA = '#,##0.00;[red]-#,##0.00;"-"';
const MOEDA_INT = '#,##0;[red]-#,##0;"-"'; // Controle Financeiro: sem casas decimais na tela
const DATA = 'dd/mm/yyyy';
const MESES = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
const PECAS = 'Setor de Peças';

const CADASTRO_SAIDAS = {
  'Administrativa': ['Água', 'Aluguel', 'Café', 'Celular', 'Energia elétrica', 'Gráfica', 'Internet', 'Material de escritório', 'Material de limpeza', 'Outros', 'Segurança', 'Sistemas', 'Tarifas bancárias', 'Tarifas cartório', 'Loja de Peças'],
  'Folha de Pagamento': ['13º salário', 'Bonificações', 'Comissões', 'Férias + 1/3', 'FGTS', 'Plano de saúde', 'Pró-labore', 'Seguro de vida', 'Vale alimentação/refeição', 'Vale transporte'],
  'Contador e Tributos': ['Contabilidade', 'DARF', 'ICMS', 'Lucro Presumido', 'Outros', 'Sistemas', 'Taxas de licenciamento', 'Taxas municipais'],
  'Marketing': ['Agência', 'Patrocínio', 'Trafego', 'Site'],
  'Operacional': ['Combustível', 'Frete de compra', 'Frete de venda', 'Manutenção de máquina própria', 'Manutenção de máquina terceiro', 'Peças e reposição', 'Reforma de máquina', 'Seguro das máquinas', 'Serviço de Munck'],
  'Melhorias': ['Ampliação', 'Infraestrutura', 'Manutenção', 'Pintura', 'Reforma'],
  'Lazer': ['Churrasco', 'Outros'],
  'Aquisições': ['Maquinário', 'Outros'],
  'Sócios': ['Retirada'],
  'Setor de Peças': ['Administrativo', 'Comissões', 'Compra de Peças', 'Contador', 'Folha de Pagamento', 'Impostos e Taxas', 'Manutenção', 'Marketing', 'Material de Escritório', 'Outras Despesas', 'Sistemas', 'Tarifa bancária']
};
const CADASTRO_CONTROLE = {
  'Origem da Receita': ['Intermediário', 'Da Loja', 'Sucata', 'Resgate Aplicação', 'Outros'],
  'Investimentos': ['Compra de máquinas', 'Renda Fixa', 'Poupança']
};

/* ------------------------------------------------------------------ Instalação */

function instalar() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SAIDAS')) p.setProperty('SAIDAS', criarSaidas_());
  if (!p.getProperty('CONTROLE')) p.setProperty('CONTROLE', criarControle_(p.getProperty('SAIDAS')));
  if (!p.getProperty('VENDEDORES')) p.setProperty('VENDEDORES', criarVendedores_());
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'aoEditarSaidas'; })) {
    ScriptApp.newTrigger('aoEditarSaidas').forSpreadsheet(p.getProperty('SAIDAS')).onEdit().create();
  }
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'aoEditarControle'; })) {
    ScriptApp.newTrigger('aoEditarControle').forSpreadsheet(p.getProperty('CONTROLE')).onEdit().create();
  }
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'aoMudarSaidas'; })) {
    ScriptApp.newTrigger('aoMudarSaidas').forSpreadsheet(p.getProperty('SAIDAS')).onChange().create();
    ScriptApp.newTrigger('aoMudarControle').forSpreadsheet(p.getProperty('CONTROLE')).onChange().create();
  }
  mostrarLinks();
}

function mostrarLinks() {
  const p = PropertiesService.getScriptProperties();
  ['SAIDAS', 'CONTROLE', 'VENDEDORES'].forEach(function (k) {
    const ss = SpreadsheetApp.openById(p.getProperty(k));
    console.log(ss.getName() + ': ' + ss.getUrl());
  });
}

function novaPlanilha_(nome, abas) {
  const ss = SpreadsheetApp.create(nome);
  ss.setSpreadsheetLocale('pt_BR');
  ss.setSpreadsheetTimeZone(FUSO);
  abas.forEach(function (a, i) {
    if (i === 0) ss.getSheets()[0].setName(a); else ss.insertSheet(a, i);
  });
  return ss;
}

function garantirLinhas_(aba, n) {
  const falta = n - aba.getMaxRows();
  if (falta > 0) aba.insertRowsAfter(aba.getMaxRows(), falta);
}

function cabecalho_(aba, titulo, aviso, colunas) {
  aba.setHiddenGridlines(true);
  aba.getRange(2, 1).setValue(titulo).setFontSize(14).setFontWeight('bold').setFontColor(VERDE);
  aba.getRange(3, 1).setValue(aviso).setFontColor('#666666').setFontStyle('italic');
  aba.getRange(4, 1, 1, colunas.length).setValues([colunas.map(function (c) { return c[0]; })])
    .setBackground(VERDE).setFontColor('#ffffff').setFontWeight('bold').setVerticalAlignment('middle').setHorizontalAlignment('center');
  aba.setRowHeight(4, 30);
  colunas.forEach(function (c, i) { aba.setColumnWidth(i + 1, c[1]); });
  aba.setFrozenRows(4);
}

function lista_(valores, soDaLista) {
  return SpreadsheetApp.newDataValidation().requireValueInList(valores, true).setAllowInvalid(!soDaLista).build();
}
function regraValor_(celula) {
  return SpreadsheetApp.newDataValidation().requireFormulaSatisfied('=ISNUMBER(' + celula + ')')
    .setHelpText('Digite só o número, por exemplo 1250,00').setAllowInvalid(false).build();
}
function regraData_() {
  return SpreadsheetApp.newDataValidation().requireDate().setHelpText('Digite a data assim: 15/01/2027').setAllowInvalid(false).build();
}
/** Coluna calculada, escrita só no cabeçalho: ninguém apaga a fórmula ao lançar ou ordenar. */
function colunaAno_(ref, alt) {
  const c = ref + '4:' + ref, a = alt ? alt + '4:' + alt : null;
  return '=ARRAYFORMULA(IF(ROW(' + c + ')=4;"Ano";IF(ISNUMBER(' + c + ');YEAR(' + c + ')' + (a ? ';IF(ISNUMBER(' + a + ');YEAR(' + a + ');"")' : ';""') + ')))';
}
function colunaMes_(ref) { return '=ARRAYFORMULA(IF(ROW(' + ref + '4:' + ref + ')=4;"Mês";IF(ISNUMBER(' + ref + '4:' + ref + ');TEXT(' + ref + '4:' + ref + ';"mmmm");"")))'; }

function gravarCadastro_(aba, cadastro, aviso) {
  const tipos = Object.keys(cadastro);
  cabecalho_(aba, 'CADASTRO DE ITENS', aviso, tipos.map(function (t) { return [t, 190]; }));
  const n = Math.max.apply(null, tipos.map(function (t) { return cadastro[t].length; }));
  const linhas = [];
  for (let i = 0; i < n; i++) linhas.push(tipos.map(function (t) { return cadastro[t][i] || ''; }));
  aba.getRange(L0, 1, n, tipos.length).setValues(linhas);
}

function lerCadastro_(ss) {
  const v = ss.getSheetByName('Cadastro').getDataRange().getValues();
  const r = {};
  v[3].forEach(function (t, c) {
    if (!t) return;
    const itens = [];
    for (let i = L0 - 1; i < v.length; i++) {
      const x = String(v[i][c]).trim();
      if (x && itens.indexOf(x) < 0) itens.push(x);
    }
    r[String(t).trim()] = itens;
  });
  return r;
}

/* ------------------------------------------------------------------ 1. Saídas */

function criarSaidas_() {
  const ss = novaPlanilha_('Saídas Select ' + ANO_INICIAL, ['Despesas', 'Loja de Peças', 'Resumo', 'Cadastro']);
  gravarCadastro_(ss.getSheetByName('Cadastro'), CADASTRO_SAIDAS, 'Para criar um item novo, escreva embaixo do tipo. Ele entra na lista e no Resumo sozinho.');
  const tipos = Object.keys(CADASTRO_SAIDAS).filter(function (t) { return t !== PECAS; });
  montarLancamentos_(ss.getSheetByName('Despesas'), 'DESPESAS', tipos, true);
  montarLancamentos_(ss.getSheetByName('Loja de Peças'), 'LOJA DE PEÇAS', [PECAS], false);
  desenharResumoSaidas_(ss);
  return ss.getId();
}

function montarLancamentos_(aba, titulo, tipos, comMaquina) {
  const n = ULTIMA_LINHA;
  garantirLinhas_(aba, n);
  const colunas = [['Valor R$', 110], ['Tipo de Gasto', 160], ['Detalhamento', 220], ['Forma', 90], ['Data', 100], ['NF', 110], ['Mês', 95], ['Observação', 380]];
  if (comMaquina) colunas.push(['Despesa', 240]);
  cabecalho_(aba, titulo, '', colunas);
  aba.hideRows(3);
  aba.getRange('G4').setFormula(colunaMes_('E'));
  const q = n - L0 + 1;
  aba.getRange(L0, 1, q, 1).setNumberFormat('#,##0.00').setDataValidation(regraValor_('A5'));
  aba.getRange(L0, 2, q, 1).setDataValidation(lista_(tipos, true));
  aba.getRange(L0, 3, q, 1).setDataValidation(lista_(comMaquina ? todosDetalhes_(CADASTRO_SAIDAS) : CADASTRO_SAIDAS[PECAS], true));
  aba.getRange(L0, 4, q, 1).setDataValidation(lista_(['PIX', 'Boleto', 'Débito'], true));
  aba.getRange(L0, 5, q, 1).setNumberFormat(DATA).setDataValidation(regraData_());
  aba.getRange(L0, 6, q, 1).setDataValidation(lista_(['Sim', 'Não', 'Não se Aplica'], true));
  aba.getRange(L0, 7, q, 1).setFontColor('#888888');
  linhasCinza_(aba, colunas.length);
  aba.getRange(4, 1, n - 3, colunas.length).createFilter();
  aba.getRange('A1:I4').protect().setWarningOnly(true).setDescription('Cabeçalho com fórmulas');
}
/** Linha fina cinza-clara embaixo de cada lançamento, em todas as colunas. */
function linhasCinza_(aba, colunas) {
  aba.getRange(L0, 1, aba.getMaxRows() - L0 + 1, colunas).setBorder(null, false, true, false, false, true, '#d9d9d9', SpreadsheetApp.BorderStyle.SOLID);
}
/** Antes de escolher o tipo, a lista mostra todos os detalhamentos. */
function todosDetalhes_(cad) {
  const l = [];
  Object.keys(cad).forEach(function (t) { if (t !== PECAS) cad[t].forEach(function (d) { if (l.indexOf(d) < 0) l.push(d); }); });
  return l.sort(function (a, b) { return a.localeCompare(b, 'pt-BR'); });
}
/** Aplica as linhas cinza e a setinha do detalhamento em todas as linhas, sem mexer nos lançamentos. */
function ajustarVisual() {
  const s = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SAIDAS')), d = s.getSheetByName('Despesas');
  linhasCinza_(d, 9);
  linhasCinza_(s.getSheetByName('Loja de Peças'), 8);
  aplicarDetalhes_(d, L0, d.getMaxRows(), lerCadastro_(s));
}
/** Em cada linha, a lista de detalhamento mostra só as opções do tipo escolhido. */
function aplicarDetalhes_(aba, l1, l2, cad) {
  if (l2 < l1) return;
  const tipos = aba.getRange(l1, 2, l2 - l1 + 1, 1).getValues();
  const regras = {}, todos = lista_(todosDetalhes_(cad), true);
  Object.keys(cad).forEach(function (t) { regras[t] = cad[t].length ? lista_(cad[t], true) : todos; });
  aba.getRange(l1, 3, l2 - l1 + 1, 1).setDataValidations(tipos.map(function (t) { return [regras[t[0]] || todos]; }));
}

/** Retira Nº e Origem das planilhas já criadas, sem perder lançamentos. Pode ser executada mais de uma vez. */
function retirarNumeroEOrigem() {
  const p = PropertiesService.getScriptProperties(), s = SpreadsheetApp.openById(p.getProperty('SAIDAS')), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  const cad = lerCadastro_(s);
  [['Despesas', 'DESPESAS', true], ['Loja de Peças', 'LOJA DE PEÇAS', false]].forEach(function (x) {
    const aba = s.getSheetByName(x[0]);
    if (aba.getRange('A4').getValue() !== 'Nº') return;
    if (aba.getFilter()) aba.getFilter().remove();
    aba.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (q) { q.remove(); });
    aba.deleteColumn(3);
    aba.deleteColumn(1);
    montarLancamentos_(aba, x[1], x[2] ? Object.keys(cad).filter(function (t) { return t !== PECAS; }) : [PECAS], x[2]);
    if (x[2]) aplicarDetalhes_(aba, L0, aba.getMaxRows(), cad);
  });
  const cc = c.getSheetByName('Cadastro'), col = cc.getRange(4, 1, 1, cc.getLastColumn()).getValues()[0].indexOf('Pago por');
  if (col >= 0) cc.deleteColumn(col + 1);
  espelharSaidas_(c, s.getId());
  desenharResumoSaidas_(s);
  desenharResumoControle_(c, cad);
}
/** Ajustes do Controle já criado: coluna Ano nas receitas, investimentos até a linha 100, ano escolhível no Resumo. */
function ajustarControle() {
  const p = PropertiesService.getScriptProperties(), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  [['Receitas', 'N', 14, colunaAno_('K', 'H')], ['Receitas Peças', 'J', 10, colunaAno_('F')]].forEach(function (x) {
    const aba = c.getSheetByName(x[0]);
    if (aba.getRange(x[1] + '4').getValue() === 'Ano') return;
    if (aba.getFilter()) aba.getFilter().remove();
    aba.getRange(x[1] + '4').setFormula(x[3]).setBackground(VERDE).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
    aba.setColumnWidth(x[2], 70);
    aba.getRange(4, 1, aba.getMaxRows() - 3, x[2]).createFilter();
  });
  const inv = c.getSheetByName('Investimentos'), sobra = inv.getMaxRows() - LINHAS_INVESTIMENTOS;
  if (sobra > 0) {
    if (inv.getRange(LINHAS_INVESTIMENTOS + 1, 1, sobra, 7).getValues().some(function (l) { return l.some(function (x) { return x !== ''; }); })) throw new Error('Há investimentos abaixo da linha ' + LINHAS_INVESTIMENTOS);
    inv.deleteRows(LINHAS_INVESTIMENTOS + 1, sobra);
  }
  desenharResumoControle_(c, lerCadastro_(SpreadsheetApp.openById(p.getProperty('SAIDAS'))));
}

/**
 * Ajustes de 26/12: Receitas até a linha 500 com escolha de ano em F2, abas de 2026 ocultas
 * e resultados "Não atendeu" e "Retornar depois" retirados do formulário dos vendedores.
 */
function ajustarReceitas() {
  const p = PropertiesService.getScriptProperties(), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  const rec = c.getSheetByName('Receitas'), sobra = rec.getMaxRows() - LINHAS_RECEITAS;
  if (sobra > 0) {
    if (rec.getRange(LINHAS_RECEITAS + 1, 1, sobra, 13).getValues().some(function (l) { return l.some(function (x) { return x !== ''; }); })) throw new Error('Há receitas abaixo da linha ' + LINHAS_RECEITAS);
    rec.deleteRows(LINHAS_RECEITAS + 1, sobra);
  }
  anoReceitas_(rec);
  ocultar2026_(c);
  const l = abrirVendedores_().getSheetByName('Listas'), n = l.getMaxRows() - L0 + 1;
  const res = l.getRange(L0, 3, n, 1).getValues().map(function (r) { return r[0]; }).filter(function (x) { return x !== '' && ['Não atendeu', 'Retornar depois'].indexOf(String(x)) < 0; });
  l.getRange(L0, 3, n, 1).clearContent();
  if (res.length) l.getRange(L0, 3, res.length, 1).setValues(res.map(function (x) { return [x]; }));
}
/** Escolha de ano nas abas de receitas: rótulo + lista, que filtra a coluna Ano. Linhas ainda sem data continuam à vista. */
const FILTRO_ANO = { 'Receitas': { cel: 'C2', col: 13, letra: 'M' }, 'Receitas Peças': { cel: 'E2', col: 10, letra: 'J' } };
function anoReceitas_(aba) {
  const f = FILTRO_ANO[aba.getName()], ano = aba.getRange(f.cel);
  ano.offset(0, -1).setValue('ANO:').setHorizontalAlignment('right').setFontWeight('bold').setFontColor(VERDE);
  ano.setDataValidation(lista_(['Todos'].concat(ANOS.map(String)), true)).setHorizontalAlignment('center').setFontWeight('bold').setBackground('#fdeee5');
  if (ano.getValue() === '') ano.setValue(ANO_INICIAL);
  ano.setNote('Troque o ano para ver só as receitas daquele ano. "Todos" mostra tudo.');
  filtrarAno_(aba);
}
function filtrarAno_(aba) {
  const c = FILTRO_ANO[aba.getName()];
  let f = aba.getFilter();
  if (!f) f = aba.getRange(4, 1, aba.getMaxRows() - 3, c.col).createFilter();
  const v = String(aba.getRange(c.cel).getValue());
  if (v === 'Todos' || v === '') f.removeColumnFilterCriteria(c.col);
  else f.setColumnFilterCriteria(c.col, SpreadsheetApp.newFilterCriteria().whenFormulaSatisfied('=OR($' + c.letra + '5="";$' + c.letra + '5=' + Number(v) + ')').build());
}
function ocultar2026_(c) { ['Despesas 2026', 'Despesas Peças 2026'].forEach(function (n) { const a = c.getSheetByName(n); if (a && !a.isSheetHidden()) a.hideSheet(); }); }

/** Ajustes de 26/12 (tarde): títulos, ano do Resumo em D2, ano das receitas em C2/E2 e abas auxiliares ocultas. */
function ajustarTitulos() {
  const p = PropertiesService.getScriptProperties(), sa = SpreadsheetApp.openById(p.getProperty('SAIDAS')), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  sa.getSheetByName('Despesas').getRange('A2').setValue('DESPESAS');
  sa.getSheetByName('Loja de Peças').getRange('A2').setValue('LOJA DE PEÇAS');
  esconder_(sa, ['Cadastro']);
  [['Despesas', 'DESPESAS'], ['Despesas Peças', 'DESPESAS DA LOJA DE PEÇAS']].forEach(function (x) {
    const a = c.getSheetByName(x[0]);
    a.getRange('A2').setValue(x[1]); a.getRange('A3').clearContent();
  });
  const rec = c.getSheetByName('Receitas');
  rec.getRange('E2:F2').clearContent().clearDataValidations().clearNote().setBackground(null).setFontWeight('normal');
  rec.getRange('A3').clearContent();
  anoReceitas_(rec);
  anoReceitas_(c.getSheetByName('Receitas Peças'));
  const res = c.getSheetByName('Resumo');
  if (res.getRange('D2').getValue() === '') res.getRange('D2').setValue(Number(res.getRange('C3').getValue()) || ANO_INICIAL);
  desenharResumoControle_(c, lerCadastro_(sa));
  esconder_(c, ['Cadastro', 'Acesso']);
}
function esconder_(ss, nomes) { nomes.forEach(function (n) { const a = ss.getSheetByName(n); if (a && !a.isSheetHidden()) a.hideSheet(); }); }
/** Nomes novos das origens de receita (26/12). */
const NOVA_ORIGEM = { 'Intermédio': 'Intermediário', 'Da loja': 'Da Loja' };
/** Linha inteira das Receitas na cor do Status: Recebido verde, Sócios amarelo, Pendente vermelho, Indefinido cinza. */
function coresStatus_(rec) {
  const faixa = rec.getRange(L0, 1, rec.getMaxRows() - L0 + 1, 13);
  const cor = function (st, fundo) { return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$I' + L0 + '="' + st + '"').setBackground(fundo).setRanges([faixa]).build(); };
  rec.setConditionalFormatRules([cor('Recebido', '#d9ead3'), cor('Sócios', '#fff2cc'), cor('Pendente', '#f4cccc'), cor('Indefinido', '#e7e7e7')]);
}
/** Ajustes de 26/12 (fim da tarde): cores do Status, origens novas, avisos retirados e Resumo sem rodapé. */
function ajustarReceitas2() {
  const p = PropertiesService.getScriptProperties(), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  const rec = c.getSheetByName('Receitas');
  coresStatus_(rec);
  const n = rec.getMaxRows() - L0 + 1, col = rec.getRange(L0, rec.getRange('D4').getValue() === 'Origem da Receita' ? 4 : 5, n, 1), v = col.getValues();
  let mudou = false;
  v.forEach(function (l) { if (NOVA_ORIGEM[l[0]]) { l[0] = NOVA_ORIGEM[l[0]]; mudou = true; } });
  if (mudou) col.setValues(v);
  const cad = c.getSheetByName('Cadastro'), t = cad.getRange(4, 1, 1, cad.getLastColumn()).getValues()[0], i = t.indexOf('Origem da Receita');
  if (i < 0) throw new Error('Coluna Origem da Receita não encontrada no Cadastro');
  const lista = CADASTRO_CONTROLE['Origem da Receita'];
  cad.getRange(L0, i + 1, cad.getMaxRows() - L0 + 1, 1).clearContent();
  cad.getRange(L0, i + 1, lista.length, 1).setValues(lista.map(function (x) { return [x]; }));
  col.setDataValidation(lista_(lista, false));
  c.getSheetByName('Investimentos').getRange('A3').clearContent();
  c.getSheetByName('Receitas Peças').getRange('A3').clearContent();
  desenharResumoControle_(c, lerCadastro_(SpreadsheetApp.openById(p.getProperty('SAIDAS'))));
}

/**
 * Traz os dados de 2026 das planilhas antigas para o Controle. Os dados vêm de um arquivo temporário
 * (Dados2026.gs, com DADOS_2026) que não vai para o GitHub. Pode ser executada de novo com dados mais novos:
 * ela troca o que trouxe da vez anterior.
 */
function importar2026() {
  const p = PropertiesService.getScriptProperties(), c = SpreadsheetApp.openById(p.getProperty('CONTROLE')), d = DADOS_2026;
  const data = function (x) { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(x || ''); return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12) : x; };
  const conv = function (l, cols) { return l.map(function (r) { return r.map(function (v, i) { return cols.indexOf(i) >= 0 ? data(v) : v; }); }); };
  const larg = [110, 160, 220, 90, 100, 110, 95, 380, 240], nomes = ['Valor R$', 'Tipo de Gasto', 'Detalhamento', 'Forma', 'Data', 'NF', 'Mês', 'Observação', 'Despesa'];
  [['Despesas 2026', d.despesas, 9, 'DESPESAS DE 2026 (planilha antiga da Mafalda)'], ['Despesas Peças 2026', d.pecas, 8, 'DESPESAS DA LOJA DE PEÇAS DE 2026 (planilha antiga)']].forEach(function (x) {
    let aba = c.getSheetByName(x[0]);
    if (aba) { aba.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (q) { q.remove(); }); aba.clear(); }
    else aba = c.insertSheet(x[0], c.getSheets().length);
    garantirLinhas_(aba, Math.max(x[1].length + L0 + 5, 50));
    cabecalho_(aba, x[3], 'Histórico. O Resumo soma esta aba quando o ano escolhido é 2026.', nomes.slice(0, x[2]).map(function (n, i) { return [n, larg[i]]; }));
    if (x[1].length) aba.getRange(L0, 1, x[1].length, x[2]).setValues(conv(x[1], [4]).map(function (l) { l[6] = ''; return l; }));
    aba.getRange('G4').setFormula(colunaMes_('E'));
    aba.getRange(L0, 1, aba.getMaxRows() - L0 + 1, 1).setNumberFormat('#,##0.00');
    aba.getRange(L0, 5, aba.getMaxRows() - L0 + 1, 1).setNumberFormat(DATA);
    aba.protect().setWarningOnly(true).setDescription('Histórico de 2026');
  });
  ocultar2026_(c);
  const feito = JSON.parse(p.getProperty('IMPORTADO_2026') || '{}'), novo = {};
  // [aba, linhas, colunas, colunas de data, coluna com fórmula (fica vazia)]
  // Receitas: o Valor na conta (índice 3 do arquivo) vai para a coluna X; as demais colunas sobem uma posição.
  const valores = d.receitas.map(function (l) { return [l[3]]; });
  const receitas = d.receitas.map(function (l) { const n = l.slice(0, 3).concat(l.slice(4)); n[3] = NOVA_ORIGEM[n[3]] || n[3]; return n; });
  [['Receitas', receitas, 12, [6, 9], 10], ['Receitas Peças', d.receitasPecas, 9, [5], 7], ['Investimentos', d.investimentos, 7, [3], 4]].forEach(function (x) {
    const aba = c.getSheetByName(x[0]), f = x[4];
    const escrever = function (ini, linhas) {
      aba.getRange(ini, 1, linhas.length, f).setValues(linhas.map(function (l) { return l.slice(0, f); }));
      aba.getRange(ini, f + 2, linhas.length, x[2] - f - 1).setValues(linhas.map(function (l) { return l.slice(f + 1); }));
    };
    if (feito[x[0]]) {
      escrever(feito[x[0]][0], Array.from({ length: feito[x[0]][1] }, function () { return Array(x[2]).fill(''); }));
      if (x[0] === 'Receitas') aba.getRange(feito[x[0]][0], 24, feito[x[0]][1], 1).clearContent();
    }
    if (!x[1].length) return;
    const v = aba.getRange(L0, 1, aba.getMaxRows() - L0 + 1, x[2]).getValues();
    let ini = 0, run = 0;
    for (let i = 0; i < v.length; i++) {
      run = v[i].every(function (z, j) { return j === f || z === ''; }) ? run + 1 : 0;
      if (run === x[1].length) { ini = L0 + i - run + 1; break; }
    }
    if (!ini) throw new Error('Não há linhas livres suficientes em ' + x[0]);
    escrever(ini, conv(x[1], x[3]).map(function (l) { return l.map(function (z) { return z === null ? '' : z; }); }));
    if (x[0] === 'Receitas') aba.getRange(ini, 24, valores.length, 1).setValues(valores.map(function (l) { return [l[0] === null ? '' : l[0]]; }));
    novo[x[0]] = [ini, x[1].length];
  });
  p.setProperty('IMPORTADO_2026', JSON.stringify(novo));
  desenharResumoControle_(c, lerCadastro_(SpreadsheetApp.openById(p.getProperty('SAIDAS'))));
  console.log('2026 importado: ' + JSON.stringify({ despesas: d.despesas.length, pecas: d.pecas.length, linhas: novo }));
}

/** Corta as abas de despesas na última linha permitida. Não apaga nada se houver lançamento abaixo dela. */
function limitarLinhas() {
  const p = PropertiesService.getScriptProperties(), s = SpreadsheetApp.openById(p.getProperty('SAIDAS')), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  ['Despesas', 'Loja de Peças'].map(function (n) { return s.getSheetByName(n); })
    .concat(['Despesas', 'Despesas Peças'].map(function (n) { return c.getSheetByName(n); }))
    .forEach(function (aba) {
      const sobra = aba.getMaxRows() - ULTIMA_LINHA;
      if (sobra <= 0) return;
      const usada = aba.getRange(ULTIMA_LINHA + 1, 1, sobra, 9).getValues().some(function (l) { return l.some(function (x) { return x !== ''; }); });
      if (usada) throw new Error('Há lançamentos abaixo da linha ' + ULTIMA_LINHA + ' em ' + aba.getName());
      aba.deleteRows(ULTIMA_LINHA + 1, sobra);
      console.log(aba.getParent().getName() + ' / ' + aba.getName() + ': ' + aba.getMaxRows() + ' linhas');
    });
}
/** Ao escolher o tipo, mostra só os detalhamentos dele. Ao mexer no Cadastro, refaz os resumos. */
function aoEditarSaidas(e) {
  const aba = e.range.getSheet(), nome = aba.getName(), ss = e.source;
  if (nome === 'Cadastro') {
    const trava = LockService.getScriptLock();
    trava.waitLock(30000);
    try {
      desenharResumoSaidas_(ss);
      const pecas = ss.getSheetByName('Loja de Peças'), desp = ss.getSheetByName('Despesas'), cadastro = lerCadastro_(ss);
      pecas.getRange(L0, 3, pecas.getMaxRows() - L0 + 1, 1).setDataValidation(lista_(cadastro[PECAS], true));
      aplicarDetalhes_(desp, L0, desp.getMaxRows(), cadastro);
      const id = PropertiesService.getScriptProperties().getProperty('CONTROLE');
      if (id) {
        const c = SpreadsheetApp.openById(id), cd = c.getSheetByName('Despesas'), cp = c.getSheetByName('Despesas Peças');
        if (cd && !cd.getRange('A4').getFormula()) aplicarDetalhes_(cd, L0, cd.getMaxRows(), cadastro);
        if (cp && !cp.getRange('A4').getFormula()) cp.getRange(L0, 3, cp.getMaxRows() - L0 + 1, 1).setDataValidation(lista_(cadastro[PECAS], true));
        desenharResumoControle_(c, lerCadastro_(ss));
      }
    } finally { trava.releaseLock(); }
    return;
  }
  const par = PARES.filter(function (x) { return x[0] === nome; })[0];
  if (!par) return;
  const id = PropertiesService.getScriptProperties().getProperty('CONTROLE');
  editarLancamento_(e, aba, lerCadastro_(ss), id ? SpreadsheetApp.openById(id).getSheetByName(par[1]) : null, par);
}

/* ------------------------------------------------------------------ Despesas nas duas planilhas */

/** [aba na Saídas, aba no Controle, colunas, título no Controle]. As duas abas ficam iguais, linha a linha. */
const PARES = [['Despesas', 'Despesas', 9, 'DESPESAS'], ['Loja de Peças', 'Despesas Peças', 8, 'DESPESAS DA LOJA DE PEÇAS']];
/** Um lançamento editado numa planilha: ajusta o detalhamento e copia as linhas para a outra planilha. */
function editarLancamento_(e, aba, cad, destino, par) {
  const l1 = Math.max(L0, e.range.getRow()), l2 = e.range.getRow() + e.range.getNumRows() - 1;
  if (l2 < l1) return;
  const c1 = e.range.getColumn(), c2 = c1 + e.range.getNumColumns() - 1, despesas = par[0] === 'Despesas';
  if (despesas && c1 <= 2 && c2 >= 2) {
    aplicarDetalhes_(aba, l1, l2, cad);
    // Só limpa quando a pessoa trocou o tipo; uma colagem de várias colunas traz o detalhamento junto.
    if (c2 === 2) {
      const faixa = aba.getRange(l1, 3, l2 - l1 + 1, 1), det = faixa.getValues(), tipos = aba.getRange(l1, 2, l2 - l1 + 1, 1).getValues();
      faixa.setValues(det.map(function (d, i) { const ok = cad[tipos[i][0]]; return [ok && ok.indexOf(d[0]) >= 0 ? d[0] : '']; }));
    }
  }
  if (!destino || destino.getRange('A4').getFormula()) return; // Controle ainda no modo antigo (IMPORTRANGE)
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try {
    copiarLinhas_(aba, destino, l1, l2, par[2]);
    if (despesas && c1 <= 2 && c2 >= 2) aplicarDetalhes_(destino, l1, l2, cad);
  } finally { trava.releaseLock(); }
}
/** Copia as linhas l1..l2 (sem a coluna G, que é fórmula). */
function copiarLinhas_(de, para, l1, l2, n) {
  if (l2 < l1) return;
  garantirLinhas_(para, l2);
  const v = de.getRange(l1, 1, l2 - l1 + 1, n).getValues();
  para.getRange(l1, 1, v.length, 6).setValues(v.map(function (l) { return l.slice(0, 6); }));
  para.getRange(l1, 8, v.length, n - 7).setValues(v.map(function (l) { return l.slice(7, n); }));
}
function copiarTudo_(de, para, n) {
  const fim = Math.max(de.getLastRow(), para.getLastRow(), L0);
  copiarLinhas_(de, para, L0, fim, n);
}
/** Linhas inseridas ou apagadas: a planilha onde a mudança foi feita passa tudo para a outra. */
function aoMudarSaidas(e) { mudou_(e, true); }
function aoMudarControle(e) { mudou_(e, false); }
function mudou_(e, daSaidas) {
  if (['INSERT_ROW', 'REMOVE_ROW'].indexOf(e && e.changeType) < 0) return;
  const p = PropertiesService.getScriptProperties(), s = SpreadsheetApp.openById(p.getProperty('SAIDAS')), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try {
    PARES.forEach(function (x) {
      const a = s.getSheetByName(x[0]), b = c.getSheetByName(x[1]);
      if (!a || !b || b.getRange('A4').getFormula()) return;
      if (daSaidas) copiarTudo_(a, b, x[2]); else copiarTudo_(b, a, x[2]);
    });
  } finally { trava.releaseLock(); }
}
/** Troca o espelho (IMPORTRANGE, só leitura) por abas de verdade no Controle, sem cadeado, com as mesmas listas da Saídas. */
function montarEspelho_(c, s) {
  const cad = lerCadastro_(s);
  PARES.forEach(function (x) {
    const de = s.getSheetByName(x[0]), aba = c.getSheetByName(x[1]), despesas = x[0] === 'Despesas';
    aba.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (q) { q.remove(); });
    if (aba.getFilter()) aba.getFilter().remove();
    aba.clear();
    montarLancamentos_(aba, x[3], despesas ? Object.keys(cad).filter(function (t) { return t !== PECAS; }) : [PECAS], despesas);
    aba.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (q) { q.remove(); });
    copiarTudo_(de, aba, x[2]);
    if (despesas) aplicarDetalhes_(aba, L0, aba.getMaxRows(), cad);
    else aba.getRange(L0, 3, aba.getMaxRows() - L0 + 1, 1).setDataValidation(lista_(cad[PECAS], true));
  });
}
/** Valores do Controle sem casas decimais na tela (o número guardado continua com centavos). */
function formatosControle_(c) {
  const f = function (aba, cols) { const a = c.getSheetByName(aba); if (a) cols.forEach(function (k) { a.getRange(L0, k, a.getMaxRows() - L0 + 1, 1).setNumberFormat('#,##0'); }); };
  f('Receitas', [1, 2, 3, 24]); f('Receitas Peças', [1, 2, 3, 4]); f('Investimentos', [1]); f('Despesas', [1]); f('Despesas Peças', [1]);
  const k = c.getSheetByName('Receitas Peças');
  if (k && k.getRange('K4').getValue() === 'ESTOQUE R$') k.getRange('K5').setNumberFormat('#,##0');
}
/** Receitas: o Valor na conta sai da coluna D e vai para a X, oculta; datas, tipo, status e mês ficam centralizados. */
function moverValorNaConta_(rec) {
  if (rec.getRange('X4').getValue() === 'Valor na conta') return;
  if (rec.getRange('D4').getValue() !== 'Valor na conta') throw new Error('Coluna D das Receitas não é o Valor na conta');
  if (rec.getFilter()) rec.getFilter().remove();
  if (rec.getMaxColumns() < 25) rec.insertColumnsAfter(rec.getMaxColumns(), 25 - rec.getMaxColumns());
  rec.moveColumns(rec.getRange('D:D'), 25);
  const n = rec.getMaxRows() - L0 + 1;
  rec.getRange('K4').setFormula(colunaMes_('J'));
  rec.getRange('M4').setFormula(colunaAno_('J', 'G'));
  rec.getRange(L0, 24, n, 1).setDataValidation(regraValor_('X5'));
  rec.getRange(L0, 7, n, 5).setHorizontalAlignment('center');
  rec.getRange(4, 1, rec.getMaxRows() - 3, 13).createFilter();
  rec.hideColumns(24);
  anoReceitas_(rec);
  coresStatus_(rec);
}
/** Ajustes de 26/12 (noite): Valor na conta na X, valores sem decimais, despesas editáveis nas duas planilhas, atividades do formulário. */
function ajustarControle3() {
  const p = PropertiesService.getScriptProperties(), s = SpreadsheetApp.openById(p.getProperty('SAIDAS')), c = SpreadsheetApp.openById(p.getProperty('CONTROLE'));
  moverValorNaConta_(c.getSheetByName('Receitas'));
  montarEspelho_(c, s);
  formatosControle_(c);
  desenharResumoControle_(c, lerCadastro_(s));
  const t = ScriptApp.getProjectTriggers().map(function (x) { return x.getHandlerFunction(); });
  if (t.indexOf('aoMudarSaidas') < 0) ScriptApp.newTrigger('aoMudarSaidas').forSpreadsheet(s).onChange().create();
  if (t.indexOf('aoMudarControle') < 0) ScriptApp.newTrigger('aoMudarControle').forSpreadsheet(c).onChange().create();
  const l = abrirVendedores_().getSheetByName('Listas'), m = l.getMaxRows() - L0 + 1;
  l.getRange(L0, 1, m, 2).clearContent();
  l.getRange(L0, 1, 4, 2).setValues([['Ligação', 'Sim'], ['Visita', 'Sim'], ['Proposta', 'Sim'], ['Venda fechada', 'Sim']]);
}

/* ------------------------------------------------------------------ Resumos */

/** Refaz os dois Resumos sem mexer nos lançamentos. */
function atualizarResumos() {
  const p = PropertiesService.getScriptProperties(), s = SpreadsheetApp.openById(p.getProperty('SAIDAS'));
  desenharResumoSaidas_(s);
  desenharResumoControle_(SpreadsheetApp.openById(p.getProperty('CONTROLE')), lerCadastro_(s));
}

/** Célula do ano no Resumo: C3 na Saídas, D2 no Controle Financeiro. */
let CEL_ANO = '$C$3';
function periodo_(aba, col, m) {
  const r = "'" + aba + "'!$" + col + '$5:$' + col;
  return r + ';">="&DATE(' + CEL_ANO + ';' + m + ';1);' + r + ';"<"&DATE(' + CEL_ANO + ';' + (m + 1) + ';1)';
}
/** soma_('Despesas','B','G', m, [['D','$B8']]) */
function soma_(aba, valor, data, m, filtros) {
  return '=SUMIFS(\'' + aba + '\'!$' + valor + '$5:$' + valor + ';' + periodo_(aba, data, m) +
    (filtros || []).map(function (f) { return ";'" + aba + "'!$" + f[0] + '$5:$' + f[0] + ';' + f[1]; }).join('') + ')';
}

/** Linhas da seção de despesas: tipo e detalhamentos. */
function linhasDespesas_(cad, somar) {
  somar = somar || soma_;
  const l = [];
  Object.keys(cad).filter(function (t) { return t !== PECAS; }).forEach(function (t) {
    const id = 'TIPO:' + t;
    l.push({ id: id, nome: t, estilo: 'grupo', f: function (m, pos, r) { return somar('Despesas', 'A', 'E', m, [['B', '$B' + r]]); } });
    cad[t].forEach(function (i) {
      l.push({ nome: i, estilo: 'item', f: function (m, pos, r) { return somar('Despesas', 'A', 'E', m, [['B', '$B$' + pos[id]], ['C', '$B' + r]]); } });
    });
  });
  return l;
}
function linhasPecas_(cad, aba, somar) {
  somar = somar || soma_;
  return cad[PECAS].map(function (i) {
    return { nome: i, estilo: 'item', f: function (m, pos, r) { return somar(aba, 'A', 'E', m, [['C', '$B' + r]]); } };
  });
}
function semClassificar_(aba, itens, total) {
  return { id: 'CLASSIFICAR:' + aba, nome: 'A classificar (sem tipo ou detalhamento válido)', estilo: 'alerta', f: function (m, pos) {
    const c = colMes_(m), i = pos[total] + 1, fim = pos['CLASSIFICAR:' + aba] - 1;
    return itens ? '=ROUND(' + c + pos[total] + '-SUM(' + c + i + ':' + c + fim + ');2)'
      : '=ROUND(' + c + pos[total] + '-(SUM(' + c + i + ':' + c + fim + ')-' + pos._grupos.map(function (g) { return c + g; }).join('-') + ');2)';
  } };
}
function colMes_(m) { return String.fromCharCode(66 + m); } // 1 -> C ... 12 -> N, 13 -> O

function desenharResumo_(aba, titulo, linhas, semData, celAno, semRodape, formato) {
  formato = formato || MOEDA;
  celAno = celAno || 'C3';
  CEL_ANO = '$' + celAno[0] + '$' + celAno.slice(1);
  const anoAtual = Number(aba.getRange(celAno).getValue()) || Number(aba.getRange('C3').getValue()) || ANO_INICIAL;
  aba.clear();
  aba.clearConditionalFormatRules();
  aba.setHiddenGridlines(true);
  garantirLinhas_(aba, linhas.length + 12);
  aba.getRange('B2').setValue(titulo).setFontSize(14).setFontWeight('bold').setFontColor(VERDE);
  const rotulo = aba.getRange(celAno).offset(0, -1);
  rotulo.setValue('ANO:').setFontWeight('bold').setHorizontalAlignment('right');
  aba.getRange(celAno).setDataValidation(lista_(ANOS.map(String), true)).setValue(anoAtual).setNumberFormat('0').setFontWeight('bold').setBackground('#fff3e0').setHorizontalAlignment('center');
  aba.getRange(5, 2, 1, 14).setValues([['RESUMO POR MÊS'].concat(MESES, ['TOTAL'])])
    .setBackground(VERDE).setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  const pos = { _grupos: [] };
  linhas.forEach(function (l, i) { if (l.id) pos[l.id] = 6 + i; if (l.estilo === 'grupo') pos._grupos.push(6 + i); });
  const nomes = [], formulas = [], fundos = [], cores = [], pesos = [], regras = [];
  const estilos = {
    titulo: [LARANJA, '#ffffff', 'bold'], saldo: [VERDE, '#ffffff', 'bold'], grupo: [VERDE_CLARO, '#1d2a23', 'bold'],
    item: ['#ffffff', '#333333', 'normal'], info: [CINZA, '#555555', 'normal'], alerta: ['#ffffff', '#999999', 'normal']
  };
  linhas.forEach(function (l, i) {
    const r = 6 + i, f = [];
    for (let m = 1; m <= 12; m++) f.push(l.f(m, pos, r));
    f.push(l.total ? l.total(pos, r) : '=SUM(C' + r + ':N' + r + ')');
    formulas.push(f);
    nomes.push([l.id || '', l.nome]);
    const e = estilos[l.estilo];
    fundos.push(Array(14).fill(e[0])); cores.push(Array(14).fill(e[1])); pesos.push(Array(14).fill(e[2]));
  });
  const n = linhas.length;
  aba.getRange(6, 1, n, 2).setNumberFormat('@').setValues(nomes);
  aba.getRange(6, 3, n, 13).setFormulas(formulas).setNumberFormats(linhas.map(function (l) {
    return Array(13).fill(l.estilo === 'saldo' || l.estilo === 'titulo' ? formato.replace('[red]', '') : formato);
  }));
  aba.getRange(6, 2, n, 14).setBackgrounds(fundos).setFontColors(cores).setFontWeights(pesos);
  // Conta que apareceu nos dois meses anteriores e está zerada neste mês: provável conta sem lançar.
  linhas.forEach(function (l, i) {
    if (l.estilo !== 'item' || l.semAviso) return;
    regras.push(aba.getRange(6 + i, 5, 1, 10));
  });
  if (regras.length) {
    const r0 = regras[0].getRow();
    aba.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule()
        .whenFormulaSatisfied('=AND(E' + r0 + '=0;D' + r0 + '>0;C' + r0 + '>0;DATE(' + CEL_ANO + ';COLUMN()-2;1)<=TODAY())')
        .setBackground('#ffd9b8').setRanges(regras).build()
    ]);
  }
  const rf = 6 + n + 1;
  if (!semRodape) {
  aba.getRange(rf, 2).setValue('Lançamentos sem data (fora dos meses)');
  aba.getRange(rf, 3).setFormula(semData).setNumberFormat(MOEDA);
  aba.getRange(rf + 2, 2).setValue('Troque o ano na célula ' + celAno + ' para ver outro ano.').setFontColor('#666666').setFontStyle('italic');
  aba.getRange(rf + 1, 2).setValue('Quadro laranja: conta lançada nos dois meses anteriores e zerada neste mês. Confira se falta pagar ou lançar.')
    .setFontColor('#666666').setFontStyle('italic');
  }
  aba.setColumnWidth(2, 290);
  aba.setColumnWidths(3, 13, 105);
  aba.hideColumns(1);
  aba.setFrozenRows(5);
  aba.setFrozenColumns(2);
}

/** Valor dos lançamentos sem data válida: eles não entram em nenhum mês. */
function semData_(abas) {
  return '=ROUND(' + abas.map(function (a) { const v = "'" + a + "'!$A$5:$A", d = "'" + a + "'!$E$5:$E"; return 'SUM(' + v + ')-SUMIFS(' + v + ';' + d + ';">0")'; }).join('+') + ';2)';
}

function desenharResumoSaidas_(ss) {
  const cad = lerCadastro_(ss);
  const linhas = [].concat(
    [{ id: 'DESPESAS', nome: 'DESPESAS', estilo: 'titulo', f: function (m) { return soma_('Despesas', 'A', 'E', m); } }],
    linhasDespesas_(cad), [semClassificar_('Despesas', false, 'DESPESAS')],
    [{ id: 'PECAS', nome: 'LOJA DE PEÇAS', estilo: 'titulo', f: function (m) { return soma_('Loja de Peças', 'A', 'E', m); } }],
    linhasPecas_(cad, 'Loja de Peças'), [semClassificar_('Loja de Peças', true, 'PECAS')],
    [{ id: 'TOTAL', nome: 'TOTAL GERAL DE SAÍDAS', estilo: 'saldo', f: function (m, p) { const c = colMes_(m); return '=' + c + p.DESPESAS + '+' + c + p.PECAS; } }]
  );
  desenharResumo_(ss.getSheetByName('Resumo'), 'RESUMO DE SAÍDAS', linhas,
    semData_(['Despesas', 'Loja de Peças']));
}

/* ------------------------------------------------------------------ 2. Controle Financeiro */

function criarControle_(idSaidas) {
  const ss = novaPlanilha_('Controle Financeiro Select ' + ANO_INICIAL, ['Resumo', 'Receitas', 'Despesas', 'Investimentos', 'Receitas Peças', 'Despesas Peças', 'Cadastro']);
  gravarCadastro_(ss.getSheetByName('Cadastro'), CADASTRO_CONTROLE, 'Origens de receita e investimentos. Os tipos de despesa ficam no Cadastro da planilha Saídas.');
  const n = 1000, q = n - L0 + 1, S = ['Recebido', 'Pendente', 'Sócios', 'Indefinido'];

  const rec = ss.getSheetByName('Receitas');
  garantirLinhas_(rec, n);
  cabecalho_(rec, 'RECEITAS', '', [
    ['Custo', 110], ['Vendido', 110], ['Lucro', 110], ['Valor na conta', 120], ['Origem da Receita', 160], ['Comprador', 200], ['Máquinas', 200],
    ['Data Venda', 100], ['Tipo Venda', 100], ['Status', 100], ['Data Pgto', 100], ['Mês', 95], ['Vencimento Parcelas', 220], ['Ano', 70]]);
  rec.getRange('L4').setFormula(colunaMes_('K'));
  ['A', 'B', 'C', 'D'].forEach(function (c, i) { rec.getRange(L0, i + 1, q, 1).setNumberFormat('#,##0.00').setDataValidation(regraValor_(c + '5')); });
  rec.getRange(L0, 5, q, 1).setDataValidation(lista_(CADASTRO_CONTROLE['Origem da Receita'], false));
  rec.getRange(L0, 9, q, 1).setDataValidation(lista_(['A Vista', 'Parcelado'], true));
  rec.getRange(L0, 10, q, 1).setDataValidation(lista_(S, true));
  [8, 11].forEach(function (c) { rec.getRange(L0, c, q, 1).setNumberFormat(DATA).setDataValidation(regraData_()); });
  rec.getRange('N4').setFormula(colunaAno_('K', 'H'));
  rec.getRange(4, 1, n - 3, 14).createFilter();
  anoReceitas_(rec);
  coresStatus_(rec);

  const inv = ss.getSheetByName('Investimentos');
  garantirLinhas_(inv, LINHAS_INVESTIMENTOS);
  cabecalho_(inv, 'INVESTIMENTOS / APLICAÇÕES DE DINHEIRO', '', [
    ['Valor R$', 120], ['Tipo de Investimento', 180], ['Retirado de', 120], ['Data', 100], ['Mês', 95], ['Origem', 110], ['Obs', 340]]);
  inv.getRange('E4').setFormula(colunaMes_('D'));
  inv.getRange(L0, 1, LINHAS_INVESTIMENTOS - L0 + 1, 1).setNumberFormat('#,##0.00').setDataValidation(regraValor_('A5'));
  inv.getRange(L0, 2, LINHAS_INVESTIMENTOS - L0 + 1, 1).setDataValidation(lista_(CADASTRO_CONTROLE['Investimentos'], false));
  inv.getRange(L0, 3, LINHAS_INVESTIMENTOS - L0 + 1, 1).setDataValidation(lista_(['Boleto', 'Débito', 'PIX', 'A Vista', 'A Prazo'], false));
  inv.getRange(L0, 4, LINHAS_INVESTIMENTOS - L0 + 1, 1).setNumberFormat(DATA).setDataValidation(regraData_());
  inv.getRange(L0, 6, LINHAS_INVESTIMENTOS - L0 + 1, 1).setDataValidation(lista_(['Caixa', 'Sócios'], false));

  const rp = ss.getSheetByName('Receitas Peças');
  garantirLinhas_(rp, n);
  cabecalho_(rp, 'RECEITAS DA LOJA DE PEÇAS', '', [
    ['Custo', 110], ['Vendido', 110], ['Lucro', 110], ['Valor na conta', 120], ['Cliente', 220], ['Data', 100], ['Status', 100], ['Mês', 95], ['Vencimento Parcelas', 220], ['Ano', 70]]);
  rp.getRange('H4').setFormula(colunaMes_('F'));
  ['A', 'B', 'C', 'D'].forEach(function (c, i) { rp.getRange(L0, i + 1, q, 1).setNumberFormat('#,##0.00').setDataValidation(regraValor_(c + '5')); });
  rp.getRange(L0, 6, q, 1).setNumberFormat(DATA).setDataValidation(regraData_());
  rp.getRange(L0, 7, q, 1).setDataValidation(lista_(S, true));
  rp.getRange('J4').setFormula(colunaAno_('F'));
  rp.getRange(4, 1, n - 3, 10).createFilter();
  anoReceitas_(rp);
  rp.getRange('K4').setValue('ESTOQUE R$').setBackground(VERDE).setFontColor('#ffffff').setFontWeight('bold');
  rp.getRange('K5').setNumberFormat('#,##0.00').setBackground('#fff3e0');

  moverValorNaConta_(rec);
  montarEspelho_(ss, SpreadsheetApp.openById(idSaidas));
  formatosControle_(ss);
  desenharResumoControle_(ss, CADASTRO_SAIDAS);
  criarAcesso_(ss, 'SENHA DO FINANCEIRO', 'financeiro-');
  return ss.getId();
}

function espelharSaidas_(ss, idSaidas) { montarEspelho_(ss, SpreadsheetApp.openById(idSaidas)); }
function espelhar_(aba, idSaidas, origem, colunas, titulo) {
  aba.clear();
  aba.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (q) { q.remove(); });
  garantirLinhas_(aba, ULTIMA_LINHA);
  const larguras = [110, 160, 220, 90, 100, 110, 95, 380, 240];
  cabecalho_(aba, titulo, '', larguras.slice(0, colunas).map(function (w) { return ['', w]; }));
  aba.getRange('A4').setFormula('=IMPORTRANGE("' + idSaidas + '";"' + origem + '!A4:' + String.fromCharCode(64 + colunas) + '")');
  aba.getRange(L0, 1, ULTIMA_LINHA - L0 + 1, 1).setNumberFormat('#,##0.00');
  aba.getRange(L0, 5, ULTIMA_LINHA - L0 + 1, 1).setNumberFormat(DATA);
  aba.protect().setWarningOnly(true).setDescription('Aba automática');
}

function aoEditarControle(e) {
  const nome = e.range.getSheet().getName();
  if (FILTRO_ANO[nome] && e.range.getA1Notation() === FILTRO_ANO[nome].cel) return filtrarAno_(e.range.getSheet());
  const par = PARES.filter(function (x) { return x[1] === nome; })[0];
  if (par) {
    const sa = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SAIDAS'));
    return editarLancamento_(e, e.range.getSheet(), lerCadastro_(sa), sa.getSheetByName(par[0]), par);
  }
  if (nome !== 'Cadastro') return;
  const p = PropertiesService.getScriptProperties(), ss = e.source, cad = lerCadastro_(ss);
  const trava = LockService.getScriptLock();
  trava.waitLock(30000);
  try {
    const rec = ss.getSheetByName('Receitas'), inv = ss.getSheetByName('Investimentos');
    rec.getRange(L0, 4, rec.getMaxRows() - L0 + 1, 1).setDataValidation(lista_(cad['Origem da Receita'], false));
    inv.getRange(L0, 2, inv.getMaxRows() - L0 + 1, 1).setDataValidation(lista_(cad['Investimentos'], false));
    desenharResumoControle_(ss, lerCadastro_(SpreadsheetApp.openById(p.getProperty('SAIDAS'))));
  } finally { trava.releaseLock(); }
}

/** Origens do Cadastro e, depois, as que só aparecem em lançamentos antigos, para o Resumo não perder nada. */
function origensReceita_(ss, cad) {
  const r = cad['Origem da Receita'].slice();
  linhas_(ss.getSheetByName('Receitas'), 4).forEach(function (l) { const o = String(l[3]).trim(); if (o && r.indexOf(o) < 0) r.push(o); });
  return r;
}
function desenharResumoControle_(ss, cadSaidas) {
  const cad = lerCadastro_(ss);
  // Despesas de 2026 ficam em abas próprias ('Despesas 2026'); o Resumo soma as duas.
  const hist = function (aba) { return ss.getSheetByName(aba + ' 2026') ? aba + ' 2026' : null; };
  const somar = function (aba, valor, data, m, filtros) {
    const h = hist(aba), f = soma_(aba, valor, data, m, filtros);
    return h ? f + '+' + soma_(h, valor, data, m, filtros).slice(1) : f;
  };
  const conta = function (sinal) { // [['+','REC'],['-','DESPESAS']]
    return function (m, p) { const c = colMes_(m); return '=' + sinal.map(function (s) { return s[0] + c + p[s[1]]; }).join('').replace(/^\+/, ''); };
  };
  const linhas = [].concat(
    [{ id: 'RECEITAS', nome: 'RECEITAS', estilo: 'titulo', f: function (m) { return soma_('Receitas', 'X', 'J', m, [['I', '"Recebido"']]); } }],
    origensReceita_(ss, cad).map(function (o) {
      return { nome: o, estilo: 'item', semAviso: true, f: function (m, p, r) { return soma_('Receitas', 'X', 'J', m, [['I', '"Recebido"'], ['D', '$B' + r]]); } };
    }),
    [{ id: 'PENDENTES', nome: 'Receitas pendentes (fora do total)', estilo: 'info', f: function (m) { return soma_('Receitas', 'X', 'J', m, [['I', '"Pendente"']]); } }],
    [{ id: 'DESPESAS', nome: 'DESPESAS', estilo: 'titulo', f: function (m) { return somar('Despesas', 'A', 'E', m); } }],
    linhasDespesas_(cadSaidas, somar), [semClassificar_('Despesas', false, 'DESPESAS')],
    [{ id: 'SALDO_MAQUINAS', nome: 'SALDO MÁQUINAS', estilo: 'saldo', f: conta([['+', 'RECEITAS'], ['-', 'DESPESAS']]) }],
    [{ id: 'RECEITAS_PECAS', nome: 'RECEITAS PEÇAS', estilo: 'titulo', f: function (m) { return soma_('Receitas Peças', 'D', 'F', m, [['G', '"Recebido"']]); } }],
    [{ id: 'PENDENTES_PECAS', nome: 'Receitas de peças pendentes (fora do total)', estilo: 'info', f: function (m) { return soma_('Receitas Peças', 'D', 'F', m, [['G', '"Pendente"']]); } }],
    [{ id: 'PECAS', nome: 'DESPESAS PEÇAS', estilo: 'titulo', f: function (m) { return somar('Despesas Peças', 'A', 'E', m); } }],
    linhasPecas_(cadSaidas, 'Despesas Peças', somar), [semClassificar_('Despesas Peças', true, 'PECAS')],
    [{ id: 'SALDO_PECAS', nome: 'SALDO PEÇAS', estilo: 'saldo', f: conta([['+', 'RECEITAS_PECAS'], ['-', 'PECAS']]) }],
    [{ id: 'SALDO_FINAL', nome: 'SALDO FINAL SELECT (máquinas + peças)', estilo: 'saldo', f: conta([['+', 'SALDO_MAQUINAS'], ['+', 'SALDO_PECAS']]) }],
    [{ id: 'ACUMULADO', nome: 'Saldo acumulado no ano', estilo: 'info',
      f: function (m, p) { return '=SUM($C' + p.SALDO_FINAL + ':' + colMes_(m) + p.SALDO_FINAL + ')'; },
      total: function (p) { return '=O' + p.SALDO_FINAL; } }],
    [{ id: 'INVESTIMENTOS', nome: 'INVESTIMENTOS (não descontados do saldo)', estilo: 'titulo', f: function (m) { return soma_('Investimentos', 'A', 'D', m); } }],
    cad['Investimentos'].map(function (o) {
      return { nome: o, estilo: 'item', semAviso: true, f: function (m, p, r) { return soma_('Investimentos', 'A', 'D', m, [['B', '$B' + r]]); } };
    })
  );
  desenharResumo_(ss.getSheetByName('Resumo'), 'CONTROLE FINANCEIRO', linhas,
    semData_(['Despesas', 'Despesas Peças'].concat([hist('Despesas'), hist('Despesas Peças')].filter(Boolean))), 'D2', true, MOEDA_INT);
}

/* ------------------------------------------------------------------ 3. Vendedores */

const COL_REG = ['ID', 'Registrado em', 'Vendedor', 'Data', 'Atividade', 'Cliente', 'Cidade', 'Interesse', 'Resultado', 'Valor R$', 'Próximo contato', 'Observação', 'Excluído em'];

function criarVendedores_() {
  const ss = novaPlanilha_('Vendedores Select ' + ANO_INICIAL, ['Registros', 'Metas', 'Listas', 'Acesso']);
  const larg = [70, 130, 110, 100, 140, 200, 140, 220, 150, 110, 120, 320, 130];
  cabecalho_(ss.getSheetByName('Registros'), 'REGISTROS DOS VENDEDORES', 'Preenchido pelo formulário.', COL_REG.map(function (c, i) { return [c, larg[i]]; }));

  const m = ss.getSheetByName('Metas');
  cabecalho_(m, 'VENDEDORES E METAS', 'Para mudar uma meta, escreva o novo número na coluna Meta semanal. O painel atualiza sozinho.',
    [['Vendedor', 160], ['Setor', 140], ['PIN do formulário', 150], ['Meta semanal de contatos', 200], ['Ativo', 80]]);
  m.getRange(L0, 1, 3, 5).setValues([['Maico', 'Máquinas', pin_(), 5, 'Sim'], ['Nick', 'Máquinas', pin_(), 5, 'Sim'], ['Gabriel', 'Peças', pin_(), 5, 'Sim']]);
  m.getRange(L0, 5, 50, 1).setDataValidation(lista_(['Sim', 'Não'], true));

  const l = ss.getSheetByName('Listas');
  cabecalho_(l, 'LISTAS DO FORMULÁRIO', 'Só as atividades com "Sim" contam para a meta de contatos. Não mude os nomes Visita, Proposta e Venda fechada.',
    [['Atividade', 180], ['Conta como contato', 160], ['Resultado', 180]]);
  const at = [['Ligação', 'Sim'], ['Visita', 'Sim'], ['Proposta', 'Sim'], ['Venda fechada', 'Sim'], ['', ''], ['', '']];
  const re = ['Em negociação', 'Sem interesse', 'Concluído', '', '', ''];
  l.getRange(L0, 1, 6, 3).setValues(at.map(function (a, i) { return [a[0], a[1], re[i]]; }));

  criarAcesso_(ss, 'SENHA DO PAINEL', 'select-');
  return ss.getId();
}
function pin_() { return String(100000 + parseInt(Utilities.getUuid().replace(/-/g, '').slice(0, 8), 16) % 900000); }

/* ------------------------------------------------------------------ Ligação com o site */

function doGet() { return resposta_({ ok: true, servico: 'Select' }); }

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    const acoes = { vendedores: apiVendedores_, entrar: apiEntrar_, registrar: apiRegistrar_, excluir: apiExcluir_, painel: apiPainel_, equipe: apiEquipe_, financeiro: apiFinanceiro_ };
    if (!Object.prototype.hasOwnProperty.call(acoes, p.acao)) throw erro_('Pedido desconhecido.');
    return resposta_(Object.assign({ ok: true }, acoes[p.acao](p)));
  } catch (err) {
    if (!err.publico) console.error(err);
    return resposta_({ ok: false, erro: err.publico ? err.message : 'Não foi possível concluir. Tente de novo em alguns minutos.' });
  }
}
function resposta_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function erro_(msg) { const e = new Error(msg); e.publico = true; return e; }
function abrirVendedores_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('VENDEDORES')); }
function linhas_(aba, colunas) {
  const n = aba.getLastRow() - L0 + 1;
  return n > 0 ? aba.getRange(L0, 1, n, colunas).getValues() : [];
}

/** Confere senha ou PIN e bloqueia por 10 minutos depois de 8 erros. */
function conferir_(quem, digitado, correto) {
  const cache = CacheService.getScriptCache(), k = 'erros:' + quem, n = Number(cache.get(k) || 0);
  if (n >= 8) throw erro_('Muitas tentativas. Espere 10 minutos e tente de novo.');
  if (!correto || String(digitado || '').trim() !== String(correto).trim()) {
    cache.put(k, String(n + 1), 600);
    throw erro_('Senha incorreta.');
  }
}

function equipe_(ss) {
  return linhas_(ss.getSheetByName('Metas'), 5).filter(function (r) { return r[0] && r[4] !== 'Não'; })
    .map(function (r) { return { nome: String(r[0]).trim(), setor: String(r[1]), pin: String(r[2]), meta: Number(r[3]) || 0 }; });
}
function listas_(ss) {
  const l = linhas_(ss.getSheetByName('Listas'), 3);
  return {
    atividades: l.filter(function (r) { return r[0]; }).map(function (r) { return { nome: String(r[0]), contato: r[1] === 'Sim' }; }),
    resultados: l.filter(function (r) { return r[2]; }).map(function (r) { return String(r[2]); })
  };
}
function autenticar_(ss, p) {
  const v = equipe_(ss).filter(function (x) { return x.nome === p.vendedor; })[0];
  if (!v) throw erro_('Escolha o vendedor.');
  return v; // formulários abertos: sem PIN, por decisão da Diretoria
}
function lerRegistros_(ss) {
  const d = function (x) { return x instanceof Date ? Utilities.formatDate(x, FUSO, 'yyyy-MM-dd') : ''; };
  const t = function (x) { return String(x).replace(/^'/, ''); };
  return linhas_(ss.getSheetByName('Registros'), COL_REG.length).filter(function (r) { return r[0] && !r[12]; }).map(function (r) {
    return { id: String(r[0]), vendedor: String(r[2]), data: d(r[3]), atividade: String(r[4]), cliente: t(r[5]), cidade: t(r[6]), interesse: t(r[7]), resultado: String(r[8]), valor: Number(r[9]) || 0, proximo: d(r[10]), obs: t(r[11]) };
  });
}

function apiVendedores_() { return { vendedores: equipe_(abrirVendedores_()).map(function (v) { return { nome: v.nome, setor: v.setor }; }) }; }

function apiEntrar_(p) {
  const ss = abrirVendedores_(), v = autenticar_(ss, p), limite = Utilities.formatDate(new Date(Date.now() - 45 * 864e5), FUSO, 'yyyy-MM-dd');
  return Object.assign({ nome: v.nome, setor: v.setor, meta: v.meta, registros: lerRegistros_(ss).filter(function (r) { return r.vendedor === v.nome && r.data >= limite; }) }, listas_(ss));
}

function dataValida_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || '');
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
  return d.getMonth() === Number(m[2]) - 1 ? d : null;
}
/** Texto digitado nunca vira fórmula na planilha. */
function texto_(s, n) { const t = String(s || '').trim().slice(0, n); return /^[=+\-@]/.test(t) ? "'" + t : t; }

function apiRegistrar_(p) {
  const ss = abrirVendedores_(), v = autenticar_(ss, p), r = p.registro || {}, l = listas_(ss);
  const hoje = Utilities.formatDate(new Date(), FUSO, 'yyyy-MM-dd');
  if (!/^[\w-]{8,40}$/.test(r.id || '')) throw erro_('Registro inválido. Atualize a página.');
  const data = dataValida_(r.data);
  if (!data || r.data > hoje) throw erro_('Confira a data da atividade.');
  if (!l.atividades.some(function (a) { return a.nome === r.atividade; })) throw erro_('Escolha a atividade.');
  if (!String(r.cliente || '').trim()) throw erro_('Escreva o nome do cliente.');
  if (r.resultado && l.resultados.indexOf(r.resultado) < 0) throw erro_('Escolha o resultado.');
  const valor = Number(r.valor) || 0;
  if (valor < 0 || valor > 1e9) throw erro_('Confira o valor.');
  if (r.proximo && !dataValida_(r.proximo)) throw erro_('Confira a data do próximo contato.');
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    const aba = ss.getSheetByName('Registros');
    // Reenvio por internet ruim não duplica o registro.
    if (!linhas_(aba, 1).some(function (x) { return x[0] === r.id; })) {
      const n = Math.max(aba.getLastRow() + 1, L0);
      garantirLinhas_(aba, n);
      aba.getRange(n, 1, 1, COL_REG.length).setValues([[r.id, new Date(), v.nome, data, r.atividade, texto_(r.cliente, 120), texto_(r.cidade, 80), texto_(r.interesse, 160),
        r.resultado || '', valor || '', r.proximo ? dataValida_(r.proximo) : '', texto_(r.obs, 600), '']]);
      aba.getRange(n, 2).setNumberFormat('dd/mm/yyyy hh:mm');
      aba.getRange(n, 4).setNumberFormat(DATA);
      aba.getRange(n, 10).setNumberFormat('#,##0.00');
      aba.getRange(n, 11).setNumberFormat(DATA);
      SpreadsheetApp.flush();
    }
  } finally { trava.releaseLock(); }
  return { id: r.id };
}

/** O vendedor pode retirar um registro próprio feito nos últimos 7 dias. A linha continua na planilha, marcada. */
function apiExcluir_(p) {
  const ss = abrirVendedores_(), v = autenticar_(ss, p), aba = ss.getSheetByName('Registros');
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    const l = linhas_(aba, COL_REG.length), i = l.findIndex(function (r) { return r[0] === p.id && r[2] === v.nome && !r[12]; });
    if (i < 0) throw erro_('Registro não encontrado.');
    if (Date.now() - new Date(l[i][1]).getTime() > 7 * 864e5) throw erro_('Registros com mais de 7 dias só podem ser corrigidos na planilha.');
    aba.getRange(L0 + i, 13).setValue(new Date()).setNumberFormat('dd/mm/yyyy hh:mm');
  } finally { trava.releaseLock(); }
  return {};
}

/** Painel aberto, sem senha: só quantidades por vendedor, dia e atividade. Nunca clientes, valores ou observações. */
/** Painel aberto: contagens e o detalhe dos contatos (cliente, quem fez e tratativa), sem valores. */
function apiEquipe_() {
  const ss = abrirVendedores_();
  return {
    vendedores: equipe_(ss).map(function (v) { return { nome: v.nome, setor: v.setor, meta: v.meta }; }),
    atividades: listas_(ss).atividades,
    registros: lerRegistros_(ss).map(function (r) { return { vendedor: r.vendedor, data: r.data, atividade: r.atividade, cliente: r.cliente, cidade: r.cidade, interesse: r.interesse, resultado: r.resultado, proximo: r.proximo, obs: r.obs }; })
  };
}

function apiPainel_(p) {
  const ss = abrirVendedores_();
  conferir_('painel', p.senha, ss.getSheetByName('Acesso').getRange('A5').getValue());
  return Object.assign({
    vendedores: equipe_(ss).map(function (v) { return { nome: v.nome, setor: v.setor, meta: v.meta }; }),
    registros: lerRegistros_(ss)
  }, listas_(ss));
}

/** Site do financeiro: senha própria, guardada na aba Acesso do Controle Financeiro. */
function apiFinanceiro_(p) {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CONTROLE')), acesso = ss.getSheetByName('Acesso');
  // Site do financeiro aberto, sem senha, por decisão da Diretoria (26/12).
  const v = ss.getSheetByName('Resumo').getDataRange().getValues(), linhas = [];
  for (let i = 5; i < v.length && v[i][1]; i++) linhas.push({ id: String(v[i][0]), nome: String(v[i][1]), valores: v[i].slice(2, 15) });
  const falhou = linhas.some(function (l) { return l.valores.some(function (x) { return typeof x !== 'number'; }); });
  const ano = Number(v[1][3]) || Number(v[2][2]) || ANO_INICIAL;
  return { ano: ano, linhas: falhou ? [] : linhas, vendas: vendas_(ss, ano), aviso: falhou ? 'Abra o Controle Financeiro, aba Despesas, e clique em Permitir acesso.' : '' };
}
/** Máquinas vendidas no ano: receitas de venda (fora investidor, resgate, chamada de capital e outros), uma por comprador, máquina e data de venda. */
const NAO_VENDA = ['Investidor', 'Resgate Aplicação', 'Chamada de capital', 'Outros', 'Sucata', ''];
function vendas_(ss, ano) {
  // Colunas: A Custo, B Vendido, C Lucro, D Origem, E Comprador, F Máquinas, G Data Venda, H Tipo, I Status, J Data Pgto ... X Valor na conta
  const v = linhas_(ss.getSheetByName('Receitas'), 24), visto = {}, r = [];
  v.forEach(function (l) {
    const d = l[6] instanceof Date ? l[6] : null, origem = String(l[3]).trim();
    if (!d || d.getFullYear() !== ano || NAO_VENDA.indexOf(origem) >= 0 || l[8] === 'Indefinido') return;
    const k = [String(l[4]).trim().toLowerCase(), String(l[5]).trim().toLowerCase(), d.getTime()].join('|');
    if (visto[k] !== undefined) { r[visto[k]].valor += Number(l[23]) || 0; return; }
    visto[k] = r.length;
    r.push({ mes: d.getMonth(), data: Utilities.formatDate(d, FUSO, 'yyyy-MM-dd'), origem: origem, comprador: String(l[4]), maquina: String(l[5]), valor: Number(l[23]) || 0, vendido: Number(l[1]) || 0 });
  });
  return r;
}

/** Cria a aba Acesso do Controle, com a senha do site do financeiro. Não troca uma senha que já existe. */
function criarSenhaFinanceiro() {
  criarAcesso_(SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('CONTROLE')), 'SENHA DO FINANCEIRO', 'financeiro-');
}
function criarAcesso_(ss, titulo, prefixo) {
  let a = ss.getSheetByName('Acesso');
  if (a && a.getRange('A5').getValue()) return;
  if (!a) a = ss.insertSheet('Acesso', ss.getSheets().length);
  cabecalho_(a, titulo, 'Só para Tiago e Douglas. Para trocar a senha, escreva outra por cima.', [['Senha', 260]]);
  a.getRange('A5').setNumberFormat('@').setValue(prefixo + Utilities.getUuid().replace(/-/g, '').slice(0, 12)).setFontSize(13);
}
