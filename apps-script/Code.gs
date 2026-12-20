/**
 * CONTABILIDADE PESSOAL · Google Sheets + site (GitHub Pages)
 *
 * A planilha é o banco de dados. O site (index.html) chama doPost com { fn, args } e recebe { ok, dados } ou { ok, erro }.
 *
 * Abas usadas pelo site:
 *   Lançamentos   → todas as entradas e saídas (Nubank Alana, Itaú Samuel, Doces, Dinheiro...) num formato só
 *   Categorias    → coluna A: lista de categorias (a mesma usada na validação da planilha antiga)
 *   Responsáveis  → coluna A a partir da linha 2: Alana, Izaura, Samuel...
 *   Contas        → Conta · Responsável · Saldo inicial · Data do saldo inicial
 *   Orçamento     → Mês (AAAA-MM) · Categoria · Tipo (Receita/Despesa) · Projetado
 *   Conferência   → Mês (AAAA-MM) · Extrato x Planilha · NFs x Planilha · Obs
 *   Config        → configurações simples (chave · valor · explicação)
 *
 * Instalação: veja o README.md do repositório.
 */

const ABA = {
  LANC: 'Lançamentos', CAT: 'Categorias', RESP: 'Responsáveis', CONTAS: 'Contas',
  ORC: 'Orçamento', CONF: 'Conferência', CONFIG: 'Config', CRED: 'Créditos',
  PRECOS: 'Preços', PROMO: 'Dias de promoção', TESTE: 'Testes de marca', DIV: 'Dívidas',
};

const CAMPOS = [
  ['id', 'ID'], ['carimbo', 'Carimbo'], ['data', 'Data'], ['conta', 'Conta'], ['extrato', 'Extrato'],
  ['entrada', 'Entrada'], ['saida', 'Saída'], ['invest', 'Investimento'], ['resp', 'Responsável'],
  ['categoria', 'Categoria'], ['descricao', 'Descrição'], ['obs', 'Obs'], ['origem', 'Origem'],
];

const CAB = {
  Contas: ['Conta', 'Responsável', 'Saldo inicial', 'Data do saldo inicial'],
  Orçamento: ['Mês', 'Categoria', 'Tipo', 'Projetado', 'Responsável'],
  Conferência: ['Mês', 'Extrato x Planilha', 'NFs x Planilha', 'Obs'],
  Créditos: ['ID', 'Carimbo', 'Mês', 'De', 'Para', 'Valor', 'Obs'],
  'Testes de marca': ['ID', 'Carimbo', 'Data', 'Item', 'Marca', 'Quem testou', 'Rendimento', 'Sabor', 'Textura', 'Nota geral', 'Obs'],
  Preços: ['ID', 'Carimbo', 'Data', 'Dia', 'Item', 'Marca', 'Local', 'Unidade', 'Quantidade', 'Preço', 'Promoção', 'Preço por unidade', 'Obs', 'Origem', 'Dura (dias)'],
  'Dias de promoção': ['Local', 'Dia da semana', 'O que costuma ter', 'Obs'],
  Dívidas: ['ID', 'Carimbo', 'Credor', 'Origem', 'Tipo', 'Qtd de dívidas', 'Valor original', 'Oferta à vista', 'Parcelas',
    'Valor da parcela', 'Prazo da oferta', 'Responsável', 'Situação', 'Data do acordo', 'Parcelas pagas', 'Obs', 'Fonte', 'Data da dívida'],
};

const CONTAS_PADRAO = [
  ['Nubank Alana', 'Alana', 0, ''],
  ['Itaú Samuel', 'Samuel', 0, ''],
  ['Doces', 'Samuel', 0, ''],
  ['Dinheiro', '', 0, ''],
];

const CONFIG_PADRAO = [
  ['Ignorar nos totais', 'Transferencia', 'Categorias que contêm estes textos (separe com ;) não entram em receita/despesa do mês: são só dinheiro mudando de conta.'],
  ['Palavras de poupança', 'Poupança', 'Categorias que contêm estes textos (separe com ;) aparecem como poupança no resumo do mês.'],
  ['Conta dos doces', 'Doces', 'Lançamentos desta conta aparecem na tela Doces.'],
  ['Dias logado', '30', 'Por quantos dias o aparelho fica logado depois de digitar a senha.'],
];

/** Abas da planilha antiga e como cada coluna vira um lançamento (letra da coluna → campo). */
const MIGRACAO = [
  { aba: 'Gastos Diarios Lana', conta: 'Nubank Alana',
    col: { data: 'C', extrato: 'D', entrada: 'E', saida: 'F', invest: 'G', resp: 'I', categoria: 'J', descricao: 'K', obs: 'L' } },
  { aba: 'Gastos Diários Samu', conta: 'Itaú Samuel', resp: 'Samuel',
    col: { data: 'A', extrato: 'B', entrada: 'C', saida: 'D', invest: 'E', resp: 'G', categoria: 'H', descricao: 'I', obs: 'J' } },
  { aba: 'Diários Doces', conta: 'Doces',
    col: { data: 'A', extrato: 'D', resp: 'E', categoria: 'F', descricao: 'G', entrada: 'H', saida: 'I', invest: 'J' } },
];

/* ============================== MENU E CONFIGURAÇÃO ============================== */

/**
 * O menu é criado por um acionador instalável (configurarPlanilha cria), e não por onOpen, para não brigar com
 * outro onOpen que já exista na planilha (ex.: o menu "📊 Controle por Grupos").
 */
function menuContabilidade() {
  SpreadsheetApp.getUi().createMenu('💰 Contabilidade')
    .addItem('Configurar planilha', 'configurarPlanilha')
    .addItem('Definir senha do site', 'definirSenha')
    .addSeparator()
    .addItem('Copiar dados das abas antigas para Lançamentos', 'migrarDadosAntigos')
    .addToUi();
}

function configurarPlanilha() {
  const ss = SpreadsheetApp.getActive();
  const cabecalho = (sh, cab) => sh.getRange(1, 1, 1, cab.length).setValues([cab])
    .setFontWeight('bold').setBackground('#e6f4ea');

  let sh = ss.getSheetByName(ABA.LANC) || ss.insertSheet(ABA.LANC, 0);
  if (sh.getLastRow() === 0) {
    cabecalho(sh, CAMPOS.map(c => c[1]));
    sh.setFrozenRows(1);
  }
  sh.getRange('C:C').setNumberFormat('dd/mm/yyyy');
  sh.getRange('F:H').setNumberFormat('#,##0.00');

  Object.keys(CAB).forEach(nome => {
    const s = ss.getSheetByName(nome) || ss.insertSheet(nome);
    if (s.getLastRow() === 0) { cabecalho(s, CAB[nome]); s.setFrozenRows(1); s.setFrozenColumns(1); }
    if (nome === ABA.ORC || nome === ABA.CONF) s.getRange('A:A').setNumberFormat('@');
    if (nome === ABA.CRED) s.getRange('C:C').setNumberFormat('@');
    if (s.getLastRow() > 0 && s.getLastColumn() < CAB[nome].length) cabecalho(s, CAB[nome]);
  });

  const contas = ss.getSheetByName(ABA.CONTAS);
  if (contas.getLastRow() === 1) contas.getRange(2, 1, CONTAS_PADRAO.length, 4).setValues(CONTAS_PADRAO);

  if (!ss.getSheetByName(ABA.CAT)) ss.insertSheet(ABA.CAT).getRange('A1').setValue('Outros');
  if (!ss.getSheetByName(ABA.RESP)) {
    const r = ss.insertSheet(ABA.RESP);
    r.getRange('A1:A4').setValues([['Responsável'], ['Alana'], ['Izaura'], ['Samuel']]);
  }

  sh = ss.getSheetByName(ABA.CONFIG) || ss.insertSheet(ABA.CONFIG);
  if (sh.getLastRow() === 0) {
    sh.getRange('B:B').setNumberFormat('@');
    cabecalho(sh, ['Configuração', 'Valor', 'Explicação']);
    sh.getRange(2, 1, CONFIG_PADRAO.length, 3).setValues(CONFIG_PADRAO);
  } else {
    const tem = sh.getDataRange().getValues().map(r => String(r[0]).trim());
    CONFIG_PADRAO.filter(r => tem.indexOf(r[0]) < 0).forEach(r => sh.appendRow(r));
  }

  migrarConferenciaAntiga_();
  instalarMenu_();
}

function instalarMenu_() {
  const ss = SpreadsheetApp.getActive();
  const tem = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'menuContabilidade');
  if (!tem) ScriptApp.newTrigger('menuContabilidade').forSpreadsheet(ss).onOpen().create();
  try { menuContabilidade(); } catch (e) { /* rodando pelo editor: o menu aparece ao recarregar a planilha */ }
}

/**
 * PARA DEFINIR A SENHA PELO EDITOR: escreva a senha entre as aspas abaixo, salve, escolha "prepararTudo"
 * (ou "definirSenhaPeloEditor") e clique em ▶ Executar. Depois APAGUE a senha daqui e salve de novo.
 */
const NOVA_SENHA = '';

/** Faz tudo de uma vez pelo editor: cria as abas, copia os dados antigos e grava a senha de NOVA_SENHA. */
function prepararTudo() {
  configurarPlanilha();
  const resumo = migrarDadosAntigos();
  resumo.push('Classificação x responsável: ' + separarCategorias_(true));
  if (NOVA_SENHA) definirSenhaPeloEditor();
  const abas = SpreadsheetApp.getActive().getSheets().map(s => s.getName());
  Logger.log('Abas da planilha: ' + abas.join(', '));
  Logger.log('Lançamentos: ' + resumo.join(' · '));
  Logger.log(PropertiesService.getScriptProperties().getProperty('senha') ? 'Senha: definida ✅' : 'Senha: AINDA NÃO definida (preencha NOVA_SENHA)');
}

function definirSenhaPeloEditor() {
  const s = String(NOVA_SENHA).trim();
  if (s.length < 4) throw new Error('Escreva a senha (mínimo 4 caracteres) em NOVA_SENHA, no começo do arquivo, e salve.');
  gravarSenha_(s);
  Logger.log('Senha definida ✅ Agora apague a senha de NOVA_SENHA e salve o arquivo.');
}

function gravarSenha_(s) {
  const p = PropertiesService.getScriptProperties();
  p.setProperty('senha', hash_(s));
  p.setProperty('segredo', Utilities.getUuid()); // troca o segredo: quem estava logado precisa entrar de novo
}

function definirSenha() {
  let ui;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { return definirSenhaPeloEditor(); } // rodando pelo editor

  const r = ui.prompt('Senha do site', 'Digite a nova senha (mínimo 4 caracteres):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const s = r.getResponseText().trim();
  if (s.length < 4) return ui.alert('A senha precisa ter pelo menos 4 caracteres.');
  gravarSenha_(s);
  ui.alert('Senha definida! Use-a para entrar no site.');
}

/* ============================== MIGRAÇÃO DAS ABAS ANTIGAS ============================== */

/**
 * Copia as linhas das abas antigas para Lançamentos. Pode rodar de novo sem duplicar: cada linha copiada
 * guarda na coluna Origem de onde veio (ex.: "Gastos Diarios Lana!12") e não é copiada outra vez.
 */
function migrarDadosAntigos() {
  configurarPlanilha();
  const ss = SpreadsheetApp.getActive();
  const lanc = aba_(ABA.LANC);
  const jaTem = {};
  lerLancamentos_().forEach(l => { if (l.origem) jaTem[l.origem] = true; });
  const novos = [];
  const resumo = [];

  MIGRACAO.forEach(m => {
    const sh = ss.getSheetByName(m.aba);
    if (!sh || sh.getLastRow() < 2) { resumo.push(m.aba + ': aba não encontrada ou vazia'); return; }
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    const pega = (r, k) => m.col[k] ? r[letraParaIndice_(m.col[k])] : '';
    let n = 0;
    v.forEach((r, i) => {
      const origem = m.aba + '!' + (i + 2);
      if (jaTem[origem]) return;
      const data = pega(r, 'data');
      const extrato = String(pega(r, 'extrato') || '').trim();
      const entrada = num_(pega(r, 'entrada')), saida = num_(pega(r, 'saida')), invest = num_(pega(r, 'invest'));
      if (!(data instanceof Date)) return;                       // linha sem data: cabeçalho ou anotação
      if (/^SALDO DO DIA/i.test(extrato)) return;                // linha de saldo do extrato Itaú
      if (!entrada && !saida && !invest) return;                 // linha sem valor
      novos.push([
        Utilities.getUuid().slice(0, 8), new Date(), data, m.conta, extrato,
        entrada || '', saida || '', invest || '',
        String(pega(r, 'resp') || m.resp || '').trim(), String(pega(r, 'categoria') || '').trim(),
        String(pega(r, 'descricao') || '').trim(), String(pega(r, 'obs') || '').trim(), origem,
      ]);
      n++;
    });
    resumo.push(m.aba + ': ' + n + ' linhas copiadas');
  });

  if (novos.length) lanc.getRange(lanc.getLastRow() + 1, 1, novos.length, CAMPOS.length).setValues(novos);
  ordenarLancamentos_();
  const msg = 'Pronto!\n\n' + resumo.join('\n') + '\n\nAs abas antigas não foram alteradas.';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return resumo;
}

/** "Conferencia Extrato" (ano · mês por extenso · ok · ok) → aba Conferência (AAAA-MM). */
function migrarConferenciaAntiga_() {
  const ss = SpreadsheetApp.getActive();
  const velha = ss.getSheetByName('Conferencia Extrato');
  const nova = ss.getSheetByName(ABA.CONF);
  if (!velha || !nova || nova.getLastRow() > 1) return;
  const meses = ['janeiro', 'fevereiro', 'marco', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  const linhas = [];
  velha.getDataRange().getValues().forEach(r => {
    const ano = Number(r[0]);
    const mes = meses.indexOf(semAcento_(String(r[1]).trim().toLowerCase()));
    if (!ano || mes < 0) return;
    linhas.push([ano + '-' + String(mes + 1).padStart(2, '0'), String(r[2] || '').trim(), String(r[3] || '').trim(), '']);
  });
  if (linhas.length) nova.getRange(2, 1, linhas.length, 4).setValues(linhas);
}

/* ============================== LOGIN ============================== */

function login(senha) {
  const p = PropertiesService.getScriptProperties();
  const salva = p.getProperty('senha');
  if (!salva) throw new Error('A senha ainda não foi definida (na planilha: 💰 Contabilidade > Definir senha do site).');
  if (hash_(String(senha)) !== salva) throw new Error('Senha incorreta.');
  const dias = num_(lerConfig_()['Dias logado']) || 30;
  const validade = Date.now() + dias * 864e5;
  return validade + '.' + assinatura_(String(validade));
}

/** Token = "validade.assinatura" (HMAC com um segredo guardado no Apps Script). Não precisa de cache. */
function exigirLogin_(token) {
  const partes = String(token || '').split('.');
  const ok = partes.length === 2 && Number(partes[0]) > Date.now() && partes[1] === assinatura_(partes[0]);
  if (!ok) throw new Error('LOGIN: entre com a senha novamente.');
}

function assinatura_(txt) {
  const p = PropertiesService.getScriptProperties();
  let segredo = p.getProperty('segredo');
  if (!segredo) { segredo = Utilities.getUuid(); p.setProperty('segredo', segredo); }
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(txt, segredo)).replace(/=+$/, '');
}

/* ============================== FUNÇÕES DO SITE ============================== */

/** Listas para os formulários: categorias, contas, responsáveis e o mês atual. */
function getInicio(token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const lanc = lerLancamentos_();
  // categorias mais usadas primeiro, depois as da aba Categorias
  const uso = {};
  lanc.forEach(l => { if (l.categoria) uso[l.categoria] = (uso[l.categoria] || 0) + 1; });
  const cats = lerCategorias_();
  Object.keys(uso).forEach(c => { if (cats.indexOf(c) < 0) cats.push(c); });
  return {
    hoje: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    categorias: cats.sort((a, b) => (uso[b] || 0) - (uso[a] || 0) || a.localeCompare(b)),
    contas: lerContas_().map(c => c.conta),
    responsaveis: lerResponsaveis_(),
    meses: mesesComDados_(lanc),
  };
}

/** Lançamentos de um mês (AAAA-MM), do mais novo para o mais velho. */
function listar(mes, token) {
  exigirLogin_(token);
  return lerLancamentos_().filter(l => l.data.slice(0, 7) === mes).sort((a, b) => b.data.localeCompare(a.data) || b.carimbo - a.carimbo)
    .map(publico_);
}

/** Cria (sem id) ou altera (com id) um lançamento. */
function salvarLancamento(o, token) {
  exigirLogin_(token);
  if (!o || !/^\d{4}-\d{2}-\d{2}$/.test(String(o.data || ''))) throw new Error('Informe a data.');
  const entrada = num_(o.entrada), saida = num_(o.saida), invest = num_(o.invest);
  if (!entrada && !saida && !invest) throw new Error('Informe um valor.');
  if (!String(o.conta || '').trim()) throw new Error('Escolha a conta.');
  // a categoria pode vir completa ("Study - Church - Alana") ou só a classificação; o responsável vai para a coluna dele
  const sepCat = separarCat_(o.categoria, lerResponsaveis_());
  const sep = { classif: classifNova_(sepCat.classif), resp: String(o.resp || '').trim() || sepCat.resp };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.LANC);
    const linhaNova = [
      o.id || Utilities.getUuid().slice(0, 8), new Date(), dataDe_(o.data), String(o.conta).trim(), String(o.extrato || '').trim(),
      entrada || '', saida || '', invest || '', sep.resp, sep.classif,
      String(o.descricao || '').trim(), String(o.obs || '').trim(), '',
    ];
    if (o.id) {
      const linha = linhaDoId_(sh, o.id);
      if (!linha) throw new Error('Lançamento não encontrado (talvez já tenha sido apagado).');
      linhaNova[CAMPOS.length - 1] = sh.getRange(linha, CAMPOS.length).getValue(); // mantém a origem
      sh.getRange(linha, 1, 1, CAMPOS.length).setValues([linhaNova]);
    } else {
      sh.appendRow(linhaNova);
    }
  } finally { lock.releaseLock(); }
  return o.data.slice(0, 7);
}

function excluirLancamento(id, token) {
  exigirLogin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.LANC);
    const linha = linhaDoId_(sh, id);
    if (linha) sh.deleteRow(linha);
  } finally { lock.releaseLock(); }
  return true;
}

/** Resumo do mês: Projetado x Realizado por categoria, totais, poupança e o que ficou fora dos totais. */
function getMes(mes, token) {
  exigirLogin_(token);
  const cfg = lerConfig_();
  const ignorar = lista_(cfg['Ignorar nos totais']);
  const poup = lista_(cfg['Palavras de poupança']);
  const contem = (cat, palavras) => palavras.some(p => semAcento_(cat.toLowerCase()).indexOf(semAcento_(p.toLowerCase())) >= 0);

  const porCat = {};
  const pega = cat => porCat[cat] = porCat[cat] || { categoria: cat, entrada: 0, saida: 0, invest: 0, projetado: null, tipo: '' };
  lerLancamentos_().filter(l => l.data.slice(0, 7) === mes).forEach(l => {
    const x = pega(l.categoria || '(sem categoria)');
    x.entrada += l.entrada; x.saida += l.saida; x.invest += l.invest;
  });
  lerOrcamento_().filter(o => o.mes === mes).forEach(o => {
    const x = pega(o.categoria);
    x.projetado = (x.projetado || 0) + o.projetado;
    x.tipo = o.tipo;
  });

  const tot = { receitas: 0, despesas: 0, projReceitas: 0, projDespesas: 0, poupEntrada: 0, poupSaida: 0, invest: 0 };
  const receitas = [], despesas = [], poupanca = [], fora = [];
  Object.keys(porCat).forEach(k => {
    const x = porCat[k];
    ['entrada', 'saida', 'invest'].forEach(c => { x[c] = r2_(x[c]); });
    if (!x.tipo) x.tipo = x.entrada > x.saida ? 'Receita' : 'Despesa';
    x.realizado = r2_(x.tipo === 'Receita' ? x.entrada - x.saida : x.saida - x.entrada);
    tot.invest += x.invest;
    // transferências entre contas e poupança ficam fora de receitas/despesas, cada uma no seu quadro
    if (contem(k, ignorar)) { fora.push(x); return; }
    if (contem(k, poup)) { poupanca.push(x); tot.poupEntrada += x.entrada; tot.poupSaida += x.saida; return; }
    if (x.tipo === 'Receita') { receitas.push(x); tot.receitas += x.realizado; tot.projReceitas += x.projetado || 0; }
    else { despesas.push(x); tot.despesas += x.realizado; tot.projDespesas += x.projetado || 0; }
  });
  const ord = (a, b) => b.realizado - a.realizado;
  const mov = (a, b) => (b.entrada + b.saida) - (a.entrada + a.saida);
  tot.saldo = tot.receitas - tot.despesas;
  tot.projSaldo = tot.projReceitas - tot.projDespesas;
  Object.keys(tot).forEach(k => { tot[k] = r2_(tot[k]); });
  return { mes, receitas: receitas.sort(ord), despesas: despesas.sort(ord), poupanca: poupanca.sort(mov), fora: fora.sort(mov), tot,
    anteriores: mesesComOrcamento_(mes) };
}

/** Grava o Projetado do mês. linhas: [{categoria, tipo, projetado}] (substitui o orçamento daquele mês). */
function salvarOrcamento(mes, linhas, token) {
  exigirLogin_(token);
  if (!/^\d{4}-\d{2}$/.test(String(mes))) throw new Error('Mês inválido.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.ORC);
    apagarLinhas_(sh, r => mesStr_(r[0]) === mes);
    const resps = lerResponsaveis_();
    const novas = (linhas || []).filter(l => l.categoria && num_(l.projetado))
      .map(l => { const s = separarCat_(l.categoria, resps); return [mes, classifNova_(s.classif), l.tipo === 'Receita' ? 'Receita' : 'Despesa', num_(l.projetado), s.resp]; });
    if (novas.length) sh.getRange(sh.getLastRow() + 1, 1, novas.length, 5).setNumberFormat('@').setValues(novas);
    if (novas.length) sh.getRange(sh.getLastRow() - novas.length + 1, 4, novas.length, 1).setNumberFormat('#,##0.00');
  } finally { lock.releaseLock(); }
  return getMes(mes, token);
}

/** Copia o Projetado de outro mês para este (sem apagar o que já existe neste mês). */
function copiarOrcamento(de, para, token) {
  exigirLogin_(token);
  const atual = lerOrcamento_().filter(o => o.mes === para);
  const tem = {};
  atual.forEach(o => { tem[o.categoria] = true; });
  const linhas = atual.concat(lerOrcamento_().filter(o => o.mes === de && !tem[o.categoria]));
  return salvarOrcamento(para, linhas, token);
}

/** Saldo de cada conta (saldo inicial + entradas − saídas desde a data do saldo inicial) e de cada responsável. */
function getSaldos(token) {
  exigirLogin_(token);
  const lanc = lerLancamentos_();
  const contas = lerContas_().map(c => {
    const ls = lanc.filter(l => l.conta === c.conta && (!c.desde || l.data >= c.desde));
    const entrada = soma_(ls, 'entrada'), saida = soma_(ls, 'saida'), invest = soma_(ls, 'invest');
    return { conta: c.conta, resp: c.resp, inicial: c.inicial, desde: c.desde, entrada, saida, invest, saldo: r2_(c.inicial + entrada - saida),
      ultimo: ls.reduce((m, l) => l.data > m ? l.data : m, ''), inicio: c.desde || ls.reduce((m, l) => !m || l.data < m ? l.data : m, '') };
  });
  const porResp = {};
  lanc.forEach(l => {
    const k = l.resp || '(sem responsável)';
    const x = porResp[k] = porResp[k] || { resp: k, entrada: 0, saida: 0, invest: 0 };
    x.entrada += l.entrada; x.saida += l.saida; x.invest += l.invest;
  });
  const resp = Object.keys(porResp).map(k => { const x = porResp[k]; return { resp: k, entrada: r2_(x.entrada), saida: r2_(x.saida), invest: r2_(x.invest), saldo: r2_(x.entrada - x.saida) }; })
    .sort((a, b) => a.resp.localeCompare(b.resp));
  return { contas, resp };
}

/** Doces: custos e vendas por classificação, por mês (mes = AAAA-MM) ou no total (mes vazio). */
function getDoces(mes, token) {
  exigirLogin_(token);
  const conta = String(lerConfig_()['Conta dos doces'] || 'Doces');
  const ls = lerLancamentos_().filter(l => l.conta === conta);
  const doMes = mes ? ls.filter(l => l.data.slice(0, 7) === mes) : ls;
  const porCat = {};
  doMes.forEach(l => {
    const k = l.categoria || '(sem classificação)';
    const x = porCat[k] = porCat[k] || { categoria: k, entrada: 0, saida: 0 };
    x.entrada += l.entrada; x.saida += l.saida;
  });
  const porMes = {};
  ls.forEach(l => {
    const k = l.data.slice(0, 7);
    const x = porMes[k] = porMes[k] || { mes: k, entrada: 0, saida: 0 };
    x.entrada += l.entrada; x.saida += l.saida;
  });
  return {
    mes, entrada: soma_(doMes, 'entrada'), saida: soma_(doMes, 'saida'),
    categorias: Object.keys(porCat).map(k => ({ categoria: k, entrada: r2_(porCat[k].entrada), saida: r2_(porCat[k].saida) })).sort((a, b) => (b.saida + b.entrada) - (a.saida + a.entrada)),
    meses: Object.keys(porMes).sort().reverse().map(k => ({ mes: k, entrada: r2_(porMes[k].entrada), saida: r2_(porMes[k].saida) })),
    lancamentos: doMes.sort((a, b) => b.data.localeCompare(a.data)).map(publico_),
  };
}

/** Conferência dos meses: extrato x planilha e notas fiscais x planilha. */
function getConferencia(token) {
  exigirLogin_(token);
  const lanc = lerLancamentos_();
  const conf = {};
  linhas_(ABA.CONF).forEach(r => { const m = mesStr_(r[0]); if (m) conf[m] = { extrato: String(r[1] || ''), nfs: String(r[2] || ''), obs: String(r[3] || '') }; });
  const meses = mesesComDados_(lanc);
  Object.keys(conf).forEach(m => { if (meses.indexOf(m) < 0) meses.push(m); });
  return meses.sort().reverse().map(m => Object.assign({ mes: m, extrato: '', nfs: '', obs: '',
    n: lanc.filter(l => l.data.slice(0, 7) === m).length }, conf[m] || {}));
}

function marcarConferencia(mes, campo, valor, token) {
  exigirLogin_(token);
  const col = { extrato: 2, nfs: 3, obs: 4 }[campo];
  if (!col || !/^\d{4}-\d{2}$/.test(String(mes))) throw new Error('Dados inválidos.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.CONF);
    const v = sh.getDataRange().getValues();
    let linha = v.findIndex((r, i) => i > 0 && mesStr_(r[0]) === mes) + 1;
    if (linha < 2) { linha = sh.getLastRow() + 1; sh.getRange(linha, 1).setNumberFormat('@').setValue(mes); }
    sh.getRange(linha, col).setValue(String(valor || ''));
  } finally { lock.releaseLock(); }
  return getConferencia(token);
}

/* ============================== TELAS NO JEITO DA PLANILHA ==============================
 * Receita x Despesa: uma linha por categoria completa ("Study - Work - Alana"; a última parte é a pessoa responsável),
 * com Projetado, Realizado, Poupança, Retido, Disponível, Diferença e % em cada mês, como na planilha antiga.
 * Poupança = valor lançado na coluna Investimento daquela categoria. Retido = 0 por enquanto.
 * Disponível = Projetado − Realizado − Poupança − Retido. Diferença = Projetado − Realizado. % = Realizado ÷ Projetado.
 */
/** Pessoa responsável pela categoria: a parte do nome que é um responsável ("Beauty - Alana", "Samuel - Church"). */
function pessoaDaCategoria_(cat, resps) {
  const partes = String(cat).split(' - ').map(x => semAcento_(x.trim().toLowerCase()));
  for (let i = partes.length - 1; i >= 0; i--) {
    const r = resps.find(x => semAcento_(x.toLowerCase()) === partes[i]);
    if (r) return r;
  }
  return '';
}

function getReceitaDespesa(ano, token) {
  exigirLogin_(token);
  ano = String(ano);
  const cfg = lerConfig_();
  const contem = (cat, palavras) => palavras.some(p => semAcento_(cat.toLowerCase()).indexOf(semAcento_(p.toLowerCase())) >= 0);
  const ignorar = lista_(cfg['Ignorar nos totais']), poup = lista_(cfg['Palavras de poupança']);
  const meses = []; for (let i = 1; i <= 12; i++) meses.push(ano + '-' + (i < 10 ? '0' : '') + i);
  const cel = {}; // cat → mes → {e, s, i, p, tipo}
  const pega = (cat, m) => ((cel[cat] = cel[cat] || {})[m] = cel[cat][m] || { e: 0, s: 0, i: 0, p: null, tipo: '' });
  lerLancamentos_().forEach(l => {
    if (l.data.slice(0, 4) !== ano) return;
    const x = pega(l.categoria || '(sem categoria)', l.data.slice(0, 7));
    x.e += l.entrada; x.s += l.saida; x.i += l.invest;
  });
  lerOrcamento_().forEach(o => {
    if (o.mes.slice(0, 4) !== ano) return;
    const x = pega(o.categoria, o.mes);
    x.p = (x.p || 0) + o.projetado; x.tipo = o.tipo;
  });
  const ordem = lerCategorias_();
  const resps = lerResponsaveis_();
  const cats = Object.keys(cel).sort((a, b) => {
    const ia = ordem.indexOf(a), ib = ordem.indexOf(b);
    return (ia < 0 ? 9999 : ia) - (ib < 0 ? 9999 : ib) || a.localeCompare(b);
  });
  const vazio = () => ({ p: 0, r: 0, pp: 0, ret: 0 });
  const tot = { Receita: {}, Despesa: {} };
  meses.forEach(m => { tot.Receita[m] = vazio(); tot.Despesa[m] = vazio(); });
  const secoes = { Receita: [], Despesa: [], Poupança: [], Transferências: [] };
  cats.forEach(cat => {
    const ms = cel[cat];
    let tipo = Object.keys(ms).map(m => ms[m].tipo).filter(Boolean)[0];
    if (!tipo) { let e = 0, s = 0; Object.keys(ms).forEach(m => { e += ms[m].e; s += ms[m].s; }); tipo = e > s ? 'Receita' : 'Despesa'; }
    const secao = contem(cat, ignorar) ? 'Transferências' : contem(cat, poup) ? 'Poupança' : tipo;
    const sc = separarCat_(cat, resps);
    const linha = { categoria: cat, classif: sc.classif || cat, pessoa: sc.resp, grupo: (sc.classif || cat).split(' - ')[0], tipo, meses: {} };
    meses.forEach(m => {
      const x = ms[m]; if (!x) return;
      const r = r2_(tipo === 'Receita' ? x.e - x.s : x.s - x.e);
      const c = { p: x.p, r, pp: r2_(x.i), ret: 0, e: r2_(x.e), s: r2_(x.s) };
      linha.meses[m] = c;
      if (tot[secao]) { const t = tot[secao][m]; t.p += x.p || 0; t.r += r; t.pp += c.pp; }
    });
    secoes[secao].push(linha);
  });
  const totais = meses.map(m => {
    const rec = tot.Receita[m], desp = tot.Despesa[m];
    return { mes: m, recebido: { p: r2_(rec.p), r: r2_(rec.r) }, despesa: { p: r2_(desp.p), r: r2_(desp.r), pp: r2_(desp.pp) },
      efetivo: { p: r2_(rec.p - desp.p), r: r2_(rec.r - desp.r) } };
  });
  const pessoas = cats.map(c => separarCat_(c, resps).resp).filter((v, i, a) => v && a.indexOf(v) === i).sort();
  return { ano, meses, receitas: secoes.Receita, despesas: secoes.Despesa, poupanca: secoes['Poupança'], transferencias: secoes['Transferências'], totais, pessoas };
}

/** Marca (ou desmarca) um lançamento como conferido com o extrato do banco. Cria a coluna "Conferido" se faltar. */
function marcarLancConferido(id, valor, token) {
  exigirLogin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.LANC);
    const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
    let col = cab.indexOf('Conferido') + 1;
    if (!col) { col = sh.getLastColumn() + 1; sh.getRange(1, col).setValue('Conferido').setFontWeight('bold').setBackground('#e6f4ea'); }
    const linha = linhaDoId_(sh, id);
    if (!linha) throw new Error('Lançamento não encontrado.');
    sh.getRange(linha, col).setValue(valor ? 'ok' : '');
  } finally { lock.releaseLock(); }
  return !!valor;
}

/** Entrada x Saída de uma conta (como a aba "Entrada x Saida" / "Saldo Contas"): lançamentos desde o saldo inicial. */
function getEntradaSaida(conta, token) {
  exigirLogin_(token);
  const c = lerContas_().find(x => x.conta === conta) || { conta, inicial: 0, desde: '' };
  const ls = lerLancamentos_().filter(l => l.conta === conta && (!c.desde || l.data >= c.desde) && (l.entrada || l.saida))
    .sort((a, b) => b.data.localeCompare(a.data) || b.carimbo - a.carimbo);
  return { conta, inicial: c.inicial, desde: c.desde, entrada: soma_(ls, 'entrada'), saida: soma_(ls, 'saida'),
    lancamentos: ls.map(l => ({ id: l.id, data: l.data, entrada: l.entrada, saida: l.saida, descricao: l.descricao || l.extrato, categoria: l.categoria })) };
}

/* ============================== A RECEBER ==============================
 * Receita planejada (aba Orçamento, Tipo = Receita) que já venceu e ainda não entrou fica "a receber".
 * A conta é acumulada: tudo o que era para ter entrado desde o 1º mês planejado − tudo o que entrou naquela categoria.
 * Assim, um pagamento atrasado (ex.: julho pago em dezembro) baixa o que está a receber, sem contar em dobro.
 * Também mostra, por pessoa, quanto ela recebeu e quanto gastou no mesmo período (gasto acima do recebido = adiantado).
 */
function getAReceber(token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const cfg = lerConfig_();
  const contem = (cat, palavras) => palavras.some(p => semAcento_(cat.toLowerCase()).indexOf(semAcento_(p.toLowerCase())) >= 0);
  const fora = cat => contem(cat, lista_(cfg['Ignorar nos totais'])) || contem(cat, lista_(cfg['Palavras de poupança']));
  const resps = lerResponsaveis_();
  const lanc = lerLancamentos_();
  const orcRec = lerOrcamento_().filter(o => o.tipo === 'Receita' && o.mes < hoje); // só meses que já passaram
  const porCat = {};
  orcRec.forEach(o => {
    const x = porCat[o.categoria] = porCat[o.categoria] || { categoria: o.categoria, desde: o.mes, ate: o.mes, previsto: 0, meses: {} };
    x.previsto += o.projetado; x.meses[o.mes] = (x.meses[o.mes] || 0) + o.projetado;
    if (o.mes < x.desde) x.desde = o.mes; if (o.mes > x.ate) x.ate = o.mes;
  });
  const itens = Object.keys(porCat).map(c => {
    const x = porCat[c];
    const ls = lanc.filter(l => l.categoria === c && l.data.slice(0, 7) >= x.desde);
    const recebido = r2_(soma_(ls, 'entrada') - soma_(ls, 'saida'));
    const falta = r2_(Math.max(0, x.previsto - recebido));
    // quais meses ainda estão em aberto: o que entrou paga os meses mais antigos primeiro
    let sobra = recebido; const abertos = [];
    Object.keys(x.meses).sort().forEach(m => { const v = x.meses[m]; if (sobra >= v - 0.005) sobra -= v; else { abertos.push({ mes: m, valor: r2_(v - Math.max(0, sobra)) }); sobra = 0; } });
    const sc = separarCat_(c, resps);
    return { categoria: c, classif: sc.classif, pessoa: sc.resp, desde: x.desde, previsto: r2_(x.previsto), recebido, falta, abertos };
  }).filter(x => x.previsto > 0).sort((a, b) => b.falta - a.falta);
  // por pessoa: recebido x gasto desde o 1º mês com receita planejada
  const pessoas = {};
  itens.forEach(i => { if (!i.pessoa) return; const p = pessoas[i.pessoa] = pessoas[i.pessoa] || { pessoa: i.pessoa, desde: i.desde, previsto: 0, recebido: 0, falta: 0 }; p.previsto += i.previsto; p.recebido += i.recebido; p.falta += i.falta; if (i.desde < p.desde) p.desde = i.desde; });
  const receitaCat = {};
  lerOrcamento_().forEach(o => { if (o.tipo === 'Receita') receitaCat[o.categoria] = true; });
  const lista = Object.keys(pessoas).map(k => {
    const p = pessoas[k];
    const gasto = lanc.filter(l => l.data.slice(0, 7) >= p.desde && l.categoria && !fora(l.categoria) && !receitaCat[l.categoria] && separarCat_(l.categoria, resps).resp === k)
      .reduce((s, l) => s + l.saida - l.entrada, 0);
    return { pessoa: k, desde: p.desde, previsto: r2_(p.previsto), recebido: r2_(p.recebido), falta: r2_(p.falta), gasto: r2_(gasto),
      adiantado: r2_(Math.max(0, gasto - p.recebido)) };
  });
  return { itens, pessoas: lista, total: r2_(itens.reduce((s, i) => s + i.falta, 0)), ate: hoje };
}

/* ============================== CRÉDITOS POR CATEGORIA (envelopes) ==============================
 * Cada categoria com valor planejado (aba Orçamento) ganha, a cada mês, planejado − gasto.
 * Sobrou → vira crédito (direito de uso) que fica guardado para os meses seguintes, mesmo que o dinheiro
 * volte para a conta geral. Gastou a mais → o crédito diminui. A conta começa no 1º mês em que a categoria
 * teve planejado. Créditos podem ser passados de uma categoria para outra (aba Créditos).
 * "(geral)" = fora das categorias: dar crédito vindo do geral ou devolver crédito para o geral.
 */
const GERAL = '(geral)';

/** Gasto líquido (saídas − entradas) por mês e categoria, sem transferências entre contas. */
function gastosPorMes_() {
  const ignorar = lista_(lerConfig_()['Ignorar nos totais']);
  const fora = cat => ignorar.some(p => semAcento_(cat.toLowerCase()).indexOf(semAcento_(p.toLowerCase())) >= 0);
  const g = {};
  lerLancamentos_().forEach(l => {
    const cat = l.categoria || '(sem categoria)';
    if (fora(cat)) return;
    const m = l.data.slice(0, 7);
    const x = (g[m] = g[m] || {})[cat] = (g[m] || {})[cat] || { entrada: 0, saida: 0 };
    x.entrada += l.entrada; x.saida += l.saida;
  });
  return g;
}

function lerMovCredito_() {
  return linhas_(ABA.CRED).filter(r => String(r[0]).trim()).map(r => ({
    id: String(r[0]), carimbo: r[1] instanceof Date ? r[1].getTime() : 0, mes: mesStr_(r[2]),
    de: String(r[3] || '').trim(), para: String(r[4] || '').trim(), valor: num_(r[5]), obs: String(r[6] || ''),
  })).filter(m => m.mes && m.valor);
}

/** Créditos de todas as categorias planejadas, vistos a partir do mês "mes" (AAAA-MM). */
function getCreditos(mes, token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const orc = lerOrcamento_().filter(o => o.tipo !== 'Receita');
  const gastos = gastosPorMes_();
  const movs = lerMovCredito_();
  const proj = {}, inicio = {};
  orc.forEach(o => {
    (proj[o.categoria] = proj[o.categoria] || {})[o.mes] = (proj[o.categoria][o.mes] || 0) + o.projetado;
    if (!inicio[o.categoria] || o.mes < inicio[o.categoria]) inicio[o.categoria] = o.mes;
  });
  const cats = {};
  Object.keys(proj).forEach(c => { cats[c] = true; });
  movs.forEach(m => { [m.de, m.para].forEach(c => { if (c && c !== GERAL) cats[c] = true; }); });
  const gasto = (c, m) => { const x = (gastos[m] || {})[c]; return x ? x.saida - x.entrada : 0; };

  const linhas = Object.keys(cats).map(c => {
    let acumulado = 0, historico = [];
    const ini = inicio[c] || movs.filter(m => m.de === c || m.para === c).reduce((a, m) => !a || m.mes < a ? m.mes : a, '');
    for (let m = ini; m && m < mes; m = proxMes_(m)) {
      const p = (proj[c] || {})[m] || 0, g = gasto(c, m);
      const t = movs.filter(x => x.mes === m).reduce((s, x) => s + (x.para === c ? x.valor : 0) - (x.de === c ? x.valor : 0), 0);
      acumulado += p - g + t;
      historico.push({ mes: m, planejado: r2_(p), gasto: r2_(g), movido: r2_(t), saldo: r2_(acumulado) });
    }
    const planejado = (proj[c] || {})[mes] || 0, gastoMes = gasto(c, mes);
    const movidoMes = movs.filter(x => x.mes === mes).reduce((s, x) => s + (x.para === c ? x.valor : 0) - (x.de === c ? x.valor : 0), 0);
    return {
      categoria: c, acumulado: r2_(acumulado), planejado: r2_(planejado), gasto: r2_(gastoMes), movido: r2_(movidoMes),
      disponivel: r2_(acumulado + planejado - gastoMes + movidoMes), desde: ini, historico: historico.slice(-12).reverse(),
    };
  }).sort((a, b) => b.disponivel - a.disponivel);
  return {
    mes, linhas,
    total: r2_(linhas.reduce((s, l) => s + l.disponivel, 0)),
    movimentos: movs.sort((a, b) => b.mes.localeCompare(a.mes) || b.carimbo - a.carimbo).slice(0, 50),
  };
}

/** Passa crédito de uma categoria para outra (ou de/para o geral) no mês informado. */
function transferirCredito(o, token) {
  exigirLogin_(token);
  const valor = num_(o && o.valor);
  if (!valor || valor < 0) throw new Error('Digite um valor maior que zero.');
  if (!o.de || !o.para || o.de === o.para) throw new Error('Escolha duas categorias diferentes.');
  if (!/^\d{4}-\d{2}$/.test(String(o.mes))) throw new Error('Mês inválido.');
  garantirEstrutura_();
  aba_(ABA.CRED).appendRow([Utilities.getUuid().slice(0, 8), new Date(), o.mes, String(o.de).trim(), String(o.para).trim(), valor, String(o.obs || '').trim()]);
  return getCreditos(o.mesTela || o.mes, token);
}

function excluirMovCredito(id, mesTela, token) {
  exigirLogin_(token);
  apagarLinhas_(aba_(ABA.CRED), r => String(r[0]) === String(id));
  return getCreditos(mesTela, token);
}

/* ============================== VISÃO ANUAL ============================== */

/**
 * Ano (AAAA): receitas e despesas de cada mês (real e planejado) e, por categoria de despesa,
 * o total real do ano, a média mensal dos últimos 12 meses com dados e a perspectiva para o ano.
 * Perspectiva de um mês = planejado (se houver) → real (se o mês já passou) → média dos últimos meses.
 */
function getAno(ano, token) {
  exigirLogin_(token);
  ano = String(ano);
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const poup = lista_(lerConfig_()['Palavras de poupança']);
  const ehPoup = c => poup.some(p => semAcento_(c.toLowerCase()).indexOf(semAcento_(p.toLowerCase())) >= 0);
  const gastos = gastosPorMes_();
  const orc = lerOrcamento_();
  const mesesDados = Object.keys(gastos).filter(m => m < hoje).sort().slice(-12);

  // receita x despesa de cada categoria em cada mês (mesma regra do resumo do mês)
  const tipoDe = {};
  orc.forEach(o => { tipoDe[o.categoria] = o.tipo; });
  const despesaDe = (c, x) => (tipoDe[c] || (x.entrada > x.saida ? 'Receita' : 'Despesa')) === 'Despesa';

  const cats = {};
  const pega = c => cats[c] = cats[c] || { categoria: c, real: 0, media: 0, perspectiva: 0, planejado: 0 };
  // média mensal dos últimos meses com dados
  mesesDados.forEach(m => Object.keys(gastos[m]).forEach(c => {
    const x = gastos[m][c];
    if (ehPoup(c) || !despesaDe(c, x)) return;
    pega(c).media += (x.saida - x.entrada) / mesesDados.length;
  }));
  const meses = [];
  for (let i = 1; i <= 12; i++) {
    const m = ano + '-' + String(i).padStart(2, '0');
    let receitas = 0, despesas = 0, planDesp = 0, planRec = 0;
    Object.keys(gastos[m] || {}).forEach(c => {
      const x = gastos[m][c];
      if (ehPoup(c)) return;
      if (despesaDe(c, x)) { despesas += x.saida - x.entrada; pega(c).real += x.saida - x.entrada; }
      else receitas += x.entrada - x.saida;
    });
    const planM = {};
    orc.filter(o => o.mes === m).forEach(o => {
      if (o.tipo === 'Receita') planRec += o.projetado;
      else { planDesp += o.projetado; planM[o.categoria] = (planM[o.categoria] || 0) + o.projetado; pega(o.categoria).planejado += o.projetado; }
    });
    // perspectiva por categoria neste mês
    let persp = 0;
    Object.keys(cats).concat(Object.keys(planM)).filter((c, k, a) => a.indexOf(c) === k).forEach(c => {
      const x = (gastos[m] || {})[c];
      const v = planM[c] !== undefined ? planM[c] : m < hoje ? (x && despesaDe(c, x) ? x.saida - x.entrada : 0) : pega(c).media;
      pega(c).perspectiva += v; persp += v;
    });
    meses.push({ mes: m, receitas: r2_(receitas), despesas: r2_(despesas), planReceitas: r2_(planRec), planDespesas: r2_(planDesp),
      perspectiva: r2_(persp), passado: m < hoje });
  }
  const linhas = Object.keys(cats).map(c => {
    const x = cats[c];
    return { categoria: c, real: r2_(x.real), media: r2_(x.media), perspectiva: r2_(x.perspectiva), planejado: r2_(x.planejado) };
  }).filter(x => x.real || x.media || x.perspectiva || x.planejado).sort((a, b) => b.perspectiva - a.perspectiva);
  const soma = k => r2_(meses.reduce((s, m) => s + m[k], 0));
  return {
    ano, hoje, mesesBase: mesesDados, meses, categorias: linhas,
    tot: { receitas: soma('receitas'), despesas: soma('despesas'), planReceitas: soma('planReceitas'), planDespesas: soma('planDespesas'), perspectiva: soma('perspectiva') },
  };
}

/** Preenche o planejado de cada mês do ano com a média mensal de cada categoria (só onde ainda não tem). */
function planejarAnoPelaMedia(ano, token) {
  exigirLogin_(token);
  const base = getAno(ano, token);
  const resps = lerResponsaveis_();
  const tem = {};
  lerOrcamento_().forEach(o => { tem[o.mes + '|' + o.categoria] = true; });
  const novas = [];
  base.meses.forEach(m => {
    if (m.passado) return;
    base.categorias.forEach(c => {
      const v = Math.round(c.media);
      if (v > 0 && c.categoria !== '(sem categoria)' && !tem[m.mes + '|' + c.categoria]) { const sc = separarCat_(c.categoria, resps); novas.push([m.mes, sc.classif, 'Despesa', v, sc.resp]); }
    });
  });
  if (novas.length) {
    const sh = aba_(ABA.ORC);
    sh.getRange(sh.getLastRow() + 1, 1, novas.length, 5).setNumberFormat('@').setValues(novas);
    sh.getRange(sh.getLastRow() - novas.length + 1, 4, novas.length, 1).setNumberFormat('#,##0.00');
  }
  return getAno(ano, token);
}

function proxMes_(m) { const p = m.split('-').map(Number); return p[1] === 12 ? (p[0] + 1) + '-01' : p[0] + '-' + String(p[1] + 1).padStart(2, '0'); }

/* ============================== COMPARATIVO DE PREÇOS ==============================
 * Aba Preços: cada compra anotada (item, marca, local, unidade, quantidade, preço, promoção).
 * O preço por unidade é calculado em kg, L ou unidade, para comparar embalagens diferentes.
 * Aba Dias de promoção: local × dia da semana × o que costuma ter.
 */
const DIAS_SEMANA = ['Domingo', 'Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado'];
const UNIDADES = { un: ['un', 1], kg: ['kg', 1], g: ['kg', 0.001], L: ['L', 1], ml: ['L', 0.001], 'maço': ['maço', 1], pacote: ['pacote', 1], 'dúzia': ['un', 12] };

/** {base, fator}: 500 g → kg × 0,5. */
function unidadeBase_(u) { return UNIDADES[u] || [u || 'un', 1]; }

function precoUnidade_(preco, qtd, unidade) {
  const b = unidadeBase_(unidade);
  const q = num_(qtd) * b[1];
  return q > 0 ? r2_(num_(preco) / q) : 0;
}

function lerPrecos_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return linhas_(ABA.PRECOS).filter(r => String(r[0]).trim() && String(r[4]).trim()).map(r => {
    const data = r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'yyyy-MM-dd') : dataTexto_(r[2]);
    const o = { id: String(r[0]), data, item: String(r[4]).trim(), marca: String(r[5] || '').trim(), local: String(r[6] || '').trim(),
      unidade: String(r[7] || 'un').trim(), qtd: num_(r[8]) || 1, preco: num_(r[9]), promo: /^s/i.test(String(r[10] || '')), obs: String(r[12] || ''), dura: num_(r[14]) || 0 };
    o.dia = data ? DIAS_SEMANA[dataDe_(data).getDay()] : '';
    o.base = unidadeBase_(o.unidade)[0];
    o.pu = precoUnidade_(o.preco, o.qtd, o.unidade);
    return o;
  }).filter(o => o.preco > 0);
}

/** Tudo para a tela 🛒 Preços: registros, resumo por item, listas e dias de promoção. */
function getPrecos(token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const regs = lerPrecos_();
  const chave = t => semAcento_(t.toLowerCase()).replace(/\s+/g, ' ').trim();
  const grupos = {};
  regs.forEach(r => { (grupos[chave(r.item) + '|' + r.base] = grupos[chave(r.item) + '|' + r.base] || []).push(r); });
  const media = ls => ls.length ? r2_(ls.reduce((s, x) => s + x.pu, 0) / ls.length) : null;
  const itens = Object.keys(grupos).map(k => {
    const ls = grupos[k].sort((a, b) => a.pu - b.pu);
    const porDia = {};
    ls.forEach(x => { (porDia[x.dia] = porDia[x.dia] || []).push(x); });
    const dias = Object.keys(porDia).map(d => ({ dia: d, media: media(porDia[d]), n: porDia[d].length })).sort((a, b) => a.media - b.media);
    const porLocal = {};
    ls.forEach(x => { if (x.local) (porLocal[x.local] = porLocal[x.local] || []).push(x); });
    const locais = Object.keys(porLocal).map(l => ({ local: l, media: media(porLocal[l]), n: porLocal[l].length })).sort((a, b) => a.media - b.media);
    const ultimo = ls.slice().sort((a, b) => b.data.localeCompare(a.data))[0];
    // Quanto tempo dura: média do que foi anotado em "Dura (dias)"; senão, intervalo médio entre compras.
    const anot = ls.filter(x => x.dura > 0);
    const datas = ls.map(x => x.data).filter((v, i, a) => v && a.indexOf(v) === i).sort();
    let dura = 0, duraFonte = '';
    if (anot.length) { dura = Math.round(anot.reduce((s, x) => s + x.dura, 0) / anot.length); duraFonte = 'anotado'; }
    else if (datas.length > 1) {
      dura = Math.round((dataDe_(datas[datas.length - 1]) - dataDe_(datas[0])) / 864e5 / (datas.length - 1));
      duraFonte = 'entre compras';
    }
    const gastoCompra = r2_(ls.reduce((s, x) => s + x.preco, 0) / ls.length);
    const porDiaCusto = dura > 0 ? r2_(gastoCompra / dura) : null;
    let acaba = '';
    if (dura > 0 && ultimo.data) { const f = dataDe_(ultimo.data); f.setDate(f.getDate() + dura); acaba = Utilities.formatDate(f, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
    return {
      dura, duraFonte, gastoCompra, custoDia: porDiaCusto, custoMes: porDiaCusto === null ? null : r2_(porDiaCusto * 30), acaba,
      item: ultimo.item, base: ls[0].base, n: ls.length,
      cheio: media(ls.filter(x => !x.promo)), promocao: media(ls.filter(x => x.promo)),
      melhor: ls[0], ultimo, dias: dias.length > 1 ? dias : [], locais,
    };
  }).sort((a, b) => a.item.localeCompare(b.item));
  const unicos = k => regs.map(r => r[k]).filter((v, i, a) => v && a.indexOf(v) === i).sort((a, b) => a.localeCompare(b));
  return {
    registros: regs.sort((a, b) => b.data.localeCompare(a.data)).slice(0, 300),
    itens, nomes: unicos('item'), marcas: unicos('marca'), locais: unicos('local'),
    unidades: Object.keys(UNIDADES), dias: DIAS_SEMANA,
    promocoes: linhas_(ABA.PROMO).filter(r => String(r[0]).trim()).map(r => ({ local: String(r[0]).trim(), dia: String(r[1] || '').trim(), oque: String(r[2] || '').trim(), obs: String(r[3] || '').trim() })),
    hoje: Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'),
  };
}

function salvarPreco(o, token) {
  exigirLogin_(token);
  if (!o || !String(o.item || '').trim()) throw new Error('Digite o item.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(o.data || ''))) throw new Error('Informe a data.');
  if (!num_(o.preco)) throw new Error('Digite o preço.');
  garantirEstrutura_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.PRECOS);
    const d = dataDe_(o.data);
    const linha = [o.id || Utilities.getUuid().slice(0, 8), new Date(), d, DIAS_SEMANA[d.getDay()], String(o.item).trim(),
      String(o.marca || '').trim(), String(o.local || '').trim(), String(o.unidade || 'un'), num_(o.qtd) || 1, num_(o.preco),
      o.promo ? 'Sim' : 'Não', precoUnidade_(o.preco, o.qtd || 1, o.unidade), String(o.obs || '').trim(), 'Site', num_(o.dura) || ''];
    const n = o.id ? linhaDoId_(sh, o.id) : 0;
    if (n) { linha[13] = sh.getRange(n, 14).getValue() || 'Site'; sh.getRange(n, 1, 1, linha.length).setValues([linha]); }
    else sh.appendRow(linha);
  } finally { lock.releaseLock(); }
  return getPrecos(token);
}

function excluirPreco(id, token) {
  exigirLogin_(token);
  const sh = aba_(ABA.PRECOS);
  const n = linhaDoId_(sh, id);
  if (n) sh.deleteRow(n);
  return getPrecos(token);
}

/** Substitui a lista de dias de promoção: [{local, dia, oque, obs}]. */
function salvarPromocoes(lista, token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const sh = aba_(ABA.PROMO);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
  const ls = (lista || []).filter(x => String(x.local || '').trim()).map(x => [String(x.local).trim(), String(x.dia || ''), String(x.oque || ''), String(x.obs || '')]);
  if (ls.length) sh.getRange(2, 1, ls.length, 4).setValues(ls);
  return getPrecos(token);
}

/* ============================== DÍVIDAS ==============================
 * Aba Dívidas: o que aparece no Serasa (ou em outro lugar) e o andamento de cada negociação.
 * Situação: Em aberto → Negociando → Acordo fechado → Quitada. Oferta à vista OU parcelas × valor da parcela.
 */
const SITUACOES_DIVIDA = ['Em aberto', 'Negociando', 'Acordo fechado', 'Quitada'];

/** As 6 dívidas que o Serasa mostrava em 20/12/2026 (entram uma vez só, quando a aba é criada). Nubank e Tim: pagas em 20/12/2026. */
const DIVIDAS_SERASA_INICIAIS = [
  ['Recovery', '', 'Grupo de dívidas', 2, 17011.52, 847.17, '', '', '2026-12-23'],
  ['Ipanema', 'Santander', 'Conta atrasada', 1, 975.25, 440.09, '', '', '2026-12-23'],
  ['ARC4 Gestão de Ativos S.A.', 'Banco Santander (Brasil) S.A.', 'Conta atrasada', 1, 4049.47, '', 24, 32.60, '2026-12-23'],
  ['Nubank', '', 'Dívida negativada', 1, 170.32, '', '', '', '', 'Quitada'],
  ['Tim', '', 'Grupo de dívidas', 2, 89.90, 44.95, '', '', '2026-12-23', 'Quitada'],
  ['Avon', '', 'Conta atrasada', 1, 3338.36, 19.01, '', '', '2026-12-23'],
];

function semearDividas_() {
  const cfg = lerConfig_();
  if (/^sim/i.test(String(cfg['Dívidas Serasa importadas'] || ''))) return;
  const sh = aba_(ABA.DIV);
  if (sh.getLastRow() < 2) {
    const agora = new Date();
    const linhas = DIVIDAS_SERASA_INICIAIS.map(d => [Utilities.getUuid().slice(0, 8), agora, d[0], d[1], d[2], d[3], d[4], d[5], d[6], d[7],
      d[8] ? dataDe_(d[8]) : '', 'Alana', d[9] || 'Em aberto', d[9] ? dataDe_('2026-12-20') : '', '', d[9] ? 'Pago em 20/12/2026' : '', 'Serasa 20/12/2026', '']);
    sh.getRange(2, 1, linhas.length, linhas[0].length).setValues(linhas);
    sh.getRange('G:H').setNumberFormat('#,##0.00'); sh.getRange('J:J').setNumberFormat('#,##0.00');
    ['K:K', 'N:N', 'R:R'].forEach(c => sh.getRange(c).setNumberFormat('dd/mm/yyyy'));
  }
  SpreadsheetApp.getActive().getSheetByName(ABA.CONFIG).appendRow(['Dívidas Serasa importadas', 'sim', 'As dívidas do Serasa de 20/12/2026 já foram gravadas na aba Dívidas.']);
}

function lerDividas_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const dt = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : dataTexto_(v);
  return linhas_(ABA.DIV).filter(r => String(r[0]).trim() && String(r[2]).trim()).map(r => {
    const parcelas = Math.round(num_(r[8])), parcela = num_(r[9]), vista = num_(r[7]), original = num_(r[6]);
    const oferta = vista || (parcelas && parcela ? r2_(parcelas * parcela) : 0);
    const situacao = SITUACOES_DIVIDA.indexOf(String(r[12]).trim()) >= 0 ? String(r[12]).trim() : 'Em aberto';
    const pagas = Math.round(num_(r[14]));
    return {
      id: String(r[0]), credor: String(r[2]).trim(), origem: String(r[3] || '').trim(), tipo: String(r[4] || '').trim(),
      qtd: Math.round(num_(r[5])) || 1, original, vista, parcelas, parcela, oferta,
      economia: oferta && original > oferta ? r2_(original - oferta) : 0,
      desconto: oferta && original > oferta ? Math.round((1 - oferta / original) * 100) : 0,
      prazo: dt(r[10]), resp: String(r[11] || '').trim(), situacao, dataAcordo: dt(r[13]), pagas,
      falta: situacao === 'Quitada' ? 0 : situacao === 'Acordo fechado' && parcelas && parcela ? r2_((parcelas - pagas) * parcela)
        : situacao === 'Acordo fechado' && vista ? vista : (oferta || original),
      obs: String(r[15] || ''), fonte: String(r[16] || ''), inicio: dt(r[17]),
      negativada: /negativ/i.test(String(r[4] || '')),
    };
  });
}

function getDividas(token) {
  exigirLogin_(token);
  garantirEstrutura_();
  semearDividas_();
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const hoje = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  // negativadas (sujam o nome) primeiro; quitadas por último
  const ordem = d => SITUACOES_DIVIDA.indexOf(d.situacao) === 3 ? 2 : d.negativada ? 0 : 1;
  // Dívida com mais de 5 anos (contando do vencimento) não pode negativar o nome e pode estar prescrita (Código Civil art. 206 §5º I; CDC art. 43 §1º).
  const limite = (Number(hoje.slice(0, 4)) - 5) + hoje.slice(4);
  const dividas = lerDividas_().map(d => Object.assign(d, { maisDe5Anos: !!d.inicio && d.inicio <= limite, anos: d.inicio ? Math.floor((Number(hoje.slice(0, 4)) * 12 + Number(hoje.slice(5, 7)) - Number(d.inicio.slice(0, 4)) * 12 - Number(d.inicio.slice(5, 7)) - (hoje.slice(8) < d.inicio.slice(8) ? 1 : 0)) / 12) : null })).sort((a, b) => ordem(a) - ordem(b) || (a.prazo || '9999').localeCompare(b.prazo || '9999') || b.original - a.original);
  const abertas = dividas.filter(d => d.situacao !== 'Quitada');
  return {
    dividas, hoje, situacoes: SITUACOES_DIVIDA,
    total: { original: soma_(abertas, 'original'), oferta: r2_(abertas.reduce((s, d) => s + (d.oferta || d.original), 0)),
      falta: soma_(abertas, 'falta'), abertas: abertas.length, quitadas: dividas.length - abertas.length,
      negativadas: abertas.filter(d => d.negativada).length, valorNegativado: soma_(abertas.filter(d => d.negativada), 'falta'), prescritas: abertas.filter(d => d.maisDe5Anos).length,
      semData: abertas.filter(d => !d.inicio && !d.negativada).length },
    pessoas: lerResponsaveis_(),
  };
}

function salvarDivida(o, token) {
  exigirLogin_(token);
  if (!o || !String(o.credor || '').trim()) throw new Error('Digite quem está cobrando.');
  garantirEstrutura_();
  const d = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? dataDe_(v) : '';
  const n0 = v => num_(v) || '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.DIV);
    const linha = [o.id || Utilities.getUuid().slice(0, 8), new Date(), String(o.credor).trim(), String(o.origem || '').trim(), String(o.tipo || '').trim(),
      Math.round(num_(o.qtd)) || 1, num_(o.original), n0(o.vista), Math.round(num_(o.parcelas)) || '', n0(o.parcela), d(o.prazo),
      String(o.resp || '').trim(), SITUACOES_DIVIDA.indexOf(o.situacao) >= 0 ? o.situacao : 'Em aberto', d(o.dataAcordo),
      Math.round(num_(o.pagas)) || '', String(o.obs || '').trim(), String(o.fonte || '').trim(), d(o.inicio)];
    const n = o.id ? linhaDoId_(sh, o.id) : 0;
    if (n) sh.getRange(n, 1, 1, linha.length).setValues([linha]); else sh.appendRow(linha);
  } finally { lock.releaseLock(); }
  return getDividas(token);
}

function excluirDivida(id, token) {
  exigirLogin_(token);
  const sh = aba_(ABA.DIV);
  const n = linhaDoId_(sh, id);
  if (n) sh.deleteRow(n);
  return getDividas(token);
}

/* ============================== TESTE DE MARCA ==============================
 * Aba Testes de marca: cada teste dá nota de 1 a 5 em rendimento, sabor e textura.
 * Nota geral = média das notas preenchidas. O resumo por item junta com o preço por unidade da aba Preços
 * para mostrar a marca vencedora (maior nota) e a de melhor custo-benefício (mais nota por real).
 */
function lerTestes_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const nota = v => { const n = num_(v); return n >= 1 && n <= 5 ? n : null; };
  return linhas_(ABA.TESTE).filter(r => String(r[0]).trim() && String(r[3]).trim()).map(r => ({
    id: String(r[0]), data: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'yyyy-MM-dd') : dataTexto_(r[2]),
    item: String(r[3]).trim(), marca: String(r[4] || '').trim(), quem: String(r[5] || '').trim(),
    rendimento: nota(r[6]), sabor: nota(r[7]), textura: nota(r[8]), geral: num_(r[9]) || null, obs: String(r[10] || ''),
  }));
}

function getTestes(token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const testes = lerTestes_();
  const chave = t => semAcento_(String(t).toLowerCase()).replace(/\s+/g, ' ').trim();
  // preço por unidade médio de cada item+marca, vindo da aba Preços
  const precos = {};
  lerPrecos_().forEach(p => { const k = chave(p.item) + '|' + chave(p.marca); (precos[k] = precos[k] || []).push(p); });
  const media = ls => { const v = ls.filter(x => x != null); return v.length ? Math.round(v.reduce((s, x) => s + x, 0) / v.length * 10) / 10 : null; };
  const porItem = {};
  testes.forEach(t => { (porItem[chave(t.item)] = porItem[chave(t.item)] || []).push(t); });
  const itens = Object.keys(porItem).map(ki => {
    const ts = porItem[ki];
    const porMarca = {};
    ts.forEach(t => { (porMarca[chave(t.marca)] = porMarca[chave(t.marca)] || []).push(t); });
    const marcas = Object.keys(porMarca).map(km => {
      const ls = porMarca[km];
      const ps = precos[ki + '|' + km] || [];
      const pu = ps.length ? r2_(ps.reduce((s, x) => s + x.pu, 0) / ps.length) : null;
      const geral = media(ls.map(t => t.geral));
      return {
        marca: ls[0].marca || '(sem marca)', n: ls.length, geral,
        rendimento: media(ls.map(t => t.rendimento)), sabor: media(ls.map(t => t.sabor)), textura: media(ls.map(t => t.textura)),
        pu, base: ps.length ? ps[0].base : '', pontosPorReal: pu && geral ? Math.round(geral / pu * 100) / 100 : null,
        obs: ls.map(t => t.obs).filter(Boolean),
      };
    }).sort((a, b) => (b.geral || 0) - (a.geral || 0));
    const comPreco = marcas.filter(m => m.pontosPorReal != null && marcas.every(x => !x.base || !m.base || x.base === m.base));
    const custo = comPreco.length > 1 ? comPreco.slice().sort((a, b) => b.pontosPorReal - a.pontosPorReal)[0] : null;
    return { item: ts[0].item, n: ts.length, marcas, vencedora: marcas.length > 1 && marcas[0].geral ? (marcas[1].geral === marcas[0].geral ? 'Empate: ' + marcas.filter(m => m.geral === marcas[0].geral).map(m => m.marca).join(' e ') : marcas[0].marca) : '', custoBeneficio: custo ? custo.marca : '' };
  }).sort((a, b) => a.item.localeCompare(b.item));
  const unicos = ls => ls.filter((v, i, a) => v && a.indexOf(v) === i).sort((a, b) => a.localeCompare(b));
  return {
    testes: testes.sort((a, b) => b.data.localeCompare(a.data)), itens,
    nomes: unicos(testes.map(t => t.item).concat(lerPrecos_().map(p => p.item))),
    marcas: unicos(testes.map(t => t.marca).concat(lerPrecos_().map(p => p.marca))),
    pessoas: unicos(testes.map(t => t.quem).concat(lerResponsaveis_())),
    hoje: Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'),
  };
}

function salvarTeste(o, token) {
  exigirLogin_(token);
  if (!o || !String(o.item || '').trim()) throw new Error('Digite o item.');
  if (!String(o.marca || '').trim()) throw new Error('Digite a marca.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(o.data || ''))) throw new Error('Informe a data.');
  garantirEstrutura_();
  const nota = v => { const n = Math.round(num_(v)); return n >= 1 && n <= 5 ? n : ''; };
  const notas = [nota(o.rendimento), nota(o.sabor), nota(o.textura)];
  const preenchidas = notas.filter(n => n !== '');
  const geral = preenchidas.length ? Math.round(preenchidas.reduce((s, x) => s + x, 0) / preenchidas.length * 10) / 10 : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.TESTE);
    const linha = [o.id || Utilities.getUuid().slice(0, 8), new Date(), dataDe_(o.data), String(o.item).trim(), String(o.marca).trim(),
      String(o.quem || '').trim()].concat(notas).concat([geral, String(o.obs || '').trim()]);
    const n = o.id ? linhaDoId_(sh, o.id) : 0;
    if (n) sh.getRange(n, 1, 1, linha.length).setValues([linha]); else sh.appendRow(linha);
  } finally { lock.releaseLock(); }
  return getTestes(token);
}

function excluirTeste(id, token) {
  exigirLogin_(token);
  const sh = aba_(ABA.TESTE);
  const n = linhaDoId_(sh, id);
  if (n) sh.deleteRow(n);
  return getTestes(token);
}

/* ============================== CADASTROS (categorias, responsáveis, contas) ============================== */

function getCadastros(token) {
  exigirLogin_(token);
  garantirEstrutura_();
  const uso = {};
  lerLancamentos_().forEach(l => { if (l.categoria) uso[l.categoria] = (uso[l.categoria] || 0) + 1; });
  return {
    categorias: lerCategorias_().map(c => ({ nome: c, uso: uso[c] || 0 })),
    semCadastro: Object.keys(uso).filter(c => lerCategorias_().indexOf(c) < 0).sort(),
    responsaveis: lerResponsaveis_(),
    contas: lerContas_(),
  };
}

/** Acrescenta uma categoria à aba Categorias (em ordem alfabética). */
function adicionarCategoria(nome, token) {
  exigirLogin_(token);
  nome = String(nome || '').trim();
  if (!nome) throw new Error('Digite o nome da categoria.');
  const lista = lerCategorias_();
  nome = chaveCat_(nome, '', lerResponsaveis_());
  if (lista.some(c => c.toLowerCase() === nome.toLowerCase())) throw new Error('A categoria "' + nome + '" já existe.');
  gravarCategorias_(lista.concat([nome]));
  return getCadastros(token);
}

/** Renomeia a categoria na aba Categorias e também em todos os lançamentos e no projetado. */
function renomearCategoria(de, para, token) {
  exigirLogin_(token);
  para = String(para || '').trim();
  if (!para) throw new Error('Digite o novo nome.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const resps = lerResponsaveis_();
    para = chaveCat_(para, '', resps);
    const lista = lerCategorias_().map(c => c === de ? para : c);
    if (lista.indexOf(para) < 0) lista.push(para);
    gravarCategorias_(lista, resps);
    const a = separarCat_(de, resps), b = separarCat_(para, resps);
    trocarCategoria_(ABA.LANC, a, b, resps);
    trocarCategoria_(ABA.ORC, a, b, resps);
    const cred = SpreadsheetApp.getActive().getSheetByName(ABA.CRED);
    if (cred) { trocarValor_(ABA.CRED, 4, de, para); trocarValor_(ABA.CRED, 5, de, para); }
  } finally { lock.releaseLock(); }
  return getCadastros(token);
}

/** Tira a categoria da lista (os lançamentos antigos continuam com ela). */
function removerCategoria(nome, token) {
  exigirLogin_(token);
  gravarCategorias_(lerCategorias_().filter(c => c !== nome));
  return getCadastros(token);
}

function salvarResponsaveis(lista, token) {
  exigirLogin_(token);
  const vistos = {};
  lista = (lista || []).map(x => String(x || '').trim()).filter(x => x && !vistos[x] && (vistos[x] = true));
  gravarColuna_(ABA.RESP, lista, 'Responsável');
  return getCadastros(token);
}

/** contas: [{conta, resp, inicial, desde}] — substitui a aba Contas. Renomear conta também troca nos lançamentos. */
function salvarContas(contas, renomes, token) {
  exigirLogin_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = aba_(ABA.CONTAS);
    const linhas = (contas || []).filter(c => String(c.conta || '').trim()).map(c => [
      String(c.conta).trim(), String(c.resp || '').trim(), num_(c.inicial),
      /^\d{4}-\d{2}-\d{2}$/.test(String(c.desde || '')) ? dataDe_(c.desde) : '',
    ]);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    if (linhas.length) {
      sh.getRange(2, 1, linhas.length, 4).setValues(linhas);
      sh.getRange(2, 3, linhas.length, 1).setNumberFormat('#,##0.00');
      sh.getRange(2, 4, linhas.length, 1).setNumberFormat('dd/mm/yyyy');
    }
    Object.keys(renomes || {}).forEach(de => {
      if (renomes[de] && renomes[de] !== de) trocarValor_(ABA.LANC, CAMPOS.findIndex(c => c[0] === 'conta') + 1, de, renomes[de]);
    });
  } finally { lock.releaseLock(); }
  return getCadastros(token);
}

/** Escreve uma lista na coluna A da aba (com cabeçalho na linha 1 se "cabecalho" for um texto). */
function gravarColuna_(nome, lista, cabecalho) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome) || SpreadsheetApp.getActive().insertSheet(nome);
  const ini = cabecalho ? 2 : 1;
  const n = Math.max(sh.getLastRow(), 1);
  sh.getRange(1, 1, n, 1).clearContent();
  if (cabecalho) sh.getRange(1, 1).setValue(cabecalho).setFontWeight('bold');
  if (lista.length) sh.getRange(ini, 1, lista.length, 1).setNumberFormat('@').setValues(lista.map(x => [x]));
}

/** Troca a classificação (e o responsável) de/para nas linhas que têm exatamente aquela classificação + responsável. */
function trocarCategoria_(nome, de, para, resps) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh || sh.getLastRow() < 2) return;
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const cC = cab.indexOf('Categoria'), cR = cab.indexOf('Responsável');
  if (cC < 0) return;
  const r = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()), v = r.getValues();
  let mudou = false;
  v.forEach(x => {
    const s = separarCat_(x[cC], resps);
    const resp = s.resp || (cR >= 0 ? String(x[cR]).trim() : '');
    if (s.classif === de.classif && resp === de.resp) {
      x[cC] = para.classif; if (cR >= 0 && para.resp) x[cR] = para.resp; mudou = true;
    }
  });
  if (mudou) r.setValues(v);
}

function trocarValor_(nome, col, de, para) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh || sh.getLastRow() < 2 || col < 1) return;
  const r = sh.getRange(2, col, sh.getLastRow() - 1, 1);
  const v = r.getValues();
  let mudou = false;
  v.forEach(x => { if (String(x[0]).trim() === de) { x[0] = para; mudou = true; } });
  if (mudou) r.setValues(v);
}

/* ============================== CLASSIFICAÇÃO x RESPONSÁVEL ==============================
 * Na planilha, a coluna Categoria guarda só a classificação, que pode ser composta ("Study - Church"),
 * e o responsável fica na coluna Responsável. Dentro do código, a categoria completa é
 * "classificação - responsável" ("Study - Church - Alana"): é ela que liga lançamentos, projetado e créditos.
 */
const PREFIXOS_COMPOSTOS = ['Study', 'Bus']; // "Study Church" vira "Study - Church"

/** {classif, resp}: tira do nome a parte que é um responsável ("Samuel - Church" → Church / Samuel). */
function separarCat_(nome, resps) {
  const partes = String(nome || '').split(/\s+-\s+|\.\s+/).map(x => x.trim()).filter(Boolean);
  let resp = '';
  for (let i = partes.length - 1; i >= 0 && partes.length > 1; i--) {
    const r = resps.find(x => semAcento_(x.toLowerCase()) === semAcento_(partes[i].toLowerCase()));
    if (r) { resp = r; partes.splice(i, 1); break; }
  }
  return { classif: partes.join(' - '), resp };
}

/** Categoria completa: "Study - Church" + "Alana" → "Study - Church - Alana". */
function juntarCat_(classif, resp) {
  classif = String(classif || '').trim(); resp = String(resp || '').trim();
  return !classif ? '' : resp ? classif + ' - ' + resp : classif;
}

/** Nome antigo ("Samuel - Church", "Study Church - Alana") → classificação nova, já com os níveis separados por " - ". */
function classifNova_(classif) {
  let c = String(classif || '').trim();
  PREFIXOS_COMPOSTOS.forEach(p => { if (new RegExp('^' + p + ' (?!- )', 'i').test(c)) c = p + ' - ' + c.slice(p.length + 1).trim(); });
  return c;
}

/** Normaliza qualquer nome (antigo ou novo) para a categoria completa. */
function chaveCat_(nome, respPadrao, resps) {
  const s = separarCat_(nome, resps);
  return juntarCat_(classifNova_(s.classif), s.resp || respPadrao || '');
}

/** Uma vez só: separa a classificação do responsável em Lançamentos, Orçamento, Categorias e Créditos. */
function separarCategorias_(forcar) {
  const cfg = lerConfig_();
  if (!forcar && /^sim/i.test(String(cfg['Categorias separadas'] || ''))) return 'já feito';
  const ss = SpreadsheetApp.getActive();
  const resps = lerResponsaveis_();
  let n = 0;
  // Lançamentos: Categoria → só a classificação; Responsável vazio → o da categoria
  const lanc = ss.getSheetByName(ABA.LANC);
  if (lanc && lanc.getLastRow() > 1) {
    const cab = lanc.getRange(1, 1, 1, lanc.getLastColumn()).getValues()[0].map(String);
    const cC = cab.indexOf('Categoria') + 1, cR = cab.indexOf('Responsável') + 1;
    const rc = lanc.getRange(2, cC, lanc.getLastRow() - 1, 1), rr = lanc.getRange(2, cR, lanc.getLastRow() - 1, 1);
    const vc = rc.getValues(), vr = rr.getValues();
    vc.forEach((x, i) => {
      const s = separarCat_(x[0], resps);
      const novo = classifNova_(s.classif);
      if (novo !== String(x[0]).trim()) { x[0] = novo; n++; }
      if (s.resp && !String(vr[i][0]).trim()) vr[i][0] = s.resp;
    });
    rc.setValues(vc); rr.setValues(vr);
  }
  // Orçamento: coluna B só a classificação, coluna E o responsável
  const orc = ss.getSheetByName(ABA.ORC);
  if (orc && orc.getLastRow() > 1) {
    if (orc.getLastColumn() < 5 || String(orc.getRange(1, 5).getValue()) !== 'Responsável') orc.getRange(1, 5).setValue('Responsável').setFontWeight('bold').setBackground('#e6f4ea');
    const r = orc.getRange(2, 2, orc.getLastRow() - 1, 4), v = r.getValues();
    v.forEach(x => { const s = separarCat_(x[0], resps); x[0] = classifNova_(s.classif); if (!String(x[3] || '').trim()) x[3] = s.resp; });
    r.setValues(v);
  }
  // Créditos: De / Para ficam com a categoria completa nova
  const cred = ss.getSheetByName(ABA.CRED);
  if (cred && cred.getLastRow() > 1) {
    const r = cred.getRange(2, 4, cred.getLastRow() - 1, 2), v = r.getValues();
    v.forEach(x => [0, 1].forEach(j => { if (String(x[j]).trim() && x[j] !== GERAL) x[j] = chaveCat_(x[j], '', resps); }));
    r.setValues(v);
  }
  // Categorias: duas colunas, Classificação e Responsável
  gravarCategorias_(lerCategoriasCru_().map(c => chaveCat_(c, '', resps)), resps);
  const conf = ss.getSheetByName(ABA.CONFIG);
  const linhasConf = conf.getDataRange().getValues();
  const i = linhasConf.findIndex(r => String(r[0]).trim() === 'Categorias separadas');
  if (i >= 0) conf.getRange(i + 1, 2).setValue('sim');
  else conf.appendRow(['Categorias separadas', 'sim', 'A coluna Categoria guarda só a classificação; o responsável fica na coluna Responsável.']);
  return n + ' categorias de lançamentos ajustadas';
}

/** Grava a aba Categorias com as colunas Classificação e Responsável (lista = categorias completas). */
function gravarCategorias_(lista, resps) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(ABA.CAT) || ss.insertSheet(ABA.CAT);
  resps = resps || lerResponsaveis_();
  const vistos = {};
  const linhas = lista.filter(c => c && !vistos[c] && (vistos[c] = true)).map(c => { const s = separarCat_(c, resps); return [s.classif, s.resp]; })
    .sort((a, b) => a[1].localeCompare(b[1]) || a[0].localeCompare(b[0]));
  sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 2).clearContent();
  sh.getRange(1, 1, 1, 2).setValues([['Classificação', 'Responsável']]).setFontWeight('bold').setBackground('#e6f4ea');
  if (linhas.length) sh.getRange(2, 1, linhas.length, 2).setNumberFormat('@').setValues(linhas);
  sh.setFrozenRows(1); sh.setFrozenColumns(1);
}

/** Nomes como estão na aba Categorias (formato antigo de uma coluna ou novo de duas). */
function lerCategoriasCru_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.CAT);
  if (!sh || sh.getLastRow() < 1) return [];
  const fora = ['total', 'total despesas', 'saldo final', 'categoria', 'classificação', 'classificacao'];
  const v = sh.getRange(1, 1, sh.getLastRow(), Math.max(1, Math.min(sh.getLastColumn(), 2))).getValues();
  return v.filter(r => fora.indexOf(String(r[0]).trim().toLowerCase()) < 0)
    .map(r => juntarCat_(String(r[0]).trim(), String(r[1] || '').trim())).filter(Boolean);
}

/* ============================== API PARA O SITE ============================== */

const API_SITE = {
  login, getInicio, listar, salvarLancamento, excluirLancamento, getMes, salvarOrcamento, copiarOrcamento,
  getSaldos, getDoces, getConferencia, marcarConferencia,
  getCadastros, adicionarCategoria, renomearCategoria, removerCategoria, salvarResponsaveis, salvarContas,
  getCreditos, transferirCredito, excluirMovCredito, getAno, planejarAnoPelaMedia,
  getReceitaDespesa, marcarLancConferido, getEntradaSaida, getAReceber,
  getPrecos, salvarPreco, excluirPreco, salvarPromocoes, getTestes, salvarTeste, excluirTeste,
  getDividas, salvarDivida, excluirDivida,
};

function doPost(e) {
  let saida;
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = API_SITE[req.fn];
    if (typeof fn !== 'function') throw new Error('Função não permitida: ' + req.fn);
    const dados = fn.apply(null, req.args || []);
    saida = { ok: true, dados: dados === undefined ? null : dados };
  } catch (err) {
    saida = { ok: false, erro: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('API da Contabilidade Pessoal funcionando. Use o site para acessar.');
}

/* ============================== LEITURA ============================== */

function garantirEstrutura_() {
  const ss = SpreadsheetApp.getActive();
  if ([ABA.LANC, ABA.CONTAS, ABA.ORC, ABA.CONF, ABA.CONFIG, ABA.CRED, ABA.PRECOS, ABA.PROMO, ABA.TESTE, ABA.DIV].some(n => !ss.getSheetByName(n))) configurarPlanilha();
  if (!/^sim/i.test(String(lerConfig_()['Categorias separadas'] || ''))) separarCategorias_();
}

function aba_(nome) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh) throw new Error('Aba "' + nome + '" não encontrada. Rode 💰 Contabilidade > Configurar planilha.');
  return sh;
}

function linhas_(nome) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nome);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), 1)).getValues();
}

function lerLancamentos_() {
  const sh = aba_(ABA.LANC);
  if (sh.getLastRow() < 2) return [];
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  const idx = CAMPOS.map(c => cab.indexOf(c[1]));
  const iConf = cab.indexOf('Conferido');
  const resps = lerResponsaveis_();
  return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues().map(r => {
    const l = {};
    CAMPOS.forEach((c, i) => { l[c[0]] = idx[i] >= 0 ? r[idx[i]] : ''; });
    l.id = String(l.id || '');
    l.carimbo = l.carimbo instanceof Date ? l.carimbo.getTime() : 0;
    l.data = l.data instanceof Date ? Utilities.formatDate(l.data, tz, 'yyyy-MM-dd') : dataTexto_(l.data);
    l.entrada = num_(l.entrada); l.saida = num_(l.saida); l.invest = num_(l.invest);
    ['conta', 'extrato', 'resp', 'categoria', 'descricao', 'obs', 'origem'].forEach(k => { l[k] = String(l[k] || '').trim(); });
    l.classif = l.categoria; // na planilha: só a classificação
    l.categoria = l.classif ? (separarCat_(l.classif, resps).resp ? l.classif : juntarCat_(l.classif, l.resp)) : '';
    l.conferido = iConf >= 0 && /^(ok|sim|x|✔|true)$/i.test(String(r[iConf]).trim());
    return l;
  }).filter(l => l.id && l.data);
}

function publico_(l) {
  return { id: l.id, data: l.data, conta: l.conta, extrato: l.extrato, entrada: l.entrada, saida: l.saida, invest: l.invest,
    resp: l.resp, categoria: l.categoria, classif: l.classif, descricao: l.descricao, obs: l.obs, conferido: !!l.conferido };
}

function lerCategorias_() {
  const vistos = {};
  return lerCategoriasCru_().filter(c => !vistos[c] && (vistos[c] = true));
}

function lerResponsaveis_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(ABA.RESP);
  if (!sh) return [];
  return sh.getDataRange().getValues().map(r => String(r[0]).trim()).filter(x => x && x !== 'Responsável');
}

function lerContas_() {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return linhas_(ABA.CONTAS).filter(r => String(r[0]).trim()).map(r => ({
    conta: String(r[0]).trim(), resp: String(r[1] || '').trim(), inicial: num_(r[2]),
    desde: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'yyyy-MM-dd') : dataTexto_(r[3]),
  }));
}

function lerOrcamento_() {
  const resps = lerResponsaveis_();
  return linhas_(ABA.ORC).map(r => {
    const classif = String(r[1] || '').trim(), resp = String(r[4] || '').trim();
    return { mes: mesStr_(r[0]), categoria: resp && !separarCat_(classif, resps).resp ? juntarCat_(classif, resp) : classif, tipo: String(r[2] || '').trim(), projetado: num_(r[3]) };
  })
    .filter(o => o.mes && o.categoria);
}

function lerConfig_() {
  const m = {};
  CONFIG_PADRAO.forEach(r => { m[r[0]] = r[1]; });
  linhas_(ABA.CONFIG).forEach(r => { if (String(r[0]).trim()) m[String(r[0]).trim()] = String(r[1]); });
  return m;
}

function mesesComDados_(lanc) {
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const m = {};
  m[Utilities.formatDate(new Date(), tz, 'yyyy-MM')] = true;
  lanc.forEach(l => { m[l.data.slice(0, 7)] = true; });
  return Object.keys(m).sort().reverse();
}

function mesesComOrcamento_(exceto) {
  const m = {};
  lerOrcamento_().forEach(o => { if (o.mes !== exceto) m[o.mes] = true; });
  return Object.keys(m).sort().reverse();
}

/* ============================== ESCRITA ============================== */

function linhaDoId_(sh, id) {
  if (sh.getLastRow() < 2) return 0;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(id));
  return i < 0 ? 0 : i + 2;
}

function apagarLinhas_(sh, teste) {
  if (sh.getLastRow() < 2) return;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (teste(v[i])) sh.deleteRow(i + 2);
}

/** Lançamentos em ordem de data (mais novo em cima), como nas abas antigas. */
function ordenarLancamentos_() {
  const sh = aba_(ABA.LANC);
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).sort([{ column: 3, ascending: false }, { column: 2, ascending: false }]);
}

/* ============================== UTILIDADES ============================== */

/** Aceita número, "1.234,56", "250.00", "R$ 12,90". */
function num_(v) {
  if (typeof v === 'number') return isNaN(v) ? 0 : Math.round(v * 100) / 100;
  let s = String(v == null ? '' : v).replace(/R\$|\s/g, '');
  if (!s) return 0;
  if (s.indexOf(',') >= 0) s = s.replace(/\./g, '').replace(',', '.');
  const n = Number(s);
  return isNaN(n) ? 0 : Math.round(n * 100) / 100;
}

function soma_(ls, k) { return r2_(ls.reduce((s, l) => s + l[k], 0)); }

function r2_(n) { return Math.round((Number(n) || 0) * 100) / 100; }

function dataDe_(s) { const p = String(s).split('-').map(Number); return new Date(p[0], p[1] - 1, p[2], 12); }

function dataTexto_(v) {
  const s = String(v || '').trim();
  const br = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (br) return br[3] + '-' + br[2].padStart(2, '0') + '-' + br[1].padStart(2, '0');
  return /^\d{4}-\d{2}-\d{2}/.test(s) ? s.slice(0, 10) : '';
}

function mesStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM');
  const s = String(v || '').trim();
  const br = s.match(/^(\d{1,2})\/(\d{4})$/);
  if (br) return br[2] + '-' + br[1].padStart(2, '0');
  return /^\d{4}-\d{2}/.test(s) ? s.slice(0, 7) : '';
}

function letraParaIndice_(l) { return l.toUpperCase().split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1; }

function lista_(txt) { return String(txt || '').split(/[;\n]/).map(s => s.trim()).filter(Boolean); }

function semAcento_(s) { return String(s).normalize('NFD').replace(/[̀-ͯ]/g, ''); }

function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}
