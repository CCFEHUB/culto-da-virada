/**
 * Culto da Virada "Do Alto" — API de inscrições + pagamento InfinitePay (Google Apps Script)
 * 1. Cole este arquivo em Extensões > Apps Script da planilha.
 * 2. Preencha o bloco CONFIGURAÇÃO abaixo.
 * 3. Rode a função setup() uma vez (cria as abas, apaga as antigas e aplica o estilo).
 * 4. Implantar > Nova implantação > App da Web. Executar como: Eu. Acesso: Qualquer pessoa.
 * 5. Cole a URL gerada na constante API_URL do index.html.
 * Dez/2026: com a planilha já em uso, NÃO rode setup() de novo. abrirSobremesas() e ajustarCeia() já foram rodadas;
 *    para mudar cotas depois, edite a aba Carnes direto.
 *    Ao mudar este código depois: Implantar > Gerenciar implantações > Editar > Nova versão (a URL continua a mesma).
 */

// ===================== CONFIGURAÇÃO =====================
const AVISO = {
  telefone: '5561984589268',      // WhatsApp da Letícia (55 + DDD + número)
  apikey: ''                       // chave do CallMeBot. Vazio = sem aviso.
};

const LIMITE_PESSOAS = 150;          // capacidade: conta só "pessoas para a carne" (acima de 8 + de 4 a 8)

const PAGAMENTO = {                // VALORES DE TESTE: troque quando a liderança definir
  ativo: true,
  valor: 30,                       // INTEIRA por pessoa acima de 8 anos, em reais. De 4 a 8 paga meia. Até 4 não paga.
  // InfinitePay (checkout integrado). Com handle preenchido, a pessoa paga por Pix ou cartão.
  infinitepay_handle: 'marcos-vini-soares',   // InfiniteTag SEM o $
  site_url: 'https://ccfehub.github.io/culto-da-virada/',   // endereço do site publicado
  // Usado só se infinitepay_handle estiver vazio (Pix manual):
  chave: 'pix-de-teste@igreja.com',
  favorecido: 'Igreja (teste)',
  comprovante: '5561984589268'
};

// Identidade visual das abas: mesma paleta do site (vinho, dourado e bege)
const TEMA = {
  fonte: 'Montserrat',   // mais próxima das fontes do site disponível no Google Sheets
  cab: '#4D0011',        // vinho profundo: fundo do cabeçalho
  cabTexto: '#E9C46A',   // dourado brilho: texto do cabeçalho
  faixa1: '#FFFDF3',     // bege quase branco
  faixa2: '#F8F1D6',     // bege claro
  rotulo: '#F8F1D6',     // rótulos do Painel
  rotuloTexto: '#4D0011',
  borda: '#DBBE9B',      // bege areia
  aba: '#7B1830',        // cor das abas (vinho)
  ok: '#E9C46A',         // dourado: pago / vagas ok
  alerta: '#F3DC94',     // dourado claro: atenção
  perigo: '#D9A19B',     // rosé: pendente / esgotado
  neutro: '#DBBE9B'
};
// ========================================================

const ABA_CARNES = 'Carnes', ABA_INSC = 'Inscrições', ABA_PAINEL = 'Painel', ABA_PESSOAS = 'Pessoas';
const COLS = ['id', 'data_hora', 'responsavel', 'whatsapp', 'adultos', 'criancas_4a8', 'criancas_ate4', 'pessoas_carne',
              'carne', 'carne2', 'valor', 'pagamento', 'link_pagamento', 'transacao', 'nomes_adultos', 'nomes_4a8', 'nomes_ate4'];
const C = { id: 0, nome: 2, whats: 3, adultos: 4, c48: 5, c04: 6, pc: 7, carne: 8, carne2: 9, valor: 10, status: 11, link: 12, trans: 13,
            nomesA: 14, nomesB: 15, nomesC: 16 };

// Itens da ceia (aba Carnes). O grupo decide quem pode escolher a carne:
//   'livre'  -> qualquer família (ex.: lombo)
//   'ave', 'grande' -> famílias de 4 pessoas ou mais
//   'pequena' -> regra antiga (até 3 pessoas / complemento da ave); esgotadas e fechadas
// O que cada família leva ("pessoas" = acima de 4 anos):
//   até 3 pessoas -> 1 carne 'livre'                ou 1 travessa de sobremesa
//   4 a 5         -> 1 carne 'livre'/'ave'/'grande' ou 2 travessas de sobremesa
//   6 ou mais     -> 1 carne 'livre'/'ave'/'grande' + 1 travessa, ou 2 travessas de sobremesa
// Sobremesa: um item só (a família escolhe qual: pudim, pavê, mousse...), sempre em travessa.
// Cada travessa gasta 1 vaga da cota. Cota alta de propósito para não travar inscrições.
const SOBREMESA = 'Sobremesa (travessa)';
const SOBREMESAS_PADRAO = [
  [SOBREMESA, 80, 'SIM', 'sobremesa']
];
const CARNE_POR_FAIXA = { ate3: ['livre'], '4a5': ['livre', 'ave', 'grande'], '6mais': ['livre', 'ave', 'grande'] };
const CARNES_PADRAO = [
  ['Ave natalina (peru ou chester)', 6, 'SIM', 'ave'],
  ['Costelinha 3 kg', 5, 'SIM', 'pequena'],
  ['Pernil', 3, 'SIM', 'grande'],
  ['Tender 2 kg', 5, 'SIM', 'pequena'],
  ['Lagarto recheado 2 kg', 4, 'SIM', 'pequena'],
  ['Lombo 2 kg', 3, 'SIM', 'livre']
].concat(SOBREMESAS_PADRAO);

/** Texto do que a família leva: "2× Sobremesa (travessa)" ou "Pernil + Sobremesa (travessa)". */
function levaTxt_(c1, c2) { return !c2 ? c1 : c1 === c2 ? '2× ' + c1 : c1 + ' + ' + c2; }
const TIPO_PESSOA = { a: 'adulto', b: '4 a 8', c: 'até 4' };

/** Faixa da família pelo número de pessoas para a carne. */
function faixa_(pc) { return pc <= 3 ? 'ate3' : pc <= 5 ? '4a5' : '6mais'; }

// ---------- estilo ----------

/** Estilo padrão de uma aba de dados: cabeçalho verde, linhas zebradas, filtro, larguras e linhas ajustadas. */
function estilizarAba_(sh, nCols, larguras) {
  const maxL = sh.getMaxRows();
  sh.getBandings().forEach(b => b.remove());
  if (sh.getFilter()) sh.getFilter().remove();

  const corpo = sh.getRange(1, 1, maxL, nCols);
  corpo.setFontFamily(TEMA.fonte).setFontSize(10).setFontColor('#2E000A').setVerticalAlignment('middle');

  const band = corpo.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
  band.setHeaderRowColor(TEMA.cab).setFirstRowColor(TEMA.faixa1).setSecondRowColor(TEMA.faixa2);

  sh.getRange(1, 1, 1, nCols)
    .setFontColor(TEMA.cabTexto).setFontWeight('bold').setFontSize(10)
    .setHorizontalAlignment('center').setWrap(true);
  sh.setRowHeight(1, 34);
  sh.setFrozenRows(1);
  sh.setTabColor(TEMA.aba);

  const ult = Math.max(2, sh.getLastRow());
  sh.getRange(1, 1, ult, nCols).setBorder(true, true, true, true, true, true, TEMA.borda, SpreadsheetApp.BorderStyle.SOLID);

  sh.getRange(1, 1, maxL, nCols).createFilter();
  (larguras || []).forEach((w, k) => { if (w) sh.setColumnWidth(k + 1, w); });
}

/** Apaga as abas antigas criadas por migrações anteriores, ex.: "Inscrições (antigo 05-11 1530)". */
function removerAbasAntigas() {
  const ss = SpreadsheetApp.getActive();
  ss.getSheets().filter(s => /\(antigo/i.test(s.getName())).forEach(s => ss.deleteSheet(s));
}

/**
 * Rode depois de colar este código. Pode rodar de novo sem perder inscrições atuais:
 * - Abas antigas "(antigo …)" de migrações anteriores são APAGADAS.
 * - Carnes: cria a coluna "grupo" e acrescenta as carnes novas que faltarem (não muda cotas já editadas).
 * - Inscrições: se a aba existir com colunas antigas e tiver dados, ela é renomeada para "(antigo …)" e uma nova é criada
 *   (a aba antiga será apagada na próxima vez que rodar setup() ou removerAbasAntigas()).
 * - Todas as abas recebem o mesmo estilo; o Painel é refeito.
 */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const carimbo = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd-MM HHmm');

  removerAbasAntigas();

  // --- Carnes ---
  const c = ss.getSheetByName(ABA_CARNES) || ss.insertSheet(ABA_CARNES);
  const cab = c.getLastRow() ? c.getRange(1, 1, 1, Math.max(4, c.getLastColumn())).getValues()[0].map(x => String(x).trim()) : [];
  if (cab[3] !== 'grupo') {                       // vazia ou formato antigo (sem grupo): recria com as carnes novas
    c.clear();
    c.getRange(1, 1, 1, 4).setValues([['tipo', 'cota', 'ativo', 'grupo']]);
    c.getRange(2, 1, CARNES_PADRAO.length, 4).setValues(CARNES_PADRAO);
  } else {                                        // já no formato novo: só acrescenta as que faltam
    const existentes = c.getRange(2, 1, Math.max(1, c.getLastRow() - 1), 1).getValues().map(r => String(r[0]).trim());
    const faltam = CARNES_PADRAO.filter(r => existentes.indexOf(r[0]) < 0);
    if (faltam.length) c.getRange(c.getLastRow() + 1, 1, faltam.length, 4).setValues(faltam);
  }
  c.getRange('C2:C').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['SIM', 'NÃO']).build());
  c.getRange('D2:D').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['ave', 'grande', 'pequena', 'livre', 'sobremesa']).build());
  estilizarAba_(c, 4, [260, 70, 70, 90]);
  c.getRange('B2:C').setHorizontalAlignment('center');
  c.getRange('D2:D').setHorizontalAlignment('center');

  // --- Inscrições (nunca apaga dados atuais) ---
  let i = ss.getSheetByName(ABA_INSC);
  let migrou = false;
  if (i && i.getLastRow() > 0) {
    const atual = i.getRange(1, 1, 1, i.getLastColumn()).getValues()[0].map(x => String(x).trim()).filter(String);
    if (atual.join('|') !== COLS.join('|')) {
      if (i.getLastRow() > 1) { i.setName(`${ABA_INSC} (antigo ${carimbo})`); i = null; migrou = true; }
      else i.clear();
    }
  }
  if (!i) i = ss.insertSheet(ABA_INSC);
  i.getRange(1, 1, 1, COLS.length).setValues([COLS]);
  i.getRange('D:D').setNumberFormat('@');
  i.getRange('B2:B').setNumberFormat('dd/MM/yyyy HH:mm');
  i.getRange('K2:K').setNumberFormat('"R$" #,##0.00');
  i.getRange('L2:L').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['pendente', 'pago', 'isento']).build());
  estilizarAba_(i, COLS.length, [80, 125, 180, 120, 70, 90, 90, 100, 220, 220, 80, 90, 220, 140, 260, 220, 220]);
  i.getRange('E2:H').setHorizontalAlignment('center');
  i.getRange('K2:L').setHorizontalAlignment('center');
  i.getRange('M2:M').setWrap(false);
  // destaque do status de pagamento
  const rngL = i.getRange('L2:L');
  i.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('pago').setBackground(TEMA.ok).setFontColor('#4D0011').setBold(true).setRanges([rngL]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('pendente').setBackground(TEMA.perigo).setFontColor('#4D0011').setRanges([rngL]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('isento').setBackground(TEMA.neutro).setFontColor('#4D0011').setRanges([rngL]).build()
  ]);

  // --- Pessoas ---
  let pe = ss.getSheetByName(ABA_PESSOAS);
  if (pe && migrou && pe.getLastRow() > 1) { pe.setName(`${ABA_PESSOAS} (antigo ${carimbo})`); pe = null; }
  if (!pe) pe = ss.insertSheet(ABA_PESSOAS);
  if (pe.getLastRow() === 0) {
    pe.getRange(1, 1, 1, 6).setValues([['familia', 'nome', 'tipo', 'responsavel', 'whatsapp', 'carne']]);
    pe.getRange('E:E').setNumberFormat('@');
  }
  estilizarAba_(pe, 6, [80, 200, 80, 200, 120, 300]);
  pe.getRange('C2:C').setHorizontalAlignment('center');

  // --- Painel ---
  const I = `'${ABA_INSC}'`;
  const p = ss.getSheetByName(ABA_PAINEL) || ss.insertSheet(ABA_PAINEL);
  p.clear();
  p.getBandings().forEach(b => b.remove());
  p.getRange('A1:B10').setValues([
    ['Famílias', `=COUNTA(${I}!A2:A)`],
    ['Adultos e acima de 8 anos', `=SUM(${I}!E2:E)`],
    ['Crianças de 4 a 8 anos', `=SUM(${I}!F2:F)`],
    ['Crianças até 4 anos', `=SUM(${I}!G2:G)`],
    ['Pessoas para a carne', `=SUM(${I}!H2:H)`],
    ['Total de pessoas', `=SUM(${I}!E2:G)`],
    ['Lugares restantes', `=${LIMITE_PESSOAS}-B5`],
    ['Pagos', `=COUNTIF(${I}!L2:L,"pago")`],
    ['Pendentes', `=COUNTIF(${I}!L2:L,"pendente")`],
    ['Arrecadado', `=SUMIF(${I}!L2:L,"pago",${I}!K2:K)`]
  ]);
  p.getRange('B10').setNumberFormat('"R$" #,##0.00');
  p.getRange('A12:D12').setValues([['Item da ceia', 'Cota', 'Inscritos', 'Restantes']]);
  for (let r = 0; r < 20; r++) {
    const row = 13 + r, src = 2 + r;
    p.getRange(row, 1, 1, 4).setFormulas([[
      `=IF('${ABA_CARNES}'!A${src}="","",'${ABA_CARNES}'!A${src})`,
      `=IF(A${row}="","",'${ABA_CARNES}'!B${src})`,
      `=IF(A${row}="","",COUNTIF(${I}!I2:I,A${row})+COUNTIF(${I}!J2:J,A${row}))`,
      `=IF(A${row}="","",B${row}-C${row})`
    ]]);
  }
  const rng = p.getRange('D13:D32');
  p.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(D13<>"",D13<=0)').setBackground(TEMA.perigo).setFontColor('#4D0011').setBold(true).setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(D13<>"",D13<=2)').setBackground(TEMA.alerta).setFontColor('#4D0011').setRanges([rng]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=D13<>""').setBackground(TEMA.faixa2).setFontColor('#4D0011').setRanges([rng]).build()
  ]);
  p.getRange('A1:D32').setFontFamily(TEMA.fonte).setFontSize(10).setFontColor('#2E000A').setVerticalAlignment('middle');
  p.getRange('A1:A10').setFontWeight('bold').setBackground(TEMA.rotulo).setFontColor(TEMA.rotuloTexto);
  p.getRange('B1:B10').setHorizontalAlignment('center').setFontWeight('bold').setFontSize(12).setBackground(TEMA.faixa1);
  p.getRange('A1:B10').setBorder(true, true, true, true, true, true, TEMA.borda, SpreadsheetApp.BorderStyle.SOLID);
  p.getRange('A12:D12').setBackground(TEMA.cab).setFontColor(TEMA.cabTexto).setFontWeight('bold').setHorizontalAlignment('center');
  p.setRowHeight(12, 34);
  p.getRange('A12:D32').setBorder(true, true, true, true, true, true, TEMA.borda, SpreadsheetApp.BorderStyle.SOLID);
  p.getRange('B13:D32').setHorizontalAlignment('center');
  p.getRange('A7:B7').setBackground(TEMA.cab).setFontColor(TEMA.cabTexto);   // destaque: lugares restantes
  p.getRange('A10:B10').setBackground(TEMA.cab).setFontColor(TEMA.cabTexto); // destaque: arrecadado
  p.setTabColor(TEMA.aba);
  p.setColumnWidth(1, 260); p.setColumnWidth(2, 90); p.setColumnWidth(3, 90); p.setColumnWidth(4, 90);
  p.setHiddenGridlines(true);
}

/**
 * Rode UMA vez com a planilha já em uso (não mexe em inscrições, cotas nem no Painel):
 * - acrescenta as sobremesas que faltarem na aba Carnes;
 * - fecha as carnes para novas inscrições (ativo = NÃO). Quem já escolheu carne continua com ela.
 * Para reabrir alguma carne depois, troque o "ativo" dela para SIM na aba Carnes.
 */
function abrirSobremesas() {
  const c = SpreadsheetApp.getActive().getSheetByName(ABA_CARNES);
  const v = c.getRange(2, 1, Math.max(1, c.getLastRow() - 1), 4).getValues();
  const existentes = v.map(r => String(r[0]).trim());
  v.forEach((r, k) => {
    const g = String(r[3]).trim().toLowerCase();
    if (r[0] && g !== 'sobremesa') c.getRange(k + 2, 3).setValue('NÃO');
  });
  const faltam = SOBREMESAS_PADRAO.filter(r => existentes.indexOf(r[0]) < 0);
  if (faltam.length) c.getRange(c.getLastRow() + 1, 1, faltam.length, 4).setValues(faltam);
  c.getRange('D2:D').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['ave', 'grande', 'pequena', 'sobremesa']).build());
  SpreadsheetApp.getActive().getSheetByName(ABA_PAINEL)?.getRange('A12').setValue('Item da ceia');
}

/**
 * Ajuste de dez/2026. Rode UMA vez (não mexe em inscrições nem no Painel):
 * - Ave natalina: cota 8 (+2 chesters) e reabre;  Pernil: reabre (a vaga que sobrou);
 * - acrescenta Lombo 2 kg (cota 3, qualquer família);  Sobremesa: cota 80.
 * As carnes pequenas continuam fechadas.
 */
function ajustarCeia() {
  const c = SpreadsheetApp.getActive().getSheetByName(ABA_CARNES);
  c.getRange('D2:D').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['ave', 'grande', 'pequena', 'livre', 'sobremesa']).build());
  const v = c.getRange(2, 1, Math.max(1, c.getLastRow() - 1), 4).getValues();
  const linha = t => v.findIndex(r => String(r[0]).trim() === t) + 2;   // 1 = não achou
  const ave = linha('Ave natalina (peru ou chester)'), pernil = linha('Pernil'), doce = linha(SOBREMESA);
  if (ave > 1) c.getRange(ave, 2, 1, 2).setValues([[8, 'SIM']]);
  if (pernil > 1) c.getRange(pernil, 3).setValue('SIM');
  if (doce > 1) c.getRange(doce, 2).setValue(80);
  else c.getRange(c.getLastRow() + 1, 1, 1, 4).setValues(SOBREMESAS_PADRAO);
  if (linha('Lombo 2 kg') < 2) c.getRange(c.getLastRow() + 1, 1, 1, 4).setValues([['Lombo 2 kg', 3, 'SIM', 'livre']]);
}

/** Rode depois de mudar LIMITE_PESSOAS: atualiza "Lugares restantes" no Painel (não mexe em mais nada). */
function ajustarLimite() {
  SpreadsheetApp.getActive().getSheetByName(ABA_PAINEL).getRange('B7').setFormula(`=${LIMITE_PESSOAS}-B5`);
}

// ---------- utilidades ----------
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const aba_ = () => SpreadsheetApp.getActive().getSheetByName(ABA_INSC);
const usaCheckout_ = () => PAGAMENTO.ativo && !!PAGAMENTO.infinitepay_handle;

/** Carnes ativas com grupo e vagas. A carne2 (famílias de 6+) também consome cota. */
function carnesDisponiveis_(linhasInsc, todas) {
  const ss = SpreadsheetApp.getActive();
  const c = ss.getSheetByName(ABA_CARNES).getDataRange().getValues().slice(1);
  const ins = linhasInsc || ss.getSheetByName(ABA_INSC).getDataRange().getValues().slice(1);
  const usadas = {};
  ins.forEach(r => [r[C.carne], r[C.carne2]].forEach(t => { t = String(t || '').trim(); if (t) usadas[t] = (usadas[t] || 0) + 1; }));
  return c.filter(r => String(r[0]).trim() && (todas || String(r[2]).trim().toUpperCase() === 'SIM'))
          .map(r => {
            const tipo = String(r[0]).trim();
            return { tipo: tipo, grupo: String(r[3] || '').trim().toLowerCase(), cota: Number(r[1]) || 0,
                     ativo: String(r[2]).trim().toUpperCase() === 'SIM',
                     restantes: Math.max(0, (Number(r[1]) || 0) - (usadas[tipo] || 0)) };
          });
}

/** Lugares = LIMITE − pessoas para a carne (acima de 8 + de 4 a 8). Até 4 anos não conta. */
function lugaresRestantes_(linhasInsc) {
  const v = linhasInsc || aba_().getDataRange().getValues().slice(1);
  const usados = v.reduce((t, r) => t + (Number(r[C.pc]) || 0), 0);
  return Math.max(0, LIMITE_PESSOAS - usados);
}

/** Valor: inteira por pessoa acima de 8, meia de 4 a 8, zero até 4. */
function valor_(adultos, c48) {
  if (!PAGAMENTO.ativo) return 0;
  return Math.round((PAGAMENTO.valor * adultos + PAGAMENTO.valor / 2 * c48) * 100) / 100;
}

/**
 * Confere a escolha de carnes para o tamanho da família.
 * Devolve { ok:true, carne, carne2 } ou { ok:false, erro:'carne_invalida' | 'esgotado', ... }.
 */
function validarCarnes_(pc, carne, carne2, carnes) {
  const acha = t => carnes.find(c => c.tipo === t);
  const doce = carnes.find(c => c.grupo === 'sobremesa');
  const f = faixa_(pc);
  const a = acha(carne);
  let b = null, valido = false;
  if (a && a.grupo === 'sobremesa') {                  // só sobremesa: 1 travessa até 3 pessoas, 2 a partir de 4
    valido = true;
    b = f === 'ate3' ? null : a;
  } else if (a && CARNE_POR_FAIXA[f].indexOf(a.grupo) >= 0) {   // carne; 6+ leva também 1 travessa
    valido = f !== '6mais' || !!doce;
    b = f === '6mais' ? doce : null;
  }
  if (!valido) return { ok: false, erro: 'carne_invalida', faixa: f, carnes: carnes };
  const precisa = {};
  [a, b].filter(Boolean).forEach(x => { precisa[x.tipo] = (precisa[x.tipo] || 0) + 1; });
  const esg = [a, b].filter(Boolean).find(x => x.restantes < precisa[x.tipo]);
  if (esg) return { ok: false, erro: 'esgotado', qual: esg.tipo, carnes: carnes };
  return { ok: true, carne: a.tipo, carne2: b ? b.tipo : '' };
}

function acharLinha_(id) {
  const v = aba_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][C.id]) === String(id)) return { n: i + 1, r: v[i] };
  return null;
}

function resposta_(r) {
  return { ok: true, id: r[C.id], nome: r[C.nome], adultos: Number(r[C.adultos]) || 0, criancas_4a8: Number(r[C.c48]) || 0,
           criancas_ate4: Number(r[C.c04]) || 0, pessoas_carne: Number(r[C.pc]) || 0, carne: r[C.carne], carne2: r[C.carne2] || '',
           valor: r[C.valor], nomes: [r[C.nomesA], r[C.nomesB], r[C.nomesC]].filter(String).join(', '),
           pago: r[C.status] === 'pago', link: r[C.status] === 'pendente' ? r[C.link] : '' };
}

// ---------- GET: carnes e regras de pagamento ----------
function doGet() {
  const pg = { ativo: PAGAMENTO.ativo, valor: PAGAMENTO.valor, checkout: usaCheckout_() };
  if (!usaCheckout_()) Object.assign(pg, { chave: PAGAMENTO.chave, favorecido: PAGAMENTO.favorecido, comprovante: PAGAMENTO.comprovante });
  const familias = Math.max(0, aba_().getLastRow() - 1);
  return json_({ carnes: carnesDisponiveis_(), pagamento: pg, familias: familias, limite: LIMITE_PESSOAS, lugares: lugaresRestantes_() });
}

// ---------- POST: inscrição, confirmação de pagamento e webhook ----------
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, erro: 'dados' }); }

  if (d.invoice_slug && d.order_nsu) {             // webhook da InfinitePay
    confirmar_({ order_nsu: d.order_nsu, transaction_nsu: d.transaction_nsu, slug: d.invoice_slug });
    return json_({ ok: true });
  }
  if (d.acao === 'confirmar') return json_(confirmar_(d));   // retorno do checkout no site
  if (String(d.acao || '').indexOf('equipe') === 0) return json_(equipe_(d));   // página da equipe
  return json_(inscrever_(d));
}

function inscrever_(d) {
  const nome = String(d.responsavel || '').trim().slice(0, 80);
  const whats = String(d.whatsapp || '').replace(/\D/g, '');
  const inteiro = v => { const n = Number(v === undefined || v === '' ? 0 : v); return Number.isInteger(n) ? n : NaN; };
  const adultos = inteiro(d.adultos), c48 = inteiro(d.criancas_4a8), c04 = inteiro(d.criancas_ate4);
  const pc = adultos + c48;                                   // pessoas para a carne
  const carne = String(d.carne || '').trim(), carne2 = String(d.carne2 || '').trim();
  const limpa = a => (Array.isArray(a) ? a : []).map(x => String(x || '').trim().slice(0, 60));
  const nomesA = limpa(d.nomes_adultos), nomesB = limpa(d.nomes_4a8), nomesC = limpa(d.nomes_ate4);

  if (nome.length < 3 || !(whats.length === 10 || whats.length === 11) ||
      !(adultos >= 1 && adultos <= 20) || !(c48 >= 0 && c48 <= 20) || !(c04 >= 0 && c04 <= 20) || !carne) {
    return { ok: false, erro: 'dados' };
  }
  if (nomesA.length !== adultos || nomesB.length !== c48 || nomesC.length !== c04 ||
      [...nomesA, ...nomesB, ...nomesC].some(x => x.length < 2)) {
    return { ok: false, erro: 'dados' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, erro: 'ocupado' };
  let id, valor, linha, escolha;
  try {
    const sh = aba_();
    const linhas = sh.getDataRange().getValues().slice(1);
    const ja = linhas.find(r => String(r[C.whats]).replace(/\D/g, '') === whats);
    if (ja) return Object.assign(resposta_(ja), { ok: false, erro: 'duplicado' });

    const lugares = lugaresRestantes_(linhas);
    if (pc > lugares) return { ok: false, erro: 'lotado', lugares: lugares };

    escolha = validarCarnes_(pc, carne, carne2, carnesDisponiveis_(linhas));
    if (!escolha.ok) return escolha;

    id = proximoId_(linhas);
    valor = valor_(adultos, c48);
    sh.appendRow([id, new Date(), nome, whats, adultos, c48, c04, pc, escolha.carne, escolha.carne2, valor,
                  valor > 0 ? 'pendente' : 'isento', '', '', nomesA.join(', '), nomesB.join(', '), nomesC.join(', ')]);
    const leva = levaTxt_(escolha.carne, escolha.carne2);
    const pe = SpreadsheetApp.getActive().getSheetByName(ABA_PESSOAS);
    const linhasP = [].concat(
      nomesA.map(n => [id, n, TIPO_PESSOA.a, nome, whats, leva]),
      nomesB.map(n => [id, n, TIPO_PESSOA.b, nome, whats, leva]),
      nomesC.map(n => [id, n, TIPO_PESSOA.c, nome, whats, leva]));
    if (pe && linhasP.length) pe.getRange(pe.getLastRow() + 1, 1, linhasP.length, 6).setValues(linhasP);
    SpreadsheetApp.flush();
    linha = sh.getLastRow();
  } finally {
    lock.releaseLock();
  }

  let link = '';
  if (usaCheckout_() && valor > 0) {
    link = criarLink_(id, nome, whats, valor);
    if (link) aba_().getRange(linha, C.link + 1).setValue(link);
  }

  const todos = [...nomesA, ...nomesB, ...nomesC].join(', ');
  avisar_(`Nova inscrição no Culto da Virada\n${id} · ${nome}\n${adultos} acima de 8, ${c48} de 4 a 8, ${c04} até 4\n` +
          `Leva: ${levaTxt_(escolha.carne, escolha.carne2)}\nQuem vai: ${todos}\nWhatsApp: ${whats}` +
          (valor > 0 ? `\nPagamento: R$ ${valor} (pendente)` : ''));

  return { ok: true, id: id, nome: nome, nomes: todos, adultos: adultos, criancas_4a8: c48, criancas_ate4: c04, pessoas_carne: pc,
           carne: escolha.carne, carne2: escolha.carne2, valor: valor, pago: false, link: link };
}

// ---------- EQUIPE: página equipe.html (senha nas Propriedades do script, nunca no código) ----------
const ESTADOS = ['pendente', 'pago', 'isento'];

/** Rode uma vez: cria a senha da equipe e mostra no Registro de execução. Rodar de novo troca a senha. */
function definirSenhaEquipe() {
  const s = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  PropertiesService.getScriptProperties().setProperty('SENHA_EQUIPE', s);
  console.log('Senha da equipe: ' + s);
}

/** Próximo id: maior número já usado + 1 (não repete id quando uma inscrição é apagada). */
function proximoId_(linhas) {
  const n = linhas.reduce((m, r) => Math.max(m, Number(String(r[C.id]).replace(/\D/g, '')) || 0), 0);
  return 'VIR-' + String(Math.max(n, linhas.length) + 1).padStart(4, '0');
}

function linhaObj_(r) {
  const dt = r[1] instanceof Date ? Utilities.formatDate(r[1], 'America/Sao_Paulo', 'dd/MM HH:mm') : String(r[1] || '');
  return { id: String(r[C.id]), data: dt, responsavel: String(r[C.nome]), whatsapp: String(r[C.whats]),
           adultos: Number(r[C.adultos]) || 0, c48: Number(r[C.c48]) || 0, c04: Number(r[C.c04]) || 0,
           carne: String(r[C.carne] || ''), carne2: String(r[C.carne2] || ''), valor: Number(r[C.valor]) || 0,
           pagamento: String(r[C.status] || ''), link: String(r[C.link] || ''),
           nomesA: String(r[C.nomesA] || ''), nomesB: String(r[C.nomesB] || ''), nomesC: String(r[C.nomesC] || '') };
}

function equipe_(d) {
  const senha = PropertiesService.getScriptProperties().getProperty('SENHA_EQUIPE');
  if (!senha || String(d.senha || '') !== senha) { Utilities.sleep(1500); return { ok: false, erro: 'senha' }; }
  if (d.acao === 'equipe_salvar') return equipeSalvar_(d);
  if (d.acao === 'equipe_apagar') return equipeApagar_(d);
  return equipeDados_();
}

function equipeDados_() {
  const linhas = aba_().getDataRange().getValues().slice(1).filter(r => String(r[C.id]).trim());
  return { ok: true, inscricoes: linhas.map(linhaObj_), itens: carnesDisponiveis_(linhas, true),
           limite: LIMITE_PESSOAS, lugares: LIMITE_PESSOAS - linhas.reduce((t, r) => t + (Number(r[C.pc]) || 0), 0),
           valor: PAGAMENTO.valor, checkout: usaCheckout_() };
}

/** Linhas da família na aba Pessoas: apaga as antigas e grava as novas. */
function pessoasFamilia_(id, nome, whats, leva, nomesA, nomesB, nomesC) {
  const pe = SpreadsheetApp.getActive().getSheetByName(ABA_PESSOAS);
  if (!pe) return;
  const v = pe.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === id) pe.deleteRow(i + 1);
  const novas = [].concat(
    nomesA.map(n => [id, n, TIPO_PESSOA.a, nome, whats, leva]),
    nomesB.map(n => [id, n, TIPO_PESSOA.b, nome, whats, leva]),
    nomesC.map(n => [id, n, TIPO_PESSOA.c, nome, whats, leva]));
  if (novas.length) pe.getRange(pe.getLastRow() + 1, 1, novas.length, 6).setValues(novas);
}

/**
 * Cria ou corrige uma inscrição pela equipe. A equipe pode passar do limite de lugares
 * e escolher qualquer item da aba Carnes (até esgotado ou fechado): a página avisa, não bloqueia.
 */
function equipeSalvar_(d) {
  const nome = String(d.responsavel || '').trim().slice(0, 80);
  const whats = String(d.whatsapp || '').replace(/\D/g, '');
  const inteiro = v => { const n = Number(v === undefined || v === '' ? 0 : v); return Number.isInteger(n) && n >= 0 && n <= 30 ? n : NaN; };
  const adultos = inteiro(d.adultos), c48 = inteiro(d.criancas_4a8), c04 = inteiro(d.criancas_ate4);
  const limpa = a => (Array.isArray(a) ? a : []).map(x => String(x || '').trim().slice(0, 60)).filter(String);
  const nomesA = limpa(d.nomes_adultos), nomesB = limpa(d.nomes_4a8), nomesC = limpa(d.nomes_ate4);
  const carne = String(d.carne || '').trim(), carne2 = String(d.carne2 || '').trim();
  const status = ESTADOS.indexOf(d.pagamento) >= 0 ? d.pagamento : 'pendente';
  if (nome.length < 3) return { ok: false, erro: 'Escreva o nome do responsável.' };
  if (!(whats.length === 10 || whats.length === 11)) return { ok: false, erro: 'Confira o WhatsApp com DDD.' };
  if (!(adultos >= 1) || isNaN(c48) || isNaN(c04)) return { ok: false, erro: 'Confira o número de pessoas (pelo menos 1 acima de 8 anos).' };
  const itens = carnesDisponiveis_(null, true).map(c => c.tipo);
  if (!carne || itens.indexOf(carne) < 0 || (carne2 && itens.indexOf(carne2) < 0)) return { ok: false, erro: 'Escolha o que a família leva.' };
  const pc = adultos + c48;
  const valor = d.valor === '' || d.valor === undefined || d.valor === null ? valor_(adultos, c48) : Math.max(0, Math.round(Number(d.valor) * 100) / 100);
  if (isNaN(valor)) return { ok: false, erro: 'Confira o valor.' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, erro: 'A planilha está ocupada. Tente de novo.' };
  let id, linhaN, link;
  try {
    const sh = aba_();
    const v = sh.getDataRange().getValues();
    const linhas = v.slice(1);
    const editando = String(d.id || '').trim();
    const dup = linhas.find(r => String(r[C.whats]).replace(/\D/g, '') === whats && String(r[C.id]) !== editando);
    if (dup) return { ok: false, erro: `Esse WhatsApp já está na inscrição ${dup[C.id]} (${dup[C.nome]}).` };
    const nomesTxt = [nomesA.join(', '), nomesB.join(', '), nomesC.join(', ')];
    if (editando) {
      const i = linhas.findIndex(r => String(r[C.id]) === editando);
      if (i < 0) return { ok: false, erro: 'Essa inscrição não existe mais. Atualize a página.' };
      const r = linhas[i];
      id = editando; linhaN = i + 2;
      link = String(r[C.link] || '');
      if (status !== 'pendente' || Number(r[C.valor]) !== valor) link = '';   // link antigo cobraria o valor errado
      sh.getRange(linhaN, C.nome + 1, 1, COLS.length - C.nome).setValues([[nome, whats, adultos, c48, c04, pc, carne, carne2, valor,
        status, link, r[C.trans], nomesTxt[0], nomesTxt[1], nomesTxt[2]]]);
    } else {
      id = proximoId_(linhas);
      link = '';
      sh.appendRow([id, new Date(), nome, whats, adultos, c48, c04, pc, carne, carne2, valor, status, '', '',
                    nomesTxt[0], nomesTxt[1], nomesTxt[2]]);
      linhaN = sh.getLastRow();
    }
    pessoasFamilia_(id, nome, whats, levaTxt_(carne, carne2), nomesA, nomesB, nomesC);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (status === 'pendente' && valor > 0 && !link && usaCheckout_()) {
    link = criarLink_(id, nome, whats, valor);
    if (link) aba_().getRange(linhaN, C.link + 1).setValue(link);
  }
  return Object.assign(equipeDados_(), { salvo: id, link: link });
}

function equipeApagar_(d) {
  const id = String(d.id || '').trim();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, erro: 'A planilha está ocupada. Tente de novo.' };
  try {
    const achou = acharLinha_(id);
    if (!achou) return { ok: false, erro: 'Essa inscrição não existe mais. Atualize a página.' };
    aba_().deleteRow(achou.n);
    pessoasFamilia_(id, '', '', '', [], [], []);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return Object.assign(equipeDados_(), { apagado: id });
}

function criarLink_(id, nome, whats, valor) {
  const body = {
    handle: PAGAMENTO.infinitepay_handle,
    items: [{ quantity: 1, price: Math.round(valor * 100), description: 'Culto da Virada - ' + id }],
    order_nsu: id,
    webhook_url: ScriptApp.getService().getUrl(),
    customer: { name: nome, phone_number: '+55' + whats }
  };
  if (PAGAMENTO.site_url) body.redirect_url = PAGAMENTO.site_url.replace(/[?#].*$/, '') + '?pedido=' + encodeURIComponent(id);
  try {
    const res = UrlFetchApp.fetch('https://api.checkout.infinitepay.io/links', {
      method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true
    });
    const txt = res.getContentText();
    console.log('InfinitePay links ' + res.getResponseCode() + ': ' + txt);
    const j = JSON.parse(txt);
    return j.url || j.link || j.checkout_url || j.payment_url || (j.data && (j.data.url || j.data.link)) || '';
  } catch (x) {
    console.log('Falha ao criar link: ' + x);
    return '';
  }
}

function confirmar_(d) {
  const id = String(d.order_nsu || d.pedido || '');
  const achou = acharLinha_(id);
  if (!achou) return { ok: false, erro: 'nao_encontrado' };
  if (achou.r[C.status] === 'pago' || !d.transaction_nsu || !d.slug) return resposta_(achou.r);

  let pago = false;
  try {
    const res = UrlFetchApp.fetch('https://api.checkout.infinitepay.io/payment_check', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ handle: PAGAMENTO.infinitepay_handle, order_nsu: id, transaction_nsu: d.transaction_nsu, slug: d.slug })
    });
    const j = JSON.parse(res.getContentText());
    pago = j.success === true && j.paid === true;
  } catch (x) { console.log('payment_check falhou: ' + x); }

  if (pago) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const atual = acharLinha_(id);
      if (atual.r[C.status] !== 'pago') {
        aba_().getRange(atual.n, C.status + 1, 1, 1).setValue('pago');
        aba_().getRange(atual.n, C.trans + 1).setValue(String(d.transaction_nsu));
        avisar_(`Pagamento confirmado\n${id} · ${atual.r[C.nome]}\nR$ ${atual.r[C.valor]}`);
      }
    } finally { lock.releaseLock(); }
  }
  return resposta_(acharLinha_(id).r);
}

function avisar_(texto) {
  if (!AVISO.apikey) return;
  try {
    UrlFetchApp.fetch('https://api.callmebot.com/whatsapp.php?phone=' + AVISO.telefone +
      '&text=' + encodeURIComponent(texto) + '&apikey=' + AVISO.apikey, { muteHttpExceptions: true });
  } catch (x) { console.log('Aviso falhou: ' + x); }
}

/** Testa se a Letícia recebe o aviso no WhatsApp. */
function testeAviso() { avisar_('Teste do sistema do Culto da Virada. Se chegou, está funcionando!'); }

/** Cria um link real de R$ 1,00 para testar a InfinitePay. Veja o link em Execuções > Registros e estorne depois no app. */
function testeInfinitePay() { console.log('Link: ' + criarLink_('TESTE-' + Date.now(), 'Teste', '61999990000', 1)); }
