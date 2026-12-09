/* =====================================================================================
   Acesso.gs — o "porteiro" do gerador de formulários.

   Fica num Apps Script ligado a UMA planilha (Extensões → Apps Script). A planilha tem a aba
   "Usuarios", criada sozinha no primeiro uso:
     Pedido em | Nome | Unidade | Cargo | Indicado por | Usuário | Situação | Termos aceitos | Aceite em | Último acesso | Sal | Senha (hash)

   E a aba "Configuracoes" (também criada sozinha): as configurações da unidade de cada
   usuário (nome do CRAS, endereço, logo, quem assina, critérios), para carregar em outra máquina:
     Usuário | Salvo em | Parte 1 | Parte 2 | ...   (o texto é partido em pedaços porque uma célula
     do Google aceita no máximo 50 mil caracteres; a logo sozinha pode passar disso)

   Situação: PENDENTE (acabou de se cadastrar), APROVADO (pode entrar), BLOQUEADO (não entra mais).
   Para aprovar alguém, troque a célula "Situação" da linha para APROVADO. Só isso.

   O que a página pode pedir (POST com JSON {acao, ...}; resposta {ok:true, dados} ou {ok:false, erro}):
     cadastrar {nome, unidade, cargo, indicacao, usuario, senha, aceite, termos}
     entrar    {usuario, senha}          → {token, exp, nome, unidade, cargo, usuario, config, cfgEm}
     conferir  {token, termos, cfgEm}    → {valido, termosOk} (+ config e cfgEm, se a da planilha for outra)
     salvarConfig {token, config}        → {cfgEm}  grava as configurações da unidade do usuário
     aceitar   {token, termos}           → grava o aceite dos termos novos

   Segurança, em linguagem simples:
     • A senha não é guardada: guarda-se um "hash" com sal (uma impressão digital que não dá
       para desfazer). Nem quem abre a planilha vê a senha.
     • O passe (token) é assinado com um segredo que só este script conhece (Propriedades do
       script, criado sozinho). Ninguém consegue inventar um passe.
     • 5 senhas erradas seguidas travam aquele usuário por 15 minutos.
     • A página do gerador é pública: o login controla QUEM usa, não esconde os arquivos.

   Publicar: Implantar → Nova implantação → Tipo "App da Web" → Executar como: "Eu" →
   Quem pode acessar: "Qualquer pessoa". Copie o endereço que termina em /exec para o
   CFG.ACESSO_URL do js/config.js.
   ===================================================================================== */

const ACS = {
  ABA: 'Usuarios',
  PASSE_DIAS: 30,          // quanto tempo o passe vale (e a página abre sem internet)
  TENTATIVAS: 5,           // senhas erradas seguidas antes de travar
  TRAVA_MIN: 15,           // minutos de trava
  ITERACOES: 2000,         // voltas do hash da senha (mais = mais difícil de adivinhar)
  AVISAR_POR_EMAIL: true,  // manda um e-mail para o dono do script a cada cadastro novo
  ABA_CFG: 'Configuracoes',
  CFG_PARTE: 45000,        // caracteres por célula (o limite do Google é 50 mil)
  CFG_MAX: 900000,         // tamanho máximo das configurações de um usuário (com a logo)
  COLS: ['Pedido em', 'Nome', 'Unidade', 'Cargo', 'Indicado por', 'Usuário', 'Situação', 'Termos aceitos', 'Aceite em', 'Último acesso', 'Sal', 'Senha (hash)']
};
// posição (1 = A) de cada coluna
const C_ = { PEDIDO: 1, NOME: 2, UNIDADE: 3, CARGO: 4, INDICACAO: 5, USUARIO: 6, SITUACAO: 7, TERMOS: 8, ACEITE: 9, ULTIMO: 10, SAL: 11, HASH: 12 };

function doGet() {
  return ContentService.createTextOutput('Acesso do gerador de formulários: no ar.');
}

function doPost(e) {
  let saida;
  try {
    const b = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const acoes = { cadastrar: acsCadastrar_, entrar: acsEntrar_, conferir: acsConferir_, aceitar: acsAceitar_, salvarConfig: acsSalvarConfig_ };
    const f = acoes[String(b.acao || '')];
    if (!f) throw new Error('Pedido desconhecido.');
    saida = { ok: true, dados: f(b) };
  } catch (err) {
    saida = { ok: false, erro: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------------------------
// Ações
// ---------------------------------------------------------------------------------------
function acsCadastrar_(b) {
  const nome = acsTxt_(b.nome, 80), unidade = acsTxt_(b.unidade, 80), cargo = acsTxt_(b.cargo, 80), indicacao = acsTxt_(b.indicacao, 120);
  const usuario = acsUsuario_(b.usuario), senha = String(b.senha || '');
  if (nome.length < 3) throw new Error('Informe o seu nome completo.');
  if (unidade.length < 2) throw new Error('Informe a sua unidade (ex.: CRAS Centro).');
  if (cargo.length < 2) throw new Error('Informe o seu cargo.');
  if (indicacao.length < 3) throw new Error('Informe quem indicou você para usar o gerador.');
  if (senha.length < 6) throw new Error('A senha precisa ter pelo menos 6 caracteres.');
  if (senha.length > 100) throw new Error('Senha comprida demais.');
  if (b.aceite !== true) throw new Error('Para se cadastrar, é preciso aceitar os termos de uso.');

  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    const aba = acsAba_();
    if (acsLinha_(aba, usuario)) throw new Error('Esse usuário já existe. Escolha outro ou entre com ele.');
    const sal = Utilities.getUuid();
    const agora = new Date();
    aba.appendRow([agora, nome, unidade, cargo, indicacao, usuario, 'PENDENTE', String(b.termos || ''), agora, '', sal, acsHash_(senha, sal)]);
  } finally {
    trava.releaseLock();
  }
  if (ACS.AVISAR_POR_EMAIL) {
    try {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Gerador de formulários: cadastro novo para aprovar',
        nome + ' (' + cargo + ', ' + unidade + ') pediu acesso com o usuário "' + usuario + '".\nIndicado por: ' + indicacao + '\n\n' +
        'Para aprovar, abra a planilha e troque a Situação para APROVADO:\n' + SpreadsheetApp.getActive().getUrl());
    } catch (e) { /* sem e-mail, o cadastro continua valendo */ }
  }
  return { mensagem: 'Cadastro enviado. Aguarde a aprovação para entrar.' };
}

function acsEntrar_(b) {
  const usuario = acsUsuario_(b.usuario), senha = String(b.senha || '');
  const cache = CacheService.getScriptCache(), kT = 'tent_' + usuario;
  const tent = Number(cache.get(kT) || 0);
  if (tent >= ACS.TENTATIVAS) throw new Error('Muitas tentativas erradas. Espere ' + ACS.TRAVA_MIN + ' minutos e tente de novo.');

  const aba = acsAba_(), n = acsLinha_(aba, usuario);
  const v = n ? aba.getRange(n, 1, 1, ACS.COLS.length).getValues()[0] : null;
  if (!v || acsHash_(senha, String(v[C_.SAL - 1])) !== String(v[C_.HASH - 1])) {
    cache.put(kT, String(tent + 1), ACS.TRAVA_MIN * 60);
    throw new Error('Usuário ou senha não conferem.');
  }
  cache.remove(kT);
  const sit = String(v[C_.SITUACAO - 1]).trim().toUpperCase();
  if (sit === 'PENDENTE') throw new Error('Seu cadastro ainda está esperando aprovação.');
  if (sit !== 'APROVADO') throw new Error('Este acesso está bloqueado. Fale com quem mantém o gerador.');

  aba.getRange(n, C_.ULTIMO).setValue(new Date());
  const exp = Date.now() + ACS.PASSE_DIAS * 86400000;
  const cfg = acsLerConfig_(usuario);
  return { token: acsAssinar_(usuario, exp), exp: exp, nome: String(v[C_.NOME - 1]), unidade: String(v[C_.UNIDADE - 1]), cargo: String(v[C_.CARGO - 1]), usuario: usuario,
    config: cfg ? cfg.config : null, cfgEm: cfg ? cfg.em : '' };
}

function acsConferir_(b) {
  const t = acsLerPasse_(b.token);
  if (!t) return { valido: false };
  const aba = acsAba_(), n = acsLinha_(aba, t.usuario);
  if (!n) return { valido: false };
  const v = aba.getRange(n, 1, 1, ACS.COLS.length).getValues()[0];
  if (String(v[C_.SITUACAO - 1]).trim().toUpperCase() !== 'APROVADO') return { valido: false };
  const r = { valido: true, termosOk: String(v[C_.TERMOS - 1]) === String(b.termos || '') };
  // configurações: só manda se a da planilha for outra (salva em outra máquina)
  const cfg = acsLerConfig_(t.usuario);
  if (cfg && cfg.em !== String(b.cfgEm || '')) { r.config = cfg.config; r.cfgEm = cfg.em; }
  return r;
}

function acsAceitar_(b) {
  const t = acsLerPasse_(b.token);
  if (!t) throw new Error('Entre de novo.');
  const aba = acsAba_(), n = acsLinha_(aba, t.usuario);
  if (!n) throw new Error('Cadastro não encontrado.');
  aba.getRange(n, C_.TERMOS, 1, 2).setValues([[String(b.termos || ''), new Date()]]);
  return { ok: true };
}

/** Grava as configurações da unidade do usuário (aba Configuracoes). */
function acsSalvarConfig_(b) {
  const t = acsLerPasse_(b.token);
  if (!t) throw new Error('Entre de novo para salvar na sua conta.');
  const txt = JSON.stringify(b.config || {});
  if (txt.length > ACS.CFG_MAX) throw new Error('As configurações ficaram grandes demais (a logo é muito pesada). Tente uma imagem menor.');
  const partes = [];
  for (let i = 0; i < txt.length; i += ACS.CFG_PARTE) partes.push(txt.slice(i, i + ACS.CFG_PARTE));
  const em = new Date().toISOString();
  const trava = LockService.getScriptLock();
  trava.waitLock(20000);
  try {
    const aba = acsAbaCfg_();
    let n = acsLinhaCfg_(aba, t.usuario);
    if (!n) { n = Math.max(aba.getLastRow(), 1) + 1; }
    else {
      const ult = aba.getLastColumn();
      if (ult > 2) aba.getRange(n, 3, 1, ult - 2).clearContent(); // tira as partes da versão anterior
    }
    // o "'" na frente impede o Google de tentar transformar o texto em número ou data
    aba.getRange(n, 1, 1, 2 + partes.length).setValues([[t.usuario, "'" + em].concat(partes.map(x => "'" + x))]);
  } finally {
    trava.releaseLock();
  }
  return { cfgEm: em };
}

/** As configurações salvas do usuário: {config, em} ou null. */
function acsLerConfig_(usuario) {
  const aba = SpreadsheetApp.getActive().getSheetByName(ACS.ABA_CFG);
  if (!aba) return null;
  const n = acsLinhaCfg_(aba, usuario);
  if (!n) return null;
  const ult = aba.getLastColumn();
  const v = aba.getRange(n, 1, 1, ult).getValues()[0];
  const txt = v.slice(2).map(x => String(x == null ? '' : x)).join('');
  if (!txt) return null;
  try { return { config: JSON.parse(txt), em: v[1] instanceof Date ? v[1].toISOString() : String(v[1]) }; }
  catch (e) { return null; }
}

function acsAbaCfg_() {
  const ss = SpreadsheetApp.getActive();
  let aba = ss.getSheetByName(ACS.ABA_CFG);
  if (!aba) {
    aba = ss.insertSheet(ACS.ABA_CFG);
    aba.getRange(1, 1, 1, 3).setValues([['Usuário', 'Salvo em', 'Configurações (em partes)']]).setFontWeight('bold');
    aba.setFrozenRows(1);
  }
  return aba;
}

function acsLinhaCfg_(aba, usuario) {
  const ult = aba.getLastRow();
  if (ult < 2) return 0;
  const us = aba.getRange(2, 1, ult - 1, 1).getValues();
  for (let i = 0; i < us.length; i++) if (String(us[i][0]).trim().toLowerCase() === usuario) return i + 2;
  return 0;
}

// ---------------------------------------------------------------------------------------
// Ajudantes
// ---------------------------------------------------------------------------------------
/** A aba Usuarios (cria com o cabeçalho e a lista de situações na primeira vez). */
function acsAba_() {
  const ss = SpreadsheetApp.getActive();
  let aba = ss.getSheetByName(ACS.ABA);
  if (!aba) {
    aba = ss.insertSheet(ACS.ABA);
    aba.getRange(1, 1, 1, ACS.COLS.length).setValues([ACS.COLS]).setFontWeight('bold');
    aba.setFrozenRows(1);
    const regra = SpreadsheetApp.newDataValidation().requireValueInList(['PENDENTE', 'APROVADO', 'BLOQUEADO'], true).build();
    aba.getRange(2, C_.SITUACAO, 999, 1).setDataValidation(regra);
    aba.hideColumns(C_.SAL, 2); // sal e hash: ninguém precisa olhar
  }
  return aba;
}

/** Número da linha do usuário (ou 0). A linha é achada pelo conteúdo, nunca por número guardado. */
function acsLinha_(aba, usuario) {
  const ult = aba.getLastRow();
  if (ult < 2) return 0;
  const us = aba.getRange(2, C_.USUARIO, ult - 1, 1).getValues();
  for (let i = 0; i < us.length; i++) if (String(us[i][0]).trim().toLowerCase() === usuario) return i + 2;
  return 0;
}

function acsTxt_(v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max); }

/** Usuário: letras sem acento, números, ponto, hífen e sublinhado (3 a 40). */
function acsUsuario_(v) {
  const u = String(v || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,40}$/.test(u)) throw new Error('Usuário: de 3 a 40 letras (sem acento), números, ponto, hífen ou sublinhado.');
  return u;
}

function acsHex_(bytes) { return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }

/** Hash da senha com sal, em várias voltas. */
function acsHash_(senha, sal) {
  let h = sal + '|' + senha;
  for (let i = 0; i < ACS.ITERACOES; i++) h = acsHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + sal, Utilities.Charset.UTF_8));
  return h;
}

/** O segredo que assina os passes (criado sozinho na primeira vez, nas Propriedades do script). */
function acsSegredo_() {
  const pr = PropertiesService.getScriptProperties();
  let s = pr.getProperty('ACS_SEGREDO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('ACS_SEGREDO', s); }
  return s;
}

function acsAssinar_(usuario, exp) {
  const base = usuario + '.' + exp;
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(base, acsSegredo_()));
  return base + '.' + sig;
}

/** Confere a assinatura e a validade do passe. Devolve {usuario, exp} ou null. */
function acsLerPasse_(token) {
  const m = /^([a-z0-9._-]{3,40})\.(\d+)\.([A-Za-z0-9_=-]+)$/.exec(String(token || ''));
  if (!m) return null;
  if (acsAssinar_(m[1], m[2]) !== String(token)) return null;
  if (Date.now() > Number(m[2])) return null;
  return { usuario: m[1], exp: Number(m[2]) };
}

/** Para trocar a senha de alguém que esqueceu: rode no editor, mudando usuário e senha nova,
 *  e passe a senha para a pessoa. */
function acsTrocarSenha() {
  const usuario = 'usuario.aqui', nova = 'senha-nova-aqui';
  const aba = acsAba_(), n = acsLinha_(aba, usuario);
  if (!n) throw new Error('Usuário não encontrado: ' + usuario);
  const sal = Utilities.getUuid();
  aba.getRange(n, C_.SAL, 1, 2).setValues([[sal, acsHash_(nova, sal)]]);
  Logger.log('Senha trocada para ' + usuario);
}

/** Para sair de todos os aparelhos de todo mundo de uma vez (troca o segredo dos passes). */
function acsInvalidarTodosOsPasses() {
  PropertiesService.getScriptProperties().deleteProperty('ACS_SEGREDO');
  Logger.log('Pronto: todos terão que entrar de novo.');
}
