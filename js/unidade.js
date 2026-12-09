/* =====================================================================================
   unidade.js — os dados da UNIDADE que usa o gerador (nome do CRAS, endereço, telefone,
   e-mail, a marca/logo, quem assina e os critérios de renda).

   Ficam salvos SÓ neste navegador (localStorage), neste computador. Nada vai para a internet.
   Se a unidade não preencher, o espaço sai em branco no papel.

   Os modelos (rapido/modelos/*.js) têm marcas ⟦UNID_…⟧ no lugar dos dados da unidade; antes
   de montar as folhas, aplicar() troca cada marca pelo que está salvo aqui.

   Dados de PESSOA atendida nunca são salvos: ficam só na memória e somem ao fechar a página.
   ===================================================================================== */
const Unidade = (() => {
  'use strict';
  const CHAVE = 'gerador-formularios:unidade';
  // imagem transparente de 1x1: sem logo, o espaço do logo continua lá, mas em branco
  const VAZIA = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';
  // proporção do espaço do logo nos modelos (largura / altura): 307,75 x 64,4 pt
  const PROPORCAO = 307.75 / 64.4;

  const PADRAO = () => ({
    nome: '', endereco: '', cep: '', fone: '', email: '', logo: '',
    ass: { nome: '', funcao: '', registro: '', cpf: '' },
    crit: []
  });

  let cfg = ler();

  function ler() {
    try {
      const x = JSON.parse(localStorage.getItem(CHAVE) || 'null');
      if (x && typeof x === 'object') {
        const p = PADRAO();
        return Object.assign(p, x, { ass: Object.assign(p.ass, x.ass || {}), crit: Array.isArray(x.crit) ? x.crit : [] });
      }
    } catch (e) { /* navegador sem localStorage (ou cheio): segue com tudo em branco */ }
    return PADRAO();
  }

  /** Grava. Devolve true se deu certo. */
  function salvar(novo) {
    cfg = Object.assign(PADRAO(), novo);
    try { localStorage.setItem(CHAVE, JSON.stringify(cfg)); return true; }
    catch (e) { return false; }
  }

  function apagar() {
    cfg = PADRAO();
    try { localStorage.removeItem(CHAVE); } catch (e) { }
  }

  const atual = () => cfg;
  const T = v => String(v == null ? '' : v).trim();

  /** A assinatura como sai no papel: "Nome - Função - Registro". */
  function assinatura() {
    const a = cfg.ass || {};
    return {
      nome: T(a.nome), funcao: T(a.funcao), cargo: T(a.funcao), registro: T(a.registro), cpf: T(a.cpf),
      texto: [a.nome, a.funcao, a.registro].map(T).filter(Boolean).join(' - ')
    };
  }

  /** Critérios no formato da conta (dados.js): números ou null. */
  function criterios() {
    const n = v => { const s = T(v).replace(/\./g, '').replace(',', '.'); if (!s) return null; const x = Number(s); return isNaN(x) ? null : x; };
    return (cfg.crit || []).filter(c => T(c.nome)).map(c => ({
      nome: T(c.nome), ativo: c.ativo !== false, fam: n(c.fam), pc: n(c.pc), idMin: n(c.idMin), idMax: n(c.idMax), semBpc: !!c.semBpc
    }));
  }

  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  /** Troca as marcas ⟦…⟧ de um pedaço do modelo pelos dados da unidade. */
  function aplicar(html) {
    const v = {
      UNID_NOME: esc(T(cfg.nome)),
      UNID_NOME_MAIUSC: esc(T(cfg.nome).toUpperCase()),
      UNID_ENDERECO: esc(T(cfg.endereco)),
      UNID_CEP: esc(T(cfg.cep)),
      UNID_FONE: esc(T(cfg.fone)),
      UNID_EMAIL: esc(T(cfg.email)),
      UNID_LOGO: cfg.logo || VAZIA,
      BRASAO: window.IMG_BRASAO || VAZIA
    };
    return String(html || '').replace(/⟦([A-Z_]+)⟧/g, (m, k) => (k in v ? v[k] : ''));
  }

  /**
   * Prepara a imagem da marca: põe numa "moldura" com a proporção do espaço do logo nos
   * modelos (a imagem fica inteira, encostada à esquerda, sem esticar) e reduz o tamanho
   * para caber no navegador. Devolve uma Promise com o endereço data:image/png.
   */
  function prepararLogo(arquivo) {
    return new Promise((ok, erro) => {
      if (!arquivo || !/^image\//.test(arquivo.type)) return erro(new Error('Escolha uma imagem (PNG ou JPG).'));
      const fr = new FileReader();
      fr.onerror = () => erro(new Error('Não consegui ler a imagem.'));
      fr.onload = () => {
        const im = new Image();
        im.onerror = () => erro(new Error('Esta imagem não abriu. Tente PNG ou JPG.'));
        im.onload = () => {
          const H = 260, W = Math.round(H * PROPORCAO);
          const cv = document.createElement('canvas');
          cv.width = W; cv.height = H;
          const k = Math.min(W / im.width, H / im.height);
          const w = im.width * k, h = im.height * k;
          cv.getContext('2d').drawImage(im, 0, (H - h) / 2, w, h);
          ok(cv.toDataURL('image/png'));
        };
        im.src = fr.result;
      };
      fr.readAsDataURL(arquivo);
    });
  }

  return { atual, salvar, apagar, assinatura, criterios, aplicar, prepararLogo, VAZIA };
})();
