// Painel: desenha colocação, nome e tempo em cima da arte da corrida em uso.
// A altura vale sempre 2000 unidades e a largura acompanha a proporção da arte.
// Cada campo tem uma caixa (x, y, w, h em fração da arte); o texto diminui até caber nela.
(() => {
const NS = 'http://www.w3.org/2000/svg', H = 2000, PADRAO = 'Barlow Semi Condensed';
const palco = document.getElementById('palco'), fundo = document.getElementById('fundo'), textos = document.getElementById('textos'), logo = document.getElementById('logo');
const parametros = new URLSearchParams(location.search), previa = parametros.get('previa') === '1';
const lapis = document.createElement('canvas').getContext('2d');
const fontesProntas = new Set();
// corrida: a corrida em uso inteira; modelo: a arte dela que está aparecendo (fundo e campos).
let corrida = null, arteAtual = null, guardadas = [];
let W = H * 16 / 9, modelo = null, fundoAtual = null, buscando = false;
let dados = { colocacao: '', nome: '', tempo: '' };

function familia(c) { return (c.fonte ? `"${c.fonte}", ` : '') + `"${PADRAO}", "Arial Black", Arial, sans-serif`; }
function fonte(c, tam) { return `${c.italico ? 'italic ' : ''}${c.peso || 900} ${tam}px ${familia(c)}`; }
// Medidas em "tamanhos de letra" (largura do texto e altura de uma maiúscula).
function largura(c, t) { if (!t) return 0; lapis.font = fonte(c, 200); return lapis.measureText(t).width / 200; }
function alturaMaiuscula(c) { lapis.font = fonte(c, 200); return (lapis.measureText('H').actualBoundingBoxAscent || 140) / 200; }

// Todas as formas de quebrar o nome em até "max" linhas.
function quebras(p, max) {
  const n = p.length, r = [[p.join(' ')]];
  if (max >= 2) for (let i = 1; i < n; i++) {
    r.push([p.slice(0, i).join(' '), p.slice(i).join(' ')]);
    if (max >= 3) for (let j = i + 1; j < n; j++) r.push([p.slice(0, i).join(' '), p.slice(i, j).join(' '), p.slice(j).join(' ')]);
  }
  return r;
}

function desenharCampo(c, valor) {
  if (!c || !c.ativo) return;
  let v = String(valor || '').trim();
  if (c.maiusculas) v = v.toLocaleUpperCase('pt-BR');
  // Sem valor, sobra só o rótulo da arte ("ATLETA:"), se houver.
  const pre = v ? (c.prefixo || '') : (c.prefixo || '').trimEnd(), suf = v ? (c.sufixo || '') : '';
  if (!v && !pre) return;
  const e = c.escalaExtra > 0 ? c.escalaExtra : 1, corExtra = c.corExtra || c.cor;
  const x = c.x * W, y = c.y * H, w = c.w * W, h = c.h * H, cap = alturaMaiuscula(c), passo = cap * 1.29;
  let melhor = null;
  for (const linhas of quebras(v ? v.split(/\s+/) : [''], v ? Math.min(3, c.linhas || 1) : 1)) {
    const n = linhas.length;
    // Por linha: largura do valor e do texto fixo (antes na primeira linha, depois na última).
    const medidas = linhas.map((t, i) => ({ v: largura(c, t), x: (i ? 0 : largura(c, pre)) + (i === n - 1 ? largura(c, suf) : 0) }));
    const cabe = ee => Math.min((c.tamanho || 1) * H, h / (cap + passo * (n - 1)), ...medidas.map(m => w / Math.max(0.01, m.v + ee * m.x)));
    let ee = e, tam = cabe(e);
    // Texto fixo menor que o valor (o "LUGAR" ao lado do "1º"): antes de diminuir o valor,
    // o texto fixo encolhe até a metade e ocupa só o espaço que sobrar.
    if (e < 1 && cabe(e / 2) > tam) {
      tam = cabe(e / 2);
      ee = Math.max(e / 2, Math.min(e, ...medidas.filter(m => m.x > 0).map(m => (w / tam - m.v) / m.x)));
    }
    // Só quebra em mais linhas se a letra ficar de fato maior.
    if (!melhor || tam > melhor.tam + 1) melhor = { tam, linhas, ee };
  }
  const { tam, linhas, ee } = melhor, n = linhas.length, bloco = tam * (cap + passo * (n - 1));
  const topo = c.vertical === 'topo' ? y : c.vertical === 'base' ? y + h - bloco : y + (h - bloco) / 2;
  const ancora = c.alinhar === 'esquerda' ? 'start' : c.alinhar === 'direita' ? 'end' : 'middle';
  const px = c.alinhar === 'esquerda' ? x : c.alinhar === 'direita' ? x + w : x + w / 2;
  linhas.forEach((t, i) => {
    const el = document.createElementNS(NS, 'text');
    el.setAttribute('x', px);
    el.setAttribute('y', topo + tam * (cap + passo * i));
    el.setAttribute('text-anchor', ancora);
    el.setAttribute('xml:space', 'preserve');
    el.style.font = fonte(c, tam);
    el.style.whiteSpace = 'pre';
    const parte = (texto, cor, tm) => {
      if (!texto) return;
      const s = document.createElementNS(NS, 'tspan');
      s.textContent = texto;
      s.setAttribute('fill', cor);
      s.style.fontSize = tm + 'px';
      el.appendChild(s);
    };
    if (i === 0) parte(pre, corExtra, tam * ee);
    parte(t, c.cor, tam);
    if (i === n - 1) parte(suf, corExtra, tam * ee);
    textos.appendChild(el);
  });
}

// Logo móvel: a imagem é da corrida (modelo.logo) e a caixa é de cada arte (campos.logo).
function desenharLogo() {
  const l = modelo && modelo.campos && modelo.campos.logo, tem = !!(l && l.ativo && modelo.logo);
  logo.style.display = tem ? '' : 'none';
  if (!tem) return;
  if (logo.getAttribute('href') !== modelo.logo) logo.setAttribute('href', modelo.logo);
  logo.setAttribute('x', l.x * W); logo.setAttribute('y', l.y * H);
  logo.setAttribute('width', l.w * W); logo.setAttribute('height', l.h * H);
}

function desenhar() {
  textos.replaceChildren();
  desenharLogo();
  if (!modelo || !modelo.campos) return;
  for (const k of ['colocacao', 'nome', 'tempo']) desenharCampo(modelo.campos[k], dados[k]);
}

// Mede os textos de novo depois que cada fonte carregou.
async function carregarFontes(m) {
  const novas = Object.values(m.campos || {}).map(c => fonte(c, 100)).filter(f => !fontesProntas.has(f));
  if (!novas.length) return;
  await Promise.all(novas.map(f => document.fonts.load(f, 'AÇ09').catch(() => {})));
  novas.forEach(f => fontesProntas.add(f));
  desenhar();
}

async function definirModelo(m) {
  if (!m || !m.campos) return;
  modelo = m;
  if (m.fundo !== fundoAtual) {
    const pedido = fundoAtual = m.fundo;
    let proporcao = 16 / 9, temFundo = false;
    if (pedido) {
      const img = new Image();
      img.src = pedido;
      try { await img.decode(); proporcao = img.naturalWidth / img.naturalHeight; temFundo = true; } catch (e) {}
    }
    if (pedido !== fundoAtual) return; // chegou outra arte enquanto esta carregava
    W = H * proporcao;
    palco.setAttribute('viewBox', `0 0 ${W} ${H}`);
    fundo.setAttribute('width', W);
    // Sem o arquivo da arte, fica tela preta com os textos (e não um ícone de imagem quebrada).
    if (temFundo) fundo.setAttribute('href', pedido); else fundo.removeAttribute('href');
    if (parent !== window) parent.postMessage({ proporcao }, location.origin);
  }
  desenhar();
  carregarFontes(m);
}

async function buscarModelo() {
  if (buscando) return;
  buscando = true;
  try {
    const c = (await (await fetch('/estado.json?c=' + Date.now())).json()).corrida;
    if (c && c.campos) {
      corrida = c; arteAtual = null;
      // Deixa as outras artes já carregadas, para a troca ser na hora.
      guardadas = [c.logo, ...[c, ...(c.artes || [])].flatMap(a => [a.fundo, a.fundo_escuro])].filter(Boolean).map(u => { const i = new Image(); i.src = u; return i; });
      if (previa) await definirModelo(c);
    }
  } catch (e) {}
  buscando = false;
}

// Arte e tema escolhidos pelo operador. Arte que não existe mais: vale a genérica. Arte sem versão escura: aparece a clara.
async function usarArte(id, tema) {
  const chave = (id || '') + '|' + (tema || '');
  if (!corrida || arteAtual === chave) return;
  arteAtual = chave;
  const a = (corrida.artes || []).find(x => x.id === id) || corrida;
  await definirModelo({ ...a, fundo: tema === 'escuro' && a.fundo_escuro ? a.fundo_escuro : a.fundo, logo: corrida.logo });
}

function limpo(v, vazio) { v = String(v || '').trim(); return v === vazio ? '' : v; }
function mostrar(d) {
  const novo = { colocacao: limpo(d.colocacao), nome: limpo(d.nome, 'NOME:'), tempo: limpo(d.tempo, 'TEMPO:') };
  if (JSON.stringify(novo) !== JSON.stringify(dados)) { dados = novo; desenhar(); }
}

async function ciclo() {
  try {
    const resp = await fetch('/dados.json?c=' + Date.now());
    if (!resp.ok) throw new Error('Erro ' + resp.status); // erro do servidor: fica o que já estava no painel
    const d = await resp.json();
    // A arte ou os campos mudaram (ou trocaram de corrida): recarrega antes de mostrar.
    if (!corrida || d.versao !== corrida.versao || d.corrida !== corrida.id) await buscarModelo();
    await usarArte(d.arte, d.tema);
    mostrar(d);
  } catch (e) {}
  setTimeout(ciclo, 500);
}

if (parametros.get('encher') === '1') palco.setAttribute('preserveAspectRatio', 'none');
if (previa) {
  addEventListener('message', e => {
    if (e.origin !== location.origin || !e.data) return;
    if (e.data.modelo) definirModelo(e.data.modelo);
    if (e.data.previa) mostrar(e.data.previa);
  });
  buscarModelo();
} else {
  ciclo();
}
})();
