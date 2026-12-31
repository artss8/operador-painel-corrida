// Tela de configurar: corrida em uso, link, arte do painel e onde fica cada texto.
const $ = id => document.getElementById(id);
// logo: a caixa da logo móvel. Tem só posição e tamanho; a imagem é uma por corrida.
const NOMES = { colocacao: 'Colocação', nome: 'Nome', tempo: 'Tempo', logo: 'Logo' }, ORDEM = ['colocacao', 'nome', 'tempo', 'logo'];
const SEM_CONEXAO = 'O operador não respondeu. Veja se a janela preta do operador continua aberta.';
const EXEMPLOS = ['Corredor Exemplo', 'Maximiliano Vasconcelos', 'Ana Luz'];
let estado = null, campos = null, sel = 'nome', sujo = false;
// Qual arte da corrida está sendo ajustada ("" = a genérica).
let arteSel = '';
const arte = () => (estado.corrida.artes || []).find(a => a.id === arteSel) || estado.corrida;

async function pedir(url, corpo) {
  const op = corpo === undefined ? { headers: { 'X-Operador': '1' } } : { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Operador': '1' }, body: JSON.stringify(corpo) };
  const resp = await fetch(url, op);
  if (!resp.ok) {
    let d = null; try { d = await resp.json(); } catch (e) {}
    const erro = new Error('Erro ' + resp.status);
    erro.mensagem = (d && d.mensagem) || 'O operador respondeu com erro ' + resp.status + '. Veja a última linha da janela preta.';
    throw erro;
  }
  return resp.json();
}
const falha = e => (e && e.mensagem) || SEM_CONEXAO;
function aviso(id, msg, tipo) { $(id).textContent = msg || ''; $(id).className = 'status ' + (tipo || ''); }
const lim = (v, a, b) => Math.min(b, Math.max(a, v));

// ---------------- prévia
function exemplo() { return { colocacao: $('exColocacao').value, nome: $('exNome').value, tempo: $('exTempo').value }; }
function enviarPrevia() {
  if (!estado) return;
  const a = arte(), escuro = $('verEscuro').checked && a.fundo_escuro;
  $('previa').contentWindow.postMessage({ modelo: { ...a, campos, fundo: escuro || a.fundo, logo: estado.corrida.logo }, previa: exemplo() }, location.origin);
  $('selo').textContent = sujo ? 'Ajustes ainda não salvos' : '';
  $('selo').className = 'selo ' + (sujo ? 'atencao' : '');
}
function mudou() { sujo = true; enviarPrevia(); }

// ---------------- estado vindo do servidor
// manter = true: só nome/link mudaram, então os ajustes em andamento continuam na tela.
function aplicar(e, manter) {
  const antes = estado && estado.corrida, c = e.corrida, outra = !antes || antes.id !== c.id;
  estado = e;
  if (outra) { manter = false; arteSel = ''; }
  if (!(c.artes || []).some(a => a.id === arteSel)) { if (arteSel) manter = false; arteSel = ''; }
  if (!manter || !campos) { campos = structuredClone(arte().campos); sujo = false; }
  $('arte').replaceChildren(new Option('Genérica', ''), ...(c.artes || []).map(a => new Option(a.nome + (a.lugar === 'geral' ? ' (botão Foto geral)' : a.lugar ? ' (automática no ' + a.lugar + ')' : ''), a.id)));
  $('arte').value = arteSel;
  $('apagarArte').hidden = !arteSel;
  mostrarEscuro();
  document.title = 'Configurar - ' + c.nome;
  $('corrida').replaceChildren(...e.corridas.map(x => new Option(x.nome, x.id, false, x.id === c.id)));
  // Nome e link digitados e ainda não salvos continuam na tela.
  if (outra || $('nomeCorrida').value === antes.nome) $('nomeCorrida').value = c.nome;
  if (outra || $('link').value === antes.link) $('link').value = c.link;
  if (!manter && campos.nome.exemplo) $('exNome').value = campos.nome.exemplo;
  if (!manter && campos.tempo.exemplo) $('exTempo').value = campos.tempo.exemplo;
  mostrarPptx(); desenharCaixas(); mostrarCampo(); enviarPrevia();
}

// ---------------- caixas em cima da arte
function posicionar(el, c) {
  el.style.left = c.x * 100 + '%'; el.style.top = c.y * 100 + '%';
  el.style.width = c.w * 100 + '%'; el.style.height = c.h * 100 + '%';
  el.classList.toggle('baixo', c.y < 0.045); // perto do topo, a etiqueta vai para baixo da caixa
}
function desenharCaixas() {
  $('caixas').replaceChildren(...ORDEM.filter(k => campos[k].ativo).map(k => {
    const d = document.createElement('div'), s = document.createElement('span'), a = document.createElement('i');
    d.className = 'caixa' + (k === sel ? ' sel' : ''); d.dataset.campo = k; d.tabIndex = 0;
    d.setAttribute('role', 'group'); d.setAttribute('aria-label', 'Caixa de ' + NOMES[k]);
    s.textContent = NOMES[k]; a.className = 'alca';
    d.append(s, a); posicionar(d, campos[k]);
    return d;
  }));
}
function selecionar(k) {
  sel = k;
  document.querySelectorAll('.caixa').forEach(d => d.classList.toggle('sel', d.dataset.campo === k));
  mostrarCampo();
}
$('caixas').addEventListener('pointerdown', e => {
  const el = e.target.closest('.caixa');
  if (!el) return;
  e.preventDefault(); el.focus(); selecionar(el.dataset.campo);
  const c = campos[sel], r = $('caixas').getBoundingClientRect(), redimensionar = e.target.classList.contains('alca');
  const ini = { px: e.clientX, py: e.clientY, x: c.x, y: c.y, w: c.w, h: c.h };
  el.setPointerCapture(e.pointerId);
  const mover = ev => {
    const dx = (ev.clientX - ini.px) / r.width, dy = (ev.clientY - ini.py) / r.height;
    if (redimensionar) { c.w = lim(ini.w + dx, 0.02, 1 - Math.max(0, c.x)); c.h = lim(ini.h + dy, 0.02, 1 - Math.max(0, c.y)); }
    else { c.x = lim(ini.x + dx, Math.min(0, ini.x), Math.max(ini.x, 1 - c.w)); c.y = lim(ini.y + dy, Math.min(0, ini.y), Math.max(ini.y, 1 - c.h)); }
    posicionar(el, c); mudou();
  };
  const fim = () => { el.removeEventListener('pointermove', mover); el.removeEventListener('pointerup', fim); el.removeEventListener('pointercancel', fim); };
  el.addEventListener('pointermove', mover); el.addEventListener('pointerup', fim); el.addEventListener('pointercancel', fim);
});
$('caixas').addEventListener('focusin', e => { const el = e.target.closest('.caixa'); if (el && el.dataset.campo !== sel) selecionar(el.dataset.campo); });
$('caixas').addEventListener('keydown', e => {
  const el = e.target.closest('.caixa'), passo = e.shiftKey ? 0.02 : 0.004;
  const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
  if (!el || !d) return;
  e.preventDefault();
  const c = campos[el.dataset.campo];
  // Com Alt, as setas mudam o tamanho da caixa em vez de mover.
  if (e.altKey) { c.w = lim(c.w + d[0] * passo, 0.02, Math.max(c.w, 1 - Math.max(0, c.x))); c.h = lim(c.h + d[1] * passo, 0.02, Math.max(c.h, 1 - Math.max(0, c.y))); }
  else { c.x = lim(c.x + d[0] * passo, Math.min(0, c.x), Math.max(c.x, 1 - c.w)); c.y = lim(c.y + d[1] * passo, Math.min(0, c.y), Math.max(c.y, 1 - c.h)); }
  posicionar(el, c); mudou();
});

// ---------------- estilo do campo escolhido
function instalada(nome) {
  const l = document.createElement('canvas').getContext('2d'), t = 'AaMmWw019çã';
  return ['monospace', 'serif'].some(b => { l.font = `80px ${b}`; const w = l.measureText(t).width; l.font = `80px "${nome}", ${b}`; return l.measureText(t).width !== w; });
}
function conferirFonte() {
  // Confere a fonte de todos os textos ligados, não só do que está aberto.
  const faltam = [...new Set(ORDEM.filter(k => campos[k].ativo).map(k => (campos[k].fonte || '').trim()))].filter(f => f && !/^barlow semi condensed$/i.test(f) && !instalada(f));
  const f = faltam.join('" e "');
  $('avisoFonte').hidden = !faltam.length;
  if (faltam.length) $('avisoFonte').textContent = `A fonte "${f}" não está instalada neste computador, então o painel usa a fonte padrão no lugar. Para ficar igual à arte, instale a fonte no Windows e atualize esta tela.`;
}
function mostrarCampo() {
  const c = campos[sel];
  document.querySelectorAll('.abas button').forEach(b => {
    b.setAttribute('aria-pressed', b.dataset.campo === sel);
    b.classList.toggle('desligado', !campos[b.dataset.campo].ativo);
  });
  document.querySelectorAll('[data-p]').forEach(el => {
    const p = el.dataset.p;
    if (sel === 'logo' && p !== 'ativo') return; // a logo não tem fonte nem cor
    if (el.type === 'checkbox') el.checked = !!c[p];
    else if (p === 'tamanho') el.value = c.tamanho * 100;
    else if (p === 'escalaExtra') el.value = Math.min(100, c.escalaExtra * 100);
    else if (p === 'corExtra') el.value = c.corExtra || c.cor;
    else if (p === 'peso') el.value = c.peso >= 800 ? 900 : c.peso >= 600 ? 700 : 400;
    else el.value = c[p];
  });
  $('props').hidden = !c.ativo || sel === 'logo';
  $('propsLogo').hidden = sel !== 'logo';
  $('temLogo').textContent = estado.corrida.logo ? 'Esta corrida já tem logo. Para trocar a imagem, envie outra.' : 'Esta corrida ainda não tem logo: envie a imagem.';
  $('grupoLinhas').hidden = sel !== 'nome';
  conferirFonte();
}
document.querySelectorAll('.abas button').forEach(b => b.onclick = () => selecionar(b.dataset.campo));
document.querySelectorAll('[data-p]').forEach(el => el.addEventListener(el.type === 'checkbox' || el.tagName === 'SELECT' ? 'change' : 'input', () => {
  const c = campos[sel], p = el.dataset.p;
  c[p] = el.type === 'checkbox' ? el.checked : p === 'tamanho' || p === 'escalaExtra' ? el.value / 100 : p === 'peso' || p === 'linhas' ? +el.value : el.value;
  if (p === 'ativo') { desenharCaixas(); mostrarCampo(); }
  if (p === 'fonte') conferirFonte();
  mudou();
}));
['exColocacao', 'exNome', 'exTempo'].forEach(id => $(id).addEventListener('input', enviarPrevia));
$('exComprido').onclick = () => { $('exNome').value = EXEMPLOS[(EXEMPLOS.indexOf($('exNome').value) + 1) % EXEMPLOS.length]; enviarPrevia(); };

$('salvar').onclick = async () => {
  try {
    const d = await pedir('/campos', { campos, corrida: estado.corrida.id, arte: arteSel });
    if (!d.ok) return aviso('statusCampos', d.mensagem, 'erro');
    aplicar(d); aviso('statusCampos', d.mensagem, 'bom');
  } catch (e) { aviso('statusCampos', falha(e), 'erro'); }
};
$('desfazer').onclick = async () => {
  try { aplicar(await pedir('/estado.json?c=' + Date.now())); aviso('statusCampos', 'Voltou para o que estava salvo.'); }
  catch (e) { aviso('statusCampos', falha(e), 'erro'); }
};

// ---------------- versão escura e logo móvel
function mostrarEscuro() {
  const tem = !!arte().fundo_escuro;
  $('temEscuro').textContent = tem ? 'Esta arte já tem versão escura.' : 'Esta arte ainda não tem versão escura: no tema escuro ela aparece como no claro.';
  $('tirarEscuro').hidden = !tem;
  $('rotuloVerEscuro').hidden = !tem;
  if (!tem) $('verEscuro').checked = false;
}
$('verEscuro').onchange = enviarPrevia;
async function enviarImagem(idArquivo, url, extras, texto, botao) {
  const f = $(idArquivo).files[0];
  if (!f) return aviso('statusArte', 'Escolha o arquivo primeiro.', 'atencao');
  if (botao.disabled) return;
  botao.disabled = true; // um segundo clique durante a conferência não envia de novo
  try { (await createImageBitmap(f)).close(); }
  catch (e) { return aviso('statusArte', 'Esse arquivo não abre como imagem. Use PNG ou JPG.', 'erro'); }
  finally { botao.disabled = false; }
  const corpo = new FormData();
  corpo.append('arquivo', f); corpo.append('corrida', estado.corrida.id); corpo.append('arte', arteSel);
  for (const [k, v] of Object.entries(extras)) corpo.append(k, v);
  await enviarArte(url, { method: 'POST', headers: { 'X-Operador': '1' }, body: corpo }, texto);
  $(idArquivo).value = '';
}
$('enviarEscuro').onclick = () => enviarImagem('arquivoEscuro', '/arte', { tema: 'escuro' }, 'Enviando a versão escura...', $('enviarEscuro'));
$('tirarEscuro').onclick = () => {
  if (confirm('Tirar a versão escura desta arte? No tema escuro ela passa a aparecer como no claro.')) enviarArte('/arte/escuro/tirar', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Operador': '1' }, body: JSON.stringify({ corrida: estado.corrida.id, arte: arteSel }) }, 'Tirando a versão escura...');
};
$('enviarLogo').onclick = async () => { await enviarImagem('arquivoLogo', '/logo', {}, 'Enviando a logo...', $('enviarLogo')); if (estado.corrida.logo) selecionar('logo'); };

// ---------------- arte
function mostrarPptx() {
  const p = arte().pptx, tem = !!(p && arte().tem_pptx);
  $('pptx').hidden = !tem;
  if (!tem) return;
  $('slide').replaceChildren(...Array.from({ length: p.slides }, (_, i) => new Option(`Slide ${i + 1} de ${p.slides}`, i + 1, false, i + 1 === p.slide)));
  $('slide').hidden = $('rotuloSlide').hidden = p.slides < 2;
  const linhas = p.linhas.map(l => {
    const tr = document.createElement('tr'), a = document.createElement('td'), b = document.createElement('td'), s = document.createElement('select');
    a.textContent = l.texto;
    s.dataset.indice = l.indice; s.setAttribute('aria-label', 'O que é o texto ' + l.texto);
    s.append(new Option('Fica no fundo', 'nenhum'), new Option('É o nome', 'nome'), new Option('É o tempo', 'tempo'), new Option('É a colocação', 'colocacao'));
    s.value = l.campo || 'nenhum';
    b.append(s); tr.append(a, b);
    return tr;
  });
  if (!linhas.length) { const tr = document.createElement('tr'), td = document.createElement('td'); td.textContent = 'Este slide não tem caixas de texto: é só a arte.'; tr.append(td); linhas.push(tr); }
  $('linhas').replaceChildren(...linhas);
  $('aplicarLinhas').hidden = !p.linhas.length;
}
function respostaArte(d) {
  $('avisos').replaceChildren(...(d.avisos || []).map(t => { const li = document.createElement('li'); li.textContent = t; return li; }));
  if (!d.ok) return aviso('statusArte', d.mensagem || 'Não deu certo.', 'erro');
  aplicar(d);
  if (d.arte_de && d.arte_de !== d.corrida.id) return aviso('statusArte', 'A corrida em uso foi trocada enquanto a arte era lida. A arte ficou na outra corrida (' + d.arte_de + '), não nesta.', 'atencao');
  aviso('statusArte', d.mensagem, d.tipo || 'bom');
}
function ocupado(sim, texto) {
  ['enviar', 'aplicarLinhas', 'slide', 'enviarEscuro', 'enviarLogo'].forEach(id => $(id).disabled = sim);
  document.querySelector('main').inert = sim; // nada muda na tela enquanto a arte é lida
  if (sim) { aviso('statusArte', texto); $('avisos').replaceChildren(); }
}
async function enviarArte(url, opcoes, texto) {
  const voltarSlide = () => { const p = arte().pptx; if (p) $('slide').value = p.slide; };
  if (sujo && !confirm('Os ajustes dos textos ainda não foram salvos e vão ser trocados. Continuar?')) return voltarSlide();
  ocupado(true, texto);
  try { respostaArte(await (await fetch(url, opcoes)).json()); }
  catch (e) { aviso('statusArte', SEM_CONEXAO, 'erro'); }
  ocupado(false); voltarSlide();
}
const LENDO = 'Lendo o PowerPoint e gerando o fundo... pode levar uns 30 segundos.';
$('enviar').onclick = async () => {
  const f = $('arquivo').files[0];
  if (!f) return aviso('statusArte', 'Escolha o arquivo primeiro.', 'atencao');
  $('enviar').disabled = true; // um segundo clique durante a conferência não envia de novo
  try {
    try { await f.slice(0, 1).arrayBuffer(); }
    catch (e) { $('arquivo').value = ''; return aviso('statusArte', 'O arquivo mudou depois de escolhido. Escolha o arquivo de novo e envie.', 'erro'); }
    if (/\.(png|jpe?g|webp)$/i.test(f.name)) {
      try { (await createImageBitmap(f)).close(); }
      catch (e) { return aviso('statusArte', 'Essa imagem está incompleta ou estragada. Exporte de novo e envie outra vez.', 'erro'); }
    }
  } finally { $('enviar').disabled = false; }
  const corpo = new FormData();
  corpo.append('arquivo', f);
  corpo.append('corrida', estado.corrida.id);
  corpo.append('arte', arteSel);
  enviarArte('/arte', { method: 'POST', headers: { 'X-Operador': '1' }, body: corpo }, /\.pptx$/i.test(f.name) ? LENDO : 'Enviando a imagem...');
};
function relerPptx(atribuicoes, slide) {
  enviarArte('/arte/linhas', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Operador': '1' }, body: JSON.stringify({ slide, atribuicoes, corrida: estado.corrida.id, arte: arteSel }) }, LENDO);
}
$('aplicarLinhas').onclick = () => relerPptx(Object.fromEntries([...document.querySelectorAll('#linhas select')].map(s => [s.dataset.indice, s.value])), arte().pptx.slide);
$('slide').onchange = () => {
  if (!sujo && !confirm('Trocar de slide troca a posição e o estilo dos textos pelos do slide novo. O que foi ajustado na mão se perde. Continuar?')) { $('slide').value = arte().pptx.slide; return; }
  relerPptx({}, +$('slide').value);
};

// ---------------- várias artes na mesma corrida
$('arte').onchange = () => {
  const nova = $('arte').value;
  $('arte').value = arteSel;
  if (sujo && !confirm('Os ajustes dos textos ainda não foram salvos e vão se perder. Trocar de arte mesmo assim?')) return;
  arteSel = nova; aplicar(estado);
  $('avisos').replaceChildren(); aviso('statusArte', ''); aviso('statusCampos', '');
};
async function acaoArte(botao, url, corpo) {
  botao.disabled = true;
  try {
    const d = await pedir(url, { ...corpo, corrida: estado.corrida.id });
    if (!d.ok) { aviso('statusArte', d.mensagem, 'erro'); return false; }
    arteSel = d.arte || ''; aplicar(d); aviso('statusArte', d.mensagem, 'bom');
    return true;
  } catch (e) { aviso('statusArte', falha(e), 'erro'); return false; }
  finally { botao.disabled = false; }
}
$('criarArte').onclick = async () => {
  if (sujo && !confirm('Os ajustes dos textos ainda não foram salvos e vão se perder. Adicionar a arte mesmo assim?')) return;
  if (await acaoArte($('criarArte'), '/artes/nova', { nome: $('nomeArte').value, lugar: $('lugarArte').value })) { $('nomeArte').value = $('lugarArte').value = ''; $('outraArte').open = false; }
};
$('apagarArte').onclick = () => {
  if (confirm('Tirar a arte "' + arte().nome + '" desta corrida? Se ela estiver no painel agora, volta a genérica.')) acaoArte($('apagarArte'), '/artes/apagar', { arte: arteSel });
};

// ---------------- corrida
async function acaoCorrida(botao, url, corpo, manter, campo) {
  if (botao) botao.disabled = true;
  try {
    const d = await pedir(url, corpo);
    if (d.corrida) { aplicar(d, manter); if (d.ok && campo) $(campo).value = d.corrida[campo === 'link' ? 'link' : 'nome']; }
    aviso('statusCorrida', d.mensagem, d.ok ? d.tipo || 'bom' : 'erro');
    return d.ok;
  } catch (e) { aviso('statusCorrida', falha(e), 'erro'); return false; }
  finally { if (botao) botao.disabled = false; }
}
$('corrida').onchange = async () => {
  const id = $('corrida').value;
  $('corrida').value = estado.corrida.id;
  if (sujo && !confirm('Os ajustes dos textos ainda não foram salvos e vão se perder. Trocar de corrida mesmo assim?')) return;
  if (!confirm('Trocar a corrida em uso? O painel passa a mostrar a arte dela na hora.')) return;
  await acaoCorrida(null, '/corridas/usar', { id });
};
$('salvarNome').onclick = () => acaoCorrida($('salvarNome'), '/corridas/nome', { nome: $('nomeCorrida').value, corrida: estado.corrida.id }, true, 'nomeCorrida');
$('salvarLink').onclick = async () => {
  aviso('statusCorrida', 'Testando o link...');
  await acaoCorrida($('salvarLink'), '/link', { link: $('link').value, corrida: estado.corrida.id }, true, 'link');
};
$('criar').onclick = async () => {
  if (sujo && !confirm('Os ajustes dos textos ainda não foram salvos e vão se perder. Criar a corrida mesmo assim?')) return;
  if (!confirm('Criar a corrida e passar a usar agora? O painel muda para ela na hora' + ($('copiar').checked ? ', sem atleta.' : ' e fica sem arte até você enviar uma.'))) return;
  if (await acaoCorrida($('criar'), '/corridas/nova', { nome: $('novoNome').value, copiar: $('copiar').checked, corrida: estado.corrida.id })) { $('novoNome').value = ''; $('copiar').checked = false; }
};

addEventListener('beforeunload', e => { if (sujo || (estado && ($('link').value.trim() !== estado.corrida.link || $('nomeCorrida').value.trim() !== estado.corrida.nome))) e.preventDefault(); });
// Voltando pelo botão Voltar do navegador, a tela reaparece como estava: busca o estado de novo.
addEventListener('pageshow', e => { if (e.persisted) pedir('/estado.json?c=' + Date.now()).then(x => { estado = null; aplicar(x); }).catch(() => {}); });
// A prévia avisa quando carregou a arte e qual a proporção dela.
addEventListener('message', e => {
  if (e.origin !== location.origin || !e.data || !e.data.proporcao) return;
  $('previa').style.aspectRatio = e.data.proporcao;
  document.documentElement.style.setProperty('--proporcao', e.data.proporcao);
  enviarPrevia();
});
pedir('/estado.json?c=' + Date.now()).then(e => { aplicar(e); if (e.ignoradas && e.ignoradas.length) aviso('statusCorrida', 'Pasta em corridas\\ fora da lista (o nome da pasta só pode ter letras minúsculas sem acento, números e hífen): ' + e.ignoradas.join(', '), 'atencao'); }).catch(() => aviso('statusCorrida', SEM_CONEXAO, 'erro'));
