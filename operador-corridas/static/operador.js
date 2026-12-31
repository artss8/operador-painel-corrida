// Tela do operador: busca o atleta, mostra a prévia e manda para o painel.
const $ = id => document.getElementById(id);
const lugares = [...document.querySelectorAll('[name=colocacao]')];
const SEM_CONEXAO = 'O operador não respondeu. Veja se a janela preta do operador continua aberta.';
// ultimoCodigo: de qual número são o nome e o tempo que estão na tela.
// naMao: o operador digitou nome ou tempo depois de mexer no número.
let estado = null, ultimoCodigo = '', noPainel = null, pedido = 0, caiu = false, testandoLink = false;
// Digitado na mão depois do último envio/busca; tempoDoSite: o tempo na tela veio da busca; lugarMexido: colocação escolhida para este atleta.
let nomeNaMao = false, tempoNaMao = false, tempoDoSite = false, lugarMexido = false;
const naMao = () => nomeNaMao || tempoNaMao;
function soltarMao() { nomeNaMao = tempoNaMao = false; }

async function pedir(url, corpo, limite) {
  const op = corpo === undefined ? { headers: { 'X-Operador': '1' } } : { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-Operador': '1' }, body: JSON.stringify(corpo) };
  if (limite) op.signal = AbortSignal.timeout(limite);
  const resp = await fetch(url, op);
  if (!resp.ok) {
    // O servidor respondeu, mas com erro: mostra o que ele disse (isso não é falta de conexão).
    let d = null; try { d = await resp.json(); } catch (e) {}
    const erro = new Error('Erro ' + resp.status);
    erro.mensagem = (d && d.mensagem) || 'O operador respondeu com erro ' + resp.status + '. Veja a última linha da janela preta.';
    throw erro;
  }
  return resp.json();
}
const falha = e => (e && e.mensagem) || SEM_CONEXAO;
function status(msg, tipo) { $('status').textContent = msg; $('status').className = 'status ' + (tipo || ''); }
function lerLugar() { return lugares.find(r => r.checked).value; }
// ---- artes da corrida: "" é a genérica; "auto" acompanha a colocação escolhida.
const artes = () => (estado && estado.corrida.artes) || [];
const arteDe = id => artes().find(a => a.id === id) || (estado && estado.corrida);
function arteEscolhida() {
  const v = $('arte').value;
  if (v !== 'auto') return artes().some(a => a.id === v) ? v : '';
  const lugar = lerLugar(), a = lugar && artes().find(x => x.lugar === lugar);
  return a ? a.id : '';
}
// Foto geral: arte sem atleta (logo e patrocínios), com botão próprio. Não entra no menu de artes.
const arteGeral = () => artes().find(a => a.lugar === 'geral');
// Tema que está no painel: '' (claro) ou 'escuro'. Muda na hora, sem precisar mandar o atleta de novo.
let tema = '';
// De quem são o nome, o tempo e a colocação que ficaram na tela depois que o painel foi esvaziado pela foto geral.
let donoDaTela = '';
const temEscuro = () => !!estado && [estado.corrida, ...artes()].some(a => a.fundo_escuro);
const comTema = a => ({ ...a, fundo: tema === 'escuro' && a.fundo_escuro ? a.fundo_escuro : a.fundo, logo: estado.corrida.logo });
function nomeArte(id) { const a = artes().find(x => x.id === id); return a ? a.nome : 'Genérica'; }
// A arte escolhida tem esse campo? (nem toda arte tem colocação, por exemplo)
function tem(k, arte = arteEscolhida()) { return !!(estado && arteDe(arte).campos[k].ativo); }
// No automático, os botões de colocação ficam enquanto alguma arte tiver colocação: são eles que escolhem a arte.
function mostraCampo(k) { return $('arte').value === 'auto' && k === 'colocacao' ? !!estado && [estado.corrida, ...artes()].some(a => a.campos[k].ativo) : tem(k); }
function porLugar(v) { (lugares.find(r => r.value === v) || lugares[lugares.length - 1]).checked = true; }
// Painéis antigos guardavam "NOME:" e "TEMPO:" quando estavam limpos.
function arrumar(d) {
  const t = v => String(v || '').trim(), arte = artes().some(a => a.id === d.arte) ? d.arte : '';
  return { arte, colocacao: tem('colocacao', arte) ? t(d.colocacao) : '', nome: t(d.nome) === 'NOME:' ? '' : t(d.nome), tempo: !tem('tempo', arte) || t(d.tempo) === 'TEMPO:' ? '' : t(d.tempo) };
}
function rascunho() { return arrumar({ arte: arteEscolhida(), colocacao: lerLugar(), nome: $('nome').value, tempo: $('tempo').value }); }
function vazio(d) { return !d.colocacao && !d.nome && !d.tempo; }
function liberarBusca() { pedido++; $('buscar').disabled = $('rebuscar').disabled = false; }

function atualizarTela() {
  if (!estado) return;
  acertarArte();
  const r = rascunho(), s = $('selo');
  $('previa').contentWindow.postMessage({ previa: r }, location.origin);
  if (caiu) { s.textContent = 'Sem conexão com o operador'; s.className = 'selo erro'; return; }
  if (!noPainel) return;
  const na = noPainel.arte, geral = arteGeral();
  $('grupoTema').hidden = !temEscuro();
  document.querySelectorAll('#grupoTema button').forEach(b => b.setAttribute('aria-pressed', b.dataset.tema === tema));
  $('geral').hidden = !geral;
  $('agoraTexto').textContent = (vazio(noPainel) ? 'Só a arte, sem atleta.' : [noPainel.colocacao, tem('nome', na) ? noPainel.nome || 'sem nome' : 'nome desligado na arte', tem('tempo', na) ? noPainel.tempo || 'sem tempo' : ''].filter(Boolean).join(' · ')) + (artes().length ? ' · Arte: ' + nomeArte(na) : '') + (tema && temEscuro() ? ' · Tema escuro' : '');
  if (vazio(r) && vazio(noPainel) && geral && na === geral.id) { s.textContent = 'Foto geral no painel'; s.className = 'selo bom'; return; }
  if (vazio(r) && vazio(noPainel) && r.arte === noPainel.arte) { s.textContent = 'Painel sem atleta'; s.className = 'selo'; return; }
  const igual = JSON.stringify(r) === JSON.stringify(noPainel);
  s.textContent = igual ? 'Já está no painel' : 'Ainda não foi para o painel';
  s.className = 'selo ' + (igual ? 'bom' : 'atencao');
}

// Deixa a prévia e os campos da tela de acordo com a arte escolhida.
let naTela = null, artePrevia = null;
function acertarArte() {
  const agora = { tempo: mostraCampo('tempo'), colocacao: mostraCampo('colocacao') };
  // Campo ligado ou desligado (na configuração ou pela troca de arte): o valor que estava nele era de outro atleta.
  if (naTela && naTela.tempo !== agora.tempo) { $('tempo').value = ''; tempoDoSite = tempoNaMao = false; }
  if (naTela && naTela.colocacao !== agora.colocacao) porLugar('');
  naTela = agora;
  $('grupoColocacao').hidden = !agora.colocacao;
  $('grupoTempo').hidden = !agora.tempo;
  $('dados').classList.toggle('semTempo', !agora.tempo);
  const id = arteEscolhida(), chave = id + '|' + tema;
  $('semArte').hidden = !!arteDe(id).fundo;
  if (artePrevia !== chave) { artePrevia = chave; enviarArtePrevia(); }
}
function enviarArtePrevia() { if (estado) $('previa').contentWindow.postMessage({ modelo: comTema(arteDe(arteEscolhida())) }, location.origin); }

// Menu de artes. A escolha fica guardada neste navegador, separada por corrida.
function montarMenuArtes() {
  const c = estado.corrida, extras = artes().filter(a => a.lugar !== 'geral'), auto = extras.some(a => a.lugar);
  let v = null; try { v = localStorage.getItem('arte-' + c.id); } catch (e) {}
  const op = [new Option('Genérica', ''), ...extras.map(a => new Option(a.nome, a.id))];
  if (auto) op.push(new Option('Automática: muda com a colocação', 'auto'));
  $('arte').replaceChildren(...op);
  // Sem escolha guardada, vale a automática: o operador marca a colocação e a arte certa vem junto.
  $('arte').value = op.some(x => x.value === v) ? v : auto ? 'auto' : '';
  // A linha da arte tem o menu (quando há mais de uma arte) e o botão da foto geral (quando a corrida tem essa arte).
  $('grupoArte').hidden = !extras.length && !arteGeral();
  $('arte').hidden = $('rotuloArte').hidden = !extras.length;
}

function aplicarEstado(e) {
  if (!estado || estado.corrida.id !== e.corrida.id) naTela = null;
  estado = e;
  const c = e.corrida;
  montarMenuArtes();
  document.title = 'Operador - ' + c.nome;
  $('nomeCorrida').textContent = c.nome;
  $('fonte').textContent = c.fonte ? 'Buscando em: ' + c.fonte : 'Sem link de resultado: digite nome e tempo na mão';
  $('fonte').className = c.fonte ? 'fonte' : 'fonte sem';
  $('trocarLink').textContent = c.link ? 'Trocar link' : 'Colocar link';
  if (typeof e.total_buscas === 'number') $('contador').textContent = e.total_buscas;
  artePrevia = null; acertarArte();
}

function limparFormulario() {
  liberarBusca();
  $('codigo').value = $('nome').value = $('tempo').value = ultimoCodigo = '';
  soltarMao(); tempoDoSite = lugarMexido = false; donoDaTela = '';
  porLugar('');
  $('trecho').textContent = 'Nada ainda.';
}

async function buscar(forcar) {
  const codigo = $('codigo').value.trim();
  if (!codigo) { status('Digite um número primeiro.', 'atencao'); $('codigo').focus(); return; }
  const meu = ++pedido, outro = codigo !== ultimoCodigo;
  $('buscar').disabled = $('rebuscar').disabled = true;
  status(forcar ? 'Buscando de novo no site...' : 'Buscando...');
  // Atleta diferente: a colocação é escolhida de novo. Zera já no começo, para valer a que
  // o operador escolher enquanto a busca roda.
  if (outro && !lugarMexido) { porLugar(''); atualizarTela(); }
  // Busca que não achou (ou falhou) um número novo: some o atleta anterior, a não ser que
  // o operador já tenha digitado nome e tempo na mão para este número.
  const naoAchou = () => {
    if (outro) { if (!nomeNaMao) $('nome').value = ''; if (!tempoNaMao) { $('tempo').value = ''; tempoDoSite = false; } }
    ultimoCodigo = codigo;
  };
  try {
    const d = await pedir('/buscar?codigo=' + encodeURIComponent(codigo) + (forcar ? '&forcar=1' : ''));
    if (typeof d.total_buscas === 'number') $('contador').textContent = d.total_buscas;
    // O número foi trocado enquanto buscava: esta resposta já não serve.
    if (meu !== pedido) return;
    status(d.mensagem || 'Busca finalizada.', !d.ok ? 'erro' : d.tempo || !tem('tempo') ? 'bom' : 'atencao');
    $('trecho').textContent = d.trecho || 'Nada encontrado para esse número.';
    if (d.ok) {
      $('nome').value = d.nome || '';
      // Atleta diferente nunca herda o tempo do anterior. Mesmo atleta ainda sem tempo no
      // site: fica o tempo que o operador digitou.
      if (d.tempo || outro || tempoDoSite) $('tempo').value = d.tempo || '';
      tempoDoSite = !!d.tempo;
      ultimoCodigo = codigo; soltarMao();
    } else naoAchou();
  } catch (e) {
    if (meu === pedido) { status(falha(e), 'erro'); naoAchou(); }
  } finally {
    if (meu === pedido) $('buscar').disabled = $('rebuscar').disabled = false;
    atualizarTela();
  }
}

async function mandar() {
  const r = rascunho();
  // Sem atleta nenhum, nem na tela nem no painel: dá para trocar só a arte.
  const soArte = vazio(r) && noPainel && vazio(noPainel) && r.arte !== noPainel.arte;
  if (!r.nome && !r.tempo && !soArte) { status(tem('tempo') ? 'Preencha o nome e o tempo antes de mandar.' : 'Preencha o nome antes de mandar.', 'atencao'); return; }
  // O nome e o tempo na tela ainda podem ser do atleta anterior.
  if ($('buscar').disabled) { status('Espere a busca terminar antes de mandar.', 'atencao'); return; }
  const codigo = $('codigo').value.trim();
  if (codigo && codigo !== ultimoCodigo && (!naMao() || (r.nome && !nomeNaMao) || (r.tempo && !tempoNaMao) || (r.colocacao && !lugarMexido))) { status('O número de peito mudou. Aperte Enter para buscar antes de mandar.', 'erro'); $('codigo').focus(); return; }
  if ($('mandar').disabled) return;
  // Atleta digitado sem número: se só o nome mudou, o tempo e a colocação ainda são de quem está no painel.
  const dono = (noPainel && noPainel.nome) || donoDaTela;
  if (!codigo && dono && r.nome && r.nome !== dono) {
    const velho = [r.tempo && !tempoNaMao && 'o tempo ' + r.tempo, r.colocacao && !lugarMexido && 'a colocação ' + r.colocacao].filter(Boolean);
    if (velho.length && !confirm('Atenção: ' + velho.join(' e ') + ' ainda ' + (velho.length > 1 ? 'são' : 'é') + ' de ' + dono + '. Mandar assim mesmo para ' + r.nome + '?')) { status('Não foi para o painel. Confira o tempo e a colocação.', 'atencao'); return; }
  }
  $('mandar').disabled = true; status('Mandando para o painel...');
  try {
    const d = await pedir('/atualizar', { codigo, ...r }, 5000);
    noPainel = arrumar(d.dados);
    ultimoCodigo = codigo; soltarMao(); lugarMexido = false; donoDaTela = r.nome;
    const falta = [!r.nome && 'nome', tem('tempo') && !r.tempo && 'tempo', tem('colocacao') && !r.colocacao && 'colocação'].filter(Boolean);
    if (d.aviso) status(d.aviso, 'atencao');
    else if (soArte) status('Arte trocada no painel, sem atleta.', 'bom');
    else if (r.nome && !tem('nome')) status('Foi para o painel SEM O NOME: nesta arte o Nome está desligado. Ligue em Configurar, aba Nome, "Mostrar no painel".', 'erro');
    else status(falta.length ? 'Foi para o painel sem ' + falta.join(' e sem ') + '.' : 'Foi para o painel.', falta.length ? 'atencao' : 'bom');
    // Pronto para digitar o próximo número por cima.
    $('codigo').focus(); $('codigo').select();
  } catch (e) {
    if (e.mensagem) status(e.mensagem, 'erro');
    else { caiu = true; status(SEM_CONEXAO + ' Confira em "No painel agora" se o atleta chegou a ir.', 'erro'); }
  }
  $('mandar').disabled = false;
  atualizarTela();
}

// Foto geral: tira o atleta do painel e põe a arte só com a logo e os patrocínios. O que está digitado continua na tela.
async function fotoGeral() {
  const a = arteGeral();
  if (!a) return;
  try {
    noPainel = arrumar((await pedir('/atualizar', { codigo: '', colocacao: '', nome: '', tempo: '', arte: a.id }, 5000)).dados);
    status('Foto geral no painel: só a logo e os patrocínios.', 'bom');
    // Pronto para o próximo número; sem isso o teclado ficaria no botão e o Ctrl+Enter mandaria o atleta anterior.
    $('codigo').focus(); $('codigo').select();
  } catch (e) { status(falha(e), 'erro'); }
  atualizarTela();
}

async function trocarTema(novo) {
  if (novo === tema || !estado) return;
  try {
    const d = await pedir('/tema', { tema: novo, corrida: estado.corrida.id }, 5000);
    if (!d.ok) { status(d.mensagem, 'erro'); return; }
    tema = d.dados.tema === 'escuro' ? 'escuro' : '';
    status(d.aviso || (tema ? 'Tema escuro no painel.' : 'Tema claro no painel.'), d.aviso ? 'atencao' : 'bom');
  } catch (e) { status(falha(e), 'erro'); }
  atualizarTela();
}

async function limpar() {
  try {
    noPainel = arrumar((await pedir('/atualizar', { codigo: '', colocacao: '', nome: '', tempo: '', arte: $('arte').value === 'auto' ? '' : arteEscolhida() })).dados);
    limparFormulario();
    status('Painel limpo.', 'bom');
    $('codigo').focus();
  } catch (e) { status(falha(e), 'erro'); }
  atualizarTela();
}

// Põe os dois-pontos enquanto o operador digita só os números.
function mascaraTempo(e) {
  const el = $('tempo');
  // Apagando para corrigir um número no meio: não reorganiza nada.
  if (e && e.inputType && e.inputType.startsWith('delete')) return;
  const v = el.value.replace(/(:\d{2})[.,]\d+\s*$/, '$1'); // tira décimos colados junto ("1:05:20.1")
  let novo = v;
  // Tempo de 100 minutos ou mais (105:20) já vem pronto da busca e fica como está.
  if (!/^\d{3,}:\d{2}$/.test(v)) {
    const d = v.replace(/\D/g, '').slice(0, 6), n = d.length;
    novo = n <= 2 ? d : n <= 4 ? d.slice(0, n - 2) + ':' + d.slice(-2) : d.slice(0, n - 4) + ':' + d.slice(-4, -2) + ':' + d.slice(-2);
  }
  if (novo !== el.value) el.value = novo;
}

$('buscar').onclick = () => buscar(false);
$('rebuscar').onclick = () => buscar(true);
$('mandar').onclick = mandar;
$('limpar').onclick = limpar;
$('geral').onclick = fotoGeral;
document.querySelectorAll('#grupoTema button').forEach(b => b.onclick = () => trocarTema(b.dataset.tema));
$('abrirSite').onclick = () => estado && estado.corrida.link ? window.open(estado.corrida.link, '_blank', 'noopener') : status('Ainda não tem link de resultado. Clique em Colocar link, no topo da tela.', 'atencao');
$('zerar').onclick = async () => {
  if (!confirm('Zerar a contagem de buscas desta corrida?')) return;
  try { $('contador').textContent = (await pedir('/contador/zerar', {})).total_buscas; } catch (e) { status(falha(e), 'erro'); }
};

$('trocarLink').onclick = () => { $('novoLink').value = estado ? estado.corrida.link : ''; $('erroLink').textContent = ''; $('janelaLink').showModal(); $('novoLink').select(); };
// Enquanto o link é testado ele já foi trocado no servidor: a janela não fecha antes da resposta.
$('cancelarLink').onclick = () => { if (!testandoLink) $('janelaLink').close(); };
$('janelaLink').addEventListener('close', () => { if (testandoLink) $('janelaLink').showModal(); });
$('formLink').onsubmit = async e => {
  e.preventDefault();
  if ($('salvarLink').disabled) return;
  testandoLink = $('salvarLink').disabled = $('cancelarLink').disabled = true; $('salvarLink').textContent = 'Testando o link...'; $('erroLink').textContent = '';
  try {
    const d = await pedir('/link', { link: $('novoLink').value });
    if (!d.ok) { $('erroLink').textContent = d.mensagem; return; }
    // Busca que ainda estava em andamento era do link anterior.
    liberarBusca();
    // Link novo: o atleta que estava na tela era do link anterior (o painel não muda).
    if (d.trocou) limparFormulario();
    if (d.corrida) aplicarEstado(d);
    testandoLink = false;
    $('janelaLink').close();
    status(d.mensagem, d.tipo);
    $('codigo').focus(); $('codigo').select();
  } catch (err) { $('erroLink').textContent = falha(err); }
  finally { testandoLink = $('salvarLink').disabled = $('cancelarLink').disabled = false; $('salvarLink').textContent = 'Salvar e testar'; atualizarTela(); }
};

$('codigo').addEventListener('keydown', e => { if (e.key === 'Enter' && !e.ctrlKey && !$('buscar').disabled) buscar(false); });
$('codigo').addEventListener('input', () => {
  const buscando = $('buscar').disabled;
  liberarBusca();
  // Sem número antes, o que foi digitado na mão já é deste atleta.
  if (ultimoCodigo || buscando) { soltarMao(); lugarMexido = false; }
  if ($('codigo').value.trim() === ultimoCodigo) status(ultimoCodigo ? 'Nome e tempo abaixo são do número ' + ultimoCodigo + '.' : 'Digite o número e aperte Enter.');
  else status('Número novo: aperte Enter para buscar.' + ($('nome').value ? ' O nome abaixo ainda é o anterior.' : ''), 'atencao');
});
$('nome').addEventListener('input', () => { nomeNaMao = true; atualizarTela(); });
$('tempo').addEventListener('input', e => { tempoNaMao = true; tempoDoSite = false; mascaraTempo(e); atualizarTela(); });
$('arte').onchange = () => {
  try { localStorage.setItem('arte-' + estado.corrida.id, $('arte').value); } catch (e) {}
  atualizarTela();
};
lugares.forEach(r => r.addEventListener('change', () => { lugarMexido = true; atualizarTela(); }));
document.addEventListener('keydown', e => { if (e.key === 'Enter' && e.ctrlKey && !$('janelaLink').open) { e.preventDefault(); mandar(); } });
// As telas do painel avisam quando carregaram a arte e qual a proporção dela.
addEventListener('message', e => {
  if (e.origin !== location.origin || !e.data || !e.data.proporcao) return;
  $('previa').style.aspectRatio = $('vivo').style.aspectRatio = e.data.proporcao;
  document.documentElement.style.setProperty('--proporcao', e.data.proporcao);
  if (e.source === $('previa').contentWindow) enviarArtePrevia(); // a prévia pode ter aberto com a genérica
  atualizarTela();
});

async function acompanhar() {
  try {
    const d = await pedir('/dados.json?c=' + Date.now(), undefined, 4000), primeira = !noPainel;
    // Trocaram a arte, os campos ou a corrida (aqui ou na tela de configurar).
    if (!estado || d.corrida !== estado.corrida.id || d.versao !== estado.corrida.versao) {
      const novo = await pedir('/estado.json?c=' + Date.now(), undefined, 4000);
      // Lido só agora, depois da espera: se o link foi trocado nesta mesma tela enquanto isso, não é "outra tela".
      const outra = estado && d.corrida !== estado.corrida.id, linkAntes = estado && estado.corrida.link;
      aplicarEstado(novo);
      if (outra) { limparFormulario(); status('A corrida em uso agora é ' + estado.corrida.nome + '.', 'atencao'); }
      // O link foi trocado em outra aba: o atleta na tela era do link anterior.
      else if (linkAntes !== null && linkAntes !== estado.corrida.link) { limparFormulario(); status('O link do resultado foi trocado em outra tela.', 'atencao'); }
    }
    noPainel = arrumar(d); caiu = false;
    tema = d.tema === 'escuro' ? 'escuro' : '';
    // Ao abrir ou dar F5, começa com quem já está no painel.
    if (primeira && noPainel.arte && $('arte').value !== 'auto' && [...$('arte').options].some(x => x.value === noPainel.arte)) $('arte').value = noPainel.arte;
    if (primeira && !vazio(noPainel) && !$('codigo').value && !$('nome').value && !$('tempo').value) {
      $('codigo').value = ultimoCodigo = d.codigo || '';
      $('nome').value = noPainel.nome; $('tempo').value = noPainel.tempo; porLugar(noPainel.colocacao);
      $('codigo').select();
    }
  } catch (e) { caiu = true; }
  atualizarTela();
  setTimeout(acompanhar, 1000);
}
acompanhar();
