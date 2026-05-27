// R1 Hub — Outlook Add-in
// app.js

const DEFAULTS = [
  {id:'d01',cat:'cliente',icon:'📧',title:'Primeira proposta ao cliente',tags:['proposta','cliente'],body:'Olá, [NOME DO CLIENTE]!\n\nEspero que esteja bem.\n\nMe chamo [SEU NOME], sou Assistente Comercial do Grupo R1 no Hotel Grand Hyatt.\n\nA R1 Audiovisual é especializada em soluções completas de audiovisual, cenografia e tecnologia para eventos, atuando nos principais espaços e hotéis de São Paulo, sempre com foco em qualidade e excelência.\n\nConforme solicitado, segue em anexo a proposta elaborada para o seu evento. Coloco-me à disposição para esclarecer dúvidas ou realizar ajustes necessários.\n\nAguardo seu retorno e será um prazer fazer parte deste projeto.\n\nAtenciosamente'},
  {id:'d02',cat:'cliente',icon:'📧',title:'Solicitar informações faltantes',tags:['lead','dados'],body:'Olá, [NOME DO CLIENTE]!\n\nEspero que esteja bem.\n\nPara que possamos seguir com a elaboração de uma proposta, poderia, por gentileza, compartilhar mais informações sobre a dinâmica do seu evento, bem como a sala prevista e o período disponível para montagem?\n\nSerá um prazer fazer parte da realização desse projeto.\n\nAguardo seu retorno e fico à disposição em caso de dúvidas.'},
  {id:'d03',cat:'cliente',icon:'🇺🇸',title:'Primeira proposta — inglês',tags:['proposta','inglês'],body:'Hello, [CLIENT NAME]!\n\nI hope you\'re doing well.\n\nMy name is [YOUR NAME], and I am a Commercial Assistant from Grupo R1 at the Grand Hyatt.\n\nR1 Audiovisual specializes in complete audiovisual, scenography, and technology solutions for events. As requested, please find attached the proposal for your event.\n\nI look forward to hearing from you.\n\nBest regards'},
  {id:'d04',cat:'cliente',icon:'💰',title:'Solicitar dados para faturamento',tags:['faturamento','confirmação'],body:'Olá, [NOME DO CLIENTE]!\n\nFicamos muito felizes com a confirmação e será um prazer fazer parte da realização do seu evento!\n\nPara darmos andamento ao faturamento e emissão do contrato, poderia nos encaminhar:\n\n- Ficha cadastral da empresa:\n- Forma de pagamento (PIX ou Cartão):\n- Nome e e-mail do responsável legal:\n- Nome e e-mail de uma testemunha:\n\nAguardo seu retorno e fico à disposição.'},
  {id:'d05',cat:'followup',icon:'🔄',title:'Follow-up sem resposta',tags:['followup'],body:'Olá, [NOME DO CLIENTE]!\n\nGostaria de verificar se você teve a oportunidade de analisar o orçamento encaminhado anteriormente.\n\nFico à disposição para esclarecer dúvidas ou ajustar a proposta.\n\nAguardo o seu retorno.'},
  {id:'d06',cat:'posvenda',icon:'🧾',title:'Solicitar comprovante de pagamento',tags:['pagamento','comprovante'],body:'Olá, [NOME DO CLIENTE]!\n\nPoderia, por gentileza, nos encaminhar o comprovante de pagamento referente ao Evento [NOME DO EVENTO] realizado em [DATA]?\n\nAguardo seu retorno e agradeço desde já.'},
  {id:'d07',cat:'posvenda',icon:'💰',title:'Cobrar extra pós-evento',tags:['extra','cobrança'],body:'Olá, [NOME DO CLIENTE]!\n\nConforme alinhado no dia do evento, houve necessidade de itens adicionais não contemplados na proposta inicial.\n\nSegue em anexo a relação dos extras com os respectivos valores. Como prefere realizar o pagamento?\n\nAguardo seu retorno.'},
  {id:'d08',cat:'interno',icon:'🔒',title:'Solicitar emissão de fatura',tags:['fatura','OS'],body:'Olá pessoal, tudo bem?\n\nPoderiam, por gentileza, faturar a OS [NÚMERO DA OS]?\n\nFaturado via: [FORMA DE PAGAMENTO]\nNome: [NOME DO CLIENTE] | E-mail: [EMAIL]\n\nObrigada!'},
  {id:'d09',cat:'interno',icon:'🔒',title:'Solicitar link de pagamento',tags:['pagamento','link'],body:'Olá pessoal, tudo bem?\n\nPoderiam enviar o link de pagamento em [FORMA DE PAGAMENTO] da OS [NÚMERO DA OS]?\n\nAgradeço desde já e fico no aguardo.'},
  {id:'d10',cat:'interno',icon:'🔒',title:'Solicitar contrato (João)',tags:['contrato','João'],body:'Bom dia, João! Tudo bem?\n\nPoderia gerar o link para assinatura da OS [NÚMERO DA OS]?\n\nResponsável: [NOME] — [EMAIL]\nTestemunha: [NOME] — [EMAIL]\n\nR1: Eduardo Darini - eduardo.darini@r1audiovisual.com.br\n\nObrigada!'},
  {id:'d11',cat:'interno',icon:'🔒',title:'Cotação TES Cenografia',tags:['TES','cenografia'],body:'Olá, pessoal! Tudo bem?\n\nEvento: [NOME] | Data: [DATA]\nLocal: [LOCAL E SALA] | Montagem: [HORÁRIO]\nItens: [DESCREVER] | Cliente: [NOME DA EMPRESA]\n\nFico no aguardo, obrigada!'},
  {id:'d12',cat:'interno',icon:'🔒',title:'Confirmação logística (Charlles)',tags:['logística','Charlles'],body:'Bom dia, Charlles! Tudo bem?\n\nConfirmado, podemos dar andamento.\n\nOS: [NÚMERO DA OS] | Evento: [NOME]\nItens: [LISTAR]\nEntrega: [DATA E HORA] | Retirada: [DATA E HORA]\nLocal: [LOCAL E SALA] | Contato: [NOME E TELEFONE]'},
];

const CATS = [
  {id:'todos',    label:'🗂 Todos'},
  {id:'cliente',  label:'📧 Cliente'},
  {id:'interno',  label:'🔒 Interno'},
  {id:'followup', label:'🔄 Follow-up'},
  {id:'posvenda', label:'🤝 Pós-venda'},
];

const NAMES = {julia:'Julia', eduardo:'Eduardo', joao:'João'};

let user      = null;
let tmpls     = [];
let activeCat = 'todos';
let selId     = null;
let editId    = null;
let toastTimer;
let officeReady = false;

// ── OFFICE.JS INIT ──
Office.onReady(() => {
  officeReady = true;
});

// ── STORAGE (localStorage como fallback para add-ins) ──
const sk = () => 'r1v4_' + (user || 'anon');

function storageGet(key, cb) {
  try {
    const val = localStorage.getItem(key);
    cb(val ? JSON.parse(val) : null);
  } catch(e) { cb(null); }
}

function storageSet(key, val) {
  try { localStorage.setItem(key, JSON.stringify(val)); } catch(e) {}
}

// ── HELPERS ──
function go(id) {
  document.querySelectorAll('.screen').forEach(s => s.classList.remove('active'));
  document.getElementById(id).classList.add('active');
}

function esc(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

function toast(m) {
  const el = document.getElementById('toast');
  el.textContent = m;
  el.style.display = 'block';
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.style.display = 'none'; }, 2500);
}

// ── LOGIN ──
function login(k) {
  user = k;
  storageSet('r1_user', k);
  document.getElementById('hdr-sub').textContent = NAMES[k] || k;
  document.getElementById('btn-trocar').style.display = '';
  loadTmpls();
  go('s-main');
}

function goLogin() {
  go('s-login');
  document.getElementById('btn-trocar').style.display = 'none';
  document.getElementById('hdr-sub').textContent = 'Grand Hyatt SP';
}

// ── TEMPLATES ──
function loadTmpls() {
  storageGet(sk(), data => {
    tmpls = data || DEFAULTS.map(t => Object.assign({}, t));
    renderCats();
    renderList();
  });
}

function saveTmpls() {
  storageSet(sk(), tmpls);
}

// ── CATEGORIES ──
function renderCats() {
  const counts = {};
  tmpls.forEach(t => { counts[t.cat] = (counts[t.cat] || 0) + 1; });
  document.getElementById('cats').innerHTML = CATS.map(x => {
    const n = x.id === 'todos' ? tmpls.length : (counts[x.id] || 0);
    const active = activeCat === x.id ? 'active' : '';
    return '<button class="cat ' + active + '" data-cat="' + x.id + '">' + x.label + ' <span style="opacity:.5">' + n + '</span></button>';
  }).join('');
  document.querySelectorAll('.cat').forEach(btn => {
    btn.addEventListener('click', () => {
      activeCat = btn.dataset.cat;
      renderCats();
      renderList();
    });
  });
}

// ── LIST ──
function renderList() {
  const q = (document.getElementById('srch').value || '').toLowerCase().trim();
  let data = tmpls;
  if (activeCat !== 'todos') data = data.filter(t => t.cat === activeCat);
  if (q) data = data.filter(t =>
    t.title.toLowerCase().includes(q) ||
    (t.tags || []).some(g => g.toLowerCase().includes(q)) ||
    t.body.toLowerCase().includes(q)
  );
  if (!data.length) {
    document.getElementById('list').innerHTML = '<div class="empty">Nenhum resultado</div>';
    return;
  }
  document.getElementById('list').innerHTML = data.map(t =>
    '<div class="ti" data-id="' + t.id + '">' +
      '<div class="ti-body">' +
        '<div class="ti-title">' + esc(t.icon || '📋') + ' ' + esc(t.title) + '</div>' +
        '<div class="ti-prev">' + esc(t.body.replace(/\n/g, ' ').substring(0, 60)) + '…</div>' +
        '<div class="ti-tags">' + (t.tags || []).slice(0,3).map(g => '<span class="ttag">' + esc(g) + '</span>').join('') + '</div>' +
      '</div>' +
      '<button class="edit-ic" data-edit="' + t.id + '" title="Editar">✏️</button>' +
    '</div>'
  ).join('');

  document.querySelectorAll('.ti').forEach(el => {
    el.addEventListener('click', e => {
      if (e.target.closest('.edit-ic')) return;
      openDetail(el.dataset.id);
    });
  });
  document.querySelectorAll('.edit-ic').forEach(btn => {
    btn.addEventListener('click', e => {
      e.stopPropagation();
      openEditor(btn.dataset.edit);
    });
  });
}

// ── DETAIL ──
function openDetail(id) {
  const t = tmpls.find(x => x.id === id);
  if (!t) return;
  selId = id;
  document.getElementById('d-title').textContent = (t.icon || '📋') + ' ' + t.title;
  document.getElementById('d-content').textContent = t.body;
  const ib = document.getElementById('insert-btn');
  ib.textContent = '✉️ Inserir no e-mail';
  ib.classList.remove('ok');
  go('s-detail');
}

// ── INSERT INTO EMAIL (Office.js) ──
function insertTemplate() {
  const t = tmpls.find(x => x.id === selId);
  if (!t) return;

  if (officeReady && Office.context && Office.context.mailbox && Office.context.mailbox.item) {
    const item = Office.context.mailbox.item;
    // Converte quebras de linha em <br> para inserir como HTML
    const html = '<p>' + t.body
      .replace(/&/g,'&amp;')
      .replace(/</g,'&lt;')
      .replace(/>/g,'&gt;')
      .replace(/\n\n/g,'</p><p>')
      .replace(/\n/g,'<br>') + '</p>';

    if (item.body && item.body.setAsync) {
      item.body.setAsync(html, {coercionType: Office.CoercionType.Html}, result => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          const ib = document.getElementById('insert-btn');
          ib.textContent = '✓ Inserido!';
          ib.classList.add('ok');
          toast('✉️ Template inserido no e-mail!');
          setTimeout(() => { ib.textContent = '✉️ Inserir no e-mail'; ib.classList.remove('ok'); }, 2500);
        } else {
          toast('⚠️ Erro ao inserir. Tente copiar.');
        }
      });
    } else {
      // Modo leitura: só copia
      copyTemplate();
      toast('📋 Copiado! (modo leitura — abra um novo e-mail para inserir)');
    }
  } else {
    // Fallback fora do Outlook
    copyTemplate();
    toast('📋 Copiado para a área de transferência!');
  }
}

function copyTemplate() {
  const t = tmpls.find(x => x.id === selId);
  if (!t) return;
  navigator.clipboard.writeText(t.body).then(() => {
    toast('📋 Copiado!');
  }).catch(() => {
    // fallback para ambientes sem clipboard API
    const ta = document.createElement('textarea');
    ta.value = t.body;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand('copy');
    document.body.removeChild(ta);
    toast('📋 Copiado!');
  });
}

// ── EDITOR ──
function openEditor(id) {
  editId = id || null;
  const delBtn = document.getElementById('btn-del');
  document.getElementById('ed-title').textContent = id ? 'Editar Template' : 'Novo Template';
  if (id) {
    const t = tmpls.find(x => x.id === id);
    if (t) {
      document.getElementById('f-title').value = t.title || '';
      document.getElementById('f-cat').value   = t.cat   || '';
      document.getElementById('f-icon').value  = t.icon  || '';
      document.getElementById('f-tags').value  = (t.tags || []).join(', ');
      document.getElementById('f-body').value  = t.body  || '';
    }
    delBtn.style.display = '';
  } else {
    document.getElementById('f-title').value = '';
    document.getElementById('f-cat').value   = '';
    document.getElementById('f-icon').value  = '📧';
    document.getElementById('f-tags').value  = '';
    document.getElementById('f-body').value  = '';
    delBtn.style.display = 'none';
  }
  go('s-editor');
}

function saveTemplate() {
  const title = document.getElementById('f-title').value.trim();
  const cat   = document.getElementById('f-cat').value;
  const icon  = document.getElementById('f-icon').value.trim() || '📧';
  const tags  = document.getElementById('f-tags').value.split(',').map(s => s.trim()).filter(Boolean);
  const body  = document.getElementById('f-body').value.trim();
  if (!title) { toast('⚠️ Preencha o título.'); return; }
  if (!cat)   { toast('⚠️ Selecione uma categoria.'); return; }
  if (!body)  { toast('⚠️ O conteúdo não pode estar vazio.'); return; }
  if (editId) {
    const i = tmpls.findIndex(t => t.id === editId);
    if (i !== -1) tmpls[i] = Object.assign({}, tmpls[i], {title, cat, icon, tags, body});
    toast('✅ Template atualizado!');
  } else {
    tmpls.unshift({id: 'u' + Date.now(), title, cat, icon, tags, body});
    toast('✅ Template criado!');
  }
  saveTmpls();
  go('s-main');
  renderCats();
  renderList();
}

function deleteTemplate() {
  const t = tmpls.find(x => x.id === editId);
  if (!t) return;
  if (!confirm('Excluir "' + t.title + '"?')) return;
  tmpls = tmpls.filter(x => x.id !== editId);
  saveTmpls();
  go('s-main');
  renderCats();
  renderList();
  toast('🗑 Template excluído.');
}

// ── INIT ──
document.addEventListener('DOMContentLoaded', () => {

  document.querySelectorAll('.user-btn').forEach(btn => {
    btn.addEventListener('click', () => login(btn.dataset.user));
  });

  document.getElementById('btn-trocar').addEventListener('click', goLogin);
  document.getElementById('srch').addEventListener('input', renderList);
  document.getElementById('btn-new-tmpl').addEventListener('click', () => openEditor(null));

  document.getElementById('btn-detail-back').addEventListener('click', () => go('s-main'));
  document.getElementById('btn-detail-edit').addEventListener('click', () => openEditor(selId));
  document.getElementById('insert-btn').addEventListener('click', insertTemplate);
  document.getElementById('copy-btn').addEventListener('click', copyTemplate);

  document.getElementById('btn-editor-back').addEventListener('click',   () => go('s-main'));
  document.getElementById('btn-editor-cancel').addEventListener('click', () => go('s-main'));
  document.getElementById('btn-save').addEventListener('click', saveTemplate);
  document.getElementById('btn-del').addEventListener('click',  deleteTemplate);

  // Restaurar último usuário
  storageGet('r1_user', val => {
    if (val) login(val);
  });
});
