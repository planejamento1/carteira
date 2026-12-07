import { mountOrdensCnpa } from './public/ordens-cnpa.js';
let cnpa;
import {
  mountAppropriacao, mountApropriacoesSemanais, renderPlanningOverview,
} from './public/indicadores.js';
import { access, session, uploadSource, watchSource } from './public/firebase.js';
import { mountProgramacao } from './public/programacao.js';
import { createConfAent, mountConfAent, renderConfOverview } from './public/conf-aent.js';
import { mountCarteiraOrdens } from './public/carteira-ordens.js';
import { mountNivelamento } from './public/nivelamento.js';

const $ = selector => document.querySelector(selector);
const menu = $('#menu') ?? $('#app aside nav');

const routes = [
  ['painel', 'Visão geral', '<rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/>'],
  ['programacao', 'Acompanhamento da programação', '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4m8-4v4m-8 9 2 2 5-5"/>'],
  ['conf-sem-aent', 'CONF sem AENT', '<circle cx="12" cy="12" r="9"/><path d="M12 7v6m0 3v1"/>'],
  ['ordens-para-planejar', 'Ordens para planejar', '<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 9h6m-6 4h6m-6 4h4"/>'],
  ['apropriacoes-semanais', 'Apropriações semanais', '<path d="M3 20h18M5 17v-4m5 4V8m5 9v-6m5 6V4"/>'],
  ['nivelamento', 'Nivelamento', '<path d="M4 7h16M4 12h16M4 17h16M8 5v4m8 1v4m-5 1v4"/>'],
  ['ordens-cnpa', 'Ordens CNPA', '<rect x="3" y="3" width="18" height="18" rx="3"/><path d="M7 12h10m-5-5v10"/>'],
  ['configuracoes', 'Configurações', '<path d="M4 7h16M4 12h16M4 17h16"/><circle cx="8" cy="7" r="2" fill="currentColor"/><circle cx="16" cy="12" r="2" fill="currentColor"/><circle cx="10" cy="17" r="2" fill="currentColor"/>'],
];

const dateTime = new Intl.DateTimeFormat('pt-BR', {
  dateStyle: 'short',
  timeStyle: 'short',
});

const arrow = '<path d="M5 12h14m-6-6 6 6-6 6"/>';
let user;
let stopWatching;
let source;
let sourceError = false;
let sending = false;
let programacao;
let apropriacao;
let nivelamento;
let updateConfView;
let updateOrdersView;

const confAent = createConfAent(() => {
  cnpa?.update();
  renderConfOverview($('#conf-overview'), confAent);
  renderPlanningOverview($('#planning-overview'), confAent);
  updateConfView?.();
  updateOrdersView?.();
});

function icon(path) {
  return `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7"
    stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${path}</svg>`;
}

function routeLink([id, title, path], quick = false) {
  return `
    <a href="#${id}" class="${quick ? 'quick-link' : 'menu-link'}">
      <span class="nav-icon">${icon(path)}</span>
      <span>${title}</span>
      ${quick ? `<span class="quick-arrow">${icon(arrow)}</span>` : ''}
    </a>
  `;
}

for (const brand of document.querySelectorAll('.brand')) {
  brand.append($('#brand').content.cloneNode(true));
}

menu.innerHTML = routes.slice(0, -1).map(route => routeLink(route)).join('');
menu.insertAdjacentHTML('afterend', `<div class="settings-dock">${routeLink(routes.at(-1))}</div>`);

const today = $('#today') ?? $('#date');
today.textContent = new Intl.DateTimeFormat('pt-BR', {
  dateStyle: 'long',
}).format(new Date());

function clearViews() {
  cnpa?.dispose();
  cnpa = undefined;
  programacao?.dispose();
  apropriacao?.dispose();
  programacao = undefined;
  apropriacao = undefined;
  nivelamento?.dispose();
  nivelamento = undefined;
  updateConfView = undefined;
  updateOrdersView = undefined;
}

function show() {
  const ready = Boolean(user && !user.first);

  $('#startup').hidden = true;
  $('#app').hidden = !ready;
  $('#access').hidden = ready;
  $('#login').hidden = Boolean(user);
  $('#change').hidden = !user?.first;
  $('#register').hidden = true;
  $('#open-register').hidden = Boolean(user);

  if (!ready) {
    clearViews();
    confAent.reset();
    stopWatching?.();
    stopWatching = undefined;
    source = undefined;
    sourceError = false;
    $('#page').replaceChildren();
    return;
  }

  $('#user-key').textContent = user.key;
  $('#user-role').textContent = user.admin ? 'Administrador' : 'Usuário';

  const avatar = $('#avatar');
  if (avatar) avatar.textContent = user.key.slice(0, 2);

  render();

  if (!stopWatching) {
    stopWatching = watchSource(value => {
      source = value;
      sourceError = false;
      confAent.sourceChanged(source, false);
      showSource();
    }, () => {
      sourceError = true;
      confAent.sourceChanged(source, true);
      showSource();
    });
  }
}

$('#open-register').addEventListener('click', () => {
  console.log('Botão Criar acesso clicado');

  $('#login').hidden = true;
  $('#change').hidden = true;
  $('#register').hidden = false;

  $('#register-key').focus();
});

$('#back-login').addEventListener('click', () => {
  $('#register').reset();
  $('#register .form-error').textContent = '';
  $('#register').hidden = true;
  $('#login').hidden = false;
  $('#login-key').focus();
});

for (const [selector, action] of [
  ['#login', 'login'],
  ['#change', 'password'],
  ['#register', 'register'],
]) {

  const form = $(selector);

  form.addEventListener('submit', async event => {
    event.preventDefault();

    const button = form.querySelector('.primary');
    const errorBox = form.querySelector('.form-error');

    button.disabled = true;
    errorBox.textContent = '';

    try {
      user = await access(action, Object.fromEntries(new FormData(form)));
      form.reset();
      history.replaceState(null, '', '#painel');
      show();

      if (user?.first) $('#change input').focus();
      else $('#page h1')?.focus();
    } catch (error) {
      errorBox.textContent = error.message;
    } finally {
      button.disabled = false;
    }
  });
}

for (const button of document.querySelectorAll('.logout')) {
  button.addEventListener('click', async () => {
    button.disabled = true;

    try {
      await access('logout');
      user = null;
      $('#login').reset();
      $('#change').reset();

      for (const errorBox of document.querySelectorAll('.form-error')) {
        errorBox.textContent = '';
      }

      history.replaceState(null, '', location.pathname + location.search);
      show();
      $('#login input').focus();
    } catch (error) {
      alert(error.message);
    } finally {
      button.disabled = false;
    }
  });
}

function ratioCard(id, title, message) {
  return `
    <article class="card" id="${id}">
      <h2>${title}</h2>
      <div class="metric">—</div>
      <p role="status">${message}</p>
      <div data-ratio hidden></div>
    </article>
  `;
}

function render() {
  if (!user || user.first) return;

  clearViews();

  const [id, title] = routes.find(([key]) => `#${key}` === location.hash.split('/')[0]) ?? routes[0];
  const page = $('#page');

  $('#breadcrumb').textContent = title;

  for (const link of document.querySelectorAll('.menu-link')) {
    if (link.hash === `#${id}`) link.setAttribute('aria-current', 'page');
    else link.removeAttribute('aria-current');
  }

  page.innerHTML = `
    <header class="page-heading">
      <h1 tabindex="-1">${title}</h1>
    </header>
  `;

  if (id === 'ordens-cnpa') {
    cnpa = mountOrdensCnpa(page, confAent);
  } else if (id === 'painel') {
    page.insertAdjacentHTML('beforeend', `
      <section class="cards" aria-label="Indicadores">
        ${ratioCard('planning-overview', 'Ordens para planejar', 'Consultando ordens.xlsx…')}

        <article class="card" id="conf-overview">
          <h2>CONF sem AENT</h2>
          <div class="metric">—</div>
          <p role="status">Consultando ordens.xlsx…</p>
          <div data-conf-breakdown></div>
        </article>

        ${ratioCard('appropriation-overview', 'Apropriação geral semanal', 'Consultando atual.xlsx…')}
      </section>

      <details class="panel" id="appropriation-areas">
        <summary>Apropriação por área</summary>
        <p role="status">Consultando atual.xlsx…</p>
        <div data-area-breakdown></div>
      </details>

      <section class="quick-section" aria-labelledby="quick-title">
        <h2 id="quick-title">Acesso rápido</h2>
        <div class="quick-grid">${routes.slice(1, -1).map(route => routeLink(route, true)).join('')}</div>
      </section>

      <section class="panel source">
        <h2>Fonte compartilhada</h2>
        <p id="source-info" role="status"></p>
      </section>
    `);

    apropriacao = mountAppropriacao($('#appropriation-overview'), $('#appropriation-areas'));
    renderConfOverview($('#conf-overview'), confAent);
    renderPlanningOverview($('#planning-overview'), confAent);
  } else if (id === 'apropriacoes-semanais') {
    apropriacao = mountApropriacoesSemanais(page);
  } else if (id === 'ordens-para-planejar') {
    updateOrdersView = mountCarteiraOrdens(page, confAent);
  } else if (id === 'conf-sem-aent') {
    updateConfView = mountConfAent(page, confAent);
  } else if (id === 'programacao') {
    programacao = mountProgramacao(page);
    } else if (id === 'nivelamento') {
    nivelamento = mountNivelamento(page, user.key);
  } else if (id === 'configuracoes') {
    page.insertAdjacentHTML('beforeend', `
      <section class="panel">
        <h2>Pasta de planilhas</h2>
        <p id="source-info" role="status"></p>
        ${user.admin ? `
          <input id="folder" type="file" webkitdirectory multiple hidden>
          <button id="choose" class="primary" type="button">Selecionar pasta</button>
          <progress id="upload-progress" max="100" aria-label="Progresso do envio" hidden></progress>
          <p id="upload-status" role="status"></p>
        ` : ''}
        <ul id="files" aria-label="Planilhas compartilhadas" hidden></ul>
      </section>
    `);

    if (user.admin) {
      $('#choose').disabled = sending;
      $('#choose').addEventListener('click', () => $('#folder').click());
      $('#folder').addEventListener('change', upload);
      renderUploadStatus();
    }
  } else {
    page.insertAdjacentHTML('beforeend', `
      <section class="panel"><p>O fluxo desta área será definido na próxima etapa.</p></section>
    `);
  }

  showSource();
}

function showSource() {
  cnpa?.sourceChanged(source, sourceError);
  programacao?.sourceChanged(source, sourceError);
  apropriacao?.sourceChanged(source, sourceError);
  nivelamento?.sourceChanged(source, sourceError);

  const info = $('#source-info');
  if (!info) return;

  const files = source?.files ?? [];

  if (sourceError) {
    info.textContent = 'Não foi possível acompanhar a pasta compartilhada.';
  } else if (!source) {
    info.textContent = 'Consultando a pasta compartilhada…';
  } else if (!source.name) {
    info.textContent = 'Nenhuma pasta compartilhada.';
  } else {
    const count = `${files.length} ${files.length === 1 ? 'planilha' : 'planilhas'}`;
    const updated = source.updated ? dateTime.format(source.updated) : 'salvando…';
    info.textContent = `${source.name} · ${count} · Atualizada em ${updated}`;
  }

  const list = $('#files');

  if (list) {
    list.replaceChildren(...files.map(file => {
      const item = document.createElement('li');
      item.textContent = file.path;
      return item;
    }));

    list.hidden = !files.length;
  }
}

let uploadMessage = '';
let uploadPercent = null;

function renderUploadStatus() {
  const status = $('#upload-status');
  const progress = $('#upload-progress');

  if (status && status.textContent !== uploadMessage) {
    status.textContent = uploadMessage;
  }

  if (progress) {
    progress.hidden = uploadPercent === null;
    if (uploadPercent !== null) progress.value = uploadPercent;
  }
}

function setUploadStatus(message, percent = null) {
  uploadMessage = message;
  uploadPercent = percent;
  renderUploadStatus();
}

function reportUpload({ stage, sent, total, count, filename, index }) {
  const mb = bytes => new Intl.NumberFormat('pt-BR', {
    maximumFractionDigits: 1,
  }).format(bytes / (1024 * 1024));

  const percent = Math.min(99, Math.round(sent / total * 100));

  if (stage === 'reading') {
    setUploadStatus(`Lendo ${filename} (${index} de ${count})… ${mb(total)} MB no total.`, percent);
  } else if (stage === 'sending') {
    setUploadStatus(`Enviando ao Firebase… ${mb(sent)} de ${mb(total)} MB.`, percent);
  } else if (stage === 'publishing') {
    setUploadStatus('Planilhas enviadas. Publicando a pasta compartilhada…', 99);
  } else if (stage === 'complete') {
    setUploadStatus(`Pasta atualizada. ${count} ${count === 1 ? 'planilha enviada' : 'planilhas enviadas'}.`, 100);
  } else {
    setUploadStatus(`Conferindo acesso e ${count} ${count === 1 ? 'planilha' : 'planilhas'} (${mb(total)} MB)…`, 0);
  }
}

async function upload(event) {
  const picker = event.currentTarget;
  const selected = [...picker.files];
  picker.value = '';

  if (!user?.admin || sending || !selected.length) return;

  const files = selected.filter(file =>
    /\.(xlsx|xls|csv|ods)$/i.test(file.name) && !file.name.startsWith('~$'),
  );

  if (!files.length) {
    setUploadStatus('A pasta selecionada não contém planilhas XLSX, XLS, CSV ou ODS.');
    return;
  }

  sending = true;
  $('#choose').disabled = true;
  setUploadStatus('Conferindo a pasta selecionada…', 0);

  try {
    await uploadSource(files, reportUpload);
  } catch (error) {
    const message = error.code === 'resource-exhausted'
      ? 'O Firestore atingiu um limite de uso.'
      : error.message;

    setUploadStatus(`Pasta não atualizada. ${message}`);
  } finally {
    sending = false;
    if ($('#choose')) $('#choose').disabled = false;
  }
}

window.addEventListener('hashchange', () => {
  render();
  $('#page h1')?.focus();
});

session().then(account => {
  user = account;
  show();
}).catch(() => {
  $('#startup').textContent = 'Não foi possível iniciar o site. Atualize a página para tentar novamente.';
});
