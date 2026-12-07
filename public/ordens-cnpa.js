import { hasStatus } from './carteira-ordens.js';
import { readTaskRows, workbookId } from './tarefas-carteira.js';
import { gerenciaPorCt } from './gerencias.js';
import { bindCnpaPendingChoices, cnpaPendingControls, writeCnpaExcel } from './cnpa-utilitarios.js';

const home = '#ordens-cnpa';
const regions = new Map([['te-ut', 'TE/UT'], ['cq-hi', 'CQ/HI'], ['de-ccf', 'DE/CCF']]);
const divisions = ['PURG', 'VAZA', 'TE', 'UT', 'ZR'];
const columns = ['Situação', 'Operação', 'Suboperação', 'CT', 'Texto breve', 'Confirmação', 'Status sistema'];
const perPage = 25;
const numeric = new Intl.NumberFormat('pt-BR');
const taskCache = new WeakMap();

function subdivision(row) {
  const ct = String(row.values[5] ?? '').trim().toUpperCase();
  if (ct === 'CALDPURG' || ct === 'MANDPURG') return 'PURG';
  if (ct.endsWith('VAZA')) return 'VAZA';
  if (ct.endsWith('DSC')) return 'ZR';
  if (!ct.endsWith('TU')) return '';

  const area = workbookId(row.area?.key || row.values[0]);
  if (area === '18') return 'TE';
  if (area === '19') return 'UT';
  return '';
}

function management(row, division) {
  return division ? 'TE/UT' : gerenciaPorCt(row.area.management, row.values[5]);
}

function isShared(row) {
  return row.area.shared === true || String(row.area.management ?? '').trim().toUpperCase() === 'COMPARTILHADOS';
}

function isBlocked(row) {
  return hasStatus(row.values[6], 'IMPD') || hasStatus(row.values[7], 'IMPD');
}

function isPartial(row) {
  return hasStatus(row.values[7], 'CNPA');
}

async function readTaskDetails(source) {
  const [open, done] = await Promise.allSettled([
    readTaskRows(source, 'tarefasaber'),
    readTaskRows(source, 'tarefasconf'),
  ]);
  const orders = new Map();

  function add(result, confirmed, file) {
    for (const [index, { values }] of (result.value ?? []).entries()) {
      const order = workbookId(values[1]);
      if (!order) continue;

      const key = workbookId(values[12]) || (values[2]
        ? `${workbookId(values[2])}/${workbookId(values[3])}` : `${file}/${index}`);
      if (!orders.has(order)) orders.set(order, new Map());

      const tasks = orders.get(order);
      const isConfirmed = confirmed || hasStatus(values[11], 'CONF');
      if (tasks.get(key)?.confirmed && !isConfirmed) continue;
      tasks.set(key, { values, confirmed: isConfirmed });
    }
  }

  add(open, false, 'aberta');
  add(done, true, 'confirmada');

  const byOrder = new Map();
  for (const [order, entries] of orders) {
    const tasks = [...entries.values()].sort((a, b) =>
      a.values[2].localeCompare(b.values[2], 'pt-BR', { numeric: true })
      || a.values[3].localeCompare(b.values[3], 'pt-BR', { numeric: true }));
    byOrder.set(order, { tasks, pending: tasks.filter(task => !task.confirmed).length });
  }

  return {
    byOrder,
    hasOpen: open.status === 'fulfilled',
    hasConfirmed: done.status === 'fulfilled',
    message: [open, done].filter(result => result.status === 'rejected')
      .map(result => result.reason.message).join(' '),
  };
}

function taskTable(tasks) {
  const scroll = document.createElement('div');
  scroll.className = 'program-scroll';
  scroll.tabIndex = 0;
  scroll.setAttribute('role', 'region');
  scroll.setAttribute('aria-label', 'Tarefas da ordem');
  scroll.innerHTML = `<table class="program-table"><thead><tr>${columns.map(label =>
    `<th scope="col">${label}</th>`,
  ).join('')}</tr></thead><tbody></tbody></table>`;

  const body = scroll.querySelector('tbody');
  for (const { values, confirmed } of tasks) {
    const tr = body.insertRow();
    tr.dataset.status = confirmed ? 'confirmed' : 'open';
    for (const value of [confirmed ? 'Confirmada' : 'Em aberto', values[2], values[3], values[4], values[5], values[12], values[11]]) {
      tr.insertCell().textContent = value || '—';
    }
  }
  return scroll;
}

export function mountOrdensCnpa(page, store) {
  const region = regions.get(location.hash.split('/')[1]);
  const scope = region ?? 'Geral';
  const heading = page.querySelector('h1');
  if (heading && region) heading.textContent = `Ordens CNPA · ${region}`;

  const metrics = ['Ordens na carteira', 'CNPA na carteira', region ? 'IMPD' : 'CNPA impedidas (IMPD)'];
  const routes = region
    ? `<a class="program-button" href="${home}">← Voltar ao Geral</a>`
    : [...regions].map(([id, label]) => `<a class="program-button" href="${home}/${id}">${label}</a>`).join('');
  const filters = region ? `
    <div class="cnpa-filters">
      ${region === 'TE/UT' ? `
        <label>Subárea
          <select data-division>
            <option value="">Todas</option>
            ${divisions.map(name => `<option>${name}</option>`).join('')}
            <option value="Outras" hidden>Outras</option>
          </select>
        </label>` : ''}
      <label>Situação
        <select data-situation>
          <option value="">Todas</option><option value="blocked">Impedidas</option><option value="released">Liberadas</option>
        </select>
      </label>
      <label>Origem
        <select data-origin>
          <option value="">Todas</option><option value="shared">Compartilhadas</option><option value="own">Da gerência</option>
        </select>
      </label>
    </div>` : '';

  page.insertAdjacentHTML('beforeend', `
    <section class="program-panel cnpa-view" aria-label="Indicadores de ordens CNPA">
      <nav class="cnpa-routes" aria-label="Gerências de Ordens CNPA">${routes}</nav>
      <p data-cnpa-status role="status"></p>
      <section class="card cnpa-overview" hidden>
        <h2>${scope}</h2>
        ${filters}
        ${region ? `${cnpaPendingControls}<p class="cnpa-pending-total" data-pending-total></p>` : ''}
        <div class="cnpa-metrics">${metrics.map((label, index) => `
          <button type="button" class="program-button" data-metric="${index}" aria-controls="cnpa-list" aria-pressed="false">
            <span>${label}</span><strong>—</strong>
          </button>`).join('')}
        </div>
        <div class="cnpa-excel-actions">
          <button type="button" class="program-button" data-cnpa-excel disabled>Baixar Excel das CNPA</button>
          <p data-cnpa-excel-status role="status"></p>
        </div>
      </section>
      <section class="panel" id="cnpa-list" aria-labelledby="cnpa-selection" hidden>
        <h2 id="cnpa-selection" tabindex="-1"></h2>
        <p data-cnpa-tasks role="status"></p>
        <div data-cnpa-orders></div>
        <div class="program-pagination" hidden>
          <button type="button" class="program-button" data-previous>Anterior</button>
          <span data-pages></span>
          <button type="button" class="program-button" data-next>Próxima</button>
        </div>
      </section>
    </section>
  `);

  const root = page.querySelector('.cnpa-view');
  const find = selector => root.querySelector(selector);
  const buttons = [...root.querySelectorAll('[data-metric]')];
  const listHeading = find('#cnpa-selection');
  const list = find('[data-cnpa-orders]');
  const divisionFilter = find('[data-division]');
  const pendingChoices = region ? bindCnpaPendingChoices(find('[data-pending-choices]'), resetList) : null;
  const download = find('[data-cnpa-excel]');
  const downloadStatus = find('[data-cnpa-excel-status]');
  const expanded = new Set();
  let selected = region ? 0 : null;
  let pageNumber = 0;
  let source;
  let workbookVersion;
  let taskRequest;
  let detail;
  let previousRows;
  let regionRows;
  let exportRows = [];
  let exporting = false;

  function taskInfo(row) {
    return detail?.byOrder?.get(workbookId(row.values[3])) ?? { tasks: [], pending: 0 };
  }

  function loadDetails() {
    if (!source?.version || taskRequest) return taskRequest;
    const request = taskCache.get(source) ?? readTaskDetails(source);
    taskCache.set(source, request);
    taskRequest = request;

    request.then(result => {
      if (request !== taskRequest || !root.isConnected) return;
      detail = result;
      update();
    }).catch(() => {
      if (request !== taskRequest || !root.isConnected) return;
      taskCache.delete(source);
      detail = { message: 'Não foi possível carregar as tarefas.' };
      update();
    });
    return request;
  }

  function renderOrder({ row, division, shared }) {
    const { tasks, pending } = taskInfo(row);
    const confirmed = tasks.length - pending;
    const pendingLabel = detail?.hasOpen ? `${numeric.format(pending)} ${pending === 1 ? 'pendente' : 'pendentes'}` : 'Pendentes: —';
    const confirmedLabel = detail?.hasConfirmed ? `${numeric.format(confirmed)} ${confirmed === 1 ? 'confirmada' : 'confirmadas'}` : 'Confirmadas: —';
    const box = document.createElement('details');
    box.className = 'leveling-order-box cnpa-order';
    box.toggleAttribute('data-shared', shared);
    box.innerHTML = '<summary><strong></strong><small class="cnpa-shared" hidden>Compartilhada</small><span></span></summary><p class="cnpa-order-info"></p><div data-tasks></div>';
    box.querySelector('strong').textContent = [`Ordem ${row.values[3]}`, row.values[4]].filter(Boolean).join(' · ');
    box.querySelector('small').hidden = !shared;
    box.querySelector('summary span').textContent = `${pendingLabel} · ${confirmedLabel}`;
    box.querySelector('p').textContent = [
      row.area.title, management(row, division), division, row.values[5], row.values[6], row.values[7],
    ].filter(Boolean).join(' · ');

    const content = box.querySelector('[data-tasks]');
    function renderTasks() {
      if (content.childNodes.length) return;
      if (tasks.length) content.append(taskTable(tasks));
      else content.textContent = !detail ? 'Carregando tarefas…'
        : detail.hasOpen && detail.hasConfirmed ? 'Nenhuma tarefa encontrada para esta ordem.'
          : 'Nenhuma tarefa disponível nas planilhas lidas.';
    }

    box.open = expanded.has(row.key);
    if (box.open) renderTasks();
    box.addEventListener('toggle', () => {
      if (!box.isConnected) return;
      if (box.open) {
        expanded.add(row.key);
        renderTasks();
      } else {
        expanded.delete(row.key);
      }
    });
    return box;
  }

  function filteredRows() {
    if (!region) return regionRows;

    const division = divisionFilter?.value;
    const origin = find('[data-origin]').value;
    const situation = find('[data-situation]').value;
    return regionRows.filter(entry => (
      (!division || (entry.division || 'Outras') === division)
      && (!origin || entry.shared === (origin === 'shared'))
      && (!situation || (situation === 'blocked' ? entry.blocked : entry.released))
    ));
  }

  function update() {
    const { rows, message } = store.portfolio();
    find('[data-cnpa-status]').textContent = rows ? '' : message;
    find('.cnpa-overview').hidden = !rows;
    find('#cnpa-list').hidden = !rows || selected === null;
    if (!rows) {
      exportRows = [];
      download.disabled = true;
      return;
    }

    if (previousRows !== rows) {
      previousRows = rows;
      regionRows = rows.map(row => {
        const division = subdivision(row);
        const blocked = isBlocked(row);
        return {
          row, division, blocked,
          released: !blocked && hasStatus(row.values[7], 'LIB'),
          shared: isShared(row),
        };
      }).filter(entry => !region || management(entry.row, entry.division) === region);
      const other = divisionFilter?.querySelector('option[value="Outras"]');
      if (other) {
        other.hidden = !regionRows.some(entry => !entry.division);
        if (other.hidden && divisionFilter.value === 'Outras') divisionFilter.value = '';
      }
    }

    const candidates = filteredRows();
    pendingChoices?.update(detail?.hasOpen ? candidates.map(entry => taskInfo(entry.row).pending) : null, !detail);
    const portfolio = pendingChoices?.active
      ? candidates.filter(entry => detail?.hasOpen && pendingChoices.accepts(taskInfo(entry.row).pending)) : candidates;
    if (region) {
      const pendingTotal = detail?.hasOpen
        ? numeric.format(portfolio.reduce((sum, entry) => sum + taskInfo(entry.row).pending, 0)) : '—';
      find('[data-pending-total]').textContent = `Tarefas pendentes no filtro · ${pendingTotal}`;
    }
    const partial = portfolio.filter(entry => isPartial(entry.row));
    const results = [portfolio, partial, (region ? portfolio : partial).filter(entry => entry.blocked)];
    exportRows = selected === 2 ? partial.filter(entry => entry.blocked) : partial;
    download.disabled = exporting || exportRows.length === 0;
    buttons.forEach((button, index) => {
      button.querySelector('strong').textContent = numeric.format(results[index].length);
      button.setAttribute('aria-pressed', String(selected === index));
    });

    if (selected === null) return;
    const orders = results[selected];
    const scopeLabel = [scope, divisionFilter?.value].filter(Boolean).join(' · ');
    listHeading.textContent = `${scopeLabel} · ${metrics[selected]} (${numeric.format(orders.length)})`;
    const usingPending = pendingChoices?.active;
    find('[data-cnpa-tasks]').textContent = detail?.message || (!detail && (orders.length || usingPending)
      ? 'Carregando tarefas…' : orders.length ? '' : 'Nenhuma ordem nestes filtros.');

    const pages = Math.max(1, Math.ceil(orders.length / perPage));
    pageNumber = Math.min(pageNumber, pages - 1);
    const start = pageNumber * perPage;
    list.replaceChildren(...orders.slice(start, start + perPage).map(renderOrder));
    find('.program-pagination').hidden = pages < 2;
    find('[data-pages]').textContent = `Página ${pageNumber + 1} de ${pages}`;
    find('[data-previous]').disabled = pageNumber === 0;
    find('[data-next]').disabled = pageNumber + 1 >= pages;
  }

  function resetList() {
    pageNumber = 0;
    expanded.clear();
    update();
  }

  buttons.forEach((button, index) => button.addEventListener('click', () => {
    selected = index;
    loadDetails();
    resetList();
    listHeading.focus();
    listHeading.scrollIntoView({ block: 'nearest' });
  }));
  root.querySelectorAll('.cnpa-filters select, .cnpa-filters input').forEach(filter =>
    filter.addEventListener('input', resetList),
  );
  download.addEventListener('click', async () => {
    if (exporting || !exportRows.length) return;

    const rows = exportRows;
    const version = workbookVersion;
    exporting = true;
    download.disabled = true;
    downloadStatus.textContent = 'Preparando o Excel…';

    try {
      const [xlsx, taskDetail] = await Promise.all([
        import('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs'),
        loadDetails()?.catch(() => undefined),
      ]);
      if (!root.isConnected || version !== workbookVersion) return;
      writeCnpaExcel(xlsx, rows, taskDetail, scope, management);
      downloadStatus.textContent = `Excel gerado com ${numeric.format(rows.length)} ${rows.length === 1 ? 'ordem CNPA' : 'ordens CNPA'}.`;
    } catch (error) {
      if (version === workbookVersion) downloadStatus.textContent = `Não foi possível gerar o Excel. ${error.message}`;
    } finally {
      exporting = false;
      download.disabled = exportRows.length === 0;
    }
  });
  find('[data-previous]').addEventListener('click', () => { pageNumber--; update(); });
  find('[data-next]').addEventListener('click', () => { pageNumber++; update(); });
  update();

  return {
    update,
    sourceChanged(next, failed) {
      const version = failed ? undefined : next?.version;
      if (version === workbookVersion) return;

      workbookVersion = version;
      source = failed ? undefined : next;
      taskRequest = undefined;
      detail = undefined;
      pendingChoices?.clear();
      downloadStatus.textContent = '';
      if (selected !== null) loadDetails();
      resetList();
    },
    dispose() {
      taskRequest = undefined;
    },
  };
}
