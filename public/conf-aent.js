import { gerenciaPorCt } from './gerencias.js';
import { getApp } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js';
import { getAuth } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js';
import {
  collection, doc, getFirestore, onSnapshot, runTransaction, serverTimestamp,
} from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js';

import { hasStatus, readOpenOrders } from './carteira-ordens.js';

const columns = [
  'Área operacion.', 'Grupo planej.', 'Nota', 'Ordem', 'Texto breve',
  'CenTrabPrinc.', 'Status usuário', 'Status sistema',
];

const documents = ['EMPINT', 'EVS', 'LP', 'FCSF', 'PRCO'];
const groups = ['DE/CCF', 'CQ/HI', 'TE/UT', 'COMPARTILHADOS'];
const empty = { tipo: '', documento: '', revisao: 0 };

const pct = new Intl.NumberFormat('pt-BR', {
  style: 'percent',
  maximumFractionDigits: 1,
});

const db = () => getFirestore(getApp());

export function createConfAent(onChange) {
  let records = [];
  let reasons = new Map();
  let version;
  let generation = 0;
  let stop;
  let ordersReady = false;
  let reasonsReady = false;
  let message = 'Consultando a pasta compartilhada…';

  return {
    decision(key) {
      return reasons.get(key) ?? empty;
    },

    portfolio() {
      return { rows: ordersReady ? records : null, message };
    },

    state() {
      if (!ordersReady || !reasonsReady) return { message, rows: null };

      const withoutAent = records.filter(row => !hasStatus(row.values[6], 'AENT'));

      return {
        rows: withoutAent.filter(row =>
          hasStatus(row.values[7], 'CONF') && reasons.get(row.key)?.tipo !== 'AENT',
        ),
        marked: withoutAent.filter(row => reasons.get(row.key)?.tipo === 'AENT'),
      };
    },

    async sourceChanged(source, failed) {
      if (failed || !source?.version) {
        generation++;
        version = undefined;
        ordersReady = false;

        message = failed
          ? 'Não foi possível consultar a pasta compartilhada.'
          : source
            ? 'Envie a pasta com ordens.xlsx em Configurações.'
            : 'Consultando a pasta compartilhada…';

        onChange();
        return;
      }

      if (version === source.version && (ordersReady || message === 'Lendo ordens.xlsx…')) return;

      version = source.version;
      const request = ++generation;
      ordersReady = false;
      message = 'Lendo ordens.xlsx…';
      onChange();

      try {
        const result = await readOpenOrders(source);
        if (request !== generation) return;

        records = result;
        ordersReady = true;

        if (!stop) {
          message = 'Consultando as justificativas…';

          stop = onSnapshot(collection(db(), 'carteiraConfAent'), snapshot => {
            reasons = new Map(snapshot.docs.map(entry => [entry.id, entry.data()]));
            reasonsReady = true;
            onChange();
          }, () => {
            reasonsReady = false;
            message = 'Não foi possível consultar as justificativas. Confira as regras do Firestore.';
            onChange();
          });
        }

        onChange();
      } catch (error) {
        if (request !== generation) return;
        message = error.message;
        onChange();
      }
    },

    async save(key, selection) {
      const uid = getAuth(getApp()).currentUser?.uid;

      if (!uid || !ordersReady || !reasonsReady) {
        throw new Error('Aguarde a atualização dos dados.');
      }

      const ref = doc(db(), 'carteiraConfAent', key);

      await runTransaction(db(), async transaction => {
        const current = (await transaction.get(ref)).data() ?? empty;

        if (current.revisao !== selection.revisao) {
          throw new Error('Esta ordem foi alterada em outra sessão. Confira a justificativa e tente novamente.');
        }

        transaction.set(ref, {
          tipo: selection.tipo,
          documento: selection.tipo === 'RDOC' ? selection.documento : '',
          revisao: current.revisao + 1,
          autor: uid,
          atualizadoEm: serverTimestamp(),
        });
      });
    },

    reset() {
      generation++;
      stop?.();
      stop = undefined;
      version = undefined;
      records = [];
      reasons = new Map();
      ordersReady = false;
      reasonsReady = false;
      message = 'Consultando a pasta compartilhada…';
    },
  };
}

function breakdown(root, rows, label) {
  root.replaceChildren();

  const counts = new Map();

  for (const row of rows) {
    const key = label(row);
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }

  const sorted = [...counts].sort((a, b) =>
    b[1] - a[1] || a[0].localeCompare(b[0], 'pt-BR'),
  );

  for (const [name, count] of sorted) {
    const item = document.createElement('div');
    item.className = 'conf-bar';
    item.innerHTML = '<span></span><strong></strong><div aria-hidden="true"><i></i></div>';
    item.querySelector('span').textContent = name;
    item.querySelector('strong').textContent = `${count} · ${pct.format(count / rows.length)}`;
    item.querySelector('i').style.width = `${count / rows.length * 100}%`;

    root.append(item);
  }
}

export function renderConfOverview(root, store) {
  if (!root) return;

  const { rows, message } = store.state();

  root.querySelector('.metric').textContent = rows ? rows.length : '—';
  root.querySelector('p').textContent = rows ? 'ordens aguardando AENT' : message;

  breakdown(root.querySelector('[data-conf-breakdown]'), rows ?? [], row =>
    gerenciaPorCt(row.area.management, row.values[5]) || 'Sem gerência',
  );
}

function option(select, value, text = value) {
  const entry = document.createElement('option');
  entry.value = value;
  entry.textContent = text;
  select.append(entry);
}

function reasonLabel(decision) {
  if (decision.tipo === 'RDOC') return `RDOC - ${decision.documento}`;
  if (decision.tipo === 'REPLANEJAMENTO') return 'Replanejamento';
  return 'Sem justificativa';
}

export function mountConfAent(page, store) {
  page.insertAdjacentHTML('beforeend', `
    <section class="panel conf-panel">
      <div class="conf-filters" role="group" aria-label="Lista CONF sem AENT">
        <button type="button" class="primary" data-list="pending" aria-pressed="true">
          Pendentes
        </button>
        <button type="button" class="program-button" data-list="marked" aria-pressed="false">
          AENT marcados no site
        </button>
      </div>

      <div class="conf-filters">
        <label>Gerência<select data-group></select></label>
        <label>Área<select data-area></select></label>
        <label data-reason-filter>Justificativa<select data-reason></select></label>
        <label class="conf-toggle">
          <input type="checkbox" data-status> Mostrar colunas de status
        </label>
      </div>

      <p data-result role="status"></p>
      <button type="button" class="program-button" data-conf-export disabled>Baixar Excel</button>

      <div class="conf-summary" hidden>
        <h2>Distribuição das justificativas</h2>
        <div data-conf-chart></div>
      </div>

      <p data-notice role="status"></p>

      <div class="program-scroll" hidden>
        <table class="program-table">
          <thead>
            <tr>
              ${columns.map((name, index) =>
                `<th scope="col"${index > 5 ? ' data-status-column' : ''}>${name}</th>`,
              ).join('')}
              <th scope="col">Justificativa</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>

      <div class="program-pagination" hidden>
        <button type="button" class="program-button" data-previous>Anterior</button>
        <span data-pages></span>
        <button type="button" class="program-button" data-next>Próxima</button>
      </div>
    </section>
  `);

  const root = page.querySelector('.conf-panel');
  const find = selector => root.querySelector(selector);
  const group = find('[data-group]');
  const area = find('[data-area]');
  const filter = find('[data-reason]');
  const showStatus = find('[data-status]');
  const download = find('[data-conf-export]');
  const modeButtons = root.querySelectorAll('[data-list]');
  const drafts = new Map();
  const saving = new Set();
  const perPage = 35;

  let pageNumber = 0;
  let mode = 'pending';
  let exportRows = [];
  let exporting = false;

  option(group, '', 'Todas as gerências');
  for (const value of groups) option(group, value);

  option(filter, '', 'Todas as justificativas');
  option(filter, 'Sem justificativa');
  option(filter, 'RDOC', 'Todos os RDOC');
  for (const value of documents) option(filter, `RDOC - ${value}`);
  option(filter, 'Replanejamento');

  function renderRow(row) {
    const tr = document.createElement('tr');

    row.values.slice(0, columns.length).forEach((value, column) => {
      const cell = tr.insertCell();
      cell.textContent = column === 0 ? row.area.title : value;

      if (column > 5) cell.setAttribute('data-status-column', '');

      if (column === 0 && row.area.management === 'COMPARTILHADOS') {
        const badge = document.createElement('span');
        badge.className = 'shared-label';
        badge.textContent = 'Compartilhada';
        cell.append(badge);
      }
    });

    const cell = tr.insertCell();
    cell.className = 'conf-edit';

    if (mode === 'marked') {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'program-button';
      button.textContent = 'Remover AENT';
      button.disabled = saving.has(row.key);

      button.addEventListener('click', () => {
        const { revisao } = store.decision(row.key);
        saveDecision(row.key, { tipo: '', documento: '', revisao }, 'AENT removido.');
      });

      cell.append(button);
      return tr;
    }

    cell.innerHTML = `
      <form>
        <label>Tipo<select name="tipo"></select></label>
        <label data-doc-label>Documento<select name="documento"></select></label>
        <button type="submit" class="primary">Salvar</button>
      </form>
    `;

    const form = cell.querySelector('form');
    const type = form.elements.tipo;
    const documentSelect = form.elements.documento;
    const label = form.querySelector('[data-doc-label]');
    const selection = drafts.get(row.key) ?? store.decision(row.key);
    const busy = saving.has(row.key);

    for (const [value, text] of [
      ['', 'Sem justificativa'], ['RDOC', 'RDOC'], ['AENT', 'AENT'],
      ['REPLANEJAMENTO', 'Replanejamento'],
    ]) {
      option(type, value, text);
    }

    option(documentSelect, '', 'Selecione');
    for (const value of documents) option(documentSelect, value);

    type.value = selection.tipo;
    documentSelect.value = selection.documento;
    label.hidden = type.value !== 'RDOC';
    documentSelect.required = !label.hidden;
    type.disabled = documentSelect.disabled = form.querySelector('button').disabled = busy;

    form.addEventListener('change', () => {
      label.hidden = type.value !== 'RDOC';
      documentSelect.required = !label.hidden;

      drafts.set(row.key, {
        tipo: type.value,
        documento: documentSelect.value,
        revisao: selection.revisao,
      });
    });

    form.addEventListener('submit', event => {
      event.preventDefault();
      const draft = drafts.get(row.key);
      if (!draft) return;

      saveDecision(row.key, draft, draft.tipo === 'AENT'
        ? 'AENT salvo. A ordem está em AENT marcados no site.'
        : 'Justificativa salva.');
    });

    return tr;
  }

  async function saveDecision(key, decision, success) {
    if (saving.has(key)) return;

    saving.add(key);
    find('[data-notice]').textContent = 'Salvando…';
    update();

    try {
      await store.save(key, decision);
      drafts.delete(key);
      find('[data-notice]').textContent = success;
    } catch (error) {
      drafts.delete(key);
      find('[data-notice]').textContent = error.message;
    } finally {
      saving.delete(key);
      update();
    }
  }

  download.addEventListener('click', async () => {
    if (!exportRows.length || exporting) return;

    const marked = mode === 'marked';
    const values = exportRows.map(row => {
      const decision = store.decision(row.key);

      return [
        ...row.values.slice(0, columns.length),
        row.area.title,
        gerenciaPorCt(row.area.management, row.values[5]) || 'Sem gerência',
        row.area.management === 'COMPARTILHADOS' ? 'Sim' : 'Não',
        marked ? 'AENT' : reasonLabel(decision),
        decision.documento,
      ];
    });

    exporting = true;
    download.disabled = true;
    find('[data-notice]').textContent = 'Preparando o Excel…';

    try {
      const xlsx = await import('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs');
      const titles = [...columns, 'Área', 'Gerência', 'Compartilhada', 'Justificativa', 'Documento'];
      const sheet = xlsx.utils.aoa_to_sheet([titles, ...values]);

      sheet['!cols'] = titles.map((_, index) => ({ wch: index === 4 ? 45 : 22 }));

      const workbook = xlsx.utils.book_new();

      xlsx.utils.book_append_sheet(workbook, sheet, marked ? 'AENT marcados' : 'CONF sem AENT');
      xlsx.writeFile(workbook, marked ? 'aent-marcados-no-site.xlsx' : 'conf-sem-aent.xlsx');

      find('[data-notice]').textContent =
        `Excel gerado com ${values.length} ${values.length === 1 ? 'ordem' : 'ordens'}.`;
    } catch (error) {
      find('[data-notice]').textContent = `Não foi possível gerar o Excel. ${error.message}`;
    } finally {
      exporting = false;
      download.disabled = !exportRows.length;
    }
  });

  function update() {
    if (!root.isConnected) return;

    const state = store.state();
    const marked = mode === 'marked';
    const rows = state.rows ? (marked ? state.marked : state.rows) : null;

    find('[data-reason-filter]').hidden = marked;
    find('.program-scroll').hidden = !rows;
    find('.conf-summary').hidden = !rows || marked;
    find('.program-pagination').hidden = true;

    if (!rows) {
      exportRows = [];
      download.disabled = true;
      find('[data-result]').textContent = state.message;
      return;
    }

    const selected = area.value;
    const available = new Map(rows.map(row => [row.area.key, row.area.title]));

    area.replaceChildren();
    option(area, '', 'Todas as áreas');

    for (const [key, label] of [...available].sort((a, b) =>
      a[1].localeCompare(b[1], 'pt-BR', { numeric: true }),
    )) {
      if (key) option(area, key, label);
    }

    if (available.has(selected)) area.value = selected;

    const filtered = rows.filter(row => {
      const reason = store.decision(row.key);

      return (
        !group.value
        || gerenciaPorCt(row.area.management, row.values[5]) === group.value
      )
        && (!area.value || area.value === row.area.key)
        && (marked || !filter.value || (
          filter.value === 'RDOC' ? reason.tipo === 'RDOC' : reasonLabel(reason) === filter.value
        ));
    });

    exportRows = filtered;
    download.disabled = exporting || !exportRows.length;

    find('[data-result]').textContent = marked
      ? `${filtered.length} ordens com AENT marcado no site`
      : `${filtered.length} ordens CONF sem AENT`;

    if (!marked) {
      breakdown(find('[data-conf-chart]'), filtered, row =>
        reasonLabel(store.decision(row.key)),
      );
    }

    const pages = Math.max(1, Math.ceil(filtered.length / perPage));
    pageNumber = Math.min(pageNumber, pages - 1);

    find('tbody').replaceChildren(
      ...filtered.slice(pageNumber * perPage, (pageNumber + 1) * perPage).map(renderRow),
    );

    find('table').classList.toggle('conf-show-status', showStatus.checked);
    find('.program-scroll').hidden = !filtered.length;
    find('.program-pagination').hidden = pages < 2;
    find('[data-pages]').textContent = `Página ${pageNumber + 1} de ${pages}`;
    find('[data-previous]').disabled = pageNumber === 0;
    find('[data-next]').disabled = pageNumber + 1 === pages;
  }

  for (const button of modeButtons) {
    button.addEventListener('click', () => {
      mode = button.dataset.list;
      pageNumber = 0;
      area.value = '';
      find('[data-notice]').textContent = '';

      for (const item of modeButtons) {
        const active = item === button;
        item.className = active ? 'primary' : 'program-button';
        item.setAttribute('aria-pressed', String(active));
      }

      update();
    });
  }

  for (const select of [group, area, filter]) {
    select.addEventListener('change', () => { pageNumber = 0; update(); });
  }

  showStatus.addEventListener('change', () => {
    find('table').classList.toggle('conf-show-status', showStatus.checked);
  });

  find('[data-previous]').addEventListener('click', () => { pageNumber--; update(); });
  find('[data-next]').addEventListener('click', () => { pageNumber++; update(); });

  update();
  return update;
}
