import { gerenciaPorCt } from './gerencias.js';
import { getApp } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js';
import {
  collection, getFirestore, onSnapshot,
} from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js';

import { isProgramTaskConfirmed, readProgram } from './programacao.js';
import { renderPlanningOverview as renderPlanningTotal } from './carteira-ordens.js';

const percent = new Intl.NumberFormat('pt-BR', {
  style: 'percent',
  maximumFractionDigits: 1,
});

const dateTime = new Intl.DateTimeFormat('pt-BR', {
  dateStyle: 'short',
  timeStyle: 'short',
});

const groups = ['CQ/HI', 'DE/CCF', 'TE/UT', 'COMPARTILHADOS'];

const taskColumns = [
  'Área operacion.', 'Ordem', 'Operação', 'Suboperação', 'TxtDesc.Oper.',
  'CenTrabOperação', 'Número', 'Duração normal', 'Trabalho', 'Confirmação',
  'StatUsuárOper.',
];

const perPage = 35;

function renderBreakdown(root, total, values) {
  const chart = root.querySelector('[data-ratio]');
  chart.replaceChildren();
  chart.hidden = !total;

  if (!total) return;

  for (const [label, count] of values) {
    const share = count / total;
    const item = document.createElement('div');

    item.className = 'conf-bar';
    item.innerHTML = '<span></span><strong></strong><div aria-hidden="true"><i></i></div>';
    item.querySelector('span').textContent = label;
    item.querySelector('strong').textContent = `${count} · ${percent.format(share)}`;
    item.querySelector('i').style.width = `${share * 100}%`;

    chart.append(item);
  }
}

export function renderPlanningOverview(root, store) {
  if (!root) return;

  renderPlanningTotal(root, store);

  const { rows } = store.portfolio();
  const total = rows?.length ?? 0;
  const pending = rows?.filter(row => !row.values[8]).length ?? 0;

  renderBreakdown(root, total, [
    ['Para planejar', pending],
    ['Planejadas', total - pending],
  ]);
}

function watchAppropriation(render) {
  let generation = 0;
  let version;
  let stop;
  let disposed = false;

  return {
    async sourceChanged(source, failed) {
      if (disposed || (!failed && !source)) return;
      if (!failed && source?.version && version === source.version) return;

      stop?.();
      stop = undefined;
      version = failed ? undefined : source.version;
      const request = ++generation;

      if (failed || !version) {
        render(null, failed
          ? 'Não foi possível consultar a pasta compartilhada.'
          : 'Envie atual.xlsx em Configurações para calcular a apropriação.');
        return;
      }

      render(null, 'Lendo atual.xlsx…');

      try {
        const program = await readProgram(source);
        if (disposed || request !== generation) return;

        if (!program.rows.length) {
          render([]);
          return;
        }

        render(null, 'Consultando as confirmações…');

        const ref = collection(
          getFirestore(getApp()), 'carteiraProgramacao', program.id, 'tarefas',
        );

        stop = onSnapshot(ref, snapshot => {
          if (disposed || request !== generation) return;

          const decisions = new Map(snapshot.docs.map(entry => [entry.id, entry.data()]));

          render(program.rows.map(row => ({
            ...row,
            decision: decisions.get(row.id),
          })));
        }, () => {
          if (disposed || request !== generation) return;

          render(null, 'Não foi possível consultar as confirmações da programação.');
        });
      } catch (error) {
        if (!disposed && request === generation) render(null, error.message);
      }
    },

    dispose() {
      disposed = true;
      stop?.();
      stop = undefined;
    },
  };
}

function renderWeeklyTotal(root, rows, message) {
  const total = rows?.length ?? 0;
  const confirmed = rows?.filter(row => isProgramTaskConfirmed(row, row.decision)).length ?? 0;

  root.querySelector('.metric').textContent = total
    ? percent.format(confirmed / total)
    : '—';

  root.querySelector('p').textContent = rows
    ? total
      ? `${confirmed} de ${total} tarefas confirmadas`
      : 'Nenhuma tarefa neste recorte.'
    : message;

  renderBreakdown(root, total, [
    ['Confirmadas', confirmed],
    ['Não confirmadas', total - confirmed],
  ]);
}

function renderAreas(root, rows, message) {
  const info = root.querySelector('p');
  const chart = root.querySelector('[data-area-breakdown]');
  const counts = new Map();

  chart.replaceChildren();

  for (const row of rows ?? []) {
    const { key, title, management } = row.area;
    const count = counts.get(key) ?? {
      title, management, total: 0, confirmed: 0,
    };

    count.total++;
    if (isProgramTaskConfirmed(row, row.decision)) count.confirmed++;

    counts.set(key, count);
  }

  info.textContent = rows
    ? 'Tarefas confirmadas sobre o total de cada área.'
    : message;

  if (rows && !counts.size) {
    info.textContent = 'Nenhuma tarefa na programação atual.';
  }

  const sorted = [...counts.values()].sort((a, b) =>
    a.title.localeCompare(b.title, 'pt-BR', { numeric: true }),
  );

  for (const { title, management, total, confirmed } of sorted) {
    const share = confirmed / total;
    const item = document.createElement('div');

    item.className = 'conf-bar';
    item.innerHTML = '<span></span><strong></strong><div aria-hidden="true"><i></i></div>';

    const label = item.querySelector('span');
    label.textContent = title;

    if (management === 'COMPARTILHADOS') {
      const badge = document.createElement('small');
      badge.className = 'shared-label';
      badge.textContent = 'Compartilhada';
      label.append(badge);
    }

    item.querySelector('strong').textContent = `${confirmed}/${total} · ${percent.format(share)}`;
    item.querySelector('i').style.width = `${share * 100}%`;

    chart.append(item);
  }
}

export function mountAppropriacao(general, areas) {
  return watchAppropriation((rows, message) => {
    renderWeeklyTotal(general, rows, message);
    renderAreas(areas, rows, message);
  });
}

function option(select, value, label = value) {
  const entry = document.createElement('option');
  entry.value = value;
  entry.textContent = label;
  select.append(entry);
}

function fillOptions(select, options, allLabel) {
  const selected = select.value;

  select.replaceChildren();
  option(select, '', allLabel);

  const sorted = [...options].sort((a, b) =>
    a[1].localeCompare(b[1], 'pt-BR', { numeric: true }),
  );

  for (const [value, label] of sorted) {
    option(select, value, label);
  }

  if (options.has(selected)) select.value = selected;
}

export function mountApropriacoesSemanais(page) {
  page.insertAdjacentHTML('beforeend', `
    <section class="panel program-panel" id="weekly-details">
      <div class="program-filters">
        <label>Gerência<select data-weekly-group aria-label="Gerência"></select></label>
        <label>Área<select data-weekly-area aria-label="Área"></select></label>
        <label>Centro de trabalho<select data-weekly-ct aria-label="Centro de trabalho"></select></label>
      </div>

      <section class="conf-summary" data-weekly-total>
        <h2>Apropriação do recorte</h2>
        <div class="metric">—</div>
        <p role="status">Consultando atual.xlsx…</p>
        <div data-ratio hidden></div>
      </section>

      <h2>Tarefas confirmadas</h2>
      <p data-weekly-message role="status"></p>

      <div class="program-scroll" role="region" aria-label="Tarefas confirmadas" tabindex="0" hidden>
        <table class="program-table">
          <thead>
            <tr>
              ${taskColumns.map(title => `<th scope="col">${title}</th>`).join('')}
              <th scope="col">Confirmada no site em</th>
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

  const root = page.querySelector('#weekly-details');
  const find = selector => root.querySelector(selector);
  const group = find('[data-weekly-group]');
  const area = find('[data-weekly-area]');
  const center = find('[data-weekly-ct]');
  const report = find('[data-weekly-total]');
  const messageBox = find('[data-weekly-message]');
  const table = find('.program-scroll');
  const pagination = find('.program-pagination');
  const previous = find('[data-previous]');
  const next = find('[data-next]');

  let rows;
  let message = 'Consultando atual.xlsx…';
  let pageNumber = 0;

  option(group, '', 'Todas as gerências');
  for (const name of groups) option(group, name);

  option(area, '', 'Todas as áreas');
  option(center, '', 'Todos os centros');

  function rowElement(task) {
    const tr = document.createElement('tr');

    task.values.forEach((value, index) => {
      const cell = tr.insertCell();
      cell.textContent = index === 0 ? task.area.title : value;

      if (index === 0 && task.area.management === 'COMPARTILHADOS') {
        const badge = document.createElement('span');
        badge.className = 'shared-label';
        badge.textContent = 'Compartilhada';
        cell.append(badge);
      }
    });

    if (task.confirmedInWorkbook) {
      const origin = document.createElement('small');
      origin.className = 'program-tag';
      origin.textContent = 'tarefasconf.xlsx';
      tr.cells[9].append(origin);
    }

    const time = task.decision?.confirmada === true ? task.decision.atualizadoEm?.toDate?.() : null;
    tr.insertCell().textContent = time ? dateTime.format(time) : '—';

    return tr;
  }

  function update() {
    if (!rows) {
      renderWeeklyTotal(report, null, message);
      messageBox.textContent = '';
      table.hidden = true;
      pagination.hidden = true;
      return;
    }

    const filtered = rows.filter(row =>
      (!area.value || row.area.key === area.value)
      && (!center.value || row.values[5] === center.value)
      && (
        !group.value
        || gerenciaPorCt(row.area.management, row.values[5]) === group.value
      ),
    );

    renderWeeklyTotal(report, filtered);

    const confirmed = filtered.filter(row => isProgramTaskConfirmed(row, row.decision));
    const pages = Math.max(1, Math.ceil(confirmed.length / perPage));

    pageNumber = Math.min(pageNumber, pages - 1);
    messageBox.textContent = confirmed.length
      ? ''
      : 'Nenhuma tarefa confirmada nos filtros selecionados.';

    table.hidden = !confirmed.length;
    pagination.hidden = pages < 2;
    find('[data-pages]').textContent = `Página ${pageNumber + 1} de ${pages}`;
    previous.disabled = pageNumber === 0;
    next.disabled = pageNumber + 1 >= pages;

    const start = pageNumber * perPage;

    find('tbody').replaceChildren(
      ...confirmed.slice(start, start + perPage).map(rowElement),
    );
  }

  for (const select of [group, area, center]) {
    select.addEventListener('change', () => { pageNumber = 0; update(); });
  }

  previous.addEventListener('click', () => { pageNumber--; update(); });
  next.addEventListener('click', () => { pageNumber++; update(); });

  return watchAppropriation((loadedRows, status) => {
    rows = loadedRows;
    message = status;

    if (rows) {
      const areas = new Map(
        rows.filter(row => row.area.key).map(row => [row.area.key, row.area.title]),
      );

      const centers = new Map(
        rows.filter(row => row.values[5]).map(row => [row.values[5], row.values[5]]),
      );

      fillOptions(area, areas, 'Todas as áreas');
      fillOptions(center, centers, 'Todos os centros');
    }

    update();
  });
}
