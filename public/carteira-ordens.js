import { gerenciaPorCt } from './gerencias.js';
import { getArea, normalize, readSharedWorkbook } from './programacao.js';

const columns = [
  'Área operacion.', 'Grupo planej.', 'Nota', 'Ordem', 'Texto breve',
  'CenTrabPrinc.', 'Status usuário', 'Status sistema', 'Cód.plan.ordem',
  'Sala', 'Prioridade', 'Data de entrada',
];

const groups = ['DE/CCF', 'CQ/HI', 'TE/UT', 'COMPARTILHADOS'];
const perPage = 35;

export function hasStatus(value, status) {
  return (value.toUpperCase().match(/[A-Z0-9]+/g) ?? []).includes(status);
}

function isHeader(row) {
  const labels = row.map(normalize);
  const order = /^(?:ordem|ordemdemanutencao|numero(?:da|de)?ordem|nordem)$/.test(labels[3] ?? '');

  return order && (
    (labels[0] ?? '').startsWith('area')
    || (labels[4] ?? '').startsWith('texto')
    || (labels[6] ?? '').startsWith('status')
    || (labels[7] ?? '').startsWith('status')
    || (labels[8] ?? '').includes('plan')
  );
}

function entryDate(xlsx, raw, displayed, date1904) {
  if (typeof raw !== 'number' || !/^\d+$/.test(displayed)) return displayed;

  const date = xlsx.SSF.parse_date_code(raw, { date1904 });
  if (!date) return displayed;

  const day = String(date.d).padStart(2, '0');
  const month = String(date.m).padStart(2, '0');

  return `${day}/${month}/${date.y}`;
}

export async function readOpenOrders(source, { includeClosed = false } = {}) {
  const { xlsx, workbook } = await readSharedWorkbook(source, 'ordens');

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet['!ref']) continue;

    const range = xlsx.utils.decode_range(sheet['!ref']);
    range.s.c = 0;
    range.e.c = 11;

    const grid = xlsx.utils.sheet_to_json(sheet, {
      header: 1,
      range,
      raw: false,
      defval: '',
      blankrows: true,
    });

    const heading = grid.slice(0, 100).findIndex(isHeader);
    if (heading < 0) continue;

    const orders = new Map();
    const date1904 = Boolean(workbook.Workbook?.WBProps?.date1904);

    for (let line = heading + 1; line < grid.length; line++) {
      const values = columns.map((_, index) => String(grid[line][index] ?? '').trim());
      const number = values[3];

      if (!number || isHeader(values)) continue;

      const key = `ordem-${encodeURIComponent(number.toUpperCase())}`;
      const existing = orders.get(key);

      const closed = ['ENTE', 'ENCE'].some(status =>
        hasStatus(values[6], status) || hasStatus(values[7], status),
      );

      const dateCell = xlsx.utils.encode_cell({ r: range.s.r + line, c: 11 });
      values[11] = entryDate(xlsx, sheet[dateCell]?.v, values[11], date1904);

      if (!existing) {
        orders.set(key, { key, values, area: getArea(values[0]), closed });
        continue;
      }

      existing.closed ||= closed;
      if (!existing.values[4] && values[4]) existing.values[4] = values[4];
      if (!existing.values[5] && values[5]) existing.values[5] = values[5];

      for (const index of [6, 7]) {
        const statuses = `${existing.values[index]} ${values[index]}`.trim().split(/\s+/);
        existing.values[index] = [...new Set(statuses)].join(' ');
      }

      if (!existing.values[8] && values[8]) existing.values[8] = values[8];
      if (!existing.values[11] && values[11]) existing.values[11] = values[11];
    }

    return [...orders.values()].filter(order => includeClosed || !order.closed);
  }

  throw new Error(
    'Não encontrei o cabeçalho de ordens.xlsx. Confira se Ordem está na coluna D e se os dados estão nas colunas A–L.',
  );
}

function option(select, label, value) {
  const item = document.createElement('option');
  item.textContent = label;
  item.value = value;
  select.append(item);
}

export function renderPlanningOverview(root, store) {
  if (!root) return;

  const { rows, message } = store.portfolio();
  const count = rows?.filter(row => !row.values[8]).length;

  root.querySelector('.metric').textContent = rows ? count : '—';
  root.querySelector('p').textContent = rows
    ? `sem código de planejamento · ${rows.length} ordens abertas`
    : message;
}

export function mountCarteiraOrdens(page, store) {
  page.insertAdjacentHTML('beforeend', `
    <section class="panel program-panel">
      <div class="conf-filters">
        <label>Gerência<select data-group></select></label>
        <label>Área<select data-area></select></label>
      </div>

      <p data-orders-status role="status"></p>

      <div class="program-scroll" role="region" aria-label="Ordens para planejar" tabindex="0" hidden>
        <table class="program-table">
          <thead>
            <tr>${columns.map(name => `<th scope="col">${name}</th>`).join('')}</tr>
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

  const root = page.querySelector('.program-panel');
  const find = selector => root.querySelector(selector);
  const group = find('[data-group]');
  const area = find('[data-area]');

  let pageNumber = 0;
  let previousRows;
  let toPlan = [];

  option(group, 'Todas as gerências', '');
  for (const value of groups) option(group, value, value);
  option(area, 'Todas as áreas', '');

  function update() {
    if (!root.isConnected) return;

    const { rows, message } = store.portfolio();

    find('.program-scroll').hidden = true;
    find('.program-pagination').hidden = true;

    if (!rows) {
      find('[data-orders-status]').textContent = message;
      return;
    }

    if (previousRows !== rows) {
      previousRows = rows;
      toPlan = rows.filter(row => !row.values[8]);

      const selected = area.value;
      const available = new Map(toPlan.map(row => [row.area.key, row.area.title]));

      area.replaceChildren();
      option(area, 'Todas as áreas', '');

      for (const [key, title] of [...available].sort((a, b) =>
        a[1].localeCompare(b[1], 'pt-BR', { numeric: true }),
      )) {
        if (key) option(area, title, key);
      }

      if (available.has(selected)) area.value = selected;
    }

    const filtered = toPlan.filter(row =>
      (
        !group.value
        || gerenciaPorCt(row.area.management, row.values[5]) === group.value
      )
      && (!area.value || area.value === row.area.key),
    );

    find('[data-orders-status]').textContent = filtered.length
      ? `${filtered.length} ${filtered.length === 1 ? 'ordem' : 'ordens'} para planejar`
      : 'Nenhuma ordem para planejar nos filtros selecionados.';

    const pages = Math.max(1, Math.ceil(filtered.length / perPage));
    pageNumber = Math.min(pageNumber, pages - 1);

    const visible = filtered.slice(pageNumber * perPage, (pageNumber + 1) * perPage);

    find('tbody').replaceChildren(...visible.map(row => {
      const tr = document.createElement('tr');

      row.values.forEach((value, index) => {
        const cell = tr.insertCell();
        cell.textContent = index === 0 ? row.area.title : value;

        if (index === 0 && row.area.management === 'COMPARTILHADOS') {
          const badge = document.createElement('span');
          badge.className = 'shared-label';
          badge.textContent = 'Compartilhada';
          cell.append(badge);
        }
      });

      return tr;
    }));

    find('.program-scroll').hidden = !filtered.length;
    find('.program-pagination').hidden = pages < 2;
    find('[data-pages]').textContent = `Página ${pageNumber + 1} de ${pages}`;
    find('[data-previous]').disabled = pageNumber === 0;
    find('[data-next]').disabled = pageNumber + 1 >= pages;
  }

  for (const select of [group, area]) {
    select.addEventListener('change', () => { pageNumber = 0; update(); });
  }

  find('[data-previous]').addEventListener('click', () => { pageNumber--; update(); });
  find('[data-next]').addEventListener('click', () => { pageNumber++; update(); });

  update();
  return update;
}
