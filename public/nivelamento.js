import { readOpenOrders } from './carteira-ordens.js';
import { createNivelamentoPreferences } from './nivelamento-preferencias.js';
import { getArea, normalize, readSharedWorkbook } from './programacao.js';

const numeric = new Intl.NumberFormat('pt-BR', { maximumFractionDigits: 2 });
const percent = new Intl.NumberFormat('pt-BR', { style: 'percent', maximumFractionDigits: 1 });
const orderSort = (a, b) => a.localeCompare(b, 'pt-BR', { numeric: true });

const supportCenters = new Set([
  'MANDTU', 'SOLDADOR', 'CALDHC', 'FUNILEIR', 'OPMAQ', 'CAMIMUNC', 'EMPILHAD',
  'MANDHC', 'AUSEGUIN', 'ISOLADOR', 'MANDVAZA', 'CALDVAZA', 'CALDTU',
  'PINTJCHT', 'MANDDSC', 'CALDDSC', 'OPGUIN', 'SOLDDSC', 'GUINDMED',
  'AUSETU', 'OFICOMPL', 'PINTJATQ', 'RECVALV', 'PACARREG', 'RETROESC',
  'AUSEDSC', 'CAMIBASC', 'CALDOFIC', 'GUINDPEQ', 'CALDDC', 'MANDDC',
  'MANDPURG', 'CALDPURG', 'SOLDOFIC', 'AUSEDC', 'PINTJATO', 'SOLDVAZA',
  'AUSEHC', 'GUINDGRA', 'HIDROJAT', 'CAMIPRAN', 'PLATSANF', 'CAMIVAC',
  'SOLDPURG', 'MECAPURG', 'PLATARTI', 'CALD', 'MAND', 'SOLD', 'AUSE',
  'CAMIROLL', 'CAMIPOLI', 'CAMICOMB', 'CAMISECA',
]);

const rowLabels = {
  daily: 'No diário',
  open: 'Em aberto',
  confirmed: 'Confirmada',
};

const restrictions = {
  '1': 'Início obrigatório',
  '2': 'Início não antes de',
  '3': 'Início não depois de',
};

const hoursText = value => value === null ? '—' : `${numeric.format(value)} h`;

function key(value) {
  const text = value.trim().toUpperCase();
  return /^\d+$/.test(text) ? text.replace(/^0+(?=\d)/, '') : text;
}

function isHeading(value, label) {
  const text = normalize(value);
  if (label === 'ordem') return /^(?:ordem|ordemdemanutencao|numero(?:da|de)?ordem|nordem)$/.test(text);
  return text.includes('confirmacao') || text === 'confirm';
}

async function readRows(source, name, width, orderColumn, confirmationColumn) {
  const { xlsx, workbook } = await readSharedWorkbook(source, name);

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet['!ref']) continue;

    const range = xlsx.utils.decode_range(sheet['!ref']);
    range.s.c = 0;
    range.e.c = width - 1;
    const grid = xlsx.utils.sheet_to_json(sheet, {
      header: 1, range, raw: false, defval: '', blankrows: true,
    });

    const heading = grid.slice(0, 100).findIndex(row =>
      isHeading(row[orderColumn], 'ordem') && isHeading(row[confirmationColumn], 'confirmacao'),
    );

    if (heading < 0) continue;

    return { xlsx, rows: grid.slice(heading + 1).map((row, index) => ({
      values: Array.from({ length: width }, (_, column) => String(row[column] ?? '').trim()),
      raw: column => sheet[xlsx.utils.encode_cell({
        r: range.s.r + heading + 1 + index,
        c: column,
      })]?.v,
    })) };
  }

  throw new Error(`Confira as colunas Ordem e Confirmação de ${name}.xlsx.`);
}

function resolveDiary(source) {
  const names = source.files.map(file => file.path.split('/').at(-1).toLowerCase())
    .filter(name => /^(?:diário|diario)\.(xlsx|xls|csv|ods)$/.test(name));

  if (names.length > 1) throw new Error('Mantenha apenas um diário na pasta compartilhada.');
  return names[0]?.split('.')[0] ?? 'diario';
}

function readHours(displayed, raw) {
  const text = displayed.trim().replace(/\s*h$/i, '').trim();
  const hhmm = /^(\d+):([0-5]\d)(?::([0-5]\d))?$/.exec(text);

  if (hhmm) return Number(hhmm[1]) + Number(hhmm[2]) / 60 + Number(hhmm[3] ?? 0) / 3600;
  if (typeof raw === 'number' && Number.isFinite(raw) && raw >= 0) return raw;
  if (!/^\d[\d.,]*$/.test(text)) return null;

  const decimal = text.lastIndexOf(',');
  const point = text.lastIndexOf('.');
  const normalized = decimal > point
    ? text.replace(/\./g, '').replace(',', '.')
    : decimal >= 0 ? text.replace(/,/g, '') : text;
  const result = Number(normalized);
  return Number.isFinite(result) && result >= 0 ? result : null;
}

async function readNivelamento(source) {
  const diary = resolveDiary(source);
  const [{ xlsx, rows: dailyRows }, { rows: openRows }, { rows: confirmedRows }] = await Promise.all([
    readRows(source, diary, 9, 1, 0),
    readRows(source, 'tarefasaber', 17, 1, 12),
    readRows(source, 'tarefasconf', 17, 1, 12),
  ]);

  const centers = new Set();
  const workload = new Map();
  const orders = new Map();
  const levelingTasks = [];
  let invalid = 0;

  function addCenter(value) {
    const center = value.toUpperCase();
    if (center) centers.add(center);
    return center;
  }

  for (const { values, raw } of dailyRows) {
    const order = key(values[1]);
    const center = addCenter(values[2]);

    if (!order || normalize(values[8]) !== 'sim') continue;

    if (!orders.has(order)) {
      orders.set(order, { number: values[1], tasks: new Map(), hasPortfolio: false });
    }

    const hours = readHours(values[7], raw(7));
    levelingTasks.push({
      order, number: values[1], confirmation: values[0], center,
      area: getArea(values[3]), operation: values[4], sub: values[5],
      text: values[6], hours,
    });
    if (!center || hours === null) {
      invalid++;
      continue;
    }

    workload.set(center, (workload.get(center) ?? 0) + hours);
  }

  function addTask(values, type, index) {
    const center = addCenter(values[4]);
    const group = orders.get(key(values[1]));
    if (!group) return;

    group.hasPortfolio = true;
    const area = getArea(values[0]);
    const taskKey = key(values[12]) || `${type}-${index}`;

    group.tasks.set(taskKey, {
      type,
      confirmation: values[12],
      area: area.title,
      areaKey: area.key,
      operation: values[2],
      sub: values[3],
      center,
      text: values[5],
      people: values[6],
      duration: values[7],
      planned: values[8],
      real: values[10],
      status: [values[9], values[11]].filter(Boolean).join(' · '),
      restriction: [restrictions[values[13]] ?? values[13], values[14]].filter(Boolean).join(' · '),
      dates: [values[15], values[16]].filter(Boolean).join(' → '),
      daily: '',
      yes: false,
    });
  }

  openRows.forEach(({ values }, index) => addTask(values, 'open', index));
  confirmedRows.forEach(({ values }, index) => addTask(values, 'confirmed', index));

  dailyRows.forEach(({ values }, index) => {
    const group = orders.get(key(values[1]));
    if (!group) return;

    const taskKey = key(values[0]) || `daily-${index}`;
    const previous = group.tasks.get(taskKey);
    const yes = normalize(values[8]) === 'sim';
    const center = values[2].toUpperCase();
    if (!group.hasPortfolio && (!yes || !supportCenters.has(center))) return;

    const area = values[3] ? getArea(values[3]) : null;

    group.tasks.set(taskKey, {
      ...previous,
      type: 'daily',
      confirmation: values[0],
      center: center || previous?.center,
      area: area?.title || previous?.area || 'Área não informada',
      areaKey: area?.key || previous?.areaKey || '',
      operation: values[4] || previous?.operation,
      sub: values[5] || previous?.sub,
      text: values[6] || previous?.text,
      daily: values[7] || previous?.daily,
      yes: yes || previous?.yes,
    });
  });

  const grouped = [...orders.entries()].filter(([, order]) => order.tasks.size).sort((a, b) => orderSort(a[1].number, b[1].number)).map(([id, order]) => ({
    id,
    number: order.number,
    support: !order.hasPortfolio,
    tasks: [...order.tasks.values()].sort((a, b) =>
      orderSort(a.operation ?? '', b.operation ?? '')
      || orderSort(a.sub ?? '', b.sub ?? '')
      || orderSort(a.confirmation, b.confirmation),
    ),
  }));

  return { xlsx, grouped, centers: [...centers].sort(orderSort), levelingTasks, workload, invalid };
}

const columns = [
  'Situação', 'Confirmação', 'Área', 'CT', 'Operação', 'Sub', 'Texto breve',
  'Executantes', 'Duração', 'Trabalho previsto', 'Trabalho no diário',
  'Trabalho real', 'Status', 'Restrição de início', 'Datas previstas',
];

export function mountNivelamento(page, userKey) {
  page.insertAdjacentHTML('beforeend', `
    <section class="panel program-panel" id="nivelamento">
      <p data-leveling-status role="status">Consultando a pasta compartilhada…</p>
      <p data-leveling-preferences role="status"></p>

      <div class="leveling-toolbar" hidden>
        <label for="leveling-area">Área
          <select id="leveling-area" data-leveling-area></select>
        </label>
        <details class="leveling-ct-picker">
          <summary data-center-summary>Centros de trabalho</summary>
          <label>Buscar CT
            <input type="search" data-center-search placeholder="Digite o código do CT">
          </label>
          <div class="leveling-centers"></div>
          <p data-no-centers hidden>Nenhum CT encontrado.</p>
        </details>
        <button type="button" class="primary" data-leveling-export>Baixar planilha</button>
      </div>

      <details class="leveling-capacity" hidden>
        <summary>Ocupação por centro de trabalho</summary>
        <p>Ocupação da semana por CT. Entram as horas da coluna H das linhas com Sim no diário.</p>
        <label>Horas na semana por executante
          <input type="number" min="0" step="0.1" inputmode="decimal" data-weekly-hours>
        </label>
        <p data-capacity-empty>Selecione os centros de trabalho para informar os executantes.</p>
        <div class="leveling-capacity-cards"></div>
      </details>

      <div class="leveling-legend" hidden>
        ${Object.entries(rowLabels).map(([kind, label]) =>
          `<span data-kind="${kind}">${label}</span>`,
        ).join('')}
      </div>

      <p data-leveling-export-status role="status"></p>
      <p data-leveling-results role="status"></p>
      <div data-leveling-orders></div>
    </section>
  `);

  const root = page.querySelector('#nivelamento');
  const find = selector => root.querySelector(selector);
  const hoursInput = find('[data-weekly-hours]');
  const areaSelect = find('[data-leveling-area]');
  const centerSearch = find('[data-center-search]');
  const exportButton = find('[data-leveling-export]');
  const exportStatus = find('[data-leveling-export-status]');
  const expanded = new Set();
  let data;
  let version;
  let generation = 0;
  let disposed = false;
  let loadedSource;
  let exporting = false;

  const settings = createNivelamentoPreferences(userKey, () => {
    hoursInput.value = settings.hours ?? '';
    if (!data) return;
    renderAreas();
    renderCenters();
    renderCapacity();
    renderOrders();
  }, message => {
    find('[data-leveling-preferences]').textContent = message;
  });

  hoursInput.value = settings.hours ?? '';
  hoursInput.addEventListener('input', () => {
    settings.hours = hoursInput.validity.valid && Number.isFinite(hoursInput.valueAsNumber)
      ? hoursInput.valueAsNumber : null;

    settings.save('horas');
    root.querySelectorAll('.leveling-capacity-card').forEach(updateCapacity);
  });

  function updateCapacity(card) {
    const center = card.dataset.center;
    const people = settings.people.get(center);
    const available = people == null || settings.hours === null ? null : people * settings.hours;
    const used = data.workload.get(center) ?? 0;
    const missing = available === null ? null : Math.max(0, available - used);
    const excess = available === null ? 0 : Math.max(0, used - available);

    const ratio = available ? used / available : null;
    card.classList.toggle('leveling-over', excess > 0);
    card.querySelector('[data-level-percent]').textContent = ratio === null ? '—' : percent.format(ratio);
    const bar = card.querySelector('progress');
    bar.hidden = ratio === null;
    bar.value = ratio === null ? 0 : Math.min(100, ratio * 100);
    card.querySelector('[data-planned]').textContent = hoursText(used);
    card.querySelector('[data-available]').textContent = hoursText(available);
    card.querySelector('[data-missing]').textContent = hoursText(missing);
    card.querySelector('[data-excess]').textContent = hoursText(available === null ? null : excess);
  }

  function renderCapacity() {
    const cards = find('.leveling-capacity-cards');

    const centers = selectedCenters();
    find('[data-capacity-empty]').hidden = centers.length > 0;

    cards.replaceChildren(...centers.map(center => {
      const card = document.createElement('article');
      card.className = 'card leveling-capacity-card';
      card.dataset.center = center;
      card.innerHTML = `
        <h3></h3>
        <label>Executantes
          <input type="number" min="0" step="1" inputmode="numeric">
        </label>
        <strong data-level-percent></strong>
        <progress class="leveling-progress" value="0" max="100" hidden></progress>
        <dl>
          <div><dt>Nivelado</dt><dd data-planned></dd></div>
          <div><dt>Capacidade</dt><dd data-available></dd></div>
          <div><dt>Faltam</dt><dd data-missing></dd></div>
          <div><dt>Horas excedentes</dt><dd data-excess></dd></div>
        </dl>
      `;

      card.querySelector('h3').textContent = center;
      card.querySelector('progress').setAttribute('aria-label', `Ocupação de ${center}`);
      const input = card.querySelector('input');
      input.value = settings.people.get(center) ?? '';
      input.addEventListener('input', () => {
        if (input.validity.valid && Number.isSafeInteger(input.valueAsNumber)) {
          settings.people.set(center, input.valueAsNumber);
        } else {
          settings.people.delete(center);
        }

        settings.save('pessoas', center);
        updateCapacity(card);
      });

      updateCapacity(card);
      return card;
    }));
  }

  function selectedCenters() {
    return data.centers.filter(center => settings.selected.has(center));
  }

  function updateCenterSummary() {
    const count = selectedCenters().length;
    find('[data-center-summary]').textContent = count
      ? `Centros de trabalho · ${count} ${count === 1 ? 'selecionado' : 'selecionados'}`
      : 'Centros de trabalho · Todos';
  }

  function renderCenters() {
    const search = normalize(centerSearch.value);
    const centers = data.centers.filter(center => normalize(center).includes(search));

    find('[data-no-centers]').hidden = centers.length > 0;
    find('.leveling-centers').replaceChildren(...centers.map(center => {
      const label = document.createElement('label');
      const toggle = document.createElement('input');
      toggle.type = 'checkbox';
      toggle.checked = settings.selected.has(center);

      toggle.addEventListener('change', () => {
        if (toggle.checked) settings.selected.add(center);
        else settings.selected.delete(center);

        settings.save('centros');
        updateCenterSummary();
        renderCapacity();
        renderOrders();
      });

      label.append(toggle, center);
      return label;
    }));

    updateCenterSummary();
  }

  function renderAreas() {
    const previous = settings.area;
    const areas = new Map();

    for (const { tasks } of data.grouped) {
      for (const task of tasks) {
        if (task.areaKey) areas.set(task.areaKey, task.area);
      }
    }

    const all = document.createElement('option');
    all.value = '';
    all.textContent = 'Todas as áreas';
    areaSelect.replaceChildren(all);

    for (const [code, title] of [...areas].sort((a, b) => orderSort(a[1], b[1]))) {
      const entry = document.createElement('option');
      entry.value = code;
      entry.textContent = title;
      areaSelect.append(entry);
    }

    if (areas.has(previous)) areaSelect.value = previous;
  }

  function taskRow(task) {
    const tr = document.createElement('tr');
    tr.dataset.kind = task.type;
    const status = task.type === 'daily' && task.yes
      ? 'Nivelada · Sim'
      : rowLabels[task.type];

    for (const value of [
      status, task.confirmation, task.area, task.center, task.operation, task.sub,
      task.text, task.people, task.duration, task.planned, task.daily,
      task.real, task.status, task.restriction, task.dates,
    ]) {
      tr.insertCell().textContent = value || '—';
    }

    return tr;
  }

  function orderBox(order) {
    const details = document.createElement('details');
    details.className = 'leveling-order-box';
    details.innerHTML = `
      <summary><strong></strong><span></span></summary>
      <div class="program-scroll" role="region" tabindex="0">
        <table class="program-table leveling-table">
          <thead><tr>${columns.map(label => `<th scope="col">${label}</th>`).join('')}</tr></thead>
          <tbody></tbody>
        </table>
      </div>`;

    details.querySelector('summary strong').textContent =
      `Ordem ${order.number}${order.support ? ' · Apoio nivelando' : ''}`;
    details.querySelector('summary span').textContent =
      `${order.tasks.length} ${order.tasks.length === 1 ? 'tarefa' : 'tarefas'}`;
    details.querySelector('.program-scroll').setAttribute('aria-label', `Tarefas da ordem ${order.number}`);

    function fillTasks() {
      const rows = details.querySelector('tbody');
      if (!rows.children.length) {
        for (const task of order.tasks) rows.append(taskRow(task));
      }
    }

    details.open = expanded.has(order.id);
    if (details.open) fillTasks();

    details.addEventListener('toggle', () => {
      if (!details.isConnected) return;

      if (details.open) {
        expanded.add(order.id);
        fillTasks();
      } else {
        expanded.delete(order.id);
      }
    });

    return details;
  }

  function renderOrders() {
    const centers = new Set(selectedCenters());
    const area = areaSelect.value;
    const matching = data.grouped.filter(order =>
      order.tasks.some(task =>
        (!area || task.areaKey === area) && (!centers.size || centers.has(task.center)),
      ),
    );

    const fragment = document.createDocumentFragment();
    for (const order of matching) fragment.append(orderBox(order));
    find('[data-leveling-orders]').replaceChildren(fragment);

    find('[data-leveling-results]').textContent = matching.length
      ? `${matching.length} ${matching.length === 1 ? 'ordem' : 'ordens'} nos filtros selecionados.`
      : 'Nenhuma ordem nos filtros selecionados.';

    exportButton.disabled = exporting || !filteredLevelingTasks().length;
  }

  function filteredLevelingTasks() {
    const centers = new Set(selectedCenters());
    const area = areaSelect.value;
    return data.levelingTasks.filter(task =>
      task.center && (!centers.size || centers.has(task.center))
        && (!area || task.area.key === area),
    );
  }

  exportButton.addEventListener('click', async () => {
    const tasks = filteredLevelingTasks();
    if (exporting || !tasks.length) return;

    const request = generation;
    const { xlsx } = data;
    exporting = true;
    exportButton.disabled = true;
    exportStatus.textContent = 'Preparando a planilha…';

    try {
      const orders = await readOpenOrders(loadedSource, { includeClosed: true });
      if (disposed || request !== generation) return;

      const texts = new Map(orders.map(({ values }) => [key(values[3]), values[4]]));
      const numbers = new Map(tasks.map(task => [task.order, task.number]));
      const orderRows = [...numbers].sort((a, b) => orderSort(a[1], b[1]));
      const book = xlsx.utils.book_new();

      xlsx.utils.book_append_sheet(book, xlsx.utils.aoa_to_sheet([
        ['Ordem', 'Texto breve da ordem'],
        ...orderRows.map(([id, number]) => [number, texts.get(id) ?? '']),
      ]), 'Ordens');
      xlsx.utils.book_append_sheet(book, xlsx.utils.aoa_to_sheet([
        ['Ordem', 'Confirmação', 'Área', 'Centro de trabalho', 'Operação', 'Suboperação',
          'Texto breve da tarefa', 'Trabalho no diário (h)'],
        ...tasks.map(task => [
          task.number, task.confirmation, task.area.title, task.center, task.operation,
          task.sub, task.text, task.hours,
        ]),
      ]), 'Tarefas');
      xlsx.writeFile(book, 'nivelamento.xlsx');

      const missing = orderRows.filter(([id]) => !texts.get(id)).length;
      exportStatus.textContent = missing
        ? `Planilha gerada. ${missing} ${missing === 1 ? 'ordem sem texto breve' : 'ordens sem texto breve'} em ordens.xlsx.`
        : 'Planilha gerada.';
    } catch (error) {
      if (!disposed && request === generation) {
        exportStatus.textContent = `Não foi possível gerar a planilha. ${error.message}`;
      }
    } finally {
      if (!disposed && request === generation) {
        exporting = false;
        exportButton.disabled = !filteredLevelingTasks().length;
      }
    }
  });

  areaSelect.addEventListener('change', () => {
    settings.area = areaSelect.value;
    settings.save('area');
    renderOrders();
  });
  centerSearch.addEventListener('input', renderCenters);

  return {
    async sourceChanged(source, failed) {
      if (disposed || (!failed && !source)) return;
      if (!failed && source?.version && version === source.version) return;

      version = failed ? undefined : source.version;
      const request = ++generation;
      const status = find('[data-leveling-status]');
      data = undefined;
      loadedSource = undefined;
      exporting = false;
      exportStatus.textContent = '';

      find('.leveling-toolbar').hidden = true;
      find('.leveling-capacity').hidden = true;
      find('.leveling-legend').hidden = true;
      find('[data-leveling-results]').textContent = '';
      find('[data-leveling-orders]').replaceChildren();

      if (failed || !version) {
        status.textContent = failed
          ? 'Não foi possível consultar a pasta compartilhada.'
          : 'Envie diario.xlsx, tarefasaber.xlsx e tarefasconf.xlsx em Configurações.';
        return;
      }

      status.textContent = 'Lendo as planilhas de Nivelamento…';

      try {
        const loaded = await readNivelamento(source);
        if (disposed || request !== generation) return;

        data = loaded;
        loadedSource = source;

        const count = data.grouped.length;
        const warning = data.invalid ? ` · ${data.invalid} linhas com Sim têm CT ou trabalho inválido.` : '';

        status.textContent = count
          ? `${count} ${count === 1 ? 'ordem com linha' : 'ordens com linhas'} Sim no diário${warning}`
          : 'Nenhuma ordem com Sim na coluna I do diário.';

        find('.leveling-toolbar').hidden = false;
        find('.leveling-capacity').hidden = false;
        find('.leveling-legend').hidden = !count;
        renderAreas();
        renderCenters();
        renderCapacity();
        renderOrders();
      } catch (error) {
        if (disposed || request !== generation) return;

        version = undefined;
        status.textContent = `Não foi possível carregar o Nivelamento. ${error.message}`;
      }
    },

    dispose() {
      disposed = true;
      settings.dispose();
    },
  };
}
