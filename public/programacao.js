import { gerenciaPorCt } from './gerencias.js';
import { getApp } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-app.js';
import { getAuth } from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-auth.js';
import {
  collection, doc, getDocFromServer, getFirestore, onSnapshot,
  runTransaction, serverTimestamp,
} from 'https://www.gstatic.com/firebasejs/11.10.0/firebase-firestore.js';

const columns = [
  'Área operacion.', 'Ordem', 'Operação', 'Suboperação', 'TxtDesc.Oper.',
  'CenTrabOperação', 'Número', 'Duração normal', 'Trabalho', 'Confirmação',
  'StatUsuárOper.',
];

const areas = [
  [1, 'Automação'], [2, 'Elétrica'], [3, 'Instrumentação'],
  [4, 'Coque', 'CQ/HI'], [5, 'HDT Diesel', 'CQ/HI'],
  [6, 'Craqueamento', 'DE/CCF'], [7, 'Destilação', 'DE/CCF'],
  [8, 'Dinâmicos'], [9, 'Engenharia'], [10, 'Refeitório'], [11, 'Otimização'],
  [12, 'Planej. Manut.'], [13, 'Suporte Operacional'], [14, 'Segurança'],
  [15, 'Estáticos'], [16, 'Suprimento'], [17, 'Inspeção'],
  [18, 'Transf. e Estoc.', 'TE/UT'], [19, 'Utilidades', 'TE/UT'],
  [20, 'Telecomunicações'], [21, 'Qualidade'], [22, 'Transpetro'],
  [23, 'HDT Nafta', 'CQ/HI'], [26, 'Mov. Cargas'],
].map(([code, name, management = 'COMPARTILHADOS']) => ({
  key: String(code),
  title: `${code} · ${name}`,
  name,
  management,
}));

const db = () => getFirestore(getApp());
const headers = columns.map(normalize);
const tagHeaders = new Set(
  ['TAG', 'TAG Equipamento', 'TAG do Equipamento', 'Identificação TAG'].map(normalize),
);
const perPage = 35;
const emptyDecision = { confirmada: false, motivo: '', justificativa: '', revisao: 0 };
let excelModule;

function searchText(value) {
  return String(value ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .toLowerCase().trim();
}

function normalize(value) {
  return searchText(value).replace(/[^a-z0-9]/g, '');
}

function getArea(value) {
  const text = value.trim();
  if (!text) return { key: '', title: 'Área não informada', management: '' };

  const code = /^0*(\d+)(?:[.,]0+)?$/.exec(text)?.[1];

  return areas.find(area => area.key === code || normalize(area.name) === normalize(text))
    ?? { key: `outra:${text}`, title: text, management: '' };
}

function option(select, label, value) {
  const element = document.createElement('option');
  element.textContent = label;
  element.value = value;
  select.append(element);
}

export async function readSharedWorkbook(source, name) {
  const accepted = new Set([
    `${name}.xlsx`, `${name}.xls`, `${name}.csv`, `${name}.ods`,
  ]);

  const files = source.files.filter(file =>
    accepted.has(file.path.split('/').at(-1).toLowerCase()),
  );

  if (files.length !== 1) {
    throw new Error(files.length
      ? `Há mais de uma planilha chamada ${name} na pasta. Envie apenas uma.`
      : `A pasta compartilhada precisa conter a planilha ${name}.xlsx.`);
  }

  const file = files[0];

  if (!file.bytes || !file.parts || !Number.isSafeInteger(file.firstPart)) {
    throw new Error(`Envie novamente a pasta para disponibilizar o conteúdo de ${name}.`);
  }

  const parts = await Promise.all(Array.from({ length: file.parts }, async (_, index) => {
    const ref = doc(db(), 'carteiraVersoes', source.version, 'partes', String(file.firstPart + index));
    const snap = await getDocFromServer(ref);
    const chunk = snap.data()?.dados?.toUint8Array();

    if (!chunk) throw new Error('Uma parte da planilha está ausente. Envie a pasta novamente.');

    return chunk;
  }));

  const bytes = new Uint8Array(file.bytes);
  let offset = 0;

  for (const chunk of parts) {
    if (offset + chunk.length > bytes.length) throw new Error('O tamanho da planilha é inválido.');
    bytes.set(chunk, offset);
    offset += chunk.length;
  }

  if (offset !== bytes.length) throw new Error('O envio da planilha está incompleto.');

  excelModule ??= import('https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs')
    .catch(() => {
      excelModule = undefined;
      throw new Error('Não foi possível carregar o leitor de Excel. Confira a conexão e tente novamente.');
    });

  const xlsx = await excelModule;
  return { xlsx, workbook: xlsx.read(bytes, { type: 'array', raw: true }), bytes };
}

function confirmationKey(value) {
  const text = String(value ?? '').trim().toUpperCase();
  const number = /^(\d+)(?:[.,]0+)?$/.exec(text)?.[1];
  return number ? number.replace(/^0+(?=\d)/, '') : text;
}

async function readExternalConfirmations(source) {
  const available = source.files.some(file =>
    /(?:^|\/)tarefasconf\.(xlsx|xls|csv|ods)$/i.test(file.path),
  );

  const confirmed = new Set();
  if (!available) return confirmed;

  const { xlsx, workbook } = await readSharedWorkbook(source, 'tarefasconf');
  let found = false;

  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    if (!sheet['!ref']) continue;

    const range = xlsx.utils.decode_range(sheet['!ref']);
    range.s.c = 12;
    range.e.c = 12;

    const grid = xlsx.utils.sheet_to_json(sheet, {
      header: 1, range, raw: false, defval: '', blankrows: true,
    });

    const header = grid.slice(0, 100).findIndex(row =>
      /^(?:(?:codigo|cod)(?:de)?)?confirmacao$/.test(normalize(row[0])),
    );

    if (header < 0) continue;
    found = true;

    for (const row of grid.slice(header + 1)) {
      const key = confirmationKey(row[0]);
      if (key) confirmed.add(key);
    }
  }

  if (!found) {
    throw new Error('Confira se a coluna M de tarefasconf.xlsx contém o cabeçalho Confirmação.');
  }

  return confirmed;
}

export function isProgramTaskConfirmed(task, decision) {
  return task.confirmedInWorkbook === true || decision?.confirmada === true;
}

export async function readProgram(source) {
  const [{ xlsx, workbook, bytes }, externalConfirmations] = await Promise.all([
    readSharedWorkbook(source, 'atual'),
    readExternalConfirmations(source),
  ]);

  const digest = await crypto.subtle.digest('SHA-256', bytes);
  const id = Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('');
  let bestMatch = null;

  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    const grid = xlsx.utils.sheet_to_json(sheet, {
      header: 1, raw: false, defval: '', blankrows: true,
    });

    const headings = grid.slice(0, 50).map(row => row.map(normalize));

    for (const [line, labels] of headings.entries()) {
      const positions = headers.map(header => labels.indexOf(header));
      const missing = columns.filter((_, index) => positions[index] < 0);

      if (!bestMatch || missing.length < bestMatch.length) bestMatch = missing;
      if (missing.length) continue;

      const tagColumn = labels.findIndex(label => tagHeaders.has(label));

      const rows = grid.slice(line + 1).flatMap((row, index) => {
        const values = positions.map(position => String(row[position] ?? '').trim());
        if (!values[1]) return [];

        const tag = tagColumn < 0 ? '' : String(row[tagColumn] ?? '').trim();
        const search = [values[4], values[1], values[9], tag].map(searchText);

        return {
          id: String(line + 2 + index),
          values,
          area: getArea(values[0]),
          tag,
          search,
          confirmedInWorkbook: externalConfirmations.has(confirmationKey(values[9])),
        };
      });

      const importedIds = new Set(rows.filter(row => row.confirmedInWorkbook).map(row => row.id));

      return { id, sheet: name, rows, xlsx, importedIds };
    }
  }

  throw new Error(`Cabeçalhos não encontrados em atual: ${(bestMatch ?? columns).join(', ')}.`);
}

export function mountProgramacao(root) {
  root.insertAdjacentHTML('beforeend', `
    <section class="panel program-panel" aria-label="Tarefas da programação">
      <p data-program-status role="status">Consultando a pasta compartilhada…</p>

      <div class="program-tools" hidden>
        <div class="program-filters">
          <label class="program-search">
            Buscar tarefas
            <input type="search" data-search placeholder="Texto breve, ordem, confirmação ou TAG">
          </label>
          <label>Gerência<select data-management></select></label>
          <label>Área<select data-area></select></label>
          <label>CT<select data-center aria-label="CT"></select></label>
        </div>

        <div class="program-actions">
          <button type="button" class="primary" data-export="confirmed">Baixar confirmadas</button>
          <button type="button" class="program-button" data-export="justified">Baixar justificativas</button>
        </div>
      </div>

      <p class="program-note" data-program-note role="status"></p>

      <div class="program-scroll" role="region" aria-label="Tabela de tarefas" tabindex="0" hidden>
        <table class="program-table">
          <thead>
            <tr>
              ${columns.map(column => `<th scope="col">${column}</th>`).join('')}
              <th scope="col">Justificativa</th>
              <th scope="col">Motivo</th>
              <th scope="col">Confirmar</th>
            </tr>
          </thead>
          <tbody></tbody>
        </table>
      </div>

      <div class="program-pagination" hidden>
        <button type="button" class="program-button" data-page="previous">Anterior</button>
        <span data-page-info></span>
        <button type="button" class="program-button" data-page="next">Próxima</button>
      </div>
    </section>
  `);

  const find = selector => root.querySelector(selector);
  const status = find('[data-program-status]');
  const note = find('[data-program-note]');
  const management = find('[data-management]');
  const areaSelect = find('[data-area]');
  const center = find('[data-center]');
  const searchInput = find('[data-search]');
  const tbody = find('tbody');
  const tools = find('.program-tools');
  const scroll = find('.program-scroll');
  const pagination = find('.program-pagination');
  const downloadConfirmed = find('[data-export="confirmed"]');
  const downloadJustified = find('[data-export="justified"]');
  const previous = find('[data-page="previous"]');
  const next = find('[data-page="next"]');

  const drafts = new Map();
  const saving = new Set();
  let program;
  let decisions = new Map();
  let decisionsReady = false;
  let unsubscribe;
  let version;
  let request = 0;
  let page = 0;
  let disposed = false;
  let onlineDecisionsError = false;

  option(management, 'Todas as gerências', '');

  for (const name of ['CQ/HI', 'DE/CCF', 'TE/UT', 'COMPARTILHADOS']) {
    option(management, name, name);
  }

  function filtered() {
    const tokens = searchText(searchInput.value).split(/\s+/).filter(Boolean);
    const group = management.value;
    const area = areaSelect.value;
    const workCenter = center.value;

    return program?.rows.filter(row => {
      const matchesGroup = !group
        || gerenciaPorCt(row.area.management, row.values[5]) === group;

      return matchesGroup
        && (!area || row.area.key === area)
        && (!workCenter || row.values[5] === workCenter)
        && tokens.every(token => row.search.some(value => value.includes(token)));
    }) ?? [];
  }

  function current(id) {
    const decision = decisions.get(id) ?? emptyDecision;
    return program?.importedIds.has(id) ? { ...decision, confirmada: true } : decision;
  }

  function isJustified(decision) {
    return !decision.confirmada && Boolean(decision.motivo && decision.justificativa);
  }

  function updateSummary() {
    const rows = filtered();
    const confirmed = rows.filter(row => current(row.id).confirmada).length;
    const justified = rows.filter(row => isJustified(current(row.id))).length;

    if (onlineDecisionsError) {
      status.textContent = 'Não foi possível consultar as marcações. Confira as regras do Firestore.';
    } else if (program && !decisionsReady) {
      status.textContent = 'Consultando as confirmações e justificativas…';
    } else if (program) {
      const pending = rows.length - confirmed - justified;
      status.textContent = `${rows.length} tarefas · ${confirmed} confirmadas · ${justified} justificadas · ${pending} pendentes`;
    }

    downloadConfirmed.disabled = !decisionsReady || !confirmed;
    downloadJustified.disabled = !decisionsReady || !justified;
    return rows;
  }

  function syncVisible() {
    for (const row of tbody.querySelectorAll('[data-task]')) {
      const id = row.dataset.task;
      const decision = current(id);
      const fields = drafts.get(id) ?? decision;
      const imported = program?.importedIds.has(id);
      const busy = !decisionsReady || saving.has(id);

      row.classList.toggle('program-confirmed', decision.confirmada);
      row.querySelector('[data-task-state]').textContent = imported
        ? 'Confirmada · tarefasconf.xlsx'
        : decision.confirmada ? 'Confirmada' : isJustified(decision) ? 'Justificada' : 'Pendente';

      const confirm = row.querySelector('[data-action="confirm"]');
      confirm.textContent = decision.confirmada ? 'Desmarcar' : 'Confirmar';
      confirm.setAttribute('aria-pressed', String(decision.confirmada));
      confirm.hidden = imported;
      confirm.disabled = busy || imported;

      const form = row.querySelector('form');
      const reason = form.elements.motivo;
      const justification = form.elements.justificativa;

      if (reason.value !== fields.motivo) reason.value = fields.motivo;
      if (justification.value !== fields.justificativa) justification.value = fields.justificativa;

      reason.disabled = busy || decision.confirmada;
      justification.disabled = busy || decision.confirmada;
      form.querySelector('[type="submit"]').disabled = busy || decision.confirmada;
    }
  }

  function renderRows() {
    const rows = updateSummary();
    const pages = Math.max(1, Math.ceil(rows.length / perPage));

    page = Math.min(page, pages - 1);
    scroll.hidden = !rows.length;
    pagination.hidden = pages < 2;
    find('[data-page-info]').textContent = `Página ${page + 1} de ${pages}`;
    previous.disabled = page === 0;
    next.disabled = page + 1 >= pages;

    tbody.replaceChildren(...rows.slice(page * perPage, (page + 1) * perPage).map(task => {
      const row = document.createElement('tr');
      row.dataset.task = task.id;

      for (const [index, value] of task.values.entries()) {
        const cell = row.insertCell();
        cell.textContent = index === 0 ? task.area.title : value;

        if (index === 0 && task.area.management === 'COMPARTILHADOS') {
          const shared = document.createElement('span');
          shared.className = 'shared-label';
          shared.textContent = 'Compartilhada';
          cell.append(shared);
        }

        if (index === 4 && task.tag) {
          const tag = document.createElement('small');
          tag.className = 'program-tag';
          tag.textContent = `TAG: ${task.tag}`;
          cell.append(tag);
        }
      }

      const formId = `program-task-form-${task.id}`;

      const justification = row.insertCell();
      justification.className = 'program-field-cell';
      justification.innerHTML = `<textarea name="justificativa" form="${formId}" rows="2"
        maxlength="1000" aria-label="Justificativa" required></textarea>`;

      const reason = row.insertCell();
      reason.className = 'program-field-cell';
      reason.innerHTML = `<input name="motivo" form="${formId}"
        maxlength="160" aria-label="Motivo" required>`;

      const action = row.insertCell();
      action.className = 'program-task-actions';
      action.innerHTML = `
        <form id="${formId}">
          <strong data-task-state></strong>
          <button class="program-button" type="button" data-action="confirm"></button>
          <button type="submit" class="program-button">Salvar justificativa</button>
        </form>
      `;

      action.querySelector('[data-action="confirm"]').addEventListener('click', () => {
        const decision = current(task.id);
        save(task.id, { ...decision, confirmada: !decision.confirmada });
      });

      const form = action.querySelector('form');

      row.addEventListener('input', () => {
        drafts.set(task.id, {
          motivo: form.elements.motivo.value,
          justificativa: form.elements.justificativa.value,
        });
      });

      form.addEventListener('submit', event => {
        event.preventDefault();

        const motivo = form.elements.motivo.value.trim();
        const justificativa = form.elements.justificativa.value.trim();

        if (!motivo || !justificativa) {
          note.textContent = 'Preencha o motivo e a justificativa.';
          return;
        }

        save(task.id, { ...current(task.id), confirmada: false, motivo, justificativa }, true);
      });

      return row;
    }));

    syncVisible();
  }

  async function save(id, nextDecision, savedForm = false) {
    const programId = program?.id;
    const requestId = request;
    const uid = getAuth(getApp()).currentUser?.uid;

    if (!uid || !decisionsReady || !programId || saving.has(id) || program.importedIds.has(id)) return;

    saving.add(id);
    note.textContent = 'Salvando…';
    syncVisible();

    try {
      const ref = doc(db(), 'carteiraProgramacao', programId, 'tarefas', id);

      await runTransaction(db(), async transaction => {
        const existing = (await transaction.get(ref)).data() ?? emptyDecision;

        if (existing.revisao !== nextDecision.revisao) {
          throw new Error('A tarefa mudou em outra sessão. Confira a marcação atual e tente novamente.');
        }

        transaction.set(ref, {
          confirmada: nextDecision.confirmada,
          motivo: nextDecision.motivo,
          justificativa: nextDecision.justificativa,
          revisao: existing.revisao + 1,
          atualizadoEm: serverTimestamp(),
          autor: uid,
        });
      });

      if (disposed || requestId !== request) return;

      if (savedForm) {
        const draft = drafts.get(id);

        if (
          draft?.motivo.trim() === nextDecision.motivo
          && draft.justificativa.trim() === nextDecision.justificativa
        ) drafts.delete(id);
      }

      note.textContent = savedForm ? 'Justificativa salva.' : 'Confirmação atualizada.';
    } catch (error) {
      if (!disposed && requestId === request) {
        note.textContent = `Não foi possível salvar. ${error.message}`;
      }
    } finally {
      if (!disposed && requestId === request) {
        saving.delete(id);
        syncVisible();
      }
    }
  }

  function exportRows(type) {
    if (!program || !decisionsReady) return;

    const confirmed = type === 'confirmed';
    const selected = filtered().filter(row => {
      const decision = current(row.id);
      return confirmed ? decision.confirmada : isJustified(decision);
    });

    if (!selected.length) return;

    const heading = [
      ...columns, 'Área', 'Gerência', 'Compartilhada',
      ...(confirmed ? [] : ['Motivo', 'Justificativa']),
    ];

    const lines = selected.map(row => {
      const decision = current(row.id);

      return [
        ...row.values,
        row.area.title,
        gerenciaPorCt(row.area.management, row.values[5]),
        row.area.management === 'COMPARTILHADOS' ? 'Sim' : 'Não',
        ...(confirmed ? [] : [decision.motivo, decision.justificativa]),
      ];
    });

    const book = program.xlsx.utils.book_new();
    const sheet = program.xlsx.utils.aoa_to_sheet([heading, ...lines]);
    const name = confirmed ? 'Confirmadas' : 'Justificativas';

    program.xlsx.utils.book_append_sheet(book, sheet, name);
    program.xlsx.writeFile(book, `programacao-${name.toLowerCase()}.xlsx`);
  }

  management.addEventListener('change', () => { page = 0; renderRows(); });
  areaSelect.addEventListener('change', () => { page = 0; renderRows(); });
  center.addEventListener('change', () => { page = 0; renderRows(); });
  searchInput.addEventListener('input', () => { page = 0; renderRows(); });
  previous.addEventListener('click', () => { page--; renderRows(); });
  next.addEventListener('click', () => { page++; renderRows(); });
  downloadConfirmed.addEventListener('click', () => exportRows('confirmed'));
  downloadJustified.addEventListener('click', () => exportRows('justified'));

  return {
    async sourceChanged(source, failed) {
      if (disposed) return;

      if (failed) {
        status.textContent = 'Não foi possível consultar a pasta compartilhada.';
        return;
      }

      if (!source || version === source.version) {
        if (source && !source.version) {
          status.textContent = 'Envie a pasta com a planilha atual.xlsx em Configurações.';
        }
        return;
      }

      version = source.version;
      const requestId = ++request;

      unsubscribe?.();
      unsubscribe = undefined;
      program = undefined;
      decisionsReady = false;
      onlineDecisionsError = false;
      decisions = new Map();
      drafts.clear();
      saving.clear();
      tools.hidden = true;
      scroll.hidden = true;
      pagination.hidden = true;
      tbody.replaceChildren();
      note.textContent = '';
      status.textContent = 'Lendo a planilha atual…';

      try {
        const loaded = await readProgram(source);
        if (disposed || requestId !== request) return;

        program = loaded;
        page = 0;

        const previousArea = areaSelect.value;
        const previousCenter = center.value;

        areaSelect.replaceChildren();
        center.replaceChildren();
        option(areaSelect, 'Todas as áreas', '');
        option(center, 'Todos os CTs', '');

        const available = new Map(program.rows.map(row => [row.area.key, row.area]));

        for (const area of [...available.values()].sort((a, b) =>
          a.title.localeCompare(b.title, 'pt-BR', { numeric: true }),
        )) {
          if (area.key) option(areaSelect, area.title, area.key);
        }

        const centers = [...new Set(program.rows.map(row => row.values[5]).filter(Boolean))];

        for (const code of centers.sort((a, b) => a.localeCompare(b, 'pt-BR', { numeric: true }))) {
          option(center, code, code);
        }

        if (available.has(previousArea)) areaSelect.value = previousArea;
        if (centers.includes(previousCenter)) center.value = previousCenter;

        tools.hidden = false;
        renderRows();

        const tasks = collection(db(), 'carteiraProgramacao', program.id, 'tarefas');

        unsubscribe = onSnapshot(tasks, snapshot => {
          if (disposed || requestId !== request) return;

          decisions = new Map(snapshot.docs.map(doc => [doc.id, doc.data()]));
          decisionsReady = true;
          onlineDecisionsError = false;
          updateSummary();
          syncVisible();
        }, () => {
          if (disposed || requestId !== request) return;

          decisionsReady = false;
          onlineDecisionsError = true;
          updateSummary();
          syncVisible();
        });
      } catch (error) {
        if (!disposed && requestId === request) {
          status.textContent = `Não foi possível ler atual. ${error.message}`;
        }
      }
    },

    dispose() {
      disposed = true;
      unsubscribe?.();
    },
  };
}

export { getArea, normalize };
