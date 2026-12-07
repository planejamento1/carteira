import { workbookId } from './tarefas-carteira.js';

export const cnpaPendingControls = `
  <fieldset class="cnpa-pending-choices" data-pending-choices>
    <legend>Quantidade exata de tarefas pendentes</legend>
    <div data-pending-buttons hidden>
      <button type="button" class="program-button" data-pending-count="all" aria-pressed="true">Todas</button>
    </div>
    <p data-pending-status>Carregando quantidades…</p>
  </fieldset>`;

export function bindCnpaPendingChoices(field, onChange) {
  const group = field.querySelector('[data-pending-buttons]');
  const status = field.querySelector('[data-pending-status]');
  const all = group.firstElementChild;
  const selected = new Set();
  let key = '';

  group.addEventListener('click', event => {
    const button = event.target.closest('button[data-pending-count]');
    if (!button || !group.contains(button)) return;

    if (button === all) selected.clear();
    else {
      const count = Number(button.dataset.pendingCount);
      if (selected.has(count)) selected.delete(count);
      else selected.add(count);
    }
    onChange();
  });

  return {
    get active() { return selected.size > 0; },
    accepts(count) { return selected.size === 0 || selected.has(count); },
    clear() { selected.clear(); },
    update(counts, loading) {
      group.hidden = counts === null;
      status.hidden = counts !== null && counts.length > 0;
      status.textContent = counts === null
        ? loading ? 'Carregando quantidades…' : 'Quantidades indisponíveis.'
        : 'Nenhuma quantidade disponível para estes filtros.';

      const choices = [...new Set([...(counts ?? []), ...selected])].sort((a, b) => a - b);
      const nextKey = choices.join(',');
      if (key !== nextKey) {
        key = nextKey;
        const buttons = choices.map(count => {
          const button = document.createElement('button');
          button.type = 'button';
          button.className = 'program-button';
          button.dataset.pendingCount = String(count);
          button.textContent = String(count);
          button.setAttribute('aria-label', `${count} ${count === 1 ? 'tarefa pendente' : 'tarefas pendentes'}`);
          return button;
        });
        group.replaceChildren(all, ...buttons);
      }

      all.setAttribute('aria-pressed', String(selected.size === 0));
      for (const button of group.querySelectorAll('button:not([data-pending-count="all"])')) {
        button.setAttribute('aria-pressed', String(selected.has(Number(button.dataset.pendingCount))));
      }
    },
  };
}

export function writeCnpaExcel(xlsx, entries, detail, scope, management) {
  const orders = [[
    'Ordem', 'Texto breve', 'Área operacional', 'Gerência', 'Subárea', 'CT', 'Compartilhada',
    'Status usuário', 'Status sistema', 'Impedida', 'Tarefas pendentes', 'Tarefas confirmadas',
  ]];
  const tasks = [['Ordem', 'Situação', 'Operação', 'Suboperação', 'CT', 'Texto breve', 'Confirmação', 'Status sistema']];

  for (const { row, division, shared, blocked } of entries) {
    const number = row.values[3];
    const taskInfo = detail?.byOrder?.get(workbookId(number));
    const pending = taskInfo?.pending ?? 0;
    const confirmed = (taskInfo?.tasks.length ?? 0) - pending;

    orders.push([
      number, row.values[4], row.area.title, management(row, division), division, row.values[5], shared ? 'Sim' : 'Não',
      row.values[6], row.values[7], blocked ? 'Sim' : 'Não',
      detail?.hasOpen ? pending : null, detail?.hasConfirmed ? confirmed : null,
    ]);

    for (const task of taskInfo?.tasks ?? []) {
      const { values } = task;
      tasks.push([
        number, task.confirmed ? 'Confirmada' : 'Em aberto', values[2], values[3], values[4], values[5], values[12], values[11],
      ]);
    }
  }

  const book = xlsx.utils.book_new();
  const orderSheet = xlsx.utils.aoa_to_sheet(orders);
  orderSheet['!cols'] = orders[0].map((_, index) => ({ wch: index === 1 ? 45 : 21 }));
  orderSheet['!autofilter'] = { ref: orderSheet['!ref'] };
  xlsx.utils.book_append_sheet(book, orderSheet, 'Ordens CNPA');

  const taskSheet = xlsx.utils.aoa_to_sheet(tasks);
  taskSheet['!cols'] = tasks[0].map((_, index) => ({ wch: index === 5 ? 45 : 19 }));
  taskSheet['!autofilter'] = { ref: taskSheet['!ref'] };
  xlsx.utils.book_append_sheet(book, taskSheet, 'Tarefas');

  xlsx.writeFile(book, `ordens-cnpa-${scope.toLowerCase().replace('/', '-')}.xlsx`);
}
