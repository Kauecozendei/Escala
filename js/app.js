/**
 * Controlador principal do Escala 5x2.
 * Gerenciador de escalas com edição em clique, copiar/colar, arrastar alça para repetir,
 * desfazer, cálculo de horas reais, alertas visuais e importação/exportação .xlsx/.pdf.
 */
(function () {
  'use strict';

  const Const = window.EscalaConst;
  const Storage = window.EscalaStorage;
  const Scheduler = window.EscalaScheduler;
  const Legal = window.EscalaLegal;
  const Holidays = window.EscalaHolidays;
  const Xlsx = window.EscalaXlsx;
  const Exporter = window.EscalaExporter;

  // =========================================================
  // Estado Global
  // =========================================================
  let loaded = Storage.loadWorkbook();
  let workbook = loaded.data;
  workbook.legalConfig = Legal.ensureLegalConfig(workbook.legalConfig);
  let lastCompliance = null;
  let filterEmployeeId = 'all';
  let sortEmployeesMode = 'default';
  let alertsExpanded = false;

  // Edição estilo planilha
  let selectedCell = null; // { weekIdx, empId, dateStr, colIdx }
  let clipboardCell = null; // { type: 'shift'|'folga'|'feriado'|'empty', shiftId? }
  let undoStack = [];

  // Arrastar alça de preenchimento (fill handle)
  let fillDragState = null; // { weekIdx, startEmpIdx, startColIdx, endEmpIdx, endColIdx, sourceValue }
  let selectedShiftColorIdx = 0;
  let pendingApiDiff = null;
  let draftLegalPeriods = [];

  // =========================================================
  // Utilitários
  // =========================================================
  function $(id) {
    return document.getElementById(id);
  }

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(message, type) {
    const container = $('toast-container');
    if (!container) return;
    const t = document.createElement('div');
    t.className = `toast ${type ? 'toast-' + type : ''}`;
    t.textContent = message;
    container.appendChild(t);
    setTimeout(() => t.remove(), 3400);
  }

  function persist() {
    const ok = Storage.saveWorkbook(workbook);
    const badge = $('save-indicator');
    if (badge) {
      badge.innerHTML = ok
        ? '<span class="save-dot"></span> Salvo automaticamente'
        : '⚠️ Limite de armazenamento';
    }
  }

  function getActiveMonth() {
    let m = workbook.months.find((item) => item.key === workbook.activeMonthKey);
    if (!m && workbook.months.length > 0) {
      m = workbook.months[0];
      workbook.activeMonthKey = m.key;
    }
    return m;
  }

  function getPreviousMonth(activeMonth) {
    const idx = workbook.months.findIndex((m) => m.key === activeMonth.key);
    if (idx > 0) return workbook.months[idx - 1];
    return null;
  }

  function pushUndo() {
    const month = getActiveMonth();
    if (!month) return;
    undoStack.push({
      activeMonthKey: month.key,
      monthsSnapshot: workbook.months.map((m) => ({
        key: m.key,
        cells: JSON.parse(JSON.stringify(m.cells || {})),
        weekInformedHours: JSON.parse(JSON.stringify(m.weekInformedHours || {}))
      }))
    });
    if (undoStack.length > 30) undoStack.shift();
    updateUndoBtn();
  }

  function performUndo() {
    if (undoStack.length === 0) return;
    const snap = undoStack.pop();
    (snap.monthsSnapshot || []).forEach((ms) => {
      const target = workbook.months.find((m) => m.key === ms.key);
      if (target) {
        target.cells = ms.cells;
        target.weekInformedHours = ms.weekInformedHours;
      }
    });
    if (snap.activeMonthKey) workbook.activeMonthKey = snap.activeMonthKey;
    updateUndoBtn();
    persist();
    renderAll();
    showToast('Alteração desfeita!', 'success');
  }

  function updateUndoBtn() {
    const btn = $('btn-undo');
    if (btn) btn.classList.toggle('hidden', undoStack.length === 0);
    const mobileUndo = document.querySelector('#mobile-more-menu [data-more-action="undo"]');
    if (mobileUndo) mobileUndo.classList.toggle('hidden', undoStack.length === 0);
  }

  function weekdayName(dow) {
    const map = {
      0: 'Domingo',
      1: 'Segunda-feira',
      2: 'Terça-feira',
      3: 'Quarta-feira',
      4: 'Quinta-feira',
      5: 'Sexta-feira',
      6: 'Sábado'
    };
    return map[dow] || '';
  }

  // =========================================================
  // Renderização Principal
  // =========================================================
  function renderHeaderBadges() {
    const hasEmployees = Boolean(workbook.employees && workbook.employees.length > 0);
    $('emp-count-badge').textContent = workbook.employees.length;
    $('shift-count-badge').textContent = workbook.shiftModels.length;
    const activeCity = Holidays.getActiveCity(workbook);
    const cityHols = Holidays.getCityHolidays(workbook, activeCity.id);
    $('holiday-count-badge').textContent = cityHols.length;

    $('btn-export-xlsx').disabled = !hasEmployees;
    $('btn-export-pdf').disabled = !hasEmployees;
    $('btn-print').disabled = !hasEmployees;
    $('btn-open-compliance').disabled = !hasEmployees;

    ['export-xlsx', 'export-pdf', 'print'].forEach((act) => {
      const mBtn = document.querySelector(`#mobile-more-menu [data-more-action="${act}"]`);
      if (mBtn) mBtn.disabled = !hasEmployees;
    });

    const navDot = $('compliance-nav-pill');
    if (navDot) {
      navDot.classList.toggle('hidden', !hasEmployees);
    }
  }

  function renderAll() {
    renderHeaderBadges();
    renderMonthTabs();
    renderLegendBar();
    renderEmployeeFilter();
    renderActiveSheet();
    updateUndoBtn();
  }

  function renderMonthTabs() {
    const container = $('month-tabs');
    container.innerHTML = '';
    const active = getActiveMonth();

    workbook.months.forEach((m) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `month-tab ${active && active.key === m.key ? 'is-active' : ''}`;
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-selected', active && active.key === m.key ? 'true' : 'false');
      btn.textContent = `${Const.MONTHS[m.monthIndex]}/${m.year}`;
      btn.addEventListener('click', () => {
        workbook.activeMonthKey = m.key;
        selectedCell = null;
        closePopover();
        persist();
        renderAll();
      });
      container.appendChild(btn);
    });
  }

  function renderLegendBar() {
    const bar = $('legend-bar');
    bar.innerHTML = '';

    if (workbook.shiftModels.length === 0 && workbook.employees.length === 0) {
      return;
    }

    workbook.shiftModels.forEach((s) => {
      const mins = Scheduler.calculateCellMinutes({ type: 'shift', shiftId: s.id }, { [s.id]: s });
      const chip = document.createElement('span');
      chip.className = 'legend-chip';
      chip.style.backgroundColor = s.bgColor;
      chip.style.color = s.textColor;
      chip.textContent = `${s.name}: ${s.p1Start}–${s.p1End} / ${s.p2Start}–${s.p2End} (${Scheduler.formatMinutesAsHours(mins)})`;
      bar.appendChild(chip);
    });

    const folgaChip = document.createElement('span');
    folgaChip.className = 'legend-chip';
    folgaChip.style.backgroundColor = 'var(--folga-bg)';
    folgaChip.style.color = 'var(--folga-text)';
    folgaChip.textContent = 'FOLGA';
    bar.appendChild(folgaChip);

    const feriadoChip = document.createElement('span');
    feriadoChip.className = 'legend-chip';
    feriadoChip.style.backgroundColor = 'var(--feriado-bg)';
    feriadoChip.style.color = 'var(--feriado-text)';
    feriadoChip.style.borderColor = 'var(--feriado-border)';
    feriadoChip.textContent = 'FERIADO';
    bar.appendChild(feriadoChip);
  }

  function getOrderedEmployees() {
    const list = (workbook.employees || []).slice();
    if (sortEmployeesMode === 'az') {
      list.sort((a, b) => String(a.name || '').localeCompare(String(b.name || ''), 'pt-BR', { sensitivity: 'base' }));
    } else if (sortEmployeesMode === 'za') {
      list.sort((a, b) => String(b.name || '').localeCompare(String(a.name || ''), 'pt-BR', { sensitivity: 'base' }));
    }
    return list;
  }

  function renderEmployeeFilter() {
    const sel = $('filter-employee');
    const prev = filterEmployeeId;
    const ordered = getOrderedEmployees();
    sel.innerHTML = `<option value="all">Todos (${ordered.length})</option>`;
    ordered.forEach((emp) => {
      const opt = document.createElement('option');
      opt.value = emp.id;
      opt.textContent = emp.name;
      sel.appendChild(opt);
    });
    if (prev !== 'all' && ordered.some((e) => e.id === prev)) {
      sel.value = prev;
    } else {
      filterEmployeeId = 'all';
      sel.value = 'all';
    }
  }

  function renderAlerts(alerts, compliance) {
    const panel = $('alerts-panel');
    const hasEmployees = Boolean(workbook.employees && workbook.employees.length > 0);
    if (!hasEmployees || !alerts) {
      panel.innerHTML = '';
      return;
    }

    const { noStaffDays, emptyWorkdayCells } = alerts;
    const legalAlerts = (compliance && compliance.alerts) || [];
    const sc = compliance && compliance.summaryCounts ? compliance.summaryCounts : { danger: 0, warn: 0, ok: 0, incomplete: 0, noData: 0 };
    const dangerCount = sc.danger;
    const warnCount = sc.warn;

    // Atualiza indicador na barra superior
    const navDot = $('compliance-nav-pill');
    if (navDot && compliance) {
      navDot.classList.remove('hidden');
      navDot.className = `nav-status-dot status-${compliance.overallStatus}`;
    }

    if (noStaffDays.length === 0 && legalAlerts.length === 0 && emptyWorkdayCells.length === 0) {
      panel.innerHTML = `
        <div class="alert-box alert-ok">
          <div class="alert-header-toggle">
            <span>✅ <strong>Escala em conformidade!</strong> Todos os dias preenchidos e dentro das regras legais vigentes.</span>
            <button type="button" id="btn-inline-comp" class="btn btn-sm btn-outline">🛡️ Painel de Conformidade</button>
          </div>
        </div>`;
      $('btn-inline-comp').addEventListener('click', openComplianceModal);
      return;
    }

    const boxClass =
      noStaffDays.length > 0 || dangerCount > 0
        ? 'alert-danger'
        : warnCount > 0
          ? 'alert-warn'
          : 'alert-neutral';
    const pills = [];
    if (dangerCount > 0) pills.push(`<span class="alert-pill">🔴 ${dangerCount} fora da regra</span>`);
    if (warnCount > 0) pills.push(`<span class="alert-pill">🟡 ${warnCount} atenção</span>`);
    if (emptyWorkdayCells.length > 0) pills.push(`<span class="alert-pill">📝 ${emptyWorkdayCells.length} célula(s) útil(eis) vazia(s)</span>`);

    let detailsHtml = '';
    if (alertsExpanded) {
      const items = [];
      legalAlerts.slice(0, 40).forEach((a) => {
        const icon = a.severity === 'danger' ? '🔴' : '🟡';
        items.push(`<li>${icon} <strong>${escapeHtml(a.rule)}:</strong> ${escapeHtml(a.message)}</li>`);
      });
      if (legalAlerts.length > 40) {
        items.push(`<li><em>... e mais ${legalAlerts.length - 40} aviso(s). Veja todos no Painel de Conformidade.</em></li>`);
      }
      if (emptyWorkdayCells.length > 0) {
        const byEmp = {};
        emptyWorkdayCells.forEach((c) => {
          byEmp[c.empName] = (byEmp[c.empName] || 0) + 1;
        });
        const summary = Object.keys(byEmp)
          .map((n) => `${n} (${byEmp[n]})`)
          .join(', ');
        items.push(`<li><strong>Dias úteis vazios por funcionário:</strong> ${escapeHtml(summary)} — clique na célula ou use 📋 Preencher a semana.</li>`);
      }
      detailsHtml = `<ul class="alert-details-list">${items.join('')}</ul>`;
    }

    panel.innerHTML = `
      <div class="alert-box ${boxClass}">
        <div class="alert-header-toggle">
          <div class="alert-pills">
            <strong>Conformidade e avisos:</strong>
            ${pills.join('')}
          </div>
          <div class="header-actions">
            <button type="button" id="btn-inline-comp" class="btn btn-sm btn-outline">🛡️ Painel de Conformidade</button>
            <button type="button" id="btn-toggle-alerts" class="btn btn-sm btn-outline">
              ${alertsExpanded ? 'Ocultar detalhes' : 'Ver detalhes'}
            </button>
          </div>
        </div>
        ${detailsHtml}
      </div>`;

    $('btn-toggle-alerts').addEventListener('click', () => {
      alertsExpanded = !alertsExpanded;
      renderAlerts(alerts, compliance);
    });
    $('btn-inline-comp').addEventListener('click', openComplianceModal);
  }

  function renderActiveSheet() {
    const month = getActiveMonth();
    const container = $('weeks-container');
    if (!month) {
      $('sheet-title').textContent = 'ESCALA DE TRABALHO 5x2';
      container.innerHTML = '<p>Nenhum mês criado.</p>';
      return;
    }

    // Marca automaticamente FERIADO em células vazias dos feriados do mês (nunca apaga turnos manuais)
    const autoMarked = Holidays.applyHolidaysToMonth(workbook, month);
    if (autoMarked > 0) persist();

    const monthName = Const.MONTHS[month.monthIndex].toUpperCase();
    $('sheet-title').textContent = `ESCALA DE TRABALHO 5x2 — ${monthName}/${month.year}`;

    const activeCity = Holidays.getActiveCity(workbook);
    const shiftMap = Scheduler.buildShiftMap(workbook.shiftModels);
    const holidaySet = Scheduler.buildHolidaySet(workbook.holidays, activeCity);
    const weeks = Scheduler.buildMonthWeeks(month.year, month.monthIndex, month.startDay);
    const globalCells = Scheduler.buildGlobalCellLookup(workbook, month);
    const alerts = Scheduler.analyzeMonthAlerts(month, workbook.employees, workbook.shiftModels, workbook.holidays, workbook);
    const compliance = Legal.validateMonthCompliance(month, workbook);
    lastCompliance = compliance;
    const noStaffSet = new Set(alerts.noStaffDays.map((d) => d.dateStr));

    renderAlerts(alerts, compliance);

    const prevMonth = getPreviousMonth(month);
    let prevMonthLastWeek = null;
    if (prevMonth) {
      const pmWeeks = Scheduler.buildMonthWeeks(prevMonth.year, prevMonth.monthIndex, prevMonth.startDay);
      prevMonthLastWeek = pmWeeks[pmWeeks.length - 1] || null;
    }

    container.innerHTML = '';

    if (!workbook.employees || workbook.employees.length === 0) {
      $('alerts-panel').innerHTML = '';
      container.innerHTML = `
        <div class="empty-state-card" style="padding:28px 20px;text-align:center;background:var(--surface-muted,#f8fafc);border:1px dashed var(--border,#cbd5e1);border-radius:12px;">
          <h3 style="margin:0 0 8px;">Nenhum funcionário cadastrado ainda</h3>
          <p class="field-hint" style="margin:0 0 16px;">
            Importe sua planilha <strong>.xlsx</strong> para carregar equipe, turnos e escalas automaticamente, ou cadastre sua equipe aqui.
          </p>
          <div style="display:flex;gap:10px;justify-content:center;flex-wrap:wrap;">
            <button type="button" id="btn-empty-import-xlsx" class="btn btn-primary">📥 Importar planilha (.xlsx)</button>
            <button type="button" id="btn-empty-open-employees" class="btn btn-outline">👥 Cadastrar equipe</button>
          </div>
        </div>`;
      const impBtn = $('btn-empty-import-xlsx');
      const empBtn = $('btn-empty-open-employees');
      if (impBtn) impBtn.addEventListener('click', () => $('input-import-xlsx').click());
      if (empBtn) empBtn.addEventListener('click', () => {
        renderEmployeesModal();
        $('modal-employees').classList.remove('hidden');
      });
      return;
    }

    weeks.forEach((wk, weekIdx) => {
      const block = document.createElement('div');
      block.className = 'week-block';

      const canFillFromPrev = weekIdx > 0 || prevMonthLastWeek != null;
      const activeDates = wk.slots.filter(Boolean);
      const rangeLabel = activeDates.length > 0
        ? `${activeDates[0].shortLabel} a ${activeDates[activeDates.length - 1].shortLabel}`
        : '';

      const bar = document.createElement('div');
      bar.className = 'week-block-bar';
      bar.innerHTML = `
        <div class="week-block-title">${escapeHtml(wk.weekLabel)} <span style="font-weight:500;color:var(--text-muted)">(${escapeHtml(rangeLabel)})</span></div>
        <div class="week-block-actions">
          ${
            canFillFromPrev
              ? `<button type="button" class="btn btn-sm btn-primary-soft btn-fill-week" data-week-idx="${weekIdx}" title="Repetir o padrão da semana anterior para todos os funcionários desta semana">
                   📋 Preencher a semana
                 </button>`
              : '<span class="shortcut-hint">Primeira semana do período</span>'
          }
        </div>
      `;

      const fillWeekBtn = bar.querySelector('.btn-fill-week');
      if (fillWeekBtn) {
        fillWeekBtn.addEventListener('click', () => {
          pushUndo();
          const count = Scheduler.fillWeekFromPrevious({
            workbook,
            month,
            weekIdx,
            prevMonthLastWeek,
            prevMonthCells: prevMonth ? prevMonth.cells : null,
            employees: workbook.employees,
            holidays: workbook.holidays,
            targetEmpId: null
          });
          persist();
          renderAll();
          showToast(`${wk.weekLabel} preenchida a partir da semana anterior (${count} células)!`, 'success');
        });
      }

      block.appendChild(bar);

      const scrollWrap = document.createElement('div');
      scrollWrap.className = 'table-scroll';
      const table = document.createElement('table');
      table.className = 'escala-table';

      // Cabeçalho da planilha
      const thead = document.createElement('thead');
      const colRow = document.createElement('tr');
      colRow.className = 'row-cols';
      colRow.innerHTML = `
        <th class="col-emp">Funcionário</th>
        <th class="col-week">Semana</th>
        ${Const.WEEK_COLUMNS.map((c) => `<th class="col-day">${escapeHtml(c.label)}</th>`).join('')}
        <th class="col-total">Total informado</th>
      `;
      thead.appendChild(colRow);

      // Linha de datas
      const dateRow = document.createElement('tr');
      dateRow.className = 'row-dates';
      let dateCellsHtml = '<th></th><th></th>';
      wk.slots.forEach((slot) => {
        if (!slot) {
          dateCellsHtml += '<th></th>';
        } else {
          const isHol = holidaySet.has(slot.dateStr);
          const isNoStaff = noStaffSet.has(slot.dateStr);
          const cls = `${isHol ? 'date-head-holiday' : ''} ${isNoStaff ? 'date-head-empty-alert' : ''} ${slot.isOtherMonth ? 'date-head-other-month' : ''}`.trim();
          const holInfo = isHol ? Holidays.getHolidayForDate(slot.dateStr, workbook.holidays, activeCity) : null;
          const titleAttr = isNoStaff
            ? 'Dia sem nenhum funcionário escalado!'
            : holInfo
              ? `${holInfo.name} (${holInfo.scope})`
              : slot.isOtherMonth
                ? 'Dia da semana compartilhado com o mês vizinho'
                : '';
          const holSubHtml = holInfo
            ? `<span class="date-holiday-name">${escapeHtml(holInfo.name)} (${escapeHtml(holInfo.scope)})</span>`
            : '';
          dateCellsHtml += `<th class="${cls}" title="${escapeHtml(titleAttr)}">${escapeHtml(slot.shortLabel)}${isHol ? ' 🎉' : ''}${isNoStaff ? ' ⚠️' : ''}${holSubHtml}</th>`;
        }
      });
      dateCellsHtml += '<th></th>';
      dateRow.innerHTML = dateCellsHtml;
      thead.appendChild(dateRow);
      table.appendChild(thead);

      // Linhas de funcionários
      const tbody = document.createElement('tbody');
      getOrderedEmployees().forEach((emp, empIdx) => {
        const tr = document.createElement('tr');
        if (filterEmployeeId !== 'all' && filterEmployeeId !== emp.id) {
          tr.classList.add('is-dimmed');
        }

        // Coluna Funcionário + botão rápido para repetir semana só desse funcionário
        const tdEmp = document.createElement('td');
        tdEmp.className = 'cell-emp';
        tdEmp.innerHTML = `
          <div class="cell-emp-wrap">
            <span>${escapeHtml(emp.name)}</span>
            ${
              canFillFromPrev
                ? `<button type="button" class="btn-row-fill no-print" title="Preencher esta semana para ${escapeHtml(emp.name)} repetindo a semana anterior">📋</button>`
                : ''
            }
          </div>`;
        const rowFillBtn = tdEmp.querySelector('.btn-row-fill');
        if (rowFillBtn) {
          rowFillBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            pushUndo();
            Scheduler.fillWeekFromPrevious({
              workbook,
              month,
              weekIdx,
              prevMonthLastWeek,
              prevMonthCells: prevMonth ? prevMonth.cells : null,
              employees: workbook.employees,
              holidays: workbook.holidays,
              targetEmpId: emp.id
            });
            persist();
            renderAll();
            showToast(`${wk.weekLabel} de ${emp.name} preenchida!`, 'success');
          });
        }
        tr.appendChild(tdEmp);

        // Coluna Semana
        const tdWeek = document.createElement('td');
        tdWeek.className = 'cell-week';
        tdWeek.textContent = wk.weekLabel;
        tr.appendChild(tdWeek);

        // 7 colunas de dias (Segunda .. Domingo)
        wk.slots.forEach((slot, colIdx) => {
          const td = document.createElement('td');
          td.className = 'day-cell';

          if (!slot) {
            td.classList.add('is-disabled');
            tr.appendChild(td);
            return;
          }

          const isLockedOtherMonth = Boolean(slot.isOtherMonth);
          if (isLockedOtherMonth) {
            td.classList.add('is-locked-other-month');
          } else {
            td.classList.add('is-interactive');
          }
          td.dataset.weekIdx = String(weekIdx);
          td.dataset.empIdx = String(empIdx);
          td.dataset.colIdx = String(colIdx);
          td.dataset.empId = emp.id;
          td.dataset.dateStr = slot.dateStr;

          const cellData = globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
          const isSelected =
            !isLockedOtherMonth &&
            selectedCell &&
            selectedCell.dateStr === slot.dateStr &&
            selectedCell.empId === emp.id;

          if (isSelected) td.classList.add('is-selected');

          // Alertas específicos desta célula (legais + operacionais)
          const legalCellMsgs = (compliance.cellAlerts[`${slot.dateStr}|${emp.id}`] || []).map((x) => x.message);
          const opCellMsgs = alerts.cellAlertMap[`${slot.dateStr}|${emp.id}`] || [];
          const cellAlerts = [...new Set([...legalCellMsgs, ...opCellMsgs])];
          if (cellAlerts.length > 0) {
            td.classList.add('has-rule-alert');
            td.title = cellAlerts.join(' | ');
          }

          const ownerMonthLabel = `${Const.MONTHS[slot.monthIndex]}/${slot.year}`;
          if (isLockedOtherMonth) {
            td.title = `Somente leitura aqui: edite este dia na aba ${ownerMonthLabel}` + (cellAlerts.length > 0 ? ` | ${cellAlerts.join(' | ')}` : '');
          }

          const lockMark = isLockedOtherMonth ? '<span class="cell-lock-badge no-print" aria-hidden="true">🔒</span>' : '';

          if (!cellData || cellData.type === 'empty') {
            if (!isLockedOtherMonth && slot.dow !== 0 && !holidaySet.has(slot.dateStr)) {
              td.classList.add('is-empty-workday');
            }
            td.innerHTML = `${lockMark}<span class="cell-empty-dot">·</span>`;
          } else if (cellData.type === 'folga') {
            td.classList.add('cell-folga');
            td.innerHTML = `${lockMark}<span>FOLGA</span>`;
          } else if (cellData.type === 'feriado') {
            td.classList.add('cell-feriado');
            td.innerHTML = `${lockMark}<span>FERIADO</span>`;
          } else if (cellData.type === 'shift') {
            const times = Scheduler.resolveShiftTimes(cellData, shiftMap);
            if (times) {
              td.style.backgroundColor = times.bgColor || '#DBEAFE';
              td.style.color = times.textColor || '#1E40AF';
              const warnMark = cellAlerts.length > 0 ? '<span class="cell-warn-badge" title="Regra violada">!</span>' : '';
              const rsrTag = cellData.workedOnRsr ? '<span class="cell-rsr-work-tag">RSR (2x)</span>' : '';
              td.innerHTML = `
                ${lockMark}
                ${warnMark}
                <div class="cell-shift-lines">
                  <span>${escapeHtml(times.p1Start)}–${escapeHtml(times.p1End)}</span>
                  ${times.p2Start && times.p2End ? `<span>${escapeHtml(times.p2Start)}–${escapeHtml(times.p2End)}</span>` : ''}
                  ${rsrTag}
                </div>`;
            }
          }

          if (isLockedOtherMonth) {
            td.addEventListener('click', (ev) => {
              ev.stopPropagation();
              closePopover();
              selectedCell = null;
              renderActiveSheet();
              showToast(`Dia ${slot.shortLabel} pertence a ${ownerMonthLabel}. Edite na aba desse mês.`, 'warning');
            });
          } else {
            // Alça azul de arrastar para repetir (estilo Excel) na célula selecionada
            if (isSelected) {
              const handle = document.createElement('div');
              handle.className = 'fill-handle';
              handle.title = 'Arraste para repetir este valor para os lados ou para baixo';
              handle.addEventListener('mousedown', (ev) => {
                ev.stopPropagation();
                ev.preventDefault();
                startFillDrag(weekIdx, empIdx, colIdx, cellData || { type: 'empty' });
              });
              td.appendChild(handle);
            }

            // Clique na célula: seleciona e abre seletor rápido
            td.addEventListener('click', (ev) => {
              ev.stopPropagation();
              selectedCell = { weekIdx, empId: emp.id, dateStr: slot.dateStr, colIdx };
              renderActiveSheet();
              const freshTd = container.querySelector(
                `td.day-cell[data-date-str="${slot.dateStr}"][data-emp-id="${emp.id}"]`
              );
              openPopover(freshTd || td, emp, slot);
            });

            // Arrastar alça sobre esta célula
            td.addEventListener('mouseenter', () => {
              if (!fillDragState || fillDragState.weekIdx !== weekIdx) return;
              fillDragState.endEmpIdx = empIdx;
              fillDragState.endColIdx = colIdx;
              updateFillPreview();
            });
          }

          tr.appendChild(td);
        });

        // Coluna Total informado vs Carga real calculada
        const tdTotal = document.createElement('td');
        tdTotal.className = 'cell-total';
        const overrideKey = `${wk.weekNumber}|${emp.id}`;
        const informedVal =
          month.weekInformedHours && month.weekInformedHours[overrideKey] != null
            ? month.weekInformedHours[overrideKey]
            : emp.informedHours != null
              ? emp.informedHours
              : 42;

        const realMinutes = Scheduler.calculateWeekRealMinutes(wk, emp.id, globalCells, shiftMap);
        const realHoursNum = realMinutes / 60;
        const realStr = Scheduler.formatMinutesAsHours(realMinutes);
        const hasDiff = realMinutes > 0 && Math.abs(realHoursNum - Number(informedVal)) > 0.01;
        const diffNum = realHoursNum - Number(informedVal);
        const diffLabel =
          diffNum > 0 ? `+${Number(diffNum.toFixed(1))}h` : `${Number(diffNum.toFixed(1))}h`;

        const matrixRow = compliance.weeklyMatrix[`${wk.weekNumber}|${emp.id}`];
        const hasOvertime = matrixRow && matrixRow.extraMinutes > 0 && emp.regime !== '12x36' && emp.regime !== 'revezamento_6h';

        tdTotal.innerHTML = `
          <div class="total-wrap">
            <div class="total-informed-row">
              <input type="number" class="input-hours" min="0" max="100" step="0.5" value="${escapeHtml(informedVal)}" aria-label="Total informado de ${escapeHtml(emp.name)} na ${escapeHtml(wk.weekLabel)}" />
              <span>h</span>
            </div>
            <span class="real-hours-pill ${hasDiff ? 'is-diff' : 'is-match'}" title="${hasDiff ? 'Diferença entre a carga real somada nos turnos e o total informado' : 'Carga real igual ao total informado'}">
              Real: ${escapeHtml(realStr)}${hasDiff ? ` (${escapeHtml(diffLabel)})` : ''}
            </span>
            ${hasOvertime ? `<span class="overtime-badge" title="Passou do limite vigente (${matrixRow.effectiveLimitHours}h)">Hora extra estimada</span>` : ''}
          </div>`;

        const hoursInput = tdTotal.querySelector('.input-hours');
        hoursInput.addEventListener('change', (e) => {
          const val = Math.max(0, parseFloat(e.target.value) || 0);
          pushUndo();
          if (!month.weekInformedHours) month.weekInformedHours = {};
          month.weekInformedHours[overrideKey] = val;
          persist();
          renderActiveSheet();
        });

        tr.appendChild(tdTotal);
        tbody.appendChild(tr);
      });

      table.appendChild(tbody);
      scrollWrap.appendChild(table);
      block.appendChild(scrollWrap);
      container.appendChild(block);
    });
  }

  // =========================================================
  // Alça de Arrastar para Repetir (Fill Handle)
  // =========================================================
  function startFillDrag(weekIdx, empIdx, colIdx, sourceValue) {
    closePopover();
    fillDragState = {
      weekIdx,
      startEmpIdx: empIdx,
      startColIdx: colIdx,
      endEmpIdx: empIdx,
      endColIdx: colIdx,
      sourceValue: JSON.parse(JSON.stringify(sourceValue || { type: 'empty' }))
    };
    updateFillPreview();
  }

  function updateFillPreview() {
    document.querySelectorAll('td.day-cell.is-fill-preview').forEach((el) => el.classList.remove('is-fill-preview'));
    if (!fillDragState) return;
    const minE = Math.min(fillDragState.startEmpIdx, fillDragState.endEmpIdx);
    const maxE = Math.max(fillDragState.startEmpIdx, fillDragState.endEmpIdx);
    const minC = Math.min(fillDragState.startColIdx, fillDragState.endColIdx);
    const maxC = Math.max(fillDragState.startColIdx, fillDragState.endColIdx);

    document.querySelectorAll(`td.day-cell.is-interactive[data-week-idx="${fillDragState.weekIdx}"]`).forEach((td) => {
      const eIdx = Number(td.dataset.empIdx);
      const cIdx = Number(td.dataset.colIdx);
      if (eIdx >= minE && eIdx <= maxE && cIdx >= minC && cIdx <= maxC) {
        td.classList.add('is-fill-preview');
      }
    });
  }

  function finishFillDrag() {
    if (!fillDragState) return;
    const previews = [...document.querySelectorAll('td.day-cell.is-fill-preview')];
    if (previews.length > 1) {
      const month = getActiveMonth();
      pushUndo();
      previews.forEach((td) => {
        const dStr = td.dataset.dateStr;
        const eId = td.dataset.empId;
        if (fillDragState.sourceValue.type === 'empty') {
          Scheduler.setSharedCell(workbook, month, dStr, eId, { type: 'empty' });
        } else {
          Scheduler.setSharedCell(workbook, month, dStr, eId, JSON.parse(JSON.stringify(fillDragState.sourceValue)));
        }
      });
      persist();
      renderAll();
      showToast(`Valor repetido em ${previews.length} células!`, 'success');
    } else {
      document.querySelectorAll('td.day-cell.is-fill-preview').forEach((el) => el.classList.remove('is-fill-preview'));
    }
    fillDragState = null;
  }

  // =========================================================
  // Popover de Edição Rápida da Célula
  // =========================================================
  function openPopover(td, emp, slot) {
    const pop = $('cell-popover');
    $('popover-emp-name').textContent = emp.name;
    $('popover-date-label').textContent = `${weekdayName(slot.dow)} • ${slot.shortLabel}`;

    const opts = $('popover-options');
    opts.innerHTML = '';

    // Opções de Modelos de Turno
    workbook.shiftModels.forEach((s) => {
      const mins = Scheduler.calculateCellMinutes({ type: 'shift', shiftId: s.id }, { [s.id]: s });
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'popover-opt-btn';
      btn.style.backgroundColor = s.bgColor;
      btn.style.color = s.textColor;
      btn.innerHTML = `
        <div class="popover-opt-left">
          <strong>${escapeHtml(s.name)}</strong>
          <small style="color:inherit;opacity:0.9">${escapeHtml(s.p1Start)}–${escapeHtml(s.p1End)} e ${escapeHtml(s.p2Start)}–${escapeHtml(s.p2End)}</small>
        </div>
        <span style="font-weight:800;font-size:0.8rem">${Scheduler.formatMinutesAsHours(mins)}</span>
      `;
      btn.addEventListener('click', () => applyCellChoice(slot.dateStr, emp.id, { type: 'shift', shiftId: s.id }));
      opts.appendChild(btn);
    });

    // Opção FOLGA
    const folgaBtn = document.createElement('button');
    folgaBtn.type = 'button';
    folgaBtn.className = 'popover-opt-btn';
    folgaBtn.style.backgroundColor = 'var(--folga-bg)';
    folgaBtn.style.color = 'var(--folga-text)';
    folgaBtn.innerHTML = '<div class="popover-opt-left"><strong>FOLGA</strong><small>Descanso semanal</small></div>';
    folgaBtn.addEventListener('click', () => applyCellChoice(slot.dateStr, emp.id, { type: 'folga' }));
    opts.appendChild(folgaBtn);

    // Opção FERIADO (apenas este funcionário ou toda a equipe nesse dia)
    const feriadoBtn = document.createElement('button');
    feriadoBtn.type = 'button';
    feriadoBtn.className = 'popover-opt-btn';
    feriadoBtn.style.backgroundColor = 'var(--feriado-bg)';
    feriadoBtn.style.color = 'var(--feriado-text)';
    feriadoBtn.innerHTML = '<div class="popover-opt-left"><strong>FERIADO (para toda a equipe)</strong><small>Marca FERIADO em todos os funcionários neste dia</small></div>';
    feriadoBtn.addEventListener('click', () => applyHolidayToAllOnDate(slot.dateStr));
    opts.appendChild(feriadoBtn);

    // Botão Colar habilitado apenas se houver algo copiado
    $('btn-cell-paste').disabled = !clipboardCell;

    // Posiciona perto da célula no desktop
    pop.classList.remove('hidden');
    if (window.innerWidth > 760 && td) {
      const rect = td.getBoundingClientRect();
      const popW = 295;
      const popH = pop.offsetHeight || 300;
      let left = rect.left;
      if (left + popW > window.innerWidth - 12) left = window.innerWidth - popW - 12;
      let top = rect.bottom + 6;
      if (top + popH > window.innerHeight - 12) top = Math.max(12, rect.top - popH - 6);
      pop.style.left = `${left}px`;
      pop.style.top = `${top}px`;
    }
  }

  function closePopover() {
    $('cell-popover').classList.add('hidden');
  }

  function applyCellChoice(dateStr, empId, value) {
    const month = getActiveMonth();
    if (!month) return;
    if (String(dateStr).slice(0, 7) !== month.key) {
      showToast('Este dia pertence a outro mês e está bloqueado para edição aqui.', 'warning');
      return;
    }
    pushUndo();
    Scheduler.setSharedCell(workbook, month, dateStr, empId, value);
    closePopover();
    persist();
    renderAll();
  }

  function applyHolidayToAllOnDate(dateStr) {
    const month = getActiveMonth();
    if (!month) return;
    pushUndo();
    workbook.employees.forEach((emp) => {
      Scheduler.setSharedCell(workbook, month, dateStr, emp.id, { type: 'feriado' });
    });
    if (!workbook.holidays.some((h) => h.dateStr === dateStr)) {
      workbook.holidays.push({ dateStr, name: 'Feriado', scope: 'Nacional' });
      workbook.holidays.sort((a, b) => a.dateStr.localeCompare(b.dateStr));
    }
    closePopover();
    persist();
    renderAll();
    showToast(`Feriado marcado para toda a equipe em ${Scheduler.formatShortDate(dateStr)}!`, 'success');
  }


  // =========================================================
  // Modal: Modelos de Turno (CRUD)
  // =========================================================
  function renderShiftColorRow() {
    const row = $('shift-color-row');
    row.innerHTML = '';
    Const.SHIFT_COLOR_PALETTE.forEach((item, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `color-dot-btn ${selectedShiftColorIdx === idx ? 'is-selected' : ''}`;
      btn.style.backgroundColor = item.bg;
      btn.title = item.label;
      btn.addEventListener('click', () => {
        selectedShiftColorIdx = idx;
        renderShiftColorRow();
      });
      row.appendChild(btn);
    });
  }

  function resetShiftForm() {
    $('shift-edit-id').value = '';
    $('shift-name').value = '';
    $('shift-p1-start').value = '08:00';
    $('shift-p1-end').value = '12:00';
    $('shift-p2-start').value = '13:30';
    $('shift-p2-end').value = '17:30';
    $('btn-save-shift').textContent = '+ Adicionar turno';
    $('btn-cancel-shift').classList.add('hidden');
    selectedShiftColorIdx = workbook.shiftModels.length % Const.SHIFT_COLOR_PALETTE.length;
    renderShiftColorRow();
  }

  function renderShiftsModal() {
    renderShiftColorRow();
    const list = $('shifts-modal-list');
    list.innerHTML = '';

    workbook.shiftModels.forEach((s) => {
      const mins = Scheduler.calculateCellMinutes({ type: 'shift', shiftId: s.id }, { [s.id]: s });
      const item = document.createElement('div');
      item.className = 'crud-item';
      item.innerHTML = `
        <div style="display:flex;align-items:center;gap:10px;">
          <span class="legend-chip" style="background:${escapeHtml(s.bgColor)};color:${escapeHtml(s.textColor)}">${escapeHtml(s.name)}</span>
          <span style="font-size:0.85rem;color:var(--text-muted)">${escapeHtml(s.p1Start)}–${escapeHtml(s.p1End)} e ${escapeHtml(s.p2Start)}–${escapeHtml(s.p2End)} (${Scheduler.formatMinutesAsHours(mins)}/dia)</span>
        </div>
        <div class="crud-item-actions">
          <button type="button" class="btn btn-sm btn-outline btn-edit-s">✏️</button>
          <button type="button" class="btn btn-sm btn-ghost text-danger btn-del-s">🗑️</button>
        </div>
      `;

      item.querySelector('.btn-edit-s').addEventListener('click', () => {
        $('shift-edit-id').value = s.id;
        $('shift-name').value = s.name;
        $('shift-p1-start').value = s.p1Start;
        $('shift-p1-end').value = s.p1End;
        $('shift-p2-start').value = s.p2Start;
        $('shift-p2-end').value = s.p2End;
        const foundIdx = Const.SHIFT_COLOR_PALETTE.findIndex((p) => p.bg.toLowerCase() === (s.bgColor || '').toLowerCase());
        selectedShiftColorIdx = foundIdx >= 0 ? foundIdx : 0;
        renderShiftColorRow();
        $('btn-save-shift').textContent = '💾 Salvar turno';
        $('btn-cancel-shift').classList.remove('hidden');
      });

      item.querySelector('.btn-del-s').addEventListener('click', () => {
        if (workbook.shiftModels.length <= 1) {
          showToast('Mantenha pelo menos 1 modelo de turno cadastrado.', 'warning');
          return;
        }
        workbook.shiftModels = workbook.shiftModels.filter((x) => x.id !== s.id);
        persist();
        renderShiftsModal();
        renderAll();
        showToast(`Turno "${s.name}" excluído.`, 'warning');
      });

      list.appendChild(item);
    });
  }

  // =========================================================
  // Modal: Equipe (CRUD)
  // =========================================================
  function resetEmpForm() {
    $('emp-edit-id').value = '';
    $('emp-name').value = '';
    $('emp-off-day').value = '';
    $('emp-regime').value = 'normal_5x2';
    $('emp-informed-hours').value = '42';
    $('emp-biweekly-sunday').checked = false;
    $('btn-save-emp').textContent = '+ Adicionar funcionário';
    $('btn-cancel-emp').classList.add('hidden');
    const sel = $('emp-default-shift');
    sel.innerHTML =
      '<option value="">— Não definido —</option>' +
      workbook.shiftModels
        .map((s) => `<option value="${escapeHtml(s.id)}">${escapeHtml(s.name)}</option>`)
        .join('');
    sel.value = '';
  }

  function regimeLabel(regime) {
    if (regime === '12x36') return '12x36';
    if (regime === 'revezamento_6h') return 'Revezamento 6h';
    return 'Normal 5x2';
  }

  function renderEmployeesModal() {
    resetEmpForm();
    const list = $('employees-modal-list');
    list.innerHTML = '';

    if (workbook.employees.length === 0) {
      list.innerHTML = '<p class="field-hint">Nenhum funcionário cadastrado. Adicione acima ou importe uma planilha .xlsx.</p>';
      return;
    }

    getOrderedEmployees().forEach((emp) => {
      const shift = emp.defaultShiftId ? workbook.shiftModels.find((s) => s.id === emp.defaultShiftId) : null;
      const shiftLabel = shift ? shift.name : 'Não definido';
      const offLabel =
        emp.weeklyOffDow != null && emp.weeklyOffDow !== ''
          ? weekdayName(Number(emp.weeklyOffDow))
          : 'Não definida';
      const contractH = emp.contractHours != null ? emp.contractHours : (emp.informedHours != null ? emp.informedHours : 42);
      const item = document.createElement('div');
      item.className = 'crud-item';
      item.innerHTML = `
        <div>
          <strong>${escapeHtml(emp.name)}</strong>
          <span class="legend-chip" style="margin-left:6px;padding:1px 7px;font-size:0.72rem;background:var(--surface-muted)">${escapeHtml(regimeLabel(emp.regime))}</span>
          ${emp.biweeklySunday ? '<span class="legend-chip" style="margin-left:4px;padding:1px 7px;font-size:0.72rem;background:#eff6ff;color:#1d4ed8">Dom. 15/15d</span>' : ''}
          <div style="font-size:0.8rem;color:var(--text-soft)">
            Turno: ${escapeHtml(shiftLabel)} • Folgas: Domingo (fixo) + ${escapeHtml(offLabel)} • Contrato: ${escapeHtml(contractH)} h
          </div>
        </div>
        <div class="crud-item-actions">
          <button type="button" class="btn btn-sm btn-outline btn-edit-e">✏️</button>
          <button type="button" class="btn btn-sm btn-ghost text-danger btn-del-e">🗑️</button>
        </div>
      `;

      item.querySelector('.btn-edit-e').addEventListener('click', () => {
        $('emp-edit-id').value = emp.id;
        $('emp-name').value = emp.name;
        $('emp-default-shift').value = emp.defaultShiftId || '';
        $('emp-off-day').value = emp.weeklyOffDow != null && emp.weeklyOffDow !== '' ? String(emp.weeklyOffDow) : '';
        $('emp-regime').value = emp.regime || 'normal_5x2';
        $('emp-informed-hours').value = String(contractH);
        $('emp-biweekly-sunday').checked = Boolean(emp.biweeklySunday);
        $('btn-save-emp').textContent = '💾 Salvar funcionário';
        $('btn-cancel-emp').classList.remove('hidden');
      });

      item.querySelector('.btn-del-e').addEventListener('click', () => {
        workbook.employees = workbook.employees.filter((e) => e.id !== emp.id);
        persist();
        renderEmployeesModal();
        renderAll();
        showToast(`${emp.name} removido(a).`, 'warning');
      });

      list.appendChild(item);
    });
  }

  // =========================================================
  // Modal: Feriados (CRUD + Cidades + CSV/JSON + Feriados API)
  // =========================================================
  function resetHolidayForm() {
    $('hol-edit-id').value = '';
    $('hol-date').value = '';
    $('hol-name').value = '';
    $('hol-scope').value = 'Nacional';
    $('hol-legal-basis').value = '';
    $('btn-save-hol').textContent = '+ Cadastrar e marcar na escala';
    $('btn-cancel-hol').classList.add('hidden');
  }

  function renderHolidaysModal() {
    const cities = workbook.cities || Holidays.createDefaultCities();
    const activeCity = Holidays.getActiveCity(workbook);

    const citySel = $('hol-city-select');
    citySel.innerHTML = cities
      .map((c) => {
        const ibgeSuffix = c.ibge ? ` (IBGE ${escapeHtml(c.ibge)})` : '';
        return `<option value="${escapeHtml(c.id)}" ${c.id === activeCity.id ? 'selected' : ''}>${escapeHtml(c.name)} - ${escapeHtml(c.uf)}${ibgeSuffix}</option>`;
      })
      .join('');

    $('hol-source-banner').textContent =
      `Fonte: ${workbook.holidaysSource || Holidays.DEFAULT_REFERENCE_SOURCE} • Última atualização: ${workbook.holidaysLastUpdate || Holidays.DEFAULT_LAST_UPDATE}`;

    const apiKeyInput = $('hol-api-key');
    if (apiKeyInput && !apiKeyInput.value) {
      apiKeyInput.value = Storage.getSavedApiKey();
    }

    const yearFilter = $('hol-year-filter').value;
    const scopeFilter = $('hol-scope-filter').value;
    const listItems = Holidays.getCityHolidays(workbook, activeCity.id, yearFilter, scopeFilter);

    const list = $('holidays-modal-list');
    list.innerHTML = '';
    if (listItems.length === 0) {
      list.innerHTML = '<p class="field-hint">Nenhum feriado encontrado para esse filtro.</p>';
      return;
    }

    listItems.forEach((h) => {
      const p = Scheduler.parseDateStr(h.dateStr);
      const dow = p.getDay();
      const isWeekend = dow === 0 || dow === 6;
      const scopeCls = `hol-badge-${(h.scope || 'Nacional').toLowerCase()}`;
      const dowLabel = weekdayName(dow);
      const noteText = h.note || (h.scope === 'Municipal' ? 'Feriado municipal: confirme na prefeitura' : '');

      const item = document.createElement('div');
      item.className = 'crud-item';
      item.innerHTML = `
        <div>
          <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
            <strong>${escapeHtml(Scheduler.formatBrDate(h.dateStr))} (${escapeHtml(dowLabel)}) — ${escapeHtml(h.name)}</strong>
            <span class="hol-badge ${scopeCls}">${escapeHtml(h.scope || 'Nacional')}</span>
            ${isWeekend ? '<span class="hol-weekend-badge">cai no fim de semana</span>' : ''}
            ${noteText ? `<span class="hol-note-badge">${escapeHtml(noteText)}</span>` : ''}
          </div>
          ${h.legalBasis ? `<div style="font-size:0.78rem;color:var(--text-soft);margin-top:2px;">Base legal: ${escapeHtml(h.legalBasis)}</div>` : ''}
        </div>
        <div class="crud-item-actions">
          <button type="button" class="btn btn-sm btn-outline btn-edit-h" title="Editar feriado">✏️</button>
          <button type="button" class="btn btn-sm btn-ghost text-danger btn-del-h" title="Excluir feriado">🗑️</button>
        </div>
      `;

      item.querySelector('.btn-edit-h').addEventListener('click', () => {
        $('hol-edit-id').value = h.id || h.dateStr;
        $('hol-date').value = h.dateStr;
        $('hol-name').value = h.name;
        $('hol-scope').value = h.scope || 'Nacional';
        $('hol-legal-basis').value = h.legalBasis || '';
        $('btn-save-hol').textContent = '💾 Salvar feriado';
        $('btn-cancel-hol').classList.remove('hidden');
      });

      item.querySelector('.btn-del-h').addEventListener('click', () => {
        workbook.holidays = workbook.holidays.filter((x) => (x.id ? x.id !== h.id : x.dateStr !== h.dateStr));
        persist();
        renderHolidaysModal();
        renderAll();
        showToast(`Feriado "${h.name}" excluído.`, 'warning');
      });
      list.appendChild(item);
    });
  }

  function renderApiDiffPreview(diff) {
    const box = $('hol-api-preview-box');
    if (!diff) {
      box.classList.add('hidden');
      box.innerHTML = '';
      return;
    }

    const addedList = diff.toAdd.map((h) => `<li>+ <strong>${escapeHtml(Scheduler.formatBrDate(h.dateStr))}</strong> — ${escapeHtml(h.name)} (${escapeHtml(h.scope)})</li>`).join('');
    const updatedList = diff.toUpdate.map((u) => `<li>~ <strong>${escapeHtml(Scheduler.formatBrDate(u.after.dateStr))}</strong> — ${escapeHtml(u.before.name)} → ${escapeHtml(u.after.name)} (${escapeHtml(u.after.scope)})</li>`).join('');

    box.classList.remove('hidden');
    box.innerHTML = `
      <div>
        <strong>Prévia da Feriados API:</strong>
        ${diff.toAdd.length} novo(s) • ${diff.toUpdate.length} alterado(s) • ${diff.unchanged.length} igual(is) • ${diff.discarded.length} descartado(s) por serem ponto facultativo ou data comemorativa.
      </div>
      ${addedList || updatedList ? `<ul class="alert-details-list">${addedList}${updatedList}</ul>` : '<p class="field-hint" style="margin-top:4px;">Nenhuma diferença em relação aos dados atuais.</p>'}
      <div class="header-actions" style="margin-top:8px;">
        <button type="button" id="btn-confirm-hol-api" class="btn btn-sm btn-primary">✅ Confirmar e aplicar</button>
        <button type="button" id="btn-cancel-hol-api" class="btn btn-sm btn-ghost">Cancelar</button>
      </div>
    `;

    $('btn-confirm-hol-api').addEventListener('click', () => {
      const city = Holidays.getActiveCity(workbook);
      diff.accepted.forEach((item) => {
        const idx = workbook.holidays.findIndex((x) => x.dateStr === item.dateStr && Holidays.holidayAppliesToCity(x, city));
        if (idx !== -1) workbook.holidays[idx] = item;
        else workbook.holidays.push(item);
      });
      workbook.holidays.sort((a, b) => a.dateStr.localeCompare(b.dateStr));
      workbook.holidaysSource = diff.sourceUrl;
      const now = new Date();
      workbook.holidaysLastUpdate = `${String(now.getDate()).padStart(2, '0')}/${String(now.getMonth() + 1).padStart(2, '0')}/${now.getFullYear()}`;
      pendingApiDiff = null;
      renderApiDiffPreview(null);
      persist();
      renderHolidaysModal();
      renderAll();
      showToast('Feriados atualizados pela API com sucesso!', 'success');
    });

    $('btn-cancel-hol-api').addEventListener('click', () => {
      pendingApiDiff = null;
      renderApiDiffPreview(null);
    });
  }

  // =========================================================
  // Modal: Regras Legais
  // =========================================================
  function openLegalModal() {
    const cfg = Legal.ensureLegalConfig(workbook.legalConfig);
    draftLegalPeriods = JSON.parse(JSON.stringify(cfg.periods));

    $('legal-sector').value = cfg.sector || 'comercio';
    $('legal-max-consecutive').value = String(cfg.maxConsecutiveDays != null ? cfg.maxConsecutiveDays : 6);
    $('legal-intra-min').value = String(cfg.minIntraIntervalMinutes != null ? cfg.minIntraIntervalMinutes : 60);
    $('legal-inter-hours').value = String(cfg.minInterIntervalHours != null ? cfg.minInterIntervalHours : 11);
    $('legal-review-date').value = cfg.lastReviewDate || '06/12/2026';
    $('legal-review-label').textContent = `Última revisão das regras: ${cfg.lastReviewDate || '06/12/2026'}`;
    $('legal-closed-sundays').checked = cfg.storeClosedSundays !== false;
    $('legal-stf-tolerance').checked = Boolean(cfg.useStfTolerance);
    $('legal-compensatory').checked = Boolean(cfg.compensatoryCollectiveAgreement);

    const sourcesList = $('legal-sources-list');
    sourcesList.innerHTML = (cfg.sources || []).map((s) => `<li>${escapeHtml(s)}</li>`).join('');

    renderLegalPeriodsTable();
    $('modal-legal-rules').classList.remove('hidden');
  }

  function renderLegalPeriodsTable() {
    const tbody = $('legal-periods-tbody');
    tbody.innerHTML = '';

    draftLegalPeriods.forEach((p, idx) => {
      const tr = document.createElement('tr');
      tr.innerHTML = `
        <td><input type="text" class="input input-sm lp-label" value="${escapeHtml(p.label || '')}" style="min-width:170px" /></td>
        <td><input type="date" class="input input-sm lp-date" value="${escapeHtml(p.effectiveFrom || '1900-01-01')}" style="min-width:130px" /></td>
        <td><input type="number" class="input input-sm lp-weekly" min="1" max="80" step="1" value="${escapeHtml(p.weeklyLimitHours)}" style="width:74px;min-width:74px" /></td>
        <td><input type="number" class="input input-sm lp-daily" min="1" max="24" step="0.5" value="${escapeHtml(p.dailyLimitHours)}" style="width:70px;min-width:70px" /></td>
        <td><input type="number" class="input input-sm lp-rsr" min="0" max="4" step="1" value="${escapeHtml(p.minRsrPerWeek)}" style="width:66px;min-width:66px" /></td>
        <td style="text-align:center"><input type="checkbox" class="lp-stf" ${p.isTransition42h ? 'checked' : ''} /></td>
        <td><input type="text" class="input input-sm lp-source" value="${escapeHtml(p.source || '')}" style="min-width:180px" /></td>
        <td><button type="button" class="btn btn-sm btn-ghost text-danger lp-del" title="Remover faixa">🗑️</button></td>
      `;

      tr.querySelector('.lp-label').addEventListener('change', (e) => { p.label = e.target.value; });
      tr.querySelector('.lp-date').addEventListener('change', (e) => { p.effectiveFrom = e.target.value; });
      tr.querySelector('.lp-weekly').addEventListener('change', (e) => { p.weeklyLimitHours = Number(e.target.value) || 40; });
      tr.querySelector('.lp-daily').addEventListener('change', (e) => { p.dailyLimitHours = Number(e.target.value) || 8; });
      tr.querySelector('.lp-rsr').addEventListener('change', (e) => { p.minRsrPerWeek = Number(e.target.value) || 1; });
      tr.querySelector('.lp-stf').addEventListener('change', (e) => { p.isTransition42h = e.target.checked; });
      tr.querySelector('.lp-source').addEventListener('change', (e) => { p.source = e.target.value; });
      tr.querySelector('.lp-del').addEventListener('click', () => {
        if (draftLegalPeriods.length <= 1) {
          showToast('Mantenha pelo menos 1 faixa de vigência.', 'warning');
          return;
        }
        draftLegalPeriods.splice(idx, 1);
        renderLegalPeriodsTable();
      });

      tbody.appendChild(tr);
    });
  }

  function saveLegalModalChanges() {
    const cfg = Legal.ensureLegalConfig(workbook.legalConfig);
    cfg.sector = $('legal-sector').value;
    cfg.maxConsecutiveDays = Math.max(1, parseInt($('legal-max-consecutive').value, 10) || 6);
    cfg.minIntraIntervalMinutes = Math.max(15, parseInt($('legal-intra-min').value, 10) || 60);
    cfg.minInterIntervalHours = Math.max(8, parseInt($('legal-inter-hours').value, 10) || 11);
    cfg.lastReviewDate = $('legal-review-date').value.trim() || '06/12/2026';
    cfg.storeClosedSundays = $('legal-closed-sundays').checked;
    cfg.useStfTolerance = $('legal-stf-tolerance').checked;
    cfg.compensatoryCollectiveAgreement = $('legal-compensatory').checked;
    cfg.periods = JSON.parse(JSON.stringify(draftLegalPeriods));

    workbook.legalConfig = cfg;
    if (cfg.storeClosedSundays) {
      Scheduler.ensureSundayOffForAll(workbook);
    }
    $('modal-legal-rules').classList.add('hidden');
    persist();
    renderAll();
    showToast('Regras legais atualizadas e escala revalidada!', 'success');
  }

  // =========================================================
  // Modal: Painel de Conformidade Legal
  // =========================================================
  function openComplianceModal() {
    if (!workbook.employees || workbook.employees.length === 0) return;
    const month = getActiveMonth();
    if (!month) return;
    const comp = Legal.validateMonthCompliance(month, workbook);
    lastCompliance = comp;

    const sc = comp.summaryCounts;

    const monthName = Const.MONTHS[month.monthIndex];
    $('compliance-modal-subtitle').textContent =
      `${monthName}/${month.year} • Última revisão das regras: ${workbook.legalConfig.lastReviewDate || '06/12/2026'}`;

    $('compliance-summary-pills').innerHTML = `
      <span class="status-badge status-badge-ok">🟢 ${sc.ok} OK</span>
      <span class="status-badge status-badge-warn">🟡 ${sc.warn} Atenção</span>
      <span class="status-badge status-badge-danger">🔴 ${sc.danger} Fora da regra</span>
      <span class="status-badge status-badge-muted">⚪ ${sc.incomplete} Incompletas</span>
      <span class="status-badge status-badge-muted">➖ ${sc.noData} Sem dados</span>
    `;
    $('comp-alerts-count').textContent = comp.alerts.length;

    const statusMeta = {
      ok: { cls: 'status-badge-ok', lbl: '🟢 OK' },
      warn: { cls: 'status-badge-warn', lbl: '🟡 Atenção' },
      danger: { cls: 'status-badge-danger', lbl: '🔴 Fora da regra' },
      incomplete: { cls: 'status-badge-muted', lbl: '⚪ Incompleta' },
      no_data: { cls: 'status-badge-muted', lbl: '➖ Sem dados' }
    };

    const mBody = $('comp-matrix-tbody');
    mBody.innerHTML = '';
    comp.weeks.forEach((wk) => {
      getOrderedEmployees().forEach((emp) => {
        const row = comp.weeklyMatrix[`${wk.weekNumber}|${emp.id}`];
        if (!row) return;
        const meta = statusMeta[row.status] || statusMeta.no_data;
        const stCls = meta.cls;
        const stLbl = meta.lbl;
        const extraHtml = row.extraMinutes > 0
          ? `<span class="overtime-badge">Hora extra: +${Scheduler.formatMinutesAsHours(row.extraMinutes)}</span>`
          : '';
        const notes = row.messages.length > 0 ? row.messages.join(' | ') : 'Conforme regra vigente';

        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td><strong>${escapeHtml(row.weekLabel)}</strong></td>
          <td>${escapeHtml(row.empName)}</td>
          <td><span class="status-badge ${stCls}">${stLbl}</span></td>
          <td><strong>${escapeHtml(row.realFormatted)}</strong> / ${escapeHtml(row.effectiveLimitHours)}h ${extraHtml}</td>
          <td>${escapeHtml(row.rsrCount)} / ${escapeHtml(row.minRsrRequired)}</td>
          <td>${row.hasSundayOff ? '✅ Folga' : `Trab. (${row.weeksWithoutSunday} sem.)`}</td>
          <td>${escapeHtml(row.maxStreak)} d</td>
          <td style="font-size:0.8rem;color:var(--text-muted)">${escapeHtml(notes)}</td>
        `;
        mBody.appendChild(tr);
      });
    });

    const aBody = $('comp-alerts-tbody');
    aBody.innerHTML = '';
    if (comp.alerts.length === 0) {
      aBody.innerHTML = '<tr><td colspan="6" style="text-align:center;color:var(--success);font-weight:700">✅ Nenhuma violação ou ponto de atenção encontrado neste mês.</td></tr>';
    } else {
      comp.alerts.forEach((a) => {
        const stCls = a.severity === 'danger' ? 'status-badge-danger' : 'status-badge-warn';
        const stLbl = a.severity === 'danger' ? '🔴 Fora da regra' : '🟡 Atenção';
        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td><span class="status-badge ${stCls}">${stLbl}</span></td>
          <td><strong>${escapeHtml(a.rule)}</strong></td>
          <td>${a.dateStr ? escapeHtml(Scheduler.formatBrDate(a.dateStr)) : '-'}</td>
          <td>${escapeHtml(a.weekLabel || '-')}</td>
          <td>${escapeHtml(a.empName || '-')}</td>
          <td>${escapeHtml(a.message)}</td>
        `;
        aBody.appendChild(tr);
      });
    }

    $('comp-tab-matrix').classList.add('is-active');
    $('comp-tab-alerts').classList.remove('is-active');
    $('comp-panel-matrix').classList.remove('hidden');
    $('comp-panel-alerts').classList.add('hidden');
    $('modal-compliance').classList.remove('hidden');
  }


  // =========================================================
  // Eventos Globais
  // =========================================================
  function bindEvents() {
    // Fechar modais
    document.querySelectorAll('[data-close]').forEach((btn) => {
      btn.addEventListener('click', () => $(btn.dataset.close).classList.add('hidden'));
    });
    document.querySelectorAll('.modal-backdrop').forEach((bg) => {
      bg.addEventListener('click', (e) => {
        if (e.target === bg) bg.classList.add('hidden');
      });
    });

    // Clique fora fecha popover
    document.addEventListener('click', (e) => {
      const pop = $('cell-popover');
      if (!pop.classList.contains('hidden') && !pop.contains(e.target)) {
        closePopover();
      }
    });

    // Soltar mouse finaliza fill-handle
    document.addEventListener('mouseup', finishFillDrag);

    // Atalhos de teclado: Ctrl+C, Ctrl+V, Ctrl+Z, Delete, Esc
    document.addEventListener('keydown', (e) => {
      const tag = (e.target && e.target.tagName) || '';
      const typing = ['INPUT', 'SELECT', 'TEXTAREA'].includes(tag);

      if (e.key === 'Escape') {
        closePopover();
        document.querySelectorAll('.modal-backdrop').forEach((m) => m.classList.add('hidden'));
        return;
      }

      if (typing) return;

      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        performUndo();
        return;
      }

      if (!selectedCell) return;
      const month = getActiveMonth();
      if (!month) return;

      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'c') {
        e.preventDefault();
        const cur = Scheduler.getSharedCell(workbook, month, selectedCell.dateStr, selectedCell.empId) || { type: 'empty' };
        clipboardCell = JSON.parse(JSON.stringify(cur));
        showToast('Célula copiada! Selecione outro dia e aperte Ctrl+V.', 'success');
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'v') {
        if (!clipboardCell) return;
        e.preventDefault();
        applyCellChoice(selectedCell.dateStr, selectedCell.empId, JSON.parse(JSON.stringify(clipboardCell)));
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault();
        applyCellChoice(selectedCell.dateStr, selectedCell.empId, { type: 'empty' });
      }
    });

    // Botões do Popover
    $('btn-close-popover').addEventListener('click', closePopover);
    $('btn-cell-copy').addEventListener('click', () => {
      if (!selectedCell) return;
      const month = getActiveMonth();
      const cur = Scheduler.getSharedCell(workbook, month, selectedCell.dateStr, selectedCell.empId) || { type: 'empty' };
      clipboardCell = JSON.parse(JSON.stringify(cur));
      showToast('Célula copiada!', 'success');
      $('btn-cell-paste').disabled = false;
    });
    $('btn-cell-paste').addEventListener('click', () => {
      if (!selectedCell || !clipboardCell) return;
      applyCellChoice(selectedCell.dateStr, selectedCell.empId, JSON.parse(JSON.stringify(clipboardCell)));
    });
    $('btn-cell-clear').addEventListener('click', () => {
      if (!selectedCell) return;
      applyCellChoice(selectedCell.dateStr, selectedCell.empId, { type: 'empty' });
    });

    // Filtro e ordenação de funcionários
    $('filter-employee').addEventListener('change', (e) => {
      filterEmployeeId = e.target.value;
      renderActiveSheet();
    });
    $('sort-employees').addEventListener('change', (e) => {
      sortEmployeesMode = e.target.value || 'default';
      renderEmployeeFilter();
      renderActiveSheet();
    });

    // Menu mobile (☰ Mais) e legenda recolhível no celular
    const mobileMoreBtn = $('btn-mobile-more');
    const mobileMoreMenu = $('mobile-more-menu');
    if (mobileMoreBtn && mobileMoreMenu) {
      mobileMoreBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        const willOpen = mobileMoreMenu.classList.contains('hidden');
        mobileMoreMenu.classList.toggle('hidden', !willOpen);
        mobileMoreBtn.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
      });
      mobileMoreMenu.querySelectorAll('[data-more-action]').forEach((item) => {
        item.addEventListener('click', () => {
          mobileMoreMenu.classList.add('hidden');
          mobileMoreBtn.setAttribute('aria-expanded', 'false');
          const action = item.dataset.moreAction;
          const map = {
            employees: 'btn-open-employees',
            shifts: 'btn-open-shifts',
            holidays: 'btn-open-holidays',
            legal: 'btn-open-legal',
            'export-xlsx': 'btn-export-xlsx',
            'export-pdf': 'btn-export-pdf',
            print: 'btn-print',
            backup: 'btn-open-backup',
            undo: 'btn-undo'
          };
          const target = map[action] && $(map[action]);
          if (target && !target.disabled) target.click();
        });
      });
      document.addEventListener('click', (e) => {
        if (!mobileMoreMenu.classList.contains('hidden') && !mobileMoreMenu.contains(e.target) && e.target !== mobileMoreBtn) {
          mobileMoreMenu.classList.add('hidden');
          mobileMoreBtn.setAttribute('aria-expanded', 'false');
        }
      });
    }

    const toolbarToggleBtn = $('btn-toggle-toolbar');
    const toolbarCollapsible = $('toolbar-collapsible');
    if (toolbarToggleBtn && toolbarCollapsible) {
      toolbarToggleBtn.addEventListener('click', () => {
        const isOpen = toolbarCollapsible.classList.toggle('is-open');
        toolbarToggleBtn.setAttribute('aria-expanded', isOpen ? 'true' : 'false');
        toolbarToggleBtn.textContent = isOpen ? 'ℹ️ Legenda e dicas ▴' : 'ℹ️ Legenda e dicas ▾';
      });
    }

    // Desfazer
    $('btn-undo').addEventListener('click', performUndo);

    // Modelos de Turno
    $('btn-open-shifts').addEventListener('click', () => {
      resetShiftForm();
      renderShiftsModal();
      $('modal-shifts').classList.remove('hidden');
    });
    $('btn-cancel-shift').addEventListener('click', resetShiftForm);
    $('shift-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const editId = $('shift-edit-id').value.trim();
      const name = $('shift-name').value.trim();
      if (!name) return;
      const col = Const.SHIFT_COLOR_PALETTE[selectedShiftColorIdx] || Const.SHIFT_COLOR_PALETTE[0];
      const payload = {
        id: editId || `shift_${Date.now().toString(36)}`,
        name,
        p1Start: $('shift-p1-start').value,
        p1End: $('shift-p1-end').value,
        p2Start: $('shift-p2-start').value,
        p2End: $('shift-p2-end').value,
        bgColor: col.bg,
        textColor: col.text
      };

      if (editId) {
        const idx = workbook.shiftModels.findIndex((s) => s.id === editId);
        if (idx !== -1) workbook.shiftModels[idx] = payload;
        showToast(`Turno "${name}" atualizado!`, 'success');
      } else {
        workbook.shiftModels.push(payload);
        showToast(`Turno "${name}" criado!`, 'success');
      }

      persist();
      resetShiftForm();
      renderShiftsModal();
      renderAll();
    });

    // Equipe
    $('btn-open-employees').addEventListener('click', () => {
      renderEmployeesModal();
      $('modal-employees').classList.remove('hidden');
    });
    $('btn-cancel-emp').addEventListener('click', resetEmpForm);
    $('employee-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const editId = $('emp-edit-id').value.trim();
      const name = $('emp-name').value.trim();
      if (!name) return;
      const hoursVal = parseFloat($('emp-informed-hours').value) || 42;
      const offVal = $('emp-off-day').value;
      const payload = {
        id: editId || `emp_${Date.now().toString(36)}`,
        name,
        defaultShiftId: $('emp-default-shift').value || '',
        weeklyOffDow: offVal === '' ? null : Number(offVal),
        regime: $('emp-regime').value || 'normal_5x2',
        informedHours: hoursVal,
        contractHours: hoursVal,
        biweeklySunday: $('emp-biweekly-sunday').checked
      };

      if (editId) {
        const idx = workbook.employees.findIndex((emp) => emp.id === editId);
        if (idx !== -1) workbook.employees[idx] = payload;
        showToast(`${name} atualizado(a)!`, 'success');
      } else {
        workbook.employees.push(payload);
        Scheduler.ensureSundayOffForAll(workbook);
        showToast(`${name} adicionado(a) à equipe!`, 'success');
      }

      persist();
      renderEmployeesModal();
      renderAll();
    });

    // Feriados e Cidades
    $('btn-open-holidays').addEventListener('click', () => {
      resetHolidayForm();
      renderApiDiffPreview(null);
      renderHolidaysModal();
      $('modal-holidays').classList.remove('hidden');
    });
    $('hol-city-select').addEventListener('change', (e) => {
      workbook.activeCityId = e.target.value;
      persist();
      renderHolidaysModal();
      renderAll();
      const city = Holidays.getActiveCity(workbook);
      showToast(`Cidade alterada para ${city.name} - ${city.uf}!`, 'success');
    });
    $('hol-year-filter').addEventListener('change', renderHolidaysModal);
    $('hol-scope-filter').addEventListener('change', renderHolidaysModal);
    $('btn-toggle-new-city').addEventListener('click', () => {
      $('city-form').classList.toggle('hidden');
    });
    $('btn-cancel-city').addEventListener('click', () => {
      $('city-form').classList.add('hidden');
    });
    $('city-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const name = $('city-name').value.trim();
      const uf = $('city-uf').value.trim().toUpperCase();
      const ibge = $('city-ibge').value.trim();
      if (!name || !uf || !ibge) return;
      const newCity = { id: `city_${ibge}_${Date.now().toString(36)}`, name, uf, ibge };
      if (!workbook.cities) workbook.cities = Holidays.createDefaultCities();
      workbook.cities.push(newCity);
      workbook.activeCityId = newCity.id;
      $('city-name').value = '';
      $('city-uf').value = '';
      $('city-ibge').value = '';
      $('city-form').classList.add('hidden');
      persist();
      renderHolidaysModal();
      renderAll();
      showToast(`Cidade ${name} - ${uf} cadastrada e selecionada!`, 'success');
    });
    $('btn-cancel-hol').addEventListener('click', resetHolidayForm);
    $('holiday-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const editId = $('hol-edit-id').value.trim();
      const dateStr = $('hol-date').value;
      const name = $('hol-name').value.trim();
      const scope = $('hol-scope').value;
      const legalBasis = $('hol-legal-basis').value.trim();
      if (!dateStr || !name) return;

      if (!Holidays.isAllowedHoliday(scope, name)) {
        showToast('Pontos facultativos e datas comemorativas não entram na escala oficial de feriados.', 'warning');
        return;
      }

      const city = Holidays.getActiveCity(workbook);
      const payload = {
        id: editId || `hol_${dateStr.replace(/-/g, '_')}_${Date.now().toString(36)}`,
        dateStr,
        name,
        scope,
        uf: scope === 'Nacional' ? null : city.uf,
        cityId: scope === 'Municipal' ? city.id : null,
        legalBasis,
        note: scope === 'Municipal' ? 'Feriado municipal: confirme na prefeitura' : ''
      };

      if (editId) {
        const idx = workbook.holidays.findIndex((h) => h.id === editId || h.dateStr === editId);
        if (idx !== -1) workbook.holidays[idx] = payload;
        showToast(`Feriado "${name}" atualizado!`, 'success');
      } else {
        const dupIdx = workbook.holidays.findIndex((h) => h.dateStr === dateStr && Holidays.holidayAppliesToCity(h, city));
        if (dupIdx !== -1) workbook.holidays[dupIdx] = payload;
        else workbook.holidays.push(payload);
        showToast(`Feriado "${name}" cadastrado!`, 'success');
      }
      workbook.holidays.sort((a, b) => a.dateStr.localeCompare(b.dateStr));

      const [y, m] = dateStr.split('-').map(Number);
      const key = `${y}-${String(m).padStart(2, '0')}`;
      const targetMonth = workbook.months.find((item) => item.key === key) || getActiveMonth();
      if (targetMonth) {
        pushUndo();
        Holidays.applyHolidaysToMonth(workbook, targetMonth);
      }

      resetHolidayForm();
      persist();
      renderHolidaysModal();
      renderAll();
    });
    $('btn-export-hol-csv').addEventListener('click', () => {
      const city = Holidays.getActiveCity(workbook);
      const list = Holidays.getCityHolidays(workbook, city.id, $('hol-year-filter').value, $('hol-scope-filter').value);
      const csv = Holidays.exportHolidaysCsv(list, city);
      const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `feriados-${city.ibge || city.uf || 'nacional'}.csv`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showToast('Lista de feriados exportada em CSV!', 'success');
    });
    $('btn-export-hol-json').addEventListener('click', () => {
      const city = Holidays.getActiveCity(workbook);
      const list = Holidays.getCityHolidays(workbook, city.id, $('hol-year-filter').value, $('hol-scope-filter').value);
      const blob = new Blob([JSON.stringify({ city, holidays: list }, null, 2)], { type: 'application/json;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `feriados-${city.ibge || city.uf || 'nacional'}.json`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      showToast('Lista de feriados exportada em JSON!', 'success');
    });
    $('input-import-hol-file').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const text = await file.text();
        const city = Holidays.getActiveCity(workbook);
        const res = file.name.toLowerCase().endsWith('.json')
          ? Holidays.parseHolidaysJson(text, city)
          : Holidays.parseHolidaysCsv(text, city);

        res.imported.forEach((item) => {
          const idx = workbook.holidays.findIndex((x) => x.dateStr === item.dateStr && Holidays.holidayAppliesToCity(x, city));
          if (idx !== -1) workbook.holidays[idx] = item;
          else workbook.holidays.push(item);
        });
        workbook.holidays.sort((a, b) => a.dateStr.localeCompare(b.dateStr));
        persist();
        renderHolidaysModal();
        renderAll();
        showToast(`${res.imported.length} feriado(s) importado(s) (${res.discarded.length} descartado(s)).`, 'success');
      } catch (err) {
        showToast(err.message || 'Erro ao importar feriados.', 'danger');
      } finally {
        e.target.value = '';
      }
    });
    $('btn-fetch-hol-api').addEventListener('click', async () => {
      const apiKey = $('hol-api-key').value.trim();
      Storage.saveApiKey(apiKey);
      const city = Holidays.getActiveCity(workbook);
      if (!city || !city.ibge) {
        showToast('Cadastre ou selecione uma cidade com código IBGE antes de consultar a API.', 'warning');
        return;
      }
      const year = $('hol-year-filter').value === 'all' ? '2027' : $('hol-year-filter').value;
      try {
        const diff = await Holidays.fetchAndDiffHolidaysFromApi({
          year,
          ibge: city.ibge,
          apiKey,
          city,
          existingHolidays: workbook.holidays
        });
        pendingApiDiff = diff;
        renderApiDiffPreview(diff);
      } catch (err) {
        pendingApiDiff = null;
        renderApiDiffPreview(null);
        showToast(err.message || 'Erro ao consultar a Feriados API.', 'danger');
      }
    });

    // Regras Legais
    $('btn-open-legal').addEventListener('click', openLegalModal);
    $('btn-add-legal-period').addEventListener('click', () => {
      draftLegalPeriods.push({
        id: `rule_${Date.now().toString(36)}`,
        label: 'Nova faixa de transição',
        effectiveFrom: '2028-01-01',
        weeklyLimitHours: 40,
        dailyLimitHours: 8,
        minRsrPerWeek: 2,
        isTransition42h: false,
        source: 'Portaria / Norma coletiva'
      });
      renderLegalPeriodsTable();
    });
    $('btn-save-legal').addEventListener('click', saveLegalModalChanges);
    $('btn-export-legal-json').addEventListener('click', () => {
      Storage.downloadLegalRulesJSON(workbook.legalConfig);
      showToast('Tabela de regras legais exportada (.json)!', 'success');
    });
    $('input-import-legal-json').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        workbook.legalConfig = await Storage.parseLegalRulesFile(file);
        persist();
        openLegalModal();
        renderAll();
        showToast('Regras legais importadas com sucesso!', 'success');
      } catch (err) {
        showToast(err.message || 'Erro ao importar regras legais.', 'danger');
      } finally {
        e.target.value = '';
      }
    });
    $('btn-reset-legal').addEventListener('click', () => {
      if (!confirm('Restaurar a tabela padrão de regras legais (revisão 06/12/2026)?')) return;
      workbook.legalConfig = Const.createDefaultLegalConfig();
      persist();
      openLegalModal();
      renderAll();
      showToast('Regras legais padrão restauradas!', 'success');
    });

    // Painel de Conformidade e Relatórios
    $('btn-open-compliance').addEventListener('click', openComplianceModal);
    $('comp-tab-matrix').addEventListener('click', () => {
      $('comp-tab-matrix').classList.add('is-active');
      $('comp-tab-alerts').classList.remove('is-active');
      $('comp-panel-matrix').classList.remove('hidden');
      $('comp-panel-alerts').classList.add('hidden');
    });
    $('comp-tab-alerts').addEventListener('click', () => {
      $('comp-tab-alerts').classList.add('is-active');
      $('comp-tab-matrix').classList.remove('is-active');
      $('comp-panel-alerts').classList.remove('hidden');
      $('comp-panel-matrix').classList.add('hidden');
    });
    $('btn-comp-pdf').addEventListener('click', () => {
      const month = getActiveMonth();
      if (!month) return;
      const comp = lastCompliance || Legal.validateMonthCompliance(month, workbook);
      Exporter.downloadCompliancePDF(workbook, month, comp);
      showToast('Relatório de conformidade (PDF) baixado!', 'success');
    });
    $('btn-comp-xlsx').addEventListener('click', () => {
      const month = getActiveMonth();
      if (!month) return;
      const comp = lastCompliance || Legal.validateMonthCompliance(month, workbook);
      Exporter.downloadComplianceXLSX(workbook, month, comp);
      showToast('Relatório de conformidade (.xlsx) baixado!', 'success');
    });

    // Novo Mês
    $('btn-new-month').addEventListener('click', () => {
      const last = workbook.months[workbook.months.length - 1];
      let nextM = last ? last.monthIndex + 1 : new Date().getMonth();
      let nextY = last ? last.year : new Date().getFullYear();
      if (nextM > 11) {
        nextM = 0;
        nextY++;
      }
      $('nm-month').value = String(nextM);
      $('nm-year').value = String(nextY);
      $('modal-new-month').classList.remove('hidden');
    });
    $('new-month-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const monthIndex = Number($('nm-month').value);
      const year = Number($('nm-year').value);
      const key = `${year}-${String(monthIndex + 1).padStart(2, '0')}`;

      if (workbook.months.some((m) => m.key === key)) {
        workbook.activeMonthKey = key;
        $('modal-new-month').classList.add('hidden');
        renderAll();
        showToast(`${Const.MONTHS[monthIndex]}/${year} já existe e foi selecionado.`, 'warning');
        return;
      }

      const cells = {};
      const newMonth = {
        key,
        year,
        monthIndex,
        startDay: key === '2026-12' ? 14 : 1,
        cells,
        weekInformedHours: {}
      };
      workbook.months.push(newMonth);
      Scheduler.migrateSpilloverCellsToNewMonth(workbook, newMonth);

      if ($('nm-prefill-sundays').checked) {
        Holidays.ensureHolidaysForYear(workbook, year);
        const weeks = Scheduler.buildMonthWeeks(year, monthIndex, newMonth.startDay);
        const activeCity = Holidays.getActiveCity(workbook);
        const holidaySet = Scheduler.buildHolidaySet(workbook.holidays, activeCity);
        weeks.forEach((wk) => {
          wk.slots.forEach((slot) => {
            if (!slot || slot.isOtherMonth) return;
            if (holidaySet.has(slot.dateStr)) {
              workbook.employees.forEach((emp) => {
                const cur = Scheduler.getSharedCell(workbook, newMonth, slot.dateStr, emp.id);
                if (!cur || cur.type === 'empty') {
                  Scheduler.setSharedCell(workbook, newMonth, slot.dateStr, emp.id, { type: 'feriado' });
                }
              });
            } else if (slot.dow === 0) {
              workbook.employees.forEach((emp) => {
                const cur = Scheduler.getSharedCell(workbook, newMonth, slot.dateStr, emp.id);
                if (!cur || cur.type === 'empty') {
                  Scheduler.setSharedCell(workbook, newMonth, slot.dateStr, emp.id, { type: 'folga' });
                }
              });
            }
          });
        });
      }

      workbook.months.sort((a, b) => a.key.localeCompare(b.key));
      workbook.activeMonthKey = key;

      $('modal-new-month').classList.add('hidden');
      persist();
      renderAll();
      showToast(`Mês ${Const.MONTHS[monthIndex]}/${year} criado!`, 'success');
    });

    // Importar e Exportar .xlsx / PDF / Imprimir
    $('input-import-xlsx').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const buf = await file.arrayBuffer();
        const imported = await Xlsx.importXlsxBuffer(buf, workbook);
        workbook = imported;
        undoStack = [];
        selectedCell = null;
        persist();
        renderAll();
        showToast(`Planilha "${file.name}" importada com sucesso!`, 'success');
      } catch (err) {
        showToast(err.message || 'Erro ao importar planilha .xlsx.', 'danger');
      } finally {
        e.target.value = '';
      }
    });

    $('btn-export-xlsx').addEventListener('click', () => {
      Exporter.downloadXLSX(workbook);
      showToast('Arquivo escala-5x2.xlsx baixado!', 'success');
    });

    $('btn-export-pdf').addEventListener('click', () => {
      const month = getActiveMonth();
      if (!month) return;
      Exporter.downloadPDF(workbook, month, getOrderedEmployees());
      showToast('PDF da escala baixado!', 'success');
    });

    $('btn-print').addEventListener('click', () => window.print());

    // Backup JSON e limpar dados
    $('btn-open-backup').addEventListener('click', () => $('modal-backup').classList.remove('hidden'));
    $('btn-download-json').addEventListener('click', () => {
      Storage.downloadBackupJSON(workbook);
      showToast('Backup JSON baixado!', 'success');
    });
    $('input-import-json').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const data = await Storage.parseBackupFile(file);
        workbook = data;
        undoStack = [];
        selectedCell = null;
        $('modal-backup').classList.add('hidden');
        persist();
        renderAll();
        showToast('Backup restaurado!', 'success');
      } catch (err) {
        showToast(err.message || 'Erro ao restaurar backup.', 'danger');
      } finally {
        e.target.value = '';
      }
    });
    $('btn-reset-initial').addEventListener('click', () => {
      if (!confirm('Limpar os dados atuais e zerar a escala?')) return;
      workbook = Const.createInitialWorkbook();
      undoStack = [];
      selectedCell = null;
      $('modal-backup').classList.add('hidden');
      persist();
      renderAll();
      showToast('Escala zerada com sucesso!', 'success');
    });
  }

  function init() {
    const addedSundays = Scheduler.ensureSundayOffForAll(workbook);
    bindEvents();
    renderAll();
    if (loaded.isFirstVisit || addedSundays > 0) {
      persist();
    }
    if (loaded.isFirstVisit) {
      showToast('Aplicação pronta! Importe sua planilha (.xlsx) ou cadastre sua equipe.', 'success');
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
