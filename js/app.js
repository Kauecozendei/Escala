/**
 * Controlador principal do Escala 5x2.
 * Reproduz a planilha Escala.xlsx com edição em clique, copiar/colar, arrastar alça para repetir,
 * desfazer, cálculo de horas reais, alertas visuais, gerador 5x2 e importação/exportação .xlsx/.pdf.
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
  let alertsExpanded = false;

  // Edição estilo planilha
  let selectedCell = null; // { weekIdx, empId, dateStr, colIdx }
  let clipboardCell = null; // { type: 'shift'|'folga'|'feriado'|'empty', shiftId? }
  let undoStack = [];

  // Arrastar alça de preenchimento (fill handle)
  let fillDragState = null; // { weekIdx, startEmpIdx, startColIdx, endEmpIdx, endColIdx, sourceValue }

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
  function renderAll() {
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

  function renderEmployeeFilter() {
    const sel = $('filter-employee');
    const prev = filterEmployeeId;
    sel.innerHTML = `<option value="all">Todos (${workbook.employees.length})</option>`;
    workbook.employees.forEach((emp) => {
      const opt = document.createElement('option');
      opt.value = emp.id;
      opt.textContent = emp.name;
      sel.appendChild(opt);
    });
    if (prev !== 'all' && workbook.employees.some((e) => e.id === prev)) {
      sel.value = prev;
    } else {
      filterEmployeeId = 'all';
      sel.value = 'all';
    }
  }

  function renderAlerts(alerts, compliance) {
    const panel = $('alerts-panel');
    if (!alerts) {
      panel.innerHTML = '';
      return;
    }

    const { noStaffDays, emptyWorkdayCells } = alerts;
    const legalAlerts = (compliance && compliance.alerts) || [];
    const legalDanger = legalAlerts.filter((a) => a.severity === 'danger');
    const legalWarn = legalAlerts.filter((a) => a.severity === 'warn');

    // Atualiza indicador na barra superior
    const navDot = $('compliance-nav-pill');
    if (navDot && compliance) {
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

    const boxClass = noStaffDays.length > 0 || legalDanger.length > 0 ? 'alert-danger' : 'alert-warn';
    const pills = [];
    if (legalDanger.length > 0) pills.push(`<span class="alert-pill">🔴 ${legalDanger.length} violação(ões) legal(is)</span>`);
    if (legalWarn.length > 0) pills.push(`<span class="alert-pill">🟡 ${legalWarn.length} ponto(s) de atenção</span>`);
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
        items.push(`<li><strong>Dias úteis vazios por funcionário:</strong> ${escapeHtml(summary)} — use "⚡ Gerar escala do mês" para preencher rapidamente.</li>`);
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

  function renderMonthHolidaySummaryBar(month) {
    const bar = $('month-holidays-summary');
    if (!bar || !month) return;
    const city = Holidays.getActiveCity(workbook);
    const summary = Holidays.getMonthHolidaySummary(month, workbook.holidays, city);
    const cityLabel = `${city.name} - ${city.uf} (IBGE ${city.ibge})`;

    if (summary.total === 0) {
      bar.innerHTML = `
        <div class="hol-summary-row">
          <span>📅 <strong>Feriados (${escapeHtml(cityLabel)}):</strong> Nenhum feriado neste mês.</span>
        </div>`;
    } else {
      const chipsHtml = summary.items
        .map((it) => {
          const scopeCls = `hol-badge-${it.scope.toLowerCase()}`;
          const wkndTag = it.isWeekend ? ' <span class="hol-weekend-badge">cai no fim de semana</span>' : '';
          const confTag = it.scope === 'Municipal' ? ' <span class="hol-note-badge">Confirme na prefeitura</span>' : '';
          return `<span class="legend-chip" style="background:#fff;border-color:#fcd34d;">
            <strong>${escapeHtml(it.ddmm)} (${escapeHtml(it.weekday)})</strong> — ${escapeHtml(it.name)}
            <span class="hol-badge ${scopeCls}">${escapeHtml(it.scope)}</span>${wkndTag}${confTag}
          </span>`;
        })
        .join('');

      bar.innerHTML = `
        <div class="hol-summary-row">
          <span>
            🎉 <strong>Feriados do mês (${escapeHtml(cityLabel)}):</strong>
            ${summary.total} feriado(s) • <strong>${summary.weekdaysCount}</strong> em dia útil (Seg–Sex) • <strong>${summary.weekendCount}</strong> no fim de semana
          </span>
        </div>
        <div class="hol-summary-chips">${chipsHtml}</div>`;
    }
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
    renderMonthHolidaySummaryBar(month);

    const prevMonth = getPreviousMonth(month);
    let prevMonthLastWeek = null;
    if (prevMonth) {
      const pmWeeks = Scheduler.buildMonthWeeks(prevMonth.year, prevMonth.monthIndex, prevMonth.startDay);
      prevMonthLastWeek = pmWeeks[pmWeeks.length - 1] || null;
    }

    container.innerHTML = '';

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

      // Cabeçalho idêntico ao Escala.xlsx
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
      workbook.employees.forEach((emp, empIdx) => {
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
  // Modal: Painel de Conformidade Legal
  // =========================================================
  function openComplianceModal() {
    const month = getActiveMonth();
    if (!month) return;
    const comp = Legal.validateMonthCompliance(month, workbook);
    lastCompliance = comp;

    const monthName = Const.MONTHS[month.monthIndex];
    $('compliance-modal-subtitle').textContent =
      `${monthName}/${month.year} • Última revisão das regras: ${workbook.legalConfig.lastReviewDate || '06/12/2026'}`;

    $('compliance-summary-pills').innerHTML = `
      <span class="status-badge status-badge-ok">🟢 ${comp.summaryCounts.ok} OK</span>
      <span class="status-badge status-badge-warn">🟡 ${comp.summaryCounts.warn} Atenção</span>
      <span class="status-badge status-badge-danger">🔴 ${comp.summaryCounts.danger} Fora da regra</span>
    `;
    $('comp-alerts-count').textContent = comp.alerts.length;

    const mBody = $('comp-matrix-tbody');
    mBody.innerHTML = '';
    comp.weeks.forEach((wk) => {
      workbook.employees.forEach((emp) => {
        const row = comp.weeklyMatrix[`${wk.weekNumber}|${emp.id}`];
        if (!row) return;
        const stCls = row.status === 'ok' ? 'status-badge-ok' : row.status === 'warn' ? 'status-badge-warn' : 'status-badge-danger';
        const stLbl = row.status === 'ok' ? '🟢 OK' : row.status === 'warn' ? '🟡 Atenção' : '🔴 Fora da regra';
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

    // Filtro por funcionário
    $('filter-employee').addEventListener('change', (e) => {
      filterEmployeeId = e.target.value;
      renderActiveSheet();
    });

    // Desfazer
    $('btn-undo').addEventListener('click', performUndo);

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
        startDay: 1,
        cells,
        weekInformedHours: {}
      };
      workbook.months.push(newMonth);
      Scheduler.migrateSpilloverCellsToNewMonth(workbook, newMonth);

      if ($('nm-prefill-sundays').checked) {
        const weeks = Scheduler.buildMonthWeeks(year, monthIndex, 1);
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
      showToast('Arquivo Escala.xlsx baixado!', 'success');
    });

    $('btn-export-pdf').addEventListener('click', () => {
      const month = getActiveMonth();
      if (!month) return;
      Exporter.downloadPDF(workbook, month);
      showToast('PDF da escala baixado!', 'success');
    });

    $('btn-print').addEventListener('click', () => window.print());

    // Backup JSON e restaurar dados iniciais
    $('btn-open-backup').addEventListener('click', () => $('modal-backup').classList.remove('hidden'));
    $('btn-open-admin').addEventListener('click', () => {
      if (window.location.hash !== '#/admin') {
        window.location.hash = '#/admin';
      } else {
        syncRoute();
      }
    });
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
      if (!confirm('Restaurar os dados iniciais exatamente como na planilha Escala.xlsx?')) return;
      workbook = Const.createInitialWorkbook();
      undoStack = [];
      selectedCell = null;
      $('modal-backup').classList.add('hidden');
      persist();
      renderAll();
      showToast('Dados iniciais de Escala.xlsx restaurados!', 'success');
    });
    window.addEventListener('hashchange', syncRoute);
    window.addEventListener('escala:workbook-updated', () => {
      workbook = Storage.loadWorkbook().data;
      workbook.legalConfig = Legal.ensureLegalConfig(workbook.legalConfig);
      if (!isAdminRoute()) {
        renderAll();
      }
    });
  }

  let adminEventsBound = false;

  function isAdminRoute() {
    const hash = String(window.location.hash || '').toLowerCase();
    if (hash === '#/admin' || hash.startsWith('#/admin/') || hash.startsWith('#/admin?')) return true;
    const params = new URLSearchParams(window.location.search || '');
    if (params.has('admin')) return true;
    const path = String(window.location.pathname || '').replace(/\/+$/, '').toLowerCase();
    return path.endsWith('/admin') || path.endsWith('/admin/index.html');
  }

  function syncRoute() {
    const publicHeader = $('public-header');
    const publicView = $('public-view');
    const adminView = $('admin-view');
    const showAdmin = isAdminRoute() && Boolean(adminView) && Boolean(window.EscalaAdmin);

    if (publicHeader) publicHeader.classList.toggle('hidden', showAdmin);
    if (publicView) publicView.classList.toggle('hidden', showAdmin);
    if (adminView) adminView.classList.toggle('hidden', !showAdmin);

    if (showAdmin) {
      closePopover();
      if (!adminEventsBound) {
        window.EscalaAdmin.bindAdminEvents({
          onBack: () => {
            const hash = String(window.location.hash || '').toLowerCase();
            if (hash.startsWith('#/admin')) {
              window.location.hash = '#/';
            } else if (new URLSearchParams(window.location.search || '').has('admin')) {
              window.location.href = window.location.pathname || 'index.html';
            } else {
              const p = String(window.location.pathname || '');
              window.location.href = p.replace(/\/admin(\/index\.html)?\/?$/i, '/') || 'index.html';
            }
          },
          onLogout: () => {
            window.EscalaAdmin.renderAdminRoot();
          }
        });
        adminEventsBound = true;
      }
      window.EscalaAdmin.renderAdminRoot();
    } else {
      workbook = Storage.loadWorkbook().data;
      workbook.legalConfig = Legal.ensureLegalConfig(workbook.legalConfig);
      renderAll();
    }
  }

  function init() {
    const addedSundays = Scheduler.ensureSundayOffForAll(workbook);
    bindEvents();
    if (loaded.isFirstVisit || addedSundays > 0) {
      persist();
    }
    syncRoute();
    if (loaded.isFirstVisit && !isAdminRoute()) {
      showToast('Dados iniciais carregados com Domingo pré-configurado como FOLGA!', 'success');
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
