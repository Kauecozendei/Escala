/**
 * Controlador da rota administrativa (/admin).
 * Autenticação por senha + edição de Equipes, Turnos, Feriados e Regras legais.
 * Funciona tanto em /admin (admin/index.html) quanto em index.html#/admin.
 */
(function (root) {
  'use strict';

  const Const = root.EscalaConst;
  const Storage = root.EscalaStorage;
  const Scheduler = root.EscalaScheduler;
  const Legal = root.EscalaLegal;
  const Holidays = root.EscalaHolidays;

  let workbook = null;
  let activeAdminTab = 'employees'; // 'employees' | 'shifts' | 'holidays' | 'legal'
  let selectedShiftColorIdx = 0;
  let draftLegalPeriods = [];
  let pendingApiDiff = null;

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

  function showAdminToast(message, type) {
    const container = $('toast-container');
    if (!container) return;
    const t = document.createElement('div');
    t.className = `toast ${type ? 'toast-' + type : ''}`;
    t.textContent = message;
    container.appendChild(t);
    setTimeout(() => t.remove(), 3400);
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

  function regimeLabel(regime) {
    if (regime === '12x36') return '12x36';
    if (regime === 'revezamento_6h') return 'Revezamento 6h';
    return 'Normal 5x2';
  }

  function persistAdmin() {
    Storage.saveWorkbook(workbook);
    window.dispatchEvent(new CustomEvent('escala:workbook-updated'));
  }

  function reloadFromStorage() {
    workbook = Storage.loadWorkbook().data;
    workbook.legalConfig = Legal.ensureLegalConfig(workbook.legalConfig);
  }

  // =========================================================
  // Renderização Principal do /admin (Login vs Painel)
  // =========================================================
  function renderAdminRoot() {
    reloadFromStorage();
    const loginBox = $('admin-login-box');
    const panelBox = $('admin-panel-box');
    if (!loginBox || !panelBox) return;

    const authed = Storage.isAdminAuthenticated();
    loginBox.classList.toggle('hidden', authed);
    panelBox.classList.toggle('hidden', !authed);

    if (!authed) {
      const errEl = $('admin-login-error');
      if (errEl) errEl.classList.add('hidden');
      const passEl = $('admin-login-pass');
      if (passEl) {
        passEl.value = '';
        setTimeout(() => passEl.focus(), 40);
      }
      return;
    }

    switchAdminTab(activeAdminTab);
  }

  function switchAdminTab(tabName) {
    activeAdminTab = tabName;
    ['employees', 'shifts', 'holidays', 'legal'].forEach((t) => {
      const btn = $(`admin-tab-btn-${t}`);
      const sec = $(`admin-tab-${t}`);
      if (btn) btn.classList.toggle('is-active', t === tabName);
      if (sec) sec.classList.toggle('hidden', t !== tabName);
    });

    if (tabName === 'employees') renderEmployeesTab();
    else if (tabName === 'shifts') renderShiftsTab();
    else if (tabName === 'holidays') renderHolidaysTab();
    else if (tabName === 'legal') renderLegalTab();
  }

  // =========================================================
  // Aba 1: Equipes
  // =========================================================
  function resetEmpForm() {
    $('emp-edit-id').value = '';
    $('emp-name').value = '';
    $('emp-off-day').value = '2';
    $('emp-regime').value = 'normal_5x2';
    $('emp-informed-hours').value = '42';
    $('emp-biweekly-sunday').checked = false;
    $('btn-save-emp').textContent = '+ Adicionar funcionário';
    $('btn-cancel-emp').classList.add('hidden');
    $('emp-default-shift').innerHTML = workbook.shiftModels
      .map((s) => `<option value="${escapeHtml(s.id)}">${escapeHtml(s.name)}</option>`)
      .join('');
  }

  function renderEmployeesTab() {
    resetEmpForm();
    $('admin-emp-total').textContent = workbook.employees.length;
    const list = $('employees-modal-list');
    list.innerHTML = '';

    workbook.employees.forEach((emp) => {
      const shift = workbook.shiftModels.find((s) => s.id === emp.defaultShiftId);
      const contractH = emp.contractHours != null ? emp.contractHours : (emp.informedHours != null ? emp.informedHours : 42);
      const item = document.createElement('div');
      item.className = 'crud-item';
      item.innerHTML = `
        <div>
          <strong>${escapeHtml(emp.name)}</strong>
          <span class="legend-chip" style="margin-left:6px;padding:1px 7px;font-size:0.72rem;background:var(--surface-muted)">${escapeHtml(regimeLabel(emp.regime))}</span>
          ${emp.biweeklySunday ? '<span class="legend-chip" style="margin-left:4px;padding:1px 7px;font-size:0.72rem;background:#eff6ff;color:#1d4ed8">Dom. 15/15d</span>' : ''}
          <div style="font-size:0.8rem;color:var(--text-soft)">
            Turno: ${escapeHtml(shift ? shift.name : '-')} • Folgas: Domingo (fixo) + ${escapeHtml(weekdayName(Number(emp.weeklyOffDow)))} • Contrato: ${escapeHtml(contractH)} h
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
        $('emp-default-shift').value = emp.defaultShiftId || (workbook.shiftModels[0] && workbook.shiftModels[0].id);
        $('emp-off-day').value = String(emp.weeklyOffDow != null ? emp.weeklyOffDow : 2);
        $('emp-regime').value = emp.regime || 'normal_5x2';
        $('emp-informed-hours').value = String(contractH);
        $('emp-biweekly-sunday').checked = Boolean(emp.biweeklySunday);
        $('btn-save-emp').textContent = '💾 Salvar funcionário';
        $('btn-cancel-emp').classList.remove('hidden');
      });

      item.querySelector('.btn-del-e').addEventListener('click', () => {
        workbook.employees = workbook.employees.filter((e) => e.id !== emp.id);
        persistAdmin();
        renderEmployeesTab();
        showAdminToast(`${emp.name} removido(a).`, 'warning');
      });

      list.appendChild(item);
    });
  }

  // =========================================================
  // Aba 2: Turnos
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

  function renderShiftsTab() {
    resetShiftForm();
    $('admin-shift-total').textContent = workbook.shiftModels.length;
    const list = $('shifts-modal-list');
    list.innerHTML = '';

    workbook.shiftModels.forEach((s) => {
      const mins = Scheduler.calculateCellMinutes({ type: 'shift', shiftId: s.id }, { [s.id]: s });
      const item = document.createElement('div');
      item.className = 'crud-item';
      item.innerHTML = `
        <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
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
          showAdminToast('Mantenha pelo menos 1 modelo de turno cadastrado.', 'warning');
          return;
        }
        workbook.shiftModels = workbook.shiftModels.filter((x) => x.id !== s.id);
        persistAdmin();
        renderShiftsTab();
        showAdminToast(`Turno "${s.name}" excluído.`, 'warning');
      });

      list.appendChild(item);
    });
  }

  // =========================================================
  // Aba 3: Feriados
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

  function renderHolidaysTab() {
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

      const item = document.createElement('div');
      item.className = 'crud-item';
      item.innerHTML = `
        <div>
          <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
            <strong>${escapeHtml(Scheduler.formatBrDate(h.dateStr))} (${escapeHtml(dowLabel)}) — ${escapeHtml(h.name)}</strong>
            <span class="hol-badge ${scopeCls}">${escapeHtml(h.scope || 'Nacional')}</span>
            ${isWeekend ? '<span class="hol-weekend-badge">cai no fim de semana</span>' : ''}
            ${h.scope === 'Municipal' ? '<span class="hol-note-badge">Confirme na prefeitura</span>' : ''}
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
        persistAdmin();
        renderHolidaysTab();
        showAdminToast(`Feriado "${h.name}" excluído.`, 'warning');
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
      persistAdmin();
      renderHolidaysTab();
      showAdminToast('Feriados atualizados pela API com sucesso!', 'success');
    });

    $('btn-cancel-hol-api').addEventListener('click', () => {
      pendingApiDiff = null;
      renderApiDiffPreview(null);
    });
  }

  // =========================================================
  // Aba 4: Regras Legais
  // =========================================================
  function renderLegalTab() {
    const cfg = Legal.ensureLegalConfig(workbook.legalConfig);
    draftLegalPeriods = JSON.parse(JSON.stringify(cfg.periods));

    $('legal-sector').value = cfg.sector || 'comercio';
    $('legal-holiday-rsr').value = cfg.holidayCountsAsRsr ? 'true' : 'false';
    $('legal-max-consecutive').value = String(cfg.maxConsecutiveDays != null ? cfg.maxConsecutiveDays : 6);
    $('legal-intra-min').value = String(cfg.minIntraIntervalMinutes != null ? cfg.minIntraIntervalMinutes : 60);
    $('legal-inter-hours').value = String(cfg.minInterIntervalHours != null ? cfg.minInterIntervalHours : 11);
    $('legal-review-date').value = cfg.lastReviewDate || '06/12/2026';
    $('legal-review-label').textContent = `Última revisão das regras: ${cfg.lastReviewDate || '06/12/2026'}`;
    $('legal-closed-sundays').checked = cfg.storeClosedSundays !== false;
    $('legal-stf-tolerance').checked = Boolean(cfg.useStfTolerance);
    $('legal-compensatory').checked = Boolean(cfg.compensatoryCollectiveAgreement);

    $('legal-sources-list').innerHTML = (cfg.sources || []).map((s) => `<li>${escapeHtml(s)}</li>`).join('');
    renderLegalPeriodsTable();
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
          showAdminToast('Mantenha pelo menos 1 faixa de vigência.', 'warning');
          return;
        }
        draftLegalPeriods.splice(idx, 1);
        renderLegalPeriodsTable();
      });

      tbody.appendChild(tr);
    });
  }

  function saveLegalChanges() {
    const cfg = Legal.ensureLegalConfig(workbook.legalConfig);
    cfg.sector = $('legal-sector').value;
    cfg.holidayCountsAsRsr = $('legal-holiday-rsr').value === 'true';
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
    persistAdmin();
    renderLegalTab();
    showAdminToast('Regras legais salvas e aplicadas à escala!', 'success');
  }

  // =========================================================
  // Eventos do /admin
  // =========================================================
  function bindAdminEvents() {
    if (!$('admin-view')) return;

    // Login
    $('admin-login-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const pass = $('admin-login-pass').value;
      if (Storage.verifyAdminPassword(pass)) {
        Storage.setAdminAuthenticated(true);
        renderAdminRoot();
        showAdminToast('Login administrativo realizado!', 'success');
      } else {
        $('admin-login-error').classList.remove('hidden');
        $('admin-login-pass').focus();
      }
    });

    // Logout
    $('btn-admin-logout').addEventListener('click', () => {
      Storage.setAdminAuthenticated(false);
      renderAdminRoot();
      showAdminToast('Sessão administrativa encerrada.', 'warning');
    });

    // Voltar para a escala (rota principal)
    const goBackHome = () => {
      if (window.location.pathname.includes('/admin')) {
        window.location.href = '../index.html';
      } else {
        window.location.hash = '';
      }
    };
    $('btn-admin-back-login').addEventListener('click', goBackHome);
    $('btn-admin-back-panel').addEventListener('click', goBackHome);

    // Alterar senha do Admin
    $('btn-open-change-pass').addEventListener('click', () => {
      $('admin-pass-current').value = '';
      $('admin-pass-new').value = '';
      $('admin-pass-confirm').value = '';
      $('modal-admin-password').classList.remove('hidden');
    });
    $('admin-password-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const cur = $('admin-pass-current').value;
      const next = $('admin-pass-new').value;
      const conf = $('admin-pass-confirm').value;

      if (!Storage.verifyAdminPassword(cur)) {
        showAdminToast('Senha atual incorreta.', 'danger');
        return;
      }
      if (next !== conf) {
        showAdminToast('A confirmação da nova senha não confere.', 'danger');
        return;
      }
      try {
        Storage.setAdminPassword(next);
        $('modal-admin-password').classList.add('hidden');
        showAdminToast('Senha de administrador alterada com sucesso!', 'success');
      } catch (err) {
        showAdminToast(err.message, 'danger');
      }
    });

    // Abas do Admin
    ['employees', 'shifts', 'holidays', 'legal'].forEach((t) => {
      $(`admin-tab-btn-${t}`).addEventListener('click', () => switchAdminTab(t));
    });

    // Equipe CRUD
    $('btn-cancel-emp').addEventListener('click', resetEmpForm);
    $('employee-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const editId = $('emp-edit-id').value.trim();
      const name = $('emp-name').value.trim();
      if (!name) return;
      const hoursVal = parseFloat($('emp-informed-hours').value) || 42;
      const payload = {
        id: editId || `emp_${Date.now().toString(36)}`,
        name,
        defaultShiftId: $('emp-default-shift').value,
        weeklyOffDow: Number($('emp-off-day').value),
        regime: $('emp-regime').value || 'normal_5x2',
        informedHours: hoursVal,
        contractHours: hoursVal,
        biweeklySunday: $('emp-biweekly-sunday').checked
      };

      if (editId) {
        const idx = workbook.employees.findIndex((emp) => emp.id === editId);
        if (idx !== -1) workbook.employees[idx] = payload;
        showAdminToast(`${name} atualizado(a)!`, 'success');
      } else {
        workbook.employees.push(payload);
        Scheduler.ensureSundayOffForAll(workbook);
        showAdminToast(`${name} adicionado(a) à equipe!`, 'success');
      }

      persistAdmin();
      renderEmployeesTab();
    });

    // Turnos CRUD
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
        showAdminToast(`Turno "${name}" atualizado!`, 'success');
      } else {
        workbook.shiftModels.push(payload);
        showAdminToast(`Turno "${name}" criado!`, 'success');
      }

      persistAdmin();
      renderShiftsTab();
    });

    // Feriados & Cidades
    $('hol-city-select').addEventListener('change', (e) => {
      workbook.activeCityId = e.target.value;
      persistAdmin();
      renderHolidaysTab();
      const city = Holidays.getActiveCity(workbook);
      showAdminToast(`Cidade alterada para ${city.name} - ${city.uf}!`, 'success');
    });
    $('hol-year-filter').addEventListener('change', renderHolidaysTab);
    $('hol-scope-filter').addEventListener('change', renderHolidaysTab);
    $('btn-toggle-new-city').addEventListener('click', () => $('city-form').classList.toggle('hidden'));
    $('btn-cancel-city').addEventListener('click', () => $('city-form').classList.add('hidden'));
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
      persistAdmin();
      renderHolidaysTab();
      showAdminToast(`Cidade ${name} - ${uf} cadastrada e selecionada!`, 'success');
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
        showAdminToast('Pontos facultativos e datas comemorativas não entram na escala oficial.', 'warning');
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
        note: scope === 'Municipal' ? 'Confirme na prefeitura' : ''
      };

      if (editId) {
        const idx = workbook.holidays.findIndex((h) => h.id === editId || h.dateStr === editId);
        if (idx !== -1) workbook.holidays[idx] = payload;
        showAdminToast(`Feriado "${name}" atualizado!`, 'success');
      } else {
        const dupIdx = workbook.holidays.findIndex((h) => h.dateStr === dateStr && Holidays.holidayAppliesToCity(h, city));
        if (dupIdx !== -1) workbook.holidays[dupIdx] = payload;
        else workbook.holidays.push(payload);
        showAdminToast(`Feriado "${name}" cadastrado!`, 'success');
      }
      workbook.holidays.sort((a, b) => a.dateStr.localeCompare(b.dateStr));

      const [y, m] = dateStr.split('-').map(Number);
      const key = `${y}-${String(m).padStart(2, '0')}`;
      const targetMonth = workbook.months.find((item) => item.key === key);
      if (targetMonth) {
        Holidays.applyHolidaysToMonth(workbook, targetMonth);
      }

      resetHolidayForm();
      persistAdmin();
      renderHolidaysTab();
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
      showAdminToast('Lista de feriados exportada em CSV!', 'success');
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
      showAdminToast('Lista de feriados exportada em JSON!', 'success');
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
        persistAdmin();
        renderHolidaysTab();
        showAdminToast(`${res.imported.length} feriado(s) importado(s) (${res.discarded.length} descartado(s)).`, 'success');
      } catch (err) {
        showAdminToast(err.message || 'Erro ao importar feriados.', 'danger');
      } finally {
        e.target.value = '';
      }
    });

    $('btn-fetch-hol-api').addEventListener('click', async () => {
      const apiKey = $('hol-api-key').value.trim();
      Storage.saveApiKey(apiKey);
      const city = Holidays.getActiveCity(workbook);
      if (!city || !city.ibge) {
        showAdminToast('Cadastre ou selecione uma cidade com código IBGE antes de consultar a API.', 'warning');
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
        showAdminToast(err.message || 'Erro ao consultar a Feriados API.', 'danger');
      }
    });

    // Regras Legais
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
    $('btn-save-legal').addEventListener('click', saveLegalChanges);
    $('btn-export-legal-json').addEventListener('click', () => {
      Storage.downloadLegalRulesJSON(workbook.legalConfig);
      showAdminToast('Tabela de regras legais exportada (.json)!', 'success');
    });
    $('input-import-legal-json').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        workbook.legalConfig = await Storage.parseLegalRulesFile(file);
        persistAdmin();
        renderLegalTab();
        showAdminToast('Regras legais importadas com sucesso!', 'success');
      } catch (err) {
        showAdminToast(err.message || 'Erro ao importar regras legais.', 'danger');
      } finally {
        e.target.value = '';
      }
    });
    $('btn-reset-legal').addEventListener('click', () => {
      if (!confirm('Restaurar a tabela padrão de regras legais (revisão 06/12/2026)?')) return;
      workbook.legalConfig = Const.createDefaultLegalConfig();
      persistAdmin();
      renderLegalTab();
      showAdminToast('Regras legais padrão restauradas!', 'success');
    });

    // Fechar modais da página admin (ex.: modal de alterar senha)
    document.querySelectorAll('[data-close]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const el = $(btn.dataset.close);
        if (el) el.classList.add('hidden');
      });
    });
  }

  root.EscalaAdmin = {
    bindAdminEvents,
    renderAdminRoot
  };
})(typeof window !== 'undefined' ? window : globalThis);
