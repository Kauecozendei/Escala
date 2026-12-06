/**
 * Motor de calendário real, cálculo de horas, regra 5x2, repetição de semana e alertas visuais.
 * Sem dependências de DOM — compatível com navegador e Node.js.
 */
(function (root) {
  'use strict';

  const Const =
    typeof module !== 'undefined' && module.exports
      ? require('./constants.js')
      : root.EscalaConst;

  const Holidays =
    typeof module !== 'undefined' && module.exports
      ? require('./holidays.js')
      : root.EscalaHolidays;

  function toDateStr(year, monthIndex, day) {
    return `${year}-${String(monthIndex + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  }

  function parseDateStr(dateStr) {
    const [y, m, d] = String(dateStr).split('-').map(Number);
    return new Date(y, m - 1, d);
  }

  function formatShortDate(dateStr) {
    const [y, m, d] = String(dateStr).split('-').map(Number);
    return `${String(d).padStart(2, '0')}/${Const.MONTHS_SHORT[m - 1]}`;
  }

  function formatBrDate(dateStr) {
    const [y, m, d] = String(dateStr).split('-').map(Number);
    return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${y}`;
  }

  function makeSlot(dt, homeMonthIndex) {
    const y = dt.getFullYear();
    const m = dt.getMonth();
    const d = dt.getDate();
    const jsDow = dt.getDay();
    return {
      day: d,
      monthIndex: m,
      year: y,
      dow: jsDow,
      colIdx: jsDow === 0 ? 6 : jsDow - 1,
      dateStr: toDateStr(y, m, d),
      label: `${d}-${Const.MONTHS_SHORT_EN[m]}`,
      shortLabel: `${String(d).padStart(2, '0')}/${Const.MONTHS_SHORT[m]}`,
      isOtherMonth: m !== homeMonthIndex
    };
  }

  /**
   * Gera todas as semanas completas (Segunda a Domingo) de um mês real,
   * incluindo os dias vizinhos quando o mês começa ou termina no meio da semana.
   * Se `startDay > 1`, mantém a numeração
   * real da semana ("3ª semana", "4ª semana"...) exibindo a semana inteira (Segunda a Domingo).
   */
  function buildMonthWeeks(year, monthIndex, startDay) {
    const effectiveStart = Math.max(1, Number(startDay) || 1);
    const daysInMonth = new Date(year, monthIndex + 1, 0).getDate();

    const allWeeks = [];
    let currentDays = new Array(7).fill(null); // índice 0=Seg .. 6=Dom

    for (let day = 1; day <= daysInMonth; day++) {
      const dt = new Date(year, monthIndex, day);
      const jsDow = dt.getDay(); // 0=Dom..6=Sáb
      const colIdx = jsDow === 0 ? 6 : jsDow - 1; // 0=Seg..6=Dom

      // Se o mês começa no meio da semana, completa do início da semana (Segunda) com dias do mês anterior
      if (day === 1 && colIdx > 0) {
        for (let i = 0; i < colIdx; i++) {
          const prevDt = new Date(year, monthIndex, 1 - (colIdx - i));
          currentDays[i] = makeSlot(prevDt, monthIndex);
        }
      }

      currentDays[colIdx] = makeSlot(dt, monthIndex);

      // Se o mês termina no meio da semana, completa até Domingo com dias do mês seguinte
      if (day === daysInMonth && colIdx < 6) {
        for (let i = colIdx + 1; i < 7; i++) {
          const nextDt = new Date(year, monthIndex + 1, 1 + (i - colIdx - 1));
          currentDays[i] = makeSlot(nextDt, monthIndex);
        }
      }

      if (colIdx === 6 || day === daysInMonth) {
        allWeeks.push({
          weekNumber: allWeeks.length + 1,
          weekLabel: `${allWeeks.length + 1}ª semana`,
          slots: currentDays
        });
        currentDays = new Array(7).fill(null);
      }
    }

    // Filtra a partir de `effectiveStart`, preservando a semana inteira (Segunda a Domingo)
    const visibleWeeks = [];
    allWeeks.forEach((wk) => {
      const hasAnyInMonthAfterStart = wk.slots.some((s) => s && !s.isOtherMonth && s.day >= effectiveStart);
      if (!hasAnyInMonthAfterStart) return;

      if (wk.slots.some(Boolean)) {
        visibleWeeks.push({
          weekNumber: wk.weekNumber,
          weekLabel: wk.weekLabel,
          slots: wk.slots
        });
      }
    });

    return visibleWeeks;
  }

  /**
   * Constrói lookup unificado de células dando prioridade ao mês dono de cada data (YYYY-MM).
   */
  function buildGlobalCellLookup(workbook, fallbackMonth) {
    const map = {};
    if (fallbackMonth && fallbackMonth.cells) {
      Object.keys(fallbackMonth.cells).forEach((dStr) => {
        map[dStr] = Object.assign({}, fallbackMonth.cells[dStr]);
      });
    }
    if (workbook && Array.isArray(workbook.months)) {
      workbook.months.forEach((m) => {
        Object.keys(m.cells || {}).forEach((dStr) => {
          const isHome = dStr.slice(0, 7) === m.key;
          if (!map[dStr] || isHome) {
            map[dStr] = Object.assign({}, map[dStr] || {}, m.cells[dStr]);
          }
        });
      });
    }
    return map;
  }

  function getSharedCell(workbook, month, dateStr, empId) {
    const homeKey = String(dateStr || '').slice(0, 7);
    if (workbook && Array.isArray(workbook.months)) {
      const homeMonth = workbook.months.find((m) => m.key === homeKey);
      if (homeMonth && homeMonth.cells && homeMonth.cells[dateStr] && homeMonth.cells[dateStr][empId]) {
        return homeMonth.cells[dateStr][empId];
      }
    }
    if (month && month.cells && month.cells[dateStr] && month.cells[dateStr][empId]) {
      return month.cells[dateStr][empId];
    }
    return undefined;
  }

  function setSharedCell(workbook, month, dateStr, empId, value) {
    const homeKey = String(dateStr || '').slice(0, 7);
    const homeMonth =
      workbook && Array.isArray(workbook.months)
        ? workbook.months.find((m) => m.key === homeKey)
        : null;
    const targetMonth = homeMonth || month;
    if (!targetMonth) return;

    if (!targetMonth.cells) targetMonth.cells = {};
    if (!value || value.type === 'empty') {
      if (targetMonth.cells[dateStr]) delete targetMonth.cells[dateStr][empId];
      if (month && month !== targetMonth && month.cells && month.cells[dateStr]) {
        delete month.cells[dateStr][empId];
      }
    } else {
      if (!targetMonth.cells[dateStr]) targetMonth.cells[dateStr] = {};
      targetMonth.cells[dateStr][empId] = value;
      if (month && month !== targetMonth && month.cells && month.cells[dateStr]) {
        delete month.cells[dateStr][empId];
      }
    }
  }

  /**
   * Ao criar um novo mês, puxa eventuais células preenchidas antecipadamente nas semanas cruzadas de outros meses.
   */
  function migrateSpilloverCellsToNewMonth(workbook, newMonth) {
    if (!workbook || !Array.isArray(workbook.months) || !newMonth) return;
    const prefix = `${newMonth.key}-`;
    if (!newMonth.cells) newMonth.cells = {};
    workbook.months.forEach((m) => {
      if (m === newMonth || !m.cells) return;
      Object.keys(m.cells).forEach((dStr) => {
        if (dStr.startsWith(prefix)) {
          if (!newMonth.cells[dStr]) newMonth.cells[dStr] = {};
          Object.assign(newMonth.cells[dStr], m.cells[dStr]);
          delete m.cells[dStr];
        }
      });
    });
  }

  /**
   * Converte HH:MM para minutos desde 00:00.
   */
  function parseTimeMin(hhmm) {
    const parts = String(hhmm || '00:00').split(':').map(Number);
    if (parts.length !== 2 || parts.some(isNaN)) return 0;
    return parts[0] * 60 + parts[1];
  }

  /**
   * Calcula a duração em minutos de um período (início -> fim).
   */
  function periodDurationMin(start, end) {
    const s = parseTimeMin(start);
    const e = parseTimeMin(end);
    if (e >= s) return e - s;
    return 24 * 60 - s + e;
  }

  /**
   * Retorna os horários (p1Start, p1End, p2Start, p2End) de um modelo ou célula.
   */
  function resolveShiftTimes(cell, shiftMap) {
    if (!cell || cell.type !== 'shift') return null;
    if (cell.shiftId && shiftMap[cell.shiftId]) {
      return shiftMap[cell.shiftId];
    }
    if (cell.p1Start && cell.p1End) {
      return cell;
    }
    return null;
  }

  /**
   * Calcula minutos reais trabalhados em uma célula.
   */
  function calculateCellMinutes(cell, shiftMap) {
    const times = resolveShiftTimes(cell, shiftMap);
    if (!times) return 0;
    const m1 = periodDurationMin(times.p1Start, times.p1End);
    const m2 = times.p2Start && times.p2End ? periodDurationMin(times.p2Start, times.p2End) : 0;
    return m1 + m2;
  }

  /**
   * Formata minutos em horas legíveis (ex.: 40 h, 38h30).
   */
  function formatMinutesAsHours(totalMinutes) {
    const mins = Math.round(totalMinutes || 0);
    const h = Math.floor(mins / 60);
    const rem = mins % 60;
    if (rem === 0) return `${h} h`;
    return `${h}h${String(rem).padStart(2, '0')}`;
  }

  /**
   * Calcula total de minutos reais trabalhados por um funcionário em um bloco semanal.
   */
  function calculateWeekRealMinutes(week, empId, cells, shiftMap) {
    let total = 0;
    week.slots.forEach((slot) => {
      if (!slot) return;
      const cell = cells[slot.dateStr] && cells[slot.dateStr][empId];
      total += calculateCellMinutes(cell, shiftMap);
    });
    return total;
  }

  /**
   * Cria mapa rápido de modelos de turno por ID.
   */
  function buildShiftMap(shiftModels) {
    const map = {};
    (shiftModels || []).forEach((s) => {
      map[s.id] = s;
    });
    return map;
  }

  /**
   * Cria conjunto de datas de feriado YYYY-MM-DD aplicáveis à cidade (se informada).
   */
  function buildHolidaySet(holidays, city) {
    const set = new Set();
    (holidays || []).forEach((h) => {
      if (!h || !h.dateStr) return;
      if (city && Holidays && !Holidays.holidayAppliesToCity(h, city)) return;
      set.add(h.dateStr);
    });
    return set;
  }

  /**
   * Preenche uma semana repetindo o padrão da semana anterior (ou do mês anterior se for a 1ª semana),
   * respeitando FOLGAs e FERIADOs.
   * Se `targetEmpId` for informado, preenche apenas aquele funcionário; senão, todos.
   */
  function fillWeekFromPrevious({ workbook, month, weekIdx, prevMonthLastWeek, prevMonthCells, employees, holidays, targetEmpId }) {
    const weeks = buildMonthWeeks(month.year, month.monthIndex, month.startDay);
    const targetWeek = weeks[weekIdx];
    if (!targetWeek) return 0;

    let sourceWeek = weekIdx > 0 ? weeks[weekIdx - 1] : prevMonthLastWeek;
    if (!sourceWeek) return 0;

    const globalCells = buildGlobalCellLookup(workbook, month);
    const sourceCells = weekIdx > 0 ? globalCells : (prevMonthCells || globalCells);
    const activeCity = Holidays && workbook ? Holidays.getActiveCity(workbook) : null;
    const holidaySet = buildHolidaySet(holidays, activeCity);
    const targetEmployees = targetEmpId ? employees.filter((e) => e.id === targetEmpId) : employees;
    let updatedCount = 0;

    targetEmployees.forEach((emp) => {
      // Descobre qual é o turno predominante do funcionário na semana anterior (fallback caso dia anterior tenha sido FERIADO)
      const shiftFreq = {};
      let hasSourceRoutine = false;
      sourceWeek.slots.forEach((sSlot) => {
        if (!sSlot) return;
        const c = (sourceCells[sSlot.dateStr] && sourceCells[sSlot.dateStr][emp.id]) || getSharedCell(workbook, month, sSlot.dateStr, emp.id);
        if (c && (c.type === 'shift' || c.type === 'folga')) {
          hasSourceRoutine = true;
        }
        if (c && c.type === 'shift' && c.shiftId) {
          shiftFreq[c.shiftId] = (shiftFreq[c.shiftId] || 0) + 1;
        }
      });
      const hasDefaultShift = Boolean(emp.defaultShiftId);
      const hasDefaultOff = emp.weeklyOffDow != null && emp.weeklyOffDow !== '';
      if (!hasSourceRoutine && !hasDefaultShift && !hasDefaultOff) {
        return; // Pula funcionário marcado como "Não definido" sem rotina na semana anterior
      }

      const fallbackShiftId =
        Object.keys(shiftFreq).sort((a, b) => shiftFreq[b] - shiftFreq[a])[0] || emp.defaultShiftId || '';

      targetWeek.slots.forEach((tSlot, colIdx) => {
        if (!tSlot || tSlot.isOtherMonth) return;

        // Se a data alvo é feriado cadastrado, marca FERIADO
        if (holidaySet.has(tSlot.dateStr)) {
          setSharedCell(workbook, month, tSlot.dateStr, emp.id, { type: 'feriado' });
          updatedCount++;
          return;
        }

        // Mantém FERIADO já marcado manualmente no destino
        const existingTarget = getSharedCell(workbook, month, tSlot.dateStr, emp.id);
        if (existingTarget && existingTarget.type === 'feriado') return;

        // Domingo na escala 5x2 é sempre FOLGA
        if (tSlot.dow === 0) {
          setSharedCell(workbook, month, tSlot.dateStr, emp.id, { type: 'folga' });
          updatedCount++;
          return;
        }

        const srcSlot = sourceWeek.slots[colIdx];
        const srcCell = srcSlot && ((sourceCells[srcSlot.dateStr] && sourceCells[srcSlot.dateStr][emp.id]) || getSharedCell(workbook, month, srcSlot.dateStr, emp.id));

        if (srcCell && srcCell.type === 'folga') {
          setSharedCell(workbook, month, tSlot.dateStr, emp.id, { type: 'folga' });
          updatedCount++;
        } else if (srcCell && srcCell.type === 'shift') {
          setSharedCell(workbook, month, tSlot.dateStr, emp.id, Object.assign({}, srcCell));
          updatedCount++;
        } else if (srcCell && srcCell.type === 'feriado') {
          // Na semana anterior foi feriado: usa a folga fixa do funcionário ou seu turno padrão
          if (hasDefaultOff && tSlot.dow === Number(emp.weeklyOffDow)) {
            setSharedCell(workbook, month, tSlot.dateStr, emp.id, { type: 'folga' });
            updatedCount++;
          } else if (fallbackShiftId) {
            setSharedCell(workbook, month, tSlot.dateStr, emp.id, { type: 'shift', shiftId: fallbackShiftId });
            updatedCount++;
          }
        }
      });
    });

    return updatedCount;
  }

  /**
   * Descobre a regra vigente na data sem criar dependência circular com EscalaLegal.
   */
  function getRuleByDateFallback(dateStr, legalConfig) {
    const cfg = legalConfig || (Const.createDefaultLegalConfig ? Const.createDefaultLegalConfig() : null);
    if (!cfg || !Array.isArray(cfg.periods) || cfg.periods.length === 0) {
      return { minRsrPerWeek: 2, weeklyLimitHours: 42, dailyLimitHours: 8 };
    }
    const sorted = [...cfg.periods].sort((a, b) =>
      String(a.effectiveFrom || '1900-01-01').localeCompare(String(b.effectiveFrom || '1900-01-01'))
    );
    let active = sorted[0];
    for (let i = 0; i < sorted.length; i++) {
      if (String(sorted[i].effectiveFrom || '1900-01-01') <= dateStr) {
        active = sorted[i];
      }
    }
    return active;
  }

  /**
   * Gera a escala completa do mês seguindo as regras 5x2 vigentes por data:
   * - Domingo sempre FOLGA (1 RSR até 15/12/2026; 2 RSR a partir de 16/12/2026)
   * - Feriados cadastrados marcados como FERIADO para todos
   * - Folga fixa semanal por funcionário (Seg–Sáb) quando mínimo de RSR >= 2
   * - Regimes especiais (12x36 / revezamento 6h) não recebem regra 5x2 automática
   */
  function generateMonth5x2({ workbook, month, employees, shiftModels, holidays, legalConfig, scope }) {
    const weeks = buildMonthWeeks(month.year, month.monthIndex, month.startDay);
    const activeCity = Holidays && workbook ? Holidays.getActiveCity(workbook) : null;
    const holidaySet = buildHolidaySet(holidays, activeCity);
    const defaultShiftFallback = shiftModels[0] ? shiftModels[0].id : null;
    let filledCount = 0;
    const warnings = [];

    employees.forEach((emp) => {
      if (emp.regime === '12x36' || emp.regime === 'revezamento_6h') {
        warnings.push(`${emp.name} (${emp.regime === '12x36' ? '12x36' : 'Revezamento 6h'}): regime especial — escala 5x2 não aplicada automaticamente.`);
      }
    });

    weeks.forEach((wk) => {
      const activeSlots = wk.slots.filter(Boolean);
      const refDate = activeSlots[activeSlots.length - 1] ? activeSlots[activeSlots.length - 1].dateStr : '';
      const weekRule = getRuleByDateFallback(refDate, legalConfig);
      const minRsr = Number(weekRule.minRsrPerWeek) || 1;

      wk.slots.forEach((slot) => {
        if (!slot || slot.isOtherMonth) return;

        employees.forEach((emp) => {
          const existing = getSharedCell(workbook, month, slot.dateStr, emp.id);
          const isEmpty = !existing || existing.type === 'empty';

          if (holidaySet.has(slot.dateStr)) {
            // Nunca apaga turno colocado manualmente pelo usuário no feriado (gera alerta "feriado trabalhado")
            if (existing && existing.type === 'shift') {
              return;
            }
            if (scope === 'all' || isEmpty) {
              setSharedCell(workbook, month, slot.dateStr, emp.id, { type: 'feriado' });
              filledCount++;
            }
            return;
          }

          if (emp.regime === '12x36' || emp.regime === 'revezamento_6h') {
            return;
          }

          if (scope !== 'all' && !isEmpty) {
            return;
          }

          const hasFixedOff = emp.weeklyOffDow != null && emp.weeklyOffDow !== '';
          const isWeeklyOff = slot.dow === 0 || (minRsr >= 2 && hasFixedOff && slot.dow === Number(emp.weeklyOffDow));
          if (isWeeklyOff) {
            setSharedCell(workbook, month, slot.dateStr, emp.id, { type: 'folga' });
            filledCount++;
          } else {
            const shiftId = emp.defaultShiftId || defaultShiftFallback;
            if (shiftId) {
              setSharedCell(workbook, month, slot.dateStr, emp.id, { type: 'shift', shiftId });
              filledCount++;
            }
          }
        });
      });

      // Se a folga fixa caiu em FERIADO, garante uma folga compensatória na semana
      if (minRsr >= 2 && activeSlots.length >= 2) {
        employees.forEach((emp) => {
          if (emp.regime === '12x36' || emp.regime === 'revezamento_6h') return;
          let folgas = 0;
          let offHitHoliday = false;
          activeSlots.forEach((s) => {
            const c = getSharedCell(workbook, month, s.dateStr, emp.id);
            if (c && c.type === 'folga') folgas++;
            if (s.dow === Number(emp.weeklyOffDow) && holidaySet.has(s.dateStr)) offHitHoliday = true;
          });

          if (offHitHoliday && folgas < minRsr) {
            const candidate = activeSlots.find((s) => {
              if (s.isOtherMonth || s.dow === 0 || holidaySet.has(s.dateStr)) return false;
              const c = getSharedCell(workbook, month, s.dateStr, emp.id);
              return c && c.type === 'shift';
            });
            if (candidate) {
              setSharedCell(workbook, month, candidate.dateStr, emp.id, { type: 'folga' });
            }
          }
        });
      }
    });

    return { filledCount, warnings };
  }

  /**
   * Retorna um Set com as datas (`YYYY-MM-DD`) em que pelo menos um funcionário possui célula preenchida.
   * Dias fora desse conjunto ficam fora do período preenchido e não geram falsos alertas.
   */
  function getFilledDateSet(slots, employees, globalCells) {
    const filled = new Set();
    const emps = employees || [];
    const cells = globalCells || {};
    (slots || []).forEach((slot) => {
      if (!slot) return;
      const dayCells = cells[slot.dateStr];
      if (!dayCells) return;
      const hasAny = emps.some((e) => {
        const c = dayCells[e.id];
        return c && c.type && c.type !== 'empty';
      });
      if (hasAny) filled.add(slot.dateStr);
    });
    return filled;
  }

  /**
   * Analisa o mês atual e produz todos os alertas visuais:
   * 1) Dia sem funcionário escalado (apenas dentro do período preenchido)
   * 2) Funcionário com mais de 6 dias seguidos de trabalho
   * 3) Semana sem folga
   * 4) Dia útil vazio (apenas dentro do período preenchido)
   */
  function analyzeMonthAlerts(month, employees, shiftModels, holidays, workbook) {
    const weeks = buildMonthWeeks(month.year, month.monthIndex, month.startDay);
    const activeCity = Holidays && workbook ? Holidays.getActiveCity(workbook) : null;
    const holidaySet = buildHolidaySet(holidays, activeCity);
    const globalCells = buildGlobalCellLookup(workbook, month);
    const allSlots = [];
    weeks.forEach((w) => {
      w.slots.forEach((s) => {
        if (s) allSlots.push(s);
      });
    });

    const filledDateSet = getFilledDateSet(allSlots, employees, globalCells);
    const noStaffDays = [];
    const consecutiveAlerts = [];
    const noOffWeekAlerts = [];
    const emptyWorkdayCells = [];
    const cellAlertMap = {}; // `${dateStr}|${empId}` -> [mensagens]

    function flagCell(dateStr, empId, msg) {
      const k = `${dateStr}|${empId}`;
      if (!cellAlertMap[k]) cellAlertMap[k] = [];
      if (!cellAlertMap[k].includes(msg)) cellAlertMap[k].push(msg);
    }

    // 1) Dia sem funcionário escalado & 4) Dia útil vazio (somente dentro do período preenchido)
    if (filledDateSet.size > 0) {
      allSlots.forEach((slot) => {
        if (!filledDateSet.has(slot.dateStr)) return;
        const dayCells = globalCells[slot.dateStr] || {};
        const isHoliday =
          holidaySet.has(slot.dateStr) ||
          employees.some((e) => dayCells[e.id] && dayCells[e.id].type === 'feriado');
        const isSunday = slot.dow === 0;

        if (!isSunday && !isHoliday) {
          let workersToday = 0;
          employees.forEach((emp) => {
            const c = dayCells[emp.id];
            if (c && c.type === 'shift') {
              workersToday++;
            } else if (!c || c.type === 'empty') {
              emptyWorkdayCells.push({
                dateStr: slot.dateStr,
                shortLabel: slot.shortLabel,
                empId: emp.id,
                empName: emp.name
              });
            }
          });

          if (workersToday === 0 && employees.length > 0) {
            noStaffDays.push({
              dateStr: slot.dateStr,
              shortLabel: slot.shortLabel,
              message: `Dia ${slot.shortLabel} sem nenhum funcionário escalado.`
            });
          }
        }
      });
    }

    // 2) Funcionário com mais de 6 dias seguidos
    employees.forEach((emp) => {
      let streak = [];
      for (let i = 0; i <= allSlots.length; i++) {
        const slot = allSlots[i];
        const cell = slot && globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
        if (slot && cell && cell.type === 'shift') {
          streak.push(slot);
        } else {
          if (streak.length > 6) {
            const first = streak[0].shortLabel;
            const last = streak[streak.length - 1].shortLabel;
            const msg = `${emp.name} com ${streak.length} dias seguidos (${first} a ${last}).`;
            consecutiveAlerts.push({ empId: emp.id, empName: emp.name, count: streak.length, message: msg });
            streak.forEach((s) => flagCell(s.dateStr, emp.id, `${streak.length} dias seguidos sem folga`));
          }
          streak = [];
        }
      }
    });

    // 3) Semana sem folga (verifica semanas onde todos os dias ativos estão preenchidos ou >= 6 dias trabalhados)
    weeks.forEach((wk) => {
      const activeSlots = wk.slots.filter(Boolean);
      if (activeSlots.length < 5) return;

      employees.forEach((emp) => {
        let shiftDays = 0;
        let folgaDays = 0;
        let emptyDays = 0;
        activeSlots.forEach((slot) => {
          const c = globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
          if (!c || c.type === 'empty') emptyDays++;
          else if (c.type === 'folga') folgaDays++;
          else if (c.type === 'shift') shiftDays++;
        });

        // Alerta se trabalhou todos os dias preenchidos da semana sem nenhuma FOLGA (quando semana completa ou >= 6 turnos)
        if ((emptyDays === 0 && folgaDays === 0 && shiftDays > 0) || shiftDays >= 6 && folgaDays === 0) {
          const msg = `${emp.name} está sem FOLGA na ${wk.weekLabel}.`;
          noOffWeekAlerts.push({ empId: emp.id, weekLabel: wk.weekLabel, message: msg });
          activeSlots.forEach((s) => {
            const c = globalCells[s.dateStr] && globalCells[s.dateStr][emp.id];
            if (c && c.type === 'shift') flagCell(s.dateStr, emp.id, `Sem folga na ${wk.weekLabel}`);
          });
        }
      });
    });

    return {
      noStaffDays,
      consecutiveAlerts,
      noOffWeekAlerts,
      emptyWorkdayCells,
      cellAlertMap,
      totalAlerts: noStaffDays.length + consecutiveAlerts.length + noOffWeekAlerts.length + emptyWorkdayCells.length
    };
  }

  /**
   * Pré-configura todos os domingos vazios como FOLGA para toda a equipe (loja fechada aos domingos).
   */
  function ensureSundayOffForAll(workbook) {
    if (!workbook || (workbook.legalConfig && workbook.legalConfig.storeClosedSundays === false)) {
      return 0;
    }
    const activeCity = Holidays ? Holidays.getActiveCity(workbook) : null;
    const holidaySet = buildHolidaySet(workbook.holidays || [], activeCity);
    let count = 0;

    (workbook.months || []).forEach((month) => {
      const weeks = buildMonthWeeks(month.year, month.monthIndex, month.startDay);
      weeks.forEach((wk) => {
        wk.slots.forEach((slot) => {
          if (!slot || slot.isOtherMonth || slot.dow !== 0 || holidaySet.has(slot.dateStr)) return;
          (workbook.employees || []).forEach((emp) => {
            const cur = getSharedCell(workbook, month, slot.dateStr, emp.id);
            if (!cur || cur.type === 'empty') {
              setSharedCell(workbook, month, slot.dateStr, emp.id, { type: 'folga' });
              count++;
            }
          });
        });
      });
    });

    return count;
  }

  const exported = {
    toDateStr,
    parseDateStr,
    formatShortDate,
    formatBrDate,
    buildMonthWeeks,
    buildGlobalCellLookup,
    getSharedCell,
    setSharedCell,
    migrateSpilloverCellsToNewMonth,
    periodDurationMin,
    resolveShiftTimes,
    calculateCellMinutes,
    formatMinutesAsHours,
    calculateWeekRealMinutes,
    buildShiftMap,
    buildHolidaySet,
    getFilledDateSet,
    fillWeekFromPrevious,
    generateMonth5x2,
    analyzeMonthAlerts,
    ensureSundayOffForAll
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaScheduler = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
