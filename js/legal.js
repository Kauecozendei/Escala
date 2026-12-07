/**
 * Motor de Conformidade Legal (EC 141/2026, Decreto 13.173/2026, Portaria MTE 2.041/2026,
 * decisão cautelar do STF nas ADIs 8041/8042 e regras da CLT).
 * Sem dependências de DOM — compatível com navegador e Node.js.
 */
(function (root) {
  'use strict';

  const Const =
    typeof module !== 'undefined' && module.exports
      ? require('./constants.js')
      : root.EscalaConst;

  const Scheduler =
    typeof module !== 'undefined' && module.exports
      ? require('./scheduler.js')
      : root.EscalaScheduler;

  const Holidays =
    typeof module !== 'undefined' && module.exports
      ? require('./holidays.js')
      : root.EscalaHolidays;

  function ensureLegalConfig(rawConfig) {
    const def = Const.createDefaultLegalConfig();
    if (!rawConfig || typeof rawConfig !== 'object') return def;
    return Object.assign({}, def, rawConfig, {
      periods: Array.isArray(rawConfig.periods) && rawConfig.periods.length > 0 ? rawConfig.periods : def.periods,
      sources: Array.isArray(rawConfig.sources) && rawConfig.sources.length > 0 ? rawConfig.sources : def.sources
    });
  }

  /**
   * Retorna a regra vigente na data `dateStr` (YYYY-MM-DD) com base na tabela de vigências.
   */
  function getRuleForDate(dateStr, legalConfig) {
    const cfg = ensureLegalConfig(legalConfig);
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
   * Calcula o limite semanal efetivo considerando a jornada contratual do funcionário.
   * Contratos <= 40h não sofrem redução proporcional na transição.
   */
  function getEffectiveWeeklyLimit(emp, rule) {
    const ruleLimit = Number(rule.weeklyLimitHours) || 44;
    const contract =
      emp.contractHours != null && !isNaN(Number(emp.contractHours))
        ? Number(emp.contractHours)
        : emp.informedHours != null && !isNaN(Number(emp.informedHours))
          ? Number(emp.informedHours)
          : 42;

    if (contract <= 40) {
      return contract;
    }
    return Math.min(ruleLimit, contract);
  }

  /**
   * Retorna os limites diários (em minutos) para a data, aplicando tolerância STF (8h24) quando configurada.
   */
  function getDailyLimitInfo(dateStr, legalConfig) {
    const cfg = ensureLegalConfig(legalConfig);
    const rule = getRuleForDate(dateStr, cfg);
    const baseMin = (Number(rule.dailyLimitHours) || 8) * 60;
    const isTransition = Boolean(rule.isTransition42h) || Number(rule.weeklyLimitHours) === 42;

    if (cfg.useStfTolerance && isTransition) {
      const stfMin = Number(cfg.stfToleranceMinutes) || 504; // 8h24
      return {
        baseDailyMinutes: baseMin,
        maxDailyNoOtMinutes: Math.max(baseMin, stfMin),
        isStfToleranceActive: true,
        rule
      };
    }
    return {
      baseDailyMinutes: baseMin,
      maxDailyNoOtMinutes: baseMin,
      isStfToleranceActive: false,
      rule
    };
  }

  /**
   * Adiciona N dias a um dateStr YYYY-MM-DD.
   */
  function addDays(dateStr, delta) {
    const [y, m, d] = dateStr.split('-').map(Number);
    const dt = new Date(y, m - 1, d + delta);
    return Scheduler.toDateStr(dt.getFullYear(), dt.getMonth(), dt.getDate());
  }

  /**
   * Constrói um lookup global de células across todos os meses do workbook (para fronteiras entre meses).
   */
  function buildGlobalCellLookup(workbook) {
    const map = {}; // dateStr -> { empId -> cell }
    (workbook.months || []).forEach((m) => {
      Object.keys(m.cells || {}).forEach((dStr) => {
        map[dStr] = m.cells[dStr];
      });
    });
    return map;
  }

  /**
   * Calcula o intervalo intrajornada (em minutos) entre período 1 e período 2.
   */
  function getIntraIntervalMinutes(times) {
    if (!times || !times.p2Start || !times.p2End) return 0;
    const end1 = Scheduler.parseTimeMin ? parseMin(times.p1End) : parseMin(times.p1End);
    const start2 = parseMin(times.p2Start);
    if (start2 >= end1) return start2 - end1;
    return 24 * 60 - end1 + start2;
  }

  function parseMin(hhmm) {
    const [h, m] = String(hhmm || '00:00').split(':').map(Number);
    if (isNaN(h) || isNaN(m)) return 0;
    return h * 60 + m;
  }

  /**
   * Retorna minuto de início e minuto de término real da jornada no dia (para checar 11h interjornada).
   */
  function getDayBoundsMinutes(times) {
    if (!times) return null;
    const startMin = parseMin(times.p1Start);
    let endMin;
    if (times.p2Start && times.p2End) {
      const e1 = parseMin(times.p1End);
      const s2 = parseMin(times.p2Start);
      const e2 = parseMin(times.p2End);
      endMin = e2;
      if (s2 < e1 || e2 < startMin) {
        endMin += 24 * 60;
      }
    } else {
      endMin = parseMin(times.p1End);
      if (endMin < startMin) endMin += 24 * 60;
    }
    return { startMin, endMin };
  }

  /**
   * Função única que determina o status de conformidade de um funcionário em uma semana:
   * - 'no_data': nenhuma célula preenchida na semana
   * - 'danger': ao menos 1 violação legal (Fora da regra)
   * - 'warn': ao menos 1 ponto de atenção real (Atenção)
   * - 'incomplete': sem violações/atenções, mas com dias úteis vazios no período preenchido
   * - 'ok': semana completa e em conformidade
   */
  function resolveEmployeeWeekStatus({ empHasAnyCellInWeek, hasDanger, hasWarn, emptyInFilledCount }) {
    if (!empHasAnyCellInWeek) return 'no_data';
    if (hasDanger) return 'danger';
    if (hasWarn) return 'warn';
    if (emptyInFilledCount > 0) return 'incomplete';
    return 'ok';
  }

  /**
   * Executa validação legal completa para o mês ativo.
   */
  function validateMonthCompliance(month, workbook) {
    const cfg = ensureLegalConfig(workbook.legalConfig);
    const employees = workbook.employees || [];
    const shiftMap = Scheduler.buildShiftMap(workbook.shiftModels || []);
    const activeCity = Holidays ? Holidays.getActiveCity(workbook) : null;
    const holidaySet = Scheduler.buildHolidaySet(workbook.holidays || [], activeCity);
    const globalCells = Scheduler.buildGlobalCellLookup(workbook, month);
    const weeks = Scheduler.buildMonthWeeks(month.year, month.monthIndex, month.startDay);

    const alerts = []; // { severity: 'danger'|'warn'|'info', rule, dateStr, weekLabel, empId, empName, message }
    const cellAlerts = {}; // `${dateStr}|${empId}` -> [{ severity, message }]
    const weeklyMatrix = {}; // `${weekNumber}|${empId}` -> objeto de resumo da semana

    function addCellAlert(dateStr, empId, severity, message) {
      const k = `${dateStr}|${empId}`;
      if (!cellAlerts[k]) cellAlerts[k] = [];
      if (!cellAlerts[k].some((x) => x.message === message)) {
        cellAlerts[k].push({ severity, message });
      }
    }

    function pushAlert(item) {
      alerts.push(item);
      if (item.dateStr && item.empId) {
        addCellAlert(item.dateStr, item.empId, item.severity, item.message);
      }
    }

    // Todos os dias visíveis do mês (em ordem cronológica)
    const monthSlots = [];
    weeks.forEach((wk) => {
      wk.slots.forEach((s) => {
        if (s) monthSlots.push({ slot: s, week: wk });
      });
    });

    const filledDateSet = Scheduler.getFilledDateSet(
      monthSlots.map((x) => x.slot),
      employees,
      globalCells
    );

    // 1) Checa dias do mês dentro do período preenchido sem nenhum funcionário escalado
    monthSlots.forEach(({ slot, week }) => {
      if (!filledDateSet.has(slot.dateStr)) return;
      const dayCells = globalCells[slot.dateStr] || {};
      const isHoliday =
        holidaySet.has(slot.dateStr) ||
        employees.some((e) => dayCells[e.id] && dayCells[e.id].type === 'feriado');
      if (slot.dow !== 0 && !isHoliday) {
        const workedToday = employees.filter((e) => dayCells[e.id] && dayCells[e.id].type === 'shift').length;
        if (workedToday === 0 && employees.length > 0) {
          pushAlert({
            severity: 'danger',
            rule: 'Cobertura mínima',
            dateStr: slot.dateStr,
            weekLabel: week.weekLabel,
            empId: null,
            empName: 'Equipe',
            message: `Dia ${slot.shortLabel} (${week.weekLabel}) sem nenhum funcionário escalado.`
          });
        }
      }
    });

    // 2) Validação por funcionário
    employees.forEach((emp) => {
      const regime = emp.regime || 'normal_5x2';
      const isSpecialRegime = regime === '12x36' || regime === 'revezamento_6h';

      if (isSpecialRegime) {
        const regLabel = regime === '12x36' ? '12x36' : 'Revezamento ininterrupto (6h)';
        pushAlert({
          severity: 'warn',
          rule: `Regime especial (${regLabel})`,
          dateStr: monthSlots[0] ? monthSlots[0].slot.dateStr : '',
          weekLabel: 'Mês inteiro',
          empId: emp.id,
          empName: emp.name,
          message: `${emp.name} (${regLabel}) — regime especial: confira a convenção coletiva e a regra de compensação ou hora extra pela média mensal.`
        });
      }

      // A) Sequência de dias seguidos (olhando até 10 dias antes do 1º dia visível para pegar fronteira entre meses)
      let streak = [];
      if (monthSlots.length > 0) {
        const firstDate = monthSlots[0].slot.dateStr;
        const preStreak = [];
        for (let back = 1; back <= 10; back++) {
          const prevDate = addDays(firstDate, -back);
          const prevCell = globalCells[prevDate] && globalCells[prevDate][emp.id];
          if (prevCell && prevCell.type === 'shift') {
            preStreak.unshift({ dateStr: prevDate, shortLabel: Scheduler.formatShortDate(prevDate), inMonth: false });
          } else {
            break;
          }
        }
        streak = preStreak;
      }

      monthSlots.forEach(({ slot, week }, idx) => {
        const cell = globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
        if (cell && cell.type === 'shift') {
          streak.push({ dateStr: slot.dateStr, shortLabel: slot.shortLabel, inMonth: true, weekLabel: week.weekLabel });
        } else {
          if (!isSpecialRegime && streak.length > Number(cfg.maxConsecutiveDays || 6)) {
            const first = streak[0].shortLabel;
            const last = streak[streak.length - 1].shortLabel;
            const msg = `${emp.name}: ${streak.length} dias consecutivos de trabalho (${first} a ${last}), acima do limite de ${cfg.maxConsecutiveDays} dias.`;
            pushAlert({
              severity: 'danger',
              rule: 'Máximo de dias consecutivos (RSR)',
              dateStr: streak[streak.length - 1].dateStr,
              weekLabel: streak[streak.length - 1].weekLabel || '',
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
            streak.filter((x) => x.inMonth).forEach((x) => addCellAlert(x.dateStr, emp.id, 'danger', msg));
          }
          streak = [];
        }

        // Checa no último dia do mês também
        if (idx === monthSlots.length - 1 && !isSpecialRegime && streak.length > Number(cfg.maxConsecutiveDays || 6)) {
          const first = streak[0].shortLabel;
          const last = streak[streak.length - 1].shortLabel;
          const msg = `${emp.name}: ${streak.length} dias consecutivos de trabalho (${first} a ${last}), acima do limite de ${cfg.maxConsecutiveDays} dias.`;
          pushAlert({
            severity: 'danger',
            rule: 'Máximo de dias consecutivos (RSR)',
            dateStr: streak[streak.length - 1].dateStr,
            weekLabel: streak[streak.length - 1].weekLabel || '',
            empId: emp.id,
            empName: emp.name,
            message: msg
          });
          streak.filter((x) => x.inMonth).forEach((x) => addCellAlert(x.dateStr, emp.id, 'danger', msg));
        }

        // B) Validações diárias (jornada diária, tolerância STF, intrajornada, interjornada 11h, trabalho em RSR)
        if (!isSpecialRegime && cell && cell.type === 'shift') {
          const times = Scheduler.resolveShiftTimes(cell, shiftMap);
          const dayMin = Scheduler.calculateCellMinutes(cell, shiftMap);
          const dailyInfo = getDailyLimitInfo(slot.dateStr, cfg);

          if (dayMin > dailyInfo.maxDailyNoOtMinutes) {
            const msg = `${emp.name} em ${slot.shortLabel}: jornada de ${Scheduler.formatMinutesAsHours(dayMin)} ultrapassa o limite diário de ${Scheduler.formatMinutesAsHours(dailyInfo.maxDailyNoOtMinutes)} (hora extra diária estimada).`;
            pushAlert({
              severity: 'danger',
              rule: 'Limite diário de jornada',
              dateStr: slot.dateStr,
              weekLabel: week.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          } else if (dailyInfo.isStfToleranceActive && dayMin > dailyInfo.baseDailyMinutes) {
            const msg = `${emp.name} em ${slot.shortLabel}: jornada de ${Scheduler.formatMinutesAsHours(dayMin)} usa tolerância STF (até 8h24) — decisão provisória, pode mudar.`;
            pushAlert({
              severity: 'warn',
              rule: 'Tolerância provisória STF (ADIs 8041/8042)',
              dateStr: slot.dateStr,
              weekLabel: week.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }

          // Intervalo intrajornada (>= 1h quando > 6h)
          if (dayMin > 360) {
            const intraMin = getIntraIntervalMinutes(times);
            const reqIntra = Number(cfg.minIntraIntervalMinutes) || 60;
            if (intraMin < reqIntra) {
              const msg = `${emp.name} em ${slot.shortLabel}: intervalo intrajornada de ${intraMin} min é menor que ${reqIntra} min para jornada acima de 6h (CLT art. 71).`;
              pushAlert({
                severity: 'danger',
                rule: 'Intervalo intrajornada (CLT)',
                dateStr: slot.dateStr,
                weekLabel: week.weekLabel,
                empId: emp.id,
                empName: emp.name,
                message: msg
              });
            }
          }

          // Intervalo interjornada (>= 11h entre fim de hoje e início de amanhã)
          const nextDateStr = addDays(slot.dateStr, 1);
          const nextCell = globalCells[nextDateStr] && globalCells[nextDateStr][emp.id];
          if (nextCell && nextCell.type === 'shift') {
            const todayBounds = getDayBoundsMinutes(times);
            const nextTimes = Scheduler.resolveShiftTimes(nextCell, shiftMap);
            const nextBounds = getDayBoundsMinutes(nextTimes);
            if (todayBounds && nextBounds) {
              const gapMin = 24 * 60 + nextBounds.startMin - todayBounds.endMin;
              const minInterMin = (Number(cfg.minInterIntervalHours) || 11) * 60;
              if (gapMin < minInterMin) {
                const msg = `${emp.name} (${slot.shortLabel} → ${Scheduler.formatShortDate(nextDateStr)}): descanso entre jornadas de ${Scheduler.formatMinutesAsHours(gapMin)}, menor que ${cfg.minInterIntervalHours}h (CLT art. 66).`;
                pushAlert({
                  severity: 'danger',
                  rule: 'Intervalo interjornada 11h (CLT)',
                  dateStr: slot.dateStr,
                  weekLabel: week.weekLabel,
                  empId: emp.id,
                  empName: emp.name,
                  message: msg
                });
              }
            }
          }

          // Trabalho em dia marcado como FOLGA/RSR
          if (cell.workedOnRsr) {
            const msg = `${emp.name} em ${slot.shortLabel}: trabalho em dia marcado como FOLGA/RSR — pagamento em dobro, salvo folga compensatória na mesma semana.`;
            pushAlert({
              severity: 'danger',
              rule: 'Trabalho em FOLGA/RSR',
              dateStr: slot.dateStr,
              weekLabel: week.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }

          // Feriado trabalhado (turno mantido manualmente em dia de feriado)
          if (holidaySet.has(slot.dateStr)) {
            const holObj = Holidays ? Holidays.getHolidayForDate(slot.dateStr, workbook.holidays, activeCity) : null;
            const holLabel = holObj ? `${holObj.name} (${holObj.scope})` : 'Feriado';
            const msg = `${emp.name} em ${slot.shortLabel}: feriado trabalhado (${holLabel}) — verifique pagamento em dobro ou folga compensatória.`;
            pushAlert({
              severity: 'danger',
              rule: 'Feriado trabalhado',
              dateStr: slot.dateStr,
              weekLabel: week.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }
        }
      });

      // C) Avaliação semanal (para a matriz do Painel de Conformidade)
      let weeksWithoutSunday = 0;
      let totalRsrInMonth = 0;
      let completeWeeksCount = 0;

      weeks.forEach((wk) => {
        // Descobre a segunda-feira real da semana calendário deste bloco
        const firstValidIdx = wk.slots.findIndex(Boolean);
        const firstSlot = wk.slots[firstValidIdx];
        const mondayDateStr = addDays(firstSlot.dateStr, -firstValidIdx);

        // Coleta os 7 dias da semana calendário real (olhando meses vizinhos se parcial na borda do mês)
        const fullWeekDates = [];
        for (let offset = 0; offset < 7; offset++) {
          fullWeekDates.push(addDays(mondayDateStr, offset));
        }

        // Regra vigente na semana: usa a data de referência do fim da semana (ou último dia ativo no bloco)
        const activeBlockSlots = wk.slots.filter(Boolean);
        const refDateStr = activeBlockSlots[activeBlockSlots.length - 1].dateStr;
        const weekRule = getRuleForDate(refDateStr, cfg);
        const effectiveLimitHours = getEffectiveWeeklyLimit(emp, weekRule);
        const minRsrRequired = Number(weekRule.minRsrPerWeek) || 1;

        // Soma horas no bloco visível e na semana calendário completa
        let visibleMinutes = 0;
        let fullWeekMinutes = 0;
        let folgaCountFull = 0;
        let holidayCountFull = 0;
        let shiftCountFull = 0;
        let emptyCountFull = 0;
        let availableCalendarDays = 0;
        let maxStreakInWeek = 0;
        let curStreak = 0;

        let empHasAnyCellInWeek = false;
        fullWeekDates.forEach((dStr, colIdx) => {
          const c = globalCells[dStr] && globalCells[dStr][emp.id];
          const inFilledPeriod = filledDateSet.has(dStr);
          if (inFilledPeriod) availableCalendarDays++;

          if (c && c.type && c.type !== 'empty') empHasAnyCellInWeek = true;

          if (c && c.type === 'shift') {
            const m = Scheduler.calculateCellMinutes(c, shiftMap);
            fullWeekMinutes += m;
            if (wk.slots[colIdx] && wk.slots[colIdx].dateStr === dStr) visibleMinutes += m;
            shiftCountFull++;
            curStreak++;
            if (curStreak > maxStreakInWeek) maxStreakInWeek = curStreak;
          } else {
            curStreak = 0;
            if (c && c.type === 'folga') folgaCountFull++;
            else if (c && c.type === 'feriado') holidayCountFull++;
            else if (inFilledPeriod) emptyCountFull++;
          }
        });

        // Feriado nunca substitui o repouso semanal (RSR)
        const rsrCount = folgaCountFull;

        const sundayDateStr = fullWeekDates[6];
        const sundayCell = globalCells[sundayDateStr] && globalCells[sundayDateStr][emp.id];
        const hasSundayOff = Boolean(sundayCell && sundayCell.type === 'folga');
        const workedSunday = Boolean(sundayCell && sundayCell.type === 'shift');

        if (!isSpecialRegime && empHasAnyCellInWeek && sundayCell && sundayCell.type !== 'empty') {
          if (hasSundayOff) {
            weeksWithoutSunday = 0;
          } else if (workedSunday) {
            weeksWithoutSunday++;
          }
        }

        const weekMessages = [];
        let hasDanger = false;
        let hasWarn = false;

        if (!empHasAnyCellInWeek) {
          weekMessages.push('Sem lançamentos na semana.');
        } else if (isSpecialRegime) {
          hasWarn = true;
          weekMessages.push('Regime especial: conferir convenção coletiva (sem validação 5x2).');
        } else {
          // 1. Limite semanal de horas
          const limitMin = effectiveLimitHours * 60;
          const evalMinutes = availableCalendarDays === 7 ? fullWeekMinutes : visibleMinutes;
          if (evalMinutes > limitMin) {
            const extraMin = evalMinutes - limitMin;
            const msg = `${emp.name} (${wk.weekLabel}): hora extra estimada de ${Scheduler.formatMinutesAsHours(extraMin)} (real ${Scheduler.formatMinutesAsHours(evalMinutes)} > limite ${effectiveLimitHours}h).`;
            hasDanger = true;
            weekMessages.push(msg);
            pushAlert({
              severity: 'danger',
              rule: 'Limite semanal de horas',
              dateStr: refDateStr,
              weekLabel: wk.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }

          // 2. Trabalho no domingo / folga fixa sem folga compensatória na mesma semana
          const offDow = emp.weeklyOffDow != null && emp.weeklyOffDow !== '' ? Number(emp.weeklyOffDow) : -1;
          activeBlockSlots.forEach((slot) => {
            const c = globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
            if (c && c.type === 'shift' && !c.workedOnRsr && (slot.dow === 0 || (offDow >= 0 && slot.dow === offDow))) {
              if (rsrCount < minRsrRequired) {
                const msg = `${emp.name} trabalhou em dia previsto de folga (${slot.shortLabel}) sem folga compensatória na ${wk.weekLabel}: pagamento em dobro, salvo folga compensatória na mesma semana.`;
                hasDanger = true;
                weekMessages.push(msg);
                pushAlert({
                  severity: 'danger',
                  rule: 'Trabalho em FOLGA/RSR sem compensação',
                  dateStr: slot.dateStr,
                  weekLabel: wk.weekLabel,
                  empId: emp.id,
                  empName: emp.name,
                  message: msg
                });
              }
            }
          });

          // 3. Quantidade de RSR na semana
          const weekFullyKnown = availableCalendarDays === 7 && emptyCountFull === 0;
          if (weekFullyKnown || shiftCountFull > 0) {
            if (weekFullyKnown) {
              totalRsrInMonth += rsrCount;
              completeWeeksCount++;
            }

            if (cfg.compensatoryCollectiveAgreement) {
              if (weekFullyKnown && folgaCountFull < 1) {
                const msg = `${emp.name} (${wk.weekLabel}): regime compensatório exige ao menos 1 folga dentro de cada semana.`;
                hasDanger = true;
                weekMessages.push(msg);
                pushAlert({
                  severity: 'danger',
                  rule: 'Regime compensatório (mín. 1 folga/semana)',
                  dateStr: refDateStr,
                  weekLabel: wk.weekLabel,
                  empId: emp.id,
                  empName: emp.name,
                  message: msg
                });
              }
            } else if ((weekFullyKnown && rsrCount < minRsrRequired) || shiftCountFull > 7 - minRsrRequired) {
              const msg = `${emp.name} (${wk.weekLabel}): apenas ${rsrCount} RSR (exigido: ${minRsrRequired} RSR a partir de ${Scheduler.formatBrDate(weekRule.effectiveFrom)}).`;
              hasDanger = true;
              weekMessages.push(msg);
              pushAlert({
                severity: 'danger',
                rule: 'Mínimo de RSR semanal',
                dateStr: refDateStr,
                weekLabel: wk.weekLabel,
                empId: emp.id,
                empName: emp.name,
                message: msg
              });
            }
          }

          // Ponto de atenção real: horas abaixo do informado em semana completa (sem feriado)
          const overrideKey = `${wk.weekNumber}|${emp.id}`;
          const informedHours =
            month.weekInformedHours && month.weekInformedHours[overrideKey] != null
              ? Number(month.weekInformedHours[overrideKey])
              : Number(emp.informedHours != null ? emp.informedHours : 42);
          if (weekFullyKnown && holidayCountFull === 0 && informedHours > 0 && evalMinutes < informedHours * 60) {
            const msg = `${emp.name} (${wk.weekLabel}): carga real de ${Scheduler.formatMinutesAsHours(evalMinutes)} abaixo do informado (${informedHours}h).`;
            hasWarn = true;
            weekMessages.push(msg);
            pushAlert({
              severity: 'warn',
              rule: 'Carga abaixo do informado',
              dateStr: refDateStr,
              weekLabel: wk.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }

          if (holidayCountFull > 0 && weekMessages.length === 0) {
            weekMessages.push('Semana com feriado (feriado não substitui o RSR).');
          }

          // 4. Regra do domingo (Setor + Rodízio quinzenal)
          if (emp.biweeklySunday && weeksWithoutSunday >= 2) {
            const msg = `${emp.name} (${wk.weekLabel}): rodízio dominical quinzenal exige domingo de folga ao menos a cada 15 dias (${weeksWithoutSunday} domingos seguidos trabalhando).`;
            hasDanger = true;
            weekMessages.push(msg);
            pushAlert({
              severity: 'danger',
              rule: 'Rodízio dominical quinzenal',
              dateStr: sundayDateStr,
              weekLabel: wk.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }
          if (cfg.sector === 'comercio' && weeksWithoutSunday >= (Number(cfg.comercioMaxWeeksWithoutSunday) || 3)) {
            const msg = `${emp.name} (${wk.weekLabel}): setor Comércio exige folga no domingo pelo menos 1 vez a cada ${cfg.comercioMaxWeeksWithoutSunday || 3} semanas.`;
            hasDanger = true;
            weekMessages.push(msg);
            pushAlert({
              severity: 'danger',
              rule: 'Domingo no Comércio (1x a cada 3 semanas)',
              dateStr: sundayDateStr,
              weekLabel: wk.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          } else if (cfg.sector !== 'comercio' && weeksWithoutSunday >= (Number(cfg.demaisMaxWeeksWithoutSunday) || 4)) {
            const msg = `${emp.name} (${wk.weekLabel}): passou de ${cfg.demaisMaxWeeksWithoutSunday || 4} semanas sem folga no domingo.`;
            hasWarn = true;
            weekMessages.push(msg);
            pushAlert({
              severity: 'warn',
              rule: 'Preferência de domingo (Demais setores)',
              dateStr: sundayDateStr,
              weekLabel: wk.weekLabel,
              empId: emp.id,
              empName: emp.name,
              message: msg
            });
          }

          // Verifica se alguma célula deste bloco teve alerta diário (ex.: STF, 11h, > 6 dias)
          activeBlockSlots.forEach((s) => {
            const ca = cellAlerts[`${s.dateStr}|${emp.id}`];
            if (ca && ca.length > 0) {
              ca.forEach((item) => {
                if (item.severity === 'danger') hasDanger = true;
                else if (item.severity === 'warn') hasWarn = true;
                if (!weekMessages.includes(item.message)) weekMessages.push(item.message);
              });
            }
          });
        }

        // Dias úteis/sábados vazios dentro do período preenchido desta semana
        const emptyInFilledCount = activeBlockSlots.filter((s) => {
          if (!filledDateSet.has(s.dateStr)) return false;
          if (s.dow === 0 || holidaySet.has(s.dateStr)) return false;
          const c = globalCells[s.dateStr] && globalCells[s.dateStr][emp.id];
          return !c || c.type === 'empty';
        }).length;

        const weekStatus = resolveEmployeeWeekStatus({
          empHasAnyCellInWeek,
          hasDanger,
          hasWarn,
          emptyInFilledCount
        });

        if (weekStatus === 'incomplete') {
          weekMessages.push(`${emptyInFilledCount} dia(s) útil(eis) ainda vazio(s).`);
        }

        const evalMinutes = availableCalendarDays === 7 ? fullWeekMinutes : visibleMinutes;
        weeklyMatrix[`${wk.weekNumber}|${emp.id}`] = {
          weekNumber: wk.weekNumber,
          weekLabel: wk.weekLabel,
          empId: emp.id,
          empName: emp.name,
          regime,
          status: weekStatus,
          realMinutes: evalMinutes,
          visibleMinutes,
          realFormatted: Scheduler.formatMinutesAsHours(evalMinutes),
          effectiveLimitHours,
          extraMinutes: Math.max(0, evalMinutes - effectiveLimitHours * 60),
          rsrCount,
          minRsrRequired,
          hasSundayOff,
          weeksWithoutSunday,
          maxStreak: maxStreakInWeek,
          ruleLabel: weekRule.label,
          messages: weekMessages
        };
      });

      // D) Média mensal de RSR quando Regime Compensatório está ligado
      if (!isSpecialRegime && cfg.compensatoryCollectiveAgreement && completeWeeksCount > 0) {
        const avgRsr = totalRsrInMonth / completeWeeksCount;
        if (avgRsr < 2) {
          pushAlert({
            severity: 'danger',
            rule: 'Média mensal de RSR (Regime compensatório)',
            dateStr: monthSlots[monthSlots.length - 1] ? monthSlots[monthSlots.length - 1].slot.dateStr : '',
            weekLabel: 'Mês inteiro',
            empId: emp.id,
            empName: emp.name,
            message: `${emp.name}: média de ${avgRsr.toFixed(1)} RSR/semana no mês (abaixo da média exigida de 2 RSR/semana no regime compensatório).`
          });
        }
      }
    });

    // Contagem de resumo do mês (fonte única de verdade para tela principal e Painel de Conformidade)
    const matrixValues = Object.values(weeklyMatrix);
    const summaryCounts = {
      ok: matrixValues.filter((v) => v.status === 'ok').length,
      warn: matrixValues.filter((v) => v.status === 'warn').length,
      danger: matrixValues.filter((v) => v.status === 'danger').length,
      incomplete: matrixValues.filter((v) => v.status === 'incomplete').length,
      noData: matrixValues.filter((v) => v.status === 'no_data').length,
      totalRows: matrixValues.length
    };
    const counts = {
      dangerAlerts: alerts.filter((a) => a.severity === 'danger').length,
      warnAlerts: alerts.filter((a) => a.severity === 'warn').length,
      totalAlerts: alerts.length
    };

    let overallStatus = 'ok';
    if (summaryCounts.danger > 0 || counts.dangerAlerts > 0) overallStatus = 'danger';
    else if (summaryCounts.warn > 0 || counts.warnAlerts > 0) overallStatus = 'warn';

    return {
      overallStatus,
      alerts,
      cellAlerts,
      weeklyMatrix,
      summaryCounts,
      counts,
      weeks
    };
  }

  const exported = {
    ensureLegalConfig,
    getRuleForDate,
    getEffectiveWeeklyLimit,
    getDailyLimitInfo,
    resolveEmployeeWeekStatus,
    validateMonthCompliance
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaLegal = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
