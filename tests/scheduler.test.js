const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const Const = require('../js/constants.js');
const Holidays = require('../js/holidays.js');
const Scheduler = require('../js/scheduler.js');
const Legal = require('../js/legal.js');
const Xlsx = require('../js/xlsx.js');
const Exporter = require('../js/exporter.js');

test('Dados iniciais reproduzem os 18 funcionários (sem espaços sobrando), 3 turnos, 3 feriados e 2 meses', () => {
  const wb = Const.createInitialWorkbook();
  assert.equal(wb.employees.length, 18);
  wb.employees.forEach((e) => {
    assert.equal(e.name, e.name.trim(), `Nome com espaço sobrando: "${e.name}"`);
    assert.equal(e.informedHours, 42);
    assert.equal(e.regime, 'normal_5x2');
  });

  assert.equal(wb.shiftModels.length, 3);
  assert.equal(wb.holidays.length, 15); // 25/12/2026 + 14 feriados de 2027 (São Sebastião - SP)
  assert.equal(wb.cities[0].ibge, '3550704');
  assert.equal(wb.months.length, 2);
  assert.equal(wb.legalConfig.lastReviewDate, '06/12/2026');
  assert.equal(wb.legalConfig.storeClosedSundays, true);

  // Todos os domingos de Dezembro/2026 e Janeiro/2027 pré-configurados como FOLGA para todos os 18 funcionários
  const sundays = ['2026-12-20', '2026-12-27', '2027-01-03', '2027-01-10', '2027-01-17', '2027-01-24', '2027-01-31'];
  sundays.forEach((dStr) => {
    const m = dStr.startsWith('2026') ? wb.months[0] : wb.months[1];
    wb.employees.forEach((emp) => {
      assert.equal(m.cells[dStr][emp.id].type, 'folga', `Domingo ${dStr} sem FOLGA para ${emp.name}`);
    });
  });

  // Novo funcionário adicionado também recebe FOLGA automática em todos os domingos
  wb.employees.push({ id: 'emp_novo', name: 'Novo Teste', defaultShiftId: 'shift_08h', weeklyOffDow: 2 });
  Scheduler.ensureSundayOffForAll(wb);
  assert.equal(wb.months[1].cells['2027-01-10'].emp_novo.type, 'folga');
});

test('Calendário real trata corretamente anos bissextos (Fevereiro/2024 vs Fevereiro/2027)', () => {
  const feb2024 = Scheduler.buildMonthWeeks(2024, 1, 1);
  assert.equal(feb2024.flatMap((w) => w.slots).filter((s) => s && !s.isOtherMonth).length, 29);
  assert.equal(feb2024.length, 5);
  assert.equal(feb2024[0].slots[0].dateStr, '2024-01-29'); // Segunda da semana 1
  assert.equal(feb2024[4].slots[6].dateStr, '2024-03-03'); // Domingo da semana 5

  const feb2027 = Scheduler.buildMonthWeeks(2027, 1, 1);
  assert.equal(feb2027.flatMap((w) => w.slots).filter((s) => s && !s.isOtherMonth).length, 28);
});

test('Semanas quebradas exibem a semana inteira (28/dez a 03/jan) e sincronizam entre Dezembro e Janeiro', () => {
  const wb = Const.createInitialWorkbook();
  const dec = wb.months[0];
  const jan = wb.months[1];
  const shiftMap = Scheduler.buildShiftMap(wb.shiftModels);

  const decWeeks = Scheduler.buildMonthWeeks(dec.year, dec.monthIndex, dec.startDay);
  const janWeeks = Scheduler.buildMonthWeeks(jan.year, jan.monthIndex, jan.startDay);

  // 5ª semana de Dezembro e 1ª semana de Janeiro devem ter exatamente os mesmos 7 dias (28/dez a 03/jan)
  const decW5 = decWeeks[2].slots.map((s) => s.dateStr);
  const janW1 = janWeeks[0].slots.map((s) => s.dateStr);
  assert.deepEqual(decW5, ['2026-12-28', '2026-12-29', '2026-12-30', '2026-12-31', '2027-01-01', '2027-01-02', '2027-01-03']);
  assert.deepEqual(janW1, decW5);

  // Horas reais de Cleidiana na 5ª semana de Dezembro somam 28, 30, 31/dez + 02/jan = 32 h
  const globalCells = Scheduler.buildGlobalCellLookup(wb, dec);
  const realDecW5 = Scheduler.calculateWeekRealMinutes(decWeeks[2], 'emp_cleidiana', globalCells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(realDecW5), '32 h');

  // Editar 02/jan estando em Dezembro via setSharedCell ou editar em Janeiro sincroniza na leitura
  Scheduler.setSharedCell(wb, jan, '2027-01-02', 'emp_igor', { type: 'shift', shiftId: 'shift_08h' });
  assert.equal(Scheduler.getSharedCell(wb, dec, '2027-01-02', 'emp_igor').shiftId, 'shift_08h');

  // Ações automáticas em Janeiro (Gerar / Preencher semana) NÃO alteram os dias de Dezembro (28..31/dez)
  delete dec.cells['2026-12-30'].emp_igor;
  Scheduler.generateMonth5x2({
    workbook: wb,
    month: jan,
    employees: wb.employees,
    shiftModels: wb.shiftModels,
    holidays: wb.holidays,
    legalConfig: wb.legalConfig,
    scope: 'all'
  });
  assert.equal(dec.cells['2026-12-30'].emp_igor, undefined, 'Janeiro não deve alterar células de Dezembro');
});

test('Cálculo automático de horas reais soma os dois períodos e identifica diferença para 42 h', () => {
  const wb = Const.createInitialWorkbook();
  const shiftMap = Scheduler.buildShiftMap(wb.shiftModels);

  const jan = wb.months[1];
  const janWeeks = Scheduler.buildMonthWeeks(2027, 0, 1);
  const real2a = Scheduler.calculateWeekRealMinutes(janWeeks[1], 'emp_cleidiana', jan.cells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(real2a), '40 h');

  const dec = wb.months[0];
  const decWeeks = Scheduler.buildMonthWeeks(2026, 11, 16);
  const real4aDec = Scheduler.calculateWeekRealMinutes(decWeeks[1], 'emp_cleidiana', dec.cells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(real4aDec), '32 h');
});

test('Botão Preencher a semana repete semana anterior respeitando folgas e feriados', () => {
  const wb = Const.createInitialWorkbook();
  const jan = wb.months[1];
  [25, 26, 27, 28, 29, 30, 31].forEach((d) => {
    delete jan.cells[`2027-01-${String(d).padStart(2, '0')}`].emp_cleidiana;
  });

  Scheduler.fillWeekFromPrevious({
    month: jan,
    weekIdx: 4,
    employees: wb.employees,
    holidays: wb.holidays,
    targetEmpId: 'emp_cleidiana'
  });

  assert.equal(jan.cells['2027-01-26'].emp_cleidiana.type, 'folga');
  assert.equal(jan.cells['2027-01-27'].emp_cleidiana.type, 'shift');
  assert.equal(jan.cells['2027-01-31'].emp_cleidiana.type, 'folga');
});

test('Gerar escala do mês preenche células vazias seguindo regras 5x2 e elimina violações', () => {
  const wb = Const.createInitialWorkbook();
  const dec = wb.months[0];
  const jan = wb.months[1];

  Scheduler.generateMonth5x2({
    month: dec,
    employees: wb.employees,
    shiftModels: wb.shiftModels,
    holidays: wb.holidays,
    legalConfig: wb.legalConfig,
    scope: 'empty'
  });

  const res = Scheduler.generateMonth5x2({
    month: jan,
    employees: wb.employees,
    shiftModels: wb.shiftModels,
    holidays: wb.holidays,
    legalConfig: wb.legalConfig,
    scope: 'empty'
  });
  assert.ok(res.filledCount > 0);

  const comp = Legal.validateMonthCompliance(jan, wb);
  const dangerAlerts = comp.alerts.filter((a) => a.severity === 'danger');
  assert.equal(dangerAlerts.length, 0, JSON.stringify(dangerAlerts));
});

test('Vigência por data aplica 44h/1 RSR até 15/12/2026, 42h/2 RSR em 16/12/2026 e 40h/2 RSR em 16/12/2027', () => {
  const cfg = Const.createDefaultLegalConfig();

  const rAnt = Legal.getRuleForDate('2026-12-10', cfg);
  assert.equal(rAnt.weeklyLimitHours, 44);
  assert.equal(rAnt.minRsrPerWeek, 1);

  const rEtapa1 = Legal.getRuleForDate('2026-12-16', cfg);
  assert.equal(rEtapa1.weeklyLimitHours, 42);
  assert.equal(rEtapa1.minRsrPerWeek, 2);

  const rEtapa2 = Legal.getRuleForDate('2027-12-16', cfg);
  assert.equal(rEtapa2.weeklyLimitHours, 40);
  assert.equal(rEtapa2.minRsrPerWeek, 2);

  // Contratos <= 40h não sofrem redução proporcional na transição
  const emp36 = { contractHours: 36 };
  assert.equal(Legal.getEffectiveWeeklyLimit(emp36, rAnt), 36);
  assert.equal(Legal.getEffectiveWeeklyLimit(emp36, rEtapa1), 36);
  assert.equal(Legal.getEffectiveWeeklyLimit(emp36, rEtapa2), 36);

  // Contrato 42h respeita teto de 40h na 2ª etapa
  const emp42 = { contractHours: 42 };
  assert.equal(Legal.getEffectiveWeeklyLimit(emp42, rEtapa1), 42);
  assert.equal(Legal.getEffectiveWeeklyLimit(emp42, rEtapa2), 40);
});

test('Tolerância provisória STF permite 8h24 na transição de 42h com aviso e alerta quando desligada', () => {
  const wb = Const.createInitialWorkbook();
  wb.employees = [wb.employees[0]]; // Cleidiana
  // Turno de 8h24 (504 min): 08:00-12:00 (4h) + 13:30-17:54 (4h24)
  wb.shiftModels.push({
    id: 'shift_8h24',
    name: 'Turno 8h24',
    p1Start: '08:00',
    p1End: '12:00',
    p2Start: '13:30',
    p2End: '17:54',
    bgColor: '#DBEAFE',
    textColor: '#1E40AF'
  });

  const jan = wb.months[1];
  jan.cells['2027-01-04'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_8h24' } };

  // Com tolerância STF ligada -> aviso provisório (warn), não hora extra diária (danger)
  wb.legalConfig.useStfTolerance = true;
  const compOn = Legal.validateMonthCompliance(jan, wb);
  const stfWarn = compOn.alerts.find((a) => a.message.includes('decisão provisória, pode mudar'));
  assert.ok(stfWarn);
  assert.equal(stfWarn.severity, 'warn');

  // Com tolerância STF desligada -> alerta hora extra diária (danger)
  wb.legalConfig.useStfTolerance = false;
  const compOff = Legal.validateMonthCompliance(jan, wb);
  const otDanger = compOff.alerts.find((a) => a.severity === 'danger' && a.rule === 'Limite diário de jornada');
  assert.ok(otDanger);
});

test('Validações CLT detectam intervalo intrajornada < 1h, interjornada < 11h e trabalho em FOLGA/RSR', () => {
  const wb = Const.createInitialWorkbook();
  wb.employees = [wb.employees[0]];
  // Turno > 6h com apenas 30 min de intervalo + termina 23:00 (menos de 11h para 08:00 do dia seguinte!)
  wb.shiftModels.push({
    id: 'shift_curto_int',
    name: 'Turno Irregular',
    p1Start: '15:30',
    p1End: '19:00',
    p2Start: '19:30',
    p2End: '23:00',
    bgColor: '#FEE2E2',
    textColor: '#991B1B'
  });

  const jan = wb.months[1];
  jan.cells['2027-01-04'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_curto_int', workedOnRsr: true } };
  jan.cells['2027-01-05'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } }; // 23:00 -> 08:00 = 9h < 11h

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule.includes('intrajornada')));
  assert.ok(comp.alerts.some((a) => a.rule.includes('interjornada')));
  assert.ok(comp.alerts.some((a) => a.message.includes('pagamento em dobro, salvo folga compensatória na mesma semana')));
});

test('Feriado não conta como RSR por padrão e destaca semana em que isso altera o resultado', () => {
  const wb = Const.createInitialWorkbook();
  wb.employees = [wb.employees[0]]; // Cleidiana
  const jan = wb.months[1];
  // Na 4ª semana de Janeiro (18..24/01), 20/01 é FERIADO. Se tirar a folga da terça 19/01, fica 1 FOLGA + 1 FERIADO
  jan.cells['2027-01-19'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } };

  wb.legalConfig.holidayCountsAsRsr = false;
  const compFalse = Legal.validateMonthCompliance(jan, wb);
  const w4False = compFalse.weeklyMatrix['4|emp_cleidiana'];
  assert.equal(w4False.rsrCount, 1);
  assert.equal(w4False.holidayChangesRsrResult, true);
  assert.equal(w4False.status, 'danger');

  wb.legalConfig.holidayCountsAsRsr = true;
  const compTrue = Legal.validateMonthCompliance(jan, wb);
  const w4True = compTrue.weeklyMatrix['4|emp_cleidiana'];
  assert.equal(w4True.rsrCount, 2);
});

test('Regimes especiais (12x36 e revezamento 6h) não recebem validação 5x2 e mostram aviso específico', () => {
  const wb = Const.createInitialWorkbook();
  const emp = Object.assign({}, wb.employees[0], { regime: '12x36' });
  wb.employees = [emp];

  const jan = wb.months[1];
  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.equal(comp.alerts.filter((a) => a.empId === emp.id && a.severity === 'danger').length, 0);
  assert.ok(comp.alerts.some((a) => a.message.includes('regime especial: confira a convenção coletiva')));
});

test('Regime compensatório por convenção coletiva exige ao menos 1 folga/semana e média >= 2 RSR/mês', () => {
  const wb = Const.createInitialWorkbook();
  wb.employees = [wb.employees[0]];
  wb.legalConfig.compensatoryCollectiveAgreement = true;
  const jan = wb.months[1];
  Scheduler.generateMonth5x2({
    month: jan,
    employees: wb.employees,
    shiftModels: wb.shiftModels,
    holidays: wb.holidays,
    legalConfig: wb.legalConfig,
    scope: 'all'
  });
  // Troca terça da 2ª e 3ª semana para trabalho (1 folga/sem. -> média mensal cai abaixo de 2 RSR/sem.)
  jan.cells['2027-01-05'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-12'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } };
  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule.includes('Média mensal de RSR')));
});

test('Setor Comércio alerta após 3 domingos seguidos sem folga e rodízio quinzenal após 2 domingos', () => {
  const wb = Const.createInitialWorkbook();
  const emp = Object.assign({}, wb.employees[0], { biweeklySunday: true });
  wb.employees = [emp];
  wb.legalConfig.sector = 'comercio';

  const jan = wb.months[1];
  // Trabalhou em 2 domingos seguidos (03/01 e 10/01)
  jan.cells['2027-01-03'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-10'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-17'] = { emp_cleidiana: { type: 'shift', shiftId: 'shift_08h' } };

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule === 'Rodízio dominical quinzenal'));
  assert.ok(comp.alerts.some((a) => a.rule.includes('Comércio')));
});

test('Relatório de conformidade gera PDF e Excel (.xlsx) válidos offline', async () => {
  const wb = Const.createInitialWorkbook();
  const jan = wb.months[1];
  const comp = Legal.validateMonthCompliance(jan, wb);

  const pdfBytes = Exporter.buildCompliancePdfBytes(wb, jan, comp);
  const pdfText = Buffer.from(pdfBytes).toString('latin1');
  assert.ok(pdfText.startsWith('%PDF-1.4\n'));
  assert.ok(pdfText.endsWith('%%EOF'));
  assert.ok(pdfText.includes('RELATORIO DE CONFORMIDADE LEGAL'));

  const xlsxBytes = Xlsx.buildComplianceXlsxBytes(wb, jan, comp);
  assert.ok(xlsxBytes.length > 1500);
});

test('Exportação e importação .xlsx da escala preservam dados', async () => {
  const wb = Const.createInitialWorkbook();
  const xlsxBytes = Xlsx.buildXlsxBytes(wb);
  const reimported = await Xlsx.importXlsxBuffer(
    xlsxBytes.buffer.slice(xlsxBytes.byteOffset, xlsxBytes.byteOffset + xlsxBytes.byteLength),
    wb
  );
  assert.equal(reimported.months.length, 2);
  assert.equal(reimported.employees.length, 18);
  assert.equal(reimported.months[0].cells['2026-12-25'][reimported.employees[0].id].type, 'feriado');
});

test('Todos os IDs estáticos referenciados em app.js existem no index.html', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const js = fs.readFileSync(path.join(__dirname, '..', 'js', 'app.js'), 'utf8');
  const ids = [...js.matchAll(/\$\('([^']+)'\)/g)].map((m) => m[1]);
  const dynamicAllowed = new Set(['btn-toggle-alerts', 'btn-inline-comp', 'btn-summary-open-hol', 'btn-confirm-hol-api', 'btn-cancel-hol-api']);
  const missing = [...new Set(ids)].filter((id) => !dynamicAllowed.has(id) && !html.includes(`id="${id}"`));
  assert.deepEqual(missing, [], `IDs ausentes no index.html: ${missing.join(', ')}`);
});

test('Catálogo inicial de 2027 tem 14 feriados de São Sebastião - SP (10 nac., 1 est., 3 mun.) e Corpus Christi 1x', () => {
  const wb = Const.createInitialWorkbook();
  const city = Holidays.getActiveCity(wb);
  const h2027 = Holidays.getCityHolidays(wb, city.id, '2027', 'all');

  assert.equal(h2027.length, 14);
  assert.equal(h2027.filter((h) => h.scope === 'Nacional').length, 10);
  assert.equal(h2027.filter((h) => h.scope === 'Estadual').length, 1);
  assert.equal(h2027.filter((h) => h.scope === 'Municipal').length, 3);

  const corpus = h2027.filter((h) => h.dateStr === '2027-05-27');
  assert.equal(corpus.length, 1);
  assert.equal(corpus[0].scope, 'Municipal');
  assert.ok(corpus[0].legalBasis.includes('8.066/2021'));

  // Feriados de fim de semana em 2027: 01/05, 20/11 e 25/12
  const novSummary = Holidays.getMonthHolidaySummary({ year: 2027, monthIndex: 10 }, wb.holidays, city);
  assert.equal(novSummary.total, 3); // 02/11, 15/11, 20/11
  assert.equal(novSummary.weekdaysCount, 2);
  assert.equal(novSummary.weekendCount, 1); // 20/11 cai no sábado
});

test('applyHolidaysToMonth não apaga turno colocado à mão e gera alerta de feriado trabalhado', () => {
  const wb = Const.createInitialWorkbook();
  const jan = wb.months[1];
  // Usuário colocou turno manual para Cleidiana no feriado 20/01/2027
  jan.cells['2027-01-20'].emp_cleidiana = { type: 'shift', shiftId: 'shift_08h' };
  delete jan.cells['2027-01-20'].emp_igor;

  Holidays.applyHolidaysToMonth(wb, jan);

  assert.equal(jan.cells['2027-01-20'].emp_cleidiana.type, 'shift'); // preservado!
  assert.equal(jan.cells['2027-01-20'].emp_igor.type, 'feriado');   // preenchido!

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule === 'Feriado trabalhado' && a.empId === 'emp_cleidiana'));
});

test('Importação CSV/JSON e Feriados API descartam ponto facultativo/comemorativa e deduplicam Corpus Christi', async () => {
  const csv = [
    'Data;Feriado;Tipo;Cidade;UF;IBGE;Base Legal;Observação',
    '16/02/2027;Carnaval;Ponto Facultativo;São Sebastião;SP;3550704;;',
    '27/05/2027;Corpus Christi;Ponto Facultativo;São Sebastião;SP;3550704;;',
    '27/05/2027;Corpus Christi;Feriado Municipal;São Sebastião;SP;3550704;Decreto 8066/2021;',
    '09/05/2027;Dia das Mães;Data Comemorativa;Todas;;;'
  ].join('\n');

  const city = Holidays.createDefaultCities()[0];
  const parsed = Holidays.parseHolidaysCsv(csv, city);
  assert.equal(parsed.imported.length, 1);
  assert.equal(parsed.imported[0].scope, 'Municipal');
  assert.equal(parsed.discarded.length, 3);

  // Teste da Feriados API com mock
  let capturedAuth = '';
  const diff = await Holidays.fetchAndDiffHolidaysFromApi({
    year: 2027,
    ibge: '3550704',
    apiKey: 'chave_teste_usuario',
    city,
    existingHolidays: Holidays.createInitialHolidays(),
    fetchFn: async (url, opts) => {
      capturedAuth = opts.headers.Authorization;
      assert.ok(url.includes('ano=2027&ibge=3550704'));
      return {
        ok: true,
        json: async () => ([
          { data: '2027-02-16', nome: 'Carnaval', tipo: 'Ponto Facultativo' },
          { data: '2027-05-27', nome: 'Corpus Christi', tipo: 'Ponto Facultativo' },
          { data: '2027-05-27', nome: 'Corpus Christi', tipo: 'Feriado Municipal' },
          { data: '2027-08-15', nome: 'Feriado Novo Teste', tipo: 'Municipal' }
        ])
      };
    }
  });

  assert.equal(capturedAuth, 'Bearer chave_teste_usuario');
  assert.equal(diff.toAdd.length, 1);
  assert.equal(diff.toAdd[0].name, 'Feriado Novo Teste');
  assert.equal(diff.discarded.length, 2); // Carnaval + Corpus Christi facultativo descartados!
});

test('Rota principal não possui botões administrativos nem Gerar escala do mês, e /admin possui todos os IDs esperados', () => {
  const fs = require('fs');
  const path = require('path');
  const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const adminHtml = fs.readFileSync(path.join(__dirname, '..', 'admin', 'index.html'), 'utf8');
  const adminJs = fs.readFileSync(path.join(__dirname, '..', 'js', 'admin.js'), 'utf8');

  const removedIds = [
    'btn-open-generate',
    'btn-open-employees',
    'btn-open-shifts',
    'btn-open-holidays',
    'btn-open-legal',
    'btn-summary-open-hol'
  ];
  removedIds.forEach((id) => {
    assert.ok(!indexHtml.includes(`id="${id}"`), `Botão removido ainda existe no index.html: ${id}`);
  });

  const dynamicAdminIds = new Set(['btn-confirm-hol-api', 'btn-cancel-hol-api']);
  const idsInAdminJs = new Set();
  const re = /\$\(\s*['"]([a-zA-Z0-9_-]+)['"]\s*\)/g;
  let m;
  while ((m = re.exec(adminJs)) !== null) {
    if (!dynamicAdminIds.has(m[1])) idsInAdminJs.add(m[1]);
  }
  const missingInIndex = [...idsInAdminJs].filter((id) => !indexHtml.includes(`id="${id}"`));
  const missingInAdminHtml = [...idsInAdminJs].filter((id) => !adminHtml.includes(`id="${id}"`));

  assert.deepEqual(missingInIndex, [], `IDs de admin.js ausentes no index.html: ${missingInIndex.join(', ')}`);
  assert.deepEqual(missingInAdminHtml, [], `IDs de admin.js ausentes no admin/index.html: ${missingInAdminHtml.join(', ')}`);
});

test('Autenticação do /admin valida senha padrão, rejeita incorreta e permite alteração com mínimo de 4 caracteres', () => {
  const mkStore = () => {
    const map = new Map();
    return {
      getItem: (k) => (map.has(k) ? map.get(k) : null),
      setItem: (k, v) => map.set(k, String(v)),
      removeItem: (k) => map.delete(k)
    };
  };
  const prevLocal = global.localStorage;
  const prevSession = global.sessionStorage;
  global.localStorage = mkStore();
  global.sessionStorage = mkStore();

  try {
    const StorageMod = require('../js/storage.js');
    assert.equal(StorageMod.verifyAdminPassword(StorageMod.DEFAULT_ADMIN_PASS), true);
    assert.equal(StorageMod.verifyAdminPassword('senha-errada'), false);
    assert.equal(StorageMod.isAdminAuthenticated(), false);

    StorageMod.setAdminAuthenticated(true);
    assert.equal(StorageMod.isAdminAuthenticated(), true);

    assert.throws(() => StorageMod.setAdminPassword('123'));
    StorageMod.setAdminPassword('novaSenha99');
    assert.equal(StorageMod.verifyAdminPassword(StorageMod.DEFAULT_ADMIN_PASS), false);
    assert.equal(StorageMod.verifyAdminPassword('novaSenha99'), true);

    StorageMod.setAdminAuthenticated(false);
    assert.equal(StorageMod.isAdminAuthenticated(), false);
  } finally {
    global.localStorage = prevLocal;
    global.sessionStorage = prevSession;
  }
});

test('3ª semana de Dezembro/2026 libera Segunda (14/dez) e Terça (15/dez) editáveis no mês', () => {
  const decWeeks = Scheduler.buildMonthWeeks(2026, 11, 16);
  const w3 = decWeeks[0];
  assert.equal(w3.weekLabel, '3ª semana');
  assert.deepEqual(
    w3.slots.map((s) => s && s.dateStr),
    ['2026-12-14', '2026-12-15', '2026-12-16', '2026-12-17', '2026-12-18', '2026-12-19', '2026-12-20']
  );
  assert.equal(w3.slots[0].isOtherMonth, false);
  assert.equal(w3.slots[1].isOtherMonth, false);
});

test('Tela inicial possui botão de acesso ao /admin e popover não exibe opção Trabalho em FOLGA / RSR', () => {
  const fs = require('fs');
  const path = require('path');
  const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const appJs = fs.readFileSync(path.join(__dirname, '..', 'js', 'app.js'), 'utf8');

  assert.ok(indexHtml.includes('id="btn-open-admin"'));
  assert.ok(!indexHtml.includes('id="month-holidays-summary"'));
  assert.ok(!appJs.includes('Trabalho em FOLGA / RSR'));
});
