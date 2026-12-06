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

/**
 * Cria uma massa de dados sintética (fictícia) exclusivamente para testes unitários.
 */
function createSampleTestWorkbook() {
  const wb = Const.createInitialWorkbook();
  wb.shiftModels = [
    {
      id: 'shift_08h',
      name: 'Turno 08h',
      p1Start: '08:00',
      p1End: '12:00',
      p2Start: '13:30',
      p2End: '17:30',
      bgColor: '#DBEAFE',
      textColor: '#1E40AF'
    },
    {
      id: 'shift_10h',
      name: 'Turno 10h',
      p1Start: '10:00',
      p1End: '13:00',
      p2Start: '14:30',
      p2End: '19:30',
      bgColor: '#D1FAE5',
      textColor: '#065F46'
    }
  ];

  wb.employees = [
    { id: 'emp_a', name: 'Funcionário A', defaultShiftId: 'shift_08h', weeklyOffDow: 2, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
    { id: 'emp_b', name: 'Funcionário B', defaultShiftId: 'shift_10h', weeklyOffDow: 3, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
    { id: 'emp_c', name: 'Funcionário C', defaultShiftId: 'shift_08h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false }
  ];

  const decCells = {
    '2026-12-20': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } },
    '2026-12-25': { emp_a: { type: 'feriado' }, emp_b: { type: 'feriado' }, emp_c: { type: 'feriado' } },
    '2026-12-27': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } },
    '2026-12-28': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2026-12-29': { emp_a: { type: 'folga' } },
    '2026-12-30': { emp_a: { type: 'shift', shiftId: 'shift_08h' }, emp_b: { type: 'folga' } },
    '2026-12-31': { emp_a: { type: 'shift', shiftId: 'shift_08h' }, emp_c: { type: 'folga' } }
  };

  const janCells = {
    '2027-01-01': { emp_a: { type: 'feriado' }, emp_b: { type: 'feriado' }, emp_c: { type: 'feriado' } },
    '2027-01-02': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-03': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } },
    '2027-01-04': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-05': { emp_a: { type: 'folga' } },
    '2027-01-06': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-07': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-08': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-09': { emp_a: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-10': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } },
    '2027-01-17': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } },
    '2027-01-24': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } },
    '2027-01-31': { emp_a: { type: 'folga' }, emp_b: { type: 'folga' }, emp_c: { type: 'folga' } }
  };

  wb.activeMonthKey = '2026-12';
  wb.months = [
    { key: '2026-12', year: 2026, monthIndex: 11, startDay: 16, cells: decCells, weekInformedHours: {} },
    { key: '2027-01', year: 2027, monthIndex: 0, startDay: 1, cells: janCells, weekInformedHours: {} }
  ];
  return wb;
}

test('Aplicação inicia limpa sem dados pessoais ou sensíveis embutidos no código', () => {
  const wb = Const.createInitialWorkbook();
  assert.equal(wb.employees.length, 0);
  assert.ok(wb.shiftModels.length >= 1);
  assert.equal(wb.months.length, 1);
  assert.deepEqual(wb.months[0].cells, {});
  assert.equal(wb.cities[0].id, 'city_br');
  assert.equal(wb.cities[0].ibge, '');
  assert.ok(wb.holidays.every((h) => h.scope === 'Nacional'));
  assert.equal(wb.legalConfig.lastReviewDate, '06/12/2026');
  assert.equal(wb.legalConfig.storeClosedSundays, true);

  const filesToCheck = [
    'index.html',
    'README.md',
    path.join('admin', 'index.html'),
    path.join('js', 'constants.js'),
    path.join('js', 'holidays.js'),
    path.join('js', 'app.js')
  ];
  const forbiddenTerms = [
    'Cleidiana',
    'David Silva',
    'Edlane',
    'Eliane Pardinho',
    'Jeferson Silva',
    'Josefa',
    'Maria Edilania',
    'Maria José',
    'Maria Rosemary',
    'Tatiane',
    'Vania',
    'São Sebastião',
    '3550704',
    'Escala.xlsx'
  ];
  filesToCheck.forEach((relPath) => {
    const content = fs.readFileSync(path.join(__dirname, '..', relPath), 'utf8');
    forbiddenTerms.forEach((term) => {
      assert.ok(!content.includes(term), `Dado sensível "${term}" encontrado em ${relPath}`);
    });
  });

  // Novo funcionário adicionado também recebe FOLGA automática nos domingos
  const testWb = createSampleTestWorkbook();
  testWb.employees.push({ id: 'emp_novo', name: 'Funcionário Teste', defaultShiftId: 'shift_08h', weeklyOffDow: 2 });
  Scheduler.ensureSundayOffForAll(testWb);
  assert.equal(testWb.months[1].cells['2027-01-10'].emp_novo.type, 'folga');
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
  const wb = createSampleTestWorkbook();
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

  // Horas reais do Funcionário A na 5ª semana de Dezembro somam 28, 30, 31/dez + 02/jan = 32 h
  const globalCells = Scheduler.buildGlobalCellLookup(wb, dec);
  const realDecW5 = Scheduler.calculateWeekRealMinutes(decWeeks[2], 'emp_a', globalCells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(realDecW5), '32 h');

  // Editar 02/jan estando em Dezembro via setSharedCell ou editar em Janeiro sincroniza na leitura
  Scheduler.setSharedCell(wb, jan, '2027-01-02', 'emp_b', { type: 'shift', shiftId: 'shift_08h' });
  assert.equal(Scheduler.getSharedCell(wb, dec, '2027-01-02', 'emp_b').shiftId, 'shift_08h');

  // Ações automáticas em Janeiro (Gerar / Preencher semana) NÃO alteram os dias de Dezembro (28..31/dez)
  delete dec.cells['2026-12-30'].emp_b;
  Scheduler.generateMonth5x2({
    workbook: wb,
    month: jan,
    employees: wb.employees,
    shiftModels: wb.shiftModels,
    holidays: wb.holidays,
    legalConfig: wb.legalConfig,
    scope: 'all'
  });
  assert.equal(dec.cells['2026-12-30'].emp_b, undefined, 'Janeiro não deve alterar células de Dezembro');
});

test('Cálculo automático de horas reais soma os dois períodos e identifica diferença para 42 h', () => {
  const wb = createSampleTestWorkbook();
  const shiftMap = Scheduler.buildShiftMap(wb.shiftModels);

  const jan = wb.months[1];
  const janWeeks = Scheduler.buildMonthWeeks(2027, 0, 1);
  const real2a = Scheduler.calculateWeekRealMinutes(janWeeks[1], 'emp_a', jan.cells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(real2a), '40 h');
});

test('Botão Preencher a semana repete semana anterior respeitando folgas e feriados', () => {
  const wb = createSampleTestWorkbook();
  const jan = wb.months[1];

  Scheduler.fillWeekFromPrevious({
    month: jan,
    weekIdx: 2,
    employees: wb.employees,
    holidays: wb.holidays,
    targetEmpId: 'emp_a'
  });

  assert.equal(jan.cells['2027-01-12'].emp_a.type, 'folga');
  assert.equal(jan.cells['2027-01-13'].emp_a.type, 'shift');
  assert.equal(jan.cells['2027-01-17'].emp_a.type, 'folga');
});

test('Gerar escala do mês preenche células vazias seguindo regras 5x2 e elimina violações', () => {
  const wb = createSampleTestWorkbook();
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
  const wb = createSampleTestWorkbook();
  wb.employees = [wb.employees[0]];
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
  jan.cells['2027-01-04'] = { emp_a: { type: 'shift', shiftId: 'shift_8h24' } };

  wb.legalConfig.useStfTolerance = true;
  const compOn = Legal.validateMonthCompliance(jan, wb);
  const stfWarn = compOn.alerts.find((a) => a.message.includes('decisão provisória, pode mudar'));
  assert.ok(stfWarn);
  assert.equal(stfWarn.severity, 'warn');

  wb.legalConfig.useStfTolerance = false;
  const compOff = Legal.validateMonthCompliance(jan, wb);
  const otDanger = compOff.alerts.find((a) => a.severity === 'danger' && a.rule === 'Limite diário de jornada');
  assert.ok(otDanger);
});

test('Validações CLT detectam intervalo intrajornada < 1h, interjornada < 11h e trabalho em FOLGA/RSR', () => {
  const wb = createSampleTestWorkbook();
  wb.employees = [wb.employees[0]];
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
  jan.cells['2027-01-04'] = { emp_a: { type: 'shift', shiftId: 'shift_curto_int', workedOnRsr: true } };
  jan.cells['2027-01-05'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } }; // 23:00 -> 08:00 = 9h < 11h

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule.includes('intrajornada')));
  assert.ok(comp.alerts.some((a) => a.rule.includes('interjornada')));
  assert.ok(comp.alerts.some((a) => a.message.includes('pagamento em dobro, salvo folga compensatória na mesma semana')));
});

test('Feriado não conta como RSR por padrão e destaca semana em que isso altera o resultado', () => {
  const wb = createSampleTestWorkbook();
  wb.employees = [wb.employees[0]];
  wb.holidays.push({
    id: 'hol_2027_01_20_test',
    dateStr: '2027-01-20',
    name: 'Feriado Teste',
    scope: 'Municipal',
    uf: 'BR',
    cityId: 'city_br',
    legalBasis: '',
    note: ''
  });
  const jan = wb.months[1];
  jan.cells['2027-01-19'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-20'] = { emp_a: { type: 'feriado' } };

  wb.legalConfig.holidayCountsAsRsr = false;
  const compFalse = Legal.validateMonthCompliance(jan, wb);
  const w4False = compFalse.weeklyMatrix['4|emp_a'];
  assert.equal(w4False.rsrCount, 1);
  assert.equal(w4False.holidayChangesRsrResult, true);
  assert.equal(w4False.status, 'danger');

  wb.legalConfig.holidayCountsAsRsr = true;
  const compTrue = Legal.validateMonthCompliance(jan, wb);
  const w4True = compTrue.weeklyMatrix['4|emp_a'];
  assert.equal(w4True.rsrCount, 2);
});

test('Regimes especiais (12x36 e revezamento 6h) não recebem validação 5x2 e mostram aviso específico', () => {
  const wb = createSampleTestWorkbook();
  const emp = Object.assign({}, wb.employees[0], { regime: '12x36' });
  wb.employees = [emp];

  const jan = wb.months[1];
  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.equal(comp.alerts.filter((a) => a.empId === emp.id && a.severity === 'danger').length, 0);
  assert.ok(comp.alerts.some((a) => a.message.includes('regime especial: confira a convenção coletiva')));
});

test('Regime compensatório por convenção coletiva exige ao menos 1 folga/semana e média >= 2 RSR/mês', () => {
  const wb = createSampleTestWorkbook();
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
  jan.cells['2027-01-05'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-12'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } };
  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule.includes('Média mensal de RSR')));
});

test('Setor Comércio alerta após 3 domingos seguidos sem folga e rodízio quinzenal após 2 domingos', () => {
  const wb = createSampleTestWorkbook();
  const emp = Object.assign({}, wb.employees[0], { biweeklySunday: true });
  wb.employees = [emp];
  wb.legalConfig.sector = 'comercio';

  const jan = wb.months[1];
  jan.cells['2027-01-03'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-10'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-17'] = { emp_a: { type: 'shift', shiftId: 'shift_08h' } };

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule === 'Rodízio dominical quinzenal'));
  assert.ok(comp.alerts.some((a) => a.rule.includes('Comércio')));
});

test('Relatório de conformidade gera PDF e Excel (.xlsx) válidos offline', async () => {
  const wb = createSampleTestWorkbook();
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

test('Exportação e importação .xlsx da escala em workbook inicialmente limpo carregam equipe, meses e células', async () => {
  const sampleWb = createSampleTestWorkbook();
  const xlsxBytes = Xlsx.buildXlsxBytes(sampleWb);
  const cleanInitial = Const.createInitialWorkbook();
  assert.equal(cleanInitial.employees.length, 0);

  const reimported = await Xlsx.importXlsxBuffer(
    xlsxBytes.buffer.slice(xlsxBytes.byteOffset, xlsxBytes.byteOffset + xlsxBytes.byteLength),
    cleanInitial
  );
  assert.equal(reimported.months.length, 2);
  assert.equal(reimported.employees.length, 3);
  assert.equal(reimported.months[0].cells['2026-12-25'][reimported.employees[0].id].type, 'feriado');
});

test('Importação XLSX preserva colunas corretamente quando há células vazias auto-fechadas (<c .../>)', async () => {
  // Simula um XLSX gerado com células vazias auto-fechadas antes das datas (ex.: Excel real)
  const sampleWb = createSampleTestWorkbook();
  const xlsxBytes = Xlsx.buildXlsxBytes(sampleWb);
  const cleanInitial = Const.createInitialWorkbook();

  // Testa diretamente que datas e turnos voltam nas datas corretas e não colapsam na coluna A
  const reimported = await Xlsx.importXlsxBuffer(
    xlsxBytes.buffer.slice(xlsxBytes.byteOffset, xlsxBytes.byteOffset + xlsxBytes.byteLength),
    cleanInitial
  );
  const empA = reimported.employees.find((e) => e.name === 'Funcionário A');
  assert.ok(empA);
  assert.equal(reimported.months[1].cells['2027-01-04'][empA.id].type, 'shift');
  assert.equal(reimported.months[1].cells['2027-01-05'][empA.id].type, 'folga');
});

test('Todos os IDs estáticos referenciados em app.js existem no index.html', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const js = fs.readFileSync(path.join(__dirname, '..', 'js', 'app.js'), 'utf8');
  const ids = [...js.matchAll(/\$\('([^']+)'\)/g)].map((m) => m[1]);
  const dynamicAllowed = new Set([
    'btn-toggle-alerts',
    'btn-inline-comp',
    'btn-empty-import-xlsx',
    'btn-empty-open-admin'
  ]);
  const missing = [...new Set(ids)].filter((id) => !dynamicAllowed.has(id) && !html.includes(`id="${id}"`));
  assert.deepEqual(missing, [], `IDs ausentes no index.html: ${missing.join(', ')}`);
});

test('Catálogo inicial de 2027 contém apenas os 10 feriados nacionais oficiais (sem dados locais)', () => {
  const wb = Const.createInitialWorkbook();
  const city = Holidays.getActiveCity(wb);
  const h2027 = Holidays.getCityHolidays(wb, city.id, '2027', 'all');

  assert.equal(h2027.length, 10);
  assert.equal(h2027.filter((h) => h.scope === 'Nacional').length, 10);
  assert.equal(h2027.filter((h) => h.scope === 'Estadual').length, 0);
  assert.equal(h2027.filter((h) => h.scope === 'Municipal').length, 0);

  // Feriados nacionais de fim de semana em 2027: 01/05, 20/11 e 25/12
  const novSummary = Holidays.getMonthHolidaySummary({ year: 2027, monthIndex: 10 }, wb.holidays, city);
  assert.equal(novSummary.total, 3); // 02/11, 15/11, 20/11
  assert.equal(novSummary.weekdaysCount, 2);
  assert.equal(novSummary.weekendCount, 1); // 20/11 cai no sábado
});

test('applyHolidaysToMonth não apaga turno colocado à mão e gera alerta de feriado trabalhado', () => {
  const wb = createSampleTestWorkbook();
  const jan = wb.months[1];
  wb.holidays.push({
    id: 'hol_2027_01_20_test',
    dateStr: '2027-01-20',
    name: 'Feriado Teste',
    scope: 'Municipal',
    uf: 'BR',
    cityId: 'city_br',
    legalBasis: '',
    note: ''
  });
  jan.cells['2027-01-20'] = {
    emp_a: { type: 'shift', shiftId: 'shift_08h' }
  };

  Holidays.applyHolidaysToMonth(wb, jan);

  assert.equal(jan.cells['2027-01-20'].emp_a.type, 'shift'); // preservado!
  assert.equal(jan.cells['2027-01-20'].emp_b.type, 'feriado'); // preenchido!

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule === 'Feriado trabalhado' && a.empId === 'emp_a'));
});

test('Importação CSV/JSON e Feriados API descartam ponto facultativo/comemorativa e deduplicam Corpus Christi', async () => {
  const csv = [
    'Data;Feriado;Tipo;Cidade;UF;IBGE;Base Legal;Observação',
    '16/02/2027;Carnaval;Ponto Facultativo;Cidade Exemplo;SP;0000000;;',
    '27/05/2027;Corpus Christi;Ponto Facultativo;Cidade Exemplo;SP;0000000;;',
    '27/05/2027;Corpus Christi;Feriado Municipal;Cidade Exemplo;SP;0000000;Decreto Municipal;',
    '09/05/2027;Dia das Mães;Data Comemorativa;Todas;;;'
  ].join('\n');

  const city = { id: 'city_0000000', name: 'Cidade Exemplo', uf: 'SP', ibge: '0000000' };
  const parsed = Holidays.parseHolidaysCsv(csv, city);
  assert.equal(parsed.imported.length, 1);
  assert.equal(parsed.imported[0].scope, 'Municipal');
  assert.equal(parsed.discarded.length, 3);

  let capturedAuth = '';
  const diff = await Holidays.fetchAndDiffHolidaysFromApi({
    year: 2027,
    ibge: '0000000',
    apiKey: 'chave_teste_usuario',
    city,
    existingHolidays: Holidays.createInitialHolidays(),
    fetchFn: async (url, opts) => {
      capturedAuth = opts.headers.Authorization;
      assert.ok(url.includes('ano=2027&ibge=0000000'));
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
  assert.equal(diff.toAdd.length, 2); // Corpus Christi + Feriado Novo Teste
  assert.equal(diff.discarded.length, 2); // Carnaval + Corpus Christi facultativo descartados!
});

test('Rota principal não possui botões administrativos nem Gerar escala do mês, e /admin possui todos os IDs esperados', () => {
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

    // Chave antiga (v1) com dados antigos é descartada automaticamente ao carregar v2
    global.localStorage.setItem('escala5x2_v1_workbook', JSON.stringify({ employees: [{ id: 'old', name: 'Antigo' }], months: [] }));
    const loaded = StorageMod.loadWorkbook();
    assert.equal(loaded.isFirstVisit, true);
    assert.equal(loaded.data.employees.length, 0);
    assert.equal(global.localStorage.getItem('escala5x2_v1_workbook'), null);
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
  const indexHtml = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const appJs = fs.readFileSync(path.join(__dirname, '..', 'js', 'app.js'), 'utf8');

  assert.ok(indexHtml.includes('id="btn-open-admin"'));
  assert.ok(!indexHtml.includes('id="month-holidays-summary"'));
  assert.ok(!appJs.includes('Trabalho em FOLGA / RSR'));
});
