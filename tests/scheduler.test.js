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
    },
    {
      id: 'shift_07h',
      name: 'Turno 07h',
      p1Start: '07:00',
      p1End: '12:00',
      p2Start: '13:30',
      p2End: '16:30',
      bgColor: '#EDE9FE',
      textColor: '#5B21B6'
    }
  ];

  wb.employees = [
    { id: 'emp_01', name: 'Funcionário 01', defaultShiftId: 'shift_08h', weeklyOffDow: 2, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
    { id: 'emp_02', name: 'Funcionário 02', defaultShiftId: 'shift_10h', weeklyOffDow: 3, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
    { id: 'emp_03', name: 'Funcionário 03', defaultShiftId: 'shift_07h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false }
  ];

  const decCells = {
    '2026-12-16': { emp_01: { type: 'shift', shiftId: 'shift_08h' }, emp_02: { type: 'folga' } },
    '2026-12-17': { emp_01: { type: 'shift', shiftId: 'shift_08h' }, emp_02: { type: 'shift', shiftId: 'shift_10h' }, emp_03: { type: 'folga' } },
    '2026-12-18': { emp_01: { type: 'shift', shiftId: 'shift_08h' }, emp_02: { type: 'shift', shiftId: 'shift_10h' }, emp_03: { type: 'shift', shiftId: 'shift_07h' } },
    '2026-12-19': { emp_01: { type: 'shift', shiftId: 'shift_08h' }, emp_02: { type: 'shift', shiftId: 'shift_10h' }, emp_03: { type: 'shift', shiftId: 'shift_07h' } },
    '2026-12-20': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } },
    '2026-12-25': { emp_01: { type: 'feriado' }, emp_02: { type: 'feriado' }, emp_03: { type: 'feriado' } },
    '2026-12-27': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } },
    '2026-12-28': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2026-12-29': { emp_01: { type: 'folga' } },
    '2026-12-30': { emp_01: { type: 'shift', shiftId: 'shift_08h' }, emp_02: { type: 'folga' } },
    '2026-12-31': { emp_01: { type: 'shift', shiftId: 'shift_08h' }, emp_03: { type: 'folga' } }
  };

  const janCells = {
    '2027-01-01': { emp_01: { type: 'feriado' }, emp_02: { type: 'feriado' }, emp_03: { type: 'feriado' } },
    '2027-01-02': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-03': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } },
    '2027-01-04': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-05': { emp_01: { type: 'folga' } },
    '2027-01-06': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-07': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-08': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-09': { emp_01: { type: 'shift', shiftId: 'shift_08h' } },
    '2027-01-10': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } },
    '2027-01-17': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } },
    '2027-01-20': { emp_01: { type: 'feriado' }, emp_02: { type: 'feriado' }, emp_03: { type: 'feriado' } },
    '2027-01-24': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } },
    '2027-01-31': { emp_01: { type: 'folga' }, emp_02: { type: 'folga' }, emp_03: { type: 'folga' } }
  };

  wb.activeMonthKey = '2026-12';
  wb.months = [
    { key: '2026-12', year: 2026, monthIndex: 11, startDay: 16, cells: decCells, weekInformedHours: {} },
    { key: '2027-01', year: 2027, monthIndex: 0, startDay: 1, cells: janCells, weekInformedHours: {} }
  ];
  return wb;
}

test('Aplicação inicia limpa (Turnos 0, Equipe 0) e sem referências a admin, senha, Gerar escala ou Feriado x RSR', () => {
  const wb = Const.createInitialWorkbook();
  assert.equal(wb.employees.length, 0);
  assert.equal(wb.shiftModels.length, 0);
  assert.equal(wb.months.length, 1);
  assert.deepEqual(wb.months[0].cells, {});
  assert.equal(wb.cities[0].id, 'city_3550704');
  assert.equal(wb.cities[0].name, 'São Sebastião');
  assert.equal(wb.cities[0].ibge, '3550704');
  assert.equal(wb.holidays.length, 15);
  assert.equal(wb.legalConfig.lastReviewDate, '06/12/2026');
  assert.equal(wb.legalConfig.storeClosedSundays, true);
  assert.equal('holidayCountsAsRsr' in wb.legalConfig, false);

  assert.equal(fs.existsSync(path.join(__dirname, '..', 'admin')), false);
  assert.equal(fs.existsSync(path.join(__dirname, '..', 'js', 'admin.js')), false);
  assert.equal(fs.existsSync(path.join(__dirname, '..', '.gitignore')), true);

  const filesToCheck = [
    'index.html',
    'README.md',
    path.join('js', 'constants.js'),
    path.join('js', 'holidays.js'),
    path.join('js', 'storage.js'),
    path.join('js', 'scheduler.js'),
    path.join('js', 'legal.js'),
    path.join('js', 'xlsx.js'),
    path.join('js', 'exporter.js'),
    path.join('js', 'app.js'),
    path.join('tests', 'scheduler.test.js')
  ];
  const forbiddenTerms = [
    'Gerar escala',
    'Feriado x RSR',
    'holidayCountsAsRsr',
    'holidayChangesRsrResult',
    'admin123',
    '#/admin'
  ];
  filesToCheck.forEach((relPath) => {
    const content = fs.readFileSync(path.join(__dirname, '..', relPath), 'utf8');
    forbiddenTerms.forEach((term) => {
      if (relPath === path.join('tests', 'scheduler.test.js')) return;
      assert.ok(!content.includes(term), `Termo proibido "${term}" encontrado em ${relPath}`);
    });
  });

  // Proteção local opcional contra nomes reais (arquivo ignorado pelo Git)
  const localNamesPath = path.join(__dirname, 'nomes-proibidos.local.txt');
  if (fs.existsSync(localNamesPath)) {
    const names = fs
      .readFileSync(localNamesPath, 'utf8')
      .split(/\r?\n/)
      .map((n) => n.trim())
      .filter(Boolean);
    filesToCheck.forEach((relPath) => {
      const content = fs.readFileSync(path.join(__dirname, '..', relPath), 'utf8');
      names.forEach((name) => {
        assert.ok(!content.includes(name), `Nome local proibido "${name}" encontrado em ${relPath}`);
      });
    });
  }

  // Novo funcionário adicionado recebe FOLGA automática nos domingos
  const testWb = createSampleTestWorkbook();
  testWb.employees.push({ id: 'emp_novo', name: 'Funcionário Teste', defaultShiftId: 'shift_08h', weeklyOffDow: 2 });
  Scheduler.ensureSundayOffForAll(testWb);
  assert.equal(testWb.months[1].cells['2027-01-10'].emp_novo.type, 'folga');
});

test('Calendário real trata corretamente anos bissextos (Fevereiro/2024 vs Fevereiro/2027)', () => {
  const feb2024 = Scheduler.buildMonthWeeks(2024, 1, 1);
  assert.equal(feb2024.flatMap((w) => w.slots).filter((s) => s && !s.isOtherMonth).length, 29);
  assert.equal(feb2024.length, 5);
  assert.equal(feb2024[0].slots[0].dateStr, '2024-01-29');
  assert.equal(feb2024[4].slots[6].dateStr, '2024-03-03');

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

  const decW5 = decWeeks[2].slots.map((s) => s.dateStr);
  const janW1 = janWeeks[0].slots.map((s) => s.dateStr);
  assert.deepEqual(decW5, ['2026-12-28', '2026-12-29', '2026-12-30', '2026-12-31', '2027-01-01', '2027-01-02', '2027-01-03']);
  assert.deepEqual(janW1, decW5);

  const globalCells = Scheduler.buildGlobalCellLookup(wb, dec);
  const realDecW5 = Scheduler.calculateWeekRealMinutes(decWeeks[2], 'emp_01', globalCells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(realDecW5), '32 h');

  Scheduler.setSharedCell(wb, jan, '2027-01-02', 'emp_02', { type: 'shift', shiftId: 'shift_08h' });
  assert.equal(Scheduler.getSharedCell(wb, dec, '2027-01-02', 'emp_02').shiftId, 'shift_08h');

  delete dec.cells['2026-12-30'].emp_02;
  Scheduler.generateMonth5x2({
    workbook: wb,
    month: jan,
    employees: wb.employees,
    shiftModels: wb.shiftModels,
    holidays: wb.holidays,
    legalConfig: wb.legalConfig,
    scope: 'all'
  });
  assert.equal(dec.cells['2026-12-30'].emp_02, undefined, 'Janeiro não deve alterar células de Dezembro');
});

test('3ª semana de Dezembro/2026 libera 14/dez e 15/dez editáveis e sem falsas violações fora do período preenchido', () => {
  const wb = createSampleTestWorkbook();
  const dec = wb.months[0];
  const decWeeks = Scheduler.buildMonthWeeks(2026, 11, 16);
  const w3 = decWeeks[0];
  assert.equal(w3.weekLabel, '3ª semana');
  assert.deepEqual(
    w3.slots.map((s) => s && s.dateStr),
    ['2026-12-14', '2026-12-15', '2026-12-16', '2026-12-17', '2026-12-18', '2026-12-19', '2026-12-20']
  );
  assert.equal(w3.slots[0].isOtherMonth, false);
  assert.equal(w3.slots[1].isOtherMonth, false);

  // 14/dez e 15/dez estão vazios (fora do período preenchido) -> NÃO geram alertas de cobertura nem células vazias
  const alerts = Scheduler.analyzeMonthAlerts(dec, wb.employees, wb.shiftModels, wb.holidays, wb);
  assert.equal(alerts.noStaffDays.some((d) => d.dateStr === '2026-12-14' || d.dateStr === '2026-12-15'), false);
  assert.equal(alerts.emptyWorkdayCells.some((c) => c.dateStr === '2026-12-14' || c.dateStr === '2026-12-15'), false);

  const comp = Legal.validateMonthCompliance(dec, wb);
  assert.equal(comp.alerts.some((a) => a.dateStr === '2026-12-14' || a.dateStr === '2026-12-15'), false);
  assert.equal(comp.counts.dangerAlerts, comp.alerts.filter((a) => a.severity === 'danger').length);
  assert.equal(comp.counts.warnAlerts, comp.alerts.filter((a) => a.severity === 'warn').length);
});

test('Mês sem nenhum dia preenchido não mostra células úteis vazias e semana vazia do funcionário não gera alerta', () => {
  const wb = createSampleTestWorkbook();
  const mar2027 = { key: '2027-03', year: 2027, monthIndex: 2, startDay: 1, cells: {}, weekInformedHours: {} };
  wb.months.push(mar2027);

  const alerts = Scheduler.analyzeMonthAlerts(mar2027, wb.employees, wb.shiftModels, wb.holidays, wb);
  assert.equal(alerts.emptyWorkdayCells.length, 0);
  assert.equal(alerts.noStaffDays.length, 0);

  // Mesmo adicionando 1 funcionário em regime especial sem nenhum lançamento no mês, semana vazia não gera alerta por funcionário
  const empEspecial = { id: 'emp_esp', name: 'Funcionário Especial', defaultShiftId: '', weeklyOffDow: null, regime: '12x36', contractHours: 42 };
  wb.employees = [empEspecial];
  const comp = Legal.validateMonthCompliance(mar2027, wb);
  assert.equal(comp.alerts.filter((a) => a.weekLabel !== 'Mês inteiro').length, 0);
});

test('Cálculo automático de horas reais soma os dois períodos e identifica diferença para 42 h', () => {
  const wb = createSampleTestWorkbook();
  const shiftMap = Scheduler.buildShiftMap(wb.shiftModels);

  const jan = wb.months[1];
  const janWeeks = Scheduler.buildMonthWeeks(2027, 0, 1);
  const real2a = Scheduler.calculateWeekRealMinutes(janWeeks[1], 'emp_01', jan.cells, shiftMap);
  assert.equal(Scheduler.formatMinutesAsHours(real2a), '40 h');
});

test('Preencher a semana repete semana anterior usando padrões deduzidos e pula funcionário Não definido', () => {
  const wb = createSampleTestWorkbook();
  const empSemDados = { id: 'emp_sem', name: 'Funcionário Sem Dados', defaultShiftId: '', weeklyOffDow: null, regime: 'normal_5x2', informedHours: 42 };
  wb.employees.push(empSemDados);

  const jan = wb.months[1];
  Scheduler.fillWeekFromPrevious({
    workbook: wb,
    month: jan,
    weekIdx: 2,
    employees: wb.employees,
    holidays: wb.holidays,
    targetEmpId: null
  });

  assert.equal(jan.cells['2027-01-12'].emp_01.type, 'folga');
  assert.equal(jan.cells['2027-01-13'].emp_01.type, 'shift');
  assert.equal(jan.cells['2027-01-17'].emp_01.type, 'folga');
  // Funcionário "Não definido" sem rotina na semana anterior é pulado
  assert.equal(jan.cells['2027-01-12'] && jan.cells['2027-01-12'].emp_sem, undefined);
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

  const emp36 = { contractHours: 36 };
  assert.equal(Legal.getEffectiveWeeklyLimit(emp36, rAnt), 36);
  assert.equal(Legal.getEffectiveWeeklyLimit(emp36, rEtapa1), 36);
  assert.equal(Legal.getEffectiveWeeklyLimit(emp36, rEtapa2), 36);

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
  jan.cells['2027-01-04'] = { emp_01: { type: 'shift', shiftId: 'shift_8h24' } };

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
  jan.cells['2027-01-04'] = { emp_01: { type: 'shift', shiftId: 'shift_curto_int', workedOnRsr: true } };
  jan.cells['2027-01-05'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };

  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule.includes('intrajornada')));
  assert.ok(comp.alerts.some((a) => a.rule.includes('interjornada')));
  assert.ok(comp.alerts.some((a) => a.message.includes('pagamento em dobro, salvo folga compensatória na mesma semana')));
});

test('Feriado nunca substitui o repouso semanal (RSR) na validação de conformidade', () => {
  const wb = createSampleTestWorkbook();
  wb.employees = [wb.employees[0]];
  const jan = wb.months[1];
  // Na 4ª semana (18..24/01), 20/01 é FERIADO; mantendo 19/01 como trabalho sobra apenas 1 folga (domingo 24/01)
  jan.cells['2027-01-18'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-19'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-21'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-22'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-23'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };

  const comp = Legal.validateMonthCompliance(jan, wb);
  const w4 = comp.weeklyMatrix['4|emp_01'];
  assert.equal(w4.rsrCount, 1);
  assert.equal(w4.status, 'danger');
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
  jan.cells['2027-01-05'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-12'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  const comp = Legal.validateMonthCompliance(jan, wb);
  assert.ok(comp.alerts.some((a) => a.rule.includes('Média mensal de RSR')));
});

test('Setor Comércio alerta após 3 domingos seguidos sem folga e rodízio quinzenal após 2 domingos', () => {
  const wb = createSampleTestWorkbook();
  const emp = Object.assign({}, wb.employees[0], { biweeklySunday: true });
  wb.employees = [emp];
  wb.legalConfig.sector = 'comercio';

  const jan = wb.months[1];
  jan.cells['2027-01-03'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-10'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };
  jan.cells['2027-01-17'] = { emp_01: { type: 'shift', shiftId: 'shift_08h' } };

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

test('Importação XLSX deduz turno e folga por funcionário, marca Não definido sem dados e usa catálogo de feriados', async () => {
  const sampleWb = createSampleTestWorkbook();
  // Adiciona Funcionário 04 sem nenhum turno nem folga em dia útil (só domingo FOLGA e feriado)
  sampleWb.employees.push({
    id: 'emp_04',
    name: 'Funcionário 04',
    defaultShiftId: '',
    weeklyOffDow: null,
    informedHours: 42,
    contractHours: 42,
    regime: 'normal_5x2',
    biweeklySunday: false
  });
  sampleWb.months[1].cells['2027-01-03'].emp_04 = { type: 'folga' };
  sampleWb.months[1].cells['2027-01-20'].emp_04 = { type: 'feriado' };

  const xlsxBytes = Xlsx.buildXlsxBytes(sampleWb);
  const cleanInitial = Const.createInitialWorkbook();

  const reimported = await Xlsx.importXlsxBuffer(
    xlsxBytes.buffer.slice(xlsxBytes.byteOffset, xlsxBytes.byteOffset + xlsxBytes.byteLength),
    cleanInitial
  );

  assert.equal(reimported.months.length, 2);
  assert.equal(reimported.employees.length, 4);

  const shiftMap = Scheduler.buildShiftMap(reimported.shiftModels);
  const emp2 = reimported.employees.find((e) => e.name === 'Funcionário 02');
  assert.equal(shiftMap[emp2.defaultShiftId].name, 'Turno 10h');
  assert.equal(emp2.weeklyOffDow, 3); // quarta-feira

  const emp3 = reimported.employees.find((e) => e.name === 'Funcionário 03');
  assert.equal(shiftMap[emp3.defaultShiftId].name, 'Turno 07h');
  assert.equal(emp3.weeklyOffDow, 4); // quinta-feira

  const emp4 = reimported.employees.find((e) => e.name === 'Funcionário 04');
  assert.equal(emp4.defaultShiftId, '');
  assert.equal(emp4.weeklyOffDow, null);

  // 20/01/2027 deve preservar nome e tipo do catálogo de São Sebastião - SP (Municipal)
  const h20Jan = reimported.holidays.find((h) => h.dateStr === '2027-01-20');
  assert.ok(h20Jan);
  assert.equal(h20Jan.name, 'Dia de São Sebastião (Padroeiro)');
  assert.equal(h20Jan.scope, 'Municipal');

  // Formatação irregular de turno ("08:00-12:00           13:30-17:30 ") continua reconhecida
  const parsedMessy = Xlsx.parseShiftValue('08:00-12:00           13:30-17:30 ');
  assert.equal(parsedMessy.type, 'shift_times');
  assert.equal(parsedMessy.p1Start, '08:00');
  assert.equal(parsedMessy.p1End, '12:00');
  assert.equal(parsedMessy.p2Start, '13:30');
  assert.equal(parsedMessy.p2End, '17:30');
});

test('Catálogo inicial de São Sebastião - SP e geração por regra para outros anos (Páscoa + fixos)', () => {
  const wb = Const.createInitialWorkbook();
  const city = Holidays.getActiveCity(wb);
  assert.equal(city.name, 'São Sebastião');
  assert.equal(city.ibge, '3550704');

  const h2027 = Holidays.getCityHolidays(wb, city.id, '2027', 'all');
  assert.equal(h2027.length, 14);
  assert.equal(h2027.filter((h) => h.scope === 'Nacional').length, 10);
  assert.equal(h2027.filter((h) => h.scope === 'Estadual').length, 1);
  assert.equal(h2027.filter((h) => h.scope === 'Municipal').length, 3);

  // Março, Maio e Julho de 2027 incluem municipais e estaduais
  const mar2027 = { key: '2027-03', year: 2027, monthIndex: 2, startDay: 1, cells: {} };
  const may2027 = { key: '2027-05', year: 2027, monthIndex: 4, startDay: 1, cells: {} };
  const jul2027 = { key: '2027-07', year: 2027, monthIndex: 6, startDay: 1, cells: {} };
  wb.employees = [{ id: 'emp_01', name: 'Funcionário 01', defaultShiftId: 'shift_08h', weeklyOffDow: 2 }];
  Holidays.applyHolidaysToMonth(wb, mar2027);
  Holidays.applyHolidaysToMonth(wb, may2027);
  Holidays.applyHolidaysToMonth(wb, jul2027);
  assert.equal(mar2027.cells['2027-03-16'].emp_01.type, 'feriado');
  assert.equal(mar2027.cells['2027-03-26'].emp_01.type, 'feriado');
  assert.equal(may2027.cells['2027-05-01'].emp_01.type, 'feriado');
  assert.equal(may2027.cells['2027-05-27'].emp_01.type, 'feriado');
  assert.equal(jul2027.cells['2027-07-09'].emp_01.type, 'feriado');

  // Ano 2028 (Páscoa em 16/04/2028 -> Sexta-feira Santa 14/04/2028, Corpus Christi 15/06/2028)
  const h2028 = Holidays.getCityHolidays(wb, city.id, '2028', 'all');
  assert.equal(h2028.length, 14);
  const gf2028 = h2028.find((h) => h.name === 'Sexta-feira Santa');
  const cc2028 = h2028.find((h) => h.name === 'Corpus Christi');
  assert.equal(gf2028.dateStr, '2028-04-14');
  assert.equal(cc2028.dateStr, '2028-06-15');
  assert.equal(cc2028.scope, 'Municipal');
  assert.ok(cc2028.note.includes('gerado por regra, confirmar na prefeitura'));
});

test('Todos os IDs estáticos referenciados em app.js existem no index.html e storage limpa chaves antigas', () => {
  const html = fs.readFileSync(path.join(__dirname, '..', 'index.html'), 'utf8');
  const js = fs.readFileSync(path.join(__dirname, '..', 'js', 'app.js'), 'utf8');
  const ids = [...js.matchAll(/\$\('([^']+)'\)/g)].map((m) => m[1]);
  const dynamicAllowed = new Set([
    'btn-toggle-alerts',
    'btn-inline-comp',
    'btn-empty-import-xlsx',
    'btn-empty-open-employees',
    'btn-confirm-hol-api',
    'btn-cancel-hol-api'
  ]);
  const missing = [...new Set(ids)].filter((id) => !dynamicAllowed.has(id) && !html.includes(`id="${id}"`));
  assert.ok(html.includes('id="sort-employees"'));
  assert.ok(js.includes('getOrderedEmployees'));
  assert.deepEqual(missing, [], `IDs ausentes no index.html: ${missing.join(', ')}`);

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
    global.localStorage.setItem('escala5x2_admin_pass_hash', 'old_hash');
    global.sessionStorage.setItem('escala5x2_admin_session', '1');
    const StorageMod = require('../js/storage.js');
    assert.equal(StorageMod.DEFAULT_ADMIN_PASS, undefined);
    assert.equal(StorageMod.hashPassword, undefined);
    StorageMod.loadWorkbook();
    assert.equal(global.localStorage.getItem('escala5x2_admin_pass_hash'), null);
    assert.equal(global.sessionStorage.getItem('escala5x2_admin_session'), null);
  } finally {
    global.localStorage = prevLocal;
    global.sessionStorage = prevSession;
  }
});

test('.gitignore bloqueia arquivos *.xlsx, backups .json e tests/nomes-proibidos.local.txt', () => {
  const gi = fs.readFileSync(path.join(__dirname, '..', '.gitignore'), 'utf8');
  assert.ok(gi.includes('*.xlsx'));
  assert.ok(gi.includes('*.json'));
  assert.ok(gi.includes('tests/nomes-proibidos.local.txt'));
});

test('Contadores de conformidade são consistentes: soma = linhas da matriz, Sem dados, Incompleta e 56h Fora da regra', () => {
  const wb = createSampleTestWorkbook();
  const jan = wb.months[1];
  // Funcionário 01 na 2ª semana (04..10/01): completo com 5 turnos de 8h = 40h (< 42h informado -> Atenção)
  // Funcionário 02 na 2ª semana: só domingo 10/01 FOLGA e seg..sáb vazios (dentro do período preenchido) -> Incompleta
  // Funcionário 03 na 4ª semana (18..24/01): nenhuma célula preenchida -> Sem dados
  // Funcionário 01 na 5ª semana (25..31/01): 7 turnos de 8h = 56h -> Fora da regra
  for (let d = 25; d <= 31; d++) {
    jan.cells[`2027-01-${d}`] = jan.cells[`2027-01-${d}`] || {};
    jan.cells[`2027-01-${d}`].emp_01 = { type: 'shift', shiftId: 'shift_08h' };
  }
  delete jan.cells['2027-01-20'].emp_03;
  delete jan.cells['2027-01-24'].emp_03;

  const comp = Legal.validateMonthCompliance(jan, wb);
  const sc = comp.summaryCounts;
  const matrixRows = Object.keys(comp.weeklyMatrix).length;
  assert.equal(sc.ok + sc.warn + sc.danger + sc.incomplete + sc.noData, matrixRows);
  assert.equal(sc.totalRows, matrixRows);

  assert.equal(comp.weeklyMatrix['2|emp_01'].status, 'warn');       // 40h < 42h informado
  assert.equal(comp.weeklyMatrix['2|emp_02'].status, 'incomplete'); // só dias úteis vazios
  assert.equal(comp.weeklyMatrix['4|emp_03'].status, 'no_data');    // sem lançamentos
  assert.equal(comp.weeklyMatrix['5|emp_01'].status, 'danger');     // 56h > 42h

  // Alertas detalhados contêm apenas Atenção e Fora da regra (nada de Incompleta ou Sem dados)
  assert.ok(comp.alerts.every((a) => a.severity === 'danger' || a.severity === 'warn'));
});

test('Dezembro/2026 inicia no dia 14 (3ª semana) e PDF gera exatamente 1 semana por página', () => {
  const wb = createSampleTestWorkbook();
  const dec = wb.months[0];
  const decWeeks = Scheduler.buildMonthWeeks(dec.year, dec.monthIndex, 14);
  assert.equal(decWeeks.length, 3);
  assert.equal(decWeeks[0].weekLabel, '3ª semana');
  assert.equal(decWeeks[0].slots[0].dateStr, '2026-12-14');

  // Adiciona 18 funcionários fictícios para validar que 18 linhas ainda cabem em 1 página por semana
  wb.employees = Array.from({ length: 18 }, (_, i) => ({
    id: `emp_${i + 1}`,
    name: `Funcionário ${String(i + 1).padStart(2, '0')}`,
    defaultShiftId: 'shift_08h',
    weeklyOffDow: 2,
    informedHours: 42
  }));
  const decForPdf = Object.assign({}, dec, { startDay: 14 });
  const pdfBytes = Exporter.buildPdfBytes(wb, decForPdf);
  const pdfText = Buffer.from(pdfBytes).toString('latin1');
  assert.ok(pdfText.includes('/Count 3 '), 'Dezembro (3 semanas) deve gerar exatamente 3 páginas no PDF');
  assert.ok(pdfText.includes('14/dez') && pdfText.includes('21/dez') && pdfText.includes('28/dez'));
});
