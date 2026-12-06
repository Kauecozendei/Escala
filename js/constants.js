/**
 * Constantes, modelos de turno, feriados e dados iniciais idênticos à planilha Escala.xlsx.
 * Compatível com navegador (window.EscalaConst) e Node.js (module.exports).
 */
(function (root) {
  'use strict';

  const Holidays =
    typeof module !== 'undefined' && module.exports
      ? require('./holidays.js')
      : root.EscalaHolidays;

  const MONTHS = [
    'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
    'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
  ];

  const MONTHS_SHORT = [
    'jan', 'fev', 'mar', 'abr', 'mai', 'jun',
    'jul', 'ago', 'set', 'out', 'nov', 'dez'
  ];

  const MONTHS_SHORT_EN = [
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
    'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
  ];

  // Colunas da planilha: Segunda (1) a Domingo (0)
  const WEEK_COLUMNS = [
    { dow: 1, label: 'Segunda' },
    { dow: 2, label: 'Terça' },
    { dow: 3, label: 'Quarta' },
    { dow: 4, label: 'Quinta' },
    { dow: 5, label: 'Sexta' },
    { dow: 6, label: 'Sábado' },
    { dow: 0, label: 'Domingo' }
  ];

  // Paleta de cores suaves e bem legíveis para diferenciar turnos
  const SHIFT_COLOR_PALETTE = [
    { bg: '#DBEAFE', text: '#1E40AF', label: 'Azul' },
    { bg: '#D1FAE5', text: '#065F46', label: 'Verde' },
    { bg: '#EDE9FE', text: '#5B21B6', label: 'Roxo' },
    { bg: '#FCE7F3', text: '#9D174D', label: 'Rosa' },
    { bg: '#CFFAFE', text: '#155E75', label: 'Ciano' },
    { bg: '#FFEDD5', text: '#9A3412', label: 'Laranja' },
    { bg: '#ECFCCB', text: '#3F6212', label: 'Lima' },
    { bg: '#E0E7FF', text: '#3730A3', label: 'Índigo' }
  ];

  /**
   * Formata YYYY-MM-DD para uma data.
   */
  function fmtDate(year, monthIndex, day) {
    return `${year}-${String(monthIndex + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  }

  /**
   * Retorna os dados iniciais exatos extraídos da planilha Escala.xlsx.
   */
  function createInitialWorkbook() {
    const shiftModels = [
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

    const rawEmployees = [
      { id: 'emp_cleidiana', name: 'Cleidiana', defaultShiftId: 'shift_08h', weeklyOffDow: 2, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_david', name: 'David Silva', defaultShiftId: 'shift_10h', weeklyOffDow: 3, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_edlane', name: 'Edlane Santos', defaultShiftId: 'shift_07h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_eliane', name: 'Eliane Pardinho', defaultShiftId: 'shift_07h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_igor', name: 'Igor', defaultShiftId: 'shift_08h', weeklyOffDow: 2, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_jeferson', name: 'Jeferson Silva', defaultShiftId: 'shift_08h', weeklyOffDow: 3, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_josefa', name: 'Josefa', defaultShiftId: 'shift_08h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_luiz', name: 'Luiz', defaultShiftId: 'shift_08h', weeklyOffDow: 5, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_maira', name: 'Maira', defaultShiftId: 'shift_08h', weeklyOffDow: 6, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_maria_edilania', name: 'Maria Edilania', defaultShiftId: 'shift_08h', weeklyOffDow: 1, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_maria_jose', name: 'Maria José', defaultShiftId: 'shift_08h', weeklyOffDow: 2, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_maria_rosemary', name: 'Maria Rosemary', defaultShiftId: 'shift_08h', weeklyOffDow: 3, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_paula', name: 'Paula', defaultShiftId: 'shift_08h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_simone', name: 'Simone', defaultShiftId: 'shift_08h', weeklyOffDow: 5, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_tatiane', name: 'Tatiane', defaultShiftId: 'shift_08h', weeklyOffDow: 1, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_thais', name: 'Thais', defaultShiftId: 'shift_08h', weeklyOffDow: 2, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_thomas', name: 'Thomas', defaultShiftId: 'shift_08h', weeklyOffDow: 3, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false },
      { id: 'emp_vania', name: 'Vania', defaultShiftId: 'shift_08h', weeklyOffDow: 4, informedHours: 42, contractHours: 42, regime: 'normal_5x2', biweeklySunday: false }
    ];

    const cities = Holidays ? Holidays.createDefaultCities() : [{ id: 'city_3550704', name: 'São Sebastião', uf: 'SP', ibge: '3550704' }];
    const holidays = Holidays ? Holidays.createInitialHolidays() : [
      { id: 'hol_2026_12_25', dateStr: '2026-12-25', name: 'Natal', scope: 'Nacional', uf: null, cityId: null, legalBasis: '', note: '' },
      { id: 'hol_2027_01_01', dateStr: '2027-01-01', name: 'Ano Novo', scope: 'Nacional', uf: null, cityId: null, legalBasis: '', note: '' },
      { id: 'hol_2027_01_20', dateStr: '2027-01-20', name: 'Dia de São Sebastião (Padroeiro)', scope: 'Municipal', uf: 'SP', cityId: 'city_3550704', legalBasis: 'Feriado municipal', note: 'Confirme na prefeitura' }
    ];

    // Helper para preencher células
    function setCell(cells, dateStr, empId, value) {
      if (!cells[dateStr]) cells[dateStr] = {};
      cells[dateStr][empId] = value;
    }

    function setHolidayAll(cells, dateStr) {
      rawEmployees.forEach((e) => setCell(cells, dateStr, e.id, { type: 'feriado' }));
    }

    function setFolgaAll(cells, dateStr) {
      rawEmployees.forEach((e) => setCell(cells, dateStr, e.id, { type: 'folga' }));
    }

    // ---- Mês 1: Dezembro/2026 (iniciando na 3ª semana, 16/12, conforme Escala.xlsx) ----
    const decCells = {};
    // 3ª semana (16 a 20/12) — Domingo (20/12) pré-configurado como FOLGA para toda a equipe (loja fechada)
    setFolgaAll(decCells, '2026-12-20');
    setCell(decCells, '2026-12-16', 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' });
    setCell(decCells, '2026-12-17', 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' });
    setCell(decCells, '2026-12-18', 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' });
    setCell(decCells, '2026-12-19', 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' });

    setCell(decCells, '2026-12-16', 'emp_david', { type: 'folga' });
    setCell(decCells, '2026-12-17', 'emp_david', { type: 'shift', shiftId: 'shift_10h' });
    setCell(decCells, '2026-12-18', 'emp_david', { type: 'shift', shiftId: 'shift_10h' });
    setCell(decCells, '2026-12-19', 'emp_david', { type: 'shift', shiftId: 'shift_10h' });

    setCell(decCells, '2026-12-16', 'emp_eliane', { type: 'shift', shiftId: 'shift_07h' });
    setCell(decCells, '2026-12-17', 'emp_eliane', { type: 'folga' });
    setCell(decCells, '2026-12-18', 'emp_eliane', { type: 'shift', shiftId: 'shift_07h' });
    setCell(decCells, '2026-12-19', 'emp_eliane', { type: 'shift', shiftId: 'shift_07h' });

    // 4ª semana (21 a 27/12) — Domingo (27/12) pré-configurado como FOLGA para toda a equipe
    setHolidayAll(decCells, '2026-12-25');
    setFolgaAll(decCells, '2026-12-27');
    [21, 23, 24, 26].forEach((d) => setCell(decCells, fmtDate(2026, 11, d), 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' }));
    setCell(decCells, '2026-12-22', 'emp_cleidiana', { type: 'folga' });

    [21, 22, 24, 26].forEach((d) => setCell(decCells, fmtDate(2026, 11, d), 'emp_david', { type: 'shift', shiftId: 'shift_10h' }));
    setCell(decCells, '2026-12-23', 'emp_david', { type: 'folga' });

    [21, 22, 23, 26].forEach((d) => setCell(decCells, fmtDate(2026, 11, d), 'emp_edlane', { type: 'shift', shiftId: 'shift_07h' }));
    setCell(decCells, '2026-12-24', 'emp_edlane', { type: 'folga' });

    // 5ª semana (28 a 31/12)
    [28, 30, 31].forEach((d) => setCell(decCells, fmtDate(2026, 11, d), 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' }));
    setCell(decCells, '2026-12-29', 'emp_cleidiana', { type: 'folga' });

    [28, 29, 31].forEach((d) => setCell(decCells, fmtDate(2026, 11, d), 'emp_david', { type: 'shift', shiftId: 'shift_10h' }));
    setCell(decCells, '2026-12-30', 'emp_david', { type: 'folga' });

    [28, 29, 30].forEach((d) => setCell(decCells, fmtDate(2026, 11, d), 'emp_edlane', { type: 'shift', shiftId: 'shift_07h' }));
    setCell(decCells, '2026-12-31', 'emp_edlane', { type: 'folga' });

    // ---- Mês 2: Janeiro/2027 (01/01 a 31/01, semanas 1ª a 5ª) ----
    const janCells = {};
    // 1ª semana (01 a 03/01)
    setHolidayAll(janCells, '2027-01-01');
    setCell(janCells, '2027-01-02', 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' });
    setCell(janCells, '2027-01-02', 'emp_david', { type: 'shift', shiftId: 'shift_10h' });
    setCell(janCells, '2027-01-02', 'emp_eliane', { type: 'shift', shiftId: 'shift_07h' });
    setFolgaAll(janCells, '2027-01-03');

    // Helper para semanas completas padrão (2ª, 3ª e 5ª de Janeiro)
    function fillStandardWeekJan(mondayDay) {
      // Cleidiana: folga terça (+1) e domingo (+6)
      [0, 2, 3, 4, 5].forEach((off) =>
        setCell(janCells, fmtDate(2027, 0, mondayDay + off), 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' })
      );
      setCell(janCells, fmtDate(2027, 0, mondayDay + 1), 'emp_cleidiana', { type: 'folga' });
      setCell(janCells, fmtDate(2027, 0, mondayDay + 6), 'emp_cleidiana', { type: 'folga' });

      // David: folga quarta (+2) e domingo (+6)
      [0, 1, 3, 4, 5].forEach((off) =>
        setCell(janCells, fmtDate(2027, 0, mondayDay + off), 'emp_david', { type: 'shift', shiftId: 'shift_10h' })
      );
      setCell(janCells, fmtDate(2027, 0, mondayDay + 2), 'emp_david', { type: 'folga' });
      setCell(janCells, fmtDate(2027, 0, mondayDay + 6), 'emp_david', { type: 'folga' });

      // Edlane: folga quinta (+3) e domingo (+6)
      [0, 1, 2, 4, 5].forEach((off) =>
        setCell(janCells, fmtDate(2027, 0, mondayDay + off), 'emp_edlane', { type: 'shift', shiftId: 'shift_07h' })
      );
      setCell(janCells, fmtDate(2027, 0, mondayDay + 3), 'emp_edlane', { type: 'folga' });
      setCell(janCells, fmtDate(2027, 0, mondayDay + 6), 'emp_edlane', { type: 'folga' });
    }

    fillStandardWeekJan(4);  // 2ª semana (04 a 10/01)
    setFolgaAll(janCells, '2027-01-10'); // Domingo 10/01 FOLGA para todos (loja fechada)
    fillStandardWeekJan(11); // 3ª semana (11 a 17/01)
    setFolgaAll(janCells, '2027-01-17'); // Domingo 17/01 FOLGA para todos (loja fechada)

    // 4ª semana (18 a 24/01) - com feriado 20/01 (quarta)
    setHolidayAll(janCells, '2027-01-20');
    setFolgaAll(janCells, '2027-01-24');

    [18, 21, 22, 23].forEach((d) => setCell(janCells, fmtDate(2027, 0, d), 'emp_cleidiana', { type: 'shift', shiftId: 'shift_08h' }));
    setCell(janCells, '2027-01-19', 'emp_cleidiana', { type: 'folga' });

    [18, 19, 21, 22, 23].forEach((d) => setCell(janCells, fmtDate(2027, 0, d), 'emp_david', { type: 'shift', shiftId: 'shift_10h' }));
    // Nota: 20/01 é feriado (coincidindo com quarta-feira)

    [18, 19, 22, 23].forEach((d) => setCell(janCells, fmtDate(2027, 0, d), 'emp_edlane', { type: 'shift', shiftId: 'shift_07h' }));
    setCell(janCells, '2027-01-21', 'emp_edlane', { type: 'folga' });

    // Eliane Pardinho na segunda 18/01 tem turno 08h na planilha original
    setCell(janCells, '2027-01-18', 'emp_eliane', { type: 'shift', shiftId: 'shift_08h' });

    // 5ª semana (25 a 31/01)
    fillStandardWeekJan(25);
    setFolgaAll(janCells, '2027-01-31');

    return {
      activeMonthKey: '2026-12',
      activeCityId: cities[0].id,
      cities,
      holidaysSource: Holidays ? Holidays.DEFAULT_REFERENCE_SOURCE : 'https://feriadosapi.com/calendario/2027/SP/3550704',
      holidaysLastUpdate: Holidays ? Holidays.DEFAULT_LAST_UPDATE : '06/12/2026',
      employees: rawEmployees,
      shiftModels,
      holidays,
      legalConfig: createDefaultLegalConfig(),
      months: [
        {
          key: '2026-12',
          year: 2026,
          monthIndex: 11,
          startDay: 16, // Conforme Escala.xlsx (começa na 3ª semana, 16-Dec)
          cells: decCells,
          weekInformedHours: {} // Sobrescritas opcionais por `${weekIndex}|${empId}`
        },
        {
          key: '2027-01',
          year: 2027,
          monthIndex: 0,
          startDay: 1,
          cells: janCells,
          weekInformedHours: {}
        }
      ]
    };
  }

  /**
   * Configuração padrão das regras legais (EC 141/2026, Decreto 13.173/2026, CLT e STF ADIs 8041/8042).
   * Todos os parâmetros são editáveis na tela "Regras legais" e exportáveis em JSON.
   */
  function createDefaultLegalConfig() {
    return {
      lastReviewDate: '06/12/2026',
      storeClosedSundays: true, // Loja fechada aos domingos: uma das folgas sempre no Domingo para toda a equipe
      sector: 'comercio', // 'comercio' (domingo 1x a cada 3 sem.) | 'demais' (domingo 1x a cada 4 sem.)
      holidayCountsAsRsr: false,
      useStfTolerance: true, // até 8h24/dia na transição de 42h sem hora extra diária
      stfToleranceMinutes: 504, // 8h24
      compensatoryCollectiveAgreement: false, // média de 2 RSR no mês com ao menos 1 folga/semana
      maxConsecutiveDays: 6,
      minIntraIntervalMinutes: 60, // 1h quando jornada > 6h
      minInterIntervalHours: 11,   // 11h entre jornadas
      comercioMaxWeeksWithoutSunday: 3,
      demaisMaxWeeksWithoutSunday: 4,
      periods: [
        {
          id: 'rule_anterior',
          label: 'Regra anterior (até 15/12/2026)',
          effectiveFrom: '1900-01-01',
          weeklyLimitHours: 44,
          dailyLimitHours: 8,
          minRsrPerWeek: 1,
          isTransition42h: false,
          source: 'CLT art. 58 e CF art. 7º, XIII (redação anterior)'
        },
        {
          id: 'rule_etapa1',
          label: '1ª etapa da transição (16/12/2026 a 15/12/2027)',
          effectiveFrom: '2026-12-16',
          weeklyLimitHours: 42,
          dailyLimitHours: 8,
          minRsrPerWeek: 2,
          isTransition42h: true,
          source: 'EC 141/2026 e Decreto 13.173/2026'
        },
        {
          id: 'rule_etapa2',
          label: '2ª etapa definitiva (a partir de 16/12/2027)',
          effectiveFrom: '2027-12-16',
          weeklyLimitHours: 40,
          dailyLimitHours: 8,
          minRsrPerWeek: 2,
          isTransition42h: false,
          source: 'EC 141/2026 e Portaria MTE 2.041/2026'
        }
      ],
      sources: [
        'Emenda Constitucional 141/2026 (planalto.gov.br)',
        'Decreto 13.173/2026',
        'Portaria MTE 2.041/2026',
        'Decisão cautelar do STF nas ADIs 8041 e 8042'
      ]
    };
  }

  const exported = {
    MONTHS,
    MONTHS_SHORT,
    MONTHS_SHORT_EN,
    WEEK_COLUMNS,
    SHIFT_COLOR_PALETTE,
    createInitialWorkbook,
    createDefaultLegalConfig
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaConst = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
