/**
 * Constantes, modelos padrão e configuração legal inicial do Escala 5x2.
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
   * Retorna uma estrutura inicial limpa (sem dados pessoais ou escala preenchida),
   * pronta para importação via Excel (.xlsx) ou cadastro no /admin.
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
      }
    ];

    const cities = Holidays ? Holidays.createDefaultCities() : [{ id: 'city_br', name: 'Padrão Nacional', uf: 'BR', ibge: '' }];
    const holidays = Holidays ? Holidays.createInitialHolidays() : [];

    const now = new Date();
    const initYear = now.getFullYear();
    const initMonthIndex = now.getMonth();
    const initKey = `${initYear}-${String(initMonthIndex + 1).padStart(2, '0')}`;

    return {
      activeMonthKey: initKey,
      activeCityId: cities[0].id,
      cities,
      holidaysSource: Holidays ? Holidays.DEFAULT_REFERENCE_SOURCE : 'Calendário Nacional Padrão (offline)',
      holidaysLastUpdate: Holidays ? Holidays.DEFAULT_LAST_UPDATE : '06/12/2026',
      employees: [],
      shiftModels,
      holidays,
      legalConfig: createDefaultLegalConfig(),
      months: [
        {
          key: initKey,
          year: initYear,
          monthIndex: initMonthIndex,
          startDay: 1,
          cells: {},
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
