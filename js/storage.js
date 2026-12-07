/**
 * Salvamento automático no navegador (localStorage) e backup em arquivo JSON
 * (tanto da escala completa quanto da tabela de regras legais).
 */
(function (root) {
  'use strict';

  const STORAGE_KEY = 'escala5x2_v2_workbook';
  const API_KEY_STORAGE = 'escala5x2_feriados_api_key';

  const Const =
    typeof module !== 'undefined' && module.exports
      ? require('./constants.js')
      : root.EscalaConst;
  const Holidays =
    typeof module !== 'undefined' && module.exports
      ? require('./holidays.js')
      : root.EscalaHolidays;

  function normalizeWorkbook(data) {
    const defLegal = Const.createDefaultLegalConfig();
    const legal = Object.assign({}, defLegal, data.legalConfig || {});
    if (!Array.isArray(legal.periods) || legal.periods.length === 0) legal.periods = defLegal.periods;
    if (!Array.isArray(legal.sources) || legal.sources.length === 0) legal.sources = defLegal.sources;

    const cities = (Array.isArray(data.cities) && data.cities.length > 0 && data.cities[0].id !== 'city_br')
      ? data.cities
      : Holidays.createDefaultCities();
    const activeCityId = (data.activeCityId && data.activeCityId !== 'city_br') ? data.activeCityId : cities[0].id;

    // Se vier de versão anterior sem os 14 feriados de 2027, mescla os feriados embutidos sem perder os cadastrados
    const existingHolidays = Array.isArray(data.holidays) ? data.holidays : [];
    const defaultHolidays = Holidays.createInitialHolidays();
    const byDate = {};
    defaultHolidays.forEach((dh) => {
      byDate[dh.dateStr] = dh;
    });
    existingHolidays.forEach((eh) => {
      if (!eh || !eh.dateStr) return;
      const cur = byDate[eh.dateStr];
      if (!cur || (eh.name && eh.name !== 'Feriado Municipal' && eh.name !== 'Confraternização Universal')) {
        byDate[eh.dateStr] = Object.assign(
          {
            id: eh.id || `hol_${eh.dateStr.replace(/-/g, '_')}`,
            scope: eh.scope || 'Nacional',
            uf: eh.scope === 'Nacional' ? null : (eh.uf || 'SP'),
            cityId: eh.scope === 'Municipal' ? (eh.cityId || activeCityId) : null,
            legalBasis: eh.legalBasis || '',
            note: eh.scope === 'Municipal' ? (eh.note || 'Confirme na prefeitura') : (eh.note || '')
          },
          eh
        );
      }
    });

    const employees = (data.employees || []).map((emp) =>
      Object.assign(
        {
          regime: 'normal_5x2',
          contractHours: emp.informedHours != null ? emp.informedHours : 42,
          biweeklySunday: false
        },
        emp
      )
    );

    const months = (data.months || []).map((m) => {
      if (m && m.key === '2026-12' && (!m.startDay || m.startDay < 14)) {
        const hasEarlyCells = Object.keys(m.cells || {}).some((dStr) => {
          if (!dStr.startsWith('2026-12-')) return false;
          const dayNum = Number(dStr.slice(8, 10));
          return dayNum >= 1 && dayNum < 14 && Object.keys(m.cells[dStr] || {}).length > 0;
        });
        if (!hasEarlyCells) {
          return Object.assign({}, m, { startDay: 14 });
        }
      }
      return m;
    });

    return {
      activeMonthKey: data.activeMonthKey,
      activeCityId,
      cities,
      holidaysSource: data.holidaysSource || Holidays.DEFAULT_REFERENCE_SOURCE,
      holidaysLastUpdate: data.holidaysLastUpdate || Holidays.DEFAULT_LAST_UPDATE,
      employees,
      shiftModels: data.shiftModels || [],
      holidays: Object.values(byDate).sort((a, b) => String(a.dateStr).localeCompare(String(b.dateStr))),
      legalConfig: legal,
      months
    };
  }

  function saveWorkbook(workbook) {
    try {
      const payload = {
        version: 3,
        savedAt: new Date().toISOString(),
        activeMonthKey: workbook.activeMonthKey,
        activeCityId: workbook.activeCityId,
        cities: workbook.cities,
        holidaysSource: workbook.holidaysSource,
        holidaysLastUpdate: workbook.holidaysLastUpdate,
        employees: workbook.employees,
        shiftModels: workbook.shiftModels,
        holidays: workbook.holidays,
        legalConfig: workbook.legalConfig || Const.createDefaultLegalConfig(),
        months: workbook.months
      };
      localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
      return true;
    } catch (err) {
      console.warn('Erro ao salvar no localStorage:', err);
      return false;
    }
  }

  function loadWorkbook() {
    try {
      try { localStorage.removeItem('escala5x2_v1_workbook'); } catch (_) {}
      // Limpeza de chaves antigas de autenticação removida
      try { localStorage.removeItem('escala5x2_admin_pass_hash'); } catch (_) {}
      try { sessionStorage.removeItem('escala5x2_admin_session'); } catch (_) {}
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) {
        return { isFirstVisit: true, data: Const.createInitialWorkbook() };
      }
      const parsed = JSON.parse(raw);
      if (!parsed || !Array.isArray(parsed.months) || !Array.isArray(parsed.employees)) {
        throw new Error('Dados inválidos');
      }
      return { isFirstVisit: false, data: normalizeWorkbook(parsed) };
    } catch (err) {
      console.warn('Erro ao ler dados salvos, carregando padrão:', err);
      return { isFirstVisit: true, data: Const.createInitialWorkbook() };
    }
  }

  function downloadBackupJSON(workbook) {
    const payload = {
      app: 'Escala5x2',
      version: 3,
      exportedAt: new Date().toISOString(),
      activeMonthKey: workbook.activeMonthKey,
      activeCityId: workbook.activeCityId,
      cities: workbook.cities,
      holidaysSource: workbook.holidaysSource,
      holidaysLastUpdate: workbook.holidaysLastUpdate,
      employees: workbook.employees,
      shiftModels: workbook.shiftModels,
      holidays: workbook.holidays,
      legalConfig: workbook.legalConfig,
      months: workbook.months
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'escala-5x2-backup.json';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function parseBackupFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const data = JSON.parse(String(reader.result || ''));
          if (!Array.isArray(data.months) || !Array.isArray(data.employees) || !Array.isArray(data.shiftModels)) {
            reject(new Error('O arquivo selecionado não é um backup válido do Escala 5x2.'));
            return;
          }
          resolve(normalizeWorkbook(data));
        } catch (err) {
          reject(new Error('Não foi possível ler o arquivo JSON.'));
        }
      };
      reader.onerror = () => reject(new Error('Erro ao abrir o arquivo.'));
      reader.readAsText(file, 'UTF-8');
    });
  }

  /**
   * Exporta apenas a tabela de Regras Legais em JSON para atualização sem mexer no código.
   */
  function downloadLegalRulesJSON(legalConfig) {
    const payload = {
      app: 'Escala5x2-RegrasLegais',
      version: 1,
      exportedAt: new Date().toISOString(),
      legalConfig
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'regras-legais-escala-5x2.json';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  /**
   * Importa tabela de Regras Legais de arquivo JSON.
   */
  function parseLegalRulesFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        try {
          const parsed = JSON.parse(String(reader.result || ''));
          const cfg = parsed.legalConfig || parsed;
          if (!cfg || !Array.isArray(cfg.periods) || cfg.periods.length === 0) {
            reject(new Error('O arquivo JSON não contém uma tabela válida de regras legais (periods).'));
            return;
          }
          const def = Const.createDefaultLegalConfig();
          resolve(Object.assign({}, def, cfg));
        } catch (err) {
          reject(new Error('Erro ao ler o arquivo JSON de regras legais.'));
        }
      };
      reader.onerror = () => reject(new Error('Erro ao abrir o arquivo.'));
      reader.readAsText(file, 'UTF-8');
    });
  }

  function getSavedApiKey() {
    try {
      return localStorage.getItem(API_KEY_STORAGE) || '';
    } catch (_) {
      return '';
    }
  }

  function saveApiKey(key) {
    try {
      if (key) localStorage.setItem(API_KEY_STORAGE, String(key).trim());
      else localStorage.removeItem(API_KEY_STORAGE);
    } catch (_) {}
  }

  const exported = {
    saveWorkbook,
    loadWorkbook,
    downloadBackupJSON,
    parseBackupFile,
    downloadLegalRulesJSON,
    parseLegalRulesFile,
    getSavedApiKey,
    saveApiKey
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaStorage = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
