/**
 * Salvamento automático no navegador (localStorage) e backup em arquivo JSON
 * (tanto da escala completa quanto da tabela de regras legais).
 */
(function (root) {
  'use strict';

  const STORAGE_KEY = 'escala5x2_v2_workbook';
  const API_KEY_STORAGE = 'escala5x2_feriados_api_key';
  const ADMIN_PASS_KEY = 'escala5x2_admin_pass_hash';
  const ADMIN_SESSION_KEY = 'escala5x2_admin_session';
  const DEFAULT_ADMIN_PASS = 'admin123';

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

    const cities = (Array.isArray(data.cities) && data.cities.length > 0)
      ? data.cities
      : Holidays.createDefaultCities();
    const activeCityId = data.activeCityId || cities[0].id;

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
      months: data.months || []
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

  function hashPassword(plain) {
    const str = 'escala5x2_salt:' + String(plain || '');
    let h1 = 0x811c9dc5;
    let h2 = 0x9e3779b9;
    for (let i = 0; i < str.length; i++) {
      const ch = str.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 0x01000193) >>> 0;
      h2 = Math.imul(h2 ^ (ch + i), 0x85ebca6b) >>> 0;
    }
    return `h1_${h1.toString(16).padStart(8, '0')}_${h2.toString(16).padStart(8, '0')}`;
  }

  function verifyAdminPassword(plain) {
    let savedHash = null;
    try {
      savedHash = typeof localStorage !== 'undefined' ? localStorage.getItem(ADMIN_PASS_KEY) : null;
    } catch (_) {}
    const expected = savedHash || hashPassword(DEFAULT_ADMIN_PASS);
    return hashPassword(plain) === expected;
  }

  function setAdminPassword(newPlain) {
    const clean = String(newPlain || '');
    if (clean.length < 4) {
      throw new Error('A nova senha deve ter pelo menos 4 caracteres.');
    }
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(ADMIN_PASS_KEY, hashPassword(clean));
      }
    } catch (_) {}
  }

  function isAdminAuthenticated() {
    try {
      return typeof sessionStorage !== 'undefined' && sessionStorage.getItem(ADMIN_SESSION_KEY) === '1';
    } catch (_) {
      return false;
    }
  }

  function setAdminAuthenticated(flag) {
    try {
      if (typeof sessionStorage === 'undefined') return;
      if (flag) sessionStorage.setItem(ADMIN_SESSION_KEY, '1');
      else sessionStorage.removeItem(ADMIN_SESSION_KEY);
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
    saveApiKey,
    DEFAULT_ADMIN_PASS,
    hashPassword,
    verifyAdminPassword,
    setAdminPassword,
    isAdminAuthenticated,
    setAdminAuthenticated
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaStorage = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
