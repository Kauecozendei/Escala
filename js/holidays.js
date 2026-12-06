/**
 * Gerenciamento de Feriados (Nacionais, Estaduais e Municipais) e Cidades.
 * Dados iniciais embutidos de São Sebastião - SP (IBGE 3550704) para 2026/2027
 * e geração automática por regra (datas fixas + Páscoa) para outros anos.
 * Compatível com navegador (window.EscalaHolidays) e Node.js (module.exports).
 */
(function (root) {
  'use strict';

  const DEFAULT_REFERENCE_SOURCE = 'https://feriadosapi.com/calendario/2027/SP/3550704';
  const DEFAULT_LAST_UPDATE = '06/12/2026';

  function createDefaultCities() {
    return [
      {
        id: 'city_3550704',
        name: 'São Sebastião',
        uf: 'SP',
        ibge: '3550704'
      }
    ];
  }

  /**
   * Lista inicial embutida (funciona 100% offline):
   * - 25/12/2026 (Natal)
   * - 14 feriados de 2027 para São Sebastião - SP (10 nacionais, 1 estadual, 3 municipais)
   * Sem pontos facultativos nem datas comemorativas. Corpus Christi apenas 1x como Municipal.
   */
  function createInitialHolidays() {
    return [
      {
        id: 'hol_2026_12_25',
        dateStr: '2026-12-25',
        name: 'Natal',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_01_01',
        dateStr: '2027-01-01',
        name: 'Ano Novo',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_01_20',
        dateStr: '2027-01-20',
        name: 'Dia de São Sebastião (Padroeiro)',
        scope: 'Municipal',
        uf: 'SP',
        cityId: 'city_3550704',
        legalBasis: 'Feriado municipal',
        note: 'Feriado municipal: confirme na prefeitura'
      },
      {
        id: 'hol_2027_03_16',
        dateStr: '2027-03-16',
        name: 'Aniversário de São Sebastião',
        scope: 'Municipal',
        uf: 'SP',
        cityId: 'city_3550704',
        legalBasis: 'Feriado municipal',
        note: 'Feriado municipal: confirme na prefeitura'
      },
      {
        id: 'hol_2027_03_26',
        dateStr: '2027-03-26',
        name: 'Sexta-feira Santa',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_04_21',
        dateStr: '2027-04-21',
        name: 'Tiradentes',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_05_01',
        dateStr: '2027-05-01',
        name: 'Dia Mundial do Trabalho',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_05_27',
        dateStr: '2027-05-27',
        name: 'Corpus Christi',
        scope: 'Municipal',
        uf: 'SP',
        cityId: 'city_3550704',
        legalBasis: 'Decreto Municipal nº 8.066/2021',
        note: 'Feriado municipal: confirme na prefeitura'
      },
      {
        id: 'hol_2027_07_09',
        dateStr: '2027-07-09',
        name: 'Revolução Constitucionalista de 1932',
        scope: 'Estadual',
        uf: 'SP',
        cityId: null,
        legalBasis: 'Lei Estadual nº 9.497/1997',
        note: ''
      },
      {
        id: 'hol_2027_09_07',
        dateStr: '2027-09-07',
        name: 'Independência do Brasil',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_10_12',
        dateStr: '2027-10-12',
        name: 'Nossa Senhora Aparecida',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_11_02',
        dateStr: '2027-11-02',
        name: 'Finados',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_11_15',
        dateStr: '2027-11-15',
        name: 'Proclamação da República',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_11_20',
        dateStr: '2027-11-20',
        name: 'Consciência Negra',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      },
      {
        id: 'hol_2027_12_25',
        dateStr: '2027-12-25',
        name: 'Natal',
        scope: 'Nacional',
        uf: null,
        cityId: null,
        legalBasis: '',
        note: ''
      }
    ];
  }

  /**
   * Normaliza o tipo de feriado; retorna null para ponto facultativo ou data comemorativa.
   */
  function normalizeHolidayType(rawType) {
    const clean = String(rawType || '').trim().toLowerCase();
    if (!clean) return null;
    if (clean.includes('facultativo') || clean.includes('comemorativ') || clean.includes('convencional')) {
      return null;
    }
    if (clean === 'nacional' || clean.includes('feriado nacional')) return 'Nacional';
    if (clean === 'estadual' || clean.includes('feriado estadual')) return 'Estadual';
    if (clean === 'municipal' || clean.includes('feriado municipal')) return 'Municipal';
    return null;
  }

  const FORBIDDEN_KEYWORDS = [
    'ponto facultativo',
    'facultativo',
    'carnaval',
    'quarta-feira de cinzas',
    'cinzas',
    'dia do professor',
    'dia das mães',
    'dia das maes',
    'dia dos pais',
    'dia dos namorados',
    'véspera de natal',
    'vespera de natal',
    'véspera de ano novo',
    'vespera de ano novo',
    'halloween'
  ];

  function isAllowedHoliday(rawType, rawName) {
    const scope = normalizeHolidayType(rawType);
    if (!scope) return false;
    const nameLower = String(rawName || '').toLowerCase();
    if (FORBIDDEN_KEYWORDS.some((kw) => nameLower.includes(kw))) return false;
    return true;
  }

  function getActiveCity(workbook) {
    const cities = (workbook && Array.isArray(workbook.cities) && workbook.cities.length > 0)
      ? workbook.cities
      : createDefaultCities();
    const found = cities.find((c) => c.id === (workbook && workbook.activeCityId));
    return found || cities[0];
  }

  function holidayAppliesToCity(h, city) {
    if (!h) return false;
    if (h.scope === 'Nacional') return true;
    if (!city) return true;
    if (h.scope === 'Estadual') {
      return !h.uf || String(h.uf).toUpperCase() === String(city.uf).toUpperCase();
    }
    if (h.scope === 'Municipal') {
      return !h.cityId || h.cityId === city.id;
    }
    return false;
  }

  function fmtYmd(dt) {
    return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
  }

  /**
   * Calcula o domingo de Páscoa (algoritmo gregoriano) para qualquer ano.
   */
  function calculateEasterSunday(year) {
    const a = year % 19;
    const b = Math.floor(year / 100);
    const c = year % 100;
    const d = Math.floor(b / 4);
    const e = b % 4;
    const f = Math.floor((b + 8) / 25);
    const g = Math.floor((b - f + 1) / 3);
    const h = (19 * a + b - d - g + 15) % 30;
    const i = Math.floor(c / 4);
    const k = c % 4;
    const l = (32 + 2 * e + 2 * i - h - k) % 7;
    const m = Math.floor((a + 11 * h + 22 * l) / 451);
    const month = Math.floor((h + l - 7 * m + 114) / 31); // 3=Mar, 4=Abr
    const day = ((h + l - 7 * m + 114) % 31) + 1;
    return new Date(year, month - 1, day);
  }

  /**
   * Gera feriados por regra para anos diferentes de 2026 e 2027 (fixos + móveis pela Páscoa).
   */
  function generateHolidaysForYear(year, city) {
    const y = Number(year);
    if (!y || y === 2026 || y === 2027) return [];
    const activeCity = city || createDefaultCities()[0];
    const cityId = activeCity.id || 'city_3550704';
    const uf = activeCity.uf || 'SP';
    const ruleNote = 'gerado por regra, confirmar na prefeitura';

    const easter = calculateEasterSunday(y);
    const goodFriday = new Date(easter.getFullYear(), easter.getMonth(), easter.getDate() - 2);
    const corpusChristi = new Date(easter.getFullYear(), easter.getMonth(), easter.getDate() + 60);

    const fixed = [
      { mmdd: '01-01', name: 'Ano Novo', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '01-20', name: 'Dia de São Sebastião (Padroeiro)', scope: 'Municipal', uf, cityId },
      { mmdd: '03-16', name: 'Aniversário de São Sebastião', scope: 'Municipal', uf, cityId },
      { mmdd: '04-21', name: 'Tiradentes', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '05-01', name: 'Dia Mundial do Trabalho', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '07-09', name: 'Revolução Constitucionalista de 1932', scope: 'Estadual', uf: 'SP', cityId: null },
      { mmdd: '09-07', name: 'Independência do Brasil', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '10-12', name: 'Nossa Senhora Aparecida', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '11-02', name: 'Finados', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '11-15', name: 'Proclamação da República', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '11-20', name: 'Consciência Negra', scope: 'Nacional', uf: null, cityId: null },
      { mmdd: '12-25', name: 'Natal', scope: 'Nacional', uf: null, cityId: null }
    ];

    const list = fixed.map((f) => {
      const dateStr = `${y}-${f.mmdd}`;
      return {
        id: `hol_rule_${dateStr.replace(/-/g, '_')}`,
        dateStr,
        name: f.name,
        scope: f.scope,
        uf: f.uf,
        cityId: f.cityId,
        legalBasis: '',
        note: ruleNote
      };
    });

    const gfStr = fmtYmd(goodFriday);
    list.push({
      id: `hol_rule_${gfStr.replace(/-/g, '_')}`,
      dateStr: gfStr,
      name: 'Sexta-feira Santa',
      scope: 'Nacional',
      uf: null,
      cityId: null,
      legalBasis: '',
      note: ruleNote
    });

    const ccStr = fmtYmd(corpusChristi);
    list.push({
      id: `hol_rule_${ccStr.replace(/-/g, '_')}`,
      dateStr: ccStr,
      name: 'Corpus Christi',
      scope: 'Municipal',
      uf,
      cityId,
      legalBasis: '',
      note: ruleNote
    });

    return list.sort((a, b) => a.dateStr.localeCompare(b.dateStr));
  }

  /**
   * Garante que feriados de um ano específico (fora 2026/2027) existam no workbook,
   * sem sobrescrever feriados já cadastrados manualmente.
   */
  function ensureHolidaysForYear(workbook, year) {
    const y = Number(year);
    if (!workbook || !y || y === 2026 || y === 2027) return false;
    if (!Array.isArray(workbook.holidays)) workbook.holidays = createInitialHolidays();
    const city = getActiveCity(workbook);
    const prefix = `${y}-`;
    const alreadyHasYear = workbook.holidays.some(
      (h) => String(h.dateStr || '').startsWith(prefix) && holidayAppliesToCity(h, city)
    );
    if (alreadyHasYear) return false;

    const generated = generateHolidaysForYear(y, city);
    let added = false;
    generated.forEach((item) => {
      const exists = workbook.holidays.some(
        (h) => h.dateStr === item.dateStr && holidayAppliesToCity(h, city)
      );
      if (!exists) {
        workbook.holidays.push(item);
        added = true;
      }
    });
    if (added) {
      workbook.holidays.sort((a, b) => String(a.dateStr).localeCompare(String(b.dateStr)));
    }
    return added;
  }

  /**
   * Retorna os feriados aplicáveis à cidade e opcionalmente filtrados por ano/tipo.
   */
  function getCityHolidays(workbook, cityId, yearFilter, scopeFilter) {
    const cities = (workbook && workbook.cities) || createDefaultCities();
    const city = cities.find((c) => c.id === cityId) || cities[0];
    if (workbook && yearFilter && yearFilter !== 'all') {
      ensureHolidaysForYear(workbook, Number(yearFilter));
    }
    const all = (workbook && Array.isArray(workbook.holidays)) ? workbook.holidays : createInitialHolidays();

    return all
      .filter((h) => holidayAppliesToCity(h, city))
      .filter((h) => !yearFilter || yearFilter === 'all' || String(h.dateStr || '').startsWith(String(yearFilter)))
      .filter((h) => !scopeFilter || scopeFilter === 'all' || h.scope === scopeFilter)
      .sort((a, b) => String(a.dateStr).localeCompare(String(b.dateStr)));
  }

  function getHolidayForDate(dateStr, holidays, city) {
    return (holidays || []).find((h) => h.dateStr === dateStr && holidayAppliesToCity(h, city)) || null;
  }

  function parseDateParts(dateStr) {
    const [y, m, d] = String(dateStr || '').split('-').map(Number);
    if (!y || !m || !d) return null;
    const dt = new Date(y, m - 1, d);
    return { year: y, monthIndex: m - 1, day: d, dow: dt.getDay() };
  }

  const WEEKDAY_NAMES_SHORT = ['domingo', 'segunda', 'terça', 'quarta', 'quinta', 'sexta', 'sábado'];

  /**
   * Resumo dos feriados de um mês específico para a cidade selecionada.
   */
  function getMonthHolidaySummary(month, holidays, city) {
    const prefix = `${month.year}-${String(month.monthIndex + 1).padStart(2, '0')}-`;
    const items = (holidays || [])
      .filter((h) => String(h.dateStr || '').startsWith(prefix) && holidayAppliesToCity(h, city))
      .sort((a, b) => a.dateStr.localeCompare(b.dateStr))
      .map((h) => {
        const parts = parseDateParts(h.dateStr);
        const dow = parts ? parts.dow : 1;
        const isWeekend = dow === 0 || dow === 6;
        return {
          id: h.id,
          dateStr: h.dateStr,
          ddmm: `${String(parts.day).padStart(2, '0')}/${String(parts.monthIndex + 1).padStart(2, '0')}`,
          weekday: WEEKDAY_NAMES_SHORT[dow],
          name: h.name,
          scope: h.scope,
          legalBasis: h.legalBasis || '',
          note: h.scope === 'Municipal' ? (h.note || 'Confirme na prefeitura') : (h.note || ''),
          isWeekend
        };
      });

    const weekendCount = items.filter((i) => i.isWeekend).length;
    return {
      total: items.length,
      weekdaysCount: items.length - weekendCount,
      weekendCount,
      items
    };
  }

  /**
   * Ao abrir ou gerar um mês, marca automaticamente FERIADO em células vazias dos dias de feriado
   * da cidade selecionada, sem apagar turnos que o usuário colocou manualmente.
   */
  function applyHolidaysToMonth(workbook, month) {
    if (!workbook || !month) return 0;
    ensureHolidaysForYear(workbook, month.year);
    const city = getActiveCity(workbook);
    const prefix = `${month.year}-${String(month.monthIndex + 1).padStart(2, '0')}-`;
    const monthHolidays = (workbook.holidays || []).filter(
      (h) => String(h.dateStr || '').startsWith(prefix) && holidayAppliesToCity(h, city)
    );
    if (!month.cells) month.cells = {};
    let marked = 0;

    monthHolidays.forEach((h) => {
      if (!month.cells[h.dateStr]) month.cells[h.dateStr] = {};
      (workbook.employees || []).forEach((emp) => {
        const cur = month.cells[h.dateStr][emp.id];
        if (!cur || cur.type === 'empty') {
          month.cells[h.dateStr][emp.id] = { type: 'feriado' };
          marked++;
        }
      });
    });

    return marked;
  }

  /**
   * Converte DD/MM/YYYY ou YYYY-MM-DD para YYYY-MM-DD.
   */
  function normalizeDateInput(raw) {
    const s = String(raw || '').trim();
    if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
    const br = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (br) {
      return `${br[3]}-${br[2].padStart(2, '0')}-${br[1].padStart(2, '0')}`;
    }
    return null;
  }

  /**
   * Exporta feriados para CSV (UTF-8 com BOM, separador ; para Excel).
   */
  function exportHolidaysCsv(holidays, city) {
    const esc = (v) => `"${String(v == null ? '' : v).replace(/"/g, '""')}"`;
    const lines = [
      ['Data', 'Feriado', 'Tipo', 'Cidade', 'UF', 'IBGE', 'Base Legal', 'Observação'].map(esc).join(';')
    ];
    (holidays || []).forEach((h) => {
      const p = parseDateParts(h.dateStr);
      const ddmm = p ? `${String(p.day).padStart(2, '0')}/${String(p.monthIndex + 1).padStart(2, '0')}/${p.year}` : h.dateStr;
      lines.push(
        [
          ddmm,
          h.name,
          h.scope,
          h.scope === 'Municipal' && city ? city.name : h.scope === 'Nacional' ? 'Todas' : '-',
          h.uf || (city ? city.uf : ''),
          h.scope === 'Municipal' && city ? city.ibge : '',
          h.legalBasis || '',
          h.scope === 'Municipal' ? (h.note || 'Confirme na prefeitura') : (h.note || '')
        ]
          .map(esc)
          .join(';')
      );
    });
    return '\uFEFF' + lines.join('\r\n');
  }

  /**
   * Importa feriados de CSV ou JSON descartando pontos facultativos e datas comemorativas.
   */
  function parseHolidaysCsv(csvText, activeCity) {
    const clean = String(csvText || '').replace(/^\uFEFF/, '');
    const lines = clean.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    if (lines.length < 2) throw new Error('Arquivo CSV de feriados vazio ou sem cabeçalho.');

    const sep = lines[0].includes(';') ? ';' : ',';
    const imported = [];
    const discarded = [];

    for (let i = 1; i < lines.length; i++) {
      const cols = lines[i].split(sep).map((c) => c.replace(/^"|"$/g, '').replace(/""/g, '"').trim());
      const dateStr = normalizeDateInput(cols[0]);
      const name = cols[1] || '';
      const rawType = cols[2] || 'Nacional';
      const uf = cols[4] || (activeCity ? activeCity.uf : 'SP');
      const legalBasis = cols[6] || '';
      const note = cols[7] || '';

      if (!dateStr || !name) continue;
      if (!isAllowedHoliday(rawType, name)) {
        discarded.push({ dateStr, name, rawType });
        continue;
      }

      const scope = normalizeHolidayType(rawType);
      imported.push({
        id: `hol_${dateStr.replace(/-/g, '_')}_${i}`,
        dateStr,
        name,
        scope,
        uf: scope === 'Nacional' ? null : uf.toUpperCase(),
        cityId: scope === 'Municipal' && activeCity ? activeCity.id : null,
        legalBasis,
        note: scope === 'Municipal' ? (note || 'Confirme na prefeitura') : note
      });
    }

    return { imported, discarded };
  }

  function parseHolidaysJson(jsonText, activeCity) {
    const parsed = JSON.parse(String(jsonText || ''));
    const list = Array.isArray(parsed) ? parsed : (parsed.holidays || parsed.feriados || []);
    if (!Array.isArray(list)) throw new Error('Formato JSON inválido para feriados.');

    const imported = [];
    const discarded = [];
    list.forEach((item, idx) => {
      const dateStr = normalizeDateInput(item.dateStr || item.data || item.date);
      const name = String(item.name || item.nome || item.feriado || '').trim();
      const rawType = item.scope || item.tipo || item.type || 'Nacional';
      if (!dateStr || !name) return;
      if (!isAllowedHoliday(rawType, name)) {
        discarded.push({ dateStr, name, rawType });
        return;
      }
      const scope = normalizeHolidayType(rawType);
      imported.push({
        id: item.id || `hol_${dateStr.replace(/-/g, '_')}_${idx}`,
        dateStr,
        name,
        scope,
        uf: scope === 'Nacional' ? null : (item.uf || (activeCity ? activeCity.uf : 'SP')),
        cityId: scope === 'Municipal' ? (item.cityId || (activeCity ? activeCity.id : null)) : null,
        legalBasis: item.legalBasis || item.baseLegal || '',
        note: scope === 'Municipal' ? (item.note || 'Confirme na prefeitura') : (item.note || '')
      });
    });

    return { imported, discarded };
  }

  /**
   * Deduplica feriados na mesma data (ex.: se Corpus Christi vier como Facultativo e Municipal, mantém só Municipal).
   */
  function deduplicateApiRecords(records, activeCity) {
    const byDate = {};
    const discarded = [];
    const priority = { Municipal: 3, Estadual: 2, Nacional: 1 };

    records.forEach((raw) => {
      const dateStr = normalizeDateInput(raw.data || raw.date || raw.dateStr);
      const name = String(raw.nome || raw.name || raw.titulo || '').trim();
      const rawType = raw.tipo || raw.type || raw.scope || '';
      if (!dateStr || !name) return;

      if (!isAllowedHoliday(rawType, name)) {
        discarded.push({ dateStr, name, rawType: rawType || 'Não classificado' });
        return;
      }

      const scope = normalizeHolidayType(rawType);
      const candidate = {
        id: `hol_${dateStr.replace(/-/g, '_')}_${scope.toLowerCase()}`,
        dateStr,
        name,
        scope,
        uf: scope === 'Nacional' ? null : (activeCity ? activeCity.uf : 'SP'),
        cityId: scope === 'Municipal' && activeCity ? activeCity.id : null,
        legalBasis: raw.descricao || raw.base_legal || raw.legalBasis || '',
        note: scope === 'Municipal' ? 'Confirme na prefeitura' : ''
      };

      const existing = byDate[dateStr];
      if (!existing || priority[scope] >= priority[existing.scope]) {
        byDate[dateStr] = candidate;
      }
    });

    return {
      accepted: Object.values(byDate).sort((a, b) => a.dateStr.localeCompare(b.dateStr)),
      discarded
    };
  }

  /**
   * Consulta a Feriados API (https://feriadosapi.com/api/v1/feriados?ano=YYYY&ibge=XXXXXXX)
   * usando a chave informada pelo usuário e retorna prévia das diferenças antes de gravar.
   */
  async function fetchAndDiffHolidaysFromApi({ year, ibge, apiKey, city, existingHolidays, fetchFn }) {
    const cleanKey = String(apiKey || '').trim();
    if (!cleanKey) {
      throw new Error('Informe sua chave da Feriados API antes de atualizar.');
    }
    const doFetch = fetchFn || (typeof fetch === 'function' ? fetch : null);
    if (!doFetch) {
      throw new Error('Fetch não disponível neste ambiente.');
    }

    const url = `https://feriadosapi.com/api/v1/feriados?ano=${encodeURIComponent(year)}&ibge=${encodeURIComponent(ibge)}`;
    let response;
    try {
      response = await doFetch(url, {
        method: 'GET',
        headers: {
          Authorization: `Bearer ${cleanKey}`,
          Accept: 'application/json'
        }
      });
    } catch (netErr) {
      throw new Error(`Falha de conexão com a Feriados API: ${netErr.message || 'verifique sua internet'}. Dados locais mantidos.`);
    }

    if (!response.ok) {
      throw new Error(`A Feriados API respondeu com erro ${response.status}. Verifique sua chave ou código IBGE. Dados locais mantidos.`);
    }

    const json = await response.json();
    const rawList = Array.isArray(json) ? json : (json.feriados || json.data || json.results || []);
    if (!Array.isArray(rawList)) {
      throw new Error('Resposta inesperada da Feriados API. Dados locais mantidos.');
    }

    const { accepted, discarded } = deduplicateApiRecords(rawList, city);
    const currentCityHolidays = (existingHolidays || []).filter(
      (h) => String(h.dateStr).startsWith(String(year)) && holidayAppliesToCity(h, city)
    );
    const currentMap = {};
    currentCityHolidays.forEach((h) => {
      currentMap[h.dateStr] = h;
    });

    const toAdd = [];
    const toUpdate = [];
    const unchanged = [];

    accepted.forEach((item) => {
      const cur = currentMap[item.dateStr];
      if (!cur) {
        toAdd.push(item);
      } else if (cur.name !== item.name || cur.scope !== item.scope) {
        toUpdate.push({ before: cur, after: item });
      } else {
        unchanged.push(item);
      }
    });

    return {
      sourceUrl: `https://feriadosapi.com/calendario/${year}/${city ? city.uf : 'SP'}/${ibge}`,
      accepted,
      discarded,
      toAdd,
      toUpdate,
      unchanged
    };
  }

  const exported = {
    DEFAULT_REFERENCE_SOURCE,
    DEFAULT_LAST_UPDATE,
    createDefaultCities,
    createInitialHolidays,
    calculateEasterSunday,
    generateHolidaysForYear,
    ensureHolidaysForYear,
    normalizeHolidayType,
    isAllowedHoliday,
    getActiveCity,
    holidayAppliesToCity,
    getCityHolidays,
    getHolidayForDate,
    getMonthHolidaySummary,
    applyHolidaysToMonth,
    normalizeDateInput,
    exportHolidaysCsv,
    parseHolidaysCsv,
    parseHolidaysJson,
    deduplicateApiRecords,
    fetchAndDiffHolidaysFromApi
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaHolidays = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
