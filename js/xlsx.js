/**
 * Leitor e escritor nativo de arquivos Excel (.xlsx) 100% offline em JavaScript puro.
 * Suporta importação de planilha .xlsx (incluindo deflate) e exportação no mesmo layout.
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

  const textEncoder = new TextEncoder();
  const textDecoder = new TextDecoder('utf-8');

  // =========================================================
  // Utilitários ZIP (CRC-32, Escritor STORE e Leitor STORE/DEFLATE)
  // =========================================================
  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function buildZip(entries) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    entries.forEach((entry) => {
      const nameBytes = textEncoder.encode(entry.name);
      const dataBytes = typeof entry.data === 'string' ? textEncoder.encode(entry.data) : entry.data;
      const crc = crc32(dataBytes);
      const size = dataBytes.length;

      // Local File Header (30 bytes + name)
      const local = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(local.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed
      lv.setUint16(6, 0x0800, true); // UTF-8 filename flag
      lv.setUint16(8, 0, true); // method 0 = STORE
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0x5421, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      local.set(nameBytes, 30);

      localParts.push(local, dataBytes);

      // Central Directory Header (46 bytes + name)
      const central = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(central.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x5421, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      central.set(nameBytes, 46);

      centralParts.push(central);
      offset += local.length + dataBytes.length;
    });

    const centralStart = offset;
    let centralSize = 0;
    centralParts.forEach((p) => {
      centralSize += p.length;
    });

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, centralStart, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + centralSize + eocd.length;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    localParts.forEach((p) => {
      out.set(p, pos);
      pos += p.length;
    });
    centralParts.forEach((p) => {
      out.set(p, pos);
      pos += p.length;
    });
    out.set(eocd, pos);
    return out;
  }

  async function inflateRawBytes(bytes) {
    if (typeof process !== 'undefined' && process.versions && process.versions.node) {
      const zlib = require('node:zlib');
      return new Uint8Array(zlib.inflateRawSync(bytes));
    }
    if (typeof DecompressionStream !== 'undefined') {
      const ds = new DecompressionStream('deflate-raw');
      const stream = new Blob([bytes]).stream().pipeThrough(ds);
      const buf = await new Response(stream).arrayBuffer();
      return new Uint8Array(buf);
    }
    throw new Error('Este navegador não suporta descompressão deflate-raw para ler .xlsx.');
  }

  async function readZip(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // Localiza End of Central Directory (0x06054b50)
    let eocdPos = -1;
    const minSearch = Math.max(0, bytes.length - 65557);
    for (let i = bytes.length - 22; i >= minSearch; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos === -1) {
      throw new Error('Arquivo inválido: não foi possível ler a estrutura ZIP do .xlsx.');
    }

    const totalEntries = dv.getUint16(eocdPos + 10, true);
    const centralOffset = dv.getUint32(eocdPos + 16, true);
    const files = {};

    let ptr = centralOffset;
    for (let i = 0; i < totalEntries; i++) {
      if (dv.getUint32(ptr, true) !== 0x02014b50) break;
      const method = dv.getUint16(ptr + 10, true);
      const compSize = dv.getUint32(ptr + 20, true);
      const nameLen = dv.getUint16(ptr + 28, true);
      const extraLen = dv.getUint16(ptr + 30, true);
      const commentLen = dv.getUint16(ptr + 32, true);
      const localOffset = dv.getUint32(ptr + 42, true);

      const fileName = textDecoder.decode(bytes.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;

      // Lê Local File Header para achar início exato dos dados
      const lNameLen = dv.getUint16(localOffset + 26, true);
      const lExtraLen = dv.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      const rawSlice = bytes.subarray(dataStart, dataStart + compSize);

      if (method === 0) {
        files[fileName] = rawSlice;
      } else if (method === 8) {
        files[fileName] = await inflateRawBytes(rawSlice);
      }
    }

    return files;
  }

  // =========================================================
  // Exportação XLSX (layout de planilha semanal)
  // =========================================================
  function xmlEsc(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function colLetter(idx) {
    let s = '';
    let n = idx;
    while (n >= 0) {
      s = String.fromCharCode((n % 26) + 65) + s;
      n = Math.floor(n / 26) - 1;
    }
    return s;
  }

  function toExcelSerial(dateStr) {
    const [y, m, d] = dateStr.split('-').map(Number);
    const utcDate = Date.UTC(y, m - 1, d);
    const epoch = Date.UTC(1899, 11, 30);
    return Math.round((utcDate - epoch) / 86400000);
  }

  function hexToArgb(hex) {
    const clean = String(hex || '#DBEAFE').replace('#', '').toUpperCase();
    return `FF${clean.padStart(6, '0').slice(0, 6)}`;
  }

  /**
   * Gera os bytes de um arquivo .xlsx com uma aba por mês.
   */
  function buildXlsxBytes(workbook) {
    const shiftModels = workbook.shiftModels || [];
    const shiftMap = Scheduler.buildShiftMap(shiftModels);
    const employees = workbook.employees || [];
    const months = workbook.months || [];

    // Estilos fixos (0..8) + 1 estilo por modelo de turno (a partir do índice 9)
    // Fills:
    // 0: none, 1: gray125, 2: navy #1F4E78, 3: zebra #F7FBFE, 4: folga #E2E8F0, 5: feriado #FEF3C7, 6: white #FFFFFF, 7..: turnos
    const fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF7FBFE"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>'
    ];
    shiftModels.forEach((s) => {
      fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(s.bgColor)}"/></patternFill></fill>`);
    });

    // Fonts:
    // 0: regular, 1: title white bold 13, 2: subtitle italic 10, 3: header white bold 10,
    // 4: navy bold 10, 5: folga bold #475569, 6: feriado bold #92400E, 7..: turnos
    const fonts = [
      '<font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>',
      '<font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>',
      '<font><i/><sz val="10"/><color rgb="FF475569"/><name val="Calibri"/></font>',
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>',
      '<font><b/><sz val="10"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>',
      '<font><b/><sz val="10"/><color rgb="FF475569"/><name val="Calibri"/></font>',
      '<font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>'
    ];
    shiftModels.forEach((s) => {
      fonts.push(`<font><b/><sz val="9"/><color rgb="${hexToArgb(s.textColor)}"/></font>`);
    });

    // CellXfs:
    // 0: default
    // 1: Banner título (font 1, fill 2)
    // 2: Subtítulo (font 2, fill 0)
    // 3: Cabeçalho tabela (font 3, fill 2, border 1, center)
    // 4: Célula data D-MMM (numFmt 164, font 4, fill 3, border 1, center)
    // 5: Nome funcionário / semana zebra (font 0, fill 3, border 1, left)
    // 6: Célula branca comum (font 0, fill 6, border 1, center)
    // 7: FOLGA (font 5, fill 4, border 1, center)
    // 8: FERIADO (font 6, fill 5, border 1, center)
    // 9+: Cada modelo de turno (font 7+i, fill 7+i, border 1, center, wrapText)
    const xfs = [
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>',
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="164" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="5" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>',
      '<xf numFmtId="0" fontId="6" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
    ];
    const shiftStyleMap = {};
    shiftModels.forEach((s, idx) => {
      shiftStyleMap[s.id] = 9 + idx;
      xfs.push(
        `<xf numFmtId="0" fontId="${7 + idx}" fillId="${7 + idx}" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>`
      );
    });

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="d\\-mmm"/></numFmts>
  <fonts count="${fonts.length}">${fonts.join('')}</fonts>
  <fills count="${fills.length}">${fills.join('')}</fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>
</styleSheet>`;

    function inlineCell(ref, styleIdx, value) {
      const txt = String(value == null ? '' : value);
      const preserve = txt.includes('\n') || txt.startsWith(' ') || txt.endsWith(' ') ? ' xml:space="preserve"' : '';
      return `<c r="${ref}" s="${styleIdx}" t="inlineStr"><is><t${preserve}>${xmlEsc(txt)}</t></is></c>`;
    }

    function numCell(ref, styleIdx, num) {
      return `<c r="${ref}" s="${styleIdx}"><v>${num}</v></c>`;
    }

    const sheetEntries = [];
    const workbookSheetsXml = [];
    const workbookRelsXml = [];
    const contentTypesOverrides = [];
    const usedNames = new Set();

    months.forEach((month, mIdx) => {
      const sheetNum = mIdx + 1;
      const monthName = Const.MONTHS[month.monthIndex] || 'Mês';
      let tabName = `${monthName} ${month.year}`.slice(0, 31);
      if (usedNames.has(tabName)) tabName = `${monthName.slice(0, 20)} ${month.year} (${sheetNum})`;
      usedNames.add(tabName);

      const weeks = Scheduler.buildMonthWeeks(month.year, month.monthIndex, month.startDay);
      const globalCells = Scheduler.buildGlobalCellLookup(workbook, month);
      const rowsXml = [];
      let rowNum = 1;

      // Linha 1: Título
      const titleText = `ESCALA DE TRABALHO 5x2 — ${monthName.toUpperCase()}/${month.year}`;
      const r1Cells = [inlineCell('A1', 1, titleText)];
      for (let c = 1; c < 10; c++) r1Cells.push(inlineCell(`${colLetter(c)}1`, 1, ''));
      rowsXml.push(`<row r="1" ht="26" customHeight="1">${r1Cells.join('')}</row>`);
      rowNum++;

      // Linha 2: Subtítulo
      const r2Cells = [inlineCell('A2', 2, 'Jornada e folgas por equipe — horários conforme informações fornecidas')];
      rowsXml.push(`<row r="2" ht="18" customHeight="1">${r2Cells.join('')}</row>`);
      rowNum++;

      // Linha 3: Cabeçalho das colunas
      const headers = ['Funcionário', 'Semana', 'Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado', 'Domingo', 'Total informado'];
      const r3Cells = headers.map((h, cIdx) => inlineCell(`${colLetter(cIdx)}3`, 3, h));
      rowsXml.push(`<row r="3" ht="22" customHeight="1">${r3Cells.join('')}</row>`);
      rowNum++;

      // Blocos semanais
      weeks.forEach((wk, wkIdx) => {
        // Linha das datas da semana
        const dateRowCells = [inlineCell(`A${rowNum}`, 4, ''), inlineCell(`B${rowNum}`, 4, '')];
        wk.slots.forEach((slot, sIdx) => {
          const ref = `${colLetter(2 + sIdx)}${rowNum}`;
          if (slot) {
            dateRowCells.push(numCell(ref, 4, toExcelSerial(slot.dateStr)));
          } else {
            dateRowCells.push(inlineCell(ref, 6, ''));
          }
        });
        dateRowCells.push(inlineCell(`J${rowNum}`, 4, ''));
        rowsXml.push(`<row r="${rowNum}" ht="19" customHeight="1">${dateRowCells.join('')}</row>`);
        rowNum++;

        // Linhas dos funcionários
        employees.forEach((emp, eIdx) => {
          const cells = [];
          const nameStyle = eIdx % 2 === 0 ? 5 : 6;
          cells.push(inlineCell(`A${rowNum}`, nameStyle, emp.name));
          cells.push(inlineCell(`B${rowNum}`, nameStyle, wk.weekLabel));

          wk.slots.forEach((slot, sIdx) => {
            const ref = `${colLetter(2 + sIdx)}${rowNum}`;
            if (!slot) {
              cells.push(inlineCell(ref, 6, ''));
              return;
            }
            const cellData = globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
            if (!cellData || cellData.type === 'empty') {
              cells.push(inlineCell(ref, 6, ''));
            } else if (cellData.type === 'folga') {
              cells.push(inlineCell(ref, 7, 'FOLGA'));
            } else if (cellData.type === 'feriado') {
              cells.push(inlineCell(ref, 8, 'FERIADO'));
            } else if (cellData.type === 'shift') {
              const times = Scheduler.resolveShiftTimes(cellData, shiftMap);
              if (times) {
                const textVal = times.p2Start && times.p2End
                  ? `${times.p1Start}–${times.p1End}\n${times.p2Start}–${times.p2End}`
                  : `${times.p1Start}–${times.p1End}`;
                const stIdx = shiftStyleMap[cellData.shiftId] || 6;
                cells.push(inlineCell(ref, stIdx, textVal));
              } else {
                cells.push(inlineCell(ref, 6, ''));
              }
            }
          });

          const overrideKey = `${wk.weekNumber}|${emp.id}`;
          const infHours =
            month.weekInformedHours && month.weekInformedHours[overrideKey] != null
              ? month.weekInformedHours[overrideKey]
              : emp.informedHours != null
                ? emp.informedHours
                : 42;
          cells.push(inlineCell(`J${rowNum}`, 6, `${infHours} h`));
          rowsXml.push(`<row r="${rowNum}" ht="28" customHeight="1">${cells.join('')}</row>`);
          rowNum++;
        });

        // Linha em branco entre blocos semanais
        if (wkIdx < weeks.length - 1) {
          rowNum++;
        }
      });

      const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <cols>
    <col min="1" max="1" width="22" customWidth="1"/>
    <col min="2" max="2" width="13" customWidth="1"/>
    <col min="3" max="9" width="16" customWidth="1"/>
    <col min="10" max="10" width="15" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  <mergeCells count="2"><mergeCell ref="A1:J1"/><mergeCell ref="A2:J2"/></mergeCells>
  <pageSetup orientation="landscape" paperSize="9" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

      sheetEntries.push({ name: `xl/worksheets/sheet${sheetNum}.xml`, data: sheetXml });
      workbookSheetsXml.push(`<sheet name="${xmlEsc(tabName)}" sheetId="${sheetNum}" r:id="rId${sheetNum}"/>`);
      workbookRelsXml.push(`<Relationship Id="rId${sheetNum}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sheetNum}.xml"/>`);
      contentTypesOverrides.push(`<Override PartName="/xl/worksheets/sheet${sheetNum}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    });

    const stylesRelId = `rId${months.length + 1}`;
    workbookRelsXml.push(`<Relationship Id="${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`);

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${contentTypesOverrides.join('')}
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>${workbookSheetsXml.join('')}</sheets>
</workbook>`;

    const workbookRelsDoc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${workbookRelsXml.join('')}</Relationships>`;

    return buildZip([
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'xl/workbook.xml', data: workbookXml },
      { name: 'xl/_rels/workbook.xml.rels', data: workbookRelsDoc },
      { name: 'xl/styles.xml', data: stylesXml },
      ...sheetEntries
    ]);
  }

  // =========================================================
  // Importação XLSX (lê planilha .xlsx para o app)
  // =========================================================
  function unescapeXml(str) {
    return String(str || '')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
  }

  function extractAttr(tagStr, attrName) {
    const m = tagStr.match(new RegExp(`\\b${attrName}="([^"]*)"`));
    return m ? unescapeXml(m[1]) : null;
  }

  function colToIndex(ref) {
    const letters = (ref.match(/^[A-Z]+/) || ['A'])[0];
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  function excelSerialToDate(serial) {
    const num = Number(serial);
    if (isNaN(num) || num < 30000 || num > 70000) return null;
    const epoch = Date.UTC(1899, 11, 30);
    const dt = new Date(epoch + Math.round(num) * 86400000);
    return {
      year: dt.getUTCFullYear(),
      monthIndex: dt.getUTCMonth(),
      day: dt.getUTCDate(),
      dateStr: Scheduler.toDateStr(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate())
    };
  }

  function parseSharedStrings(xmlText) {
    if (!xmlText) return [];
    const list = [];
    const siMatches = xmlText.match(/<si\b[\s\S]*?<\/si>/g) || [];
    siMatches.forEach((si) => {
      const tMatches = si.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g) || [];
      const joined = tMatches
        .map((t) => unescapeXml(t.replace(/<t(?:\s[^>]*)?>/, '').replace(/<\/t>$/, '')))
        .join('');
      list.push(joined);
    });
    return list;
  }

  function parseSheetRows(xmlText, sharedStrings) {
    const rows = {}; // rowNum -> { colIdx -> rawValue }
    const rowMatches = xmlText.match(/<row\b[\s\S]*?<\/row>/g) || [];

    rowMatches.forEach((rowXml) => {
      // Atributos com quantificador "preguiçoso" para não engolir células vazias auto-fechadas (<c r="A4"/>)
      const cellMatches = rowXml.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) || [];
      cellMatches.forEach((cXml) => {
        const ref = extractAttr(cXml, 'r');
        if (!ref) return;
        const rowNum = parseInt(ref.replace(/^[A-Z]+/, ''), 10);
        const colIdx = colToIndex(ref);
        const type = extractAttr(cXml, 't') || '';

        let val = '';
        if (type === 's') {
          const vm = cXml.match(/<v>([^<]*)<\/v>/);
          const idx = vm ? parseInt(vm[1], 10) : -1;
          val = sharedStrings[idx] != null ? sharedStrings[idx] : '';
        } else if (type === 'inlineStr') {
          const tMatches = cXml.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g) || [];
          val = tMatches
            .map((t) => unescapeXml(t.replace(/<t(?:\s[^>]*)?>/, '').replace(/<\/t>$/, '')))
            .join('');
        } else {
          const vm = cXml.match(/<v>([^<]*)<\/v>/);
          val = vm ? unescapeXml(vm[1]) : '';
        }

        if (!rows[rowNum]) rows[rowNum] = {};
        rows[rowNum][colIdx] = val;
      });
    });

    return rows;
  }

  function parseDateCell(val, fallbackYear, fallbackMonthIdx) {
    const str = String(val || '').trim();
    if (!str) return null;

    // Número serial do Excel
    if (/^\d+(\.\d+)?$/.test(str)) {
      return excelSerialToDate(str);
    }

    // Formato 16-Dec ou 16/dez
    const dMon = str.match(/^(\d{1,2})[-/]([A-Za-zçÇ]{3})$/);
    if (dMon && fallbackYear != null) {
      const day = parseInt(dMon[1], 10);
      const monStr = dMon[2].toLowerCase();
      let mIdx = Const.MONTHS_SHORT_EN.findIndex((m) => m.toLowerCase() === monStr);
      if (mIdx === -1) mIdx = Const.MONTHS_SHORT.findIndex((m) => m.toLowerCase() === monStr);
      if (mIdx !== -1) {
        let adjYear = fallbackYear;
        if (fallbackMonthIdx === 11 && mIdx === 0) adjYear = fallbackYear + 1;
        else if (fallbackMonthIdx === 0 && mIdx === 11) adjYear = fallbackYear - 1;
        return {
          year: adjYear,
          monthIndex: mIdx,
          day,
          dateStr: Scheduler.toDateStr(adjYear, mIdx, day)
        };
      }
    }

    // Formato DD/MM/YYYY ou YYYY-MM-DD
    const iso = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (iso) {
      const y = Number(iso[1]), m = Number(iso[2]) - 1, d = Number(iso[3]);
      return { year: y, monthIndex: m, day: d, dateStr: Scheduler.toDateStr(y, m, d) };
    }
    const br = str.match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?$/);
    if (br) {
      const d = Number(br[1]);
      const m = Number(br[2]) - 1;
      const y = br[3] ? (br[3].length === 2 ? 2000 + Number(br[3]) : Number(br[3])) : fallbackYear;
      if (y != null) {
        return { year: y, monthIndex: m, day: d, dateStr: Scheduler.toDateStr(y, m, d) };
      }
    }
    return null;
  }

  function parseShiftValue(rawText) {
    const clean = String(rawText || '').trim();
    if (!clean) return { type: 'empty' };
    const upper = clean.toUpperCase();
    if (upper === 'FOLGA') return { type: 'folga' };
    if (upper.startsWith('FERIADO')) return { type: 'feriado' };

    // Extrai pares HH:MM-HH:MM (ou HH:MM–HH:MM)
    const normalized = clean.replace(/[–—]/g, '-');
    const matches = [...normalized.matchAll(/(\d{1,2}:\d{2})\s*-\s*(\d{1,2}:\d{2})/g)];
    if (matches.length >= 1) {
      const pad = (t) => {
        const [h, m] = t.split(':');
        return `${h.padStart(2, '0')}:${m}`;
      };
      return {
        type: 'shift_times',
        p1Start: pad(matches[0][1]),
        p1End: pad(matches[0][2]),
        p2Start: matches[1] ? pad(matches[1][1]) : '',
        p2End: matches[1] ? pad(matches[1][2]) : ''
      };
    }
    return { type: 'empty' };
  }

  /**
   * Importa um arquivo .xlsx (ArrayBuffer) e retorna um workbook estruturado compatível com o app.
   */
  async function importXlsxBuffer(arrayBuffer, existingWorkbook) {
    const zipFiles = await readZip(arrayBuffer);
    const wbBytes = zipFiles['xl/workbook.xml'];
    if (!wbBytes) throw new Error('O arquivo não contém xl/workbook.xml.');

    const wbXml = textDecoder.decode(wbBytes);
    const relsXml = zipFiles['xl/_rels/workbook.xml.rels']
      ? textDecoder.decode(zipFiles['xl/_rels/workbook.xml.rels'])
      : '';
    const sharedStrings = zipFiles['xl/sharedStrings.xml']
      ? parseSharedStrings(textDecoder.decode(zipFiles['xl/sharedStrings.xml']))
      : [];

    // Mapa rId -> Target
    const relMap = {};
    (relsXml.match(/<Relationship\b[^>]*>/g) || []).forEach((tag) => {
      const id = extractAttr(tag, 'Id');
      const target = extractAttr(tag, 'Target');
      if (id && target) {
        relMap[id] = target.startsWith('/') ? target.slice(1) : `xl/${target}`;
      }
    });

    const sheetDefs = [];
    (wbXml.match(/<sheet\b[^>]*>/g) || []).forEach((tag) => {
      const name = extractAttr(tag, 'name') || 'Mês';
      const rId = extractAttr(tag, 'r:id');
      const target = rId ? relMap[rId] : null;
      if (target && zipFiles[target]) {
        sheetDefs.push({ name, xml: textDecoder.decode(zipFiles[target]) });
      }
    });

    if (sheetDefs.length === 0) {
      throw new Error('Nenhuma aba de planilha encontrada no arquivo .xlsx.');
    }

    // Preserva ou inicializa modelos de turno e funcionários
    const shiftModels = (existingWorkbook && existingWorkbook.shiftModels ? existingWorkbook.shiftModels : []).map((s) =>
      Object.assign({}, s)
    );
    const employeesByName = {};
    const employees = [];
    if (existingWorkbook && existingWorkbook.employees) {
      existingWorkbook.employees.forEach((e) => {
        const copy = Object.assign({}, e);
        employeesByName[copy.name.toLowerCase()] = copy;
        employees.push(copy);
      });
    }

    const activeCity = Holidays
      ? Holidays.getActiveCity(existingWorkbook)
      : { id: 'city_3550704', name: 'São Sebastião', uf: 'SP', ibge: '3550704' };

    const holidayMap = {};
    if (Holidays) {
      Holidays.createInitialHolidays().forEach((h) => {
        if (Holidays.holidayAppliesToCity(h, activeCity)) {
          holidayMap[h.dateStr] = Object.assign({}, h);
        }
      });
    }
    if (existingWorkbook && existingWorkbook.holidays) {
      existingWorkbook.holidays.forEach((h) => {
        if (!Holidays || Holidays.holidayAppliesToCity(h, activeCity)) {
          holidayMap[h.dateStr] = Object.assign({}, h);
        }
      });
    }

    const empStats = {};
    function ensureEmpStats(empId) {
      if (!empStats[empId]) {
        empStats[empId] = { shiftCounts: {}, offCounts: {}, anyCount: 0, isNew: false };
      }
      return empStats[empId];
    }

    function findOrCreateShiftModel(times) {
      const found = shiftModels.find(
        (s) =>
          s.p1Start === times.p1Start &&
          s.p1End === times.p1End &&
          (s.p2Start || '') === (times.p2Start || '') &&
          (s.p2End || '') === (times.p2End || '')
      );
      if (found) return found.id;

      const paletteItem = Const.SHIFT_COLOR_PALETTE[shiftModels.length % Const.SHIFT_COLOR_PALETTE.length];
      const newId = `shift_${times.p1Start.replace(':', '')}_${shiftModels.length + 1}`;
      shiftModels.push({
        id: newId,
        name: `Turno ${times.p1Start.slice(0, 2)}h`,
        p1Start: times.p1Start,
        p1End: times.p1End,
        p2Start: times.p2Start,
        p2End: times.p2End,
        bgColor: paletteItem.bg,
        textColor: paletteItem.text
      });
      return newId;
    }

    function findOrCreateEmployee(rawName, informedVal) {
      const cleanName = String(rawName || '').trim();
      if (!cleanName) return null;
      const key = cleanName.toLowerCase();
      if (employeesByName[key]) {
        if (informedVal != null && !isNaN(informedVal)) {
          employeesByName[key].informedHours = informedVal;
        }
        return employeesByName[key];
      }
      const emp = {
        id: `emp_${cleanName.toLowerCase().replace(/[^a-z0-9]+/g, '_')}_${employees.length + 1}`,
        name: cleanName,
        defaultShiftId: '',
        weeklyOffDow: null,
        regime: 'normal_5x2',
        contractHours: informedVal != null && !isNaN(informedVal) ? informedVal : 42,
        informedHours: informedVal != null && !isNaN(informedVal) ? informedVal : 42,
        biweeklySunday: false
      };
      ensureEmpStats(emp.id).isNew = true;
      employeesByName[key] = emp;
      employees.push(emp);
      return emp;
    }

    const importedMonths = [];

    sheetDefs.forEach((sheet) => {
      const rows = parseSheetRows(sheet.xml, sharedStrings);
      const rowNums = Object.keys(rows)
        .map(Number)
        .sort((a, b) => a - b);

      // Tenta inferir mês/ano do título na linha 1 (ex.: DEZEMBRO/2026)
      let inferredYear = null;
      let inferredMonthIdx = null;
      const titleText = String((rows[1] && rows[1][0]) || '');
      const titleMatch = titleText.match(/([A-Za-zÀ-ÿ]+)\s*\/\s*(\d{4})/);
      if (titleMatch) {
        const mName = titleMatch[1].toLowerCase();
        const foundIdx = Const.MONTHS.findIndex((m) => m.toLowerCase() === mName);
        if (foundIdx !== -1) {
          inferredMonthIdx = foundIdx;
          inferredYear = Number(titleMatch[2]);
        }
      }

      if (inferredMonthIdx == null) {
        const sLower = sheet.name.toLowerCase();
        const foundIdx = Const.MONTHS.findIndex((m) => sLower.includes(m.toLowerCase()));
        if (foundIdx !== -1) inferredMonthIdx = foundIdx;
      }

      const cells = {};
      const weekInformedHours = {};
      let minDayFound = 32;
      let activeDateCols = null; // colIdx (2..8) -> dateStr

      rowNums.forEach((rNum) => {
        const row = rows[rNum];
        const colA = String(row[0] || '').trim();
        const colB = String(row[1] || '').trim();

        // Ignora título, subtítulo e linha de cabeçalho "Funcionário | Semana..."
        if (rNum <= 2 || colA.toLowerCase() === 'funcionário') return;

        // Detecta linha de datas (colA vazio e alguma coluna C..I é data)
        if (!colA) {
          const detected = {};
          let countDates = 0;
          for (let c = 2; c <= 8; c++) {
            let parsed = parseDateCell(row[c], inferredYear, inferredMonthIdx);
            // Se o título indica o ano (ex.: JANEIRO/2027), ele prevalece sobre o ano gravado na célula
            if (parsed && inferredYear != null && inferredMonthIdx != null) {
              let fixedYear = inferredYear;
              if (inferredMonthIdx === 11 && parsed.monthIndex === 0) fixedYear = inferredYear + 1;
              else if (inferredMonthIdx === 0 && parsed.monthIndex === 11) fixedYear = inferredYear - 1;
              if (fixedYear !== parsed.year) {
                parsed = Object.assign({}, parsed, {
                  year: fixedYear,
                  dateStr: Scheduler.toDateStr(fixedYear, parsed.monthIndex, parsed.day)
                });
              }
            }
            if (parsed) {
              detected[c] = parsed.dateStr;
              if (inferredYear == null) inferredYear = parsed.year;
              if (inferredMonthIdx == null) inferredMonthIdx = parsed.monthIndex;
              if (parsed.monthIndex === inferredMonthIdx && parsed.day < minDayFound) {
                minDayFound = parsed.day;
              }
              countDates++;
            }
          }
          if (countDates > 0) {
            activeDateCols = detected;
          }
          return;
        }

        // Linha de funcionário dentro do bloco de datas ativo
        if (activeDateCols) {
          const infMatch = String(row[9] || '').match(/(\d+(?:[.,]\d+)?)/);
          const infHours = infMatch ? parseFloat(infMatch[1].replace(',', '.')) : null;
          const emp = findOrCreateEmployee(colA, infHours);
          if (!emp) return;

          const wkMatch = colB.match(/(\d+)/);
          if (wkMatch && infHours != null) {
            weekInformedHours[`${Number(wkMatch[1])}|${emp.id}`] = infHours;
          }

          Object.keys(activeDateCols).forEach((cStr) => {
            const cIdx = Number(cStr);
            const dateStr = activeDateCols[cIdx];
            const parsedVal = parseShiftValue(row[cIdx]);

            const st = ensureEmpStats(emp.id);
            if (!cells[dateStr]) cells[dateStr] = {};
            if (parsedVal.type === 'folga') {
              cells[dateStr][emp.id] = { type: 'folga' };
              st.anyCount++;
              const dt = Scheduler.parseDateStr(dateStr);
              const dow = dt.getDay();
              if (dow !== 0) {
                st.offCounts[dow] = (st.offCounts[dow] || 0) + 1;
              }
            } else if (parsedVal.type === 'feriado') {
              cells[dateStr][emp.id] = { type: 'feriado' };
              st.anyCount++;
              if (!holidayMap[dateStr] && Holidays) {
                const yr = Number(dateStr.slice(0, 4));
                const generated = Holidays.generateHolidaysForYear(yr, activeCity);
                const matchGen = generated.find((g) => g.dateStr === dateStr);
                if (matchGen) holidayMap[dateStr] = matchGen;
              }
              if (!holidayMap[dateStr]) {
                holidayMap[dateStr] = { dateStr, name: 'Feriado (importado)', scope: 'Nacional' };
              }
            } else if (parsedVal.type === 'shift_times') {
              const shiftId = findOrCreateShiftModel(parsedVal);
              cells[dateStr][emp.id] = { type: 'shift', shiftId };
              st.anyCount++;
              st.shiftCounts[shiftId] = (st.shiftCounts[shiftId] || 0) + 1;
            }
          });
        }
      });

      if (inferredYear != null && inferredMonthIdx != null) {
        const key = `${inferredYear}-${String(inferredMonthIdx + 1).padStart(2, '0')}`;
        let startDay = minDayFound <= 31 ? minDayFound : 1;
        if (key === '2026-12' && startDay >= 14) {
          startDay = 14;
        }
        importedMonths.push({
          key,
          year: inferredYear,
          monthIndex: inferredMonthIdx,
          startDay,
          cells,
          weekInformedHours
        });
      }
    });

    if (importedMonths.length === 0) {
      throw new Error('Não foi possível identificar nenhum mês válido dentro do arquivo .xlsx.');
    }

    // Deduz turno e folga mais frequentes por funcionário (ou "Não definido" se sem dados)
    employees.forEach((emp) => {
      const st = empStats[emp.id];
      if (!st) return;
      const topShift = Object.keys(st.shiftCounts).sort((a, b) => st.shiftCounts[b] - st.shiftCounts[a])[0];
      const topOff = Object.keys(st.offCounts).sort((a, b) => st.offCounts[b] - st.offCounts[a])[0];
      if (topShift) emp.defaultShiftId = topShift;
      else if (st.isNew) emp.defaultShiftId = '';

      if (topOff != null) emp.weeklyOffDow = Number(topOff);
      else if (st.isNew) emp.weeklyOffDow = null;
    });

    const resultWb = {
      activeMonthKey: importedMonths[0].key,
      activeCityId: (existingWorkbook && existingWorkbook.activeCityId) || activeCity.id,
      cities: (existingWorkbook && existingWorkbook.cities) || (Holidays ? Holidays.createDefaultCities() : [activeCity]),
      holidaysSource: (existingWorkbook && existingWorkbook.holidaysSource) || (Holidays ? Holidays.DEFAULT_REFERENCE_SOURCE : ''),
      holidaysLastUpdate: (existingWorkbook && existingWorkbook.holidaysLastUpdate) || (Holidays ? Holidays.DEFAULT_LAST_UPDATE : ''),
      employees,
      shiftModels,
      holidays: Object.values(holidayMap).sort((a, b) => a.dateStr.localeCompare(b.dateStr)),
      legalConfig: (existingWorkbook && existingWorkbook.legalConfig) || Const.createDefaultLegalConfig(),
      months: importedMonths
    };
    importedMonths.forEach((m) => Scheduler.migrateSpilloverCellsToNewMonth(resultWb, m));
    return resultWb;
  }

  /**
   * Gera arquivo Excel (.xlsx) do Relatório de Conformidade do Mês com 2 abas:
   * 1) Alertas e Violações (regra violada, dia, funcionário e detalhe)
   * 2) Matriz Semanal (horas, limite vigente, RSR, domingo e dias seguidos)
   */
  function buildComplianceXlsxBytes(workbook, month, compliance) {
    const monthName = (Const.MONTHS[month.monthIndex] || '').toUpperCase();
    const title = `RELATÓRIO DE CONFORMIDADE LEGAL — ${monthName}/${month.year}`;
    const footerNote =
      'Ferramenta de apoio ao planejamento. As regras estão em transição e podem mudar. Confira com o contador, o jurídico ou a convenção coletiva da categoria.';

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="6">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="12"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF065F46"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF92400E"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF991B1B"/><name val="Calibri"/></font>
  </fonts>
  <fills count="6">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
  </cellXfs>
</styleSheet>`;

    function inlineCell(ref, sIdx, val) {
      return `<c r="${ref}" s="${sIdx}" t="inlineStr"><is><t>${xmlEsc(val)}</t></is></c>`;
    }

    // Aba 1: Alertas e Violações
    const s1Rows = [];
    s1Rows.push(`<row r="1" ht="24" customHeight="1">${[0, 1, 2, 3, 4, 5].map((c) => inlineCell(`${colLetter(c)}1`, 1, c === 0 ? title : '')).join('')}</row>`);
    const h1 = ['Gravidade', 'Regra Violada', 'Dia / Data', 'Semana', 'Funcionário', 'Detalhe'];
    s1Rows.push(`<row r="2" ht="20" customHeight="1">${h1.map((h, c) => inlineCell(`${colLetter(c)}2`, 2, h)).join('')}</row>`);

    let r1 = 3;
    const alerts = compliance.alerts || [];
    if (alerts.length === 0) {
      s1Rows.push(`<row r="${r1}">${inlineCell(`A${r1}`, 4, 'OK')}${inlineCell(`B${r1}`, 4, 'Nenhuma violação')}${inlineCell(`C${r1}`, 4, '-')}${inlineCell(`D${r1}`, 4, '-')}${inlineCell(`E${r1}`, 4, 'Toda a equipe')}${inlineCell(`F${r1}`, 4, 'Todas as regras legais vigentes atendidas.')}</row>`);
      r1++;
    } else {
      alerts.forEach((a) => {
        const st = a.severity === 'danger' ? 6 : 5;
        const sevLabel = a.severity === 'danger' ? 'FORA DA REGRA' : 'ATENÇÃO';
        const dateLabel = a.dateStr ? Scheduler.formatBrDate(a.dateStr) : '-';
        const vals = [sevLabel, a.rule || '-', dateLabel, a.weekLabel || '-', a.empName || '-', a.message];
        s1Rows.push(`<row r="${r1}">${vals.map((v, c) => inlineCell(`${colLetter(c)}${r1}`, c === 0 ? st : 3, v)).join('')}</row>`);
        r1++;
      });
    }
    r1++;
    s1Rows.push(`<row r="${r1}">${inlineCell(`A${r1}`, 0, footerNote)}</row>`);

    const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="2" width="28" customWidth="1"/>
    <col min="3" max="3" width="14" customWidth="1"/>
    <col min="4" max="4" width="14" customWidth="1"/>
    <col min="5" max="5" width="20" customWidth="1"/>
    <col min="6" max="6" width="58" customWidth="1"/>
  </cols>
  <sheetData>${s1Rows.join('')}</sheetData>
  <mergeCells count="1"><mergeCell ref="A1:F1"/></mergeCells>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

    // Aba 2: Matriz Semanal
    const s2Rows = [];
    s2Rows.push(`<row r="1" ht="24" customHeight="1">${[0, 1, 2, 3, 4, 5, 6, 7, 8, 9].map((c) => inlineCell(`${colLetter(c)}1`, 1, c === 0 ? `${title} — MATRIZ SEMANAL` : '')).join('')}</row>`);
    const h2 = ['Semana', 'Funcionário', 'Status', 'Horas Reais', 'Limite Vigente', 'Hora Extra Estimada', 'RSR na Semana', 'Mín. RSR', 'Folga Domingo', 'Máx. Dias Seguidos'];
    s2Rows.push(`<row r="2" ht="20" customHeight="1">${h2.map((h, c) => inlineCell(`${colLetter(c)}2`, 2, h)).join('')}</row>`);

    let r2 = 3;
    (compliance.weeks || []).forEach((wk) => {
      (workbook.employees || []).forEach((emp) => {
        const row = compliance.weeklyMatrix[`${wk.weekNumber}|${emp.id}`];
        if (!row) return;
        const st = row.status === 'ok' ? 4 : row.status === 'warn' ? 5 : 6;
        const stLabel = row.status === 'ok' ? 'OK' : row.status === 'warn' ? 'ATENÇÃO' : 'FORA DA REGRA';
        const vals = [
          row.weekLabel,
          row.empName,
          stLabel,
          row.realFormatted,
          `${row.effectiveLimitHours} h`,
          row.extraMinutes > 0 ? Scheduler.formatMinutesAsHours(row.extraMinutes) : '0 h',
          String(row.rsrCount),
          String(row.minRsrRequired),
          row.hasSundayOff ? 'Sim' : 'Não',
          String(row.maxStreak)
        ];
        s2Rows.push(`<row r="${r2}">${vals.map((v, c) => inlineCell(`${colLetter(c)}${r2}`, c === 2 ? st : 3, v)).join('')}</row>`);
        r2++;
      });
    });

    const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="13" customWidth="1"/>
    <col min="2" max="2" width="22" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
    <col min="4" max="10" width="15" customWidth="1"/>
  </cols>
  <sheetData>${s2Rows.join('')}</sheetData>
  <mergeCells count="1"><mergeCell ref="A1:J1"/></mergeCells>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const wbXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Alertas e Violações" sheetId="1" r:id="rId1"/>
    <sheet name="Matriz Semanal" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`;

    const wbRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

    return buildZip([
      { name: '[Content_Types].xml', data: contentTypesXml },
      { name: '_rels/.rels', data: rootRelsXml },
      { name: 'xl/workbook.xml', data: wbXml },
      { name: 'xl/_rels/workbook.xml.rels', data: wbRelsXml },
      { name: 'xl/styles.xml', data: stylesXml },
      { name: 'xl/worksheets/sheet1.xml', data: sheet1Xml },
      { name: 'xl/worksheets/sheet2.xml', data: sheet2Xml }
    ]);
  }

  const exported = {
    buildXlsxBytes,
    importXlsxBuffer,
    buildComplianceXlsxBytes,
    parseShiftValue
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaXlsx = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
