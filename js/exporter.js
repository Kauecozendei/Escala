/**
 * Exportação da escala: Excel (.xlsx) e PDF (paisagem, 100% offline em JS puro).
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

  const Xlsx =
    typeof module !== 'undefined' && module.exports
      ? require('./xlsx.js')
      : root.EscalaXlsx;

  function toWinAnsiString(text) {
    const normalized = String(text || '')
      .replace(/[–—]/g, '-')
      .replace(/[“”]/g, '"')
      .replace(/[‘’]/g, "'");
    let out = '';
    for (let i = 0; i < normalized.length; i++) {
      const code = normalized.charCodeAt(i);
      if (code === 0x20ac) out += String.fromCharCode(0x80);
      else if (code >= 0x20 && code <= 0xff) out += String.fromCharCode(code);
      else out += '?';
    }
    return out;
  }

  function pdfEsc(text) {
    return toWinAnsiString(text)
      .replace(/\\/g, '\\\\')
      .replace(/\(/g, '\\(')
      .replace(/\)/g, '\\)');
  }

  function hexToRgb(hex) {
    const clean = String(hex || '#DBEAFE').replace('#', '');
    if (clean.length !== 6) return [0.86, 0.92, 0.99];
    const r = parseInt(clean.slice(0, 2), 16) / 255;
    const g = parseInt(clean.slice(2, 4), 16) / 255;
    const b = parseInt(clean.slice(4, 6), 16) / 255;
    return [r, g, b];
  }

  /**
   * Gera bytes de um PDF 1.4 em paisagem reproduzindo os blocos semanais da planilha,
   * com exatamente uma semana por página.
   */
  function buildPdfBytes(workbook, month, orderedEmployees) {
    const pageW = 842;
    const pageH = 595;
    const margin = 24;
    const contentW = pageW - margin * 2; // 794 pt

    const shiftMap = Scheduler.buildShiftMap(workbook.shiftModels || []);
    const employees = orderedEmployees || workbook.employees || [];
    const weeks = Scheduler.buildMonthWeeks(month.year, month.monthIndex, month.startDay);
    const globalCells = Scheduler.buildGlobalCellLookup(workbook, month);
    const monthName = (Const.MONTHS[month.monthIndex] || '').toUpperCase();
    const title = `ESCALA DE TRABALHO 5x2 - ${monthName}/${month.year}`;
    const subtitle = 'Jornada e folgas por equipe - horarios conforme informacoes fornecidas';

    // Larguras das 10 colunas: Funcionário | Semana | 7 dias | Total informado
    const colWidths = [104, 56, 78, 78, 78, 78, 78, 78, 78, 88];
    const headers = ['Funcionário', 'Semana', 'Segunda', 'Terça', 'Quarta', 'Quinta', 'Sexta', 'Sábado', 'Domingo', 'Total inf.'];

    const pagesContent = [];
    let ops = [];

    function pushText(x, y, text, size, bold, rgb) {
      const font = bold ? '/F2' : '/F1';
      const [r, g, b] = rgb || [0.06, 0.09, 0.16];
      ops.push(`BT ${font} ${size} Tf ${r.toFixed(3)} ${g.toFixed(3)} ${b.toFixed(3)} rg ${x.toFixed(1)} ${y.toFixed(1)} Td (${pdfEsc(text)}) Tj ET`);
    }

    function pushRect(x, y, w, h, fillRgb, strokeRgb) {
      let cmd = '';
      if (fillRgb) cmd += `${fillRgb[0].toFixed(3)} ${fillRgb[1].toFixed(3)} ${fillRgb[2].toFixed(3)} rg `;
      if (strokeRgb) cmd += `${strokeRgb[0].toFixed(3)} ${strokeRgb[1].toFixed(3)} ${strokeRgb[2].toFixed(3)} RG 0.5 w `;
      cmd += `${x.toFixed(1)} ${y.toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re `;
      if (fillRgb && strokeRgb) cmd += 'B';
      else if (fillRgb) cmd += 'f';
      else cmd += 'S';
      ops.push(cmd);
    }

    function startPage(isContinuation) {
      if (ops.length > 0) pagesContent.push(ops.join('\n'));
      ops = [];
      pushRect(margin, pageH - 56, contentW, 34, [0.122, 0.306, 0.471], null); // #1F4E78
      pushText(margin + 10, pageH - 38, isContinuation ? `${title} (cont.)` : title, 12, true, [1, 1, 1]);
      pushText(margin + 10, pageH - 50, subtitle, 8, false, [0.85, 0.91, 0.97]);
      return pageH - 64;
    }

    function drawColHeaders(y) {
      const h = 18;
      let cx = margin;
      headers.forEach((lbl, idx) => {
        const w = colWidths[idx];
        pushRect(cx, y - h, w, h, [0.122, 0.306, 0.471], [0.78, 0.83, 0.88]);
        pushText(cx + 4, y - 12, lbl, 7.8, true, [1, 1, 1]);
        cx += w;
      });
      return y - h;
    }

    function drawDateRow(y, wk) {
      const h = 15;
      let cx = margin;
      colWidths.forEach((w, idx) => {
        pushRect(cx, y - h, w, h, [0.97, 0.98, 1], [0.78, 0.83, 0.88]);
        if (idx >= 2 && idx <= 8) {
          const slot = wk.slots[idx - 2];
          if (slot) {
            pushText(cx + 18, y - 10.5, slot.shortLabel, 7.5, true, [0.122, 0.306, 0.471]);
          }
        }
        cx += w;
      });
      return y - h;
    }

    const usableHeight = pageH - 64 - 18 - 15 - 22; // ~476 pt para linhas da semana
    const rowH = employees.length > 0 ? Math.min(22, Math.max(15, Math.floor(usableHeight / employees.length))) : 22;

    weeks.forEach((wk, wkIdx) => {
      let cursorY = startPage(wkIdx > 0);
      cursorY = drawColHeaders(cursorY);
      cursorY = drawDateRow(cursorY, wk);

      employees.forEach((emp, eIdx) => {
        if (cursorY - rowH < 20) {
          cursorY = startPage(true);
          cursorY = drawColHeaders(cursorY);
          cursorY = drawDateRow(cursorY, wk);
        }

        let cx = margin;
        const zebraBg = eIdx % 2 === 0 ? [0.969, 0.984, 0.996] : [1, 1, 1];

        // Funcionário
        pushRect(cx, cursorY - rowH, colWidths[0], rowH, zebraBg, [0.8, 0.84, 0.88]);
        const empLabel = emp.name.length > 18 ? emp.name.slice(0, 17) + '.' : emp.name;
        pushText(cx + 4, cursorY - 13.5, empLabel, 7.5, true, [0.06, 0.09, 0.16]);
        cx += colWidths[0];

        // Semana
        pushRect(cx, cursorY - rowH, colWidths[1], rowH, zebraBg, [0.8, 0.84, 0.88]);
        pushText(cx + 6, cursorY - 13.5, wk.weekLabel, 7.2, false, [0.3, 0.36, 0.45]);
        cx += colWidths[1];

        // Dias Seg..Dom
        wk.slots.forEach((slot, sIdx) => {
          const w = colWidths[2 + sIdx];
          if (!slot) {
            pushRect(cx, cursorY - rowH, w, rowH, [0.95, 0.96, 0.98], [0.8, 0.84, 0.88]);
            cx += w;
            return;
          }
          const cell = globalCells[slot.dateStr] && globalCells[slot.dateStr][emp.id];
          if (!cell || cell.type === 'empty') {
            pushRect(cx, cursorY - rowH, w, rowH, [1, 1, 1], [0.8, 0.84, 0.88]);
          } else if (cell.type === 'folga') {
            pushRect(cx, cursorY - rowH, w, rowH, [0.886, 0.91, 0.941], [0.8, 0.84, 0.88]);
            pushText(cx + 22, cursorY - 13.5, 'FOLGA', 7.3, true, [0.28, 0.33, 0.41]);
          } else if (cell.type === 'feriado') {
            pushRect(cx, cursorY - rowH, w, rowH, [0.996, 0.953, 0.78], [0.8, 0.84, 0.88]);
            pushText(cx + 18, cursorY - 13.5, 'FERIADO', 7.3, true, [0.57, 0.25, 0.05]);
          } else if (cell.type === 'shift') {
            const times = Scheduler.resolveShiftTimes(cell, shiftMap);
            const bgRgb = times && times.bgColor ? hexToRgb(times.bgColor) : [0.86, 0.92, 0.99];
            const txtRgb = times && times.textColor ? hexToRgb(times.textColor) : [0.12, 0.25, 0.69];
            pushRect(cx, cursorY - rowH, w, rowH, bgRgb, [0.8, 0.84, 0.88]);
            if (times) {
              pushText(cx + 10, cursorY - 9.5, `${times.p1Start}-${times.p1End}`, 6.8, true, txtRgb);
              if (times.p2Start && times.p2End) {
                pushText(cx + 10, cursorY - 18.5, `${times.p2Start}-${times.p2End}`, 6.8, true, txtRgb);
              }
            }
          }
          cx += w;
        });

        // Total informado vs Real
        const realMin = Scheduler.calculateWeekRealMinutes(wk, emp.id, globalCells, shiftMap);
        const realStr = Scheduler.formatMinutesAsHours(realMin);
        const overrideKey = `${wk.weekNumber}|${emp.id}`;
        const inf =
          month.weekInformedHours && month.weekInformedHours[overrideKey] != null
            ? month.weekInformedHours[overrideKey]
            : emp.informedHours != null
              ? emp.informedHours
              : 42;
        pushRect(cx, cursorY - rowH, colWidths[9], rowH, [0.97, 0.98, 0.99], [0.8, 0.84, 0.88]);
        pushText(cx + 6, cursorY - 10, `Inf: ${inf} h`, 6.8, true, [0.06, 0.09, 0.16]);
        pushText(cx + 6, cursorY - 19, `Real: ${realStr}`, 6.5, false, [0.35, 0.42, 0.52]);

        cursorY -= rowH;
      });
    });

    if (ops.length > 0) pagesContent.push(ops.join('\n'));
    return assemblePdfFromStreams(pagesContent, pageW, pageH);
  }

  /**
   * Monta um PDF 1.4 válido a partir da lista de streams de cada página.
   */
  function assemblePdfFromStreams(pagesContent, pageW, pageH) {
    const objects = [];
    objects.push('1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');
    const baseObjId = 5;
    const pageObjIds = pagesContent.map((_, idx) => baseObjId + idx * 2);

    objects.push(`2 0 obj\n<< /Type /Pages /Kids [${pageObjIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageObjIds.length} >>\nendobj\n`);
    objects.push('3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n');
    objects.push('4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>\nendobj\n');

    pagesContent.forEach((streamStr, idx) => {
      const pageId = baseObjId + idx * 2;
      const contentId = pageId + 1;
      objects.push(
        `${pageId} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageW} ${pageH}] /Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents ${contentId} 0 R >>\nendobj\n`
      );
      objects.push(`${contentId} 0 obj\n<< /Length ${streamStr.length} >>\nstream\n${streamStr}\nendstream\nendobj\n`);
    });

    let pdfStr = '%PDF-1.4\n';
    const offsets = [0];
    objects.forEach((objStr) => {
      offsets.push(pdfStr.length);
      pdfStr += objStr;
    });

    const xrefStart = pdfStr.length;
    pdfStr += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
    for (let i = 1; i <= objects.length; i++) {
      pdfStr += `${String(offsets[i]).padStart(10, '0')} 00000 n \n`;
    }
    pdfStr += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF`;

    const bytes = new Uint8Array(pdfStr.length);
    for (let i = 0; i < pdfStr.length; i++) {
      bytes[i] = pdfStr.charCodeAt(i) & 0xff;
    }
    return bytes;
  }

  /**
   * Gera PDF do Relatório de Conformidade do Mês (paisagem A4), listando todos os alertas
   * com regra violada e data, além do resumo semanal por funcionário.
   */
  function buildCompliancePdfBytes(workbook, month, compliance) {
    const pageW = 842;
    const pageH = 595;
    const margin = 24;
    const contentW = pageW - margin * 2;
    const monthName = (Const.MONTHS[month.monthIndex] || '').toUpperCase();
    const title = `RELATORIO DE CONFORMIDADE LEGAL - ${monthName}/${month.year}`;
    const legalNote = 'Ferramenta de apoio ao planejamento. As regras estao em transicao e podem mudar. Confira com o contador, o juridico ou a convencao coletiva da categoria.';
    const revDate = (workbook.legalConfig && workbook.legalConfig.lastReviewDate) || '06/12/2026';

    const pagesContent = [];
    let ops = [];

    function pushText(x, y, text, size, bold, rgb) {
      const font = bold ? '/F2' : '/F1';
      const [r, g, b] = rgb || [0.06, 0.09, 0.16];
      ops.push(`BT ${font} ${size} Tf ${r.toFixed(3)} ${g.toFixed(3)} ${b.toFixed(3)} rg ${x.toFixed(1)} ${y.toFixed(1)} Td (${pdfEsc(text)}) Tj ET`);
    }

    function pushRect(x, y, w, h, fillRgb, strokeRgb) {
      let cmd = '';
      if (fillRgb) cmd += `${fillRgb[0].toFixed(3)} ${fillRgb[1].toFixed(3)} ${fillRgb[2].toFixed(3)} rg `;
      if (strokeRgb) cmd += `${strokeRgb[0].toFixed(3)} ${strokeRgb[1].toFixed(3)} ${strokeRgb[2].toFixed(3)} RG 0.5 w `;
      cmd += `${x.toFixed(1)} ${y.toFixed(1)} ${w.toFixed(1)} ${h.toFixed(1)} re `;
      if (fillRgb && strokeRgb) cmd += 'B';
      else if (fillRgb) cmd += 'f';
      else cmd += 'S';
      ops.push(cmd);
    }

    function startPage(sub) {
      if (ops.length > 0) pagesContent.push(ops.join('\n'));
      ops = [];
      pushRect(margin, pageH - 56, contentW, 34, [0.122, 0.306, 0.471], null);
      pushText(margin + 10, pageH - 38, title, 12, true, [1, 1, 1]);
      pushText(margin + 10, pageH - 50, `${sub} | Ultima revisao das regras: ${revDate}`, 8, false, [0.85, 0.91, 0.97]);
      // Rodapé legal em todas as páginas
      pushText(margin, 14, legalNote, 7, false, [0.35, 0.42, 0.52]);
      return pageH - 70;
    }

    let y = startPage('Alertas de conformidade (regra violada e dia)');
    const alertCols = [74, 170, 68, 72, 100, contentW - 484];
    const alertHeaders = ['Status', 'Regra', 'Dia', 'Semana', 'Funcionario', 'Detalhe'];

    function drawAlertHeader(cy) {
      let cx = margin;
      alertHeaders.forEach((h, i) => {
        pushRect(cx, cy - 18, alertCols[i], 18, [0.122, 0.306, 0.471], [0.78, 0.83, 0.88]);
        pushText(cx + 4, cy - 12, h, 7.8, true, [1, 1, 1]);
        cx += alertCols[i];
      });
      return cy - 18;
    }

    y = drawAlertHeader(y);
    const alerts = compliance.alerts || [];
    if (alerts.length === 0) {
      pushRect(margin, y - 20, contentW, 20, [0.92, 0.99, 0.96], [0.78, 0.83, 0.88]);
      pushText(margin + 8, y - 13, 'OK - Nenhuma violacao encontrada neste mes conforme as regras legais vigentes.', 8.5, true, [0.02, 0.47, 0.34]);
      y -= 28;
    } else {
      alerts.forEach((a) => {
        if (y - 20 < 34) {
          y = startPage('Alertas de conformidade (continuacao)');
          y = drawAlertHeader(y);
        }
        const isDanger = a.severity === 'danger';
        const badgeBg = isDanger ? [0.996, 0.886, 0.886] : [0.996, 0.953, 0.78];
        const badgeTxt = isDanger ? [0.72, 0.11, 0.11] : [0.57, 0.25, 0.05];
        const rowVals = [
          isDanger ? 'FORA REGRA' : 'ATENCAO',
          (a.rule || '-').slice(0, 34),
          a.dateStr ? Scheduler.formatBrDate(a.dateStr) : '-',
          (a.weekLabel || '-').slice(0, 14),
          (a.empName || '-').slice(0, 18),
          (a.message || '').slice(0, 68)
        ];
        let cx = margin;
        rowVals.forEach((val, i) => {
          pushRect(cx, y - 18, alertCols[i], 18, i === 0 ? badgeBg : [1, 1, 1], [0.82, 0.86, 0.9]);
          pushText(cx + 4, y - 12, val, 7.2, i === 0, i === 0 ? badgeTxt : [0.08, 0.12, 0.2]);
          cx += alertCols[i];
        });
        y -= 18;
      });
    }

    // Seção 2: Matriz semanal resumida
    y -= 14;
    if (y < 90) y = startPage('Matriz semanal de conformidade');
    pushText(margin, y, 'Resumo por Semana e Funcionario', 10, true, [0.06, 0.09, 0.16]);
    y -= 14;

    const mCols = [68, 128, 76, 72, 72, 68, 72, 74, contentW - 630];
    const mHeaders = ['Semana', 'Funcionario', 'Status', 'Horas', 'Limite', 'RSR/Min', 'Domingo', 'Seq. Dias', 'Regime'];
    function drawMatrixHeader(cy) {
      let cx = margin;
      mHeaders.forEach((h, i) => {
        pushRect(cx, cy - 17, mCols[i], 17, [0.122, 0.306, 0.471], [0.78, 0.83, 0.88]);
        pushText(cx + 4, cy - 11.5, h, 7.5, true, [1, 1, 1]);
        cx += mCols[i];
      });
      return cy - 17;
    }
    y = drawMatrixHeader(y);

    (compliance.weeks || []).forEach((wk) => {
      (workbook.employees || []).forEach((emp) => {
        const row = compliance.weeklyMatrix[`${wk.weekNumber}|${emp.id}`];
        if (!row) return;
        if (y - 16 < 32) {
          y = startPage('Matriz semanal de conformidade (continuacao)');
          y = drawMatrixHeader(y);
        }
        const stBg = row.status === 'ok' ? [0.92, 0.99, 0.96] : row.status === 'warn' ? [0.996, 0.953, 0.78] : [0.996, 0.886, 0.886];
        const stTxt = row.status === 'ok' ? [0.02, 0.47, 0.34] : row.status === 'warn' ? [0.57, 0.25, 0.05] : [0.72, 0.11, 0.11];
        const stLabel = row.status === 'ok' ? 'OK' : row.status === 'warn' ? 'ATENCAO' : 'FORA REGRA';
        const vals = [
          row.weekLabel,
          row.empName.slice(0, 22),
          stLabel,
          row.realFormatted,
          `${row.effectiveLimitHours} h`,
          `${row.rsrCount}/${row.minRsrRequired}`,
          row.hasSundayOff ? 'Folga' : 'Trab./Vazio',
          `${row.maxStreak} d`,
          row.regime === '12x36' ? '12x36' : row.regime === 'revezamento_6h' ? 'Revez. 6h' : 'Normal 5x2'
        ];
        let cx = margin;
        vals.forEach((v, i) => {
          pushRect(cx, y - 16, mCols[i], 16, i === 2 ? stBg : [1, 1, 1], [0.84, 0.88, 0.91]);
          pushText(cx + 4, y - 10.5, v, 7.2, i === 2, i === 2 ? stTxt : [0.08, 0.12, 0.2]);
          cx += mCols[i];
        });
        y -= 16;
      });
    });

    if (ops.length > 0) pagesContent.push(ops.join('\n'));
    return assemblePdfFromStreams(pagesContent, pageW, pageH);
  }

  function downloadPDF(workbook, month, orderedEmployees) {
    const bytes = buildPdfBytes(workbook, month, orderedEmployees);
    const blob = new Blob([bytes], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const monthName = (Const.MONTHS[month.monthIndex] || 'escala').toLowerCase();
    a.href = url;
    a.download = `escala-5x2-${monthName}-${month.year}.pdf`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function downloadXLSX(workbook) {
    const bytes = Xlsx.buildXlsxBytes(workbook);
    const blob = new Blob([bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'escala-5x2.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function downloadCompliancePDF(workbook, month, compliance) {
    const bytes = buildCompliancePdfBytes(workbook, month, compliance);
    const blob = new Blob([bytes], { type: 'application/pdf' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const monthName = (Const.MONTHS[month.monthIndex] || 'escala').toLowerCase();
    a.href = url;
    a.download = `relatorio-conformidade-${monthName}-${month.year}.pdf`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  function downloadComplianceXLSX(workbook, month, compliance) {
    const bytes = Xlsx.buildComplianceXlsxBytes(workbook, month, compliance);
    const blob = new Blob([bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const monthName = (Const.MONTHS[month.monthIndex] || 'escala').toLowerCase();
    a.href = url;
    a.download = `relatorio-conformidade-${monthName}-${month.year}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }

  const exported = {
    buildPdfBytes,
    buildCompliancePdfBytes,
    downloadPDF,
    downloadXLSX,
    downloadCompliancePDF,
    downloadComplianceXLSX
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  } else {
    root.EscalaExporter = exported;
  }
})(typeof window !== 'undefined' ? window : globalThis);
