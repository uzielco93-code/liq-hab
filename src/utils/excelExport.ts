import ExcelJS from 'exceljs';
import { ProcessingResult, PayrollComparisonResult, EmployeeStub } from '../types';

const FONT_FAMILY = 'Calibri';

const COLORS = {
  // Neutral / Structure
  titleBg: '1E293B',
  titleText: 'FFFFFF',
  headerNeutralBg: 'E2E8F0',
  headerNeutralText: '0F172A',
  cellNeutralBg: 'F8FAFC',
  cellNeutralText: '0F172A',
  totalNeutralBg: 'CBD5E1',
  borderThin: 'CBD5E1',
  borderStrong: '334155',
  zebraBg: 'F8FAFC',

  // Haberes (Green)
  haberesHeaderBg: 'D1FAE5',
  haberesHeaderText: '065F46',
  haberesCellBg: 'F0FDF4',
  haberesCellText: '047857',
  haberesTotalBg: 'A7F3D0',
  haberesTotalText: '064E3B',

  // Deberes / Descuentos (Red)
  deberesHeaderBg: 'FEE2E2',
  deberesHeaderText: '991B1B',
  deberesCellBg: 'FEF2F2',
  deberesCellText: 'B91C1C',
  deberesTotalBg: 'FECACA',
  deberesTotalText: '7F1D1D',

  // Warning / Similar
  amberBg: 'FEF3C7',
  amberText: '92400E',
};

const THIN_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'thin', color: { argb: COLORS.borderThin } },
  left: { style: 'thin', color: { argb: COLORS.borderThin } },
  bottom: { style: 'thin', color: { argb: COLORS.borderThin } },
  right: { style: 'thin', color: { argb: COLORS.borderThin } },
};

const HEADER_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'medium', color: { argb: COLORS.borderStrong } },
  left: { style: 'thin', color: { argb: COLORS.borderThin } },
  bottom: { style: 'medium', color: { argb: COLORS.borderStrong } },
  right: { style: 'thin', color: { argb: COLORS.borderThin } },
};

const TOTALS_BORDER: Partial<ExcelJS.Borders> = {
  top: { style: 'medium', color: { argb: COLORS.borderStrong } },
  left: { style: 'thin', color: { argb: COLORS.borderThin } },
  bottom: { style: 'double', color: { argb: COLORS.borderStrong } },
  right: { style: 'thin', color: { argb: COLORS.borderThin } },
};

function colLetter(colNumber: number): string {
  let letter = '';
  let n = colNumber;
  while (n > 0) {
    const mod = (n - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    n = Math.floor((n - 1) / 26);
  }
  return letter;
}

async function downloadWorkbook(wb: ExcelJS.Workbook, filename: string) {
  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/**
 * Exports full styled Excel workbook for Conciliación (Recibos vs TOTREP).
 */
export async function exportConciliacionExcel(result: ProcessingResult): Promise<string> {
  const { employees, dvKeys, rtK, conceptsMap } = result;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Liquidación de Haberes';
  wb.created = new Date();

  // =========================================================================
  // SHEET 1: Matriz de Liquidación
  // =========================================================================
  const ws1 = wb.addWorksheet('Matriz de Liquidación', {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 3 }],
  });

  const dvCount = dvKeys.length;
  const rtCount = rtK.length;
  const totalHabCol = 2 + dvCount + 1;
  const rtStartCol = totalHabCol + 1;
  const totalDescCol = rtStartCol + rtCount;
  const liqCol = totalDescCol + 1;
  const totalCols1 = liqCol;

  // Row 1: Title Banner
  ws1.mergeCells(1, 1, 1, totalCols1);
  const titleCell1 = ws1.getCell(1, 1);
  titleCell1.value = 'MATRIZ DE LIQUIDACIÓN DE HABERES POR AGENTE';
  titleCell1.font = { name: FONT_FAMILY, size: 13, bold: true, color: { argb: COLORS.titleText } };
  titleCell1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
  titleCell1.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws1.getRow(1).height = 28;

  // Row 2: Category Header Row
  ws1.getCell(2, 1).value = 'AGENTE';
  ws1.mergeCells(2, 1, 2, 2);

  ws1.getCell(2, 3).value = 'HABERES / DEVENGADOS (DV)';
  ws1.mergeCells(2, 3, 2, totalHabCol);

  ws1.getCell(2, rtStartCol).value = 'DEBERES / DESCUENTOS (RT)';
  ws1.mergeCells(2, rtStartCol, 2, totalDescCol);

  ws1.getCell(2, liqCol).value = 'LIQUIDACIÓN';

  ws1.getRow(2).height = 22;
  for (let c = 1; c <= totalCols1; c++) {
    const cell = ws1.getCell(2, c);
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = HEADER_BORDER;
    if (c <= 2) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    } else if (c <= totalHabCol) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.haberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesHeaderBg } };
    } else if (c <= totalDescCol) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.deberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesHeaderBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    }
  }

  // Row 3: Column Headers
  const headers1: string[] = ['Id. Hr', 'Apellido y Nombre'];
  dvKeys.forEach((k) => headers1.push(conceptsMap[k]?.name || k));
  headers1.push('Total Haberes');
  rtK.forEach((k) => headers1.push(conceptsMap[k]?.name || k));
  headers1.push('Total Deberes');
  headers1.push('Líquido a Pagar');

  const hRow1 = ws1.getRow(3);
  hRow1.values = headers1;
  hRow1.height = 30;
  for (let c = 1; c <= totalCols1; c++) {
    const cell = hRow1.getCell(c);
    cell.border = HEADER_BORDER;
    cell.alignment = {
      vertical: 'middle',
      horizontal: c <= 2 ? 'left' : 'right',
      wrapText: true,
    };
    if (c <= 2) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    } else if (c <= totalHabCol) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.haberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesHeaderBg } };
    } else if (c <= totalDescCol) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.deberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesHeaderBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    }
  }

  // Data rows (Row 4+)
  const dataStartRow1 = 4;
  employees.forEach((emp, idx) => {
    const rIdx = dataStartRow1 + idx;
    const rowValues: (string | number | null)[] = [emp.idHr || '', emp.name];
    dvKeys.forEach((k) => rowValues.push(emp.concepts[k]?.value || null));
    rowValues.push(emp.totalHaberes || 0);
    rtK.forEach((k) => rowValues.push(emp.concepts[k]?.value || null));
    rowValues.push(emp.totalDescuentos || 0);
    rowValues.push(emp.liquido || 0);

    const row = ws1.getRow(rIdx);
    row.values = rowValues;
    row.height = 20;

    for (let c = 1; c <= totalCols1; c++) {
      const cell = row.getCell(c);
      cell.border = THIN_BORDER;
      if (c <= 2) {
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
        cell.font = { name: FONT_FAMILY, size: 10, bold: c === 2, color: { argb: COLORS.cellNeutralText } };
        if (idx % 2 === 1) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebraBg } };
        }
      } else if (c <= totalHabCol) {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.numFmt = '$#,##0.00';
        cell.font = {
          name: FONT_FAMILY,
          size: 10,
          bold: c === totalHabCol,
          color: { argb: COLORS.haberesCellText },
        };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesCellBg } };
      } else if (c <= totalDescCol) {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.numFmt = '$#,##0.00';
        cell.font = {
          name: FONT_FAMILY,
          size: 10,
          bold: c === totalDescCol,
          color: { argb: COLORS.deberesCellText },
        };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesCellBg } };
      } else {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.numFmt = '$#,##0.00';
        cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.cellNeutralText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.cellNeutralBg } };
      }
    }
  });

  // Totals Row
  const dataEndRow1 = dataStartRow1 + Math.max(employees.length - 1, 0);
  const totRowIdx1 = dataStartRow1 + employees.length;
  const totRow1 = ws1.getRow(totRowIdx1);
  totRow1.height = 24;
  totRow1.getCell(1).value = '';
  totRow1.getCell(2).value = 'TOTALES GENERALES';

  for (let c = 3; c <= totalCols1; c++) {
    const col = colLetter(c);
    let calcSum = 0;
    if (c <= 2 + dvCount) {
      const k = dvKeys[c - 3];
      calcSum = employees.reduce((s, e) => s + (e.concepts[k]?.value || 0), 0);
    } else if (c === totalHabCol) {
      calcSum = employees.reduce((s, e) => s + (e.totalHaberes || 0), 0);
    } else if (c < totalDescCol) {
      const k = rtK[c - rtStartCol];
      calcSum = employees.reduce((s, e) => s + (e.concepts[k]?.value || 0), 0);
    } else if (c === totalDescCol) {
      calcSum = employees.reduce((s, e) => s + (e.totalDescuentos || 0), 0);
    } else {
      calcSum = employees.reduce((s, e) => s + (e.liquido || 0), 0);
    }

    totRow1.getCell(c).value =
      employees.length > 0
        ? { formula: `SUM(${col}${dataStartRow1}:${col}${dataEndRow1})`, result: calcSum }
        : 0;
  }

  for (let c = 1; c <= totalCols1; c++) {
    const cell = totRow1.getCell(c);
    cell.border = TOTALS_BORDER;
    cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right' };
    if (c > 2) cell.numFmt = '$#,##0.00';

    if (c <= 2) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalNeutralBg } };
    } else if (c <= totalHabCol) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.haberesTotalText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesTotalBg } };
    } else if (c <= totalDescCol) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.deberesTotalText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesTotalBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalNeutralBg } };
    }
  }

  // Auto widths for Sheet 1
  ws1.getColumn(1).width = 14;
  ws1.getColumn(2).width = 34;
  for (let c = 3; c <= totalCols1; c++) {
    const headerLen = (headers1[c - 1] || '').length;
    ws1.getColumn(c).width = Math.min(Math.max(headerLen + 4, 16), 30);
  }
  ws1.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: 3, column: totalCols1 },
  };

  // =========================================================================
  // SHEET 2: Resumen Consolidado
  // =========================================================================
  const ws2 = wb.addWorksheet('Resumen Consolidado', {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 2 }],
  });

  ws2.mergeCells(1, 1, 1, 7);
  const title2 = ws2.getCell(1, 1);
  title2.value = 'RESUMEN CONSOLIDADO DE CONCEPTOS CRÍTICOS POR AGENTE';
  title2.font = { name: FONT_FAMILY, size: 13, bold: true, color: { argb: COLORS.titleText } };
  title2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
  title2.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws2.getRow(1).height = 28;

  const headers2 = [
    'Id. Hr',
    'Apellido y Nombre',
    'Rem. c/ Aporte (Haber)',
    'Rem. s/ Aporte s/ S.F. (Haber)',
    'Salario Familiar (Haber)',
    'Descuentos (Deber)',
    'Líquido a Pagar',
  ];
  const hRow2 = ws2.getRow(2);
  hRow2.values = headers2;
  hRow2.height = 28;

  for (let c = 1; c <= 7; c++) {
    const cell = hRow2.getCell(c);
    cell.border = HEADER_BORDER;
    cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right', wrapText: true };
    if (c <= 2 || c === 7) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    } else if (c <= 5) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.haberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesHeaderBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.deberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesHeaderBg } };
    }
  }

  const startRow2 = 3;
  employees.forEach((emp, idx) => {
    const rIdx = startRow2 + idx;
    const remCAporte = emp.remCAporte || 0;
    const salarioFam = emp.salarioFamiliar || 0;
    const remSAporteRestado = Math.max(0, (emp.remSAporte || 0) - salarioFam);
    const descuentos = emp.totalDescuentos || 0;
    const liquido = emp.liquido || 0;

    const row = ws2.getRow(rIdx);
    row.values = [emp.idHr || '', emp.name, remCAporte, remSAporteRestado, salarioFam, descuentos, liquido];
    row.height = 20;

    for (let c = 1; c <= 7; c++) {
      const cell = row.getCell(c);
      cell.border = THIN_BORDER;
      cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right' };
      if (c > 2) cell.numFmt = '$#,##0.00';

      if (c <= 2) {
        cell.font = { name: FONT_FAMILY, size: 10, bold: c === 2, color: { argb: COLORS.cellNeutralText } };
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebraBg } };
      } else if (c <= 5) {
        cell.font = { name: FONT_FAMILY, size: 10, color: { argb: COLORS.haberesCellText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesCellBg } };
      } else if (c === 6) {
        cell.font = { name: FONT_FAMILY, size: 10, color: { argb: COLORS.deberesCellText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesCellBg } };
      } else {
        cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.cellNeutralText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.cellNeutralBg } };
      }
    }
  });

  const endRow2 = startRow2 + Math.max(employees.length - 1, 0);
  const totRowIdx2 = startRow2 + employees.length;
  const totRow2 = ws2.getRow(totRowIdx2);
  totRow2.height = 24;
  totRow2.getCell(1).value = '';
  totRow2.getCell(2).value = 'TOTALES GENERALES';

  const sums2 = [
    employees.reduce((s, e) => s + (e.remCAporte || 0), 0),
    employees.reduce((s, e) => s + Math.max(0, (e.remSAporte || 0) - (e.salarioFamiliar || 0)), 0),
    employees.reduce((s, e) => s + (e.salarioFamiliar || 0), 0),
    employees.reduce((s, e) => s + (e.totalDescuentos || 0), 0),
    employees.reduce((s, e) => s + (e.liquido || 0), 0),
  ];

  for (let c = 3; c <= 7; c++) {
    const col = colLetter(c);
    totRow2.getCell(c).value =
      employees.length > 0
        ? { formula: `SUM(${col}${startRow2}:${col}${endRow2})`, result: sums2[c - 3] }
        : 0;
  }

  for (let c = 1; c <= 7; c++) {
    const cell = totRow2.getCell(c);
    cell.border = TOTALS_BORDER;
    cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right' };
    if (c > 2) cell.numFmt = '$#,##0.00';

    if (c <= 2 || c === 7) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalNeutralBg } };
    } else if (c <= 5) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.haberesTotalText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesTotalBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.deberesTotalText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesTotalBg } };
    }
  }

  ws2.columns = [
    { width: 14 },
    { width: 34 },
    { width: 22 },
    { width: 26 },
    { width: 22 },
    { width: 20 },
    { width: 22 },
  ];
  ws2.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: 7 } };

  // =========================================================================
  // SHEET 3: Conciliación de Totales
  // =========================================================================
  const ws3 = wb.addWorksheet('Conciliación de Totales', {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 2 }],
  });

  const controlLabel =
    result.controlSource === 'op'
      ? 'ORDEN DE PAGO'
      : result.controlSource === 'both'
        ? 'TOTREP + OP'
        : 'TOTREP';

  ws3.mergeCells(1, 1, 1, 7);
  const title3 = ws3.getCell(1, 1);
  title3.value = `CONTROL Y CONCILIACIÓN DE TOTALES (RECIBOS VS ${controlLabel})`;
  title3.font = { name: FONT_FAMILY, size: 13, bold: true, color: { argb: COLORS.titleText } };
  title3.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
  title3.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws3.getRow(1).height = 28;

  const headers3 = [
    'Código',
    'Concepto',
    'Tipo',
    'Calculado (Recibos)',
    `Reportado (${controlLabel})`,
    'Diferencia',
    'Estado',
  ];
  const hRow3 = ws3.getRow(2);
  hRow3.values = headers3;
  hRow3.height = 26;
  for (let c = 1; c <= 7; c++) {
    const cell = hRow3.getCell(c);
    cell.border = HEADER_BORDER;
    cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    cell.alignment = { vertical: 'middle', horizontal: c >= 4 && c <= 6 ? 'right' : c === 7 ? 'center' : 'left' };
  }

  result.comparisons.forEach((comp, idx) => {
    const rIdx = 3 + idx;
    const hasRep = comp.hasReportedValue !== false;
    const isDiff = hasRep && comp.difference > 0.02;
    const isHaber = comp.type === 'DV';
    const row = ws3.getRow(rIdx);
    row.values = [
      comp.code,
      comp.name,
      isHaber ? 'Haber (DV)' : 'Deber / Dcto (RT)',
      comp.calculated,
      hasRep ? comp.reported : 'Sin desglose',
      hasRep ? comp.difference : 0,
      !hasRep ? 'Solo informativo' : isDiff ? 'Diferencia' : 'OK',
    ];
    row.height = 20;

    for (let c = 1; c <= 7; c++) {
      const cell = row.getCell(c);
      cell.border = THIN_BORDER;
      cell.alignment = {
        vertical: 'middle',
        horizontal: c === 4 || ((c === 5 || c === 6) && hasRep) ? 'right' : c === 7 || (c === 5 && !hasRep) ? 'center' : 'left',
      };
      if (c === 4 || ((c === 5 || c === 6) && hasRep)) cell.numFmt = '$#,##0.00';

      if (c === 3) {
        cell.font = {
          name: FONT_FAMILY,
          size: 10,
          bold: true,
          color: { argb: isHaber ? COLORS.haberesCellText : COLORS.deberesCellText },
        };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: isHaber ? COLORS.haberesCellBg : COLORS.deberesCellBg },
        };
      } else if ((c === 6 || c === 7) && hasRep) {
        cell.font = {
          name: FONT_FAMILY,
          size: 10,
          bold: isDiff || c === 7,
          color: { argb: isDiff ? COLORS.deberesCellText : COLORS.haberesCellText },
        };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: isDiff ? COLORS.deberesCellBg : COLORS.haberesCellBg },
        };
      } else if ((c === 5 || c === 6 || c === 7) && !hasRep) {
        cell.font = { name: FONT_FAMILY, size: 10, italic: true, color: { argb: '64748B' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.cellNeutralBg } };
      } else {
        cell.font = { name: FONT_FAMILY, size: 10, bold: c === 2, color: { argb: COLORS.cellNeutralText } };
      }
    }
  });

  let nextSummaryIdx = 3 + result.comparisons.length + 1;

  const appendGlobalRow = (
    code: string,
    label: string,
    tipo: string,
    calcVal: number,
    repVal: number,
    isFinalNet: boolean
  ) => {
    const diff = Math.abs(calcVal - repVal);
    const hasDiff = diff > 0.02;
    const row = ws3.getRow(nextSummaryIdx++);
    row.values = [
      code,
      label,
      tipo,
      calcVal,
      repVal,
      diff,
      hasDiff ? 'Diferencia' : 'OK',
    ];
    row.height = isFinalNet ? 24 : 22;

    for (let c = 1; c <= 7; c++) {
      const cell = row.getCell(c);
      cell.border = isFinalNet ? TOTALS_BORDER : HEADER_BORDER;
      cell.alignment = {
        vertical: 'middle',
        horizontal: c >= 4 && c <= 6 ? 'right' : c === 7 ? 'center' : 'left',
      };
      if (c >= 4 && c <= 6) cell.numFmt = '$#,##0.00';
      cell.font = {
        name: FONT_FAMILY,
        size: isFinalNet ? 11 : 10,
        bold: true,
        color: {
          argb:
            c >= 6
              ? hasDiff
                ? COLORS.deberesTotalText
                : COLORS.haberesTotalText
              : COLORS.headerNeutralText,
        },
      };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: {
          argb:
            c >= 6
              ? hasDiff
                ? COLORS.deberesTotalBg
                : COLORS.haberesTotalBg
              : COLORS.totalNeutralBg,
        },
      };
    }
  };

  if (result.reportedHaberes > 0) {
    appendGlobalRow('HAB', 'TOTAL HABERES', 'Haberes (DV)', result.calculatedHaberes, result.reportedHaberes, false);
  }
  if (result.reportedDescuentos > 0) {
    appendGlobalRow('DEB', 'TOTAL DEBERES / DESCUENTOS', 'Deberes (RT)', result.calculatedDescuentos, result.reportedDescuentos, false);
  }
  appendGlobalRow('NETO', 'LÍQUIDO NETO A PAGAR', 'Liquidación', result.calculatedLiquido, result.reportedLiquido, true);

  ws3.columns = [
    { width: 12 },
    { width: 38 },
    { width: 20 },
    { width: 22 },
    { width: 22 },
    { width: 18 },
    { width: 16 },
  ];

  const dateStr = new Date().toISOString().slice(0, 10).replace(/-/g, '');
  const filename = `Liquidacion_Haberes_${dateStr}.xlsx`;
  await downloadWorkbook(wb, filename);
  return filename;
}

const STATUS_LABELS: Record<string, string> = {
  match: 'Coincidente',
  name_mismatch: 'Diferencia en Apellido/Nombre',
  similar_name: 'Posible Diferencia (Similitud)',
  only_a: 'Solo en Archivo 1',
  only_b: 'Solo en Archivo 2',
};

function styleEmployeeSheet(
  wb: ExcelJS.Workbook,
  sheetName: string,
  title: string,
  employees: EmployeeStub[]
) {
  const ws = wb.addWorksheet(sheetName, {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 2 }],
  });

  ws.mergeCells(1, 1, 1, 8);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = title;
  titleCell.font = { name: FONT_FAMILY, size: 13, bold: true, color: { argb: COLORS.titleText } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  const headers = [
    'Id. Hr',
    'Apellido y Nombre',
    'Total Haberes (DV)',
    'Total Deberes (RT)',
    'Rem. c/ Aporte',
    'Rem. s/ Aporte s/ S.F.',
    'Salario Familiar',
    'Líquido a Pagar',
  ];
  const hRow = ws.getRow(2);
  hRow.values = headers;
  hRow.height = 28;
  for (let c = 1; c <= 8; c++) {
    const cell = hRow.getCell(c);
    cell.border = HEADER_BORDER;
    cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right', wrapText: true };
    if (c <= 2 || c === 8) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
    } else if (c === 4) {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.deberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesHeaderBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.haberesHeaderText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesHeaderBg } };
    }
  }

  const startRow = 3;
  employees.forEach((emp, idx) => {
    const rIdx = startRow + idx;
    const remSAporteRestado = Math.max(0, (emp.remSAporte || 0) - (emp.salarioFamiliar || 0));
    const row = ws.getRow(rIdx);
    row.values = [
      emp.idHr || '',
      emp.name,
      emp.totalHaberes || 0,
      emp.totalDescuentos || 0,
      emp.remCAporte || 0,
      remSAporteRestado,
      emp.salarioFamiliar || 0,
      emp.liquido || 0,
    ];
    row.height = 20;

    for (let c = 1; c <= 8; c++) {
      const cell = row.getCell(c);
      cell.border = THIN_BORDER;
      cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right' };
      if (c > 2) cell.numFmt = '$#,##0.00';

      if (c <= 2) {
        cell.font = { name: FONT_FAMILY, size: 10, bold: c === 2, color: { argb: COLORS.cellNeutralText } };
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebraBg } };
      } else if (c === 4) {
        cell.font = { name: FONT_FAMILY, size: 10, color: { argb: COLORS.deberesCellText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesCellBg } };
      } else if (c === 8) {
        cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.cellNeutralText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.cellNeutralBg } };
      } else {
        cell.font = { name: FONT_FAMILY, size: 10, color: { argb: COLORS.haberesCellText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesCellBg } };
      }
    }
  });

  const endRow = startRow + Math.max(employees.length - 1, 0);
  const totRow = ws.getRow(startRow + employees.length);
  totRow.height = 24;
  totRow.getCell(1).value = '';
  totRow.getCell(2).value = 'TOTALES GENERALES';

  const sums = [
    employees.reduce((s, e) => s + (e.totalHaberes || 0), 0),
    employees.reduce((s, e) => s + (e.totalDescuentos || 0), 0),
    employees.reduce((s, e) => s + (e.remCAporte || 0), 0),
    employees.reduce((s, e) => s + Math.max(0, (e.remSAporte || 0) - (e.salarioFamiliar || 0)), 0),
    employees.reduce((s, e) => s + (e.salarioFamiliar || 0), 0),
    employees.reduce((s, e) => s + (e.liquido || 0), 0),
  ];

  for (let c = 3; c <= 8; c++) {
    const col = colLetter(c);
    totRow.getCell(c).value =
      employees.length > 0
        ? { formula: `SUM(${col}${startRow}:${col}${endRow})`, result: sums[c - 3] }
        : 0;
  }

  for (let c = 1; c <= 8; c++) {
    const cell = totRow.getCell(c);
    cell.border = TOTALS_BORDER;
    cell.alignment = { vertical: 'middle', horizontal: c <= 2 ? 'left' : 'right' };
    if (c > 2) cell.numFmt = '$#,##0.00';

    if (c <= 2 || c === 8) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.headerNeutralText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalNeutralBg } };
    } else if (c === 4) {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.deberesTotalText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesTotalBg } };
    } else {
      cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.haberesTotalText } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesTotalBg } };
    }
  }

  ws.columns = [
    { width: 14 },
    { width: 34 },
    { width: 20 },
    { width: 20 },
    { width: 18 },
    { width: 24 },
    { width: 18 },
    { width: 20 },
  ];
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: 8 } };
}

/**
 * Exports formatted Excel workbook for the 2-file Payroll Name & Amount Comparison.
 */
export async function exportComparisonExcel(comparison: PayrollComparisonResult): Promise<string> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Liquidación de Haberes';
  wb.created = new Date();

  const buildComparisonSheet = (sheetName: string, title: string, entries: typeof comparison.entries) => {
    const ws = wb.addWorksheet(sheetName, {
      views: [{ state: 'frozen', xSplit: 0, ySplit: 2 }],
    });

    ws.mergeCells(1, 1, 1, 12);
    const tCell = ws.getCell(1, 1);
    tCell.value = title;
    tCell.font = { name: FONT_FAMILY, size: 13, bold: true, color: { argb: COLORS.titleText } };
    tCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.titleBg } };
    tCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    ws.getRow(1).height = 28;

    const headers = [
      'Estado',
      'Observación / Diferencia',
      'Id. Hr (Arch. 1)',
      `Apellido y Nombre (${comparison.fileAName})`,
      'Id. Hr (Arch. 2)',
      `Apellido y Nombre (${comparison.fileBName})`,
      'Haberes Arch. 1',
      'Haberes Arch. 2',
      'Deberes Arch. 1',
      'Deberes Arch. 2',
      'Líquido Arch. 1',
      'Líquido Arch. 2',
    ];
    const hRow = ws.getRow(2);
    hRow.values = headers;
    hRow.height = 30;

    for (let c = 1; c <= 12; c++) {
      const cell = hRow.getCell(c);
      cell.border = HEADER_BORDER;
      cell.alignment = { vertical: 'middle', horizontal: c >= 7 ? 'right' : 'left', wrapText: true };
      if (c === 7 || c === 8) {
        cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.haberesHeaderText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesHeaderBg } };
      } else if (c === 9 || c === 10) {
        cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.deberesHeaderText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesHeaderBg } };
      } else {
        cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.headerNeutralText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerNeutralBg } };
      }
    }

    const startRow = 3;
    entries.forEach((entry, idx) => {
      const rIdx = startRow + idx;
      const row = ws.getRow(rIdx);
      row.values = [
        STATUS_LABELS[entry.status] || entry.status,
        entry.diffReason,
        entry.empA?.idHr || '-',
        entry.empA?.name || '—',
        entry.empB?.idHr || '-',
        entry.empB?.name || '—',
        entry.empA?.totalHaberes || 0,
        entry.empB?.totalHaberes || 0,
        entry.empA?.totalDescuentos || 0,
        entry.empB?.totalDescuentos || 0,
        entry.empA?.liquido || 0,
        entry.empB?.liquido || 0,
      ];
      row.height = 21;

      for (let c = 1; c <= 12; c++) {
        const cell = row.getCell(c);
        cell.border = THIN_BORDER;
        cell.alignment = { vertical: 'middle', horizontal: c >= 7 ? 'right' : 'left' };
        if (c >= 7) cell.numFmt = '$#,##0.00';

        if (c === 1) {
          cell.font = {
            name: FONT_FAMILY,
            size: 10,
            bold: true,
            color: {
              argb:
                entry.status === 'match'
                  ? COLORS.haberesCellText
                  : entry.status === 'similar_name'
                    ? COLORS.amberText
                    : COLORS.deberesCellText,
            },
          };
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: {
              argb:
                entry.status === 'match'
                  ? COLORS.haberesCellBg
                  : entry.status === 'similar_name'
                    ? COLORS.amberBg
                    : COLORS.deberesCellBg,
            },
          };
        } else if (c === 7 || c === 8) {
          cell.font = { name: FONT_FAMILY, size: 10, color: { argb: COLORS.haberesCellText } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesCellBg } };
        } else if (c === 9 || c === 10) {
          cell.font = { name: FONT_FAMILY, size: 10, color: { argb: COLORS.deberesCellText } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesCellBg } };
        } else if (c === 11 || c === 12) {
          cell.font = { name: FONT_FAMILY, size: 10, bold: true, color: { argb: COLORS.cellNeutralText } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.cellNeutralBg } };
        } else {
          cell.font = {
            name: FONT_FAMILY,
            size: 10,
            bold: c === 4 || c === 6,
            color: { argb: COLORS.cellNeutralText },
          };
        }
      }
    });

    const endRow = startRow + Math.max(entries.length - 1, 0);
    const totRow = ws.getRow(startRow + entries.length);
    totRow.height = 24;
    totRow.getCell(1).value = 'TOTALES';
    totRow.getCell(2).value = `${entries.length} registros`;

    const sums = [
      entries.reduce((s, e) => s + (e.empA?.totalHaberes || 0), 0),
      entries.reduce((s, e) => s + (e.empB?.totalHaberes || 0), 0),
      entries.reduce((s, e) => s + (e.empA?.totalDescuentos || 0), 0),
      entries.reduce((s, e) => s + (e.empB?.totalDescuentos || 0), 0),
      entries.reduce((s, e) => s + (e.empA?.liquido || 0), 0),
      entries.reduce((s, e) => s + (e.empB?.liquido || 0), 0),
    ];

    for (let c = 7; c <= 12; c++) {
      const col = colLetter(c);
      totRow.getCell(c).value =
        entries.length > 0
          ? { formula: `SUM(${col}${startRow}:${col}${endRow})`, result: sums[c - 7] }
          : 0;
    }

    for (let c = 1; c <= 12; c++) {
      const cell = totRow.getCell(c);
      cell.border = TOTALS_BORDER;
      cell.alignment = { vertical: 'middle', horizontal: c >= 7 ? 'right' : 'left' };
      if (c >= 7) cell.numFmt = '$#,##0.00';

      if (c === 7 || c === 8) {
        cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.haberesTotalText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.haberesTotalBg } };
      } else if (c === 9 || c === 10) {
        cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.deberesTotalText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.deberesTotalBg } };
      } else {
        cell.font = { name: FONT_FAMILY, size: 11, bold: true, color: { argb: COLORS.headerNeutralText } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalNeutralBg } };
      }
    }

    ws.columns = [
      { width: 26 },
      { width: 38 },
      { width: 14 },
      { width: 30 },
      { width: 14 },
      { width: 30 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
    ];
    ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: 12 } };
  };

  const diffEntries = comparison.entries.filter((e) => e.status !== 'match');
  buildComparisonSheet(
    'Solo Diferencias',
    `DIFERENCIAS DETECTADAS (${comparison.fileAName} vs ${comparison.fileBName})`,
    diffEntries
  );
  buildComparisonSheet(
    'Comparativa Completa',
    `COMPARATIVA COMPLETA DE NÓMINA (${comparison.fileAName} vs ${comparison.fileBName})`,
    comparison.entries
  );
  styleEmployeeSheet(
    wb,
    'Archivo 1',
    `DETALLE ARCHIVO 1: ${comparison.fileAName}`,
    comparison.employeesA
  );
  styleEmployeeSheet(
    wb,
    'Archivo 2',
    `DETALLE ARCHIVO 2: ${comparison.fileBName}`,
    comparison.employeesB
  );

  const dateStr = new Date().toISOString().slice(0, 10).replace(/-/g, '');
  const filename = `Comparativa_Liquidaciones_${dateStr}.xlsx`;
  await downloadWorkbook(wb, filename);
  return filename;
}
