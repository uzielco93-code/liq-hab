import * as pdfjs from 'pdfjs-dist';
// @ts-ignore
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  EmployeeStub,
  ComparisonResult,
  ControlSource,
  ProcessingResult,
  PayrollComparisonEntry,
  PayrollComparisonResult
} from '../types';

// Use the bundled local worker via Vite's ?url import which resolves correctly in dev and prod
pdfjs.GlobalWorkerOptions.workerSrc = pdfWorker;

/**
 * Parses Spanish/Argentine format numbers to numeric floats.
 * Handles thousands separator (.) and decimal separator (,).
 * Handles negative signs either at the start or trailing at the end (common in payrolls).
 */
export function es2f(s: string): number {
  if (!s) return 0;
  let clean = s.trim().replace(/[$\s]/g, '');
  let isNegative = false;
  
  if (clean.endsWith('-')) {
    isNegative = true;
    clean = clean.substring(0, clean.length - 1);
  } else if (clean.startsWith('-')) {
    isNegative = true;
    clean = clean.substring(1);
  }

  // payroll decimal format always separates decimals by commas (e.g. 10.903,57)
  if (clean.includes(',')) {
    clean = clean.replace(/\./g, '').replace(',', '.');
  } else {
    // If no comma but has a dot, detect if it's thousands separator or decimal dot
    const lastDot = clean.lastIndexOf('.');
    if (lastDot !== -1 && clean.length - lastDot - 1 === 2) {
      // Treated as decimal dot (e.g., 12345.67)
    } else {
      // Treated as thousands dot (e.g., 10.000 -> 10000)
      clean = clean.replace(/\./g, '');
    }
  }

  const val = parseFloat(clean);
  return isNaN(val) ? 0 : isNegative ? -val : val;
}

/**
 * Groups PDF text items into lines with a coordinate tolerance (default 4 units).
 * This ensures that items slightly misaligned vertically are processed as the same row.
 */
export async function extractPdfLines(
  file: File,
  onProgress?: (current: number, total: number) => void
): Promise<string[]> {
  const buf = await file.arrayBuffer();
  const loadingTask = pdfjs.getDocument({ data: buf });
  const pdf = await loadingTask.promise;
  const lines: string[] = [];

  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    
    // Group text items by Y coordinate (rounding with 4 units tolerance)
    const tolerance = 4;
    const byY: Record<number, { x: number; s: string }[]> = {};
    
    for (const item of content.items) {
      if ('str' in item) {
        const str = item.str;
        if (!str) continue;
        
        const x = item.transform[4];
        const y = item.transform[5];
        
        // Find existing Y group within tolerance
        let matchedY = Object.keys(byY).map(Number).find(ey => Math.abs(ey - y) < tolerance);
        if (matchedY === undefined) {
          matchedY = y;
          byY[matchedY] = [];
        }
        
        byY[matchedY].push({ x, s: str });
      }
    }
    
    // Sort Y groups descending (from top of page to bottom)
    const sortedYs = Object.keys(byY).map(Number).sort((a, b) => b - a);
    
    for (const y of sortedYs) {
      // Sort items within each line horizontally (from left to right)
      const row = byY[y].sort((a, b) => a.x - b.x).map(i => i.s).join(' ');
      if (row.trim()) {
        lines.push(row);
      }
    }
    
    if (onProgress) {
      onProgress(p, pdf.numPages);
    }
  }
  
  return lines;
}

/**
 * Parses individual employee receipts PDF and groups/consolidates duplicates.
 */
export function parseEmployeeReceipts(lines: string[], logFn: (msg: string, type: 'info' | 'success' | 'warning' | 'error') => void): EmployeeStub[] {
  const stubs: EmployeeStub[] = [];
  let currentStub: EmployeeStub | null = null;
  let hasLiquidoForCurrentStub = false;

  for (let idx = 0; idx < lines.length; idx++) {
    const line = lines[idx];
    if (!line) continue;
    const trimmed = line.trim();

    // Check for employee header line
    // Look for patterns like "Id. Hr: 125656158 Apellido y Nombre : QUERRO, ENRIQUE OMAR"
    const hrMatch = trimmed.match(/Id\.\s*Hr:?\s*(\d+)\s+Apellido\s+y\s+Nombre\s*:\s*([A-ZÁÉÍÓÚÜÑÀ\s,.'\-]+?)(?:\s{2,}|\s+Centro(?:\s+Pago)?|\s+Cargo|\s+Fecha|\s+CUIL|\s+DNI|$)/i);
    const fallbackMatch = trimmed.match(/Apellido\s+y\s+Nombre\s*:\s*([A-ZÁÉÍÓÚÜÑÀ\s,.'\-]+?)(?:\s{2,}|\s+Centro(?:\s+Pago)?|\s+Cargo|\s+Fecha|\s+CUIL|\s+DNI|$)/i);
    
    const nameMatch = hrMatch ? hrMatch[2] : (fallbackMatch ? fallbackMatch[1] : null);
    const idHr = hrMatch ? hrMatch[1].trim() : "";

    if (nameMatch) {
      if (currentStub) {
        stubs.push(currentStub);
      }
      
      const cleanName = nameMatch.trim().replace(/\s+/g, ' ');
      currentStub = {
        idHr: idHr,
        name: cleanName,
        concepts: {},
        liquido: 0,
        remCAporte: 0,
        remSAporte: 0,
        salarioFamiliar: 0,
        totalHaberes: 0,
        totalDescuentos: 0
      };
      hasLiquidoForCurrentStub = false;
      continue;
    }

    if (!currentStub) continue;

    // Scan for high-level summaries: Rem c/ Aporte, Rem s/ Aporte, Salario Familiar
    const remCAporteMatch = trimmed.match(/Rem\s*(?:\.|uneraci[oó]n)?\s*c\/?\s*Aporte:?\s*([\d\.]+,\d{2})/i);
    if (remCAporteMatch) {
      currentStub.remCAporte = es2f(remCAporteMatch[1]);
    }

    const remSAporteMatch = trimmed.match(/Rem\s*(?:\.|uneraci[oó]n)?\s*s\/?\s*Aporte:?\s*([\d\.]+,\d{2})/i);
    if (remSAporteMatch) {
      currentStub.remSAporte = es2f(remSAporteMatch[1]);
    }

    const salarioFamiliarMatch = trimmed.match(/Salario\s+Familiar:?\s*([\d\.]+,\d{2})/i) || trimmed.match(/Sal_?\s*Fam(?:iliar)?:?\s*([\d\.]+,\d{2})/i);
    if (salarioFamiliarMatch) {
      currentStub.salarioFamiliar = es2f(salarioFamiliarMatch[1]);
    }

    // Scan for Liquido net pay (only once per stub to avoid double counting)
    if (!hasLiquidoForCurrentStub) {
      const liqMatch = trimmed.match(/Liquido\s+([\d\.]+,\d{2})/i) || trimmed.match(/Liq\.\s*Pesos:\s*([\d\.]+,\d{2})/i);
      if (liqMatch) {
        currentStub.liquido = es2f(liqMatch[1]);
        hasLiquidoForCurrentStub = true;
        continue;
      }
    }

    // Look for DV concepts (Haberes/Earnings)
    // Format: "DV <CODE> <Description> <Value>"
    const dvMatch = trimmed.match(/^DV\s+(\d+)\s+(.+?)\s+([\d\.]+,\d{2})$/);
    if (dvMatch) {
      const [, code, desc, valueStr] = dvMatch;
      const key = `DV_${code}`;
      const value = es2f(valueStr);
      
      if (!currentStub.concepts[key]) {
        currentStub.concepts[key] = {
          code,
          name: desc.trim(),
          value: 0,
          type: 'DV'
        };
      }
      currentStub.concepts[key].value += value;
      continue;
    }

    // Look for RT concepts (Descuentos/Deductions)
    // Format: "RT <CODE> <Description> <Value>"
    const rtMatch = trimmed.match(/^RT\s+(\d+)\s+(.+?)\s+([\d\.]+,\d{2})$/);
    if (rtMatch) {
      const [, code, desc, valueStr] = rtMatch;
      const key = `RT_${code}`;
      const value = es2f(valueStr);
      
      if (!currentStub.concepts[key]) {
        currentStub.concepts[key] = {
          code,
          name: desc.trim(),
          value: 0,
          type: 'RT'
        };
      }
      currentStub.concepts[key].value += value;
      continue;
    }
  }

  // Push final stub
  if (currentStub) {
    stubs.push(currentStub);
  }

  // Consolidate employees (an employee might have multiple stubs across different pages)
  const consolidatedMap: Record<string, EmployeeStub> = {};
  const orderedKeys: string[] = [];

  for (const stub of stubs) {
    const uKey = stub.name.toUpperCase().trim();
    if (!consolidatedMap[uKey]) {
      consolidatedMap[uKey] = {
        idHr: stub.idHr,
        name: stub.name,
        concepts: {},
        liquido: 0,
        remCAporte: 0,
        remSAporte: 0,
        salarioFamiliar: 0,
        totalHaberes: 0,
        totalDescuentos: 0
      };
      orderedKeys.push(uKey);
    } else {
      // If we got an idHr on a duplicate page and the previous was empty
      if (!consolidatedMap[uKey].idHr && stub.idHr) {
        consolidatedMap[uKey].idHr = stub.idHr;
      }
    }
    
    const target = consolidatedMap[uKey];
    target.liquido += stub.liquido;
    target.remCAporte += stub.remCAporte;
    target.remSAporte += stub.remSAporte;
    target.salarioFamiliar += stub.salarioFamiliar;
    
    for (const [ckey, concept] of Object.entries(stub.concepts)) {
      if (!target.concepts[ckey]) {
        target.concepts[ckey] = { ...concept };
      } else {
        target.concepts[ckey].value += concept.value;
      }
    }
  }

  // Calculate totalHaberes and totalDescuentos for consolidated stubs
  for (const key of orderedKeys) {
    const target = consolidatedMap[key];
    let sumDV = 0;
    let sumRT = 0;
    for (const concept of Object.values(target.concepts)) {
      if (concept.type === 'DV') {
        sumDV += concept.value;
      } else if (concept.type === 'RT') {
        sumRT += concept.value;
      }
    }
    target.totalHaberes = sumDV;
    target.totalDescuentos = sumRT;
  }

  return orderedKeys.map(k => consolidatedMap[k]);
}

/**
 * Parses Totrep or Orden de Pago (OP) PDF to extract official concept totals,
 * global Haberes/Descuentos, and Net Liquido reported.
 */
export function parseTotrep(lines: string[]): {
  totalsReported: Record<string, number>;
  reportedLiquido: number;
  reportedHaberes: number;
  reportedDescuentos: number;
} {
  const totalsReported: Record<string, number> = {};
  let sumReparticionHaberes = 0;
  let sumReparticionDescuentos = 0;
  let sumOfTotalsReparticion = 0;

  let sumOfLiquidoAPagar = 0;
  let sumFallbackLiquido = 0;
  let sumGenericTotal = 0;
  let sumExplicitHaberes = 0;
  let sumExplicitDescuentos = 0;

  const amountRegex = /\$?\s*([\d\.]+,\d{2})/;
  const globalAmountRegex = /([\d\.]+,\d{2})/g;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    if (!line) continue;
    const trimmed = line.trim();
    const nextTrimmed = i + 1 < lines.length ? (lines[i + 1] || '').trim() : '';

    // 1. Standard concept codes (TOTREP format):
    // Format 1: "DV 1000003 Asignación Basica 4607257,86 0,00"
    // Format 2: "RT 660060 Aporte Personal Jubilatorio 0,00 3350392,50"
    const conceptMatch = trimmed.match(/^(DV|RT)\s+(\d+)\s+(.+)$/);
    if (conceptMatch) {
      const [, type, code, rest] = conceptMatch;
      const key = `${type}_${code}`;

      const numMatches = rest.match(globalAmountRegex);
      if (numMatches && numMatches.length > 0) {
        if (numMatches.length >= 2) {
          const val1 = es2f(numMatches[numMatches.length - 2]);
          const val2 = es2f(numMatches[numMatches.length - 1]);

          if (type === 'DV') {
            totalsReported[key] = val1 !== 0 ? val1 : val2;
          } else {
            totalsReported[key] = val2 !== 0 ? val2 : val1;
          }
        } else {
          totalsReported[key] = es2f(numMatches[0]);
        }
      }
      continue;
    }

    // 2. Multi-column header row followed by 3 numbers on next line (common in OP summary tables):
    // e.g. "Haberes   Descuentos   Líquido" -> "15.420.123,45  3.120.000,00  12.300.123,45"
    if (
      /(?:Haberes|Remuneraciones|Bruto)/i.test(trimmed) &&
      /(?:Descuentos|Retenciones|Deducciones)/i.test(trimmed) &&
      /(?:L[iíì]quido|Neto)/i.test(trimmed) &&
      !globalAmountRegex.test(trimmed)
    ) {
      const nextNums = nextTrimmed.match(globalAmountRegex);
      if (nextNums && nextNums.length >= 3) {
        const habVal = es2f(nextNums[0]);
        const descVal = es2f(nextNums[1]);
        const liqVal = es2f(nextNums[2]);
        if (habVal > 0) sumReparticionHaberes += habVal;
        if (descVal > 0) sumReparticionDescuentos += descVal;
        if (liqVal > 0) sumOfTotalsReparticion += liqVal;
        continue;
      }
    }
    globalAmountRegex.lastIndex = 0;

    // 3. "TOTALES POR REPARTICIÓN", "TOTALES GENERALES", "TOTAL GENERAL", "TOTAL LIQUIDACIÓN"
    const totalRepMatch =
      trimmed.match(/TOTALES\s+POR\s+REPARTICI[ÓO]N:?/i) ||
      trimmed.match(/TOTALES\s+GENERALES:?/i) ||
      trimmed.match(/TOTAL\s+GENERAL:?/i) ||
      trimmed.match(/TOTAL(?:ES)?\s+(?:DE\s+)?LIQUIDACI[ÓO]N:?/i);

    if (totalRepMatch) {
      let numMatches = trimmed.match(globalAmountRegex);
      if ((!numMatches || numMatches.length === 0) && nextTrimmed) {
        numMatches = nextTrimmed.match(globalAmountRegex);
      }
      if (numMatches && numMatches.length >= 3) {
        const habVal = es2f(numMatches[0]);
        const descVal = es2f(numMatches[1]);
        const liqVal = es2f(numMatches[2]);
        if (habVal > 0) sumReparticionHaberes += habVal;
        if (descVal > 0) sumReparticionDescuentos += descVal;
        if (liqVal > 0) sumOfTotalsReparticion += liqVal;
      } else if (numMatches && numMatches.length === 1) {
        const val = es2f(numMatches[0]);
        if (val > 0) {
          sumOfTotalsReparticion += val;
        }
      }
      continue;
    }

    // 4. Explicit Haberes / Remuneraciones / Devengados total lines (common in OP)
    const habMatch = trimmed.match(
      /(?:Total(?:\s+de)?\s+(?:Haberes|Remuneraciones|Devengados|Bruto)|Haberes(?:\s+Totales)?)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i
    );
    if (habMatch) {
      const val = es2f(habMatch[1]);
      if (val > 0) sumExplicitHaberes += val;
    } else if (/^(?:Total(?:\s+de)?\s+(?:Haberes|Remuneraciones|Devengados|Bruto)|Haberes\s+Totales)\s*[:.\-]*$/i.test(trimmed)) {
      const nextNum = nextTrimmed.match(amountRegex);
      if (nextNum) {
        const val = es2f(nextNum[1]);
        if (val > 0) sumExplicitHaberes += val;
      }
    }

    // 5. Explicit Descuentos / Retenciones total lines (common in OP)
    const descMatch = trimmed.match(
      /(?:Total(?:\s+de)?\s+(?:Descuentos|Retenciones|Deducciones)|Descuentos(?:\s+Totales)?)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i
    );
    if (descMatch) {
      const val = es2f(descMatch[1]);
      if (val > 0) sumExplicitDescuentos += val;
    } else if (/^(?:Total(?:\s+de)?\s+(?:Descuentos|Retenciones|Deducciones)|Descuentos\s+Totales)\s*[:.\-]*$/i.test(trimmed)) {
      const nextNum = nextTrimmed.match(amountRegex);
      if (nextNum) {
        const val = es2f(nextNum[1]);
        if (val > 0) sumExplicitDescuentos += val;
      }
    }

    // 6. Primary Net Pay lines ("Líquido a Pagar", "Liq. Pesos", "Monto Total Líquido", "Líquido Neto", "Neto a Pagar")
    const liqMatch =
      trimmed.match(/L[iíì]quido\s+a\s+(?:Pagar|Abonar)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/Liq\.\s*(?:a\s*Pagar|Pesos)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/Monto\s+Total\s+L[iíì]quido(?:\s+por\s+Empresa)?\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/L[iíì]quido\s+Neto(?:\s+a\s+Pagar)?\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/Neto\s+a\s+(?:Pagar|Cobrar|Abonar)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i);

    if (liqMatch) {
      const val = es2f(liqMatch[1]);
      if (val > 0) {
        sumOfLiquidoAPagar += val;
      }
      continue;
    } else if (
      /^(?:L[iíì]quido\s+a\s+(?:Pagar|Abonar)|Liq\.\s*(?:a\s*Pagar|Pesos)|Monto\s+Total\s+L[iíì]quido|L[iíì]quido\s+Neto|Neto\s+a\s+(?:Pagar|Cobrar|Abonar))\s*[:.\-]*$/i.test(
        trimmed
      )
    ) {
      const nextNum = nextTrimmed.match(amountRegex);
      if (nextNum) {
        const val = es2f(nextNum[1]);
        if (val > 0) sumOfLiquidoAPagar += val;
      }
      continue;
    }

    // 7. Tertiary OP Net/Order Total lines ("Total Orden de Pago", "Total a Pagar", "Importe Total", "Total Líquido", "Líquido:")
    const fallbackLiqMatch =
      trimmed.match(/Total(?:\s+de\s+la)?\s+Orden\s+de\s+Pago(?:\s*(?:N[°ºo.]*|#)\s*\d+(?:\/\d+)?)?\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/Total\s+(?:L[iíì]quido|Neto|a\s+Pagar|a\s+Abonar)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/Importe\s+(?:Neto|Total|a\s+Pagar|a\s+Abonar|Liquidado)\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i) ||
      trimmed.match(/(?:^|\s)L[iíì]quido\s*[:.\-]*\s*\$?\s*([\d\.]+,\d{2})/i);

    if (fallbackLiqMatch) {
      const val = es2f(fallbackLiqMatch[1]);
      if (val > 0) {
        sumFallbackLiquido += val;
      }
      continue;
    } else if (
      /^(?:Total(?:\s+de\s+la)?\s+Orden\s+de\s+Pago|Total\s+(?:L[iíì]quido|Neto|a\s+Pagar|a\s+Abonar)|Importe\s+(?:Neto|Total|a\s+Pagar|a\s+Abonar|Liquidado)|L[iíì]quido)\s*[:.\-]*$/i.test(
        trimmed
      )
    ) {
      const nextNum = nextTrimmed.match(amountRegex);
      if (nextNum) {
        const val = es2f(nextNum[1]);
        if (val > 0) sumFallbackLiquido += val;
      }
      continue;
    }

    // 8. Generic "TOTAL" / "TOTALES" row with 3 numbers or 1 number (lowest priority)
    if (/^TOTAL(?:ES)?(?:\s*[:.\-]|\s+\$|\s+[\d\.]+,\d{2})/i.test(trimmed) && !habMatch && !descMatch) {
      const nums = trimmed.match(globalAmountRegex);
      if (nums && nums.length >= 3) {
        const habVal = es2f(nums[0]);
        const descVal = es2f(nums[1]);
        const liqVal = es2f(nums[2]);
        if (habVal > 0 && sumReparticionHaberes === 0) sumReparticionHaberes += habVal;
        if (descVal > 0 && sumReparticionDescuentos === 0) sumReparticionDescuentos += descVal;
        if (liqVal > 0) sumGenericTotal += liqVal;
      } else if (nums && nums.length === 1) {
        const val = es2f(nums[0]);
        if (val > 0) sumGenericTotal += val;
      }
    }
  }

  const reportedHaberes = sumReparticionHaberes > 0 ? sumReparticionHaberes : sumExplicitHaberes;
  const reportedDescuentos = sumReparticionDescuentos > 0 ? sumReparticionDescuentos : sumExplicitDescuentos;

  let reportedLiquido = 0;
  if (sumOfTotalsReparticion > 0) {
    reportedLiquido = sumOfTotalsReparticion;
  } else if (sumOfLiquidoAPagar > 0) {
    reportedLiquido = sumOfLiquidoAPagar;
  } else if (sumFallbackLiquido > 0) {
    reportedLiquido = sumFallbackLiquido;
  } else if (sumGenericTotal > 0) {
    reportedLiquido = sumGenericTotal;
  } else if (reportedHaberes > 0 && reportedDescuentos > 0) {
    reportedLiquido = Math.max(0, reportedHaberes - reportedDescuentos);
  }

  return { totalsReported, reportedLiquido, reportedHaberes, reportedDescuentos };
}

/**
 * Validates stubs totals against reported summary totals (TOTREP and/or Orden de Pago).
 */
export function processAndCompare(
  employees: EmployeeStub[],
  totalsReported: Record<string, number>,
  reportedLiquido: number,
  options?: {
    reportedHaberes?: number;
    reportedDescuentos?: number;
    controlSource?: ControlSource;
    controlFileName?: string;
  }
): ProcessingResult {
  const conceptsMap: Record<string, { name: string; type: 'DV' | 'RT' }> = {};
  const controlSource: ControlSource = options?.controlSource ?? 'totrep';
  const controlFileName = options?.controlFileName ?? 'TOTREP';
  const reportedHaberes = options?.reportedHaberes ?? 0;
  const reportedDescuentos = options?.reportedDescuentos ?? 0;

  // Collect all unique concepts across all stubs and assign column names dynamically
  for (const emp of employees) {
    for (const [key, concept] of Object.entries(emp.concepts)) {
      if (!conceptsMap[key]) {
        conceptsMap[key] = {
          name: concept.name,
          type: concept.type
        };
      } else if (concept.name.length > conceptsMap[key].name.length) {
        conceptsMap[key].name = concept.name;
      }
    }
  }

  const dvKeys = Object.keys(conceptsMap).filter(k => k.startsWith('DV_')).sort();
  const rtK = Object.keys(conceptsMap).filter(k => k.startsWith('RT_')).sort();

  // Aggregate sums from all stubs for each concept
  const calculatedSums: Record<string, number> = {};
  for (const emp of employees) {
    for (const [key, concept] of Object.entries(emp.concepts)) {
      calculatedSums[key] = (calculatedSums[key] || 0) + concept.value;
    }
  }

  // Sum global totals from stubs
  const calculatedLiquido = employees.reduce((acc, emp) => acc + emp.liquido, 0);
  const calculatedHaberes = employees.reduce((acc, emp) => acc + emp.totalHaberes, 0);
  const calculatedDescuentos = employees.reduce((acc, emp) => acc + emp.totalDescuentos, 0);

  const reportedKeys = Object.keys(totalsReported);
  const hasConceptBreakdown = reportedKeys.length > 0;
  const hasReportedDV = reportedKeys.some(k => k.startsWith('DV_'));
  const hasReportedRT = reportedKeys.some(k => k.startsWith('RT_'));

  // Compare each concept
  const comparisons: ComparisonResult[] = [];
  const allConceptKeys = new Set([...Object.keys(calculatedSums), ...reportedKeys]);

  for (const key of allConceptKeys) {
    const calculated = calculatedSums[key] || 0;
    const isPresentInReported = Object.prototype.hasOwnProperty.call(totalsReported, key);
    const reported = totalsReported[key] || 0;

    const parts = key.split('_');
    const type = parts[0] as 'DV' | 'RT';
    const code = parts[1] || '';
    const name = conceptsMap[key]?.name || `Concepto ${code}`;

    // When control comes only from Orden de Pago (OP) and the OP doesn't break down
    // that concept group, treat it as informational unless OP itself failed to report any totals.
    const groupBrokenDown =
      controlSource === 'op'
        ? type === 'DV'
          ? hasReportedDV
          : hasReportedRT
        : hasConceptBreakdown;

    const hasReportedValue = isPresentInReported || groupBrokenDown;
    const rawDiff = hasReportedValue ? Math.abs(calculated - reported) : 0;
    const difference = rawDiff <= 0.02 ? 0 : rawDiff;

    if (difference > 0.02 || calculated > 0 || reported > 0) {
      comparisons.push({
        code,
        name,
        calculated,
        reported,
        difference,
        type,
        hasReportedValue
      });
    }
  }

  // Sort comparisons by type (DV then RT) and then by code
  comparisons.sort((a, b) => {
    if (a.type !== b.type) return a.type === 'DV' ? -1 : 1;
    return a.code.localeCompare(b.code);
  });

  const controlTotalsFound =
    hasConceptBreakdown || reportedLiquido > 0 || reportedHaberes > 0 || reportedDescuentos > 0;

  const liqDiff = Math.abs(calculatedLiquido - reportedLiquido);
  const habDiff = reportedHaberes > 0 ? Math.abs(calculatedHaberes - reportedHaberes) : 0;
  const descDiff = reportedDescuentos > 0 ? Math.abs(calculatedDescuentos - reportedDescuentos) : 0;

  const hasConceptDiscrepancies = comparisons.some(c => c.hasReportedValue !== false && c.difference > 0.02);
  const hasGlobalDiscrepancies = liqDiff > 0.02 || habDiff > 0.02 || descDiff > 0.02;
  const hasDiscrepancies = !controlTotalsFound || hasConceptDiscrepancies || hasGlobalDiscrepancies;

  return {
    employees,
    conceptsMap,
    dvKeys,
    rtK,
    totalsReported,
    reportedLiquido,
    calculatedLiquido,
    calculatedHaberes,
    reportedHaberes,
    calculatedDescuentos,
    reportedDescuentos,
    controlSource,
    controlFileName,
    hasConceptBreakdown,
    controlTotalsFound,
    comparisons,
    hasDiscrepancies
  };
}

function strictCleanName(name: string): string {
  return name.trim().replace(/\s+/g, ' ').toUpperCase();
}

function normalizeName(name: string): string {
  return strictCleanName(name)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[,.'\-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function levenshteinDistance(a: string, b: string): number {
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  const dp: number[][] = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;

  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(
        dp[i - 1][j] + 1,
        dp[i][j - 1] + 1,
        dp[i - 1][j - 1] + cost
      );
    }
  }
  return dp[m][n];
}

function computeNameSimilarity(nameA: string, nameB: string): number {
  const normA = normalizeName(nameA);
  const normB = normalizeName(nameB);
  if (!normA || !normB) return 0;
  if (normA === normB) return 1;

  const maxLen = Math.max(normA.length, normB.length);
  const levSim = 1 - levenshteinDistance(normA, normB) / maxLen;

  const tokensA = new Set(normA.split(' ').filter(Boolean));
  const tokensB = new Set(normB.split(' ').filter(Boolean));
  let intersection = 0;
  for (const t of tokensA) {
    if (tokensB.has(t)) intersection++;
  }
  const union = new Set([...tokensA, ...tokensB]).size;
  const tokenSim = union > 0 ? intersection / union : 0;

  return levSim * 0.55 + tokenSim * 0.45;
}

/**
 * Compares two payroll files (employeesA vs employeesB) to identify matches,
 * surname/name spelling or Id. Hr differences, fuzzy similar names, and additions/removals.
 */
export function comparePayrolls(
  employeesA: EmployeeStub[],
  employeesB: EmployeeStub[],
  fileAName: string,
  fileBName: string
): PayrollComparisonResult {
  const usedA = new Set<number>();
  const usedB = new Set<number>();
  const entries: PayrollComparisonEntry[] = [];

  // Pass 1: Match by Id. Hr when both have a valid Id. Hr
  const mapBById = new Map<string, number[]>();
  employeesB.forEach((emp, idx) => {
    const id = emp.idHr.trim();
    if (id) {
      const list = mapBById.get(id) || [];
      list.push(idx);
      mapBById.set(id, list);
    }
  });

  employeesA.forEach((empA, idxA) => {
    const idA = empA.idHr.trim();
    if (!idA) return;
    const candidates = mapBById.get(idA);
    if (!candidates || candidates.length === 0) return;

    const idxB = candidates.find(i => !usedB.has(i));
    if (idxB === undefined) return;

    const empB = employeesB[idxB];
    usedA.add(idxA);
    usedB.add(idxB);

    const strictA = strictCleanName(empA.name);
    const strictB = strictCleanName(empB.name);
    const normA = normalizeName(empA.name);
    const normB = normalizeName(empB.name);
    const sim = Math.round(computeNameSimilarity(empA.name, empB.name) * 100);

    if (strictA === strictB) {
      entries.push({
        key: `match-${idxA}-${idxB}`,
        status: 'match',
        similarity: 100,
        diffReason: 'Coincidencia exacta en Id. Hr y Apellido y Nombre',
        empA,
        empB
      });
    } else if (normA === normB) {
      entries.push({
        key: `orth-${idxA}-${idxB}`,
        status: 'name_mismatch',
        similarity: 99,
        diffReason: 'Mismo Id. Hr · Diferencia de tildes, comas o puntuación en el nombre',
        empA,
        empB
      });
    } else {
      entries.push({
        key: `mismatch-id-${idxA}-${idxB}`,
        status: 'name_mismatch',
        similarity: sim,
        diffReason: 'Mismo Id. Hr · Diferente Apellido y Nombre',
        empA,
        empB
      });
    }
  });

  // Pass 2: Match remaining by exact normalized Apellido y Nombre
  employeesA.forEach((empA, idxA) => {
    if (usedA.has(idxA)) return;
    const normA = normalizeName(empA.name);
    if (!normA) return;

    const idxB = employeesB.findIndex((empB, i) => !usedB.has(i) && normalizeName(empB.name) === normA);
    if (idxB === -1) return;

    const empB = employeesB[idxB];
    usedA.add(idxA);
    usedB.add(idxB);

    const strictA = strictCleanName(empA.name);
    const strictB = strictCleanName(empB.name);
    const idMismatch = empA.idHr && empB.idHr && empA.idHr.trim() !== empB.idHr.trim();

    if (idMismatch) {
      entries.push({
        key: `id-diff-${idxA}-${idxB}`,
        status: 'name_mismatch',
        similarity: 98,
        diffReason: `Mismo Apellido y Nombre · Distinto Id. Hr (${empA.idHr} vs ${empB.idHr})`,
        empA,
        empB
      });
    } else if (strictA !== strictB) {
      entries.push({
        key: `orth2-${idxA}-${idxB}`,
        status: 'name_mismatch',
        similarity: 99,
        diffReason: 'Diferencia de tildes, comas o puntuación en Apellido y Nombre',
        empA,
        empB
      });
    } else {
      entries.push({
        key: `match2-${idxA}-${idxB}`,
        status: 'match',
        similarity: 100,
        diffReason: 'Coincidencia exacta en Apellido y Nombre',
        empA,
        empB
      });
    }
  });

  // Pass 3: Fuzzy similarity matching on remaining unmatched entries
  const fuzzyCandidates: { idxA: number; idxB: number; score: number }[] = [];
  employeesA.forEach((empA, idxA) => {
    if (usedA.has(idxA)) return;
    employeesB.forEach((empB, idxB) => {
      if (usedB.has(idxB)) return;
      const score = computeNameSimilarity(empA.name, empB.name);
      if (score >= 0.68) {
        fuzzyCandidates.push({ idxA, idxB, score });
      }
    });
  });

  fuzzyCandidates.sort((x, y) => y.score - x.score);
  for (const cand of fuzzyCandidates) {
    if (usedA.has(cand.idxA) || usedB.has(cand.idxB)) continue;
    usedA.add(cand.idxA);
    usedB.add(cand.idxB);

    const empA = employeesA[cand.idxA];
    const empB = employeesB[cand.idxB];
    const pct = Math.round(cand.score * 100);

    entries.push({
      key: `sim-${cand.idxA}-${cand.idxB}`,
      status: 'similar_name',
      similarity: pct,
      diffReason: `Posible diferencia de escritura en Apellido y Nombre (${pct}% similitud)`,
      empA,
      empB
    });
  }

  // Pass 4: Remaining unmatched
  employeesA.forEach((empA, idxA) => {
    if (usedA.has(idxA)) return;
    entries.push({
      key: `onlyA-${idxA}`,
      status: 'only_a',
      similarity: 0,
      diffReason: 'Presente únicamente en Archivo 1 (no figura en Archivo 2)',
      empA,
      empB: null
    });
  });

  employeesB.forEach((empB, idxB) => {
    if (usedB.has(idxB)) return;
    entries.push({
      key: `onlyB-${idxB}`,
      status: 'only_b',
      similarity: 0,
      diffReason: 'Presente únicamente en Archivo 2 (no figura en Archivo 1)',
      empA: null,
      empB
    });
  });

  // Sort entries: differences first (name_mismatch, similar_name, only_a, only_b), then exact matches alphabetically
  const statusPriority: Record<string, number> = {
    name_mismatch: 0,
    similar_name: 1,
    only_a: 2,
    only_b: 3,
    match: 4
  };

  entries.sort((x, y) => {
    const pDiff = statusPriority[x.status] - statusPriority[y.status];
    if (pDiff !== 0) return pDiff;
    const nameX = x.empA?.name || x.empB?.name || '';
    const nameY = y.empA?.name || y.empB?.name || '';
    return nameX.localeCompare(nameY, 'es');
  });

  const matches = entries.filter(e => e.status === 'match').length;
  const nameMismatches = entries.filter(e => e.status === 'name_mismatch').length;
  const similarNames = entries.filter(e => e.status === 'similar_name').length;
  const onlyA = entries.filter(e => e.status === 'only_a').length;
  const onlyB = entries.filter(e => e.status === 'only_b').length;

  return {
    fileAName,
    fileBName,
    employeesA,
    employeesB,
    entries,
    stats: {
      totalA: employeesA.length,
      totalB: employeesB.length,
      matches,
      nameMismatches,
      similarNames,
      onlyA,
      onlyB,
      totalDifferences: nameMismatches + similarNames + onlyA + onlyB
    }
  };
}
