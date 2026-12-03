export interface ConceptValue {
  code: string;
  name: string;
  value: number;
  type: 'DV' | 'RT';
}

export interface EmployeeStub {
  idHr: string;
  name: string;
  concepts: Record<string, ConceptValue>;
  liquido: number;
  remCAporte: number;
  remSAporte: number;
  salarioFamiliar: number;
  totalHaberes: number;
  totalDescuentos: number;
}

export interface ParsingLog {
  id: string;
  message: string;
  type: 'info' | 'success' | 'warning' | 'error';
  timestamp: string;
}

export interface ComparisonResult {
  code: string;
  name: string;
  calculated: number;
  reported: number;
  difference: number;
  type: 'DV' | 'RT';
  hasReportedValue?: boolean;
}

export type ControlSource = 'totrep' | 'op' | 'both';

export interface ProcessingResult {
  employees: EmployeeStub[];
  conceptsMap: Record<string, { name: string; type: 'DV' | 'RT' }>;
  dvKeys: string[];
  rtK: string[]; // RT keys
  totalsReported: Record<string, number>;
  reportedLiquido: number;
  calculatedLiquido: number;
  calculatedHaberes: number;
  reportedHaberes: number;
  calculatedDescuentos: number;
  reportedDescuentos: number;
  controlSource: ControlSource;
  controlFileName: string;
  hasConceptBreakdown: boolean;
  controlTotalsFound: boolean;
  comparisons: ComparisonResult[];
  hasDiscrepancies: boolean;
}

export type NameDiffStatus =
  | 'match'
  | 'name_mismatch'
  | 'similar_name'
  | 'only_a'
  | 'only_b';

export interface PayrollComparisonEntry {
  key: string;
  status: NameDiffStatus;
  similarity: number;
  diffReason: string;
  empA: EmployeeStub | null;
  empB: EmployeeStub | null;
}

export interface PayrollComparisonResult {
  fileAName: string;
  fileBName: string;
  employeesA: EmployeeStub[];
  employeesB: EmployeeStub[];
  entries: PayrollComparisonEntry[];
  stats: {
    totalA: number;
    totalB: number;
    matches: number;
    nameMismatches: number;
    similarNames: number;
    onlyA: number;
    onlyB: number;
    totalDifferences: number;
  };
}
