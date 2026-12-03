import { useState, useMemo, useRef, DragEvent, ChangeEvent } from 'react';
import {
  FileText,
  Play,
  RefreshCw,
  Search,
  X,
  FileSpreadsheet,
  AlertTriangle,
  CheckCircle2,
  GitCompare,
  Columns2,
  ArrowUpDown,
  UserCheck,
  UserX,
  UserPlus,
  AlertCircle,
} from 'lucide-react';
import { EmployeeStub, NameDiffStatus, PayrollComparisonResult } from '../types';
import { extractPdfLines, parseEmployeeReceipts, comparePayrolls } from '../utils/parser';
import { exportComparisonExcel } from '../utils/excelExport';

type DiffFilter = 'differences' | 'all' | 'name_mismatch' | 'similar_name' | 'only_a' | 'only_b' | 'match';
type CompareTab = 'diff' | 'side_by_side' | 'file_a' | 'file_b';

const formatMoney = (val: number) =>
  val.toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

/**
 * Highlights differing words between two names so surname/name discrepancies stand out immediately.
 */
function HighlightedName({ name, otherName }: { name: string; otherName?: string }) {
  if (!otherName) {
    return <span>{name}</span>;
  }

  const normalizeToken = (t: string) =>
    t
      .toUpperCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/[,.'\-]/g, '');

  const otherTokensStrict = new Set(otherName.trim().split(/\s+/).map((t) => t.toUpperCase()));
  const otherTokensNorm = new Set(otherName.trim().split(/\s+/).map(normalizeToken));
  const tokens = name.trim().split(/\s+/);

  return (
    <span className="inline-flex flex-wrap gap-x-1">
      {tokens.map((tok, i) => {
        const isExactMatch = otherTokensStrict.has(tok.toUpperCase());
        const isNormMatch = otherTokensNorm.has(normalizeToken(tok));

        if (isExactMatch) {
          return <span key={i}>{tok}</span>;
        }
        if (isNormMatch) {
          return (
            <span
              key={i}
              className="bg-amber-500/20 text-amber-200 px-1 rounded underline decoration-amber-400/70"
              title="Diferencia de tilde o puntuación"
            >
              {tok}
            </span>
          );
        }
        return (
          <span
            key={i}
            className="bg-amber-500/25 text-amber-200 px-1 rounded font-bold"
            title="Palabra diferente o ausente en el otro archivo"
          >
            {tok}
          </span>
        );
      })}
    </span>
  );
}

function StatusLabel({ status, similarity }: { status: NameDiffStatus; similarity: number }) {
  if (status === 'match') {
    return (
      <span className="inline-flex items-center gap-1.5 text-emerald-400 font-semibold whitespace-nowrap">
        <UserCheck className="h-3.5 w-3.5 shrink-0" />
        Coincidente
      </span>
    );
  }
  if (status === 'name_mismatch') {
    return (
      <span className="inline-flex items-center gap-1.5 text-amber-400 font-bold whitespace-nowrap">
        <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
        Dif. en Nombre / Legajo
      </span>
    );
  }
  if (status === 'similar_name') {
    return (
      <span className="inline-flex items-center gap-1.5 text-amber-300 font-bold whitespace-nowrap">
        <GitCompare className="h-3.5 w-3.5 shrink-0" />
        Similitud ({similarity}%)
      </span>
    );
  }
  if (status === 'only_a') {
    return (
      <span className="inline-flex items-center gap-1.5 text-rose-400 font-bold whitespace-nowrap">
        <UserX className="h-3.5 w-3.5 shrink-0" />
        Solo en Archivo 1
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1.5 text-sky-400 font-bold whitespace-nowrap">
      <UserPlus className="h-3.5 w-3.5 shrink-0" />
      Solo en Archivo 2
    </span>
  );
}

function SingleFileTable({
  employees,
  fileName,
  searchTerm,
}: {
  employees: EmployeeStub[];
  fileName: string;
  searchTerm: string;
}) {
  const [sortBy, setSortBy] = useState<'name' | 'idHr' | 'haberes' | 'descuentos' | 'liquido'>('name');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');

  const handleSort = (col: typeof sortBy) => {
    if (sortBy === col) {
      setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortBy(col);
      setSortDir('asc');
    }
  };

  const rows = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const filtered = q
      ? employees.filter(
          (e) => e.name.toLowerCase().includes(q) || (e.idHr && e.idHr.toLowerCase().includes(q))
        )
      : [...employees];

    filtered.sort((a, b) => {
      if (sortBy === 'name') {
        return sortDir === 'asc' ? a.name.localeCompare(b.name, 'es') : b.name.localeCompare(a.name, 'es');
      }
      if (sortBy === 'idHr') {
        return sortDir === 'asc' ? a.idHr.localeCompare(b.idHr) : b.idHr.localeCompare(a.idHr);
      }
      const valA =
        sortBy === 'haberes' ? a.totalHaberes : sortBy === 'descuentos' ? a.totalDescuentos : a.liquido;
      const valB =
        sortBy === 'haberes' ? b.totalHaberes : sortBy === 'descuentos' ? b.totalDescuentos : b.liquido;
      return sortDir === 'asc' ? valA - valB : valB - valA;
    });

    return filtered;
  }, [employees, searchTerm, sortBy, sortDir]);

  const totalHaberes = rows.reduce((s, e) => s + (e.totalHaberes || 0), 0);
  const totalDescuentos = rows.reduce((s, e) => s + (e.totalDescuentos || 0), 0);
  const totalLiquido = rows.reduce((s, e) => s + (e.liquido || 0), 0);

  return (
    <div className="border border-slate-800 rounded-xl overflow-hidden bg-[#0e1320]">
      <div className="px-4 py-3 border-b border-slate-800 bg-[#121829] flex items-center justify-between gap-4">
        <h3 className="text-sm font-bold text-white truncate" title={fileName}>
          {fileName}
        </h3>
        <span className="text-xs font-mono text-slate-400 tabular-nums shrink-0">
          {rows.length} agentes
        </span>
      </div>
      <div className="overflow-x-auto max-h-[520px]">
        <table className="w-full border-collapse font-mono text-xs tabular-nums text-right">
          <thead className="sticky top-0 z-10 bg-[#141b2e] border-b-2 border-slate-700">
            <tr>
              <th
                onClick={() => handleSort('idHr')}
                className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 cursor-pointer hover:bg-slate-800/60"
              >
                <div className="flex items-center justify-between gap-1">
                  <span>Id. Hr</span>
                  <ArrowUpDown className="h-3 w-3 text-slate-400" />
                </div>
              </th>
              <th
                onClick={() => handleSort('name')}
                className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 cursor-pointer hover:bg-slate-800/60 min-w-[220px]"
              >
                <div className="flex items-center justify-between gap-1">
                  <span>Apellido y Nombre</span>
                  <ArrowUpDown className="h-3 w-3 text-slate-400" />
                </div>
              </th>
              <th
                onClick={() => handleSort('haberes')}
                className="px-4 py-3 font-bold text-emerald-400 bg-emerald-950/25 border-r border-slate-800 cursor-pointer hover:bg-emerald-950/40"
              >
                <div className="flex items-center justify-end gap-1">
                  <span>Haberes</span>
                  <ArrowUpDown className="h-3 w-3" />
                </div>
              </th>
              <th
                onClick={() => handleSort('descuentos')}
                className="px-4 py-3 font-bold text-rose-400 bg-rose-950/25 border-r border-slate-800 cursor-pointer hover:bg-rose-950/40"
              >
                <div className="flex items-center justify-end gap-1">
                  <span>Deberes</span>
                  <ArrowUpDown className="h-3 w-3" />
                </div>
              </th>
              <th
                onClick={() => handleSort('liquido')}
                className="px-4 py-3 font-bold text-slate-100 bg-slate-800/50 cursor-pointer hover:bg-slate-800/80"
              >
                <div className="flex items-center justify-end gap-1">
                  <span>Liquidación</span>
                  <ArrowUpDown className="h-3 w-3 text-slate-400" />
                </div>
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-800/60">
            {rows.map((emp, i) => (
              <tr key={`${emp.idHr}-${emp.name}-${i}`} className="hover:bg-slate-800/40 transition-colors">
                <td className="text-left px-4 py-2.5 border-r border-slate-800/60 text-slate-400">
                  {emp.idHr || '-'}
                </td>
                <td className="text-left px-4 py-2.5 border-r border-slate-800/60 font-semibold text-slate-100 whitespace-nowrap">
                  {emp.name}
                </td>
                <td className="px-4 py-2.5 border-r border-slate-800/40 text-emerald-400 font-medium">
                  ${formatMoney(emp.totalHaberes)}
                </td>
                <td className="px-4 py-2.5 border-r border-slate-800/40 text-rose-400 font-medium">
                  ${formatMoney(emp.totalDescuentos)}
                </td>
                <td className="px-4 py-2.5 font-semibold text-slate-100 bg-slate-800/20">
                  ${formatMoney(emp.liquido)}
                </td>
              </tr>
            ))}
          </tbody>
          <tfoot className="sticky bottom-0 border-t-2 border-slate-600 bg-[#0c111d]">
            <tr className="font-bold">
              <td className="text-left px-4 py-3 border-r border-slate-800 text-slate-400">-</td>
              <td className="text-left px-4 py-3 border-r border-slate-800 font-bold text-white">
                TOTALES ({rows.length})
              </td>
              <td className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/20">
                ${formatMoney(totalHaberes)}
              </td>
              <td className="px-4 py-3 border-r border-slate-800 font-bold text-rose-400 bg-rose-950/20">
                ${formatMoney(totalDescuentos)}
              </td>
              <td className="px-4 py-3 font-bold text-slate-100 bg-slate-800/50">
                ${formatMoney(totalLiquido)}
              </td>
            </tr>
          </tfoot>
        </table>
      </div>
    </div>
  );
}

export default function PayrollComparisonView() {
  const [fileA, setFileA] = useState<File | null>(null);
  const [fileB, setFileB] = useState<File | null>(null);
  const [dragA, setDragA] = useState(false);
  const [dragB, setDragB] = useState(false);

  const [isProcessing, setIsProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [comparison, setComparison] = useState<PayrollComparisonResult | null>(null);

  const [activeTab, setActiveTab] = useState<CompareTab>('diff');
  const [diffFilter, setDiffFilter] = useState<DiffFilter>('differences');
  const [searchTerm, setSearchTerm] = useState('');
  const [isExporting, setIsExporting] = useState(false);

  const refA = useRef<HTMLInputElement>(null);
  const refB = useRef<HTMLInputElement>(null);

  const handleDrop = (e: DragEvent, setDrag: (v: boolean) => void, setFile: (f: File) => void) => {
    e.preventDefault();
    setDrag(false);
    const f = e.dataTransfer.files[0];
    if (f && f.name.toLowerCase().endsWith('.pdf')) {
      setFile(f);
      setErrorMessage(null);
    } else {
      setErrorMessage('Formato incorrecto. Por favor, suba únicamente archivos PDF de liquidación de haberes.');
    }
  };

  const handleSelect = (e: ChangeEvent<HTMLInputElement>, setFile: (f: File) => void) => {
    const f = e.target.files?.[0];
    if (f) {
      setFile(f);
      setErrorMessage(null);
    }
  };

  const handleCompare = async () => {
    if (!fileA || !fileB) return;
    setIsProcessing(true);
    setProgress(10);
    setErrorMessage(null);
    setComparison(null);

    try {
      const linesA = await extractPdfLines(fileA, (c, t) => setProgress(Math.round(10 + (c / t) * 35)));
      const employeesA = parseEmployeeReceipts(linesA, () => {});
      setProgress(50);

      const linesB = await extractPdfLines(fileB, (c, t) => setProgress(Math.round(50 + (c / t) * 40)));
      const employeesB = parseEmployeeReceipts(linesB, () => {});
      setProgress(95);

      if (employeesA.length === 0 || employeesB.length === 0) {
        setErrorMessage(
          `No se detectaron recibos válidos en ${
            employeesA.length === 0 && employeesB.length === 0
              ? 'ninguno de los dos archivos'
              : employeesA.length === 0
                ? `"${fileA.name}"`
                : `"${fileB.name}"`
          }. Verifique que correspondan a liquidaciones de haberes con "Apellido y Nombre".`
        );
        return;
      }

      const comp = comparePayrolls(employeesA, employeesB, fileA.name, fileB.name);
      setComparison(comp);
      setDiffFilter(comp.stats.totalDifferences > 0 ? 'differences' : 'all');
      setProgress(100);
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      setErrorMessage(`Error al procesar los archivos PDF: ${msg}`);
    } finally {
      setIsProcessing(false);
    }
  };

  const handleReset = () => {
    setFileA(null);
    setFileB(null);
    setComparison(null);
    setErrorMessage(null);
    setSearchTerm('');
    setProgress(0);
    setActiveTab('diff');
  };

  const handleExport = async () => {
    if (!comparison) return;
    setIsExporting(true);
    try {
      await exportComparisonExcel(comparison);
    } finally {
      setIsExporting(false);
    }
  };

  const filteredEntries = useMemo(() => {
    if (!comparison) return [];
    const q = searchTerm.trim().toLowerCase();

    return comparison.entries.filter((entry) => {
      if (diffFilter === 'differences' && entry.status === 'match') return false;
      if (diffFilter !== 'all' && diffFilter !== 'differences' && entry.status !== diffFilter) return false;

      if (!q) return true;
      const matchA =
        entry.empA &&
        (entry.empA.name.toLowerCase().includes(q) || entry.empA.idHr.toLowerCase().includes(q));
      const matchB =
        entry.empB &&
        (entry.empB.name.toLowerCase().includes(q) || entry.empB.idHr.toLowerCase().includes(q));
      return Boolean(matchA || matchB);
    });
  }, [comparison, diffFilter, searchTerm]);

  // Precompute cross-file status maps for Side-by-Side view
  const statusByEmpA = useMemo(() => {
    const map = new Map<EmployeeStub, NameDiffStatus>();
    if (!comparison) return map;
    for (const entry of comparison.entries) {
      if (entry.empA) map.set(entry.empA, entry.status);
    }
    return map;
  }, [comparison]);

  const statusByEmpB = useMemo(() => {
    const map = new Map<EmployeeStub, NameDiffStatus>();
    if (!comparison) return map;
    for (const entry of comparison.entries) {
      if (entry.empB) map.set(entry.empB, entry.status);
    }
    return map;
  }, [comparison]);

  const sideAFiltered = useMemo(() => {
    if (!comparison) return [];
    const q = searchTerm.trim().toLowerCase();
    return q
      ? comparison.employeesA.filter(
          (e) => e.name.toLowerCase().includes(q) || e.idHr.toLowerCase().includes(q)
        )
      : comparison.employeesA;
  }, [comparison, searchTerm]);

  const sideBFiltered = useMemo(() => {
    if (!comparison) return [];
    const q = searchTerm.trim().toLowerCase();
    return q
      ? comparison.employeesB.filter(
          (e) => e.name.toLowerCase().includes(q) || e.idHr.toLowerCase().includes(q)
        )
      : comparison.employeesB;
  }, [comparison, searchTerm]);

  if (!comparison && !isProcessing) {
    return (
      <div className="space-y-6">
        <div className="rounded-xl border border-slate-800 bg-[#111726] p-5">
          <h2 className="text-base font-bold text-white">
            Comparativa de Dos Liquidaciones de Haberes
          </h2>
          <p className="text-xs text-slate-400 mt-1 leading-relaxed max-w-3xl">
            Suba dos archivos PDF de liquidación de haberes para visualizar ambos padrones y detectar automáticamente diferencias en apellidos y nombres (tildes, cambios de escritura, distinto legajo), similitudes probables, bajas y altas.
          </p>
        </div>

        {errorMessage && (
          <div className="rounded-xl border border-rose-500/30 bg-rose-950/30 p-4 flex items-start gap-3 text-rose-200 text-xs">
            <AlertCircle className="h-5 w-5 text-rose-400 shrink-0 mt-0.5" />
            <div>
              <p className="font-bold text-rose-300">No se pudo completar la comparación</p>
              <p className="mt-0.5 text-rose-200/90">{errorMessage}</p>
            </div>
          </div>
        )}

        <div className="grid grid-cols-1 md:grid-cols-2 gap-6 items-stretch">
          {/* File A Dropzone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragA(true);
            }}
            onDragLeave={() => setDragA(false)}
            onDrop={(e) => handleDrop(e, setDragA, setFileA)}
            onClick={() => refA.current?.click()}
            className={`flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center cursor-pointer transition-all bg-[#0f1523] ${
              fileA
                ? 'border-emerald-500/40 bg-emerald-950/15'
                : dragA
                  ? 'border-indigo-500 bg-indigo-950/20'
                  : 'border-slate-800 hover:border-slate-600'
            }`}
          >
            <input
              type="file"
              ref={refA}
              accept=".pdf"
              className="hidden"
              onChange={(e) => handleSelect(e, setFileA)}
            />
            <div
              className={`mb-4 flex h-12 w-12 items-center justify-center rounded-lg ${
                fileA ? 'bg-emerald-500/15 text-emerald-400' : 'bg-slate-800 text-slate-400'
              }`}
            >
              <FileText className="h-6 w-6" />
            </div>
            <h3 className="text-sm font-bold text-white">Archivo 1 — Liquidación Base</h3>
            <p className="mt-1.5 text-xs text-slate-400">
              PDF de liquidación de haberes de referencia (Ej: mes anterior)
            </p>
            {fileA ? (
              <div className="mt-4 rounded-lg bg-emerald-500/10 border border-emerald-500/20 px-3 py-1.5 text-xs text-emerald-300 font-mono break-all">
                {fileA.name}
              </div>
            ) : (
              <span className="mt-4 text-xs font-semibold text-indigo-400">
                Seleccionar o soltar archivo PDF
              </span>
            )}
          </div>

          {/* File B Dropzone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragB(true);
            }}
            onDragLeave={() => setDragB(false)}
            onDrop={(e) => handleDrop(e, setDragB, setFileB)}
            onClick={() => refB.current?.click()}
            className={`flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center cursor-pointer transition-all bg-[#0f1523] ${
              fileB
                ? 'border-emerald-500/40 bg-emerald-950/15'
                : dragB
                  ? 'border-indigo-500 bg-indigo-950/20'
                  : 'border-slate-800 hover:border-slate-600'
            }`}
          >
            <input
              type="file"
              ref={refB}
              accept=".pdf"
              className="hidden"
              onChange={(e) => handleSelect(e, setFileB)}
            />
            <div
              className={`mb-4 flex h-12 w-12 items-center justify-center rounded-lg ${
                fileB ? 'bg-emerald-500/15 text-emerald-400' : 'bg-slate-800 text-slate-400'
              }`}
            >
              <FileText className="h-6 w-6" />
            </div>
            <h3 className="text-sm font-bold text-white">Archivo 2 — Liquidación a Comparar</h3>
            <p className="mt-1.5 text-xs text-slate-400">
              PDF de liquidación de haberes actual o segundo listado
            </p>
            {fileB ? (
              <div className="mt-4 rounded-lg bg-emerald-500/10 border border-emerald-500/20 px-3 py-1.5 text-xs text-emerald-300 font-mono break-all">
                {fileB.name}
              </div>
            ) : (
              <span className="mt-4 text-xs font-semibold text-indigo-400">
                Seleccionar o soltar archivo PDF
              </span>
            )}
          </div>
        </div>

        <div className="flex justify-center pt-2">
          <button
            onClick={handleCompare}
            disabled={!fileA || !fileB}
            className="flex items-center gap-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:bg-slate-800 disabled:text-slate-500 disabled:cursor-not-allowed text-white px-7 py-3 text-sm font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <Play className="h-4 w-4 fill-current" />
            Comparar Archivos y Buscar Diferencias
          </button>
        </div>
      </div>
    );
  }

  if (isProcessing) {
    return (
      <div className="flex flex-col items-center justify-center py-20 space-y-5">
        <RefreshCw className="h-10 w-10 text-indigo-400 animate-spin" />
        <div className="text-center">
          <h3 className="text-base font-bold text-white">Procesando ambas liquidaciones...</h3>
          <p className="text-xs text-slate-400 mt-1">
            Extrayendo nómina de agentes y analizando diferencias en apellidos y nombres
          </p>
        </div>
        <div className="w-full max-w-md bg-slate-800 rounded-full h-2">
          <div
            className="bg-indigo-500 h-2 rounded-full transition-all duration-300"
            style={{ width: `${progress}%` }}
          />
        </div>
        <span className="text-xs font-mono text-indigo-400 font-semibold tabular-nums">
          {progress}% Completado
        </span>
      </div>
    );
  }

  if (!comparison) return null;

  const totalHabA = filteredEntries.reduce((s, e) => s + (e.empA?.totalHaberes || 0), 0);
  const totalHabB = filteredEntries.reduce((s, e) => s + (e.empB?.totalHaberes || 0), 0);
  const totalDescA = filteredEntries.reduce((s, e) => s + (e.empA?.totalDescuentos || 0), 0);
  const totalDescB = filteredEntries.reduce((s, e) => s + (e.empB?.totalDescuentos || 0), 0);
  const totalLiqA = filteredEntries.reduce((s, e) => s + (e.empA?.liquido || 0), 0);
  const totalLiqB = filteredEntries.reduce((s, e) => s + (e.empB?.liquido || 0), 0);

  return (
    <div className="space-y-6">
      {/* Status Banner */}
      <div
        className={`rounded-xl border p-5 flex flex-col md:flex-row items-start md:items-center justify-between gap-4 ${
          comparison.stats.totalDifferences > 0
            ? 'border-amber-500/30 bg-amber-950/15'
            : 'border-emerald-500/30 bg-emerald-950/15'
        }`}
      >
        <div className="flex items-start gap-3.5">
          {comparison.stats.totalDifferences > 0 ? (
            <AlertTriangle className="h-6 w-6 text-amber-400 shrink-0 mt-0.5" />
          ) : (
            <CheckCircle2 className="h-6 w-6 text-emerald-400 shrink-0 mt-0.5" />
          )}
          <div>
            <h2 className="text-base font-bold text-white">
              {comparison.stats.totalDifferences > 0
                ? `Se detectaron ${comparison.stats.totalDifferences} diferencias en apellidos, nombres o nómina`
                : 'Nóminas 100% coincidentes en apellidos y nombres'}
            </h2>
            <p className="text-xs text-slate-300 mt-1">
              Comparando <span className="font-semibold text-white">{comparison.fileAName}</span> vs{' '}
              <span className="font-semibold text-white">{comparison.fileBName}</span>
            </p>
          </div>
        </div>

        <div className="flex items-center gap-3 shrink-0">
          <button
            onClick={handleExport}
            disabled={isExporting}
            className="flex items-center gap-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs px-4 py-2.5 font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <FileSpreadsheet className="h-4 w-4" />
            {isExporting ? 'Generando Excel...' : 'Exportar Comparativa a Excel'}
          </button>
          <button
            onClick={handleReset}
            className="flex items-center gap-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs px-4 py-2.5 font-semibold transition-colors whitespace-nowrap shrink-0"
          >
            <RefreshCw className="h-4 w-4" />
            Cargar Otros PDFs
          </button>
        </div>
      </div>

      {/* 5-Column KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-5 gap-4">
        <div className="rounded-xl bg-[#111726] border border-slate-800 p-4">
          <div className="text-xs text-slate-400 font-medium">Agentes Archivo 1</div>
          <div className="text-2xl font-bold text-white font-mono tabular-nums mt-1.5">
            {comparison.stats.totalA}
          </div>
          <div className="text-xs text-slate-500 truncate mt-1" title={comparison.fileAName}>
            {comparison.fileAName}
          </div>
        </div>

        <div className="rounded-xl bg-[#111726] border border-slate-800 p-4">
          <div className="text-xs text-slate-400 font-medium">Agentes Archivo 2</div>
          <div className="text-2xl font-bold text-white font-mono tabular-nums mt-1.5">
            {comparison.stats.totalB}
          </div>
          <div className="text-xs text-slate-500 truncate mt-1" title={comparison.fileBName}>
            {comparison.fileBName}
          </div>
        </div>

        <div className="rounded-xl bg-[#111726] border border-slate-800 p-4">
          <div className="text-xs text-slate-400 font-medium">Coincidencias Exactas</div>
          <div className="text-2xl font-bold text-emerald-400 font-mono tabular-nums mt-1.5">
            {comparison.stats.matches}
          </div>
          <div className="text-xs text-slate-500 mt-1">Apellidos y nombres idénticos</div>
        </div>

        <div className="rounded-xl bg-[#111726] border border-slate-800 p-4">
          <div className="text-xs text-slate-400 font-medium">Dif. en Apellido / Nombre</div>
          <div className="text-2xl font-bold text-amber-400 font-mono tabular-nums mt-1.5">
            {comparison.stats.nameMismatches + comparison.stats.similarNames}
          </div>
          <div className="text-xs text-slate-500 mt-1">
            {comparison.stats.nameMismatches} legajo/ortografía · {comparison.stats.similarNames} similares
          </div>
        </div>

        <div className="rounded-xl bg-[#111726] border border-slate-800 p-4 col-span-2 lg:col-span-1">
          <div className="text-xs text-slate-400 font-medium">Altas / Bajas</div>
          <div className="text-2xl font-bold text-rose-400 font-mono tabular-nums mt-1.5">
            {comparison.stats.onlyA + comparison.stats.onlyB}
          </div>
          <div className="text-xs text-slate-500 mt-1">
            {comparison.stats.onlyA} solo Arch. 1 · {comparison.stats.onlyB} solo Arch. 2
          </div>
        </div>
      </div>

      {/* Sub-navigation Tabs & Search Toolbar */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4 border-b border-slate-800 pb-3">
        <div className="flex flex-wrap items-center gap-1 p-1 bg-[#111726] border border-slate-800 rounded-lg">
          <button
            onClick={() => setActiveTab('diff')}
            className={`flex items-center gap-2 px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'diff'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:text-slate-100'
            }`}
          >
            <GitCompare className="h-3.5 w-3.5" />
            Diferencias en Nombres ({comparison.stats.totalDifferences})
          </button>
          <button
            onClick={() => setActiveTab('side_by_side')}
            className={`flex items-center gap-2 px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'side_by_side'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:text-slate-100'
            }`}
          >
            <Columns2 className="h-3.5 w-3.5" />
            Vista Lado a Lado
          </button>
          <button
            onClick={() => setActiveTab('file_a')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'file_a'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:text-slate-100'
            }`}
          >
            Archivo 1 ({comparison.employeesA.length})
          </button>
          <button
            onClick={() => setActiveTab('file_b')}
            className={`px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
              activeTab === 'file_b'
                ? 'bg-indigo-600 text-white'
                : 'text-slate-400 hover:text-slate-100'
            }`}
          >
            Archivo 2 ({comparison.employeesB.length})
          </button>
        </div>

        <div className="flex items-center gap-2.5 bg-[#111726] border border-slate-800 rounded-lg px-3.5 py-2 w-full lg:w-80">
          <Search className="h-4 w-4 text-slate-400 shrink-0" />
          <input
            type="text"
            value={searchTerm}
            onChange={(e) => setSearchTerm(e.target.value)}
            placeholder="Buscar por apellido, nombre o Id. Hr..."
            className="bg-transparent border-none text-xs text-white placeholder-slate-500 outline-none w-full"
          />
          {searchTerm && (
            <button onClick={() => setSearchTerm('')} className="text-slate-400 hover:text-white">
              <X className="h-4 w-4" />
            </button>
          )}
        </div>
      </div>

      {/* TAB 1: Name & Payroll Comparison Table */}
      {activeTab === 'diff' && (
        <div className="space-y-4">
          {/* Filter segmented bar */}
          <div className="flex flex-wrap items-center gap-1.5">
            {[
              { id: 'differences', label: `Solo Diferencias (${comparison.stats.totalDifferences})` },
              { id: 'all', label: `Todos (${comparison.entries.length})` },
              { id: 'name_mismatch', label: `Dif. Nombre/Legajo (${comparison.stats.nameMismatches})` },
              { id: 'similar_name', label: `Similares (${comparison.stats.similarNames})` },
              { id: 'only_a', label: `Solo Archivo 1 (${comparison.stats.onlyA})` },
              { id: 'only_b', label: `Solo Archivo 2 (${comparison.stats.onlyB})` },
              { id: 'match', label: `Coincidentes (${comparison.stats.matches})` },
            ].map((f) => (
              <button
                key={f.id}
                onClick={() => setDiffFilter(f.id as DiffFilter)}
                className={`px-3 py-1.5 text-xs font-semibold rounded-lg border transition-colors whitespace-nowrap shrink-0 ${
                  diffFilter === f.id
                    ? 'bg-slate-800 border-indigo-500 text-white'
                    : 'bg-[#111726] border-slate-800 text-slate-400 hover:text-slate-200'
                }`}
              >
                {f.label}
              </button>
            ))}
          </div>

          <div className="border border-slate-800 rounded-xl overflow-hidden bg-[#0e1320]">
            <div className="overflow-x-auto max-h-[540px]">
              <table className="w-full border-collapse font-mono text-xs tabular-nums text-right">
                <thead className="sticky top-0 z-10 bg-[#141b2e] border-b-2 border-slate-700">
                  <tr>
                    <th className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 whitespace-nowrap">
                      Estado
                    </th>
                    <th className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 whitespace-nowrap">
                      Id. Hr (1 / 2)
                    </th>
                    <th className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 min-w-[230px]">
                      Apellido y Nombre — Archivo 1
                    </th>
                    <th className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 min-w-[230px]">
                      Apellido y Nombre — Archivo 2
                    </th>
                    <th className="text-left px-4 py-3 font-bold text-slate-100 border-r border-slate-800 min-w-[220px]">
                      Detalle de Diferencia
                    </th>
                    <th className="px-4 py-3 font-bold text-emerald-400 bg-emerald-950/25 border-r border-slate-800 whitespace-nowrap">
                      Haberes (1 / 2)
                    </th>
                    <th className="px-4 py-3 font-bold text-rose-400 bg-rose-950/25 border-r border-slate-800 whitespace-nowrap">
                      Deberes (1 / 2)
                    </th>
                    <th className="px-4 py-3 font-bold text-slate-100 bg-slate-800/50 whitespace-nowrap">
                      Liquidación (1 / 2)
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800/60">
                  {filteredEntries.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="px-6 py-12 text-center text-slate-400 font-sans text-sm">
                        No hay registros que coincidan con el filtro o búsqueda actual.
                      </td>
                    </tr>
                  ) : (
                    filteredEntries.map((entry) => {
                      const showDiffHighlight =
                        entry.status === 'name_mismatch' || entry.status === 'similar_name';
                      return (
                        <tr key={entry.key} className="hover:bg-slate-800/35 transition-colors">
                          <td className="text-left px-4 py-3 border-r border-slate-800/60">
                            <StatusLabel status={entry.status} similarity={entry.similarity} />
                          </td>
                          <td className="text-left px-4 py-3 border-r border-slate-800/60 text-slate-400 whitespace-nowrap">
                            <div>{entry.empA?.idHr || '-'}</div>
                            <div className="text-slate-500">{entry.empB?.idHr || '-'}</div>
                          </td>
                          <td className="text-left px-4 py-3 border-r border-slate-800/60 font-semibold text-slate-100">
                            {entry.empA ? (
                              showDiffHighlight && entry.empB ? (
                                <HighlightedName name={entry.empA.name} otherName={entry.empB.name} />
                              ) : (
                                entry.empA.name
                              )
                            ) : (
                              <span className="text-slate-500 italic">Ausente en Archivo 1</span>
                            )}
                          </td>
                          <td className="text-left px-4 py-3 border-r border-slate-800/60 font-semibold text-slate-100">
                            {entry.empB ? (
                              showDiffHighlight && entry.empA ? (
                                <HighlightedName name={entry.empB.name} otherName={entry.empA.name} />
                              ) : (
                                entry.empB.name
                              )
                            ) : (
                              <span className="text-slate-500 italic">Ausente en Archivo 2</span>
                            )}
                          </td>
                          <td className="text-left px-4 py-3 border-r border-slate-800/60 font-sans text-xs text-slate-300">
                            {entry.diffReason}
                          </td>
                          <td className="px-4 py-3 border-r border-slate-800/40 text-emerald-400 whitespace-nowrap">
                            <div>{entry.empA ? `$${formatMoney(entry.empA.totalHaberes)}` : '-'}</div>
                            <div className="text-emerald-300/80">
                              {entry.empB ? `$${formatMoney(entry.empB.totalHaberes)}` : '-'}
                            </div>
                          </td>
                          <td className="px-4 py-3 border-r border-slate-800/40 text-rose-400 whitespace-nowrap">
                            <div>{entry.empA ? `$${formatMoney(entry.empA.totalDescuentos)}` : '-'}</div>
                            <div className="text-rose-300/80">
                              {entry.empB ? `$${formatMoney(entry.empB.totalDescuentos)}` : '-'}
                            </div>
                          </td>
                          <td className="px-4 py-3 font-semibold text-slate-100 bg-slate-800/20 whitespace-nowrap">
                            <div>{entry.empA ? `$${formatMoney(entry.empA.liquido)}` : '-'}</div>
                            <div className="text-slate-300">
                              {entry.empB ? `$${formatMoney(entry.empB.liquido)}` : '-'}
                            </div>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
                {filteredEntries.length > 0 && (
                  <tfoot className="sticky bottom-0 border-t-2 border-slate-600 bg-[#0c111d]">
                    <tr className="font-bold">
                      <td colSpan={2} className="text-left px-4 py-3 border-r border-slate-800 font-bold text-white">
                        TOTALES ({filteredEntries.length})
                      </td>
                      <td colSpan={3} className="text-left px-4 py-3 border-r border-slate-800 text-xs text-slate-400 font-sans font-bold">
                        Sumatoria de registros visibles (Archivo 1 arriba / Archivo 2 abajo)
                      </td>
                      <td className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/20 whitespace-nowrap">
                        <div>${formatMoney(totalHabA)}</div>
                        <div>${formatMoney(totalHabB)}</div>
                      </td>
                      <td className="px-4 py-3 border-r border-slate-800 font-bold text-rose-400 bg-rose-950/20 whitespace-nowrap">
                        <div>${formatMoney(totalDescA)}</div>
                        <div>${formatMoney(totalDescB)}</div>
                      </td>
                      <td className="px-4 py-3 font-bold text-slate-100 bg-slate-800/50 whitespace-nowrap">
                        <div>${formatMoney(totalLiqA)}</div>
                        <div>${formatMoney(totalLiqB)}</div>
                      </td>
                    </tr>
                  </tfoot>
                )}
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 2: Side-by-Side Split View of Both Files */}
      {activeTab === 'side_by_side' && (
        <div className="grid grid-cols-1 xl:grid-cols-2 gap-6 items-stretch">
          {[
            {
              label: `Archivo 1: ${comparison.fileAName}`,
              rows: sideAFiltered,
              statusMap: statusByEmpA,
              missingLabel: 'Solo Arch. 1',
            },
            {
              label: `Archivo 2: ${comparison.fileBName}`,
              rows: sideBFiltered,
              statusMap: statusByEmpB,
              missingLabel: 'Solo Arch. 2',
            },
          ].map((panel, pIdx) => {
            const sumH = panel.rows.reduce((s, e) => s + (e.totalHaberes || 0), 0);
            const sumD = panel.rows.reduce((s, e) => s + (e.totalDescuentos || 0), 0);
            const sumL = panel.rows.reduce((s, e) => s + (e.liquido || 0), 0);

            return (
              <div
                key={pIdx}
                className="border border-slate-800 rounded-xl overflow-hidden bg-[#0e1320] flex flex-col"
              >
                <div className="px-4 py-3 border-b border-slate-800 bg-[#121829] flex items-center justify-between gap-3">
                  <h3 className="text-sm font-bold text-white truncate" title={panel.label}>
                    {panel.label}
                  </h3>
                  <span className="text-xs font-mono text-slate-400 tabular-nums shrink-0">
                    {panel.rows.length} agentes
                  </span>
                </div>
                <div className="overflow-x-auto max-h-[520px] flex-1">
                  <table className="w-full border-collapse font-mono text-xs tabular-nums text-right">
                    <thead className="sticky top-0 z-10 bg-[#141b2e] border-b-2 border-slate-700">
                      <tr>
                        <th className="text-left px-3 py-2.5 font-bold text-slate-100 border-r border-slate-800">
                          Id. Hr
                        </th>
                        <th className="text-left px-3 py-2.5 font-bold text-slate-100 border-r border-slate-800">
                          Apellido y Nombre
                        </th>
                        <th className="px-3 py-2.5 font-bold text-emerald-400 bg-emerald-950/25 border-r border-slate-800">
                          Haberes
                        </th>
                        <th className="px-3 py-2.5 font-bold text-rose-400 bg-rose-950/25 border-r border-slate-800">
                          Deberes
                        </th>
                        <th className="px-3 py-2.5 font-bold text-slate-100 bg-slate-800/50">
                          Liquidación
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800/60">
                      {panel.rows.map((emp, idx) => {
                        const st = panel.statusMap.get(emp);
                        const rowHighlight =
                          st === 'name_mismatch' || st === 'similar_name'
                            ? 'bg-amber-500/10'
                            : st === 'only_a' || st === 'only_b'
                              ? 'bg-rose-500/10'
                              : '';
                        return (
                          <tr key={`${emp.idHr}-${emp.name}-${idx}`} className={`hover:bg-slate-800/40 ${rowHighlight}`}>
                            <td className="text-left px-3 py-2 border-r border-slate-800/60 text-slate-400">
                              {emp.idHr || '-'}
                            </td>
                            <td className="text-left px-3 py-2 border-r border-slate-800/60 font-semibold text-slate-100">
                              <div className="flex items-center justify-between gap-2">
                                <span className="truncate max-w-[200px]" title={emp.name}>
                                  {emp.name}
                                </span>
                                {st && st !== 'match' && (
                                  <span
                                    className={`text-[10px] font-bold shrink-0 ${
                                      st === 'only_a' || st === 'only_b'
                                        ? 'text-rose-400'
                                        : 'text-amber-400'
                                    }`}
                                  >
                                    {st === 'only_a' || st === 'only_b' ? panel.missingLabel : 'Dif. Nombre'}
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="px-3 py-2 border-r border-slate-800/40 text-emerald-400">
                              ${formatMoney(emp.totalHaberes)}
                            </td>
                            <td className="px-3 py-2 border-r border-slate-800/40 text-rose-400">
                              ${formatMoney(emp.totalDescuentos)}
                            </td>
                            <td className="px-3 py-2 font-semibold text-slate-100 bg-slate-800/20">
                              ${formatMoney(emp.liquido)}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                    <tfoot className="sticky bottom-0 border-t-2 border-slate-600 bg-[#0c111d]">
                      <tr className="font-bold">
                        <td className="text-left px-3 py-2.5 border-r border-slate-800 text-slate-400">-</td>
                        <td className="text-left px-3 py-2.5 border-r border-slate-800 font-bold text-white">
                          TOTALES
                        </td>
                        <td className="px-3 py-2.5 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/20">
                          ${formatMoney(sumH)}
                        </td>
                        <td className="px-3 py-2.5 border-r border-slate-800 font-bold text-rose-400 bg-rose-950/20">
                          ${formatMoney(sumD)}
                        </td>
                        <td className="px-3 py-2.5 font-bold text-slate-100 bg-slate-800/50">
                          ${formatMoney(sumL)}
                        </td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* TAB 3: Full File A */}
      {activeTab === 'file_a' && (
        <SingleFileTable
          employees={comparison.employeesA}
          fileName={`Archivo 1: ${comparison.fileAName}`}
          searchTerm={searchTerm}
        />
      )}

      {/* TAB 4: Full File B */}
      {activeTab === 'file_b' && (
        <SingleFileTable
          employees={comparison.employeesB}
          fileName={`Archivo 2: ${comparison.fileBName}`}
          searchTerm={searchTerm}
        />
      )}
    </div>
  );
}
