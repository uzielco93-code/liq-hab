import { useState, useMemo, useRef, DragEvent, ChangeEvent } from 'react';
import {
  FileText,
  CheckCircle2,
  AlertTriangle,
  Search,
  FileSpreadsheet,
  Play,
  RefreshCw,
  X,
  Terminal,
  ArrowUpDown,
  Calculator,
  Layers,
  Download,
  Info,
  AlertCircle,
  GitCompare,
  Table2,
} from 'lucide-react';

import { ParsingLog, ProcessingResult } from './types';
import { extractPdfLines, parseEmployeeReceipts, parseTotrep, processAndCompare } from './utils/parser';
import { exportConciliacionExcel } from './utils/excelExport';
import PayrollComparisonView from './components/PayrollComparisonView';

type AppMode = 'reconcile' | 'compare';

const formatMoney = (val: number) =>
  val.toLocaleString('es-AR', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export default function App() {
  // Workspace Mode
  const [mode, setMode] = useState<AppMode>('reconcile');

  // Files State (Reconcile Mode)
  const [recibosFile, setRecibosFile] = useState<File | null>(null);
  const [totrepFile, setTotrepFile] = useState<File | null>(null);
  const [opFile, setOpFile] = useState<File | null>(null);

  // Drag over states
  const [isDragRec, setIsDragRec] = useState(false);
  const [isDragTot, setIsDragTot] = useState(false);
  const [isDragOp, setIsDragOp] = useState(false);

  // Processing State
  const [isProcessing, setIsProcessing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [progress, setProgress] = useState(0);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [logs, setLogs] = useState<ParsingLog[]>([]);
  const [result, setResult] = useState<ProcessingResult | null>(null);

  // UI State
  const [searchTerm, setSearchTerm] = useState('');
  const [activeTab, setActiveTab] = useState<'table' | 'validation' | 'logs'>('table');
  const [sortField, setSortField] = useState<string>('name');
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('asc');

  // Input refs for manual selection
  const refRec = useRef<HTMLInputElement>(null);
  const refTot = useRef<HTMLInputElement>(null);
  const refOp = useRef<HTMLInputElement>(null);

  const addLog = (message: string, type: 'info' | 'success' | 'warning' | 'error' = 'info') => {
    const newLog: ParsingLog = {
      id: Math.random().toString(36).substring(2, 9),
      message,
      type,
      timestamp: new Date().toLocaleTimeString(),
    };
    setLogs((prev) => [...prev, newLog]);
  };

  const createDragHandlers = (
    setDrag: (val: boolean) => void,
    setFile: (file: File) => void
  ) => {
    return {
      onDragOver: (e: DragEvent) => {
        e.preventDefault();
        setDrag(true);
      },
      onDragLeave: () => {
        setDrag(false);
      },
      onDrop: (e: DragEvent) => {
        e.preventDefault();
        setDrag(false);
        const file = e.dataTransfer.files[0];
        if (file && file.name.toLowerCase().endsWith('.pdf')) {
          setFile(file);
          setErrorMessage(null);
          addLog(`Archivo detectado por arrastre: "${file.name}"`, 'success');
        } else {
          const msg = 'Formato incorrecto. Por favor, suba únicamente archivos PDF.';
          setErrorMessage(msg);
          addLog(msg, 'error');
        }
      },
    };
  };

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>, setFile: (file: File) => void) => {
    const file = e.target.files?.[0];
    if (file) {
      setFile(file);
      setErrorMessage(null);
      addLog(`Archivo seleccionado: "${file.name}" (${(file.size / 1024).toFixed(1)} KB)`, 'success');
    }
  };

  const handleReset = () => {
    setRecibosFile(null);
    setTotrepFile(null);
    setOpFile(null);
    setResult(null);
    setProgress(0);
    setErrorMessage(null);
    setLogs([]);
    setSearchTerm('');
    setActiveTab('table');
  };

  const handleProcess = async () => {
    if (!recibosFile || (!totrepFile && !opFile)) return;

    setIsProcessing(true);
    setProgress(10);
    setErrorMessage(null);
    setLogs([]);
    setResult(null);

    addLog('Iniciando extracción y validación de liquidación de haberes...', 'info');

    try {
      addLog('Analizando archivo de recibos individuales...', 'info');
      setProgress(20);
      const rLines = await extractPdfLines(recibosFile, (curr, total) => {
        setProgress(Math.round(20 + (curr / total) * 35));
      });
      addLog(`Extracción de texto finalizada: ${rLines.length} líneas recuperadas de los recibos.`, 'success');

      addLog('Procesando recibos individuales y extrayendo haberes y deberes...', 'info');
      const employees = parseEmployeeReceipts(rLines, addLog);
      addLog(`Procesados ${employees.length} agentes únicos a partir de los recibos individuales.`, 'success');

      if (employees.length === 0) {
        const msg =
          'No se detectaron agentes en el archivo de recibos individuales. Verifique que el PDF contenga texto seleccionable con el formato "Apellido y Nombre".';
        setErrorMessage(msg);
        addLog(msg, 'error');
        return;
      }

      let combinedTotalsReported: Record<string, number> = {};
      let finalReportedLiquido = 0;
      let finalReportedHaberes = 0;
      let finalReportedDescuentos = 0;

      if (totrepFile) {
        addLog('Analizando archivo de totales por repartición (TOTREP)...', 'info');
        setProgress(60);
        const tLines = await extractPdfLines(totrepFile, (curr, total) => {
          setProgress(Math.round(60 + (curr / total) * 15));
        });
        addLog(`Extracción finalizada: ${tLines.length} líneas recuperadas de TOTREP.`, 'success');

        const totData = parseTotrep(tLines);
        combinedTotalsReported = { ...totData.totalsReported };
        finalReportedLiquido = totData.reportedLiquido;
        finalReportedHaberes = totData.reportedHaberes;
        finalReportedDescuentos = totData.reportedDescuentos;
        addLog(
          `Totales de control TOTREP recuperados: ${Object.keys(totData.totalsReported).length} conceptos oficiales.`,
          'success'
        );
      }

      if (opFile) {
        addLog('Analizando archivo de Orden de Pago (OP)...', 'info');
        setProgress(totrepFile ? 78 : 65);
        const opLines = await extractPdfLines(opFile, (curr, total) => {
          if (!totrepFile) {
            setProgress(Math.round(65 + (curr / total) * 20));
          }
        });
        addLog(`Extracción finalizada: ${opLines.length} líneas recuperadas de Orden de Pago.`, 'success');

        const opData = parseTotrep(opLines);
        combinedTotalsReported = { ...combinedTotalsReported, ...opData.totalsReported };
        if (opData.reportedLiquido > 0) {
          finalReportedLiquido = opData.reportedLiquido;
        }
        if (opData.reportedHaberes > 0 && finalReportedHaberes === 0) {
          finalReportedHaberes = opData.reportedHaberes;
        }
        if (opData.reportedDescuentos > 0 && finalReportedDescuentos === 0) {
          finalReportedDescuentos = opData.reportedDescuentos;
        }
        addLog(
          `Orden de Pago procesada: líquido detectado $${formatMoney(opData.reportedLiquido)}${
            Object.keys(opData.totalsReported).length > 0
              ? ` y ${Object.keys(opData.totalsReported).length} conceptos`
              : ' (totales globales)'
          }.`,
          opData.reportedLiquido > 0 || Object.keys(opData.totalsReported).length > 0 ? 'success' : 'warning'
        );
      }

      const controlSource = totrepFile && opFile ? 'both' : totrepFile ? 'totrep' : 'op';
      const controlFileName =
        totrepFile && opFile
          ? `${opFile.name} + ${totrepFile.name}`
          : opFile
            ? opFile.name
            : totrepFile!.name;

      setProgress(90);
      addLog(
        `Validando sumas de recibos contra ${
          controlSource === 'op' ? 'Orden de Pago' : controlSource === 'both' ? 'TOTREP y Orden de Pago' : 'TOTREP'
        }...`,
        'info'
      );
      const results = processAndCompare(employees, combinedTotalsReported, finalReportedLiquido, {
        reportedHaberes: finalReportedHaberes,
        reportedDescuentos: finalReportedDescuentos,
        controlSource,
        controlFileName,
      });

      setProgress(100);
      setResult(results);

      if (!results.controlTotalsFound) {
        addLog(
          'Advertencia: No se pudieron detectar importes de control en el archivo cargado. Verifique el formato del PDF.',
          'warning'
        );
      } else if (results.hasDiscrepancies) {
        addLog(
          'Validación finalizada con advertencias: se detectaron discrepancias entre los recibos y el documento de control.',
          'warning'
        );
      } else {
        addLog(
          'Validación finalizada con éxito: los totales de los recibos coinciden exactamente con el documento de control.',
          'success'
        );
      }
    } catch (error: unknown) {
      const msg = error instanceof Error ? error.message : String(error);
      setErrorMessage(`Fallo en el procesamiento de los PDF: ${msg}`);
      addLog(`Fallo en el procesamiento: ${msg}`, 'error');
    } finally {
      setIsProcessing(false);
    }
  };

  const handleSort = (field: string) => {
    if (sortField === field) {
      setSortDirection((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDirection('asc');
    }
  };

  const filteredAndSortedEmployees = useMemo(() => {
    if (!result) return [];

    const q = searchTerm.trim().toLowerCase();
    const filtered = q
      ? result.employees.filter(
          (emp) => emp.name.toLowerCase().includes(q) || (emp.idHr && emp.idHr.toLowerCase().includes(q))
        )
      : [...result.employees];

    return filtered.sort((a, b) => {
      if (sortField === 'name') {
        return sortDirection === 'asc'
          ? a.name.localeCompare(b.name, 'es')
          : b.name.localeCompare(a.name, 'es');
      }
      if (sortField === 'idHr') {
        const valA = a.idHr || '';
        const valB = b.idHr || '';
        return sortDirection === 'asc' ? valA.localeCompare(valB) : valB.localeCompare(valA);
      }

      let valA = 0;
      let valB = 0;
      if (sortField === 'liquido') {
        valA = a.liquido;
        valB = b.liquido;
      } else if (sortField === 'totalHaberes') {
        valA = a.totalHaberes;
        valB = b.totalHaberes;
      } else if (sortField === 'totalDescuentos') {
        valA = a.totalDescuentos;
        valB = b.totalDescuentos;
      } else {
        valA = a.concepts[sortField]?.value || 0;
        valB = b.concepts[sortField]?.value || 0;
      }

      if (valA < valB) return sortDirection === 'asc' ? -1 : 1;
      if (valA > valB) return sortDirection === 'asc' ? 1 : -1;
      return 0;
    });
  }, [result, searchTerm, sortField, sortDirection]);

  const handleExportExcel = async () => {
    if (!result) return;
    setIsExporting(true);
    try {
      const filename = await exportConciliacionExcel(result);
      addLog(`Excel generado correctamente: "${filename}"`, 'success');
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : String(err);
      addLog(`Error al exportar Excel: ${msg}`, 'error');
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="min-h-screen flex flex-col font-sans bg-[#0b0f17] text-slate-100">
      {/* Top Bar Contract: 3 clean zones (wordmark, nav links, 1 primary action) */}
      <header className="border-b border-slate-800 bg-[#0f1523] px-6 py-4">
        <div className="mx-auto flex max-w-[1440px] items-center justify-between gap-8">
          <a
            href="#inicio"
            onClick={(e) => {
              e.preventDefault();
              setMode('reconcile');
            }}
            className="text-lg font-bold tracking-tight text-white whitespace-nowrap shrink-0"
          >
            Liquidación de Haberes
          </a>

          <nav className="hidden md:flex items-center gap-6 text-sm font-medium">
            <button
              onClick={() => setMode('reconcile')}
              className={`whitespace-nowrap shrink-0 transition-colors pb-0.5 border-b-2 ${
                mode === 'reconcile'
                  ? 'text-white border-indigo-500'
                  : 'text-slate-400 border-transparent hover:text-slate-200'
              }`}
            >
              Conciliación de Haberes
            </button>
            <button
              onClick={() => setMode('compare')}
              className={`whitespace-nowrap shrink-0 transition-colors pb-0.5 border-b-2 ${
                mode === 'compare'
                  ? 'text-white border-indigo-500'
                  : 'text-slate-400 border-transparent hover:text-slate-200'
              }`}
            >
              Comparar 2 Liquidaciones
            </button>
          </nav>

          <div className="flex items-center gap-3 shrink-0">
            {mode === 'reconcile' && result ? (
              <button
                onClick={handleExportExcel}
                disabled={isExporting}
                className="flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-indigo-600 hover:bg-indigo-500 rounded-lg transition-colors whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5" />
                {isExporting ? 'Exportando...' : 'Exportar Excel'}
              </button>
            ) : (
              <button
                onClick={() => setMode(mode === 'reconcile' ? 'compare' : 'reconcile')}
                className="px-4 py-2 text-xs font-semibold text-slate-200 bg-slate-800 hover:bg-slate-700 rounded-lg transition-colors whitespace-nowrap shrink-0"
              >
                {mode === 'reconcile' ? 'Comparar Archivos' : 'Ir a Conciliación'}
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Workspace Mode Segmented Switcher (mobile + desktop accessibility) */}
      <div className="border-b border-slate-800/80 bg-[#0d121e] px-6 py-3">
        <div className="mx-auto max-w-[1440px] flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-1 p-1 bg-[#131a2b] border border-slate-800 rounded-lg">
            <button
              onClick={() => setMode('reconcile')}
              className={`flex items-center gap-2 px-4 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
                mode === 'reconcile'
                  ? 'bg-indigo-600 text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
            >
              <Table2 className="h-3.5 w-3.5" />
              Conciliación (Recibos vs OP / TOTREP)
            </button>
            <button
              onClick={() => setMode('compare')}
              className={`flex items-center gap-2 px-4 py-1.5 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
                mode === 'compare'
                  ? 'bg-indigo-600 text-white'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
            >
              <GitCompare className="h-3.5 w-3.5" />
              Comparar 2 Liquidaciones (Nombres y Apellidos)
            </button>
          </div>

          <div className="text-xs text-slate-400 hidden sm:flex items-center gap-2">
            <span>Procesamiento local en navegador</span>
            <span aria-hidden="true">·</span>
            <span>Formato contable Argentina</span>
          </div>
        </div>
      </div>

      {/* Main Workspace */}
      <main className="mx-auto w-full max-w-[1440px] flex-1 p-6 md:p-8">
        {mode === 'compare' ? (
          <PayrollComparisonView />
        ) : (
          <>
            {/* Step 1: Upload Workspace */}
            {!result && !isProcessing && (
              <div className="space-y-8">
                <div className="rounded-xl border border-slate-800 bg-[#111726] p-5 flex items-start gap-3">
                  <Info className="h-5 w-5 text-indigo-400 shrink-0 mt-0.5" />
                  <div className="text-xs leading-relaxed space-y-1 text-slate-300">
                    <p className="font-bold text-white">Procesamiento Automatizado y Conciliación Flexible</p>
                    <p>
                      Suba los <strong className="text-white">Recibos Individuales</strong> y al menos un archivo de control (<strong className="text-white">Orden de Pago</strong> o <strong className="text-white">TOTREP</strong>): el que le falte queda como opcional. El sistema extrae haberes en verde, deberes en rojo y liquidación neta en tono neutro, consolida duplicados por agente y valida los totales disponibles.
                    </p>
                  </div>
                </div>

                {errorMessage && (
                  <div className="rounded-xl border border-rose-500/30 bg-rose-950/30 p-4 flex items-start gap-3 text-rose-200 text-xs">
                    <AlertCircle className="h-5 w-5 text-rose-400 shrink-0 mt-0.5" />
                    <div>
                      <p className="font-bold text-rose-300">Error durante el procesamiento</p>
                      <p className="mt-0.5 text-rose-200/90">{errorMessage}</p>
                    </div>
                  </div>
                )}

                <div className="grid grid-cols-1 gap-6 md:grid-cols-3 items-stretch">
                  {/* Dropzone: Receipts (Required) */}
                  <div
                    {...createDragHandlers(setIsDragRec, setRecibosFile)}
                    onClick={() => refRec.current?.click()}
                    className={`group flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center cursor-pointer transition-colors bg-[#0f1523] ${
                      recibosFile
                        ? 'border-emerald-500/40 bg-emerald-950/15'
                        : isDragRec
                          ? 'border-indigo-500 bg-indigo-950/20'
                          : 'border-slate-800 hover:border-slate-600'
                    }`}
                  >
                    <input
                      type="file"
                      ref={refRec}
                      id="file-rec"
                      accept=".pdf"
                      className="hidden"
                      onChange={(e) => handleFileChange(e, setRecibosFile)}
                    />
                    <div
                      className={`mb-4 flex h-12 w-12 items-center justify-center rounded-lg ${
                        recibosFile
                          ? 'bg-emerald-500/15 text-emerald-400'
                          : 'bg-slate-800 text-slate-400 group-hover:text-indigo-400'
                      }`}
                    >
                      <FileText className="h-6 w-6" />
                    </div>
                    <h3 className="text-sm font-bold text-white">Recibos Individuales (Obligatorio)</h3>
                    <p className="mt-1.5 text-xs text-slate-400 leading-normal">
                      PDF con recibos por agente (Ej: LIQHAB_...pdf)
                    </p>
                    {recibosFile ? (
                      <div className="mt-4 flex flex-col items-center gap-2 max-w-full">
                        <div className="rounded-lg bg-emerald-500/10 border border-emerald-500/20 px-3 py-1.5 text-xs text-emerald-300 font-mono break-all max-w-full">
                          {recibosFile.name}
                        </div>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setRecibosFile(null);
                            if (refRec.current) refRec.current.value = '';
                          }}
                          className="text-[11px] font-semibold text-slate-400 hover:text-rose-400 transition-colors"
                        >
                          Quitar archivo
                        </button>
                      </div>
                    ) : (
                      <span className="mt-4 text-xs font-semibold text-indigo-400 group-hover:underline">
                        Seleccionar o soltar archivo
                      </span>
                    )}
                  </div>

                  {/* Dropzone: Orden de Pago (Required if TOTREP missing, otherwise Optional) */}
                  <div
                    {...createDragHandlers(setIsDragOp, setOpFile)}
                    onClick={() => refOp.current?.click()}
                    className={`group flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center cursor-pointer transition-colors bg-[#0f1523] ${
                      opFile
                        ? 'border-emerald-500/40 bg-emerald-950/15'
                        : isDragOp
                          ? 'border-indigo-500 bg-indigo-950/20'
                          : 'border-slate-800 hover:border-slate-600'
                    }`}
                  >
                    <input
                      type="file"
                      ref={refOp}
                      id="file-op"
                      accept=".pdf"
                      className="hidden"
                      onChange={(e) => handleFileChange(e, setOpFile)}
                    />
                    <div
                      className={`mb-4 flex h-12 w-12 items-center justify-center rounded-lg ${
                        opFile
                          ? 'bg-emerald-500/15 text-emerald-400'
                          : 'bg-slate-800 text-slate-400 group-hover:text-indigo-400'
                      }`}
                    >
                      <Calculator className="h-6 w-6" />
                    </div>
                    <h3 className="text-sm font-bold text-white">
                      Orden de Pago (OP){' '}
                      <span className="text-slate-400 font-normal">
                        {totrepFile ? '· Opcional' : ''}
                      </span>
                    </h3>
                    <p className="mt-1.5 text-xs text-slate-400 leading-normal">
                      {totrepFile
                        ? 'Opcional (ya cargó TOTREP; puede sumarlo para doble control)'
                        : 'PDF de Orden de Pago (Ej: OP_...pdf) · Opcional si sube TOTREP'}
                    </p>
                    {opFile ? (
                      <div className="mt-4 flex flex-col items-center gap-2 max-w-full">
                        <div className="rounded-lg bg-emerald-500/10 border border-emerald-500/20 px-3 py-1.5 text-xs text-emerald-300 font-mono break-all max-w-full">
                          {opFile.name}
                        </div>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setOpFile(null);
                            if (refOp.current) refOp.current.value = '';
                          }}
                          className="text-[11px] font-semibold text-slate-400 hover:text-rose-400 transition-colors"
                        >
                          Quitar archivo
                        </button>
                      </div>
                    ) : (
                      <span className="mt-4 text-xs font-semibold text-indigo-400 group-hover:underline">
                        {totrepFile ? 'Subir orden (opcional)' : 'Seleccionar o soltar archivo'}
                      </span>
                    )}
                  </div>

                  {/* Dropzone: Totrep Summary (Optional if OP uploaded) */}
                  <div
                    {...createDragHandlers(setIsDragTot, setTotrepFile)}
                    onClick={() => refTot.current?.click()}
                    className={`group flex flex-col items-center justify-center rounded-xl border-2 border-dashed p-8 text-center cursor-pointer transition-colors bg-[#0f1523] ${
                      totrepFile
                        ? 'border-emerald-500/40 bg-emerald-950/15'
                        : isDragTot
                          ? 'border-indigo-500 bg-indigo-950/20'
                          : 'border-slate-800 hover:border-slate-600'
                    }`}
                  >
                    <input
                      type="file"
                      ref={refTot}
                      id="file-tot"
                      accept=".pdf"
                      className="hidden"
                      onChange={(e) => handleFileChange(e, setTotrepFile)}
                    />
                    <div
                      className={`mb-4 flex h-12 w-12 items-center justify-center rounded-lg ${
                        totrepFile
                          ? 'bg-emerald-500/15 text-emerald-400'
                          : 'bg-slate-800 text-slate-400 group-hover:text-indigo-400'
                      }`}
                    >
                      <Layers className="h-6 w-6" />
                    </div>
                    <h3 className="text-sm font-bold text-white">
                      Total por Repartición (TOTREP){' '}
                      <span className="text-slate-400 font-normal">
                        {opFile ? '· Opcional' : ''}
                      </span>
                    </h3>
                    <p className="mt-1.5 text-xs text-slate-400 leading-normal">
                      {opFile
                        ? 'Opcional (ya cargó Orden de Pago; súbalo solo si desea desglose por código)'
                        : 'PDF de totales agrupados (Ej: TOTREP_...pdf) · Opcional si sube OP'}
                    </p>
                    {totrepFile ? (
                      <div className="mt-4 flex flex-col items-center gap-2 max-w-full">
                        <div className="rounded-lg bg-emerald-500/10 border border-emerald-500/20 px-3 py-1.5 text-xs text-emerald-300 font-mono break-all max-w-full">
                          {totrepFile.name}
                        </div>
                        <button
                          type="button"
                          onClick={(e) => {
                            e.stopPropagation();
                            setTotrepFile(null);
                            if (refTot.current) refTot.current.value = '';
                          }}
                          className="text-[11px] font-semibold text-slate-400 hover:text-rose-400 transition-colors"
                        >
                          Quitar archivo
                        </button>
                      </div>
                    ) : (
                      <span
                        className={`mt-4 text-xs font-semibold group-hover:underline ${
                          opFile ? 'text-slate-400' : 'text-indigo-400'
                        }`}
                      >
                        {opFile ? 'Subir TOTREP (opcional)' : 'Seleccionar o soltar archivo'}
                      </span>
                    )}
                  </div>
                </div>

                <div className="flex justify-center pt-2">
                  <button
                    onClick={handleProcess}
                    disabled={!recibosFile || (!totrepFile && !opFile)}
                    className="flex items-center gap-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:bg-slate-800 disabled:text-slate-500 disabled:cursor-not-allowed text-white px-7 py-3 text-sm font-semibold transition-colors w-full md:w-auto justify-center whitespace-nowrap shrink-0"
                  >
                    <Play className="h-4 w-4 fill-current" />
                    Procesar y Verificar Totales
                  </button>
                </div>
              </div>
            )}

            {/* Processing View */}
            {isProcessing && (
              <div className="flex flex-col items-center justify-center py-20 space-y-5">
                <RefreshCw className="h-10 w-10 text-indigo-400 animate-spin" />
                <div className="text-center">
                  <h3 className="text-base font-bold text-white">Extrayendo datos de los PDF...</h3>
                  <p className="text-xs text-slate-400 mt-1">
                    Este proceso toma unos segundos y se ejecuta localmente en su navegador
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
            )}

            {/* Step 2: Results View */}
            {result && (
              <div className="space-y-6">
                {/* Validation Banner Alert */}
                {result.hasDiscrepancies ? (
                  <div className="rounded-xl border border-rose-500/30 bg-rose-950/20 p-5 flex flex-col md:flex-row items-start md:items-center justify-between gap-4">
                    <div className="flex items-start gap-3.5">
                      <AlertTriangle className="h-6 w-6 text-rose-400 shrink-0 mt-0.5" />
                      <div>
                        <h2 className="text-base font-bold text-white">Se detectaron diferencias</h2>
                        <p className="text-xs text-slate-300 mt-1 leading-relaxed">
                          {!result.controlTotalsFound ? (
                            <>
                              No se detectaron importes en{' '}
                              <strong className="text-white">{result.controlFileName}</strong> (figura $0,00 reportado), por lo que la diferencia total coincide con el neto calculado. Revise la pestaña de{' '}
                              <strong className="text-white">Verificación de Totales</strong>.
                            </>
                          ) : (
                            <>
                              El monto consolidado sumando los recibos individuales difiere de lo reportado en{' '}
                              <strong className="text-white">
                                {result.controlSource === 'op'
                                  ? 'Orden de Pago'
                                  : result.controlSource === 'both'
                                    ? 'TOTREP / Orden de Pago'
                                    : 'TOTREP'}
                              </strong>
                              . Revise la pestaña de <strong className="text-white">Verificación de Totales</strong> para ver el detalle.
                            </>
                          )}
                        </p>
                      </div>
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      <button
                        onClick={() => setActiveTab('validation')}
                        className="rounded-lg bg-rose-600/20 hover:bg-rose-600/30 text-rose-300 text-xs px-4 py-2 font-semibold transition-colors border border-rose-500/30 whitespace-nowrap shrink-0"
                      >
                        Ver Diferencias
                      </button>
                      <button
                        onClick={handleExportExcel}
                        disabled={isExporting}
                        className="flex items-center gap-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs px-4 py-2 font-semibold transition-colors whitespace-nowrap shrink-0"
                      >
                        <Download className="h-4 w-4" />
                        {isExporting ? 'Exportando...' : 'Exportar Excel'}
                      </button>
                    </div>
                  </div>
                ) : (
                  <div className="rounded-xl border border-emerald-500/30 bg-emerald-950/15 p-5 flex flex-col md:flex-row items-start md:items-center justify-between gap-4">
                    <div className="flex items-start gap-3.5">
                      <CheckCircle2 className="h-6 w-6 text-emerald-400 shrink-0 mt-0.5" />
                      <div>
                        <h2 className="text-base font-bold text-white">Validación Perfecta</h2>
                        <p className="text-xs text-slate-300 mt-1 leading-relaxed">
                          {result.hasConceptBreakdown
                            ? `Todos los conceptos y el líquido neto de los recibos coinciden exactamente con ${
                                result.controlSource === 'both' ? 'TOTREP y Orden de Pago' : 'el resumen TOTREP'
                              }.`
                            : 'Los totales globales y el líquido neto de los recibos coinciden exactamente con la Orden de Pago (sin desglose de conceptos individuales en la OP).'}
                        </p>
                      </div>
                    </div>
                    <button
                      onClick={handleExportExcel}
                      disabled={isExporting}
                      className="flex items-center gap-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs px-5 py-2.5 font-semibold transition-colors whitespace-nowrap shrink-0"
                    >
                      <Download className="h-4 w-4" />
                      {isExporting ? 'Generando Excel...' : 'Descargar Excel Completo'}
                    </button>
                  </div>
                )}

                {/* Metrics cards grid */}
                <div className="grid grid-cols-2 gap-4 lg:grid-cols-5">
                  <div className="rounded-xl bg-[#111726] border border-slate-800 p-4 flex flex-col justify-between">
                    <span className="text-xs text-slate-400 font-medium">Calculado Recibos</span>
                    <div className="mt-1.5 text-lg font-bold text-slate-100 font-mono tabular-nums">
                      ${formatMoney(result.calculatedLiquido)}
                    </div>
                    <div className="text-xs text-slate-500 mt-1">Sumatoria de recibos</div>
                  </div>

                  <div className="rounded-xl bg-[#111726] border border-slate-800 p-4 flex flex-col justify-between">
                    <span className="text-xs text-slate-400 font-medium">
                      {result.controlSource === 'op'
                        ? 'Reportado Orden de Pago'
                        : result.controlSource === 'both'
                          ? 'Reportado (OP / TOTREP)'
                          : 'Reportado TOTREP'}
                    </span>
                    <div className="mt-1.5 text-lg font-bold text-white font-mono tabular-nums">
                      ${formatMoney(result.reportedLiquido)}
                    </div>
                    <div className="text-xs text-slate-500 mt-1 truncate" title={result.controlFileName}>
                      {result.controlFileName}
                    </div>
                  </div>

                  <div className="rounded-xl bg-[#111726] border border-slate-800 p-4 flex flex-col justify-between">
                    <span className="text-xs text-slate-400 font-medium">Estado Líquido Neto</span>
                    <div className="mt-1.5 flex items-center gap-1.5">
                      {Math.abs(result.calculatedLiquido - result.reportedLiquido) <= 0.02 ? (
                        <span className="inline-flex items-center gap-1.5 text-sm font-bold text-emerald-400">
                          <CheckCircle2 className="h-4 w-4" />
                          Conciliado
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1.5 text-sm font-bold text-rose-400 font-mono tabular-nums">
                          <AlertTriangle className="h-4 w-4" />
                          Dif: ${formatMoney(Math.abs(result.calculatedLiquido - result.reportedLiquido))}
                        </span>
                      )}
                    </div>
                    <div className="text-xs text-slate-500 mt-1">Control neto líquido</div>
                  </div>

                  <div className="rounded-xl bg-[#111726] border border-slate-800 p-4 flex flex-col justify-between">
                    <span className="text-xs text-slate-400 font-medium">Agentes Procesados</span>
                    <span className="text-2xl font-bold text-white mt-1.5 font-mono tabular-nums">
                      {result.employees.length}
                    </span>
                    <div className="text-xs text-slate-500 mt-1">Agentes únicos consolidados</div>
                  </div>

                  <div className="rounded-xl bg-[#111726] border border-slate-800 p-4 flex flex-col justify-between col-span-2 lg:col-span-1">
                    <span className="text-xs text-slate-400 font-medium">Conceptos Totales</span>
                    <span className="text-2xl font-bold text-white mt-1.5 font-mono tabular-nums">
                      {result.dvKeys.length + result.rtK.length}
                    </span>
                    <div className="text-xs mt-1 flex items-center gap-2">
                      <span className="text-emerald-400 font-medium">{result.dvKeys.length} Haberes</span>
                      <span aria-hidden="true" className="text-slate-600">·</span>
                      <span className="text-rose-400 font-medium">{result.rtK.length} Deberes</span>
                    </div>
                  </div>
                </div>

                {/* Results views tabs controller */}
                <div className="border-b border-slate-800 flex flex-wrap items-center justify-between gap-4 pb-3">
                  <div className="flex flex-wrap gap-1 p-1 bg-[#111726] border border-slate-800 rounded-lg">
                    <button
                      onClick={() => setActiveTab('table')}
                      className={`px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
                        activeTab === 'table'
                          ? 'bg-indigo-600 text-white'
                          : 'text-slate-400 hover:text-slate-100'
                      }`}
                    >
                      Matriz de Haberes y Resumen
                    </button>
                    <button
                      onClick={() => setActiveTab('validation')}
                      className={`px-3.5 py-2 text-xs font-semibold rounded-md transition-colors flex items-center gap-1.5 whitespace-nowrap shrink-0 ${
                        activeTab === 'validation'
                          ? 'bg-indigo-600 text-white'
                          : 'text-slate-400 hover:text-slate-100'
                      }`}
                    >
                      Verificación de Totales
                      {result.hasDiscrepancies && (
                        <AlertTriangle className="h-3.5 w-3.5 text-rose-400" />
                      )}
                    </button>
                    <button
                      onClick={() => setActiveTab('logs')}
                      className={`px-3.5 py-2 text-xs font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 ${
                        activeTab === 'logs'
                          ? 'bg-indigo-600 text-white'
                          : 'text-slate-400 hover:text-slate-100'
                      }`}
                    >
                      Registro de Extracción
                    </button>
                  </div>

                  <div className="flex items-center gap-2.5">
                    <button
                      onClick={handleExportExcel}
                      disabled={isExporting}
                      className="flex items-center gap-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs px-4 py-2 font-semibold transition-colors whitespace-nowrap shrink-0"
                    >
                      <FileSpreadsheet className="h-4 w-4" />
                      {isExporting ? 'Generando...' : 'Exportar a Excel'}
                    </button>
                    <button
                      onClick={handleReset}
                      className="flex items-center gap-2 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 text-xs px-4 py-2 font-semibold transition-colors whitespace-nowrap shrink-0"
                    >
                      <RefreshCw className="h-4 w-4" />
                      Cargar Nuevos PDFs
                    </button>
                  </div>
                </div>

                {/* TAB 1: Main dynamic preview spreadsheet matrix */}
                {activeTab === 'table' && (
                  <div className="space-y-8">
                    {/* Search and legend bar */}
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                      <div className="flex items-center gap-3 bg-[#111726] border border-slate-800 rounded-lg px-3.5 py-2 w-full sm:w-96">
                        <Search className="h-4 w-4 text-slate-400 shrink-0" />
                        <input
                          type="text"
                          value={searchTerm}
                          onChange={(e) => setSearchTerm(e.target.value)}
                          placeholder="Filtrar agentes por apellido, nombre o Id. Hr..."
                          className="bg-transparent border-none text-xs text-white placeholder-slate-500 outline-none w-full"
                        />
                        {searchTerm && (
                          <button
                            onClick={() => setSearchTerm('')}
                            className="text-slate-400 hover:text-white"
                          >
                            <X className="h-4 w-4" />
                          </button>
                        )}
                      </div>

                      <div className="flex flex-wrap items-center gap-4 text-xs font-medium">
                        <span className="text-emerald-400 font-semibold">Haberes (Verde)</span>
                        <span aria-hidden="true" className="text-slate-700">·</span>
                        <span className="text-rose-400 font-semibold">Deberes (Rojo)</span>
                        <span aria-hidden="true" className="text-slate-700">·</span>
                        <span className="text-slate-200 font-semibold">Liquidación (Neutro)</span>
                      </div>
                    </div>

                    {/* Big Matrix Table */}
                    <div className="border border-slate-800 rounded-xl overflow-hidden bg-[#0e1320]">
                      <div className="overflow-x-auto max-h-[540px]">
                        <table className="w-full border-collapse font-mono text-xs tabular-nums text-right">
                          <thead className="sticky top-0 z-20">
                            {/* Header Row 1: High level groups */}
                            <tr className="bg-[#0b101b] border-b border-slate-700 text-[11px] font-bold tracking-wide text-center">
                              <th
                                colSpan={2}
                                className="sticky left-0 bg-[#0b101b] z-30 text-left border-r border-slate-700 px-4 py-2.5 font-bold text-slate-200"
                              >
                                DATOS DEL AGENTE
                              </th>
                              <th
                                colSpan={result.dvKeys.length + 1}
                                className="border-r border-slate-700 px-4 py-2.5 font-bold text-emerald-400 bg-emerald-950/30"
                              >
                                HABERES / DEVENGADOS (DV)
                              </th>
                              <th
                                colSpan={result.rtK.length + 1}
                                className="border-r border-slate-700 px-4 py-2.5 font-bold text-rose-400 bg-rose-950/30"
                              >
                                DEBERES / DESCUENTOS (RT)
                              </th>
                              <th className="px-4 py-2.5 font-bold text-slate-100 bg-slate-800/60">
                                LIQUIDACIÓN
                              </th>
                            </tr>

                            {/* Header Row 2: Sub columns / concept names */}
                            <tr className="bg-[#141b2e] border-b-2 border-slate-700">
                              <th
                                onClick={() => handleSort('idHr')}
                                className="sticky left-0 bg-[#141b2e] z-30 text-left border-r border-slate-700 px-4 py-3 min-w-[110px] font-bold text-white cursor-pointer hover:bg-slate-800/70"
                              >
                                <div className="flex items-center justify-between gap-2">
                                  <span>Id. Hr</span>
                                  <ArrowUpDown className="h-3 w-3 text-slate-400 shrink-0" />
                                </div>
                              </th>
                              <th
                                onClick={() => handleSort('name')}
                                className="sticky left-[110px] bg-[#141b2e] z-30 text-left border-r border-slate-700 px-4 py-3 min-w-[230px] font-bold text-white cursor-pointer hover:bg-slate-800/70"
                              >
                                <div className="flex items-center justify-between gap-2">
                                  <span>Apellido y Nombre</span>
                                  <ArrowUpDown className="h-3 w-3 text-slate-400 shrink-0" />
                                </div>
                              </th>

                              {/* Haberes */}
                              {result.dvKeys.map((k) => (
                                <th
                                  key={k}
                                  onClick={() => handleSort(k)}
                                  className="px-4 py-3 border-r border-slate-800 cursor-pointer bg-emerald-950/20 hover:bg-emerald-950/40 whitespace-nowrap font-bold text-emerald-300"
                                  title={`${k}: ${result.conceptsMap[k].name}`}
                                >
                                  <div className="max-w-[130px] truncate ml-auto">
                                    {result.conceptsMap[k].name}
                                  </div>
                                </th>
                              ))}
                              <th
                                onClick={() => handleSort('totalHaberes')}
                                className="px-4 py-3 border-r border-slate-700 cursor-pointer bg-emerald-950/35 hover:bg-emerald-950/50 whitespace-nowrap font-bold text-emerald-400 min-w-[130px]"
                              >
                                <div className="flex items-center justify-end gap-1">
                                  <span>Total Haberes</span>
                                  <ArrowUpDown className="h-3 w-3 shrink-0" />
                                </div>
                              </th>

                              {/* Deberes / Descuentos */}
                              {result.rtK.map((k) => (
                                <th
                                  key={k}
                                  onClick={() => handleSort(k)}
                                  className="px-4 py-3 border-r border-slate-800 cursor-pointer bg-rose-950/20 hover:bg-rose-950/40 whitespace-nowrap font-bold text-rose-300"
                                  title={`${k}: ${result.conceptsMap[k].name}`}
                                >
                                  <div className="max-w-[130px] truncate ml-auto">
                                    {result.conceptsMap[k].name}
                                  </div>
                                </th>
                              ))}
                              <th
                                onClick={() => handleSort('totalDescuentos')}
                                className="px-4 py-3 border-r border-slate-700 cursor-pointer bg-rose-950/35 hover:bg-rose-950/50 whitespace-nowrap font-bold text-rose-400 min-w-[130px]"
                              >
                                <div className="flex items-center justify-end gap-1">
                                  <span>Total Deberes</span>
                                  <ArrowUpDown className="h-3 w-3 shrink-0" />
                                </div>
                              </th>

                              {/* Neto / Liquidación (Neutral) */}
                              <th
                                onClick={() => handleSort('liquido')}
                                className="px-4 py-3 font-bold text-slate-100 bg-slate-800/60 cursor-pointer hover:bg-slate-800/80 text-right min-w-[130px] whitespace-nowrap"
                              >
                                <div className="flex items-center justify-end gap-1">
                                  <span>Líquido Neto</span>
                                  <ArrowUpDown className="h-3 w-3 text-slate-400 shrink-0" />
                                </div>
                              </th>
                            </tr>
                          </thead>

                          <tbody className="divide-y divide-slate-800/60">
                            {filteredAndSortedEmployees.map((emp, idx) => (
                              <tr
                                key={`${emp.idHr}-${emp.name}-${idx}`}
                                className="hover:bg-slate-800/40 transition-colors"
                              >
                                <td
                                  className="sticky left-0 bg-[#0e1320] border-r border-slate-800 px-4 py-2.5 text-left text-slate-400 whitespace-nowrap min-w-[110px] truncate"
                                  title={emp.idHr}
                                >
                                  {emp.idHr || '-'}
                                </td>
                                <td
                                  className="sticky left-[110px] bg-[#0e1320] border-r border-slate-800 px-4 py-2.5 text-left font-semibold text-white whitespace-nowrap min-w-[230px] truncate"
                                  title={emp.name}
                                >
                                  {emp.name}
                                </td>

                                {/* DV values (Green) */}
                                {result.dvKeys.map((k) => {
                                  const val = emp.concepts[k]?.value;
                                  return (
                                    <td
                                      key={k}
                                      className="px-4 py-2.5 border-r border-slate-800/40 text-emerald-400 font-medium"
                                    >
                                      {val ? formatMoney(val) : '-'}
                                    </td>
                                  );
                                })}
                                <td className="px-4 py-2.5 border-r border-slate-700 text-emerald-300 font-semibold bg-emerald-950/10">
                                  ${formatMoney(emp.totalHaberes)}
                                </td>

                                {/* RT values (Red) */}
                                {result.rtK.map((k) => {
                                  const val = emp.concepts[k]?.value;
                                  return (
                                    <td
                                      key={k}
                                      className="px-4 py-2.5 border-r border-slate-800/40 text-rose-400 font-medium"
                                    >
                                      {val ? formatMoney(val) : '-'}
                                    </td>
                                  );
                                })}
                                <td className="px-4 py-2.5 border-r border-slate-700 text-rose-300 font-semibold bg-rose-950/10">
                                  ${formatMoney(emp.totalDescuentos)}
                                </td>

                                {/* Liquido Net (Neutral) */}
                                <td className="px-4 py-2.5 font-semibold text-slate-100 bg-slate-800/25">
                                  ${formatMoney(emp.liquido)}
                                </td>
                              </tr>
                            ))}
                          </tbody>

                          {/* Grand Totals Row (All bold) */}
                          <tfoot className="sticky bottom-0 z-20 border-t-2 border-slate-600 bg-[#0b101b]">
                            <tr className="font-bold text-right">
                              <td className="sticky left-0 bg-[#0b101b] border-r border-slate-700 px-4 py-3 text-left text-slate-400 font-bold">
                                -
                              </td>
                              <td className="sticky left-[110px] bg-[#0b101b] border-r border-slate-700 px-4 py-3 text-left font-bold text-white">
                                TOTALES ({filteredAndSortedEmployees.length})
                              </td>

                              {result.dvKeys.map((k) => {
                                const tot = filteredAndSortedEmployees.reduce(
                                  (s, e) => s + (e.concepts[k]?.value || 0),
                                  0
                                );
                                return (
                                  <td
                                    key={k}
                                    className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/20"
                                  >
                                    {tot > 0 ? formatMoney(tot) : '-'}
                                  </td>
                                );
                              })}
                              <td className="px-4 py-3 border-r border-slate-700 font-bold text-emerald-300 bg-emerald-950/35">
                                ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + e.totalHaberes, 0))}
                              </td>

                              {result.rtK.map((k) => {
                                const tot = filteredAndSortedEmployees.reduce(
                                  (s, e) => s + (e.concepts[k]?.value || 0),
                                  0
                                );
                                return (
                                  <td
                                    key={k}
                                    className="px-4 py-3 border-r border-slate-800 font-bold text-rose-400 bg-rose-950/20"
                                  >
                                    {tot > 0 ? formatMoney(tot) : '-'}
                                  </td>
                                );
                              })}
                              <td className="px-4 py-3 border-r border-slate-700 font-bold text-rose-300 bg-rose-950/35">
                                ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + e.totalDescuentos, 0))}
                              </td>

                              <td className="px-4 py-3 font-bold text-white bg-slate-800/70 text-right">
                                ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + e.liquido, 0))}
                              </td>
                            </tr>
                          </tfoot>
                        </table>
                      </div>
                    </div>

                    {/* Consolidated Summary Table Section */}
                    <div className="space-y-4">
                      <div>
                        <h3 className="text-base font-bold text-white">
                          Resumen Consolidado de Conceptos Críticos por Agente
                        </h3>
                        <p className="text-xs text-slate-400 mt-1 leading-normal">
                          Vista simplificada con haberes en verde (previsionales, no previsionales sin salario familiar y asignaciones familiares), deberes en rojo y liquidación neta en tono neutro.
                        </p>
                      </div>

                      <div className="border border-slate-800 rounded-xl overflow-hidden bg-[#0e1320]">
                        <div className="overflow-x-auto max-h-[480px]">
                          <table className="w-full border-collapse font-mono text-xs tabular-nums text-right">
                            <thead className="sticky top-0 z-10 bg-[#141b2e] border-b-2 border-slate-700">
                              <tr>
                                <th className="text-left px-4 py-3 min-w-[110px] border-r border-slate-700 font-bold text-white">
                                  Id. Hr
                                </th>
                                <th className="text-left px-4 py-3 min-w-[230px] border-r border-slate-700 font-bold text-white">
                                  Apellido y Nombre
                                </th>
                                <th className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/25">
                                  Rem. c/ Aporte
                                </th>
                                <th className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/25">
                                  Rem. s/ Aporte (restado S.F.)
                                </th>
                                <th className="px-4 py-3 border-r border-slate-700 font-bold text-emerald-400 bg-emerald-950/25">
                                  Salario Familiar
                                </th>
                                <th className="px-4 py-3 border-r border-slate-700 font-bold text-rose-400 bg-rose-950/25">
                                  Descuentos (Deberes)
                                </th>
                                <th className="px-4 py-3 font-bold text-slate-100 bg-slate-800/60">
                                  Líquido a Pagar
                                </th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-slate-800/60">
                              {filteredAndSortedEmployees.map((emp, idx) => {
                                const remCAporte = emp.remCAporte || 0;
                                const salarioFam = emp.salarioFamiliar || 0;
                                const remSAporteRestado = Math.max(0, (emp.remSAporte || 0) - salarioFam);
                                const descuentos = emp.totalDescuentos || 0;
                                const liquido = emp.liquido || 0;

                                return (
                                  <tr
                                    key={`sum-${emp.idHr}-${emp.name}-${idx}`}
                                    className="hover:bg-slate-800/40 transition-colors"
                                  >
                                    <td className="text-left px-4 py-2.5 border-r border-slate-800 text-slate-400">
                                      {emp.idHr || '-'}
                                    </td>
                                    <td
                                      className="text-left px-4 py-2.5 border-r border-slate-800 font-semibold text-white whitespace-nowrap truncate max-w-[260px]"
                                      title={emp.name}
                                    >
                                      {emp.name}
                                    </td>
                                    <td className="px-4 py-2.5 border-r border-slate-800/40 text-emerald-400 font-medium">
                                      {remCAporte > 0 ? formatMoney(remCAporte) : '-'}
                                    </td>
                                    <td className="px-4 py-2.5 border-r border-slate-800/40 text-emerald-400 font-medium">
                                      {remSAporteRestado > 0 ? formatMoney(remSAporteRestado) : '-'}
                                    </td>
                                    <td className="px-4 py-2.5 border-r border-slate-700 text-emerald-400 font-medium">
                                      {salarioFam > 0 ? formatMoney(salarioFam) : '-'}
                                    </td>
                                    <td className="px-4 py-2.5 border-r border-slate-700 text-rose-400 font-medium">
                                      {descuentos > 0 ? formatMoney(descuentos) : '-'}
                                    </td>
                                    <td className="px-4 py-2.5 font-semibold text-slate-100 bg-slate-800/25">
                                      ${formatMoney(liquido)}
                                    </td>
                                  </tr>
                                );
                              })}
                            </tbody>
                            <tfoot className="sticky bottom-0 border-t-2 border-slate-600 bg-[#0b101b]">
                              <tr className="font-bold text-right">
                                <td className="text-left px-4 py-3 border-r border-slate-700 text-slate-400 font-bold">
                                  -
                                </td>
                                <td className="text-left px-4 py-3 border-r border-slate-700 font-bold text-white">
                                  TOTALES ({filteredAndSortedEmployees.length})
                                </td>
                                <td className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/25">
                                  ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + (e.remCAporte || 0), 0))}
                                </td>
                                <td className="px-4 py-3 border-r border-slate-800 font-bold text-emerald-400 bg-emerald-950/25">
                                  ${formatMoney(
                                    filteredAndSortedEmployees.reduce(
                                      (s, e) => s + Math.max(0, (e.remSAporte || 0) - (e.salarioFamiliar || 0)),
                                      0
                                    )
                                  )}
                                </td>
                                <td className="px-4 py-3 border-r border-slate-700 font-bold text-emerald-400 bg-emerald-950/25">
                                  ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + (e.salarioFamiliar || 0), 0))}
                                </td>
                                <td className="px-4 py-3 border-r border-slate-700 font-bold text-rose-400 bg-rose-950/25">
                                  ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + (e.totalDescuentos || 0), 0))}
                                </td>
                                <td className="px-4 py-3 font-bold text-white bg-slate-800/70">
                                  ${formatMoney(filteredAndSortedEmployees.reduce((s, e) => s + e.liquido, 0))}
                                </td>
                              </tr>
                            </tfoot>
                          </table>
                        </div>
                      </div>
                    </div>
                  </div>
                )}

                {/* TAB 2: Audit Comparison Report view */}
                {activeTab === 'validation' && (
                  <div className="space-y-6">
                    <div className="rounded-xl border border-slate-800 bg-[#111726] p-5">
                      <h3 className="text-sm font-bold text-white flex items-center gap-2">
                        <Calculator className="h-4 w-4 text-indigo-400" />
                        Cruce de Conciliación: Suma Recibos vs{' '}
                        {result.controlSource === 'op'
                          ? 'Orden de Pago'
                          : result.controlSource === 'both'
                            ? 'TOTREP + Orden de Pago'
                            : 'TOTREP'}
                      </h3>
                      <p className="text-xs text-slate-400 mt-1 leading-normal">
                        {result.hasConceptBreakdown
                          ? 'Se comparan los totales consolidados de los recibos contra los totales declarados en el documento de control. Se ignoran redondeos menores a $0,02.'
                          : 'La Orden de Pago cargada informa totales globales (sin desglose individual por código DV/RT). Se validan los totales generales disponibles y se listan los conceptos calculados de los recibos a modo informativo.'}
                      </p>
                    </div>

                    <div className="border border-slate-800 rounded-xl overflow-hidden bg-[#0e1320]">
                      <div className="overflow-x-auto">
                        <table className="w-full border-collapse font-mono text-xs tabular-nums text-right">
                          <thead>
                            <tr className="bg-[#141b2e] border-b-2 border-slate-700 text-slate-100">
                              <th className="text-left px-5 py-3 font-bold">Código</th>
                              <th className="text-left px-5 py-3 font-bold">Concepto</th>
                              <th className="text-left px-5 py-3 font-bold">Tipo</th>
                              <th className="px-5 py-3 font-bold">Suma Recibos</th>
                              <th className="px-5 py-3 font-bold">
                                {result.controlSource === 'op'
                                  ? 'OP Reportado'
                                  : result.controlSource === 'both'
                                    ? 'TOTREP / OP'
                                    : 'TOTREP Reportado'}
                              </th>
                              <th className="px-5 py-3 font-bold">Diferencia</th>
                              <th className="text-center px-5 py-3 font-bold">Estado</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-800/60">
                            {result.comparisons.map((comp) => {
                              const hasRep = comp.hasReportedValue !== false;
                              const hasDiff = hasRep && comp.difference > 0.02;
                              const isHaber = comp.type === 'DV';
                              return (
                                <tr
                                  key={`${comp.type}-${comp.code}`}
                                  className={`hover:bg-slate-800/40 ${hasDiff ? 'bg-rose-950/15' : ''}`}
                                >
                                  <td className="text-left px-5 py-3 font-semibold text-slate-400">
                                    {comp.code}
                                  </td>
                                  <td
                                    className="text-left px-5 py-3 font-semibold text-white truncate max-w-[260px]"
                                    title={comp.name}
                                  >
                                    {comp.name}
                                  </td>
                                  <td className="text-left px-5 py-3">
                                    <span
                                      className={`font-bold ${
                                        isHaber ? 'text-emerald-400' : 'text-rose-400'
                                      }`}
                                    >
                                      {isHaber ? 'Haber (DV)' : 'Deber (RT)'}
                                    </span>
                                  </td>
                                  <td
                                    className={`px-5 py-3 font-semibold ${
                                      isHaber ? 'text-emerald-400' : 'text-rose-400'
                                    }`}
                                  >
                                    ${formatMoney(comp.calculated)}
                                  </td>
                                  <td className="px-5 py-3 font-semibold text-slate-200">
                                    {hasRep ? (
                                      `$${formatMoney(comp.reported)}`
                                    ) : (
                                      <span className="text-slate-500 font-sans font-normal">Sin desglose</span>
                                    )}
                                  </td>
                                  <td
                                    className={`px-5 py-3 font-bold ${
                                      hasDiff ? 'text-rose-400' : 'text-slate-500'
                                    }`}
                                  >
                                    {hasRep && comp.difference > 0 ? `$${formatMoney(comp.difference)}` : '-'}
                                  </td>
                                  <td className="text-center px-5 py-3 font-bold">
                                    {!hasRep ? (
                                      <span className="text-slate-400 font-sans font-medium">
                                        Informativo
                                      </span>
                                    ) : hasDiff ? (
                                      <span className="inline-flex items-center gap-1 text-rose-400">
                                        <AlertTriangle className="h-3.5 w-3.5" />
                                        Diferencia
                                      </span>
                                    ) : (
                                      <span className="inline-flex items-center gap-1 text-emerald-400">
                                        <CheckCircle2 className="h-3.5 w-3.5" />
                                        OK
                                      </span>
                                    )}
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                          <tfoot className="border-t-2 border-slate-600 bg-[#0b101b]">
                            {result.reportedHaberes > 0 && (
                              <tr className="font-bold border-b border-slate-800">
                                <td className="text-left px-5 py-3 font-bold text-emerald-400">HAB</td>
                                <td className="text-left px-5 py-3 font-bold text-white">
                                  TOTAL HABERES
                                </td>
                                <td className="text-left px-5 py-3 font-bold text-emerald-400">
                                  Haberes (DV)
                                </td>
                                <td className="px-5 py-3 font-bold text-emerald-400">
                                  ${formatMoney(result.calculatedHaberes)}
                                </td>
                                <td className="px-5 py-3 font-bold text-slate-200">
                                  ${formatMoney(result.reportedHaberes)}
                                </td>
                                <td className="px-5 py-3 font-bold">
                                  {Math.abs(result.calculatedHaberes - result.reportedHaberes) > 0.02 ? (
                                    <span className="text-rose-400">
                                      ${formatMoney(Math.abs(result.calculatedHaberes - result.reportedHaberes))}
                                    </span>
                                  ) : (
                                    <span className="text-slate-500">-</span>
                                  )}
                                </td>
                                <td className="text-center px-5 py-3 font-bold">
                                  {Math.abs(result.calculatedHaberes - result.reportedHaberes) > 0.02 ? (
                                    <span className="inline-flex items-center gap-1 text-rose-400">
                                      <AlertTriangle className="h-3.5 w-3.5" />
                                      Diferencia
                                    </span>
                                  ) : (
                                    <span className="inline-flex items-center gap-1 text-emerald-400">
                                      <CheckCircle2 className="h-3.5 w-3.5" />
                                      OK
                                    </span>
                                  )}
                                </td>
                              </tr>
                            )}

                            {result.reportedDescuentos > 0 && (
                              <tr className="font-bold border-b border-slate-800">
                                <td className="text-left px-5 py-3 font-bold text-rose-400">DEB</td>
                                <td className="text-left px-5 py-3 font-bold text-white">
                                  TOTAL DEBERES / DESCUENTOS
                                </td>
                                <td className="text-left px-5 py-3 font-bold text-rose-400">
                                  Deberes (RT)
                                </td>
                                <td className="px-5 py-3 font-bold text-rose-400">
                                  ${formatMoney(result.calculatedDescuentos)}
                                </td>
                                <td className="px-5 py-3 font-bold text-slate-200">
                                  ${formatMoney(result.reportedDescuentos)}
                                </td>
                                <td className="px-5 py-3 font-bold">
                                  {Math.abs(result.calculatedDescuentos - result.reportedDescuentos) > 0.02 ? (
                                    <span className="text-rose-400">
                                      ${formatMoney(Math.abs(result.calculatedDescuentos - result.reportedDescuentos))}
                                    </span>
                                  ) : (
                                    <span className="text-slate-500">-</span>
                                  )}
                                </td>
                                <td className="text-center px-5 py-3 font-bold">
                                  {Math.abs(result.calculatedDescuentos - result.reportedDescuentos) > 0.02 ? (
                                    <span className="inline-flex items-center gap-1 text-rose-400">
                                      <AlertTriangle className="h-3.5 w-3.5" />
                                      Diferencia
                                    </span>
                                  ) : (
                                    <span className="inline-flex items-center gap-1 text-emerald-400">
                                      <CheckCircle2 className="h-3.5 w-3.5" />
                                      OK
                                    </span>
                                  )}
                                </td>
                              </tr>
                            )}

                            <tr
                              className={`font-bold ${
                                Math.abs(result.calculatedLiquido - result.reportedLiquido) > 0.02
                                  ? 'bg-rose-950/20'
                                  : ''
                              }`}
                            >
                              <td className="text-left px-5 py-4 font-bold text-slate-200">NETO</td>
                              <td className="text-left px-5 py-4 font-bold text-white">
                                LÍQUIDO NETO A PAGAR
                              </td>
                              <td className="text-left px-5 py-4 font-bold text-slate-300">
                                Liquidación
                              </td>
                              <td className="px-5 py-4 font-bold text-white text-sm">
                                ${formatMoney(result.calculatedLiquido)}
                              </td>
                              <td className="px-5 py-4 font-bold text-white text-sm">
                                ${formatMoney(result.reportedLiquido)}
                              </td>
                              <td className="px-5 py-4 font-bold text-sm">
                                {Math.abs(result.calculatedLiquido - result.reportedLiquido) > 0.02 ? (
                                  <span className="text-rose-400">
                                    ${formatMoney(Math.abs(result.calculatedLiquido - result.reportedLiquido))}
                                  </span>
                                ) : (
                                  <span className="text-slate-500">-</span>
                                )}
                              </td>
                              <td className="text-center px-5 py-4 font-bold">
                                {Math.abs(result.calculatedLiquido - result.reportedLiquido) > 0.02 ? (
                                  <span className="inline-flex items-center gap-1 text-rose-400">
                                    <AlertTriangle className="h-3.5 w-3.5" />
                                    Diferencia
                                  </span>
                                ) : (
                                  <span className="inline-flex items-center gap-1 text-emerald-400">
                                    <CheckCircle2 className="h-3.5 w-3.5" />
                                    OK
                                  </span>
                                )}
                              </td>
                            </tr>
                          </tfoot>
                        </table>
                      </div>
                    </div>
                  </div>
                )}

                {/* TAB 3: Diagnostic log viewer */}
                {activeTab === 'logs' && (
                  <div className="rounded-xl border border-slate-800 bg-[#0e1320] overflow-hidden">
                    <div className="bg-[#141b2e] border-b border-slate-800 px-4 py-3 flex items-center justify-between">
                      <span className="text-xs font-bold text-slate-200 flex items-center gap-2">
                        <Terminal className="h-4 w-4 text-indigo-400" />
                        Registro de Procesamiento
                      </span>
                      <span className="text-xs font-mono text-slate-400 tabular-nums">
                        {logs.length} eventos
                      </span>
                    </div>

                    <div className="p-4 font-mono text-xs leading-relaxed space-y-2 max-h-[420px] overflow-y-auto bg-[#090d16]">
                      {logs.map((log) => {
                        let col = 'text-slate-400';
                        if (log.type === 'success') col = 'text-emerald-400';
                        if (log.type === 'warning') col = 'text-amber-400';
                        if (log.type === 'error') col = 'text-rose-400';

                        return (
                          <div key={log.id} className="flex items-start gap-3">
                            <span className="text-[11px] text-slate-500 shrink-0 select-none tabular-nums">
                              [{log.timestamp}]
                            </span>
                            <span className={col}>{log.message}</span>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                )}
              </div>
            )}
          </>
        )}
      </main>

      {/* Quiet Footer */}
      <footer className="border-t border-slate-800 bg-[#080b12] px-6 py-4 text-center">
        <p className="text-xs text-slate-500">
          Liquidación de Haberes · Procesamiento local de recibos PDF
        </p>
      </footer>
    </div>
  );
}
