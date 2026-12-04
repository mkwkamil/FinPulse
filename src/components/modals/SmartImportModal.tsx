import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BookmarkCheck,
  CheckCircle2,
  Cpu,
  Download,
  FileSpreadsheet,
  KeyRound,
  Plus,
  ShieldCheck,
  Sparkles,
  Upload,
  X,
} from 'lucide-react';
import { downloadXlsxBuffer } from '@/engine/excelExporter';
import { buildHeuristicMapping } from '@/import/heuristicMapper';
import {
  findMatchingSavedMapping,
  type SavedMappingTemplate,
  saveMappingTemplate,
} from '@/import/mappingStorage';
import { buildWorkbookBytesFromImportMapping } from '@/import/convertMappedWorkbook';
import {
  loadRawWorkbookOrCsv,
  type LocalWorkbookAnalysis,
  profileWorkbookLocally,
} from '@/import/workbookProfiler';
import { cn } from '@/lib/utils';
import {
  AiClientError,
  fetchAiQuota,
  getStoredByokKey,
  requestAiImportMapping,
  setStoredByokKey,
} from '@/services/aiClient';
import { useFinPulseStore } from '@/store/useFinPulseStore';
import type { AiQuotaStatus, ImportMapping, ImportTargetKind } from '@/types/ai';
import { formatMoneyCompact } from '@/utils/formatters';

const TARGET_KIND_LABELS: Record<ImportTargetKind, string> = {
  REVENUE: 'Przychód',
  COST_LINE: 'Koszt',
  SUBTOTAL_IGNORE: 'Suma pośrednia (pomiń)',
  GRANT_OTHER_OP: 'Poz. przych. op. / Dotacja',
  CAPEX: 'CapEx (nakład)',
  BS_ASSET: 'Bilans — Aktywo (info)',
  BS_LIAB: 'Bilans — Pasywo (info)',
  CF_ITEM: 'Cash Flow (info)',
  IGNORE: 'Pomiń',
};

export function SmartImportModal() {
  const open = useFinPulseStore((s) => s.smartImportModalOpen);
  const setOpen = useFinPulseStore((s) => s.setSmartImportModalOpen);
  const pendingFile = useFinPulseStore((s) => s.pendingImportFile);
  const setPendingFile = useFinPulseStore((s) => s.setPendingImportFile);
  const ingestWorkbookBuffer = useFinPulseStore((s) => s.ingestWorkbookBuffer);
  const setAuditModalOpen = useFinPulseStore((s) => s.setAuditModalOpen);
  const showToast = useFinPulseStore((s) => s.showToast);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [analysis, setAnalysis] = useState<LocalWorkbookAnalysis | null>(null);
  const [mapping, setMapping] = useState<ImportMapping | null>(null);
  const [matchedSaved, setMatchedSaved] = useState<SavedMappingTemplate | null>(null);
  const [saveTemplateFlag, setSaveTemplateFlag] = useState(true);
  const [sheetFilter, setSheetFilter] = useState<string>('ALL');
  const [newDeptInput, setNewDeptInput] = useState('');

  const [quota, setQuota] = useState<AiQuotaStatus | null>(null);
  const [byokOpen, setByokOpen] = useState(false);
  const [byokKey, setByokKey] = useState(() => getStoredByokKey());

  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isConverting, setIsConverting] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const analyzeBuffer = useCallback(async (buffer: ArrayBuffer, fileName: string) => {
    setErrorMsg(null);
    setIsAnalyzing(true);
    try {
      const wb = await loadRawWorkbookOrCsv(buffer, fileName);
      const local = profileWorkbookLocally(wb, fileName);
      if (local.sheets.length === 0) {
        throw new Error('W pliku nie znaleziono żadnych zakładek z danymi.');
      }
      setAnalysis(local);
      setSheetFilter('ALL');
      const saved = findMatchingSavedMapping(local);
      setMatchedSaved(saved);
      // Domyślnie startuj z dopasowaniem lokalnym lub zapisanym (zero kosztu na wejściu!)
      setMapping(saved ? saved.mapping : buildHeuristicMapping(local));
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
      setAnalysis(null);
      setMapping(null);
    } finally {
      setIsAnalyzing(false);
    }
  }, []);

  useEffect(() => {
    if (!open) return;
    setErrorMsg(null);
    void fetchAiQuota().then((q) => {
      if (q) setQuota(q);
    });
    if (pendingFile) {
      void analyzeBuffer(pendingFile.buffer, pendingFile.fileName);
    } else {
      setAnalysis(null);
      setMapping(null);
      setMatchedSaved(null);
    }
  }, [open, pendingFile, analyzeBuffer]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isConverting) setOpen(false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, isConverting, setOpen]);

  const reconciliation = useMemo(() => {
    if (!analysis || !mapping) {
      return { revenueSum: 0, costSum: 0, skippedSubtotals: 0, rowCount: 0 };
    }
    const sheetMap = new Map(analysis.sheets.map((s) => [s.sheetName, s]));
    const mult = mapping.unitMultiplier === 1000 ? 1000 : 1;
    let revenueSum = 0;
    let costSum = 0;
    let skippedSubtotals = 0;

    for (const rm of mapping.rows) {
      if (rm.targetKind === 'SUBTOTAL_IGNORE') {
        skippedSubtotals++;
        continue;
      }
      if (rm.targetKind !== 'REVENUE' && rm.targetKind !== 'COST_LINE') continue;
      const sh = sheetMap.get(rm.sheetName);
      const src = sh?.rows.find((x) => x.rowNumber === rm.rowNumber);
      if (!sh || !src) continue;
      const sum = sh.periodColumns.reduce((acc, pc) => acc + (src.valuesByCol[pc.colIndex] ?? 0), 0);
      if (rm.targetKind === 'REVENUE') {
        revenueSum += Math.abs(sum * mult);
      } else {
        const val =
          mapping.expenseSignMode === 'ABS'
            ? Math.abs(sum * mult)
            : mapping.expenseSignMode === 'NEGATE'
              ? -sum * mult
              : sum * mult;
        costSum += val;
      }
    }
    return {
      revenueSum,
      costSum,
      skippedSubtotals,
      rowCount: mapping.rows.length,
    };
  }, [analysis, mapping]);

  if (!open) return null;

  const handlePickLocalFile = async (file: File | undefined) => {
    if (!file) return;
    const buf = await file.arrayBuffer();
    setPendingFile({ buffer: buf, fileName: file.name });
  };

  const handleRunAiMapping = async () => {
    if (!analysis || isAnalyzing) return;
    setIsAnalyzing(true);
    setErrorMsg(null);
    try {
      const res = await requestAiImportMapping(analysis.profile, byokKey);
      if (res.quota) setQuota(res.quota);
      setMapping(res.result);
      showToast({
        variant: 'success',
        title: `AI zmapowało plik (${res.model})`,
        details: res.result.summary || 'Sprawdź podgląd poniżej i zatwierdź konwersję.',
      });
    } catch (err) {
      if (err instanceof AiClientError) {
        setErrorMsg(err.message);
        if (err.quota) setQuota(err.quota);
      } else {
        setErrorMsg(err instanceof Error ? err.message : String(err));
      }
    } finally {
      setIsAnalyzing(false);
    }
  };

  const handleConvert = async (downloadFile: boolean) => {
    if (!analysis || !mapping) return;
    setIsConverting(true);
    setErrorMsg(null);
    try {
      if (saveTemplateFlag) {
        saveMappingTemplate(analysis, mapping);
      }
      const { bytes, formulaCount } = await buildWorkbookBytesFromImportMapping(analysis, mapping);
      const outName = analysis.fileName.replace(/\.(xlsx|xlsm|csv)$/i, '') + '_FinPulse.xlsx';
      const { valid } = await ingestWorkbookBuffer(bytes, outName, 'manual');
      if (!valid) {
        throw new Error('Skonwertowany plik nie przeszedł Kontraktu v1.0.');
      }
      setAuditModalOpen(false);
      if (downloadFile) {
        downloadXlsxBuffer(bytes, outName);
      }
      showToast({
        variant: 'success',
        title: `Zaimportowano: ${mapping.companyName}`,
        details: `Przeliczono ${formulaCount} formuł. ${downloadFile ? `Zapisano gotowy szablon ${outName}.` : 'Kolejne otwarcia tego pliku nie będą już zużywać AI.'}`,
      });
      setOpen(false);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
    } finally {
      setIsConverting(false);
    }
  };

  const updateRow = (
    sheetName: string,
    rowNumber: number,
    patch: Partial<ImportMapping['rows'][number]>,
  ) => {
    setMapping((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        rows: prev.rows.map((r) =>
          r.sheetName === sheetName && r.rowNumber === rowNumber ? { ...r, ...patch } : r,
        ),
      };
    });
  };

  const handleAddDept = () => {
    const trimmed = newDeptInput.trim();
    if (!trimmed || !mapping) return;
    const code = trimmed
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .replace(/[^A-Z0-9]+/g, '_')
      .slice(0, 12);
    if (!code || mapping.departments.some((d) => d.code === code)) return;
    setMapping({
      ...mapping,
      departments: [
        ...mapping.departments,
        { code, name: trimmed, headcount: 1, rentWeight: 10 },
      ],
    });
    setNewDeptInput('');
  };

  const visibleRows = mapping
    ? mapping.rows.filter((r) => sheetFilter === 'ALL' || r.sheetName === sheetFilter)
    : [];

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-sm"
      role="dialog"
      aria-modal="true"
      aria-label="Smart Import — dopasowanie dowolnego Excela lub CSV"
    >
      <div className="glass-card flex max-h-[92vh] w-full max-w-6xl flex-col overflow-hidden border-white/20 bg-[#0b1226]/95">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-white/10 px-6 py-4">
          <div className="flex items-center gap-3">
            <div className="flex h-9 w-9 items-center justify-center rounded-xl border border-violet-400/50 bg-violet-500/20 text-violet-200">
              <Sparkles className="h-4 w-4" />
            </div>
            <div>
              <h2 className="font-display text-lg font-bold text-white">
                Smart Import — dopasowanie dowolnego Excela / CSV
              </h2>
              <p className="text-xs text-[var(--ink-muted)]">
                Wszystkie kwoty zostają w przeglądarce. AI (lub tryb lokalny) mapuje wyłącznie strukturę, a FinPulse buduje spójny model Kontraktu v1.0.
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {quota ? (
              <span className="rounded-full border border-violet-400/40 bg-violet-500/15 px-3 py-1 text-xs font-semibold text-violet-200">
                AI Importy: {quota.importsRemaining}/{quota.importsLimit} ({quota.month})
              </span>
            ) : null}
            <button
              type="button"
              onClick={() => !isConverting && setOpen(false)}
              aria-label="Zamknij Smart Import"
              className="flex h-8 w-8 cursor-pointer items-center justify-center rounded-full border border-white/15 bg-white/5 text-white transition hover:bg-white/15"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        {/* Body */}
        <div className="flex-1 space-y-4 overflow-y-auto p-6">
          {/* Pasek pliku + przyciski analizy */}
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-white/10 bg-white/[0.03] p-4">
            <div className="flex items-center gap-3">
              <FileSpreadsheet className="h-5 w-5 text-sky-300" />
              <div>
                <p className="text-xs font-semibold text-white">
                  {analysis ? analysis.fileName : 'Nie wybrano pliku'}
                </p>
                <p className="text-[11px] text-[var(--ink-muted)]">
                  {analysis
                    ? `${analysis.sheets.length} zakładek · wykryto ${mapping?.periodHeaders.length ?? 0} okresów · tryb: ${mapping?.detectedBy ?? '—'}`
                    : 'Wybierz własny plik .xlsx, .xlsm lub .csv'}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-white/15 bg-white/5 px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-white/15"
              >
                <Upload className="h-3.5 w-3.5" />
                {analysis ? 'Zmień plik' : 'Wybierz plik (.xlsx / .csv)'}
              </button>

              {analysis ? (
                <>
                  <button
                    type="button"
                    disabled={isAnalyzing}
                    onClick={() => setMapping(buildHeuristicMapping(analysis))}
                    className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-sky-400/40 bg-sky-500/15 px-3 py-1.5 text-xs font-semibold text-sky-100 transition hover:bg-sky-500/25 disabled:opacity-50"
                  >
                    <Cpu className="h-3.5 w-3.5" />
                    Dopasuj lokalnie (0 AI)
                  </button>
                  <button
                    type="button"
                    disabled={isAnalyzing}
                    onClick={() => void handleRunAiMapping()}
                    className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg bg-gradient-to-r from-sky-500 to-violet-500 px-3.5 py-1.5 text-xs font-semibold text-white transition hover:brightness-110 disabled:opacity-50"
                  >
                    <Sparkles className="h-3.5 w-3.5" />
                    {isAnalyzing ? 'Analizuję…' : 'Analizuj przez Gemini Pro (AI)'}
                  </button>
                </>
              ) : null}
            </div>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xlsm,.csv"
              className="hidden"
              onChange={(e) => {
                void handlePickLocalFile(e.target.files?.[0]);
                e.target.value = '';
              }}
            />
          </div>

          {/* Baner prywatności + BYOK */}
          <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-emerald-400/25 bg-emerald-500/5 px-4 py-2.5 text-[11px] text-emerald-200/90">
            <span className="inline-flex items-center gap-1.5">
              <ShieldCheck className="h-4 w-4 shrink-0 text-emerald-300" />
              Tryb lokalny nie wysyła nic z komputera. Tryb AI wysyła wyłącznie nazwy wierszy/kolumn (bez żadnych kwot).
            </span>
            <button
              type="button"
              onClick={() => setByokOpen((v) => !v)}
              className="inline-flex cursor-pointer items-center gap-1 text-violet-200 underline-offset-2 hover:underline"
            >
              <KeyRound className="h-3 w-3" />
              {byokKey ? 'Aktywny własny klucz API' : 'Własny klucz API (BYOK)'}
            </button>
          </div>

          {byokOpen ? (
            <div className="rounded-xl border border-white/10 bg-white/[0.03] p-3">
              <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                Twój własny klucz Google AI Studio (omija limit serwera 5/mies., trzymany tylko w tej sesji)
              </label>
              <input
                type="password"
                value={byokKey}
                onChange={(e) => {
                  setByokKey(e.target.value);
                  setStoredByokKey(e.target.value);
                }}
                placeholder="AIza..."
                className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-violet-400"
              />
            </div>
          ) : null}

          {matchedSaved ? (
            <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-sky-400/45 bg-sky-500/15 px-4 py-2.5 text-xs text-sky-100">
              <span className="inline-flex items-center gap-2">
                <BookmarkCheck className="h-4 w-4 text-sky-300" />
                Znaleziono zapisane mapowanie dla tego układu: <b>{matchedSaved.name}</b>
              </span>
              <button
                type="button"
                onClick={() => setMapping(matchedSaved.mapping)}
                className="cursor-pointer rounded-lg border border-sky-300/60 bg-sky-500/30 px-3 py-1 font-semibold text-white hover:bg-sky-500/45"
              >
                Zastosuj zapisane (0 AI)
              </button>
            </div>
          ) : null}

          {errorMsg ? (
            <div className="flex items-start gap-2 rounded-xl border border-rose-400/45 bg-rose-500/10 p-3 text-xs text-rose-200">
              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{errorMsg}</span>
            </div>
          ) : null}

          {mapping ? (
            <>
              {/* Parametry globalne + działy */}
              <div className="grid gap-3 rounded-xl border border-white/10 bg-white/[0.02] p-4 sm:grid-cols-2 lg:grid-cols-5">
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-muted)]">Spółka</label>
                  <input
                    type="text"
                    value={mapping.companyName}
                    onChange={(e) => setMapping({ ...mapping, companyName: e.target.value })}
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-muted)]">Waluta</label>
                  <input
                    type="text"
                    value={mapping.currency}
                    onChange={(e) => setMapping({ ...mapping, currency: e.target.value })}
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-muted)]">Jednostka w pliku</label>
                  <select
                    value={String(mapping.unitMultiplier)}
                    onChange={(e) =>
                      setMapping({
                        ...mapping,
                        unitMultiplier: Number(e.target.value) === 1000 ? 1000 : 1,
                      })
                    }
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white"
                  >
                    <option value="1">Pełne jednostki (PLN)</option>
                    <option value="1000">W tysiącach (× 1 000)</option>
                  </select>
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-muted)]">Znak kosztów w pliku</label>
                  <select
                    value={mapping.expenseSignMode}
                    onChange={(e) =>
                      setMapping({
                        ...mapping,
                        expenseSignMode: e.target.value as ImportMapping['expenseSignMode'],
                      })
                    }
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white"
                  >
                    <option value="AS_IS">Koszty dodatnie (+)</option>
                    <option value="ABS">Odwróć ujemne (ABS)</option>
                    <option value="NEGATE">Odwróć wszystkie (−x)</option>
                  </select>
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-muted)]">Dodaj dział docelowy</label>
                  <div className="flex gap-1">
                    <input
                      type="text"
                      value={newDeptInput}
                      onChange={(e) => setNewDeptInput(e.target.value)}
                      placeholder="np. IT"
                      className="min-w-0 flex-1 rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white"
                    />
                    <button
                      type="button"
                      onClick={handleAddDept}
                      className="cursor-pointer rounded-lg border border-sky-400/50 bg-sky-500/20 px-2 text-white hover:bg-sky-500/35"
                    >
                      <Plus className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>
              </div>

              {/* Pasek uzgodnienia sum */}
              <div className="grid gap-3 rounded-xl border border-sky-400/30 bg-sky-500/10 p-3 text-xs sm:grid-cols-4">
                <div>
                  <p className="text-[11px] text-sky-200/80">Zmapowane przychody</p>
                  <p className="font-mono-num text-sm font-bold text-emerald-300">
                    {formatMoneyCompact(reconciliation.revenueSum, mapping.currency)}
                  </p>
                </div>
                <div>
                  <p className="text-[11px] text-sky-200/80">Zmapowane koszty</p>
                  <p className="font-mono-num text-sm font-bold text-amber-200">
                    {formatMoneyCompact(reconciliation.costSum, mapping.currency)}
                  </p>
                </div>
                <div>
                  <p className="text-[11px] text-sky-200/80">Szac. wynik operacyjny</p>
                  <p className="font-mono-num text-sm font-bold text-white">
                    {formatMoneyCompact(
                      reconciliation.revenueSum - reconciliation.costSum,
                      mapping.currency,
                    )}
                  </p>
                </div>
                <div>
                  <p className="text-[11px] text-sky-200/80">Pominięte sumy pośrednie</p>
                  <p className="font-mono-num text-sm font-bold text-sky-200">
                    {reconciliation.skippedSubtotals} wierszy (ochrona przed 2× liczeniem)
                  </p>
                </div>
              </div>

              {/* Filtr zakładek + Tabela mapowania */}
              <div className="space-y-2">
                {analysis && analysis.sheets.length > 1 ? (
                  <div className="flex flex-wrap gap-1.5">
                    <button
                      type="button"
                      onClick={() => setSheetFilter('ALL')}
                      className={cn(
                        'cursor-pointer rounded-full px-3 py-1 text-[11px] font-medium',
                        sheetFilter === 'ALL'
                          ? 'bg-sky-500/40 text-white'
                          : 'bg-white/5 text-[var(--ink-secondary)]',
                      )}
                    >
                      Wszystkie zakładki ({mapping.rows.length})
                    </button>
                    {analysis.sheets.map((s) => (
                      <button
                        key={s.sheetName}
                        type="button"
                        onClick={() => setSheetFilter(s.sheetName)}
                        className={cn(
                          'cursor-pointer rounded-full px-3 py-1 text-[11px] font-medium',
                          sheetFilter === s.sheetName
                            ? 'bg-sky-500/40 text-white'
                            : 'bg-white/5 text-[var(--ink-secondary)]',
                        )}
                      >
                        {s.sheetName}
                      </button>
                    ))}
                  </div>
                ) : null}

                <div className="max-h-72 overflow-auto rounded-xl border border-white/10">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead className="sticky top-0 bg-[#0f172a] text-[11px] uppercase tracking-wider text-[var(--ink-muted)]">
                      <tr>
                        <th className="px-3 py-2">Arkusz / Nr</th>
                        <th className="px-3 py-2">Pozycja z pliku</th>
                        <th className="px-3 py-2">Rola w FinPulse</th>
                        <th className="px-3 py-2">Kategoria</th>
                        <th className="px-3 py-2">Typ</th>
                        <th className="px-3 py-2">Dział</th>
                        <th className="px-3 py-2 text-right">Pewność</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-white/5">
                      {visibleRows.map((row) => (
                        <tr
                          key={`${row.sheetName}::${row.rowNumber}`}
                          className={cn(
                            'hover:bg-white/[0.03]',
                            row.targetKind === 'SUBTOTAL_IGNORE' && 'opacity-60',
                          )}
                        >
                          <td className="whitespace-nowrap px-3 py-1.5 font-mono text-[11px] text-[var(--ink-muted)]">
                            {row.sheetName}#{row.rowNumber}
                          </td>
                          <td className="px-3 py-1.5 text-white">
                            <div className="font-medium">{row.label}</div>
                            {row.note ? (
                              <div className="text-[10px] text-amber-300/90">{row.note}</div>
                            ) : null}
                          </td>
                          <td className="px-2 py-1.5">
                            <select
                              value={row.targetKind}
                              onChange={(e) =>
                                updateRow(row.sheetName, row.rowNumber, {
                                  targetKind: e.target.value as ImportTargetKind,
                                })
                              }
                              className="rounded border border-white/15 bg-[#070b18] px-2 py-1 text-[11px] text-white"
                            >
                              {Object.entries(TARGET_KIND_LABELS).map(([k, lbl]) => (
                                <option key={k} value={k}>
                                  {lbl}
                                </option>
                              ))}
                            </select>
                          </td>
                          <td className="px-2 py-1.5">
                            <select
                              disabled={row.targetKind !== 'COST_LINE'}
                              value={row.catCode}
                              onChange={(e) =>
                                updateRow(row.sheetName, row.rowNumber, {
                                  catCode: e.target.value,
                                })
                              }
                              className="rounded border border-white/15 bg-[#070b18] px-2 py-1 text-[11px] text-white disabled:opacity-40"
                            >
                              {mapping.categories.map((c) => (
                                <option key={c.code} value={c.code}>
                                  {c.shortName}
                                </option>
                              ))}
                            </select>
                          </td>
                          <td className="px-2 py-1.5">
                            <select
                              disabled={row.targetKind !== 'COST_LINE'}
                              value={row.behavior}
                              onChange={(e) =>
                                updateRow(row.sheetName, row.rowNumber, {
                                  behavior: e.target.value === 'VARIABLE' ? 'VARIABLE' : 'FIXED',
                                })
                              }
                              className="rounded border border-white/15 bg-[#070b18] px-2 py-1 text-[11px] text-white disabled:opacity-40"
                            >
                              <option value="FIXED">Stały</option>
                              <option value="VARIABLE">Zmienny</option>
                            </select>
                          </td>
                          <td className="px-2 py-1.5">
                            <select
                              disabled={row.targetKind !== 'COST_LINE'}
                              value={row.deptCode}
                              onChange={(e) =>
                                updateRow(row.sheetName, row.rowNumber, {
                                  deptCode: e.target.value,
                                })
                              }
                              className="rounded border border-white/15 bg-[#070b18] px-2 py-1 text-[11px] text-white disabled:opacity-40"
                            >
                              {mapping.departments.map((d) => (
                                <option key={d.code} value={d.code}>
                                  {d.name}
                                </option>
                              ))}
                            </select>
                          </td>
                          <td className="px-3 py-1.5 text-right">
                            <span
                              className={cn(
                                'rounded-full px-2 py-0.5 text-[10px] font-semibold',
                                row.confidence >= 0.85
                                  ? 'bg-emerald-500/20 text-emerald-300'
                                  : row.confidence >= 0.65
                                    ? 'bg-amber-500/20 text-amber-200'
                                    : 'bg-rose-500/20 text-rose-200',
                              )}
                            >
                              {Math.round(row.confidence * 100)}%
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          ) : null}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-white/10 bg-[#070b18]/60 px-6 py-3.5">
          <label className="flex cursor-pointer items-center gap-2 text-xs text-[var(--ink-secondary)]">
            <input
              type="checkbox"
              checked={saveTemplateFlag}
              onChange={(e) => setSaveTemplateFlag(e.target.checked)}
              className="rounded border-white/20"
            />
            Zapamiętaj ten układ mapowania na przyszłość (oszczędza limit AI)
          </label>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={!analysis || !mapping || isConverting}
              onClick={() => void handleConvert(false)}
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-sky-400/55 bg-sky-500/25 px-4 py-2 text-xs font-semibold text-white transition hover:bg-sky-500/35 disabled:opacity-45"
            >
              <CheckCircle2 className="h-3.5 w-3.5" />
              {isConverting ? 'Konwertuję…' : 'Konwertuj i załaduj'}
            </button>
            <button
              type="button"
              disabled={!analysis || !mapping || isConverting}
              onClick={() => void handleConvert(true)}
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg bg-gradient-to-r from-emerald-500 to-sky-500 px-4 py-2 text-xs font-semibold text-white transition hover:brightness-110 disabled:opacity-45"
            >
              <Download className="h-3.5 w-3.5" />
              Konwertuj i pobierz .xlsx
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
