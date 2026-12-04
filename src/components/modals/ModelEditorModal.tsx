import { useEffect, useMemo, useState } from 'react';
import {
  AlertCircle,
  Bot,
  Building2,
  Check,
  Coins,
  Download,
  KeyRound,
  Layers,
  Plus,
  Send,
  Sparkles,
  Trash2,
  Wrench,
  X,
} from 'lucide-react';
import {
  type AllocRuleMode,
  type AnyModelSpec,
  applySpecOperations,
  BETA_STANDARD_LINE_CODES,
  buildWorkbookBytesFromSpec,
  type CustomCostCalcMode,
  describeSpecOperation,
  extractSpecFromSession,
  normalizeCode,
  type SpecOperation,
} from '@/builder';
import { downloadXlsxBuffer } from '@/engine/excelExporter';
import { cn } from '@/lib/utils';
import {
  AiClientError,
  fetchAiQuota,
  getStoredByokKey,
  requestAiEdit,
  setStoredByokKey,
} from '@/services/aiClient';
import { useFinPulseStore } from '@/store/useFinPulseStore';
import type { AiQuotaStatus } from '@/types/ai';

type EditorTab = 'ai' | 'depts' | 'costs' | 'meta';

const AI_EXAMPLE_PROMPTS = [
  'Dodaj dział IT (2 osoby, 10 pkt najmu) i koszt Licencje oprogramowania 4 500 zł miesięcznie w 100% na IT',
  'Dodaj pozycję kosztów Prowizje płatnicze 1,8% przychodów w kategorii MKS, dzieloną wg przychodu / na Sprzedaż',
  'Dodaj kategorię ESG i wydatek Raportowanie ESG 24 000 zł rocznie na Administrację',
];

export function ModelEditorModal() {
  const open = useFinPulseStore((s) => s.editorModalOpen);
  const setOpen = useFinPulseStore((s) => s.setEditorModalOpen);
  const session = useFinPulseStore((s) => s.session);
  const fileName = useFinPulseStore((s) => s.fileName);
  const ingestWorkbookBuffer = useFinPulseStore((s) => s.ingestWorkbookBuffer);
  const showToast = useFinPulseStore((s) => s.showToast);

  const [tab, setTab] = useState<EditorTab>('depts');
  const [baseSpec, setBaseSpec] = useState<AnyModelSpec | null>(null);
  const [pendingOps, setPendingOps] = useState<SpecOperation[]>([]);
  const [extractError, setExtractError] = useState<string | null>(null);
  const [buildError, setBuildError] = useState<string | null>(null);
  const [isBuilding, setIsBuilding] = useState(false);

  // Stan Asystenta AI
  const [aiPrompt, setAiPrompt] = useState('');
  const [aiBusy, setAiBusy] = useState(false);
  const [aiExplanation, setAiExplanation] = useState<string | null>(null);
  const [aiQuestions, setAiQuestions] = useState<string[]>([]);
  const [aiError, setAiError] = useState<string | null>(null);
  const [quota, setQuota] = useState<AiQuotaStatus | null>(null);
  const [byokOpen, setByokOpen] = useState(false);
  const [byokKey, setByokKey] = useState(() => getStoredByokKey());

  // Formularz dodania działu
  const [deptName, setDeptName] = useState('');
  const [deptCode, setDeptCode] = useState('');
  const [deptHc, setDeptHc] = useState('2');
  const [deptRent, setDeptRent] = useState('0');
  const [deptColor, setDeptColor] = useState('#0ea5e9');

  // Formularz dodania kosztu
  const [costName, setCostName] = useState('');
  const [costCat, setCostCat] = useState('ADM');
  const [costBehavior, setCostBehavior] = useState<'FIXED' | 'VARIABLE'>('FIXED');
  const [costCalcMode, setCostCalcMode] = useState<CustomCostCalcMode>('MONTHLY_FIXED');
  const [costAmount, setCostAmount] = useState('4500');
  const [costAllocMode, setCostAllocMode] = useState<AllocRuleMode>('DIRECT');
  const [costTargetDept, setCostTargetDept] = useState('');
  const [costHasSlider, setCostHasSlider] = useState(true);

  // Formularz zmiany alokacji istniejącej linii
  const [editAllocLine, setEditAllocLine] = useState('');
  const [editAllocMode, setEditAllocMode] = useState<AllocRuleMode>('DIRECT');
  const [editAllocTargetDept, setEditAllocTargetDept] = useState('');

  // Formularz kategorii i metadanych
  const [catName, setCatName] = useState('');
  const [catCode, setCatCode] = useState('');
  const [metaCompany, setMetaCompany] = useState('');
  const [metaTitle, setMetaTitle] = useState('');
  const [metaCurrency, setMetaCurrency] = useState('PLN');

  useEffect(() => {
    if (!open) return;
    setPendingOps([]);
    setBuildError(null);
    setAiError(null);
    setAiExplanation(null);
    setAiQuestions([]);
    if (session) {
      try {
        const extracted = extractSpecFromSession(session);
        setBaseSpec(extracted);
        setExtractError(null);
        setMetaCompany(extracted.metadata.companyName);
        setMetaTitle(extracted.metadata.budgetTitle);
        setMetaCurrency(extracted.metadata.currency);
        setCostTargetDept(extracted.departments[0]?.code ?? '');
        setEditAllocTargetDept(extracted.departments[0]?.code ?? '');
        setCostCat(extracted.categories[0]?.code ?? 'ADM');
      } catch (err) {
        setBaseSpec(null);
        setExtractError(err instanceof Error ? err.message : String(err));
      }
    }
    void fetchAiQuota().then((q) => {
      if (q) setQuota(q);
    });
  }, [open, session]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isBuilding) setOpen(false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [open, isBuilding, setOpen]);

  const preview = useMemo(() => {
    if (!baseSpec) return null;
    try {
      const res = applySpecOperations(baseSpec, pendingOps);
      return { ...res, error: null as string | null };
    } catch (err) {
      return {
        nextSpec: baseSpec,
        appliedSummaries: [] as string[],
        warnings: [] as string[],
        error: err instanceof Error ? err.message : String(err),
      };
    }
  }, [baseSpec, pendingOps]);

  const effectiveSpec = preview?.nextSpec ?? baseSpec;

  const editableAllocLines = useMemo(() => {
    if (!effectiveSpec) return [];
    if (effectiveSpec.kind === 'BETA') {
      return [
        ...BETA_STANDARD_LINE_CODES.map((c) => ({ code: c, name: c, isCustom: false })),
        ...effectiveSpec.customCostLines.map((c) => ({ code: c.code, name: c.name, isCustom: true })),
      ];
    }
    return effectiveSpec.costLines.map((c) => ({ code: c.code, name: c.name, isCustom: true }));
  }, [effectiveSpec]);

  useEffect(() => {
    if (editableAllocLines.length > 0 && !editAllocLine) {
      setEditAllocLine(editableAllocLines[0].code);
    }
  }, [editableAllocLines, editAllocLine]);

  if (!open) return null;

  const enqueueOp = (op: SpecOperation) => {
    if (!effectiveSpec) return;
    setBuildError(null);
    try {
      applySpecOperations(effectiveSpec, [op]);
      setPendingOps((prev) => [...prev, op]);
    } catch (err) {
      setBuildError(err instanceof Error ? err.message : String(err));
    }
  };

  const handleAddDeptSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!deptName.trim()) return;
    const code = normalizeCode(deptCode.trim() || deptName.trim(), 'DZ');
    enqueueOp({
      type: 'ADD_DEPARTMENT',
      code,
      name: deptName.trim(),
      colorHex: deptColor,
      headcount: Math.max(0, Math.round(Number(deptHc) || 0)),
      rentWeight: Math.max(0, Number(deptRent) || 0),
    });
    setDeptName('');
    setDeptCode('');
  };

  const handleAddCostSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!costName.trim() || !effectiveSpec) return;
    const rawNum = Number(costAmount.replace(/\s+/g, '').replace(',', '.')) || 0;
    const amount = costCalcMode === 'PCT_OF_REVENUE' ? rawNum / 100 : rawNum;
    const targetDept = costTargetDept || effectiveSpec.departments[0]?.code;

    enqueueOp({
      type: 'ADD_COST_LINE',
      name: costName.trim(),
      catCode: costCat,
      behavior: costBehavior,
      calcMode: costCalcMode,
      amount,
      allocMode: costAllocMode,
      targetDeptCode: costAllocMode === 'DIRECT' ? targetDept : undefined,
      hasOwnSlider: costHasSlider,
    });
    setCostName('');
  };

  const handleApplyAllocEdit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!editAllocLine || !effectiveSpec) return;
    const target = editAllocTargetDept || effectiveSpec.departments[0]?.code;
    enqueueOp({
      type: 'SET_ALLOCATION_WEIGHTS',
      lineCode: editAllocLine,
      allocMode: editAllocMode,
      weights: editAllocMode === 'DIRECT' && target ? { [target]: 1 } : undefined,
    });
  };

  const handleAddCategory = (e: React.FormEvent) => {
    e.preventDefault();
    if (!catName.trim()) return;
    enqueueOp({
      type: 'ADD_CATEGORY',
      code: normalizeCode(catCode.trim() || catName.trim(), 'CAT'),
      name: catName.trim(),
      shortName: catName.trim().slice(0, 20),
    });
    setCatName('');
    setCatCode('');
  };

  const handleSaveMeta = () => {
    enqueueOp({
      type: 'UPDATE_METADATA',
      patch: {
        companyName: metaCompany.trim(),
        budgetTitle: metaTitle.trim(),
        currency: metaCurrency.trim() || 'PLN',
      },
    });
  };

  const handleAskAi = async () => {
    if (!effectiveSpec || !aiPrompt.trim() || aiBusy) return;
    setAiBusy(true);
    setAiError(null);
    setAiQuestions([]);
    try {
      const res = await requestAiEdit(aiPrompt.trim(), effectiveSpec, byokKey);
      if (res.quota) setQuota(res.quota);
      setAiExplanation(res.result.explanation || null);
      setAiQuestions(res.result.questions ?? []);
      if (res.result.operations.length > 0) {
        // Sprawdź kolejność operacji na bieżącej specyfikacji
        applySpecOperations(effectiveSpec, res.result.operations);
        setPendingOps((prev) => [...prev, ...res.result.operations]);
        setAiPrompt('');
      }
    } catch (err) {
      if (err instanceof AiClientError) {
        setAiError(err.message);
        if (err.quota) setQuota(err.quota);
      } else {
        setAiError(err instanceof Error ? err.message : String(err));
      }
    } finally {
      setAiBusy(false);
    }
  };

  const handleRebuild = async (downloadFile: boolean) => {
    if (!effectiveSpec || pendingOps.length === 0) return;
    setIsBuilding(true);
    setBuildError(null);
    try {
      const { bytes, formulaCount } = await buildWorkbookBytesFromSpec(effectiveSpec);
      const baseName = (fileName || 'FinPulse_Model.xlsx')
        .replace(/(_edytowany)+(?=\.xlsx$)/i, '')
        .replace(/\.xlsx$/i, '');
      const outName = `${baseName}_edytowany.xlsx`;

      const { valid } = await ingestWorkbookBuffer(bytes, outName, 'manual');
      if (!valid) {
        throw new Error('Przebudowany skoroszyt nie przeszedł walidacji Kontraktu v1.0.');
      }
      if (downloadFile) {
        downloadXlsxBuffer(bytes, outName);
      }
      showToast({
        variant: 'success',
        title: `Model przebudowany (${pendingOps.length} zmian)`,
        details: `Przeliczono ${formulaCount} formuł. ${downloadFile ? `Pobrano ${outName}.` : 'Możesz pobrać gotowy plik .xlsx w zakładce Porównywarka lub Edytorze.'}`,
      });
      setOpen(false);
    } catch (err) {
      setBuildError(err instanceof Error ? err.message : String(err));
    } finally {
      setIsBuilding(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-sm"
      role="dialog"
      aria-modal="true"
      aria-label="Edytor struktury modelu i Asystent AI"
    >
      <div className="glass-card flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden border-white/20 bg-[#0b1226]/95">
        {/* Header */}
        <div className="flex items-center justify-between border-b border-white/10 px-6 py-4">
          <div className="flex items-center gap-3">
            <div className="flex h-9 w-9 items-center justify-center rounded-xl border border-emerald-400/40 bg-emerald-500/15 text-emerald-300">
              <Wrench className="h-4 w-4" />
            </div>
            <div>
              <h2 className="font-display text-lg font-bold text-white">
                Edytor struktury modelu &amp; Asystent AI
              </h2>
              <p className="text-xs text-[var(--ink-muted)]">
                Dodawaj działy i pozycje kosztów formularzem (0 zł, offline) albo poleceniem po polsku · Tryb:{' '}
                <span className="text-sky-300">{effectiveSpec?.kind ?? '—'}</span>
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => !isBuilding && setOpen(false)}
            aria-label="Zamknij edytor modelu"
            className="flex h-8 w-8 cursor-pointer items-center justify-center rounded-full border border-white/15 bg-white/5 text-white transition hover:bg-white/15"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Navigation tabs */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-white/10 px-6 py-2.5">
          <div className="flex flex-wrap gap-1.5">
            {(
              [
                { id: 'depts', label: 'Działy i klucze', icon: Building2 },
                { id: 'costs', label: 'Koszty i alokacja', icon: Coins },
                { id: 'ai', label: 'Asystent AI (PL)', icon: Sparkles },
                { id: 'meta', label: 'Kategorie i opis', icon: Layers },
              ] as const
            ).map((t) => {
              const Icon = t.icon;
              const active = tab === t.id;
              return (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => setTab(t.id)}
                  className={cn(
                    'inline-flex cursor-pointer items-center gap-1.5 rounded-lg px-3 py-1.5 text-xs font-semibold transition',
                    active
                      ? 'border border-sky-400/60 bg-sky-500/20 text-white'
                      : 'border border-transparent text-[var(--ink-secondary)] hover:bg-white/5 hover:text-white',
                  )}
                >
                  <Icon className="h-3.5 w-3.5" />
                  {t.label}
                </button>
              );
            })}
          </div>

          {quota ? (
            <span className="rounded-full border border-violet-400/35 bg-violet-500/10 px-2.5 py-0.5 text-[11px] font-medium text-violet-200">
              Limit AI edycji: {quota.editsRemaining}/{quota.editsLimit} ({quota.month})
            </span>
          ) : null}
        </div>

        {/* Body */}
        <div className="flex-1 space-y-5 overflow-y-auto p-6">
          {extractError ? (
            <div className="rounded-xl border border-rose-400/40 bg-rose-500/10 p-4 text-xs text-rose-200">
              {extractError}
            </div>
          ) : null}

          {buildError || preview?.error ? (
            <div className="flex items-start gap-2 rounded-xl border border-rose-400/45 bg-rose-500/10 p-3 text-xs text-rose-200">
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
              <span>{buildError || preview?.error}</span>
            </div>
          ) : null}

          {effectiveSpec && tab === 'depts' ? (
            <div className="grid gap-5 lg:grid-cols-5">
              <div className="space-y-2.5 lg:col-span-3">
                <h3 className="text-xs font-semibold uppercase tracking-wider text-[var(--ink-muted)]">
                  Obecne działy ({effectiveSpec.departments.length})
                </h3>
                <div className="divide-y divide-white/10 rounded-xl border border-white/10 bg-white/[0.02]">
                  {effectiveSpec.departments.map((d) => (
                    <div
                      key={d.code}
                      className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2.5 text-xs"
                    >
                      <div className="flex items-center gap-2.5">
                        <span
                          className="h-3 w-3 rounded-full"
                          style={{ backgroundColor: d.colorHex }}
                        />
                        <div>
                          <span className="font-semibold text-white">{d.name}</span>
                          <span className="ml-2 font-mono text-[11px] text-[var(--ink-muted)]">
                            {d.code}
                          </span>
                        </div>
                      </div>
                      <div className="flex items-center gap-3 text-[11px] text-[var(--ink-secondary)]">
                        <span>Etaty: <b className="text-white">{d.headcount}</b></span>
                        <span>Najem: <b className="text-white">{d.rentWeight}</b></span>
                        {effectiveSpec.departments.length > 1 ? (
                          <button
                            type="button"
                            onClick={() =>
                              enqueueOp({ type: 'REMOVE_DEPARTMENT', code: d.code })
                            }
                            title={`Usuń dział ${d.name}`}
                            className="cursor-pointer rounded p-1 text-rose-300/80 transition hover:bg-rose-500/15 hover:text-rose-200"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        ) : null}
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <form
                onSubmit={handleAddDeptSubmit}
                className="space-y-3 rounded-xl border border-white/10 bg-white/[0.03] p-4 lg:col-span-2"
              >
                <h3 className="text-xs font-semibold uppercase tracking-wider text-sky-300">
                  + Dodaj nowy dział
                </h3>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Nazwa działu
                  </label>
                  <input
                    type="text"
                    required
                    value={deptName}
                    onChange={(e) => setDeptName(e.target.value)}
                    placeholder="np. IT i systemy"
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Kod (opcjonalnie)
                    </label>
                    <input
                      type="text"
                      value={deptCode}
                      onChange={(e) => setDeptCode(e.target.value)}
                      placeholder="np. IT"
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Kolor
                    </label>
                    <input
                      type="color"
                      value={deptColor}
                      onChange={(e) => setDeptColor(e.target.value)}
                      className="h-8 w-full cursor-pointer rounded-lg border border-white/15 bg-[#070b18] px-1"
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Obsada (etaty)
                    </label>
                    <input
                      type="number"
                      min={0}
                      step={1}
                      value={deptHc}
                      onChange={(e) => setDeptHc(e.target.value)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    />
                  </div>
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Waga najmu (pkt)
                    </label>
                    <input
                      type="number"
                      min={0}
                      step={1}
                      value={deptRent}
                      onChange={(e) => setDeptRent(e.target.value)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    />
                  </div>
                </div>
                <button
                  type="submit"
                  className="inline-flex w-full cursor-pointer items-center justify-center gap-1.5 rounded-lg bg-sky-500/80 px-3 py-2 text-xs font-semibold text-white transition hover:bg-sky-500"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Dodaj do kolejki zmian
                </button>
              </form>
            </div>
          ) : null}

          {effectiveSpec && tab === 'costs' ? (
            <div className="grid gap-5 lg:grid-cols-2">
              <form
                onSubmit={handleAddCostSubmit}
                className="space-y-3 rounded-xl border border-white/10 bg-white/[0.03] p-4"
              >
                <h3 className="text-xs font-semibold uppercase tracking-wider text-emerald-300">
                  + Dodaj nową pozycję kosztów
                </h3>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Nazwa kosztu
                  </label>
                  <input
                    type="text"
                    required
                    value={costName}
                    onChange={(e) => setCostName(e.target.value)}
                    placeholder="np. Licencje oprogramowania"
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Kategoria
                    </label>
                    <select
                      value={costCat}
                      onChange={(e) => setCostCat(e.target.value)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    >
                      {effectiveSpec.categories.map((c) => (
                        <option key={c.code} value={c.code}>
                          {c.shortName} ({c.code})
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Typ kosztu
                    </label>
                    <select
                      value={costBehavior}
                      onChange={(e) =>
                        setCostBehavior(e.target.value === 'VARIABLE' ? 'VARIABLE' : 'FIXED')
                      }
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    >
                      <option value="FIXED">Stały (FIXED)</option>
                      <option value="VARIABLE">Zmienny (VARIABLE)</option>
                    </select>
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Sposób liczenia
                    </label>
                    <select
                      value={costCalcMode}
                      onChange={(e) => setCostCalcMode(e.target.value as CustomCostCalcMode)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    >
                      <option value="MONTHLY_FIXED">Stała kwota / mies.</option>
                      <option value="ANNUAL_SPREAD">Kwota roczna (/12)</option>
                      <option value="PCT_OF_REVENUE">% przychodów</option>
                    </select>
                  </div>
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      {costCalcMode === 'PCT_OF_REVENUE'
                        ? 'Wartość (% przych.)'
                        : `Kwota (${effectiveSpec.metadata.currency})`}
                    </label>
                    <input
                      type="number"
                      step="any"
                      value={costAmount}
                      onChange={(e) => setCostAmount(e.target.value)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    />
                  </div>
                </div>
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Alokacja na działy
                    </label>
                    <select
                      value={costAllocMode}
                      onChange={(e) => setCostAllocMode(e.target.value as AllocRuleMode)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    >
                      <option value="DIRECT">100% na wybrany dział</option>
                      <option value="HEADCOUNT">Wg klucza obsady (etaty)</option>
                      <option value="RENT">Wg klucza najmu</option>
                    </select>
                  </div>
                  {costAllocMode === 'DIRECT' ? (
                    <div>
                      <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                        Dział docelowy
                      </label>
                      <select
                        value={costTargetDept}
                        onChange={(e) => setCostTargetDept(e.target.value)}
                        className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                      >
                        {effectiveSpec.departments.map((d) => (
                          <option key={d.code} value={d.code}>
                            {d.name} ({d.code})
                          </option>
                        ))}
                      </select>
                    </div>
                  ) : null}
                </div>
                <label className="flex cursor-pointer items-center gap-2 text-xs text-[var(--ink-secondary)]">
                  <input
                    type="checkbox"
                    checked={costHasSlider}
                    onChange={(e) => setCostHasSlider(e.target.checked)}
                    className="rounded border-white/20"
                  />
                  Dodaj osobny suwak symulacji What-If dla tej pozycji
                </label>
                <button
                  type="submit"
                  className="inline-flex w-full cursor-pointer items-center justify-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-2 text-xs font-semibold text-white transition hover:bg-emerald-500"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Dodaj pozycję kosztową
                </button>
              </form>

              <div className="space-y-4">
                <form
                  onSubmit={handleApplyAllocEdit}
                  className="space-y-3 rounded-xl border border-white/10 bg-white/[0.03] p-4"
                >
                  <h3 className="text-xs font-semibold uppercase tracking-wider text-sky-300">
                    Zmień przypisanie istniejącej pozycji do działu
                  </h3>
                  <div>
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Linia kosztowa
                    </label>
                    <select
                      value={editAllocLine}
                      onChange={(e) => setEditAllocLine(e.target.value)}
                      className="w-full rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    >
                      {editableAllocLines.map((l) => (
                        <option key={l.code} value={l.code}>
                          {l.name} ({l.code})
                        </option>
                      ))}
                    </select>
                  </div>
                  <div className="grid grid-cols-2 gap-2">
                    <select
                      value={editAllocMode}
                      onChange={(e) => setEditAllocMode(e.target.value as AllocRuleMode)}
                      className="rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                    >
                      <option value="DIRECT">100% na dział</option>
                      <option value="HEADCOUNT">Wg obsady</option>
                      <option value="RENT">Wg najmu</option>
                    </select>
                    {editAllocMode === 'DIRECT' ? (
                      <select
                        value={editAllocTargetDept}
                        onChange={(e) => setEditAllocTargetDept(e.target.value)}
                        className="rounded-lg border border-white/15 bg-[#070b18] px-2.5 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                      >
                        {effectiveSpec.departments.map((d) => (
                          <option key={d.code} value={d.code}>
                            {d.name} ({d.code})
                          </option>
                        ))}
                      </select>
                    ) : null}
                  </div>
                  <button
                    type="submit"
                    className="inline-flex w-full cursor-pointer items-center justify-center gap-1.5 rounded-lg border border-sky-400/50 bg-sky-500/20 px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-sky-500/30"
                  >
                    Zastosuj alokację
                  </button>
                </form>

                {/* Lista własnych pozycji */}
                <div className="rounded-xl border border-white/10 bg-white/[0.02] p-3">
                  <h4 className="mb-2 text-[11px] font-semibold uppercase tracking-wider text-[var(--ink-muted)]">
                    Dodatkowe / edytowalne pozycje kosztów
                  </h4>
                  {(effectiveSpec.kind === 'BETA'
                    ? effectiveSpec.customCostLines
                    : effectiveSpec.costLines
                  ).length === 0 ? (
                    <p className="text-xs text-[var(--ink-muted)]">
                      Brak własnych pozycji poza 12 standardowymi liniami BETA.
                    </p>
                  ) : (
                    <div className="max-h-36 space-y-1.5 overflow-y-auto">
                      {(effectiveSpec.kind === 'BETA'
                        ? effectiveSpec.customCostLines
                        : effectiveSpec.costLines
                      ).map((cl) => (
                        <div
                          key={cl.code}
                          className="flex items-center justify-between rounded-lg bg-white/[0.03] px-2.5 py-1.5 text-xs"
                        >
                          <div className="truncate">
                            <span className="font-medium text-white">{cl.name}</span>
                            <span className="ml-2 text-[10px] text-[var(--ink-muted)]">
                              {cl.catCode} · {cl.behavior}
                            </span>
                          </div>
                          <button
                            type="button"
                            onClick={() => enqueueOp({ type: 'REMOVE_COST_LINE', code: cl.code })}
                            className="cursor-pointer rounded p-1 text-rose-300/80 hover:bg-rose-500/15 hover:text-rose-200"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            </div>
          ) : null}

          {effectiveSpec && tab === 'ai' ? (
            <div className="space-y-4">
              <div className="rounded-xl border border-violet-400/35 bg-violet-500/10 p-4 text-xs text-violet-100">
                <div className="flex items-start gap-2.5">
                  <Bot className="mt-0.5 h-4 w-4 shrink-0 text-violet-300" />
                  <div>
                    <p className="font-semibold">
                      Opisz zmianę po polsku — AI wypełni operacje do zatwierdzenia
                    </p>
                    <p className="mt-1 opacity-85">
                      Wysyłamy wyłącznie strukturę kodów działów/kategorii (bez kwot wrażliwych z Twojego budżetu). Zawsze zatwierdzasz wygenerowane zmiany przed przebudową Excela.
                    </p>
                  </div>
                </div>
              </div>

              <div className="flex flex-wrap gap-1.5">
                {AI_EXAMPLE_PROMPTS.map((ex, i) => (
                  <button
                    key={i}
                    type="button"
                    onClick={() => setAiPrompt(ex)}
                    className="cursor-pointer rounded-full border border-white/15 bg-white/5 px-3 py-1 text-[11px] text-[var(--ink-secondary)] transition hover:border-violet-400/50 hover:text-white"
                  >
                    „{ex.slice(0, 62)}…”
                  </button>
                ))}
              </div>

              <div className="space-y-2">
                <textarea
                  rows={3}
                  value={aiPrompt}
                  onChange={(e) => setAiPrompt(e.target.value)}
                  placeholder="Np. Dodaj dział IT (2 etaty) oraz wydatek Licencje SaaS 4 500 zł miesięcznie przypisany w 100% do IT..."
                  className="w-full rounded-xl border border-white/15 bg-[#070b18] p-3 text-xs text-white outline-none focus:border-violet-400"
                />
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <button
                    type="button"
                    onClick={() => setByokOpen((v) => !v)}
                    className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] text-[var(--ink-muted)] hover:text-white"
                  >
                    <KeyRound className="h-3.5 w-3.5" />
                    {byokKey ? 'Aktywny własny klucz API (BYOK)' : 'Opcjonalnie: użyj własnego klucza Gemini API'}
                  </button>
                  <button
                    type="button"
                    disabled={aiBusy || !aiPrompt.trim()}
                    onClick={() => void handleAskAi()}
                    className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg bg-gradient-to-r from-sky-500 to-violet-500 px-4 py-2 text-xs font-semibold text-white transition hover:brightness-110 disabled:opacity-50"
                  >
                    <Send className="h-3.5 w-3.5" />
                    {aiBusy ? 'Analizuję polecenie…' : 'Zaproponuj zmiany (AI)'}
                  </button>
                </div>

                {byokOpen ? (
                  <div className="rounded-lg border border-white/10 bg-white/[0.03] p-3">
                    <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                      Własny klucz Google AI Studio (trzymany tylko w tej sesji karty)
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
              </div>

              {aiError ? (
                <div className="rounded-xl border border-rose-400/45 bg-rose-500/10 p-3 text-xs text-rose-200">
                  {aiError}
                </div>
              ) : null}

              {aiExplanation ? (
                <div className="rounded-xl border border-emerald-400/40 bg-emerald-500/10 p-3 text-xs text-emerald-100">
                  <b>AI:</b> {aiExplanation}
                </div>
              ) : null}

              {aiQuestions.length > 0 ? (
                <div className="rounded-xl border border-amber-400/45 bg-amber-500/10 p-3 text-xs text-amber-100">
                  <p className="font-semibold">Doprecyzuj polecenie:</p>
                  <ul className="mt-1 list-disc pl-5">
                    {aiQuestions.map((q, idx) => (
                      <li key={idx}>{q}</li>
                    ))}
                  </ul>
                </div>
              ) : null}
            </div>
          ) : null}

          {effectiveSpec && tab === 'meta' ? (
            <div className="grid gap-5 md:grid-cols-2">
              <div className="space-y-3 rounded-xl border border-white/10 bg-white/[0.03] p-4">
                <h3 className="text-xs font-semibold uppercase tracking-wider text-sky-300">
                  Opis i waluta modelu
                </h3>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Nazwa spółki
                  </label>
                  <input
                    type="text"
                    value={metaCompany}
                    onChange={(e) => setMetaCompany(e.target.value)}
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Tytuł budżetu
                  </label>
                  <input
                    type="text"
                    value={metaTitle}
                    onChange={(e) => setMetaTitle(e.target.value)}
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Waluta
                  </label>
                  <input
                    type="text"
                    value={metaCurrency}
                    onChange={(e) => setMetaCurrency(e.target.value)}
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <button
                  type="button"
                  onClick={handleSaveMeta}
                  className="inline-flex w-full cursor-pointer items-center justify-center gap-1.5 rounded-lg border border-sky-400/50 bg-sky-500/20 px-3 py-2 text-xs font-semibold text-white transition hover:bg-sky-500/30"
                >
                  <Check className="h-3.5 w-3.5" />
                  Dodaj zmianę opisu
                </button>
              </div>

              <form
                onSubmit={handleAddCategory}
                className="space-y-3 rounded-xl border border-white/10 bg-white/[0.03] p-4"
              >
                <h3 className="text-xs font-semibold uppercase tracking-wider text-emerald-300">
                  + Dodaj kategorię kosztów
                </h3>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Nazwa kategorii
                  </label>
                  <input
                    type="text"
                    required
                    value={catName}
                    onChange={(e) => setCatName(e.target.value)}
                    placeholder="np. Technologie i AI"
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <div>
                  <label className="mb-1 block text-[11px] text-[var(--ink-secondary)]">
                    Kod kategorii
                  </label>
                  <input
                    type="text"
                    value={catCode}
                    onChange={(e) => setCatCode(e.target.value)}
                    placeholder="np. TECH"
                    className="w-full rounded-lg border border-white/15 bg-[#070b18] px-3 py-1.5 text-xs text-white outline-none focus:border-sky-400"
                  />
                </div>
                <button
                  type="submit"
                  className="inline-flex w-full cursor-pointer items-center justify-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-2 text-xs font-semibold text-white transition hover:bg-emerald-500"
                >
                  <Plus className="h-3.5 w-3.5" />
                  Dodaj kategorię
                </button>
              </form>
            </div>
          ) : null}

          {/* Kolejka oczekujących zmian */}
          {pendingOps.length > 0 ? (
            <div className="rounded-xl border border-sky-400/35 bg-sky-500/10 p-4">
              <div className="mb-2 flex items-center justify-between">
                <span className="text-xs font-semibold text-sky-200">
                  Oczekujące zmiany do wbudowania w Excel ({pendingOps.length})
                </span>
                <button
                  type="button"
                  onClick={() => setPendingOps([])}
                  className="cursor-pointer text-[11px] text-rose-300 hover:text-rose-200"
                >
                  Wyczyść kolejkę
                </button>
              </div>
              <ul className="space-y-1.5">
                {pendingOps.map((op, idx) => (
                  <li
                    key={idx}
                    className="flex items-center justify-between rounded-lg bg-[#070b18]/70 px-3 py-1.5 text-xs text-white"
                  >
                    <span>{describeSpecOperation(op)}</span>
                    <button
                      type="button"
                      onClick={() =>
                        setPendingOps((prev) => prev.filter((_, i) => i !== idx))
                      }
                      className="cursor-pointer text-rose-300/80 hover:text-rose-200"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  </li>
                ))}
              </ul>
              {preview?.warnings && preview.warnings.length > 0 ? (
                <p className="mt-2 text-[11px] text-amber-200">
                  Uwaga: {preview.warnings.join(' · ')}
                </p>
              ) : null}
            </div>
          ) : null}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-white/10 bg-[#070b18]/60 px-6 py-3.5">
          <span className="text-xs text-[var(--ink-muted)]">
            {pendingOps.length === 0
              ? 'Dodaj co najmniej 1 zmianę powyżej, aby przebudować model.'
              : `Gotowe do przebudowy (${pendingOps.length} zmian · pełna walidacja 5 bramek).`}
          </span>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={isBuilding || pendingOps.length === 0 || Boolean(preview?.error)}
              onClick={() => void handleRebuild(false)}
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-sky-400/50 bg-sky-500/25 px-4 py-2 text-xs font-semibold text-white transition hover:bg-sky-500/35 disabled:opacity-45"
            >
              <Check className="h-3.5 w-3.5" />
              {isBuilding ? 'Przebudowuję…' : 'Przebuduj i załaduj'}
            </button>
            <button
              type="button"
              disabled={isBuilding || pendingOps.length === 0 || Boolean(preview?.error)}
              onClick={() => void handleRebuild(true)}
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg bg-gradient-to-r from-emerald-500 to-sky-500 px-4 py-2 text-xs font-semibold text-white transition hover:brightness-110 disabled:opacity-45"
            >
              <Download className="h-3.5 w-3.5" />
              Przebuduj i pobierz .xlsx
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
