import { useState } from 'react';
import {
  AlertTriangle,
  Download,
  FileDown,
  FolderOpen,
  RefreshCw,
  RotateCcw,
  Unplug,
  Wrench,
} from 'lucide-react';
import {
  downloadXlsxBuffer,
  exportScenarioToXlsxBuffer,
} from '@/engine/excelExporter';
import type { UseExcelLiveSyncResult } from '@/hooks/useExcelLiveSync';
import { cn } from '@/lib/utils';
import { useFinPulseStore } from '@/store/useFinPulseStore';

interface LiveSyncBarProps {
  sync: UseExcelLiveSyncResult;
}

export function LiveSyncBar({ sync }: LiveSyncBarProps) {
  const session = useFinPulseStore((s) => s.session);
  const syncMode = useFinPulseStore((s) => s.syncMode);
  const fileName = useFinPulseStore((s) => s.fileName);
  const resumeFileName = useFinPulseStore((s) => s.resumeFileName);
  const lastLoadedAt = useFinPulseStore((s) => s.lastLoadedAt);
  const isLoading = useFinPulseStore((s) => s.isLoading);
  const activeDomain = useFinPulseStore((s) => s.activeDomain);
  const sliderValues = useFinPulseStore((s) => s.sliderValues);
  const isSimulationActive = useFinPulseStore((s) => s.isSimulationActive);
  const resetSimulation = useFinPulseStore((s) => s.resetSimulation);
  const setEditorModalOpen = useFinPulseStore((s) => s.setEditorModalOpen);
  const showToast = useFinPulseStore((s) => s.showToast);

  const [isExportingCurrent, setIsExportingCurrent] = useState(false);
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);

  const timeLabel = lastLoadedAt
    ? new Date(lastLoadedAt).toLocaleTimeString('pl-PL')
    : '';

  const dotClass =
    syncMode === 'live'
      ? 'bg-emerald-400 shadow-[0_0_10px_#2fd1a0] animate-pulse'
      : syncMode === 'resume' || syncMode === 'manual'
        ? 'bg-amber-400 shadow-[0_0_8px_#ffd36b]'
        : 'bg-slate-400';

  const handleDownloadCurrent = async () => {
    if (!session || !activeDomain || isExportingCurrent) return;
    setIsExportingCurrent(true);
    try {
      const bytes = await exportScenarioToXlsxBuffer({
        session,
        sliderValues,
        scenarioName: isSimulationActive ? 'Symulacja' : 'Aktualny_Model',
        includeComparisonSheet: false,
      });
      const baseName = (fileName || 'FinPulse_Model.xlsx')
        .replace(/\.xlsx$/i, '')
        .replace(/_FinPulse$/i, '');
      const outName = isSimulationActive
        ? `${baseName}_symulacja.xlsx`
        : `${baseName}.xlsx`;
      downloadXlsxBuffer(bytes, outName);
      showToast({
        variant: 'success',
        title: `Pobrano aktualny plik: ${outName}`,
        details: isSimulationActive
          ? 'Zawiera bieżący model wraz z aktywnymi ustawieniami suwaków.'
          : 'Zawiera aktualny stan modelu (w tym wszystkie dodane działy i koszty).',
      });
    } catch (err) {
      showToast({
        variant: 'error',
        title: 'Nie udało się wyeksportować pliku .xlsx',
        details: err instanceof Error ? err.message : String(err),
      });
    } finally {
      setIsExportingCurrent(false);
    }
  };

  const handleConfirmReset = async () => {
    setConfirmResetOpen(false);
    if (syncMode === 'builtin') {
      resetSimulation();
      showToast({
        variant: 'info',
        title: 'Zresetowano symulację do budżetu bazowego',
        details: 'Przywrócono domyślne wartości wszystkich suwaków.',
      });
      return;
    }
    await sync.disconnectToBuiltin();
  };

  const canReset = syncMode !== 'builtin' || isSimulationActive;

  return (
    <>
      <div
        className={cn(
          'glass-card flex flex-wrap items-center justify-between gap-3 px-4 py-2.5 text-xs sm:text-sm',
          syncMode === 'live' &&
            'border-emerald-400/40 shadow-[0_0_24px_-10px_rgba(47,209,160,0.45)]',
        )}
      >
        <div className="flex min-w-0 items-center gap-2.5 text-[var(--ink-secondary)]">
          <span className={cn('h-2 w-2 shrink-0 rounded-full', dotClass)} />
          {syncMode === 'live' ? (
            <p className="truncate">
              <b className="text-white">Połączono na żywo:</b> {fileName}{' '}
              <span className="text-[var(--ink-muted)]">
                · odczyt {timeLabel} · zapis w Excelu (Ctrl+S) odświeży model automatycznie
              </span>
            </p>
          ) : syncMode === 'resume' && resumeFileName ? (
            <p className="truncate">
              <b className="text-white">Poprzednie połączenie:</b> {resumeFileName}{' '}
              <span className="text-[var(--ink-muted)]">
                · jedno kliknięcie wznawia Live-Sync (tymczasowo aktywny wzorzec)
              </span>
            </p>
          ) : syncMode === 'manual' ? (
            <p className="truncate">
              <b className="text-white">Wczytano z pliku:</b> {fileName}{' '}
              <span className="text-[var(--ink-muted)]">
                · {timeLabel} · po zmianach upuść plik ponownie
              </span>
            </p>
          ) : (
            <p className="truncate">
              <b className="text-white">Model wbudowany:</b> {fileName}{' '}
              <span className="text-[var(--ink-muted)]">
                · podepnij lokalny plik .xlsx, aby edycja w Excelu odświeżała dashboard na żywo
              </span>
            </p>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {syncMode === 'resume' && resumeFileName ? (
            <button
              type="button"
              onClick={() => void sync.resumeSync()}
              disabled={isLoading}
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-amber-400/60 bg-amber-400/15 px-3 py-1.5 text-xs font-semibold text-amber-200 transition hover:bg-amber-400/25 disabled:opacity-50"
            >
              <RotateCcw className="h-3.5 w-3.5" />
              Wznów Live-Sync
            </button>
          ) : null}

          {syncMode === 'live' ? (
            <button
              type="button"
              onClick={() => void sync.manualRefresh()}
              disabled={isLoading}
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-white/15 bg-white/5 px-3 py-1.5 text-xs font-semibold text-white transition hover:border-sky-400/60 disabled:opacity-50"
            >
              <RefreshCw className={cn('h-3.5 w-3.5', isLoading && 'animate-spin')} />
              Odśwież
            </button>
          ) : null}

          <button
            type="button"
            onClick={() => void sync.pickFile()}
            disabled={isLoading}
            className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-sky-400/50 bg-sky-500/20 px-3 py-1.5 text-xs font-semibold text-white transition hover:bg-sky-500/30 disabled:opacity-50"
          >
            <FolderOpen className="h-3.5 w-3.5" />
            {syncMode === 'live' ? 'Zmień plik' : 'Połącz z plikiem Excel'}
          </button>

          {activeDomain ? (
            <button
              type="button"
              onClick={() => setEditorModalOpen(true)}
              disabled={isLoading}
              title="Dodaj dział, pozycję kosztową lub edytuj model (formularz albo AI)"
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-emerald-400/45 bg-emerald-500/15 px-3 py-1.5 text-xs font-semibold text-emerald-200 transition hover:bg-emerald-500/25 disabled:opacity-50"
            >
              <Wrench className="h-3.5 w-3.5" />
              Edytuj model / AI
            </button>
          ) : null}

          {session && activeDomain ? (
            <button
              type="button"
              onClick={() => void handleDownloadCurrent()}
              disabled={isLoading || isExportingCurrent}
              title="Pobierz aktualnie otwarty model .xlsx (z Twoimi zmianami i formułami)"
              className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-sky-400/40 bg-white/5 px-3 py-1.5 text-xs font-semibold text-sky-100 transition hover:border-sky-400/70 hover:bg-sky-500/20 disabled:opacity-50"
            >
              <FileDown className="h-3.5 w-3.5 text-sky-300" />
              {isExportingCurrent ? 'Eksportuję…' : 'Pobierz aktualny .xlsx'}
            </button>
          ) : null}

          <button
            type="button"
            onClick={() => setConfirmResetOpen(true)}
            disabled={isLoading || !canReset}
            title={
              syncMode !== 'builtin'
                ? 'Rozłącz plik i wróć do wbudowanego wzorca BETA'
                : 'Zresetuj wszystkie suwaki symulacji do budżetu bazowego'
            }
            className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-white/15 bg-white/5 px-2.5 py-1.5 text-xs font-medium text-[var(--ink-secondary)] transition hover:border-amber-400/50 hover:text-amber-200 disabled:cursor-not-allowed disabled:opacity-40"
          >
            {syncMode !== 'builtin' ? (
              <Unplug className="h-3.5 w-3.5" />
            ) : (
              <RotateCcw className="h-3.5 w-3.5" />
            )}
            Resetuj
          </button>

          <button
            type="button"
            onClick={sync.downloadTemplate}
            title="Pobierz czysty plik wzorcowy szablonu Kontraktu Danych v1.0"
            className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-white/10 bg-white/5 px-2.5 py-1.5 text-xs font-medium text-[var(--ink-secondary)] transition hover:border-white/25 hover:text-white"
          >
            <Download className="h-3.5 w-3.5" />
            Szablon v1.0
          </button>
        </div>

        <input
          ref={sync.fileInputRef}
          type="file"
          accept=".xlsx,.xlsm"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            void sync.handleFileInputChange(f);
            e.target.value = '';
          }}
        />
      </div>

      {/* Modal potwierdzenia powrotu do czystego wzorca */}
      {confirmResetOpen ? (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 p-4 backdrop-blur-sm"
          role="dialog"
          aria-modal="true"
          aria-label="Potwierdzenie przywrócenia wzorca"
        >
          <div className="glass-card w-full max-w-md border-amber-400/40 bg-[#0b1226]/95 p-6">
            <div className="flex items-start gap-3">
              <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-xl border border-amber-400/40 bg-amber-500/15 text-amber-300">
                <AlertTriangle className="h-5 w-5" />
              </div>
              <div>
                <h3 className="font-display text-base font-bold text-white">
                  {syncMode !== 'builtin'
                    ? 'Zresetować model do czystego wzorca BETA?'
                    : 'Zresetować aktywną symulację?'}
                </h3>
                <p className="mt-1.5 text-xs leading-relaxed text-[var(--ink-secondary)]">
                  {syncMode !== 'builtin' ? (
                    <>
                      Bieżący plik (<b className="text-white">{fileName}</b>) zostanie zamknięty, a niezapisane zmiany (w tym edycje z AI) przepadną. Jeśli chcesz je zachować, kliknij najpierw{' '}
                      <b className="text-sky-200">Pobierz aktualny .xlsx</b>.
                    </>
                  ) : (
                    'Wszystkie zmienione suwaki wrócą do wartości bazowych z budżetu.'
                  )}
                </p>
              </div>
            </div>
            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setConfirmResetOpen(false)}
                className="cursor-pointer rounded-lg border border-white/15 bg-white/5 px-3.5 py-1.5 text-xs font-semibold text-white transition hover:bg-white/15"
              >
                Anuluj
              </button>
              <button
                type="button"
                onClick={() => void handleConfirmReset()}
                className="cursor-pointer rounded-lg border border-amber-400/60 bg-amber-500/25 px-3.5 py-1.5 text-xs font-semibold text-amber-100 transition hover:bg-amber-500/35"
              >
                Tak, przywróć wzorzec
              </button>
            </div>
          </div>
        </div>
      ) : null}
    </>
  );
}
