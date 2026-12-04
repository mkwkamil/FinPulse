import type { ImportMapping } from '@/types/ai';
import type { LocalWorkbookAnalysis } from './workbookProfiler';

const STORAGE_KEY = 'finpulse:saved-mappings:v1';

export interface SavedMappingTemplate {
  id: string;
  name: string;
  fingerprint: string;
  createdAt: string;
  mapping: ImportMapping;
}

export function computeWorkbookLayoutFingerprint(
  analysis: LocalWorkbookAnalysis,
): string {
  const parts = analysis.sheets.map((s) => {
    const hdr = s.periodColumns.map((p) => p.headerText.toLowerCase()).join('|');
    const firstLabels = s.rows
      .slice(0, 12)
      .map((r) => r.label.toLowerCase().trim())
      .join('|');
    return `${s.sheetName.toLowerCase()}::${s.periodColumns.length}::${hdr}::${firstLabels}`;
  });
  return parts.join('###');
}

export function loadSavedMappings(): SavedMappingTemplate[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? (parsed as SavedMappingTemplate[]) : [];
  } catch {
    return [];
  }
}

export function findMatchingSavedMapping(
  analysis: LocalWorkbookAnalysis,
): SavedMappingTemplate | null {
  const fp = computeWorkbookLayoutFingerprint(analysis);
  const all = loadSavedMappings();
  return all.find((t) => t.fingerprint === fp) ?? null;
}

export function saveMappingTemplate(
  analysis: LocalWorkbookAnalysis,
  mapping: ImportMapping,
  name?: string,
): SavedMappingTemplate {
  const fp = computeWorkbookLayoutFingerprint(analysis);
  const entry: SavedMappingTemplate = {
    id: `map_${Date.now()}`,
    name: name?.trim() || `${mapping.companyName} (${analysis.fileName})`,
    fingerprint: fp,
    createdAt: new Date().toISOString(),
    mapping: { ...mapping, detectedBy: 'SAVED' },
  };
  try {
    const existing = loadSavedMappings().filter((t) => t.fingerprint !== fp);
    const updated = [entry, ...existing].slice(0, 20);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
  } catch {
    // Brak localStorage
  }
  return entry;
}

export function deleteSavedMapping(id: string): void {
  try {
    const updated = loadSavedMappings().filter((t) => t.id !== id);
    localStorage.setItem(STORAGE_KEY, JSON.stringify(updated));
  } catch {
    // Brak localStorage
  }
}
