/**
 * Abakion: the Excel editor. Grid and formula engine from Univer (Apache-2.0),
 * .xlsx reading/writing from ExcelJS (MIT). Everything runs in this tab.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type * as ExcelJS from 'exceljs';
import {
  createUniver,
  defaultTheme,
  ILocalStorageService,
  LocaleType,
  mergeLocales,
  type FUniver,
  type IWorkbookData,
  type Univer,
} from '@univerjs/presets';
import {
  UniverMobileUIPlugin,
  UniverSheetsCorePreset,
  UniverSheetsMobileUIPlugin,
  UniverSheetsUIPlugin,
  UniverUIPlugin,
} from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreEnUS from '@univerjs/preset-sheets-core/locales/en-US';
import { UniverSheetsFilterPreset } from '@univerjs/preset-sheets-filter';
import UniverPresetSheetsFilterEnUS from '@univerjs/preset-sheets-filter/locales/en-US';
import { UniverSheetsSortPreset } from '@univerjs/preset-sheets-sort';
import UniverPresetSheetsSortEnUS from '@univerjs/preset-sheets-sort/locales/en-US';
import { UniverSheetsFindReplacePreset } from '@univerjs/preset-sheets-find-replace';
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/preset-sheets-conditional-formatting';
import UniverPresetSheetsConditionalFormattingEnUS from '@univerjs/preset-sheets-conditional-formatting/locales/en-US';
import { UniverSheetsDataValidationPreset } from '@univerjs/preset-sheets-data-validation';
import UniverPresetSheetsDataValidationEnUS from '@univerjs/preset-sheets-data-validation/locales/en-US';
import { UniverSheetsHyperLinkPreset } from '@univerjs/preset-sheets-hyper-link';
import UniverPresetSheetsHyperLinkEnUS from '@univerjs/preset-sheets-hyper-link/locales/en-US';
import { UniverSheetsNotePreset } from '@univerjs/preset-sheets-note';
import UniverPresetSheetsNoteEnUS from '@univerjs/preset-sheets-note/locales/en-US';
import UniverPresetSheetsFindReplaceEnUS from '@univerjs/preset-sheets-find-replace/locales/en-US';
import '@univerjs/preset-sheets-core/lib/index.css';
import '@univerjs/preset-sheets-filter/lib/index.css';
import '@univerjs/preset-sheets-sort/lib/index.css';
import '@univerjs/preset-sheets-find-replace/lib/index.css';
import '@univerjs/preset-sheets-conditional-formatting/lib/index.css';
import '@univerjs/preset-sheets-data-validation/lib/index.css';
import '@univerjs/preset-sheets-hyper-link/lib/index.css';
import '@univerjs/preset-sheets-note/lib/index.css';
import './abakion.css';
import { ConfirmDialog } from '../components/ConfirmDialog';
import { EditorHeader } from '../components/EditorHeader';
import { downloadBytes } from '../lib/fileAccess';
import { useDocSession } from '../lib/session';
import { useToast } from '../lib/toast';
import type { EditorProps } from '../lib/types';
import {
  canSwitchLayout,
  DoubleTapDetector,
  isGridCanvas,
  otherLayout,
  pickLayout,
  readDeviceTraits,
  type SheetLayout,
  START_EDITING_BUTTON,
  toMobilePlugins,
} from './layout';
import { captureSheetExtensions, restoreSheetExtensions } from './extensions';
import { registerSheetFonts } from './fonts';
import { readSheetDocs, readStylesDoc } from './sheetxml';
import { readWorkbookNotes } from './notesparts';
import { blankWorkbook, readXlsx, type SheetKept, sheetToCsv, univerToXlsx, workbookToUniver } from './xlsx';

// Olive primary scale for the Univer chrome, matching the Greek Office palette.
const oliveTheme = {
  ...defaultTheme,
  primary: {
    50: '#F4F6EA',
    100: '#E6EBD0',
    200: '#CDD6A3',
    300: '#AEBB73',
    400: '#8E9E4B',
    500: '#6F7F33',
    600: '#4E5B23',
    700: '#3F4A1C',
    800: '#313915',
    900: '#22280E',
  },
};

/**
 * Univer normally keeps small UI preferences (recent number formats, emoji) in IndexedDB.
 * Greek Office keeps everything in memory, so that storage is replaced with a Map that dies with the tab.
 */
class MemoryStorageService implements ILocalStorageService {
  private readonly store = new Map<string, unknown>();
  async getItem<T>(key: string): Promise<T | null> {
    return (this.store.get(key) as T | undefined) ?? null;
  }
  async setItem<T>(key: string, value: T): Promise<T> {
    this.store.set(key, value);
    return value;
  }
  async removeItem(key: string): Promise<void> {
    this.store.delete(key);
  }
  async clear(): Promise<void> {
    this.store.clear();
  }
  async key(index: number): Promise<string | null> {
    return [...this.store.keys()][index] ?? null;
  }
  async keys(): Promise<string[]> {
    return [...this.store.keys()];
  }
  async iterate<T, U>(iteratee: (value: T, key: string, iterationNumber: number) => U): Promise<U> {
    let i = 0;
    let result: U | undefined;
    for (const [k, v] of this.store) {
      result = iteratee(v as T, k, i++);
      if (result !== undefined) return result;
    }
    return result as U;
  }
}

// The touch workbench replaces the desktop one; every other plugin is shared.
const MOBILE_SWAPS = new Map<unknown, unknown>([
  [UniverUIPlugin, UniverMobileUIPlugin],
  [UniverSheetsUIPlugin, UniverSheetsMobileUIPlugin],
]);

// Mutations that do not represent a user edit (layout, formula bookkeeping, selection).
const NON_EDIT = /formula\.mutation|calculation|auto-height|set-worksheet-row-auto|selection|scroll|zoom|activate|set-worksheet-active/i;
const MUTATION = 2;

export default function Abakion({ doc, onExit }: EditorProps) {
  const toast = useToast();
  const containerRef = useRef<HTMLDivElement>(null);
  const apiRef = useRef<FUniver | null>(null);
  const baseRef = useRef<ExcelJS.Workbook | null>(null);
  const idMapRef = useRef(new Map<string, number>());
  const keptRef = useRef(new Map<string, SheetKept>());
  // Sheet extensions ExcelJS would drop (sparklines...), by original sheet name, and the ExcelJS
  // worksheet each of those sheets became, so they go back into the right sheet after a rename.
  const extensionsRef = useRef<ReturnType<typeof captureSheetExtensions>>(new Map());
  const extSheetIdsRef = useRef(new Map<string, number>());
  const [phase, setPhase] = useState<'loading' | 'ready' | 'error'>('loading');
  const [failure, setFailure] = useState('');
  const [confirmLeave, setConfirmLeave] = useState(false);
  const [notice, setNotice] = useState(doc.notice ?? '');

  const serialize = useCallback(async () => {
    const api = apiRef.current;
    if (!api) throw new Error('The workbook is not ready yet.');
    const fwb = api.getActiveWorkbook() as (ReturnType<FUniver['getActiveWorkbook']> & { endEditingAsync?: (save?: boolean) => Promise<boolean> });
    await fwb?.endEditingAsync?.(true);
    let result;
    try {
      result = await univerToXlsx(api, baseRef.current, idMapRef.current, keptRef.current);
    } catch (err) {
      const detail = err instanceof Error ? err.message : String(err);
      throw new Error(`Abakion could not write this workbook (${detail}). Your changes are still open here.`);
    }
    const { bytes, workbook } = result;
    baseRef.current = workbook;
    if (!extensionsRef.current.size) return bytes;
    const names = new Map<string, string>();
    for (const [orig, id] of extSheetIdsRef.current) {
      const ws = workbook.getWorksheet(id);
      if (ws) names.set(orig, ws.name);
    }
    return restoreSheetExtensions(bytes, extensionsRef.current, names);
  }, []);

  const session = useDocSession({
    kind: 'xlsx',
    initialName: doc.name,
    initialHandle: doc.handle,
    serialize,
    onSaved: (how) => toast.show(how === 'autosave' ? 'Autosaved.' : 'Saved.', 'success'),
  });
  const markDirtyRef = useRef(session.markDirty);
  markDirtyRef.current = session.markDirty;

  // The workbook to show: read from the file once, then replaced by a snapshot of the live grid
  // whenever the layout is switched, so switching keeps every edit.
  const dataRef = useRef<Partial<IWorkbookData> | null>(null);
  const [prepared, setPrepared] = useState(0);
  const traits = useMemo(readDeviceTraits, []);
  const [layout, setLayout] = useState<SheetLayout>(() => pickLayout(traits));
  const [switching, setSwitching] = useState(false);

  useEffect(() => {
    let disposed = false;
    let unregisterFonts: (() => void) | null = null;

    (async () => {
      let data;
      const workbookName = doc.name.replace(/\.xlsx$/i, '');
      if (doc.bytes) {
        const { workbook: wb, droppedDrawings } = await readXlsx(doc.bytes);
        if (disposed) return;
        baseRef.current = wb;
        extensionsRef.current = captureSheetExtensions(doc.bytes);
        for (const name of extensionsRef.current.keys()) {
          const ws = wb.getWorksheet(name);
          if (ws) extSheetIdsRef.current.set(name, ws.id);
        }
        if (droppedDrawings) {
          setNotice((n) =>
            n
              ? `${n} Charts, pictures and shapes are not shown.`
              : 'Charts, pictures and shapes in this workbook could not be read and are not shown.',
          );
        }
        const imported = workbookToUniver(wb, workbookName, LocaleType.EN_US, readSheetDocs(doc.bytes), readStylesDoc(doc.bytes), readWorkbookNotes(doc.bytes));
        idMapRef.current = imported.idMap;
        keptRef.current = imported.kept;
        data = imported.data;
      } else {
        data = blankWorkbook(workbookName, LocaleType.EN_US);
      }
      if (disposed) return;
      // Metric-compatible faces under the workbook's own font names, before the grid first draws.
      const families = Object.values(data.styles ?? {}).map((st) => (st && typeof st === 'object' ? st.ff : undefined));
      const unregister = await registerSheetFonts(families.filter((f): f is string => typeof f === 'string'));
      if (disposed) {
        unregister();
        return;
      }
      unregisterFonts = unregister;
      dataRef.current = data;
      setPrepared((n) => n + 1);
    })().catch((err: unknown) => {
      if (disposed) return;
      setFailure(err instanceof Error ? err.message : String(err));
      setPhase('error');
    });

    return () => {
      disposed = true;
      dataRef.current = null;
      unregisterFonts?.();
    };
  }, [doc.bytes, doc.name]);

  useEffect(() => {
    const data = dataRef.current;
    const container = containerRef.current;
    if (!prepared || !data || !container) return;
    let univer: Univer | null = null;
    let worker: Worker | null = null;
    try {
      const mobile = layout === 'mobile';
      const corePreset = (cfg: Parameters<typeof UniverSheetsCorePreset>[0]) =>
        mobile ? toMobilePlugins(UniverSheetsCorePreset(cfg), MOBILE_SWAPS) : UniverSheetsCorePreset(cfg);
      worker = new Worker(new URL('./univer.worker.ts', import.meta.url), { type: 'module', name: 'abakion-formula' });
      const created = createUniver({
        locale: LocaleType.EN_US,
        locales: {
          [LocaleType.EN_US]: mergeLocales(
            UniverPresetSheetsCoreEnUS,
            UniverPresetSheetsFilterEnUS,
            UniverPresetSheetsSortEnUS,
            UniverPresetSheetsFindReplaceEnUS,
            UniverPresetSheetsConditionalFormattingEnUS,
            UniverPresetSheetsDataValidationEnUS,
            UniverPresetSheetsHyperLinkEnUS,
            UniverPresetSheetsNoteEnUS,
          ),
        },
        theme: oliveTheme,
        override: [[ILocalStorageService, { useClass: MemoryStorageService }]],
        presets: [
          corePreset({
            container,
            workerURL: worker,
            header: true,
            toolbar: true,
            // The touch UI has its own sheet bar; the statistics and zoom slider do not fit a phone.
            footer: mobile ? { sheetBar: true, statisticBar: false, menus: false, zoomSlider: false } : { sheetBar: true, statisticBar: true, menus: true, zoomSlider: true },
          }),
          // Data tools: Sort and Filter (Data tab), Find & Replace (Ctrl+F / Ctrl+H).
          UniverSheetsFilterPreset(),
          UniverSheetsSortPreset(),
          UniverSheetsFindReplacePreset(),
          // Start > Conditional formatting; Data > Data validation.
          UniverSheetsConditionalFormattingPreset(),
          UniverSheetsDataValidationPreset(),
          // Insert > Link (Ctrl+K) and cell notes (right-click > Add note).
          UniverSheetsHyperLinkPreset(),
          UniverSheetsNotePreset(),
        ],
      });
      univer = created.univer;
      apiRef.current = created.univerAPI;
      const fwb = created.univerAPI.createWorkbook(data);
      fwb.onCommandExecuted((cmd) => {
        if (cmd.type !== MUTATION || NON_EDIT.test(cmd.id)) return;
        // Formula results written by the engine (on open, or after an edit) are not user edits.
        const params = (cmd.params ?? {}) as Record<string, unknown>;
        if ('sourceFormulaData' in params) return;
        markDirtyRef.current();
      });
      setPhase('ready');
    } catch (err) {
      setFailure(err instanceof Error ? err.message : String(err));
      setPhase('error');
    }

    return () => {
      apiRef.current = null;
      // Univer unmounts its own React root on dispose, which React refuses to do mid-commit.
      const u = univer;
      const w = worker;
      window.setTimeout(() => {
        u?.dispose();
        w?.terminate();
      }, 0);
    };
  }, [prepared, layout]);

  // Phones have no double-click: a second tap on the same spot opens the cell editor and keyboard.
  useEffect(() => {
    const el = containerRef.current;
    if (!el || layout !== 'mobile') return;
    const taps = new DoubleTapDetector();
    const touch = (e: PointerEvent) => e.pointerType !== 'mouse';
    const onDown = (e: PointerEvent) => {
      if (touch(e) && isGridCanvas(e.target)) taps.down(e.pointerId, e.clientX, e.clientY, e.timeStamp);
    };
    const onUp = (e: PointerEvent) => {
      if (!touch(e) || !taps.up(e.pointerId, e.clientX, e.clientY, e.timeStamp)) return;
      // Clicking Univer's own edit button keeps its focus handling, and the keyboard opens because
      // this runs inside the user's tap.
      el.querySelector<HTMLButtonElement>(START_EDITING_BUTTON)?.click();
    };
    const onCancel = (e: PointerEvent) => taps.cancel(e.pointerId);
    // Capture: Univer may stop these events on the canvas.
    el.addEventListener('pointerdown', onDown, true);
    el.addEventListener('pointerup', onUp, true);
    el.addEventListener('pointercancel', onCancel, true);
    return () => {
      el.removeEventListener('pointerdown', onDown, true);
      el.removeEventListener('pointerup', onUp, true);
      el.removeEventListener('pointercancel', onCancel, true);
    };
  }, [layout, prepared]);

  const switchLayout = async () => {
    const api = apiRef.current;
    if (!api || switching) return;
    setSwitching(true);
    try {
      const fwb = api.getActiveWorkbook() as (ReturnType<FUniver['getActiveWorkbook']> & { endEditingAsync?: (save?: boolean) => Promise<boolean> }) | null;
      await fwb?.endEditingAsync?.(true);
      const snapshot = fwb?.save();
      if (!snapshot) throw new Error('The workbook is not ready yet.');
      dataRef.current = snapshot;
      setPhase('loading');
      setLayout((l) => otherLayout(l));
    } catch (err) {
      toast.show(`Could not switch the layout: ${(err as Error).message}`, 'error');
    } finally {
      setSwitching(false);
    }
  };

  const exportCsv = () => {
    const api = apiRef.current;
    if (!api) return;
    try {
      const { csv, sheetName } = sheetToCsv(api);
      const base = session.name.replace(/\.xlsx$/i, '');
      downloadBytes(`﻿${csv}`, `${base} - ${sheetName}.csv`, 'text/csv;charset=utf-8');
    } catch (err) {
      toast.show(`Could not export CSV: ${(err as Error).message}`, 'error');
    }
  };

  const back = () => (session.dirty ? setConfirmLeave(true) : onExit());

  return (
    <div className="editor-shell">
      <EditorHeader
        kind="xlsx"
        session={session}
        onBack={back}
        extraActions={
          <>
            {canSwitchLayout(traits) && (
              <button
                type="button"
                className="btn btn--ghost-dark"
                onClick={() => void switchLayout()}
                disabled={phase !== 'ready' || switching}
                title={layout === 'mobile' ? 'Show the full toolbar, made for a mouse' : 'Show the touch layout: swipe to scroll, pinch to zoom'}
              >
                {layout === 'mobile' ? 'Full toolbar' : 'Touch layout'}
              </button>
            )}
            <button type="button" className="btn btn--ghost-dark" onClick={exportCsv} disabled={phase !== 'ready'}>
              Export CSV
            </button>
          </>
        }
      />
      {session.error && (
        <div className="editor-alert" role="alert">
          {session.error}
        </div>
      )}
      {notice && (
        <div className="editor-notice" role="status">
          <span>{notice}</span>
          <button type="button" className="editor-notice__close" onClick={() => setNotice('')} aria-label="Dismiss notice">
            ×
          </button>
        </div>
      )}
      <div className={`editor-body abakion abakion--${layout}`}>
        {phase === 'loading' && (
          <div className="loading loading--overlay" role="status">
            <span className="loading__mark" aria-hidden="true" />
            <span>Reading the workbook…</span>
          </div>
        )}
        {phase === 'error' && (
          <div className="editor-failure" role="alert">
            <h2>This workbook could not be opened</h2>
            <p>{failure}</p>
            <button type="button" className="btn btn--xlsx" onClick={onExit}>
              Back to the Greek Office
            </button>
          </div>
        )}
        {/* A new element per layout: Univer leaves its React root behind in the old one. */}
        <div key={layout} ref={containerRef} className="abakion__grid" />
      </div>
      <ConfirmDialog
        open={confirmLeave}
        title="Leave without saving?"
        body="This workbook lives only in this tab. If you go back to the Greek Office now, your unsaved changes are lost."
        confirmLabel="Discard and leave"
        onCancel={() => setConfirmLeave(false)}
        onConfirm={onExit}
      />
    </div>
  );
}
