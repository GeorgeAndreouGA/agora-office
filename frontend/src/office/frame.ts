/**
 * Talking to a Euro-Office editor running in its frame.
 *
 * The frame is same-origin and there is no Document Server: the file is converted inside the
 * frame by x2t (WebAssembly) and handed to the editor's memory. office/glue.js answers the
 * editor's server calls in the page.
 */
import { KIND_INFO, type DocKind } from '../lib/config';

/** Where the editor files are served from. The production build names the folder after its contents. */
export const OFFICE_BASE = `./${import.meta.env.VITE_OFFICE_DIR || 'office'}/`;

const DOCUMENT_TYPE: Record<DocKind, 'word' | 'cell' | 'slide'> = { docx: 'word', xlsx: 'cell', pptx: 'slide' };

/** How long one conversion may take before we give up and say so. */
const CONVERT_TIMEOUT_MS = 90_000;
const BOOT_TIMEOUT_MS = 90_000;

interface DocsEditor {
  destroyEditor(): void;
}

interface DocsApi {
  DocEditor: new (placeholderId: string, config: unknown) => DocsEditor;
}

/* The editor's own globals are untyped minified code; only what is used is described. */
interface EditorApi {
  DocInfo?: unknown;
  isProtectionSupport: boolean;
  onLicense(data: unknown): void;
  onAuth(data: unknown): void;
  loadDocumentData(data: unknown): void;
  asc_Save(isAutoSave?: boolean, ...rest: unknown[]): unknown;
  asc_DownloadAs(options: unknown): void;
  asc_closeCellEditor?(): void;
  asc_getCellEditMode?(): boolean;
  asc_registerCallback(name: string, fn: (...args: never[]) => void): void;
  asc_unregisterCallback?(name: string, fn: (...args: never[]) => void): void;
}

interface X2t {
  convertToBin(data: Uint8Array, name: string, ext: string): Promise<unknown>;
}

interface DownloadOptions {
  /** Takes the converted file instead of it being downloaded (see office/glue.js). */
  deliver?(data: ArrayLike<number> | ArrayBuffer): void;
}

type EditorWindow = Window &
  typeof globalThis & {
    Asc: {
      editor?: EditorApi;
      asc_CDownloadOptions: new (type: number) => DownloadOptions;
      c_oAscFileType: Record<string, number>;
      c_oAscError: { ID: Record<string, number> };
    };
    editor?: EditorApi;
    AscCommon: { x2t?: X2t };
    define?: unknown;
  };

declare global {
  interface Window {
    DocsAPI?: DocsApi;
  }
}

let apiScript: Promise<DocsApi> | null = null;

/** Load the editor loader (api.js) once. */
function loadDocsApi(): Promise<DocsApi> {
  apiScript ??= new Promise<DocsApi>((resolve, reject) => {
    const script = document.createElement('script');
    script.src = `${OFFICE_BASE}web-apps/apps/api/documents/api.js`;
    script.onload = () => {
      if (window.DocsAPI) resolve(window.DocsAPI);
      else reject(new Error('The editor could not start.'));
    };
    script.onerror = () => {
      script.remove();
      apiScript = null;
      reject(new Error('The editor could not be loaded. Check the connection and try again.'));
    };
    document.head.appendChild(script);
  });
  return apiScript;
}

const sleep = (ms: number) => new Promise((resolve) => window.setTimeout(resolve, ms));

function withTimeout<T>(promise: Promise<T>, ms: number, message: string): Promise<T> {
  return new Promise((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error(message)), ms);
    promise.then(resolve, reject).finally(() => window.clearTimeout(timer));
  });
}

export interface FrameOptions {
  kind: DocKind;
  name: string;
  bytes: Uint8Array;
  compact: boolean;
  /** The document changed since it was opened or last saved. */
  onChange(): void;
  /** Save asked for from inside the editor (its Save button, File menu or Ctrl+S). */
  onSaveRequest(saveAs: boolean): void;
  onError(message: string): void;
}

export interface EditorFrame {
  /** The current document as an Office file. */
  serialize(): Promise<Uint8Array>;
  /** A spreadsheet cell is being typed in: saving now would end the typing. */
  busy(): boolean;
  destroy(): void;
}

function language(): string {
  return navigator.language.toLowerCase().startsWith('el') ? 'el' : 'en';
}

/**
 * Put an editor into `host` and load the document. Resolves once it is on screen.
 * `signal` abandons a load whose editor has been closed.
 */
export async function openEditor(host: HTMLElement, options: FrameOptions, signal: AbortSignal): Promise<EditorFrame> {
  const DocsAPI = await loadDocsApi();
  signal.throwIfAborted();

  const { kind, name, compact } = options;
  const ext = KIND_INFO[kind].ext.slice(1);
  const placeholder = document.createElement('div');
  placeholder.id = `office-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  host.appendChild(placeholder);

  let ready!: () => void;
  let failed!: (error: Error) => void;
  const shown = new Promise<void>((resolve, reject) => {
    ready = resolve;
    failed = reject;
  });

  let api: EditorApi | null = null;
  let frameWindow: EditorWindow | null = null;
  let originalSave: EditorApi['asc_Save'] | null = null;

  const boot = async () => {
    const deadline = Date.now() + BOOT_TIMEOUT_MS;
    for (;;) {
      signal.throwIfAborted();
      const frame = host.querySelector('iframe');
      frameWindow = (frame?.contentWindow ?? null) as EditorWindow | null;
      api = frameWindow?.Asc?.editor ?? frameWindow?.editor ?? null;
      if (api?.DocInfo) break;
      if (Date.now() > deadline) throw new Error('The editor did not start. Reload the page and try again.');
      await sleep(50);
    }
    const win = frameWindow as EditorWindow;
    const editorApi = api;

    if (!win.AscCommon.x2t) {
      await new Promise<void>((resolve, reject) => {
        const script = win.document.createElement('script');
        script.src = new URL(`${OFFICE_BASE}sdkjs/common/wasm/x2t/x2t_helper.js`, document.baseURI).href;
        // The converter helper registers globally; hide the module loader from it meanwhile.
        const loader = win.define;
        win.define = undefined;
        script.onload = () => {
          win.define = loader;
          resolve();
        };
        script.onerror = () => {
          win.define = loader;
          reject(new Error('The file converter could not be loaded.'));
        };
        win.document.head.appendChild(script);
      });
    }

    // Save asked for inside the editor goes to the app, which writes the file on this computer.
    originalSave = editorApi.asc_Save.bind(editorApi);
    editorApi.asc_Save = (isAutoSave, ...rest) => {
      if (isAutoSave) return originalSave?.(isAutoSave, ...rest);
      options.onSaveRequest(false);
      return true;
    };
    win.addEventListener(
      'keydown',
      (e) => {
        if (!(e.ctrlKey || e.metaKey) || e.altKey || e.key.toLowerCase() !== 's') return;
        e.preventDefault();
        e.stopImmediatePropagation();
        options.onSaveRequest(e.shiftKey);
      },
      { capture: true },
    );

    // Saving here does not encrypt, so the editors must not offer "Encrypt with password".
    editorApi.isProtectionSupport = false;
    editorApi.onLicense({ type: 'license', license: {}, advancedApi: true });
    editorApi.onAuth({ type: 'auth', result: 1, licenseType: 3 });

    // The converter lives in the frame, so it needs the frame's own Uint8Array.
    const input = new win.Uint8Array(options.bytes);
    const converted = await withTimeout(
      (win.AscCommon.x2t as X2t).convertToBin(input, `document.${ext}`, ext),
      CONVERT_TIMEOUT_MS,
      'This file took too long to open.',
    );
    signal.throwIfAborted();
    editorApi.loadDocumentData(converted);
  };

  const editor = new DocsAPI.DocEditor(placeholder.id, {
    width: '100%',
    height: '100%',
    type: compact ? 'mobile' : 'desktop',
    documentType: DOCUMENT_TYPE[kind],
    document: {
      fileType: ext,
      key: placeholder.id,
      title: name,
      // Never fetched: the bytes go straight into the frame.
      url: `${OFFICE_BASE}blank/new.${ext}`,
      permissions: { edit: true, download: true, print: true, chat: false, protect: true },
    },
    editorConfig: {
      mode: 'edit',
      lang: language(),
      user: { id: 'local', name: 'You' },
      customization: {
        autosave: false,
        forcesave: false,
        chat: false,
        help: false,
        plugins: false,
        macros: false,
        macrosMode: 'disable',
        goback: false,
        feedback: false,
        suggestFeature: false,
        anonymous: { request: false },
        mobile: { forceView: false },
        // The file name is already in the Greek Office header above the editor.
        compactHeader: true,
        toolbarHideFileName: true,
        features: { featuresTips: false },
        uiTheme: 'theme-classic-light',
      },
    },
    events: {
      onAppReady: () => {
        boot().catch(failed);
      },
      onDocumentReady: () => ready(),
      onDocumentStateChange: (event: { data: boolean }) => {
        if (event.data) options.onChange();
      },
      onError: (event: { data?: { errorDescription?: string } }) => {
        const message = event.data?.errorDescription;
        if (message) options.onError(message);
      },
    },
  });

  let destroyed = false;
  const destroy = () => {
    if (destroyed) return;
    destroyed = true;
    try {
      editor.destroyEditor();
    } catch {
      /* the frame is removed below either way */
    }
    host.replaceChildren();
    api = null;
    frameWindow = null;
  };
  signal.addEventListener('abort', destroy, { once: true });

  try {
    await withTimeout(shown, BOOT_TIMEOUT_MS + CONVERT_TIMEOUT_MS, 'The file could not be opened in the editor.');
  } catch (error) {
    destroy();
    throw error;
  }

  const capture = async (): Promise<Uint8Array> => {
    const win = frameWindow;
    const editorApi = api;
    if (!win || !editorApi || !win.AscCommon.x2t) throw new Error('The editor is closed.');
    // A cell being typed in is not in the workbook until the cell editor closes.
    editorApi.asc_closeCellEditor?.();

    let onSaveError: ((id: number) => void) | null = null;
    try {
      return await withTimeout(
        new Promise<Uint8Array>((resolve, reject) => {
          onSaveError = (id) => {
            if (id === win.Asc.c_oAscError.ID.ConvertationSaveError) reject(new Error('The file could not be written.'));
          };
          editorApi.asc_registerCallback('asc_onError', onSaveError);
          const type = win.Asc.c_oAscFileType[ext.toUpperCase()];
          const options = new win.Asc.asc_CDownloadOptions(type as number);
          options.deliver = (data) => resolve(new Uint8Array(data as ArrayLike<number>).slice());
          editorApi.asc_DownloadAs(options);
          // Mark this exact state as saved, so the next edit reports a change again.
          originalSave?.(true);
        }),
        CONVERT_TIMEOUT_MS,
        'Saving took too long.',
      );
    } finally {
      if (onSaveError) editorApi.asc_unregisterCallback?.('asc_onError', onSaveError);
    }
  };

  // Saves run one at a time, so a failed conversion is reported to the save it belongs to.
  let queue: Promise<unknown> = Promise.resolve();
  const serialize = () => {
    const next = queue.then(capture, capture);
    queue = next.catch(() => undefined);
    return next;
  };

  const busy = () => !!api?.asc_getCellEditMode?.();

  return { serialize, busy, destroy };
}
