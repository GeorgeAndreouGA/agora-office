import { useCallback, useEffect, useRef, useState } from 'react';
import { EditorHeader } from '../components/EditorHeader';
import { ConfirmDialog } from '../components/ConfirmDialog';
import { KIND_INFO } from '../lib/config';
import { COMPACT_QUERY } from '../lib/mobile';
import { useDocSession } from '../lib/session';
import { useToast } from '../lib/toast';
import type { EditorProps } from '../lib/types';
import { carryOverFonts } from './carryOver';
import { OFFICE_BASE, openEditor, type EditorFrame } from './frame';

async function blankDocument(kind: string): Promise<Uint8Array> {
  const response = await fetch(`${OFFICE_BASE}blank/new.${kind}`);
  if (!response.ok) throw new Error('The blank file could not be loaded.');
  return new Uint8Array(await response.arrayBuffer());
}

/** Word, Excel and PowerPoint: one Euro-Office editor frame under the Greek Office header. */
export default function OfficeEditor({ doc, onExit }: EditorProps) {
  const toast = useToast();
  const host = useRef<HTMLDivElement>(null);
  const frame = useRef<EditorFrame | null>(null);
  const [loading, setLoading] = useState(true);
  const [failure, setFailure] = useState<string | null>(null);
  const [leaving, setLeaving] = useState(false);
  // What the hub has to say about this file (a converted PDF, or content that cannot be kept).
  const [notice, setNotice] = useState(doc.notice ?? '');

  const serialize = useCallback(async () => {
    if (!frame.current) throw new Error('The editor is still opening.');
    return carryOverFonts(doc.bytes, await frame.current.serialize(), doc.kind);
  }, [doc]);

  const session = useDocSession({
    kind: doc.kind,
    initialName: doc.name,
    initialHandle: doc.handle,
    serialize,
    isBusy: () => !!frame.current?.busy(),
    onSaved: (how) => {
      if (how !== 'autosave') toast.show('Saved.');
    },
  });
  const sessionRef = useRef(session);
  sessionRef.current = session;

  useEffect(() => {
    const element = host.current;
    if (!element) return;
    const controller = new AbortController();
    // Chosen once: the editor is not rebuilt when the window is resized or a phone is turned.
    const compact = window.matchMedia(COMPACT_QUERY).matches;
    setLoading(true);
    setFailure(null);
    (async () => {
      const bytes = doc.bytes ?? (await blankDocument(doc.kind));
      const opened = await openEditor(
        element,
        {
          kind: doc.kind,
          name: sessionRef.current.name,
          bytes,
          compact,
          onChange: () => sessionRef.current.markDirty(),
          onSaveRequest: (saveAs) => void (saveAs ? sessionRef.current.saveAs() : sessionRef.current.save()),
          onError: (message) => toast.show(message, 'error'),
        },
        controller.signal,
      );
      frame.current = opened;
      setLoading(false);
    })().catch((error: unknown) => {
      if (controller.signal.aborted) return;
      console.error(error);
      setFailure(error instanceof Error ? error.message : 'The file could not be opened.');
      setLoading(false);
    });
    return () => {
      controller.abort();
      frame.current = null;
    };
  }, [doc, toast]);

  const back = useCallback(() => {
    if (sessionRef.current.dirty) setLeaving(true);
    else onExit();
  }, [onExit]);

  const info = KIND_INFO[doc.kind];
  return (
    <div className="editor-shell">
      <EditorHeader kind={doc.kind} session={session} onBack={back} />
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
      <div className="editor-body">
        <div ref={host} className="office-host" />
        {loading && (
          <div className="loading loading--overlay" role="status">
            <span className="loading__mark" aria-hidden="true" />
            <span>Opening {info.app}…</span>
          </div>
        )}
        {failure && (
          <div className="editor-failure" role="alert">
            <p>{failure}</p>
            <button type="button" className={`btn btn--${doc.kind}`} onClick={onExit}>
              Back to the hub
            </button>
          </div>
        )}
      </div>
      <ConfirmDialog
        open={leaving}
        title="Leave without saving?"
        body="Your changes live only in this tab and will be lost."
        confirmLabel="Leave without saving"
        cancelLabel="Keep editing"
        onConfirm={onExit}
        onCancel={() => setLeaving(false)}
      />
    </div>
  );
}
