import { useEffect, useId, useRef, useState, type ReactNode } from 'react';
import { KIND_INFO, type DocKind } from '../lib/config';
import { useCompact } from '../lib/mobile';
import type { DocSession } from '../lib/session';
import { BackIcon } from './Ornaments';

function clock(ts: number): string {
  return new Date(ts).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
}

/** Its own ticking state, so the editor below never re-renders once a second. */
function AutosaveStatus({ session }: { session: DocSession }) {
  const [now, setNow] = useState(() => Date.now());
  useEffect(() => {
    const t = window.setInterval(() => setNow(Date.now()), 1000);
    return () => window.clearInterval(t);
  }, []);

  if (session.saving) return <span className="hdr__autosave">Saving…</span>;

  if (session.autosaveIssue === 'needs-permission') {
    return (
      <button type="button" className="hdr__chip-btn" onClick={() => void session.enableAutosave()}>
        Turn on autosave for this file
      </button>
    );
  }
  if (session.autosaveIssue === 'needs-location') {
    return (
      <button type="button" className="hdr__chip-btn" onClick={() => void session.enableAutosave()}>
        Choose where to autosave
      </button>
    );
  }
  if (session.autosaveIssue === 'unsupported') {
    return (
      <span className="hdr__autosave" title="Silent autosave needs Chrome or Edge">
        No autosave in this browser · press Save
      </span>
    );
  }

  // Nothing to save: a countdown would promise a save that will not happen.
  if (!session.dirty) {
    return (
      <span className="hdr__autosave">
        {session.lastSavedAt ? `All changes saved · ${clock(session.lastSavedAt)}` : 'Autosave on'}
      </span>
    );
  }

  const left = Math.max(0, session.nextAutosaveAt - now);
  const m = Math.floor(left / 60000);
  const s = Math.floor((left % 60000) / 1000)
    .toString()
    .padStart(2, '0');
  const last = session.lastSavedAt ? `Saved ${clock(session.lastSavedAt)} · ` : '';
  return (
    <span className="hdr__autosave">
      {last}autosave in {m}:{s}
    </span>
  );
}

interface Props {
  kind: DocKind;
  session: DocSession;
  onBack(): void;
  extraActions?: ReactNode;
}

/**
 * On a phone the header is one row (back, file name, Save, More); everything else, the
 * autosave status included, moves into the More menu so the document keeps the screen.
 */
export function EditorHeader({ kind, session, onBack, extraActions }: Props) {
  const info = KIND_INFO[kind];
  const compact = useCompact();
  const status = session.dirty ? 'Unsaved changes' : session.lastSavedAt ? 'All changes saved' : 'No changes';
  const saveAs = (
    <button type="button" className="btn btn--ghost-dark" onClick={() => void session.saveAs()} disabled={session.saving}>
      Save as…
    </button>
  );
  const save = (
    <button type="button" className={`btn btn--${kind}`} onClick={() => void session.save()} disabled={session.saving}>
      Save
    </button>
  );
  return (
    <header className={`hdr hdr--${kind} ${compact ? 'hdr--compact' : ''}`}>
      <div className="hdr__left">
        <button type="button" className="hdr__back" onClick={onBack} aria-label="Back to the Greek Office hub">
          <BackIcon />
          <span lang="el" className="hdr__back-label">
            ΓΡΑΦΕΙΟ
          </span>
        </button>
        <span className="hdr__divider" aria-hidden="true" />
        <span className="hdr__app">{info.app}</span>
        <span className="hdr__file" title={session.name}>
          {session.name}
        </span>
        <span className={`hdr__pill ${session.dirty ? 'hdr__pill--dirty' : ''}`} title={status}>
          <span className="hdr__dot" aria-hidden="true" />
          <span className="hdr__pill-text">{status}</span>
        </span>
      </div>
      <div className="hdr__right">
        {compact ? (
          <>
            {save}
            <MoreMenu label={`More ${info.app} actions`}>
              <div className="hdr__more-status">
                <AutosaveStatus session={session} />
              </div>
              {extraActions}
              {saveAs}
            </MoreMenu>
          </>
        ) : (
          <>
            <AutosaveStatus session={session} />
            {extraActions}
            {saveAs}
            {save}
          </>
        )}
      </div>
    </header>
  );
}

/**
 * The ⋯ menu of the compact header. A tap on any action in it closes it, as do Escape, a tap
 * outside, and the layout leaving the compact size.
 */
function MoreMenu({ label, children }: { label: string; children: ReactNode }) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  const panelId = useId();
  useEffect(() => {
    if (!open) return;
    const panel = ref.current?.querySelector<HTMLElement>('.hdr__more-panel');
    panel?.querySelector<HTMLElement>('button:not(:disabled)')?.focus({ preventScroll: true });
    const onDown = (e: PointerEvent) => {
      if (!ref.current?.contains(e.target as Node)) setOpen(false);
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key !== 'Escape') return;
      e.stopPropagation();
      setOpen(false);
      ref.current?.querySelector<HTMLElement>('.hdr__more-btn')?.focus();
    };
    window.addEventListener('pointerdown', onDown, true);
    window.addEventListener('keydown', onKey, true);
    return () => {
      window.removeEventListener('pointerdown', onDown, true);
      window.removeEventListener('keydown', onKey, true);
    };
  }, [open]);
  return (
    <div className="hdr__more" ref={ref}>
      <button
        type="button"
        className="hdr__more-btn"
        aria-label={label}
        title="More"
        aria-haspopup="true"
        aria-expanded={open}
        aria-controls={panelId}
        onClick={() => setOpen((o) => !o)}
      >
        <span aria-hidden="true">⋯</span>
      </button>
      <div
        id={panelId}
        className="hdr__more-panel"
        role="group"
        aria-label={label}
        hidden={!open}
        onClick={(e) => {
          // Run the action, then get out of the way (the autosave chip included).
          if ((e.target as HTMLElement).closest('button')) setOpen(false);
        }}
      >
        {children}
      </div>
    </div>
  );
}
