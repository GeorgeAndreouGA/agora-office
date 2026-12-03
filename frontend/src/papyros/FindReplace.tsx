/**
 * Find and Replace (Ctrl+H), as in Word: find next/previous, replace one, replace all, with
 * Match case and Find whole words only. Non-modal, so the document stays usable behind it.
 * Searching and replacing go through the editor's own search and replace commands, so Undo
 * (Ctrl+Z) reverts them.
 */
import { useCallback, useEffect, useId, useRef, useState } from 'react';
import type { DocxEditorRef } from '@docx-editor.dev/react';

type Match = Parameters<NonNullable<ReturnType<DocxEditorRef['getEditor']>>['selectMatch']>[0];

interface Props {
  open: boolean;
  editorRef: React.RefObject<DocxEditorRef | null>;
  /** Text to search for when the panel opens (the selection); empty keeps the last search. */
  initialQuery?: string;
  onClose(): void;
  onReplaced(count: number): void;
}

export function FindReplace({ open, editorRef, initialQuery = '', onClose, onReplaced }: Props) {
  const uid = useId();
  const findRef = useRef<HTMLInputElement>(null);
  const [query, setQuery] = useState(initialQuery);
  const [replacement, setReplacement] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [matches, setMatches] = useState<readonly Match[]>([]);
  const [index, setIndex] = useState(-1);
  const [status, setStatus] = useState('');

  useEffect(() => {
    if (!open) return;
    if (initialQuery) setQuery(initialQuery);
    requestAnimationFrame(() => {
      findRef.current?.focus();
      findRef.current?.select();
    });
  }, [open, initialQuery]);

  const search = useCallback((): readonly Match[] => {
    const editor = editorRef.current?.getEditor();
    if (!editor || !query) {
      setMatches([]);
      setIndex(-1);
      return [];
    }
    const found = editor.findMatches(query, { matchCase, wholeWord });
    setMatches(found);
    return found;
  }, [editorRef, query, matchCase, wholeWord]);

  // Recount as the query or options change.
  useEffect(() => {
    if (!open) return;
    const found = search();
    setIndex(-1);
    setStatus(query ? (found.length ? '' : 'No matches') : '');
  }, [open, query, matchCase, wholeWord, search]);

  const go = (step: 1 | -1) => {
    const editor = editorRef.current?.getEditor();
    const found = search();
    if (!editor || !found.length) {
      setStatus(query ? 'No matches' : '');
      return;
    }
    const next = index < 0 ? (step === 1 ? 0 : found.length - 1) : (index + step + found.length) % found.length;
    editor.selectMatch(found[next]);
    setIndex(next);
    setStatus('');
  };

  const replaceOne = () => {
    const editor = editorRef.current?.getEditor();
    const found = search();
    if (!editor || !found.length) {
      setStatus('No matches');
      return;
    }
    // Word replaces the selected match, or finds the first one when none is selected yet.
    if (index < 0 || index >= found.length) {
      editor.selectMatch(found[0]);
      setIndex(0);
      return;
    }
    const r = editor.exec({ type: 'replaceMatch', match: found[index], text: replacement });
    if (!r.ok) {
      setStatus('That match could not be replaced.');
      return;
    }
    onReplaced(1);
    const rest = search();
    if (!rest.length) {
      setIndex(-1);
      setStatus('All done.');
      return;
    }
    const at = Math.min(index, rest.length - 1);
    editor.selectMatch(rest[at]);
    setIndex(at);
  };

  const replaceAll = () => {
    const editor = editorRef.current?.getEditor();
    const found = search();
    if (!editor || !found.length) {
      setStatus('No matches');
      return;
    }
    // Last to first, so each replacement leaves the offsets of the ones before it valid. One
    // history group makes the whole Replace All a single Undo step where the editor allows it.
    const group = editor.beginHistoryGroup();
    let grouped = true;
    let done = 0;
    try {
      for (const m of [...found].reverse()) {
        const cmd = { type: 'replaceMatch', match: m, text: replacement } as const;
        let r = grouped ? editor.exec(cmd, { historyGroup: group }) : editor.exec(cmd);
        if (!r.ok && grouped && r.code === 'unsupported') {
          grouped = false;
          r = editor.exec(cmd);
        }
        if (r.ok) done++;
      }
    } finally {
      group.end();
    }
    search();
    setIndex(-1);
    if (!done) {
      setStatus('Nothing could be replaced.');
      return;
    }
    const skipped = found.length - done;
    setStatus(
      `Replaced ${done} ${done === 1 ? 'match' : 'matches'}.` +
        (skipped ? ` ${skipped} could not be replaced (protected or read-only text).` : ''),
    );
    onReplaced(done);
  };

  if (!open) return null;
  const count = query ? (matches.length ? `${index >= 0 ? `${index + 1} of ` : ''}${matches.length} ${matches.length === 1 ? 'match' : 'matches'}` : '') : '';
  return (
    <div
      className="find-replace"
      role="dialog"
      aria-labelledby={`${uid}-title`}
      onKeyDown={(e) => {
        if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          onClose();
        }
      }}
    >
      <div className="find-replace__head">
        <h2 id={`${uid}-title`}>Find and Replace</h2>
        <button type="button" className="find-replace__close" onClick={onClose} aria-label="Close Find and Replace">
          ×
        </button>
      </div>
      <label htmlFor={`${uid}-find`}>Find what</label>
      <input
        id={`${uid}-find`}
        ref={findRef}
        value={query}
        onChange={(e) => setQuery(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            go(e.shiftKey ? -1 : 1);
          }
        }}
        autoComplete="off"
        spellCheck={false}
      />
      <label htmlFor={`${uid}-replace`}>Replace with</label>
      <input
        id={`${uid}-replace`}
        value={replacement}
        onChange={(e) => setReplacement(e.target.value)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') {
            e.preventDefault();
            replaceOne();
          }
        }}
        autoComplete="off"
        spellCheck={false}
      />
      <div className="find-replace__options">
        <label>
          <input type="checkbox" checked={matchCase} onChange={(e) => setMatchCase(e.target.checked)} /> Match case
        </label>
        <label>
          <input type="checkbox" checked={wholeWord} onChange={(e) => setWholeWord(e.target.checked)} /> Find whole words only
        </label>
      </div>
      <p className="find-replace__status" role="status" aria-live="polite">
        {status || count}
      </p>
      <div className="find-replace__actions">
        <button type="button" className="btn btn--outline" onClick={() => go(-1)} disabled={!query}>
          Previous
        </button>
        <button type="button" className="btn btn--outline" onClick={() => go(1)} disabled={!query}>
          Find next
        </button>
        <button type="button" className="btn btn--outline" onClick={replaceOne} disabled={!query}>
          Replace
        </button>
        <button type="button" className="btn btn--docx" onClick={replaceAll} disabled={!query}>
          Replace all
        </button>
      </div>
    </div>
  );
}
