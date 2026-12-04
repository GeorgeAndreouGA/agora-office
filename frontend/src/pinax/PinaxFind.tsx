/**
 * Find and Replace for Pinax (Ctrl+F / Ctrl+H), as PowerPoint's: every slide's text, table cells,
 * grouped shapes and speaker notes. Find next goes to the slide and selects the object. Replace
 * All is one Undo step.
 */
import { useEffect, useId, useRef, useState } from 'react';
import { findAll, replaceHits, type Hit } from './find';
import type { Slide } from './model';

interface Props {
  open: boolean;
  slides: readonly Slide[];
  /** The slide shown now, where Find next starts. */
  current: number;
  onClose(): void;
  onGo(hit: Hit): void;
  onReplace(next: Slide[], count: number): void;
}

const same = (a: Hit, b: Hit) => a.slide === b.slide && a.el === b.el && a.para === b.para && a.start === b.start && String(a.cell) === String(b.cell) && a.path.join() === b.path.join();

export function PinaxFind({ open, slides, current, onClose, onGo, onReplace }: Props) {
  const uid = useId();
  const findRef = useRef<HTMLInputElement>(null);
  const [query, setQuery] = useState('');
  const [replacement, setReplacement] = useState('');
  const [matchCase, setMatchCase] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [at, setAt] = useState<Hit | null>(null);
  const [status, setStatus] = useState('');

  useEffect(() => {
    if (!open) return;
    requestAnimationFrame(() => {
      findRef.current?.focus();
      findRef.current?.select();
    });
  }, [open]);

  const opts = { matchCase, wholeWord };
  const hits = open && query ? findAll(slides, query, opts) : [];
  const index = at ? hits.findIndex((h) => same(h, at)) : -1;

  // A new search starts over.
  useEffect(() => {
    setAt(null);
    setStatus('');
  }, [query, matchCase, wholeWord]);

  const go = (step: 1 | -1) => {
    if (!hits.length) {
      setStatus(query ? 'No matches' : '');
      return;
    }
    let next: number;
    if (index >= 0) next = (index + step + hits.length) % hits.length;
    else if (step === 1) {
      next = hits.findIndex((h) => h.slide >= current);
      if (next < 0) next = 0;
    } else {
      next = hits.length - 1 - [...hits].reverse().findIndex((h) => h.slide <= current);
      if (next >= hits.length) next = hits.length - 1;
    }
    setAt(hits[next]);
    setStatus('');
    onGo(hits[next]);
  };

  const replaceOne = () => {
    if (!hits.length) {
      setStatus('No matches');
      return;
    }
    if (index < 0) {
      go(1);
      return;
    }
    const next = replaceHits(slides, [hits[index]], replacement);
    onReplace(next, 1);
    const rest = findAll(next, query, opts);
    if (!rest.length) {
      setAt(null);
      setStatus('All done.');
      return;
    }
    // The next match after the one just replaced (the same position, now that it is gone).
    const k = Math.min(index, rest.length - 1);
    const pick = replacement.length && same(rest[k], hits[index]) ? (k + 1) % rest.length : k;
    setAt(rest[pick]);
    onGo(rest[pick]);
  };

  const replaceAll = () => {
    if (!hits.length) {
      setStatus('No matches');
      return;
    }
    onReplace(replaceHits(slides, hits, replacement), hits.length);
    setAt(null);
    setStatus(`Replaced ${hits.length} ${hits.length === 1 ? 'match' : 'matches'}.`);
  };

  if (!open) return null;
  const where = index >= 0 ? ` · slide ${hits[index].slide + 1}${hits[index].el === null ? ' notes' : ''}` : '';
  const count = query && hits.length ? `${index >= 0 ? `${index + 1} of ` : ''}${hits.length} ${hits.length === 1 ? 'match' : 'matches'}${where}` : query ? 'No matches' : '';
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
        <button type="button" className="btn btn--pptx" onClick={replaceAll} disabled={!query}>
          Replace all
        </button>
      </div>
    </div>
  );
}
