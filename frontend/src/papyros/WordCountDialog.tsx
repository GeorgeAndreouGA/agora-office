import { useEffect, useId, useRef } from 'react';
import type { WordStats } from './wordcount';

interface Props {
  /** The counts to show, or null while closed. */
  stats: (WordStats & { pages: number }) | null;
  onClose(): void;
}

const fmt = new Intl.NumberFormat('en-US');

/** Word's Word Count box: pages, words, characters and paragraphs. A native modal <dialog>. */
export function WordCountDialog({ stats, onClose }: Props) {
  const ref = useRef<HTMLDialogElement>(null);
  const uid = useId();

  useEffect(() => {
    const d = ref.current;
    if (!d) return;
    if (stats && !d.open) d.showModal();
    if (!stats && d.open) d.close();
  }, [stats]);

  const rows: [string, number][] = stats
    ? [
        ['Pages', stats.pages],
        ['Words', stats.words],
        ['Characters (no spaces)', stats.characters],
        ['Characters (with spaces)', stats.charactersWithSpaces],
        ['Paragraphs', stats.paragraphs],
      ]
    : [];
  return (
    <dialog
      ref={ref}
      className="confirm"
      aria-labelledby={`${uid}-title`}
      onCancel={(e) => {
        e.preventDefault();
        onClose();
      }}
    >
      <h2 id={`${uid}-title`}>Word Count</h2>
      <dl className="word-count">
        {rows.map(([label, n]) => (
          <div key={label} className="word-count__row">
            <dt>{label}</dt>
            <dd>{fmt.format(n)}</dd>
          </div>
        ))}
      </dl>
      <p className="word-count__note">Counts the main text. Text boxes, footnotes and endnotes are not included.</p>
      <div className="confirm__actions">
        <button type="button" className="btn btn--docx" onClick={onClose} autoFocus>
          Close
        </button>
      </div>
    </dialog>
  );
}
