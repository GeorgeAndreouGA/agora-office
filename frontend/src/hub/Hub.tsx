import { useCallback, useEffect, useRef, useState } from 'react';
import {
  AbacusIcon,
  ClockIcon,
  DropIcon,
  Meander,
  MemoryIcon,
  Pediment,
  PinaxIcon,
  ScrollIcon,
  ShieldIcon,
} from '../components/Ornaments';
import { type DocKind } from '../lib/config';
import { preloadEditor } from '../lib/editors';
import { canWriteInPlace, fileFromDrop, pickFile, pickPdf, type PickedFile } from '../lib/fileAccess';
import { extensionOf, GateError, gateFile, gatePdf } from '../lib/fileGate';
import { useToast } from '../lib/toast';
import type { OpenedDoc } from '../lib/types';

interface Props {
  onOpen(doc: OpenedDoc): void;
}


export function Hub({ onOpen }: Props) {
  const toast = useToast();
  const [busy, setBusy] = useState(false);
  const [dragging, setDragging] = useState(false);
  const [converting, setConverting] = useState<string | null>(null);
  const dragDepth = useRef(0);
  // State is stale inside the long-lived drop listener, so overlap is guarded with a ref.
  const busyRef = useRef(false);

  /** A PDF becomes a new Word document in Papyros. The PDF itself is never written to. */
  const convert = useCallback(
    async (picked: PickedFile | null) => {
      if (!picked || busyRef.current) return;
      busyRef.current = true;
      setBusy(true);
      setConverting('Reading the PDF…');
      preloadEditor('docx');
      try {
        const pdf = await gatePdf(picked.file);
        let mod: typeof import('../pdfImport');
        try {
          mod = await import('../pdfImport');
        } catch {
          throw new GateError('The PDF converter could not be loaded. Check the connection and try again.');
        }
        try {
          const result = await mod.convertPdf(pdf.bytes, pdf.name, (done, total) =>
            setConverting(`Converting page ${done} of ${total}…`),
          );
          onOpen({ kind: 'docx', name: result.name, bytes: result.bytes, handle: null, notice: result.notice });
        } catch (err) {
          if (err instanceof mod.PdfImportError) throw new GateError(err.message);
          throw err;
        }
      } catch (err) {
        toast.show(err instanceof GateError ? err.message : 'That PDF could not be converted.', 'error');
      } finally {
        busyRef.current = false;
        setBusy(false);
        setConverting(null);
      }
    },
    [onOpen, toast],
  );

  const admit = useCallback(
    async (picked: PickedFile | null, expected?: DocKind) => {
      if (!picked || busyRef.current) return;
      if (!expected && extensionOf(picked.file.name) === '.pdf') {
        await convert(picked);
        return;
      }
      busyRef.current = true;
      setBusy(true);
      try {
        const gated = await gateFile(picked.file, expected);
        if (gated.lossyParts.length) {
          // Never write over the original silently: it would lose these parts. Saving goes to a new file.
          const list = gated.lossyParts.join(', ');
          onOpen({
            kind: gated.kind,
            name: gated.name.replace(/\.xlsx$/i, ' (edited).xlsx'),
            bytes: gated.bytes,
            handle: null,
            notice:
              `This workbook contains ${list}, which Abakion may not keep. Your original file will not be ` +
              'overwritten: Save and autosave write to a new file you choose.',
          });
          return;
        }
        onOpen({ kind: gated.kind, name: gated.name, bytes: gated.bytes, handle: picked.handle });
      } catch (err) {
        toast.show(err instanceof GateError ? err.message : 'That file could not be opened.', 'error');
      } finally {
        busyRef.current = false;
        setBusy(false);
      }
    },
    [onOpen, toast, convert],
  );

  const openPdf = useCallback(async () => {
    preloadEditor('docx');
    try {
      await convert(await pickPdf());
    } catch {
      toast.show('The file picker could not be opened.', 'error');
    }
  }, [convert, toast]);

  const openKind = useCallback(
    async (kind: DocKind) => {
      preloadEditor(kind);
      try {
        await admit(await pickFile([kind]), kind);
      } catch {
        toast.show('The file picker could not be opened.', 'error');
      }
    },
    [admit, toast],
  );

  const newDoc = useCallback(
    (kind: DocKind) => {
      onOpen({
        kind,
        name: kind === 'docx' ? 'Untitled document.docx' : kind === 'xlsx' ? 'Untitled workbook.xlsx' : 'Untitled presentation.pptx',
        bytes: null,
        handle: null,
      });
    },
    [onOpen],
  );

  // The whole page is a drop target.
  useEffect(() => {
    const hasFiles = (e: DragEvent) => !!e.dataTransfer && Array.from(e.dataTransfer.types).includes('Files');
    const onEnter = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      dragDepth.current += 1;
      setDragging(true);
    };
    const onOver = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    };
    const onLeave = () => {
      dragDepth.current = Math.max(0, dragDepth.current - 1);
      if (dragDepth.current === 0) setDragging(false);
    };
    const onDrop = (e: DragEvent) => {
      if (!hasFiles(e) || !e.dataTransfer) return;
      e.preventDefault();
      dragDepth.current = 0;
      setDragging(false);
      if (busyRef.current) return;
      if (e.dataTransfer.items.length > 1) {
        toast.show('Drop one file at a time.', 'error');
        return;
      }
      void fileFromDrop(e.dataTransfer).then((picked) => admit(picked));
    };
    window.addEventListener('dragenter', onEnter);
    window.addEventListener('dragover', onOver);
    window.addEventListener('dragleave', onLeave);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragenter', onEnter);
      window.removeEventListener('dragover', onOver);
      window.removeEventListener('dragleave', onLeave);
      window.removeEventListener('drop', onDrop);
    };
  }, [admit, toast]);

  return (
    <div className={`hub ${dragging ? 'hub--dragging' : ''}`} aria-busy={busy}>
      {converting && (
        <div className="print-progress hub__progress" role="status">
          {converting}
        </div>
      )}
      <header className="hub__top">
        <div className="brand">
          <span className="brand__greek" lang="el">
            ΕΛΛΗΝΙΚΟ ΓΡΑΦΕΙΟ
          </span>
          <span className="brand__latin">GREEK OFFICE</span>
        </div>
        <span className="hub__status">
          <span className="hub__status-dot" aria-hidden="true" />
          Local · held in memory only
        </span>
      </header>
      <Meander />

      <main className="hub__main">
        <section className="hero">
          <p className="hero__eyebrow">CHOOSE YOUR INSTRUMENT</p>
          <h1 className="hero__title">Enter the Greek Office</h1>
          <p className="hero__lede">
            Edit Word, Excel and PowerPoint files right here in your browser. Nothing is uploaded. Close or reload the
            tab and the file is gone unless you saved it.
          </p>
        </section>

        <section className="cards">
          <article
            className="card card--docx"
            onMouseEnter={() => preloadEditor('docx')}
            onFocus={() => preloadEditor('docx')}
          >
            <Pediment tone="terracotta" />
            <div className="card__head">
              <div className="card__seal">
                <ScrollIcon />
              </div>
              <div>
                <h2 className="card__title">Papyros</h2>
                <span className="card__sub">
                  <span lang="el">Πάπυρος</span> · Word documents
                </span>
              </div>
            </div>
            <p className="card__text">
              Write .docx files with styles, tables, pictures, charts, equations, comments and tracked changes, saved
              back as a real Word file. A PDF can be turned into a Word document you can edit.
            </p>
            <div className="card__actions">
              <button type="button" className="btn btn--docx btn--lg" disabled={busy} onClick={() => void openKind('docx')}>
                Open .docx
              </button>
              <button type="button" className="btn btn--outline-docx btn--lg" disabled={busy} onClick={() => newDoc('docx')}>
                New document
              </button>
              <button
                type="button"
                className="btn btn--outline-docx btn--lg"
                disabled={busy}
                onClick={() => void openPdf()}
                title="Convert a PDF to an editable Word document"
              >
                PDF to Word
              </button>
            </div>
          </article>

          <article
            className="card card--xlsx"
            onMouseEnter={() => preloadEditor('xlsx')}
            onFocus={() => preloadEditor('xlsx')}
          >
            <Pediment tone="olive" />
            <div className="card__head">
              <div className="card__seal">
                <AbacusIcon />
              </div>
              <div>
                <h2 className="card__title">Abakion</h2>
                <span className="card__sub">
                  <span lang="el">Ἀβάκιον</span> · Excel workbooks
                </span>
              </div>
            </div>
            <p className="card__text">
              Calculate in .xlsx files with formulas, charts, pivot tables, filters, conditional formatting and data
              validation, saved back as a real Excel file.
            </p>
            <div className="card__actions">
              <button type="button" className="btn btn--xlsx btn--lg" disabled={busy} onClick={() => void openKind('xlsx')}>
                Open .xlsx
              </button>
              <button type="button" className="btn btn--outline-xlsx btn--lg" disabled={busy} onClick={() => newDoc('xlsx')}>
                New workbook
              </button>
            </div>
          </article>

          <article
            className="card card--pptx"
            onMouseEnter={() => preloadEditor('pptx')}
            onFocus={() => preloadEditor('pptx')}
          >
            <Pediment tone="aegean" />
            <div className="card__head">
              <div className="card__seal">
                <PinaxIcon />
              </div>
              <div>
                <h2 className="card__title">Pinax</h2>
                <span className="card__sub">
                  <span lang="el">Πίναξ</span> · PowerPoint presentations
                </span>
              </div>
            </div>
            <p className="card__text">
              Build and present .pptx slides with shapes, pictures, tables, charts, transitions, animations and speaker
              notes, saved back as a real PowerPoint file.
            </p>
            <div className="card__actions">
              <button type="button" className="btn btn--pptx btn--lg" disabled={busy} onClick={() => void openKind('pptx')}>
                Open .pptx
              </button>
              <button type="button" className="btn btn--outline-pptx btn--lg" disabled={busy} onClick={() => newDoc('pptx')}>
                New presentation
              </button>
            </div>
          </article>
        </section>

        <section className="drop" aria-label="Drop a file">
          <DropIcon />
          <p className="drop__title">
            {dragging ? 'Release to open' : 'Drop a .docx, .xlsx, .pptx or .pdf anywhere on this page'}
          </p>
          <p className="drop__hint">
            Word (.docx), Excel (.xlsx) and PowerPoint (.pptx) files open as they are; a PDF is converted to a Word
            document you can edit. Macro files and password-protected files are refused.
          </p>
        </section>

        <section className="facts">
          <div className="fact">
            <MemoryIcon />
            <div>
              <h3>Memory only</h3>
              <p>Your file lives in this tab. Reloading clears it, so you are warned before leaving with unsaved work.</p>
            </div>
          </div>
          <div className="fact">
            <ClockIcon />
            <div>
              <h3>Autosave · 5 min</h3>
              <p>
                {canWriteInPlace
                  ? 'Writes back to the original file on your computer every five minutes.'
                  : 'This browser cannot write to files silently. Use Chrome or Edge for autosave; Save still downloads a copy.'}
              </p>
            </div>
          </div>
          <div className="fact">
            <ShieldIcon />
            <div>
              <h3>Checked at the gate</h3>
              <p>Every file is inspected before opening. Macros never run and nothing is sent to a server.</p>
            </div>
          </div>
        </section>
      </main>

      <Meander />
      <footer className="hub__foot">
        <span>Greek Office · runs entirely in your browser</span>
        <span>Ctrl+S save · Ctrl+Shift+S save as</span>
        {/* The AGPL asks that everyone using the app over a network can get its source. */}
        <span className="hub__legal">
          Free software under the{' '}
          <a href="./LICENSE" target="_blank" rel="noreferrer">
            AGPL-3.0
          </a>{' '}
          ·{' '}
          <a href="https://github.com/GeorgeAndreouGA/agora-office" target="_blank" rel="noreferrer">
            Source code
          </a>{' '}
          · Editors by{' '}
          <a href="https://github.com/Euro-Office" target="_blank" rel="noreferrer">
            Euro-Office
          </a>
          , based on ONLYOFFICE ·{' '}
          <a href="./NOTICE" target="_blank" rel="noreferrer">
            Notices
          </a>
        </span>
      </footer>
    </div>
  );
}
