/**
 * Papyros: the Word editor. Built on @docx-editor.dev (Apache-2.0, free packages only).
 * Parsing, editing and saving all happen in this tab; the document is never uploaded.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { DocxEditor, useFonts, type DocxEditorRef } from '@docx-editor.dev/react';
import '@docx-editor.dev/core/styles/editor.css';
import './papyros.css';
import { ConfirmDialog } from '../components/ConfirmDialog';
import { EditorHeader } from '../components/EditorHeader';
import { choosePdfTarget } from '../lib/fileAccess';
import { useCompact } from '../lib/mobile';
import { useDocSession } from '../lib/session';
import { useToast } from '../lib/toast';
import type { EditorProps } from '../lib/types';
import { DeletePageDialog } from './DeletePageDialog';
import { FindReplace } from './FindReplace';
import { WordCountDialog } from './WordCountDialog';
import { countDocx, type WordStats } from './wordcount';
import { papyrosFonts } from './fonts';
import { printDocument } from './print';
import { quarantine } from './quarantine';

// The packaged Export and Print rows need a server-side PDF converter (a paid add-on).
// Papyros prints in the browser instead (header button / Ctrl+P), so those rows are hidden.
// Open is hidden too: files come in through the Greek Office gate.
const FILE_MENU_OVERRIDES = (
  <DocxEditor.Menu.File preset={false}>
    <DocxEditor.Menu.Save />
    <DocxEditor.Menu.Separator />
    <DocxEditor.Menu.PageSetup />
  </DocxEditor.Menu.File>
);

// On a phone the page shrinks to the screen width (down to 30%) instead of scrolling sideways.
const PHONE_ZOOM = { type: 'fit', fit: 'pageWidth', minZoom: 0.3, maxZoom: 1 } as const;

export default function Papyros({ doc, onExit }: EditorProps) {
  const toast = useToast();
  const compact = useCompact();
  const editorRef = useRef<DocxEditorRef>(null);
  // Packaged substitutes, plus the shared font map for every family they do not cover.
  const fontResolver = useMemo(() => papyrosFonts(), []);
  const fonts = useFonts(fontResolver);
  const [confirmLeave, setConfirmLeave] = useState(false);
  const [printing, setPrinting] = useState<string | null>(null);
  const [pageDialog, setPageDialog] = useState<{ current: number; total: number } | null>(null);
  const [marks, setMarks] = useState(false);
  const [findOpen, setFindOpen] = useState(false);
  const [findSeed, setFindSeed] = useState('');
  const [wordCount, setWordCount] = useState<(WordStats & { pages: number }) | null>(null);
  const bodyRef = useRef<HTMLDivElement>(null);

  // Damaged side parts the editor would refuse are set aside here and put back on every save.
  const held = useMemo(() => (doc.bytes ? quarantine(doc.bytes) : null), [doc.bytes]);
  // A stable source: a new array identity would make the editor reload the document.
  const source = useMemo(() => held?.bytes ?? ('blank' as const), [held]);
  // What the hub has to say about this document (a converted PDF), then any set-aside parts.
  const [notice, setNotice] = useState(() =>
    [
      doc.notice ?? '',
      held?.parts.length
        ? `Part of this file (${held.parts.join(', ')}) is damaged, so Papyros set it aside. ` +
          'It is put back unchanged every time you save.'
        : '',
    ]
      .filter(Boolean)
      .join(' '),
  );

  // Set when the editor refuses to open the file: there is no document, so Save must not pretend.
  const openFailedRef = useRef(false);

  /** The editor's own bytes, without the set-aside parts (what the PDF builder can open). */
  const serializeEditor = useCallback(async () => {
    if (openFailedRef.current) throw new Error('this file did not open, so there is nothing to save.');
    let buf: ArrayBuffer | null | undefined;
    try {
      buf = await editorRef.current?.save();
    } catch (err) {
      throw new Error(saveFailureMessage(err));
    }
    if (!buf) throw new Error('the document is still opening. Try again in a moment.');
    return new Uint8Array(buf);
  }, []);

  /** The file to save: the editor's bytes with the set-aside parts put back. */
  const serialize = useCallback(async () => {
    const bytes = await serializeEditor();
    return held ? held.restore(bytes) : bytes;
  }, [held, serializeEditor]);

  const session = useDocSession({
    kind: 'docx',
    initialName: doc.name,
    initialHandle: doc.handle,
    serialize,
    onSaved: (how) => toast.show(how === 'autosave' ? 'Autosaved.' : 'Saved.', 'success'),
  });

  const title = session.name.replace(/\.docx$/i, '');
  const menu = useMemo(
    () => ({ reportIssue: false, onSave: () => void session.save(), children: FILE_MENU_OVERRIDES }),
    [session.save],
  );

  const print = useCallback(async () => {
    const root = bodyRef.current;
    if (!root || printing) return;
    setPrinting('Preparing pages…');
    try {
      await printDocument(root, (done, total) => setPrinting(`Preparing page ${done} of ${total}…`));
    } catch (err) {
      toast.show(`Could not print: ${(err as Error).message}`, 'error');
    } finally {
      setPrinting(null);
    }
  }, [printing, toast]);

  // One-click PDF, built in this tab from the editor's own layout (papyros/docxPdf.ts).
  const downloadPdf = useCallback(async () => {
    if (printing) return;
    let target;
    try {
      target = await choosePdfTarget(title);
    } catch (err) {
      toast.show(`Could not save the PDF: ${(err as Error).message}`, 'error');
      return;
    }
    if (!target) return;
    setPrinting('Building PDF…');
    try {
      const bytes = await serializeEditor();
      const { docxToPdf, pdfSavedMessage } = await import('./docxPdf');
      const result = await docxToPdf(bytes, {
        title,
        onProgress: (done, total) => setPrinting(`Building PDF: page ${done} of ${total}…`),
      });
      await target.write(result.pdf);
      toast.show(pdfSavedMessage(result.simplified), result.simplified.length ? 'info' : 'success');
    } catch (err) {
      await target.discard();
      toast.show(`Could not build the PDF: ${(err as Error).message}`, 'error');
    } finally {
      setPrinting(null);
    }
  }, [printing, serializeEditor, title, toast]);

  // Delete page: Word has no page objects, so this removes what makes the page (papyros/deletePage.ts).
  const openDeletePage = useCallback(() => {
    const editor = editorRef.current?.getEditor();
    if (!editor) return;
    const total = editor.getTotalPages();
    if (!total) return;
    setPageDialog({ current: Math.min(Math.max(editor.getCurrentPage('caret') || 1, 1), total), total });
  }, []);

  const confirmDeletePage = useCallback(
    async (page: number) => {
      setPageDialog(null);
      const editor = editorRef.current?.getEditor();
      const root = bodyRef.current;
      if (!editor || !root || printing) return;
      setPrinting(`Deleting page ${page}…`);
      try {
        const { deletePage } = await import('./deletePage');
        const result = await deletePage(editor, root, page);
        toast.show(result.message, result.deleted ? 'success' : result.changed ? 'info' : 'error');
      } catch (err) {
        toast.show(`Page ${page} was not deleted: ${(err as Error).message}`, 'error');
      } finally {
        setPrinting(null);
        editorRef.current?.focus();
      }
    },
    [printing, toast],
  );

  // ¶ shows paragraph marks and breaks, which is what makes an empty page visible.
  const toggleMarks = useCallback(() => {
    const r = editorRef.current?.exec({ type: 'toggleParagraphMarks' });
    if (r?.ok) setMarks((m) => !m);
  }, []);

  /** Opens Find and Replace, seeded with the selected text when it is short and on one line. */
  const openFind = useCallback(() => {
    const sel = window.getSelection()?.toString() ?? '';
    setFindSeed(sel && sel.length <= 255 && !/[\r\n]/.test(sel) ? sel : '');
    setFindOpen(true);
  }, []);

  const openWordCount = useCallback(async () => {
    try {
      const bytes = await serializeEditor();
      const pages = editorRef.current?.getEditor()?.getTotalPages() ?? 1;
      setWordCount({ ...countDocx(bytes), pages: Math.max(1, pages) });
    } catch (err) {
      toast.show(`Could not count the words: ${err instanceof Error ? err.message : String(err)}`, 'error');
    }
  }, [serializeEditor, toast]);

  // Ctrl/Cmd+P prints through Papyros (the packaged shortcut needs the paid converter).
  // Ctrl/Cmd+H opens Find and Replace, and Ctrl+Shift+G the word count, as in Word.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
      const k = e.key.toLowerCase();
      if (!e.shiftKey && k === 'p') {
        e.preventDefault();
        e.stopPropagation();
        void print();
      } else if (!e.shiftKey && k === 'h') {
        e.preventDefault();
        e.stopPropagation();
        openFind();
      } else if (e.shiftKey && k === 'g') {
        e.preventDefault();
        e.stopPropagation();
        void openWordCount();
      }
    };
    window.addEventListener('keydown', onKey, { capture: true });
    return () => window.removeEventListener('keydown', onKey, { capture: true });
  }, [print, openFind, openWordCount]);

  const back = () => (session.dirty ? setConfirmLeave(true) : onExit());

  // A file the editor refuses to open leaves an empty page behind its dialog. Closing the dialog
  // goes back to the hub with the reason, instead of leaving an editor whose Save has nothing to save.
  const openFailure = useMemo(
    () => ({
      title: 'This document could not be opened',
      // The dialog asks for its message as soon as the open is refused: the earliest point we hear
      // of it, so that is also where Ctrl+S learns there is no document behind the dialog.
      message: (failure: { code: string }) => {
        openFailedRef.current = true;
        return openFailureMessage(failure.code);
      },
      closeLabel: 'Back to the Greek Office',
      onDismiss: (failure: { code: string }) => {
        toast.show(`The document was not opened (${failure.code}). Nothing was changed.`, 'error');
        onExit();
      },
    }),
    [onExit, toast],
  );

  return (
    <div className="editor-shell">
      <EditorHeader
        kind="docx"
        session={session}
        onBack={back}
        extraActions={
          <>
            <button
              type="button"
              className={`btn btn--ghost-dark ${marks ? 'btn--pressed' : ''}`}
              onClick={toggleMarks}
              aria-pressed={marks}
              title="Show paragraph marks and breaks"
              aria-label="Show paragraph marks and breaks"
            >
              ¶
            </button>
            <button type="button" className="btn btn--ghost-dark" onClick={openFind} title="Find and Replace (Ctrl+H)">
              Find &amp; Replace
            </button>
            <button
              type="button"
              className="btn btn--ghost-dark"
              onClick={() => void openWordCount()}
              title="Word Count (Ctrl+Shift+G)"
            >
              Word count
            </button>
            <button type="button" className="btn btn--ghost-dark" onClick={openDeletePage} disabled={!!printing}>
              Delete page
            </button>
            <button type="button" className="btn btn--ghost-dark" onClick={() => void print()} disabled={!!printing}>
              Print
            </button>
            <button type="button" className="btn btn--ghost-dark" onClick={() => void downloadPdf()} disabled={!!printing}>
              Download PDF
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
      <div className="editor-body papyros" ref={bodyRef}>
        {printing && (
          <div className="print-progress" role="status">
            {printing}
          </div>
        )}
        <FindReplace
          open={findOpen}
          editorRef={editorRef}
          initialQuery={findSeed}
          onClose={() => {
            setFindOpen(false);
            editorRef.current?.focus();
          }}
          onReplaced={() => session.markDirty()}
        />
        <DocxEditor
          ref={editorRef}
          className="greek-docx"
          document={source}
          fonts={fonts}
          colorMode="light"
          rulers={!compact}
          zoomMode={compact ? PHONE_ZOOM : 'auto'}
          title={title}
          onTitleChange={session.rename}
          onSave={() => void session.save()}
          menu={menu}
          openFailure={openFailure}
          onChange={(change) => {
            if (!change.source) session.markDirty();
          }}
        />
      </div>
      <WordCountDialog stats={wordCount} onClose={() => setWordCount(null)} />
      <DeletePageDialog
        open={!!pageDialog}
        initialPage={pageDialog?.current ?? 1}
        totalPages={pageDialog?.total ?? 1}
        onCancel={() => setPageDialog(null)}
        onConfirm={(page) => void confirmDeletePage(page)}
      />
      <ConfirmDialog
        open={confirmLeave}
        title="Leave without saving?"
        body="This document lives only in this tab. If you go back to the Greek Office now, your unsaved changes are lost."
        confirmLabel="Discard and leave"
        onCancel={() => setConfirmLeave(false)}
        onConfirm={onExit}
      />
    </div>
  );
}

/** Plain words for a document the editor refused to open, by the engine's stable code. */
function openFailureMessage(code: string): string {
  if (code === 'open.xml-malformed') {
    return (
      'Part of this file is damaged or written in a way Papyros cannot read, so it was not opened. ' +
      'Word can often still open it: open it in Word, save it as .docx, and try again.'
    );
  }
  if (/^open\.(zip-|xml-(part-size|depth|element)|part-limit|relationship-limit)/.test(code)) {
    return 'This file is larger or more complex than Papyros can open in the browser.';
  }
  return (
    'Papyros could not read this file. It may be damaged, or written by a program Papyros does not ' +
    'understand. Open it in Word, save it as .docx, and try again.'
  );
}

/** Plain words for a save the editor refused, keeping its own message and code for support. */
function saveFailureMessage(err: unknown): string {
  const e = err as { code?: unknown; message?: unknown } | null;
  const code = typeof e?.code === 'string' ? e.code : '';
  const detail = typeof e?.message === 'string' && e.message ? e.message : String(err);
  if (code === 'invalidArgs') {
    return `a form field in the document has a value it does not accept (${detail}). Fix the field and save again.`;
  }
  return `Papyros could not write this document (${code ? `${code}: ` : ''}${detail}). Your changes are still open here.`;
}
