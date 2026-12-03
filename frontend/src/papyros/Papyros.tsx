/**
 * Papyros: the Word editor. Built on @docx-editor.dev (Apache-2.0, free packages only).
 * Parsing, editing and saving all happen in this tab; the document is never uploaded.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { DocxEditor, useFonts, type DocxEditorRef } from '@docx-editor.dev/react';
import { packagedFonts } from '@docx-editor.dev/fonts';
import '@docx-editor.dev/core/styles/editor.css';
import './papyros.css';
import { ConfirmDialog } from '../components/ConfirmDialog';
import { EditorHeader } from '../components/EditorHeader';
import { choosePdfTarget } from '../lib/fileAccess';
import { useDocSession } from '../lib/session';
import { useToast } from '../lib/toast';
import type { EditorProps } from '../lib/types';
import { DeletePageDialog } from './DeletePageDialog';
import { printDocument } from './print';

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

export default function Papyros({ doc, onExit }: EditorProps) {
  const toast = useToast();
  const editorRef = useRef<DocxEditorRef>(null);
  const fonts = useFonts(packagedFonts());
  const [confirmLeave, setConfirmLeave] = useState(false);
  const [printing, setPrinting] = useState<string | null>(null);
  const [pageDialog, setPageDialog] = useState<{ current: number; total: number } | null>(null);
  const [marks, setMarks] = useState(false);
  const bodyRef = useRef<HTMLDivElement>(null);

  // A stable source: a new array identity would make the editor reload the document.
  const source = useMemo(() => doc.bytes ?? ('blank' as const), [doc.bytes]);

  // Set when the editor refuses to open the file: there is no document, so Save must not pretend.
  const openFailedRef = useRef(false);

  const serialize = useCallback(async () => {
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
      const bytes = await serialize();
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
  }, [printing, serialize, title, toast]);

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

  // Ctrl/Cmd+P prints through Papyros (the packaged shortcut needs the paid converter).
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.key.toLowerCase() !== 'p') return;
      e.preventDefault();
      e.stopPropagation();
      void print();
    };
    window.addEventListener('keydown', onKey, { capture: true });
    return () => window.removeEventListener('keydown', onKey, { capture: true });
  }, [print]);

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
      <div className="editor-body papyros" ref={bodyRef}>
        {printing && (
          <div className="print-progress" role="status">
            {printing}
          </div>
        )}
        <DocxEditor
          ref={editorRef}
          className="greek-docx"
          document={source}
          fonts={fonts}
          colorMode="light"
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
