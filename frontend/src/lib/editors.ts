import type { ComponentType } from 'react';
import type { DocKind } from './config';
import type { EditorProps } from './types';

type EditorModule = { default: ComponentType<EditorProps> };

const office = () => import('../office/OfficeEditor');

/** The three apps share one editor frame; its files are fetched only when one is opened. */
export const editorLoaders: Record<DocKind, () => Promise<EditorModule>> = {
  docx: office,
  xlsx: office,
  pptx: office,
};

export function preloadEditor(kind: DocKind) {
  void editorLoaders[kind]().catch(() => undefined);
}
