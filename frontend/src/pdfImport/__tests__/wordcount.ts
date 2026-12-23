/**
 * Word Count, as Word's Review > Word Count counts the main text: words, characters with and
 * without spaces, and paragraphs. Text boxes, footnotes and endnotes are left out (Word's
 * default), as are deleted tracked text and field codes; a field's shown result counts.
 */
import { strFromU8, unzipSync } from 'fflate';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export interface WordStats {
  words: number;
  characters: number;
  charactersWithSpaces: number;
  paragraphs: number;
}

// Each of these characters counts as a word on its own in Word (Chinese, Japanese, Korean).
const CJK = /[぀-ヿ㐀-䶿一-鿿豈-﫿가-힯\u{20000}-\u{2fa1f}]/u;
const SPACE = /\s/u;

/** Counts for plain paragraphs of text. */
export function countText(paragraphs: readonly string[]): WordStats {
  let words = 0;
  let characters = 0;
  let charactersWithSpaces = 0;
  let nonEmpty = 0;
  for (const p of paragraphs) {
    let inWord = false;
    let any = false;
    for (const ch of p) {
      charactersWithSpaces++;
      if (SPACE.test(ch)) {
        inWord = false;
        continue;
      }
      any = true;
      characters++;
      if (CJK.test(ch)) {
        words++;
        inWord = false;
      } else if (!inWord) {
        words++;
        inWord = true;
      }
    }
    if (any) nonEmpty++;
  }
  return { words, characters, charactersWithSpaces, paragraphs: nonEmpty };
}

/** Text of each paragraph in a document.xml body, as Word counts it. */
export function bodyParagraphs(documentXml: string): string[] {
  const doc = new DOMParser().parseFromString(documentXml, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) return [];
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  if (!body) return [];
  const out: string[] = [];
  let current: string[] | null = null;
  // Field codes run from fldChar begin to separate; only the result after it is shown.
  const inCode: boolean[] = [];

  const walk = (el: Element) => {
    const ns = el.namespaceURI;
    const name = el.localName;
    if (ns === MC && name === 'Fallback') return; // the same content again, for older readers
    if (ns === W) {
      if (name === 'txbxContent' || name === 'del' || name === 'moveFrom' || name === 'sectPr') return;
      if (name === 'p') {
        const saved = current;
        current = [];
        for (const c of Array.from(el.children)) walk(c);
        out.push(current.join(''));
        current = saved;
        return;
      }
      if (name === 'fldChar') {
        const t = el.getAttributeNS(W, 'fldCharType') ?? el.getAttribute('w:fldCharType');
        if (t === 'begin') {
          inCode.push(true);
        } else if (t === 'separate') {
          if (inCode.length) inCode[inCode.length - 1] = false;
        } else if (t === 'end') {
          inCode.pop();
        }
        return;
      }
      const hidden = inCode.some(Boolean);
      if (current && !hidden) {
        if (name === 't') {
          current.push(el.textContent ?? '');
          return;
        }
        if (name === 'tab' || name === 'ptab') {
          // A tab is a tab stop in <w:pPr><w:tabs>, not text, when it sits under <w:tabs>.
          if (el.parentElement?.localName !== 'tabs') current.push('\t');
          return;
        }
        if (name === 'br' || name === 'cr') {
          current.push('\n');
          return;
        }
        if (name === 'noBreakHyphen') {
          current.push('-');
          return;
        }
        if (name === 'sym') {
          current.push('□');
          return;
        }
      }
      if (name === 'instrText' || name === 'delText' || name === 'pPr' || name === 'rPr') return;
    }
    for (const c of Array.from(el.children)) walk(c);
  };
  walk(body);
  return out;
}

/** Counts for a saved .docx. Never throws: an unreadable file counts as empty. */
export function countDocx(bytes: Uint8Array): WordStats {
  try {
    const files = unzipSync(bytes, { filter: (f) => f.name === 'word/document.xml' });
    const xml = files['word/document.xml'];
    if (!xml) return countText([]);
    return countText(bodyParagraphs(strFromU8(xml)));
  } catch {
    return countText([]);
  }
}
