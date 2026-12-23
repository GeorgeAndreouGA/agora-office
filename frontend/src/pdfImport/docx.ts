/**
 * Write the rebuilt document as a plain Word file: flowing paragraphs, real heading styles, real
 * numbered and bulleted lists, inline pictures. No text boxes and no fixed positions, so every
 * line can be edited and the text reflows, in Papyros and in Word.
 */
import { strToU8, zipSync, type Zippable } from 'fflate';
import type { Block, DocModel, ListDef, ListFormat, ListLevel, Run } from './model';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const twips = (pt: number) => Math.round(pt * 20);
const emu = (pt: number) => Math.round(pt * 12700);
const half = (pt: number) => Math.max(2, Math.round(pt * 2));

/** Characters XML 1.0 does not allow (control characters, lone surrogates, U+FFFE/F). */
const NOT_XML = /[^\x09\x0A\x0D\x20-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/gu;

export function xmlText(s: string): string {
  return s.replace(NOT_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
const xmlAttr = (s: string) => xmlText(s).replace(/"/g, '&quot;');

const fonts = (f: string) => {
  const v = xmlAttr(f);
  return `<w:rFonts w:ascii="${v}" w:hAnsi="${v}" w:eastAsia="${v}" w:cs="${v}"/>`;
};

interface RunContext {
  /** Bold set by the paragraph's style (headings). */
  styleBold: boolean;
  /** Size every run of the paragraph takes unless it has its own. */
  paraSize: number | null;
}

function runXml(r: Run, ctx: RunContext): string {
  // Properties in the order the schema lists them.
  let props = '';
  if (r.family) props += fonts(r.family);
  if (r.bold !== ctx.styleBold) props += r.bold ? '<w:b/><w:bCs/>' : '<w:b w:val="0"/><w:bCs w:val="0"/>';
  if (r.italic) props += '<w:i/><w:iCs/>';
  const size = r.size ?? ctx.paraSize;
  if (size) props += `<w:sz w:val="${half(size)}"/><w:szCs w:val="${half(size)}"/>`;
  if (r.superscript) props += '<w:vertAlign w:val="superscript"/>';
  const rPr = props ? `<w:rPr>${props}</w:rPr>` : '';
  const parts = r.text.split('\t');
  let content = '';
  parts.forEach((part, i) => {
    if (i > 0) content += '<w:tab/>';
    if (part) content += `<w:t xml:space="preserve">${xmlText(part)}</w:t>`;
  });
  return content ? `<w:r>${rPr}${content}</w:r>` : '';
}

const jc = (align: string) => (align === 'left' ? '' : `<w:jc w:val="${align}"/>`);

function ind(left: number, firstLine: number): string {
  if (!left && !firstLine) return '';
  const l = twips(Math.max(0, left));
  if (firstLine < 0) return `<w:ind w:left="${l}" w:hanging="${twips(Math.min(-firstLine, Math.max(0, left)))}"/>`;
  if (firstLine > 0) return `<w:ind w:left="${l}" w:firstLine="${twips(firstLine)}"/>`;
  return `<w:ind w:left="${l}"/>`;
}

interface Media {
  name: string;
  bytes: Uint8Array;
  rId: string;
}

function drawingXml(id: number, rId: string, widthPt: number, heightPt: number): string {
  const cx = emu(widthPt);
  const cy = emu(heightPt);
  return (
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${id}" name="Picture ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  );
}

function paragraphXml(b: Block, model: DocModel, media: Media[]): string {
  const body = model.body.size;
  switch (b.kind) {
    case 'heading': {
      const style = model.headings[b.level - 1] ?? model.headings[model.headings.length - 1];
      const runs = b.runs.map((r) => runXml(r, { styleBold: style.bold, paraSize: null })).join('');
      return `<w:p><w:pPr><w:pStyle w:val="Heading${b.level}"/>${jc(b.align)}</w:pPr>${runs}</w:p>`;
    }
    case 'paragraph': {
      const paraSize = Math.abs(b.size - body) > 0.6 ? b.size : null;
      const runs = b.runs.map((r) => runXml(r, { styleBold: false, paraSize })).join('');
      const pPr = ind(b.indentLeft, b.firstLine) + jc(b.align);
      return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs}</w:p>`;
    }
    case 'listItem': {
      const paraSize = Math.abs(b.size - body) > 0.6 ? b.size : null;
      const runs = b.runs.map((r) => runXml(r, { styleBold: false, paraSize })).join('');
      return (
        `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="${b.level}"/><w:numId w:val="${b.list}"/></w:numPr>` +
        `</w:pPr>${runs}</w:p>`
      );
    }
    case 'image': {
      const n = media.length + 1;
      const name = `image${n}.${b.image.type === 'jpeg' ? 'jpeg' : 'png'}`;
      const rId = `rIdImg${n}`;
      media.push({ name, bytes: b.image.bytes, rId });
      const pPr = ind(b.indentLeft, 0) + jc(b.align);
      return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${drawingXml(n, rId, b.width, b.height)}</w:p>`;
    }
  }
}

const NUM_FMT: Record<ListFormat, string> = {
  bullet: 'bullet',
  decimal: 'decimal',
  lowerLetter: 'lowerLetter',
  upperLetter: 'upperLetter',
};
const DEFAULT_BULLETS = ['•', '◦', '▪'];

function levelXml(i: number, lvl: ListLevel | undefined, prev: ListLevel | undefined): string {
  // Levels the PDF did not use still get a definition, indented one step further each.
  const base = lvl ?? {
    format: prev?.format === 'bullet' ? 'bullet' : 'decimal',
    suffix: prev?.format === 'bullet' ? DEFAULT_BULLETS[i % 3] : '.',
    start: 1,
    indentLeft: (prev?.indentLeft ?? 18) + 18 * (i + 1),
    hanging: 18,
  };
  const text = base.format === 'bullet' ? base.suffix : `%${i + 1}${base.suffix}`;
  return (
    `<w:lvl w:ilvl="${i}"><w:start w:val="${Math.max(0, base.start)}"/><w:numFmt w:val="${NUM_FMT[base.format]}"/>` +
    `<w:lvlText w:val="${xmlAttr(text)}"/><w:lvlJc w:val="left"/>` +
    `<w:pPr><w:ind w:left="${twips(Math.max(base.hanging, base.indentLeft))}" w:hanging="${twips(base.hanging)}"/></w:pPr></w:lvl>`
  );
}

function numberingXml(lists: ListDef[]): string {
  const abstracts = lists
    .map((l) => {
      let levels = '';
      for (let i = 0; i < 9; i++) levels += levelXml(i, l.levels[i], l.levels[Math.min(i, l.levels.length) - 1]);
      return `<w:abstractNum w:abstractNumId="${l.id - 1}"><w:multiLevelType w:val="hybridMultilevel"/>${levels}</w:abstractNum>`;
    })
    .join('');
  const nums = lists.map((l) => `<w:num w:numId="${l.id}"><w:abstractNumId w:val="${l.id - 1}"/></w:num>`).join('');
  return `${HDR}<w:numbering xmlns:w="${W}">${abstracts}${nums}</w:numbering>`;
}

function stylesXml(model: DocModel): string {
  const family = model.body.family ?? 'Calibri';
  const lang = model.lang ? `<w:lang w:val="${xmlAttr(model.lang)}"/>` : '';
  const heading = (level: number) => {
    const h = model.headings[level - 1] ?? model.headings[model.headings.length - 1];
    return (
      `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/>` +
      `<w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
      `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${level === 1 ? 360 : 240}" w:after="120"/><w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
      `<w:rPr>${h.bold ? '<w:b/><w:bCs/>' : ''}<w:sz w:val="${half(h.size)}"/><w:szCs w:val="${half(h.size)}"/></w:rPr></w:style>`
    );
  };
  return (
    `${HDR}<w:styles xmlns:w="${W}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr>${fonts(family)}<w:sz w:val="${half(model.body.size)}"/><w:szCs w:val="${half(model.body.size)}"/>${lang}</w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    heading(1) +
    heading(2) +
    heading(3) +
    `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/>` +
    `<w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:spacing w:after="40"/><w:contextualSpacing/></w:pPr></w:style>` +
    `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/>` +
    `<w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
    `</w:styles>`
  );
}

export interface DocxOptions {
  title: string;
}

/** The finished .docx package. */
export function writeDocx(model: DocModel, options: DocxOptions): Uint8Array {
  const media: Media[] = [];
  const body = model.blocks.map((b) => paragraphXml(b, model, media)).join('') || '<w:p/>';
  const p = model.page;
  const landscape = p.width > p.height ? ' w:orient="landscape"' : '';
  const sectPr =
    `<w:sectPr><w:pgSz w:w="${twips(p.width)}" w:h="${twips(p.height)}"${landscape}/>` +
    `<w:pgMar w:top="${twips(p.marginTop)}" w:right="${twips(p.marginRight)}" w:bottom="${twips(p.marginBottom)}" ` +
    `w:left="${twips(p.marginLeft)}" w:header="${twips(Math.min(36, p.marginTop / 2))}" w:footer="${twips(Math.min(36, p.marginBottom / 2))}" w:gutter="0"/></w:sectPr>`;
  const document =
    `${HDR}<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}">` +
    `<w:body>${body}${sectPr}</w:body></w:document>`;

  const hasPng = media.some((m) => m.name.endsWith('.png'));
  const hasJpeg = media.some((m) => m.name.endsWith('.jpeg'));
  const contentTypes =
    `${HDR}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    (hasPng ? `<Default Extension="png" ContentType="image/png"/>` : '') +
    (hasJpeg ? `<Default Extension="jpeg" ContentType="image/jpeg"/>` : '') +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>` +
    `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
    `</Types>`;
  const rootRels =
    `${HDR}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="${R}/extended-properties" Target="docProps/app.xml"/>` +
    `</Relationships>`;
  const docRels =
    `${HDR}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="${R}/numbering" Target="numbering.xml"/>` +
    `<Relationship Id="rId3" Type="${R}/settings" Target="settings.xml"/>` +
    media.map((m) => `<Relationship Id="${m.rId}" Type="${R}/image" Target="media/${m.name}"/>`).join('') +
    `</Relationships>`;
  const settings =
    `${HDR}<w:settings xmlns:w="${W}"><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>` +
    `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`;
  const core =
    `${HDR}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    `xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
    `<dc:title>${xmlText(options.title)}</dc:title></cp:coreProperties>`;
  const app = `${HDR}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>`;

  const files: Zippable = {
    '[Content_Types].xml': strToU8(contentTypes),
    '_rels/.rels': strToU8(rootRels),
    'docProps/core.xml': strToU8(core),
    'docProps/app.xml': strToU8(app),
    'word/document.xml': strToU8(document),
    'word/_rels/document.xml.rels': strToU8(docRels),
    'word/styles.xml': strToU8(stylesXml(model)),
    'word/numbering.xml': strToU8(numberingXml(model.lists)),
    'word/settings.xml': strToU8(settings),
  };
  // Pictures are already compressed; storing them saves time for nothing lost.
  for (const m of media) files[`word/media/${m.name}`] = [m.bytes, { level: 0 }];
  return zipSync(files, { level: 6 });
}
