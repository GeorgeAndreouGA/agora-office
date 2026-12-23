/**
 * Turns the Euro-Office editor files into the folder the app serves at ./office/.
 *
 *   node office/prepare.mjs --from <extracted Document Server files> --out <folder>
 *
 * --from holds sdkjs/, web-apps/, fonts/, dictionaries/, document-templates/ and the licence
 * files, as found in /var/www/euro-office/documentserver inside the official image (after
 * documentserver-generate-allfonts.sh has run).
 *
 * The converter (x2t, WebAssembly) and the template interpreter (eval5) come from node_modules,
 * pinned in package-lock.json.
 *
 * Every patch states how many places it expects to change and stops the build otherwise, so a
 * new editor version cannot silently lose one.
 */
import { createHash } from 'node:crypto';
import {
  chmodSync,
  cpSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const frontend = resolve(here, '..');
const modules = join(frontend, 'node_modules');

function argument(name) {
  const i = process.argv.indexOf(`--${name}`);
  if (i === -1 || !process.argv[i + 1]) throw new Error(`usage: prepare.mjs --from <dir> --out <dir> (missing --${name})`);
  return resolve(process.argv[i + 1]);
}
const from = argument('from');
const out = argument('out');

const EDITORS = ['documenteditor', 'spreadsheeteditor', 'presentationeditor'];
const DICTIONARIES = ['el_GR', 'en_US', 'en_GB', 'de_DE', 'fr_FR', 'es_ES', 'it_IT', 'pt_PT', 'nl_NL'];
// Never loaded by these three editors, or switched off (macro editor, help pages).
const SKIP = [
  /^web-apps\/apps\/(pdfeditor|visioeditor)(\/|$)/,
  /^web-apps\/apps\/[^/]+\/(embed|forms)(\/|$)/,
  /^web-apps\/apps\/[^/]+\/main\/resources\/help(\/|$)/,
  /^web-apps\/vendor\/monaco(\/|$)/,
  /^sdkjs\/(pdf|visio|develop)(\/|$)/,
  /^sdkjs\/common\/(Native|serviceworker)(\/|$)/,
  /\.map$/,
];

function copy(source, target) {
  cpSync(source, target, {
    recursive: true,
    dereference: true,
    filter: (path) => {
      const rel = relative(from, path).replaceAll('\\', '/');
      return !SKIP.some((re) => re.test(rel));
    },
  });
}

function writable(path) {
  chmodSync(path, statSync(path).isDirectory() ? 0o755 : 0o644);
  if (statSync(path).isDirectory()) for (const name of readdirSync(path)) writable(join(path, name));
}

const read = (path) => readFileSync(join(out, path), 'utf8');
const write = (path, text) => writeFileSync(join(out, path), text);

/** Replace every match of `pattern`; the number of matches must be `expected`. */
function patch(path, pattern, replacement, expected = 1) {
  const text = read(path);
  const re = new RegExp(pattern.source, pattern.flags.includes('g') ? pattern.flags : `${pattern.flags}g`);
  const found = [...text.matchAll(re)].length;
  if (found !== expected) throw new Error(`${path}: expected ${expected} match(es) of ${pattern}, found ${found}`);
  write(path, text.replace(re, replacement));
}

/* ---------- copy ---------- */

rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });
for (const part of ['web-apps', 'sdkjs', 'fonts']) copy(join(from, part), join(out, part));
for (const name of DICTIONARIES) copy(join(from, 'dictionaries', name), join(out, 'dictionaries', name));
mkdirSync(join(out, 'blank'));
for (const ext of ['docx', 'xlsx', 'pptx']) {
  cpSync(join(from, 'document-templates/new/en-US', `new.${ext}`), join(out, 'blank', `new.${ext}`));
}
mkdirSync(join(out, 'licenses'));
for (const name of ['LICENSE', 'LICENSE-CC.txt', 'NOTICE', '3rd-Party.txt', 'license']) {
  if (existsSync(join(from, name))) cpSync(join(from, name), join(out, 'licenses', name), { recursive: true });
}
cpSync(join(modules, '@kreijstal/eurooffice-sdkjs-common/sdkjs/common/wasm'), join(out, 'sdkjs/common/wasm'), {
  recursive: true,
});
cpSync(join(modules, 'eval5/umd/eval5.min.js'), join(out, 'web-apps/apps/common/eval5.min.js'));
cpSync(join(modules, 'eval5/LICENSE'), join(out, 'licenses/eval5-LICENSE'));
cpSync(join(here, 'templates.js'), join(out, 'web-apps/apps/common/templates.js'));
writable(out);

/* ---------- patch ---------- */

const apiPath = 'web-apps/apps/api/documents/api.js';
const version = /DocsAPI\.DocEditor\.version = function\(\) \{\s*return '([0-9.]+)';/.exec(read(apiPath))?.[1];
if (!version) throw new Error('editor version not found in api.js');

// Keep editor addresses as they are (no /<version>-<hash>/ folder that the server must strip).
patch(apiPath, /const ver = '\/[0-9.]+-[0-9a-f]+';/, "const ver = '{{PRODUCT_VERSION}}';");
// An empty inline handler the policy would refuse.
patch(apiPath, /[ \t]*iframe\.setAttribute\("onmousewheel",""\);[^\n]*\n/, '');

const pages = [];
for (const editor of EDITORS) {
  for (const flavour of ['main', 'mobile']) {
    const dir = `web-apps/apps/${editor}/${flavour}`;
    for (const name of readdirSync(join(out, dir))) {
      if (/^index.*\.html$/.test(name)) pages.push({ dir, name, flavour });
    }
  }
}
if (!pages.length) throw new Error('no editor pages found');

// Inline <script> blocks become files, so the policy needs no 'unsafe-inline' for scripts.
// The one that installs the editors' caching service worker is switched off on the way: this
// app keeps nothing in the browser.
let moved = 0;
let workers = 0;
for (const { dir, name } of pages) {
  let count = 0;
  const html = read(`${dir}/${name}`).replace(/<script\b([^>]*)>([\s\S]*?)<\/script>/g, (whole, attrs, body) => {
    const type = /\btype\s*=\s*["']([^"']+)/.exec(attrs)?.[1];
    if (/\bsrc\s*=/.test(attrs) || (type && type !== 'text/javascript') || !body.trim()) return whole;
    count += 1;
    const file = `${name.replace(/\.html$/, '')}.inline${count}.js`;
    const script = body.replace("'serviceWorker' in navigator", () => {
      workers += 1;
      return 'false';
    });
    write(`${dir}/${file}`, script);
    return `<script${attrs} src="${file}"></script>`;
  });
  moved += count;
  write(`${dir}/${name}`, html.replaceAll(' media="print" onload="this.media=\'all\'"', ''));
  if (/\son[a-z]+\s*=\s*["']/i.test(read(`${dir}/${name}`).replace(/<script[\s\S]*?<\/script>/g, ''))) {
    throw new Error(`${dir}/${name}: an inline event handler is left; the policy would block it`);
  }
}
if (!moved) throw new Error('no inline scripts found: the editor pages changed shape');
if (!workers) throw new Error('service worker registration not found: the editor pages changed shape');

// Desktop editors: templates run through the interpreter instead of new Function.
for (const editor of EDITORS) {
  const dir = `web-apps/apps/${editor}/main`;
  patch(`${dir}/app.js`, /\b(\w+)=new Function\((\w+),"_",(\w+)\)/, '$1=window.__compileTemplate($2,$3)');
  for (const { name } of pages.filter((p) => p.dir === dir)) {
    patch(
      `${dir}/${name}`,
      /<head>/,
      '<head><script src="../../common/eval5.min.js"></script><script src="../../common/templates.js"></script>',
    );
  }
}

// Phone editors: the font previews are addressed as if the version folder were still there.
for (const editor of EDITORS) {
  patch(
    `web-apps/apps/${editor}/mobile/dist/js/app.js`,
    /\.\.\/\.\.\/\.\.\/\.\.\/\.\.\/sdkjs\/common\/Images\//,
    '../../../../sdkjs/common/Images/',
    5,
  );
}

// "From URL" entries are hidden: nothing is ever fetched from outside (the policy refuses it).
const FROM_URL = { documenteditor: 8, spreadsheeteditor: 7, presentationeditor: 7 };
for (const editor of EDITORS) {
  patch(
    `web-apps/apps/${editor}/main/app.js`,
    /(\{caption:[\w.]+\.(?:mniFromUrl|mniImageFromUrl|mniTextFromURL|mniMMFromUrl|textFromUrl),value:(?:"url"|1))\}/,
    '$1,visible:!1}',
    FROM_URL[editor],
  );
}

// The converter.
const x2t = 'sdkjs/common/wasm/x2t';
patch(`${x2t}/x2t.js`, /new URL\(mySrc\)\.search/, 'new URL(mySrc,location.href).search');
patch(`${x2t}/x2t_helper.js`, /x2t\.wasm\.br'/, "x2t.wasm'");
// Name the output format: the converter cannot always tell it from the file name (templates,
// CSV). CSV and text also need the encoding, and CSV the separator, that the user chose in the
// dialog (UTF-8 and a comma when there was none).
patch(
  `${x2t}/x2t_helper.js`,
  /if \(formatFrom\) \{(\s*)pdfData \+= '<m_nFormatFrom>' \+ formatFrom \+ '<\/m_nFormatFrom>\\n';(\s*)\}/,
  "$&\n                    if (obj.formatTo && !pdfData.includes('<m_nFormatTo>')) {\n" +
    "                        pdfData += '<m_nFormatTo>' + Number(obj.formatTo) + '</m_nFormatTo>\\n';\n" +
    "                    }\n" +
    "                    var text = obj.textOptions || {};\n" +
    "                    if (targetExt.toLowerCase() === '.csv' || targetExt.toLowerCase() === '.txt') {\n" +
    "                        pdfData += '<m_nCsvTxtEncoding>' + Number(text.encoding ?? 46) + '</m_nCsvTxtEncoding>\\n';\n" +
    "                    }\n" +
    "                    if (targetExt.toLowerCase() === '.csv') {\n" +
    "                        pdfData += '<m_nCsvDelimiter>' + Number(text.delimiter ?? (text.delimiterChar ? 0 : 4)) + '</m_nCsvDelimiter>\\n';\n" +
    "                        if (text.delimiterChar) pdfData += '<m_nCsvDelimiterChar>' + String(text.delimiterChar).replace(/&/g, '&amp;').replace(/</g, '&lt;') + '</m_nCsvDelimiterChar>\\n';\n" +
    "                    }",
);

// The in-page "server".
const glue = readFileSync(join(here, 'glue.js'), 'utf8');
for (const app of ['word', 'cell', 'slide']) {
  const path = `sdkjs/${app}/sdk-all-min.js`;
  write(path, `${read(path)}\n;window.__OFFICE_VERSION__=${JSON.stringify(version)};\n${glue}`);
}

// The Greek look: marble toolbars and one header colour per app.
cpSync(join(here, 'greek.css'), join(out, 'web-apps/apps/common/greek.css'));
chmodSync(join(out, 'web-apps/apps/common/greek.css'), 0o644);
for (const { dir, name } of pages) {
  patch(`${dir}/${name}`, /<\/head>/, '<link rel="stylesheet" href="../../common/greek.css"></head>');
}
// Download formats the in-browser converter cannot write (templates, e-books, pictures, macro
// files) are taken off the Download As page. Numbers are the editors' own format codes.
const UNSUPPORTED_FORMATS = {
  documenteditor: [76, 79, 92, 73, 72, 70, 1025, 1029],
  spreadsheeteditor: [262, 266, 261, 264, 1025, 1029],
  presentationeditor: [135, 138, 132, 133, 69, 1025, 1029],
};
for (const { dir, name, flavour } of pages) {
  if (flavour !== 'main') continue;
  const hidden = UNSUPPORTED_FORMATS[dir.split('/')[2]];
  const css = `${hidden.map((code) => `.format-item:has([format="${code}"])`).join(',')}{display:none !important}`;
  write(`${dir}/formats.css`, `${css}\n`);
  patch(`${dir}/${name}`, /<\/head>/, '<link rel="stylesheet" href="formats.css"></head>');
}
// The same on phones, where the Download list is built in code.
const PHONE_UNSUPPORTED = {
  documenteditor: ['HTML', 'DOTX', 'OTT', 'FB2', 'EPUB'],
  spreadsheeteditor: ['XLTX', 'OTS'],
  presentationeditor: ['POTX', 'OTP'],
};
for (const editor of EDITORS) {
  const names = PHONE_UNSUPPORTED[editor];
  patch(
    `web-apps/apps/${editor}/mobile/dist/js/app.js`,
    new RegExp(`\\{title:"(?:${names.join('|')})",`),
    '$&style:{display:"none"},',
    names.length,
  );
}

// No extra themes; without the file every editor start logs a failed request.
write('themes.json', '{"themes":[]}\n');

// The folder these files are served from is named after what is in them, so browsers can cache
// every one of them for good: a changed file means a new folder.
const digest = createHash('sha256');
function hashTree(path) {
  for (const name of readdirSync(join(out, path)).sort()) {
    const file = path ? `${path}/${name}` : name;
    if (statSync(join(out, file)).isDirectory()) hashTree(file);
    else digest.update(`${file}\0`).update(readFileSync(join(out, file)));
  }
}
hashTree('');
const dir = `office-${digest.digest('hex').slice(0, 12)}`;

write('version.json', `${JSON.stringify({ version, dir })}\n`);
console.log(`Euro-Office ${version} prepared in ${out} as ${dir} (${moved} inline scripts moved out of ${pages.length} pages)`);
