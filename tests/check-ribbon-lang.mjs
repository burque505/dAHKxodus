// Checks lang\*.ribbon.json against the ribbon dAHKxodus runs (web\node_modules\docxodus\dist\ribbon-chrome.js): every
// key must be a text the ribbon shows (else it is stale: the ribbon's English changed), and it lists the ribbon's texts
// still without a translation.
//   node tests\check-ribbon-lang.mjs
import { readFileSync, readdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const { RIBBON_HTML: chrome } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-chrome.js")).href);
// The ribbon's dialogs are part of it too (their preview's sample text is not translated).
const { PARAGRAPH_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-paragraph-dialog.js")).href);
const { COLUMNS_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-columns-dialog.js")).href);
const { PICTURE_DIALOG_HTML, PICTURE_MENU_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-picture-dialog.js")).href);
const { TABLE_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-table-dialog.js")).href);
const { SPLIT_CELLS_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-split-cells-dialog.js")).href);
const { LINE_NUMBERS_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-linenumbers-dialog.js")).href);
const { TABS_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-tabs-dialog.js")).href);
const { BOOKMARK_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-bookmark-dialog.js")).href);
const { MERGE_FIELDS_PANE_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-mergefields-pane.js")).href);
const { ADDRESS_DIALOG_HTML, ADDRESS_DIALOG_TEXTS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-address-dialog.js")).href);
const { RULE_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-rules-dialog.js")).href);
const { ENVELOPE_DIALOG_HTML, ENVELOPE_DIALOG_TEXTS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-envelope-dialog.js")).href);
const { LABELS_DIALOG_HTML, LABELS_DIALOG_TEXTS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-labels-dialog.js")).href);
const { CROSSREF_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-crossref-dialog.js")).href);
const { FONT_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-font-dialog.js")).href);
const { STYLE_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-style-dialog.js")).href);
const { CAPTION_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-caption-dialog.js")).href);
const { COPY_STYLES_DIALOG_HTML } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-copy-styles-dialog.js")).href);
// (the ruler's tooltips and tab-kind names, written from code)
const { RULER_TEXTS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ruler.js")).href);
const { LIST_DIALOG_HTML, LIST_DIALOG_TEXTS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-list-dialog.js")).href);
// (the List Levels dialog writes its rows' choices from code: they are listed as texts of their own)
// (and the find bar's Special menu, made from code for each mode, and its "Invalid" for a pattern that isn't one)
const { specialFindCodes, specialReplaceCodes } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/find-query.js")).href);
const FIND_TEXTS = new Set(["Invalid"]);
for (const mode of [{}, { wildcards: true }, { regex: true }])
  for (const c of [...specialFindCodes(mode), ...specialReplaceCodes(mode)]) FIND_TEXTS.add(c.label);
// (and the status line's texts the ribbon writes from code)
const { RIBBON_STATUS_TEXTS, RIBBON_LOADER_STAGES, RIBBON_LOADER_FEATURES } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-chrome.js")).href);
for (const t of Object.values(RIBBON_STATUS_TEXTS ?? {})) FIND_TEXTS.add(t);
// (and the rail's command names, "last op")
const { RIBBON_OP_TEXTS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/ribbon-chrome.js")).href);
for (const t of RIBBON_OP_TEXTS ?? []) FIND_TEXTS.add(t);
// (and the loading screen's stages and feature cards, written from code)
for (const item of [...(RIBBON_LOADER_STAGES ?? []), ...(RIBBON_LOADER_FEATURES ?? [])])
  for (const t of [item.title, item.copy, item.label]) if (t) FIND_TEXTS.add(t);
for (const t of Object.values(RULER_TEXTS ?? {})) FIND_TEXTS.add(t);
// (and the continuous view's section-break line, the editor's CSS: the page sets its custom properties)
for (const m of readFileSync(join(root, "web/node_modules/docxodus/dist/editor.js"), "utf8")
  .matchAll(/--docx-section-break-\w+, "([^"]+)"/g)) FIND_TEXTS.add(m[1]);
const RIBBON_HTML = chrome + PARAGRAPH_DIALOG_HTML.replace(/<div class="dxr-dpreview"[\s\S]*?<\/div>/, "")
  + LIST_DIALOG_HTML + COLUMNS_DIALOG_HTML + PICTURE_DIALOG_HTML + PICTURE_MENU_HTML + TABLE_DIALOG_HTML + SPLIT_CELLS_DIALOG_HTML + LINE_NUMBERS_DIALOG_HTML + TABS_DIALOG_HTML + BOOKMARK_DIALOG_HTML + MERGE_FIELDS_PANE_HTML + ADDRESS_DIALOG_HTML + RULE_DIALOG_HTML + ENVELOPE_DIALOG_HTML + LABELS_DIALOG_HTML + CROSSREF_DIALOG_HTML + FONT_DIALOG_HTML
  + STYLE_DIALOG_HTML.replace(/<div class="dxr-dpreview"[\s\S]*?<\/div>/, "") + COPY_STYLES_DIALOG_HTML + CAPTION_DIALOG_HTML + [...LIST_DIALOG_TEXTS, ...ADDRESS_DIALOG_TEXTS, ...ENVELOPE_DIALOG_TEXTS, ...LABELS_DIALOG_TEXTS, ...FIND_TEXTS].map((t) => `<span>${t}</span>`).join("");
const decode = (s) => s.replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&times;/g, "×").replace(/&amp;/g, "&")
  .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&nbsp;/g, " ");
const html = RIBBON_HTML.replace(/<!--[\s\S]*?-->/g, "").replace(/<style[\s\S]*?<\/style>/g, "").replace(/<svg[\s\S]*?<\/svg>/g, "");
const texts = new Set();
for (const m of html.matchAll(/>([^<]+)</g)) { const t = decode(m[1]).trim(); if (t) texts.add(t); }
for (const m of html.matchAll(/\s(?:title|aria-label|placeholder|label)="([^"]+)"/g)) texts.add(decode(m[1]).trim());
// (texts that read the same in any language: names, keys, number samples)
const words = [...texts].filter((t) => /[A-Za-z]{2}/.test(t) && !/^(Docxodus|Aa|pt|Ctrl\+\w|https:\/\/|[ivxIVX., ()]+|DOCX → WASM → DOCX)$/.test(t));

let failed = 0;
for (const file of readdirSync(join(root, "lang")).filter((f) => f.endsWith(".ribbon.json"))) {
  const labels = JSON.parse(readFileSync(join(root, "lang", file), "utf8"));
  const stale = Object.keys(labels).filter((k) => !texts.has(k));
  const missing = words.filter((t) => !(t in labels));
  for (const k of stale) { console.log(`FAILED ${file}: "${k}" is not a text the ribbon shows`); failed++; }
  console.log(`ok     ${file}: ${Object.keys(labels).length} texts, ${missing.length} of the ribbon's ${words.length} not translated`
    + (missing.length ? `: ${missing.map((t) => JSON.stringify(t)).join(", ")}` : ""));
}
// The PDF markup's tables (lang\*.markup.json, keyed by Word's English): every key one the engine looks up
// (MARKUP_TEXTS), its text with the English's {0}-style placeholders; a few keys are settings (unit, decimal, dates).
const { MARKUP_TEXTS, MARKUP_TEXT_SETTINGS } = await import(pathToFileURL(join(root, "web/node_modules/docxodus/dist/markup-texts.js")).href);
const placeholders = (text) => [...text.matchAll(/\{\d+\}/g)].map((m) => m[0]).sort().join(" ");
for (const file of readdirSync(join(root, "lang")).filter((f) => f.endsWith(".markup.json"))) {
  const table = JSON.parse(readFileSync(join(root, "lang", file), "utf8"));
  for (const [key, text] of Object.entries(table)) {
    if (!MARKUP_TEXTS.includes(key)) { console.log(`FAILED ${file}: "${key}" is not a text the engine prints`); failed++; }
    else if (!MARKUP_TEXT_SETTINGS.includes(key) && placeholders(key) !== placeholders(text)) {
      console.log(`FAILED ${file}: "${key}" has other placeholders`); failed++;
    }
  }
  const missing = MARKUP_TEXTS.filter((key) => !(key in table));
  console.log(`ok     ${file}: ${Object.keys(table).length} texts, ${missing.length} of the engine's ${MARKUP_TEXTS.length} not given`
    + (missing.length ? `: ${missing.map((t) => JSON.stringify(t)).join(", ")}` : ""));
}
console.log(failed ? `\n${failed} FAILED` : "\nPASSED");
process.exit(failed ? 1 : 0);
