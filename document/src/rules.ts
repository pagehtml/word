// Which rule of the standard each thing the check says is of, and whether that
// rule is a must. A rule of a module has the module before it, `styles:theme-value`.
// `scripts/suite.ts` holds every name here against the text of the standard.

export type Level = 'error' | 'advice';

/** What the check says, the rule, and `advice` where the rule is a should. The first that fits. */
const RULES: [RegExp, string, Level?][] = [
  [/^no <!DOCTYPE|^HTML:/, 'file-html'],
  [/^not UTF-8|^no <meta charset/, 'file-encoding'],
  [/^no <meta name="pagehtml">|^edition|^profile /, 'file-edition'],
  [/^no lang/, 'file-lang'], [/^no title/, 'file-title', 'advice'], [/^file name/, 'file-name', 'advice'],
  [/^part: (its own|a renderer without|\d+ of the|the (checkpoints|renderer|config) of)/, 'renderer-skip', 'advice'],
  [/^part: |^hidden on/, 'renderer-element'],
  [/^a script of the part/, 'renderer-offline'], [/^no renderer in the file/, 'renderer-required'],
  [/^script/, 'file-no-script'], [/^href=/, 'link-target'], [/^a link to nothing/, 'link-target', 'advice'],
  [/^@import|^element (link|style) in/, 'file-style'],
  [/^img with no alt/, 'attr-alt', 'advice'],
  [/^img (without data|from)/, 'file-self-contained'], [/^script in a drawing|^on\w+ on .* in a drawing/, 'file-no-script'], [/in a drawing/, 'graphics:drawing-parts'], [/^img/, 'image-type'],
  [/^font from outside|^@font-face without/, 'font-embedded'],
  [/^meta /, 'file-meta'], [/^pagehtml-track/, 'review:track-write'], [/^pagehtml-template/, 'styles:template-name'],
  [/^li outside/, 'element-li'], [/^id /, 'attr-id'],
  [/^role=/, 'attr-role'],
  [/^data-pagehtml-block used twice|^data-pagehtml-block=/, 'block-id-value'], [/^data-pagehtml-block on|^attribute data-pagehtml-block/, 'block-id-place'],
  [/^thead with td/, 'access-structure', 'advice'], [/^no font-kerning/, 'css-kerning', 'advice'],
  [/^a path of a machine/, 'privacy-no-trace', 'advice'],
  [/^caption on a table that floats/, 'layout:caption-side'], [/^caption/, 'table-caption'], [/^element caption/, 'table-caption'],
  [/^selector /, 'css-selectors'], [/^@supports|^@media|^@(?!page|top|bottom|footnote|font)/, 'css-at-rules'],
  [/^text with no line-height|^@\S+ with no line-height|line-height: normal$/, 'css-line-height'],
  [/^@page .*:nth\(|^@page [^\s:(@]+:\S* \(not|^size in @page [^\s:]+:/, 'layout:page-name'], [/^writing-mode in @page/, 'layout:page-sideways'], [/^counter-(reset|increment) in @page/, 'layout:note-restart'],
  [/^@page (?!content|property|@)[^:]*(:\w+)* ?\(not|^(size|bleed) in @page/, 'page-selectors'],
  [/^pages of one name with different/, 'page-width'],
  [/^content: string\(\) out of/, 'layout:running-values'], [/^::marker (property|content)|^content of ::marker/, 'layout:marker-write'],
  [/^(@(top|bottom)-\w+ )?content: |^@page @/, 'box-names'],
  [/^a reference to a text that holds it/, 'fields:text-reference-loop'], [/^page reference|^a page reference/, 'number-reference'],
  [/^footnote without an id/, 'note-element'],
  [/^footnote call to a missing|^a call with no/, 'note-call'], [/^footnote without a call|^a call that does not/, 'note-call', 'advice'], [/^footnote call inside/, 'note-place', 'advice'],
  [/^characters no font/, 'font-coverage'], [/^text in .* with no font/, 'font-coverage'], 
  // Whether whoever made the file has a licence of their own is not in the file.
  [/may not be embedded$/, 'font-permission', 'advice'], [/^font .* does not say/, 'font-permission-unknown', 'advice'],
  [/^table-layout: fixed without/, 'table-auto', 'advice'], [/^an item with nothing/, 'space-empty', 'advice'],
  [/^(height|overflow|min-height|align-content) on (?!a row)/, 'layout:box-height'],
  [/^(width|height|max-width|max-height|table-layout|border|border-spacing|border-collapse|background-color|vertical-align: \w+|unicode-bidi) on |^height on a row|^width on a table|^border or background/, 'css-place'],
  // Of the modules.
  [/^(comments |comment out of|something that is no comment)/, 'review:comments-place'], [/^comment (on no text)|^text that points/, 'review:comment-point'], [/^comment |^data-pagehtml-comment-done/, 'review:comment-write'],
  [/^(ins|del) around/, 'review:change-write'], [/^datetime=.* on (ins|del)$/, 'review:change-who'], [/data-pagehtml-(author|time)/, 'review:change-who'], [/data-pagehtml-move/, 'review:move-write'],
  [/data-pagehtml-end/, 'review:end-write'], [/data-pagehtml-was/, 'review:look-write'], [/data-pagehtml-change/, 'review:cell-write'],
  [/^endnote without a call/, 'layout:endnote-write', 'advice'], [/^endnote/, 'layout:endnote-write'], [/^string-set/, 'layout:string-write'],
  [/^element\(|^position: running|running/, 'layout:running-write'], [/^columns/, 'layout:columns-place'], [/^--pagehtml-column-widths/, 'layout:columns-widths'],
  [/^counter-set: page/, 'layout:page-number-set'], [/^counter-reset on/, 'layout:counter-write'], [/^a tab|^white-space/, 'layout:tab-write'],
  [/^float: footnote/, 'layout:note-float'], [/^float (on|in)/, 'layout:float-write'], [/^position: absolute/, 'layout:box-write'],
  [/^writing-mode on a (table|cell of)|^writing-mode: vertical-rl on table/, 'layout:table-sideways-where'], [/^writing-mode on a cell/, 'layout:cell-sideways'],
  [/^(footnote-display|shape-outside|writing-mode|--pagehtml-(wrap|flow|table-fit|opening-align|note-area)) on/, 'css-place'],
  [/^ruby|^rt /, 'type:ruby-write'],
  [/^datetime=|^time without|data-pagehtml-today/, 'fields:date-write'], [/^checkbox|data-pagehtml-checkbox/, 'fields:checkbox-write'], [/data-pagehtml-field-options/, 'fields:field-list'], [/^field|data-pagehtml-field/, 'fields:field-write'],
  [/data-pagehtml-index/, 'fields:index-write'], [/data-pagehtml-cite/, 'fields:cite-write'], [/data-pagehtml-file/, 'fields:file-write'], [/data-pagehtml-formula/, 'fields:formula-write'], [/data-pagehtml-merge/, 'fields:merge-write'],
  [/in an equation/, 'graphics:equation-parts'], [/^(opacity|filter|scale|object-view-box|aspect-ratio) on/, 'graphics:image-only'], [/^rotate on/, 'css-place'],
  [/^notes in a margin/, 'scholarly:margin-room'], [/^(@page )?--pagehtml-note-area/, 'scholarly:areas-write'], [/^--pagehtml-index-order out/, 'scholarly:index-order'],
  [/a margin in percent/, 'css-values'],
  [/, which :root does not name$/, 'styles:theme-use'], [/^:root --pagehtml-ink-/, 'print:ink-write'], [/^data-pagehtml-spread/, 'print:spread-two'], [/^:root --[\w-]+-(lighter|darker)-\d+$/, 'styles:theme-shade'], [/^:root --/, 'styles:theme-value'], [/^:root/, 'styles:theme-root'],
  [/^--pagehtml-style-name: /, 'styles:style-name'], [/^--pagehtml-style-parent: /, 'styles:style-parent'], [/^--pagehtml-style-for: /, 'styles:table-style'], [/^--pagehtml-source-font: /, 'styles:font-source'],
  [/^property --x-|^attribute data-x-/, 'extension-name'],
  [/^(@\S+ |::marker )?(property|element|attribute) /, 'list-closed'],
];

/** A length in a unit the format does not have. */
const UNIT = /(?:^|[\s(,])[+-]?[\d.]+(?!(?:px|pt|pc|mm|cm|in|q|em|rem|deg|turn|rad|grad)\b)[a-z]+\b/i;

export function ruleOf(what: string): { rule: string; level: Level; module?: string } {
  for (const [re, said, level = 'error'] of RULES) if (re.test(what)) { const m = /^(\w+):(.+)$/.exec(said); return m ? { rule: m[2], level, module: m[1] } : { rule: said, level }; }
  // A value: of an attribute, which is one of the closed list, or of a property.
  if (/^[\w-]+="/.test(what)) return { rule: 'list-closed', level: 'error' };
  const v = /^(?:@\S+ |::marker )?[\w-]+: (.*)$/s.exec(what);
  return { rule: v && UNIT.test(v[1].replace(/"[^"]*"|'[^']*'|#[\da-f]+/gi, '')) ? 'css-units' : 'css-values', level: 'error' };
}

/** Of the core: what binds a writer and no check of one file can say: a person looks, or whoever has the font's licence and the mind of the author. */
export const UNTESTED = ['claim-roles', 'extension-harmless', 'element-heading', 'attr-lang', 'box-overlap', 'font-substitute'];
export const RULES_SAID = [...new Set(RULES.map(([, rule]) => rule))];
