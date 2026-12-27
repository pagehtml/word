// Which rule of the standard each thing the check says is of, and whether that
// rule is a must. What is of a module, which has no English text yet, is named by the module: `module:type`.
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
  [/^a script of the part/, 'renderer-offline'],
  [/^script/, 'file-no-script'], [/^href=/, 'link-target'], [/^a link to nothing/, 'link-target', 'advice'],
  [/^@import|^element (link|style) in/, 'file-style'],
  [/^img with no alt/, 'attr-alt', 'advice'],
  [/^img (without data|from)/, 'file-self-contained'], [/^img|in a drawing/, 'image-type'],
  [/^font from outside|^@font-face without/, 'font-embedded'],
  [/^meta /, 'file-meta'], [/^pagehtml-track/, 'module:review'], [/^pagehtml-template/, 'module:styles'],
  [/^li outside/, 'element-li'], [/^id /, 'attr-id'],
  [/^role=/, 'attr-role'],
  [/^data-pagehtml-block used twice|^data-pagehtml-block=/, 'block-id-value'], [/^data-pagehtml-block on|^attribute data-pagehtml-block/, 'block-id-place'],
  [/^thead with td/, 'access-structure', 'advice'], [/^no font-kerning/, 'css-kerning', 'advice'],
  [/^a path of a machine/, 'privacy-no-trace', 'advice'],
  [/^caption/, 'table-caption'], [/^element caption/, 'table-caption'],
  [/^selector /, 'css-selectors'], [/^@supports|^@media|^@(?!page|top|bottom|footnote|font)/, 'css-at-rules'],
  [/^text with no line-height|^@\S+ with no line-height|line-height: normal$/, 'css-line-height'],
  [/^@page (?!content|property|@)[^:]*(:\w+)* ?\(not|^(size|bleed) in @page/, 'page-selectors'],
  [/^pages of one name with different/, 'page-width'],
  [/^(@(top|bottom)-\w+ )?content: |^@page @/, 'box-names'],
  [/^page reference|^a page reference/, 'number-reference'],
  [/^footnote without an id/, 'note-element'],
  [/^footnote call to a missing|^a call with no/, 'note-call'], [/^footnote without a call|^a call that does not/, 'note-call', 'advice'], [/^footnote call inside/, 'note-place', 'advice'],
  [/^characters no font/, 'font-coverage'], [/^text in .* with no font/, 'font-coverage'], 
  // Whether whoever made the file has a licence of their own is not in the file.
  [/may not be embedded$/, 'font-permission', 'advice'], [/^font .* does not say/, 'font-permission-unknown', 'advice'],
  [/^table-layout: fixed without/, 'table-auto', 'advice'], [/^an item with nothing/, 'space-empty', 'advice'],
  [/^(width|height|max-width|max-height|table-layout|border|border-spacing|border-collapse|background-color|vertical-align: \w+|unicode-bidi) on |^height on a row|^width on a table|^border or background/, 'css-place'],
  // Of the modules.
  [/^(comment|comments|text that points|something that is no comment)|data-pagehtml-(change|end|was|author|time|move)/, 'module:review'],
  [/^endnote|^string-set|^element\(|^position: running|running|^columns|^counter|^--pagehtml-column|^float|^position|^(min-height|align-content|overflow|shape-outside|writing-mode)/, 'module:layout'],
  [/^ruby|^rt |^a tab|^white-space/, 'module:type'],
  [/^field|^checkbox|data-pagehtml-(cite|file|formula|index|merge|field)/, 'module:fields'],
  [/equation|^(opacity|filter|rotate|scale|object-view-box|aspect-ratio)/, 'module:graphics'],
  [/^notes in a margin|note-area/, 'module:scholarly'],
  [/a margin in percent/, 'css-values'],
  [/^:root/, 'module:styles'],
  [/^property --x-|^attribute data-x-/, 'extension-name'],
  [/^(@\S+ |::marker )?(property|element|attribute) /, 'list-closed'],
];

/** A length in a unit the format does not have. */
const UNIT = /(?:^|[\s(,])[+-]?[\d.]+(?!(?:px|pt|pc|mm|cm|in|q|em|rem|deg|turn|rad|grad)\b)[a-z]+\b/i;

export function ruleOf(what: string): { rule: string; level: Level } {
  for (const [re, rule, level = 'error'] of RULES) if (re.test(what)) return { rule, level };
  // A value: of an attribute, which is one of the closed list, or of a property.
  if (/^[\w-]+="/.test(what)) return { rule: 'list-closed', level: 'error' };
  const v = /^(?:@\S+ |::marker )?[\w-]+: (.*)$/s.exec(what);
  return { rule: v && UNIT.test(v[1].replace(/"[^"]*"|'[^']*'|#[\da-f]+/gi, '')) ? 'css-units' : 'css-values', level: 'error' };
}

/** What binds a writer and no check of one file can say: a person looks, or whoever has the font's licence and the mind of the author. */
export const UNTESTED = ['claim-roles', 'extension-harmless', 'renderer-optional', 'element-heading', 'attr-lang', 'box-overlap', 'font-substitute'];
export const RULES_SAID = [...new Set(RULES.map(([, rule]) => rule))];
