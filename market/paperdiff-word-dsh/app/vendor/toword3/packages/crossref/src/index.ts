/**
 * @toword/crossref —— docx 自动加交叉引用。
 *
 * ⚠️ 服务端专有。这里的能力一旦进了浏览器包，用户就能白嫖成品，
 * 与 @toword/render 同理，scripts/check-leak.sh 会盯着。
 */
export { analyze, convert, entryTexts, mentions, type ConvertResult, type ConvertOptions } from './convert.ts';
export { DocxError } from './pkg.ts';
export { CITE_BLUE, withColor, withHighlight, withoutSuperscript, withSuperscript } from './build.ts';
export { restyleCitations, type BracketChoice, type RestyleOptions, type SupChoice } from './restyle.ts';
