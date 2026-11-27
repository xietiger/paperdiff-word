/**
 * LaTeX → OMML（Word 原生公式）。只在服务端：这是把文字公式变成 Word 公式的那一步，
 * 和改写 docx 一样不进浏览器包（预览只用 LaTeX → MathML，见 shared 的 renderMathML）。
 *
 * 和 @toword/render 的 renderOMMLForOoxml 是同一条路（temml → MathML → mathml2omml），
 * 那条路「格式转换」导出 Word 时已经在 Windows / macOS 版 Word 里实测过。
 * 不直接依赖 render 包：一键排版用不着 Markdown 那一整套。
 */
import { mml2omml } from 'mathml2omml';
import temml from 'temml';
import { FORMULA_LATEX_MAX } from '@toword/shared/textmath';
import { fixOmml, prepareMathML } from '@toword/shared/ommlfix';

/**
 * @returns 一个 <m:oMath>…</m:oMath>（行内公式，后面要跟制表位和编号）；排不出来返回 null
 */
export function latexToOmml(latex: string): string | null {
  if (!latex.trim() || latex.length > FORMULA_LATEX_MAX) return null;
  try {
    // trust 默认 false：\href、\url、\includegraphics 这类会被当错误，不会往文档里塞链接
    const mathml = temml.renderToString(latex, { displayMode: false, throwOnError: true, xml: true, annotate: false, wrap: 'none' });
    // prepareMathML / fixOmml：求和项、重音、函数名正体（mathml2omml 的毛病，见 ommlfix.ts）
    const omml = mml2omml(prepareMathML(mathml));
    const m = /<m:oMath\b[\s\S]*<\/m:oMath>/.exec(omml);
    if (!m) return null;
    return sanitize(m[0]);
  } catch {
    return null;
  }
}

/** 与 @toword/render 的 sanitizeOMML 相同：mathml2omml 的几个毛病 */
function sanitize(omml: string): string {
  return fixOmml(omml)
    // mathvariant="normal" 会写出非法的 m:val="undefined"
    .replace(/m:val="undefined"/g, 'm:val="p"')
    // <m:t> 里的 < > & 不转义（\Delta<0），直接写进 XML 会坏掉
    .replace(/(<m:t\b[^>]*>)([\s\S]*?)(<\/m:t>)/g, (_, open: string, text: string, close: string) =>
      open + text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + close);
}
