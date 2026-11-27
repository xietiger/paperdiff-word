import temml from 'temml';
import type { MathStyle } from './types.ts';

/**
 * LaTeX → MathML（Temml）。纯 JS，Node 与浏览器都能跑，所以放在 shared：
 * 服务端渲染 Word 成品要用，客户端的 Markdown 预览也要用。
 *
 * 注意：LaTeX → OMML 那一步（Word 原生公式的钥匙）不在这里，
 * 它在 @toword/render 里，只在服务端加载。
 */

export interface MathRenderResult {
  html: string;
  error?: string;
}

export function renderMathML(
  latex: string,
  display: boolean,
  style: MathStyle,
): MathRenderResult {
  try {
    const mathml = temml.renderToString(latex, {
      displayMode: display,
      throwOnError: true,
      xml: true,
      annotate: false,
    });
    return { html: mathml.replace(/^<math/, `<math style="font-size:${style.sizePt}pt"`) };
  } catch (e) {
    return { html: errorSpan(latex), error: (e as Error).message };
  }
}

export function errorSpan(latex: string): string {
  const esc = latex.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]!);
  return `<span style="color:#c00;font-family:'Courier New',monospace;">${esc}</span>`;
}
