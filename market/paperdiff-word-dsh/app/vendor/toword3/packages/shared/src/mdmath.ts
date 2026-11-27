import type MarkdownIt from 'markdown-it';
import type StateInline from 'markdown-it/lib/rules_inline/state_inline.mjs';
import type StateBlock from 'markdown-it/lib/rules_block/state_block.mjs';
import { markdownTextFormula } from './textmath.ts';

/**
 * markdown-it 的数学插件。AI 各家输出的定界符不统一，这里一次性全收：
 *   行内：$...$      \(...\)
 *   行间：$$...$$    \[...\]    \begin{align}...\end{align} 等环境
 *         以及**裸方括号** [ ... ]（见 detectOpener 里的说明）
 * 产出 math_inline / math_block 两种 token，content 为原始 LaTeX。
 */

const DISPLAY_ENVS = [
  'align', 'align*', 'aligned', 'equation', 'equation*', 'gather', 'gather*',
  'gathered', 'multline', 'multline*', 'split', 'cases', 'array', 'matrix',
  'pmatrix', 'bmatrix', 'vmatrix', 'Bmatrix', 'Vmatrix',
];

function isWhitespace(ch: string | undefined): boolean {
  return ch === undefined || /\s/.test(ch);
}

function isDigit(ch: string | undefined): boolean {
  return ch !== undefined && ch >= '0' && ch <= '9';
}

/**
 * 这段内容像不像 LaTeX。**只给裸方括号用**，是它唯一的安全阀。
 * （`web/md` 的「深度修复」共用这一把尺子：修复与渲染必须用同一个判据，
 *   否则会出现「修了却不认」「认了却没修」这种对不上的怪事。）
 *
 * `[` 在 Markdown 里是链接语法、在正文里是引用标号（[1]、[见附录]、[^1] 脚注），
 * 无条件当公式会把正常文本毁掉，所以这里卡得很保守。
 *
 * 两种误判的代价不对等，判据要往「宁可漏」的一侧偏：
 *   漏判 —— 公式仍以纯文本显示，和用户现在看到的一样，至少他知道要去改源文；
 *   误判 —— 一句正常的话被送进 Temml，渲染成一串斜体乱码甚至直接报错，
 *           夹在正文中间，比漏判更难发现、也更难解释。
 */
export function looksLikeLatex(s: string): boolean {
  // 反斜杠命令是最硬的信号：正文里几乎不会出现反斜杠。
  //
  // ⚠️ 不能只认 \字母。LaTeX 里大量命令的后面不是字母，尤其是间距类：
  //   \  (转义空格，AI 写英文词组时最常用)、\\ 换行、\, \; \: \! 细调间距、
  //   \{ \} \% \$ \& \# \_ 转义符号。
  // 漏掉它们的后果很具体：`[ Green\ Electricity-Computing\ Mismatch ]`
  // 整段只有 \空格 一种标记，按「必须跟字母」判就会被当成正文丢出去。
  if (/\\(?:[a-zA-Z]|[\s\\,;:!{}%$&#_^~|()[\]-])/.test(s)) return true;
  // 含中文的一律不认 —— [见附录_A] 这类只可能是正文
  if (/[一-鿿]/.test(s)) return false;
  // 等号：独占一行的方括号里出现 = ，基本只可能是式子。
  // [ CF=f(WindSpeed) ] 这种没有上下标、没有命令的定义式全靠这一条。
  if (/=/.test(s)) return true;
  // 剩下的要求「上下标」和「运算符」同时出现。
  // 这样 [Table_1]、[^1] 被挡在外面，而 [ x_1 + x_2 ] 仍然认得出。
  return /[\^_]/.test(s) && /[+\-*/<>]/.test(s);
}

/** 从 pos 起找到未被反斜杠转义的 marker */
function findClose(src: string, pos: number, marker: string): number {
  let i = pos;
  while (i < src.length) {
    const idx = src.indexOf(marker, i);
    if (idx < 0) return -1;
    let backslashes = 0;
    for (let j = idx - 1; j >= 0 && src[j] === '\\'; j--) backslashes++;
    if (backslashes % 2 === 0) return idx;
    i = idx + 1;
  }
  return -1;
}

function mathInline(state: StateInline, silent: boolean): boolean {
  const src = state.src;
  const start = state.pos;

  // \( ... \)
  if (src.startsWith('\\(', start)) {
    const close = findCloseParen(src, start + 2);
    if (close < 0) return false;
    if (!silent) pushInline(state, src.slice(start + 2, close));
    state.pos = close + 2;
    return true;
  }

  if (src[start] !== '$') return false;

  // $$ ... $$ 出现在行内时也按行间公式处理
  if (src[start + 1] === '$') {
    const close = findClose(src, start + 2, '$$');
    if (close < 0) return false;
    const content = src.slice(start + 2, close);
    if (!content.trim()) return false;
    if (!silent) {
      const token = state.push('math_block_inline', 'div', 0);
      token.content = content.trim();
      token.markup = '$$';
    }
    state.pos = close + 2;
    return true;
  }

  // $ ... $：靠「紧邻非空白 + 闭合符后非数字」把货币金额排除掉
  if (isWhitespace(src[start + 1])) return false;
  const close = findClose(src, start + 1, '$');
  if (close < 0) return false;
  if (isWhitespace(src[close - 1])) return false;
  if (isDigit(src[close + 1])) return false;
  const content = src.slice(start + 1, close);
  if (!content.trim()) return false;
  if (!silent) pushInline(state, content);
  state.pos = close + 1;
  return true;
}

function findCloseParen(src: string, pos: number): number {
  let i = pos;
  while (i < src.length) {
    const idx = src.indexOf('\\)', i);
    if (idx < 0) return -1;
    return idx;
  }
  return -1;
}

function pushInline(state: StateInline, content: string): void {
  const token = state.push('math_inline', 'span', 0);
  token.content = content.trim();
  token.markup = '$';
}

function mathBlock(state: StateBlock, startLine: number, endLine: number, silent: boolean): boolean {
  const pos = state.bMarks[startLine] + state.tShift[startLine];
  const max = state.eMarks[startLine];
  if (state.sCount[startLine] - state.blkIndent >= 4) return false;

  const firstLine = state.src.slice(pos, max);
  const opener = detectOpener(firstLine);
  if (!opener) return false;

  const { open, close, rest, closeAlone, accept } = opener;
  const chunks: string[] = [];
  let line = startLine;
  let found = false;

  // 首行内就闭合的情况，如 $$x^2$$。
  // closeAlone 的定界符不走这条：它要求闭合符独占一行。
  const closeInRest = closeAlone ? -1 : rest.indexOf(close);
  if (closeInRest >= 0) {
    chunks.push(rest.slice(0, closeInRest));
    found = true;
  } else {
    if (rest.trim()) chunks.push(rest);
    for (line = startLine + 1; line < endLine; line++) {
      const lp = state.bMarks[line] + state.tShift[line];
      const lm = state.eMarks[line];
      const text = state.src.slice(lp, lm);
      // 裸 ] 必须独占一行，否则 x[1] 里的 ] 会被当成闭合符
      const idx = closeAlone ? (text.trim() === close ? 0 : -1) : text.indexOf(close);
      if (idx >= 0) {
        if (text.slice(0, idx).trim()) chunks.push(text.slice(0, idx));
        found = true;
        break;
      }
      chunks.push(text);
    }
  }

  if (!found && open !== 'env') return false;

  const content = chunks.join('\n').trim();
  // accept 是裸方括号的安全阀：内容不像 LaTeX 就当普通段落，别误伤正文。
  // 必须放在 silent 之前 —— silent 模式下要是先答应了打断段落、
  // 正式解析时又反悔，这一段就被切成两半了。
  if (accept && !accept(content)) return false;
  if (silent) return true;

  const token = state.push('math_block', 'div', 0);
  token.content = content;
  token.markup = open;
  token.map = [startLine, line + 1];
  state.line = line + 1;
  return true;
}

interface Opener {
  open: string;
  close: string;
  rest: string;
  /** 闭合符必须独占一行（裸 ] 用） */
  closeAlone?: boolean;
  /** 收齐内容后的二次判定，返回 false 则放弃、退回普通段落 */
  accept?: (content: string) => boolean;
}

function detectOpener(firstLine: string): Opener | null {
  const trimmed = firstLine.trimStart();
  if (trimmed.startsWith('$$')) {
    return { open: '$$', close: '$$', rest: trimmed.slice(2) };
  }
  if (trimmed.startsWith('\\[')) {
    return { open: '\\[', close: '\\]', rest: trimmed.slice(2) };
  }
  const env = trimmed.match(/^\\begin\{([^}]+)\}/);
  if (env && DISPLAY_ENVS.includes(env[1])) {
    // 环境整体交给 Temml，闭合符包含在内容里
    return { open: 'env', close: `\\end{${env[1]}}`, rest: trimmed };
  }

  // ── 裸方括号 [ ... ]
  //
  // 为什么要收：AI 输出的行间公式本来是 \[ ... \]，但这段文字只要被
  // Markdown 渲染过一次（\[ 是「转义的左括号」，渲染成 [），或者用户从
  // 聊天界面复制粘贴，反斜杠就没了，到这里只剩 [ ... ]。用户看到的是
  // 「公式变成一行乱码」，而源头其实只是掉了两个反斜杠。
  //
  // 为什么危险：[ 是 Markdown 的链接语法，也是正文里的引用标号。
  // 所以这里卡得很死 —— 必须独占一行（或整行就是 [ ... ]），
  // 且内容要过 looksLikeLatex 那一关（在 mathBlock 里作为 accept 执行）。
  if (trimmed === '[') {
    return { open: '[', close: ']', rest: '', closeAlone: true, accept: looksLikeLatex };
  }
  // 整行形如 [ ... ]：左右方括号各出现一次，中间非空
  if (/^\[[^[\]]+\]$/.test(trimmed)) {
    return { open: '[', close: ']', rest: trimmed.slice(1), accept: looksLikeLatex };
  }
  return null;
}

/**
 * 文字写的公式：没有定界符、也不是 LaTeX，一行线性文字加行尾编号 ——
 * `sC_it = C_it / Σ_j C_jt；sG_it = G_it / Σ_j G_jt。 （1）`
 * 转成 LaTeX 后当行间公式（math_block）往下走，预览、导出、计费和普通公式一样；原编号用 \tag 原样保留。
 *
 * 只认单独成段的一行（下一行是空行或文末），判据见 textmath 的 markdownTextFormula：
 * 必须有编号、有等号、几乎没有汉字。不打断段落 —— 夹在正文中间的那行多半是句子的一部分。
 */
function textFormulaBlock(state: StateBlock, startLine: number, endLine: number, silent: boolean): boolean {
  if (state.sCount[startLine] - state.blkIndent >= 4) return false;
  const next = startLine + 1;
  if (next < endLine && !state.isEmpty(next)) return false;
  const line = state.src.slice(state.bMarks[startLine] + state.tShift[startLine], state.eMarks[startLine]);
  const hit = markdownTextFormula(line);
  if (!hit) return false;
  if (silent) return true;
  const token = state.push('math_block', 'div', 0);
  token.content = `${hit.latex} \\tag{${hit.tag}}`;
  token.markup = 'text';
  token.map = [startLine, next];
  state.line = next;
  return true;
}

export function mathPlugin(md: MarkdownIt): void {
  md.inline.ruler.before('escape', 'math_inline', mathInline);
  md.block.ruler.before('fence', 'math_block', mathBlock, {
    alt: ['paragraph', 'reference', 'blockquote', 'list'],
  });
  md.block.ruler.before('lheading', 'text_formula', textFormulaBlock);
}

export interface MathMeta {
  /** 剥掉编号指令后、真正交给渲染引擎的 LaTeX */
  latex: string;
  /** 是否参与自动编号 */
  numbered: boolean;
  /** \tag{...} 指定的自定义编号，优先于自动编号 */
  tag: string | null;
}

/**
 * 抽出公式里的编号指令。编号由渲染器统一排版，不交给数学引擎，
 * 否则编号的字体和位置就脱离样式方案的控制了。
 * 注意 \nonumber 在 align 里本是逐行生效，这里简化为整块不编号。
 */
export function parseMathMeta(raw: string): MathMeta {
  let latex = raw;
  let numbered = true;
  let tag: string | null = null;

  const tagMatch = latex.match(/\\tag\*?\{([^}]*)\}/);
  if (tagMatch) {
    tag = tagMatch[1];
    latex = latex.replace(tagMatch[0], '');
    numbered = false;
  }
  if (/\\(?:nonumber|notag)\b/.test(latex)) {
    numbered = false;
    latex = latex.replace(/\\(?:nonumber|notag)\b/g, '');
  }
  return { latex: latex.trim(), numbered, tag };
}

/** 环境类公式要把 \begin/\end 一起还给 Temml */
export function normalizeEnvContent(markup: string, content: string): string {
  if (markup !== 'env') return content;
  const env = content.match(/^\\begin\{([^}]+)\}/);
  if (!env) return content;
  return content.includes(`\\end{${env[1]}}`) ? content : `${content}\n\\end{${env[1]}}`;
}
