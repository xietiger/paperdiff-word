/**
 * 「文字写的公式」→ LaTeX。一键排版把它们转成 Word 原生公式（OMML）用。
 *
 * 很多论文的公式不是用公式编辑器写的，而是一行文字：`dₘ = 2fm / [4 + π(kₚ − 1)]        (1)`
 * —— 下标是 Unicode 下标字母（ₘ）或者 Word 的「下标」格式，分式写成斜杠，编号靠一串空格推到右边。
 * 这里分三步：
 *
 *   1. textFormulaOf   段落 → 「写法」（一行线性文字）+ 编号 + 句末标点。Word「下标 / 上标」格式
 *                      换成 Unicode 下标字母，没有对应字母的写成 `_(…)` / `^(…)`
 *   2. linearToLatex   写法 → LaTeX。规则和 Word 公式的「线性格式」一个思路：
 *                      `/` 两边各取一个操作数成分式（只起分组作用的括号去掉）、`_` `^` 跟一个操作数、
 *                      `√` / sqrt 跟一个操作数；希腊字母、运算符换成公式符号；sin、arctan、ln 用正体；
 *                      紧贴在变量后面的汉字当下标（β上帮 → β_上帮）
 *   3. LaTeX → MathML（预览，temml）/ OMML（导出，服务端 @toword/layout）
 *
 * 预览和导出调的是同一个函数，所以用户在预览里看到的公式就是导出的公式。
 * 规则猜不准的（分母该吃到哪、汉字是不是下标）用户可以在编辑框里改「写法」或直接可视化编辑。
 */
import type { Inline } from './layout.ts';

// ───────────────────────────────────────────────── 字符表

/** Unicode 下标字母 → 普通字符 */
const SUB: Record<string, string> = {
  '₀': '0', '₁': '1', '₂': '2', '₃': '3', '₄': '4', '₅': '5', '₆': '6', '₇': '7', '₈': '8', '₉': '9',
  '₊': '+', '₋': '-', '₌': '=', '₍': '(', '₎': ')',
  'ₐ': 'a', 'ₑ': 'e', 'ₒ': 'o', 'ₓ': 'x', 'ₔ': 'ə', 'ₕ': 'h', 'ₖ': 'k', 'ₗ': 'l', 'ₘ': 'm', 'ₙ': 'n',
  'ₚ': 'p', 'ₛ': 's', 'ₜ': 't', 'ᵢ': 'i', 'ᵣ': 'r', 'ᵤ': 'u', 'ᵥ': 'v', 'ⱼ': 'j',
  'ᵦ': 'β', 'ᵧ': 'γ', 'ᵨ': 'ρ', 'ᵩ': 'φ', 'ᵪ': 'χ',
};
const SUP: Record<string, string> = {
  '⁰': '0', '¹': '1', '²': '2', '³': '3', '⁴': '4', '⁵': '5', '⁶': '6', '⁷': '7', '⁸': '8', '⁹': '9',
  '⁺': '+', '⁻': '-', '⁼': '=', '⁽': '(', '⁾': ')', 'ⁿ': 'n', 'ⁱ': 'i',
};
const TO_SUB = Object.fromEntries(Object.entries(SUB).map(([k, v]) => [v, k]));
const TO_SUP = Object.fromEntries(Object.entries(SUP).map(([k, v]) => [v, k]));

const GREEK: Record<string, string> = {
  α: 'alpha', β: 'beta', γ: 'gamma', δ: 'delta', ε: 'varepsilon', ϵ: 'epsilon', ζ: 'zeta', η: 'eta',
  θ: 'theta', ϑ: 'vartheta', ι: 'iota', κ: 'kappa', λ: 'lambda', μ: 'mu', ν: 'nu', ξ: 'xi', π: 'pi',
  ρ: 'rho', σ: 'sigma', ς: 'varsigma', τ: 'tau', υ: 'upsilon', φ: 'varphi', ϕ: 'phi', χ: 'chi', ψ: 'psi', ω: 'omega',
  Γ: 'Gamma', Δ: 'Delta', Θ: 'Theta', Λ: 'Lambda', Ξ: 'Xi', Π: 'Pi', Σ: 'Sigma', Υ: 'Upsilon', Φ: 'Phi', Ψ: 'Psi', Ω: 'Omega',
};

/** 运算符与关系符：分式的分子分母到这里为止 */
const OPS: Record<string, string> = {
  '=': '=', '+': '+', '-': '-', '−': '-', '–': '-', '±': '\\pm ', '∓': '\\mp ', '×': '\\times ', '·': '\\cdot ',
  '⋅': '\\cdot ', '÷': '\\div ', '<': '<', '>': '>', '≤': '\\le ', '≥': '\\ge ', '⩽': '\\le ', '⩾': '\\ge ',
  '≠': '\\ne ', '≈': '\\approx ', '≡': '\\equiv ', '∝': '\\propto ', '→': '\\to ', '∈': '\\in ',
  ',': ',', '，': ',', ';': ';', '；': ';', ':': ':', '：': ':',
};

/** 其余符号：不当运算符，是操作数的一部分 */
const SYMBOLS: Record<string, string> = {
  '∞': '\\infty ', '∂': '\\partial ', '∇': '\\nabla ', '∑': '\\sum ', '∏': '\\prod ', '∫': '\\int ',
  '½': '\\frac{1}{2}', '⅓': '\\frac{1}{3}', '¼': '\\frac{1}{4}', '¾': '\\frac{3}{4}',
  '%': '\\%', '#': '\\#', '$': '\\$', '&': '\\&', '~': '\\sim ', '…': '\\ldots ', '⋯': '\\cdots ',
  '′': "'", '″': "''", '℃': '{}^{\\circ}\\mathrm{C}',
};

/** 函数名：正体。按长的在前排，「arctan」先于「tan」 */
const FUNCS = ['arcsin', 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'sin', 'cos', 'tan', 'cot', 'sec', 'csc',
  'ln', 'lg', 'log', 'exp', 'max', 'min', 'lim', 'det', 'sup', 'inf'];
const FUNC_RE = new RegExp(`^(?:${FUNCS.join('|')})(?![A-Za-z])`);

const OPEN: Record<string, string> = { '(': '(', '（': '(', '[': '[', '【': '[', '{': '{', '［': '[', '｛': '{' };
const CLOSE: Record<string, string> = { ')': ')', '）': ')', ']': ']', '】': ']', '}': '}', '］': ']', '｝': '}' };
const CJK = /[㐀-鿿]/;

// ───────────────────────────────────────────────── 段落 → 写法

/** 公式编号：(1)  （2-1）  (3.2) —— 写在行尾 */
const EQ_NO_RE = /[\s　]*[（(]\s*[A-Za-z]?\d+(?:\s*[.\-–—．]\s*\d+)*\s*[）)]\s*$/;
/** 公式后面的句读：「，」「。」—— 留在公式外面 */
const TAIL_RE = /[\s　]*[，,。．.;；]$/;

export interface TextFormula {
  /** 写法：一行线性文字（不含编号和句末标点） */
  linear: string;
  /** 原来的编号「(1)」，没有就是空串 */
  number: string;
  /** 公式后的标点 */
  tail: string;
}

/**
 * 这一段是不是「文字写的公式」，是的话拆成写法 + 编号。
 * 段里有 Word 公式、MathType 对象、图片、脚注的不算 —— 那些本来就是公式（或别的东西），原样保留
 */
export function textFormulaOf(p: { runs: Inline[] }): TextFormula | null {
  let text = '';
  for (const r of p.runs) {
    if (r.k === 'tab') { text += ' '; continue; }
    if (r.k === 'br') return null;
    if (r.k !== 't') return null;
    if (r.sub || r.sup) text += script(r.s, r.sub ? 'sub' : 'sup');
    else text += r.s;
  }
  return textFormulaOfText(text);
}

/** 同上，输入是一行纯文字（格式转换里 Markdown 的一段） */
export function textFormulaOfText(raw: string): TextFormula | null {
  const text = raw.replace(/[\s　 ]+/g, ' ').trim();
  if (!text) return null;
  const no = EQ_NO_RE.exec(text);
  let body = no ? text.slice(0, no.index) : text;
  const tail = TAIL_RE.exec(body)?.[0].trim() ?? '';
  if (tail) body = body.replace(TAIL_RE, '');
  body = body.trim();
  if (!body) return null;
  return { linear: body, number: no ? no[0].trim() : '', tail };
}

/** Word 的下标 / 上标格式 → Unicode 下标字母；有字符没有对应的下标字母，就写成 _(…) */
function script(s: string, kind: 'sub' | 'sup'): string {
  const map = kind === 'sub' ? TO_SUB : TO_SUP;
  const t = s.trim();
  if (!t) return s;
  if ([...t].every((c) => map[c])) return [...t].map((c) => map[c]).join('');
  return `${kind === 'sub' ? '_' : '^'}(${t})`;
}

/**
 * 看着像不像一行文字公式（自动识别用，宁可少认）：
 * 行尾有编号、有等号（或不等号），不长、几乎没有汉字，也不是句子
 */
export function looksLikeTextFormula(p: { runs: Inline[] }): boolean {
  const f = textFormulaOf(p);
  if (!f || !f.number) return false;
  const s = f.linear;
  if ([...s].length > 120) return false;
  if (!/[=<>≤≥≈≠]/.test(s)) return false;
  if ((s.match(/[㐀-鿿]/g) ?? []).length > 6) return false;
  if (/[，。；：、？！]|式中|其中|如下/.test(s)) return false;
  // 开头得是变量：字母、希腊字母，或者带下标的
  return /^[A-Za-zα-ωΑ-Ω]/.test(s);
}

/**
 * 格式转换（Markdown）用：独占一段、行尾带编号的文字公式 → LaTeX + 原编号。
 *
 * 判据和 looksLikeTextFormula 一样，只多认两种 AI 稿子里常见的写法：
 *   - 一行并列几个式子，用「；」隔开：`sC_it = C_it / Σ_j C_jt；sG_it = G_it / Σ_j G_jt。（1）`
 *     → 拆开逐个转，排进同一个公式、中间空一格
 *   - 括号或绝对值开头：`(1/5)ln(GCSM_i,2024 / GCSM_i,2019) = a + b ln(GCSM_i,2019) + e_i。（3）`
 * 没有编号的不认：正文里的「x = 1」太多，宁可漏
 */
export function markdownTextFormula(line: string): { latex: string; tag: string } | null {
  // Markdown 转义（C\_it、\*）先还原
  const f = textFormulaOfText(line.replace(/\\([\\_*|[\]()^])/g, '$1'));
  if (!f || !f.number) return null;
  const parts = f.linear.split(/\s*[；;]\s*/).map((x) => x.replace(TAIL_RE, '').trim()).filter(Boolean);
  if (!parts.length) return null;
  for (const s of parts) {
    if ([...s].length > 120) return null;
    if (!/[=<>≤≥≈≠]/.test(s)) return null;
    if ((s.match(/[㐀-鿿]/g) ?? []).length > 6) return null;
    if (/[，。：、？！]|式中|其中|如下/.test(s)) return null;
    if (!/^[A-Za-zα-ωΑ-Ω(（|]/.test(s)) return null;
    // 英文句子：两个单词挨着（Note that x = 2 in this case）。公式里只有 ln x、b ln(…) 这种函数名挨着变量
    const words = s.split(/\s+/);
    const isWord = (w: string | undefined) => !!w && /^[A-Za-z]{2,}$/.test(w) && !FUNCS.includes(w);
    if (words.some((w, i) => isWord(w) && isWord(words[i + 1]))) return null;
  }
  const latex = parts.map((x) => linearToLatex(x, { uprightWords: true })).join(',\\quad ');
  return latex.length > FORMULA_LATEX_MAX ? null : { latex, tag: f.number };
}

// ───────────────────────────────────────────────── 写法 → LaTeX

type Tok =
  | { k: 'atom'; t: string; space: boolean }
  | { k: 'op'; t: string }
  | { k: 'open'; t: string }
  | { k: 'close'; t: string }
  | { k: 'slash' }
  /** 直接接在前一个东西上的下标 / 上标（Unicode 下标字母、汉字下标、° ′） */
  | { k: 'attach'; t: string }
  /** 后面跟一个操作数的：_ ^ √ */
  | { k: 'prefix'; t: '_' | '^' | 'sqrt' };

function lex(src: string): Tok[] {
  const out: Tok[] = [];
  const cs = [...src];
  let space = false;
  for (let i = 0; i < cs.length;) {
    const c = cs[i];
    if (/\s/.test(c)) { space = true; i++; continue; }
    const rest = cs.slice(i, i + 12).join('');

    // LaTeX 命令（用户在写法里直接打 \alpha）
    const cmd = /^\\([A-Za-z]+)/.exec(rest);
    if (cmd) {
      out.push({ k: 'atom', t: `\\${cmd[1]} `, space });
      i += cmd[0].length;
      space = false;
      continue;
    }
    // 函数名：前面不能紧贴字母（「basin」里的 sin 不算）
    const prev = cs[i - 1] ?? '';
    const fn = /[A-Za-z]/.test(prev) ? null : FUNC_RE.exec(rest);
    if (fn) {
      out.push({ k: 'atom', t: `\\${fn[0]} `, space });
      i += fn[0].length;
      space = false;
      continue;
    }
    if (/^sqrt(?![A-Za-z])/.test(rest) && !/[A-Za-z]/.test(prev)) { out.push({ k: 'prefix', t: 'sqrt' }); i += 4; space = false; continue; }
    if (c === '√') { out.push({ k: 'prefix', t: 'sqrt' }); i++; space = false; continue; }

    // 一串 Unicode 下标 / 上标字母
    if (SUB[c] || SUP[c]) {
      const map = SUB[c] ? SUB : SUP;
      let run = '';
      while (i < cs.length && map[cs[i]]) run += map[cs[i++]];
      out.push({ k: 'attach', t: `${map === SUB ? '_' : '^'}{${latexOf(run)}}` });
      space = false;
      continue;
    }
    // 汉字：紧贴在变量后面的当下标（β上帮），否则当正文
    if (CJK.test(c)) {
      let run = '';
      while (i < cs.length && CJK.test(cs[i])) run += cs[i++];
      const last = out[out.length - 1];
      if (!space && last && (last.k === 'atom' || last.k === 'close' || last.k === 'attach')) out.push({ k: 'attach', t: `_{\\text{${run}}}` });
      else out.push({ k: 'atom', t: `\\text{${run}}`, space });
      space = false;
      continue;
    }
    if (c === '°') { out.push({ k: 'attach', t: '^{\\circ}' }); i++; space = false; continue; }
    // 面板数据的下标「个体,年份」：GCSM_i,2024 是 GCSM_{i,2024}，不是 GCSM_i 后面跟个逗号
    const panel = c === '_' ? /^_([A-Za-z]{1,3}),(\d{4})(?!\d)/.exec(rest) : null;
    if (panel) { out.push({ k: 'attach', t: `_{${panel[1]},${panel[2]}}` }); i += panel[0].length; space = false; continue; }
    if (c === '_' || c === '^') { out.push({ k: 'prefix', t: c }); i++; space = false; continue; }
    // Σ_j、Σ^n：紧跟上下标的 Σ 是求和号，不是希腊字母
    if (c === 'Σ' && (cs[i + 1] === '_' || cs[i + 1] === '^')) { out.push({ k: 'atom', t: '\\sum ', space }); i++; space = false; continue; }
    if (OPEN[c]) { out.push({ k: 'open', t: OPEN[c] }); i++; space = false; continue; }
    if (CLOSE[c]) { out.push({ k: 'close', t: CLOSE[c] }); i++; space = false; continue; }
    if (c === '/' || c === '∕') { out.push({ k: 'slash' }); i++; space = false; continue; }
    if (OPS[c]) { out.push({ k: 'op', t: OPS[c] }); i++; space = false; continue; }

    // 字母数字连成一串（2fm、0.0049mH、100）：一个操作数
    if (/[A-Za-z0-9.]/.test(c)) {
      let run = '';
      while (i < cs.length && /[A-Za-z0-9.]/.test(cs[i])) {
        // 一串字母里藏着函数名（「2tanθ」）：在函数名前断开
        if (run && /[A-Za-z]/.test(cs[i]) && !/[A-Za-z]/.test(run.at(-1)!) && FUNC_RE.test(cs.slice(i, i + 8).join(''))) break;
        run += cs[i++];
      }
      // Mean、Var 这种首字母大写的词是名称，排正体；当下标的（x_Max）不动，免得下标里套命令
      const word = mode.uprightWords && /^[A-Z][a-z]{2,}$/.test(run) && out.at(-1)?.k !== 'prefix';
      out.push({ k: 'atom', t: word ? `\\mathrm{${run}}` : run, space });
      space = false;
      continue;
    }
    if (GREEK[c]) { out.push({ k: 'atom', t: `\\${GREEK[c]} `, space }); i++; space = false; continue; }
    out.push({ k: 'atom', t: SYMBOLS[c] ?? c, space });
    i++;
    space = false;
  }
  return out;
}

/** 下标里的字符（已经是普通字符）转成 LaTeX：希腊字母换命令；整个是 max、min 这类词的用正体（σ_max） */
function latexOf(s: string): string {
  if (FUNCS.includes(s)) return `\\${s}`;
  return [...s].map((c) => (GREEK[c] ? `\\${GREEK[c]} ` : c)).join('').trim();
}

interface Node {
  latex: string;
  /** 括号组：分子分母里只起分组作用的括号要去掉，所以留着里面的内容 */
  inner?: string;
  op?: true;
  slash?: true;
  prefix?: '_' | '^' | 'sqrt';
  attach?: true;
}

const BRACKET: Record<string, [string, string]> = { '(': ['(', ')'], '[': ['[', ']'], '{': ['\\{', '\\}'] };

/** 括号配对成组。返回节点和读到哪儿了；多出来的右括号当普通字符 */
function group(toks: Tok[], from: number, close: string | null): { nodes: Node[]; next: number; closed: boolean } {
  const nodes: Node[] = [];
  let i = from;
  while (i < toks.length) {
    const t = toks[i];
    if (t.k === 'close') {
      if (close === t.t) return { nodes, next: i + 1, closed: true };
      nodes.push({ latex: t.t === '}' ? '\\}' : t.t });
      i++;
      continue;
    }
    if (t.k === 'open') {
      const want = t.t === '(' ? ')' : t.t === '[' ? ']' : '}';
      const g = group(toks, i + 1, want);
      const inner = join(g.nodes);
      const [l, r] = BRACKET[t.t];
      if (g.closed) nodes.push({ latex: `\\left${l}${inner}\\right${r}`, inner });
      else nodes.push({ latex: `${t.t === '{' ? '\\{' : t.t}${inner}` });
      i = g.next;
      continue;
    }
    switch (t.k) {
      case 'atom': nodes.push({ latex: t.t }); break;
      case 'op': nodes.push({ latex: t.t, op: true }); break;
      case 'slash': nodes.push({ latex: '/', slash: true }); break;
      case 'prefix': nodes.push({ latex: '', prefix: t.t }); break;
      case 'attach': nodes.push({ latex: t.t, attach: true }); break;
    }
    i++;
  }
  return { nodes, next: i, closed: false };
}

/** 一个操作数用在分子、分母、上下标、根号里时：外层只起分组作用的括号去掉 */
const bare = (n: Node) => n.inner ?? n.latex;

/**
 * 把上下标挂到前一个节点上。前一个是「2d」「mH」这种一串字母数字时只挂最后一个字母（2dₘ 是 2·d_m，
 * 不是 (2d)_m —— 导出到 Word 里底数只有 d，用户在 Word 里改着才顺手）；整串数字（10²）整个当底数
 */
function attachTo(out: Node[], script: string): void {
  const prev = out[out.length - 1];
  if (!prev || prev.op || prev.slash) { out.push({ latex: `{}${script}` }); return; }
  const m = prev.inner === undefined ? /^([A-Za-z0-9.]*?)([A-Za-z])$/.exec(prev.latex) : null;
  if (m && m[1]) {
    prev.latex = m[1];
    out.push({ latex: `${m[2]}${script}` });
    return;
  }
  // 求和、连乘、积分号不加花括号：{\sum}_{j} 会把下标排到求和号右边，而不是正下方
  const single = prev.latex.length === 1 || /^\\(?:sum|prod|int) ?$/.test(prev.latex);
  prev.latex = single ? `${prev.latex.trim()}${script}` : `{${prev.latex}}${script}`;
  delete prev.inner;
}

const FUNC_ATOM = new RegExp(`^\\\\(?:${FUNCS.join('|')}) $`);

function join(nodes: Node[]): string {
  // ① 上下标、根号：后缀贴到前一个节点上，前缀吃掉后一个节点
  const a: Node[] = [];
  for (let i = 0; i < nodes.length; i++) {
    const n = nodes[i];
    if (n.attach) { attachTo(a, n.latex); continue; }
    if (n.prefix) {
      const arg = nodes[i + 1];
      // 后面没东西可吃：当普通字符
      if (!arg || arg.op || arg.slash || arg.prefix) { a.push({ latex: n.prefix === 'sqrt' ? '\\surd ' : n.prefix === '_' ? '\\_' : '\\wedge ' }); continue; }
      i++;
      // x_1y：下标只取数字；x_li：取整串字母
      let body = bare(arg);
      let rest = '';
      if (!arg.inner && n.prefix !== 'sqrt') {
        const m = /^(\d+(?:\.\d+)?|[A-Za-z]+\d*|\\[A-Za-z]+ ?)(.*)$/.exec(arg.latex);
        if (m) { body = m[1].trim(); rest = m[2]; }
      }
      if (n.prefix === 'sqrt') { a.push({ latex: `\\sqrt{${body}}` }); continue; }
      attachTo(a, `${n.prefix}{${body}}`);
      if (rest) a.push({ latex: rest });
      continue;
    }
    a.push({ ...n });
  }

  // ② 分式：「/」左边往回吃到运算符为止，右边吃一个操作数（一组括号，或一串连着的字母数字符号）
  const b: Node[] = [];
  for (let i = 0; i < a.length; i++) {
    const n = a[i];
    if (!n.slash || mode.inline) { b.push(n); continue; }
    const num: Node[] = [];
    while (b.length && !b[b.length - 1].op) num.unshift(b.pop()!);
    const den: Node[] = [];
    while (i + 1 < a.length && !a[i + 1].op && !a[i + 1].slash) {
      const next = a[i + 1];
      // 分母是一组括号就只要这一组；是一串字母数字时，碰到括号组为止
      // 函数名后面的括号是它的自变量（1/sin(x)），一起进分母
      const fnArg = next.inner !== undefined && FUNC_ATOM.test(den[den.length - 1]?.latex ?? '');
      if (den.length && !fnArg && (next.inner !== undefined || den[0].inner !== undefined)) break;
      den.push(a[++i]);
    }
    if (!num.length || !den.length) { b.push(...num, { latex: '/' }, ...den); continue; }
    const side = (xs: Node[]) => (xs.length === 1 ? bare(xs[0]) : xs.map((x) => x.latex).join(''));
    b.push({ latex: `\\frac{${side(num)}}{${side(den)}}` });
  }
  return b.map((x) => x.latex).join('');
}

export interface LinearOptions {
  /** 句中公式：斜杠保持斜杠，不排成上下分式（夹在一行字里的分式会把字号压得很小） */
  inline?: boolean;
  /** 首字母大写的英文词（Mean、Var）排正体。格式转换用；一键排版不开，输出和以前一样 */
  uprightWords?: boolean;
}

/** 本次转换的选项。lex / group / join 互相递归，挨个传参太散；转换是同步的，用完即复原 */
let mode: LinearOptions = {};

/** 写法 → LaTeX。空串返回空串；语法再乱也会给出一个结果（最后由 temml 判断能不能排出来） */
export function linearToLatex(linear: string, options: LinearOptions = {}): string {
  const s = linear.trim();
  if (!s) return '';
  mode = options;
  try {
    return join(group(lex(s), 0, null).nodes)
      .replace(/\s+([=+\-<>,;:])/g, '$1')
      .replace(/\s{2,}/g, ' ')
      .trim();
  } finally {
    mode = {};
  }
}

// ───────────────────────────────────────────────── 句中的文字公式（格式转换「深度修复」用）

/** 中文、中文标点、全角符号：句中公式两边得有一边挨着它们 */
const CJK_EDGE = /[㐀-鿿　-〿＀-￯“”‘’—…·]/;
/** 公式里会出现的字符（不含汉字）：一串连着的就是一个候选 */
const INLINE_RUN = /[A-Za-z0-9α-ωΑ-ΩΣ_^=+\-*/<>≤≥≈≠|().,′ ]+/g;
/** 带下标的变量：C_it、Mean_t、x_1。下标最多 4 个字符，长的是 user_name 这种标识符 */
const SUBSCRIPT_VAR = /(?:^|[^A-Za-z0-9_])[A-Za-zα-ωΑ-Ω]{1,8}_[A-Za-z0-9]{1,4}(?![A-Za-z0-9_])/;
/** 等式：k=5、p<0.1 —— 左边是字母开头的名字 */
const EQUATION = /[A-Za-zα-ωΑ-Ω][A-Za-z0-9_]*\s*[=<>≤≥≈≠]\s*[-A-Za-z0-9α-ωΑ-Ω(]/;

export interface InlineTextFormula {
  /** 在这一行里的起止（含 start、不含 end） */
  start: number;
  end: number;
  /** 原文 */
  text: string;
  latex: string;
}

/**
 * 一行正文里夹在汉字中间的文字公式：「以变异系数CV_t = SD_t / Mean_t描述……」。
 *
 * 中文论文里，没写定界符的公式两头几乎总是汉字，这是最可靠的边界；再要求它有公式的样子
 * （带下标的变量，或者等式）。单个字母（城市i、年份t）不认 —— 和「A股」「X光」分不开。
 * skip 是不能碰的区间（行内代码、已有的 $…$、链接、网址），由调用方给。
 * 结果只是候选：格式转换把它们列进「深度修复」，用户逐条确认后才改原文。
 */
export function findInlineTextFormulas(line: string, skip: Array<[number, number]> = []): InlineTextFormula[] {
  const out: InlineTextFormula[] = [];
  for (const m of line.matchAll(INLINE_RUN)) {
    let start = m.index!;
    let text = m[0];
    // 去掉两头的空格和句读（英文逗号句号挨着汉字时是标点，不是公式的一部分）
    const lead = /^[\s.,]*/.exec(text)![0].length;
    start += lead;
    text = text.slice(lead).replace(/[\s.,]+$/, '');
    // 两头落单的括号是句子里的：「（见 x_1)」少见，「x_1)」挨着汉字的更可能是笔误，统一剥掉
    while (text.startsWith('(') && !text.includes(')')) { text = text.slice(1); start++; }
    while (text.endsWith(')') && !text.includes('(')) text = text.slice(0, -1);
    text = text.trim();
    if (!text) continue;
    const end = start + text.length;
    if (skip.some(([a, b]) => start < b && end > a)) continue;

    const before = line[start - 1];
    const after = line[end];
    const cjkBefore = before !== undefined && CJK_EDGE.test(before);
    const cjkAfter = after !== undefined && CJK_EDGE.test(after);
    // 两头都得是汉字（或行首行尾），而且至少一头真挨着汉字 —— 英文句子整行都是候选，靠这条挡掉
    if (!(cjkBefore || before === undefined || /\s/.test(before))) continue;
    if (!(cjkAfter || after === undefined || /\s/.test(after))) continue;
    if (!cjkBefore && !cjkAfter) continue;

    if (!SUBSCRIPT_VAR.test(text) && !EQUATION.test(text)) continue;
    // 文件名、网址、邮箱、两个英文单词挨着的句子片段
    if (/\.[A-Za-z]{2,4}\b|:\/\/|@/.test(text)) continue;
    const words = text.split(/\s+/);
    const isWord = (w: string | undefined) => !!w && /^[A-Za-z]{2,}$/.test(w) && !FUNCS.includes(w);
    if (words.some((w, i) => isWord(w) && isWord(words[i + 1]))) continue;
    // snake_case 标识符：两边都是 3 个以上的小写字母（user_name、max_iter）
    if (/(?:^|[^A-Za-z])[a-z]{3,}_[a-z]{3,}/.test(text)) continue;

    const latex = linearToLatex(text, { inline: true, uprightWords: true });
    if (!latex || latex.length > FORMULA_LATEX_MAX) continue;
    out.push({ start, end, text, latex });
  }
  return out;
}

/** LaTeX 最长多少：再长就不是一个公式了（也防止有人往文档里塞东西） */
export const FORMULA_LATEX_MAX = 2000;
