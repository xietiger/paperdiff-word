/**
 * 补 mathml2omml 的三个毛病。LaTeX → Word 公式走的是 temml（LaTeX → MathML）→ mathml2omml（MathML → OMML），
 * 「格式转换」导出 Word（@toword/render）和「一键排版」文字公式转 Word 公式（@toword/layout）都是这条路。
 *
 *  1. 求和 / 连乘 / 积分的「被加项」是空的。
 *     mathml2omml 只在 ∑ 后面紧跟一个 <mrow> 时才把它放进 <m:nary> 的 <m:e>；temml 不会这样分组
 *     （\sum_{h=1}^{L}N_h\sigma_h^2 生成的是三个并列的兄弟），结果 <m:e/> 是空的 ——
 *     Word / WPS 把空的 <m:e> 画成一个虚线占位框，紧接着才是 N_h σ_h²，用户看着像「多了好多空格」。
 *     → prepareMathML 把 ∑ 后面的项包进一个 <mrow>，到同一层的 + − = , 或没配对的右括号为止。
 *
 *  2. \bar \hat \tilde \vec \dot 变成了「上限」。
 *     temml 生成 <mover><mi>x</mi><mo>‾</mo></mover>，不带 accent="true"，mathml2omml 就当成
 *     <m:limUpp>（把 ‾ 当上限写在 x 头上），Word 里横线又细又高，WPS 里几乎看不见。
 *     → prepareMathML 补上 accent="true"，并把符号换成 Word 自己用的组合字符（\bar 是 U+0305），
 *       mathml2omml 就会写成 Word 原生的 <m:acc>。
 *
 *  3. \arg \max \sin \operatorname{…} 是斜体。
 *     MathML 里多字母的 <mi> 默认正体，mathml2omml 不管这个，写出来的 <m:r> 没有样式，Word 按变量排成斜体。
 *     这里不走 mathvariant="normal"：那样 mathml2omml 会在 <m:rPr> 前面写一个 <w:rPr/>，顺序不合 schema。
 *     → fixOmml 认 temml 在函数名后面加的 U+2061（函数应用，不可见），给那一段加 <m:sty m:val="p"/>（正体）。
 *
 *  4. {}^{14}C 这类左上标：底数是空的 <mrow></mrow>，同样被画成占位框。
 *     → 往空底数里放一个零宽空格（U+200B），排出来一样，但不再是「空」。mathml2omml 会把 U+200B 删掉，
 *       所以 prepareMathML 先放同样零宽、它不删的 U+2060，fixOmml 再换回 U+200B（Word、WPS 都认它是零宽）。
 *
 * prepareMathML 只认 temml 的输出：良构 XML、没有注释和 CDATA。不是完整的 XML 解析器。
 */

interface El {
  tag: string;
  /** 原样保留的属性串（含前导空格） */
  attrs: string;
  children: Node[];
  selfClosing: boolean;
}
type Node = El | string;

const isEl = (n: Node | undefined): n is El => typeof n === 'object' && n !== null;

function parse(xml: string): Node[] {
  const root: El = { tag: '#root', attrs: '', children: [], selfClosing: false };
  const stack: El[] = [root];
  const re = /<\/([\w:-]+)\s*>|<([\w:-]+)((?:\s+[^\s=>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const top = stack[stack.length - 1];
    if (m[1]) {
      if (stack.length > 1) stack.pop();
    } else if (m[2]) {
      const el: El = { tag: m[2], attrs: m[3] ?? '', children: [], selfClosing: m[4] === '/' };
      top.children.push(el);
      if (!el.selfClosing) stack.push(el);
    } else if (m[5]) {
      top.children.push(m[5]);
    }
  }
  return root.children;
}

function serialize(nodes: Node[]): string {
  return nodes
    .map((n) => (isEl(n)
      ? (n.selfClosing ? `<${n.tag}${n.attrs}/>` : `<${n.tag}${n.attrs}>${serialize(n.children)}</${n.tag}>`)
      : n))
    .join('');
}

const decode = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
  .replace(/&amp;/g, '&');

const textOf = (n: Node): string => (isEl(n) ? n.children.map(textOf).join('') : decode(n));
const elChildren = (e: El) => e.children.filter(isEl);
const getAttr = (e: El, name: string) => new RegExp(`\\s${name}\\s*=\\s*"([^"]*)"`).exec(e.attrs)?.[1];
function setAttr(e: El, name: string, value: string): void {
  const re = new RegExp(`(\\s${name}\\s*=\\s*)"[^"]*"`);
  e.attrs = re.test(e.attrs) ? e.attrs.replace(re, `$1"${value}"`) : `${e.attrs} ${name}="${value}"`;
}

// ───────── 1. 求和项

/** 和 mathml2omml 的 NARY_REGEXP 同一批字符：∏ ∐ ∑、∩ ∪ ∫ ∬ ∭ ∮ …、⋀ ⋁ ⋂ ⋃ */
const NARY = /^[\u220F-\u2211\u2229-\u2233\u22C0-\u22C3]$/;
const SCRIPTED = new Set(['msub', 'msup', 'msubsup', 'munder', 'mover', 'munderover']);
/** 子元素是「一行」的容器（MathML 的 inferred mrow）。mfrac、msub 这类按位置取子元素的不能动 */
const ROW_LIKE = new Set(['math', 'mrow', 'mstyle', 'mtd', 'msqrt', 'menclose', 'mpadded', 'mphantom', 'merror']);
/** 同一层遇到这些就结束求和项。不含 | ：它既能开也能关（|x|），当普通字符吸进去 */
const STOP = new Set(['+', '-', '−', '±', '∓', '=', '≠', '<', '>', '≤', '≥', '≪', '≫',
  '≈', '≡', '∼', '≃', '≅', '∝', '→', '⇒', '⇔', '⟹', '⟺', ',', ';', ':', '∈', '∉']);
const OPEN = new Set(['(', '[', '{', '⟨', '⌊', '⌈']);
const CLOSE = new Set([')', ']', '}', '⟩', '⌋', '⌉']);

function isNary(e: El): boolean {
  if (!SCRIPTED.has(e.tag)) return false;
  const base = elChildren(e)[0];
  return !!base && base.tag === 'mo' && NARY.test(textOf(base).trim())
    && getAttr(e, 'accent') !== 'true' && getAttr(e, 'accentunder') !== 'true';
}

/** 这个兄弟元素作为运算符 / 括号时的文字。]^2 这种右括号带上标的，取底下那个 mo */
function opText(n: Node): string | null {
  if (!isEl(n)) return null;
  if (n.tag === 'mo') return textOf(n).trim();
  if (SCRIPTED.has(n.tag)) {
    const base = elChildren(n)[0];
    if (base?.tag === 'mo') return textOf(base).trim();
  }
  return null;
}

function wrapNary(e: El): void {
  if (ROW_LIKE.has(e.tag)) {
    const kids = e.children;
    for (let i = 0; i < kids.length; i++) {
      let k = kids[i];
      // 只有下标的 \sum_{i}，temml 会再套一层只装着它的 <mrow>。mathml2omml 认的是「前一个兄弟是 nary」，
      // 隔着这层壳就认不出来，先拆掉
      if (isEl(k) && k.tag === 'mrow' && k.attrs.trim() === '') {
        const inner = elChildren(k);
        const onlyEl = k.children.every((c) => isEl(c) || !c.trim());
        if (onlyEl && inner.length === 1 && isNary(inner[0])) kids[i] = k = inner[0];
      }
      if (!isEl(k) || !isNary(k)) continue;
      // 收集求和项：到同一层的 STOP 运算符，或者一个没配对的右括号为止
      let j = i + 1;
      let depth = 0;
      for (; j < kids.length; j++) {
        const op = opText(kids[j]);
        if (op === null) continue;
        if (OPEN.has(op)) depth++;
        else if (CLOSE.has(op)) { if (depth === 0) break; depth--; }
        else if (depth === 0 && STOP.has(op)) break;
      }
      const body = kids.slice(i + 1, j);
      // 只有一个、而且本来就是 <mrow>：mathml2omml 自己会放进去
      if (!body.some(isEl) || (body.length === 1 && isEl(body[0]) && body[0].tag === 'mrow')) continue;
      const row: El = { tag: 'mrow', attrs: '', children: body, selfClosing: false };
      kids.splice(i + 1, body.length, row);
      // 求和项里还可能套着求和（\sum_i\sum_j x_{ij}），下面递归时会接着处理 row
    }
  }
  for (const c of e.children) if (isEl(c)) wrapNary(c);
}

// ───────── 2. 重音

/**
 * temml 的重音符号 → Word <m:acc> 用的组合字符。
 * \bar 例外：先统一成 ‾ 交给 mathml2omml —— 它见到 U+0305 / U+00AF 会走一个写坏了的 <m:bar> 分支
 * （<m:sSup> 里配了个 <m:sub/>），‾ 则正常出 <m:acc>，之后 fixOmml 再把 ‾ 换成 U+0305。
 */
const ACCENT: Record<string, string> = {
  '\u203E': '\u203E', '\u00AF': '\u203E', '\u02C9': '\u203E', // \bar：‾ ¯ ˉ
  '^': '\u0302', '\u02C6': '\u0302',                      // \hat \widehat
  '~': '\u0303', '\u02DC': '\u0303',                      // \tilde \widetilde
  '\u02D9': '\u0307',                                      // \dot：˙
  '\u00A8': '\u0308',                                      // \ddot：¨
  '\u2192': '\u20D7', '\u20D7': '\u20D7',                 // \vec：→
  '\u02C7': '\u030C',                                      // \check：ˇ
  '\u02D8': '\u0306',                                      // \breve：˘
  '\u00B4': '\u0301', '\u02CA': '\u0301',                 // \acute：´ ˊ
  '`': '\u0300', '\u02CB': '\u0300',                      // \grave：` ˋ
};

function fixAccents(e: El): void {
  if (e.tag === 'mover') {
    const [base, over] = elChildren(e);
    const ch = over && over.tag === 'mo' ? ACCENT[textOf(over).trim()] : undefined;
    if (base && ch && !isNary(e)) {
      setAttr(e, 'accent', 'true');
      over.children = [ch];
    }
  }
  for (const c of e.children) if (isEl(c)) fixAccents(c);
}

// ───────── 4. 空底数

const isBlank = (e: El) => e.children.every((c) => !isEl(c) && !c.trim());

function fillEmptyBase(e: El): void {
  if (e.tag === 'msub' || e.tag === 'msup' || e.tag === 'msubsup') {
    const base = elChildren(e)[0];
    if (base && base.tag === 'mrow' && isBlank(base)) base.children = [{ tag: 'mi', attrs: '', children: ['\u2060'], selfClosing: false }];
  }
  for (const c of e.children) if (isEl(c)) fillEmptyBase(c);
}

/** 交给 mathml2omml 之前先过一遍（见文件头 1、2、4） */
export function prepareMathML(mathml: string): string {
  try {
    const nodes = parse(mathml);
    for (const n of nodes) {
      if (!isEl(n)) continue;
      fixAccents(n);
      fillEmptyBase(n);
      wrapNary(n);
    }
    return serialize(nodes);
  } catch {
    // 整理失败就原样交出去：最坏是老样子（占位框、细横线），不至于整条公式没了
    return mathml;
  }
}

// ───────── 3. 函数名正体

/**
 * mathml2omml 出来的 OMML 再过一遍（见文件头 2、3、4）。
 * 空底数的 U+2060 换回 U+200B；\bar 的重音符号换成 U+0305；
 * 二是「名字 + U+2061」那一段改成正体，U+2061 去掉 —— WPS 有的字体没有这个字形，会画成方框。
 * 名字前面可能粘着别的字符（mathml2omml 会把相邻的普通字符并成一段），拆成两段，前面那段保持原样。
 */
export function fixOmml(omml: string): string {
  return omml
    // 空底数里的占位（见文件头 4）
    .replace(/<m:t( xml:space="preserve")?>\u2060<\/m:t>/g, '<m:t$1>\u200B</m:t>')
    // \bar 的重音符号换回 Word 自己用的 U+0305（见 ACCENT 的说明）
    .replace(/<m:chr m:val="\u203E"\/>/g, '<m:chr m:val="\u0305"/>')
    // 函数名改正体，U+2061 去掉
    .replace(
      /<m:r><m:t( xml:space="preserve")?>([^<]*?)([A-Za-z]{2,})\u2061<\/m:t><\/m:r>/g,
      (_, sp = '', before: string, name: string) =>
        (before ? `<m:r><m:t${sp}>${before}</m:t></m:r>` : '')
        + `<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t${sp}>${name}</m:t></m:r>`,
    );
}
