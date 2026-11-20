/**
 * OMML → MathML，只给预览用。
 *
 * 浏览器画不了 Word 的原生公式（m:oMath），不转的话预览里公式全是空白，
 * 用户会以为排版把公式弄丢了。导出时公式一个字节都不碰 —— 这里转坏了也只影响预览。
 *
 * 覆盖论文里常见的结构：分式、上下标、根式、括号、求和积分、函数、重音、矩阵、方程组。
 * 不认识的结构退化成「把子元素依次排出来」，至少字符都在。
 */
import { scanTags } from '@toword/crossref/xml';
import { attr, decodeEntities } from './xmlutil.ts';

interface Node {
  name: string;
  tag: string;
  kids: Node[];
  text: string;
}

/** 把一段 OMML 解析成树。只读、只转预览，所以不必像改写那样斤斤计较字节 */
function parse(xml: string): Node {
  const root: Node = { name: '#root', tag: '', kids: [], text: '' };
  const stack: Node[] = [root];
  let last = 0;
  for (const t of scanTags(xml)) {
    const top = stack[stack.length - 1];
    if (t.start > last) top.text += xml.slice(last, t.start);
    last = t.end;
    if (t.closing) {
      if (stack.length > 1) stack.pop();
      continue;
    }
    const node: Node = { name: t.name, tag: xml.slice(t.start, t.end), kids: [], text: '' };
    top.kids.push(node);
    if (!t.selfClosing) stack.push(node);
  }
  return root;
}

const kid = (n: Node, name: string): Node | undefined => n.kids.find((k) => k.name === name);
const mval = (n: Node | undefined): string | null => (n ? attr(n.tag, 'm:val') : null);

function esc(s: string): string {
  return s.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'));
}

/** m:r 的文字按字符拆成 mi / mn / mo —— 否则整串当成一个标识符，斜体全乱 */
function tokens(text: string, plain: boolean): string {
  let out = '';
  const re = /(\d+(?:\.\d+)?)|([A-Za-zͰ-Ͽ℀-⅏])|(\s+)|(.)/gsu;
  for (const m of text.matchAll(re)) {
    if (m[1]) out += `<mn>${m[1]}</mn>`;
    else if (m[2]) out += plain ? `<mi mathvariant="normal">${esc(m[2])}</mi>` : `<mi>${esc(m[2])}</mi>`;
    else if (m[3]) continue;
    else if (m[4]) {
      const ch = m[4];
      // 汉字当普通文字，别当运算符拉开间距
      out += /[一-鿿]/.test(ch) ? `<mtext>${esc(ch)}</mtext>` : `<mo>${esc(ch)}</mo>`;
    }
  }
  return out;
}

function textOf(n: Node): string {
  let s = '';
  for (const k of n.kids) {
    if (k.name === 'm:t' || k.name === 'w:t') s += decodeEntities(k.text);
  }
  return s;
}

function row(nodes: Node[] | undefined): string {
  if (!nodes) return '<mrow></mrow>';
  return `<mrow>${nodes.map(conv).join('')}</mrow>`;
}

const arg = (n: Node, name: string): string => row(kid(n, name)?.kids);

function conv(n: Node): string {
  switch (n.name) {
    case 'm:r': {
      const rPr = kid(n, 'm:rPr');
      const plain = mval(rPr ? kid(rPr, 'm:sty') : undefined) === 'p' || !!(rPr && kid(rPr, 'm:nor'));
      return tokens(textOf(n), plain);
    }
    case 'm:f': {
      const type = mval(kid(kid(n, 'm:fPr') ?? n, 'm:type'));
      if (type === 'lin') return `<mrow>${arg(n, 'm:num')}<mo>/</mo>${arg(n, 'm:den')}</mrow>`;
      const thick = type === 'noBar' ? ' linethickness="0"' : '';
      return `<mfrac${thick}>${arg(n, 'm:num')}${arg(n, 'm:den')}</mfrac>`;
    }
    case 'm:sSup': return `<msup>${arg(n, 'm:e')}${arg(n, 'm:sup')}</msup>`;
    case 'm:sSub': return `<msub>${arg(n, 'm:e')}${arg(n, 'm:sub')}</msub>`;
    case 'm:sSubSup': return `<msubsup>${arg(n, 'm:e')}${arg(n, 'm:sub')}${arg(n, 'm:sup')}</msubsup>`;
    case 'm:sPre':
      return `<mmultiscripts>${arg(n, 'm:e')}<mprescripts/>${arg(n, 'm:sub')}${arg(n, 'm:sup')}</mmultiscripts>`;
    case 'm:rad': {
      const hide = mval(kid(kid(n, 'm:radPr') ?? n, 'm:degHide'));
      const deg = kid(n, 'm:deg');
      if (hide === '1' || hide === 'on' || !deg || !deg.kids.some((k) => k.name !== 'm:ctrlPr')) {
        return `<msqrt>${arg(n, 'm:e')}</msqrt>`;
      }
      return `<mroot>${arg(n, 'm:e')}${row(deg.kids)}</mroot>`;
    }
    case 'm:d': {
      const pr = kid(n, 'm:dPr');
      const beg = pr && kid(pr, 'm:begChr') ? mval(kid(pr, 'm:begChr')) ?? '' : '(';
      const end = pr && kid(pr, 'm:endChr') ? mval(kid(pr, 'm:endChr')) ?? '' : ')';
      const sep = (pr && mval(kid(pr, 'm:sepChr'))) ?? '|';
      const parts = n.kids.filter((k) => k.name === 'm:e').map((k) => row(k.kids));
      return `<mrow>${beg ? `<mo>${esc(beg)}</mo>` : ''}${parts.join(`<mo>${esc(sep)}</mo>`)}`
        + `${end ? `<mo>${esc(end)}</mo>` : ''}</mrow>`;
    }
    case 'm:nary': {
      const pr = kid(n, 'm:naryPr');
      const chr = (pr && mval(kid(pr, 'm:chr'))) ?? '∫';
      const loc = pr && mval(kid(pr, 'm:limLoc'));
      const subHide = pr && ['1', 'on'].includes(mval(kid(pr, 'm:subHide')) ?? '');
      const supHide = pr && ['1', 'on'].includes(mval(kid(pr, 'm:supHide')) ?? '');
      const op = `<mo>${esc(chr)}</mo>`;
      const sub = arg(n, 'm:sub');
      const sup = arg(n, 'm:sup');
      const under = loc === 'undOvr' || (loc === null && chr !== '∫' && chr !== '∮');
      let head: string;
      if (subHide && supHide) head = op;
      else if (supHide) head = under ? `<munder>${op}${sub}</munder>` : `<msub>${op}${sub}</msub>`;
      else if (subHide) head = under ? `<mover>${op}${sup}</mover>` : `<msup>${op}${sup}</msup>`;
      else head = under ? `<munderover>${op}${sub}${sup}</munderover>` : `<msubsup>${op}${sub}${sup}</msubsup>`;
      return `<mrow>${head}${arg(n, 'm:e')}</mrow>`;
    }
    case 'm:func': return `<mrow>${arg(n, 'm:fName')}<mo>&#x2061;</mo>${arg(n, 'm:e')}</mrow>`;
    case 'm:acc': {
      const chr = mval(kid(kid(n, 'm:accPr') ?? n, 'm:chr')) ?? '̂';
      return `<mover accent="true">${arg(n, 'm:e')}<mo>${esc(chr)}</mo></mover>`;
    }
    case 'm:bar': {
      const pos = mval(kid(kid(n, 'm:barPr') ?? n, 'm:pos'));
      return pos === 'bot'
        ? `<munder>${arg(n, 'm:e')}<mo>_</mo></munder>`
        : `<mover accent="true">${arg(n, 'm:e')}<mo>¯</mo></mover>`;
    }
    case 'm:groupChr': {
      const pr = kid(n, 'm:groupChrPr');
      const chr = (pr && mval(kid(pr, 'm:chr'))) ?? '⏟';
      const pos = pr && mval(kid(pr, 'm:pos'));
      return pos === 'top'
        ? `<mover>${arg(n, 'm:e')}<mo>${esc(chr)}</mo></mover>`
        : `<munder>${arg(n, 'm:e')}<mo>${esc(chr)}</mo></munder>`;
    }
    case 'm:limLow': return `<munder>${arg(n, 'm:e')}${arg(n, 'm:lim')}</munder>`;
    case 'm:limUpp': return `<mover>${arg(n, 'm:e')}${arg(n, 'm:lim')}</mover>`;
    case 'm:eqArr':
      return `<mtable columnalign="left">${n.kids.filter((k) => k.name === 'm:e')
        .map((k) => `<mtr><mtd>${row(k.kids)}</mtd></mtr>`).join('')}</mtable>`;
    case 'm:m':
      return `<mtable>${n.kids.filter((k) => k.name === 'm:mr').map((r) => `<mtr>${r.kids
        .filter((k) => k.name === 'm:e').map((k) => `<mtd>${row(k.kids)}</mtd>`).join('')}</mtr>`).join('')}</mtable>`;
    // 纯装饰 / 属性节点
    case 'm:ctrlPr': case 'm:rPr': case 'w:rPr': case 'm:oMathParaPr':
    case 'm:fPr': case 'm:dPr': case 'm:naryPr': case 'm:radPr': case 'm:accPr':
    case 'm:barPr': case 'm:funcPr': case 'm:sSupPr': case 'm:sSubPr': case 'm:sSubSupPr':
    case 'm:eqArrPr': case 'm:mPr': case 'm:limLowPr': case 'm:limUppPr': case 'm:groupChrPr':
    case 'm:boxPr': case 'm:borderBoxPr': case 'm:phantPr': case 'm:sPrePr':
      return '';
    case 'w:r': return tokens(textOf(n), true);
    default:
      // m:e、m:box、m:borderBox、m:phant 以及不认识的：把孩子依次排出来
      return n.kids.map(conv).join('');
  }
}

/**
 * 转一个 m:oMath 或 m:oMathPara 元素（整段 XML）。
 * oMathPara 里可能有多个 oMath（Shift+Enter 换的行），各自一行。
 */
export function ommlToMathml(xml: string): { mathml: string; display: boolean } {
  const root = parse(xml);
  const top = root.kids[0];
  if (!top) return { mathml: '', display: false };
  if (top.name === 'm:oMathPara') {
    const lines = top.kids.filter((k) => k.name === 'm:oMath');
    return {
      display: true,
      mathml: lines.map((m) => `<math display="block">${row(m.kids)}</math>`).join(''),
    };
  }
  return { display: false, mathml: `<math>${row(top.kids)}</math>` };
}
