/**
 * 自动编号求值：算出每个带编号段落在 Word 里显示的前缀（「1.1」「（一）」「①」）。
 *
 * 两个用处：预览里得把编号画出来，否则用户看到的标题全是光秃秃的；
 * 识别时编号文字是最重要的线索之一 —— 「1.1 研究背景」里的「1.1」如果是自动编号，
 * 段落文字里根本没有它。
 *
 * 只做到「预览够用」：常见的数字 / 中文 / 罗马 / 字母 / 圈码格式、多级拼接、
 * 上级递增时下级归零、startOverride。更冷门的（lvlRestart、numStyleLink 间接引用、
 * 跨 num 共享计数）按最常见的行为近似，算错了也只是预览里的前缀不准，不影响导出。
 */
import { attr, childrenOf, firstChild, rootEl, val, type El } from './xmlutil.ts';

interface Level {
  start: number;
  fmt: string;
  text: string;
  isLgl: boolean;
  pStyle: string | null;
}

interface NumDef {
  abs: string;
  starts: Map<number, number>;
}

export class Numbering {
  private abstracts = new Map<string, Level[]>();
  private nums = new Map<string, NumDef>();
  private counters = new Map<string, number[]>();

  constructor(xml: string | null) {
    if (!xml) return;
    const root = rootEl(xml, 'w:numbering');
    if (!root) return;
    for (const el of childrenOf(xml, root)) {
      if (el.name === 'w:abstractNum') {
        const id = attr(el.tag, 'w:abstractNumId');
        if (id !== null) this.abstracts.set(id, parseLevels(xml, el));
      } else if (el.name === 'w:num') {
        const id = attr(el.tag, 'w:numId');
        const abs = firstChild(xml, el, 'w:abstractNumId');
        if (id === null || !abs) continue;
        const starts = new Map<number, number>();
        for (const o of childrenOf(xml, el)) {
          if (o.name !== 'w:lvlOverride') continue;
          const lvl = Number(attr(o.tag, 'w:ilvl') ?? 0);
          const so = firstChild(xml, o, 'w:startOverride');
          if (so) starts.set(lvl, Number(val(so.tag) ?? 1));
        }
        this.nums.set(id, { abs: val(abs.tag) ?? '', starts });
      }
    }
  }

  /**
   * 编号挂在样式上、段落自己没写 ilvl 时，级别要按 abstractNum 里「哪一级绑了这个样式」反查。
   */
  levelForStyle(numId: string, styleId: string | null): number | null {
    if (!styleId) return null;
    const num = this.nums.get(numId);
    const lv = num ? this.abstracts.get(num.abs) : undefined;
    if (!lv) return null;
    const k = lv.findIndex((l) => l.pStyle === styleId);
    return k >= 0 ? k : null;
  }

  /** 推进计数器并返回这一段的编号文字；不是编号段落返回 null */
  next(numId: string, ilvl: number): string | null {
    if (!numId || numId === '0') return null;
    const num = this.nums.get(numId);
    const levels = num ? this.abstracts.get(num.abs) : undefined;
    if (!num || !levels?.length) return null;
    const lvl = Math.max(0, Math.min(levels.length - 1, ilvl));

    // 没有 startOverride 的 num 与同一 abstractNum 的其他 num 接着数 —— Word 的默认行为
    const key = num.starts.size ? `n:${numId}` : `a:${num.abs}`;
    let c = this.counters.get(key);
    if (!c) { c = []; this.counters.set(key, c); }
    const startOf = (k: number) => num.starts.get(k) ?? levels[k]?.start ?? 1;

    for (let k = 0; k < lvl; k++) if (c[k] === undefined) c[k] = startOf(k);
    c[lvl] = c[lvl] === undefined ? startOf(lvl) : c[lvl] + 1;
    c.length = lvl + 1; // 下级归零

    const L = levels[lvl];
    if (L.fmt === 'none') return '';
    if (L.fmt === 'bullet') return bulletChar(L.text);
    return L.text.replace(/%([1-9])/g, (_, d: string) => {
      const k = Number(d) - 1;
      const n = c![k] ?? startOf(k);
      const fmt = L.isLgl ? 'decimal' : levels[k]?.fmt ?? 'decimal';
      return formatNumber(n, fmt);
    });
  }
}

function parseLevels(xml: string, abs: El): Level[] {
  const out: Level[] = [];
  for (const l of childrenOf(xml, abs)) {
    if (l.name !== 'w:lvl') continue;
    const k = Number(attr(l.tag, 'w:ilvl') ?? out.length);
    const lv: Level = { start: 1, fmt: 'decimal', text: `%${k + 1}.`, isLgl: false, pStyle: null };
    for (const c of childrenOf(xml, l)) {
      if (c.name === 'w:start') lv.start = Number(val(c.tag) ?? 1);
      else if (c.name === 'w:numFmt') lv.fmt = val(c.tag) ?? 'decimal';
      else if (c.name === 'w:lvlText') lv.text = val(c.tag) ?? '';
      else if (c.name === 'w:isLgl') lv.isLgl = true;
      else if (c.name === 'w:pStyle') lv.pStyle = val(c.tag);
    }
    out[k] = lv;
  }
  return out;
}

/** Symbol / Wingdings 字体的私用区字符浏览器画不出来，换成看得见的圆点 */
function bulletChar(text: string): string {
  const ch = [...text][0] ?? '•';
  const code = ch.codePointAt(0) ?? 0;
  if (code >= 0xf000 && code <= 0xf0ff) return code === 0xf0a7 ? '▪' : code === 0xf0d8 ? '➢' : '•';
  if (ch === 'o') return '◦';
  return ch;
}

const CN_DIGIT = '零一二三四五六七八九';

export function chineseNumber(n: number): string {
  if (n <= 0 || n >= 100) return String(n);
  if (n < 10) return CN_DIGIT[n];
  const tens = Math.floor(n / 10);
  const ones = n % 10;
  return `${tens === 1 ? '' : CN_DIGIT[tens]}十${ones ? CN_DIGIT[ones] : ''}`;
}

function roman(n: number): string {
  if (n <= 0 || n >= 4000) return String(n);
  const table: [number, string][] = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'],
    [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let out = '';
  for (const [v, s] of table) while (n >= v) { out += s; n -= v; }
  return out;
}

function letters(n: number): string {
  if (n <= 0) return String(n);
  // Word 的字母编号是 A…Z、AA…ZZ（重复字母），不是 Excel 列名那种进位
  const ch = String.fromCharCode(65 + ((n - 1) % 26));
  return ch.repeat(Math.floor((n - 1) / 26) + 1);
}

export function formatNumber(n: number, fmt: string): string {
  switch (fmt) {
    case 'decimalZero': return n < 10 ? `0${n}` : String(n);
    case 'upperRoman': return roman(n);
    case 'lowerRoman': return roman(n).toLowerCase();
    case 'upperLetter': return letters(n);
    case 'lowerLetter': return letters(n).toLowerCase();
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'taiwaneseCounting':
    case 'taiwaneseCountingThousand':
    case 'ideographDigital':
    case 'japaneseCounting':
      return chineseNumber(n);
    case 'ideographTraditional': return '甲乙丙丁戊己庚辛壬癸'[(n - 1) % 10] ?? String(n);
    case 'ideographZodiac': return '子丑寅卯辰巳午未申酉戌亥'[(n - 1) % 12] ?? String(n);
    case 'decimalEnclosedCircle':
    case 'decimalEnclosedCircleChinese':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x2460 + n - 1) : String(n);
    case 'decimalEnclosedParen': return n >= 1 && n <= 20 ? String.fromCodePoint(0x2474 + n - 1) : `(${n})`;
    case 'decimalEnclosedFullstop': return n >= 1 && n <= 20 ? String.fromCodePoint(0x2488 + n - 1) : `${n}.`;
    case 'decimalFullWidth':
    case 'decimalFullWidth2':
      return String(n).replace(/\d/g, (d) => String.fromCharCode(0xff10 + Number(d)));
    default: return String(n);
  }
}
