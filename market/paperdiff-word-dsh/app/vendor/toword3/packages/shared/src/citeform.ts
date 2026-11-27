/**
 * 正文引用的两种体制：序号制（[1]）与作者-年份制（(Wang, 2025)）。
 *
 * 纯函数、只看结构化的文献数据（Work），浏览器与服务端共用：
 *   · 文献综述：结果页预览、下载成品都走这里，切换即时生效
 *   · 交叉引用：用户论文里的条目先拆成 Work（DeepSeek），再按这里的规则生成标注
 *
 * 各格式的作者-年份写法：
 *   GB/T 7714 著者-出版年制   (Wang, 2025)  (Yang et al., 2021)  (张伟 等, 2021)
 *   APA / MLA               (Wang, 2025)  (Yang & Cui, 2021)   (Yao et al., 2019)
 *   Chicago author-date     (Wang 2025)   (Yang and Cui 2021)  (Yao, Mao, and Luo 2019)  4 位起 et al.
 * 同一作者同一年的多篇，年份后加 a、b 区分；文献表按作者（中文按拼音）、再按年份排序。
 * IEEE 只有序号制。
 */
import type { Author, CitationStyle, Work } from './biblio.ts';

export type CiteForm = 'numeric' | 'authorYear';

export const CITE_FORMS: { value: CiteForm; label: string; hint: string }[] = [
  { value: 'numeric', label: '序号制', hint: '正文标 [1]，参考文献按引用顺序编号' },
  { value: 'authorYear', label: '作者-年份制', hint: '正文标 (Wang, 2025)，参考文献按作者排序、不编号' },
];

/** 这种格式能不能用作者-年份制（IEEE 只有序号制） */
export const authorYearAllowed = (style: CitationStyle): boolean => style !== 'ieee';

/** 作者-年份标注只需要这几个字段；交叉引用那边拆出来的条目也是这个形状 */
export type CiteWork = Pick<Work, 'authors' | 'year' | 'title'>;

const CJK = /[一-鿿]/;

/**
 * 标注里用的名字：西文取姓（family）；中文用全名 —— 有的来源给整串 literal，
 * 有的（Crossref）拆成 family「刘」+ given「洋」，拼回「刘洋」。机构作者用 literal
 */
export function surname(a: Author): string {
  if (a.literal) return a.literal.trim();
  const f = (a.family ?? '').trim();
  return CJK.test(f) ? f + (a.given ?? '').trim() : f;
}

function names(w: CiteWork, style: CitationStyle): string {
  const list = w.authors.map(surname).filter(Boolean);
  if (!list.length) {
    // 没有作者：用题名开头几个词顶上（APA 的做法）
    const t = w.title.trim();
    return CJK.test(t) ? t.slice(0, 12) : t.split(/\s+/).slice(0, 4).join(' ');
  }
  const cn = CJK.test(list[0]);
  const etal = cn ? ' 等' : ' et al.';
  if (list.length === 1) return list[0];
  if (style === 'gb7714') return list[0] + etal;
  if (style === 'chicago') {
    if (list.length === 2) return cn ? `${list[0]}, ${list[1]}` : `${list[0]} and ${list[1]}`;
    if (list.length === 3 && !cn) return `${list[0]}, ${list[1]}, and ${list[2]}`;
    return list[0] + etal;
  }
  // APA / MLA
  if (list.length === 2) return cn ? `${list[0]}, ${list[1]}` : `${list[0]} & ${list[1]}`;
  return list[0] + etal;
}

/**
 * 每条文献在正文里的标注（不含括号），与 works 一一对应。
 * 同一标注（同作者同年）出现多次的，按文献表里的先后加 a、b、c。
 */
export function authorYearLabels(works: CiteWork[], style: CitationStyle): string[] {
  const sep = style === 'chicago' ? ' ' : ', ';
  const base = works.map((w) => ({ who: names(w, style), year: w.year ? String(w.year) : 'n.d.' }));
  const key = (i: number) => `${base[i].who}|${base[i].year}`;
  const groups = new Map<string, number[]>();
  // 后缀按文献表的顺序排：先排序再分组
  for (const i of authorYearOrder(works)) {
    const k = key(i);
    groups.set(k, [...(groups.get(k) ?? []), i]);
  }
  const suffix = new Map<number, string>();
  for (const idx of groups.values()) {
    if (idx.length > 1) idx.forEach((i, k) => suffix.set(i, String.fromCharCode(97 + (k % 26))));
  }
  return base.map((b, i) => `${b.who}${sep}${b.year}${suffix.get(i) ?? ''}`);
}

const collator = new Intl.Collator('zh-CN-u-co-pinyin', { sensitivity: 'base', numeric: true });

/**
 * 文献表的新顺序（下标序列）。GB/T 7714 著者-出版年制「先按文种集中」：中文文献在前、西文在后，
 * 各自按第一作者（中文按拼音）、再按年份、再按题名。显式分组，不依赖各家浏览器 ICU 对汉字与拉丁字母谁先谁后的处理。
 */
export function authorYearOrder(works: CiteWork[]): number[] {
  const key = (w: CiteWork) => (w.authors.length ? surname(w.authors[0]) : w.title) || w.title;
  const lang = (w: CiteWork) => (CJK.test(key(w)) ? 0 : 1);
  return works.map((_, i) => i).sort((a, b) =>
    lang(works[a]) - lang(works[b])
    || collator.compare(key(works[a]), key(works[b]))
    || (works[a].year ?? 9999) - (works[b].year ?? 9999)
    || collator.compare(works[a].title, works[b].title)
    || a - b);
}

/** 连在一起的一串序号引用：[1] [1,3] [1-3] [1][2][17]（和 checkCitations、@toword/crossref 同一个口径） */
const CITE_RUN = /(?:\[\s*\d{1,3}(?:\s*[-–,，]\s*\d{1,3})*\s*\])+/g;

/** 一串序号引用里的编号（区间展开、去重、保持先后） */
export function citedNumbers(text: string): number[] {
  const out: number[] = [];
  for (const m of text.matchAll(/\[([^\]]*)\]/g)) {
    for (const part of m[1].split(/[,，]/)) {
      const r = /^\s*(\d{1,3})\s*[-–]\s*(\d{1,3})\s*$/.exec(part);
      const nums = r
        ? Array.from({ length: Math.max(0, Number(r[2]) - Number(r[1]) + 1) }, (_, k) => Number(r[1]) + k)
        : [Number(part.trim())];
      for (const n of nums) if (Number.isInteger(n) && !out.includes(n)) out.push(n);
    }
  }
  return out;
}

/**
 * 序号制标号的写法。
 *  - standard：GB/T 7714 的写法。同一处引多篇只用一对方括号，编号升序、逗号分隔，
 *    三个及以上连续编号写成区间：[1,3,5]、[2-4]、[1,3-5]；两个连续的写 [1,2]
 *  - separate：每个编号各自一对方括号：[1][3][5]、[2][3][4]
 * 模型写出来的是两种混着的（[1][3] 和 [1-3] 都有），下载与预览时统一按用户选的改写。
 */
export type CiteBracket = 'standard' | 'separate';

export const CITE_BRACKETS: { value: CiteBracket; label: string; sample: string }[] = [
  { value: 'standard', label: '标准格式', sample: '[1,3,5] [2-4]' },
  { value: 'separate', label: '逐个标注', sample: '[1][3][5] [2][3][4]' },
];

/** IEEE 习惯每篇一个方括号，其余格式默认 GB/T 7714 的合并写法 */
export const defaultBracket = (style: CitationStyle): CiteBracket => (style === 'ieee' ? 'separate' : 'standard');

/** 正文引用标号默认上标：GB/T 7714 顺序编码制上标，IEEE 平排 */
export const defaultSuperscript = (style: CitationStyle): boolean => style !== 'ieee';

/** 一组编号按标号写法写出来（去重、升序） */
export function formatCiteNumbers(numbers: number[], bracket: CiteBracket): string {
  const nums = [...new Set(numbers)].sort((a, b) => a - b);
  if (bracket === 'separate') return nums.map((n) => `[${n}]`).join('');
  const parts: string[] = [];
  for (let i = 0; i < nums.length;) {
    let j = i;
    while (j + 1 < nums.length && nums[j + 1] === nums[j] + 1) j++;
    if (j - i >= 2) parts.push(`${nums[i]}-${nums[j]}`);
    else for (let k = i; k <= j; k++) parts.push(String(nums[k]));
    i = j + 1;
  }
  return `[${parts.join(',')}]`;
}

/** 把正文里每一串序号引用改写成指定写法；含 0 或写反了的区间（[5-3]）原样保留 */
export function restyleBrackets(body: string, bracket: CiteBracket): string {
  return body.replace(CITE_RUN, (run) => {
    const nums = citedNumbers(run);
    return nums.length && nums.every((n) => n >= 1) ? formatCiteNumbers(nums, bracket) : run;
  });
}

/** 一处引用写成作者-年份：(A, 2020; B, 2021) */
export function authorYearCite(numbers: number[], labels: string[]): string | null {
  if (!numbers.length || numbers.some((n) => n < 1 || n > labels.length)) return null;
  return `(${numbers.map((n) => labels[n - 1]).join('; ')})`;
}

const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * 作者领起的引用（「Zhang 等[3]提出」「Zhang et al. [3] proposed」）换成作者-年份时只留年份：
 * 「Zhang 等(2021)」，不写成「Zhang 等(Zhang et al., 2021)」。
 *
 * before 是这处引用前面的正文，label 是这篇的标注（authorYearLabels 算的）。
 * 前文紧挨着以第一作者的名字（后面可以跟「等」「等人」「et al.」「和 Li」「and Li」）结尾，
 * 就算作者领起，返回年份（带 a、b 后缀）；否则返回 null。只认单篇引用，由调用方把关。
 */
export function narrativeYear(before: string, label: string): string | null {
  const m = /^(.*?)(?:, | )(\S+)$/.exec(label);
  if (!m) return null;
  const first = m[1].split(/ et al\.| 等|, | & | and /)[0].trim();
  if (!first) return null;
  // 西文名字前面得是词边界（别把 Li 认进 Bali 里）；中文前面常直接挨着「如」「，」，不设边界
  const lead = CJK.test(first) ? '' : '(?:^|[^A-Za-z\\u00C0-\\u024F\'-])';
  const tail = '(?:\\s*等人?|\\s+et\\s+al\\.?|(?:,\\s*[^\\s，,。；;()（）]+)*,?\\s*(?:和|与|及|and|&)\\s*[^\\s，,。；;()（）]+|、[^\\s，,。；;()（）]+)?';
  return new RegExp(`${lead}${escapeRe(first)}${tail}\\s*$`, 'u').test(before) ? m[2] : null;
}

/**
 * 把正文里的序号引用换成作者-年份；编号越界的那一处原样保留（让用户自己核对）。
 * 作者领起的单篇引用只写年份：「Zhang 等[3]」→「Zhang 等(2021)」
 */
export function numericToAuthorYear(body: string, labels: string[]): string {
  return body.replace(CITE_RUN, (run: string, offset: number) => {
    const nums = citedNumbers(run);
    if (nums.length === 1 && nums[0] >= 1 && nums[0] <= labels.length) {
      const year = narrativeYear(body.slice(Math.max(0, offset - 80), offset), labels[nums[0] - 1]);
      if (year) return `(${year})`;
    }
    return authorYearCite(nums, labels) ?? run;
  });
}
