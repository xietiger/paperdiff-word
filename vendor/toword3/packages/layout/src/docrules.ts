/**
 * 整篇文档一级的要求：写在模板批注、说明页、学校《撰写规范》正文里的那些条文 ——
 * 页边距、页眉、页码、公式 / 图表编号、三线表、每章另起一页、章节编号、引用标号上标、「关键词：」的字体。
 * 段落样式（字号、字体、行距……）归 specs.ts，这里只管段落样式以外的。
 *
 * 和 specs.ts 一样宁可少认：同一项写了两种值，取先出现的那句（规范里常见「有页眉时上边距 2.1 cm……
 * 无页眉时……」，前一句才是我们要的）；写得含糊的（「可用」「或」）不认。
 * 每认出一项都留着原话，报告里给用户看出处
 */
import type {
  CaptionNumbering, EquationNumbering, HeaderContent, HeadingNumbering, LabelStyle, PageNumberSetup, PaperSize,
} from '@toword/shared/layout';
import { OFF_BODY, parseFormat } from './specs.ts';

export interface Found<T> {
  value: T;
  /** 原话（截断） */
  text: string;
}

export interface DocRules {
  /** 论文类型：从文件名、标题、正文里的「学位论文」「毕业论文」看 */
  margins: Partial<Record<'top' | 'bottom' | 'left' | 'right', Found<number>>>;
  paper?: Found<PaperSize>;
  header?: Found<{
    oddEven?: boolean;
    odd?: HeaderContent;
    even?: HeaderContent;
    from?: 'first' | 'body';
    sizePt?: number;
    cnFont?: string;
    align?: 'center' | 'left' | 'right';
    rulePt?: number;
  }>;
  pageNumber?: Found<Partial<Pick<PageNumberSetup, 'from' | 'front' | 'align' | 'start'>>>;
  equationNumbering?: Found<EquationNumbering>;
  equationAlign?: Found<'center' | 'left'>;
  captionNumbering?: Found<CaptionNumbering>;
  tableMode?: Found<'threeLine' | 'grid'>;
  tableRules?: Found<{ outer?: number; inner?: number }>;
  chapterBreak?: Found<'page'>;
  abstractBreak?: Found<'page'>;
  headingStyle?: Found<HeadingNumbering['style']>;
  citeSup?: Found<true>;
  /** 「关键词：」三个字的格式（和后面的关键词内容分开写的：「小4号黑体　关键词3～5个，小4号宋体」） */
  keywordsLabel?: Found<Partial<LabelStyle>>;
  /** 同一句里给关键词内容的格式（上面那句的后半句） */
  keywordsBody?: Found<ReturnType<typeof parseFormat>['set']>;
}

const short = (s: string) => (s.length > 60 ? `${s.slice(0, 60)}…` : s);

/** 切句：句号、分号、换行。逗号不切 —— 「页眉分奇、偶页标注，小五号宋体居中」是一件事 */
function sentences(text: string): string[] {
  return text.split(/[。；;\n]/).map((s) => s.trim()).filter((s) => s.length >= 4);
}

const CM = (n: string, unit: string) => (/mm|毫米/.test(unit) ? Number(n) / 10 : Number(n));

export function rulesFromText(texts: string[]): DocRules {
  const out: DocRules = { margins: {} };
  const set = <K extends keyof DocRules>(k: K, v: DocRules[K]) => { if (out[k] === undefined) out[k] = v; };

  for (const text of texts) {
    for (const s of sentences(text)) {
      if (OFF_BODY.test(s)) continue;

      // ── 纸张、页边距：「上页边距为2.1 cm，下、左、右页边距为2.5 cm」「页边距：上 3 cm，下 2.5 cm……」
      if (/边距|页边/.test(s)) {
        for (const m of s.matchAll(/((?:[上下左右](?:[、和及与,，]\s*)?)+)\s*(?:页)?(?:边距|边)?\s*(?:均|都|各)?\s*(?:为|是|设为|设置为|:|：)?\s*(\d+(?:\.\d+)?)\s*(cm|厘米|mm|毫米)/g)) {
          for (const side of m[1].match(/[上下左右]/g) ?? []) {
            const k = ({ 上: 'top', 下: 'bottom', 左: 'left', 右: 'right' } as const)[side as '上'];
            if (!out.margins[k]) out.margins[k] = { value: CM(m[2], m[3]), text: short(s) };
          }
        }
      }
      const paper = /\b(A4|B5|Letter)\b/i.exec(s);
      if (paper && /纸|幅面|页面|版面|打印/.test(s)) {
        set('paper', { value: (paper[1].toUpperCase() === 'LETTER' ? 'Letter' : paper[1].toUpperCase()) as PaperSize, text: short(s) });
      }

      // ── 页眉
      // 「在版心上边线加一行 1.5 磅粗的实线」没提页眉二字，说的也是页眉下面那条线
      if ((/页眉/.test(s) || /版心上.{0,3}线/.test(s)) && !/无页眉|不加页眉|不设页眉|没有页眉/.test(s)) {
        const h: NonNullable<DocRules['header']>['value'] = {};
        if (/奇.{0,3}偶|单.{0,3}双页/.test(s)) h.oddEven = true;
        if (/(?:从|自).{0,12}(?:主体|正文|绪论|引言|第一章|第1章)/.test(s)) h.from = 'body';
        const quoted = (re: RegExp) => re.exec(s)?.[1]?.trim();
        const even = quoted(/偶数?页(?:的)?页眉(?:为|是|写|用|：|:)?\s*[“"「『]([^”"」』]{2,40})[”"」』]/);
        if (even) h.even = { kind: 'text', text: even };
        const oddText = quoted(/奇数?页(?:的)?页眉(?:为|是|写|用|：|:)?\s*[“"「『]([^”"」』]{2,40})[”"」』]/);
        if (/奇数?页(?:的)?页眉(?:为|是|写|用)?\s*(?:各?章序?(?:号)?(?:及|和|与)?(?:各?章)?(?:标题|名)|章标题|章名)/.test(s)) h.odd = { kind: 'chapter', text: '' };
        else if (oddText) h.odd = { kind: 'text', text: oddText };
        // 只有没分奇偶页、也没点名奇数页偶数页的句子，才是「每一页的页眉」
        if (!h.oddEven && !h.odd && !/[奇偶]数?页/.test(s)) {
          const all = quoted(/页眉(?:为|是|写|内容为|统一为|：|:)\s*[“"「『]([^”"」』]{2,40})[”"」』]/);
          if (all) h.odd = { kind: 'text', text: all };
          else if (/页眉.{0,8}(?:章标题|章名)/.test(s)) h.odd = { kind: 'chapter', text: '' };
        }
        const f = parseFormat(s.replace(/[“"「『][^”"」』]*[”"」』]/g, ''));
        if (f.set.sizePt) h.sizePt = f.set.sizePt;
        if (f.set.cnFont) h.cnFont = f.set.cnFont;
        if (f.set.align === 'center' || f.set.align === 'left' || f.set.align === 'right') h.align = f.set.align;
        const rule = /(\d+(?:\.\d+)?)\s*(?:磅|pt).{0,6}(?:实线|横线|单线|线)/.exec(s);
        if (rule) h.rulePt = Number(rule[1]);
        if (Object.keys(h).length) {
          // 一句一句地补：有的规范把页眉拆成好几句写
          if (!out.header) out.header = { value: h, text: short(s) };
          else out.header.value = { ...h, ...out.header.value };
        }
      }

      // ── 页码
      if (/页码/.test(s) && /编|位于|居中|阿拉伯|罗马|开始|页脚|底端/.test(s) && !/不编入页码|不编页码|不标页码/.test(s)) {
        const pn: NonNullable<DocRules['pageNumber']>['value'] = {};
        if (/(?:从|自).{0,12}(?:主体|正文|绪论|引言|第一章|第1章)/.test(s)) pn.from = 'chapter';
        if (/页脚居中|居中|底端居中|下方居中/.test(s)) pn.align = 'center';
        else if (/右侧|右下|居右|右对齐/.test(s)) pn.align = 'right';
        const start = /页码从\s*(\d)\s*开始/.exec(s);
        if (start) pn.start = Number(start[1]);
        if (Object.keys(pn).length) {
          if (!out.pageNumber) out.pageNumber = { value: pn, text: short(s) };
          else out.pageNumber.value = { ...pn, ...out.pageNumber.value };
        }
      }
      // 前面那部分（摘要、目录）的页码：大写 / 小写罗马数字
      if (/(?:摘要|目录|前置|前言)/.test(s) && /罗马/.test(s)) {
        const front = /小写/.test(s) ? 'lowerRoman' : 'upperRoman';
        if (!out.pageNumber) out.pageNumber = { value: { front }, text: short(s) };
        else if (!out.pageNumber.value.front) out.pageNumber.value.front = front;
      }

      // ── 公式编号：「（1-1）」「(2.3)」「(1)」
      if (/公式|式子|方程/.test(s) && /序号|编号|编排|标号/.test(s)) {
        const ex = /[（(]\s*\d+\s*([-－–.．])\s*\d+\s*[)）]/.exec(s);
        if (ex) set('equationNumbering', { value: /[.．]/.test(ex[1]) ? 'chapterDot' : 'chapterDash', text: short(s) });
        else if (/按章/.test(s)) set('equationNumbering', { value: 'chapterDot', text: short(s) });
        else if (!/不(?:需|用|加)/.test(s)) set('equationNumbering', { value: 'seq', text: short(s) });
      }
      if (/公式.{0,6}居中/.test(s)) set('equationAlign', { value: 'center', text: short(s) });

      // ── 图表编号：「图1-1」「表2.3」「按章编排」
      // 说的得是图表本身的编号：「图、表中有附注，采用英文小写字母顺序编号」是附注的编号，不算
      if (/图号|图序|表序|表号|(?:图|表|插图|插表)的?(?:编号|序号)|图、?表.{0,8}编号/.test(s) && !/附注|注释|子图|分图|附录/.test(s)) {
        const ex = /[图表]\s*\d+\s*([-－–.．])\s*\d+/.exec(s);
        if (ex) set('captionNumbering', { value: /[.．]/.test(ex[1]) ? 'chapterDot' : 'chapterDash', text: short(s) });
        else if (/按章/.test(s)) set('captionNumbering', { value: 'chapterDot', text: short(s) });
        else if (/顺序|连续|全文/.test(s)) set('captionNumbering', { value: 'seq', text: short(s) });
      }

      // ── 表格：三线表 / 全框线；线的粗细
      if (/三线表/.test(s) && !/不(?:用|采用|要)三线表/.test(s)) set('tableMode', { value: 'threeLine', text: short(s) });
      else if (/全框|网格线|表格.{0,6}(?:加|有)(?:左右|竖)线/.test(s)) set('tableMode', { value: 'grid', text: short(s) });
      if (/表/.test(s)) {
        const outer = /(?:顶线|底线|上下线|外框线?|表头线以外)\D{0,8}(\d(?:\.\d+)?)\s*(?:磅|pt)/.exec(s);
        const inner = /(?:栏目线|中线|表头线|辅助线)\D{0,8}(\d(?:\.\d+)?)\s*(?:磅|pt)/.exec(s);
        if ((outer || inner) && !out.tableRules) {
          out.tableRules = { value: { outer: outer ? Number(outer[1]) : undefined, inner: inner ? Number(inner[1]) : undefined }, text: short(s) };
        }
      }

      // ── 每章另起一页
      if (/(?:每|各|每一)章.{0,6}(?:另起|另页|新页|新的一页|起页|单独成页|另起一页|从新页)/.test(s)) set('chapterBreak', { value: 'page', text: short(s) });
      // ── 摘要另起一页（「中、英文摘要各自单独成页」「英文摘要另起一页」）
      if (/(?:摘要|abstract).{0,8}(?:另起|另页|新页|新的一页|起页|单独成页|另起一页|从新页)/i.test(s)) {
        set('abstractBreak', { value: 'page', text: short(s) });
      }

      // ── 章节编号的写法：例子里写的是「第一章」「第1章」还是「1」「1.1」
      if (/章|标题|层次|编号|序号/.test(s) && /按章|章节|层次|标题|编号/.test(s)) {
        if (/[“"「]\s*第\s*[一二三四五六七八九十]+\s*章\s*[”"」]/.test(s)) set('headingStyle', { value: 'chapterCn', text: short(s) });
        else if (/[“"「]\s*第\s*\d+\s*章\s*[”"」]/.test(s)) set('headingStyle', { value: 'chapterNum', text: short(s) });
        else if (/[“"「]\s*[一二三四五六七八九十]+\s*、/.test(s)) set('headingStyle', { value: 'cnOutline', text: short(s) });
        else if (/[“"「]\s*1\s*[”"」].{0,20}[“"「]\s*1\.1\s*[”"」]/.test(s)) set('headingStyle', { value: 'decimal', text: short(s) });
      }

      // ── 正文引用标号上标（上标 / 上角标）
      // 注释、脚注的「注号上标」不是参考文献的引用标号
      if (/上标|上角标|角标/.test(s) && /引用|文献|方括号|顺序编码/.test(s) && !/注号|脚注|注释/.test(s)) set('citeSup', { value: true, text: short(s) });
    }

    // ── 「关键词：」三个字和关键词内容分开写格式：「小4号黑体　关键词3～5个，小4号宋体」「“关键词”三字用黑体」
    if (/关键词|关键字/.test(text) && !OFF_BODY.test(text)) {
      const label = /[“"「]\s*关键[词字]\s*[：:]?\s*[”"」](?:三?个?字|字样)?\s*(?:用|为|采用|使用)?([^，。；]{2,24})/.exec(text);
      if (label) {
        const f = parseFormat(label[1]);
        if (f.kinds) set('keywordsLabel', { value: labelOf(f.set), text: short(text) });
      } else {
        // 格式写在「关键词N个」前后两边：前一半说的是标签，后一半说的是关键词本身
        const parts = text.split(/关键[词字]\s*[\d一二三四五六七八]+\s*(?:[～~至\-－—]\s*[\d一二三四五六七八]+)?\s*个[，,]?/);
        if (parts.length === 2) {
          const a = parseFormat(parts[0]);
          const b = parseFormat(parts[1]);
          if (a.kinds && (a.set.cnFont || a.set.sizePt)) set('keywordsLabel', { value: labelOf(a.set), text: short(text) });
          if (b.kinds) set('keywordsBody', { value: b.set, text: short(text) });
        }
      }
    }
  }
  return out;
}

function labelOf(f: ReturnType<typeof parseFormat>['set']): Partial<LabelStyle> {
  const l: Partial<LabelStyle> = {};
  if (f.sizePt) l.sizePt = f.sizePt;
  if (f.cnFont) l.cnFont = f.cnFont;
  if (f.enFont) l.enFont = f.enFont;
  if (f.bold !== undefined) l.bold = f.bold;
  return l;
}

/** 论文类型：学位论文（本科 / 硕士 / 博士）还是期刊论文。看文件名、开头几段和全文里的说法 */
export function paperKind(fileName: string, texts: string[]): 'thesis' | 'journal' {
  const THESIS = /学位论文|毕业论文|毕业设计|博士论文|硕士论文|本科论文|研究生.{0,6}论文|thesis|dissertation/i;
  if (THESIS.test(fileName)) return 'thesis';
  if (/投稿|期刊|杂志|学报|journal|manuscript/i.test(fileName)) return 'journal';
  if (texts.slice(0, 8).some((t) => THESIS.test(t))) return 'thesis';
  const n = texts.reduce((k, t) => k + (t.match(/学位论文|毕业论文/g)?.length ?? 0), 0);
  return n >= 3 ? 'thesis' : 'journal';
}
